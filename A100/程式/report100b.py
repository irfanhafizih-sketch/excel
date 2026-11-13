"""A100 report book, the sheets added on 2026-11-13: 利润表, 资产负债表, 项目损益, 项目明细, 合同对账单 (her 合同单位明细 与客户／与厂家),
维保分户账 (her 电梯维保合同分户账), 维保人提成 (her 配件费用清单), 资金日记账 (her 银行存款日记账), 承兑汇票, 往来款 (her 往来款一览表).
The lists that follow the entry book row by row use MINIFS chains on the entry book's 行号 (rn = ROW() of a valid row): row x finds
the smallest rn above the one of row x−1, so the order is the entry book's order and there is no INDEX(…):INDEX(…) or OFFSET on it."""
from openpyxl.styles import Border, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from rbase100 import *
from report100 import landscape, lined, period_line, listing
from ledger100b import PDc, N_BILL, XDc

INDENT = Alignment(indent=2, vertical='center')
PAYWAY = 'CHOOSE(MAX(1,MIN(8,{0})),"转账","私户","现金","微信","支付宝","承兑汇票","员工代收","其他")'


def pd_cell(L, col_):
    """损益底稿 cell of 利润表 line L, window col_"""
    return f"'{PD}'!{PDc[col_]}{ROWS['pd']['r0'] + L - 1}"


def selector(ws, row, col_, fmt=None, lst=None):
    """a yellow input cell; lst = a defined name of the report book for a dropdown (typing something else is allowed)"""
    c_ = inp(ws, row, col_, None, fmt)
    if lst:
        d = DataValidation(type='list', formula1=lst, allow_blank=True)
        d.showErrorMessage = False
        ws.add_data_validation(d)
        d.add(f'{col_}{row}')
    return c_


def esc_local(x):
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def chain(prev, rng_, crits):
    """the smallest rng_ (a row number) above prev that meets crits (0 = no more)"""
    return f'_xlfn.MINIFS({rng_},{crits},{rng_},">"&{prev})'


def le(rng_, x):
    return f'{rng_},"<="&{x}'


def between(rng_, a, b):
    return f'{rng_},">="&{a},{rng_},"<="&{b}'


def fit(ws, hc, top, last_row, last_col, count_rng):
    """print down to the last filled row: hc2 = top + number of rows > 0 in count_rng"""
    helper(ws, 2, hc, f'={top}+COUNTIF({count_rng},">0")', INT)
    ws.column_dimensions[hc].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${last_row},'{t}'!${hc}$2)"


# ===================================================================================== 利润表
PL_ROWS = ([('一、营业收入', 'tot', REV_LINES)] + [(PL_NAME[L], 'line', L) for L in REV_LINES]
           + [('二、营业成本', 'tot', COST_LINES)] + [(PL_NAME[L], 'line', L) for L in COST_LINES]
           + [('三、毛利（一－二）', 'gp', None), ('毛利率', 'gm', None), ('减：税金及附加（交的税）', 'line', 15), ('销售费用', 'line', 16),
              ('管理费用', 'line', 17), ('财务费用（利息收入为负数）', 'line', 18), ('四、营业利润', 'op', None), ('加：营业外收入', 'line', 19),
              ('减：营业外支出（没挂合同的坏账核销等）', 'line', 20), ('五、利润总额', 'pt', None), ('减：所得税费用', 'line', 21),
              ('六、净利润', 'np', None)])
PL_COLS = [('p', 'C'), ('y', 'D')] + [(f'm{k}', CL(4 + k)) for k in range(1, 13)]


def pl_key(kind, ref):
    return (kind, ref if kind == 'line' else (ref[0] if kind == 'tot' else None))


def build_pl(ws, r):
    last_col = 'P'
    title(ws, '="利润表（损益表） · "&公司名&"（内账含税口径；期间在【首页】改）"', last_col)
    note(ws, '收入、成本都按含税金额（跟合同表的「毛利（含税口径）」一样），交的税（增值税、附加）记税金及附加，所得税记所得税费用，不算应交税费。'
             '销售安装按项目完工确认：一个项目（项目名称一样的设备、安装合同）每份合同都有收入确认日期了，最晚那天确认整个项目到了节点的收入、挂在合同上的收费单、'
             '调整，和挂这个项目的采购合同、配件单、资金台帐的营业成本类费用、开账前已发生成本（之前收的钱是预收、花的钱是在建项目成本，看【资产负债表】）；'
             '验收以后才到的质保金、单据按自己的日期算。维保费按月确认（每个合同月结束算一个月费），不管哪天收费。收费单、检验检测费、配件单、资金台帐的费用和'
             '其他收入都按日期；维保提成按收费单的日期。只算开账以后的。本期＝首页起止日期；本年累计＝截止日那一年 1 月 1 日（开账晚就从开账）到截止日；'
             '右边每个月到截止日那个月为止，加起来＝本年累计。', last_col, height=78)
    period_line(ws, 3, last_col)
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', '="年份："&选年&" 年（截止日期那一年）"').font = F_PLAIN
    ws['A4'].border = Border()
    heads(ws, 5, 'A', ['项目', '行次', '本期\n（起始～截止）', '本年累计'] + [f'{k}月' for k in range(1, 13)], height=36)
    x0 = 6
    rows = {pl_key(kind, ref): x0 + n for n, (_, kind, ref) in enumerate(PL_ROWS)}
    rr = lambda key: rows[key]
    r_rev, r_cost = rr(('tot', 1)), rr(('tot', 8))
    r_gp, r_op, r_pt = rr(('gp', None)), rr(('op', None)), rr(('pt', None))
    for n, (label, kind, ref) in enumerate(PL_ROWS):
        x = x0 + n
        bold = kind not in ('line', 'gm')
        c_ = (total if bold else plain)(ws, x, 'A', label)
        if not bold:
            c_.alignment = INDENT
        (total if bold else plain)(ws, x, 'B', n + 1, INT)
        for key, colx in PL_COLS:
            month = key.startswith('m')
            k_ = int(key[1:]) if month else 0
            wrap = (lambda body: f'=IF({k_}>选月,"",{body})') if month else (lambda body: f'={body}')
            cl = lambda L: f'N({colx}{rr(("line", L))})'
            if kind == 'line':
                f = f'={pd_cell(ref, key)}'
            elif kind == 'tot':
                f = wrap(f'ROUND({"+".join(cl(L) for L in ref)},2)')
            elif kind == 'gp':
                f = wrap(f'ROUND(N({colx}{r_rev})-N({colx}{r_cost}),2)')
            elif kind == 'gm':
                f = wrap(f'IF(ABS(N({colx}{r_rev}))<0.005,"",N({colx}{r_gp})/N({colx}{r_rev}))')
            elif kind == 'op':
                f = wrap(f'ROUND(N({colx}{r_gp})-{cl(15)}-{cl(16)}-{cl(17)}-{cl(18)},2)')
            elif kind == 'pt':
                f = wrap(f'ROUND(N({colx}{r_op})+{cl(19)}-{cl(20)},2)')
            else:
                f = wrap(f'ROUND(N({colx}{r_pt})-{cl(21)},2)')
            (total if bold else plain)(ws, x, colx, f, PCT if kind == 'gm' else MONEY)
    last = x0 + len(PL_ROWS) - 1
    widths(ws, {'A': 44, 'B': 5, 'C': 15, 'D': 15})
    for k in range(1, 13):
        ws.column_dimensions[CL(4 + k)].width = 14
    ws.freeze_panes = 'C6'
    landscape(ws)
    ws.print_area = f'A1:{last_col}{last}'
    ROWS['pl'] = dict(rows=rows, x0=x0, last=last, cols=dict(PL_COLS))


# ===================================================================================== 资产负债表
def deferred(r, src, x, amt='amt_u', extra=''):
    """what still waits for its 项目确认日 at day x (deferred items dated by x, minus the ones recognised by x)"""
    S = getattr(r, src)
    return (f'(SUMIFS({S(amt)},{S("dfr")},1,{S("ok")},1{extra},{S("date_u")},"<="&{x})'
            f'-SUMIFS({S(amt)},{S("dfr")},1,{S("ok")},1{extra},{S("rd")},">0",{S("rd")},"<="&{x}))')


def bs_items(r, side_):
    """balance sheet lines at 止日 ('E') or 年初前 ('Y'): key -> formula body"""
    x = '止日' if side_ == 'E' else '年初前'
    la = 'la_e' if side_ == 'E' else 'la_y'
    lk = 'lk_e' if side_ == 'E' else 'lk_y'
    kb = 'khd_bal1' if side_ == 'E' else 'khd_balY'
    gb = 'gyd_bal1' if side_ == 'E' else 'gyd_balY'
    pos = 'hd_posE' if side_ == 'E' else 'hd_posY'
    pdc = 'ce' if side_ == 'E' else 'cy'
    dq = f'SUMIFS({r.zj("dq")},{r.zj("date_u")},"<="&{x})'
    tz_cost = f',{r.tz("lc")},">=8"'
    tz_rev = f',{r.tz("lc")},"<=7"'
    wip = (f'SUMIFS({pos},hd_typ,3)+{deferred(r, "pj", x)}+{deferred(r, "tz", x, "pa", tz_cost)}+{deferred(r, "zj", x, "pa")}'
           f'+SUMIFS({r.xa("pcu")},{r.xa("p_dfr")},1)-SUMIFS({r.xa("pcu")},{r.xa("p_dfr")},1,{r.xa("p_rd")},">0",{r.xa("p_rd")},"<="&{x})')
    adv = f'SUMIFS({pos},hd_typ,1)+{deferred(r, "sf", x)}+{deferred(r, "tz", x, "pa", tz_rev)}-SUMIFS({pos},hd_typ,2,{pos},"<0")'
    r0 = ROWS['pd']['r0']
    net = (f"(SUM('{PD}'!{PDc[pdc]}{r0}:{PDc[pdc]}{r0 + 6})-SUM('{PD}'!{PDc[pdc]}{r0 + 7}:{PDc[pdc]}{r0 + 17})"
           f'+{pd_cell(19, pdc)}-{pd_cell(20, pdc)}-{pd_cell(21, pdc)})')
    other = '(lk_ct=6)*(lk_ic<>23)*(lk_ic<>24)'
    return {
        'cash': (f'SUMPRODUCT(((la_typ=1)+(la_typ=3)+(la_typ=4)+(la_typ=5)+(la_typ=8)+(la_typ=0))*(la_name<>"")*{la})'
                 f'+SUMPRODUCT((la_typ=2)*({la}>0)*{la})'),
        'note': f'SUMPRODUCT((la_typ=6)*{la})',
        'ar': f'SUMIF({kb},">0")',
        'ca': f'SUMIFS({pos},hd_typ,2,{pos},">0")',
        'pre': f'-SUMIF({gb},"<0")',
        'oth_r': f'SUMPRODUCT({other}*({lk}>0)*{lk})+SUMPRODUCT((la_typ=7)*({la}>0)*{la})+MAX(0,{dq})',
        'dq_r': f'MAX(0,{dq})',
        'wip': wip,
        'ap': f'SUMIF({gb},">0")',
        'adv_c': f'-SUMIF({kb},"<0")',
        'adv': adv,
        'tc': f'SUMIFS({r.sf("tc_u")},{r.sf("date_u")},"<="&{x})-SUMIFS({r.zj("tp")},{r.zj("date_u")},"<="&{x})',
        'oth_p': (f'SUMPRODUCT({other}*({lk}<0)*(-{lk}))+SUMPRODUCT(((la_typ=2)+(la_typ=7))*({la}<0)*(-{la}))+MAX(0,-{dq})'),
        'dq_p': f'MAX(0,-{dq})',
        'loan': f'-SUMPRODUCT((lk_ct=6)*(lk_ic=23)*{lk})',
        'cap': f'-SUMPRODUCT((lk_ct=6)*(lk_ic=24)*{lk})',
        'net': net,
    }


def opening_equity(r):
    """开账倒算: what the books held on the opening day (assets − liabilities − 实收资本)"""
    return (f'SUM(la_open)+SUM(khd_open)-SUM(gyd_open)+SUM(lk_b0)-SUMIFS(hd_posO,hd_typ,1)+SUMIFS(hd_posO,hd_typ,2)'
            f'+SUMIFS(hd_posO,hd_typ,3)+SUMIFS({r.xa("pcu")},{r.xa("p_dfr")},1)')


BS_ROWS = [('资产', 'sec'), ('货币资金（银行、现金、微信、支付宝；私户是正数的）', 'cash'), ('应收票据（承兑汇票账户）', 'note'),
           ('应收账款（客户欠我们的）', 'ar'), ('已做未开单的维保费（按月确认了、还没到收费日的）', 'ca'), ('预付账款（先付给供应商的）', 'pre'),
           ('其他应收款（押金、借支、往来款、员工代收、待查）', 'oth_r'), ('　其中：待查（资金台帐分不了类、钱出去的）', 'dq_r'),
           ('存货（在建项目成本：没验收的项目已经花的）', 'wip'), ('资产合计', 'ta'),
           ('负债', 'sec'), ('应付账款（我们欠供应商的）', 'ap'), ('预收账款（客户先付的）', 'adv_c'),
           ('预收款（没验收的项目已到节点的钱、预收维保费）', 'adv'), ('应付维保提成', 'tc'),
           ('其他应付款（往来款、私户和员工代收垫的、待查）', 'oth_p'), ('　其中：待查（资金台帐分不了类、钱进来的）', 'dq_p'),
           ('短期借款', 'loan'), ('负债合计', 'tl'), ('所有者权益', 'sec'), ('实收资本', 'cap'), ('未分配利润', 're'),
           ('　其中：开账时（倒算）', 'open'), ('所有者权益合计', 'te'), ('负债和所有者权益合计', 'tle'),
           ('核对（资产－负债－所有者权益，应该是 0）', 'chk')]
BS_BOLD = ('ta', 'tl', 'te', 'tle', 'chk')


def build_bs(ws, r):
    last_col = 'C'
    title(ws, '="资产负债表 · "&公司名', last_col)
    note(ws, '期末＝截止日期，年初＝截止日那一年 1 月 1 日的前一天（开账晚就是开账那天）；内账口径。每一行都从录入本算：货币资金＝每个账户记到那一天的余额'
             '（承兑汇票账户算应收票据，私户、员工代收是负数的算其他应付）；应收、应付按每个客户、供应商分正负（负数＝预收、预付）；没验收的销售安装项目：'
             '已到节点的钱在「预收款」、已经花的成本在「存货（在建项目成本）」；维保费按月确认，跟到了收费日的差在「已做未开单的维保费」或「预收款」；'
             '往来款类别按报表项目（其他应收／应付、短期借款、实收资本）；资金台帐分不了类的钱在「待查」。'
             '未分配利润＝开账时倒算（开账那天的资产－负债－实收资本）＋开账以来的净利润（【利润表】）。最后一行核对要是 0。', last_col, height=124)
    period_line(ws, 3, last_col)
    ws['A3'].alignment = Alignment(wrap_text=True, vertical='center')      # the sheet is narrow: two lines
    ws.row_dimensions[3].height = 32
    ws.merge_cells('A4:C4')
    plain(ws, 4, 'A', '="期末："&TEXT(止日,"yyyy年m月d日")&"　　年初："&TEXT(年初前,"yyyy年m月d日")').font = F_PLAIN
    ws['A4'].border = Border()
    heads(ws, 5, 'A', ['项目', '期末余额', '年初余额'], height=30)
    E, Y = bs_items(r, 'E'), bs_items(r, 'Y')
    x0 = 6
    rows = {}
    for n, (label, key) in enumerate(BS_ROWS):
        rows.setdefault(key, x0 + n)
    for n, (label, key) in enumerate(BS_ROWS):
        x = x0 + n
        if key == 'sec':
            section(ws, x, label)
            continue
        bold = key in BS_BOLD
        (total if bold else plain)(ws, x, 'A', label)
        for colx, items in (('B', E), ('C', Y)):
            cc = lambda k: f'{colx}{rows[k]}'
            if key in items:
                f = f'=ROUND({items[key]},2)'
            elif key == 'ta':
                f = f'=ROUND({"+".join(cc(k) for k in ("cash", "note", "ar", "ca", "pre", "oth_r", "wip"))},2)'
            elif key == 'tl':
                f = f'=ROUND({"+".join(cc(k) for k in ("ap", "adv_c", "adv", "tc", "oth_p", "loan"))},2)'
            elif key == 'open':
                f = f'=ROUND({opening_equity(r)},2)'
            elif key == 're':
                f = f'=ROUND({cc("open")}+{items["net"]},2)'
            elif key == 'te':
                f = f'=ROUND({cc("cap")}+{cc("re")},2)'
            elif key == 'tle':
                f = f'=ROUND({cc("tl")}+{cc("te")},2)'
            else:
                f = f'=ROUND({cc("ta")}-{cc("tl")}-{cc("te")},2)'
            (total if bold else plain)(ws, x, colx, f, MONEY)
    last = x0 + len(BS_ROWS) - 1
    cf_bad(ws, f'B{rows["chk"]}:C{rows["chk"]}', f'ABS(B{rows["chk"]})>0.005')
    widths(ws, {'A': 54, 'B': 18, 'C': 18})
    ws.freeze_panes = 'B6'
    ws.print_area = f'A1:{last_col}{last}'
    ROWS['bs'] = dict(rows=rows, last=last)


# ===================================================================================== 项目损益
XM_S = [('A', '序号', 5, INT, None), ('B', '项目名称', 22, None, 'name'), ('C', '客户', 14, None, 'party'), ('D', '合同数', 6, INT, 'nct'),
        ('E', '合同类型', 12, None, 'xtypes'), ('F', '合同额\n（结算额）', 14, MONEY, 'total'), ('G', '状态', 9, None, 'stat'),
        ('H', '本期收入', 14, MONEY, 'rev_p'), ('I', '本期成本', 14, MONEY, 'cost_p'), ('J', '本期毛利', 14, MONEY, 'gp_p'),
        ('K', '本期挂这个项目\n的期间费用', 14, MONEY, 'exp_p'), ('L', '本期\n项目利润', 14, MONEY, 'net_p'),
        ('M', '累计收入\n（开账以来）', 14, MONEY, 'rev_c'), ('N', '累计成本', 14, MONEY, 'cost_c'), ('O', '累计毛利', 14, MONEY, 'gp_c'),
        ('P', '毛利率', 8, PCT, 'gm'), ('Q', '在建成本\n（没验收）', 14, MONEY, 'wip'), ('R', '预收\n（没验收）', 14, MONEY, 'adv'),
        ('S', '预计毛利', 14, MONEY, 'est'), ('T', '已收', 14, MONEY, 'got'), ('U', '未收', 14, MONEY, 'due'),
        ('V', '已付', 14, MONEY, 'paid'), ('W', '未付', 14, MONEY, 'upaid')]
XM_W = [('A', '序号', None, INT, None), ('B', '合同号', None, None, 'name'), ('C', '客户', None, None, 'party'), ('D', '维保人', None, None, 'wr'),
        ('E', '台数', None, INT, 'units'), ('F', '合同额', None, MONEY, 'total'), ('G', '状态', None, None, 'stat'),
        ('H', '本期收入', None, MONEY, 'rev_p'), ('I', '本期成本', None, MONEY, 'cost_p'), ('J', '本期毛利', None, MONEY, 'gp_p'),
        ('K', '本期挂这个合同\n的期间费用', None, MONEY, 'exp_p'), ('L', '本期\n项目利润', None, MONEY, 'net_p'),
        ('M', '累计收入\n（开账以来）', None, MONEY, 'rev_c'), ('N', '累计成本', None, MONEY, 'cost_c'), ('O', '累计毛利', None, MONEY, 'gp_c'),
        ('P', '毛利率', None, PCT, 'gm'), ('Q', '已收', None, MONEY, 'got'), ('R', '未收', None, MONEY, 'due'),
        ('S', '已付', None, MONEY, 'paid'), ('T', '未付', None, MONEY, 'upaid')]


def _xm_cols(spec, offset):
    out = []
    for colx, h, w, fm, key in spec:
        fn = (lambda i, x: str(x)) if key is None else (lambda i, x, k=key: f'INDEX(xd_{k},{offset}{i})')
        out.append((colx, h, w, fm, fn))
    return out


def build_xm(ws, r):
    last_col = 'W'
    title(ws, '项目损益（销售安装按项目、维保按合同；期间在【首页】改）', last_col)
    note(ws, '① 销售安装：项目名称一样的设备、安装合同合在一起算一个项目；挂在这个项目上的：采购合同（关联合同号）、配件单（用在哪个合同）、'
             '收费单和调整（关联合同号）、资金台帐的费用（关联单号填合同号）、开账前已发生成本。收入、成本按利润表的规则（整个项目都有收入确认日期那天才算）；'
             '没验收的看「在建成本」「预收」；预计毛利＝合同额＋挂合同的收费单、调整－已签采购合同的结算额和调整－配件单－项目费用－开账前已发生成本'
             '（不管验收没有）。期间费用＝资金台帐挂了这个合同、报表项目不是营业成本的费用（还是算在利润表那一行）；项目利润＝毛利－期间费用。'
             '② 维保合同：维保费按月确认、挂合同的收费单、检验检测费和调整；成本是挂合同的配件单、采购合同、检验检测费、营业成本类费用、收费单的提成。'
             '③ 没挂合同的，按利润表的行。①＋②＋③ 的本期毛利＝【利润表】本期毛利（最下面核对）。', last_col, height=78)
    period_line(ws, 3, last_col)
    sec = {}
    top = 5
    section(ws, top, '① 销售安装项目（截止日以前签了合同的）')
    last1 = listing(ws, top + 1, N_XA, 'xd_k_s', _xm_cols(XM_S, ''), 'Y', height=44, skip=1)
    tr1 = top + 2
    total(ws, tr1, 'A')
    total(ws, tr1, 'B', '合计')
    for colx, _, _, fm, key in XM_S[2:]:
        if fm == MONEY:
            total(ws, tr1, colx, f'=SUMIFS(xd_{key},xd_typ,1)', MONEY)
        else:
            total(ws, tr1, colx)
    sec['s'] = dict(top=top, tot=tr1, list0=tr1 + 1, last=last1)
    top = last1 + 2
    section(ws, top, '② 维保合同（还在执行、或者本期有收入成本的）')
    last2 = listing(ws, top + 1, N_WB, 'xd_k_w', _xm_cols(XM_W, f'{N_XA}+'), 'Z', height=44, skip=1)
    tr2 = top + 2
    total(ws, tr2, 'A')
    total(ws, tr2, 'B', '合计')
    for colx, _, _, fm, key in XM_W[2:]:
        if key == 'units':
            total(ws, tr2, colx, '=SUMIFS(xd_units,xd_typ,2,xd_act,1)', INT)
        elif fm == MONEY:
            total(ws, tr2, colx, f'=SUMIFS(xd_{key},xd_typ,2)', MONEY)
        else:
            total(ws, tr2, colx)
    sec['w'] = dict(top=top, tot=tr2, list0=tr2 + 1, last=last2)
    top = last2 + 2
    section(ws, top, '③ 没挂合同的（本期，按利润表的行）')
    heads(ws, top + 1, 'A', ['行', '项目'], height=24)
    ws.merge_cells(f'B{top + 1}:G{top + 1}')
    heads(ws, top + 1, 'H', ['收入', '成本', '毛利'], height=24)
    rows3 = {}
    x = top + 2
    for L in REV_LINES + COST_LINES:
        plain(ws, x, 'A', L, INT)
        ws.merge_cells(f'B{x}:G{x}')
        plain(ws, x, 'B', PL_NAME[L])
        plain(ws, x, 'H' if L <= 7 else 'I', f'={pd_cell(L, "p0")}', MONEY)
        rows3[L] = x
        x += 1
    t3 = x
    total(ws, t3, 'A')
    ws.merge_cells(f'B{t3}:G{t3}')
    total(ws, t3, 'B', '合计')
    total(ws, t3, 'H', f'=ROUND(SUM(H{top + 2}:H{t3 - 1}),2)', MONEY)
    total(ws, t3, 'I', f'=ROUND(SUM(I{top + 2}:I{t3 - 1}),2)', MONEY)
    total(ws, t3, 'J', f'=ROUND(H{t3}-I{t3},2)', MONEY)
    chk = t3 + 2
    ws.merge_cells(f'A{chk}:I{chk}')
    plain(ws, chk, 'A', '核对：①＋②＋③ 的本期毛利－【利润表】本期毛利（应该是 0）').font = F_TOTAL
    gp_pl = f"'{PLS}'!C{ROWS['pl']['rows'][('gp', None)]}"
    total(ws, chk, 'J', f'=ROUND(J{sec["s"]["tot"]}+J{sec["w"]["tot"]}+J{t3}-{gp_pl},2)', MONEY)
    cf_bad(ws, f'J{chk}', f'ABS(J{chk})>0.005')
    sec['n'] = dict(top=top, rows=rows3, tot=t3, chk=chk)
    ROWS['xm'] = sec
    w_top, n_top = sec['w']['top'], sec['n']['top']
    plain(ws, 4, 'A', f'=HYPERLINK("#\'{ws.title}\'!A{w_top}","→ 跳到 ② 维保合同（第 {w_top} 行）")').font = F_LINK
    plain(ws, 4, 'H', f'=HYPERLINK("#\'{ws.title}\'!A{n_top}","→ 跳到 ③ 没挂合同的、核对（第 {n_top} 行）")').font = F_LINK
    ws.freeze_panes = 'C5'
    landscape(ws)
    ws.print_area = f'A1:{last_col}{chk}'


# ===================================================================================== 项目明细
XDT_SUMM = [('本期收入', 'rev_p'), ('本期成本', 'cost_p'), ('本期毛利', 'gp_p'), ('本期期间费用', 'exp_p'), ('本期项目利润', 'net_p'),
            ('累计收入', 'rev_c'), ('累计成本', 'cost_c'), ('累计毛利', 'gp_c'), ('在建成本', 'wip'), ('预收（没验收）', 'adv'),
            ('预计毛利', 'est'), ('已收', 'got'), ('未收', 'due'), ('已付', 'paid'), ('未付', 'upaid')]
XDT_N = dict(s=10, c=20, sf=30, pj=40, tz=20, zj=150) if not SMALL else dict(s=5, c=8, sf=10, pj=10, tz=6, zj=40)


def build_xdt(ws, r):
    last_col = 'I'
    title(ws, '项目明细（选一个销售安装项目：合同、单据、资金台帐、收入成本）', last_col)
    note(ws, '黄格选项目名称（下拉；空着＝【项目损益】第一个）。列出这个项目的销售合同、采购合同、收费单、配件单、调整、资金台帐（收款、付款、费用，'
             '关联单号填了这个项目的合同号的），下面的小结跟【项目损益】那一行一样（期间在【首页】改）。', last_col, height=36)
    period_line(ws, 3, last_col)
    plain(ws, 4, 'A', '项目名称').font = F_TOTAL
    selector(ws, 4, 'B', None, 'L_项目')
    ws.merge_cells('B4:D4')
    sel = f"TRIM('{ws.title}'!$B$4&\"\")"
    names_rng = f"'{XD}'!${XDc['name']}${D0}:${XDc['name']}${D0 + N_XA - 1}"
    hidden_names(ws, [('明细槽', f'=IF({sel}="",IFERROR(MATCH(1,xd_k_s,0),0),IFERROR(MATCH({esc_local(sel)},{names_rng},0),0))', INT)],
                 'X', 'Y')
    s = '明细槽'
    X = lambda key: f'IF({s}=0,"",INDEX(xd_{key},{s}))'
    hdr = [('项目名称', X('name'), None), ('客户', X('party'), None), ('合同类型', X('xtypes'), None),
           ('合同额（结算额）', X('total'), MONEY), ('状态', X('stat'), None),
           ('项目确认日', f'IF({s}=0,"",IF(INDEX(xd_pc,{s})=0,"还没确认",INDEX(xd_pc,{s})))', DATE)]
    for k, (lab, f, fm) in enumerate(hdr):
        rr = 6 + k // 3
        cc = 1 + (k % 3) * 3
        plain(ws, rr, CL(cc), lab).font = F_TOTAL
        ws.merge_cells(start_row=rr, start_column=cc + 1, end_row=rr, end_column=cc + 2)
        plain(ws, rr, CL(cc + 1), f'={f}', fm)
    tops = {}
    top = 9

    def block(tag, label, n, cols, nxt, hid, src_idx):
        nonlocal top
        section(ws, top, label)
        heads(ws, top + 1, 'A', [c_[0] for c_ in cols], height=30)
        for x_ in range(1, n + 1):
            rr = top + 1 + x_
            prev = '0' if x_ == 1 else f'{hid}{rr - 1}'
            helper(ws, rr, hid, f'=IF({s}=0,0,IF(AND({x_}>1,{prev}=0),0,{nxt(prev)}))', INT)
            i = f'${hid}{rr}'
            for k_, (_, fn, fm) in enumerate(cols):
                plain(ws, rr, CL(1 + k_), f'=IF({i}=0,"",{fn(src_idx(i))})', fm).border = Border()
        lined(ws, f'A{top + 2}:{CL(len(cols))}{top + 1 + n}', f'${hid}{top + 2}>0')
        ws.column_dimensions[hid].hidden = True
        tops[tag] = dict(top=top, list0=top + 2, n=n, hid=hid)
        top = top + 2 + n + 1

    H = lambda key: (lambda j: f'INDEX(hd_{key},{j})')
    ent = lambda i: f'({i}-{R0 - 1})'
    E_ = lambda S, key: (lambda j: f'INDEX({S(key)},{j})')
    T_ = lambda S, key: (lambda j: f'INDEX({S(key)},{j})&""')
    rd_txt = lambda S: (lambda j: f'IF(INDEX({S("rd")},{j})=0,"还没确认",INDEX({S("rd")},{j}))')
    block('s', '① 销售合同', XDT_N['s'], [('类型', H('xtype'), None), ('合同号', H('no'), None), ('签订日期', H('sdate'), DATE),
                                     ('合同额（结算额）', H('total'), MONEY), ('应收（已到节点）', H('b1'), MONEY), ('已收', H('r1'), MONEY),
                                     ('未收', H('bal1'), MONEY), ('已开票', H('inv1'), MONEY), ('状态', H('state'), None)],
          lambda prev: chain(prev, 'hd_gi', f'hd_slot,{s},hd_typ,1'), 'L', lambda i: i)
    block('c', '② 采购合同', XDT_N['c'], [('供应商', H('party'), None), ('合同号', H('no'), None), ('签订日期', H('sdate'), DATE),
                                     ('结算额', H('total'), MONEY), ('应付（已到节点）', H('b1'), MONEY), ('已付', H('r1'), MONEY),
                                     ('未付', H('bal1'), MONEY), ('已收票', H('inv1'), MONEY), ('状态', H('state'), None)],
          lambda prev: chain(prev, 'hd_gi', f'hd_slot,{s},hd_typ,3'), 'M', lambda i: i)
    block('sf', '③ 收费单（挂在这个项目的合同上）', XDT_N['sf'],
          [('日期', E_(r.sf, 'date_u'), DATE), ('单号', T_(r.sf, 'no'), None), ('客户', T_(r.sf, 'cus'), None), ('内容', T_(r.sf, 'item'), None),
           ('金额', E_(r.sf, 'amt_u'), MONEY), ('确认日', rd_txt(r.sf), DATE)],
          lambda prev: chain(prev, r.sf('rn'), f'{r.sf("slot")},{s}'), 'N', ent)
    block('pj', '④ 配件单（用在这个项目的）', XDT_N['pj'],
          [('日期', E_(r.pj, 'date_u'), DATE), ('单号', T_(r.pj, 'no'), None), ('供应商', T_(r.pj, 'sup'), None),
           ('配件', T_(r.pj, 'item'), None), ('金额', E_(r.pj, 'amt_u'), MONEY), ('确认日', rd_txt(r.pj), DATE)],
          lambda prev: chain(prev, r.pj('rn'), f'{r.pj("slot")},{s}'), 'O', ent)
    block('tz', '⑤ 应收应付调整', XDT_N['tz'],
          [('日期', E_(r.tz, 'date_u'), DATE), ('应收／应付', T_(r.tz, 'side'), None), ('单位', T_(r.tz, 'party'), None),
           ('类型', T_(r.tz, 'kind'), None), ('金额', E_(r.tz, 'amt_u'), MONEY), ('确认日', rd_txt(r.tz), DATE)],
          lambda prev: chain(prev, r.tz('rn'), f'{r.tz("slot")},{s}'), 'P', ent)
    z = r.zj
    block('zj', '⑥ 资金台帐（收款、付款、费用）', XDT_N['zj'],
          [('日期', E_(z, 'date_u'), DATE), ('账户', lambda j: f'INDEX(la_name,MAX(1,INDEX({z("acct_i")},{j})))', None),
           ('摘要', T_(z, 'memo'), None), ('收入', lambda j: f'MAX(0,INDEX({z("net")},{j}))', MONEY),
           ('支出', lambda j: f'MAX(0,-INDEX({z("net")},{j}))', MONEY), ('收支类别', T_(z, 'cat'), None),
           ('客户／供应商', lambda j: f'INDEX({z("cus")},{j})&""&INDEX({z("sup")},{j})', None), ('经手人', T_(z, 'hand'), None)],
          lambda prev: chain(prev, z('rn'), f'{z("slot")},{s}'), 'Q', ent)
    section(ws, top, '⑦ 小结（本期＝首页起止日期，累计＝开账到截止日；跟【项目损益】一样）')
    for k, (lab, key) in enumerate(XDT_SUMM):
        rr = top + 1 + k // 3
        cc = 1 + (k % 3) * 3
        plain(ws, rr, CL(cc), lab).font = F_TOTAL
        ws.merge_cells(start_row=rr, start_column=cc + 1, end_row=rr, end_column=cc + 2)
        plain(ws, rr, CL(cc + 1), f'={X(key)}', MONEY)
    tops['summ'] = dict(top=top, list0=top + 1)
    plain(ws, 5, 'A', f'=HYPERLINK("#\'{ws.title}\'!A{top}","→ 跳到 ⑦ 小结（第 {top} 行）")').font = F_LINK
    end = top + 1 + (len(XDT_SUMM) + 2) // 3
    ROWS['xdt'] = tops
    widths(ws, {'A': 14, 'B': 16, 'C': 16, 'D': 16, 'E': 16, 'F': 15, 'G': 15, 'H': 14, 'I': 12})
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:{last_col}{end}'


# ===================================================================================== 合同对账单
N_DZC, N_DZB, N_DZR = (20, 12, 80) if SMALL else (100, 60, 400)
DZH = dict(cg='AA', r='AB', sfl='AC', evp='AD', rel='AE', cum='AF',          # candidates: all contracts of the party signed by 对账止
           sp='AH', sg='AI', na='AJ', nb='AK', n='AL', scum='AM',             # the ones shown
           blk='AO', off='AP', ea='AQ', eb='AR', it1='AS', it2='AT')         # statement rows
DZ_HEAD = ['合同底稿行', '已收付', '挂合同单据', '期间事件', '要列', '累计', '候选位', '列的合同行', '甲事件数', '乙事件数', '行数', '累计行',
           '第几块', '块内第几行', '甲事件行', '乙事件行', '单据行1', '单据行2']


def build_dz(ws, r):
    last_col = 'K'
    t = ws.title
    title(ws, '="合同对账单 · "&公司名&"（她的「合同单位明细 与客户」「与厂家」）"', last_col)
    note(ws, '黄格选单位（客户或供应商，下拉）和起止日期（空着＝首页的）。列这段期间签的合同、以前签的还没收（付）清的、这段期间有开票收款的合同；'
             '每份合同一块：签订日期、合同号和内容、合同金额（结算额），右边并排列这份合同到截止日期的每一张发票（发票「对应合同／单号」填了这个合同号的）'
             '和每一笔收款（资金台帐「关联单号」填了这个合同号的），收款方式按收款账户的类型（公户＝转账、承兑汇票、现金、微信、支付宝、私户）；'
             '余额＝合同金额＋挂合同的收费单（配件单）－已收（已付）。供应商：每份采购合同一块，付款和收到的发票（进项发票的开票日期）并排。'
             '最后一块是这段期间没挂合同的收费单（配件单）、检验检测费、收付款和发票。', last_col, height=64)
    plain(ws, 3, 'A', '单位').font = F_TOTAL
    selector(ws, 3, 'B', None, 'L_对账单位')
    ws.merge_cells('B3:D3')
    plain(ws, 3, 'E', '起始日期').font = F_TOTAL
    selector(ws, 3, 'F', DATE_CN)
    plain(ws, 3, 'G', '截止日期').font = F_TOTAL
    selector(ws, 3, 'H', DATE_CN)
    sel = f"TRIM('{t}'!$B$3&\"\")"
    hidden_names(ws, [('对账位', f'=IF({sel}="",IFERROR(MATCH(1,lp_k,0),0),IFERROR(MATCH({esc_local(sel)},lp_name,0),0))', INT),
                      ('对账方', '=IF(对账位=0,0,INDEX(lp_side,对账位))', INT),
                      ('对账序', '=IF(对账位=0,0,INDEX(lp_pi,对账位))', INT),
                      ('对账起', f"=IF(ISNUMBER('{t}'!$F$3),INT('{t}'!$F$3),起日)", DATE),
                      ('对账止', f"=IF(ISNUMBER('{t}'!$H$3),INT('{t}'!$H$3),止日)", DATE)], 'X', 'Y')
    side, pi = '对账方', '对账序'
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', '=IF(对账位=0,"（在黄格选客户或供应商）",IF(对账方=1,"客户：","供应商：")&INDEX(lp_name,对账位)&"　　期间："'
                      '&TEXT(对账起,"yyyy年m月d日")&" 至 "&TEXT(对账止,"yyyy年m月d日"))').font = F_SECTION
    ws['A4'].border = Border()
    xx, jx, zj, sf, pj, jy = r.xx, r.jx, r.zj, r.sf, r.pj, r.jy
    h0 = 8
    C0 = h0 + 1
    rng_ = lambda col_, n: f'${col_}${C0}:${col_}${C0 + n - 1}'
    for k_, h_ in zip(DZH.values(), DZ_HEAD):
        helper(ws, h0, k_, h_)
    upto = lambda col_: le(col_, '对账止')
    inper = lambda col_: between(col_, '对账起', '对账止')
    # ---- candidates
    for k in range(1, N_DZC + 1):
        rr = C0 + k - 1
        prev = '0' if k == 1 else f'{DZH["cg"]}{rr - 1}'
        crit = f'hd_pi,{pi},hd_side,{side},hd_ok,1,{le("hd_sdate", "对账止")}'
        helper(ws, rr, DZH['cg'], f'=IF(OR({pi}=0,AND({k}>1,{prev}=0)),0,{chain(prev, "hd_gi", crit)})', INT)
        g = f'{DZH["cg"]}{rr}'
        helper(ws, rr, DZH['r'], (f'=IF({g}=0,0,IF({side}=1,SUMIFS({zj("recv")},{zj("islot")},{g},{upto(zj("date_u"))}),'
                                   f'SUMIFS({zj("paid")},{zj("islot")},{g},{upto(zj("date_u"))})))'), MONEY)
        helper(ws, rr, DZH['sfl'], (f'=IF({g}=0,0,IF({side}=1,SUMIFS({sf("amt_u")},{sf("cslot")},{g},{sf("ok")},1,{upto(sf("date_u"))}),'
                                     f'SUMIFS({pj("amt_u")},{pj("cslot")},{g},{pj("ok")},1,{upto(pj("date_u"))})))'), MONEY)
        helper(ws, rr, DZH['evp'], (f'=IF({g}=0,0,IF({side}=1,COUNTIFS({xx("islot")},{g},{xx("use")},1,{inper(xx("date_u"))})'
                                     f'+COUNTIFS({zj("islot")},{g},{zj("recv")},"<>0",{inper(zj("date_u"))}),'
                                     f'COUNTIFS({zj("islot")},{g},{zj("paid")},"<>0",{inper(zj("date_u"))})'
                                     f'+COUNTIFS({jx("islot")},{g},{jx("use")},1,{inper(jx("date_u"))})))'), INT)
        helper(ws, rr, DZH['rel'], (f'=IF({g}=0,0,IF(OR(INDEX(hd_sdate,{g})>=对账起,ABS(INDEX(hd_total,{g})+{DZH["sfl"]}{rr}-{DZH["r"]}{rr})>0.005,'
                                     f'{DZH["evp"]}{rr}>0),1,0))'), INT)
        helper(ws, rr, DZH['cum'], f'={"0" if k == 1 else DZH["cum"] + str(rr - 1)}+{DZH["rel"]}{rr}', INT)
    # ---- shown contracts
    for k in range(1, N_DZB + 1):
        rr = C0 + k - 1
        helper(ws, rr, DZH['sp'], f'=IFERROR(MATCH({k},{rng_(DZH["cum"], N_DZC)},0),0)', INT)
        p_ = f'{DZH["sp"]}{rr}'
        helper(ws, rr, DZH['sg'], f'=IF({p_}=0,0,INDEX({rng_(DZH["cg"], N_DZC)},{p_}))', INT)
        g = f'{DZH["sg"]}{rr}'
        na = (f'IF({side}=1,COUNTIFS({xx("islot")},{g},{xx("use")},1,{upto(xx("date_u"))}),'
              f'COUNTIFS({zj("islot")},{g},{zj("paid")},"<>0",{upto(zj("date_u"))}))')
        nb = (f'IF({side}=1,COUNTIFS({zj("islot")},{g},{zj("recv")},"<>0",{upto(zj("date_u"))}),'
              f'COUNTIFS({jx("islot")},{g},{jx("use")},1,{upto(jx("date_u"))}))')
        helper(ws, rr, DZH['na'], f'=IF({g}=0,0,{na})', INT)
        helper(ws, rr, DZH['nb'], f'=IF({g}=0,0,{nb})', INT)
        helper(ws, rr, DZH['n'], f'=IF({g}=0,0,MAX(1,{DZH["na"]}{rr},{DZH["nb"]}{rr}))', INT)
        helper(ws, rr, DZH['scum'], f'={"0" if k == 1 else DZH["scum"] + str(rr - 1)}+{DZH["n"]}{rr}', INT)
    # ---- 没挂合同的: counts
    it1 = (f'IF({side}=1,COUNTIFS({sf("cus_i")},{pi},{sf("lt")},0,{sf("ok")},1,{inper(sf("date_u"))}),'
           f'COUNTIFS({pj("sup_i")},{pi},{pj("lt")},0,{pj("ok")},1,{inper(pj("date_u"))}))')
    it2 = (f'IF({side}=1,COUNTIFS({jy("cus_i")},{pi},{jy("ok")},1,{inper(jy("date_u"))}),'
           f'COUNTIFS({jy("sup_i")},{pi},{jy("ok")},1,{inper(jy("date_u"))}))')
    ua = (f'IF({side}=1,COUNTIFS({xx("party_i")},{pi},{xx("islot")},0,{xx("use")},1,{inper(xx("date_u"))}),'
          f'COUNTIFS({zj("sup_i")},{pi},{zj("islot")},0,{zj("paid")},"<>0",{inper(zj("date_u"))}))')
    ub = (f'IF({side}=1,COUNTIFS({zj("cus_i")},{pi},{zj("islot")},0,{zj("recv")},"<>0",{inper(zj("date_u"))}),'
          f'COUNTIFS({jx("party_i")},{pi},{jx("islot")},0,{jx("use")},1,{inper(jx("date_u"))}))')
    scum = rng_(DZH['scum'], N_DZB)
    hidden_names(ws, [('对账合同行', f'=IF({pi}=0,0,INDEX({scum},{N_DZB}))', INT),
                      ('对账单据1', f'=IF({pi}=0,0,{it1})', INT), ('对账单据2', f'=IF({pi}=0,0,{it2})', INT),
                      ('对账甲', f'=IF({pi}=0,0,{ua})', INT), ('对账乙', f'=IF({pi}=0,0,{ub})', INT),
                      ('对账散行', '=MAX(对账单据1+对账单据2,对账甲,对账乙)', INT),
                      ('对账末行', '=对账合同行+IF(对账散行>0,对账散行+1,0)', INT)], 'X', 'Y', row0=10)
    heads(ws, h0, 'A', ['序号', '签订日期', '合同号／合同内容', '合同金额', '=IF(对账方=2,"付款日期","开票日期")',
                        '=IF(对账方=2,"付款金额","开票金额")', '=IF(对账方=2,"收到发票日期","收款日期")',
                        '=IF(对账方=2,"收到发票金额","收款金额")', '=IF(对账方=2,"付款方式","收款方式")',
                        '=IF(对账方=2,"合同余额（还没付）","余额（还没收）")', '备  注'], height=36)
    _dz_rows(ws, r, h0)
    x_last = h0 + N_DZR + 1
    H = DZH
    cf_rng = f'A{h0 + 1}:K{x_last}'
    # the specific rule first: LibreOffice applies only the first rule that matches
    ws.conditional_formatting.add(cf_rng, FormulaRule(formula=[f'OR(AND(${H["blk"]}{h0 + 1}=-1,${H["off"]}{h0 + 1}=1),${H["blk"]}{h0 + 1}=-2)'],
                                                      fill=FILL_TOTAL, font=F_TOTAL, border=BORDER))
    lined(ws, cf_rng, f'${H["blk"]}{h0 + 1}<>0')
    summ = [('合同（份）', f'=COUNTIFS(${H["blk"]}${h0 + 1}:${H["blk"]}${x_last},">0",${H["off"]}${h0 + 1}:${H["off"]}${x_last},1)', INT),
            ('="合同金额"&IF(对账散行>0,"＋没挂合同的单据","")', f'=IF({pi}=0,0,INDEX($D${h0 + 1}:$D${x_last},对账末行+1))', MONEY),
            ('=IF(对账方=2,"已付款","已开票")', f'=IF({pi}=0,0,INDEX($F${h0 + 1}:$F${x_last},对账末行+1))', MONEY),
            ('=IF(对账方=2,"已收到发票","已收款")', f'=IF({pi}=0,0,INDEX($H${h0 + 1}:$H${x_last},对账末行+1))', MONEY),
            ('="余额合计（按合同，还没"&IF(对账方=2,"付","收")&"的）"', f'=IF({pi}=0,0,INDEX($J${h0 + 1}:$J${x_last},对账末行+1))', MONEY)]
    for k, (lab, f, fm) in enumerate(summ):
        rr = 5 + k // 3
        cc = 1 + (k % 3) * 4
        plain(ws, rr, CL(cc), lab).font = F_TOTAL
        ws.merge_cells(start_row=rr, start_column=cc, end_row=rr, end_column=cc + 1)
        plain(ws, rr, CL(cc + 2), f, fm)
    for c_ in DZH.values():
        ws.column_dimensions[c_].hidden = True
    widths(ws, {'A': 7, 'B': 14, 'C': 36, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 10, 'J': 16, 'K': 30})
    ws.freeze_panes = f'A{h0 + 1}'
    landscape(ws)
    helper(ws, 2, 'Z', f'={h0}+IF({pi}=0,0,对账末行+1)', INT)
    ws.column_dimensions['Z'].hidden = True
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$K$1:$K${x_last},'{t}'!$Z$2)"
    ROWS['dz'] = dict(h0=h0, list0=h0 + 1, n=N_DZR, nb=N_DZB, nc=N_DZC)


def _dz_rows(ws, r, h0):
    xx, jx, zj, sf, pj, jy = r.xx, r.jx, r.zj, r.sf, r.pj, r.jy
    H = DZH
    C0 = h0 + 1
    side, pi = '对账方', '对账序'
    blkr = lambda col_, n: f'${H[col_]}${C0}:${H[col_]}${C0 + n - 1}'
    scum, sgr, spr = blkr('scum', N_DZB), blkr('sg', N_DZB), blkr('sp', N_DZB)
    nar, nbr = blkr('na', N_DZB), blkr('nb', N_DZB)
    rr_c = lambda col_: blkr(col_, N_DZC)
    upto = lambda col_: le(col_, '对账止')
    inper = lambda col_: between(col_, '对账起', '对账止')
    for tt in range(1, N_DZR + 2):
        rr = h0 + tt
        b, o = f'{H["blk"]}{rr}', f'{H["off"]}{rr}'
        helper(ws, rr, H['blk'], (f'=IF({pi}=0,0,IF({tt}<=对账合同行,COUNTIF({scum},"<"&{tt})+1,IF({tt}<=对账末行,-1,'
                                   f'IF({tt}=对账末行+1,-2,0))))'), INT)
        helper(ws, rr, H['off'], f'=IF({b}>0,{tt}-IF({b}=1,0,INDEX({scum},MAX(1,{b}-1))),IF({b}=-1,{tt}-对账合同行,0))', INT)
        g = f'INDEX({sgr},MAX(1,{b}))'
        prv = lambda col_, k: '0' if tt == 1 else f'IF({o}<={k},0,{H[col_]}{rr - 1})'
        pa_, pb_ = prv('ea', 1), prv('eb', 1)
        pu_, pv_ = prv('ea', 2), prv('eb', 2)
        p1 = prv('it1', 2)
        p2 = '0' if tt == 1 else f'IF({o}-1<=对账单据1+1,0,{H["it2"]}{rr - 1})'
        # contract block: 甲 = invoices (customer) / payments (supplier); 乙 = receipts (customer) / invoices received (supplier)
        ca1 = chain(pa_, xx('rn'), f'{xx("islot")},{g},{xx("use")},1,{upto(xx("date_u"))}')
        ca2 = chain(pa_, zj('rn'), f'{zj("islot")},{g},{zj("paid")},"<>0",{upto(zj("date_u"))}')
        cb1 = chain(pb_, zj('rn'), f'{zj("islot")},{g},{zj("recv")},"<>0",{upto(zj("date_u"))}')
        cb2 = chain(pb_, jx('rn'), f'{jx("islot")},{g},{jx("use")},1,{upto(jx("date_u"))}')
        # 没挂合同的 block: row off ≥ 2 is item off−1
        ua1 = chain(pu_, xx('rn'), f'{xx("party_i")},{pi},{xx("islot")},0,{xx("use")},1,{inper(xx("date_u"))}')
        ua2 = chain(pu_, zj('rn'), f'{zj("sup_i")},{pi},{zj("islot")},0,{zj("paid")},"<>0",{inper(zj("date_u"))}')
        ub1 = chain(pv_, zj('rn'), f'{zj("cus_i")},{pi},{zj("islot")},0,{zj("recv")},"<>0",{inper(zj("date_u"))}')
        ub2 = chain(pv_, jx('rn'), f'{jx("party_i")},{pi},{jx("islot")},0,{jx("use")},1,{inper(jx("date_u"))}')
        i1a = chain(p1, sf('rn'), f'{sf("cus_i")},{pi},{sf("lt")},0,{inper(sf("date_u"))}')
        i1b = chain(p1, pj('rn'), f'{pj("sup_i")},{pi},{pj("lt")},0,{inper(pj("date_u"))}')
        i2a = chain(p2, jy('rn'), f'{jy("cus_i")},{pi},{inper(jy("date_u"))}')
        i2b = chain(p2, jy('rn'), f'{jy("sup_i")},{pi},{inper(jy("date_u"))}')
        helper(ws, rr, H['ea'], (f'=IF({b}>0,IF({o}>INDEX({nar},{b}),0,IF({side}=1,{ca1},{ca2})),'
                                  f'IF(AND({b}=-1,{o}>=2,{o}-1<=对账甲),IF({side}=1,{ua1},{ua2}),0))'), INT)
        helper(ws, rr, H['eb'], (f'=IF({b}>0,IF({o}>INDEX({nbr},{b}),0,IF({side}=1,{cb1},{cb2})),'
                                  f'IF(AND({b}=-1,{o}>=2,{o}-1<=对账乙),IF({side}=1,{ub1},{ub2}),0))'), INT)
        helper(ws, rr, H['it1'], f'=IF(AND({b}=-1,{o}>=2,{o}-1<=对账单据1),IF({side}=1,{i1a},{i1b}),0)', INT)
        helper(ws, rr, H['it2'], f'=IF(AND({b}=-1,{o}-1>对账单据1,{o}-1<=对账单据1+对账单据2),IF({side}=1,{i2a},{i2b}),0)', INT)
        ea_, eb_ = f'{H["ea"]}{rr}', f'{H["eb"]}{rr}'
        j1, j2 = f'{H["it1"]}{rr}', f'{H["it2"]}{rr}'
        ia, ib = f'({ea_}-{R0 - 1})', f'({eb_}-{R0 - 1})'
        k1, k2 = f'({j1}-{R0 - 1})', f'({j2}-{R0 - 1})'
        hg = lambda key: f'INDEX(hd_{key},{g})'
        cand = f'INDEX({spr},MAX(1,{b}))'
        sfl = f'INDEX({rr_c("sfl")},MAX(1,{cand}))'
        recd = f'INDEX({rr_c("r")},MAX(1,{cand}))'
        typ = hg('typ')
        ci = f'MAX(1,MIN({N_CA},{g}-{N_XA + N_WB}))'
        chg = f'IF({typ}=1,N(INDEX({r.xa("chg")},MAX(1,MIN({N_XA},{g})))),IF({typ}=3,N(INDEX({r.ca("chg")},{ci})),0))'
        pv = lambda j: f'N(INDEX({r.ca(f"p{j}")},{ci}))'
        pct_txt = lambda j, nm_: f'IF({pv(j)}>0,TEXT(IF({pv(j)}>1,{pv(j)}/100,{pv(j)}),"0%")&"{nm_}","")'
        nodes = '&'.join(pct_txt(j, nm_) for j, nm_ in ((1, '定金'), (2, '排产款'), (3, '货款'), (4, '验收款'), (5, '质保金')))
        remark = (f'{hg("state")}&IF({typ}=3,"；"&{nodes},"")&IF(ABS({chg})>0.005,"；含变更 "&TEXT({chg},"#,##0.00"),"")'
                  f'&IF(ABS({sfl})>0.005,"；含挂合同的"&IF({side}=1,"收费单 ","配件单 ")&TEXT({sfl},"#,##0.00"),"")')
        item_date = f'IF({j1}>0,IF({side}=1,INDEX({sf("date_u")},{k1}),INDEX({pj("date_u")},{k1})),INDEX({jy("date_u")},{k2}))'
        item_txt = (f'IF({j1}>0,IF({side}=1,"收费单 "&INDEX({sf("no")},{k1})&"　"&INDEX({sf("item")},{k1}),'
                    f'"配件单 "&INDEX({pj("no")},{k1})&"　"&INDEX({pj("item")},{k1})),'
                    f'"检验检测费 "&INDEX({jy("no")},{k2})&"　"&INDEX({jy("item")},{k2}))')
        item_amt = (f'IF({j1}>0,IF({side}=1,INDEX({sf("amt_u")},{k1}),INDEX({pj("amt_u")},{k1})),'
                    f'IF({side}=1,INDEX({jy("rec_u")},{k2}),INDEX({jy("pay_u")},{k2})))')
        first_c = f'AND({b}>0,{o}=1)'
        is_item = f'AND({b}=-1,{o}>=2,OR({j1}>0,{j2}>0))'
        sum_up = lambda colx: f'ROUND(SUM({colx}{h0 + 1}:{colx}{rr - 1}),2)' if tt > 1 else '0'
        atp_a, atp_b = f'INDEX({zj("atp")},{ia})', f'INDEX({zj("atp")},{ib})'
        content = (f'{hg("no")}&IF({typ}=1,"　"&{hg("xtype")}&IF({hg("proj")}="","","　"&{hg("proj")}),'
                   f'IF({typ}=2,"　维保"&IF({hg("proj")}="","","　"&{hg("proj")}),IF({hg("proj")}="","","　"&{hg("proj")})))')
        cells = {
            'A': (f'=IF({first_c},{b},IF({b}=-2,"合计",""))', INT),
            'B': (f'=IF({first_c},{hg("sdate")},IF({is_item},{item_date},""))', DATE),
            'C': (f'=IF({first_c},{content},IF(AND({b}=-1,{o}=1),"没挂合同的（"&TEXT(对账起,"yyyy-m-d")&" 至 "&TEXT(对账止,"yyyy-m-d")&"）",'
                  f'IF({is_item},{item_txt},"")))', None),
            'D': (f'=IF({first_c},{hg("total")},IF({is_item},{item_amt},IF({b}=-2,{sum_up("D")},"")))', MONEY),
            'E': (f'=IF({ea_}=0,"",IF({side}=1,INDEX({xx("date_u")},{ia}),INDEX({zj("date_u")},{ia})))', DATE),
            'F': (f'=IF({ea_}=0,IF({b}=-2,{sum_up("F")},""),IF({side}=1,INDEX({xx("total")},{ia}),INDEX({zj("paid")},{ia})))', MONEY),
            'G': (f'=IF({eb_}=0,"",IF({side}=1,INDEX({zj("date_u")},{ib}),INDEX({jx("date_u")},{ib})))', DATE),
            'H': (f'=IF({eb_}=0,IF({b}=-2,{sum_up("H")},""),IF({side}=1,INDEX({zj("recv")},{ib}),INDEX({jx("total")},{ib})))', MONEY),
            'I': (f'=IF({side}=1,IF({eb_}=0,"",{PAYWAY.format(atp_b)}),IF({ea_}=0,"",{PAYWAY.format(atp_a)}))', None),
            'J': (f'=IF({first_c},ROUND({hg("total")}+{sfl}-{recd},2),IF({b}=-2,{sum_up("J")},""))', MONEY),
            'K': (f'=IF({first_c},{remark},"")', None),
        }
        for colx, (f, fm) in cells.items():
            c_ = plain(ws, rr, colx, f, fm)
            c_.border = Border()
            if colx in ('C', 'K'):
                c_.alignment = A_WRAP


# ===================================================================================== 维保分户账
N_WF = 12 + N_WB


def build_wf(ws, r):
    last_col = 'L'
    t = ws.title
    title(ws, '="电梯维保合同分户账 · "&分户年&" 年度"', last_col)
    note(ws, '黄格填年份（空着＝截止日期那一年）：起始日期在这一年的维保合同，按起始月份分组。每个月一行「X 月合同」（份数、台数、维保金额小计），'
             '下面是那个月开始的每份维保合同：维保单位、维保人、电梯台数、维保金额（合同总额）、合同起止、最近一次开票日期和累计开票金额、最近一次收款日期和'
             '累计收款金额（都到首页截止日）、未收（到了收费日还没收的）。跟她的分户账一样。', last_col, height=48)
    period_line(ws, 3, last_col)
    plain(ws, 4, 'A', '年份').font = F_TOTAL
    selector(ws, 4, 'B', '0')
    hidden_names(ws, [('分户年', f"=IF(ISNUMBER('{t}'!$B$4),INT('{t}'!$B$4),选年)", INT)], 'X', 'Y')
    for k_, h_ in zip(('AA', 'AB', 'AC'), ['份数', '行数', '累计行']):
        helper(ws, 5, k_, h_)
    for m in range(1, 13):
        rr = 5 + m
        helper(ws, rr, 'AA', f'=COUNTIF(hd_wfm,{m})', INT)
        helper(ws, rr, 'AB', f'=IF(AA{rr}>0,AA{rr}+1,0)', INT)
        helper(ws, rr, 'AC', f'={"0" if m == 1 else "AC" + str(rr - 1)}+AB{rr}', INT)
    cum = '$AC$6:$AC$17'
    h0 = 6
    heads(ws, h0, 'A', ['序号', '维保单位名称', '维保人', '数量', '维保金额', '合同起止', '开票日期\n（最近一次）', '开票金额\n（累计）',
                        '收款日期\n（最近一次）', '收款金额\n（累计）', '未收', '备注'], height=36)
    tr_ = h0 + 1
    total(ws, tr_, 'A')
    total(ws, tr_, 'B', '="合计（"&SUM($AA$6:$AA$17)&" 份）"')
    total(ws, tr_, 'D', '=SUMIFS(hd_units,hd_wfm,">0")', INT)
    total(ws, tr_, 'E', '=SUMIFS(hd_total,hd_wfm,">0")', MONEY)
    for colx, key in (('H', 'inv1'), ('J', 'r1'), ('K', 'bal1')):
        total(ws, tr_, colx, f'=SUMIFS(hd_{key},hd_wfm,">0")', MONEY)
    for colx in 'CFGIL':
        total(ws, tr_, colx)
    hid = dict(m='AE', o='AF', g='AG')
    for k_, h_ in zip(hid.values(), ['月', '月内第几行', '底稿行']):
        helper(ws, tr_, k_, h_)
    for tt in range(1, N_WF + 1):
        rr = tr_ + tt
        m, o, g = f'{hid["m"]}{rr}', f'{hid["o"]}{rr}', f'{hid["g"]}{rr}'
        helper(ws, rr, hid['m'], f'=IF({tt}>INDEX({cum},12),0,COUNTIF({cum},"<"&{tt})+1)', INT)
        helper(ws, rr, hid['o'], f'=IF({m}=0,0,{tt}-IF({m}=1,0,INDEX({cum},MAX(1,{m}-1))))', INT)
        helper(ws, rr, hid['g'], f'=IF(OR({m}=0,{o}<2),0,IFERROR(MATCH({m}*10000+{o}-1,hd_wfk,0),0))', INT)
        hdr = f'AND({m}>0,{o}=1)'
        Hh = lambda key: f'INDEX(hd_{key},{g})'
        lastinv = f'_xlfn.MAXIFS({r.xx("date_u")},{r.xx("islot")},{g},{r.xx("use")},1,{r.xx("date_u")},"<="&止日)'
        lastrec = f'_xlfn.MAXIFS({r.zj("date_u")},{r.zj("islot")},{g},{r.zj("recv")},"<>0",{r.zj("date_u")},"<="&止日)'
        cells = {
            'A': (f'=IF({hdr},{m}&" 月 合 同",IF({g}=0,"",{o}-1))', None),
            'B': (f'=IF({g}=0,IF({hdr},INDEX($AA$6:$AA$17,{m})&" 份",""),{Hh("party")})', None),
            'C': (f'=IF({g}=0,"",{Hh("wr")})', None),
            'D': (f'=IF({hdr},SUMIFS(hd_units,hd_wfm,{m}),IF({g}=0,"",{Hh("units")}))', INT),
            'E': (f'=IF({hdr},SUMIFS(hd_total,hd_wfm,{m}),IF({g}=0,"",{Hh("total")}))', MONEY),
            'F': (f'=IF({g}=0,"",TEXT({Hh("S")},"yy.m.d")&"-"&TEXT(IF({Hh("end0")}>0,{Hh("end0")},{Hh("E")}),"yy.m.d"))', None),
            'G': (f'=IF({g}=0,"",IFERROR(1/(1/{lastinv}),""))', DATE),
            'H': (f'=IF({hdr},SUMIFS(hd_inv1,hd_wfm,{m}),IF({g}=0,"",{Hh("inv1")}))', MONEY),
            'I': (f'=IF({g}=0,"",IFERROR(1/(1/{lastrec}),""))', DATE),
            'J': (f'=IF({hdr},SUMIFS(hd_r1,hd_wfm,{m}),IF({g}=0,"",{Hh("r1")}))', MONEY),
            'K': (f'=IF({hdr},SUMIFS(hd_bal1,hd_wfm,{m}),IF({g}=0,"",{Hh("bal1")}))', MONEY),
            'L': (f'=IF({g}=0,"",{Hh("no")}&"　"&{Hh("state")})', None),
        }
        for colx, (f, fm) in cells.items():
            plain(ws, rr, colx, f, fm).border = Border()
    last = tr_ + N_WF
    rng_ = f'A{tr_ + 1}:L{last}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'AND(${hid["m"]}{tr_ + 1}>0,${hid["o"]}{tr_ + 1}=1)'], fill=FILL_TOTAL,
                                                    font=F_TOTAL, border=BORDER))
    lined(ws, rng_, f'${hid["m"]}{tr_ + 1}>0')
    for c_ in list(hid.values()) + ['AA', 'AB', 'AC']:
        ws.column_dimensions[c_].hidden = True
    widths(ws, {'A': 11, 'B': 26, 'C': 9, 'D': 7, 'E': 13, 'F': 18, 'G': 14, 'H': 13, 'I': 14, 'J': 13, 'K': 13, 'L': 24})
    ws.freeze_panes = f'A{tr_ + 1}'
    landscape(ws)
    fit(ws, 'Z', tr_, last, 'L', f'${hid["m"]}${tr_ + 1}:${hid["m"]}${last}')
    ROWS['wf'] = dict(h0=h0, tot=tr_, list0=tr_ + 1, n=N_WF)


# ===================================================================================== 维保人提成
N_TC = 60 if SMALL else 300


def build_tc(ws, r):
    last_col = 'N'
    t = ws.title
    title(ws, '维保人提成（收费单的利润×提成比例；期间在【首页】改）', last_col)
    note(ws, '① 每个人：本期他的收费单（收费单「维保人」填他的）开票金额、采购金额、减税费、利润、维保提成，本期资金台帐「付维保提成」（经手人填他的）付了多少，'
             '到截止日累计提成、累计已付、还没付的。② 黄格选一个人（空着＝第一个有数的），按她的「配件费用清单」列这段期间他的收费单：减税费按税费率放在'
             ' 15%、10% 那一栏（别的税率放 15% 那栏，备注写税率），收款日期＝资金台帐收这张单最近一次的日期（挂在合同上的看合同）。', last_col, height=48)
    period_line(ws, 3, last_col)
    plain(ws, 4, 'A', '姓名').font = F_TOTAL
    selector(ws, 4, 'B', None, 'L_人员本')
    ws.merge_cells('B4:C4')
    sel = f"TRIM('{t}'!$B$4&\"\")"
    hidden_names(ws, [('提成人', f'=IF({sel}="",IFERROR(MATCH(1,lr_k,0),0),IFERROR(MATCH({esc_local(sel)},lr_name,0),0))', INT)], 'X', 'Y')
    L_ = lambda key: (lambda i, x: f'INDEX(lr_{key},{i})')
    section(ws, 5, '① 每个人')
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '姓名', None, None, L_('name')), ('C', '本期开票金额', None, MONEY, L_('amt')),
            ('D', '采购金额', None, MONEY, L_('cost')), ('E', '减税费', None, MONEY, L_('tax')), ('F', '利润', None, MONEY, L_('profit')),
            ('G', '维保提成', None, MONEY, L_('tc')), ('H', '本期已付提成', None, MONEY, L_('paidp')),
            ('I', '累计提成\n（到截止日）', None, MONEY, L_('acc')), ('J', '累计已付', None, MONEY, L_('paid')), ('K', '还没付的提成', None, MONEY, L_('un'))]
    last1 = listing(ws, 6, N_RY, 'lr_k', cols, 'P', height=36, skip=1)
    tr1 = 7
    total(ws, tr1, 'A')
    total(ws, tr1, 'B', '合计')
    for colx, key in (('C', 'amt'), ('D', 'cost'), ('E', 'tax'), ('F', 'profit'), ('G', 'tc'), ('H', 'paidp'), ('I', 'acc'), ('J', 'paid'),
                      ('K', 'un')):
        total(ws, tr1, colx, f'=SUM(lr_{key})', MONEY)
    x = last1 + 1
    ws.merge_cells(f'A{x}:G{x}')
    plain(ws, x, 'A', '付维保提成没填经手人（或经手人不在人员表）的：本期已付／累计已付').font = F_PLAIN
    plain(ws, x, 'H', f'=SUMIFS({r.zj("tp")},{r.zj("hand_i")},0,{per(r.zj("date_u"))})', MONEY)
    plain(ws, x, 'J', f'=SUMIFS({r.zj("tp")},{r.zj("hand_i")},0,{r.zj("date_u")},"<="&止日)', MONEY)
    ROWS['tc1'] = dict(tot=tr1, list0=tr1 + 1, last=last1, extra=x)
    top = x + 2
    section(ws, top, '="② 配件费用清单（"&IF(提成人=0,"",INDEX(lr_name,提成人))&"，"&期间&"）"')
    heads(ws, top + 1, 'A', ['序号', '使用单位', '配件名称', '采购金额', '开票日期', '开票金额', '开票单位', '收款人', '收款日期', '减税费15%',
                             '减税费10%', '利润', '维保提成', '备  注'], height=30)
    tr2 = top + 2
    total(ws, tr2, 'A')
    total(ws, tr2, 'B', '合计')
    hid = 'Q'
    S = r.sf
    for x_ in range(1, N_TC + 1):
        rr = tr2 + x_
        prev = '0' if x_ == 1 else f'{hid}{rr - 1}'
        crit = f'{S("wr_i")},提成人,{S("ok")},1,{per(S("date_u"))}'
        helper(ws, rr, hid, f'=IF(提成人=0,0,IF(AND({x_}>1,{prev}=0),0,{chain(prev, S("rn"), crit)}))', INT)
        j = f'(${hid}{rr}-{R0 - 1})'
        g = lambda body: f'=IF(${hid}{rr}=0,"",{body})'
        tr_u = f'ROUND(INDEX({S("trate_u")},{j}),4)'
        cells = {
            'A': (g(str(x_)), INT), 'B': (g(f'INDEX({S("cus")},{j})&""'), None), 'C': (g(f'INDEX({S("item")},{j})&""'), None),
            'D': (g(f'IF(ISNUMBER(INDEX({S("cost")},{j})),INDEX({S("cost")},{j}),"")'), MONEY), 'E': (g(f'INDEX({S("date_u")},{j})'), DATE),
            'F': (g(f'INDEX({S("amt_u")},{j})'), MONEY),
            'G': (g(f'IF(INDEX({S("co_i")},{j})=0,"",INDEX({r.co("name")},MAX(1,INDEX({S("co_i")},{j})))&"")'), None),
            'H': (g(f'INDEX({S("wr")},{j})&""'), None),
            'I': (g(f'IF(INDEX({S("lrc")},{j})=0,"",INDEX({S("lrc")},{j}))'), DATE),
            'J': (g(f'IF({tr_u}=0.1,"",INDEX({S("tax")},{j}))'), MONEY), 'K': (g(f'IF({tr_u}=0.1,INDEX({S("tax")},{j}),"")'), MONEY),
            'L': (g(f'INDEX({S("profit")},{j})'), MONEY), 'M': (g(f'INDEX({S("tc_u")},{j})'), MONEY),
            'N': (g(f'INDEX({S("note")},{j})&IF(OR({tr_u}=0.15,{tr_u}=0.1),"","（税费率 "&TEXT({tr_u},"0%")&"）")'), None),
        }
        for colx, (f, fm) in cells.items():
            plain(ws, rr, colx, f, fm).border = Border()
    last2 = tr2 + N_TC
    lined(ws, f'A{tr2 + 1}:N{last2}', f'${hid}{tr2 + 1}>0')
    ws.column_dimensions[hid].hidden = True
    for colx in 'DFJKLM':
        total(ws, tr2, colx, f'=SUM({colx}{tr2 + 1}:{colx}{last2})', MONEY)
    for colx in 'CEGHIN':
        total(ws, tr2, colx)
    ROWS['tc2'] = dict(top=top, tot=tr2, list0=tr2 + 1, n=N_TC)
    widths(ws, {'A': 7, 'B': 22, 'C': 16, 'D': 12, 'E': 13, 'F': 13, 'G': 10, 'H': 9, 'I': 13, 'J': 12, 'K': 12, 'L': 12, 'M': 12, 'N': 20})
    ws.freeze_panes = 'C5'
    landscape(ws)
    fit(ws, 'R', tr2, last2, 'N', f'${hid}${tr2 + 1}:${hid}${last2}')


# ===================================================================================== 资金日记账
N_RJ = 100 if SMALL else 1500


def build_rj(ws, r):
    last_col = 'J'
    t = ws.title
    title(ws, '="资金日记账 · "&IF(日记账户=0,"",INDEX(la_name,日记账户))', last_col)
    note(ws, '黄格选账户（下拉；空着＝第一个账户）和起止日期（空着＝首页的）。第一行是上年结转（起始日以前的余额，含开账那天的期初余额），下面是这个账户在这段期间'
             '的每一笔（资金台帐里账户是它的，和别的账户内部转账转进来的），余额一笔一笔接着算；单位名称＝客户、供应商（内部转账写转到哪、从哪转来；都没有写摘要）。'
             '跟她的「银行存款日记账」「电子承兑汇票日记账」一样；期末余额跟【资金汇总】那个账户的期末余额一样（期间一样时）。', last_col, height=48)
    plain(ws, 3, 'A', '账户').font = F_TOTAL
    selector(ws, 3, 'B', None, 'L_账户本')
    ws.merge_cells('B3:C3')
    plain(ws, 3, 'D', '起始日期').font = F_TOTAL
    selector(ws, 3, 'E', DATE_CN)
    plain(ws, 3, 'F', '截止日期').font = F_TOTAL
    selector(ws, 3, 'G', DATE_CN)
    sel = f"TRIM('{t}'!$B$3&\"\")"
    z = r.zj
    hidden_names(ws, [('日记账户', f'=IF({sel}="",IF(INDEX(la_name,1)="",0,1),IFERROR(MATCH({esc_local(sel)},la_name,0),0))', INT),
                      ('日记起', f"=IF(ISNUMBER('{t}'!$E$3),INT('{t}'!$E$3),起日)", DATE),
                      ('日记止', f"=IF(ISNUMBER('{t}'!$G$3),INT('{t}'!$G$3),止日)", DATE),
                      ('日记期初', (f'=IF(日记账户=0,0,ROUND(INDEX(la_open,日记账户)+SUMIFS({z("net")},{z("acct_i")},日记账户,{z("date_u")},"<"&日记起)'
                                   f'-SUMIFS({z("net")},{z("peer_i")},日记账户,{z("date_u")},"<"&日记起),2))'), MONEY)], 'X', 'Y')
    r0, r1 = 7, 6 + N_RJ
    ws.merge_cells('A4:J4')
    plain(ws, 4, 'A', (f'="期间："&TEXT(日记起,"yyyy年m月d日")&" 至 "&TEXT(日记止,"yyyy年m月d日")&"；收入 "&TEXT(SUM(D{r0}:D{r1}),"#,##0.00")'
                       f'&"，付出 "&TEXT(SUM(E{r0}:E{r1}),"#,##0.00")&"，期末余额 "&TEXT(ROUND(日记期初+SUM(D{r0}:D{r1})-SUM(E{r0}:E{r1}),2),"#,##0.00")')).font = F_SECTION
    ws['A4'].border = Border()
    heads(ws, 5, 'A', ['序号', '日  期', '单 位 名 称', '收入金额', '付出金额', '余  额', '备  注', '发票收到日期', '经手人', '收支类别'], height=30)
    for colx in 'ABCDEFGHIJ':
        plain(ws, 6, colx)
    ws['C6'].value = '上 年 结 转（期初）'
    ws['C6'].font = F_TOTAL
    ws['F6'].value = '=日记期初'
    ws['F6'].number_format = MONEY
    win = f'{z("date_u")},">="&日记起,{z("date_u")},"<="&日记止'
    for x_ in range(1, N_RJ + 1):
        rr = 6 + x_
        prev = '0' if x_ == 1 else f'N{rr - 1}'
        stop = '日记账户=0' if x_ == 1 else f'日记账户=0,N{rr - 1}=0'
        c1 = chain(prev, z('rn'), f'{z("acct_i")},日记账户,{win}')
        c2 = chain(prev, z('rn'), f'{z("peer_i")},日记账户,{win}')
        helper(ws, rr, 'L', f'=IF(OR({stop}),0,{c1})', INT)
        helper(ws, rr, 'M', f'=IF(OR({stop}),0,{c2})', INT)
        helper(ws, rr, 'N', f'=IF(L{rr}=0,M{rr},IF(M{rr}=0,L{rr},MIN(L{rr},M{rr})))', INT)
        j = f'($N{rr}-{R0 - 1})'
        src = f'(INDEX({z("acct_i")},{j})=日记账户)'
        g = lambda body: f'=IF($N{rr}=0,"",{body})'
        amt = f'IF({src},INDEX({z("net")},{j}),-INDEX({z("net")},{j}))'
        party = (f'IF({src},IF(INDEX({z("cus")},{j})&""<>"",INDEX({z("cus")},{j})&"",IF(INDEX({z("sup")},{j})&""<>"",INDEX({z("sup")},{j})&"",'
                 f'IF(INDEX({z("peer_i")},{j})>0,"转到 "&INDEX(la_name,INDEX({z("peer_i")},{j})),INDEX({z("memo")},{j})&""))),'
                 f'"从 "&INDEX(la_name,MAX(1,INDEX({z("acct_i")},{j})))&" 转来")')
        cells = {
            'A': (g(str(x_)), INT), 'B': (g(f'INDEX({z("date_u")},{j})'), DATE), 'C': (g(party), None),
            'D': (g(f'IF({amt}>0,{amt},"")'), MONEY), 'E': (g(f'IF({amt}<0,-{amt},"")'), MONEY),
            'F': (g(f'ROUND({"日记期初" if x_ == 1 else f"N(F{rr - 1})"}+{amt},2)'), MONEY),
            'G': (g(f'INDEX({z("memo")},{j})&IF(INDEX({z("note")},{j})&""="","","；"&INDEX({z("note")},{j}))'), None),
            'H': (g(f'IF(ISNUMBER(INDEX({z("fdate")},{j})),INDEX({z("fdate")},{j}),"")'), DATE),
            'I': (g(f'INDEX({z("hand")},{j})&""'), None), 'J': (g(f'INDEX({z("cat")},{j})&""'), None),
        }
        for colx, (f, fm) in cells.items():
            plain(ws, rr, colx, f, fm).border = Border()
    lined(ws, f'A{r0}:J{r1}', f'$N{r0}>0')
    for c_ in 'LMN':
        ws.column_dimensions[c_].hidden = True
    widths(ws, {'A': 6, 'B': 14, 'C': 28, 'D': 14, 'E': 14, 'F': 15, 'G': 28, 'H': 14, 'I': 9, 'J': 13})
    ws.freeze_panes = f'A{r0}'
    landscape(ws)
    fit(ws, 'O', 6, r1, 'J', f'$N${r0}:$N${r1}')
    ROWS['rj'] = dict(open=6, list0=r0, n=N_RJ)


# ===================================================================================== 承兑汇票
def build_cd(ws, r):
    last_col = 'K'
    title(ws, '承兑汇票（电子承兑汇票账户、每一张票收到和用掉；截止日期在【首页】改）', last_col)
    note(ws, '① 账户类型是「承兑汇票」的账户：期初、本期收进来、本期用掉（背书给供应商、贴现、到期托收转到银行）、期末。② 每一张票（承兑汇票账户上收进来、'
             '填了票据号的）：票面金额、到期日、已经背书／贴现／托收了多少（同一个票据号的支出）、还剩多少；快到期（提醒天数以内）、已经到期还没处理的标出来。'
             '一张票拆开用：每用一次记一行支出、填同一个票据号（她「拆分」那几栏）。③ 承兑汇票账户上没填票据号的笔数。', last_col, height=48)
    period_line(ws, 3, last_col)
    section(ws, 5, '① 承兑汇票账户')
    heads(ws, 6, 'A', ['账户', '所属公司', '期初余额', '本期收进来', '本期用掉', '期末余额'], height=30)
    for jj in range(1, N_ACC + 1):
        rr = 6 + jj
        helper(ws, rr, 'M', f'=IF(INDEX(la_typ,{jj})=6,1,0)', INT)
        helper(ws, rr, 'N', f'={"0" if jj == 1 else "N" + str(rr - 1)}+M{rr}', INT)
        helper(ws, rr, 'O', f'=IFERROR(MATCH({jj},$N$7:$N${6 + N_ACC},0),0)', INT)
        a = f'$O{rr}'
        g = lambda body: f'=IF({a}=0,"",{body})'
        for colx, (f, fm) in {'A': (g(f'INDEX(la_name,{a})'), None), 'B': (g(f'INDEX(la_co,{a})'), None), 'C': (g(f'INDEX(la_b,{a})'), MONEY),
                              'D': (g(f'INDEX(la_inc,{a})'), MONEY), 'E': (g(f'INDEX(la_out,{a})'), MONEY),
                              'F': (g(f'INDEX(la_e,{a})'), MONEY)}.items():
            plain(ws, rr, colx, f, fm).border = Border()
    lined(ws, f'A7:F{6 + N_ACC}', '$O7>0')
    top = 6 + N_ACC + 2
    section(ws, top, '② 每一张票')
    heads(ws, top + 1, 'A', ['序号', '票据号', '收到日期', '来源单位', '承兑汇票账户', '票面金额', '到期日', '已背书／贴现／托收', '还剩',
                             '最后一次用', '状态'], height=30)
    z = r.zj
    for x_ in range(1, N_BILL + 1):
        rr = top + 1 + x_
        helper(ws, rr, 'P', f'=IFERROR(MATCH({x_},lb_cum,0),0)', INT)
        k = f'$P{rr}'
        zr = f'INDEX(lb_row,MAX(1,{k}))'
        g = lambda body: f'=IF({k}=0,"",{body})'
        face = f'SUMIFS({z("net")},{z("bid")},{k},{z("net")},">0",{z("date_u")},"<="&止日)'
        used = f'-SUMIFS({z("net")},{z("bid")},{k},{z("net")},"<0",{z("date_u")},"<="&止日)'
        due = f'N(INDEX({z("bdue")},{zr}))'
        cells = {
            'A': (g(str(x_)), INT), 'B': (g(f'INDEX({z("bill")},{zr})&""'), None), 'C': (g(f'INDEX({z("date_u")},{zr})'), DATE),
            'D': (g(f'IF(INDEX({z("cus")},{zr})&""<>"",INDEX({z("cus")},{zr})&"",INDEX({z("memo")},{zr})&"")'), None),
            'E': (g(f'INDEX(la_name,MAX(1,INDEX({z("acct_i")},{zr})))'), None), 'F': (g(face), MONEY),
            'G': (g(f'IF({due}=0,"",{due})'), DATE), 'H': (g(used), MONEY), 'I': (g(f'ROUND(F{rr}-H{rr},2)'), MONEY),
            'J': (g(f'IFERROR(1/(1/_xlfn.MAXIFS({z("date_u")},{z("bid")},{k},{z("net")},"<0",{z("date_u")},"<="&止日)),"")'), DATE),
            'K': (g(f'IF(I{rr}<=0.005,"已用完",IF({due}=0,"没填到期日",IF({due}<止日,"已到期没处理",IF({due}-止日<=提醒天,'
                    f'"快到期（"&({due}-止日)&"天）","没到期"))))'), None),
        }
        for colx, (f, fm) in cells.items():
            plain(ws, rr, colx, f, fm).border = Border()
    last2 = top + 1 + N_BILL
    lined(ws, f'A{top + 2}:J{last2}', f'$P{top + 2}>0')
    k_rng = f'K{top + 2}:K{last2}'                       # 状态: its own rules with the border (LibreOffice applies only one range's rule)
    ws.conditional_formatting.add(k_rng, FormulaRule(formula=[f'K{top + 2}="已到期没处理"'], fill=BAD_FILL, font=BAD_FONT, border=BORDER))
    ws.conditional_formatting.add(k_rng, FormulaRule(formula=[f'LEFT(K{top + 2},3)="快到期"'], fill=FILL_REMIND, font=FONT_REMIND,
                                                     border=BORDER))
    lined(ws, k_rng, f'$P{top + 2}>0')
    x = last2 + 2
    ws.merge_cells(f'A{x}:G{x}')
    plain(ws, x, 'A', '③ 承兑汇票账户上没填票据号的（到截止日）：笔数／金额（收入－支出）').font = F_TOTAL
    plain(ws, x, 'H', f'=COUNTIFS({z("atp")},6,{z("bid")},0,{z("ok")},1,{z("date_u")},"<="&止日)', INT)
    plain(ws, x, 'I', f'=SUMIFS({z("net")},{z("atp")},6,{z("bid")},0,{z("ok")},1,{z("date_u")},"<="&止日)', MONEY)
    cf_remind(ws, f'H{x}', f'H{x}>0')
    for c_ in 'MNOP':
        ws.column_dimensions[c_].hidden = True
    widths(ws, {'A': 16, 'B': 22, 'C': 14, 'D': 22, 'E': 16, 'F': 14, 'G': 13, 'H': 17, 'I': 14, 'J': 14, 'K': 15})
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:{last_col}{x}'
    ROWS['cd'] = dict(acc0=7, top=top, list0=top + 2, n=N_BILL, nobill=x)
    plain(ws, 4, 'A', f'=HYPERLINK("#\'{ws.title}\'!A{top}","→ 跳到 ② 每一张票（第 {top} 行）")').font = F_LINK
    plain(ws, 4, 'E', f'=HYPERLINK("#\'{ws.title}\'!A{x}","→ 跳到 ③ 没填票据号的（第 {x} 行）")').font = F_LINK


# ===================================================================================== 往来款
N_WLD = 60 if SMALL else 500


def build_wl(ws, r):
    last_col = 'H'
    t = ws.title
    title(ws, '往来款（押金、借支、借款、股东、跟别的单位个人倒的钱；期间在【首页】改）', last_col)
    note(ws, '① 收支类别类型是「往来款」的每个类别：期初（起始日以前，含【基础资料】填的期初）、本期转入（钱进来）、本期转出（钱出去）、期末；余额正数＝别人欠我们'
             '（其他应收款），负数＝我们欠别人（其他应付款）；报表项目选短期借款、实收资本的在资产负债表那一行。② 黄格选一个类别（空着＝第一个有数的），'
             '按她的「往来款一览表」列这段期间的每一笔：转入、转出、余额。', last_col, height=48)
    period_line(ws, 3, last_col)
    plain(ws, 4, 'A', '类别').font = F_TOTAL
    selector(ws, 4, 'B', None, 'L_往来类别')
    ws.merge_cells('B4:C4')
    sel = f"TRIM('{t}'!$B$4&\"\")"
    hidden_names(ws, [('往来类', f'=IF({sel}="",IFERROR(INDEX(lk_j,MATCH(1,lk_k,0)),0),IFERROR(MATCH({esc_local(sel)},lk_name,0),0))', INT)],
                 'X', 'Y')
    K = lambda key: (lambda i, x: f'INDEX(lk_{key},{i})')
    section(ws, 5, '① 往来款类别')
    where = lambda i, x: (f'IF(INDEX(lk_ic,{i})=23,"短期借款",IF(INDEX(lk_ic,{i})=24,"实收资本",IF(INDEX(lk_e,{i})>0.005,"其他应收款",'
                          f'IF(INDEX(lk_e,{i})<-0.005,"其他应付款",""))))')
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '类别', None, None, K('name')), ('C', '报表项目', None, None, K('item')),
            ('D', '期初', None, MONEY, K('b')), ('E', '本期转入', None, MONEY, K('inc')), ('F', '本期转出', None, MONEY, K('out')),
            ('G', '期末', None, MONEY, K('e')), ('H', '在资产负债表', None, None, where)]
    last1 = listing(ws, 6, N_CAT, 'lk_k', cols, 'J', height=30, skip=1)
    total(ws, 7, 'A')
    total(ws, 7, 'B', '合计')
    for colx, key in (('D', 'b'), ('E', 'inc'), ('F', 'out'), ('G', 'e')):
        total(ws, 7, colx, f'=SUMIFS(lk_{key},lk_ct,6)', MONEY)
    total(ws, 7, 'C')
    total(ws, 7, 'H')
    ROWS['wl1'] = dict(tot=7, list0=8, last=last1)
    top = last1 + 2
    section(ws, top, '="② "&IF(往来类=0,"",INDEX(lk_name,往来类))&" 往来款一览表（"&期间&"）"')
    heads(ws, top + 1, 'A', ['序号', '日  期', '账户', '备  注', '转入金额', '转出金额', '余  额', '经手人'], height=30)
    r0 = top + 2
    for colx in 'ABCDEFGH':
        plain(ws, r0, colx)
    ws[f'D{r0}'].value = '上年结转（期初）'
    ws[f'D{r0}'].font = F_TOTAL
    ws[f'G{r0}'].value = '=IF(往来类=0,0,INDEX(lk_b,往来类))'
    ws[f'G{r0}'].number_format = MONEY
    z = r.zj
    hid = 'K'
    for x_ in range(1, N_WLD + 1):
        rr = r0 + x_
        prev = '0' if x_ == 1 else f'{hid}{rr - 1}'
        crit = f'{z("cat_i")},往来类,{z("ct")},6,{z("peer_i")},0,{per(z("date_u"))}'
        helper(ws, rr, hid, f'=IF(往来类=0,0,IF(AND({x_}>1,{prev}=0),0,{chain(prev, z("rn"), crit)}))', INT)
        j = f'(${hid}{rr}-{R0 - 1})'
        g = lambda body: f'=IF(${hid}{rr}=0,"",{body})'
        net = f'INDEX({z("net")},{j})'
        cells = {
            'A': (g(str(x_)), INT), 'B': (g(f'INDEX({z("date_u")},{j})'), DATE),
            'C': (g(f'INDEX(la_name,MAX(1,INDEX({z("acct_i")},{j})))'), None),
            'D': (g(f'INDEX({z("memo")},{j})&IF(INDEX({z("note")},{j})&""="","","；"&INDEX({z("note")},{j}))'), None),
            'E': (g(f'IF({net}>0,{net},"")'), MONEY), 'F': (g(f'IF({net}<0,-{net},"")'), MONEY),
            'G': (g(f'ROUND({f"G{r0}" if x_ == 1 else f"N(G{rr - 1})"}-{net},2)'), MONEY), 'H': (g(f'INDEX({z("hand")},{j})&""'), None),
        }
        for colx, (f, fm) in cells.items():
            plain(ws, rr, colx, f, fm).border = Border()
    last2 = r0 + N_WLD
    lined(ws, f'A{r0 + 1}:H{last2}', f'${hid}{r0 + 1}>0')
    ws.column_dimensions[hid].hidden = True
    widths(ws, {'A': 7, 'B': 22, 'C': 16, 'D': 30, 'E': 14, 'F': 14, 'G': 15, 'H': 14})
    ws.freeze_panes = 'A5'
    landscape(ws)
    fit(ws, 'L', r0, last2, 'H', f'${hid}${r0 + 1}:${hid}${last2}')
    ROWS['wl2'] = dict(top=top, open=r0, list0=r0 + 1, n=N_WLD)
