"""A099 report book, the hidden sheets: 列表 (首页选的年月、录入本的设置和清单), the mirrors of the entry book (开单镜像、资金镜像、
小表镜像、订单镜像、流水镜像、退款镜像: one row per entry row, a direct cell reference per value), and the 底稿 (月度底稿：利润表每一行
× 每个月；店铺底稿：平台对账和每家店的待结算；往来底稿：工厂供应商的应付、往来对象的其他应收应付；账户底稿：每个账户的余额)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from rbase99 import *
from layout99 import _letters

M = {}            # (mirror key, col key) -> local range


def rngm(prefix, k):
    return M[(prefix, k)]


def mirror(ws, r, prefix, sheet, cmap, keys, n, start_col=1, row0=R0, title_text=None):
    """one row per entry row (row0 .. row0+n-1) in rows 2..n+1: numeric keys as N(ref), text keys (ending '$') as ref&"" """
    col = start_col
    for key in keys:
        txt = key.endswith('$')
        k = key.rstrip('$')
        L_ = CL(col)
        head(ws, 1, L_, f'{prefix}{k}', helper=True)
        src = cmap[k]
        for i in range(n):
            ref = r.cell(sheet, src, row0 + i)
            ws.cell(2 + i, col, f'={ref}&""' if txt else f'=N({ref})')
        M[(prefix, k)] = loc(ws.title, L_, 2, n + 1)
        nm(f'{prefix}{k}', M[(prefix, k)])
        col += 1
    return col


def local(ws, prefix, k, col, n, fn, fmt=GEN):
    """a computed column of a mirror sheet: fn(row) -> formula"""
    L_ = CL(col)
    head(ws, 1, L_, f'{prefix}{k}', helper=True)
    for i in range(n):
        c = ws.cell(2 + i, col, fn(2 + i))
        c.number_format = fmt
    M[(prefix, k)] = loc(ws.title, L_, 2, n + 1)
    nm(f'{prefix}{k}', M[(prefix, k)])
    return col + 1


# ===================================================================== 列表
def sheet_lb(ws, r):
    ws.sheet_state = 'hidden'
    ws['A1'] = '首页选的年月、录入本的设置（报表本自己的名称都叫 报…）'
    items = [('报开账日', f'=N({r.hc("开账日")})', DATE), ('报截止日', f'=IF(N({r.hc("截止日")})>0,N({r.hc("截止日")}),TODAY())', DATE),
             ('报最后月序', f'=N({r.hc("最后月序")})', INT), ('报账套名', f'={r.setting("name")}&""', GEN),
             ('报待结天', f'=N({r.hc("待结天")})', INT), ('报未收天', f'=N({r.hc("未收天")})', INT),
             ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),IF(报最后月序>0,YEAR(EDATE(报开账日,报最后月序-1)),YEAR(报开账日)))", INT),
             ('选月', (f"=IF(ISNUMBER('{HOME}'!$D$4),MAX(1,MIN(12,INT('{HOME}'!$D$4))),IF(ISNUMBER('{HOME}'!$B$4),"
                     f"IF(INT('{HOME}'!$B$4)=YEAR(EDATE(报开账日,MAX(0,报最后月序-1))),MONTH(EDATE(报开账日,MAX(0,报最后月序-1))),12),"
                     f"IF(报最后月序>0,MONTH(EDATE(报开账日,报最后月序-1)),MONTH(报开账日))))"), INT),
             ('月末序', f'={mi_of("选年", "选月")}', INT), ('月初序', '=月末序-1', INT),
             ('年初序', f'=MAX(0,{mi_of("选年", "0")})', INT), ('月末日', '=DATE(选年,选月+1,0)', DATE),
             ('年初日', '=MAX(DATE(选年,1,1)-1,报开账日-1)', DATE), ('月初日', '=DATE(选年,选月,0)', DATE),
             ('月可算', f'=IF(AND(月末序>=1,月末序<={N_MON}),1,0)', INT)]
    hidden_names(ws, items, 'A', 'B', row0=3)
    for i, s_ in enumerate(COUNT_SHEETS):
        helper(ws, 3 + i, 'D', s_)
        helper(ws, 3 + i, 'E', f'=N({r.cell(JC, HC2, 5 + i)})', INT)
        helper(ws, 3 + i, 'F', f'=N({r.cell(JC, HC2, 5 + len(COUNT_SHEETS) + i)})', INT)
    nm('红字数', loc(ws.title, 'E', 3, 2 + len(COUNT_SHEETS)))
    nm('注意数', loc(ws.title, 'F', 3, 2 + len(COUNT_SHEETS)))
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 14


# ===================================================================== mirrors
KD_KEYS = ['ok', 's_i', 'om', 'sm', 'shp', 'amt', 'rev', 'cu', 'mk_i', 'acm', 'f', 'stm', 'm1', 'a1', 'm2', 'a2', 'pull', 'bkn', 'sd', 'du',
           'kd_i', 'sl_i', 'an_i', 'c_up', 'c_us', 'c_ur', 'cu_e', 'setd', 'dep', 'bal', 'ecost', 'acost', 'adj', 'ref', 'bk', 'bkd',
           'pin', 'rcv', 'due', 'efrt', 'k1$', 'k2$', 'k3$', 'ono$', 'cust$', 'goods$', 'st$', 'cancel$', 'store$', 'maker$']


def sheet_mkd(ws, r):
    ws.sheet_state = 'hidden'
    n = N_KD
    col = mirror(ws, r, 'kd_', KD, KDc, KD_KEYS, n)
    col = local(ws, 'kd_', 'live', col, n, lambda i: f'=IF(AND(A{i}=1,{CL(KD_KEYS.index("cancel$") + 1)}{i}<>"撤单"),1,0)', INT)
    col = local(ws, 'kd_', 'row', col, n, lambda i: f'={i - 1}', INT)
    ci = lambda k: CL(KD_KEYS.index(k) + 1)
    # 已发货几天还没收清（截止日期空着＝今天；录入本不用 TODAY，在这里算）
    col = local(ws, 'kd_', 'days', col, n, lambda i: f'=IF(AND({ci("shp")}{i}=1,{ci("due")}{i}>=0.005),报截止日-{ci("sd")}{i},0)', INT)
    # 本月（首页选的月）开单金额跟后台不一样的（清单用）
    ci = lambda k: CL(KD_KEYS.index(k) + 1)
    col = local(ws, 'kd_', 'fd', col, n, lambda i: f'=IF(AND({ci("om")}{i}=月末序,{ci("bkn")}{i}>0,ABS({ci("bkd")}{i})>=0.005),1,0)', INT)
    fd = CL(col - 1)
    col = local(ws, 'kd_', 'cd', col, n, lambda i: f'={fd}{i}' if i == 2 else f'={CL(col)}{i - 1}+{fd}{i}', INT)


def sheet_mzj(ws, r):
    ws.sheet_state = 'hidden'
    mirror(ws, r, 'zj_', ZJ, ZJc, ['ok', 'du', 'mi', 'acc_i', 'peer_i', 'net', 'eff', 'ct', 'it', 'p_i', 's_i', 'cat_i'], N_ZJ)


XB_BLOCKS = [('gj_', GJ, GJc, ['ok', 's_i', 'rmi', 'amt', 'du', 'sl_i'], N_GJ, R0),
             ('yf_', YF, YFc, ['ok', 'mi', 'p_i', 'cat_i', 'it', 'amt'], N_YF, R0),
             ('gz_', GZ, GZc, ['ok', 'e_i', 'mi', 'base', 'comm', 'ot', 'fullb', 'allow', 'late', 'lv', 'oth', 'gross', 'adv', 'net', 'to_i',
                               'p_rt', 'p_dl', 'p_rb', 'p_an', 'p_ref', 'att', 'leave'], N_GZ, R0),
             ('qc_', QC, QCc, ['ok', 'it', 'p_i', 'amt'], N_QC, R0),
             ('dw_', DW, DWc, ['name$', 'ok', 'type_i', 'ap0', 'pp0'], N_DW, R0),
             ('yg_', YG, YGc, ['name$', 'ok', 'dept$', 'to_i'], N_YG, R0),
             ('st_', JC, {**STc, **JCh}, ['name$', 'sttype', 'stacc', 'stok', 'r0', 'state$'], N_ST, ST0),
             ('ac_', JC, {**ACCc, **JCh}, ['name$', 'acctype', 'accok', 'open'], N_ACC, ACC0),
             ('ca_', JC, {**CATc, **JCh}, ['name$', 'cattype', 'catitem', 'catok'], N_CAT, CAT0)]


def sheet_mxb(ws, r):
    ws.sheet_state = 'hidden'
    col = 1
    for prefix, sheet, cmap, keys, n, row0 in XB_BLOCKS:
        col = mirror(ws, r, prefix, sheet, cmap, keys, n, start_col=col, row0=row0) + 1


def sheet_mdd(ws, r):
    ws.sheet_state = 'hidden'
    n = N_DD
    keys = ['sv', 'st', 'mi', 'amt', 'time', 'ka$', 'goods$', 'stat$', 'kskip$']
    col = mirror(ws, r, 'dd_', DD, DDc, keys, n)
    A = lambda k: CL(keys.index(k) + 1)
    col = local(ws, 'dd_', 'hit', col, n, lambda i: (f'=IF({A("sv")}{i}<>1,0,IF(ISNUMBER(MATCH({A("ka$")}{i},kd_k1,0)),1,'
                                                      f'IF(ISNUMBER(MATCH({A("ka$")}{i},kd_k2,0)),1,IF(ISNUMBER(MATCH({A("ka$")}{i},kd_k3,0)),1,0))))'), INT)
    hit = CL(col - 1)
    col = local(ws, 'dd_', 'fl', col, n, lambda i: f'=IF(AND({A("sv")}{i}=1,{hit}{i}=0,{A("mi")}{i}=月末序),1,0)', INT)
    fl = CL(col - 1)
    local(ws, 'dd_', 'cl', col, n, lambda i: f'={fl}{i}' if i == 2 else f'={CL(col)}{i - 1}+{fl}{i}', INT)


def sheet_mls(ws, r):
    ws.sheet_state = 'hidden'
    n = N_LS
    keys = ['sv', 'st', 'acc_i', 'mi', 'cl', 'wv', 'it', 'sk', 'bv', 'dt', 'du', 'rc', 'old', 'ka$', 'scene$']
    col = mirror(ws, r, 'ls_', LS, LSc, keys, n)
    A = lambda k: CL(keys.index(k) + 1)
    col = local(ws, 'ls_', 'hit', col, n, lambda i: (f'=IF({A("rc")}{i}<>1,0,IF(ISNUMBER(MATCH({A("ka$")}{i},kd_k1,0)),1,'
                                                      f'IF(ISNUMBER(MATCH({A("ka$")}{i},kd_k2,0)),1,IF(ISNUMBER(MATCH({A("ka$")}{i},kd_k3,0)),1,0))))'), INT)
    hit = CL(col - 1)
    # 不用开单的后台订单（直播福袋等）的到账：开单没有、订单号在平台订单的「不用开单」里 → 算收入，不冲待结算、不列进核对
    col = local(ws, 'ls_', 'fd', col, n, lambda i: (f'=IF(AND({A("rc")}{i}=1,{hit}{i}=0,{A("ka$")}{i}<>""),'
                                                     f'IF(ISNUMBER(MATCH({A("ka$")}{i},dd_kskip,0)),1,0),0)'), INT)
    fd = CL(col - 1)
    col = local(ws, 'ls_', 'fl', col, n, lambda i: f'=IF(AND({A("rc")}{i}=1,{hit}{i}=0,{fd}{i}=0,{A("old")}{i}=0,{A("mi")}{i}=月末序),1,0)', INT)
    fl = CL(col - 1)
    local(ws, 'ls_', 'cl2', col, n, lambda i: f'={fl}{i}' if i == 2 else f'={CL(col)}{i - 1}+{fl}{i}', INT)


def sheet_mtk(ws, r):
    ws.sheet_state = 'hidden'
    n = N_TK
    keys = ['sv', 'st', 'mi', 'du', 'amt', 'ka$', 'stat$']
    col = mirror(ws, r, 'tk_', TK, TKc, keys, n)
    A = lambda k: CL(keys.index(k) + 1)
    col = local(ws, 'tk_', 'kr', col, n, lambda i: (f'=IF({A("sv")}{i}<>1,0,IFERROR(MATCH({A("ka$")}{i},kd_k1,0),'
                                                     f'IFERROR(MATCH({A("ka$")}{i},kd_k2,0),IFERROR(MATCH({A("ka$")}{i},kd_k3,0),0))))'), INT)
    kr = CL(col - 1)
    col = local(ws, 'tk_', 'ks', col, n, lambda i: f'=IF({kr}{i}>0,INDEX(kd_s_i,{kr}{i}),0)', INT)
    col = local(ws, 'tk_', 'rd', col, n, lambda i: (f'=IF({kr}{i}=0,0,IF(INDEX(kd_shp,{kr}{i})=1,MAX({A("du")}{i},INDEX(kd_sd,{kr}{i})),0))'),
                INT)
    rd = CL(col - 1)
    local(ws, 'tk_', 'rm', col, n, lambda i: f'=IF({rd}{i}=0,0,{mi_of(f"YEAR({rd}{i})", f"MONTH({rd}{i})")})', INT)


# ===================================================================== 月度底稿（利润表每一行 × 每个月）
MD_COLS = ['m', 'rev', 'ref', 'adj', 'fd', 'inc', 'cost', 'c1', 'ccost', 'gp', 'f'] + [f'i{k}' for k in range(2, len(PL_ITEMS) + 1)] + \
          ['fee', 'w1', 'w2', 'sales', 'mgmt', 'fin', 'tax', 'op', 'oth', 'ebt', 'np', 'n_ship', 'n_open']
MDc = dict(zip(MD_COLS, _letters(len(MD_COLS))))


def item_amt(k, m):
    """利润表项目 k 在第 m 个月的金额（费用为正；收入项目为正）：资金台帐（净额）、应付登记、平台流水（钱包变动）"""
    zj = f'SUMIFS(zj_net,zj_eff,">=5",zj_it,{k},zj_mi,{m})'
    yf = f'SUMIFS(yf_amt,yf_it,{k},yf_mi,{m},yf_ok,1)'
    ls = f'SUMIFS(ls_wv,ls_it,{k},ls_mi,{m},ls_sv,1)'
    if k in INCOME_ITEMS:
        return f'({zj}+{ls}-{yf})'
    return f'(-{zj}-{ls}+{yf})'


def sheet_md(ws):
    ws.sheet_state = 'hidden'
    c = MDc
    for k, L_ in c.items():
        head(ws, 1, L_, k, helper=True)
    for m in range(1, N_MON + 1):
        rr = 1 + m
        g = lambda k: f'{c[k]}{rr}'
        f = {'m': m,
             'rev': f'=SUMIFS(kd_rev,kd_sm,{m})',
             'ref': f'=SUMIFS(tk_amt,tk_rm,{m})',
             'adj': f'=SUMIFS(gj_amt,gj_rmi,{m},gj_ok,1)',
             'fd': f'=SUMIFS(ls_wv,ls_fd,1,ls_mi,{m})',
             'inc': f'={g("rev")}-{g("ref")}+{g("adj")}+{g("fd")}',
             'cost': f'=SUMIFS(kd_cu,kd_sm,{m},kd_shp,1)',
             'c1': f'={item_amt(1, m)}',
             'ccost': f'={g("cost")}+{g("c1")}',
             'gp': f'={g("inc")}-{g("ccost")}',
             'f': f'=SUMIFS(kd_f,kd_stm,{m})',
             'w1': f'=SUMIFS(gz_gross,gz_to_i,1,gz_mi,{m},gz_ok,1)',
             'w2': f'=SUMIFS(gz_gross,gz_to_i,2,gz_mi,{m},gz_ok,1)',
             'n_ship': f'=COUNTIFS(kd_sm,{m},kd_shp,1)',
             'n_open': f'=COUNTIFS(kd_om,{m},kd_live,1)'}
        for k in range(2, len(PL_ITEMS) + 1):
            f[f'i{k}'] = f'={item_amt(k, m)}'
        f['fee'] = f'={g("i2")}+{g("f")}'
        f['sales'] = f'={g("fee")}+{g("i3")}+{g("i4")}+{g("i5")}+{g("w1")}+{g("i6")}+{g("i7")}'
        f['mgmt'] = f'={g("w2")}+{g("i8")}+{g("i9")}'
        f['fin'] = f'={g("i10")}'
        f['tax'] = f'={g("i11")}'
        f['op'] = f'={g("gp")}-{g("sales")}-{g("mgmt")}-{g("fin")}-{g("tax")}'
        f['oth'] = f'={g("i12")}+{g("i13")}-{g("i14")}'
        f['ebt'] = f'={g("op")}+{g("oth")}'
        f['np'] = f'={g("ebt")}-{g("i15")}'
        for k, v in f.items():
            helper(ws, rr, c[k], v, GEN)
    for k in MD_COLS:
        nm(f'md_{k}', loc(ws.title, c[k], 2, 1 + N_MON))


def md_sum(k, t0, t1):
    """利润表栏 k 从第 t0+1 到第 t1 个月加起来"""
    return f'SUMIFS(md_{k},md_m,">"&{t0},md_m,"<="&{t1})'


# ===================================================================== 店铺底稿（每家店一行）
def store_ar(s, t):
    """第 s 家店到第 t 个月月底的待结算（应收；负数＝预收）"""
    return (f'(N(INDEX(st_r0,{s}))+SUMIFS(kd_rev,kd_s_i,{s},{le("kd_sm", t)})+SUMIFS(gj_amt,gj_s_i,{s},gj_ok,1,{le("gj_rmi", t)})'
            f'-SUMIFS(tk_amt,tk_ks,{s},{le("tk_rm", t)})-SUMIFS(kd_f,kd_s_i,{s},{le("kd_stm", t)})'
            f'-SUMIFS(ls_wv,ls_st,{s},ls_rc,1,ls_fd,0,{le("ls_mi", t)})'
            f'-SUMIFS(kd_dep,kd_s_i,{s},kd_ok,1,{le("kd_m1", t)})-SUMIFS(kd_bal,kd_s_i,{s},kd_ok,1,{le("kd_m2", t)}))')


SD_COLS = ['s', 'name', 'type', 'acc', 'used',
           'n_open', 'a_open', 'n_ship', 'a_ship', 'n_bk', 'a_bk', 'n_bkun', 'a_bkun', 'n_hit', 'n_miss', 'bkd',
           'tk_all', 'tk_rec', 'adj', 'pin', 'pout', 'fd', 'pun', 'wd', 'fee_ls', 'dep_ls', 'uncl', 'alloc', 'f',
           'ar0', 'ar1', 'ary', 'aro', 'wb0', 'wb1', 'wshow', 'wdiff', 'n_pend', 'a_pend', 'n_old', 'zj_pt', 'transit']
SDc = dict(zip(SD_COLS, _letters(len(SD_COLS))))


def acct_bal(a, t):
    """账户 a 到第 t 个月月底的余额"""
    return (f'(N(INDEX(ac_open,{a}))+SUMIFS(zj_net,zj_acc_i,{a},{le("zj_mi", t)})-SUMIFS(zj_net,zj_peer_i,{a},{le("zj_mi", t)})'
            f'+SUMIFS(ls_wv,ls_acc_i,{a},{le("ls_mi", t)}))')


def sheet_sd(ws):
    ws.sheet_state = 'hidden'
    c = SDc
    for k, L_ in c.items():
        head(ws, 1, L_, k, helper=True)
    m = '月末序'
    for s in range(1, N_ST + 1):
        rr = 1 + s
        g = lambda k: f'{c[k]}{rr}'
        cls = lambda lo, hi: '+'.join(f'SUMIFS(ls_wv,ls_st,{s},ls_cl,{k},ls_mi,{m},ls_sv,1)' for k in range(lo, hi + 1))
        f = {'s': s, 'name': f'=INDEX(st_name,{s})&""', 'type': f'=INDEX(st_sttype,{s})', 'acc': f'=MAX(0,INDEX(st_stacc,{s}))',
             'used': f'=IF(AND(INDEX(st_stok,{s})=1,{g("name")}<>""),1,0)',
             'n_open': f'=COUNTIFS(kd_s_i,{s},kd_om,{m},kd_live,1)', 'a_open': f'=SUMIFS(kd_amt,kd_s_i,{s},kd_om,{m},kd_live,1)',
             'n_ship': f'=COUNTIFS(kd_s_i,{s},kd_sm,{m},kd_shp,1)', 'a_ship': f'=SUMIFS(kd_rev,kd_s_i,{s},kd_sm,{m})',
             'n_bk': f'=COUNTIFS(dd_st,{s},dd_mi,{m},dd_sv,1)', 'a_bk': f'=SUMIFS(dd_amt,dd_st,{s},dd_mi,{m},dd_sv,1)',
             'n_bkun': f'=COUNTIFS(dd_st,{s},dd_mi,{m},dd_sv,1,dd_hit,0)', 'a_bkun': f'=SUMIFS(dd_amt,dd_st,{s},dd_mi,{m},dd_sv,1,dd_hit,0)',
             'n_hit': f'=COUNTIFS(kd_s_i,{s},kd_om,{m},kd_pull,1,kd_bkn,">0")',
             'n_miss': f'=COUNTIFS(kd_s_i,{s},kd_om,{m},kd_pull,1,kd_bkn,0)',
             'bkd': f'=SUMIFS(kd_bkd,kd_s_i,{s},kd_om,{m},kd_bkn,">0")',
             'tk_all': f'=SUMIFS(tk_amt,tk_st,{s},tk_mi,{m},tk_sv,1)', 'tk_rec': f'=SUMIFS(tk_amt,tk_ks,{s},tk_rm,{m})',
             'adj': f'=SUMIFS(gj_amt,gj_s_i,{s},gj_rmi,{m},gj_ok,1)',
             'pin': f'={cls(1, 1)}', 'pout': f'={cls(2, 2)}', 'fd': f'=SUMIFS(ls_wv,ls_st,{s},ls_fd,1,ls_mi,{m})',
             'pun': f'=SUMIFS(ls_wv,ls_st,{s},ls_mi,{m},ls_rc,1,ls_hit,0,ls_old,0,ls_fd,0)',
             'wd': f'={cls(3, 4)}', 'fee_ls': f'={cls(5, 10)}+{cls(12, 13)}', 'dep_ls': f'={cls(11, 11)}',
             'uncl': f'=SUMIFS(ls_wv,ls_st,{s},ls_cl,0,ls_mi,{m},ls_sv,1)',
             'alloc': f'=SUMIFS(kd_dep,kd_s_i,{s},kd_m1,{m},kd_ok,1)+SUMIFS(kd_bal,kd_s_i,{s},kd_m2,{m},kd_ok,1)',
             'f': f'=SUMIFS(kd_f,kd_s_i,{s},kd_stm,{m})',
             'ar0': f'={store_ar(s, "月初序")}', 'ar1': f'={store_ar(s, m)}', 'ary': f'={store_ar(s, "年初序")}',
             'aro': f'=N(INDEX(st_r0,{s}))',
             'wb0': f'=IF({g("acc")}=0,0,{acct_bal(g("acc"), "月初序")})', 'wb1': f'=IF({g("acc")}=0,0,{acct_bal(g("acc"), m)})',
             'wshow': (f'=IF(_xlfn.MAXIFS(ls_sk,ls_st,{s},ls_mi,"<="&{m})=0,"",INDEX(ls_bv,MATCH(_xlfn.MAXIFS(ls_sk,ls_st,{s},ls_mi,"<="&{m}),'
                       f'ls_sk,0)))'),
             'wdiff': f'=IF({g("wshow")}="","",{g("wb1")}-{g("wshow")})',
             'n_pend': f'=COUNTIFS(kd_s_i,{s},kd_due,">=0.005",kd_shp,1)',
             'a_pend': f'=SUMIFS(kd_due,kd_s_i,{s},kd_due,">=0.005",kd_shp,1)',
             'n_old': f'=COUNTIFS(kd_s_i,{s},kd_shp,1,kd_due,">=0.005",kd_days,">"&IF(AND({g("type")}>=1,{g("type")}<=4),报待结天,报未收天))',
             'zj_pt': f'=SUMIFS(zj_net,zj_eff,{CT["平台往来"]},zj_s_i,{s},{le("zj_mi", m)})',
             'transit': f'=-SUMIFS(ls_wv,ls_st,{s},ls_cl,3,{le("ls_mi", m)})-SUMIFS(ls_wv,ls_st,{s},ls_cl,4,{le("ls_mi", m)})-{g("zj_pt")}'}
        for k, v in f.items():
            helper(ws, rr, c[k], v, GEN)
    for k in SD_COLS:
        nm(f'sd_{k}', loc(ws.title, c[k], 2, 1 + N_ST))


# ===================================================================== 往来底稿（工厂供应商；往来对象）
N_PT = N_DW + N_YG + 1                    # 往来对象：往来单位、员工、最后一行＝未指定
WL_COLS = ['p', 'name', 'type', 'ap1', 'apy', 'ap0', 'apo', 'cost', 'cost_e', 'n_e', 'acost', 'yfm', 'paym', 'n_unrec', 'a_unrec', 'used',
           'q', 'qname', 'or1', 'ory', 'oro', 'orm', 'qused']
WLc = dict(zip(WL_COLS, _letters(len(WL_COLS))))


def supplier_ap(p, t):
    """往来单位 p（0＝未指定发货方）到第 t 个月月底的应付（负数＝预付）"""
    open_ = f'N(INDEX(dw_ap0,{p}))-N(INDEX(dw_pp0,{p}))' if p != '0' else '0'
    return (f'({open_}+SUMIFS(kd_cu,kd_mk_i,{p},kd_shp,1,{le("kd_sm", t)})+SUMIFS(yf_amt,yf_p_i,{p},yf_ok,1,{le("yf_mi", t)})'
            f'+SUMIFS(zj_net,zj_p_i,{p},zj_eff,{CT["付货款"]},{le("zj_mi", t)}))')


def party_or(q, t, emp=None):
    """往来对象 q（往来单位 k、员工 1000+k、0＝未指定）到第 t 个月月底的其他应收（负数＝其他应付）"""
    qc = (f'SUMIFS(qc_amt,qc_it,1,qc_p_i,{q},qc_ok,1)-SUMIFS(qc_amt,qc_it,2,qc_p_i,{q},qc_ok,1)')
    zj = '+'.join(f'SUMIFS(zj_net,zj_p_i,{q},zj_eff,{CT[x]},{le("zj_mi", t)})' for x in ('预支借支', '往来款', '押金保证金'))
    gz = f'-SUMIFS(gz_adv,gz_e_i,{emp},gz_ok,1,{le("gz_mi", t)})' if emp else ''
    return f'({qc}-({zj}){gz})'


def sheet_wl(ws):
    ws.sheet_state = 'hidden'
    c = WLc
    for k, L_ in c.items():
        head(ws, 1, L_, k, helper=True)
    m = '月末序'
    for i in range(N_DW + 1):                       # 第 1 行＝未指定发货方（p=0），往下是往来单位 1..N_DW
        rr = 2 + i
        p = str(i)
        g = lambda k: f'{c[k]}{rr}'
        f = {'p': i, 'name': '="（未指定发货方）"' if i == 0 else f'=INDEX(dw_name,{i})&""',
             'type': 0 if i == 0 else f'=INDEX(dw_type_i,{i})',
             'ap1': f'={supplier_ap(p, m)}', 'apy': f'={supplier_ap(p, "年初序")}', 'ap0': f'={supplier_ap(p, "月初序")}',
             'apo': f'={supplier_ap(p, "0")}',
             'cost': f'=SUMIFS(kd_cu,kd_mk_i,{p},kd_sm,{m},kd_shp,1)',
             'cost_e': f'=SUMIFS(kd_cu,kd_mk_i,{p},kd_sm,{m},kd_cu_e,1)', 'n_e': f'=COUNTIFS(kd_mk_i,{p},kd_sm,{m},kd_cu_e,1)',
             'acost': f'=SUMIFS(kd_acost,kd_mk_i,{p},kd_acm,{m},kd_shp,1)',
             'yfm': f'=SUMIFS(yf_amt,yf_p_i,{p},yf_mi,{m},yf_ok,1)',
             'paym': f'=-SUMIFS(zj_net,zj_p_i,{p},zj_eff,{CT["付货款"]},zj_mi,{m})',
             'n_unrec': f'=COUNTIFS(kd_mk_i,{p},kd_cu_e,1)', 'a_unrec': f'=SUMIFS(kd_cu,kd_mk_i,{p},kd_cu_e,1)'}
        f['used'] = (f'=IF(OR(ABS({g("ap1")})>=0.005,ABS({g("apy")})>=0.005,ABS({g("cost")})>=0.005,ABS({g("yfm")})>=0.005,'
                     f'ABS({g("paym")})>=0.005,{g("n_unrec")}>0),1,0)')
        for k, v in f.items():
            helper(ws, rr, c[k], v, GEN)
    cu_col = CL(len(WL_COLS) + 2)
    u = c['used']
    head(ws, 1, cu_col, 'cu', helper=True)
    for i in range(N_DW + 1):
        rr = 2 + i
        helper(ws, rr, cu_col, f'={u}{rr}' if i == 0 else f'={cu_col}{rr - 1}+{u}{rr}', INT)
    nm('wl_cu', loc(ws.title, cu_col, 2, 2 + N_DW))
    for k in ['p', 'name', 'type', 'ap1', 'apy', 'ap0', 'apo', 'cost', 'cost_e', 'n_e', 'acost', 'yfm', 'paym', 'n_unrec', 'a_unrec', 'used']:
        nm(f'wl_{k}', loc(ws.title, c[k], 2, 2 + N_DW))
    for j in range(N_PT):                           # 往来对象：往来单位 1..N_DW、员工 1001..、最后＝未指定 0
        rr = 2 + j
        g = lambda k: f'{c[k]}{rr}'
        if j < N_DW:
            q, qn, emp = str(j + 1), f'=INDEX(dw_name,{j + 1})&""', None
        elif j < N_DW + N_YG:
            e = j - N_DW + 1
            q, qn, emp = str(PARTY_EMP_OFF + e), f'=INDEX(yg_name,{e})&""', str(e)
        else:
            q, qn, emp = '0', '="（未指定）"', None
        helper(ws, rr, c['q'], int(q), INT)
        helper(ws, rr, c['qname'], qn, GEN)
        helper(ws, rr, c['or1'], f'={party_or(q, m, emp)}', GEN)
        helper(ws, rr, c['ory'], f'={party_or(q, "年初序", emp)}', GEN)
        helper(ws, rr, c['oro'], f'={party_or(q, "0", emp)}', GEN)
        zjm = '+'.join(f'SUMIFS(zj_net,zj_p_i,{q},zj_eff,{CT[x]},zj_mi,{m})' for x in ('预支借支', '往来款', '押金保证金'))
        helper(ws, rr, c['orm'], f'=-({zjm})' + (f'-SUMIFS(gz_adv,gz_e_i,{emp},gz_ok,1,gz_mi,{m})' if emp else ''), GEN)
        helper(ws, rr, c['qused'], f'=IF(OR(ABS({g("or1")})>=0.005,ABS({g("ory")})>=0.005,ABS({g("orm")})>=0.005),1,0)', INT)
    for k in ['q', 'qname', 'or1', 'ory', 'oro', 'orm', 'qused']:
        nm(f'wl_{k}', loc(ws.title, c[k], 2, 1 + N_PT))


# ===================================================================== 账户底稿（每个账户一行）
ZH_COLS = ['a', 'name', 'type', 'used', 'bo', 'by', 'b0', 'b1', 'inm', 'outm', 'sk_in', 'pt_m', 'alloc_m']
ZHc = dict(zip(ZH_COLS, _letters(len(ZH_COLS))))


def sheet_zh(ws):
    ws.sheet_state = 'hidden'
    c = ZHc
    for k, L_ in c.items():
        head(ws, 1, L_, k, helper=True)
    m = '月末序'
    for a in range(1, N_ACC + 1):
        rr = 1 + a
        g = lambda k: f'{c[k]}{rr}'
        f = {'a': a, 'name': f'=INDEX(ac_name,{a})&""', 'type': f'=INDEX(ac_acctype,{a})',
             'used': f'=IF(AND(INDEX(ac_accok,{a})=1,{g("name")}<>""),1,0)',
             'bo': f'=N(INDEX(ac_open,{a}))', 'by': f'={acct_bal(a, "年初序")}', 'b0': f'={acct_bal(a, "月初序")}', 'b1': f'={acct_bal(a, m)}',
             'inm': (f'=SUMIFS(zj_net,zj_acc_i,{a},zj_mi,{m},zj_net,">0")-SUMIFS(zj_net,zj_peer_i,{a},zj_mi,{m},zj_net,"<0")'
                     f'+SUMIFS(ls_wv,ls_acc_i,{a},ls_mi,{m},ls_wv,">0")'),
             'outm': (f'=-SUMIFS(zj_net,zj_acc_i,{a},zj_mi,{m},zj_net,"<0")+SUMIFS(zj_net,zj_peer_i,{a},zj_mi,{m},zj_net,">0")'
                      f'-SUMIFS(ls_wv,ls_acc_i,{a},ls_mi,{m},ls_wv,"<0")'),
             'sk_in': f'=SUMIFS(zj_net,zj_acc_i,{a},zj_mi,{m},zj_eff,{CT["销售收款"]})+SUMIFS(zj_net,zj_acc_i,{a},zj_mi,{m},zj_eff,{CT["退客户款"]})',
             'pt_m': f'=SUMIFS(zj_net,zj_acc_i,{a},zj_mi,{m},zj_eff,{CT["平台往来"]})',
             'alloc_m': f'=SUMIFS(kd_dep,kd_a1,{a},kd_m1,{m},kd_ok,1)+SUMIFS(kd_bal,kd_a2,{a},kd_m2,{m},kd_ok,1)'}
        for k, v in f.items():
            helper(ws, rr, c[k], v, GEN)
    for k in ZH_COLS:
        nm(f'zh_{k}', loc(ws.title, c[k], 2, 1 + N_ACC))
