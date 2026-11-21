"""Shared pieces of the A091 report book (book 3): references into book 1 ([1] 进销存) and book 2 ([2] 资金台帐), the 首页 selectors
(年 B4 / 月 D4), the hidden lists (往来单位, 平台, 账户, 类别), and the 往来底稿 / 月度底稿 every report reads."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from base91 import *

B3 = 3
CTX = [None]


def ctx():
    return CTX[0]


def xr(name):
    """range of a book-1/book-2 name as the report book reaches it ('[1]表'!$A$8:$A$… or local in the merged copy)"""
    book, ref = NAMES[name]
    if book == 3:
        return name
    sheet = ref.split("'!")[0][1:]
    return ref.replace(f"'{sheet}'!", ctx().X(sheet))


def xc(name, i=1):
    """the i-th cell of a book-1/book-2 named range (absolute)"""
    book, ref = NAMES[name]
    sheet = ref.split("'!")[0][1:]
    a = ref.split('!')[1].replace('$', '').split(':')[0]
    col_ = ''.join(ch for ch in a if ch.isalpha())
    row = int(''.join(ch for ch in a if ch.isdigit()))
    return ctx().e(sheet, col_, row + i - 1)


def rcrit(name, cond):
    """criteria pair over an external range"""
    return f'{xr(name)},{cond}'


SUMIF_ST12 = lambda: f'{xr("批次_st")},">=1",{xr("批次_st")},"<=2"'


def S(sum_name, *pairs):
    """SUMIFS over book-1/2 ranges: pairs = (name, criterion) with criterion a formula text"""
    return 'SUMIFS(' + xr(sum_name) + ''.join(f',{xr(n)},{c}' for n, c in pairs) + ')'


def CN(*pairs):
    return 'COUNTIFS(' + ','.join(f'{xr(n)},{c}' for n, c in pairs) + ')'


def le(x):
    return f'"<="&{x}'


def gt(x):
    return f'">"&{x}'


def ge(x):
    return f'">="&{x}'


def lt(x):
    return f'"<"&{x}'


# ===================================================================== 报表列表 (hidden): lists and scalars
N_P = N_WL + 1                    # 往来底稿 rows: the 往来单位 rows + 1 (单位不在往来单位表里)
PU = N_P                          # the row of the unmatched bucket


def build_rlb(ws):
    ws.sheet_state = 'hidden'
    ws['A1'] = '报表列表（从进销存、资金台帐读过来的清单和日期）'
    ws['A1'].font = F_SECTION

    def prow(i, rr, c):
        return {'name': f'={xc("wl_name", i)}&""', 't': f'=N({xc("wl_t", i)})',
                'ok': f'=IF(AND({c("name")}<>"",N({xc("wl_dup", i)})=0),1,0)',
                'days': f'=IF(ISNUMBER({ctx().e(WL, WLc["days"], R0 + i - 1)}),{ctx().e(WL, WLc["days"], R0 + i - 1)},30)'}
    table(ws, 'rp', ['name', 't', 'ok', 'days'], N_WL, prow, B3, text_keys=('name',), c0=1)

    def plrow(i, rr, c):
        fr = lambda cond: f'SUMIFS({xr("rk_fr")},{xr("rk_pf")},{i},{cond})'
        return {'name': f'={ctx().e(JC, PTc["name"], JR0 + i - 1)}&""', 'party': f'=N({xc("平台_party", i)})',
                'fm': f'={fr(xr("rk_dk") + "," + le("月末"))}', 'fy': f'={fr(xr("rk_dk") + "," + le("年初点"))}',
                'fb': f'={fr(xr("rk_dk") + "," + le("月初前"))}'}
    table(ws, 'rpl', ['name', 'party', 'fm', 'fy', 'fb'], N_PT, plrow, B3, text_keys=('name',), c0=6)

    def arow(i, rr, c):
        return {'name': f'={xc("zca_name", i)}&""', 'ok': f'=N({xc("zca_ok", i)})', 'open': f'=N({xc("zca_open", i)})',
                'tp': f'=N({xc("zca_tp", i)})'}
    table(ws, 'ra', ['name', 'ok', 'open', 'tp'], N_ACC, arow, B3, text_keys=('name',), c0=12)

    def crow(i, rr, c):
        return {'name': f'={xc("zcc_name", i)}&""', 'ok': f'=N({xc("zcc_ok", i)})', 't': f'=N({xc("zcc_t", i)})',
                'it': f'=N({xc("zcc_it", i)})'}
    table(ws, 'rcat', ['name', 'ok', 't', 'it'], N_CAT, crow, B3, text_keys=('name',), c0=17)
    H = q(HOME)
    items = [
        ('报_开账', f'=N({xc("开账")})', DATE_CN),
        ('报_公司名', f'={ctx().e(JC, "B", SET["name"])}&""', GEN),
        ('报_发站', f'={ctx().e(JC, "B", SET["station"])}&""', GEN),
        ('报_铁路p', f'=IFERROR(MATCH({esc(tr(ctx().e(JC, "B", SET["railto"])))},rp_name,0),0)', '0'),
        ('报_站台p', f'=IFERROR(MATCH({esc(tr(ctx().e(JC, "B", SET["stto"])))},rp_name,0),0)', '0'),
        ('报_最后日', f'=MAX(N({xc("最后日")}),IFERROR(_xlfn.MAXIFS({xr("zc_d")},{xr("zc_cls")},"<11"),0),报_开账)', DATE_CN),
        ('选年', f'=IF(ISNUMBER({H}$B$4),INT({H}$B$4),YEAR(报_最后日))', '0'),
        ('选月', f'=IF(ISNUMBER({H}$D$4),MAX(1,MIN(12,INT({H}$D$4))),IF(ISNUMBER({H}$B$4),12,MONTH(报_最后日)))', '0'),
        ('月初', '=DATE(选年,选月,1)', DATE_CN),
        ('月末', '=EOMONTH(月初,0)', DATE_CN),
        ('月初前', '=MAX(月初,报_开账)-1', DATE_CN),
        ('年初点', '=MAX(DATE(选年,1,1),报_开账)-1', DATE_CN),
        ('开账mi', '=YEAR(报_开账)*12+MONTH(报_开账)', '0'),
        ('选k', '=选年*12+选月-开账mi+1', '0'),
        ('期间', '=选年&"年"&选月&"月"', GEN),
    ]
    hidden_names(ws, items, 'V', 'W', B3, row0=2)
    widths(ws, {'V': 12, 'W': 14})
    nm('L_报往来', NAMES['rp_name'][1], B3)


# ===================================================================== 往来底稿 (one row per 往来单位, the last row = 单位不在表里)
WD_KEYS = ['name', 't', 'ok', 'cls', 'h0', 'o0', 'l0', 'np0', 'ni0',
           'hm', 'hy', 'hb', 'om', 'oy', 'lm', 'ly',
           'sale_m', 'buy_m', 'fee_m', 'cash_m', 'adj_m',
           'sale_c', 'buyinv_c', 'jx_c', 'xx_c', 'np', 'ni', 'due', 'f_ar', 'c_ar', 'f_ap', 'c_ap', 'f_jx', 'c_jx', 'f_xx', 'c_xx',
           'f_kh', 'c_kh']


FCOL = {'月末': 'fm', '年初点': 'fy', '月初前': 'fb'}


def h_at(p, X):
    """the 货款 balance of 往来单位 p at day X (one of 月末 / 年初点 / 月初前), formula text"""
    st12 = f'{xr("批次_st")},">=1",{xr("批次_st")},"<=2"'
    cus = f'{xr("批次_cus_i")},IF({p}={PU},0,{p})'
    sale = f'SUMIFS({xr("批次_rev")},{cus},{st12},{xr("批次_cd")},{le(X)})'
    out2 = f'SUMIFS({xr("批次_ccf")},{cus},{xr("批次_typ")},2,{xr("批次_date")},{le(X)})'
    buy = f'SUMIFS({xr("rk_amt")},{xr("rk_pt")},IF({p}={PU},0,{p}),{xr("rk_dk")},{le(X)})'
    frt_p = f'SUMIF(rpl_party,{p},rpl_{FCOL[X]})'
    fee = (f'(IF({p}=报_铁路p,SUMIFS({xr("批次_rail")},{xr("批次_cd")},{le(X)},{xr("批次_used")},1),0)'
           f'+IF({p}=报_站台p,SUMIFS({xr("批次_stn")},{xr("批次_cd")},{le(X)},{xr("批次_used")},1),0))')
    cash = (f'SUMIFS({xr("zc_net")},{xr("zc_p")},IF({p}={PU},-1,{p}),{xr("zc_cls")},">=1",{xr("zc_cls")},"<=2",'
            f'{xr("zc_d")},{le(X)},{xr("zc_d")},{ge("报_开账")})')
    adj = (f'(SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},2,{xr("zt_err")},0,{xr("zt_d")},{le(X)})'
           f'-SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},1,{xr("zt_err")},0,{xr("zt_d")},{le(X)})'
           f'-SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},3,{xr("zt_err")},0,{xr("zt_d")},{le(X)}))')
    return f'({sale}+{out2}-{buy}-{frt_p}-{fee}-{cash}+{adj})'


def h_unmatched(X):
    """trade amounts whose 往来单位 is not in the table (purchases with no 结算单位, freight with no platform party, sales with
    no customer, fees with no 铁路/站台 party)"""
    st12 = f'{xr("批次_st")},">=1",{xr("批次_st")},"<=2"'
    sale = f'SUMIFS({xr("批次_rev")},{xr("批次_cus_i")},0,{xr("批次_used")},1,{st12},{xr("批次_cd")},{le(X)})'
    out2 = f'SUMIFS({xr("批次_ccf")},{xr("批次_cus_i")},0,{xr("批次_used")},1,{xr("批次_typ")},2,{xr("批次_date")},{le(X)})'
    buy = f'SUMIFS({xr("rk_amt")},{xr("rk_pt")},0,{xr("rk_dk")},{le(X)})'
    frt0 = f'SUMIFS({xr("rk_fr")},{xr("rk_pf")},"<=0",{xr("rk_dk")},{le(X)})'
    frtq = f'SUMIFS(rpl_{FCOL[X]},rpl_party,0,rpl_name,"<>")'
    fee = (f'(IF(报_铁路p=0,SUMIFS({xr("批次_rail")},{xr("批次_cd")},{le(X)},{xr("批次_used")},1),0)'
           f'+IF(报_站台p=0,SUMIFS({xr("批次_stn")},{xr("批次_cd")},{le(X)},{xr("批次_used")},1),0))')
    return f'({sale}+{out2}-{buy}-{frt0}-{frtq}-{fee})'


def build_wd(ws):
    ws.sheet_state = 'hidden'

    def row(i, rr, c):
        p = f'{i}'
        um = i == PU
        q0 = lambda it: f'SUMIFS({xr("zq_amt")},{xr("zq_p")},{p},{xr("zq_it")},{QI[it]},{xr("zq_err")},0)'
        okc = c('ok')
        z = lambda body: f'=IF({okc}=0,0,{body})'
        f = {
            'name': '="（单位不在往来单位表里）"' if um else f'=INDEX(rp_name,{i})',
            't': '=0' if um else f'=INDEX(rp_t,{i})',
            'ok': '=1' if um else f'=INDEX(rp_ok,{i})',
            'cls': '=3' if um else f'=IF({c("t")}=1,1,2)',
            'h0': '=0' if um else z(f'{q0("应收账款")}+{q0("预付账款")}-{q0("应付账款")}-{q0("预收账款")}'),
            'o0': '=0' if um else z(f'{q0("其他应收")}-{q0("其他应付")}'),
            'l0': '=0' if um else z(q0('借款')),
            'np0': '=0' if um else z(q0('未收票（进项）')),
            'ni0': '=0' if um else z(q0('未开票（销项）')),
        }
        for k, X in (('hm', '月末'), ('hy', '年初点'), ('hb', '月初前')):
            f[k] = f'={h_unmatched(X)}' if um else z(f'{c("h0")}+{h_at(p, X)}')
        for k, X in (('om', '月末'), ('oy', '年初点')):
            o = (f'SUMIFS({xr("zc_net")},{xr("zc_p")},{p},{xr("zc_cls")},5,{xr("zc_d")},{le(X)},{xr("zc_d")},{ge("报_开账")})')
            oadj = f'SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},4,{xr("zt_err")},0,{xr("zt_d")},{le(X)})'
            f[k] = '=0' if um else z(f'{c("o0")}-{o}-{oadj}')
        for k, X in (('lm', '月末'), ('ly', '年初点')):
            l_ = f'SUMIFS({xr("zc_net")},{xr("zc_p")},{p},{xr("zc_cls")},6,{xr("zc_d")},{le(X)},{xr("zc_d")},{ge("报_开账")})'
            f[k] = '=0' if um else z(f'{c("l0")}+{l_}')
        # flows of the month (月初前 … 月末)
        st12 = f'{xr("批次_st")},">=1",{xr("批次_st")},"<=2"'
        pm = lambda rng_: f'{xr(rng_)},">"&月初前,{xr(rng_)},"<="&月末'
        if um:
            for k in ('sale_m', 'buy_m', 'fee_m', 'cash_m', 'adj_m', 'sale_c', 'buyinv_c', 'jx_c', 'xx_c', 'np', 'ni', 'due'):
                f[k] = '=0'
        else:
            frt_m = f'(SUMIF(rpl_party,{p},rpl_fm)-SUMIF(rpl_party,{p},rpl_fb))'
            f.update({
                'sale_m': z(f'SUMIFS({xr("批次_rev")},{xr("批次_cus_i")},{p},{st12},{pm("批次_cd")})'
                            f'+SUMIFS({xr("批次_ccf")},{xr("批次_cus_i")},{p},{xr("批次_typ")},2,{pm("批次_date")})'),
                'buy_m': z(f'SUMIFS({xr("rk_amt")},{xr("rk_pt")},{p},{pm("rk_dk")})+{frt_m}'),
                'fee_m': z(f'IF({p}=报_铁路p,SUMIFS({xr("批次_rail")},{xr("批次_used")},1,{pm("批次_cd")}),0)'
                           f'+IF({p}=报_站台p,SUMIFS({xr("批次_stn")},{xr("批次_used")},1,{pm("批次_cd")}),0)'),
                'cash_m': z(f'SUMIFS({xr("zc_net")},{xr("zc_p")},{p},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=2",{pm("zc_d")})'),
                'adj_m': z(f'SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},2,{xr("zt_err")},0,{pm("zt_d")})'
                           f'-SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},1,{xr("zt_err")},0,{pm("zt_d")})'
                           f'-SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},3,{xr("zt_err")},0,{pm("zt_d")})'),
                # invoices: what should have come (开账 … 月末) and what came
                'sale_c': z(f'SUMIFS({xr("批次_rev")},{xr("批次_cus_i")},{p},{xr("批次_st")},1,{xr("批次_cd")},{le("月末")})'),
                'buyinv_c': z(f'SUMIFS({xr("rk_amt")},{xr("rk_pt")},{p},{xr("rk_dk")},{le("月末")})'
                              f'+SUMIF(rpl_party,{p},rpl_fm)'
                              f'+IF({p}=报_铁路p,SUMIFS({xr("批次_rail")},{xr("批次_cd")},{le("月末")},{xr("批次_used")},1),0)'
                              f'+IF({p}=报_站台p,SUMIFS({xr("批次_stn")},{xr("批次_cd")},{le("月末")},{xr("批次_used")},1),0)'),
                'jx_c': z(f'SUMIFS({xr("jx_total")},{xr("jx_party_i")},{p},{xr("jx_use")},1,{xr("jx_date_u")},{le("月末")})'),
                'xx_c': z(f'SUMIFS({xr("xx_total")},{xr("xx_party_i")},{p},{xr("xx_use")},1,{xr("xx_date_u")},{le("月末")})'),
                'np': f'={c("np0")}+{c("buyinv_c")}-{c("jx_c")}',
                'ni': f'={c("ni0")}+{c("sale_c")}-{c("xx_c")}',
                # 超期: what is still owed beyond the 账期 (the sales of the last 账期 days are not due yet)
                'due': z(f'MAX(0,{c("hm")}-SUMIFS({xr("批次_rev")},{xr("批次_cus_i")},{p},{st12},{xr("批次_cd")},{le("月末")},'
                         f'{xr("批次_cd")},">"&(月末-INDEX(rp_days,{p}))))'),
            })
        cum = lambda flag: f'={c(flag)}' if i == 1 else f'={c(flag)}+{CL(1 + WD_KEYS.index("c" + flag[1:]))}{rr - 1}'
        f['f_ar'] = f'=IF(AND({okc}=1,{c("t")}=1,OR(ABS({c("hb")})>0.005,ABS({c("hm")})>0.005,ABS({c("sale_m")})>0.005,ABS({c("cash_m")})>0.005)),1,0)'
        f['f_ap'] = f'=IF(AND({okc}=1,{i}<{PU},{c("t")}<>1,OR(ABS({c("hb")})>0.005,ABS({c("hm")})>0.005,ABS({c("buy_m")}+{c("fee_m")})>0.005,ABS({c("cash_m")})>0.005)),1,0)'
        f['f_jx'] = f'=IF(AND({okc}=1,{c("t")}<>1,OR(ABS({c("np")})>0.005,ABS({c("jx_c")})>0.005,ABS({c("buyinv_c")})>0.005)),1,0)'
        f['f_xx'] = f'=IF(AND({okc}=1,OR(ABS({c("ni")})>0.005,ABS({c("xx_c")})>0.005,ABS({c("sale_c")})>0.005)),1,0)'
        f['f_kh'] = (f'=IF(AND({okc}=1,{i}<{PU},'
                     f'COUNTIFS({xr("批次_cus_i")},{p},{xr("批次_cd")},">="&DATE(选年,1,1),{xr("批次_cd")},"<="&DATE(选年,12,31))>0),1,0)')
        for k in ('ar', 'ap', 'jx', 'xx', 'kh'):
            f['c_' + k] = cum('f_' + k)
        return f
    table(ws, 'wd', WD_KEYS, N_P, row, B3, text_keys=('name',), title_text='往来底稿（一个往来单位一行，最后一行＝单位不在表里）')


# ===================================================================== 月度底稿 (one row per month from the 开账 month)
MD_KEYS = ['ms', 'me', 'y', 'mo', 'rev', 'coal', 'frt', 'rail', 'stn', 'loss', 'cadj', 'cost', 'gp'] + \
          [f'pl{k}' for k in range(1, len(PL_ITEMS) + 1)] + ['bad', 'profit', 'qty', 'nb']


def build_md(ws):
    ws.sheet_state = 'hidden'

    def row(m, rr, c):
        ms, me = c('ms'), c('me')
        inm = lambda rng_: f'{xr(rng_)},">="&{ms},{xr(rng_)},"<="&{me}'
        st12 = f'{xr("批次_st")},">=1",{xr("批次_st")},"<=2"'
        b = lambda key, extra: f'SUMIFS({xr("批次_" + key)},{extra},{inm("批次_cd")})'
        f = {
            'ms': f'=DATE(YEAR(报_开账),MONTH(报_开账)+{m - 1},1)',
            'me': f'=EOMONTH({ms},0)',
            'y': f'=YEAR({ms})', 'mo': f'=MONTH({ms})',
            'rev': (f'={b("rev", st12)}-SUMIFS({xr("zt_amt")},{xr("zt_tt")},1,{xr("zt_err")},0,{inm("zt_d")})'),
            'coal': f'={b("cc", st12)}',
            'frt': f'={b("cf", st12)}',
            'rail': f'={b("rail", st12)}+{b("rail", xr("批次_typ") + ",\">=2\"")}',
            'stn': f'={b("stn", st12)}+{b("stn", xr("批次_typ") + ",\">=2\"")}',
            'loss': f'=SUMIFS({xr("批次_ccf")},{xr("批次_typ")},3,{inm("批次_date")})',
            'cadj': f'=-SUMIFS({xr("zt_amt")},{xr("zt_tt")},2,{xr("zt_err")},0,{inm("zt_d")})',
            'cost': f'={c("coal")}+{c("frt")}+{c("rail")}+{c("stn")}+{c("loss")}+{c("cadj")}',
            'gp': f'={c("rev")}-{c("cost")}',
            'qty': f'={b("qty", st12)}',
            'nb': f'=COUNTIFS({xr("批次_st")},">=1",{xr("批次_st")},"<=2",{inm("批次_cd")})',
        }
        for k in range(1, len(PL_ITEMS) + 1):
            net = (f'(SUMIFS({xr("zc_net")},{xr("zc_cls")},3,{xr("zc_it")},{k},{inm("zc_d")},{xr("zc_d")},{ge("报_开账")})'
                   f'+SUMIFS({xr("zc_net")},{xr("zc_cls")},4,{xr("zc_it")},{k},{inm("zc_d")},{xr("zc_d")},{ge("报_开账")}))')
            v = net if k in PL_INCOME else f'-{net}'
            if PL_ITEMS[k - 1] == '营业外支出':
                v += f'+SUMIFS({xr("zt_amt")},{xr("zt_tt")},">=3",{xr("zt_err")},0,{inm("zt_d")})'
            f[f'pl{k}'] = f'={v}'
        exp = '+'.join(f'{c("pl" + str(k))}' for k in range(1, len(PL_ITEMS) + 1) if k not in PL_INCOME)
        inc = '+'.join(f'{c("pl" + str(k))}' for k in PL_INCOME)
        f['bad'] = '=0'
        f['profit'] = f'={c("gp")}+{inc}-({exp})'
        return f
    table(ws, 'md', MD_KEYS, NM, row, B3, fmts={'ms': DATE_CN, 'me': DATE_CN, 'y': '0', 'mo': '0'},
          title_text='月度底稿（开账那个月起，一个月一行）')


def mval(key, kexpr):
    """the value of a month row (k = 1..NM) or 0"""
    return f'IF(AND({kexpr}>=1,{kexpr}<={NM}),INDEX(md_{key},{kexpr}),0)'


def year_sum(key, upto=True):
    return (f'SUMIFS(md_{key},md_y,选年,md_mo,"<="&选月)' if upto else f'SUMIFS(md_{key},md_y,选年)')


def cum_to(key, X):
    """sum of the month rows ending on or before X (X a month end or the day before 开账 / a year)"""
    return f'SUMIFS(md_{key},md_me,"<="&{X})'
