"""A084 report book, hidden 底稿 sheets.
客户底稿 / 供应商底稿: one row per customer / supplier (same order as the entry book): 期初、本期、期末 for the 首页 period, the
invoice totals (only the sales / purchases that need an invoice), list flags and running counts (k-th listed = MATCH(k, 累计, 0)).
对账底稿: sort keys of the rows that go on the two 对账单 (date×100000 + row; money rows +50000, so on the same day the goods come
first)."""
from rbase84 import *

PD_COLS = [('i', '序'), ('name', '名称'), ('open', '开账期初'), ('tr0', '起日前交易'), ('cash0', '起日前收付'), ('bal0', '期初余额'),
           ('tr', '本期交易'), ('cash', '本期收付'), ('bal1', '期末余额'), ('inv0', '期初未开票'), ('need', '本期需开票'),
           ('invd', '本期已开票'), ('inv1', '期末未开票'), ('ninv', '本期发票张数'), ('last_inv', '最近开票'), ('cnt', '本期笔数'),
           ('last_tr', '最近交易'), ('last_cash', '最近收付'), ('settle', '结算方式'), ('contact', '联系人'), ('phone', '电话'),
           ('sqm', '本期平方数'), ('need_u', '默认要票'), ('act', '列应收应付'), ('act_inv', '列发票'), ('k', '累计'),
           ('k_inv', '累计·发票'), ('k_nm', '累计·名称'), ('dd', '下拉名称')]
PDc = cols_of(PD_COLS)
MONEY_KEYS = {'open', 'tr0', 'cash0', 'bal0', 'tr', 'cash', 'bal1', 'inv0', 'need', 'invd', 'inv1'}
DATE_KEYS = {'last_inv', 'last_tr', 'last_cash'}
TEXT_KEYS = {'name', 'settle', 'contact', 'phone', 'dd'}


def per(rng):
    """SUMIFS / COUNTIFS criteria: date inside the 首页 period"""
    return f'{rng},">="&起日,{rng},"<="&止日'


def side(r, kind):
    """the entry ranges one side uses: trade rows, money rows, invoices, party table"""
    kh = kind == 'kh'
    T = r.xs if kh else r.cg
    return dict(T=T, pi='cus_i' if kh else 'sup_i', cash=r.zj('recv' if kh else 'paid'), zi=r.zj('cus_i' if kh else 'sup_i'),
                F=r.xx if kh else r.jx, P=r.kh if kh else r.gy, kind_no=KIND['客户' if kh else '供应商'])


def build_pd(ws, r, kind):
    """客户底稿 (kind 'kh') / 供应商底稿 ('gy')"""
    kh = kind == 'kh'
    p = 'khd' if kh else 'gyd'
    S = side(r, kind)
    T, pi, cash, zi, F, P = S['T'], S['pi'], S['cash'], S['zi'], S['F'], S['P']
    C = PDc
    ws['A1'] = f'{"客户" if kh else "供应商"}底稿（隐藏）：每个{"客户" if kh else "供应商"}一行，期间＝首页的起止日期'
    for k, h in PD_COLS:
        head(ws, 5, C[k], h, helper=True)
    zd = r.zj('date_u')
    r1 = D0 + N_PT - 1
    for i in range(1, N_PT + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        trade = f'{T("amt_u")},{T(pi)},{i},{T("ok")},1'
        need = f'{trade},{T("inv_u")},1'
        invs = f'{F("total")},{F("party_i")},{i},{F("use")},1'
        f = {
            'i': i,
            'name': f'=TRIM(INDEX({P("name")},{i})&"")',
            'open': f'=N(INDEX({P("open")},{i}))',
            'tr0': f'=SUMIFS({trade},{T("date_u")},"<"&起日)',
            'cash0': f'=SUMIFS({cash},{zi},{i},{zd},"<"&起日)',
            'bal0': f'=ROUND({c("open")}+{c("tr0")}-{c("cash0")},2)',
            'tr': f'=SUMIFS({trade},{per(T("date_u"))})',
            'cash': f'=SUMIFS({cash},{zi},{i},{per(zd)})',
            'bal1': f'=ROUND({c("bal0")}+{c("tr")}-{c("cash")},2)',
            'inv0': (f'=ROUND(N(INDEX({P("inv0")},{i}))+SUMIFS({need},{T("date_u")},"<"&起日)'
                     f'-SUMIFS({invs},{F("date_u")},"<"&起日),2)'),
            'need': f'=SUMIFS({need},{per(T("date_u"))})',
            'invd': f'=SUMIFS({invs},{per(F("date_u"))})',
            'inv1': f'=ROUND({c("inv0")}+{c("need")}-{c("invd")},2)',
            'ninv': f'=COUNTIFS({F("first")},1,{F("party_i")},{i},{per(F("date_u"))})',
            'last_inv': f'=_xlfn.MAXIFS({F("date_u")},{F("party_i")},{i},{F("use")},1,{F("date_u")},"<="&止日)',
            'cnt': f'=COUNTIFS({T(pi)},{i},{T("ok")},1,{per(T("date_u"))})',
            'last_tr': f'=_xlfn.MAXIFS({T("date_u")},{T(pi)},{i},{T("ok")},1,{T("date_u")},"<="&止日)',
            'last_cash': f'=_xlfn.MAXIFS({zd},{zi},{i},{r.zj("kind")},{S["kind_no"]},{zd},"<="&止日)',
            'settle': f'=TRIM(INDEX({P("settle")},{i})&"")',
            'contact': f'=TRIM(INDEX({P("contact")},{i})&"")',
            'phone': f'=TRIM(INDEX({P("phone")},{i})&"")',
            'sqm': '=0' if kh else f'=SUMIFS({r.cg("sqm")},{r.cg("sup_i")},{i},{r.cg("ok")},1,{per(r.cg("date_u"))})',
            'need_u': f'=IF(TRIM(INDEX({P("need")},{i})&"")="否",0,1)',
            'act': (f'=IF(AND({c("name")}<>"",OR(ABS({c("bal0")})>0.005,{c("tr")}<>0,{c("cash")}<>0,ABS({c("bal1")})>0.005)),1,0)'),
            'act_inv': (f'=IF(AND({c("name")}<>"",OR(ABS({c("inv0")})>0.005,{c("need")}<>0,{c("invd")}<>0,ABS({c("inv1")})>0.005)),1,0)'),
            'k': f'={prev("k")}+{c("act")}',
            'k_inv': f'={prev("k_inv")}+{c("act_inv")}',
            'k_nm': f'={prev("k_nm")}+IF({c("name")}<>"",1,0)',
            'dd': f'=IFERROR(INDEX(${C["name"]}${D0}:${C["name"]}${r1},MATCH({i},${C["k_nm"]}${D0}:${C["k_nm"]}${r1},0)),"")',
        }
        for k, v in f.items():
            helper(ws, rr, C[k], v, MONEY if k in MONEY_KEYS else DATE if k in DATE_KEYS else None if k in TEXT_KEYS else
                   (QTY if k == 'sqm' else INT))
    for k, _ in PD_COLS:
        nm(f'{p}_{k}', loc(ws.title, C[k], D0, r1))
    # dropdown list on the 对账单 (names only, no blank lines)
    nm(f'{p}_dd_list', f"OFFSET('{ws.title}'!${C['dd']}${D0},0,0,MAX(1,MAX('{ws.title}'!${C['k_nm']}${D0}:${C['k_nm']}${r1})),1)")
    widths(ws, {C['name']: 16})


def build_dz(ws, r):
    """对账底稿: A = 客户对账单 rows, B = 供应商对账单 rows. Rows 1..N_XS take the 销售明细 / 采购明细 row of the same number, the next
    N_ZJ rows the 资金台帐 rows. Key = date×100000 + row (+50000 for money), "" when the row is not on the statement."""
    ws['A1'] = '对账底稿（隐藏）：对账单要列的行（排序键＝日期×100000＋行号，收付款＋50000；同一天先列货、再列钱）'
    head(ws, 5, 'A', '客户对账单', helper=True)
    head(ws, 5, 'B', '供应商对账单', helper=True)
    assert N_XS == N_CG and N_ZJ < 50000 and N_XS < 50000
    for i in range(1, N_XS + 1):
        rr = D0 + i - 1
        for colx, sh, cc, p, d0, d1 in (('A', XS, XSc, '选客户序', '客户对账起', '客户对账止'),
                                         ('B', CG, CGc, '选供应商序', '供应商对账起', '供应商对账止')):
            e = lambda k: r.cell(sh, cc[k], R0 + i - 1)
            pi = 'cus_i' if sh == XS else 'sup_i'
            helper(ws, rr, colx, f'=IF(AND({p}>0,N({e(pi)})={p},N({e("ok")})=1,N({e("date_u")})>={d0},N({e("date_u")})<={d1}),'
                                 f'{e("date_u")}*100000+{i},"")', INT)
    for j in range(1, N_ZJ + 1):
        rr = D0 + N_XS + j - 1
        e = lambda k: r.cell(ZJ, ZJc[k], R0 + j - 1)
        for colx, kd, pi, p, d0, d1 in (('A', KIND['客户'], 'cus_i', '选客户序', '客户对账起', '客户对账止'),
                                         ('B', KIND['供应商'], 'sup_i', '选供应商序', '供应商对账起', '供应商对账止')):
            helper(ws, rr, colx, f'=IF(AND({p}>0,N({e("kind")})={kd},N({e(pi)})={p},N({e("date_u")})>={d0},N({e("date_u")})<={d1}),'
                                 f'{e("date_u")}*100000+50000+{j},"")', INT)
    last = D0 + N_XS + N_ZJ - 1
    nm('dz_kh', loc(ws.title, 'A', D0, last))
    nm('dz_gy', loc(ws.title, 'B', D0, last))
    widths(ws, {'A': 14, 'B': 14})
