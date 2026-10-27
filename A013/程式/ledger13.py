"""A013 report book, hidden 底稿 sheets.
单位底稿: one row per 往来单位 (same order as the entry book): 货款 (h, 正＝对方欠我们) at 开账 / 年初 / 月初 / 月末, what moved in
          the 首页 month and year, 其他往来 (o), list flags and running counts (k-th listed = MATCH(k, 累计, 0)), dropdown lists.
月度底稿: row 0 = from 开账 to the day before 年初, rows 1..12 = the months of the 首页 year: every line of the 利润表.
结算底稿: sort keys of the rows on the 客户结算单 (date×100000 + row; money rows +50000, paid-to-plant rows +90000).
厂商底稿: the orders of the chosen plant and period grouped by 产品 + 配方价 (group id = 产品序×1E7 + 配方价×100), and the sort keys of
          its 杂项 and payment rows."""
from rbase13 import *

GID = 10 ** 7

DWD_COLS = [('i', '序'), ('name', '名称'), ('type_i', '类型码'), ('full', '全称'), ('phone', '电话'), ('h0', '开账期初货款'),
            ('o0', '开账期初其他往来'), ('py_d', '年初前货款变动'), ('pm_d', '月初前货款变动'),
            ('y_sale', '本年销售'), ('y_chg', '本年应付增加'), ('y_cash', '本年收付净额（收为正）'), ('y_zfc', '本年客户直付'),
            ('y_zfm', '本年直付收到'), ('m_sale', '本月销售'), ('m_qty', '本月饲料吨数'), ('m_cost', '本月厂商加工'), ('m_misc', '本月杂项'),
            ('m_buy', '本月采购'), ('m_chg', '本月应付增加'), ('m_cash', '本月收付净额'), ('m_zfc', '本月客户直付'), ('m_zfm', '本月直付收到'),
            ('m_camt', '本月有配方价的货款'), ('m_ocost', '本月订单厂商金额'), ('y_qty', '本年饲料吨数'), ('y_camt', '本年有配方价的货款'),
            ('y_ocost', '本年订单厂商金额'),
            ('h_y0', '年初货款'), ('h_m0', '月初货款'), ('h_m1', '月末货款'), ('o_y0', '年初其他往来'), ('o_m1', '月末其他往来'),
            ('unpaid', '未收订单金额（当前）'), ('n_unpaid', '未收订单笔数'), ('last_ord', '最近订货'), ('last_cash', '最近收付'),
            ('act_ar', '列应收'), ('act_ap', '列应付'), ('k_ar', '累计·应收'), ('k_ap', '累计·应付'), ('kc', '累计·客户'),
            ('cus_dd', '客户下拉'), ('km', '累计·厂商'), ('mfr_dd', '厂商下拉')]
DWDc = cols_of(DWD_COLS)
DWD_TEXT = {'name', 'full', 'phone', 'cus_dd', 'mfr_dd'}
DWD_DATE = {'last_ord', 'last_cash'}
DWD_INT = {'i', 'type_i', 'n_unpaid', 'act_ar', 'act_ap', 'k_ar', 'k_ap', 'kc', 'km'}

YDD_COLS = [('m', '月'), ('d0', '起'), ('d1', '止'), ('s1', '饲料销售'), ('s2', '商品销售'), ('s3', '其他销售'), ('sales', '营业收入'),
            ('qty', '饲料吨数'), ('c_mfr', '厂商加工（配方价）'), ('c_misc', '厂商杂项'), ('c_mat', '自购原料商品'), ('c_pack', '包装标签'),
            ('c_frt', '原料运费装卸'), ('st1', '期末结存'), ('st0', '期初结存'), ('d_st', '结存增加'), ('cogs', '营业成本'),
            ('gross', '毛利'), ('e_sell', '销售费用'), ('e_admin', '管理费用'), ('e_fin', '财务费用'), ('e_tax', '税金及附加'),
            ('oth', '其他收入'), ('pbt', '利润总额'), ('e_it', '所得税'), ('net', '净利润'), ('og', '订单毛利'),
            ('nc_n', '没配方价笔数'), ('nc_q', '没配方价数量'), ('nc_amt', '没配方价的货款'), ('cash_in', '收入（不含内部转账）'),
            ('cash_out', '支出（不含内部转账）')]
YDDc = cols_of(YDD_COLS)
YDD_N = 13                # row 0 (年前) + 12 months


def per(rng, lo, hi):
    """SUMIFS / COUNTIFS criteria: date between lo and hi (both included)"""
    return f'{rng},">="&{lo},{rng},"<="&{hi}'


def before(rng, d):
    return f'{rng},"<"&{d}'


def h_moves(r, i, crit):
    """the pieces that move one unit's 货款 (h); crit(rng) gives the date criteria for a date_u range"""
    return dict(
        sale=f'SUMIFS({r.dh("amt_u")},{r.dh("cus_i")},{i},{crit(r.dh("date_u"))})',
        cost=f'SUMIFS({r.dh("cost_u")},{r.dh("mfr_i")},{i},{crit(r.dh("date_u"))})',
        misc=f'SUMIFS({r.zx("amt_u")},{r.zx("mfr_i")},{i},{crit(r.zx("date_u"))})',
        buy=f'SUMIFS({r.cg("amt_u")},{r.cg("sup_i")},{i},{crit(r.cg("date_u"))})',
        cash=f'-SUMIFS({r.zj("h")},{r.zj("unit_i")},{i},{crit(r.zj("date_u"))})',
        zfc=f'SUMIFS({r.zf("amt_u")},{r.zf("cus_i")},{i},{crit(r.zf("date_u"))})',
        zfm=f'SUMIFS({r.zf("amt_u")},{r.zf("mfr_i")},{i},{crit(r.zf("date_u"))})',
    )


def h_delta(m):
    return f'{m["sale"]}-{m["cost"]}-{m["misc"]}-{m["buy"]}-({m["cash"]})-{m["zfc"]}+{m["zfm"]}'


def build_dwd(ws, r):
    C = DWDc
    ws['A1'] = '单位底稿（隐藏）：每个往来单位一行；货款正数＝对方欠我们，负数＝我们欠对方；月份看首页'
    for k, h in DWD_COLS:
        head(ws, 5, C[k], h, helper=True)
    r1 = D0 + N_DW - 1
    for i in range(1, N_DW + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        py = h_moves(r, i, lambda rng: before(rng, '年初'))
        pm = h_moves(r, i, lambda rng: before(rng, '月初'))
        yr = h_moves(r, i, lambda rng: per(rng, '年初', '月末'))
        mo = h_moves(r, i, lambda rng: per(rng, '月初', '月末'))
        rng_ = lambda k: f'${C[k]}${D0}:${C[k]}${r1}'
        f = {
            'i': i,
            'name': f'=TRIM(INDEX({r.dw("name")},{i})&"")',
            'type_i': f'=N(INDEX({r.dw("type_i")},{i}))',
            'full': f'=INDEX({r.dw("full_u")},{i})&""',
            'phone': f'=TRIM(INDEX({r.dw("phone")},{i})&"")',
            'h0': f'=N(INDEX({r.dw("h0")},{i}))',
            'o0': f'=IF({c("name")}="",0,N(INDEX({r.dw("open_o")},{i})))',
            'py_d': f'=IF({c("name")}="",0,{h_delta(py)})',
            'pm_d': f'=IF({c("name")}="",0,{h_delta(pm)})',
            'y_sale': f'=IF({c("name")}="",0,{yr["sale"]})',
            'y_chg': f'=IF({c("name")}="",0,{yr["cost"]}+{yr["misc"]}+{yr["buy"]})',
            'y_cash': f'=IF({c("name")}="",0,{yr["cash"]})',
            'y_zfc': f'=IF({c("name")}="",0,{yr["zfc"]})',
            'y_zfm': f'=IF({c("name")}="",0,{yr["zfm"]})',
            'm_sale': f'=IF({c("name")}="",0,{mo["sale"]})',
            'm_qty': (f'=IF({c("name")}="",0,SUMIFS({r.dh("qty_u")},{r.dh("cus_i")},{i},{r.dh("ok")},1,{r.dh("cat_i")},{CPT["饲料"]},'
                      f'{per(r.dh("date_u"), "月初", "月末")}))'),
            'm_cost': f'=IF({c("name")}="",0,{mo["cost"]})',
            'm_misc': f'=IF({c("name")}="",0,{mo["misc"]})',
            'm_buy': f'=IF({c("name")}="",0,{mo["buy"]})',
            'm_chg': f'={c("m_cost")}+{c("m_misc")}+{c("m_buy")}',
            'm_cash': f'=IF({c("name")}="",0,{mo["cash"]})',
            'm_zfc': f'=IF({c("name")}="",0,{mo["zfc"]})',
            'm_zfm': f'=IF({c("name")}="",0,{mo["zfm"]})',
            'm_camt': f'=IF({c("name")}="",0,SUMIFS({r.dh("amt_u")},{r.dh("cus_i")},{i},{r.dh("cost_ok")},1,{per(r.dh("date_u"), "月初", "月末")}))',
            'm_ocost': f'=IF({c("name")}="",0,SUMIFS({r.dh("cost_u")},{r.dh("cus_i")},{i},{per(r.dh("date_u"), "月初", "月末")}))',
            'y_qty': (f'=IF({c("name")}="",0,SUMIFS({r.dh("qty_u")},{r.dh("cus_i")},{i},{r.dh("ok")},1,{r.dh("cat_i")},{CPT["饲料"]},'
                      f'{per(r.dh("date_u"), "年初", "月末")}))'),
            'y_camt': f'=IF({c("name")}="",0,SUMIFS({r.dh("amt_u")},{r.dh("cus_i")},{i},{r.dh("cost_ok")},1,{per(r.dh("date_u"), "年初", "月末")}))',
            'y_ocost': f'=IF({c("name")}="",0,SUMIFS({r.dh("cost_u")},{r.dh("cus_i")},{i},{per(r.dh("date_u"), "年初", "月末")}))',
            'h_y0': f'=ROUND({c("h0")}+{c("py_d")},2)',
            'h_m0': f'=ROUND({c("h0")}+{c("pm_d")},2)',
            'h_m1': f'=ROUND({c("h_m0")}+{c("m_sale")}-{c("m_chg")}-{c("m_cash")}-{c("m_zfc")}+{c("m_zfm")},2)',
            'o_y0': f'=IF({c("name")}="",0,ROUND({c("o0")}+SUMIFS({r.zj("o")},{r.zj("unit_i")},{i},{before(r.zj("date_u"), "年初")}),2))',
            'o_m1': f'=IF({c("name")}="",0,ROUND({c("o0")}+SUMIFS({r.zj("o")},{r.zj("unit_i")},{i},{r.zj("date_u")},"<="&月末),2))',
            'unpaid': f'=IF({c("name")}="",0,SUMIFS({r.dh("unpaid")},{r.dh("cus_i")},{i}))',
            'n_unpaid': f'=IF({c("name")}="",0,COUNTIFS({r.dh("cus_i")},{i},{r.dh("unpaid")},">0.005"))',
            'last_ord': f'=IF({c("name")}="",0,_xlfn.MAXIFS({r.dh("date_u")},{r.dh("cus_i")},{i},{r.dh("ok")},1,{r.dh("date_u")},"<="&月末))',
            'last_cash': (f'=IF({c("name")}="",0,_xlfn.MAXIFS({r.zj("date_u")},{r.zj("unit_i")},{i},{r.zj("kind")},{KIND["收付款"]},'
                          f'{r.zj("date_u")},"<="&月末))'),
            'act_ar': (f'=IF(AND({c("name")}<>"",{c("type_i")}={DWT["客户"]},OR(ABS({c("h_y0")})>0.005,{c("y_sale")}<>0,{c("y_cash")}<>0,'
                       f'{c("y_zfc")}<>0,{c("y_chg")}<>0,{c("y_zfm")}<>0,ABS({c("h_m1")})>0.005)),1,0)'),
            'act_ap': (f'=IF(AND({c("name")}<>"",{c("type_i")}<>{DWT["客户"]},OR(ABS({c("h_y0")})>0.005,{c("y_chg")}<>0,{c("y_cash")}<>0,'
                       f'{c("y_zfm")}<>0,{c("y_sale")}<>0,{c("y_zfc")}<>0,ABS({c("h_m1")})>0.005)),1,0)'),
            'k_ar': f'={prev("k_ar")}+{c("act_ar")}',
            'k_ap': f'={prev("k_ap")}+{c("act_ap")}',
            'kc': f'={prev("kc")}+IF(AND({c("name")}<>"",{c("type_i")}={DWT["客户"]}),1,0)',
            'cus_dd': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("kc")},0))&"","")',
            'km': f'={prev("km")}+IF(AND({c("name")}<>"",{c("type_i")}={DWT["生产厂商"]}),1,0)',
            'mfr_dd': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("km")},0))&"","")',
        }
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in DWD_TEXT else DATE if k in DWD_DATE else INT if k in DWD_INT else MONEY)
    for k, _ in DWD_COLS:
        nm(f'dwd_{k}', loc(ws.title, C[k], D0, r1))
    nm('dwd_cus_list', f"OFFSET('{ws.title}'!${C['cus_dd']}${D0},0,0,MAX(1,MAX('{ws.title}'!${C['kc']}${D0}:${C['kc']}${r1})),1)")
    nm('dwd_mfr_list', f"OFFSET('{ws.title}'!${C['mfr_dd']}${D0},0,0,MAX(1,MAX('{ws.title}'!${C['km']}${D0}:${C['km']}${r1})),1)")
    widths(ws, {C['name']: 16})


def build_ydd(ws, r):
    C = YDDc
    ws['A1'] = '月度底稿（隐藏）：第一行＝开账到首页年份年初前一天，下面 12 行＝首页年份每个月；利润表每一行'
    for k, h in YDD_COLS:
        head(ws, 5, C[k], h, helper=True)
    plc = lambda k: f'SUMIFS({r.zj("pl_amt")},{r.zj("pl_i")},{PL[k]},{{dz}})'
    for n in range(YDD_N):
        rr = D0 + n
        c = lambda k: f'{C[k]}{rr}'
        d0, d1 = c('d0'), c('d1')
        P = lambda rng: per(rng, d0, d1)
        zjp = lambda k: plc(k).replace('{dz}', P(r.zj('date_u')))
        f = {
            'm': n,
            'd0': '=开账日期' if n == 0 else f'=DATE(选年,{n},1)',
            'd1': '=年初-1' if n == 0 else f'=DATE(选年,{n + 1},0)',
            's1': f'=SUMIFS({r.dh("amt_u")},{r.dh("cat_i")},{CPT["饲料"]},{P(r.dh("date_u"))})',
            's2': f'=SUMIFS({r.dh("amt_u")},{r.dh("cat_i")},{CPT["商品"]},{P(r.dh("date_u"))})',
            's3': f'=SUMIFS({r.dh("amt_u")},{r.dh("cat_i")},{CPT["其他"]},{P(r.dh("date_u"))})',
            'sales': f'={c("s1")}+{c("s2")}+{c("s3")}',
            'qty': f'=SUMIFS({r.dh("qty_u")},{r.dh("ok")},1,{r.dh("cat_i")},{CPT["饲料"]},{P(r.dh("date_u"))})',
            'c_mfr': f'=SUMIFS({r.dh("cost_u")},{P(r.dh("date_u"))})',
            'c_misc': f'=SUMIFS({r.zx("amt_u")},{P(r.zx("date_u"))})',
            'c_mat': f'=SUMIFS({r.cg("amt_u")},{r.cg("cat_i")},{PL["原料商品"]},{P(r.cg("date_u"))})+{zjp("原料商品")}',
            'c_pack': f'=SUMIFS({r.cg("amt_u")},{r.cg("cat_i")},{PL["包装标签"]},{P(r.cg("date_u"))})+{zjp("包装标签")}',
            'c_frt': f'={zjp("运费装卸")}',
            'st1': f'={stock_at(d1)}',
            'st0': f'={stock_at(d0 + "-1")}',
            'd_st': f'=IF({d1}<{d0},0,{c("st1")}-{c("st0")})',
            'cogs': f'={c("c_mfr")}+{c("c_misc")}+{c("c_mat")}+{c("c_pack")}+{c("c_frt")}-{c("d_st")}',
            'gross': f'={c("sales")}-{c("cogs")}',
            'e_sell': f'={zjp("销售费用")}',
            'e_admin': f'={zjp("管理费用")}',
            'e_fin': f'={zjp("财务费用")}',
            'e_tax': f'={zjp("税金及附加")}',
            'oth': f'={zjp("其他收入")}',
            'pbt': f'={c("gross")}-{c("e_sell")}-{c("e_admin")}-{c("e_fin")}-{c("e_tax")}+{c("oth")}',
            'e_it': f'={zjp("所得税")}',
            'net': f'={c("pbt")}-{c("e_it")}',
            'og': f'=SUMIFS({r.dh("amt_u")},{r.dh("cost_ok")},1,{P(r.dh("date_u"))})-{c("c_mfr")}',
            'nc_n': f'=COUNTIFS({r.dh("ok")},1,{r.dh("cat_i")},{CPT["饲料"]},{r.dh("cost_ok")},0,{P(r.dh("date_u"))})',
            'nc_q': f'=SUMIFS({r.dh("qty_u")},{r.dh("ok")},1,{r.dh("cat_i")},{CPT["饲料"]},{r.dh("cost_ok")},0,{P(r.dh("date_u"))})',
            'nc_amt': f'=SUMIFS({r.dh("amt_u")},{r.dh("cat_i")},{CPT["饲料"]},{r.dh("cost_ok")},0,{P(r.dh("date_u"))})',
            'cash_in': f'=SUMIFS({r.zj("net")},{r.zj("net")},">0",{r.zj("kind")},"<>{KIND["内部转账"]}",{P(r.zj("date_u"))})',
            'cash_out': f'=-SUMIFS({r.zj("net")},{r.zj("net")},"<0",{r.zj("kind")},"<>{KIND["内部转账"]}",{P(r.zj("date_u"))})',
        }
        for k, v in f.items():
            helper(ws, rr, C[k], v, INT if k in ('m', 'nc_n') else DATE if k in ('d0', 'd1') else NUM if k in ('qty', 'nc_q') else MONEY)
    for k, _ in YDD_COLS:
        nm(f'ydd_{k}', loc(ws.title, C[k], D0, D0 + YDD_N - 1))
    ROWS['ydd'] = dict(row0=D0, cols=C)


def build_jsd(ws, r):
    """结算底稿: A = 客户结算单 rows. Rows 1..N_DH take the 订货台账 row of the same number, the next N_ZJ rows the 资金台帐 rows,
    then N_ZF rows of 客户直付厂家. Key = date×100000 + row (+50000 money, +90000 paid to the plant), "" when not on the statement."""
    ws['A1'] = '结算底稿（隐藏）：客户结算单要列的行（排序键＝日期×100000＋行号，收款＋50000，直付厂家＋90000；同一天先列货、再列钱）'
    head(ws, 5, 'A', '客户结算单', helper=True)
    assert N_DH < 50000 and N_ZJ < 40000 and N_ZF < 10000
    sel, d0, d1 = '选客户序', '客户结算起', '客户结算止'
    for i in range(1, N_DH + 1):
        e = lambda k: r.cell(DH, DHc[k], R0 + i - 1)
        helper(ws, D0 + i - 1, 'A', f'=IF(AND({sel}>0,N({e("cus_i")})={sel},N({e("ok")})=1,N({e("date_u")})>={d0},N({e("date_u")})<={d1}),'
                                    f'{e("date_u")}*100000+{i},"")', INT)
    for j in range(1, N_ZJ + 1):
        e = lambda k: r.cell(ZJ, ZJc[k], R0 + j - 1)
        helper(ws, D0 + N_DH + j - 1, 'A', f'=IF(AND({sel}>0,N({e("kind")})={KIND["收付款"]},N({e("unit_i")})={sel},N({e("date_u")})>={d0},'
                                           f'N({e("date_u")})<={d1}),{e("date_u")}*100000+50000+{j},"")', INT)
    for k in range(1, N_ZF + 1):
        e = lambda key: r.cell(ZF, ZFc[key], R0 + k - 1)
        helper(ws, D0 + N_DH + N_ZJ + k - 1, 'A', f'=IF(AND({sel}>0,N({e("ok")})=1,N({e("cus_i")})={sel},N({e("date_u")})>={d0},'
                                                  f'N({e("date_u")})<={d1}),{e("date_u")}*100000+90000+{k},"")', INT)
    nm('jsd_kh', loc(ws.title, 'A', D0, D0 + N_DH + N_ZJ + N_ZF - 1))
    widths(ws, {'A': 14})


def build_csd(ws, r):
    """厂商底稿: A gid of each order row of the chosen plant / period, B gid on its first row only, C 数量, D 厂商金额;
    F 厂商杂项 keys (date×1000 + row); H payment keys (资金台帐 date×10000 + row, 客户直付厂家 + 5000)."""
    ws['A1'] = '厂商底稿（隐藏）：选的厂商、期间的订单按「产品＋配方价」分组（组号＝产品序×1E7＋配方价×100），杂项、付款的排序键'
    for col_, h in (('A', '组号'), ('B', '组号（第一行）'), ('C', '数量'), ('D', '厂商金额'), ('E', '没配方价'), ('F', '杂项键'),
                    ('H', '付款键')):
        head(ws, 5, col_, h, helper=True)
    sel, d0, d1 = '选厂商序', '厂商结算起', '厂商结算止'
    a1 = D0 + N_DH - 1
    for i in range(1, N_DH + 1):
        rr = D0 + i - 1
        e = lambda k: r.cell(DH, DHc[k], R0 + i - 1)
        helper(ws, rr, 'A', f'=IF(AND({sel}>0,N({e("ok")})=1,N({e("mfr_i")})={sel},N({e("date_u")})>={d0},N({e("date_u")})<={d1}),'
                            f'N({e("prod_i")})*{GID}+IF(N({e("cost_ok")})=1,ROUND(N({e("cprice")})*100,0),0),"")', INT)
        helper(ws, rr, 'B', f'=IF(A{rr}="","",IF(MATCH(A{rr},$A${D0}:$A${a1},0)={i},A{rr},""))', INT)
        helper(ws, rr, 'C', f'=IF(A{rr}="",0,N({e("qty_u")}))', NUM)
        helper(ws, rr, 'D', f'=IF(A{rr}="",0,N({e("cost_u")}))', MONEY)
        helper(ws, rr, 'E', f'=IF(A{rr}="",0,IF(N({e("cost_ok")})=1,0,1))', INT)
    for k in range(1, N_ZX + 1):
        e = lambda key: r.cell(ZX, ZXc[key], R0 + k - 1)
        helper(ws, D0 + k - 1, 'F', f'=IF(AND({sel}>0,N({e("ok")})=1,N({e("mfr_i")})={sel},N({e("date_u")})>={d0},N({e("date_u")})<={d1}),'
                                    f'{e("date_u")}*1000+{k},"")', INT)
    assert N_ZX < 1000 and N_ZJ < 5000 and N_ZF < 5000
    for j in range(1, N_ZJ + 1):
        e = lambda k: r.cell(ZJ, ZJc[k], R0 + j - 1)
        helper(ws, D0 + j - 1, 'H', f'=IF(AND({sel}>0,N({e("kind")})={KIND["收付款"]},N({e("unit_i")})={sel},N({e("date_u")})>={d0},'
                                    f'N({e("date_u")})<={d1}),{e("date_u")}*10000+{j},"")', INT)
    for k in range(1, N_ZF + 1):
        e = lambda key: r.cell(ZF, ZFc[key], R0 + k - 1)
        helper(ws, D0 + N_ZJ + k - 1, 'H', f'=IF(AND({sel}>0,N({e("ok")})=1,N({e("mfr_i")})={sel},N({e("date_u")})>={d0},'
                                           f'N({e("date_u")})<={d1}),{e("date_u")}*10000+5000+{k},"")', INT)
    nm('csd_all', loc(ws.title, 'A', D0, a1))
    nm('csd_first', loc(ws.title, 'B', D0, a1))
    nm('csd_qty', loc(ws.title, 'C', D0, a1))
    nm('csd_cost', loc(ws.title, 'D', D0, a1))
    nm('csd_nc', loc(ws.title, 'E', D0, a1))
    nm('csd_zx', loc(ws.title, 'F', D0, D0 + N_ZX - 1))
    nm('csd_pay', loc(ws.title, 'H', D0, D0 + N_ZJ + N_ZF - 1))
    widths(ws, {'A': 14, 'B': 14, 'F': 14, 'H': 14})
