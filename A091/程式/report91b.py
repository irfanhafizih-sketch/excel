"""应收账款, 客户对账单, 应付账款, 供应商对账单 of the A091 report book."""
from rbase91 import *

N_AR = cap(120, 20)
N_AP = cap(150, 20)
K5 = 100000


# ===================================================================== 应收账款
def build_ysz(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="应收账款（客户）  "&期间', 'J')
    note(ws, '期初＝月初那天的余额；本月销售＝本月发运的列次（已结算的按结算金额，没结算的按合同单价暂估；调出的按成本）；收款＝资金台帐收款'
             '（退款是负数）；调整＝往来调整（折让、坏账核销是负数）。期末负数＝预收。其中暂估＝期末里面还是暂估的收入；超期＝期末减掉最近'
             '账期天数里发的货（账期在往来单位表，空＝30 天）。', 'J', height=40)
    heads_at(ws, 4, [('A', '客户（收货单位）'), ('B', '期初'), ('C', '本月销售'), ('D', '本月收款'), ('E', '调整'), ('F', '其他'),
                     ('G', '期末'), ('H', '其中暂估'), ('I', '超期'), ('J', '账期天数')], height=30)
    for j in list(range(1, N_AR + 1)) + [0]:
        r = 5 + j
        it = f'$L{r}'
        if j >= 1:
            helper(ws, r, 'L', f'=IFERROR(MATCH({j},wd_c_ar,0),0)', '0')
            g = lambda key: f'INDEX(wd_{key},{it})'
            z = lambda body: f'=IF({it}=0,"",{body})'
            plain(ws, r, 'A', z(g('name')))
            est = f'SUMIFS({xr("批次_rev")},{xr("批次_cus_i")},{it},{xr("批次_st")},2,{xr("批次_cd")},{le("月末")})'
            vals = {'B': g('hb'), 'C': g('sale_m'), 'D': g('cash_m'), 'E': g('adj_m'),
                    'F': f'{g("hm")}-{g("hb")}-{g("sale_m")}+{g("cash_m")}-{g("adj_m")}', 'G': g('hm'), 'H': est, 'I': g('due'),
                    'J': f'INDEX(rp_days,{it})'}
            for c_, f in vals.items():
                plain(ws, r, c_, z(f), '0' if c_ == 'J' else MONEYF)
        else:
            total(ws, r, 'A', '合计')
            for c_ in 'BCDEFGHI':
                total(ws, r, c_, f'=SUM({c_}6:{c_}{5 + N_AR})', MONEYF)
    unborder(ws, 'ABCDEFGHIJ', 6, 5 + N_AR)
    lined(ws, f'A6:J{5 + N_AR}', '$L6>0')
    cf_remind(ws, f'I6:I{5 + N_AR}', 'AND(ISNUMBER(I6),I6>0.005)')
    ws.column_dimensions['L'].hidden = True
    widths(ws, {'A': 24, 'B': 15, 'C': 15, 'D': 15, 'E': 12, 'F': 12, 'G': 15, 'H': 14, 'I': 14, 'J': 9})
    ws.freeze_panes = 'B6'


# ===================================================================== 应付账款
def build_yfz(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="应付账款（供应商、运输平台、铁路、站台…）  "&期间', 'J')
    note(ws, '正数＝我们欠他的（负数＝预付）。本月煤款、运费＝本月到场的煤（结算单位是他的）和平台运费；火车运费、站台服务费＝本月发运的列次'
             '（销售管理）；付款＝资金台帐付款（退回来的是负数）；扣款调整＝往来调整的成本调整。', 'J', height=36)
    heads_at(ws, 4, [('A', '单位'), ('B', '类型'), ('C', '期初'), ('D', '本月煤款、运费'), ('E', '火车运费、站台费'), ('F', '本月付款'),
                     ('G', '扣款调整'), ('H', '其他'), ('I', '期末'), ('J', '未收发票')], height=30)
    for j in list(range(1, N_AP + 1)) + [0]:
        r = 5 + j
        it = f'$L{r}'
        if j >= 1:
            helper(ws, r, 'L', f'=IFERROR(MATCH({j},wd_c_ap,0),0)', '0')
            g = lambda key: f'INDEX(wd_{key},{it})'
            z = lambda body: f'=IF({it}=0,"",{body})'
            plain(ws, r, 'A', z(g('name')))
            plain(ws, r, 'B', z(f'IF({g("t")}=0,"",INDEX({{{",".join(chr(34) + t + chr(34) for t in WL_TYPES)}}},{g("t")}))'))
            vals = {'C': f'-{g("hb")}', 'D': g('buy_m'), 'E': g('fee_m'), 'F': f'-{g("cash_m")}', 'G': g('adj_m'),
                    'H': f'-{g("hm")}-(-{g("hb")})-{g("buy_m")}-{g("fee_m")}-{g("cash_m")}+{g("adj_m")}', 'I': f'-{g("hm")}',
                    'J': g('np')}
            for c_, f in vals.items():
                plain(ws, r, c_, z(f), MONEYF)
        else:
            total(ws, r, 'A', '合计')
            for c_ in 'CDEFGHIJ':
                total(ws, r, c_, f'=SUM({c_}6:{c_}{5 + N_AP})', MONEYF)
    unborder(ws, 'ABCDEFGHIJ', 6, 5 + N_AP)
    lined(ws, f'A6:J{5 + N_AP}', '$L6>0')
    ws.column_dimensions['L'].hidden = True
    widths(ws, {'A': 22, 'B': 9, 'C': 15, 'D': 15, 'E': 14, 'F': 15, 'G': 12, 'H': 11, 'I': 15, 'J': 14})
    ws.freeze_panes = 'B6'


# ===================================================================== 对账单（客户、供应商）
def stmt_head(ws, kind, last):
    title(ws, f'={chr(34)}{kind}对账单{chr(34)}', last)
    sign = '余额正数＝客户欠我们（负数＝预收）' if kind == '客户' else '余额正数＝我们欠他（负数＝预付）'
    note(ws, f'选单位（往来单位表里的名字）；起始、截止空着＝首页选的那个月。{sign}。', last, row=2, height=18)
    plain(ws, 3, 'A', '单位')
    inp(ws, 3, 'B')
    plain(ws, 3, 'C', '起始日期')
    inp(ws, 3, 'D', None, DATE_CN)
    plain(ws, 3, 'E', '截止日期')
    inp(ws, 3, 'F', None, DATE_CN)
    dv(ws, '=L_报往来', 'B3', warn=True)
    S_ = ws.title
    items = [(f'{S_[:2]}p', f"=IFERROR(MATCH({esc(tr(q(S_) + '$B$3'))},rp_name,0),0)", '0'),
             (f'{S_[:2]}lo', f"=IF({isdate(q(S_) + '$D$3')},INT({q(S_)}$D$3),月初)-1", DATE_CN),
             (f'{S_[:2]}hi', f"=IF({isdate(q(S_) + '$F$3')},INT({q(S_)}$F$3),月末)", DATE_CN)]
    hidden_names(ws, items, 'P', 'Q', B3, row0=1)
    ws.column_dimensions['P'].hidden = True
    ws.column_dimensions['Q'].hidden = True
    return [n for n, _f, _m in items]


def chain_col(ws, r, col_, prev, srcs, hik):
    """the next key after prev over several MINIFS sources (each a formula with {p} for the previous key), 0 when the list ends"""
    parts = []
    for f in srcs:
        body = f.format(p=prev)
        parts.append(f'IFERROR(IF({body}=0,9E+15,{body}),9E+15)')
    mn = 'MIN(' + ','.join(parts) + ')'
    return f'=IF({prev}=0,0,IF({mn}>{hik},0,{mn}))'


def build_kdz(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = 'J'
    p, lo, hi = stmt_head(ws, '客户', last)
    ws.merge_cells('G3:J3')
    ws['G3'] = f'=IF({p}=0,"← 选客户（往来单位表里的名字）",报_公司名&" 与 "&INDEX(rp_name,{p})&" 对账（"&TEXT({lo}+1,"yyyy-m-d")&"～"&TEXT({hi},"yyyy-m-d")&"）")'
    ws['G3'].font = F_SECTION
    # opening / closing (货款 balance: sales, 调出, purchases if he also sells to us, cash, adjustments)
    st12 = f'{xr("批次_st")},">=1",{xr("批次_st")},"<=2"'

    def bal(X):
        sale = f'SUMIFS({xr("批次_rev")},{xr("批次_cus_i")},{p},{st12},{xr("批次_cd")},{le(X)})'
        out2 = f'SUMIFS({xr("批次_ccf")},{xr("批次_cus_i")},{p},{xr("批次_typ")},2,{xr("批次_date")},{le(X)})'
        buy = f'SUMIFS({xr("rk_amt")},{xr("rk_pt")},{p},{xr("rk_dk")},{le(X)})'
        cash = (f'SUMIFS({xr("zc_net")},{xr("zc_p")},{p},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=2",{xr("zc_d")},{le(X)},'
                f'{xr("zc_d")},{ge("报_开账")})')
        adj = (f'SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},2,{xr("zt_err")},0,{xr("zt_d")},{le(X)})'
               f'-SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},1,{xr("zt_err")},0,{xr("zt_d")},{le(X)})'
               f'-SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},3,{xr("zt_err")},0,{xr("zt_d")},{le(X)})')
        return f'IF({p}=0,0,INDEX(wd_h0,{p})+{sale}+{out2}-{buy}-{cash}+{adj})'
    plain(ws, 4, 'A', '期初余额')
    auto(ws, 4, 'B', f'={bal(lo)}', MONEYF)
    plain(ws, 4, 'C', '本期增加')
    plain(ws, 4, 'E', '本期减少')
    plain(ws, 4, 'G', '期末余额')
    auto(ws, 4, 'H', f'={bal(hi)}', MONEYF)
    ws.merge_cells('I4:J4')
    ws['I4'] = f'="大写："&{cn_upper("H4")}'
    ws['I4'].font = F_TOTAL
    heads_at(ws, 6, [('A', '日期'), ('B', '类别'), ('C', '列次／摘要'), ('D', '出库吨位'), ('E', '结算数量'), ('F', '单价'),
                     ('G', '应收增加'), ('H', '收款、减少'), ('I', '余额'), ('J', '状态')], height=24)
    lok = f'({lo}+1)*{K5}'
    hik = f'({hi}+1)*{K5}-1'
    srcs = [f'_xlfn.MINIFS({xr("批次_skey")},{xr("批次_cus_i")},{p},{xr("批次_typ")},">=1",{xr("批次_typ")},"<=2",{xr("批次_skey")},">"&{{p}},'
            f'{xr("批次_skey")},"<="&{hik})',
            f'_xlfn.MINIFS({xr("zc_key")},{xr("zc_p")},{p},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=2",{xr("zc_key")},">"&{{p}},'
            f'{xr("zc_key")},"<="&{hik})',
            f'_xlfn.MINIFS({xr("zt_key")},{xr("zt_p")},{p},{xr("zt_tt")},"<=3",{xr("zt_key")},">"&{{p}},{xr("zt_key")},"<="&{hik})']
    r0 = 7
    for k in range(1, N_STMT + 1):
        r = r0 + k - 1
        prev = f'IF({p}=0,0,{lok}-1)' if k == 1 else f'$L{r - 1}'
        helper(ws, r, 'L', chain_col(ws, r, 'L', 'PREVX', srcs, hik).replace('PREVX', prev), '0')
        key = f'$L{r}'
        off = f'MOD({key},{K5})'
        helper(ws, r, 'M', f'=IF({key}=0,0,IF({off}<40000,1,IF({off}<50000,2,3)))', '0')
        typ = f'$M{r}'
        b = off
        ia = f'({off}-40000)'
        ic = f'({off}-50000)'
        B_ = lambda key_: f'INDEX({xr("批次_" + key_)},{b})'
        plain(ws, r, 'A', f'=IF({key}=0,"",INT({key}/{K5}))', DATE_CN)
        plain(ws, r, 'B', f'=IF({key}=0,"",CHOOSE({typ},IF({B_("typ")}=2,"调出","发运"),"调整","收款"))')
        memo_c = f'INDEX({ctx().rng(ZJ, ZJc["memo"], R0, ZJ1)},{ic})&""'
        cat_c = f'INDEX({ctx().rng(ZJ, ZJc["cat"], R0, ZJ1)},{ic})&""'
        memo_t = f'INDEX({ctx().rng(TZ, TZc["ttype"], R0, TZ1)},{ia})&" "&INDEX({ctx().rng(TZ, TZc["memo"], R0, TZ1)},{ia})'
        plain(ws, r, 'C', f'=IF({key}=0,"",CHOOSE({typ},{B_("label")},{memo_t},{cat_c}&IF({memo_c}="",""," "&{memo_c})))')
        plain(ws, r, 'D', f'=IF({typ}=1,{B_("qty")},"")', QTYF)
        plain(ws, r, 'E', f'=IF({typ}=1,IF({B_("typ")}=1,{B_("sq")},""),"")', QTYF)
        plain(ws, r, 'F', f'=IF({typ}=1,IF(AND({B_("typ")}=1,N({B_("sq")})<>0,{B_("st")}<3),{B_("rev")}/{B_("sq")},""),"")', PRICEF)
        za = lambda k_: f'INDEX({xr("zt_" + k_)},{ia})'
        inc = (f'IF({typ}=1,IF({B_("typ")}=2,{B_("ccf")},IF({B_("st")}<3,{B_("rev")},0)),'
               f'IF({typ}=2,IF({za("tt")}=2,{za("amt")},0),0))')
        dec = f'IF({typ}=3,INDEX({xr("zc_net")},{ic}),IF({typ}=2,IF({za("tt")}=2,0,{za("amt")}),0))'
        plain(ws, r, 'G', f'=IF({key}=0,"",{inc})', MONEYF)
        plain(ws, r, 'H', f'=IF({key}=0,"",{dec})', MONEYF)
        prevbal = '$B$4' if k == 1 else f'I{r - 1}'
        plain(ws, r, 'I', f'=IF({key}=0,"",N({prevbal})+N(G{r})-N(H{r}))' if k == 1 else
              f'=IF({key}=0,"",N(I{r - 1})+N(G{r})-N(H{r}))', MONEYF)
        plain(ws, r, 'J', f'=IF({typ}=1,IF({B_("typ")}=2,"按成本",CHOOSE({B_("st")}+1,"","已结算","暂估","未定价")),"")')
    lined(ws, f'A{r0}:J{r0 + N_STMT - 1}', f'$L{r0}>0')
    total(ws, 4, 'D', f'=SUM(G{r0}:G{r0 + N_STMT - 1})', MONEYF)
    total(ws, 4, 'F', f'=SUM(H{r0}:H{r0 + N_STMT - 1})', MONEYF)
    for col_ in 'LM':
        ws.column_dimensions[col_].hidden = True
    widths(ws, {'A': 16, 'B': 15, 'C': 26, 'D': 15, 'E': 12, 'F': 15, 'G': 15, 'H': 15, 'I': 15, 'J': 9})
    unborder(ws, 'ABCDEFGHIJ', r0, r0 + N_STMT - 1)
    ws.freeze_panes = 'A7'
    PRINT[3][KDZ] = f"'{KDZ}'!$A$1:INDEX('{KDZ}'!$J$1:$J${r0 + N_STMT - 1},MAX({r0},{r0 - 1}+COUNTIF('{KDZ}'!$L${r0}:$L${r0 + N_STMT - 1},\">0\")))"


def build_gdz(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = 'K'
    p, lo, hi = stmt_head(ws, '供应商', last)
    ws.merge_cells('G3:K3')
    ws['G3'] = f'=IF({p}=0,"← 选单位（往来单位表里的名字：供应商的结算单位、运输平台、铁路、站台…）",报_公司名&" 与 "&INDEX(rp_name,{p})&" 对账（"&TEXT({lo}+1,"yyyy-m-d")&"～"&TEXT({hi},"yyyy-m-d")&"）")'
    ws['G3'].font = F_SECTION
    qp = 'gd_q'
    hidden_names(ws, [(qp, f'=IF({p}=0,0,IFERROR(MATCH({p},rpl_party,0),0))', '0')], 'P', 'Q', B3, row0=4)

    def bal(X):
        """应付 balance (正＝我们欠他) = −h"""
        st12 = f'{xr("批次_st")},">=1",{xr("批次_st")},"<=2"'
        sale = f'SUMIFS({xr("批次_rev")},{xr("批次_cus_i")},{p},{st12},{xr("批次_cd")},{le(X)})'
        buy = f'SUMIFS({xr("rk_amt")},{xr("rk_pt")},{p},{xr("rk_dk")},{le(X)})'
        frt = f'IF({qp}=0,0,SUMIFS({xr("rk_fr")},{xr("rk_pf")},{qp},{xr("rk_dk")},{le(X)}))'
        fee = (f'(IF({p}=报_铁路p,SUMIFS({xr("批次_rail")},{xr("批次_cd")},{le(X)},{xr("批次_used")},1),0)'
               f'+IF({p}=报_站台p,SUMIFS({xr("批次_stn")},{xr("批次_cd")},{le(X)},{xr("批次_used")},1),0))')
        cash = (f'SUMIFS({xr("zc_net")},{xr("zc_p")},{p},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=2",{xr("zc_d")},{le(X)},'
                f'{xr("zc_d")},{ge("报_开账")})')
        adj = (f'SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},2,{xr("zt_err")},0,{xr("zt_d")},{le(X)})'
               f'-SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},1,{xr("zt_err")},0,{xr("zt_d")},{le(X)})'
               f'-SUMIFS({xr("zt_amt")},{xr("zt_p")},{p},{xr("zt_tt")},3,{xr("zt_err")},0,{xr("zt_d")},{le(X)})')
        return f'IF({p}=0,0,-(INDEX(wd_h0,{p})+{sale}-{buy}-{frt}-{fee}-{cash}+{adj}))'
    plain(ws, 4, 'A', '期初应付')
    auto(ws, 4, 'B', f'={bal(lo)}', MONEYF)
    plain(ws, 4, 'C', '本期增加')
    plain(ws, 4, 'E', '本期付款')
    plain(ws, 4, 'G', '期末应付')
    auto(ws, 4, 'H', f'={bal(hi)}', MONEYF)
    ws.merge_cells('I4:K4')
    ws['I4'] = f'="大写："&{cn_upper("H4")}'
    ws['I4'].font = F_TOTAL
    heads_at(ws, 6, [('A', '日期'), ('B', '类别'), ('C', '摘要'), ('D', '车数'), ('E', '矿发净重'), ('F', '站收净重'),
                     ('G', '应付增加'), ('H', '付款、扣款'), ('I', '余额'), ('J', '平均单价'), ('K', '备注')], height=24)
    lok = f'({lo}+1)*{K5}'
    hik = f'({hi}+1)*{K5}-1'
    nd = lambda prev, o: f'(INT({prev}/{K5})+IF(MOD({prev},{K5})>={o},1,0))'
    srcs = [f'IF({{p}}=0,0,IF(N{{r}}>0,N{{r}}*{K5}+1,0))', f'IF({{p}}=0,0,IF(O{{r}}>0,O{{r}}*{K5}+2,0))',
            f'IF(OR({p}=报_铁路p,{p}=报_站台p),_xlfn.MINIFS({xr("批次_skey2")},{xr("批次_skey2")},">"&{{p}},'
            f'{xr("批次_skey2")},"<="&{hik}),0)',
            f'_xlfn.MINIFS({xr("zc_key")},{xr("zc_p")},{p},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=2",{xr("zc_key")},">"&{{p}},'
            f'{xr("zc_key")},"<="&{hik})',
            f'_xlfn.MINIFS({xr("zt_key")},{xr("zt_p")},{p},{xr("zt_tt")},"<=3",{xr("zt_key")},">"&{{p}},{xr("zt_key")},"<="&{hik})']
    r0 = 7
    for k in range(1, N_STMT + 1):
        r = r0 + k - 1
        prev = f'IF({p}=0,0,{lok}-1)' if k == 1 else f'$L{r - 1}'
        helper(ws, r, 'N', (f'=IF({prev}=0,0,IFERROR(_xlfn.MINIFS({xr("rk_dk")},{xr("rk_pt")},{p},{xr("rk_dk")},">="&{nd(prev, 1)},'
                            f'{xr("rk_dk")},"<="&{hi}),0))'), '0')
        helper(ws, r, 'O', (f'=IF(OR({prev}=0,{qp}=0),0,IFERROR(_xlfn.MINIFS({xr("rk_dk")},{xr("rk_pf")},{qp},{xr("rk_fr")},"<>0",'
                            f'{xr("rk_dk")},">="&{nd(prev, 2)},{xr("rk_dk")},"<="&{hi}),0))'), '0')
        f = chain_col(ws, r, 'L', 'PREVX', [x.replace('{r}', str(r)) for x in srcs], hik)
        helper(ws, r, 'L', f.replace('PREVX', prev), '0')
        key = f'$L{r}'
        off = f'MOD({key},{K5})'
        helper(ws, r, 'M', f'=IF({key}=0,0,IF({off}=1,1,IF({off}=2,2,IF({off}<40000,3,IF({off}<50000,4,5)))))', '0')
        typ = f'$M{r}'
        day = f'INT({key}/{K5})'
        b = f'({off}-10000)'
        ia = f'({off}-40000)'
        ic = f'({off}-50000)'
        B_ = lambda key_: f'INDEX({xr("批次_" + key_)},{b})'
        za = lambda k_: f'INDEX({xr("zt_" + k_)},{ia})'
        cnt_buy = f'COUNTIFS({xr("rk_pt")},{p},{xr("rk_dk")},{day})'
        cnt_frt = f'COUNTIFS({xr("rk_pf")},{qp},{xr("rk_dk")},{day},{xr("rk_fr")},"<>0")'
        fw = f'SUMIFS({ctx().rng(RK, RKc["fw"], R0, RK1)},{xr("rk_pt")},{p},{xr("rk_dk")},{day})'
        gw = f'SUMIFS({ctx().rng(RK, RKc["gw"], R0, RK1)},{xr("rk_pt")},{p},{xr("rk_dk")},{day})'
        amt = f'SUMIFS({xr("rk_amt")},{xr("rk_pt")},{p},{xr("rk_dk")},{day})'
        frt = f'SUMIFS({xr("rk_fr")},{xr("rk_pf")},{qp},{xr("rk_dk")},{day})'
        fee = f'IF({p}=报_铁路p,{B_("rail")},0)+IF({p}=报_站台p,{B_("stn")},0)'
        memo_c = f'INDEX({ctx().rng(ZJ, ZJc["memo"], R0, ZJ1)},{ic})&""'
        cat_c = f'INDEX({ctx().rng(ZJ, ZJc["cat"], R0, ZJ1)},{ic})&""'
        memo_t = f'INDEX({ctx().rng(TZ, TZc["ttype"], R0, TZ1)},{ia})&" "&INDEX({ctx().rng(TZ, TZc["memo"], R0, TZ1)},{ia})'
        plain(ws, r, 'A', f'=IF({key}=0,"",{day})', DATE_CN)
        plain(ws, r, 'B', f'=IF({key}=0,"",CHOOSE({typ},"到场","运费","火车站台费","调整","付款"))')
        plain(ws, r, 'C', f'=IF({key}=0,"",CHOOSE({typ},"到场 "&{cnt_buy}&" 车","运费 "&{cnt_frt}&" 车",{B_("label")},{memo_t},'
                          f'{cat_c}&IF({memo_c}="",""," "&{memo_c})))')
        plain(ws, r, 'D', f'=IF({typ}=1,{cnt_buy},IF({typ}=2,{cnt_frt},""))', '0')
        plain(ws, r, 'E', f'=IF({typ}=1,{fw},"")', QTYF)
        plain(ws, r, 'F', f'=IF({typ}=1,{gw},"")', QTYF)
        inc = f'CHOOSE({typ},{amt},{frt},{fee},IF({za("tt")}=2,0,{za("amt")}),0)'
        dec = f'CHOOSE({typ},0,0,0,IF({za("tt")}=2,{za("amt")},0),-INDEX({xr("zc_net")},{ic}))'
        plain(ws, r, 'G', f'=IF({key}=0,"",{inc})', MONEYF)
        plain(ws, r, 'H', f'=IF({key}=0,"",{dec})', MONEYF)
        plain(ws, r, 'I', f'=IF({key}=0,"",N($B$4)+N(G{r})-N(H{r}))' if k == 1 else
              f'=IF({key}=0,"",N(I{r - 1})+N(G{r})-N(H{r}))', MONEYF)
        plain(ws, r, 'J', f'=IF(AND({typ}=1,N(E{r})<>0),G{r}/E{r},"")', PRICEF)
    lined(ws, f'A{r0}:K{r0 + N_STMT - 1}', f'$L{r0}>0')
    total(ws, 4, 'D', f'=SUM(G{r0}:G{r0 + N_STMT - 1})', MONEYF)
    total(ws, 4, 'F', f'=SUM(H{r0}:H{r0 + N_STMT - 1})', MONEYF)
    for col_ in 'LMNO':
        ws.column_dimensions[col_].hidden = True
    widths(ws, {'A': 16, 'B': 15, 'C': 26, 'D': 15, 'E': 12, 'F': 15, 'G': 15, 'H': 15, 'I': 15, 'J': 11, 'K': 14})
    unborder(ws, 'ABCDEFGHIJK', r0, r0 + N_STMT - 1)
    ws.freeze_panes = 'A7'
    PRINT[3][GDZ] = f"'{GDZ}'!$A$1:INDEX('{GDZ}'!$K$1:$K${r0 + N_STMT - 1},MAX({r0},{r0 - 1}+COUNTIF('{GDZ}'!$L${r0}:$L${r0 + N_STMT - 1},\">0\")))"
