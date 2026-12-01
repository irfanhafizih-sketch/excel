"""应收汇总, 应收明细, 未回款, 应付汇总, 应付明细, 客户销售, 供应商进货, 业务员工资 of the A089 report book (第三版)."""
from rbase89 import *
import fparse89 as BK
import ledger89d as LD
from ledger89a import person_idx, obj_pid

L_YS = 40 if SMALL else 500           # 应收汇总 rows
L_ST = 40 if SMALL else 300           # 明细 lines
L_WH = 60 if SMALL else 600           # 未回款 lines
L_YF = 15 if SMALL else 80            # 应付汇总 rows per section
L_KX = 40 if SMALL else 500           # 客户销售 rows
L_GJ = 20 if SMALL else 120           # 供应商进货 rows
L_WK = 60 if SMALL else 400           # 业务员工资 暂扣补发 lines
L_GZ = 20 if SMALL else 60            # 后勤工资 rows
TNAME = 'CHOOSE({t},"客户","商业","人员","往来单位")'
SETTLE_TXT = 'IF({blk}=1,"期初",IF({js}>0,INDEX(js_name,{js}),"（客户付款）"))'


def build(sh, r):
    cd = sh[CD]
    build_ysh(sh[YSH], cd)
    build_ysm(sh[YSM], cd)
    build_whk(sh[WHK])
    build_yfh(sh[YFH], cd)
    build_yfm(sh[YFM], cd)
    build_kxs(sh[KXS], cd)
    build_gjx(sh[GJX], cd)
    build_ywg(sh[YWG], cd)


def cum(a, key, i, rr, flag):
    return f'={"0" if i == 1 else a(key).replace(str(rr), str(rr - 1))}+{a(flag)}'


# ===================================================================================== 应收汇总
def build_ysh(ws, cd):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '="应收账款汇总表（"&区间&"）"', 'M')
    note(ws, '应收记谁（看【客户登记】右边的结算方式）：客户付款的记客户，代收货款的记商业（商业代收后打回来），业务结算的记业务员（底价＋他承担的扣点和运费），'
             '厂家直发的记直发的商业（售价－进价）。回款先冲最早的单子（先欠先还）；超期＝过了帐期还没回的；帐龄按单子的日期算。黄格子可以只看一个业务员或一种对象。',
         'M', height=44)
    selector(ws, 'B3', 'A3', '业务员')
    selector(ws, 'E3', 'D3', '类型', lst=','.join(OBJ_TYPES))
    hidden_names(ws, [('ys_sp', f"={person_idx(tr(chr(39) + YSH + chr(39) + '!$B$3'))}", '0'),
                      ('ys_t', f"={code_of(tr(chr(39) + YSH + chr(39) + '!$E$3'), OBJ_TYPES)}", '0')], 'O', 'P')
    for c_ in 'OP':
        ws.column_dimensions[c_].hidden = True
    cols = [('A', '对象'), ('B', '类型'), ('C', '业务员'), ('D', '期初应收'), ('E', '本期增加\n（销售、购进为负）'), ('F', '本期回款'),
            ('G', '本期调整'), ('H', '期末应收'), ('I', '其中超期'), ('J', '30天以内'), ('K', '31～90天'), ('L', '91～180天'),
            ('M', '180天以上')]
    heads_at(ws, 5, cols, height=36)
    def frow(i, rr, c):
        a = c
        g = lambda n: f'INDEX({n},{i})'
        spf = f'OR(ys_sp=0,{g("wd_sp")}=ys_sp)'
        tf_ = f'OR(ys_t=0,{g("wd_t")}=ys_t)'
        return {'f': f'=IF(AND({g("wd_ar_l")}=1,{spf},{tf_}),1,0)', 'c': cum(a, 'c', i, rr, 'f')}
    cd_table(cd, 'ysl', ['f', 'c'], N_PARTY, frow)
    r_t = 6
    total(ws, r_t, 'A', '合计')
    sumf = lambda col_: f'=SUMPRODUCT(ysl_f,{col_})'
    tot = {'D': sumf('wd_tq0'), 'E': f'=SUMPRODUCT(ysl_f,wd_qsale)-SUMPRODUCT(ysl_f,wd_qpur)', 'F': '=-SUMPRODUCT(ysl_f,wd_qcash)',
           'G': sumf('wd_qadj'), 'H': sumf('wd_tq'), 'I': sumf('wd_qod'), 'J': sumf('wd_a1'), 'K': sumf('wd_a2'),
           'L': sumf('wd_a3'), 'M': sumf('wd_a4')}
    for c_ in 'BC':
        total(ws, r_t, c_, None)
    for c_, f in tot.items():
        total(ws, r_t, c_, f, MONEYF)
    r0 = 7
    for k in range(1, L_YS + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({k},ysl_c,0),0)', '0')
        ix = f'$Q{rr}'
        g = lambda n: f'INDEX({n},{ix})'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(g('wd_name')))
        auto(ws, rr, 'B', e(TNAME.format(t=g('wd_t'))))
        auto(ws, rr, 'C', e(f'IF({g("wd_sp")}>0,INDEX(ry_name,{g("wd_sp")}),"")'))
        mcell(ws, rr, 'D', e(g('wd_tq0')))
        mcell(ws, rr, 'E', e(f'{g("wd_qsale")}-{g("wd_qpur")}'))
        mcell(ws, rr, 'F', e(f'-{g("wd_qcash")}'))
        mcell(ws, rr, 'G', e(g('wd_qadj')))
        mcell(ws, rr, 'H', e(g('wd_tq')))
        for c_, n in zip('IJKLM', ('wd_qod', 'wd_a1', 'wd_a2', 'wd_a3', 'wd_a4')):
            mcell(ws, rr, c_, e(g(n)))
    ws.column_dimensions['Q'].hidden = True
    lined(ws, f'A{r0}:M{r0 + L_YS - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 44, 'B': 8, 'C': 10, 'D': 14, 'E': 14, 'F': 14, 'G': 11, 'H': 14, 'I': 13, 'J': 12, 'K': 12, 'L': 12, 'M': 12})
    ws.freeze_panes = 'B7'
    PRINT[YSH] = f"'{YSH}'!$A$1:$M${r0 + L_YS - 1}"


# ===================================================================================== 应收明细
def detail_sources(selrow, selpid, lo, hi):
    """keyed sources of one 对象 for the 应收明细"""
    zr = per('zd_d', lo, hi)
    return [('S', f'_xlfn.MINIFS(xd_key,xd_pid,{selpid},xd_blk,2,xd_ok,1,xd_key,">"&{{p}},{per("xd_d", lo, hi)})'),
            ('T', f'_xlfn.MINIFS(zd_sk,zd_prow,{selrow},zd_tf,"<>0",zd_sk,">"&{{p}},{zr})'),
            ('U', f'_xlfn.MINIFS(tz_sk,tz_prow,{selrow},tz_t,"<>0",tz_sk,">"&{{p}},{per("tz_d", lo, hi)})'),
            ('V', f'IF(INT({selpid}/{PIDM})=4,_xlfn.MINIFS(gd_sk,gd_sup,MOD({selpid},{PIDM}),gd_sk,">"&{{p}},{per("gd_d", lo, hi)}),0)')]


def build_ysm(ws, cd):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '="应收明细（"&ysm_name&"，"&区间&"）"', 'L')
    note(ws, 'B3 填对象（客户、商业、业务员、往来单位的名字；空＝应收汇总的第一个）。按日期列出销售（应收增加）、回款、调整和购进（往来单位），'
             '最右边是余额（正＝他欠我们）。', 'L', height=32)
    selector(ws, 'B3', 'A3', '对象')
    b3 = f"'{YSM}'!$B$3"
    hidden_names(ws, [('ysm_pid', f'=IF({obj_pid(tr(b3))}>0,{obj_pid(tr(b3))},IFERROR(INDEX(wd_pid,MATCH(1,ysl_c,0)),0))', '0'),
                      ('ysm_row', f'={prow("ysm_pid")}', '0'),
                      ('ysm_name', '=IF(ysm_row=0,"",INDEX(wd_name,ysm_row))', None),
                      ('ysm_open', '=IF(ysm_row=0,0,INDEX(wd_tq0,ysm_row))', MONEYF),
                      ('ysm_end', '=IF(ysm_row=0,0,INDEX(wd_tq,ysm_row))', MONEYF)], 'X', 'Y')
    for c_ in 'XY':
        ws.column_dimensions[c_].hidden = True
    heads_at(ws, 5, [('A', '日期'), ('B', '类型'), ('C', '发票号码／摘要'), ('D', '客户'), ('E', '商品'), ('F', '数量'), ('G', '单价'),
                     ('H', '应收增加'), ('I', '回款（减少）'), ('J', '余额'), ('K', '业务员'), ('L', '商业')])
    plain(ws, 6, 'A', '期初')
    plain(ws, 6, 'C', '=区间前', DATE)
    mcell(ws, 6, 'J', '=ysm_open', bold=True)
    r0 = 7
    key_chain(ws, r0, L_ST, detail_sources('ysm_row', 'ysm_pid', '区间前', '区间止'), 'W')
    for t in range(1, L_ST + 1):
        rr = r0 + t - 1
        k = f'$W{rr}'
        o = f'MOD({k},{SKM})'
        is_x, is_z, is_t = f'{o}<{OFFS["gd"]}', f'{o}>={OFFS["zd"]}', f'AND({o}>={OFFS["tz"]},{o}<{OFFS["zd"]})'
        xr, zr, tr_, gr = o, f'{o}-{OFFS["zd"]}', f'{o}-{OFFS["tz"]}', f'{o}-{OFFS["gd"]}'
        e = lambda body: f'=IF({k}=0,"",{body})'
        is_g = f'AND(NOT({is_x}),NOT({is_z}),NOT({is_t}))'
        auto(ws, rr, 'A', e(f'INT({k}/{SKM})'), DATE)
        auto(ws, rr, 'B', e(f'IF({is_x},IF(INDEX(xd_q,{xr})<0,"退货","销售"),IF({is_z},INDEX(zd_cat_t,{zr}),IF({is_t},INDEX(tz_atype_t,{tr_}),"购进")))'))
        auto(ws, rr, 'C', e(f'IF({is_x},INDEX(xd_invno_t,{xr}),IF({is_z},INDEX(zd_memo,{zr}),IF({is_t},INDEX(tz_memo,{tr_}),INDEX(gd_invno_t,{gr}))))'))
        auto(ws, rr, 'D', e(f'IF({is_x},INDEX(xd_cus_t,{xr}),"")'))
        auto(ws, rr, 'E', e(f'IF({is_x},INDEX(xd_prod_t,{xr}),IF({is_g},INDEX(gd_prod_t,{gr}),""))'))
        auto(ws, rr, 'F', e(f'IF({is_x},INDEX(xd_q,{xr}),IF({is_g},INDEX(gd_q,{gr}),""))'), QTYF)
        auto(ws, rr, 'G', e(f'IF({is_x},INDEX(xd_price,{xr}),IF({is_g},INDEX(gd_price,{gr}),""))'), QTYF)
        mcell(ws, rr, 'H', e(f'IF({is_x},INDEX(xd_ar,{xr}),IF({is_z},0,IF({is_t},INDEX(tz_t,{tr_}),-INDEX(gd_net,{gr}))))'))
        mcell(ws, rr, 'I', e(f'IF({is_z},-INDEX(zd_tf,{zr}),0)'))
        prevj = 'J6' if t == 1 else f'J{rr - 1}'
        mcell(ws, rr, 'J', e(f'N({prevj})+N(H{rr})-N(I{rr})'))
        auto(ws, rr, 'K', e(f'IF({is_x},IF(INDEX(xd_sp,{xr})>0,INDEX(ry_name,INDEX(xd_sp,{xr})),""),"")'))
        auto(ws, rr, 'L', e(f'IF({is_x},INDEX(xd_biz_t,{xr}),"")'))
    r_e = r0 + L_ST
    total(ws, r_e, 'A', '期末（应该等于最后一行的余额）')
    total(ws, r_e, 'J', '=ysm_end', MONEYF)
    lined(ws, f'A{r0}:L{r_e - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 12, 'B': 12, 'C': 22, 'D': 40, 'E': 22, 'F': 9, 'G': 9, 'H': 13, 'I': 13, 'J': 14, 'K': 9, 'L': 12})
    ws.freeze_panes = 'A6'
    PRINT[YSM] = f"'{YSM}'!$A$1:$L${r_e}"


# ===================================================================================== 未回款
def build_whk(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '="未回款（截至"&TEXT(区间止,"yyyy-mm-dd")&"）"', 'O')
    note(ws, '还没回款的单子（回款先冲最早的）。可以只看一个业务员、客户或商业。超期＝过了帐期（销售录入的帐期天数，空＝客户的）。', 'O', height=28)
    selector(ws, 'B3', 'A3', '业务员')
    selector(ws, 'D3', 'C3', '客户')
    selector(ws, 'F3', 'E3', '商业')
    S = lambda c_: f"'{WHK}'!${c_}$3"
    hidden_names(ws, [('wh_sp', f'={person_idx(tr(S("B")))}', '0'), ('wh_cus', f'={idx(tr(S("D")), "kh_name")}', '0'),
                      ('wh_biz', f'={idx(tr(S("F")), "sy_name")}', '0'), ('wh_n', '=COUNTIF(xd_whk,">0")', '0')], 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    heads_at(ws, 5, [('A', '日期'), ('B', '发票号码'), ('C', '客户'), ('D', '业务员'), ('E', '商业'), ('F', '商品'), ('G', '数量'),
                     ('H', '单价'), ('I', '应收'), ('J', '已回款'), ('K', '未回款'), ('L', '天数'), ('M', '帐期'), ('N', '超期'), ('O', '结算方式')])
    total(ws, 6, 'A', '合计')
    total(ws, 6, 'K', '=SUMIFS(xd_openq,xd_whk,">0")', MONEYF)               # xd_whk: the open rows that pass the 黄格 (销售底稿)
    total(ws, 6, 'N', '=SUMIFS(xd_odq,xd_whk,">0",xd_odq,">0.005")', MONEYF)
    r0 = 7
    small_keys(ws, r0, L_WH, 'xd_whk', 'V', 'wh_n')
    for t in range(1, L_WH + 1):
        rr = r0 + t - 1
        k = f'$V{rr}'
        x = f'MOD({k},{SKM})'
        e = lambda body: f'=IF({k}=0,"",{body})'
        g = lambda n: f'INDEX({n},{x})'
        auto(ws, rr, 'A', e(g('xd_d')), DATE)
        auto(ws, rr, 'B', e(g('xd_invno_t')))
        auto(ws, rr, 'C', e(g('xd_cus_t')))
        auto(ws, rr, 'D', e(f'IF({g("xd_sp")}>0,INDEX(ry_name,{g("xd_sp")}),"")'))
        auto(ws, rr, 'E', e(f'IF({g("xd_gbiz")}>0,INDEX(sy_name,{g("xd_gbiz")}),"")'))
        auto(ws, rr, 'F', e(g('xd_prod_t')))
        auto(ws, rr, 'G', e(g('xd_q')), QTYF)
        auto(ws, rr, 'H', e(g('xd_price')), QTYF)
        mcell(ws, rr, 'I', e(g('xd_arpos')))
        mcell(ws, rr, 'J', e(f'{g("xd_arpos")}-{g("xd_openq")}'))
        mcell(ws, rr, 'K', e(g('xd_openq')))
        auto(ws, rr, 'L', e(g('xd_age')), '0')
        auto(ws, rr, 'M', e(g('xd_days')), '0')
        mcell(ws, rr, 'N', e(f'IF({g("xd_odq")}>0,{g("xd_odq")},"")'))
        auto(ws, rr, 'O', e(SETTLE_TXT.format(blk=g('xd_blk'), js=g('xd_js'))))
    lined(ws, f'A{r0}:O{r0 + L_WH - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 12, 'B': 14, 'C': 40, 'D': 10, 'E': 12, 'F': 22, 'G': 8, 'H': 9, 'I': 12, 'J': 12, 'K': 12, 'L': 6, 'M': 6,
                'N': 12, 'O': 10})
    ws.freeze_panes = 'A7'
    PRINT[WHK] = f"'{WHK}'!$A$1:$O${r0 + L_WH - 1}"


# ===================================================================================== 应付汇总
YF_SECS = [('应付货款（厂家）', 4, '本期购进', '本期付款'), ('应付商业费用', 2, '本期费用', '本期支付'),
           ('应付高开返点（业务员）', 3, '本期应发（高开净额）', '本期支付'), ('应付工资（后勤）', 3, '本期工资（实发）', '本期发放'),
           ('应返晒单红包（客户）', 1, '本期应返', '本期已发')]


def yf_vals(s, i, j):
    """期初, 增加, 减少 (paid), 调整, 期末 of party row i (index j) in section s"""
    g = lambda n: f'INDEX({n},{i})'
    pr = lambda col_: per(col_, '区间前', '区间止')
    if s == 1:
        return (f'-{g("wd_tq0")}', g('wd_qpur'), g('wd_qcash'), f'-{g("wd_qadj")}', f'-{g("wd_tq")}')
    if s == 2:
        return (g('wd_fq0'), f'SUMIFS(sd_fee,sd_b,{j},{pr("sd_mend")})', f'-SUMIFS(zd_ff,zd_prow,{i},{pr("zd_d")})',
                f'SUMIFS(tz_f,tz_prow,{i},{pr("tz_d")})', g('wd_fq'))
    if s == 3:
        return (g('wd_w1q0'), f'SUMIFS(xd_net,xd_sp,{j},xd_blk,2,{pr("xd_d")})',
                f'-SUMIFS(zd_w1f,zd_prow,{i},{pr("zd_d")})', f'SUMIFS(tz_w1,tz_prow,{i},{pr("tz_d")})', g('wd_w1q'))
    if s == 4:
        return (g('wd_w2q0'), f'SUMIFS(gz_pay,gz_prow,{i},{pr("gz_mend")})', f'-SUMIFS(zd_w2f,zd_prow,{i},{pr("zd_d")})', '0',
                g('wd_w2q'))
    return (g('wd_hq0'), f'SUMIFS(hb_amt,hb_prow,{i},{pr("hb_mend")})', f'-SUMIFS(zd_hf,zd_prow,{i},{pr("zd_d")})', '0', g('wd_hq'))


def build_yfh(ws, cd):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '="应付账款汇总表（"&区间&"）"', 'F')
    note(ws, '我们欠人家的（正数）：厂家的货款（负数＝预付）、商业的过票费用、业务员的高开返点（含客户还没回款暂扣的）、后勤工资、连锁的晒单红包。'
             '期末＝期初＋本期增加－本期减少＋调整。', 'F', height=32)
    def frow(i, rr, c):
        a = c
        t = f'INDEX(wd_t,{i})'
        j = f'INDEX(wd_j,{i})'
        f = {}
        guard = LD._Guard({('zd_prow', str(i)): f'INDEX(wd_az,{i})'})      # 资金录入 sums only for parties that have rows there
        for s, (_lab, tt, _x, _y) in enumerate(YF_SECS, 1):
            vals = [BK.rewrite_formula(v, guard) for v in yf_vals(s, i, j)]
            f[f'f{s}'] = (f'=IF(AND(INDEX(wd_first,{i})=1,{t}={tt}),IF(ABS({vals[0]})+ABS({vals[1]})+ABS({vals[2]})+ABS({vals[3]})'
                          f'+ABS({vals[4]})>=0.005,1,0),0)')
        for s in range(1, len(YF_SECS) + 1):
            f[f'c{s}'] = cum(a, f'c{s}', i, rr, f'f{s}')
        return f
    keys = [f'f{s}' for s in range(1, 6)] + [f'c{s}' for s in range(1, 6)]
    cd_table(cd, 'yfl', keys, N_PARTY, frow)
    rr = 4
    lumps = {3: 'w1', 4: 'w2', 5: 'h'}
    for s, (lab, tt, inc_l, dec_l) in enumerate(YF_SECS, 1):
        section(ws, rr, f'{"①②③④⑤"[s - 1]} {lab}')
        heads_at(ws, rr + 1, [('A', '对象'), ('B', '期初'), ('C', inc_l), ('D', dec_l), ('E', '调整'), ('F', '期末')], height=32)
        r_t = rr + 2
        total(ws, r_t, 'A', '合计')
        r0 = r_t + 1
        if s in lumps:
            # first line: 期初余额 and 资金录入 rows without an 对象 (红包 can be paid without one; 高开、工资 without one are 待查)
            dn = lumps[s]
            q = r0
            plain(ws, q, 'A', '（没有对象的）')
            q0 = f'SUMIFS(qy_{dn},qy_prow,0)+SUMIFS(zd_{dn}f,zd_prow,0,zd_d,"<="&区间前)'
            paid = f'-SUMIFS(zd_{dn}f,zd_prow,0,{per("zd_d", "区间前", "区间止")})'
            mcell(ws, q, 'B', '=' + q0)
            mcell(ws, q, 'D', '=' + paid)
            mcell(ws, q, 'F', f'=B{q}-D{q}')
            r0 += 1
        for k in range(1, L_YF + 1):
            q = r0 + k - 1
            helper(ws, q, 'H', f'=IFERROR(MATCH({k},yfl_c{s},0),0)', '0')
            ix = f'$H{q}'
            vals = yf_vals(s, ix, f'INDEX(wd_j,{ix})')
            e = lambda body: f'=IF({ix}=0,"",{body})'
            auto(ws, q, 'A', e(f'INDEX(wd_name,{ix})'))
            for c_, v in zip('BCDEF', vals):
                mcell(ws, q, c_, e(v))
        r1 = r0 + L_YF - 1
        for c_ in 'BCDEF':
            total(ws, r_t, c_, f'=SUM({c_}{r_t + 1}:{c_}{r1})', MONEYF)
        lined(ws, f'A{r0}:F{r1}', f'$A{r0}<>""')
        rr = r1 + 2
    ws.column_dimensions['H'].hidden = True
    widths(ws, {'A': 44, 'B': 14, 'C': 16, 'D': 14, 'E': 12, 'F': 14})
    PRINT[YFH] = f"'{YFH}'!$A$1:$F${rr}"


# ===================================================================================== 应付明细
def build_yfm(ws, cd):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '="应付明细（"&yfm_name&"，"&区间&"）"', 'H')
    note(ws, 'B3 填对象（厂家、商业、业务员、后勤、客户）。厂家：购进和付款；商业：每月的过票费用和付款；业务员：每月的高开净额、发的钱；'
             '后勤：工资和发放；客户：晒单红包和发的。余额正＝我们欠他。', 'H', height=32)
    selector(ws, 'B3', 'A3', '对象')
    b3 = f"'{YFM}'!$B$3"
    hidden_names(ws, [('yfm_pid', f'=IF({obj_pid(tr(b3))}>0,{obj_pid(tr(b3))},IFERROR(INDEX(wd_pid,MATCH(1,yfl_c1,0)),0))', '0'),
                      ('yfm_row', f'={prow("yfm_pid")}', '0'), ('yfm_t', f'=INT(yfm_pid/{PIDM})', '0'),
                      ('yfm_j', f'=MOD(yfm_pid,{PIDM})', '0'),
                      ('yfm_name', '=IF(yfm_row=0,"",INDEX(wd_name,yfm_row))', None)], 'X', 'Y')
    for c_ in 'XY':
        ws.column_dimensions[c_].hidden = True
    # person × month accruals (高开净额) on 查询底稿
    def pmrow(i, rr, c):
        a = c
        p = (i - 1) // NM + 1
        k = (i - 1) % NM
        f = {'p': p, 'k': k, 'mend': f'=EOMONTH(报_开账日,{k})'}
        f['amt'] = (f'=IF(OR(INDEX(ry_first,{p})=0,{k}>报_xdk),0,ROUND(SUMIFS(xd_net,xd_sp,{p},xd_blk,2,xd_k,{k}),2))')
        f['sk'] = f'=IF(ABS({a("amt")})>=0.005,{a("mend")}*{SKM}+{OFFS["pm"]}+{i},0)'
        return f
    cd_table(cd, 'pm', ['p', 'k', 'mend', 'amt', 'sk'], N_RY * NM, pmrow)
    def sfrow(i, rr, c):
        return {'sk': f'=IF(ABS(INDEX(sd_fee,{i}))>=0.005,INDEX(sd_mend,{i})*{SKM}+{OFFS["sd"]}+{i},0)'}
    cd_table(cd, 'sf', ['sk'], N_SY * NM, sfrow)
    def gzrow(i, rr, c):
        return {'sk': f'=IF(INDEX(gz_ok,{i})=1,INDEX(gz_mend,{i})*{SKM}+{OFFS["gz"]}+{i},0)'}
    cd_table(cd, 'gk', ['sk'], N_GZ, gzrow)
    def hbrow(i, rr, c):
        return {'sk': f'=IF(INDEX(hb_ok,{i})=1,INDEX(hb_mend,{i})*{SKM}+{OFFS["hb"]}+{i},0)'}
    cd_table(cd, 'hk', ['sk'], N_HB, hbrow)
    heads_at(ws, 5, [('A', '日期'), ('B', '类型'), ('C', '摘要／商品'), ('D', '数量'), ('E', '单价'), ('F', '应付增加'), ('G', '付款（减少）'),
                     ('H', '余额')])
    plain(ws, 6, 'A', '期初')
    open_ = ('IF(yfm_t=4,-INDEX(wd_tq0,yfm_row),IF(yfm_t=2,INDEX(wd_fq0,yfm_row),IF(yfm_t=3,INDEX(wd_w1q0,yfm_row)+INDEX(wd_w2q0,yfm_row),'
             'IF(yfm_t=1,INDEX(wd_hq0,yfm_row),0))))')
    mcell(ws, 6, 'H', f'=IF(yfm_row=0,0,{open_})', bold=True)
    lo, hi = '区间前', '区间止'
    zr = per('zd_d', lo, hi)
    srcs = [
        ('S', f'IF(yfm_t=4,_xlfn.MINIFS(gd_sk,gd_sup,yfm_j,gd_sk,">"&{{p}},{per("gd_d", lo, hi)}),0)'),
        ('T', f'IF(yfm_t=2,_xlfn.MINIFS(sf_sk,sd_b,yfm_j,sf_sk,">"&{{p}},sd_mend,">"&{lo},sd_mend,"<="&{hi}),0)'),
        ('U', f'IF(yfm_t=3,_xlfn.MINIFS(pm_sk,pm_p,yfm_j,pm_sk,">"&{{p}},pm_mend,">"&{lo},pm_mend,"<="&{hi}),0)'),
        ('V', f'IF(yfm_t=3,_xlfn.MINIFS(gk_sk,gz_ry,yfm_j,gk_sk,">"&{{p}},gz_mend,">"&{lo},gz_mend,"<="&{hi}),0)'),
        ('W', f'IF(yfm_t=1,_xlfn.MINIFS(hk_sk,hb_cus,yfm_j,hk_sk,">"&{{p}},hb_mend,">"&{lo},hb_mend,"<="&{hi}),0)'),
        ('Z', f'IF(yfm_t=4,_xlfn.MINIFS(zd_sk,zd_prow,yfm_row,zd_tf,"<>0",zd_sk,">"&{{p}},{zr}),IF(yfm_t=2,'
              f'_xlfn.MINIFS(zd_sk,zd_prow,yfm_row,zd_ff,"<>0",zd_sk,">"&{{p}},{zr}),IF(yfm_t=1,'
              f'_xlfn.MINIFS(zd_sk,zd_prow,yfm_row,zd_hf,"<>0",zd_sk,">"&{{p}},{zr}),0)))'),
        ('AA', f'IF(yfm_t=3,_xlfn.MINIFS(zd_sk,zd_prow,yfm_row,zd_w1f,"<>0",zd_sk,">"&{{p}},{zr}),0)'),
        ('AB', f'IF(yfm_t=3,_xlfn.MINIFS(zd_sk,zd_prow,yfm_row,zd_w2f,"<>0",zd_sk,">"&{{p}},{zr}),0)'),
        ('AC', f'_xlfn.MINIFS(tz_sk,tz_prow,yfm_row,tz_at,IF(yfm_t=4,{TT["厂家返利"]},IF(yfm_t=2,{TT["商业费用调整"]},-1)),tz_sk,">"&{{p}},'
               f'{per("tz_d", lo, hi)})'),
        ('AD', f'IF(yfm_t=3,_xlfn.MINIFS(tz_sk,tz_prow,yfm_row,tz_w1,"<>0",tz_sk,">"&{{p}},{per("tz_d", lo, hi)}),0)'),
    ]
    r0 = 7
    key_chain(ws, r0, L_ST, srcs, 'R')
    for t in range(1, L_ST + 1):
        rr = r0 + t - 1
        k = f'$R{rr}'
        o = f'MOD({k},{SKM})'
        src = (f'IF({o}>={OFFS["zd"]},"z",IF({o}>={OFFS["tz"]},"t",IF({o}>={OFFS["hb"]},"h",IF({o}>={OFFS["gz"]},"w",'
               f'IF({o}>={OFFS["pm"]},"p",IF({o}>={OFFS["sd"]},"s","g"))))))')
        helper(ws, rr, 'Q', f'=IF({k}=0,"",{src})')
        sv = f'$Q{rr}'
        ix = {'z': f'{o}-{OFFS["zd"]}', 't': f'{o}-{OFFS["tz"]}', 'h': f'{o}-{OFFS["hb"]}', 'w': f'{o}-{OFFS["gz"]}',
              'p': f'{o}-{OFFS["pm"]}', 's': f'{o}-{OFFS["sd"]}', 'g': f'{o}-{OFFS["gd"]}'}
        e = lambda body: f'=IF({k}=0,"",{body})'
        pick = lambda d: 'IF({sv}="z",{z},IF({sv}="t",{t},IF({sv}="h",{h},IF({sv}="w",{w},IF({sv}="p",{p},IF({sv}="s",{s},{g}))))))'.format(
            sv=sv, **d)
        auto(ws, rr, 'A', e(f'INT({k}/{SKM})'), DATE)
        auto(ws, rr, 'B', e(pick(dict(z=f'INDEX(zd_cat_t,{ix["z"]})', t=f'INDEX(tz_atype_t,{ix["t"]})', h='"直营红包"', w='"后勤工资"',
                                      p='"高开净额"', s='"过票费用"', g='"购进"'))))
        auto(ws, rr, 'C', e(pick(dict(z=f'INDEX(zd_memo,{ix["z"]})', t=f'INDEX(tz_memo,{ix["t"]})', h=f'INDEX(hb_prod_t,{ix["h"]})',
                                      w=f'TEXT(INDEX(gz_m,{ix["w"]}),"yyyy-mm")', p=f'TEXT(INDEX(pm_mend,{ix["p"]}),"yyyy-mm")',
                                      s=f'TEXT(INDEX(sd_mend,{ix["s"]}),"yyyy-mm")', g=f'INDEX(gd_prod_t,{ix["g"]})'))))
        auto(ws, rr, 'D', e(f'IF({sv}="g",INDEX(gd_q,{ix["g"]}),"")'), QTYF)
        auto(ws, rr, 'E', e(f'IF({sv}="g",INDEX(gd_price,{ix["g"]}),"")'), QTYF)
        inc = pick(dict(z='0', t=f'IF(yfm_t=4,-INDEX(tz_t,{ix["t"]}),IF(yfm_t=2,INDEX(tz_f,{ix["t"]}),INDEX(tz_w1,{ix["t"]})))',
                        h=f'INDEX(hb_amt,{ix["h"]})', w=f'INDEX(gz_pay,{ix["w"]})', p=f'INDEX(pm_amt,{ix["p"]})',
                        s=f'INDEX(sd_fee,{ix["s"]})', g=f'INDEX(gd_net,{ix["g"]})'))
        dec = (f'IF({sv}="z",IF(yfm_t=4,INDEX(zd_tf,{ix["z"]}),-INDEX(zd_ff,{ix["z"]})-INDEX(zd_w1f,{ix["z"]})-INDEX(zd_w2f,{ix["z"]})'
               f'-INDEX(zd_hf,{ix["z"]})),0)')
        mcell(ws, rr, 'F', e(inc))
        mcell(ws, rr, 'G', e(dec))
        prevh = 'H6' if t == 1 else f'H{rr - 1}'
        mcell(ws, rr, 'H', e(f'N({prevh})+N(F{rr})-N(G{rr})'))
    ws.column_dimensions['Q'].hidden = True
    r_e = r0 + L_ST
    total(ws, r_e, 'A', '期末（应该等于最后一行的余额）')
    end_ = ('IF(yfm_t=4,-INDEX(wd_tq,yfm_row),IF(yfm_t=2,INDEX(wd_fq,yfm_row),IF(yfm_t=3,INDEX(wd_w1q,yfm_row)+INDEX(wd_w2q,yfm_row),'
            'IF(yfm_t=1,INDEX(wd_hq,yfm_row),0))))')
    total(ws, r_e, 'H', f'=IF(yfm_row=0,0,{end_})', MONEYF)
    lined(ws, f'A{r0}:H{r_e - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 12, 'B': 14, 'C': 30, 'D': 9, 'E': 9, 'F': 14, 'G': 14, 'H': 14})
    ws.freeze_panes = 'A6'
    PRINT[YFM] = f"'{YFM}'!$A$1:$H${r_e}"


# ===================================================================================== 客户销售
def build_kxs(ws, cd):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=选年&"年 客户销售月报"', 'O')
    note(ws, '每个客户每个月的销售额（含厂家直发；开账以后录入的）。黄格子可以只看一个业务员（他卖的）。', 'O', height=28)
    selector(ws, 'B3', 'A3', '业务员')
    S = lambda c_: f"'{KXS}'!${c_}$3"
    hidden_names(ws, [('kx_sp', f'={person_idx(tr(S("B")))}', '0')], 'Q', 'R')
    for c_ in 'QR':
        ws.column_dimensions[c_].hidden = True
    def frow(i, rr, c):
        a = c
        y = f'SUMIFS(xd_amt,xd_kxk,">{i * 100}",xd_kxk,"<{(i + 1) * 100}")'
        return {'y': f'=IF(INDEX(kh_first,{i})=0,0,{y})', 'f': f'=IF(ABS({a("y")})>=0.005,1,0)', 'c': cum(a, 'c', i, rr, 'f')}
    cd_table(cd, 'kx', ['y', 'f', 'c'], N_KH, frow)
    heads_at(ws, 5, [('A', '客户'), ('B', '业务员')] + [(CL(2 + m), f'{m}月') for m in range(1, 13)] + [('O', '全年')])
    total(ws, 6, 'A', '合计')
    total(ws, 6, 'B', None)
    for m in range(1, 13):
        mi_ = f'(选年*12+{m})'
        total(ws, 6, CL(2 + m), f'=SUMIFS(xd_amt,xd_blk,2,xd_mi,{mi_},xd_cus,">0",{crit("xd_sp", "kx_sp")})', MONEYF)
    total(ws, 6, 'O', '=SUM(C6:N6)', MONEYF)
    r0 = 7
    for k in range(1, L_KX + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'P', f'=IFERROR(MATCH({k},kx_c,0),0)', '0')
        ix = f'$P{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(f'INDEX(kh_name,{ix})'))
        auto(ws, rr, 'B', e(f'INDEX(kh_sp_t,{ix})'))
        for m in range(1, 13):
            mcell(ws, rr, CL(2 + m), e(f'SUMIF(xd_kxk,{ix}*100+{m},xd_amt)'))   # xd_kxk = 客户×100＋月 of the rows that pass the 黄格
        mcell(ws, rr, 'O', e(f'SUM(C{rr}:N{rr})'))
    ws.column_dimensions['P'].hidden = True
    lined(ws, f'A{r0}:O{r0 + L_KX - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 44, 'B': 10, 'O': 14})
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 12
    ws.freeze_panes = 'B7'
    PRINT[KXS] = f"'{KXS}'!$A$1:$O${r0 + L_KX - 1}"


# ===================================================================================== 供应商进货
def build_gjx(ws, cd):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=选年&"年 供应商进货月报"', 'O')
    note(ws, '① 每个厂家每个月的来货金额（采购录入的发票金额＝金额－折算，按发货日期；开账以前的也算；厂家直发的按进价）。'
             '② B 栏选一个厂家（空＝第一个），看每个商品每个月的来货。', 'O', height=28)
    def gval(sup, m):
        return f'SUMIF(gd_gjk,{sup}*100+{m},gd_net)+SUMIF(xd_gjx,{sup}*100+{m},xd_cost)'
    yr = lambda rng_, i: f'{rng_},">"&{i}*100,{rng_},"<"&({i}+1)*100'
    def frow(i, rr, c):
        a = c
        y = f'SUMIFS(gd_net,{yr("gd_gjk", i)})+SUMIFS(xd_cost,{yr("xd_gjx", i)})'
        return {'y': f'=IF(INDEX(wl_first,{i})=0,0,{y})', 'f': f'=IF(ABS({a("y")})>=0.005,1,0)', 'c': cum(a, 'c', i, rr, 'f')}
    cd_table(cd, 'gjl', ['y', 'f', 'c'], N_WL, frow)
    section(ws, 4, '① 每个厂家')
    heads_at(ws, 5, [('A', '厂家'), ('B', '数量（全年）')] + [(CL(2 + m), f'{m}月') for m in range(1, 13)] + [('O', '全年金额')])
    total(ws, 6, 'A', '合计')
    r0 = 7
    for k in range(1, L_GJ + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({k},gjl_c,0),0)', '0')
        ix = f'$Q{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(f'INDEX(wl_name,{ix})'))
        auto(ws, rr, 'B', e(f'SUMIFS(gd_q,{yr("gd_gjk", ix)})+SUMIFS(xd_q,{yr("xd_gjx", ix)})'), QTYF)
        for m in range(1, 13):
            mcell(ws, rr, CL(2 + m), e(gval(ix, m)))
        mcell(ws, rr, 'O', e(f'SUM(C{rr}:N{rr})'))
    r1 = r0 + L_GJ - 1
    for c_ in [CL(2 + m) for m in range(1, 13)] + ['O']:
        total(ws, 6, c_, f'=SUM({c_}{r0}:{c_}{r1})', MONEYF)
    total(ws, 6, 'B', f'=SUM(B{r0}:B{r1})', QTYF)
    lined(ws, f'A{r0}:O{r1}', f'$A{r0}<>""')
    s0 = r1 + 2
    section(ws, s0, '② 一个厂家的商品')
    selector(ws, f'B{s0 + 1}', f'A{s0 + 1}', '厂家')
    bsel = f"'{GJX}'!$B${s0 + 1}"
    hidden_names(ws, [('gj_sup', f'=IF({idx(tr(bsel), "wl_name")}>0,{idx(tr(bsel), "wl_name")},IFERROR(MATCH(1,gjl_c,0),0))', '0')], 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    def prow_(i, rr, c):
        a = c
        y = f'SUMIFS(gd_net,{yr("gd_gjp", i)})+SUMIFS(xd_cost,{yr("xd_gjq", i)})'
        return {'y': f'=IF(gj_sup=0,0,{y})', 'f': f'=IF(ABS({a("y")})>=0.005,1,0)', 'c': cum(a, 'c', i, rr, 'f')}
    cd_table(cd, 'gjp', ['y', 'f', 'c'], N_SP, prow_)
    auto(ws, s0 + 1, 'C', '=IF(gj_sup=0,"",INDEX(wl_name,gj_sup))')
    heads_at(ws, s0 + 2, [('A', '商品'), ('B', '数量（全年）')] + [(CL(2 + m), f'{m}月') for m in range(1, 13)] + [('O', '全年金额')])
    p0 = s0 + 3
    for k in range(1, N_SP + 1):
        rr = p0 + k - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({k},gjp_c,0),0)', '0')
        ix = f'$Q{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(f'INDEX(sp_name,{ix})'))
        auto(ws, rr, 'B', e(f'SUMIFS(gd_q,{yr("gd_gjp", ix)})+SUMIFS(xd_q,{yr("xd_gjq", ix)})'), QTYF)
        for m in range(1, 13):
            mcell(ws, rr, CL(2 + m), e(f'SUMIF(gd_gjp,{ix}*100+{m},gd_net)+SUMIF(xd_gjq,{ix}*100+{m},xd_cost)'))
        mcell(ws, rr, 'O', e(f'SUM(C{rr}:N{rr})'))
    ws.column_dimensions['Q'].hidden = True
    lined(ws, f'A{p0}:O{p0 + N_SP - 1}', f'$A{p0}<>""')
    widths(ws, {'A': 30, 'B': 12, 'O': 14})
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 12
    PRINT[GJX] = f"'{GJX}'!$A$1:$O${p0 + N_SP - 1}"


# ===================================================================================== 业务员工资
def build_ywg(ws, cd):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=选年&"年"&选月&"月份 业务员工资（高开返点）、后勤工资"', 'O')
    note(ws, '① 高开返点＝销售金额－底价金额（业务员的单子，底价按【商品登记】／【价格调整】，销售录入的底价可以改）；高开扣点＝业务员承担的'
             '（【商业登记】开票、不开票的扣点×高开，加上单据底价不够的运费）；应发＝高开－扣点；客户付款的单子没回款的本月先扣（应扣），以前月份暂扣的'
             '这个月回了款就补（应补）；代收货款的开单当月就发；实发＝应发－应扣＋应补＋调整。业务结算的单子（业务员收款、按底价交公司）高开留在他手上'
             '（业务结算自留），“底价结算应交”是他这个月要交的底价和承担的费用。② 暂扣、补发是哪些单子。③ 后勤工资表。', 'O', height=60)
    heads_at(ws, 4, [('A', '业务员'), ('B', '结算方式'), ('C', '销售金额'), ('D', '底价金额'), ('E', '高开返点'), ('F', '高开扣点\n（含运费）'),
                     ('G', '应发工资'), ('H', '应扣\n（客户没回款）'), ('I', '应补\n（以前月份回款）'), ('J', '调整'), ('K', '实发工资'),
                     ('L', '业务结算自留'), ('M', '合计提成\n（应发＋自留）'), ('N', '底价结算应交'), ('O', '本月已发')], height=40)
    r_t = 5
    total(ws, r_t, 'A', '合计')
    r0 = 6
    for k in range(1, N_RY + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({k},rd_ck,0),0)', '0')
        ix = f'$Q{rr}'
        g = lambda n: f'INDEX({n},{ix})'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(g('rd_name')))
        auto(ws, rr, 'B', e(f'IF(AND(ABS({g("rd_due")})+ABS({g("rd_hold")})+ABS({g("rd_back")})>=0.005,ABS({g("rd_self")})+ABS({g("rd_m3ar")})>=0.005),'
                            f'"高开返点＋业务结算",IF(ABS({g("rd_self")})+ABS({g("rd_m3ar")})>=0.005,"业务结算","高开返点"))'))
        for c_, n in zip('CDEFGHIJ', ('rd_sales', 'rd_dj', 'rd_gk', 'rd_bur', 'rd_due', 'rd_hold', 'rd_back', 'rd_adj')):
            mcell(ws, rr, c_, e(g(n)))
        mcell(ws, rr, 'K', e(g('rd_pay')))
        mcell(ws, rr, 'L', e(g('rd_self')))
        mcell(ws, rr, 'M', e(f'{g("rd_due")}+{g("rd_self")}'))
        mcell(ws, rr, 'N', e(g('rd_m3ar')))
        mcell(ws, rr, 'O', e(g('rd_paid')))
    r1 = r0 + N_RY - 1
    for c_ in 'CDEFGHIJKLMNO':
        total(ws, r_t, c_, f'=SUM({c_}{r0}:{c_}{r1})', MONEYF)
    total(ws, r_t, 'B', None)
    lined(ws, f'A{r0}:O{r1}', f'$A{r0}<>""')
    ws.column_dimensions['Q'].hidden = True
    # ② 暂扣、补发
    s2 = r1 + 2
    section(ws, s2, '② 暂扣（客户这个月没回款）、补发（以前月份的这个月回了款）')
    heads_at(ws, s2 + 1, [('A', '业务员'), ('B', '日期'), ('C', '客户'), ('D', '商品'), ('E', '金额'), ('F', '高开净额'), ('G', '应扣'),
                          ('H', '应补')])
    def wkrow(i, rr, c):
        return {'k': f'=IF(AND(INDEX(xd_sp,{i})>0,ABS(INDEX(xd_hold,{i}))+ABS(INDEX(xd_back,{i}))>=0.005),INDEX(xd_sp,{i})*1E10+INDEX(xd_key,{i}),0)'}
    cd_table(cd, 'wk', ['k'], NXD, wkrow)
    hidden_names(ws, [('wk_n', '=COUNTIF(wk_k,">0")', '0')], 'S', 'T', row0=s2)
    d0 = s2 + 2
    small_keys(ws, d0, L_WK, 'wk_k', 'U', 'wk_n')
    for t in range(1, L_WK + 1):
        rr = d0 + t - 1
        k = f'$U{rr}'
        x = f'MOD(MOD({k},1E10),{SKM})'
        e = lambda body: f'=IF({k}=0,"",{body})'
        g = lambda n: f'INDEX({n},{x})'
        auto(ws, rr, 'A', e(f'INDEX(ry_name,INT({k}/1E10))'))
        auto(ws, rr, 'B', e(g('xd_d')), DATE)
        auto(ws, rr, 'C', e(g('xd_cus_t')))
        auto(ws, rr, 'D', e(g('xd_prod_t')))
        mcell(ws, rr, 'E', e(g('xd_arpos')))
        mcell(ws, rr, 'F', e(g('xd_net')))
        mcell(ws, rr, 'G', e(f'IF(ABS({g("xd_hold")})<0.005,"",{g("xd_hold")})'))
        mcell(ws, rr, 'H', e(f'IF(ABS({g("xd_back")})<0.005,"",{g("xd_back")})'))
    d1 = d0 + L_WK - 1
    lined(ws, f'A{d0}:H{d1}', f'$A{d0}<>""')
    for c_ in 'ST':
        ws.column_dimensions[c_].hidden = True
    # ③ 后勤工资表
    s3 = d1 + 2
    section(ws, s3, '③ 后勤工资表（后勤工资费用，首页选的月份）')
    gcols = [('A', '姓名'), ('B', '岗位'), ('C', '基本工资'), ('D', '工龄工资'), ('E', '效益业绩／奖金'), ('F', '出差补贴'), ('G', '应发合计'),
             ('H', '养老'), ('I', '医疗'), ('J', '失业'), ('K', '大额医疗'), ('L', '其他扣款'), ('M', '实发工资')]
    heads_at(ws, s3 + 1, gcols)
    g0 = s3 + 2
    key_chain(ws, g0, L_GZ, [('V', f'_xlfn.MINIFS(gz_row,gz_ok,1,gz_mi,选mi,gz_row,">"&{{p}})')], 'W')
    for t in range(1, L_GZ + 1):
        rr = g0 + t - 1
        k = f'$W{rr}'
        e = lambda body: f'=IF({k}=0,"",{body})'
        g = lambda n: f'INDEX({n},{k})'
        auto(ws, rr, 'A', e(g('gz_name_t')))
        auto(ws, rr, 'B', e(g('gz_post')))
        for c_, n in zip('CDEF', ('gz_base', 'gz_sen', 'gz_bonus', 'gz_travel')):
            mcell(ws, rr, c_, e(g(n)))
        mcell(ws, rr, 'G', e(g('gz_gross')))
        for c_, n in zip('HIJKL', ('gz_ins1', 'gz_ins2', 'gz_ins3', 'gz_ins4', 'gz_oded')):
            mcell(ws, rr, c_, e(g(n)))
        mcell(ws, rr, 'M', e(g('gz_pay')))
    g1 = g0 + L_GZ - 1
    total(ws, g1 + 1, 'A', '合计')
    for c_ in 'CDEFGHIJKLM':
        total(ws, g1 + 1, c_, f'=SUM({c_}{g0}:{c_}{g1})', MONEYF)
    lined(ws, f'A{g0}:M{g1}', f'$A{g0}<>""')
    widths(ws, {'A': 26, 'B': 20, 'C': 13, 'D': 13, 'E': 13, 'F': 12, 'G': 12, 'H': 12, 'I': 13, 'J': 12, 'K': 12, 'L': 13, 'M': 13,
                'N': 13, 'O': 12})
    ws.freeze_panes = 'B5'
    PRINT[YWG] = f"'{YWG}'!$A$1:$O${g1 + 1}"
