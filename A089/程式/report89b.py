"""应收汇总, 应收明细, 未回款, 应付汇总, 应付明细, 客户销售, 供应商进货, 区域销售, 业务员查询, 业务员工资 of the A089 report book."""
from rbase89 import *
from ledger89a import person_idx, obj_pid

L_YS = 40 if SMALL else 500           # 应收汇总 rows
L_ST = 40 if SMALL else 300           # 明细 lines
L_WH = 60 if SMALL else 600           # 未回款 lines
L_YF = 15 if SMALL else 80            # 应付汇总 rows per section
L_KX = 40 if SMALL else 500           # 客户销售 rows
L_GJ = 20 if SMALL else 120           # 供应商进货 rows
L_QY = 60 if SMALL else 500           # 区域销售 detail lines
L_YW = 60 if SMALL else 500           # 业务员查询 detail lines
L_WK = 60 if SMALL else 400           # 业务员工资 暂扣补发 lines
L_GZ = 20 if SMALL else 60            # 后勤工资 rows
TNAME = 'CHOOSE({t},"客户","商业","人员","往来单位")'
SETTLE_NAME = 'CHOOSE(MAX(1,{s}),"客户付款","代收货款","业务员结算")'


def build(sh, r):
    cd = sh[CD]
    build_ysh(sh[YSH], cd)
    build_ysm(sh[YSM], cd)
    build_whk(sh[WHK])
    build_yfh(sh[YFH], cd)
    build_yfm(sh[YFM], cd)
    build_kxs(sh[KXS], cd)
    build_gjx(sh[GJX], cd)
    build_qyx(sh[QYX], cd)
    build_ywc(sh[YWC], cd)
    build_ywg(sh[YWG], cd)


def cum(a, key, i, rr, flag):
    return f'={"0" if i == 1 else a(key).replace(str(rr), str(rr - 1))}+{a(flag)}'


def sel_person(ws, cell, name):
    nm(name, f"'{ws.title}'!${cell[0]}${cell[1:]}")


# ===================================================================================== 应收汇总
def build_ysh(ws, cd):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '="应收账款汇总表（"&区间&"）"', 'N')
    note(ws, '应收记谁：客户付款的记客户，代收货款的记商业（商业代收后打回来），底价结算的记业务员，厂家直发的记直发的商业（售价－进价）。'
             '回款先冲最早的单子（先欠先还）；超期＝过了账期还没回的；帐龄按单子的日期算。黄格子可以只看一个业务员、区域或类型。', 'N', height=44)
    selector(ws, 'B3', 'A3', '业务员')
    selector(ws, 'D3', 'C3', '区域')
    selector(ws, 'F3', 'E3', '类型')
    from ebase89 import dv as _dv
    _dv(ws, ','.join(OBJ_TYPES), 'F3')
    hidden_names(ws, [('ys_sp', f"={person_idx(tr(chr(39) + YSH + chr(39) + '!$B$3'))}", '0'),
                      ('ys_reg', f"={idx(tr(chr(39) + YSH + chr(39) + '!$D$3'), 'reg_name')}", '0'),
                      ('ys_t', f"={code_of(tr(chr(39) + YSH + chr(39) + '!$F$3'), OBJ_TYPES)}", '0')], 'P', 'Q')
    for c_ in 'PQ':
        ws.column_dimensions[c_].hidden = True
    cols = [('A', '对象'), ('B', '类型'), ('C', '区域'), ('D', '业务员'), ('E', '期初应收'), ('F', '本期增加\n（销售、购进为负）'),
            ('G', '本期回款'), ('H', '本期调整'), ('I', '期末应收'), ('J', '其中超期'), ('K', '30天以内'), ('L', '31～90天'),
            ('M', '91～180天'), ('N', '180天以上')]
    heads_at(ws, 5, cols, height=36)
    def frow(i, rr, c):
        a = c
        g = lambda n: f'INDEX({n},{i})'
        t = g('wd_t')
        spf = (f'OR(ys_sp=0,AND({t}=1,INDEX(kh_sp,MAX(1,{g("wd_j")}))=ys_sp),AND({t}=3,{g("wd_j")}=ys_sp))')
        regf = f'OR(ys_reg=0,AND({t}=1,{g("wd_grp")}=ys_reg))'
        tf_ = f'OR(ys_t=0,{t}=ys_t)'
        return {'f': f'=IF(AND({g("wd_ar_l")}=1,{spf},{regf},{tf_}),1,0)', 'c': cum(a, 'c', i, rr, 'f')}
    cd_table(cd, 'ysl', ['f', 'c'], N_PARTY, frow)
    r_t = 6
    total(ws, r_t, 'A', '合计')
    sumf = lambda col_: f'=SUMPRODUCT(ysl_f,{col_})'
    tot = {'E': sumf('wd_tq0'), 'F': f'=SUMPRODUCT(ysl_f,wd_qsale)-SUMPRODUCT(ysl_f,wd_qpur)', 'G': '=-SUMPRODUCT(ysl_f,wd_qcash)',
           'H': sumf('wd_qadj'), 'I': sumf('wd_tq'), 'J': sumf('wd_qod'), 'K': sumf('wd_a1'), 'L': sumf('wd_a2'),
           'M': sumf('wd_a3'), 'N': sumf('wd_a4')}
    for c_ in 'BCD':
        total(ws, r_t, c_, None)
    for c_, f in tot.items():
        total(ws, r_t, c_, f, MONEYF)
    r0 = 7
    for k in range(1, L_YS + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'R', f'=IFERROR(MATCH({k},ysl_c,0),0)', '0')
        ix = f'$R{rr}'
        g = lambda n: f'INDEX({n},{ix})'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(g('wd_name')))
        auto(ws, rr, 'B', e(TNAME.format(t=g('wd_t'))))
        auto(ws, rr, 'C', e(f'IF({g("wd_t")}=1,IF({g("wd_grp")}>0,INDEX(reg_name,{g("wd_grp")}),""),"")'))
        auto(ws, rr, 'D', e(f'IF({g("wd_t")}=1,IF(INDEX(kh_sp,MAX(1,{g("wd_j")}))>0,INDEX(ry_name,INDEX(kh_sp,MAX(1,{g("wd_j")}))),""),'
                            f'IF({g("wd_t")}=3,{g("wd_name")},""))'))
        mcell(ws, rr, 'E', e(g('wd_tq0')))
        mcell(ws, rr, 'F', e(f'{g("wd_qsale")}-{g("wd_qpur")}'))
        mcell(ws, rr, 'G', e(f'-{g("wd_qcash")}'))
        mcell(ws, rr, 'H', e(g('wd_qadj')))
        mcell(ws, rr, 'I', e(g('wd_tq')))
        for c_, n in zip('JKLMN', ('wd_qod', 'wd_a1', 'wd_a2', 'wd_a3', 'wd_a4')):
            mcell(ws, rr, c_, e(g(n)))
    ws.column_dimensions['R'].hidden = True
    lined(ws, f'A{r0}:N{r0 + L_YS - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 44, 'B': 8, 'C': 8, 'D': 9, 'E': 14, 'F': 14, 'G': 14, 'H': 11, 'I': 14, 'J': 13, 'K': 12, 'L': 12, 'M': 12,
                'N': 12})
    ws.freeze_panes = 'B7'
    PRINT[YSH] = f"'{YSH}'!$A$1:$N${r0 + L_YS - 1}"


# ===================================================================================== 应收明细
def detail_sources(selrow, selpid, lo, hi, kind):
    """keyed sources of one 对象 for the 应收明细 (kind 'ar') or 应付明细 (kind 'ap')"""
    zr = per('zd_d', lo, hi)
    out = []
    if kind == 'ar':
        out.append(('S', f'_xlfn.MINIFS(xd_key,xd_pid,{selpid},xd_blk,2,xd_ok,1,xd_key,">"&{{p}},{per("xd_d", lo, hi)})'))
        out.append(('T', f'_xlfn.MINIFS(zd_sk,zd_prow,{selrow},zd_tf,"<>0",zd_sk,">"&{{p}},{zr})'))
        out.append(('U', f'_xlfn.MINIFS(tz_sk,tz_prow,{selrow},tz_t,"<>0",tz_sk,">"&{{p}},{per("tz_d", lo, hi)})'))
        out.append(('V', f'IF(INT({selpid}/{PIDM})=4,_xlfn.MINIFS(gd_sk,gd_sup,MOD({selpid},{PIDM}),gd_sk,">"&{{p}},{per("gd_d", lo, hi)}),0)'))
    return out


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
    heads_at(ws, 5, [('A', '日期'), ('B', '类型'), ('C', '单据号／摘要'), ('D', '客户'), ('E', '商品'), ('F', '数量'), ('G', '单价'),
                     ('H', '应收增加'), ('I', '回款（减少）'), ('J', '余额'), ('K', '业务员'), ('L', '商业')])
    plain(ws, 6, 'A', '期初')
    plain(ws, 6, 'C', '=区间前', DATE)
    mcell(ws, 6, 'J', '=ysm_open', bold=True)
    r0 = 7
    key_chain(ws, r0, L_ST, detail_sources('ysm_row', 'ysm_pid', '区间前', '区间止', 'ar'), 'W')
    for t in range(1, L_ST + 1):
        rr = r0 + t - 1
        k = f'$W{rr}'
        o = f'MOD({k},{SKM})'
        is_x, is_z, is_t = f'{o}<{OFFS["gd"]}', f'{o}>={OFFS["zd"]}', f'AND({o}>={OFFS["tz"]},{o}<{OFFS["zd"]})'
        xr, zr, tr_, gr = o, f'{o}-{OFFS["zd"]}', f'{o}-{OFFS["tz"]}', f'{o}-{OFFS["gd"]}'
        e = lambda body: f'=IF({k}=0,"",{body})'
        auto(ws, rr, 'A', e(f'INT({k}/{SKM})'), DATE)
        auto(ws, rr, 'B', e(f'IF({is_x},IF(INDEX(xd_q,{xr})<0,"退货","销售"),IF({is_z},INDEX(zd_cat_t,{zr}),IF({is_t},INDEX(tz_atype_t,{tr_}),"购进")))'))
        auto(ws, rr, 'C', e(f'IF({is_x},INDEX(xd_doc,{xr}),IF({is_z},INDEX(zd_memo,{zr}),IF({is_t},INDEX(tz_memo,{tr_}),INDEX(gd_doc,{gr}))))'))
        auto(ws, rr, 'D', e(f'IF({is_x},INDEX(xd_cus_t,{xr}),"")'))
        auto(ws, rr, 'E', e(f'IF({is_x},INDEX(xd_prod_t,{xr}),IF(AND(NOT({is_z}),NOT({is_t})),INDEX(gd_prod_t,{gr}),""))'))
        auto(ws, rr, 'F', e(f'IF({is_x},INDEX(xd_q,{xr}),IF(AND(NOT({is_z}),NOT({is_t})),INDEX(gd_q,{gr}),""))'), QTYF)
        auto(ws, rr, 'G', e(f'IF({is_x},INDEX(xd_price,{xr}),IF(AND(NOT({is_z}),NOT({is_t})),INDEX(gd_price,{gr}),""))'), QTYF)
        mcell(ws, rr, 'H', e(f'IF({is_x},INDEX(xd_ar,{xr}),IF({is_z},0,IF({is_t},INDEX(tz_t,{tr_}),-INDEX(gd_amt,{gr}))))'))
        mcell(ws, rr, 'I', e(f'IF({is_z},-INDEX(zd_tf,{zr}),0)'))
        prevj = 'J6' if t == 1 else f'J{rr - 1}'
        mcell(ws, rr, 'J', e(f'N({prevj})+N(H{rr})-N(I{rr})'))
        auto(ws, rr, 'K', e(f'IF({is_x},IF(INDEX(xd_sp,{xr})>0,INDEX(ry_name,INDEX(xd_sp,{xr})),""),"")'))
        auto(ws, rr, 'L', e(f'IF({is_x},INDEX(xd_biz_t,{xr}),"")'))
    r_e = r0 + L_ST
    total(ws, r_e, 'A', '期末（应该等于最后一行的余额）')
    total(ws, r_e, 'J', '=ysm_end', MONEYF)
    lined(ws, f'A{r0}:L{r_e - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 12, 'B': 12, 'C': 22, 'D': 44, 'E': 22, 'F': 9, 'G': 9, 'H': 13, 'I': 13, 'J': 14, 'K': 9, 'L': 10})
    ws.freeze_panes = 'A6'
    PRINT[YSM] = f"'{YSM}'!$A$1:$L${r_e}"


# ===================================================================================== 未回款
def build_whk(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '="未回款（截至"&TEXT(区间止,"yyyy-mm-dd")&"）"', 'O')
    note(ws, '还没回款的单子（回款先冲最早的）。可以只看一个业务员、客户或商业。超期＝过了客户的账期。', 'O', height=28)
    selector(ws, 'B3', 'A3', '业务员')
    selector(ws, 'D3', 'C3', '客户')
    selector(ws, 'F3', 'E3', '商业')
    S = lambda c_: f"'{WHK}'!${c_}$3"
    hidden_names(ws, [('wh_sp', f'={person_idx(tr(S("B")))}', '0'), ('wh_cus', f'={idx(tr(S("D")), "kh_name")}', '0'),
                      ('wh_biz', f'={idx(tr(S("F")), "sy_name")}', '0')], 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    heads_at(ws, 5, [('A', '日期'), ('B', '单据号'), ('C', '客户'), ('D', '业务员'), ('E', '商业'), ('F', '商品'), ('G', '数量'),
                     ('H', '单价'), ('I', '应收'), ('J', '已回款'), ('K', '未回款'), ('L', '天数'), ('M', '账期'), ('N', '超期'), ('O', '应收记谁')])
    flt = f'{crit("xd_sp", "wh_sp")},{crit("xd_cus", "wh_cus")},{crit("xd_gbiz", "wh_biz")}'
    total(ws, 6, 'A', '合计')
    total(ws, 6, 'K', f'=SUMIFS(xd_openq,xd_openq,">0.005",{flt})', MONEYF)
    total(ws, 6, 'N', f'=SUMIFS(xd_odq,xd_odq,">0.005",{flt})', MONEYF)
    r0 = 7
    key_chain(ws, r0, L_WH, [('U', f'_xlfn.MINIFS(xd_key,xd_openq,">0.005",{flt},xd_key,">"&{{p}})')], 'V')
    for t in range(1, L_WH + 1):
        rr = r0 + t - 1
        k = f'$V{rr}'
        x = f'MOD({k},{SKM})'
        e = lambda body: f'=IF({k}=0,"",{body})'
        g = lambda n: f'INDEX({n},{x})'
        auto(ws, rr, 'A', e(g('xd_d')), DATE)
        auto(ws, rr, 'B', e(g('xd_doc')))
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
        auto(ws, rr, 'O', e(f'IF({g("xd_blk")}=1,"期初",{SETTLE_NAME.format(s=g("xd_st"))})'))
    lined(ws, f'A{r0}:O{r0 + L_WH - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 12, 'B': 12, 'C': 44, 'D': 9, 'E': 10, 'F': 22, 'G': 8, 'H': 9, 'I': 12, 'J': 12, 'K': 12, 'L': 6, 'M': 6,
                'N': 12, 'O': 9})
    ws.freeze_panes = 'A7'
    PRINT[WHK] = f"'{WHK}'!$A$1:$O${r0 + L_WH - 1}"


# ===================================================================================== 应付汇总
YF_SECS = [('应付货款（厂家）', 4, '本期购进', '本期付款'), ('应付商业费用', 2, '本期费用', '本期支付'),
           ('应付高开返点、提成（业务员）', 3, '本期应发（高开净额＋提成）', '本期支付'), ('应付工资（后勤）', 3, '本期工资（实付）', '本期发放'),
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
        return (g('wd_w1q0'), f'SUMIFS(xd_net,xd_sp,{j},xd_blk,2,{pr("xd_d")})+SUMIFS(xd_tc,xd_sp,{j},{pr("xd_d")})',
                f'-SUMIFS(zd_w1f,zd_prow,{i},{pr("zd_d")})', f'SUMIFS(tz_w1,tz_prow,{i},{pr("tz_d")})', g('wd_w1q'))
    if s == 4:
        return (g('wd_w2q0'), f'SUMIFS(gz_pay,gz_prow,{i},{pr("gz_mend")})', f'-SUMIFS(zd_w2f,zd_prow,{i},{pr("zd_d")})', '0',
                g('wd_w2q'))
    return (g('wd_hq0'), f'SUMIFS(hb_amt,hb_prow,{i},{pr("hb_mend")})', f'-SUMIFS(zd_hf,zd_prow,{i},{pr("zd_d")})', '0', g('wd_hq'))


def build_yfh(ws, cd):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '="应付账款汇总表（"&区间&"）"', 'F')
    note(ws, '我们欠人家的（正数）：厂家的货款（负数＝预付）、商业的过票费用、业务员的高开返点和提成（含客户还没回款暂扣的）、后勤工资、连锁的晒单红包。'
             '期末＝期初＋本期增加－本期减少＋调整。', 'F', height=32)
    def frow(i, rr, c):
        a = c
        t = f'INDEX(wd_t,{i})'
        j = f'INDEX(wd_j,{i})'
        f = {}
        for s, (_lab, tt, _x, _y) in enumerate(YF_SECS, 1):
            vals = yf_vals(s, i, j)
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
            # first line: 期初余额 and 资金台帐 rows without an 对象 (红包 can be paid without one; 高开、工资 without one are 待查)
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
    note(ws, 'B3 填对象（厂家、商业、业务员、后勤、客户）。厂家：购进和付款；商业：每月的过票费用和付款；业务员：每月的高开净额和提成、发的钱；'
             '后勤：工资和发放；客户：晒单红包和发的。余额正＝我们欠他。', 'H', height=32)
    selector(ws, 'B3', 'A3', '对象')
    b3 = f"'{YFM}'!$B$3"
    hidden_names(ws, [('yfm_pid', f'=IF({obj_pid(tr(b3))}>0,{obj_pid(tr(b3))},IFERROR(INDEX(wd_pid,MATCH(1,yfl_c1,0)),0))', '0'),
                      ('yfm_row', f'={prow("yfm_pid")}', '0'), ('yfm_t', f'=INT(yfm_pid/{PIDM})', '0'),
                      ('yfm_j', f'=MOD(yfm_pid,{PIDM})', '0'),
                      ('yfm_name', '=IF(yfm_row=0,"",INDEX(wd_name,yfm_row))', None)], 'X', 'Y')
    for c_ in 'XY':
        ws.column_dimensions[c_].hidden = True
    # person × month accruals (高开净额＋提成) on 查询底稿
    def pmrow(i, rr, c):
        a = c
        p = (i - 1) // NM + 1
        k = (i - 1) % NM
        f = {'p': p, 'k': k, 'mend': f'=EOMONTH(报_开账日,{k})'}
        f['amt'] = (f'=IF(INDEX(ry_first,{p})=0,0,ROUND(SUMIFS(xd_net,xd_sp,{p},xd_blk,2,xd_k,{k})+SUMIFS(xd_tc,xd_sp,{p},xd_k,{k}),2))')
        f['sk'] = f'=IF(ABS({a("amt")})>=0.005,{a("mend")}*{SKM}+{OFFS["pm"]}+{i},0)'
        return f
    cd_table(cd, 'pm', ['p', 'k', 'mend', 'amt', 'sk'], N_RY * NM, pmrow)
    # 商业 month fees: keys on 查询底稿 too
    def sfrow(i, rr, c):
        a = c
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
        auto(ws, rr, 'B', e(pick(dict(z=f'INDEX(zd_cat_t,{ix["z"]})', t=f'INDEX(tz_atype_t,{ix["t"]})', h='"返利红包"', w='"工资"',
                                      p='"高开净额＋提成"', s='"过票费用"', g='"购进"'))))
        auto(ws, rr, 'C', e(pick(dict(z=f'INDEX(zd_memo,{ix["z"]})', t=f'INDEX(tz_memo,{ix["t"]})', h=f'INDEX(hb_prod_t,{ix["h"]})',
                                      w=f'TEXT(INDEX(gz_m,{ix["w"]}),"yyyy-mm")', p=f'TEXT(INDEX(pm_mend,{ix["p"]}),"yyyy-mm")',
                                      s=f'TEXT(INDEX(sd_mend,{ix["s"]}),"yyyy-mm")', g=f'INDEX(gd_prod_t,{ix["g"]})'))))
        auto(ws, rr, 'D', e(f'IF({sv}="g",INDEX(gd_q,{ix["g"]}),"")'), QTYF)
        auto(ws, rr, 'E', e(f'IF({sv}="g",INDEX(gd_price,{ix["g"]}),"")'), QTYF)
        inc = pick(dict(z='0', t=f'IF(yfm_t=4,-INDEX(tz_t,{ix["t"]}),IF(yfm_t=2,INDEX(tz_f,{ix["t"]}),INDEX(tz_w1,{ix["t"]})))',
                        h=f'INDEX(hb_amt,{ix["h"]})', w=f'INDEX(gz_pay,{ix["w"]})', p=f'INDEX(pm_amt,{ix["p"]})',
                        s=f'INDEX(sd_fee,{ix["s"]})', g=f'INDEX(gd_amt,{ix["g"]})'))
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
    title(ws, '=选年&"年 客户销售月报"', 'P')
    note(ws, '每个客户每个月的销售额（含厂家直发）。黄格子可以只看一个业务员（他卖的）、区域、事业部；开账以前的月份用【历史数据】③。', 'P', height=28)
    selector(ws, 'B3', 'A3', '业务员')
    selector(ws, 'D3', 'C3', '区域')
    selector(ws, 'F3', 'E3', '事业部')
    S = lambda c_: f"'{KXS}'!${c_}$3"
    hidden_names(ws, [('kx_sp', f'={person_idx(tr(S("B")))}', '0'), ('kx_reg', f'={idx(tr(S("D")), "reg_name")}', '0'),
                      ('kx_dept', f'={idx(tr(S("F")), "dept_name")}', '0')], 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    xf = f'{crit("xd_sp", "kx_sp")},{crit("xd_reg", "kx_reg")},{crit("xd_dept", "kx_dept")}'
    lf = f'{crit("lk_sp", "kx_sp")},{crit("lk_reg", "kx_reg")},{crit("lk_dept", "kx_dept")}'
    def month_val(m, cus):
        mi_ = f'(选年*12+{m})'
        return (f'IF({mi_}<报_开账mi,SUMIFS(lk_amt,lk_cus,{cus},lk_mi,{mi_},lk_ok,1,{lf}),'
                f'SUMIFS(xd_amt,xd_cus,{cus},xd_blk,2,xd_mi,{mi_},{xf}))')
    def frow(i, rr, c):
        a = c
        lo, hi = 'DATE(选年,1,0)', 'DATE(选年,12,31)'
        y = (f'SUMIFS(xd_amt,xd_cus,{i},xd_blk,2,{per("xd_d", lo, hi)},{xf})'
             f'+SUMIFS(lk_amt,lk_cus,{i},lk_ok,1,lk_mi,">"&选年*12,lk_mi,"<="&选年*12+12,{lf})')
        return {'y': f'=IF(INDEX(kh_first,{i})=0,0,{y})', 'f': f'=IF(ABS({a("y")})>=0.005,1,0)', 'c': cum(a, 'c', i, rr, 'f')}
    cd_table(cd, 'kx', ['y', 'f', 'c'], N_KH, frow)
    heads_at(ws, 5, [('A', '客户'), ('B', '区域'), ('C', '业务员')] + [(CL(3 + m), f'{m}月') for m in range(1, 13)] + [('P', '全年')])
    total(ws, 6, 'A', '合计')
    for c_ in 'BC':
        total(ws, 6, c_, None)
    for m in range(1, 13):
        mi_ = f'(选年*12+{m})'
        total(ws, 6, CL(3 + m), f'=IF({mi_}<报_开账mi,SUMIFS(lk_amt,lk_mi,{mi_},lk_ok,1,{lf}),SUMIFS(xd_amt,xd_blk,2,xd_mi,{mi_},xd_cus,">0",{xf}))',
              MONEYF)
    total(ws, 6, 'P', '=SUM(D6:O6)', MONEYF)
    r0 = 7
    for k in range(1, L_KX + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({k},kx_c,0),0)', '0')
        ix = f'$Q{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(f'INDEX(kh_name,{ix})'))
        auto(ws, rr, 'B', e(f'INDEX(kh_region,{ix})'))
        auto(ws, rr, 'C', e(f'INDEX(kh_sp_t,{ix})'))
        for m in range(1, 13):
            mcell(ws, rr, CL(3 + m), e(month_val(m, ix)))
        mcell(ws, rr, 'P', e(f'SUM(D{rr}:O{rr})'))
    ws.column_dimensions['Q'].hidden = True
    lined(ws, f'A{r0}:P{r0 + L_KX - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 44, 'B': 8, 'C': 9, 'P': 14})
    for m in range(1, 13):
        ws.column_dimensions[CL(3 + m)].width = 12
    ws.freeze_panes = 'B7'
    PRINT[KXS] = f"'{KXS}'!$A$1:$P${r0 + L_KX - 1}"


# ===================================================================================== 供应商进货
def build_gjx(ws, cd):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=选年&"年 供应商进货月报"', 'P')
    note(ws, '① 每个厂家每个月的来货金额（购进＋厂家直发的进价；开账以前的购进也算）。② B 栏选一个厂家（空＝第一个），看每个商品每个月的来货。', 'P', height=28)
    lo, hi = 'DATE(选年,1,0)', 'DATE(选年,12,31)'
    def gval(sup, m):
        mi_ = f'(选年*12+{m})'
        return f'SUMIFS(gd_amt,gd_sup,{sup},gd_st,1,gd_mi,{mi_})+SUMIFS(xd_cost,xd_sup,{sup},xd_blk,2,xd_mi,{mi_})'
    def frow(i, rr, c):
        a = c
        y = f'SUMIFS(gd_amt,gd_sup,{i},gd_st,1,{per("gd_d", lo, hi)})+SUMIFS(xd_cost,xd_sup,{i},xd_blk,2,{per("xd_d", lo, hi)})'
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
        auto(ws, rr, 'B', e(f'SUMIFS(gd_q,gd_sup,{ix},gd_st,1,{per("gd_d", lo, hi)})+SUMIFS(xd_q,xd_sup,{ix},xd_blk,2,{per("xd_d", lo, hi)})'),
             QTYF)
        for m in range(1, 13):
            mcell(ws, rr, CL(2 + m), e(gval(ix, m)))
        mcell(ws, rr, 'O', e(f'SUM(C{rr}:N{rr})'))
    r1 = r0 + L_GJ - 1
    for c_ in [CL(2 + m) for m in range(1, 13)] + ['O']:
        total(ws, 6, c_, f'=SUM({c_}{r0}:{c_}{r1})', MONEYF)
    total(ws, 6, 'B', f'=SUM(B{r0}:B{r1})', QTYF)
    lined(ws, f'A{r0}:O{r1}', f'$A{r0}<>""')
    # ② one supplier by product
    s0 = r1 + 2
    section(ws, s0, '② 一个厂家的商品')
    selector(ws, f'B{s0 + 1}', f'A{s0 + 1}', '厂家')
    bsel = f"'{GJX}'!$B${s0 + 1}"
    hidden_names(ws, [('gj_sup', f'=IF({idx(tr(bsel), "wl_name")}>0,{idx(tr(bsel), "wl_name")},IFERROR(MATCH(1,gjl_c,0),0))', '0')], 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    def prow_(i, rr, c):
        a = c
        y = (f'SUMIFS(gd_amt,gd_sup,gj_sup,gd_p,{i},gd_st,1,{per("gd_d", lo, hi)})'
             f'+SUMIFS(xd_cost,xd_sup,gj_sup,xd_p,{i},xd_blk,2,{per("xd_d", lo, hi)})')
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
        auto(ws, rr, 'B', e(f'SUMIFS(gd_q,gd_sup,gj_sup,gd_p,{ix},gd_st,1,{per("gd_d", lo, hi)})'
                            f'+SUMIFS(xd_q,xd_sup,gj_sup,xd_p,{ix},xd_blk,2,{per("xd_d", lo, hi)})'), QTYF)
        for m in range(1, 13):
            mi_ = f'(选年*12+{m})'
            mcell(ws, rr, CL(2 + m), e(f'SUMIFS(gd_amt,gd_sup,gj_sup,gd_p,{ix},gd_st,1,gd_mi,{mi_})'
                                      f'+SUMIFS(xd_cost,xd_sup,gj_sup,xd_p,{ix},xd_blk,2,xd_mi,{mi_})'))
        mcell(ws, rr, 'O', e(f'SUM(C{rr}:N{rr})'))
    ws.column_dimensions['Q'].hidden = True
    lined(ws, f'A{p0}:O{p0 + N_SP - 1}', f'$A{p0}<>""')
    widths(ws, {'A': 26, 'B': 12, 'O': 14})
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 12
    PRINT[GJX] = f"'{GJX}'!$A$1:$O${p0 + N_SP - 1}"


# ===================================================================================== 区域销售
def build_qyx(ws, cd):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=选年&"年 区域销售查询"', 'O')
    note(ws, '黄格子任意填（空＝全部）：区域、客户、业务员、商品。① 每个区域每个月；② 每个商品每个月；③ 区间（首页的起止日期）里的每一笔。', 'O', height=28)
    for c_, lab in (('B', '区域'), ('D', '客户'), ('F', '业务员'), ('H', '商品')):
        selector(ws, f'{c_}3', f'{chr(ord(c_) - 1)}3', lab)
    S = lambda c_: f"'{QYX}'!${c_}$3"
    hidden_names(ws, [('qy_reg', f'={idx(tr(S("B")), "reg_name")}', '0'), ('qy_cus', f'={idx(tr(S("D")), "kh_name")}', '0'),
                      ('qy_sp', f'={person_idx(tr(S("F")))}', '0'), ('qy_p', f'={idx(tr(S("H")), "sp_name")}', '0')], 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    base = f'xd_blk,2,{crit("xd_cus", "qy_cus")},{crit("xd_sp", "qy_sp")},{crit("xd_p", "qy_p")}'
    lo, hi = 'DATE(选年,1,0)', 'DATE(选年,12,31)'
    def rrow(i, rr, c):
        a = c
        reg = i if i <= N_REG else 0
        y = f'SUMIFS(xd_amt,xd_reg,{reg},{base},{per("xd_d", lo, hi)})'
        ok = (f'AND(OR(qy_reg=0,qy_reg={reg}),{"INDEX(reg_first," + str(i) + ")=1" if i <= N_REG else "TRUE"})')
        return {'y': f'=IF({ok},{y},0)', 'f': f'=IF(ABS({a("y")})>=0.005,1,0)', 'c': cum(a, 'c', i, rr, 'f')}
    cd_table(cd, 'qyr', ['y', 'f', 'c'], N_REG + 1, rrow)
    def prow_(i, rr, c):
        a = c
        y = f'SUMIFS(xd_amt,xd_p,{i},{base},{crit("xd_reg", "qy_reg")},{per("xd_d", lo, hi)})'
        q = f'SUMIFS(xd_q,xd_p,{i},{base},{crit("xd_reg", "qy_reg")},{per("xd_d", lo, hi)})'
        return {'y': f'=IF(INDEX(sp_first,{i})=0,0,{y})', 'q': f'=IF(INDEX(sp_first,{i})=0,0,{q})',
                'f': f'=IF(ABS({a("y")})+ABS({a("q")})>=0.005,1,0)', 'c': cum(a, 'c', i, rr, 'f')}
    cd_table(cd, 'qyp', ['y', 'q', 'f', 'c'], N_SP, prow_)
    section(ws, 4, '① 每个区域')
    heads_at(ws, 5, [('A', '区域'), ('B', '数量（全年）')] + [(CL(2 + m), f'{m}月') for m in range(1, 13)] + [('O', '全年金额')])
    r0 = 6
    nreg = N_REG + 1
    for k in range(1, nreg + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({k},qyr_c,0),0)', '0')
        ix = f'$Q{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        regv = f'IF({ix}>{N_REG},0,{ix})'
        auto(ws, rr, 'A', e(f'IF({ix}>{N_REG},"（没有区域）",INDEX(reg_name,{ix}))'))
        auto(ws, rr, 'B', e(f'SUMIFS(xd_q,xd_reg,{regv},{base},{per("xd_d", lo, hi)})'), QTYF)
        for m in range(1, 13):
            mcell(ws, rr, CL(2 + m), e(f'SUMIFS(xd_amt,xd_reg,{regv},{base},xd_mi,选年*12+{m})'))
        mcell(ws, rr, 'O', e(f'SUM(C{rr}:N{rr})'))
    r1 = r0 + nreg - 1
    lined(ws, f'A{r0}:O{r1}', f'$A{r0}<>""')
    s2 = r1 + 2
    section(ws, s2, '② 每个商品')
    heads_at(ws, s2 + 1, [('A', '商品'), ('B', '数量（全年）')] + [(CL(2 + m), f'{m}月') for m in range(1, 13)] + [('O', '全年金额')])
    p0 = s2 + 2
    for k in range(1, N_SP + 1):
        rr = p0 + k - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({k},qyp_c,0),0)', '0')
        ix = f'$Q{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(f'INDEX(sp_name,{ix})'))
        auto(ws, rr, 'B', e(f'INDEX(qyp_q,{ix})'), QTYF)
        for m in range(1, 13):
            mcell(ws, rr, CL(2 + m), e(f'SUMIFS(xd_amt,xd_p,{ix},{base},{crit("xd_reg", "qy_reg")},xd_mi,选年*12+{m})'))
        mcell(ws, rr, 'O', e(f'SUM(C{rr}:N{rr})'))
    p1 = p0 + N_SP - 1
    lined(ws, f'A{p0}:O{p1}', f'$A{p0}<>""')
    s3 = p1 + 2
    section(ws, s3, '="③ 每一笔（"&区间&"）"')
    heads_at(ws, s3 + 1, [('A', '日期'), ('B', '客户'), ('C', '区域'), ('D', '业务员'), ('E', '商业'), ('F', '商品'), ('G', '数量'),
                          ('H', '单价'), ('I', '金额')])
    d0 = s3 + 2
    flt = f'{base},{crit("xd_reg", "qy_reg")},xd_ok,1,{per("xd_d", "区间前", "区间止")}'
    key_chain(ws, d0, L_QY, [('T', f'_xlfn.MINIFS(xd_key,{flt},xd_key,">"&{{p}})')], 'U')
    for t in range(1, L_QY + 1):
        rr = d0 + t - 1
        k = f'$U{rr}'
        x = f'MOD({k},{SKM})'
        e = lambda body: f'=IF({k}=0,"",{body})'
        g = lambda n: f'INDEX({n},{x})'
        auto(ws, rr, 'A', e(g('xd_d')), DATE)
        auto(ws, rr, 'B', e(g('xd_cus_t')))
        auto(ws, rr, 'C', e(f'IF({g("xd_reg")}>0,INDEX(reg_name,{g("xd_reg")}),"")'))
        auto(ws, rr, 'D', e(f'IF({g("xd_sp")}>0,INDEX(ry_name,{g("xd_sp")}),"")'))
        auto(ws, rr, 'E', e(g('xd_biz_t')))
        auto(ws, rr, 'F', e(g('xd_prod_t')))
        auto(ws, rr, 'G', e(g('xd_q')), QTYF)
        auto(ws, rr, 'H', e(g('xd_price')), QTYF)
        mcell(ws, rr, 'I', e(g('xd_amt')))
    ws.column_dimensions['Q'].hidden = True
    lined(ws, f'A{d0}:I{d0 + L_QY - 1}', f'$A{d0}<>""')
    widths(ws, {'A': 26, 'B': 36, 'O': 14})
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 12
    PRINT[QYX] = f"'{QYX}'!$A$1:$O${d0 + L_QY - 1}"


# ===================================================================================== 业务员查询
def build_ywc(ws, cd):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=yw_name&" "&选年&"年 业务员查询"', 'M')
    note(ws, 'B3 填业务员（姓名或编号；空＝第一个有销售的业务员）。上面是全年每个月，下面是区间（首页的起止日期）里他的每一笔销售。'
             '高开净额＝高开－业务员承担；实发要看客户回款，在【业务员工资】。', 'M', height=32)
    selector(ws, 'B3', 'A3', '业务员')
    b3 = f"'{YWC}'!$B$3"
    hidden_names(ws, [('yw_j', f'=IF({person_idx(tr(b3))}>0,{person_idx(tr(b3))},IFERROR(MATCH(1,rd_ck,0),0))', '0'),
                      ('yw_name', '=IF(yw_j=0,"",INDEX(ry_name,yw_j))', None)], 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    heads_at(ws, 5, [('A', '月份'), ('B', '销售金额'), ('C', '底价金额'), ('D', '高开'), ('E', '业务员承担'), ('F', '高开净额'),
                     ('G', '提成'), ('H', '底价结算应交'), ('I', '发的钱'), ('J', '月末应付他')])
    for m in range(1, 13):
        rr = 5 + m
        mi_ = f'(选年*12+{m})'
        x = lambda col_, extra='': f'SUMIFS({col_},xd_sp,yw_j,xd_blk,2,xd_mi,{mi_}{extra})'
        mend = f'DATE(选年,{m + 1},0)'
        plain(ws, rr, 'A', f'{m}月')
        g = lambda body: f'=IF(yw_j=0,"",{body})'
        mcell(ws, rr, 'B', g(x('xd_amt')))
        mcell(ws, rr, 'C', g(x('xd_djamt', ',xd_rt,1')))
        mcell(ws, rr, 'D', g(x('xd_gk')))
        mcell(ws, rr, 'E', g(x('xd_burden')))
        mcell(ws, rr, 'F', g(x('xd_net')))
        mcell(ws, rr, 'G', g(x('xd_tc')))
        mcell(ws, rr, 'H', g(x('xd_ar', ',xd_st,3')))
        mcell(ws, rr, 'I', g(f'-SUMIFS(zd_w1f,zd_prow,{POFF[3]}+yw_j,zd_mi,{mi_})'))
        bal = (f'SUMIFS(qy_w1,qy_prow,{POFF[3]}+yw_j)+SUMIFS(xd_net,xd_sp,yw_j,xd_blk,1)+SUMIFS(xd_net,xd_sp,yw_j,xd_blk,2,xd_d,"<="&{mend})+SUMIFS(xd_tc,xd_sp,yw_j,xd_d,"<="&{mend})'
               f'+SUMIFS(tz_w1,tz_prow,{POFF[3]}+yw_j,tz_d,"<="&{mend})+SUMIFS(zd_w1f,zd_prow,{POFF[3]}+yw_j,zd_d,"<="&{mend})')
        mcell(ws, rr, 'J', g(f'IF({mend}<报_开账日,"",{bal})'))
    total(ws, 18, 'A', '全年')
    for c_ in 'BCDEFGHI':
        total(ws, 18, c_, f'=SUM({c_}6:{c_}17)', MONEYF)
    section(ws, 20, '="每一笔（"&区间&"）"')
    heads_at(ws, 21, [('A', '日期'), ('B', '客户'), ('C', '商业'), ('D', '商品'), ('E', '数量'), ('F', '单价'), ('G', '金额'), ('H', '底价金额'),
                      ('I', '高开'), ('J', '承担'), ('K', '高开净额'), ('L', '结算'), ('M', '回款')])
    d0 = 22
    flt = f'xd_sp,yw_j,xd_blk,2,xd_ok,1,{per("xd_d", "区间前", "区间止")}'
    key_chain(ws, d0, L_YW, [('T', f'IF(yw_j=0,0,_xlfn.MINIFS(xd_key,{flt},xd_key,">"&{{p}}))')], 'U')
    for t in range(1, L_YW + 1):
        rr = d0 + t - 1
        k = f'$U{rr}'
        x = f'MOD({k},{SKM})'
        e = lambda body: f'=IF({k}=0,"",{body})'
        g = lambda n: f'INDEX({n},{x})'
        auto(ws, rr, 'A', e(g('xd_d')), DATE)
        auto(ws, rr, 'B', e(g('xd_cus_t')))
        auto(ws, rr, 'C', e(g('xd_biz_t')))
        auto(ws, rr, 'D', e(g('xd_prod_t')))
        auto(ws, rr, 'E', e(g('xd_q')), QTYF)
        auto(ws, rr, 'F', e(g('xd_price')), QTYF)
        for c_, n in zip('GHIJK', ('xd_amt', 'xd_djamt', 'xd_gk', 'xd_burden', 'xd_net')):
            mcell(ws, rr, c_, e(g(n)))
        auto(ws, rr, 'L', e(SETTLE_NAME.format(s=g('xd_st'))))
        auto(ws, rr, 'M', e(f'IF({g("xd_arpos")}<=0,"",IF({g("xd_openq")}<=0.005,"已回",IF({g("xd_openq")}<{g("xd_arpos")}-0.005,"部分","未回")))'))
    lined(ws, f'A{d0}:M{d0 + L_YW - 1}', f'$A{d0}<>""')
    widths(ws, {'A': 12, 'B': 36, 'C': 10, 'D': 22, 'E': 9, 'F': 9, 'G': 12, 'H': 12, 'I': 12, 'J': 12, 'K': 12, 'L': 9, 'M': 7})
    ws.freeze_panes = 'A6'
    PRINT[YWC] = f"'{YWC}'!$A$1:$M${d0 + L_YW - 1}"


# ===================================================================================== 业务员工资
def build_ywg(ws, cd):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=选年&"年"&选月&"月份 业务员工资（高开返点、提成）、后勤工资"', 'P')
    note(ws, '① 应发＝高开－高开扣点（业务员承担：开票、不开票的扣点，底价过票费，快递分担）；客户付款的单子没回款的本月先扣（应扣），以前月份暂扣的这个月回了款就补（应补）；'
             '实发＝应发－应扣＋应补＋调整。底价结算的业务员不发高开，“底价结算应交”是他这个月要交的底价和费用。② 暂扣、补发是哪些客户。③ 区域提成。④ 后勤工资表。', 'P', height=46)
    heads_at(ws, 4, [('A', '业务员'), ('B', '事业部'), ('C', '结算方式'), ('D', '销售金额'), ('E', '底价金额'), ('F', '高开返点'),
                     ('G', '高开扣点'), ('H', '应发工资'), ('I', '应扣\n（客户没回款）'), ('J', '应补\n（以前月份回款）'), ('K', '调整'),
                     ('L', '实发工资'), ('M', '提成'), ('N', '合计应发'), ('O', '底价结算应交'), ('P', '本月已发')], height=40)
    r_t = 5
    total(ws, r_t, 'A', '合计')
    r0 = 6
    for k in range(1, N_RY + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'R', f'=IFERROR(MATCH({k},rd_ck,0),0)', '0')
        ix = f'$R{rr}'
        g = lambda n: f'INDEX({n},{ix})'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(g('rd_name')))
        auto(ws, rr, 'B', e(f'IF({g("rd_dept")}>0,INDEX(dept_name,{g("rd_dept")}),"")'))
        auto(ws, rr, 'C', e(f'IF({g("rd_mode")}=2,"底价结算","高开返点")'))
        for c_, n in zip('DEFGHIJK', ('rd_sales', 'rd_dj', 'rd_gk', 'rd_bur', 'rd_due', 'rd_hold', 'rd_back', 'rd_adj')):
            mcell(ws, rr, c_, e(g(n)))
        mcell(ws, rr, 'L', e(g('rd_pay')))
        mcell(ws, rr, 'M', e(g('rd_tc')))
        mcell(ws, rr, 'N', e(f'{g("rd_pay")}+{g("rd_tc")}'))
        mcell(ws, rr, 'O', e(g('rd_m3ar')))
        mcell(ws, rr, 'P', e(g('rd_paid')))
    r1 = r0 + N_RY - 1
    for c_ in 'DEFGHIJKLMNOP':
        total(ws, r_t, c_, f'=SUM({c_}{r0}:{c_}{r1})', MONEYF)
    for c_ in 'BC':
        total(ws, r_t, c_, None)
    lined(ws, f'A{r0}:P{r1}', f'$A{r0}<>""')
    ws.column_dimensions['R'].hidden = True
    # ② 暂扣、补发
    s2 = r1 + 2
    section(ws, s2, '② 暂扣（客户这个月没回款）、补发（以前月份的这个月回了款）')
    heads_at(ws, s2 + 1, [('A', '业务员'), ('B', '日期'), ('C', '客户'), ('D', '商品'), ('E', '金额'), ('F', '高开净额'), ('G', '应扣'),
                          ('H', '应补')])
    def wkrow(i, rr, c):
        return {'k': f'=IF(AND(INDEX(xd_sp,{i})>0,ABS(INDEX(xd_hold,{i}))+ABS(INDEX(xd_back,{i}))>=0.005),INDEX(xd_sp,{i})*1E10+INDEX(xd_key,{i}),0)'}
    cd_table(cd, 'wk', ['k'], NXD, wkrow)
    d0 = s2 + 2
    key_chain(ws, d0, L_WK, [('T', '_xlfn.MINIFS(wk_k,wk_k,">"&{p})')], 'U')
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
    # ③ 区域提成
    s3 = d1 + 2
    section(ws, s3, '③ 区域提成（提成基数＝底价金额；公司开货、调拨、赠送、样品、活动、内购不算）')
    heads_at(ws, s3 + 1, [('A', '事业部'), ('B', '提成基数'), ('C', '提成')])
    t0 = s3 + 2
    for i in range(1, N_DEPT + 2):
        rr = t0 + i - 1
        d = i if i <= N_DEPT else 0
        nm_ = f'INDEX(dept_name,{i})' if i <= N_DEPT else '"没有事业部的"'
        inm = per('xd_d', '月初前', '月末日')
        auto(ws, rr, 'A', f'=IF(SUMIFS(xd_tc,xd_dept,{d},{inm})=0,"",{nm_})')
        mcell(ws, rr, 'B', f'=IF(A{rr}="","",SUMIFS(xd_djamt,xd_dept,{d},xd_tc,"<>0",{inm}))')
        mcell(ws, rr, 'C', f'=IF(A{rr}="","",SUMIFS(xd_tc,xd_dept,{d},{inm}))')
    t1 = t0 + N_DEPT
    lined(ws, f'A{t0}:C{t1}', f'$A{t0}<>""')
    # ④ 后勤工资表
    s4 = t1 + 2
    section(ws, s4, '④ 后勤工资表')
    gcols = [('A', '姓名'), ('B', '岗位'), ('C', '出勤天数'), ('D', '基本工资'), ('E', '工龄工资'), ('F', '奖金／效益'), ('G', '出差补贴'),
             ('H', '其他应发'), ('I', '应发合计'), ('J', '养老'), ('K', '医疗'), ('L', '失业'), ('M', '大额医疗'), ('N', '扣预支'),
             ('O', '其他扣款'), ('P', '实付工资')]
    heads_at(ws, s4 + 1, gcols)
    g0 = s4 + 2
    key_chain(ws, g0, L_GZ, [('V', f'_xlfn.MINIFS(gz_row,gz_ok,1,gz_mi,选mi,gz_row,">"&{{p}})')], 'W')
    for t in range(1, L_GZ + 1):
        rr = g0 + t - 1
        k = f'$W{rr}'
        e = lambda body: f'=IF({k}=0,"",{body})'
        g = lambda n: f'INDEX({n},{k})'
        auto(ws, rr, 'A', e(g('gz_name_t')))
        auto(ws, rr, 'B', e(f'IF({g("gz_ry")}>0,INDEX(ry_post,{g("gz_ry")}),"")'))
        auto(ws, rr, 'C', e(f'N({g("gz_days_r")})'), '0.#')
        for c_, n in zip('DEFGH', ('gz_base', 'gz_sen', 'gz_bonus', 'gz_travel', 'gz_oadd')):
            mcell(ws, rr, c_, e(g(n)))
        mcell(ws, rr, 'I', e(g('gz_gross')))
        for c_, n in zip('JKLMNO', ('gz_ins1', 'gz_ins2', 'gz_ins3', 'gz_ins4', 'gz_adv', 'gz_oded')):
            mcell(ws, rr, c_, e(g(n)))
        mcell(ws, rr, 'P', e(g('gz_pay')))
    g1 = g0 + L_GZ - 1
    lined(ws, f'A{g0}:P{g1}', f'$A{g0}<>""')
    widths(ws, {'A': 26, 'B': 10, 'C': 10, 'D': 13, 'E': 13, 'F': 12, 'G': 12, 'H': 12, 'I': 13, 'J': 12, 'K': 12, 'L': 12, 'M': 12,
                'N': 12, 'O': 13, 'P': 12})
    ws.freeze_panes = 'B5'
    PRINT[YWG] = f"'{YWG}'!$A$1:$P${g1}"
