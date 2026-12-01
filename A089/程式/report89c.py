"""过票费用, 红包汇总, 保证金台账, 费用明细, 数据检查 of the A089 report book (第三版)."""
from openpyxl.styles import Font
from rbase89 import *
import ledger89b as XB
import ledger89c as LC
import plitems89 as PI

L_HB = 30 if SMALL else 300
L_BZ = 15 if SMALL else 60
L_FY = 40 if SMALL else 80
L_SJ = 80 if SMALL else 500


def cum(a, key, i, rr, flag):
    return f'={"0" if i == 1 else a(key).replace(str(rr), str(rr - 1))}+{a(flag)}'


def build(sh, r):
    cd = sh[CD]
    build_gpf(sh[GPF])
    build_hbh(sh[HBH], cd)
    build_bzj(sh[BZJ], cd)
    build_fym(sh[FYM], cd)
    build_sjj(sh[SJJ], cd, sh[HOME])


def in_k(k):
    return f'AND({k}>=0,{k}<{NM})'


# ===================================================================================== 过票费用
GP_COLS = [('b1', '管理费基数\n（出库／进货／提款）'), ('b2', '开票金额'), ('b3', '高开基数'), ('np', '单据数'), ('f1', '管理费'),
           ('f2', '发票费'), ('f3a', '高开费1\n（阈值以内）'), ('f3b', '高开费2'), ('f5', '快递费\n（运费）'), ('f6', '纸张费'),
           ('calc', '测算合计'), ('ytot', '费用单'), ('fee', '用的\n（有费用单按费用单）'), ('burden', '业务员承担'), ('net', '公司负担')]


def build_gpf(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    last = CL(1 + len(GP_COLS))
    title(ws, '=期间&" 过票费用（商业每月的费用）"', last)
    note(ws, '按【商业登记】测算：管理费＝管理费率×基数（出库金额／进货金额／这个商业打给我们的提款金额）；发票费＝开发票金额的费率×开票金额；'
             '高开费＝高开基数（开票的：开票金额－进货价，或开票金额－底价，看商业登记 T 栏）阈值以内按费率1、超出按费率2（没有阈值全部按费率2）；'
             '快递费＝销售录入的运费；纸张费＝每张单据（同一天、同一商业、同一客户）。【商业费用】登记了金额的月份按费用单。'
             '业务员承担的扣点和运费从他的高开里扣，公司负担＝用的－业务员承担。', last, height=58)
    heads_at(ws, 4, [('A', '商业')] + [(CL(2 + j), h) for j, (_k, h) in enumerate(GP_COLS)], height=44)
    total(ws, 5, 'A', '合计')
    r0 = 6
    for b in range(1, N_SY + 1):
        rr = r0 + b - 1
        row = f'({b}-1)*{NM}+选k+1'
        ok = f'AND(INDEX(sy_first,{b})=1,{in_k("选k")})'
        auto(ws, rr, 'A', f'=IF(INDEX(sy_first,{b})=1,INDEX(sy_name,{b}),"")')
        for j, (k, _h) in enumerate(GP_COLS):
            v = f'INDEX(sd_fee,{row})-INDEX(sd_burden,{row})' if k == 'net' else f'INDEX(sd_{k},{row})'
            mcell(ws, rr, CL(2 + j), f'=IF({ok},{v},"")', '0' if k == 'np' else MONEYF)
    r1 = r0 + N_SY - 1
    for j, (k, _h) in enumerate(GP_COLS):
        c_ = CL(2 + j)
        total(ws, 5, c_, f'=SUM({c_}{r0}:{c_}{r1})', '0' if k == 'np' else MONEYF)
    lined(ws, f'A{r0}:{last}{r1}', f'$A{r0}<>""')
    s2 = r1 + 2
    section(ws, s2, '② 一个商业每个月')
    selector(ws, f'B{s2 + 1}', f'A{s2 + 1}', '商业')
    bsel = f"'{GPF}'!$B${s2 + 1}"
    hidden_names(ws, [('gp_b', f'=IF({idx(tr(bsel), "sy_name")}>0,{idx(tr(bsel), "sy_name")},IFERROR(MATCH({ST["过票商业"]},sy_type,0),0))', '0')],
                 'S', 'T')
    for c_ in 'ST':
        ws.column_dimensions[c_].hidden = True
    auto(ws, s2 + 1, 'C', '=IF(gp_b=0,"",INDEX(sy_name,gp_b))')
    heads_at(ws, s2 + 2, [('A', '月份')] + [(CL(2 + j), h) for j, (_k, h) in enumerate(GP_COLS)], height=44)
    for m in range(1, 13):
        rr = s2 + 2 + m
        km = f'(选年*12+{m}-报_开账mi)'
        row = f'(gp_b-1)*{NM}+{km}+1'
        plain(ws, rr, 'A', f'{m}月')
        ok = f'AND(gp_b>0,{km}>=0,{km}<{NM})'
        for j, (k, _h) in enumerate(GP_COLS):
            v = f'INDEX(sd_fee,{row})-INDEX(sd_burden,{row})' if k == 'net' else f'INDEX(sd_{k},{row})'
            mcell(ws, rr, CL(2 + j), f'=IF({ok},{v},"")', '0' if k == 'np' else MONEYF)
    total(ws, s2 + 15, 'A', '全年')
    for j, (k, _h) in enumerate(GP_COLS):
        c_ = CL(2 + j)
        total(ws, s2 + 15, c_, f'=SUM({c_}{s2 + 3}:{c_}{s2 + 14})', '0' if k == 'np' else MONEYF)
    widths(ws, {'A': 14})
    for j in range(len(GP_COLS)):
        ws.column_dimensions[CL(2 + j)].width = 13
    ws.freeze_panes = 'B5'
    PRINT[GPF] = f"'{GPF}'!$A$1:${last}${s2 + 15}"


# ===================================================================================== 红包汇总
def build_hbh(ws, cd):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '=选年&"年 直营红包汇总（晒单红包）"', 'P')
    note(ws, '每个连锁每个月应返的红包（录入本【直营红包费用】），全年已发（资金录入“付返利红包”），月末还没发的。'
             '“没有对象的”＝期初余额、资金录入没填客户的红包。', 'P', height=28)
    lo, hi = 'DATE(选年,1,0)', 'DATE(选年,12,31)'
    def frow(i, rr, c):
        a = c
        prow_ = POFF[1] + i
        f = {'acc': f'=IF(INDEX(kh_first,{i})=0,0,SUMIFS(hb_amt,hb_cus,{i},hb_ok,1,{per("hb_mend", lo, hi)}))',
             'pay': f'=IF(OR(INDEX(kh_first,{i})=0,INDEX(wd_az,{prow_})=0),0,-SUMIFS(zd_hf,zd_prow,{prow_},{per("zd_d", lo, hi)}))',
             'bal': f'=IF(INDEX(kh_first,{i})=0,0,INDEX(wd_he,{prow_}))'}
        f['f'] = f'=IF(ABS({a("acc")})+ABS({a("pay")})+ABS({a("bal")})>=0.005,1,0)'
        f['c'] = cum(a, 'c', i, rr, 'f')
        return f
    cd_table(cd, 'hbl', ['acc', 'pay', 'bal', 'f', 'c'], N_KH, frow)
    heads_at(ws, 4, [('A', '客户')] + [(CL(1 + m), f'{m}月') for m in range(1, 13)] + [('N', '全年应返'), ('O', '全年已发'), ('P', '月末没发')])
    total(ws, 5, 'A', '合计')
    qn = 6                                     # first line: 期初余额 and 资金录入 rows without a 客户
    plain(ws, qn, 'A', '（没有对象的）')
    mcell(ws, qn, 'O', f'=-SUMIFS(zd_hf,zd_prow,0,{per("zd_d", lo, hi)})')
    mcell(ws, qn, 'P', '=SUMIFS(qy_h,qy_prow,0)+SUMIFS(zd_hf,zd_prow,0,zd_d,"<="&月末日)')
    r0 = 7
    for k in range(1, L_HB + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'R', f'=IFERROR(MATCH({k},hbl_c,0),0)', '0')
        ix = f'$R{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(f'INDEX(kh_name,{ix})'))
        for m in range(1, 13):
            mcell(ws, rr, CL(1 + m), e(f'SUMIFS(hb_amt,hb_cus,{ix},hb_ok,1,hb_mi,选年*12+{m})'))
        mcell(ws, rr, 'N', e(f'INDEX(hbl_acc,{ix})'))
        mcell(ws, rr, 'O', e(f'INDEX(hbl_pay,{ix})'))
        mcell(ws, rr, 'P', e(f'INDEX(hbl_bal,{ix})'))
    r1 = r0 + L_HB - 1
    for c_ in [CL(1 + m) for m in range(1, 13)] + ['N', 'O', 'P']:
        total(ws, 5, c_, f'=SUM({c_}{qn}:{c_}{r1})', MONEYF)
    ws.column_dimensions['R'].hidden = True
    lined(ws, f'A{r0}:P{r1}', f'$A{r0}<>""')
    widths(ws, {'A': 44, 'N': 13, 'O': 13, 'P': 13})
    for m in range(1, 13):
        ws.column_dimensions[CL(1 + m)].width = 11
    ws.freeze_panes = 'B6'
    PRINT[HBH] = f"'{HBH}'!$A$1:$P${r1}"


# ===================================================================================== 保证金台账
def build_bzj(ws, cd):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '="保证金台账（截至"&TEXT(月末日,"yyyy-mm-dd")&"）"', 'E')
    note(ws, '① 上游：我们交给厂家的（资金录入“上游保证金”：交＝支出，退回＝收入）；② 下游：代理交给我们的（“下游保证金”：收＝收入，退＝支出）。'
             '开账时的余额在【期初余额】。录入本【保证金登记】是收据台账，这里按资金录入算。', 'E', height=32)
    def frow(i, rr, c):
        a = c
        f = {}
        on = f'INDEX(wd_first,{i})=1'
        for s, dim in (('u', 'du'), ('d', 'dd')):
            f[f'{s}0'] = f'=IF({on},SUMIFS(qy_{dim},qy_prow,{i}),0)'
            col = f'zd_{dim}f'
            f[f'{s}in'] = f'=IF(AND({on},INDEX(wd_az,{i})=1),SUMIFS({col},zd_prow,{i},{col},">0",zd_d,"<="&月末日),0)'
            f[f'{s}out'] = f'=IF(AND({on},INDEX(wd_az,{i})=1),-SUMIFS({col},zd_prow,{i},{col},"<0",zd_d,"<="&月末日),0)'
            f[f'{s}e'] = f'=INDEX(wd_{dim}e,{i})'
            f[f'{s}f'] = (f'=IF(AND(INDEX(wd_first,{i})=1,ABS({a(s + "0")})+ABS({a(s + "in")})+ABS({a(s + "out")})+ABS({a(s + "e")})>=0.005),1,0)')
            f[f'{s}c'] = cum(a, f'{s}c', i, rr, f'{s}f')
        return f
    keys = ['u0', 'uin', 'uout', 'ue', 'uf', 'uc', 'd0', 'din', 'dout', 'de', 'df', 'dc']
    cd_table(cd, 'bz', keys, N_PARTY, frow)
    rr = 4
    for s, lab, l_in, l_out in (('u', '① 上游保证金（我们交给厂家的）', '开账以来交', '开账以来退回'),
                                ('d', '② 下游保证金（代理交给我们的）', '开账以来收', '开账以来退')):
        section(ws, rr, lab)
        heads_at(ws, rr + 1, [('A', '对象'), ('B', '开账时'), ('C', l_in), ('D', l_out), ('E', '月末余额')])
        r_t = rr + 2
        total(ws, r_t, 'A', '合计')
        r0 = r_t + 1
        for k in range(1, L_BZ + 1):
            q = r0 + k - 1
            helper(ws, q, 'G', f'=IFERROR(MATCH({k},bz_{s}c,0),0)', '0')
            ix = f'$G{q}'
            e = lambda body: f'=IF({ix}=0,"",{body})'
            auto(ws, q, 'A', e(f'INDEX(wd_name,{ix})'))
            for c_, k2 in zip('BCDE', (s + '0', s + 'in', s + 'out', s + 'e')):
                mcell(ws, q, c_, e(f'INDEX(bz_{k2},{ix})'))
        r1 = r0 + L_BZ - 1
        for c_ in 'BCDE':
            total(ws, r_t, c_, f'=SUM({c_}{r0}:{c_}{r1})', MONEYF)
        lined(ws, f'A{r0}:E{r1}', f'$A{r0}<>""')
        rr = r1 + 2
    ws.column_dimensions['G'].hidden = True
    widths(ws, {'A': 34, 'B': 14, 'C': 14, 'D': 14, 'E': 14})
    PRINT[BZJ] = f"'{BZJ}'!$A$1:$E${rr}"


# ===================================================================================== 费用明细
def build_fym(ws, cd):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=选年&"年 费用明细"', 'N')
    note(ws, '① 营业利润表的成本费用每个月（开账以后）。② 资金录入每个收支类别每个月的净额（收入－支出，开账以前的也列）。', 'N', height=28)
    section(ws, 4, '① 成本费用（营业利润表）')
    heads_at(ws, 5, [('A', '项目')] + [(CL(1 + m), f'{m}月') for m in range(1, 13)] + [('N', '本年')])
    lines = [('dist', '配送成本'), ('rpt', '返点成本')] + [(f'e{i + 1}', n) for i, n in enumerate(PL_EXP_ITEMS)] + [('exp', '营业费用合计')]
    for j, (k, lab) in enumerate(lines):
        rr = 6 + j
        plain(ws, rr, 'A', lab)
        for m in range(1, 13):
            km = f'(选年*12+{m}-报_开账mi)'
            if k == 'exp':
                f = f'=SUM({CL(1 + m)}{6 + 2}:{CL(1 + m)}{6 + 1 + len(PL_EXP_ITEMS)})'
            else:
                f = f'=IF(AND({km}>=0,{km}<{NM},{km}<=选k),INDEX(md_{k},{km}+1),"")'
            mcell(ws, rr, CL(1 + m), f, bold=(k == 'exp'))
        mcell(ws, rr, 'N', f'=SUM(B{rr}:M{rr})', bold=True)
    r1 = 6 + len(lines) - 1
    s2 = r1 + 2
    section(ws, s2, '② 资金录入的收支类别（收入－支出）')
    heads_at(ws, s2 + 1, [('A', '收支类别')] + [(CL(1 + m), f'{m}月') for m in range(1, 13)] + [('N', '本年')])
    lo, hi = 'DATE(选年,1,0)', 'DATE(选年,12,31)'
    def frow(i, rr, c):
        a = c
        y = f'SUMIFS(zd_inc,zd_cat,{i},zd_st,1,{per("zd_d", lo, hi)})+SUMIFS(zd_out,zd_cat,{i},zd_st,1,{per("zd_d", lo, hi)})'
        return {'f': f'=IF(INDEX(cat_first,{i})=0,0,IF(ABS({y})>=0.005,1,0))', 'c': cum(a, 'c', i, rr, 'f')}
    cd_table(cd, 'fyl', ['f', 'c'], N_CAT, frow)
    c0 = s2 + 2
    for k in range(1, L_FY + 1):
        rr = c0 + k - 1
        helper(ws, rr, 'P', f'=IFERROR(MATCH({k},fyl_c,0),0)', '0')
        ix = f'$P{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(f'INDEX(cat_name,{ix})'))
        for m in range(1, 13):
            mcell(ws, rr, CL(1 + m), e(f'SUMIFS(zd_net,zd_cat,{ix},zd_st,1,zd_mi,选年*12+{m})'))
        mcell(ws, rr, 'N', e(f'SUM(B{rr}:M{rr})'))
    ws.column_dimensions['P'].hidden = True
    lined(ws, f'A{c0}:N{c0 + L_FY - 1}', f'$A{c0}<>""')
    widths(ws, {'A': 22, 'N': 14})
    for m in range(1, 13):
        ws.column_dimensions[CL(1 + m)].width = 12
    PRINT[FYM] = f"'{FYM}'!$A$1:$N${c0 + L_FY - 1}"


# ===================================================================================== 数据检查
def build_sjj(ws, cd, home):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '数据检查（录入本有问题的行）', 'F')
    note(ws, '红字＝这一行不算（改好就算了）；“待查”＝钱算在账户上，但分不清记到哪里（资产负债表里的待查）；“注意”＝算了，看一下。'
             '行＝录入本那张表的行号。', 'F', height=30)
    srcs = []   # (sheet label, n rows, code formula(i), row-in-entry formula(i), content formula(i), msgs)
    def add(label, n, code, row, content, err_msgs, warn_msgs=None, pend_msgs=None):
        srcs.append((label, n, code, row, content, err_msgs, warn_msgs or [''], pend_msgs or ['']))
    xcode = lambda i: f'IF(INDEX(xd_err,{i})>0,INDEX(xd_err,{i}),IF(INDEX(xd_warn,{i})>0,100+INDEX(xd_warn,{i}),0))'
    add(XS, N_XS, lambda i: xcode(N_QY + i), lambda i: f'INDEX(xd_src,{N_QY}+{i})',
        lambda i: f'INDEX(xd_cus_t,{N_QY}+{i})&" "&INDEX(xd_prod_t,{N_QY}+{i})', XB.XD_ERR, XB.XD_WARN)
    add(GJ, N_GJ, lambda i: f'IF(INDEX(gd_err,{i})>0,INDEX(gd_err,{i}),IF(INDEX(gd_warn,{i})>1,100+INDEX(gd_warn,{i}),0))',
        lambda i: f'{GJ_R0 - 1}+{i}', lambda i: f'INDEX(gd_sup_t,{i})&" "&INDEX(gd_prod_t,{i})', LC.GD_ERR, LC.GD_WARN)
    add(ZJ, N_ZJ, lambda i: (f'IF(INDEX(zd_err,{i})>0,INDEX(zd_err,{i}),IF(AND(INDEX(zd_pc,{i})>0,INDEX(zd_pre,{i})=0),50+INDEX(zd_pc,{i}),'
                             f'IF(INDEX(zd_warn,{i})>1,100+INDEX(zd_warn,{i}),0)))'),
        lambda i: f'{ZJ_R0 - 1}+{i}', lambda i: f'INDEX(zd_memo,{i})', LC.ZD_ERR, LC.ZD_WARN, LC.ZD_PEND)
    add(KC, N_KCB * N_KC, lambda i: f'INDEX(qk_err,{i})', lambda i: f'{KC_R0}+MOD({i}-1,{N_KC})',
        lambda i: f'INDEX(qk_biz_t,{i})&" "&INDEX(qk_prod_t,{i})', LC.QK_ERR)
    add(QY, N_QY, lambda i: f'INDEX(qy_err,{i})', lambda i: f'{QY_R0 - 1}+{i}',
        lambda i: f'INDEX(qy_item_t,{i})&" "&INDEX(qy_obj_t,{i})', LC.QY_ERR)
    add(GZ, N_GZ, lambda i: f'INDEX(gz_err,{i})', lambda i: f'{GZ_R0 - 1}+{i}', lambda i: f'INDEX(gz_name_t,{i})', LC.GZ_ERR)
    add(HB, N_HB, lambda i: f'INDEX(hb_err,{i})', lambda i: f'{HB_R0 - 1}+{i}', lambda i: f'INDEX(hb_cus_t,{i})', LC.HB_ERR)
    add(TZ, N_TZ, lambda i: f'INDEX(tz_err,{i})', lambda i: f'{TZ_R0 - 1}+{i}',
        lambda i: f'INDEX(tz_obj_t,{i})&" "&INDEX(tz_atype_t,{i})', LC.TZ_ERR)
    add(FY, N_FY, lambda i: f'INDEX(fy_err,{i})', lambda i: f'{FY_R0 - 1}+{i}', lambda i: f'INDEX(fy_biz_t,{i})', LC.FY_ERR)
    add(JG, N_JG, lambda i: f'INDEX(jg_err,{i})', lambda i: f'{JG_R0 - 1}+{i}', lambda i: f'INDEX(jg_pn,{i})',
        ['', '起用日期不对', '商品没填或不在【商品登记】里', '三个价都没填'])
    dup = '名字重复（只认上面那个）'
    add(SP, N_SP, lambda i: (f'IF(AND(INDEX(sp_name,{i})<>"",INDEX(sp_first,{i})=0),1,IF(INDEX(sp_first,{i})=1,'
                             f'IF(INDEX(sp_cost,{i})=0,101,IF(INDEX(sp_dj,{i})=0,102,IF(INDEX(sp_gh,{i})=0,103,0))),0))'),
        lambda i: f'{SP_R0 - 1}+{i}', lambda i: f'INDEX(sp_name,{i})', ['', dup],
        ['', '注意：没有进货价', '注意：没有底价', '注意：没有供货价（销售单价要自己填）'])
    add(KH, N_KH, lambda i: (f'IF(AND(INDEX(kh_name,{i})<>"",INDEX(kh_first,{i})=0),1,IF(INDEX(kh_first,{i})=1,'
                             f'IF(AND(INDEX(kh_sp_t,{i})<>"",INDEX(kh_sp,{i})=0),101,IF(AND(INDEX(kh_biz_t,{i})<>"",INDEX(kh_biz,{i})=0),102,'
                             f'IF(AND(INDEX(kh_settle_t,{i})<>"",INDEX(kh_js,{i})=0),103,0))),0))'),
        lambda i: f'{KH_R0 - 1}+{i}', lambda i: f'INDEX(kh_name,{i})', ['', dup],
        ['', '注意：业务员不在【人员登记】里', '注意：商业不在【商业登记】里', '注意：结算方式不在右边的结算方式表里'])
    add(KH + '（结算方式）', N_JS, lambda i: f'IF(AND(INDEX(js_name,{i})<>"",INDEX(js_first,{i})=0),1,0)',
        lambda i: f'{JS_R0 - 1}+{i}', lambda i: f'INDEX(js_name,{i})', ['', dup])
    add(RY, N_RY, lambda i: (f'IF(AND(INDEX(ry_name,{i})<>"",INDEX(ry_first,{i})=0),1,IF(INDEX(ry_first,{i})=1,IF(INDEX(ry_rtype,{i})=0,2,'
                             f'IF(IFERROR(MATCH({esc("INDEX(ry_name," + str(i) + ")")},kh_name,0),0)>0,101,0)),0))'),
        lambda i: f'{RY_R0 - 1}+{i}', lambda i: f'INDEX(ry_name,{i})', ['', dup, '类型没填或不对（业务员／后勤／公司）'],
        ['', '注意：跟客户重名（资金录入的对象先找客户）'])
    add(SY, N_SY, lambda i: (f'IF(AND(INDEX(sy_name,{i})<>"",INDEX(sy_first,{i})=0),1,IF(INDEX(sy_first,{i})=1,IF(INDEX(sy_type,{i})=0,2,'
                             f'IF(IFERROR(MATCH({esc("INDEX(sy_name," + str(i) + ")")},kh_name,0),0)>0,101,0)),0))'),
        lambda i: f'{SY_R0 - 1}+{i}', lambda i: f'INDEX(sy_name,{i})', ['', dup, '类型没填或不对（过票商业／厂家直发／自营）'],
        ['', '注意：跟客户重名（资金录入的对象先找客户）'])
    add(JC + '（账户）', N_ACC, lambda i: f'IF(AND(INDEX(acc_name,{i})<>"",INDEX(acc_first,{i})=0),1,0)', lambda i: f'{JR0 - 1}+{i}',
        lambda i: f'INDEX(acc_name,{i})', ['', dup])
    add(JC + '（收支类别）', N_CAT, lambda i: (f'IF(AND(INDEX(cat_name,{i})<>"",INDEX(cat_first,{i})=0),1,IF(INDEX(cat_first,{i})=1,'
                                           f'IF(INDEX(cat_ct,{i})=0,2,IF(AND(INDEX(cat_ct,{i})={CT["费用"]},INDEX(cat_pli,{i})<={len(PL_INC_ITEMS)}),101,0)),0))'),
        lambda i: f'{JR0 - 1}+{i}', lambda i: f'INDEX(cat_name,{i})', ['', dup, '类型没填或不对（用下拉的）'],
        ['', '注意：费用没选利润表项目（按其他费用）'])
    add(JC + '（设置）', 1, lambda i: 'IF(报_开账有=0,1,0)', lambda i: str(SET['open']), lambda i: '"开账日期"',
        ['', '开账日期没填（先按 2026-01-01 算）'])
    # problem keys per source on 查询底稿
    for s, (label, n, code, row, content, em, wm, pm) in enumerate(srcs, 1):
        def prow_(i, rr, c, code=code, s=s):
            a = c
            return {'c': f'={code(i)}', 'k': f'=IF({a("c")}>0,{s}*1000000+{i},0)'}
        cd_table(cd, f'pk{s}', ['c', 'k'], n, prow_)
    # static message table on 查询底稿: one column per source, rows 1..: index code+1 (err 0..49, pend 50..99, warn 100..)
    mc0 = CD_NEXT[0]
    for s, (label, n, code, row, content, em, wm, pm) in enumerate(srcs, 1):
        col_ = CL(mc0 + s - 1)
        cd.cell(D0 - 1, mc0 + s - 1, f'msg_{s}')
        msgs = {}
        for j, t in enumerate(em):
            msgs[j] = t
        for j, t in enumerate(pm):
            if j:
                msgs[50 + j] = t
        for j, t in enumerate(wm):
            if j:
                msgs[100 + j] = t
        for code_, t in msgs.items():
            cd.cell(D0 + code_, mc0 + s - 1, t)
        nm(f'msg_{s}', f"'{CD}'!${col_}${D0}:${col_}${D0 + 140}")   # msg1 reads as cell MSG1: WPS renames it, keep the _
    CD_NEXT[0] += len(srcs) + 1
    labels = ','.join(f'"{s[0]}"' for s in srcs)
    heads_at(ws, 4, [('A', '表'), ('B', '行'), ('C', '内容'), ('D', '问题')])
    r0 = 5
    chain = []
    for s in range(1, len(srcs) + 1):
        col_ = CL(9 + s)
        chain.append((col_, f'_xlfn.MINIFS(pk{s}_k,pk{s}_k,">"&{{p}})'))
    key_chain(ws, r0, L_SJ, chain, 'H')
    for t in range(1, L_SJ + 1):
        rr = r0 + t - 1
        k = f'$H{rr}'
        s_ = f'INT({k}/1000000)'
        i_ = f'MOD({k},1000000)'
        e = lambda body: f'=IF({k}=0,"",{body})'
        auto(ws, rr, 'A', e(f'CHOOSE({s_},{labels})'))
        # every CHOOSE branch stays inside its own table (MIN with the table size), so a branch that is not picked can never be an
        # error, whatever the program does with the branches it does not pick
        cl = lambda n_: f'MIN({i_},{n_})'
        auto(ws, rr, 'B', e('CHOOSE({s},{v})'.format(s=s_, v=','.join(row_(cl(n_)) for (_l, n_, _c, row_, *_r) in srcs))), '0')
        auto(ws, rr, 'C', e('CHOOSE({s},{v})'.format(s=s_, v=','.join(content_(cl(n_)) for (_l, n_, _c, _r, content_, *_m) in srcs))))
        codev = 'CHOOSE({s},{v})'.format(s=s_, v=','.join(f'INDEX(pk{j}_c,{cl(srcs[j - 1][1])})' for j in range(1, len(srcs) + 1)))
        auto(ws, rr, 'D', e(f'INDEX(CHOOSE({s_},{",".join(f"msg_{j}" for j in range(1, len(srcs) + 1))}),{codev}+1)&""'))
    from openpyxl.formatting.rule import FormulaRule
    r1 = r0 + L_SJ - 1
    from openpyxl.styles import Border as _B, Side as _S
    _s = _S(style='thin', color='FFBFBFBF')
    _bd = _B(left=_s, right=_s, top=_s, bottom=_s)     # LibreOffice applies only the first matching rule: carry the grid too
    ws.conditional_formatting.add(f'D{r0}:D{r1}', FormulaRule(formula=[f'LEFT($D{r0},2)="注意"'], font=Font(color='FFC55A11'), border=_bd))
    ws.conditional_formatting.add(f'D{r0}:D{r1}', FormulaRule(formula=[f'AND($D{r0}<>"",LEFT($D{r0},2)<>"注意")'], font=Font(color='FFC00000'),
                                                              border=_bd))
    lined(ws, f'A{r0}:D{r1}', f'$A{r0}<>""')
    widths(ws, {'A': 18, 'B': 7, 'C': 40, 'D': 70})
    ws.freeze_panes = 'A5'
    PRINT[SJJ] = f"'{SJJ}'!$A$1:$D${r1}"
    # counts on 首页
    rr = 16
    for s, (label, n, *_x) in enumerate(srcs, 1):
        plain(home, rr, 'A', label)
        mcell(home, rr, 'B', f'=COUNTIFS(pk{s}_c,">0",pk{s}_c,"<100")', '0')
        mcell(home, rr, 'C', f'=COUNTIF(pk{s}_c,">=100")', '0')
        rr += 1
    total(home, rr, 'A', '合计')
    total(home, rr, 'B', f'=SUM(B16:B{rr - 1})', '0')
    total(home, rr, 'C', f'=SUM(C16:C{rr - 1})', '0')
    nm('检查红字', f"'{HOME}'!$B${rr}")
    nm('检查注意', f"'{HOME}'!$C${rr}")
    from openpyxl.formatting.rule import FormulaRule as FR
    home.conditional_formatting.add(f'B16:B{rr}', FR(formula=['B16>0'], font=Font(color='FFC00000', bold=True)))
    home.conditional_formatting.add(f'C16:C{rr}', FR(formula=['C16>0'], font=Font(color='FFC55A11', bold=True)))
