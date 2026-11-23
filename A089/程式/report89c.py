"""进销存, 过票费用, 发票汇总, 红包汇总, 保证金台账, 任务完成, 资金日记账, 资金汇总, 费用明细, 数据检查, 报表说明 of the A089 report book."""
from rbase89 import *
from ledger89a import person_idx, obj_pid
import ledger89b as XB
import ledger89c as LC
import guide89
import plitems89 as PI

L_HB = 30 if SMALL else 300
L_BZ = 15 if SMALL else 60
L_ZR = 60 if SMALL else 600
L_FY = 40 if SMALL else 80
L_SJ = 80 if SMALL else 500
NW = 36                                           # 发票: months of carry before the selected month


def cum(a, key, i, rr, flag):
    return f'={"0" if i == 1 else a(key).replace(str(rr), str(rr - 1))}+{a(flag)}'


def build(sh, r):
    cd = sh[CD]
    build_jxc(sh[JXC], cd)
    build_gpf(sh[GPF])
    build_fph(sh[FPH], cd)
    build_hbh(sh[HBH], cd)
    build_bzj(sh[BZJ], cd)
    build_rww(sh[RWW], cd)
    build_zjr(sh[ZJR])
    build_zjh(sh[ZJH], cd)
    build_fym(sh[FYM], cd)
    build_sjj(sh[SJJ], cd, sh[HOME])
    build_sm(sh[SM])


def in_k(k):
    return f'AND({k}>=0,{k}<{NM})'


# ===================================================================================== 进销存
def build_jxc(ws, cd):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '=期间&" 进销存（"&IF(jx_b=0,"全部商业",INDEX(sy_name,jx_b))&"）"', 'P')
    note(ws, 'B3 选商业（空＝全部过票商业和自营的合计，调拨在合计里抵掉）。期末＝期初＋入库＋调入－出库－调出；单价＝这个月的加权平均进价；'
             '盘点＝【库存盘点】这个月最后一次的数，差异＝实存－那天帐上的（有差就是销售、购进漏记或记错了）。', 'P', height=40)
    selector(ws, 'B3', 'A3', '商业')
    hidden_names(ws, [('jx_b', f"={idx(tr(chr(39) + JXC + chr(39) + '!$B$3'), 'sy_name')}", '0')], 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    # gd_jxk / xd_jxk / xd_jxt = 商品×10 ＋ 1 (到月初前) or 2 (这个月) of the rows the 商业 in B3 counts (购底稿、销售底稿)
    def q_at(p, d):
        k1 = f'{p}*10+1'
        return (f'IF(jx_b>0,SUMIFS(qk_q,qk_bp,jx_b*1000+{p})+SUMIF(gd_jxk,{k1},gd_q)-SUMIF(xd_jxk,{k1},xd_q)+SUMIF(xd_jxt,{k1},xd_q),'
                f'SUMIFS(qk_q,qk_p,{p},qk_ok,1)+SUMIF(gd_jxk,{k1},gd_q)-SUMIF(xd_jxk,{k1},xd_oq))')
    def flows(p):
        k2 = f'{p}*10+2'
        return {
            'in': f'SUMIF(gd_jxk,{k2},gd_q)',
            'tin': f'IF(jx_b>0,SUMIF(xd_jxt,{k2},xd_q),0)',
            'out': f'SUMIF(xd_jxk,{k2},xd_oq)',
            'tout': f'IF(jx_b>0,SUMIFS(xd_q,xd_jxk,{k2},xd_xt,{XT["调拨"]}),0)'}
    def frow(i, rr, c):
        a = c
        fl = flows(i)
        f = {'q0': f'=IF(INDEX(sp_first,{i})=0,0,{q_at(i, "月初前")})'}
        for k, v in fl.items():
            f[k] = f'=IF(INDEX(sp_first,{i})=0,0,{v})'
        f['q1'] = f'={a("q0")}+{a("in")}+{a("tin")}-{a("out")}-{a("tout")}'
        f['f'] = f'=IF(ABS({a("q0")})+ABS({a("in")})+ABS({a("tin")})+ABS({a("out")})+ABS({a("tout")})+ABS({a("q1")})>0,1,0)'
        f['c'] = cum(a, 'c', i, rr, 'f')
        lo = f'(jx_b*1000+{i})*{SKM}'
        f['ck'] = f'=IF(jx_b=0,0,_xlfn.MAXIFS(pd_ck,pd_ck,">"&{lo}+月初前,pd_ck,"<="&{lo}+月末日))'
        return f
    cd_table(cd, 'jx', ['q0', 'in', 'tin', 'out', 'tout', 'q1', 'f', 'c', 'ck'], N_SP, frow)
    heads_at(ws, 5, [('A', '商品'), ('B', '规格'), ('C', '期初数量'), ('D', '入库'), ('E', '调入'), ('F', '出库'), ('G', '调出'),
                     ('H', '期末数量'), ('I', '安全库存'), ('J', '提醒'), ('K', '单价'), ('L', '期末金额'), ('M', '盘点日期'),
                     ('N', '盘点数量'), ('O', '帐上（那天）'), ('P', '差异')])
    total(ws, 6, 'A', '合计')
    r0 = 7
    for k in range(1, N_SP + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({k},jx_c,0),0)', '0')
        ix = f'$Q{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        g = lambda n: f'INDEX({n},{ix})'
        auto(ws, rr, 'A', e(g('sp_name')))
        auto(ws, rr, 'B', e(g('sp_spec')))
        for c_, n in zip('CDEFGH', ('jx_q0', 'jx_in', 'jx_tin', 'jx_out', 'jx_tout', 'jx_q1')):
            auto(ws, rr, c_, e(g(n)), QTYF)
        auto(ws, rr, 'I', e(g('sp_safe')), QTYF)
        auto(ws, rr, 'J', e(f'IF({g("jx_q1")}<{g("sp_safe")},"库存不足","")'))
        auto(ws, rr, 'K', e(g('kb_avg')), '#,##0.00##')
        mcell(ws, rr, 'L', e(f'{g("jx_q1")}*{g("kb_avg")}'))
        ckr = f'IFERROR(MATCH({g("jx_ck")},pd_ck,0),0)'
        auto(ws, rr, 'M', e(f'IF({g("jx_ck")}=0,"",MOD({g("jx_ck")},{SKM}))'), DATE)
        auto(ws, rr, 'N', e(f'IF({g("jx_ck")}=0,"",INDEX(pd_q,{ckr}))'), QTYF)
        auto(ws, rr, 'O', e(f'IF({g("jx_ck")}=0,"",INDEX(pd_book,{ckr}))'), QTYF)
        auto(ws, rr, 'P', e(f'IF({g("jx_ck")}=0,"",INDEX(pd_diff,{ckr}))'), QTYF)
    r1 = r0 + N_SP - 1
    total(ws, 6, 'L', f'=SUM(L{r0}:L{r1})', MONEYF)
    ws.column_dimensions['Q'].hidden = True
    lined(ws, f'A{r0}:P{r1}', f'$A{r0}<>""')
    from openpyxl.formatting.rule import FormulaRule
    ws.conditional_formatting.add(f'J{r0}:J{r1}', FormulaRule(formula=[f'$J{r0}="库存不足"'], font=Font(color='FFC00000', bold=True)))
    ws.conditional_formatting.add(f'P{r0}:P{r1}', FormulaRule(formula=[f'AND(ISNUMBER($P{r0}),ABS($P{r0})>0.005)'],
                                                              font=Font(color='FFC00000', bold=True)))
    widths(ws, {'A': 26, 'B': 22, 'J': 9, 'K': 10, 'L': 14, 'M': 12})
    ws.freeze_panes = 'B7'
    PRINT[JXC] = f"'{JXC}'!$A$1:$P${r1}"


from openpyxl.styles import Font


# ===================================================================================== 过票费用
GP_COLS = [('b1', '过票费基数'), ('b2', '开票金额'), ('b3', '高开基数'), ('b4', '不开票金额'), ('np', '单据数'), ('f1', '过票费'),
           ('f2', '票面费'), ('f3', '高开费'), ('f4', '否开费'), ('f6', '纸张费'), ('calc', '测算合计'), ('ytot', '费用单'),
           ('fee', '用的（有费用单按费用单）'), ('burden', '业务员承担'), ('net', '公司负担')]


def build_gpf(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '=期间&" 过票费用（商业每月的费用）"', 'P')
    note(ws, '按【商业】的费率测算：过票费＝过票费率×基数（出库金额／开票金额／进货成本）、票面费＝票面费率×开票金额、高开费＝高开基数阈值以内费率1、超出费率2、'
             '否开费＝否开费率×不开票金额、纸张费＝每张单据。【商业费用】登记了的月份按费用单。业务员承担的扣点从业务员的高开里扣，公司负担＝用的－业务员承担。', 'P', height=44)
    heads_at(ws, 4, [('A', '商业')] + [(CL(2 + j), h) for j, (_k, h) in enumerate(GP_COLS)], height=40)
    total(ws, 5, 'A', '合计')
    r0 = 6
    for b in range(1, N_SY + 1):
        rr = r0 + b - 1
        row = f'({b}-1)*{NM}+选k+1'
        ok = f'AND(INDEX(sy_type,{b})={ST["过票商业"]},{in_k("选k")})'
        auto(ws, rr, 'A', f'=IF(INDEX(sy_type,{b})={ST["过票商业"]},INDEX(sy_name,{b}),"")')
        for j, (k, _h) in enumerate(GP_COLS):
            v = f'INDEX(sd_fee,{row})-INDEX(sd_burden,{row})' if k == 'net' else f'INDEX(sd_{k},{row})'
            mcell(ws, rr, CL(2 + j), f'=IF({ok},{v},"")', '0' if k == 'np' else MONEYF)
    r1 = r0 + N_SY - 1
    for j in range(len(GP_COLS)):
        c_ = CL(2 + j)
        total(ws, 5, c_, f'=SUM({c_}{r0}:{c_}{r1})', MONEYF)
    lined(ws, f'A{r0}:P{r1}', f'$A{r0}<>""')
    s2 = r1 + 2
    section(ws, s2, '② 一个商业每个月')
    selector(ws, f'B{s2 + 1}', f'A{s2 + 1}', '商业')
    bsel = f"'{GPF}'!$B${s2 + 1}"
    hidden_names(ws, [('gp_b', f'=IF({idx(tr(bsel), "sy_name")}>0,{idx(tr(bsel), "sy_name")},IFERROR(MATCH({ST["过票商业"]},sy_type,0),0))', '0')],
                 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    auto(ws, s2 + 1, 'C', '=IF(gp_b=0,"",INDEX(sy_name,gp_b))')
    heads_at(ws, s2 + 2, [('A', '月份')] + [(CL(2 + j), h) for j, (_k, h) in enumerate(GP_COLS)], height=40)
    for m in range(1, 13):
        rr = s2 + 2 + m
        km = f'(选年*12+{m}-报_开账mi)'
        row = f'(gp_b-1)*{NM}+{km}+1'
        plain(ws, rr, 'A', f'{m}月')
        ok = f'AND(gp_b>0,{km}>=0,{km}<{NM})'
        for j, (k, _h) in enumerate(GP_COLS):
            v = f'INDEX(sd_fee,{row})-INDEX(sd_burden,{row})' if k == 'net' else f'INDEX(sd_{k},{row})'
            mcell(ws, rr, CL(2 + j), f'=IF({ok},{v},"")', '0' if k == 'np' else MONEYF)
    widths(ws, {'A': 12})
    for j in range(len(GP_COLS)):
        ws.column_dimensions[CL(2 + j)].width = 13
    PRINT[GPF] = f"'{GPF}'!$A$1:$P${s2 + 14}"


# ===================================================================================== 发票汇总
def build_fph(ws, cd):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '=期间&" 发票汇总（按商业）"', 'H')
    note(ws, '剩余税票＝上月留抵＋本月进项－本月销项（剩余是负数的，下个月留抵算 0，跟她原来的表一样）。开票销售额＝这个商业开票的销售；购进额＝进这个商业仓库的购进。', 'H',
         height=32)
    def frow(i, rr, c):
        a = c
        b = (i - 1) // NW + 1
        j = (i - 1) % NW
        f = {'b': b, 'j': j, 'mi': f'=选mi-{NW - 1}+{j}'}
        on = f'INDEX(sy_first,{b})=1'
        key = f'{b * FPKM}+{a("mi")}'                  # fj_fpk, fx_fpk, xd_fpk, gd_fpk = 商业 × FPKM ＋ 月序 of the rows that count
        f['in'] = f'=IF({on},SUMIF(fj_fpk,{key},fj_amt),0)'
        f['out'] = f'=IF({on},SUMIF(fx_fpk,{key},fx_amt),0)'
        f['carry'] = '=0' if j == 0 else f'=MAX(0,{a("rem").replace(str(rr), str(rr - 1))})'
        f['rem'] = f'={a("carry")}+{a("in")}-{a("out")}'
        f['sale'] = f'=IF({on},SUMIF(xd_fpk,{key},xd_amt),0)'
        f['buy'] = f'=IF({on},SUMIF(gd_fpk,{key},gd_amt),0)'
        return f
    cd_table(cd, 'fpm', ['b', 'j', 'mi', 'in', 'out', 'carry', 'rem', 'sale', 'buy'], N_SY * NW, frow)
    cols = [('B', '本月进项'), ('C', '本月销项'), ('D', '上月留抵'), ('E', '剩余税票'), ('F', '开票销售额'), ('G', '购进额')]
    keys = ['in', 'out', 'carry', 'rem', 'sale', 'buy']
    section(ws, 4, '① 各商业（首页选的月份）')
    heads_at(ws, 5, [('A', '商业')] + cols)
    r0 = 6
    for b in range(1, N_SY + 1):
        rr = r0 + b - 1
        row = f'({b}-1)*{NW}+{NW}'
        auto(ws, rr, 'A', f'=IF(INDEX(sy_type,{b})={ST["过票商业"]},INDEX(sy_name,{b}),"")')
        for (c_, _h), k in zip(cols, keys):
            mcell(ws, rr, c_, f'=IF(A{rr}="","",INDEX(fpm_{k},{row}))')
    r1 = r0 + N_SY - 1
    lined(ws, f'A{r0}:G{r1}', f'$A{r0}<>""')
    s2 = r1 + 2
    section(ws, s2, '② 一个商业每个月')
    selector(ws, f'B{s2 + 1}', f'A{s2 + 1}', '商业')
    bsel = f"'{FPH}'!$B${s2 + 1}"
    hidden_names(ws, [('fp_b', f'=IF({idx(tr(bsel), "sy_name")}>0,{idx(tr(bsel), "sy_name")},IFERROR(MATCH({ST["过票商业"]},sy_type,0),0))', '0')],
                 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    auto(ws, s2 + 1, 'C', '=IF(fp_b=0,"",INDEX(sy_name,fp_b))')
    heads_at(ws, s2 + 2, [('A', '月份')] + cols)
    for m in range(1, 13):
        rr = s2 + 2 + m
        jm = f'(选年*12+{m}-(选mi-{NW - 1}))'
        row = f'(fp_b-1)*{NW}+{jm}+1'
        plain(ws, rr, 'A', f'{m}月')
        ok = f'AND(fp_b>0,{jm}>=0,{jm}<{NW})'
        for (c_, _h), k in zip(cols, keys):
            mcell(ws, rr, c_, f'=IF({ok},INDEX(fpm_{k},{row}),"")')
    widths(ws, {'A': 12, 'B': 14, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14})
    PRINT[FPH] = f"'{FPH}'!$A$1:$G${s2 + 14}"


# ===================================================================================== 红包汇总
def build_hbh(ws, cd):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '=选年&"年 返利红包汇总（晒单红包）"', 'Q')
    note(ws, '每个连锁每个月应返的红包（录入本【返利红包】），全年已发（资金台帐“发返利红包”），月末还没发的。'
             '“没有对象的”＝期初余额、资金台帐没填客户的红包。', 'Q', height=28)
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
    qn = 6                                     # first line: 期初余额 and 资金台帐 rows without a 客户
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
    note(ws, '① 上游：我们交给厂家的（资金台帐“上游保证金”：交＝支出，退回＝收入）；② 下游：代理交给我们的（“下游保证金”：收＝收入，退＝支出）。'
             '开账时的余额在【期初余额】。', 'E', height=32)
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
    widths(ws, {'A': 30, 'B': 14, 'C': 14, 'D': 14, 'E': 14})
    PRINT[BZJ] = f"'{BZJ}'!$A$1:$E${rr}"


# ===================================================================================== 任务完成
def build_rww(ws, cd):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '=选年&"年 任务完成情况"', 'J')
    note(ws, '录入本【任务目标】那一年的任务：已达成＝开账前已达成＋录入本里那一年的（厂家：购进＋厂家直发；客户、业务员、事业部、区域、商品：销售）。', 'J', height=28)
    def frow(i, rr, c):
        a = c
        return {'f': f'=IF(AND(INDEX(rw_ok,{i})=1,INDEX(rw_y,{i})=选年),1,0)', 'c': cum(a, 'c', i, rr, 'f')}
    cd_table(cd, 'rwl', ['f', 'c'], N_RW, frow)
    heads_at(ws, 4, [('A', '对象类型'), ('B', '对象'), ('C', '区域'), ('D', '商品'), ('E', '指标'), ('F', '目标'), ('G', '已达成'),
                     ('H', '完成率'), ('I', '距离目标'), ('J', '政策／奖励')])
    r0 = 5
    for k in range(1, N_RW + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'L', f'=IFERROR(MATCH({k},rwl_c,0),0)', '0')
        ix = f'$L{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        g = lambda n: f'INDEX({n},{ix})'
        for c_, n in zip('ABCDE', ('rw_otype_t', 'rw_obj_t', 'rw_region_t', 'rw_prod_t', 'rw_metric_t')):
            auto(ws, rr, c_, e(g(n)))
        mcell(ws, rr, 'F', e(g('rw_target')))
        mcell(ws, rr, 'G', e(g('rw_done')))
        auto(ws, rr, 'H', e(f'IF({g("rw_target")}=0,"",{g("rw_rate")})'), PCTF)
        mcell(ws, rr, 'I', e(g('rw_gap')))
        auto(ws, rr, 'J', e(g('rw_policy')))
    ws.column_dimensions['L'].hidden = True
    lined(ws, f'A{r0}:J{r0 + N_RW - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 9, 'B': 28, 'C': 8, 'D': 20, 'E': 9, 'F': 14, 'G': 14, 'H': 9, 'I': 14, 'J': 50})
    PRINT[RWW] = f"'{RWW}'!$A$1:$J${r0 + N_RW - 1}"


# ===================================================================================== 资金日记账
def build_zjr(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=zr_name&" 资金日记账（"&区间&"）"', 'H')
    note(ws, 'B3 选账户（空＝第一个）。区间＝首页的起止日期；内部转账在两个账户都列。', 'H', height=26)
    selector(ws, 'B3', 'A3', '账户')
    b3 = f"'{ZJR}'!$B$3"
    hidden_names(ws, [('zr_j', f'=IF({idx(tr(b3), "acc_name")}>0,{idx(tr(b3), "acc_name")},IFERROR(MATCH(1,acc_first,0),0))', '0'),
                      ('zr_name', '=IF(zr_j=0,"",INDEX(acc_name,zr_j))', None)], 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    heads_at(ws, 5, [('A', '日期'), ('B', '摘要'), ('C', '收支类别'), ('D', '对象'), ('E', '收入'), ('F', '支出'), ('G', '余额'), ('H', '备注')])
    plain(ws, 6, 'A', '期初')
    mcell(ws, 6, 'G', '=IF(zr_j=0,0,INDEX(ac_bq0,zr_j))', bold=True)
    r0 = 7
    rng_ = per('zd_d', '区间前', '区间止')
    key_chain(ws, r0, L_ZR, [('T', f'IF(zr_j=0,0,_xlfn.MINIFS(zd_sk,zd_acct,zr_j,zd_ok,1,zd_sk,">"&{{p}},{rng_}))'),
                             ('U', f'IF(zr_j=0,0,_xlfn.MINIFS(zd_sk,zd_peer_t2,zr_j,zd_sk,">"&{{p}},{rng_}))')], 'V')
    for t in range(1, L_ZR + 1):
        rr = r0 + t - 1
        k = f'$V{rr}'
        x = f'(MOD({k},{SKM})-{OFFS["zd"]})'
        own = f'INDEX(zd_acct,{x})=zr_j'
        e = lambda body: f'=IF({k}=0,"",{body})'
        g = lambda n: f'INDEX({n},{x})'
        auto(ws, rr, 'A', e(g('zd_d')), DATE)
        auto(ws, rr, 'B', e(g('zd_memo')))
        auto(ws, rr, 'C', e(g('zd_cat_t')))
        auto(ws, rr, 'D', e(f'IF({own},{g("zd_obj_t")},"（"&{g("zd_acct_t")}&"转来）")'))
        mcell(ws, rr, 'E', e(f'IF({own},{g("zd_inc")},{g("zd_out")})'))
        mcell(ws, rr, 'F', e(f'IF({own},{g("zd_out")},{g("zd_inc")})'))
        prev = 'G6' if t == 1 else f'G{rr - 1}'
        mcell(ws, rr, 'G', e(f'N({prev})+N(E{rr})-N(F{rr})'))
        auto(ws, rr, 'H', e(g('zd_note')))
    r_e = r0 + L_ZR
    total(ws, r_e, 'A', '期末（应该等于最后一行的余额）')
    total(ws, r_e, 'G', '=IF(zr_j=0,0,INDEX(ac_bq,zr_j))', MONEYF)
    lined(ws, f'A{r0}:H{r_e - 1}', f'$A{r0}<>""')
    widths(ws, {'A': 12, 'B': 40, 'C': 12, 'D': 26, 'E': 13, 'F': 13, 'G': 14, 'H': 20})
    ws.freeze_panes = 'A6'
    PRINT[ZJR] = f"'{ZJR}'!$A$1:$H${r_e}"


# ===================================================================================== 资金汇总
def build_zjh(ws, cd):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '="资金汇总（"&区间&"；本月＝"&期间&"）"', 'J')
    note(ws, '① 每个账户：区间的期初、收入、支出、期末，和首页选的月份。② 区间里每个收支类别的收入、支出（内部转账两边都算）。', 'J', height=28)
    section(ws, 4, '① 账户')
    heads_at(ws, 5, [('A', '账户'), ('B', '类型'), ('C', '期初'), ('D', '收入'), ('E', '支出'), ('F', '期末'), ('G', '本月月初'), ('H', '本月收入'),
                     ('I', '本月支出'), ('J', '本月月末')])
    total(ws, 6, 'A', '合计')
    r0 = 7
    for j in range(1, N_ACC + 1):
        rr = r0 + j - 1
        auto(ws, rr, 'A', f'=IF(INDEX(ac_first,{j})=1,INDEX(ac_name,{j}),"")')
        auto(ws, rr, 'B', f'=IF(A{rr}="","",CHOOSE(MAX(1,INDEX(ac_type,{j})),{",".join(chr(34) + t + chr(34) for t in ACC_TYPES)}))')
        for c_, n in zip('CDEFGHIJ', ('ac_bq0', 'ac_inq', 'ac_outq', 'ac_bq', 'ac_bs', 'ac_ine', 'ac_oute', 'ac_be')):
            mcell(ws, rr, c_, f'=IF(A{rr}="","",INDEX({n},{j}))')
    r1 = r0 + N_ACC - 1
    for c_ in 'CDEFGHIJ':
        total(ws, 6, c_, f'=SUM({c_}{r0}:{c_}{r1})', MONEYF)
    lined(ws, f'A{r0}:J{r1}', f'$A{r0}<>""')
    s2 = r1 + 2
    section(ws, s2, '② 收支类别（区间）')
    heads_at(ws, s2 + 1, [('A', '收支类别'), ('B', '类型'), ('C', '收入'), ('D', '支出'), ('E', '净额')])
    c0 = s2 + 2
    rng_ = per('zd_d', '区间前', '区间止')
    for i in range(1, N_CAT + 2):
        rr = c0 + i - 1
        cat = i if i <= N_CAT else 0
        nm_ = f'INDEX(cat_name,{i})' if i <= N_CAT else '"（没选类别或类别不对）"'
        inc = f'SUMIFS(zd_inc,zd_cat,{cat},zd_ok,1,{rng_})'
        out = f'SUMIFS(zd_out,zd_cat,{cat},zd_ok,1,{rng_})'
        auto(ws, rr, 'A', f'=IF(ABS({inc})+ABS({out})<0.005,"",{nm_})')
        auto(ws, rr, 'B', f'=IF(A{rr}="","",{"CHOOSE(MAX(1,INDEX(cat_ct," + str(i) + ")),"+",".join(chr(34) + t + chr(34) for t in CAT_TYPES)+")" if i <= N_CAT else chr(34) + chr(34)})')
        mcell(ws, rr, 'C', f'=IF(A{rr}="","",{inc})')
        mcell(ws, rr, 'D', f'=IF(A{rr}="","",{out})')
        mcell(ws, rr, 'E', f'=IF(A{rr}="","",C{rr}-D{rr})')
    lined(ws, f'A{c0}:E{c0 + N_CAT}', f'$A{c0}<>""')
    widths(ws, {'A': 22, 'B': 10, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 14})
    PRINT[ZJH] = f"'{ZJH}'!$A$1:$J${c0 + N_CAT}"


# ===================================================================================== 费用明细
def build_fym(ws, cd):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=选年&"年 费用明细"', 'O')
    note(ws, '① 营业利润表的成本费用每个月（开账以后）。② 资金台帐每个收支类别每个月的净额（收入－支出，开账以前的也列）。', 'O', height=28)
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
    section(ws, s2, '② 资金台帐的收支类别（收入－支出）')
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
    note(ws, '红字＝这一行不算（改好就算了）；“待查”＝钱算在账户上，但分不清记到哪里（资金状况里的待查）；“注意”＝算了，看一下。行＝录入本那张表的行号。', 'F',
         height=30)
    # message lists (static) and per-source problem keys on 查询底稿
    srcs = []   # (sheet label, n rows, key formula(i), code formula(i), row-in-entry formula(i), content formula(i), msgs)
    def add(label, n, code, row, content, err_msgs, warn_msgs=None, pend_msgs=None):
        srcs.append((label, n, code, row, content, err_msgs, warn_msgs or [''], pend_msgs or ['']))
    blk = lambda i: f'INDEX(xd_blk,{i})'
    xcode = lambda i: f'IF(INDEX(xd_err,{i})>0,INDEX(xd_err,{i}),IF(INDEX(xd_warn,{i})>0,100+INDEX(xd_warn,{i}),0))'
    add(QA, N_QA, lambda i: xcode(i), lambda i: f'INDEX(xd_src,{i})',
        lambda i: f'INDEX(xd_cus_t,{i})&" "&INDEX(xd_prod_t,{i})', XB.XD_ERR, XB.XD_WARN)
    add(XS, N_XS, lambda i: xcode(N_QA + i), lambda i: f'INDEX(xd_src,{N_QA}+{i})',
        lambda i: f'INDEX(xd_cus_t,{N_QA}+{i})&" "&INDEX(xd_prod_t,{N_QA}+{i})', XB.XD_ERR, XB.XD_WARN)
    add(GJ, N_GJ, lambda i: f'IF(INDEX(gd_err,{i})>0,INDEX(gd_err,{i}),IF(AND(INDEX(gd_warn,{i})>1),100+INDEX(gd_warn,{i}),0))',
        lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(gd_sup_t,{i})&" "&INDEX(gd_prod_t,{i})', LC.GD_ERR, LC.GD_WARN)
    add(ZJ, N_ZJ, lambda i: (f'IF(INDEX(zd_err,{i})>0,INDEX(zd_err,{i}),IF(AND(INDEX(zd_pc,{i})>0,INDEX(zd_pre,{i})=0),50+INDEX(zd_pc,{i}),'
                             f'IF(INDEX(zd_warn,{i})>1,100+INDEX(zd_warn,{i}),0)))'),
        lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(zd_memo,{i})', LC.ZD_ERR, LC.ZD_WARN, LC.ZD_PEND)
    add(QK, N_QK, lambda i: f'INDEX(qk_err,{i})', lambda i: f'{R0 - 1}+{i}',
        lambda i: f'INDEX(qk_biz_t,{i})&" "&INDEX(qk_prod_t,{i})', LC.QK_ERR)
    add(QY, N_QY, lambda i: f'INDEX(qy_err,{i})', lambda i: f'{R0 - 1}+{i}',
        lambda i: f'INDEX(qy_item_t,{i})&" "&INDEX(qy_obj_t,{i})', LC.QY_ERR)
    add(GZ, N_GZ, lambda i: f'INDEX(gz_err,{i})', lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(gz_name_t,{i})', LC.GZ_ERR)
    add(HB, N_HB, lambda i: f'INDEX(hb_err,{i})', lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(hb_cus_t,{i})', LC.HB_ERR)
    add(TZ, N_TZ, lambda i: f'INDEX(tz_err,{i})', lambda i: f'{R0 - 1}+{i}',
        lambda i: f'INDEX(tz_obj_t,{i})&" "&INDEX(tz_atype_t,{i})', LC.TZ_ERR)
    add(FY, N_FY, lambda i: f'INDEX(fy_err,{i})', lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(fy_biz_t,{i})', LC.FY_ERR)
    add(PD, N_PD, lambda i: f'INDEX(pd_err,{i})', lambda i: f'{R0 - 1}+{i}',
        lambda i: f'INDEX(pd_biz_t,{i})&" "&INDEX(pd_prod_t,{i})', LC.PD_ERR)
    add(RW, N_RW, lambda i: f'INDEX(rw_err,{i})', lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(rw_obj_t,{i})', LC.RW_ERR)
    add(JG, N_JG, lambda i: f'INDEX(jg_err,{i})', lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(jg_pn,{i})',
        ['', '起用日期不对', '商品没填或不在【商品】表里', '三个价都没填'])
    add(JX, N_JX, lambda i: f'INDEX(fj_err,{i})', lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(fj_biz_t,{i})&" "&INDEX(fj_no,{i})',
        LC.FP_ERR)
    add(XX, N_XX, lambda i: f'INDEX(fx_err,{i})', lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(fx_biz_t,{i})&" "&INDEX(fx_no,{i})',
        LC.FP_ERR)
    add(LS, N_LSK, lambda i: f'INDEX(lk_err,{i})', lambda i: f'{LS_K0 - 1}+{i}', lambda i: f'INDEX(lk_cus_t,{i})',
        ['', '客户不在【客户】表里', '年月不对（写 2026-01）', '年月不在开账以前（开账以后的按录入的算）', '销售额要填数字'])
    dup = '名字重复（只认上面那个）'
    add(SP, N_SP, lambda i: (f'IF(AND(INDEX(sp_name,{i})<>"",INDEX(sp_first,{i})=0),1,IF(INDEX(sp_first,{i})=1,'
                             f'IF(INDEX(sp_cost,{i})=0,101,IF(INDEX(sp_dj,{i})=0,102,IF(AND(INDEX(sp_sup_t,{i})<>"",INDEX(sp_sup,{i})=0),103,0))),0))'),
        lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(sp_name,{i})', ['', dup],
        ['', '注意：没有进货价', '注意：没有底价', '注意：供应商不在【往来单位】里'])
    add(KH, N_KH, lambda i: (f'IF(AND(INDEX(kh_name,{i})<>"",INDEX(kh_first,{i})=0),1,IF(INDEX(kh_first,{i})=1,'
                             f'IF(AND(INDEX(kh_sp_t,{i})<>"",INDEX(kh_sp,{i})=0),101,IF(AND(INDEX(kh_biz_t,{i})<>"",INDEX(kh_biz,{i})=0),102,'
                             f'IF(AND(INDEX(kh_region,{i})<>"",INDEX(kh_reg,{i})=0),103,0))),0))'),
        lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(kh_name,{i})', ['', dup],
        ['', '注意：业务员不在【人员】表里', '注意：默认商业不在【商业】表里', '注意：区域不在【基础资料】区域里'])
    add(RY, N_RY, lambda i: (f'IF(AND(INDEX(ry_name,{i})<>"",INDEX(ry_first,{i})=0),1,IF(INDEX(ry_first,{i})=1,IF(INDEX(ry_rtype,{i})=0,2,'
                             f'IF(AND(INDEX(ry_dept_t,{i})<>"",INDEX(ry_dept,{i})=0),101,IF(IFERROR(MATCH({esc("INDEX(ry_name," + str(i) + ")")},kh_name,0),0)>0,102,0))),0))'),
        lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(ry_name,{i})', ['', dup, '类型没填或不对（业务员／后勤／公司）'],
        ['', '注意：事业部不在【基础资料】事业部里', '注意：跟客户重名（资金台帐的对象先找客户）'])
    add(SY, N_SY, lambda i: (f'IF(AND(INDEX(sy_name,{i})<>"",INDEX(sy_first,{i})=0),1,IF(INDEX(sy_first,{i})=1,IF(INDEX(sy_type,{i})=0,2,'
                             f'IF(AND(INDEX(sy_type,{i})={ST["厂家直发"]},INDEX(sy_sup,{i})=0),3,'
                             f'IF(IFERROR(MATCH({esc("INDEX(sy_name," + str(i) + ")")},kh_name,0),0)>0,101,0))),0))'),
        lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(sy_name,{i})', ['', dup, '类型没填或不对（过票商业／厂家直发／自营）', '厂家直发要填直发厂家（往来单位里的）'],
        ['', '注意：跟客户重名（资金台帐的对象先找客户）'])
    add(WL, N_WL, lambda i: (f'IF(AND(INDEX(wl_name,{i})<>"",INDEX(wl_first,{i})=0),1,IF(INDEX(wl_first,{i})=1,'
                             f'IF(OR(IFERROR(MATCH({esc("INDEX(wl_name," + str(i) + ")")},kh_name,0),0)>0,IFERROR(MATCH({esc("INDEX(wl_name," + str(i) + ")")},sy_name,0),0)>0,'
                             f'IFERROR(MATCH({esc("INDEX(wl_name," + str(i) + ")")},ry_name,0),0)>0),101,0),0))'),
        lambda i: f'{R0 - 1}+{i}', lambda i: f'INDEX(wl_name,{i})', ['', dup], ['', '注意：跟客户、商业或人员重名（资金台帐的对象按客户→商业→人员→往来单位找）'])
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
    ws.conditional_formatting.add(f'D{r0}:D{r1}', FormulaRule(formula=[f'LEFT($D{r0},2)="注意"'], font=Font(color='FFC55A11')))
    ws.conditional_formatting.add(f'D{r0}:D{r1}', FormulaRule(formula=[f'AND($D{r0}<>"",LEFT($D{r0},2)<>"注意")'], font=Font(color='FFC00000')))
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


# ===================================================================================== 报表说明
def build_sm(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '报表说明', 'B')
    widths(ws, {'A': 4, 'B': 120})
    r = 3
    for kind, text in guide89.REPORT_GUIDE:
        if kind == 'h':
            r += 1
            section(ws, r, text, 'A')
        else:
            c = ws.cell(r, 2, text)
            c.font, c.alignment = F_PLAIN, A_WRAP
            ws.row_dimensions[r].height = max(16, 16 * (len(text) // 70 + 1))
        r += 1
