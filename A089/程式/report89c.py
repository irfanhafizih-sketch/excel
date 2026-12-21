"""应收汇总, 应付汇总, 客户销售, 供应商进货 (each its own year: B3, 空＝首页的年份; 1～12 月 sorted from high to low), 数据检查 and
使用说明 of the A089 report book (第四版)."""
from rbase89 import *
from report89b import hz_table
from report89a import N_SUP, TOC
from ledger89b import XS_ERR, XS_WARN, GJ_ERR, GJ_WARN, ZJ_ERR, ZJ_WARN, XS_OFF, GJ_OFF, ZJ_OFF, TZ_OFF
import guide89

LY = cap(1200, 60)             # 应收汇总 customers
LS = cap(2000, 60)             # 客户销售 customers
LSJ = cap(1000, 60)            # 数据检查 lines
MONTHS = [f'{m}月' for m in range(1, 13)]


def build(sh, r):
    build_ys(sh[YSH], sh[HZ])
    build_yf(sh[YFH], sh[HZ])
    build_ks(sh[KXS], sh[HZ])
    build_gs(sh[GJX], sh[HZ])
    build_sj(sh[SJJ], r)
    guide89.report_guide(sh[RSM], [(s, t.split('：', 1)[1]) for s, t in TOC])


def year_sel(ws, name):
    """B3 年份 (空＝首页的年份) → name"""
    selector(ws, 'B3', 'A3', '年份（空＝首页的年份）', '0')
    hidden_names(ws, [(name, f"=IF(ISNUMBER('{ws.title}'!$B$3),INT('{ws.title}'!$B$3),选年)", '0'),
                      (name + '1', f'=({name}-{YI0})*12+1', '0')], 'AD', 'AE', row0=2)
    ws.column_dimensions['AD'].hidden = True
    ws.column_dimensions['AE'].hidden = True


def ranked(hz, prefix, n, keys, rowfn, text_keys, val='tot'):
    """a hidden table with act (≠0) and rank (val from high to low)"""
    allk = keys + ['act', 'i', 'rank']
    C = {k: CL(HZ_NEXT0() + j) for j, k in enumerate(allk)}
    A_, V_, K_ = (f'${C["act"]}$2:${C["act"]}${n + 1}', f'${C[val]}$2:${C[val]}${n + 1}', f'${C["i"]}$2:${C["i"]}${n + 1}')

    def row(i, rr, c):
        f = rowfn(i, rr, c)
        f['act'] = f'=IF(ABS({c(val)})>0.005,1,0)'
        f['i'] = i
        f['rank'] = f'=IF({c("act")}<>1,0,COUNTIFS({A_},1,{V_},">"&{c(val)})+COUNTIFS({A_},1,{V_},{c(val)},{K_},"<"&{c("i")})+1)'
        return f
    return hz_table(hz, prefix, allk, n, row, text_keys=text_keys)


def HZ_NEXT0():
    import report89b
    return report89b.HZ_NEXT[0]


def month_block(ws, r0, prefix, n, first_cols, keys_first, pre=True):
    """the sorted list with 以前 (pre), 1..12 and 合计: header r0, 合计 r0+1, rows from r0+2"""
    heads = [('A', '序号')] + first_cols
    L0 = CI(first_cols[-1][0]) + 1
    cols = []
    if pre:
        cols.append(('pre', CL(L0), '以前年度'))
        L0 += 1
    for m in range(1, 13):
        cols.append((f'm{m}', CL(L0 + m - 1), f'{m}月'))
    cols.append(('tot', CL(L0 + 12), '合计'))
    heads_at(ws, r0, heads + [(L_, t) for _k, L_, t in cols], height=30)
    rt = r0 + 1
    rs, last = rt + 1, rt + n
    total(ws, rt, 'A', '合计')
    for L_, _t in first_cols:
        total(ws, rt, L_, None)
    for _k, L_, _t in cols:
        total(ws, rt, L_, f'=SUM({L_}{rs}:{L_}{last})', MONEYF)
    for t in range(1, n + 1):
        rr = rs + t - 1
        j = f'$AB{rr}'
        helper(ws, rr, 'AB', f'=IFERROR(MATCH({t},{prefix}_rank,0),0)', '0')
        auto(ws, rr, 'A', f'=IF({j}=0,"",{t})')
        for (L_, _t), k in zip(first_cols, keys_first):
            auto(ws, rr, L_, f'=IF({j}=0,"",INDEX({prefix}_{k},{j})&"")')
        for k, L_, _t in cols:
            mcell(ws, rr, L_, f'=IF({j}=0,"",INDEX({prefix}_{k},{j}))')
    ws.column_dimensions['AB'].hidden = True
    lined(ws, f'A{rs}:{cols[-1][1]}{last}', f'$A{rs}<>""')
    return rt, rs, last, cols[-1][1]


def _ym(year1, m):
    return f'({year1}+{m - 1})'


# ===================================================================================== 应收汇总
def build_ys(ws, hz):
    ws.sheet_properties.tabColor = TAB_NAVY
    year_sel(ws, '收年')
    title(ws, '="应收汇总（"&收年&"年，没付清的销售）"', 'Q')
    note(ws, '销售录入里核销状态不是“已付清”的单子（部分清、空着都算没清，列整行的金额；底价结算的业务员按底价结算金额），按单子的日期放在'
             '1～12 月；以前年度＝选的年份以前没清的，加上期初余额里没核销的应收账款。从多到少排。不跟首页的月份走。', 'Q', height=40)
    n_c = LY

    def row(i, rr, c):
        if i <= n_c:
            key = f'IF({i}>n_qno,0,INDEX(xm_kqo,MATCH({i},xm_qno,0)))'
            f = {'key': f'={key}'}
            k = c('key')
            row_sp = f'INDEX(xm_spn,MATCH({i},xm_qno,0))&""'
            f['name'] = (f'=IF({k}=0,"",IF({k}<={N_KH},INDEX(kh_name,{k})&"",'
                         f'IFERROR(INDEX(xm_cuk,MATCH({k}-{N_KH},xm_cuc,0))&"","")))')
            f['sp'] = f'=IF({k}=0,"",IF({k}>{N_KH},{row_sp},IF(INDEX(kh_sp,{k})&""<>"",INDEX(kh_sp,{k})&"",{row_sp})))'
            f['pre'] = f'=IF({k}=0,0,ROUND(SUMIFS(xm_ar,xm_ark,">="&{k}*10000,xm_ark,"<"&{k}*10000+收年1),2))'
            for m in range(1, 13):
                f[f'm{m}'] = f'=IF({k}=0,0,ROUND(SUMIF(xm_ark,{k}*10000+{_ym("收年1", m)},xm_ar),2))'
        else:
            q = i - n_c
            f = {'key': 0, 'name': f'=IF(AND(INDEX(qy_it,{q})={QI["应收账款"]},INDEX(qy_cl,{q})=0),INDEX(qy_obj,{q})&"（期初）","")',
                 'sp': '=""',
                 'pre': f'=IF(AND(INDEX(qy_it,{q})={QI["应收账款"]},INDEX(qy_cl,{q})=0),ROUND(INDEX(qy_amt,{q}),2),0)'}
            for m in range(1, 13):
                f[f'm{m}'] = 0
        f['tot'] = '=' + '+'.join(c(k) for k in ['pre'] + [f'm{m}' for m in range(1, 13)])
        return f
    keys = ['key', 'name', 'sp', 'pre'] + [f'm{m}' for m in range(1, 13)] + ['tot']
    ranked(hz, 'ys', n_c + N_QY, keys, row, ('name', 'sp'))
    rt, rs, last, lc = month_block(ws, 5, 'ys', n_c, [('B', '客户'), ('C', '业务员')], ['name', 'sp'])
    ws.cell(4, 2, f'=IF(n_qno>{LY},"还有"&(n_qno-{LY})&"个客户没列出来","")').font = F_WARN
    widths(ws, {'A': 7, 'B': 30, 'C': 12, 'D': 14, 'Q': 15})
    for m in range(12):
        ws.column_dimensions[CL(5 + m)].width = 13
    ws.freeze_panes = 'D7'
    ROWS['ys'] = dict(rt=rt, rs=rs)
    shrink(ws, f'B{rt}:C{last}')
    page(ws, True, rows='5:6', area=f"'{YSH}'!$A$1:${lc}${last}")


# ===================================================================================== 应付汇总
def build_yf(ws, hz):
    ws.sheet_properties.tabColor = TAB_NAVY
    year_sel(ws, '付年')
    title(ws, '="应付汇总（"&付年&"年，没付清的）"', 'P')
    note(ws, '①采购录入里核销状态不是“已付清”的（金额－折算），按发货日期放在 1～12 月；②销售录入里厂家直发（芜湖司辰昱霄）没付清的应付'
             '（进货价×数量），按销售日期。以前年度＝选的年份以前没清的，加上期初余额里没核销的应付货款。从多到少排。', 'P', height=40)

    def row(i, rr, c):
        if i <= N_SUP:
            f = {'name': f'=IFERROR(INDEX(gm_skf,MATCH({i},gm_sc,0))&"","")'}
            nm_ = c('name')
            f['pre'] = f'=IF({nm_}="",0,ROUND(SUMIFS(gm_net,gm_apk,">="&{i}*10000,gm_apk,"<"&{i}*10000+付年1),2))'
            for m in range(1, 13):
                f[f'm{m}'] = f'=IF({nm_}="",0,ROUND(SUMIF(gm_apk,{i}*10000+{_ym("付年1", m)},gm_net),2))'
        else:
            q = i - N_SUP
            f = {'name': f'=IF(AND(INDEX(qy_it,{q})={QI["应付货款"]},INDEX(qy_cl,{q})=0),INDEX(qy_obj,{q})&"（期初）","")',
                 'pre': f'=IF(AND(INDEX(qy_it,{q})={QI["应付货款"]},INDEX(qy_cl,{q})=0),ROUND(INDEX(qy_amt,{q}),2),0)'}
            for m in range(1, 13):
                f[f'm{m}'] = 0
        f['tot'] = '=' + '+'.join(c(k) for k in ['pre'] + [f'm{m}' for m in range(1, 13)])
        return f
    keys = ['name', 'pre'] + [f'm{m}' for m in range(1, 13)] + ['tot']
    ranked(hz, 'yf', N_SUP + N_QY, keys, row, ('name',))

    def zrow(i, rr, c):
        f = {'name': f'=IF(INDEX(sy_first,{i})=1,INDEX(sy_name,{i})&"","")'}
        nm_ = c('name')
        f['pre'] = f'=IF({nm_}="",0,ROUND(SUMIFS(xm_apz,xm_zyk,">="&{i}*10000,xm_zyk,"<"&{i}*10000+付年1),2))'
        for m in range(1, 13):
            f[f'm{m}'] = f'=IF({nm_}="",0,ROUND(SUMIF(xm_zyk,{i}*10000+{_ym("付年1", m)},xm_apz),2))'
        f['tot'] = '=' + '+'.join(c(k) for k in ['pre'] + [f'm{m}' for m in range(1, 13)])
        return f
    ranked(hz, 'yz', N_SY, keys, zrow, ('name',))
    section(ws, 4, '① 采购（供应商）')
    n1 = N_SUP + N_QY
    rt1, rs1, last1, lc = month_block(ws, 5, 'yf', n1, [('B', '供应商')], ['name'])
    r2 = last1 + 2
    section(ws, r2, '② 厂家直发（销售录入）')
    rt2, rs2, last2, lc = month_block(ws, r2 + 1, 'yz', N_SY, [('B', '商业')], ['name'])
    rg = last2 + 2
    total(ws, rg, 'B', '应付合计（①＋②）')
    total(ws, rg, lc, f'={lc}{rt1}+{lc}{rt2}', MONEYF)
    ws.cell(4, 4, '跳到②').hyperlink = f"#'{YFH}'!A{r2}"
    ws.cell(4, 4).font = F_LINK
    widths(ws, {'A': 7, 'B': 30, 'C': 14, 'P': 15})
    for m in range(12):
        ws.column_dimensions[CL(4 + m)].width = 13
    ws.freeze_panes = 'C7'
    ROWS['yf'] = dict(rt1=rt1, rs1=rs1, rt2=rt2, rs2=rs2, rg=rg)
    shrink(ws, f'B{rt1}:B{last2}')
    page(ws, True, rows='5:6', area=f"'{YFH}'!$A$1:${lc}${rg}")


# ===================================================================================== 客户销售
def build_ks(ws, hz):
    ws.sheet_properties.tabColor = TAB_NAVY
    year_sel(ws, '销年')
    title(ws, '="客户销售（"&销年&"年，供货价金额）"', 'P')
    note(ws, '销售录入的金额（供货价×数量，含退货），每个客户一行（没在客户登记的按录入的名字），全年从多到少排。合计跟销售录入一样'
             '（红字的行不算）。', 'P', height=34)

    def row(i, rr, c):
        key = f'IF({i}>n_qna,0,INDEX(xm_kqa,MATCH({i},xm_qna,0)))'
        f = {'key': f'={key}'}
        k = c('key')
        row_sp = f'INDEX(xm_spn,MATCH({i},xm_qna,0))&""'
        f['name'] = (f'=IF({k}=0,"",IF({k}<={N_KH},INDEX(kh_name,{k})&"",'
                     f'IFERROR(INDEX(xm_cuk,MATCH({k}-{N_KH},xm_cuc,0))&"","")))')
        f['sp'] = f'=IF({k}=0,"",IF({k}>{N_KH},{row_sp},IF(INDEX(kh_sp,{k})&""<>"",INDEX(kh_sp,{k})&"",{row_sp})))'
        for m in range(1, 13):
            f[f'm{m}'] = f'=IF({k}=0,0,ROUND(SUMIF(xm_ksk,{k}*10000+{_ym("销年1", m)},xm_amt),2))'
        f['tot'] = '=' + '+'.join(c(f'm{m}') for m in range(1, 13))
        return f
    keys = ['key', 'name', 'sp'] + [f'm{m}' for m in range(1, 13)] + ['tot']
    ranked(hz, 'ks', LS, keys, row, ('name', 'sp'))
    rt, rs, last, lc = month_block(ws, 5, 'ks', LS, [('B', '客户'), ('C', '业务员')], ['name', 'sp'], pre=False)
    rc = 4
    plain(ws, rc, 'C', '跟销售录入核对')
    mcell(ws, rc, 'D', f'=ROUND({lc}{rt}-SUMIFS(xm_amt,xm_yi,">="&销年1,xm_yi,"<"&销年1+12),2)', bold=True)
    ws.cell(4, 2, f'=IF(n_qna>{LS},"还有"&(n_qna-{LS})&"个客户没列出来","")').font = F_WARN
    widths(ws, {'A': 7, 'B': 30, 'C': 14, 'P': 15})
    for m in range(12):
        ws.column_dimensions[CL(4 + m)].width = 13
    ws.freeze_panes = 'D7'
    ROWS['ks'] = dict(rt=rt, rs=rs)
    shrink(ws, f'B{rt}:C{last}')
    page(ws, True, rows='5:6', area=f"'{KXS}'!$A$1:${lc}${last}")


# ===================================================================================== 供应商进货
def build_gs(ws, hz):
    ws.sheet_properties.tabColor = TAB_NAVY
    year_sel(ws, '进年')
    title(ws, '="供应商进货（"&进年&"年，采购净额）"', 'O')
    note(ws, '采购录入的金额－折算，按发货日期，每个供应商一行，全年从多到少排。', 'O', height=24)

    def row(i, rr, c):
        f = {'name': f'=IFERROR(INDEX(gm_skf,MATCH({i},gm_sc,0))&"","")'}
        nm_ = c('name')
        for m in range(1, 13):
            f[f'm{m}'] = f'=IF({nm_}="",0,ROUND(SUMIF(gm_gyk,{i}*10000+{_ym("进年1", m)},gm_net),2))'
        f['tot'] = '=' + '+'.join(c(f'm{m}') for m in range(1, 13))
        return f
    keys = ['name'] + [f'm{m}' for m in range(1, 13)] + ['tot']
    ranked(hz, 'gs', N_SUP, keys, row, ('name',))
    rt, rs, last, lc = month_block(ws, 5, 'gs', N_SUP, [('B', '供应商')], ['name'], pre=False)
    plain(ws, 4, 'B', '跟采购录入核对')
    mcell(ws, 4, 'C', f'=ROUND({lc}{rt}-SUMIFS(gm_net,gm_yi,">="&进年1,gm_yi,"<"&进年1+12),2)', bold=True)
    widths(ws, {'A': 7, 'B': 30, 'O': 15})
    for m in range(12):
        ws.column_dimensions[CL(3 + m)].width = 13
    ws.freeze_panes = 'C7'
    ROWS['gs'] = dict(rt=rt, rs=rs)
    shrink(ws, f'B{rt}:B{last}')
    page(ws, True, rows='5:6', area=f"'{GJX}'!$A$1:${lc}${last}")


# ===================================================================================== 数据检查
TZ_ERR = {1: '日期不对', 2: '日期在开账以前（不算）', 3: '类型不对（客户折让、坏账核销、业务员扣款、业务员补发、商业费用调整、厂家返利）',
          7: '超出开账起 60 个月（报表没算）'}
SJ_SECS = [('销售录入', 'xm', {**XS_ERR, **XS_WARN}, XS_OFF), ('采购录入', 'gm', {**GJ_ERR, **GJ_WARN}, GJ_OFF),
           ('资金录入', 'zm', {**ZJ_ERR, **ZJ_WARN}, ZJ_OFF), ('往来调整', 'tm', TZ_ERR, TZ_OFF)]


def build_sj(ws, r):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '数据检查（录入本有问题的行）', 'E')
    note(ws, '红字＝这一行不算（改好就算）；注意＝算了，看一下。第几行＝录入本那张表的行号。', 'E', height=24)
    heads_at(ws, 4, [('A', '录入本的表'), ('B', '第几行'), ('C', '日期'), ('D', '问题'), ('E', '红字／注意')])
    # code texts (hidden): key = 表序×1000＋码
    keys, texts = [], []
    for s_i, (_n, _p, codes, _off) in enumerate(SJ_SECS, 1):
        for code, t in codes.items():
            keys.append(s_i * 1000 + code)
            texts.append(t)
    for j, (k, t) in enumerate(zip(keys, texts)):
        helper(ws, 5 + j, 'K', k, '0')
        helper(ws, 5 + j, 'L', t)
    kr = f'$K$5:$K${4 + len(keys)}'
    tr = f'$L$5:$L${4 + len(keys)}'
    # section ends (hidden M5..M8)
    for j, (_n, p, _c, _off) in enumerate(SJ_SECS):
        helper(ws, 5 + j, 'M', f'={"0" if j == 0 else f"$M${4 + j}"}+COUNTIF({p}_pc,">0")', '0')
    endv = f'$M$5:$M${4 + len(SJ_SECS)}'
    last = f'$M${4 + len(SJ_SECS)}'
    for t in range(1, LSJ + 1):
        rr = 4 + t
        s_, k_, mr = f'$N{rr}', f'$O{rr}', f'$P{rr}'
        helper(ws, rr, 'N', f'=IF({t}>{last},0,1+COUNTIF({endv},"<"&{t}))', '0')
        helper(ws, rr, 'O', f'=IF({s_}=0,0,{t}-IF({s_}=1,0,INDEX({endv},MAX(1,{s_}-1))))', '0')
        prev = '0' if t == 1 else f'$P{rr - 1}'
        parts = [f'_xlfn.MINIFS({p}_pcr,{p}_pcr,">"&IF({k_}=1,0,{prev}))' for _n, p, _c, _off in SJ_SECS]
        helper(ws, rr, 'P', f'=IF({s_}=0,0,CHOOSE({s_},{",".join(parts)}))', '0')
        i_ = f'({mr}-1)'
        auto(ws, rr, 'A', f'=IF({s_}=0,"",CHOOSE({s_},{",".join(chr(34) + n + chr(34) for n, *_ in SJ_SECS)}))')
        auto(ws, rr, 'B', f'=IF({s_}=0,"",{mr}+CHOOSE({s_},{",".join(str(off) for *_x, off in SJ_SECS)}))', '0')
        auto(ws, rr, 'C', f'=IF({s_}=0,"",CHOOSE({s_},{",".join(f"INDEX({p}_du,{i_})" for _n, p, _c, _o in SJ_SECS)}))', DATE)
        code = f'CHOOSE({s_},{",".join(f"INDEX({p}_pc,{i_})" for _n, p, _c, _o in SJ_SECS)})'
        auto(ws, rr, 'D', f'=IF({s_}=0,"",IFERROR(INDEX({tr},MATCH({s_}*1000+{code},{kr},0)),"问题 "&{code}))')
        auto(ws, rr, 'E', f'=IF({s_}=0,"",IF({code}<100,"红字","注意"))')
    for c_ in 'KLMNOP':
        ws.column_dimensions[c_].hidden = True
    cf_bad(ws, f'E5:E{4 + LSJ}', '$E5="红字"')
    cf_remind(ws, f'E5:E{4 + LSJ}', '$E5="注意"')
    lined(ws, f'A5:E{4 + LSJ}', '$A5<>""')
    ws.cell(5 + LSJ, 1, f'=IF({last}>{LSJ},"还有"&({last}-{LSJ})&"行没列出来","")').font = F_WARN
    widths(ws, {'A': 12, 'B': 8, 'C': 12, 'D': 60, 'E': 10})
    ws.freeze_panes = 'A5'
    page(ws, False, rows='4:4', area=f"'{SJJ}'!$A$1:$E${4 + LSJ}")
