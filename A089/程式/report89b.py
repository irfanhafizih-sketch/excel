"""产品利润分析, 客户利润分析表, 业务员高开 of the A089 report book (第四版), and the hidden 汇总底稿 tables they sort from.
The period is the 首页 one (B5: 本月／本年／区间). Both profit tables have the same 合计: the rows (毛利 from high to low) and one 其他 line
(客户折让, the fees and 红包 no row can carry); 销售－成本－高开返点－公司配送费－红包－杯子＝毛利."""
from rbase89 import *

HZ_NEXT = [1]
LK = cap(1500, 60)             # 客户利润分析表 rows
LW = cap(800, 40)              # 业务员高开 ② rows
DEPT_NONE = '（业务员没登记或没填事业部）'


def hz_table(ws, prefix, keys, n, rowfn, text_keys=(), fmts=None):
    C = table(ws, prefix, keys, n, rowfn, fmts=fmts, text_keys=text_keys, c0=HZ_NEXT[0])
    HZ_NEXT[0] += len(keys) + 1
    return C


def build(sh, r):
    HZ_NEXT[0] = 1
    sh[HZ].sheet_state = 'hidden'
    period_totals(sh[HZ])
    build_cb(sh[CB], sh[HZ])
    build_kl(sh[KLR], sh[HZ])
    build_yw(sh[YWG], sh[HZ], r)


def period_totals(ws):
    """the 首页 period's totals of the parts no product / customer row carries (names p_*)"""
    tt = lambda typ: f'SUMIFS(tm_v,tm_tt,{TT[typ]},tm_ip,1)'
    pl = lambda item: f'SUMIFS(zm_plv,zm_pl,{PLI[item]},zm_ip,1)'
    items = [('p_dis', f'={tt("客户折让")}', MONEYF),
             ('p_fee_o', (f'=SUMIFS(sd_fee,sd_mend,">"&期lo,sd_mend,"<="&期hi)-SUMIFS(xm_fee,xm_ip,1)+{tt("商业费用调整")}'
                          f'+{pl("配送成本")}'), MONEYF),
             ('p_rb_o', f'={pl("返点成本")}-{tt("业务员扣款")}+{tt("业务员补发")}', MONEYF),
             ('p_hb', '=SUMIFS(hm_v,hm_ip,1)', MONEYF),
             ('p_amt', '=SUMIFS(xm_amt,xm_ip,1)', MONEYF), ('p_cost', '=SUMIFS(xm_cost,xm_ip,1)', MONEYF),
             ('p_md', ('=IF(报_期=3,"",SUMIFS(md_gm,md_k,">="&IF(报_期=1,选k,MAX(1,报_年初k)),md_k,"<="&选k))'), MONEYF),
             ('n_qnp', '=MAX(xm_qnp)', '0'), ('n_qno', '=MAX(xm_qno)', '0'), ('n_qna', '=MAX(xm_qna)', '0')]
    hidden_names(ws, items, 'A', 'B', row0=2)
    HZ_NEXT[0] = 4


PCOLS = [('cost', '成本金额'), ('dj', '底价金额'), ('amt', '销售金额'), ('rb', '高开返点'), ('fee', '公司配送费'), ('hb', '红包'),
         ('cup', '杯子'), ('gm', '毛利'), ('rate', '毛利率')]
VAL = ['cost', 'dj', 'amt', 'rb', 'fee', 'hb', 'cup']


def _sums(c, key_col, key, hm_key=None):
    """the period's sums of a product / group / customer key"""
    f = {'amt': f'SUMIFS(xm_amt,{key_col},{key})', 'cost': f'SUMIFS(xm_cin,{key_col},{key})',
         'dj': f'SUMIFS(xm_djamt,{key_col},{key})', 'rb': f'SUMIFS(xm_rb,{key_col},{key})', 'fee': f'SUMIFS(xm_fee,{key_col},{key})',
         'cup': f'SUMIFS(xm_cup,{key_col},{key})', 'hb': f'SUMIFS(hm_v,{hm_key},{key})' if hm_key else '0'}
    return f


def _profit_table(ws, hz, prefix, n, key_fn, name_fn, key_col, hm_key, extra=None, gate=None):
    """hidden table: per row the sums, 毛利, active flag and rank (毛利 from high to low)"""
    def row(i, rr, c):
        key = key_fn(i, c)
        g = gate(i, c) if gate else 'TRUE'
        f = {'key': f'={key}', 'name': f'={name_fn(i, c)}'}
        if extra:
            f.update(extra(i, c))
        for k, v in _sums(c, key_col, c('key'), hm_key).items():
            f[k] = f'=IF(OR(NOT({g}),{c("key")}<=0),0,ROUND({v},2))'
        f['gm'] = f'={c("amt")}-{c("cost")}-{c("rb")}-{c("fee")}-{c("hb")}-{c("cup")}'
        f['act'] = f'=IF(ABS({c("amt")})+ABS({c("cost")})+ABS({c("rb")})+ABS({c("fee")})+ABS({c("hb")})+ABS({c("cup")})>0.005,1,0)'
        f['i'] = i
        return f
    keys = ['key', 'name'] + (list(extra(1, lambda k: 'A1').keys()) if extra else []) + VAL + ['gm', 'act', 'i', 'rank']

    def row2(i, rr, c):
        f = row(i, rr, c)
        A_, V_, K_ = (f'${M[(prefix, "act")]}$2:${M[(prefix, "act")]}${n + 1}', f'${M[(prefix, "gm")]}$2:${M[(prefix, "gm")]}${n + 1}',
                      f'${M[(prefix, "i")]}$2:${M[(prefix, "i")]}${n + 1}')
        f['rank'] = (f'=IF({c("act")}<>1,0,COUNTIFS({A_},1,{V_},">"&{c("gm")})+COUNTIFS({A_},1,{V_},{c("gm")},{K_},"<"&{c("i")})+1)')
        return f
    C = {k: CL(HZ_NEXT[0] + j) for j, k in enumerate(keys)}
    for k in keys:
        M[(prefix, k)] = C[k]
    return hz_table(hz, prefix, keys, n, row2, text_keys=('name', 'sp'))


def _show_block(ws, r0, prefix, n, label_col_txt, first_cols, cols, other=None, title_txt=None):
    """the sorted list: row r0 = header, r0+1 = 合计, (r0+2 = 其他), then the rows by rank"""
    heads_at(ws, r0, [('A', '排名')] + first_cols + [(L_, t) for L_, (_k, t) in zip(cols, PCOLS)], height=32)
    rt = r0 + 1
    total(ws, rt, 'A', '合计')
    for L_, _t in first_cols:
        total(ws, rt, L_, None)
    ro = rt + 1 if other else rt
    if other:
        plain(ws, ro, 'A', '')
        plain(ws, ro, first_cols[0][0], other['label'])
        for L_, _t in first_cols[1:]:
            plain(ws, ro, L_, None)
    rs = ro + 1
    last = rs + n - 1
    for (k, _t), L_ in zip(PCOLS, cols):
        if k == 'rate':
            continue
        f = f'=SUM({L_}{rs}:{L_}{last})' + (f'+{L_}{ro}' if other else '')
        total(ws, rt, L_, f, MONEYF)
    total(ws, rt, cols[-1], f'={div(f"{cols[7]}{rt}", f"{cols[2]}{rt}")}', PCTF)
    if other:
        for (k, _t), L_ in zip(PCOLS, cols):
            if k == 'gm':
                v = f'={cols[2]}{ro}-{cols[0]}{ro}-{cols[3]}{ro}-{cols[4]}{ro}-{cols[5]}{ro}-{cols[6]}{ro}'
            elif k == 'rate':
                v = f'={div(f"{cols[7]}{ro}", f"{cols[2]}{ro}")}'
            else:
                v = '=' + other.get(k, '0')
            mcell(ws, ro, L_, v, PCTF if k == 'rate' else MONEYF)
    for t in range(1, n + 1):
        rr = rs + t - 1
        j = f'$Z{rr}'
        helper(ws, rr, 'Z', f'=IFERROR(MATCH({t},{prefix}_rank,0),0)', '0')
        auto(ws, rr, 'A', f'=IF({j}=0,"",{t})')
        for (L_, _t), key in zip(first_cols, label_col_txt):
            auto(ws, rr, L_, f'=IF({j}=0,"",INDEX({prefix}_{key},{j})&"")')
        for (k, _t), L_ in zip(PCOLS, cols):
            if k == 'rate':
                mcell(ws, rr, L_, f'=IF({j}=0,"",{div(f"INDEX({prefix}_gm,{j})", f"INDEX({prefix}_amt,{j})")})', PCTF)
            else:
                mcell(ws, rr, L_, f'=IF({j}=0,"",INDEX({prefix}_{k},{j}))')
    ws.column_dimensions['Z'].hidden = True
    lined(ws, f'A{rs}:{cols[-1]}{last}', f'$A{rs}<>""')
    return rt, ro, rs, last


def _other(rows_amt, label):
    """the 其他 line: 客户折让 (销售 minus), fees no row carries, 返点 adjustments, 红包 not on a row"""
    return {'label': label, 'amt': '-p_dis', 'fee': 'p_fee_o', 'rb': 'p_rb_o', 'hb': f'p_hb-{rows_amt}'}


# ===================================================================================== 产品利润分析
def build_cb(ws, hz):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="产品利润分析（"&期间&"）"', 'K')
    note(ws, '首页选月份和利润期间（本月／本年／区间）。毛利＝销售金额－成本金额－高开返点（实发、自留）－公司配送费－红包－杯子，从高到低。'
             '①按大类（【商品登记】大类，空着＝自己一类；赠品的成本算在“赠品计入”的大类的杯子栏）②按单品 ③按事业部（【人员登记】'
             '业务员的事业部）。“其他”是客户折让、分不到的配送费和返点、红包，三块、客户利润分析表的合计一样。', 'K', height=46)
    # ① 大类
    def gkey(i, c):
        return f'IF({i}<=报_n大类,{i},0)'
    _profit_table(ws, hz, 'pg', N_SP, gkey, lambda i, c: f'INDEX(sp_gname,{i})&""', 'xm_gkp', 'hm_gkp')
    # ② 单品
    _profit_table(ws, hz, 'pp', N_SP, lambda i, c: f'IF(INDEX(sp_first,{i})=1,{i},0)', lambda i, c: f'INDEX(sp_name,{i})&""',
                  'xm_pkp', 'hm_pkp')
    # ③ 事业部 (【人员登记】C 列; the last row: 业务员没登记或没填事业部)
    ND = N_RY + 1
    _profit_table(ws, hz, 'pd', ND, lambda i, c: f'IF(INDEX(ry_dfirst,{i})=1,{i},0)' if i <= N_RY else f'{ND}',
                  lambda i, c: f'INDEX(ry_dept,{i})&""' if i <= N_RY else f'"{DEPT_NONE}"', 'xm_dkp', None)
    cols = ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']
    section(ws, 4, '① 按大类')
    rt1, ro1, rs1, last1 = _show_block(ws, 5, 'pg', N_SP, ['name'], [('B', '大类')], cols, _other('SUM(pg_hb)', '其他（客户折让、分不到单品的费用和红包）'))
    r2 = last1 + 2
    section(ws, r2, '② 按单品')
    rt2, ro2, rs2, last2 = _show_block(ws, r2 + 1, 'pp', N_SP, ['name'], [('B', '单品')], cols, _other('SUM(pp_hb)', '其他（客户折让、分不到单品的费用和红包）'))
    r3 = last2 + 2
    section(ws, r3, '③ 按事业部')
    rt3, ro3, rs3, last3 = _show_block(ws, r3 + 1, 'pd', ND, ['name'], [('B', '事业部')], cols, _other('SUM(pd_hb)', '其他（客户折让、分不到的费用、红包）'))
    rc = last3 + 2
    for j, (lab, rt_) in enumerate((('①', rt1), ('②', rt2), ('③', rt3))):
        plain(ws, rc + j, 'B', f'{lab}跟利润分析表核对（销售收入－营业成本，区间不核对）')
        mcell(ws, rc + j, 'J', f'=IF(报_期=3,"",ROUND(J{rt_}-p_md,2))', bold=True)
    nm('产品利润核对', f"'{CB}'!$J${rc}")
    for col_, txt, r_ in ((4, '跳到②', r2), (5, '跳到③', r3)):
        ws.cell(4, col_, txt).hyperlink = f"#'{CB}'!A{r_}"
        ws.cell(4, col_).font = F_LINK
    widths(ws, {'A': 7, 'B': 30, 'C': 14, 'D': 14, 'E': 14, 'F': 13, 'G': 13, 'H': 11, 'I': 11, 'J': 14, 'K': 10})
    ws.freeze_panes = 'C4'
    ROWS['cb'] = dict(rt1=rt1, ro1=ro1, rs1=rs1, rt2=rt2, ro2=ro2, rs2=rs2, rt3=rt3, ro3=ro3, rs3=rs3, rc=rc)
    shrink(ws, f'B5:B{last3}')
    page(ws, True, area=f"'{CB}'!$A$1:$K${rc + 2}")


# ===================================================================================== 客户利润分析表
def build_kl(ws, hz):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="客户利润分析表（"&期间&"）"', 'L')
    note(ws, '首页选月份和利润期间（本月／本年／区间）。每个客户（没在【客户登记】的按销售录入的名字）一行，毛利从高到低；'
             '毛利的算法和产品利润分析一样，合计也一样。业务员：客户登记的业务员（没登记的按这个客户第一笔销售的）。', 'L', height=40)

    def key(i, c):
        return f'IF({i}>n_qnp,0,INDEX(xm_kqp,MATCH({i},xm_qnp,0)))'

    def name(i, c):
        k = c('key')
        return (f'IF({k}=0,"",IF({k}<={N_KH},INDEX(kh_name,{k})&"",IFERROR(INDEX(xm_cuk,MATCH({k}-{N_KH},xm_cuc,0))&"","")))')

    def extra(i, c):
        k = c('key')
        row_sp = f'INDEX(xm_spn,MATCH({i},xm_qnp,0))&""'
        return {'sp': (f'=IF({k}=0,"",IF({k}>{N_KH},{row_sp},IF(INDEX(kh_sp,{k})&""<>"",INDEX(kh_sp,{k})&"",{row_sp})))')}
    _profit_table(ws, hz, 'kp', LK, key, name, 'xm_ckp', 'hm_ckp', extra=extra)
    cols = ['D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L']
    rt, ro, rs, last = _show_block(ws, 4, 'kp', LK, ['name', 'sp'], [('B', '客户'), ('C', '业务员')], cols, _other('SUM(kp_hb)', '其他（客户折让、分不到客户的费用和红包）'))
    rc = last + 2
    plain(ws, rc, 'B', '跟利润分析表核对（区间不核对）')
    mcell(ws, rc, 'K', f'=IF(报_期=3,"",ROUND(K{rt}-p_md,2))', bold=True)
    ws.cell(rc, 3, f'=IF(n_qnp>{LK},"还有"&(n_qnp-{LK})&"个客户没列出来（合计不全）","")').font = F_WARN
    widths(ws, {'A': 7, 'B': 30, 'C': 12, 'D': 14, 'E': 14, 'F': 14, 'G': 13, 'H': 13, 'I': 11, 'J': 11, 'K': 14, 'L': 10})
    ws.freeze_panes = 'D6'
    ROWS['kl'] = dict(rt=rt, ro=ro, rs=rs, rc=rc)
    shrink(ws, f'B4:C{last}')
    page(ws, True, rows='4:5', area=f"'{KLR}'!$A$1:$L${rc}")


# ===================================================================================== 业务员高开
YW_COLS = [('amt', '销售金额'), ('dj', '底价金额'), ('gk', '高开返点\n（底价以上）'), ('p35', '3.5点\n（不开票）'),
           ('p165', '16.5点\n（开票）'), ('exs', '快递费\n（业务员承担）'), ('fan', '实发高开')]


def build_yw(ws, hz, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="业务员高开（"&期间&"）"', 'J')
    note(ws, '首页选月份和利润期间。人员登记类型是业务员的才列。实发高开＝高开返点 扣（或加，【基础资料】①）3.5点、16.5点和业务员承担的快递费；'
             '3.5点、16.5点、快递费只算【基础资料】①设置的出库商业（现在是沧县医药药材）。底价结算的人（高开返点填“不发”）不显示高开返点。',
             'J', height=40)

    def row(i, rr, c):
        ok = f'AND(INDEX(ry_first,{i})=1,INDEX(ry_rt,{i})=1)'
        s = lambda col_: f'SUMIFS(xm_{col_},xm_spp,{i})'
        f = {'ok': f'=IF({ok},1,0)', 'name': f'=IF({c("ok")}=1,INDEX(ry_name,{i})&"","")',
             'fa': f'=IF({c("ok")}=1,INDEX(ry_fa,{i}),0)'}
        f['amt'] = f'=IF({c("ok")}=1,ROUND({s("amt")},2),0)'
        f['dj'] = f'=IF({c("ok")}=1,ROUND({s("djamt")},2),0)'
        for k in ('gk', 'p35', 'p165', 'exs', 'fan'):
            col_ = {'gk': 'gk', 'p35': 'p35', 'p165': 'p165', 'exs': 'exs', 'fan': 'fan'}[k]
            if k in ('p35', 'p165'):
                v = f'SUMIFS(xm_{col_},xm_spp,{i},xm_fa,1)'
            else:
                v = s(col_)
            f[k] = f'=IF(AND({c("ok")}=1,{c("fa")}=1),ROUND({v},2),0)'
        f['act'] = f'=IF(AND({c("ok")}=1,ABS({c("amt")})+ABS({c("dj")})+ABS({c("fan")})>0.005),1,0)'
        f['cs'] = f'={c("act")}' if i == 1 else f'={c("cs").replace(str(rr), str(rr - 1))}+{c("act")}'
        return f
    keys = ['ok', 'name', 'fa', 'amt', 'dj', 'gk', 'p35', 'p165', 'exs', 'fan', 'act', 'cs']
    hz_table(hz, 'yw', keys, N_RY, row, text_keys=('name',))
    # ① every 业务员 with sales in the period (人员登记 order)
    cols = ['C', 'D', 'E', 'F', 'G', 'H', 'I']
    section(ws, 4, '① 每个业务员')
    heads_at(ws, 5, [('A', '序号'), ('B', '业务员')] + [(L_, t) for L_, (_k, t) in zip(cols, YW_COLS)] + [('J', '说明')], height=40)
    rt = 6
    rs, last = 7, 6 + N_RY
    total(ws, rt, 'A', '合计')
    total(ws, rt, 'B', None)
    for L_ in cols:
        total(ws, rt, L_, f'=SUM({L_}{rs}:{L_}{last})', MONEYF)
    total(ws, rt, 'J', None)
    for t in range(1, N_RY + 1):
        rr = rs + t - 1
        j = f'$Z{rr}'
        helper(ws, rr, 'Z', f'=IFERROR(MATCH({t},yw_cs,0),0)', '0')
        auto(ws, rr, 'A', f'=IF({j}=0,"",{t})')
        auto(ws, rr, 'B', f'=IF({j}=0,"",INDEX(yw_name,{j}))')
        for L_, (k, _t) in zip(cols, YW_COLS):
            if k in ('amt', 'dj'):
                mcell(ws, rr, L_, f'=IF({j}=0,"",INDEX(yw_{k},{j}))')
            else:
                mcell(ws, rr, L_, f'=IF({j}=0,"",IF(INDEX(yw_fa,{j})=2,"",INDEX(yw_{k},{j})))')
        auto(ws, rr, 'J', f'=IF({j}=0,"",IF(INDEX(yw_fa,{j})=2,"底价结算（高开留在他手上）",""))')
    ws.column_dimensions['Z'].hidden = True
    lined(ws, f'A{rs}:J{last}', f'$A{rs}<>""')
    # ② one person's rows
    r2 = last + 2
    section(ws, r2, '② 一个业务员的明细')
    ws.cell(4, 4, '跳到②').hyperlink = f"#'{YWG}'!A{r2}"
    ws.cell(4, 4).font = F_LINK
    selector(ws, f'C{r2 + 1}', f'B{r2 + 1}', '业务员（空＝①第一个）', lst='dvl_业务员')
    sel = f'$C${r2 + 1}'
    hidden_names(ws, [('高开人', (f'=IF(TRIM({sel}&"")="",IFERROR(MATCH(1,yw_cs,0),0),'
                                 f'IFERROR(MATCH(TRIM({sel}&""),ry_name,0),0))'), '0')], 'X', 'Y', row0=r2 + 1)
    ws.column_dimensions['X'].hidden = True
    ws.column_dimensions['Y'].hidden = True
    hz_table(hz, 'dl', ['yw'], N_RY, lambda i, rr, c: {'yw': f'=IFERROR(INDEX(yw_name,MATCH({i},yw_cs,0))&"","")'},
             text_keys=('yw',))
    nm('dvl_业务员', f"OFFSET({NAMES['dl_yw'].split(':')[0]},0,0,MAX(1,MAX(yw_cs)),1)")
    hd = r2 + 2
    D_ = [('A', '日期', 'du', DATE), ('B', '客户', 'cus', None), ('C', '商品', 'prod', None), ('D', '数量', 'qty', QTYF),
          ('E', '单价', 'price', '#,##0.00'), ('F', '金额', 'amt', MONEYF), ('G', '底价结算', 'djamt', MONEYF),
          ('H', '发票情况', 'inv', None), ('I', '3.5点', 'p35', MONEYF), ('J', '16.5点', 'p165', MONEYF),
          ('K', '快递费（承担）', 'exs', MONEYF), ('L', '实发高开', 'fan', MONEYF)]
    heads_at(ws, hd, [(L_, t) for L_, t, _k, _f in D_], height=30)
    tot = hd + 1
    total(ws, tot, 'A', '合计')
    for L_, t, k, fmt in D_:
        if fmt == MONEYF or k == 'qty':
            total(ws, tot, L_, f'=SUM({L_}{tot + 1}:{L_}{tot + LW})', fmt)
        elif L_ != 'A':
            total(ws, tot, L_, None)
    src = lambda col_: r.src(XS, col_)
    for t in range(1, LW + 1):
        rr = tot + t
        mr = f'$Z{rr}'
        prev = '0' if t == 1 else f'$Z{rr - 1}'
        helper(ws, rr, 'Z', f'=IF(AND({t}>1,{prev}=0),0,IFERROR(_xlfn.MINIFS(xm_yw,xm_yw,">"&{prev}),0))', '0')
        i_ = f'({mr}-1)'
        for L_, t_, k, fmt in D_:
            if k == 'du':
                v = f'INDEX(xm_du,{i_})'
            elif k == 'cus':
                v = f'INDEX(xm_cusn,{i_})&""'
            elif k == 'prod':
                v = f'INDEX({src(XSc["prod"])},{mr}+{XS_R0 - 2})&""'
            elif k == 'price':
                v = f'N(INDEX({src(XSc["price"])},{mr}+{XS_R0 - 2}))'
            elif k == 'inv':
                v = f'INDEX({src(XSc["inv"])},{mr}+{XS_R0 - 2})&""'
            else:
                v = f'INDEX(xm_{k},{i_})'
            f = f'=IF({mr}=0,"",{v})'
            if fmt in (MONEYF, QTYF, '#,##0.00'):
                mcell(ws, rr, L_, f, fmt)
            else:
                auto(ws, rr, L_, f, fmt)
    lined(ws, f'A{tot + 1}:L{tot + LW}', f'$A{tot + 1}<>""')
    ws.cell(tot + LW + 1, 1, f'=IF(COUNTIF(xm_yw,">0")>{LW},"只列了前 {LW} 行（合计只加列出来的）","")').font = F_WARN
    widths(ws, {'A': 12, 'B': 28, 'C': 18, 'D': 13, 'E': 13, 'F': 13, 'G': 13, 'H': 13, 'I': 13, 'J': 24, 'K': 13, 'L': 13})
    ws.freeze_panes = 'C6'
    ROWS['yw'] = dict(rt=rt, rs=rs, r2=r2, tot=tot)
    page(ws, True, area=f"'{YWG}'!$A$1:$L${tot + LW}")
