"""A112 report book, part 3: 应收账款, 应付账款, 外部车结算, 往来对账单, 司机汇总, 资金日记账."""
from openpyxl.worksheet.datavalidation import DataValidation
from rbase112 import *
from ledger112 import M, colof
from ledger112b import D0, H_SRC, WLc, CVc, DZ_SRC

T = CT
N_EXTV = 40 if SMALL else N_CL      # 外部车结算②最多几台车
N_ACCCOL = 12                       # 资金日记账②最多几个账户分栏


def _dv(ws, ref, formula):
    d = DataValidation(type='list', formula1=formula, allow_blank=True)
    d.showErrorMessage = False
    ws.add_data_validation(d)
    d.add(ref)


def _table(ws, cols, r_head, r0, n, cum, hc, body, total_row=None, freeze=None, wrap_h=44):
    """a list: header at r_head, rows r0..r0+n−1 show the k-th row whose running count `cum` reaches k; body(key, i) → formula"""
    last = CL(len(cols))
    for j, (k, h, w, f) in enumerate(cols):
        head(ws, r_head, CL(1 + j), h)
        ws.column_dimensions[CL(1 + j)].width = max(ws.column_dimensions[CL(1 + j)].width or 0, w)
    ws.row_dimensions[r_head].height = wrap_h
    for k in range(1, n + 1):
        rr = r0 + k - 1
        helper(ws, rr, hc, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hc}{rr}'
        for j, (key, h, w, f) in enumerate(cols):
            c = ws.cell(rr, 1 + j, f'=IF({i}=0,"",{body(key, i)})')
            c.number_format = f or GEN
            c.font = F_AUTO
    ws.column_dimensions[hc].hidden = True
    lined(ws, 'A', r0, r0 + n - 1, 'A', last) if cols[0][3] is not None or True else None
    if total_row:
        ws.cell(total_row, 1, '合计').font = F_TOTAL
        for j, (key, h, w, f) in enumerate(cols):
            if f in (MONEYZ, QTYZ, CNT) and key not in ('lastr', 'lastp'):
                total(ws, total_row, CL(1 + j), f'=SUM({CL(1 + j)}{r0}:{CL(1 + j)}{r0 + n - 1})', f)
    if freeze:
        ws.freeze_panes = freeze
    return last


# ===================================================================== 应收账款
YS_COLS = [('contact', '联系人', 9, GEN), ('name', '单位', 20, GEN), ('hb', '期初应收', 13, MONEYZ), ('p_fee', '本段运费', 13, MONEYZ),
           ('p_mat', '本段料款', 12, MONEYZ), ('p_xs', '本段货款\n（商贸销售）', 13, MONEYZ), ('p_rec', '本段收款', 13, MONEYZ),
           ('adj', '本段调整\n（折让、坏账、退款…）', 13, MONEYZ), ('he', '期末应收\n（负数＝预收）', 13, MONEYZ), ('inv_o', '累计开票', 12, MONEYZ),
           ('uninv', '未开票', 12, MONEYZ), ('lastr', '最近收款日', 12, DATE)]


def sheet_ys(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(YS_COLS))
    title(ws, '="应收账款　"&段名', last)
    note(ws, '每个客户在首页选的范围：期初、本段的运费（拉运登记）、料款、货款（商贸销售）、收款（资金台帐），期末还欠多少。开票：发票登记开出的累计；未开票＝开账以来的运费、料款、货款'
             '－开出的发票。客户的调整：收入折让、坏账核销、退回给客户的钱。', last, height=44)
    body = lambda k, i: (f'INDEX(wl_he,{i})-(INDEX(wl_hb,{i})+INDEX(wl_p_fee,{i})+INDEX(wl_p_mat,{i})+INDEX(wl_p_xs,{i})-INDEX(wl_p_rec,{i}))'
                         if k == 'adj' else f'INDEX(wl_bill_o,{i})-INDEX(wl_inv_o,{i})' if k == 'uninv'
                         else f'IF(INDEX(wl_lastr,{i})=0,"",INDEX(wl_lastr,{i}))' if k == 'lastr' else f'INDEX(wl_{k},{i})')
    _table(ws, YS_COLS, 4, 6, N_DW, 'wl_cr', CL(len(YS_COLS) + 2), body, total_row=5, freeze='C6')
    cf_bad(ws, f'I6:I{6 + N_DW - 1}', 'AND(ISNUMBER(I6),I6<0)')
    helper(ws, 2, CL(len(YS_COLS) + 2), f'=MAX(6,6+MAX(wl_cr)-1)', INT)
    ROWS['ys_r0'] = 6
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${6 + N_DW - 1},'{ws.title}'!${CL(len(YS_COLS) + 2)}$2)")


# ===================================================================== 应付账款
YF_COLS = [('name', '单位', 20, GEN), ('type', '类型', 8, GEN), ('hb', '期初应付\n（负数＝预付）', 13, MONEYZ), ('p_fy', '本段挂账费用\n（加气、修车…）', 13, MONEYZ),
           ('p_buy', '本段进货\n（含运费）', 13, MONEYZ), ('p_ext', '本段外部车运费', 13, MONEYZ), ('ded', '本段扣款\n（替它付的、罚款）', 13, MONEYZ),
           ('p_pay', '本段付款', 13, MONEYZ), ('p_rec', '本段收回', 11, MONEYZ), ('adj', '本段调整', 11, MONEYZ), ('he', '期末应付\n（负数＝预付）', 13, MONEYZ),
           ('inv_i', '累计收票', 12, MONEYZ), ('uninv', '未收票', 12, MONEYZ), ('lastp', '最近付款日', 12, DATE)]


def sheet_yf(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(YF_COLS))
    title(ws, '="应付账款　"&段名', last)
    note(ws, '每个供应商、加气站、修理厂、外部车主在首页选的范围：期初、本段挂账的车辆费用、进货、外部车运费、扣款（替外部车付的加气修车、罚款管理费）、付款、收回，期末还欠多少'
             '（负数＝我们预付的，例如给加气站预存的）。未收票＝开账以来的进货、挂账费用、外部车运费－收到的发票。', last, height=44)
    tname = chooser(DW_TYPES, 'MAX(1,INDEX(wl_type,{i}))')

    def body(k, i):
        if k == 'type':
            return chooser(DW_TYPES, f'MAX(1,INDEX(wl_type,{i}))')
        if k == 'hb':
            return f'-INDEX(wl_hb,{i})'
        if k == 'he':
            return f'-INDEX(wl_he,{i})'
        if k == 'ded':
            return f'INDEX(wl_p_ded,{i})+INDEX(wl_p_xk,{i})'
        if k == 'adj':
            return (f'-INDEX(wl_he,{i})-(-INDEX(wl_hb,{i})+INDEX(wl_p_fy,{i})+INDEX(wl_p_buy,{i})+INDEX(wl_p_ext,{i})-INDEX(wl_p_ded,{i})'
                    f'-INDEX(wl_p_xk,{i})-INDEX(wl_p_pay,{i})+INDEX(wl_p_rec,{i}))')
        if k == 'uninv':
            return f'INDEX(wl_bill_i,{i})-INDEX(wl_inv_i,{i})'
        if k == 'lastp':
            return f'IF(INDEX(wl_lastp,{i})=0,"",INDEX(wl_lastp,{i}))'
        return f'INDEX(wl_{k},{i})'
    _table(ws, YF_COLS, 4, 6, N_DW, 'wl_cp', CL(len(YF_COLS) + 2), body, total_row=5, freeze='C6')
    helper(ws, 2, CL(len(YF_COLS) + 2), f'=MAX(6,6+MAX(wl_cp)-1)', INT)
    ROWS['yf_r0'] = 6
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${6 + N_DW - 1},'{ws.title}'!${CL(len(YF_COLS) + 2)}$2)")


# ===================================================================== 外部车结算
WB_COLS = [('name', '结算单位（车主、车队）', 23, GEN), ('n_veh', '车辆数', 7, CNT), ('trips', '趟数', 7, CNT), ('wt', '净重', 10, QTYZ),
           ('vol', '方数', 10, QTYZ), ('p_ext', '应付运费', 13, MONEYZ), ('p_dg1', '扣加气', 11, MONEYZ), ('p_dg2', '扣维修', 11, MONEYZ),
           ('p_dgo', '扣其他', 11, MONEYZ), ('p_xk', '罚款、管理费', 11, MONEYZ), ('p_pay', '本段付款', 13, MONEYZ), ('hb', '期初未付', 13, MONEYZ),
           ('he', '期末未付', 13, MONEYZ)]
WV_COLS = [('no', '车号', 11, GEN), ('settle', '结算单位', 18, GEN), ('trips', '趟数', 7, CNT), ('wt', '净重', 10, QTYZ), ('vol', '方数', 10, QTYZ),
           ('ext', '应付运费', 13, MONEYZ), ('d1', '扣加气', 11, MONEYZ), ('d2', '扣维修', 11, MONEYZ), ('do', '扣其他', 11, MONEYZ)]


def sheet_wb(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(WB_COLS))
    title(ws, '="外部车结算　"&段名', last)
    note(ws, '① 每个外部车主（车辆信息的结算单位）：它的车本段拉了多少、应付运费、扣的（我们替它付的加气、修车等，结算方式「只结运费」的不扣；往来调整的罚款、管理费）、付了多少、还欠多少；'
             '② 每台外部车的运费和扣款。', last, height=44)
    bt = lambda rng: between(rng, '段起', '段止')

    def body(k, i):
        if k == 'trips':
            return f'COUNTIFS(ly_q,INDEX(wl_j,{i}),ly_own,2,{bt("ly_mi")})'
        if k == 'wt':
            return f'SUMIFS(ly_net,ly_q,INDEX(wl_j,{i}),ly_own,2,{bt("ly_mi")})'
        if k == 'vol':
            return f'SUMIFS(ly_vol,ly_q,INDEX(wl_j,{i}),ly_own,2,{bt("ly_mi")})'
        if k == 'hb':
            return f'-INDEX(wl_hb,{i})'
        if k == 'he':
            return f'-INDEX(wl_he,{i})'
        return f'INDEX(wl_{k},{i})'
    hc = CL(len(WB_COLS) + 2)
    _table(ws, WB_COLS, 4, 6, N_DW, 'wl_cx', hc, body, total_row=5, freeze='B6')
    x = 6 + N_DW + 1
    section(ws, x, '② 每台外部车')
    x += 1
    r_head = x
    x += 1
    hc2 = CL(len(WB_COLS) + 3)
    for j, (k, h, w, f) in enumerate(WV_COLS):
        head(ws, r_head, CL(1 + j), h)
    r0 = x
    for k in range(1, N_EXTV + 1):
        rr = r0 + k - 1
        helper(ws, rr, hc2, f'=IFERROR(MATCH({k},cv_ce,0),0)', INT)
        i = f'${hc2}{rr}'
        ded = lambda g: (f'SUMIFS(fy_amt,fy_v,{i},fy_costf,0,fy_post,1,fy_grp,{g},{bt("fy_mi")})'
                         f'-SUMIFS(zj_net,zj_v,{i},zj_ded,1,zj_eff,{T["车辆费用"]},zj_grp,{g},{bt("zj_mi")})')
        dall = (f'SUMIFS(fy_amt,fy_v,{i},fy_costf,0,fy_post,1,{bt("fy_mi")})'
                f'-SUMIFS(zj_net,zj_v,{i},zj_ded,1,zj_eff,{T["车辆费用"]},{bt("zj_mi")})')
        vals = {'no': f'INDEX(cv_no,{i})', 'settle': f'INDEX(cl_settle,{i})', 'trips': f'INDEX(cv_n,{i})', 'wt': f'INDEX(cv_wt,{i})',
                'vol': f'INDEX(cv_vol,{i})', 'ext': f'INDEX(cv_ext,{i})', 'd1': ded(1), 'd2': ded(2), 'do': f'{dall}-({ded(1)})-({ded(2)})'}
        for j, (key, h, w, f) in enumerate(WV_COLS):
            c = ws.cell(rr, 1 + j, f'=IF({i}=0,"",{vals[key]})')
            c.number_format = f
            c.font = F_AUTO
    ws.column_dimensions[hc2].hidden = True
    lined(ws, 'A', r0, r0 + N_EXTV - 1, 'A', CL(len(WV_COLS)))
    ROWS['wb'] = (6, r_head, r0)
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:${last}${r0 + N_EXTV - 1}")


# ===================================================================== 往来对账单
DZ_COLS = [('date', '日期', 12, DATE), ('kind', '类型', 13, GEN), ('veh', '车号', 10, GEN), ('memo', '内容', 34, GEN), ('wt', '净重', 9, QTYZ),
           ('vol', '方数', 12, QTYZ), ('price', '单价', 9, '#,##0.00##;-#,##0.00##;""'), ('inc', '增加\n（对方欠我们的）', 17, MONEYZ),
           ('dec', '减少\n（我们欠对方的、\n收到的）', 17, MONEYZ), ('bal', '余额\n（正＝对方欠我们，\n负＝我们欠对方）', 19, MONEY)]


def sheet_dz(ws, r):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(DZ_COLS))
    title(ws, '="往来对账单　"&对_单位&"　"&TEXT(对_起,"yyyy-m-d")&"～"&TEXT(对_止,"yyyy-m-d")', last)
    label(ws, 'A3', '单位')
    ws.merge_cells('B3:C3')
    sel(ws, 'B3')
    label(ws, 'D3', '起始日期（空＝首页范围）')
    sel(ws, 'E3', DATE)
    label(ws, 'F3', '截止日期')
    sel(ws, 'G3', DATE)
    # 单位下拉（本地清单：有效的往来单位）
    lc, lcc = 'N', 'O'
    for j in range(1, N_DW + 1):
        rr = 4 + j
        helper(ws, rr, lcc, f'=IF(INDEX(dw_ok,{j})=1,1,0)' if j == 1 else f'={lcc}{rr - 1}+IF(INDEX(dw_ok,{j})=1,1,0)', INT)
        helper(ws, rr, lc, f'=IFERROR(INDEX(dw_name,MATCH({j},${lcc}$5:${lcc}${4 + N_DW},0))&"","")', GEN)
    helper(ws, 4, lc, f'=MAX(1,MAX(${lcc}$5:${lcc}${4 + N_DW}))', INT)
    nm('L_报单位', f"OFFSET('{ws.title}'!${lc}$5,0,0,'{ws.title}'!${lc}$4,1)")
    _dv(ws, 'B3', '=L_报单位')
    first_unit = 'IFERROR(INDEX(wl_name,MATCH(1,wl_cr,0)),IFERROR(INDEX(wl_name,MATCH(1,wl_cp,0)),""))'
    items = [('对_单位', f'=IF(TRIM($B$3&"")="",{first_unit},TRIM($B$3&""))', GEN),
             ('对_单位序', '=IF(对_单位="",0,IFERROR(MATCH(对_单位,wl_name,0),0))', INT),
             ('对_起', '=IF(ISNUMBER($E$3),INT($E$3),段起日)', DATE),
             ('对_止', '=IF(ISNUMBER($G$3),INT($G$3),段止日)', DATE)]
    hidden_names(ws, items, 'L', 'M', row0=3)
    for c_ in ('L', 'M', lc, lcc):
        ws.column_dimensions[c_].hidden = True
    # 期初余额（对_起 前一天）
    du_of = {'ly_p': 'ly_du', 'ly_q': 'ly_du', 'fy_p': 'fy_du', 'fy_q': 'fy_du', 'cg_p': 'cg_du', 'cg_fp_u': 'cg_du', 'xs_p': 'xs_du',
             'zj_su': 'zj_du', 'tz_p': 'tz_du', 'tz_q': 'tz_du'}
    before = '+'.join(f'SUMIFS({d},{u},对_单位序,{du_of[u]},"<"&对_起)' for d, u, mcol in H_SRC)
    period = '+'.join(f'SUMIFS({d},{u},对_单位序,{du_of[u]},">="&对_起,{du_of[u]},"<="&对_止)' for d, u, mcol in H_SRC)
    x = 5
    infos = [('期初余额', f'=IF(对_单位序=0,0,ROUND(INDEX(wl_h0,对_单位序)+{before},2))'),
             ('本期增加', 'INC'), ('本期减少', 'DEC'),
             ('期末余额', f'=IF(对_单位序=0,0,ROUND(INDEX(wl_h0,对_单位序)+{before}+{period},2))')]
    pos = {}
    for i, (t, f_) in enumerate(infos):
        plain(ws, x, CL(1 + i * 2), t)
        pos[t] = f'{CL(2 + i * 2)}{x}'
    r_head = x + 3
    r0 = r_head + 1
    n = N_LIST
    inc_rng = f'${CL(8)}${r0}:${CL(8)}${r0 + n - 1}'
    dec_rng = f'${CL(9)}${r0}:${CL(9)}${r0 + n - 1}'
    for i, (t, f_) in enumerate(infos):
        if f_ == 'INC':
            f_ = f'=SUM({inc_rng})'
        elif f_ == 'DEC':
            f_ = f'=SUM({dec_rng})'
        ref = pos[t]
        c = auto(ws, x, ref[0], f_, MONEY)
        c.font = F_TOTAL
        c.alignment = Alignment(horizontal='right', vertical='center', shrink_to_fit=True)   # 期初、本期增加…放在窄栏：大的数缩小字型
    plain(ws, x + 1, 'A', '期末大写')
    ws.merge_cells(start_row=x + 1, start_column=2, end_row=x + 1, end_column=7)
    c = ws.cell(x + 1, 2, f'=IF({pos["期末余额"]}<0,"（我们欠对方）","")&{cn_upper("ABS(" + pos["期末余额"] + ")")}')
    c.font = F_TOTAL
    ROWS['dz_info'] = pos
    for j, (k, h, w, f) in enumerate(DZ_COLS):
        head(ws, r_head, CL(1 + j), h)
        ws.column_dimensions[CL(1 + j)].width = w
    ws.row_dimensions[r_head].height = 44
    src_names = ['拉运', '外部车运费', '挂账费用', '扣款', '进货', '运费', '销售', '调整', '调整', '资金']
    for k in range(1, n + 1):
        rr = r0 + k - 1
        key = f'INDEX(dk_key,{k})'
        s_ = f'INDEX(dk_src,{k})'
        i = f'INDEX(dk_row,{k})'

        def pick(*vals, default='""'):
            vals = list(vals) + [None] * (len(DZ_SRC) - len(vals))
            return f'CHOOSE({s_},' + ','.join(v if v is not None else default for v in vals) + ')'
        date = f'INT({key}/100000)'
        kind = pick('"拉运"', '"外部车运费"', '"挂账费用"', '"扣款"', '"进货"', '"运费"', '"销售"', f'INDEX(tz_type,{i})', '"往来抵账"',
                    f'IF(INDEX(zj_net,{i})>0,"收款","付款")')
        veh = pick(f'INDEX(ly_veh,{i})', f'INDEX(ly_veh,{i})', f'INDEX(fy_veh,{i})', f'INDEX(fy_veh,{i})', f'INDEX(cg_veh,{i})',
                   f'INDEX(cg_veh,{i})', f'INDEX(xs_veh,{i})', '""', '""', f'INDEX(zj_veh,{i})')
        memo = pick(f'INDEX(ly_goods,{i})&" "&INDEX(ly_from,{i})&"→"&INDEX(ly_to,{i})&IF(INDEX(ly_no,{i})="",""," "&INDEX(ly_no,{i}))',
                    f'INDEX(ly_goods,{i})&" "&INDEX(ly_from,{i})&"→"&INDEX(ly_to,{i})',
                    f'INDEX(fy_cat,{i})&" "&INDEX(fy_memo,{i})', f'INDEX(fy_cat,{i})&" "&INDEX(fy_memo,{i})',
                    f'INDEX(cg_goods,{i})', f'"运费 "&INDEX(cg_goods,{i})', f'INDEX(xs_goods,{i})', f'INDEX(tz_memo,{i})', f'INDEX(tz_memo,{i})',
                    f'INDEX(zj_cat,{i})&" "&INDEX(zj_memo,{i})')
        wt = pick(f'INDEX(ly_net,{i})', f'INDEX(ly_net,{i})', '""', '""', f'INDEX(cg_net,{i})', '""', f'INDEX(xs_net,{i})')
        vol = pick(f'INDEX(ly_vol,{i})', f'INDEX(ly_vol,{i})')
        price = pick(f'INDEX(ly_price,{i})', f'INDEX(ly_eprice,{i})', '""', '""', '""', '""', f'INDEX(xs_price,{i})')
        delta = pick(f'INDEX(ly_hc,{i})', f'INDEX(ly_he,{i})', f'INDEX(fy_hp,{i})', f'INDEX(fy_hd,{i})', f'-INDEX(cg_sa,{i})',
                     f'-INDEX(cg_fa,{i})', f'INDEX(xs_rv,{i})', f'INDEX(tz_dh,{i})', f'INDEX(tz_dq,{i})', f'INDEX(zj_hs,{i})', default='0')
        helper(ws, rr, 'P', f'=IF({key}=0,0,{delta})', MONEY)
        prev_bal = pos['期初余额'] if k == 1 else f'{CL(10)}{rr - 1}'
        vals = {'date': date, 'kind': kind, 'veh': veh, 'memo': memo, 'wt': wt, 'vol': vol, 'price': price,
                'inc': f'IF(P{rr}>0,P{rr},"")', 'dec': f'IF(P{rr}<0,-P{rr},"")',
                'bal': f'ROUND({prev_bal}+P{rr},2)'}
        for j, (k2, h, w, f) in enumerate(DZ_COLS):
            c = ws.cell(rr, 1 + j, f'=IF({key}=0,"",{vals[k2]})')
            c.number_format = f
            c.font = F_AUTO
    ws.column_dimensions['P'].hidden = True
    lined(ws, 'A', r0, r0 + n - 1, 'A', last)
    helper(ws, 2, 'Q', f'=MAX({r0},{r0}+COUNTIF(dk_key,">0")-1)', INT)
    ws.column_dimensions['Q'].hidden = True
    ROWS['dz_r0'] = r0
    page(ws, rows=f'{r_head}:{r_head}', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${r0 + n - 1},'{ws.title}'!$Q$2)")


# ===================================================================== 司机汇总
SJ_COLS = [('name', '姓名', 11, GEN), ('post', '岗位', 7, GEN), ('veh', '常开车号', 10, GEN), ('n', '趟数', 7, CNT), ('wt', '净重', 10, QTYZ),
           ('vol', '方数', 10, QTYZ), ('comm', '提成', 12, MONEYZ), ('gz', '工资表\n（基本＋补贴\n－扣款）', 12, MONEYZ), ('gross', '应发', 12, MONEYZ),
           ('paid', '已发', 12, MONEYZ), ('dk', '备用金\n抵工资', 10, MONEYZ), ('we', '月末还欠\n工资', 12, MONEYZ), ('bb', '备用金\n期初', 11, MONEYZ),
           ('give', '公司给的\n（预支、\n报销款）', 12, MONEYZ), ('spend', '他垫付的\n费用（报销）', 12, MONEYZ), ('back', '还回', 10, MONEYZ),
           ('dk2', '抵工资', 10, MONEYZ), ('be', '备用金期末\n（正＝他手上有，\n负＝公司欠他）', 17, MONEY)]


def sheet_sj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(SJ_COLS))
    title(ws, '="司机汇总（工资、备用金）　"&段名', last)
    note(ws, '每个司机在首页选的范围：工资＝拉运登记的提成＋工资表（基本工资、补贴、扣款），已发＝资金台帐的发工资，月末还欠多少；备用金：公司给的（司机预支、司机报销款）、他垫付的车辆费用'
             '（付款方式＝司机垫付）、还回来的，期末正＝他手上还有公司的钱，负＝公司还欠他报销。', last, height=44)

    def body(k, i):
        if k == 'post':
            return chooser(POSTS, f'MAX(1,INDEX(rd_post,{i}))')
        if k == 'dk2':
            return f'INDEX(rd_dk,{i})'
        return f'INDEX(rd_{k},{i})'
    _table(ws, SJ_COLS, 4, 6, N_RY, 'rd_cnt', CL(len(SJ_COLS) + 2), body, total_row=5, freeze='B6', wrap_h=58)
    helper(ws, 2, CL(len(SJ_COLS) + 2), f'=MAX(6,6+MAX(rd_cnt)-1)', INT)
    ROWS['sj_r0'] = 6
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${6 + N_RY - 1},'{ws.title}'!${CL(len(SJ_COLS) + 2)}$2)")


# ===================================================================== 资金日记账
def sheet_zjr(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '="资金日记账　"&IF(日_账户="","全部账户",日_账户)&IF(日_类别="","","　"&日_类别)&"　"&TEXT(日_起,"yyyy-m-d")&"～"&TEXT(日_止,"yyyy-m-d")', 'O')
    label(ws, 'A3', '账户（空＝全部）')
    sel(ws, 'B3')
    label(ws, 'C3', '收支类别（空＝全部）')
    sel(ws, 'D3')
    label(ws, 'E3', '起始日期（空＝首页范围）')
    sel(ws, 'F3', DATE)
    label(ws, 'G3', '截止日期')
    sel(ws, 'H3', DATE)
    widths(ws, {'A': 14, 'B': 14, 'C': 14, 'D': 14, 'E': 18, 'F': 22, 'G': 13, 'H': 13, 'I': 14})
    # 下拉：账户、类别（本地清单）
    for c1, c2, pre, n, name in (('R', 'S', 'ac_', N_ACC, 'L_报账户'), ('T', 'U', 'ca_', N_CAT, 'L_报类别')):
        okk = 'accok' if pre == 'ac_' else 'catok'
        for j in range(1, n + 1):
            rr = 4 + j
            helper(ws, rr, c2, f'=IF(INDEX({pre}{okk},{j})=1,1,0)' if j == 1 else f'={c2}{rr - 1}+IF(INDEX({pre}{okk},{j})=1,1,0)', INT)
            helper(ws, rr, c1, f'=IFERROR(INDEX({pre}name,MATCH({j},${c2}$5:${c2}${4 + n},0))&"","")', GEN)
        helper(ws, 4, c1, f'=MAX(1,MAX(${c2}$5:${c2}${4 + n}))', INT)
        nm(name, f"OFFSET('{ws.title}'!${c1}$5,0,0,'{ws.title}'!${c1}$4,1)")
        ws.column_dimensions[c1].hidden = True
        ws.column_dimensions[c2].hidden = True
    _dv(ws, 'B3', '=L_报账户')
    _dv(ws, 'D3', '=L_报类别')
    items = [('日_账户', '=TRIM($B$3&"")', GEN), ('日_账户序', '=IF(日_账户="",0,IFERROR(MATCH(日_账户,ac_name,0),-1))', INT),
             ('日_类别', '=TRIM($D$3&"")', GEN), ('日_类别序', '=IF(日_类别="",0,IFERROR(MATCH(日_类别,ca_name,0),-1))', INT),
             ('日_起', '=IF(ISNUMBER($F$3),INT($F$3),段起日)', DATE), ('日_止', '=IF(ISNUMBER($H$3),INT($H$3),段止日)', DATE)]
    hidden_names(ws, items, 'W', 'X', row0=3)
    ws.column_dimensions['W'].hidden = True
    ws.column_dimensions['X'].hidden = True
    x = 5
    section(ws, x, '① 每个账户（选的日期）')
    x += 1
    for j, h in enumerate(['账户', '类型', '期初', '收入', '支出', '期末']):
        head(ws, x, CL(1 + j), h)
    x += 1
    r_acc = x
    for j in range(1, N_ACC + 1):
        rr = x + j - 1
        i = j
        ok = f'INDEX(zh_ok,{i})'
        vals = [f'INDEX(zh_name,{i})', chooser(ACC_TYPES, f'MAX(1,INDEX(zh_type,{i}))'), f'INDEX(zh_d0,{i})', f'INDEX(zh_din,{i})',
                f'INDEX(zh_dout,{i})', f'INDEX(zh_d1,{i})']
        for jj, v in enumerate(vals):
            c = ws.cell(rr, 1 + jj, f'=IF({ok}<>1,"",{v})')
            c.number_format = GEN if jj < 2 else MONEY
            c.font = F_AUTO
    lined(ws, 'A', r_acc, r_acc + N_ACC - 1, 'A', 'F')
    x += N_ACC
    ws.cell(x, 1, '全部账户合计').font = F_TOTAL
    for jj, cl in enumerate('CDEF'):
        total(ws, x, cl, f'=SUM({cl}{r_acc}:{cl}{x - 1})', MONEY)
    ROWS['zjr_acc'] = (r_acc, x)
    x += 2
    section(ws, x, '② 每个收支类别分账户（收入正、支出负；内部转账两边加起来是 0）')
    x += 1
    r_h2 = x
    head(ws, x, 'A', '收支类别')
    for a in range(1, N_ACCCOL + 1):
        head(ws, x, CL(1 + a), f'=IF(INDEX(zh_ok,{a})=1,INDEX(zh_name,{a}),"")')
        ws.column_dimensions[CL(1 + a)].width = max(ws.column_dimensions[CL(1 + a)].width or 0, 13)
    head(ws, x, CL(2 + N_ACCCOL), '合计（全部账户）')
    ws.column_dimensions[CL(2 + N_ACCCOL)].width = 15
    x += 1
    r_c = x
    dr = '"<="&日_止'
    flag_c, cum_c, idx_c = 'Y', 'Z', 'AA'
    for j in range(1, N_CAT + 2):
        rr = 4 + j
        catj = j if j <= N_CAT else 0          # last row: rows without a category
        cond = (f'IF(AND(INDEX(ca_catok,{catj})=1,COUNTIFS(zj_cat_i,{catj},zj_ok,1,zj_du,">="&日_起,zj_du,{dr})>0),1,0)' if j <= N_CAT
                else f'IF(COUNTIFS(zj_cat_i,"<=0",zj_ok,1,zj_du,">="&日_起,zj_du,{dr})>0,1,0)')
        helper(ws, rr, flag_c, f'={cond}', INT)
        helper(ws, rr, cum_c, f'={flag_c}{rr}' if j == 1 else f'={cum_c}{rr - 1}+{flag_c}{rr}', INT)
    cum = f'${cum_c}$5:${cum_c}${4 + N_CAT + 1}'
    for k in range(1, N_CAT + 2):
        rr = r_c + k - 1
        helper(ws, rr, idx_c, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${idx_c}{rr}'
        isnone = f'({i}={N_CAT + 1})'
        ws.cell(rr, 1, f'=IF({i}=0,"",IF({isnone},"（没选类别的）",INDEX(ca_name,{i})))').font = F_AUTO
        catc = f'IF({isnone},0,{i})'
        crit_cat = f'zj_cat_i,IF({isnone},"<=0",{i})'
        for a in range(1, N_ACCCOL + 1):
            v = (f'SUMIFS(zj_net,{crit_cat},zj_acc_i,{a},zj_ok,1,zj_du,">="&日_起,zj_du,{dr})'
                 f'-SUMIFS(zj_net,{crit_cat},zj_peer_i,{a},zj_eff,{T["内部转账"]},zj_du,">="&日_起,zj_du,{dr})')
            c = ws.cell(rr, 1 + a, f'=IF(OR({i}=0,INDEX(zh_ok,{a})<>1),"",{v})')
            c.number_format = MONEYZ
            c.font = F_AUTO
        tot = (f'SUMIFS(zj_net,{crit_cat},zj_ok,1,zj_du,">="&日_起,zj_du,{dr})'
               f'-SUMIFS(zj_net,{crit_cat},zj_eff,{T["内部转账"]},zj_du,">="&日_起,zj_du,{dr})')
        c = ws.cell(rr, 2 + N_ACCCOL, f'=IF({i}=0,"",{tot})')
        c.number_format = MONEYZ
        c.font = F_TOTAL
    for c_ in (flag_c, cum_c, idx_c):
        ws.column_dimensions[c_].hidden = True
    lined(ws, 'A', r_c, r_c + N_CAT, 'A', CL(2 + N_ACCCOL))
    x = r_c + N_CAT + 1
    ws.cell(x, 1, '合计').font = F_TOTAL
    for a in range(1, N_ACCCOL + 2):
        total(ws, x, CL(1 + a), f'=SUM({CL(1 + a)}{r_c}:{CL(1 + a)}{x - 1})', MONEYZ)
    ROWS['zjr_cat'] = (r_h2, r_c, x)
    x += 2
    section(ws, x, '③ 明细（选的账户、类别、日期；选了账户的余额＝这个账户的余额）')
    x += 1
    r_h3 = x
    cols3 = ['日期', '账户', '对方', '车号', '收支类别', '摘要', '收入', '支出', '余额']
    for j, h in enumerate(cols3):
        head(ws, x, CL(1 + j), h)
    x += 1
    r3 = x
    open_ = (f'IF(日_账户序>0,INDEX(zh_d0,日_账户序),IF(日_账户序=0,SUM(zh_d0),0))')
    helper(ws, r3 - 1, 'AB', f'={open_}', MONEY)
    helper(ws, r3 - 1, 'AC', '期初（余额从这里接着算）')
    for k in range(1, N_JLIST + 1):
        rr = r3 + k - 1
        helper(ws, rr, 'AB', f'=IFERROR(MATCH({k},zj_jc,0),0)', INT)
        i = f'$AB{rr}'
        jn = f'INDEX(zj_jn,{i})'
        vals = [f'INDEX(zj_du,{i})', f'IFERROR(INDEX(ac_name,INDEX(zj_acc_i,{i})),"")', f'INDEX(zj_party,{i})', f'INDEX(zj_veh,{i})',
                f'INDEX(zj_cat,{i})', f'INDEX(zj_memo,{i})', f'IF({jn}>0,{jn},"")', f'IF({jn}<0,-{jn},"")',
                f'ROUND({"$AB$" + str(r3 - 1) if k == 1 else "I" + str(rr - 1)}+{jn},2)']
        fmts = [DATE, GEN, GEN, GEN, GEN, GEN, MONEYZ, MONEYZ, MONEY]
        for j, (v, f) in enumerate(zip(vals, fmts)):
            c = ws.cell(rr, 1 + j, f'=IF({i}=0,"",{v})')
            c.number_format = f
            c.font = F_AUTO
    ws.column_dimensions['AB'].hidden = True
    ws.column_dimensions['AC'].hidden = True
    lined(ws, 'A', r3, r3 + N_JLIST - 1, 'A', 'I')
    ROWS['zjr_det'] = (r_h3, r3)
    helper(ws, 2, 'AD', f'=MAX({r3},{r3}+MAX(zj_jc)-1)', INT)
    ws.column_dimensions['AD'].hidden = True
    page(ws, area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$O$1:$O${r3 + N_JLIST - 1},'{ws.title}'!$AD$2)")
