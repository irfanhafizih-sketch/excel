"""Report book, 客户毛利 (CFG cust=dict(kw=…), report_modules r_cust): ① 每个客户本月、本年的销售额、销售成本（每个商品当月平均成本）、
毛利、毛利率，收支类别名称里有 kw（「配送」「运费」）的费用按销售额分到客户（配送后毛利），本年收款、月末余额、超过账期的；
② 每个客户选的那一年每个月的销售额。一个客户一行（往来单位的顺序），没卖过也没欠款的不列。"""
from rbase import *
from r_yield import _rows_table

CUST = '客户毛利'


def build(wb, sh, r):
    assert not MULTI, '客户毛利只做一家公司'
    kw = CFG['cust']['kw']
    ws = sh[CUST]
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'=公司名&" · {CUST}（"&期间&"）"', 'Q')
    note(ws, '每个客户的销售额（销售出库，退货、折让减掉）、销售成本（每个商品当月的平均成本）、毛利；收支类别名称里有「' + kw + '」的费用'
             '（资金台帐、费用登记，按归属月份）按销售额的比例分给每个客户，算配送后毛利。月末余额正数＝他欠我们（负数＝预收），超过账期的按往来单位'
             '的账期。没卖过也没欠款的客户不列。', 'Q', height=44)
    yr = 'xsm_mi,">="&年起序,xsm_mi,"<="&末序'
    dsum = lambda k: f'SUMPRODUCT((lbd_type={T_FY})*ISNUMBER(SEARCH("{kw}",lbd_name))*lbd_{k})'
    hv = [('报_本月配送费', f'={dsum("accM")}', MONEY), ('报_本年配送费', f'={dsum("accY")}', MONEY),
          ('报_本月销售', '=SUMIFS(xsm_sa,xsm_mi,本月序)', MONEY), ('报_本年销售', f'=SUMIFS(xsm_sa,{yr})', MONEY)]
    x = 3
    plain(ws, x, 'A', f'本月「{kw}」费用')
    auto(ws, x, 'B', hv[0][1], MONEY)
    plain(ws, x, 'C', '占本月销售额')
    auto(ws, x, 'D', f'=IF(N(报_本月销售)=0,"",N(B{x})/报_本月销售)', PCT)
    plain(ws, x, 'E', f'本年「{kw}」费用')
    ws.merge_cells(f'E{x}:F{x}')
    auto(ws, x, 'G', hv[1][1], MONEY)
    plain(ws, x, 'H', '占本年销售额')
    auto(ws, x, 'I', f'=IF(N(报_本年销售)=0,"",N(G{x})/报_本年销售)', PCT)
    nm('报_本月配送费', f"'{CUST}'!$B${x}")
    nm('报_本年配送费', f"'{CUST}'!$G${x}")
    helper(ws, x, 'AA', hv[2][1], MONEY)
    helper(ws, x, 'AB', hv[3][1], MONEY)
    nm('报_本月销售', f"'{CUST}'!$AA${x}")
    nm('报_本年销售', f"'{CUST}'!$AB${x}")
    # helper block: one row per 往来单位 (first data row of the list below)
    n = DW_T.n
    x = 5
    section(ws, x, '① 本月和本年', 'A')
    x += 1
    hr0 = x + 2                                  # first list row (header x, 合计 x+1)
    H = dict(isc='AD', sM='AE', cM='AF', sY='AG', cY='AH', f='AI', c='AJ')
    for j in range(1, n + 1):
        y = hr0 + j - 1
        g = lambda k: f'{H[k]}{y}'
        helper(ws, y, H['isc'], f'=IF(AND(INDEX(wld_act,{j})=1,OR(INDEX(wld_tc,{j})=1,INDEX(wld_tc,{j})=3)),1,0)', INT)
        helper(ws, y, H['sM'], f'=IF({g("isc")}=0,0,SUMIFS(xsm_sa,xsm_ui,{j},xsm_mi,本月序))', MONEY)
        helper(ws, y, H['cM'], f'=IF({g("isc")}=0,0,SUMIFS(xsm_cost,xsm_ui,{j},xsm_mi,本月序))', MONEY)
        helper(ws, y, H['sY'], f'=IF({g("isc")}=0,0,SUMIFS(xsm_sa,xsm_ui,{j},{yr}))', MONEY)
        helper(ws, y, H['cY'], f'=IF({g("isc")}=0,0,SUMIFS(xsm_cost,xsm_ui,{j},{yr}))', MONEY)
        helper(ws, y, H['f'], f'=IF(AND({g("isc")}=1,OR({g("sM")}<>0,{g("sY")}<>0,ABS(INDEX(wld_hE,{j}))>0.005)),1,0)', INT)
        helper(ws, y, H['c'], f'={g("f")}' if j == 1 else f'={H["c"]}{y - 1}+{g("f")}', INT)
    for k, c_ in H.items():
        nm(f'kh_{k}', f"'{CUST}'!${c_}${hr0}:${c_}${hr0 + n - 1}")
    hp = lambda k, i: f'INDEX(kh_{k},{i})'
    cols = [('A', '客户', lambda i, xx: f'INDEX(wld_name,{i})&""', None),
            ('B', '客户类型', lambda i, xx: f'IF(INDEX(dwm_chi,{i})>0,INDEX(lsm_ch,INDEX(dwm_chi,{i}))&"","")', None),
            ('C', '本月销售额', lambda i, xx: hp('sM', i), MONEY),
            ('D', '本月成本', lambda i, xx: hp('cM', i), MONEY),
            ('E', '本月毛利', lambda i, xx: f'N(C{xx})-N(D{xx})', MONEY),
            ('F', '毛利率', lambda i, xx: div(f'N(E{xx})', f'N(C{xx})'), PCT),
            ('G', f'分到的{kw}费用', lambda i, xx: f'IF(N(报_本月销售)=0,0,报_本月配送费*N(C{xx})/报_本月销售)', MONEY),
            ('H', f'扣{kw}后毛利', lambda i, xx: f'N(E{xx})-N(G{xx})', MONEY),
            ('I', '本年销售额', lambda i, xx: hp('sY', i), MONEY),
            ('J', '本年成本', lambda i, xx: hp('cY', i), MONEY),
            ('K', '本年毛利', lambda i, xx: f'N(I{xx})-N(J{xx})', MONEY),
            ('L', '毛利率', lambda i, xx: div(f'N(K{xx})', f'N(I{xx})'), PCT),
            ('M', f'分到的{kw}费用', lambda i, xx: f'IF(N(报_本年销售)=0,0,报_本年配送费*N(I{xx})/报_本年销售)', MONEY),
            ('N', f'扣{kw}后毛利', lambda i, xx: f'N(K{xx})-N(M{xx})', MONEY),
            ('O', '本年收款', lambda i, xx: f'INDEX(wld_yrec,{i})', MONEY),
            ('P', '月末余额（他欠我们）', lambda i, xx: f'INDEX(wld_hE,{i})', MONEY),
            ('Q', '其中超过账期', lambda i, xx: f'INDEX(wld_over,{i})', MONEY)]
    sm = lambda c_: (lambda f1, l1, t: f'SUM({c_}{f1}:{c_}{l1})')
    tots = {c_: sm(c_) for c_ in 'CDEGHIJKMNOPQ'}
    tots['F'] = lambda f1, l1, t: div(f'N(E{t})', f'N(C{t})')
    tots['L'] = lambda f1, l1, t: div(f'N(K{t})', f'N(I{t})')
    tot, f1, l1 = _rows_table(ws, x, cols, n, 'kh_c', 'AK', tots)
    assert f1 == hr0
    rows = dict(tot1=tot, l0=f1, l1=l1, top=3)
    cf_bad(ws, f'E{f1}:E{l1}', f'AND(ISNUMBER(E{f1}),E{f1}<-0.005)')
    cf_bad(ws, f'K{f1}:K{l1}', f'AND(ISNUMBER(K{f1}),K{f1}<-0.005)')
    cf_remind(ws, f'Q{f1}:Q{l1}', f'AND(ISNUMBER(Q{f1}),Q{f1}>0.005)')
    x = l1 + 2
    # ② 每个月的销售额
    rows['m_h'] = x
    section(ws, x, '② 本年每个月的销售额', 'A')
    x += 1
    mcols = [('A', '客户', lambda i, xx: f'INDEX(wld_name,{i})&""', None)]
    for k in range(1, 13):
        m = ym(k)
        mcols.append((CL(1 + k), f'{k}月', (lambda kk, mm: lambda i, xx: f'IF(选月<{kk},"",IF({in_book(mm)},SUMIFS(xsm_sa,xsm_ui,{i},'
                                                                     f'xsm_mi,{mm}),0))')(k, m), MONEY))
    mcols.append(('N', '本年合计', lambda i, xx: f'SUM(B{xx}:M{xx})', MONEY))
    tot2, f2, l2 = _rows_table(ws, x, mcols, n, 'kh_c', 'AL', {CL(1 + k): sm(CL(1 + k)) for k in range(1, 14)})
    rows.update(tot2=tot2, m0=f2, m1=l2)
    widths(ws, {'A': 20, 'B': max(12, CH_W)})
    for k in range(3, 18):
        ws.column_dimensions[CL(k)].width = 13
    ws.column_dimensions['P'].width = 15
    for c_ in list(H.values()) + ['AA', 'AB', 'AK', 'AL']:
        ws.column_dimensions[c_].hidden = True
    ROWS['cust'] = rows
    landscape(ws)
    ws.print_title_rows = f'{rows["tot1"] - 1}:{rows["tot1"] - 1}'
