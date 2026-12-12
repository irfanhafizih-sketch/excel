"""Report book, 流水利润表 (CFG report_modules=['r_cashpl'], several companies): the real cash of 资金台帐 company by company side by side
(按账户属于哪家公司、付款的月份)：收入（收款、其他收入）－支出（付款、费用）＝流水利润；往来款、借款、老板投入取款、买资产、公司之间转账、
待查不算利润，加起来＝账户余额的变化，月初＋变化＝月末（核对 0）。左边本月，右边本年累计；下面每个收支类别一行。"""
from rbase import *

CPL = '流水利润表'
KINDS = (T_SK, T_QS, T_FK, T_FY)


def _per(p):
    return 'zjm_mi,本月序' if p == 'M' else 'zjm_mi,">="&年起序,zjm_mi,"<="&末序'


def _ty(t, k, p, cls=1):
    return f'SUMIFS(zjm_v,zjm_cls,{cls},zjm_ct,{t},zjm_co,{k},{_per(p)})'


def build(wb, sh, r):
    ws = sh[CPL]
    ws.sheet_properties.tabColor = TAB_NAVY
    n = NCO
    cm = [CL(2 + k) for k in range(1, n + 2)]                     # 本月: companies, 合计
    cy = [CL(3 + n + k) for k in range(1, n + 2)]                 # 本年: companies, 合计
    last = cy[-1]
    title(ws, f'=报_帐套名称&" · {CPL}（"&期间&"，资金台帐的真实流水，按账户属于哪家公司）"', last)
    note(ws, '每家公司账户里实际进来、付出去的钱（按付款的月份）：收入（收款、其他收入）－支出（付款、费用）＝流水利润。往来款、借款、老板投入取款、'
             '买资产、公司之间转账、待查（资金台帐红字、没分类的钱）不算利润，列在下面；加起来＝账户余额增加，月初＋增加＝月末。'
             '权责（按订单、归属月份）看【' + LR + '】。左边本月，右边本年累计（1 月到选的月份）。', last, height=46)
    x = 4
    head(ws, x, 'A', '项目')
    head(ws, x, 'B', '')
    plain(ws, x - 1, cm[0], '本月')
    plain(ws, x - 1, cy[0], '本年累计')
    for k in range(1, n + 1):
        for cols in (cm, cy):
            head(ws, x, cols[k - 1], f'=INDEX(lb_co_name,{k})&""')
    head(ws, x, cm[-1], '合计')
    head(ws, x, cy[-1], '合计')
    ws.row_dimensions[x].height = 36
    rows = {}
    x += 1
    co2 = lambda k, p: f'SUMIFS(zjm_v,zjm_cls,1,zjm_ct,{T_NZ},zjm_c2,{k},{_per(p)})'
    lines = [('inc', '收入（收款、其他收入）', lambda k, p: f'{_ty(T_SK, k, p)}+{_ty(T_QS, k, p)}', True),
             ('exp', '支出（付款、费用）', lambda k, p: f'-({_ty(T_FK, k, p)}+{_ty(T_FY, k, p)})', True),
             ('pl', '流水利润（收入－支出）', None, True),
             ('wl', '往来款（借出、押金…，收回为正）', lambda k, p: _ty(T_WL, k, p), False),
             ('jk', '借款（借进为正，还款为负）', lambda k, p: _ty(T_JK, k, p), False),
             ('tr', '老板投入', lambda k, p: _ty(T_TR, k, p), False),
             ('tq', '老板取款', lambda k, p: _ty(T_TQ, k, p), False),
             ('zc', '买资产', lambda k, p: _ty(T_ZC, k, p), False),
             ('nz', '公司之间转账（转进为正）', lambda k, p: f'{_ty(T_NZ, k, p)}-{co2(k, p)}', False),
             ('susp', '待查（资金台帐红字、没分类的钱）', lambda k, p: f'SUMIFS(zjm_v,zjm_cls,0,zjm_co,{k},{_per(p)})', False),
             ('chg', '账户余额增加（以上合计）', None, True),
             ('beg', '月初余额（右边是年初）', None, False),
             ('end', '月末余额', None, True),
             ('chk', '核对（月初＋增加－月末，0 才对）', None, False)]
    for key, lab, fn, bold in lines:
        rows[key] = x
        (total if bold else plain)(ws, x, 'A', lab)
        x += 1
    opening = lambda k: f'SUMIFS(acm_ao,acm_co,{k})'
    chg_upto = lambda k, crit: (f'(SUMIFS(zjm_v,zjm_co,{k},zjm_mi,{crit})'
                                f'-SUMIFS(zjm_v,zjm_cls,1,zjm_ct,{T_NZ},zjm_c2,{k},zjm_mi,{crit}))')
    for p, cols in (('M', cm), ('Y', cy)):
        for k in range(1, n + 2):
            c_ = cols[k - 1]
            for key, lab, fn, bold in lines:
                xx = rows[key]
                put = total if bold else auto
                if k == n + 1:
                    if key == 'chk':
                        put(ws, xx, c_, f'={c_}{rows["beg"]}+{c_}{rows["chg"]}-{c_}{rows["end"]}', MONEY)
                    else:
                        put(ws, xx, c_, f'=SUM({cols[0]}{xx}:{cols[n - 1]}{xx})', MONEY)
                    continue
                if fn:
                    put(ws, xx, c_, '=' + fn(k, p), MONEY)
                elif key == 'pl':
                    put(ws, xx, c_, f'={c_}{rows["inc"]}-{c_}{rows["exp"]}', MONEY)
                elif key == 'chg':
                    put(ws, xx, c_, f'=SUM({c_}{rows["pl"]}:{c_}{rows["susp"]})', MONEY)
                elif key == 'beg':
                    start = '本月序' if p == 'M' else '年起序'
                    put(ws, xx, c_, f'=IF({start}<1,0,{opening(k)}+{chg_upto(k, chr(34) + "<" + chr(34) + "&" + start)})', MONEY)
                elif key == 'end':
                    put(ws, xx, c_, f'=IF(本月序<1,0,{opening(k)}+{chg_upto(k, chr(34) + "<=" + chr(34) + "&本月序")})', MONEY)
                elif key == 'chk':
                    put(ws, xx, c_, f'={c_}{rows["beg"]}+{c_}{rows["chg"]}-{c_}{rows["end"]}', MONEY)
    for cols in (cm, cy):
        cf_bad(ws, f'{cols[0]}{rows["chk"]}:{cols[-1]}{rows["chk"]}', f'ABS({cols[0]}{rows["chk"]})>0.005')
        cf_bad(ws, f'{cols[0]}{rows["pl"]}:{cols[-1]}{rows["pl"]}', f'{cols[0]}{rows["pl"]}<-0.005')
    # ---- every 收支类别 (收款、其他收入、付款、费用)
    x += 1
    section(ws, x, '收入、支出明细（每个收支类别；收入为正，支出也写正数）', 'A')
    x += 1
    hc, cc = CL(5 + 2 * n + 2), CL(5 + 2 * n + 3)
    helper(ws, 5, hc, '列')
    helper(ws, 5, cc, '累计')
    for c in range(1, N_CAT + 1):
        xx = D0 + c - 1
        t = f'INDEX(lbd_type,{c})'
        ws.cell(xx, CI(hc), f'=IF(OR({t}={T_SK},{t}={T_QS},{t}={T_FK},{t}={T_FY}),1,0)')
        ws.cell(xx, CI(cc), f'={hc}{xx}' if c == 1 else f'={cc}{xx - 1}+{hc}{xx}')
    nm('cpl_cum', loc(CPL, cc, D0, D0 + N_CAT - 1))
    ws.column_dimensions[hc].hidden = True
    ws.column_dimensions[cc].hidden = True
    sg = lambda i: f'IF(OR(INDEX(lbd_type,{i})={T_FK},INDEX(lbd_type,{i})={T_FY}),-1,1)'
    val = lambda i, k, p: f'{sg(i)}*SUMIFS(zjm_v,zjm_cls,1,zjm_ci,{i},zjm_co,{k},{_per(p)})'
    cols = [('A', '收支类别', lambda i: f'INDEX(lbd_name,{i})&""', None, False),
            ('B', '收／支', lambda i: f'IF({sg(i)}=1,"收入","支出")', None, False)]
    for p, cs in (('M', cm), ('Y', cy)):
        for k in range(1, n + 1):
            cols.append((cs[k - 1], f'=INDEX(lb_co_name,{k})&""', (lambda kk, pp: lambda i: val(i, kk, pp))(k, p), MONEY, False))
        cols.append((cs[-1], '合计', (lambda pp, c0, c1: lambda i: f'SUM({c0}{{r}}:{c1}{{r}})')(p, cs[0], cs[n - 1]), MONEY, False))
    hdr = x
    for col_, h, fn, fmt, sm in cols:
        head(ws, hdr, col_, h)
    ws.row_dimensions[hdr].height = 36
    lc = CL(5 + 2 * n + 4)
    first = hdr + 1
    for kk in range(1, N_CAT + 1):
        xx = first + kk - 1
        helper(ws, xx, lc, f'=IFERROR(MATCH({kk},cpl_cum,0),0)', INT)
        i = f'${lc}{xx}'
        for col_, h, fn, fmt, sm in cols:
            body = fn(i)
            if '{r}' in body:
                body = body.replace('{r}', str(xx))
            auto(ws, xx, col_, f'=IF({i}=0,"",{body})', fmt)
    ws.column_dimensions[lc].hidden = True
    lined(ws, f'A{first}:{last}{first + N_CAT - 1}', f'${lc}{first}>0')
    rows['d0'], rows['d1'] = first, first + N_CAT - 1
    widths(ws, {'A': 30, 'B': 7})
    for cs in (cm, cy):
        for c_ in cs:
            ws.column_dimensions[c_].width = 13
    ws.freeze_panes = 'B5'
    ROWS['cpl'] = rows
    landscape(ws)
    PRINT[CPL] = f"'{CPL}'!$A$1:INDEX('{CPL}'!${last}$1:${last}${first + N_CAT - 1},{first - 1}+MAX(cpl_cum))"
