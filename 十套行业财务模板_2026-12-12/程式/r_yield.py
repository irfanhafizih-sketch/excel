"""Report book, 出成率 (CFG yield_, report_modules r_yield; food factory): ① 选的那一年每个月：主料领用公斤、产出公斤、出成率、
标准出成率、比标准、用油、每吨产出用油、主料成本、每公斤产出的主料成本和生产成本；② 本月每个批次（生产记录的「批次／工单」一样的几行）
的主料、产出、出成率、标准出成率、用油（只列有主料或产出的批次），比标准低太多的是橙色；③ 本月每个产品的产出公斤、分到的成本、每公斤成本。
公斤＝数量×【商品】的「每单位公斤」；口径（主料、用油、产出、不算）也在【商品】。标准出成率＝产出公斤÷按每个产品的标准出成率算出来的主料公斤。"""
import re
from rbase import *

YLD = '出成率'
NB = 40 if SMALL else 150            # batches listed for the month


def _extras(wb):
    ws = wb[SCM]
    g = lambda k, x: mc(SCM, k, x)
    m = MIRRORS[SCM]

    def bk(x):
        bt = g('bt', x)
        if x == D0:
            return f'=IF({bt}="",0,1)'
        c_bt, c_bk = m['cols']['bt'], m['cols']['bk']
        return (f'=IF({bt}="",0,IF({bt}={c_bt}{x - 1},{c_bk}{x - 1},IFERROR(MATCH({esc(bt)},${c_bt}${D0}:{c_bt}{x - 1},0),'
                f'{x - D0 + 1})))')
    extra(ws, SCM, [
        ('kg', lambda x: f'=IF({g("ok", x)}=1,{g("qu", x)}*INDEX(spm_kgv,{g("ii", x)})*IF({g("tc", x)}=3,-1,1),0)'),
        ('yk', lambda x: (f'=IF({g("ok", x)}=1,IF({g("tc", x)}=2,IF(INDEX(spm_ytc,{g("ii", x)})=3,3,0),IF(OR(INDEX(spm_ytc,{g("ii", x)})=1,'
                          f'INDEX(spm_ytc,{g("ii", x)})=2),INDEX(spm_ytc,{g("ii", x)}),0)),0)')),
        ('okg', lambda x: f'=IF(AND({g("ok", x)}=1,{g("tc", x)}=2),{g("kg", x)},0)'),
        ('sd', lambda x: f'=IF({g("yk", x)}<>3,0,IF(INDEX(spm_stdv,{g("ii", x)})>0,{g("kg", x)}/INDEX(spm_stdv,{g("ii", x)}),0))'),
        ('ks', lambda x: f'=IF({g("sd", x)}<>0,{g("kg", x)},0)'),
        ('mvm', lambda x: f'=IF({g("yk", x)}=1,{g("mv", x)},0)'),
        ('bt', lambda x: f'=TRIM({g("batch", x)})'),
        ('bk', bk),
        ('bf', lambda x: f'=IF(AND({g("bk", x)}>0,{g("bk", x)}={x - D0 + 1}),1,0)'),
        ('bo', lambda x: f'=IF(AND({g("ok", x)}=1,{g("tc", x)}=2,{g("bk", x)}>0),{g("bk", x)},0)'),
        ('bm', lambda x: f'=IF({g("bf", x)}=1,_xlfn.MINIFS(scm_mi,scm_bk,{g("bk", x)},scm_ok,1),0)'),
        ('bs', lambda x: (f'=IF({g("bf", x)}=0,0,IF({g("bm", x)}<>本月序,0,IF(OR(SUMIFS(scm_kg,scm_bk,{g("bk", x)},scm_yk,1)<>0,'
                          f'SUMIFS(scm_kg,scm_bk,{g("bk", x)},scm_yk,3)<>0),1,0)))')),
        ('bc', lambda x: f'={g("bs", x)}' if x == D0 else f'={m["cols"]["bc"]}{x - 1}+{g("bs", x)}'),
    ])


def _rows_table(ws, r0, cols, n, cum, hc, totals):
    """header on r0, 合计 row under it, then n rows listing the mirror rows whose running count `cum` reaches k.
    cols: (col, header, fn(i, x) → formula body, fmt); totals: {col: fn(first, last, tot_row) → formula or None}"""
    for c_, h, fn, fmt in cols:
        head(ws, r0, c_, h)
    ws.row_dimensions[r0].height = 36
    tot = r0 + 1
    first, last = tot + 1, tot + n
    total(ws, tot, cols[0][0], '合计')
    for c_, h, fn, fmt in cols[1:]:
        f = totals.get(c_)
        total(ws, tot, c_, ('=' + f(first, last, tot)) if f else None, fmt)
    for k in range(1, n + 1):
        x = first + k - 1
        helper(ws, x, hc, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hc}{x}'
        for c_, h, fn, fmt in cols:
            auto(ws, x, c_, f'=IF({i}=0,"",{fn(i, x)})', fmt)
    ws.column_dimensions[hc].hidden = True
    lined(ws, f'{cols[0][0]}{first}:{cols[-1][0]}{last}', f'${hc}{first}>0')
    return tot, first, last


def build(wb, sh, r):
    assert not MULTI, '出成率只做一家公司'
    _extras(wb)
    ws = sh[YLD]
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'=公司名&" · {YLD}（"&选年&"年，本月＝"&选月&"月）"', 'N')
    note(ws, '出成率＝产出的产品公斤（【商品】口径「产出」的）÷领用的主料公斤（口径「主料」的，退料减掉）；公斤＝数量×【商品】的「每单位公斤」。'
             '标准出成率＝产出公斤÷按每个产品的标准出成率算出来该用的主料公斤（几个产品一起做也对）。用油＝口径「用油」的领料（退料减掉），'
             '每吨产出用油＝用油公斤÷产出公斤×1000。② 一个批次＝生产记录「批次／工单」一样的几行（算在它最早那一行的月份），'
             '比标准低超过右边设的百分点是橙色。成本跟【生产成本】一样（每个月的领料＋制造费用按产量分）。', 'N', height=58)
    rows = {}
    x = 4
    section(ws, x, '① 每个月', 'A')
    x += 1
    heads(ws, x, 'A', ['项目', '本年合计'])
    mon_hdr(ws, x, 3)
    widths(ws, {'A': 34, 'B': 15})
    for i in range(12):
        ws.column_dimensions[CL(3 + i)].width = 12
    ws.column_dimensions['C'].width = 18
    x += 1
    yr = 'scm_mi,">="&年起序,scm_mi,"<="&末序'
    per = lambda m: f'scm_mi,{m}'
    S = lambda col, crit, cond='': f'SUMIFS(scm_{col}{"," + cond if cond else ""},{crit})'
    inb = lambda m, body: f'IF({in_book(m)},{body},0)'
    month_of = {}

    def line(key, label, sum_fn=None, calc_fn=None, fmt=MONEY, bold=False):
        """sum_fn(crit) → a SUMIFS body (monthly: inside the book only); calc_fn(col) → formula from other rows of the same column"""
        nonlocal x
        rows[key] = x
        (total if bold else plain)(ws, x, 'A', label)
        for i in range(1, 13):
            c_ = CL(2 + i)
            body = inb(ym(i), sum_fn(per(ym(i)))) if sum_fn else calc_fn(c_)
            (total if bold else auto)(ws, x, c_, f'=IF(选月<{i},"",{body})', fmt)
        body = sum_fn(yr) if sum_fn else calc_fn('B')
        (total if bold else auto)(ws, x, 'B', f'={body}', fmt)
        x += 1
    R_ = lambda key, c_: f'N({c_}{rows[key]})'
    line('main', '主料领用（公斤，退料减掉）', lambda cr: S('kg', cr, 'scm_yk,1'), fmt=QTY)
    line('out', '产出（公斤，算出成率的）', lambda cr: S('kg', cr, 'scm_yk,3'), fmt=QTY)
    line('rate', '出成率', calc_fn=lambda c_: div(R_('out', c_), R_('main', c_)), fmt=PCT, bold=True)
    line('std', '标准出成率', lambda cr: div(S('ks', cr), S('sd', cr)), fmt=PCT)
    line('diff', '比标准（高为正，低为负）', calc_fn=lambda c_: (f'IF(AND(ISNUMBER({c_}{rows["rate"]}),ISNUMBER({c_}{rows["std"]})),'
                                                    f'{c_}{rows["rate"]}-{c_}{rows["std"]},"")'), fmt=PCT)
    line('oil', '用油（公斤）', lambda cr: S('kg', cr, 'scm_yk,2'), fmt=QTY)
    line('oilt', '每吨产出用油（公斤）', calc_fn=lambda c_: f'IF({R_("out", c_)}=0,"",{R_("oil", c_)}/{R_("out", c_)}*1000)', fmt=QTY)
    line('mcost', '主料成本', lambda cr: S('mvm', cr))
    line('mck', '每公斤产出的主料成本', calc_fn=lambda c_: div(R_('mcost', c_), R_('out', c_)))
    line('allkg', '全部产出（公斤，含不算出成率的）', lambda cr: S('okg', cr), fmt=QTY)
    line('pool', '生产总成本（同【生产成本】）',
         lambda cr: (f'SUMIFS(scd_pool,scd_m,">="&年起序,scd_m,"<="&末序)' if cr == yr else f'INDEX(scd_pool,{cr.split(",")[1]})'))
    line('pck', '每公斤产出的生产成本', calc_fn=lambda c_: div(R_('pool', c_), R_('allkg', c_)), bold=True)
    x += 1
    # ② 本月批次
    rows['bat_h'] = x
    section(ws, x, '② 本月每个批次', 'A')
    plain(ws, x, 'F', '比标准低多少要提醒')
    inp(ws, x, 'H', 0.02, PCT)
    nm('报_出成率提醒', f"'{YLD}'!$H${x}")
    x += 1
    bk = lambda i: f'INDEX(scm_bk,{i})'
    bc = lambda i, extra_: f'SUMIFS(scm_kg,scm_bk,{bk(i)},{extra_})'
    cols = [('A', '批次／工单', lambda i, xx: f'INDEX(scm_bt,{i})&""', None),
            ('B', '日期', lambda i, xx: f'_xlfn.MINIFS(scm_du,scm_bk,{bk(i)},scm_ok,1)', DATE),
            ('C', '主要产品（第一个产出）', lambda i, xx: f'IFERROR(INDEX(spm_name,INDEX(scm_ii,MATCH({bk(i)},scm_bo,0)))&"","")', None),
            ('D', '主料（公斤）', lambda i, xx: bc(i, 'scm_yk,1'), QTY),
            ('E', '产出（公斤）', lambda i, xx: bc(i, 'scm_yk,3'), QTY),
            ('F', '出成率', lambda i, xx: div(f'N(E{xx})', f'N(D{xx})'), PCT),
            ('G', '标准出成率', lambda i, xx: div(f'SUMIFS(scm_ks,scm_bk,{bk(i)})', f'SUMIFS(scm_sd,scm_bk,{bk(i)})'), PCT),
            ('H', '比标准', lambda i, xx: f'IF(AND(ISNUMBER(F{xx}),ISNUMBER(G{xx})),F{xx}-G{xx},"")', PCT),
            ('I', '用油（公斤）', lambda i, xx: bc(i, 'scm_yk,2'), QTY),
            ('J', '每吨产出用油', lambda i, xx: f'IF(N(E{xx})=0,"",N(I{xx})/N(E{xx})*1000)', QTY)]
    sm = lambda c_: (lambda f1, l1, t: f'SUM({c_}{f1}:{c_}{l1})')
    tot, f1, l1 = _rows_table(ws, x, cols, NB, 'scm_bc', 'Q',
                              {'D': sm('D'), 'E': sm('E'), 'I': sm('I'),
                               'F': lambda f1_, l1_, t: div(f'N(E{t})', f'N(D{t})'),
                               'J': lambda f1_, l1_, t: f'IF(N(E{t})=0,"",N(I{t})/N(E{t})*1000)'})
    rows['bat_tot'], rows['bat0'], rows['bat1'] = tot, f1, l1
    cf_remind(ws, f'H{f1}:H{l1}', f'AND(ISNUMBER(H{f1}),H{f1}<-报_出成率提醒)')
    x = l1 + 2
    # ③ 本月每个产品
    rows['out_h'] = x
    section(ws, x, '③ 本月每个产品', 'A')
    x += 1
    n = SP_T.n
    pq = lambda i: f'SUMIFS(scm_pq,scm_ii,{i},scm_mi,本月序)'
    for k in range(1, n + 1):
        helper(ws, x + 1 + k, 'R', f'=IF({pq(k)}>0,1,0)', INT)
        helper(ws, x + 1 + k, 'S', f'=R{x + 1 + k}' if k == 1 else f'=S{x + k}+R{x + 1 + k}', INT)
    nm('yld_oc', f"'{YLD}'!$S${x + 2}:$S${x + 1 + n}")
    cols = [('A', '产品', lambda i, xx: f'INDEX(spm_name,{i})&""', None),
            ('B', '单位', lambda i, xx: f'INDEX(spm_unit,{i})&""', None),
            ('C', '每单位公斤', lambda i, xx: f'IF(INDEX(spm_kgv,{i})>0,INDEX(spm_kgv,{i}),"")', '0.####'),
            ('D', '产出数量', lambda i, xx: pq(i), QTY),
            ('E', '产出公斤', lambda i, xx: f'SUMIFS(scm_okg,scm_ii,{i},scm_mi,本月序)', QTY),
            ('F', '算出成率', lambda i, xx: f'IF(INDEX(spm_ytc,{i})=3,"算","不算")', None),
            ('G', '标准出成率', lambda i, xx: f'IF(INDEX(spm_stdv,{i})>0,INDEX(spm_stdv,{i}),"")', PCT),
            ('H', '分到的成本', lambda i, xx: f'SUMIFS(scm_pv,scm_ii,{i},scm_mi,本月序)', MONEY),
            ('I', '每公斤成本', lambda i, xx: div(f'N(H{xx})', f'N(E{xx})'), MONEY),
            ('J', '单位成本', lambda i, xx: div(f'N(H{xx})', f'N(D{xx})'), MONEY)]
    tot, f2, l2 = _rows_table(ws, x, cols, n, 'yld_oc', 'T',
                              {'E': sm('E'), 'H': sm('H'), 'I': lambda f1_, l1_, t: div(f'N(H{t})', f'N(E{t})')})
    rows['out_tot'], rows['out0'], rows['out1'] = tot, f2, l2
    for c_ in ('Q', 'R', 'S', 'T'):
        ws.column_dimensions[c_].hidden = True
    ws.column_dimensions['O'].width = 2
    ROWS['yld'] = rows
    landscape(ws)
    ws.print_title_rows = '5:5'
