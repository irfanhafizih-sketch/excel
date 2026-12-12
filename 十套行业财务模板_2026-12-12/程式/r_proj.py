"""Report book, 项目利润: ① 本年交付的、在做的项目合计，跟利润表的净利润对一下；② 每个项目一行（本年交付的和到月底还在做的）：
合同额、收入（交付了才算）、开账前成本、材料、每个项目成本类别、其他、成本合计、毛利、毛利率、已收、未收。成本都算到首页选的那个月底
（按每一笔的日期／归属月份）。隐藏的项目底稿一个项目一行。"""
from rbase import *
from r_ledger import ydy

PJD = '项目底稿'
K_CAT = 6                # 项目成本 categories shown in their own column (the rest goes into 其他)


def build_pjd(wb):
    ws = wb.create_sheet(PJD)
    ws.sheet_state = 'hidden'
    ws['A1'] = '每个项目一行：到首页选的月底已发生的成本（按类别）、收入、已收款、清单旗标；右边是项目成本类别（利润表项目选「项目成本」的）的清单'
    ws['A1'].font = F_NOTE
    n = PJ_T.n
    keys = ['j', 'ok', 'dm', 'deliv', 'flag', 'cum', 'fd', 'fw', 'rev', 'c0', 'mat'] + [f'k{k}' for k in range(1, K_CAT + 1)] \
        + ['expa', 'oth', 'tot', 'gross', 'rec', 'unrec']
    C = {k: CL(1 + i) for i, k in enumerate(keys)}
    for k, c_ in C.items():
        helper(ws, 5, c_, k)
        nm(f'pjd_{k}', loc(PJD, c_, D0, D0 + n - 1))
    # 项目成本 categories (in 基础资料 order)
    cc = {k: CL(len(keys) + 2 + i) for i, k in enumerate(['cf', 'cc'])}
    helper(ws, 5, cc['cf'], '项目成本类别')
    helper(ws, 5, cc['cc'], '累计')
    for c in range(1, N_CAT + 1):
        x = D0 + c - 1
        ws.cell(x, CI(cc['cf']), f'=IF(AND(INDEX(ctm_ok,{c})=1,INDEX(ctm_pl,{c})={PROJ}),1,0)')
        ws.cell(x, CI(cc['cc']), f'={cc["cf"]}{x}' if c == 1 else f'={cc["cc"]}{x - 1}+{cc["cf"]}{x}')
    nm('pjd_ccum', loc(PJD, cc['cc'], D0, D0 + N_CAT - 1))
    kc = CL(len(keys) + 5)
    helper(ws, 4, kc, '第k个类别')
    for k in range(1, K_CAT + 1):
        ws.cell(D0 + k - 1, CI(kc), f'=IFERROR(MATCH({k},pjd_ccum,0),0)')
        nm(f'pjd_c{k}', f"'{PJD}'!${kc}${D0 + k - 1}")
    upto = '"<="&末序'
    for j in range(1, n + 1):
        x = D0 + j - 1
        g = lambda k: f'{C[k]}{x}'
        f = {}
        f['j'] = j
        f['ok'] = f'=INDEX(pjm_ok,{j})'
        f['dm'] = f'=INDEX(pjm_dm,{j})'
        f['deliv'] = f'=IF(AND({g("ok")}=1,{g("dm")}>=1,{g("dm")}<=末序),1,0)'
        f['flag'] = f'=IF({g("ok")}<>1,0,IF({g("deliv")}=1,IF({g("dm")}>=年起序,1,0),1))'
        f['cum'] = f'={g("flag")}' if j == 1 else f'={C["cum"]}{x - 1}+{g("flag")}'
        f['fd'] = f'=IF(AND({g("flag")}=1,{g("deliv")}=1),1,0)'
        f['fw'] = f'=IF(AND({g("flag")}=1,{g("deliv")}=0),1,0)'
        z = lambda body: f'=IF({g("ok")}<>1,0,{body})'
        f['rev'] = z(f'INDEX(pjm_rev,{j})')
        f['c0'] = z(f'INDEX(pjm_c0u,{j})')
        f['mat'] = z(f'SUMIFS(cgm_pja,cgm_pj,{j},cgm_mi,{upto})+SUMIFS(ktm_pjk,ktm_pj,{j},ktm_mi,{upto})' if HAS_INV else '0')
        for k in range(1, K_CAT + 1):
            ck = f'pjd_c{k}'
            f[f'k{k}'] = z(f'IF({ck}=0,0,SUMIFS(zjm_pjv,zjm_pj,{j},zjm_ci,{ck},zjm_bm,{upto})+SUMIFS(fym_fmp,fym_pj,{j},fym_ci,{ck},fym_bm,{upto}))')
        f['expa'] = z(f'SUMIFS(zjm_pjv,zjm_pj,{j},zjm_bm,{upto})+SUMIFS(fym_fmp,fym_pj,{j},fym_bm,{upto})')
        f['oth'] = f'={g("expa")}-(' + '+'.join(g(f'k{k}') for k in range(1, K_CAT + 1)) + ')'
        f['tot'] = f'={g("c0")}+{g("mat")}+{g("expa")}'
        f['gross'] = f'=IF({g("deliv")}=1,{g("rev")}-{g("tot")},0)'
        f['rec'] = z(f'INDEX(pjm_r0u,{j})+SUMIFS(zjm_v,zjm_pjr,{j},zjm_mi,{upto})')
        f['unrec'] = f'={g("rev")}-{g("rec")}'
        for k, v in f.items():
            ws.cell(x, CI(C[k]), v)


def build_pjb(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'=公司名&" · {PJB}（"&选年&"年，到"&选月&"月底）"', 'V')
    note(ws, '每个项目的利润：交付（完工）那个月算收入，这个项目所有的成本（开账前的、材料、记到这个项目的费用）一起算；还没交付的是「在做」，'
             '已花的成本先放在存货（在做项目）。成本按每一笔的日期算到选的那个月底。上面是本年合计，跟利润表的净利润对一下：'
             '差额就是没记到项目的成本和费用（' + ('车间工资、' if HAS_INV else '') + '房租、水电、管理费用这些）。', 'V', height=44)
    rows = {}
    x = 4
    section(ws, x, '① 本年合计（交付的项目、在做的项目，跟利润表对一下）', 'A')
    x += 1
    sm = lambda key, flag: f'SUMIFS(pjd_{key},pjd_{flag},1)'
    lines = [('d_n', '本年交付的项目（个）', 'COUNTIF(pjd_fd,1)', INT),
             ('d_rev', '  收入合计', sm('rev', 'fd'), MONEY),
             ('d_cost', '  成本合计', sm('tot', 'fd'), MONEY),
             ('d_gross', '  项目毛利合计', sm('gross', 'fd'), MONEY),
             ('w_n', '在做的项目（个）', 'COUNTIF(pjd_fw,1)', INT),
             ('w_cost', '  已花的成本（在资产负债表存货里）', sm('tot', 'fw'), MONEY),
             ('np', '利润表：本年净利润', ydy('np'), MONEY),
             ('diff', '项目毛利合计－净利润（没记到项目的成本、费用）', None, MONEY)]
    for key, lab, fml, fmt in lines:
        rows[key] = x
        st = total if key in ('d_gross', 'np') else plain
        st(ws, x, 'A', lab)
        st(ws, x, 'B')
        st(ws, x, 'C')
        ws.merge_cells(f'A{x}:C{x}')              # the label runs over A:C (one box, not cut by the next column)
        if fml:
            auto(ws, x, 'D', '=' + fml, fmt)
        x += 1
    auto(ws, rows['diff'], 'D', f'=D{rows["d_gross"]}-D{rows["np"]}', MONEY)
    rows['d_pct'] = rows['d_gross']
    auto(ws, rows['d_gross'], 'E', f'=IF(D{rows["d_rev"]}=0,"",D{rows["d_gross"]}/D{rows["d_rev"]})', PCT)
    x += 1
    section(ws, x, '② 每个项目（本年交付的、到月底还在做的）', 'A')
    x += 1
    rows['h'] = x
    n = PJ_T.n
    pj = lambda key: lambda i: f'INDEX(pjd_{key},{i})'
    cols = [('A', '项目编号', lambda i: f'INDEX(pjm_code,{i})&""', None, False),
            ('B', '项目名称', lambda i: f'INDEX(pjm_name,{i})&""', None, False),
            ('C', '客户', lambda i: f'INDEX(dwm_name,INDEX(pjm_ui,{i}))&""', None, False),
            ('D', '交付日期', lambda i: f'IF(INDEX(pjd_deliv,{i})=1,INDEX(pjm_ddu,{i}),"")', DATE, False),
            ('E', '状态', lambda i: f'IF(INDEX(pjd_deliv,{i})=1,"已交付","在做")', None, False),
            ('F', '合同额（含增减）', pj('rev'), MONEY, True),
            ('G', '收入（交付才算）', lambda i: f'IF(INDEX(pjd_deliv,{i})=1,INDEX(pjd_rev,{i}),0)', MONEY, True),
            ('H', '开账前成本', pj('c0'), MONEY, True),
            ('I', '材料', pj('mat'), MONEY, True)]
    for k in range(1, K_CAT + 1):
        cols.append((CL(9 + k), f'类别{k}', (lambda kk: lambda i: f'IF(pjd_c{kk}=0,"",INDEX(pjd_k{kk},{i}))')(k), MONEY, True))
    cols += [('P', '其他', pj('oth'), MONEY, True),
             ('Q', '成本合计', pj('tot'), MONEY, True),
             ('R', '毛利', lambda i: f'IF(INDEX(pjd_deliv,{i})=1,INDEX(pjd_gross,{i}),"")', MONEY, True),
             ('S', '毛利率', lambda i: f'IF(AND(INDEX(pjd_deliv,{i})=1,INDEX(pjd_rev,{i})<>0),INDEX(pjd_gross,{i})/INDEX(pjd_rev,{i}),"")', PCT,
              False),
             ('T', '已收款', pj('rec'), MONEY, True),
             ('U', '未收（合同额－已收）', pj('unrec'), MONEY, True)]
    f1, l1 = table(ws, x, cols, n, 'pjd_cum', 'X')
    for k in range(1, K_CAT + 1):
        c_ = CL(9 + k)
        head(ws, x, c_, f'=IF(pjd_c{k}=0,"（预留）",INDEX(ctm_name,pjd_c{k})&"")')   # a slot no 项目成本 category uses yet
    rows['l0'], rows['l1'] = f1, l1
    widths(ws, {'A': 11, 'B': 24, 'C': 18, 'D': 12, 'E': 7, 'F': 16, 'G': 16, 'H': 12, 'I': 13, 'J': 12, 'K': 12, 'L': 12, 'M': 12,
                'N': 12, 'O': 12, 'P': 12, 'Q': 14, 'R': 14, 'S': 8, 'T': 14, 'U': 14})
    ws.freeze_panes = f'C{x + 1}'
    ROWS['pjb'] = rows
    landscape(ws)
    ws.print_title_rows = f'{x}:{x}'
