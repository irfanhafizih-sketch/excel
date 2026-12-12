"""Report book, 生产成本: ① 选的那一年每个月：上月留下的在产品、领料、制造费用（每个类别、生产设备折旧）、生产总成本、产出折算量、单位成本、
没分到产品的制造费用、月末在产品；② 选的那个月每个产品的产出和分到的成本；③ 选的那个月每种原料、包材领了多少。"""
from rbase import *


def build_scb(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'=公司名&" · 生产成本（"&选年&"年，本月＝"&选月&"月）"', 'O')
    note(ws, '每个月的生产总成本＝上个月没产出留下的在产品＋本月领料（按当月平均成本）＋本月制造费用（利润表项目选「制造费用」的费用、生产设备折旧），'
             '按产出的「数量×分配系数」分给每个产品，单位成本＝总成本÷折算数量。那个月没有产出：领料留在在产品（资产负债表存货），'
             '制造费用留在利润表「制造费用（没分到产品的）」。', 'O', height=44)
    x = 4
    section(ws, x, '① 每个月的生产成本', 'A')
    x += 1
    heads(ws, x, 'A', ['项目', '本年合计'])
    head(ws, x, 'C', '')
    mon_hdr(ws, x, 4)
    widths(ws, {'A': 30, 'B': 15, 'C': 2})
    for i in range(12):
        ws.column_dimensions[CL(4 + i)].width = 13
    x += 1
    rows = {}
    sd = lambda k, i: f'IF(AND({ym(i)}>=1,{ym(i)}<={N_MON}),INDEX(scd_{k},{ym(i)}),0)'

    def line(key, label, fn, bold=False, summed=True):
        nonlocal x
        rows[key] = x
        (total if bold else plain)(ws, x, 'A', label)
        for i in range(1, 13):
            (total if bold else auto)(ws, x, CL(3 + i), f'=IF(选月<{i},"",{fn(i)})', MONEY)
        if summed:
            (total if bold else auto)(ws, x, 'B', f'=SUM(D{x}:O{x})', MONEY)
        x += 1
    line('carry', '上月留下的在产品', lambda i: sd('carry', i), summed=False)
    line('matl', '本月领料（原料、包材）', lambda i: sd('matl', i))
    line('mfg', '本月制造费用', lambda i: sd('mfg', i))
    rows['cat0'] = x
    nc = N_CAT
    hc, hf, hcum = 'Q', 'R', 'S'
    for c in range(1, nc + 1):
        xx = x + c - 1
        helper(ws, xx, hf, f'=IF(AND(INDEX(ctm_ok,{c})=1,INDEX(ctm_pl,{c})={MFG}),1,0)', INT)
        helper(ws, xx, hcum, f'={hf}{xx}' if c == 1 else f'={hcum}{xx - 1}+{hf}{xx}', INT)
    nm('scb_cum', f"'{SCB}'!${hcum}${x}:${hcum}${x + nc - 1}")
    listing(ws, x, nc, 'scb_cum', hc, [('A', lambda i: f'"  其中："&INDEX(ctm_name,{i})', None)] + [
        (CL(3 + k), (lambda kk: lambda i: f'IF(选月<{kk},"",INDEX(lbd_acc{kk},{i}))')(k), MONEY) for k in range(1, 13)])
    for r_ in range(x, x + nc):
        auto(ws, r_, 'B', f'=IF(${hc}{r_}=0,"",SUM(D{r_}:O{r_}))', MONEY)
    lined(ws, f'A{x}:O{x + nc - 1}', f'${hc}{x}>0')
    x += nc
    rows['cat1'] = x - 1
    line('dep', '  其中：生产设备折旧', lambda i: f'IF(AND({ym(i)}>=1,{ym(i)}<={N_MON}),{Q(MFG, ent=E_DEP, m=ym(i), co=False)},0)')
    line('pool', '本月生产总成本', lambda i: sd('pool', i), bold=True)
    line('wq', '产出折算数量（数量×分配系数）', lambda i: sd('wq', i))
    line('unit', '单位成本（每个折算数量）', lambda i: sd('unit', i), summed=False)
    line('left', '没分到产品的制造费用（留在利润表）', lambda i: f'{sd("mfg", i)}-{sd("amfg", i)}')
    line('wip', '月末在产品', lambda i: sd('wipE', i), summed=False)
    for c_ in (hf, hcum, hc):
        ws.column_dimensions[c_].hidden = True
    x += 1
    # ② 本月产出
    n = SP_T.n
    rows['out_h'] = x
    section(ws, x, '② 本月产出（每个产品分到的成本）', 'A')
    x += 1
    pq = lambda i: f'SUMIFS(scm_pq,scm_ii,{i},scm_mi,本月序)'
    for k in range(1, n + 1):
        helper(ws, x + 1 + k, 'T', f'=IF({pq(k)}>0,1,0)', INT)
        helper(ws, x + 1 + k, 'U', f'=T{x + 1 + k}' if k == 1 else f'=U{x + k}+T{x + 1 + k}', INT)
    nm('scb_oc', f"'{SCB}'!$U${x + 2}:$U${x + 1 + n}")
    cols = [('A', '产品', lambda i: f'INDEX(spm_name,{i})&""', None, False),
            ('B', '产出数量', lambda i: pq(i), QTY, True),
            ('D', '单位', lambda i: f'INDEX(spm_unit,{i})&""', None, False),
            ('E', '折算数量', lambda i: f'SUMIFS(scm_wq,scm_ii,{i},scm_mi,本月序)', QTY, True),
            ('F', '分到的成本', lambda i: f'SUMIFS(scm_pv,scm_ii,{i},scm_mi,本月序)', MONEY, True),
            ('G', '单位成本', lambda i: f'IF({pq(i)}=0,"",SUMIFS(scm_pv,scm_ii,{i},scm_mi,本月序)/{pq(i)})', MONEY, False)]
    f1, l1 = table(ws, x, cols, n, 'scb_oc', 'V')
    rows['out0'], rows['out1'] = f1, l1
    x = l1 + 2
    # ③ 本月领料
    rows['mat_h'] = x
    section(ws, x, '③ 本月领料（退料减掉）', 'A')
    x += 1
    mq = lambda i: f'SUMIFS(scm_sq,scm_ii,{i},scm_mi,本月序)'
    mvv = lambda i: f'SUMIFS(scm_mv,scm_ii,{i},scm_mi,本月序)'
    for k in range(1, n + 1):
        helper(ws, x + 1 + k, 'W', f'=IF(OR({mq(k)}<>0,{mvv(k)}<>0),1,0)', INT)
        helper(ws, x + 1 + k, 'X', f'=W{x + 1 + k}' if k == 1 else f'=X{x + k}+W{x + 1 + k}', INT)
    nm('scb_mc', f"'{SCB}'!$X${x + 2}:$X${x + 1 + n}")
    cols = [('A', '原料、包材', lambda i: f'INDEX(spm_name,{i})&""', None, False),
            ('B', '领用数量', lambda i: mq(i), QTY, True),
            ('D', '单位', lambda i: f'INDEX(spm_unit,{i})&""', None, False),
            ('E', '金额', lambda i: mvv(i), MONEY, True),
            ('F', '单价', lambda i: f'IF({mq(i)}=0,"",{mvv(i)}/{mq(i)})', MONEY, False)]
    f2, l2 = table(ws, x, cols, n, 'scb_mc', 'Y')
    rows['mat0'], rows['mat1'] = f2, l2
    for c_ in ('T', 'U', 'V', 'W', 'X', 'Y'):
        ws.column_dimensions[c_].hidden = True
    ROWS['scb'] = rows
    landscape(ws)
    ws.print_title_rows = '5:5'
