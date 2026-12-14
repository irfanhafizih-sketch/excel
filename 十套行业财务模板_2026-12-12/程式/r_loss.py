"""Report book, 损耗分析 (CFG loss=True, report_modules r_loss): 损耗＝库存调整的报损＋盘亏－盘盈（按当月平均成本）。① 选的那一年每个月：
采购入库金额（有生产的再加产出入库）、报损、盘亏、盘盈、损耗合计、损耗率（占入库金额）、销售成本、损耗占销售成本；② 本月每个商品类别的
入库金额、损耗、损耗率和本年的；③ 本月有损耗的商品（数量、金额、入库数量、损耗率）。"""
from rbase import *
from r_ledger import ydm, ydy
from r_yield import _rows_table

LOSS = '损耗分析'


def _extras(wb):
    g = lambda sh_, k, x: mc(sh_, k, x)
    k_ = lambda k, x: g(KTM, k, x)
    extra(wb[KTM], KTM, [
        ('lt', lambda x: (f'=IF({k_("ok", x)}=1,IF({k_("tc", x)}={KT_TYPES.index("报损") + 1},1,IF({k_("tc", x)}={KT_TYPES.index("盘亏") + 1},2,'
                          f'IF({k_("tc", x)}={KT_TYPES.index("盘盈") + 1},3,0))),0)')),
        ('lv', lambda x: f'=IF({k_("lt", x)}>0,-{k_("kval", x)},0)'),
        ('lq', lambda x: f'=IF({k_("lt", x)}=0,0,IF({k_("lt", x)}=3,-{k_("qu", x)},{k_("qu", x)}))'),
        ('lcat', lambda x: f'=IF({k_("lt", x)}>0,INDEX(spm_catix,{k_("ii", x)}),0)'),
    ])
    extra(wb[CGM], CGM, [('gcat', lambda x: f'=IF({g(CGM, "ikm", x)}>0,INDEX(spm_catix,{g(CGM, "ii", x)}),0)')])
    if HAS_PROD:
        extra(wb[SCM], SCM, [('pcat', lambda x: f'=IF({g(SCM, "pkm", x)}>0,INDEX(spm_catix,{g(SCM, "ii", x)}),0)')])


def build(wb, sh, r):
    assert not MULTI, '损耗分析只做一家公司'
    _extras(wb)
    ws = sh[LOSS]
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'=公司名&" · {LOSS}（"&选年&"年，本月＝"&选月&"月）"', 'N')
    note(ws, '损耗＝【库存调整】的报损＋盘亏－盘盈（都按当月平均成本，跟利润表营业成本的「盘亏报损」一样）。损耗率＝损耗÷入库金额（采购入库'
             + ('＋生产产出' if HAS_PROD else '') + '）。② 按【商品】的类别，③ 本月有损耗的商品。', 'N', height=40)
    rows = {}
    x = 4
    section(ws, x, '① 每个月', 'A')
    x += 1
    heads(ws, x, 'A', ['项目', '本年合计'])
    mon_hdr(ws, x, 3)
    widths(ws, {'A': 28, 'B': 15})
    for i in range(12):
        ws.column_dimensions[CL(3 + i)].width = 12
    x += 1
    yr = lambda p: f'{p}_mi,">="&年起序,{p}_mi,"<="&末序'

    def line(key, label, fn_m, fn_y, fmt=MONEY, bold=False):
        nonlocal x
        rows[key] = x
        (total if bold else plain)(ws, x, 'A', label)
        for i in range(1, 13):
            c_ = CL(2 + i)
            (total if bold else auto)(ws, x, c_, f'=IF(选月<{i},"",{fn_m(ym(i), c_)})', fmt)
        (total if bold else auto)(ws, x, 'B', f'={fn_y("B")}', fmt)
        x += 1
    inb = lambda m, body: f'IF({in_book(m)},{body},0)'
    cell = lambda key, c_: f'N({c_}{rows[key]})'
    line('buy', '采购入库金额', lambda m, c_: inb(m, f'SUMIFS(cgm_pa,cgm_ikm,">0",cgm_mi,{m})'),
         lambda c_: f'SUMIFS(cgm_pa,cgm_ikm,">0",{yr("cgm")})')
    if HAS_PROD:
        line('prod', '生产产出入库金额', lambda m, c_: inb(m, f'SUMIFS(scm_pv,scm_pkm,">0",scm_mi,{m})'),
             lambda c_: f'SUMIFS(scm_pv,scm_pkm,">0",{yr("scm")})')
    line('inq', '入库合计', lambda m, c_: cell('buy', c_) + (f'+{cell("prod", c_)}' if HAS_PROD else ''),
         lambda c_: cell('buy', c_) + (f'+{cell("prod", c_)}' if HAS_PROD else ''), bold=True)
    for key, lab, t in (('bs', '报损', 1), ('pk', '盘亏', 2), ('py', '盘盈（减掉，负数）', 3)):
        line(key, lab, (lambda tt: lambda m, c_: inb(m, f'SUMIFS(ktm_lv,ktm_lt,{tt},ktm_mi,{m})'))(t),
             (lambda tt: lambda c_: f'SUMIFS(ktm_lv,ktm_lt,{tt},{yr("ktm")})')(t))
    line('loss', '损耗合计', lambda m, c_: f'{cell("bs", c_)}+{cell("pk", c_)}+{cell("py", c_)}',
         lambda c_: f'{cell("bs", c_)}+{cell("pk", c_)}+{cell("py", c_)}', bold=True)
    line('rate', '损耗率（占入库金额）', lambda m, c_: div(cell('loss', c_), cell('inq', c_)), lambda c_: div(cell('loss', c_), cell('inq', c_)),
         fmt=PCT)
    line('cogs', '销售成本', lambda m, c_: ydm('cogs', m), lambda c_: ydy('cogs'))
    line('rc', '损耗占销售成本', lambda m, c_: div(cell('loss', c_), cell('cogs', c_)), lambda c_: div(cell('loss', c_), cell('cogs', c_)),
         fmt=PCT)
    x += 1
    # ② 商品类别: the categories that are filled in (in the 基础资料 order), then 没分类的商品; 合计 under the header
    rows['cat_h'] = x
    section(ws, x, '② 本月每个商品类别', 'A')
    x += 1
    mm = '本月序'
    nk = N_LST + 1                               # index N_LST+1 = 没分类的商品 (商品类别 0)
    for k in range(1, nk + 1):
        y = x + 1 + k
        helper(ws, y, 'U', '=1' if k == nk else f'=IF(INDEX(lsm_icat,{k})="",0,1)', INT)
        helper(ws, y, 'V', f'=U{y}' if k == 1 else f'=V{y - 1}+U{y}', INT)
    nm('loss_cc', f"'{LOSS}'!$V${x + 2}:$V${x + 1 + nk}")
    kk = lambda i: f'IF({i}={nk},0,{i})'
    ins = lambda i, per: (f'SUMIFS(cgm_pa,cgm_gcat,{kk(i)},cgm_ikm,">0",{per("cgm")})'
                          + (f'+SUMIFS(scm_pv,scm_pcat,{kk(i)},scm_pkm,">0",{per("scm")})' if HAS_PROD else ''))
    lvs = lambda i, t, per: f'SUMIFS(ktm_lv,ktm_lt,{t},ktm_lcat,{kk(i)},{per("ktm")})'
    mon = lambda p_: f'{p_}_mi,{mm}'
    cols = [('A', '商品类别', lambda i, xx: f'IF({i}={nk},"没分类的商品",INDEX(lsm_icat,{i})&"")', None),
            ('B', '本月入库金额', lambda i, xx: ins(i, mon), MONEY),
            ('C', '报损', lambda i, xx: lvs(i, 1, mon), MONEY),
            ('D', '盘亏', lambda i, xx: lvs(i, 2, mon), MONEY),
            ('E', '盘盈（负数）', lambda i, xx: lvs(i, 3, mon), MONEY),
            ('F', '损耗合计', lambda i, xx: f'N(C{xx})+N(D{xx})+N(E{xx})', MONEY),
            ('G', '损耗率', lambda i, xx: div(f'N(F{xx})', f'N(B{xx})'), PCT),
            ('H', '本年入库金额', lambda i, xx: ins(i, yr), MONEY),
            ('I', '本年损耗', lambda i, xx: lvs(i, '">0"', yr), MONEY),
            ('J', '本年损耗率', lambda i, xx: div(f'N(I{xx})', f'N(H{xx})'), PCT)]
    sm = lambda c_: (lambda f1, l1, t: f'SUM({c_}{f1}:{c_}{l1})')
    tot, f2, l2 = _rows_table(ws, x, cols, nk, 'loss_cc', 'W',
                              {**{c_: sm(c_) for c_ in 'BCDEFHI'},
                               'G': lambda f1, l1, t: div(f'N(F{t})', f'N(B{t})'), 'J': lambda f1, l1, t: div(f'N(I{t})', f'N(H{t})')})
    rows.update(cat_tot=tot, cat0=f2, cat1=l2)
    x = l2 + 2
    # ③ 本月有损耗的商品
    rows['it_h'] = x
    section(ws, x, '③ 本月有损耗的商品', 'A')
    x += 1
    n = SP_T.n
    for k in range(1, n + 1):
        helper(ws, x + 1 + k, 'R', f'=IF(COUNTIFS(ktm_ii,{k},ktm_lt,">0",ktm_mi,本月序)>0,1,0)', INT)
        helper(ws, x + 1 + k, 'S', f'=R{x + 1 + k}' if k == 1 else f'=S{x + k}+R{x + 1 + k}', INT)
    nm('loss_ic', f"'{LOSS}'!$S${x + 2}:$S${x + 1 + n}")
    inq_item = lambda i: (f'SUMIFS(cgm_pq,cgm_ii,{i},cgm_mi,本月序)' + (f'+SUMIFS(scm_pq,scm_ii,{i},scm_mi,本月序)' if HAS_PROD else ''))
    cols = [('A', '商品', lambda i, xx: f'INDEX(spm_name,{i})&""', None),
            ('B', '类别', lambda i, xx: f'INDEX(spm_cat,{i})&""', None),
            ('C', '单位', lambda i, xx: f'INDEX(spm_unit,{i})&""', None),
            ('D', '损耗数量', lambda i, xx: f'SUMIFS(ktm_lq,ktm_ii,{i},ktm_mi,本月序)', QTY),
            ('E', '损耗金额', lambda i, xx: f'SUMIFS(ktm_lv,ktm_ii,{i},ktm_mi,本月序)', MONEY),
            ('F', '本月入库数量', lambda i, xx: inq_item(i), QTY),
            ('G', '损耗率（数量）', lambda i, xx: div(f'N(D{xx})', f'N(F{xx})'), PCT)]
    tot, f3, l3 = _rows_table(ws, x, cols, n, 'loss_ic', 'T', {'E': lambda f1, l1, t: f'SUM(E{f1}:E{l1})'})
    rows.update(it_tot=tot, it0=f3, it1=l3)
    for c_ in ('R', 'S', 'T', 'U', 'V', 'W'):
        ws.column_dimensions[c_].hidden = True
    ws.column_dimensions['O'].width = 2
    ROWS['loss'] = rows
    landscape(ws)
    ws.print_title_rows = '5:5'
