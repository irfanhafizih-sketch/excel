"""A098 报表本（二）：进销存、销售分析、费用分析、经营分析（图表）、客户对账单、供应商对账单、使用说明，和产生整本报表本。"""
from openpyxl.styles import Alignment, Border, Font
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.workbook.defined_name import DefinedName
from report98 import *
import guide98

XS_T = ','.join(f'"{t}"' for t in XS_TYPES)
JH_T = ','.join(f'"{t}"' for t in JH_TYPES)
WT_T = ','.join(f'"{t}"' for t in WT_TYPES)


# ───────────────────────────── 进销存
def sheet_jxc(ws, r):
    ws.sheet_properties.tabColor = TAB_PURPLE
    page_title(ws, '=IF(报_店名="","",报_店名&"  ")&"进销存（按型号）"', 'V',
               '选的那个月：月初、本月入库（进货，退货为负）、本月出库（销货，客户退货为负）、调整（盘盈盘亏、报损）、月末的数量和金额（移动加权平均：'
               '门店、仓库一起算平均价），月末各位置（门店、仓库）的数量，本月销售额和毛利。状态：缺货（月末是 0）、低于预警、负库存（先卖后进）。'
               '表头有筛选。', 44)
    put(ws, 'A3', period_text(), font=F_TOTAL)
    ws.merge_cells('A3:H3')
    S_ = lambda k: (lambda i: f'INDEX(spd_{k},{i})')
    Z_ = lambda k: (lambda i: f'INDEX(spm_{k},{i})')
    locname = lambda j: f'=IF(INDEX(lcm_name,{j})="","位置{j}",INDEX(lcm_name,{j}))&CHAR(10)&"月末数量"'
    cols = [('A', '型号', Z_('code'), GEN), ('B', '品名', Z_('name'), GEN), ('C', '品类', Z_('cat'), GEN), ('D', '品牌', Z_('brand'), GEN),
            ('E', '月初数量', S_('qm'), NUMZ), ('F', '月初金额', S_('vm'), MONEYZ), ('G', '本月入库\n数量', S_('inq'), NUMZ),
            ('H', '入库金额', S_('inv'), MONEYZ), ('I', '本月出库\n数量', S_('outq'), NUMZ), ('J', '出库成本', S_('outv'), MONEYZ),
            ('K', '调整数量', S_('adjq'), NUMZ), ('L', '调整金额', S_('adjv'), MONEYZ), ('M', '月末数量', S_('qe'), NUMZ),
            ('N', '月末金额', S_('ve'), MONEYZ), ('O', '月末均价', lambda i: f'IF(ABS(INDEX(spd_qe,{i}))>{EPS},INDEX(spd_ve,{i})/INDEX(spd_qe,{i}),"")', PRICE),
            ('P', '位置1', S_('l1'), NUMZ), ('Q', '位置2', S_('l2'), NUMZ), ('R', '位置3', S_('l3'), NUMZ), ('S', '位置4', S_('l4'), NUMZ),
            ('T', '本月销售额', S_('rev'), MONEYZ), ('U', '本月毛利', lambda i: f'INDEX(spd_rev,{i})-INDEX(spd_outv,{i})', MONEYZ),
            ('V', '状态', lambda i: f'CHOOSE(INDEX(spd_st,{i})+1,"","低于预警","缺货","负库存")', GEN)]
    tot = {'A': '合计', **{c_: f'=SUM(spd_{k})' for c_, k in zip('EFGHIJKLMNPQRST', ('qm', 'vm', 'inq', 'inv', 'outq', 'outv', 'adjq', 'adjv',
                                                                                  'qe', 've', 'l1', 'l2', 'l3', 'l4', 'rev'))},
           'U': '=SUM(spd_rev)-SUM(spd_outv)'}
    first, last = listing(ws, 5, N_JXC, 'spd_fc', cols, total=tot, height=36)
    for j, c_ in enumerate('PQRS', 1):
        ws[f'{c_}5'].value = locname(j)
    cf_bad(ws, f'V{first}:V{last}', f'OR($V{first}="缺货",$V{first}="负库存")')
    cf_remind(ws, f'V{first}:V{last}', f'$V{first}="低于预警"')
    ws.auto_filter.ref = f'A5:V{last}'
    helper(ws, 3, 'X', '位置合计－月末数量')
    helper(ws, 3, 'Y', '=SUM(P6:S6)-M6', NUM)
    nm('报_位置差', f"'{JXC}'!$Y$3")
    widths(ws, {'A': 20, 'B': 14, 'C': 8, 'D': 8, 'E': 9, 'F': 12, 'G': 9, 'H': 12, 'I': 9, 'J': 12, 'K': 8, 'L': 11, 'M': 9, 'N': 13,
                'O': 10, 'P': 9, 'Q': 9, 'R': 9, 'S': 9, 'T': 13, 'U': 12, 'V': 9, 'X': 4, 'Y': 4})
    ws.column_dimensions['X'].hidden = True
    ws.column_dimensions['Y'].hidden = True
    ws.freeze_panes = 'B6'
    setup_print(ws)


# ───────────────────────────── 销售分析
def group_block(ws, col0, row0, n, key, names_fn, label_other):
    """hidden block on the sheet: one row per group (1..n, last row = 0 «其他»): 本月、本年 销量、销售额、成本, flag, running count"""
    cols = ['g', 'mq', 'mr', 'mc', 'yq', 'yr', 'yc', 'fl', 'fc']
    C = {k: CL(CI(col0) + i) for i, k in enumerate(cols)}
    for k in cols:
        head(ws, row0 - 1, C[k], k, helper=True)
    for i in range(1, n + 2):
        x = row0 + i - 1
        g = i if i <= n else 0
        c = lambda k: f'{C[k]}{x}'
        helper(ws, x, C['g'], g, INT)
        for k, col, a_ in (('mq', 'q', '首_月初'), ('mr', 'a', '首_月初'), ('mc', 'cost', '首_月初'), ('yq', 'q', '首_年初'),
                           ('yr', 'a', '首_年初'), ('yc', 'cost', '首_年初')):
            helper(ws, x, C[k], f'=SUMIFS(xsm_{col},xsm_{key},{g},xsm_ok,1,{btw("xsm_du", a_, "首_月末")})', MONEY)
        nzv = lambda k: f'ABS({c(k)})>0.005'
        helper(ws, x, C['fl'], f'=IF(OR({nzv("mq")},{nzv("mr")},{nzv("yq")},{nzv("yr")}),1,0)', INT)
        helper(ws, x, C['fc'], f'={c("fl")}' if i == 1 else f'={C["fc"]}{x - 1}+{c("fl")}', INT)
    for k in cols:
        ws.column_dimensions[C[k]].hidden = True
    rng_ = lambda k: f"'{ws.title}'!${C[k]}${row0}:${C[k]}${row0 + n}"
    return rng_, n + 1


def sheet_xf(ws, r):
    ws.sheet_properties.tabColor = TAB_PURPLE
    page_title(ws, '=IF(报_店名="","",报_店名&"  ")&"销售分析"', 'M',
               '① 按品类、② 按品牌（商品资料填的；没选的算「其他」）、③ 按客户类型和国补订单、④ 本年销售额最多的型号。销量、销售额含退货（负数）；'
               '成本＝移动加权平均；毛利率＝毛利÷销售额；占比＝占全部销售额。本年＝1 月到选的月。', 40)
    put(ws, 'A3', period_text(), font=F_TOTAL)
    ws.merge_cells('A3:M3')
    pc_rng, npc = group_block(ws, 'AA', 6, N_PC, 'pci', None, '其他')
    br_rng, nbr = group_block(ws, 'AK', 6, N_BR, 'bri', None, '其他')
    hd = ['本月销量', '本月销售额', '本月成本', '本月毛利', '毛利率', '占比', '本年销量', '本年销售额', '本年成本', '本年毛利', '毛利率', '占比']

    def grp(top, title_, rng_, n, nm_fn):
        section(ws, top - 1, title_, 'A')
        V = lambda k: (lambda i: f'INDEX({rng_(k)},{i})')
        M = 'SUMIFS(xsm_a,xsm_ok,1,' + btw('xsm_du', '首_月初', '首_月末') + ')'
        Y = 'SUMIFS(xsm_a,xsm_ok,1,' + btw('xsm_du', '首_年初', '首_月末') + ')'
        cols = [('A', title_[2:4], nm_fn, GEN), ('B', hd[0], V('mq'), NUMZ), ('C', hd[1], V('mr'), MONEYZ), ('D', hd[2], V('mc'), MONEYZ),
                ('E', hd[3], lambda i: f'INDEX({rng_("mr")},{i})-INDEX({rng_("mc")},{i})', MONEYZ),
                ('F', hd[4], lambda i: f'IF(INDEX({rng_("mr")},{i})=0,"",(INDEX({rng_("mr")},{i})-INDEX({rng_("mc")},{i}))/INDEX({rng_("mr")},{i}))', PCTZ),
                ('G', hd[5], lambda i: f'IF({M}=0,"",INDEX({rng_("mr")},{i})/{M})', PCTZ),
                ('H', hd[6], V('yq'), NUMZ), ('I', hd[7], V('yr'), MONEYZ), ('J', hd[8], V('yc'), MONEYZ),
                ('K', hd[9], lambda i: f'INDEX({rng_("yr")},{i})-INDEX({rng_("yc")},{i})', MONEYZ),
                ('L', hd[10], lambda i: f'IF(INDEX({rng_("yr")},{i})=0,"",(INDEX({rng_("yr")},{i})-INDEX({rng_("yc")},{i}))/INDEX({rng_("yr")},{i}))', PCTZ),
                ('M', hd[11], lambda i: f'IF({Y}=0,"",INDEX({rng_("yr")},{i})/{Y})', PCTZ)]
        tot = {'A': '合计', 'B': f'=SUM({rng_("mq")})', 'C': f'=SUM({rng_("mr")})', 'D': f'=SUM({rng_("mc")})',
               'E': f'=C{top + 1}-D{top + 1}', 'F': f'=IF(C{top + 1}=0,"",E{top + 1}/C{top + 1})', 'G': f'=IF(C{top + 1}=0,"",1)',
               'H': f'=SUM({rng_("yq")})', 'I': f'=SUM({rng_("yr")})', 'J': f'=SUM({rng_("yc")})', 'K': f'=I{top + 1}-J{top + 1}',
               'L': f'=IF(I{top + 1}=0,"",K{top + 1}/I{top + 1})', 'M': f'=IF(I{top + 1}=0,"",1)'}
        return listing(ws, top, n, rng_('fc'), cols, total=tot, idxcol='AY' if '品类' in title_ else 'AX')

    f1, l1 = grp(6, '① 品类', pc_rng, npc, lambda i: f'IF(INDEX({pc_rng("g")},{i})=0,"其他（没选品类）",INDEX(pcm_name,INDEX({pc_rng("g")},{i})))')
    top2 = l1 + 3
    f2, l2 = grp(top2, '② 品牌', br_rng, nbr, lambda i: f'IF(INDEX({br_rng("g")},{i})=0,"其他（没选品牌）",INDEX(brm_name,INDEX({br_rng("g")},{i})))')
    top3 = l2 + 3
    section(ws, top3 - 1, '③ 客户类型和国补订单', 'A')
    hdrs(ws, top3, 'A', ['类型', '本月销售额', '本月毛利', '毛利率', '占比', '本年销售额', '本年毛利', '毛利率', '占比', '本月国补补贴', '本年国补补贴'],
         height=30)
    kinds = [('国补订单（不分客户）', ',xsm_gf,1'), ('零售（不含国补）', ',xsm_gf,0,xsm_kc,1'), ('批发', ',xsm_gf,0,xsm_kc,2'),
             ('其他客户类型', ',xsm_gf,0,xsm_kc,">=3"')]
    for i, (lab, cond) in enumerate(kinds):
        x = top3 + 1 + i
        plain(ws, x, 'A', lab)
        sm = lambda col, a_: f'SUMIFS(xsm_{col},xsm_ok,1{cond},{btw("xsm_du", a_, "首_月末")})'
        plain(ws, x, 'B', '=' + sm('a', '首_月初'), MONEYZ)
        plain(ws, x, 'C', f'={sm("a", "首_月初")}-{sm("cost", "首_月初")}', MONEYZ)
        plain(ws, x, 'D', f'=IF(B{x}=0,"",C{x}/B{x})', PCTZ)
        plain(ws, x, 'E', f'=IF(B{top3 + 5}=0,"",B{x}/B{top3 + 5})', PCTZ)
        plain(ws, x, 'F', '=' + sm('a', '首_年初'), MONEYZ)
        plain(ws, x, 'G', f'={sm("a", "首_年初")}-{sm("cost", "首_年初")}', MONEYZ)
        plain(ws, x, 'H', f'=IF(F{x}=0,"",G{x}/F{x})', PCTZ)
        plain(ws, x, 'I', f'=IF(F{top3 + 5}=0,"",F{x}/F{top3 + 5})', PCTZ)
        plain(ws, x, 'J', '=' + sm('sb', '首_月初') if i == 0 else '', MONEYZ)
        plain(ws, x, 'K', '=' + sm('sb', '首_年初') if i == 0 else '', MONEYZ)
    x = top3 + 5
    for c_, v in (('A', '合计'), ('B', f'=SUM(B{top3 + 1}:B{top3 + 4})'), ('C', f'=SUM(C{top3 + 1}:C{top3 + 4})'),
                  ('D', f'=IF(B{x}=0,"",C{x}/B{x})'), ('E', f'=IF(B{x}=0,"",1)'), ('F', f'=SUM(F{top3 + 1}:F{top3 + 4})'),
                  ('G', f'=SUM(G{top3 + 1}:G{top3 + 4})'), ('H', f'=IF(F{x}=0,"",G{x}/F{x})'), ('I', f'=IF(F{x}=0,"",1)'),
                  ('J', f'=J{top3 + 1}'), ('K', f'=K{top3 + 1}')):
        total(ws, x, c_, v, PCTZ if c_ in 'DEHI' else MONEYZ)
    top4 = x + 3
    section(ws, top4 - 1, f'④ 本年销售额最多的 {N_TOP} 个型号', 'A')
    hdrs(ws, top4, 'A', ['排名', '型号', '品名', '品类', '品牌', '本年销量', '本年销售额', '本年成本', '本年毛利', '毛利率', '月末库存'], height=24)
    for k in range(1, N_TOP + 1):
        x = top4 + k
        helper(ws, x, 'AW', f'=IFERROR(MATCH(LARGE(spd_rk,{k}),spd_rk,0),0)', INT)
        ix = f'$AW{x}'
        vals = [str(k), f'INDEX(spm_code,{ix})', f'INDEX(spm_name,{ix})', f'INDEX(spm_cat,{ix})', f'INDEX(spm_brand,{ix})',
                f'INDEX(spd_yq,{ix})', f'INDEX(spd_yrev,{ix})', f'INDEX(spd_yv,{ix})', f'INDEX(spd_yrev,{ix})-INDEX(spd_yv,{ix})',
                f'IF(INDEX(spd_yrev,{ix})=0,"",(INDEX(spd_yrev,{ix})-INDEX(spd_yv,{ix}))/INDEX(spd_yrev,{ix}))', f'INDEX(spd_qe,{ix})']
        fm = [INT, GEN, GEN, GEN, GEN, NUMZ, MONEYZ, MONEYZ, MONEYZ, PCTZ, NUMZ]
        for j, (v, f_) in enumerate(zip(vals, fm)):
            cell = ws.cell(x, j + 1, f'=IF({ix}=0,"",{v})')
            cell.font = F_PLAIN
            cell.number_format = f_
    lined(ws, f'A{top4 + 1}:K{top4 + N_TOP}', f'$AW{top4 + 1}>0')
    ws.column_dimensions['AW'].hidden = True
    ROWS['xf'] = {'pc_first': f1, 'top4': top4}
    widths(ws, {'A': 22, 'B': 12, 'C': 14, 'D': 13, 'E': 13, 'F': 12, 'G': 13, 'H': 12, 'I': 14, 'J': 13, 'K': 13, 'L': 9, 'M': 9})
    ws.freeze_panes = 'B5'
    setup_print(ws)


# ───────────────────────────── 费用分析
def sheet_fy(ws, r):
    ws.sheet_properties.tabColor = TAB_PURPLE
    page_title(ws, '=IF(报_店名="","",报_店名&"  ")&"费用分析"', 'Q',
               '① 每个费用类别（收支类别的类型＝费用）每个月的金额，本年累计（1 月到选的月）、本月、占本年营业收入的比例；固定资产折旧另一行。'
               '② 按利润表项目。③ 每个月的营业收入、期间费用、费用率。费用按资金台帐付钱的日期算。', 40)
    put(ws, 'A3', period_text(), font=F_TOTAL)
    ws.merge_cells('A3:Q3')
    # 隐藏的计算块：每个收支类别一行，1～12 月
    H0 = 'AA'
    hc = {k: CL(CI(H0) + i) for i, k in enumerate(['ok', 'it'] + [f'm{k}' for k in range(1, 13)] + ['y', 'fl', 'fc'])}
    for k, c_ in hc.items():
        head(ws, 5, c_, k, helper=True)
    for k in range(1, 13):
        helper(ws, 4, hc[f'm{k}'], k, INT)
    mrow = f"'{ws.title}'!${hc['m1']}$4:${hc['m12']}$4"
    for kk in range(1, N_CAT + 1):
        x = 5 + kk
        c = lambda k: f'{hc[k]}{x}'
        helper(ws, x, hc['ok'], f'=IF(AND(INDEX(ctm_ok,{kk})=1,INDEX(ctm_ct,{kk})={CT["费用"]}),1,0)', INT)
        helper(ws, x, hc['it'], f'=INDEX(ctm_it,{kk})', INT)
        for m_ in range(1, 13):
            helper(ws, x, hc[f'm{m_}'], (f'=IF({c("ok")}=1,-SUMIFS(zjm_net,zjm_cls,{CT["费用"]},zjm_cti,{kk},'
                                         f'{btw("zjm_du", f"INDEX(md_st,{m_})", f"INDEX(md_en,{m_})")}),0)'), MONEY)
        helper(ws, x, hc['y'], f'=SUMIF({mrow},"<="&首_月,{hc["m1"]}{x}:{hc["m12"]}{x})', MONEY)
        nzs = ','.join(f'ABS({c(f"m{m_}")})>0.005' for m_ in range(1, 13))
        helper(ws, x, hc['fl'], f'=IF(AND({c("ok")}=1,OR({nzs})),1,0)', INT)
        helper(ws, x, hc['fc'], f'={c("fl")}' if kk == 1 else f'={hc["fc"]}{x - 1}+{c("fl")}', INT)
    for c_ in hc.values():
        ws.column_dimensions[c_].hidden = True
    rng_ = lambda k: f"'{ws.title}'!${hc[k]}$6:${hc[k]}${5 + N_CAT}"
    yinc = 'SUMIFS(md_inc,md_mo,"<="&首_月)'
    section(ws, 5, '① 费用类别（每个月）', 'A')
    cols = [('A', '费用类别', lambda i: f'INDEX(ctm_name,{i})', GEN),
            ('B', '利润表项目', lambda i: f'CHOOSE(MAX(1,INDEX({rng_("it")},{i})),' + ','.join(f'"{t}"' for t in ITEMS) + ')', GEN)]
    for m_ in range(1, 13):
        cols.append((CL(2 + m_), f'{m_}月', (lambda mm: (lambda i: f'INDEX({rng_(f"m{mm}")},{i})'))(m_), MONEYZ))
    cols += [('O', '本年累计', lambda i: f'INDEX({rng_("y")},{i})', MONEYZ),
             ('P', '本月', lambda i: 'CHOOSE(首_月,' + ','.join(f'INDEX({rng_(f"m{mm}")},{i})' for mm in range(1, 13)) + ')', MONEYZ),
             ('Q', '占本年收入', lambda i: f'IF({yinc}=0,"",INDEX({rng_("y")},{i})/{yinc})', PCTZ)]
    top = 6
    tot = {'A': '合计（含折旧）', **{CL(2 + m_): f'=SUM({rng_(f"m{m_}")})+INDEX(md_dep,{m_})' for m_ in range(1, 13)},
           'O': f'=SUM({rng_("y")})+SUMIFS(md_dep,md_mo,"<="&首_月)', 'P': '=CHOOSE(首_月,' + ','.join(f'{CL(2 + mm)}{top + 1}' for mm in range(1, 13)) + ')',
           'Q': f'=IF({yinc}=0,"",O{top + 1}/{yinc})'}
    first, last = listing(ws, top, N_CAT, rng_('fc'), cols, total=tot, height=24)
    x = last + 1
    plain(ws, x, 'A', '固定资产折旧').font = F_NOTE
    plain(ws, x, 'B', '管理费用').font = F_NOTE
    for m_ in range(1, 13):
        plain(ws, x, CL(2 + m_), f'=INDEX(md_dep,{m_})', MONEYZ)
    plain(ws, x, 'O', '=SUMIFS(md_dep,md_mo,"<="&首_月)', MONEYZ)
    plain(ws, x, 'P', '=INDEX(md_dep,首_月)', MONEYZ)
    plain(ws, x, 'Q', f'=IF({yinc}=0,"",O{x}/{yinc})', PCTZ)
    top2 = x + 3
    section(ws, top2 - 1, '② 按利润表项目', 'A')
    hdrs(ws, top2, 'A', ['项目', ''] + [f'{m_}月' for m_ in range(1, 13)] + ['本年累计', '本月', '占本年收入'], height=24)
    items = [('销售费用', 'sell'), ('管理费用（含折旧）', 'adm'), ('财务费用（减利息收入）', 'fin'), ('税金及附加', 'tax')]
    for i, (lab, k) in enumerate(items):
        xx = top2 + 1 + i
        plain(ws, xx, 'A', lab)
        for m_ in range(1, 13):
            plain(ws, xx, CL(2 + m_), f'=INDEX(md_{k},{m_})', MONEYZ)
        plain(ws, xx, 'O', f'=SUMIFS(md_{k},md_mo,"<="&首_月)', MONEYZ)
        plain(ws, xx, 'P', f'=INDEX(md_{k},首_月)', MONEYZ)
        plain(ws, xx, 'Q', f'=IF({yinc}=0,"",O{xx}/{yinc})', PCTZ)
    xx = top2 + 1 + len(items)
    total(ws, xx, 'A', '合计')
    total(ws, xx, 'B', '')
    for c_ in [CL(2 + m_) for m_ in range(1, 13)] + ['O', 'P']:
        total(ws, xx, c_, f'=SUM({c_}{top2 + 1}:{c_}{xx - 1})', MONEYZ)
    total(ws, xx, 'Q', f'=IF({yinc}=0,"",O{xx}/{yinc})', PCTZ)
    ROWS['fy_item'] = (top2 + 1, xx)
    top3 = xx + 3
    section(ws, top3 - 1, '③ 费用率（每个月）', 'A')
    hdrs(ws, top3, 'A', ['项目', ''] + [f'{m_}月' for m_ in range(1, 13)] + ['本年累计', '本月', ''], height=24)
    for i, (lab, f_, fmt) in enumerate([('营业收入', lambda m_: f'INDEX(md_inc,{m_})', MONEYZ),
                                        ('销售、管理、财务费用', lambda m_: f'INDEX(md_sell,{m_})+INDEX(md_adm,{m_})+INDEX(md_fin,{m_})', MONEYZ),
                                        ('费用率', None, PCTZ)]):
        xr = top3 + 1 + i
        plain(ws, xr, 'A', lab)
        for m_ in range(1, 13):
            c_ = CL(2 + m_)
            v = f'=IF({c_}{top3 + 1}=0,"",{c_}{top3 + 2}/{c_}{top3 + 1})' if f_ is None else '=' + f_(m_)
            plain(ws, xr, c_, v, fmt)
        if f_ is None:
            plain(ws, xr, 'O', f'=IF(O{top3 + 1}=0,"",O{top3 + 2}/O{top3 + 1})', PCTZ)
            plain(ws, xr, 'P', f'=IF(P{top3 + 1}=0,"",P{top3 + 2}/P{top3 + 1})', PCTZ)
        else:
            plain(ws, xr, 'O', f'=SUMPRODUCT((COLUMN(C{xr}:N{xr})-2<=首_月)*C{xr}:N{xr})', MONEYZ)
            plain(ws, xr, 'P', f'=INDEX(C{xr}:N{xr},首_月)', MONEYZ)
    widths(ws, {'A': 22, 'B': 11, **{CL(2 + m_): 11 for m_ in range(1, 13)}, 'O': 13, 'P': 12, 'Q': 10})
    ws.freeze_panes = 'C5'
    setup_print(ws)


# ───────────────────────────── 经营分析
def sheet_jy(ws, r):
    ws.sheet_properties.tabColor = TAB_PURPLE
    page_title(ws, '=IF(报_店名="","",报_店名&"  ")&"经营分析"', 'H',
               '① 主要指标：本月、本年累计（1 月到选的月）。库存周转天数＝月末存货÷营业成本×天数（本月按当月天数、本年按到月末的天数）。'
               '② 每个月的营业收入、毛利、期间费用、净利润（下面的图表就是这张表画的）。③ 图表：每月收入毛利利润、本年费用结构、本年品类销售额。', 44)
    put(ws, 'A3', period_text(), font=F_TOTAL)
    ws.merge_cells('A3:H3')
    section(ws, 5, '① 主要指标', 'A')
    hdrs(ws, 6, 'A', ['指标', '本月', '本年累计', '说明'], height=22)
    m = lambda k: md_v(k, 'm')
    y = lambda k: md_v(k, 'y')
    fee = lambda f: f'({md_v("sell", f)}+{md_v("adm", f)}+{md_v("fin", f)})'
    whole = lambda a_: f'SUMIFS(xsm_a,xsm_ok,1,xsm_gf,0,xsm_kc,2,{btw("xsm_du", a_, "首_月末")})'
    days_m = 'DAY(首_月末)'
    days_y = '(首_月末-MAX(首_年初,首_开账)+1)'
    rows = [('营业收入', f'={m("inc")}', f'={y("inc")}', MONEYZ, ''),
            ('毛利', f'={m("gp")}', f'={y("gp")}', MONEYZ, ''),
            ('毛利率', '=IF(B7=0,"",B8/B7)', '=IF(C7=0,"",C8/C7)', PCTZ, '毛利÷营业收入'),
            ('期间费用（销售、管理、财务）', f'={fee("m")}', f'={fee("y")}', MONEYZ, ''),
            ('费用率', '=IF(B7=0,"",B10/B7)', '=IF(C7=0,"",C10/C7)', PCTZ, '期间费用÷营业收入'),
            ('净利润', f'={m("np")}', f'={y("np")}', MONEYZ, ''),
            ('净利率', '=IF(B7=0,"",B12/B7)', '=IF(C7=0,"",C12/C7)', PCTZ, '净利润÷营业收入'),
            ('国补订单占比', f'=IF({m("rev")}=0,"",{m("gbs")}/{m("rev")})', f'=IF({y("rev")}=0,"",{y("gbs")}/{y("rev")})', PCTZ,
             '国补订单销售额÷商品销售收入'),
            ('批发占比', f'=IF({m("rev")}=0,"",{whole("首_月初")}/{m("rev")})', f'=IF({y("rev")}=0,"",{whole("首_年初")}/{y("rev")})', PCTZ,
             '批发客户（不含国补）÷商品销售收入'),
            ('进货金额', f'={m("pur")}', f'={y("pur")}', MONEYZ, ''),
            ('月末存货', f'={inv_at("首_月末")}', f'={inv_at("首_月末")}', MONEYZ, '移动加权平均'),
            ('库存周转天数', f'=IF({m("cost")}<=0,"",B17/{m("cost")}*{days_m})', f'=IF({y("cost")}<=0,"",C17/{y("cost")}*{days_y})',
             '0.0;[Red]-0.0;"-"', '月末存货÷营业成本×天数（越少越好）'),
            ('应收账款＋国补补贴（月末）', '=SUM(wc_arp_e)+SUM(wc_gbp_e)', '=SUM(wc_arp_e)+SUM(wc_gbp_e)', MONEYZ, ''),
            ('应付账款（月末）', '=SUM(ws_apos_e)', '=SUM(ws_apos_e)', MONEYZ, ''),
            ('货币资金（月末）', '=SUM(wa_cash_e)', '=SUM(wa_cash_e)', MONEYZ, '')]
    for i, (lab, fm_, fy_, fmt, txt) in enumerate(rows):
        x = 7 + i
        plain(ws, x, 'A', lab)
        plain(ws, x, 'B', fm_, fmt)
        plain(ws, x, 'C', fy_, fmt)
        plain(ws, x, 'D', txt).font = F_NOTE
        ws.merge_cells(f'D{x}:H{x}')
    top = 7 + len(rows) + 2
    section(ws, top - 1, '② 每个月', 'A')
    hdrs(ws, top, 'A', ['月份', '营业收入', '毛利', '期间费用', '净利润', '毛利率', '国补订单销售额', '进货金额'], height=24)
    for m_ in range(1, 13):
        x = top + m_
        plain(ws, x, 'A', f'{m_}月')
        plain(ws, x, 'B', f'=INDEX(md_inc,{m_})', MONEYZ)
        plain(ws, x, 'C', f'=INDEX(md_gp,{m_})', MONEYZ)
        plain(ws, x, 'D', f'=INDEX(md_sell,{m_})+INDEX(md_adm,{m_})+INDEX(md_fin,{m_})', MONEYZ)
        plain(ws, x, 'E', f'=INDEX(md_np,{m_})', MONEYZ)
        plain(ws, x, 'F', f'=IF(B{x}=0,"",C{x}/B{x})', PCTZ)
        plain(ws, x, 'G', f'=INDEX(md_gbs,{m_})', MONEYZ)
        plain(ws, x, 'H', f'=INDEX(md_pur,{m_})', MONEYZ)
    # 费用结构（本年）
    ft = top + 15
    section(ws, ft - 1, '本年费用结构（图表用）', 'A')
    for i, (lab, k) in enumerate([('销售费用', 'sell'), ('管理费用', 'adm'), ('财务费用', 'fin'), ('税金及附加', 'tax')]):
        plain(ws, ft + i, 'A', lab)
        plain(ws, ft + i, 'B', f'=MAX(0,SUMIFS(md_{k},md_mo,"<="&首_月))', MONEYZ)
    # 图表
    ch = BarChart()
    ch.type = 'col'
    ch.title = '每月营业收入、毛利、净利润'
    ch.y_axis.title = '元'
    data = Reference(ws, min_col=2, max_col=3, min_row=top, max_row=top + 12)
    ch.add_data(data, titles_from_data=True)
    d2 = Reference(ws, min_col=5, max_col=5, min_row=top, max_row=top + 12)
    ch.add_data(d2, titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=top + 1, max_row=top + 12))
    ch.height, ch.width = 8, 18
    ws.add_chart(ch, 'J5')
    pie = PieChart()
    pie.title = '本年费用结构'
    pie.add_data(Reference(ws, min_col=2, min_row=ft, max_row=ft + 3))
    pie.set_categories(Reference(ws, min_col=1, min_row=ft, max_row=ft + 3))
    pie.height, pie.width = 8, 12
    ws.add_chart(pie, 'J23')
    xf = ROWS['xf']
    bar = BarChart()
    bar.type = 'bar'
    bar.title = '本年各品类销售额（前 12 个）'
    xs_ws = ws.parent[XF]
    bar.add_data(Reference(xs_ws, min_col=9, min_row=xf['pc_first'], max_row=xf['pc_first'] + 11))
    bar.set_categories(Reference(xs_ws, min_col=1, min_row=xf['pc_first'], max_row=xf['pc_first'] + 11))
    bar.legend = None
    bar.height, bar.width = 11, 12                    # 12 个品类的名字都要放得下
    ws.add_chart(bar, 'J41')
    widths(ws, {'A': 26, 'B': 14, 'C': 14, 'D': 13, 'E': 13, 'F': 9, 'G': 14, 'H': 13})
    ws.freeze_panes = 'A5'
    setup_print(ws, landscape=False)


# ───────────────────────────── 对账单（客户、供应商）
DZH = 5                                   # 表头
DZR0 = 6                                  # 第一笔
DZ_TAIL = 6                               # 本期合计、期末、大写、空行、签章、日期


def sheet_stmt(ws, r, kind):
    kh = kind == 'kh'
    pre = '对客' if kh else '对供'
    ws.sheet_properties.tabColor = TAB_GREEN
    if kh:
        heads_ = ['日期', '单据编号', '摘要', '型号', '品名', '数量', '单价', '售价金额', '国补补贴', '本单应收', '收款／减少', '余额', '备注']
        cols = list('ABCDEFGHIJKLM')
    else:
        heads_ = ['日期', '单据编号', '摘要', '型号', '品名', '数量', '单价', '金额（应付）', '付款／减少', '余额', '备注']
        cols = list('ABCDEFGHIJK')
    last = cols[-1]
    widths(ws, dict(zip(cols, ([11, 17, 16, 18, 14, 7, 10, 12, 11, 12, 12, 13, 18] if kh else [11, 17, 16, 18, 14, 7, 10, 13, 12, 13, 20]))))
    widths(ws, {'N': 2, 'O': 10, 'P': 22, 'Q': 36})
    ws.merge_cells(f'A1:{last}1')
    t = ws['A1']
    t.value = '=IF(报_店名="","",报_店名&"  ")&"' + ('客户对账单' if kh else '供应商对账单') + '"'
    t.font, t.alignment = Font(name=FONT, size=16, bold=True), Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    half = cols[len(cols) // 2 - 1]
    nxt = cols[len(cols) // 2]
    for rg, f in ((f'A2:{half}2', f'="{"客户" if kh else "供应商"}："&{pre}_名&IF({pre}_序=0,"（不在表里：列的是所有不在表里的）","")'),
                  (f'{nxt}2:{last}2', f'=IF({pre}_序>0,"电话："&{pre}_电话,"")'),
                  (f'A3:{half}3', f'="对账期间："&TEXT({pre}_起,"yyyy-mm-dd")&" 至 "&TEXT({pre}_止,"yyyy-mm-dd")'),
                  (f'{nxt}3:{last}3', f'="期初：" & TEXT({pre}_期初,"#,##0.00")&"    本期增加："&TEXT({pre}_增,"#,##0.00")&"    本期减少："&TEXT({pre}_减,"#,##0.00")')):
        ws.merge_cells(rg)
        cell = ws[rg.split(':')[0]]
        cell.value, cell.font, cell.alignment = f, F_PLAIN, Alignment(horizontal='left', vertical='center', shrink_to_fit=True)
    for rr in (2, 3):
        ws.row_dimensions[rr].height = 20
    for c_, h in zip(cols, heads_):
        head(ws, DZH, c_, h)
    ws.row_dimensions[DZH].height = 24
    hid = ['S', 'T', 'U', 'V', 'W']           # k, seg, key, part, bal
    for c_, h in zip(hid, ['k', 'seg', 'key', 'part', 'bal']):
        head(ws, DZH, c_, h, helper=True)
    put(ws, 'O2', '选择（黄格）', font=F_SECTION)
    for ref, lab in (('O3', '客户' if kh else '供应商'), ('O4', '起始日期'), ('O5', '截止日期')):
        label(ws, ref, lab)
    sel(ws, 'P3')
    sel(ws, 'P4', DATE)
    sel(ws, 'P5', DATE)
    dv_list(ws, '=报_客户下拉' if kh else '=报_供应商下拉', 'P3')
    for d_ in ws.data_validations.dataValidation:
        d_.errorStyle = 'warning'
        d_.error = '不在表里（照样可以选）'
    who = '客户' if kh else '供应商'
    for i, txt in enumerate([f'{who}空着＝【往来款报表】第一个有往来的；日期空着＝首页那个月。',
                             '按日期排，同一天先货、再钱、再调整；余额＝上一行＋增加－减少。' + ('国补补贴记在「国补补贴」，选它就是政府的对账单。' if kh else ''),
                             f'最多列 {N_DZ:,} 笔（只印到签字那一行）。']):
        cc = ws[f'Q{3 + i}']
        cc.value, cc.font, cc.alignment = txt, F_NOTE, A_WRAP
        ws.row_dimensions[3 + i].height = max(ws.row_dimensions[3 + i].height or 15, 30)
    put(ws, 'O7', f'="共 "&{pre}_数&" 笔"&IF({pre}_数>{N_DZ},"（只列前 {N_DZ:,} 笔，缩短日期再印）","")', font=F_WARN)
    nlist = f'MIN({pre}_数,{N_DZ})'
    keyn = 'dz_kh' if kh else 'dz_gy'
    for kk in range(1, N_DZ + DZ_TAIL + 1):
        x = DZR0 + kk - 1
        K, P, Q, U, V = (f'${c_}{x}' for c_ in hid)
        helper(ws, x, 'S', kk, INT)
        helper(ws, x, 'T', f'=IF({pre}_有=0,0,IF({K}<={nlist},1,IF({K}={nlist}+1,2,IF({K}={nlist}+2,3,IF({K}={nlist}+3,4,'
                           f'IF({K}={nlist}+4,5,IF({K}={nlist}+5,6,IF({K}={nlist}+6,7,0))))))))', INT)
        helper(ws, x, 'U', f'=IF({P}=1,SMALL({keyn},{K}),0)', '0')
        helper(ws, x, 'V', f'=IF({Q}>0,{Q}-INT({Q}/{KEY_S})*{KEY_S},0)', INT)
        ii = f'MAX(1,{U})'
        jj = f'MAX(1,{U}-{DZ_ZJ})'
        ww = f'MAX(1,{U}-{DZ_WT})'
        isz = f'AND({U}>={DZ_ZJ},{U}<{DZ_WT})'
        isw = f'({U}>={DZ_WT})'
        if kh:
            amt = f'(IF(INDEX(xsm_ci,{ii})={pre}_序,INDEX(xsm_ar,{ii}),0)+IF({pre}_序=报_国补序,INDEX(xsm_sb,{ii}),0))'
            dec = f'IF({isz},INDEX(zjm_net,{jj}),IF({isw},INDEX(wtm_a,{ww}),0))'
            inc_ = f'IF(OR({isz},{isw}),0,{amt})'
        else:
            dec = f'IF({isz},-INDEX(zjm_net,{jj}),IF({isw},INDEX(wtm_a,{ww}),0))'
            inc_ = f'IF(OR({isz},{isw}),0,INDEX(jhm_a,{ii}))'
        prev = f'{pre}_期初' if kk == 1 else f'$W{x - 1}'
        helper(ws, x, 'W', f'=IF({P}=1,{prev}+{inc_}-{dec},{prev})', MONEY)
        E_ = '""'
        src = 'xs' if kh else 'jh'
        mm = 'xsm' if kh else 'jhm'
        G = lambda k_: f'INDEX({getattr(r, src)(k_)},{ii})'
        acc_name = f'INDEX(acm_name,MAX(1,INDEX(zjm_ai,{jj})))'
        if kh:
            memo_goods = f'CHOOSE(MAX(1,INDEX(xsm_tc,{ii})),{XS_T})&IF(INDEX(xsm_sb,{ii})<>0,"（国补）","")'
            memo_pay = f'IF(INDEX(zjm_net,{jj})>=0,"收款","退款")&"（"&{acc_name}&"）"'
        else:
            memo_goods = f'CHOOSE(MAX(1,INDEX(jhm_tc,{ii})),{JH_T})'
            memo_pay = f'IF(INDEX(zjm_net,{jj})<=0,"付款","退回")&"（"&{acc_name}&"）"'
        memo_wt = f'CHOOSE(MAX(1,INDEX(wtm_tc,{ww})),{WT_T})'
        sel3 = lambda a_, b_, c3: f'IF({isz},{b_},IF({isw},{c3},{a_}))'
        line = {
            'date': sel3(f'INDEX({mm}_du,{ii})', f'INDEX(zjm_du,{jj})', f'INDEX(wtm_du,{ww})'),
            'no': sel3(f'{G("bn")}&""', '""', '""'),
            'memo': sel3(memo_goods, memo_pay, memo_wt),
            'code': sel3(f'{G("code")}&""', '""', '""'),
            'name': sel3(f'{G("name")}&""', '""', '""'),
            'qty': sel3(f'IF(INDEX({mm}_q,{ii})=0,"",INDEX({mm}_q,{ii}))', '""', '""'),
            'price': sel3(f'IF(ISNUMBER({G("price")}),{G("price")},"")', '""', '""'),
            'note': sel3(f'{G("note")}&""', f'TRIM(INDEX({r.zj("memo")},{jj})&" "&INDEX({r.zj("note")},{jj}))',
                         f'INDEX({r.wt("note")},{ww})&""'),
        }
        if kh:
            line.update({'a': sel3(f'INDEX(xsm_a,{ii})', '""', '""'),
                         'sb': sel3(f'IF(INDEX(xsm_sb,{ii})=0,"",INDEX(xsm_sb,{ii}))', '""', '""'),
                         'inc': sel3(amt, '""', '""'), 'dec': sel3('""', f'INDEX(zjm_net,{jj})', f'INDEX(wtm_a,{ww})')})
            order = ['date', 'no', 'memo', 'code', 'name', 'qty', 'price', 'a', 'sb', 'inc', 'dec', 'bal', 'note']
            totals = {'inc': f'{pre}_增', 'dec': f'{pre}_减'}
        else:
            line.update({'inc': sel3(f'INDEX(jhm_a,{ii})', '""', '""'), 'dec': sel3('""', f'-INDEX(zjm_net,{jj})', f'INDEX(wtm_a,{ww})')})
            order = ['date', 'no', 'memo', 'code', 'name', 'qty', 'price', 'inc', 'dec', 'bal', 'note']
            totals = {'inc': f'{pre}_增', 'dec': f'{pre}_减'}
        line['bal'] = V
        fm = dict(date=DATE, no=GEN, memo=GEN, code=GEN, name=GEN, qty=NUM, price=PRICE, a=MONEY, sb=MONEY, inc=MONEY, dec=MONEY,
                  bal=MONEY, note=GEN)
        for c_, k in zip(cols, order):
            seg2 = totals.get(k, E_)
            seg3 = f'{pre}_期末' if k == 'bal' else E_
            seg4 = f'{pre}_大写' if k == 'no' else E_
            if k == 'date':
                vals = [E_, line[k], '"本期合计"', '"期末余额"', '"大写"', E_, E_, E_]
            else:
                vals = [E_, line[k], seg2, seg3, seg4, E_, E_, E_]
            if k == 'no':
                vals[6] = '"我方（盖章）："'
                vals[7] = '"日期："'
            if k == 'inc':
                vals[6] = f'"{who}确认："'
                vals[7] = '"日期："'
            cell = ws[f'{c_}{x}']
            cell.value = f'=CHOOSE({P}+1,' + ','.join(vals) + ')'
            cell.number_format = fm[k]
            cell.font = F_PLAIN
            cell.alignment = Alignment(vertical='center', shrink_to_fit=k in ('no', 'name', 'note', 'memo'))
    rng_ = f'A{DZR0}:{last}{DZR0 + N_DZ + DZ_TAIL - 1}'
    Pa = f'$T{DZR0}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({Pa}=2,{Pa}=3)'], border=BORDER, fill=fill('FFFCE4D6'),
                                                    font=Font(name=FONT, bold=True)))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{Pa}=1'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{Pa}=4'], font=Font(name=FONT, bold=True)))
    for c_ in hid:
        ws.column_dimensions[c_].hidden = True
    ws.freeze_panes = f'A{DZR0}'
    helper(ws, 1, 'X', f'=IF({pre}_有=0,{DZH},{DZR0 - 1}+{nlist}+{DZ_TAIL})', INT)
    ws.column_dimensions['X'].hidden = True
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${DZR0 + N_DZ + DZ_TAIL - 1},'{ws.title}'!$X$1)"
    ws.print_title_rows = f'{DZH}:{DZH}'
    setup_print(ws)
    ws.sheet_view.showGridLines = False
    # 选择、期初期末
    if kh:
        first_idx = 'IFERROR(MATCH(1,wc_fl,0),0)'
        to_num = lambda i: f'IF({i}={N_CUS},0,{i})'
        default_name = f'IF({first_idx}=0,"",IF({first_idx}={N_CUS},"",INDEX(khm_name,{first_idx})))'
        ar = lambda x: ar_at(f'{pre}_序', x)
        bal_at = ar
        phone = f'IF({pre}_序>0,INDEX({r.kh("phone")},{pre}_序)&"","")'
        found = 'khm_name'
        okn = 'khm_ok'
    else:
        first_idx = 'IFERROR(MATCH(1,ws_fl,0),0)'
        default_name = f'IF({first_idx}=0,"",IF({first_idx}={N_SUP},"",INDEX(gym_name,{first_idx})))'
        bal_at = lambda x: ap_at(f'{pre}_序', x)
        phone = f'IF({pre}_序>0,INDEX({r.gy("phone")},{pre}_序)&"","")'
        found = 'gym_name'
        okn = 'gym_ok'
    pos = f'IFERROR(MATCH({esc(f"{pre}_名")},{found},0),0)'
    cnt = f'COUNT({keyn})'
    items = [(f'{pre}_名', f'=IF(TRIM(P3&"")<>"",TRIM(P3&""),{default_name})', GEN),
             (f'{pre}_序', f'=IF({pre}_名="",0,IF({pos}=0,0,IF(INDEX({okn},{pos})=1,{pos},0)))', INT),
             (f'{pre}_有', f'=IF(OR({pre}_名<>"",{cnt}>0),1,0)', INT),
             (f'{pre}_起', '=IF(ISNUMBER(P4),INT(P4),首_月初)', DATE),
             (f'{pre}_止', f'=IF(ISNUMBER(P5),INT(P5),MAX({pre}_起,首_月末))', DATE),
             (f'{pre}_期初', f'={bal_at(f"({pre}_起-1)")}', MONEY),
             (f'{pre}_期末', f'={bal_at(f"{pre}_止")}', MONEY),
             (f'{pre}_数', f'={cnt}', INT),
             (f'{pre}_电话', f'={phone}', GEN)]
    hidden_names(ws, items, 'Z', 'AA')
    per = lambda col: btw(col, f'{pre}_起', f'{pre}_止')
    if kh:
        inc_f = (f'=SUMIFS(xsm_ar,xsm_ci,{pre}_序,xsm_ok,1,{per("xsm_du")})'
                 f'+IF({pre}_序=报_国补序,SUMIFS(xsm_sb,xsm_ok,1,{per("xsm_du")}),0)')
        dec_f = (f'=SUMIFS(zjm_net,zjm_cls,{CT["收货款"]},zjm_ci,{pre}_序,{per("zjm_du")})'
                 f'+SUMIFS(wtm_a,wtm_ok,1,wtm_ci,{pre}_序,wtm_tc,">=3",{per("wtm_du")})')
    else:
        inc_f = f'=SUMIFS(jhm_a,jhm_si,{pre}_序,jhm_ok,1,{per("jhm_du")})'
        dec_f = (f'=-SUMIFS(zjm_net,zjm_cls,{CT["付货款"]},zjm_si,{pre}_序,{per("zjm_du")})'
                 f'+SUMIFS(wtm_a,wtm_ok,1,wtm_si,{pre}_序,wtm_tc,"<=2",{per("wtm_du")})')
    helper(ws, 12, 'Z', f'{pre}_增')
    helper(ws, 12, 'AA', inc_f, MONEY)
    nm(f'{pre}_增', f"'{ws.title}'!$AA$12")
    helper(ws, 13, 'Z', f'{pre}_减')
    helper(ws, 13, 'AA', dec_f, MONEY)
    nm(f'{pre}_减', f"'{ws.title}'!$AA$13")
    helper(ws, 14, 'Z', f'{pre}_大写')
    helper(ws, 14, 'AA', f'={cn_upper(f"{pre}_期末")}', GEN)
    nm(f'{pre}_大写', f"'{ws.title}'!$AA$14")


# ───────────────────────────── 使用说明
def sheet_sm(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '使用说明', 'B')
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 120
    r = 3
    for kind, text in guide98.REPORT_GUIDE:
        cell = ws.cell(r, 2, text)
        if kind == 'h':
            cell.font = F_SECTION
            ws.row_dimensions[r].height = 22
        else:
            cell.font = F_PLAIN
            cell.alignment = A_WRAP
            ws.row_dimensions[r].height = max(18, 16 * (1 + len(text) // 62))
        r += 1


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    r = R(ext)
    for s in REPORT_SHEETS:
        wb.create_sheet(s)
    build_ledgers(wb, r)
    sheet_home(wb[HOME], r)
    sheet_lr(wb[LR], r)
    sheet_zc(wb[ZC], r)
    sheet_zjb(wb[ZJB], r)
    sheet_wl(wb[WL], r)
    sheet_jxc(wb[JXC], r)
    sheet_xf(wb[XF], r)
    sheet_fy(wb[FY], r)
    sheet_jy(wb[JY], r)
    sheet_stmt(wb[DKH], r, 'kh')
    sheet_stmt(wb[DGY], r, 'gy')
    sheet_sm(wb[SM])
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    wb.active = wb.sheetnames.index(HOME)
    return wb
