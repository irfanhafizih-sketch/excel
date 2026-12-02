"""A098 报表本（一）：首页、利润表、资产负债表、资金报表、往来款报表，和列清单的共用写法。
数都从隐藏的底稿算（月度底稿、往来底稿、商品底稿、资产底稿）；清单用底稿的累计计数＋MATCH 一行一行列出来（没有的行空着、不画框线）。"""
from openpyxl.styles import Alignment, Border, Font
from openpyxl.formatting.rule import FormulaRule
from rbase98 import *
from ledger98 import *

CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
RIGHT = Alignment(horizontal='right', vertical='center')
LEFT = Alignment(horizontal='left', vertical='center')
IDX = 'AZ'                                # 清单：隐藏的「第几个」栏


def hdrs(ws, row, start, texts, height=32):
    for i, t in enumerate(texts):
        head(ws, row, CI(start) + i, t)
    ws.row_dimensions[row].height = height


def put(ws, ref, value, fmt=None, font=None, align=None):
    c = ws[ref]
    c.value = value
    if fmt:
        c.number_format = fmt
    c.font = font or F_PLAIN
    if align:
        c.alignment = align
    return c


def page_title(ws, text, last, note_text=None, note_h=40):
    sheet_title(ws, text, last)
    if note_text:
        note(ws, note_text, last, height=note_h)


def period_text():
    return '="期间："&首_年&"年"&首_月&"月（月末 "&TEXT(首_月末,"yyyy-mm-dd")&"）"&IF(首_最后=0,"  还没有记帐","")'


def listing(ws, top, n, fc, cols, total=None, idxcol=IDX, height=30):
    """a list under the header row `top`: the k-th item is MATCH(k, fc, 0) (fc = the running count of the flags);
    cols = [(column letter, header, expr(i) → formula of that item, fmt)], total = {column letter: formula} (row top+1)"""
    for c_, h, _e, _f in cols:
        head(ws, top, c_, h)
    ws.row_dimensions[top].height = height
    first = top + 1
    if total is not None:
        for c_, h, _e, fmt in cols:
            v = total.get(c_, '')
            cell = total_cell = ws[f'{c_}{first}']
            cell.value = v
            cell.font, cell.fill, cell.border = F_TOTAL, FILL_TOTAL, BORDER
            if fmt:
                cell.number_format = fmt
        first += 1
    last_c = cols[-1][0]
    for k in range(1, n + 1):
        x = first + k - 1
        ix = f'${idxcol}{x}'
        helper(ws, x, idxcol, f'=IF({k}>MAX({fc}),0,MATCH({k},{fc},0))', INT)
        for c_, h, e, fmt in cols:
            cell = ws[f'{c_}{x}']
            cell.value = f'=IF({ix}=0,"",{e(ix)})'
            cell.font = F_PLAIN
            if fmt:
                cell.number_format = fmt
    rng_ = f'{cols[0][0]}{first}:{last_c}{first + n - 1}'
    lined(ws, rng_, f'${idxcol}{first}>0')
    ws.column_dimensions[idxcol].hidden = True
    return first, first + n - 1


# ───────────────────────────── 首页
def sheet_home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    widths(ws, {'A': 28, 'B': 16, 'C': 16, 'D': 16, 'E': 3, 'F': 26, 'G': 12, 'H': 10, 'I': 30})
    ws.merge_cells('A1:I1')
    t = ws['A1']
    t.value = '=IF(报_店名="","家电",报_店名)&"  财务报表"'
    t.font, t.fill, t.alignment = F_TITLE, FILL_TITLE, Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = 30
    note(ws, '数都从录入本（A098-1_录入本，放在同一个资料夹）读：打开时选「更新链接」。黄格选年、月（空着＝最后记帐的那个月），每张表都照这个月份。'
             '收入按含税售价（国补订单按全额，政府补的 15% 记在「国补补贴」的应收）；成本按移动加权平均。', 'I', height=40)
    label(ws, 'A4', '年')
    sel(ws, 'B4', '0')
    label(ws, 'C4', '月')
    sel(ws, 'D4', '0')
    dv_list(ws, ','.join(str(y) for y in range(2025, 2041)), 'B4')
    dv_list(ws, ','.join(str(mm) for mm in range(1, 13)), 'D4')
    put(ws, 'F4', '="现在看："&首_年&"年"&首_月&"月"&IF(首_最后>0,"（最后一笔 "&TEXT(首_最后,"yyyy-mm-dd")&"）","（还没有记帐）")',
        font=F_TOTAL)
    ws.merge_cells('F4:I4')
    section(ws, 6, '① 经营', 'A')
    hdrs(ws, 7, 'A', ['项目', '本月', '本年累计'], height=22)
    rows = [('营业收入', 'inc'), ('毛利', 'gp'), ('毛利率', None), ('销售、管理、财务费用', 'fee'), ('净利润', 'np'),
            ('国补订单销售额', 'gbs'), ('进货金额', 'pur')]
    for i, (lab, k) in enumerate(rows):
        rr = 8 + i
        plain(ws, rr, 'A', lab)
        for cl, f in (('B', 'm'), ('C', 'y')):
            if k is None:
                v = f'=IF({cl}8=0,"",{cl}9/{cl}8)'
                plain(ws, rr, cl, v, PCTZ)
                continue
            if k == 'fee':
                v = '+'.join(md_v(x, f) for x in ('sell', 'adm', 'fin'))
            else:
                v = md_v(k, f)
            cell = plain(ws, rr, cl, '=' + v, MONEYZ)
            if k in ('gp', 'np'):
                cell.font = F_TOTAL
    section(ws, 16, '② 月末（选的那个月最后一天）', 'A')
    items = [('货币资金（所有账户）', '=SUM(wa_cash_e)', ZJB), ('应收账款（客户欠的）', '=SUM(wc_arp_e)', WL),
             ('应收国补补贴（政府还没给的）', '=SUM(wc_gbp_e)', WL), ('存货（移动加权平均）', f'={inv_at("首_月末")}', JXC),
             ('应付账款（欠供应商的）', '=SUM(ws_apos_e)', WL), ('预收账款（客户先付的）', '=SUM(wc_arn_e)', WL)]
    for i, (lab, f, sh) in enumerate(items):
        plain(ws, 17 + i, 'A', lab)
        plain(ws, 17 + i, 'B', f, MONEYZ)
        jump(ws, 17 + i, 'C', f'→ {sh}', f"'{sh}'!A1")
    plain(ws, 23, 'A', '资产负债表核对（要是 0）')
    c = plain(ws, 23, 'B', '=报_核对', MONEYZ)
    cf_bad(ws, 'B23', 'ABS(B23)>0.005')
    jump(ws, 23, 'C', f'→ {ZC}', f"'{ZC}'!A1")
    section(ws, 6, '③ 库存（月末）', 'F')
    for i, (lab, code_) in enumerate([('缺货（月末是 0）', 2), ('低于预警', 1), ('负库存（先卖后进）', 3)]):
        plain(ws, 7 + i, 'F', lab)
        c = plain(ws, 7 + i, 'G', f'=COUNTIF(spd_st,{code_})', INT)
        c.font = F_WARN
    jump(ws, 10, 'F', f'→ {JXC}（状态栏筛选）', f"'{JXC}'!A1")
    section(ws, 12, '④ 录入本要改的（红字＝那一行不算；注意＝看一下）', 'F')
    chk = [('销货登记', '销货红字', '销货注意'), ('进货登记', '进货红字', '进货注意'), ('资金台帐', '资金红字', '资金注意'),
           ('库存调整', '调整红字', None), ('往来调整', '往来调整红字', None), ('商品资料', '商品红字', '商品注意'), ('客户', '客户红字', None),
           ('供应商', '供应商红字', None), ('固定资产', '资产红字', None), ('基础资料', '基础资料红字', None)]
    hdrs(ws, 13, 'F', ['录入本的表', '红字', '注意'], height=20)
    for i, (sh, red, warn) in enumerate(chk):
        rr = 14 + i
        plain(ws, rr, 'F', sh)
        plain(ws, rr, 'G', f'=N({r.helper(red)})', INT)
        plain(ws, rr, 'H', f'=N({r.helper(warn)})' if warn else '', INT)
    cf_bad(ws, f'G14:G{13 + len(chk)}', 'G14>0')
    cf_remind(ws, f'H14:H{13 + len(chk)}', 'N(H14)>0')
    put(ws, f'F{15 + len(chk)}', '="动账 "&动账数&" 笔"&IF(动账数>' + str(N_LS) + ',"（超过表格，后面的没算）","")', font=F_NOTE)
    section(ws, 26, '⑤ 各张表', 'A')
    links = [(LR, '本月、本年、每个月的利润'), (ZC, '月末、年初'), (ZJB, '每个账户的收支、余额'), (WL, '客户（含国补补贴）、供应商、往来款'),
             (JXC, '每个型号的进出、结存、门店和仓库'), (XF, '品类、品牌、国补、卖得最多的'), (FY, '每个月的费用'), (JY, '指标和图表'),
             (DKH, '可以打印'), (DGY, '可以打印'), (SM, '')]
    for i, (sh, txt) in enumerate(links):
        jump(ws, 27 + i, 'A', f'→ {sh}', f"'{sh}'!A1")
        put(ws, f'B{27 + i}', txt, font=F_NOTE)
    items = [('首_最后', f'=N({r.helper("最后记录日")})', DATE),
             ('首_开账', f'=N({r.helper("开账日")})', DATE),
             ('首_基准', '=IF(首_最后>0,首_最后,IF(首_开账>0,首_开账,TODAY()))', DATE),
             ('首_年', '=IF(ISNUMBER(B4),INT(B4),YEAR(首_基准))', INT),
             ('首_月', '=IF(ISNUMBER(D4),MAX(1,MIN(12,INT(D4))),MONTH(首_基准))', INT),
             ('首_月初', '=DATE(首_年,首_月,1)', DATE),
             ('首_月末', '=EOMONTH(首_月初,0)', DATE),
             ('首_月初前', '=首_月初-1', DATE),
             ('首_年初', '=DATE(首_年,1,1)', DATE),
             ('首_年初前', '=首_年初-1', DATE),
             ('首_年初点', '=MAX(首_年初前,首_开账-1)', DATE),
             ('首_计提止', '=EOMONTH(MAX(首_最后,首_开账),0)', DATE),
             ('报_店名', f'=TRIM({r.setting("shop")}&"")', GEN),
             ('报_制单', f'=TRIM({r.setting("maker")}&"")', GEN),
             ('报_国补序', f'=N({r.helper("国补单位序")})', INT),
             ('报_零售序', f'=N({r.helper("零售客户序")})', INT),
             ('报_账龄天数', f'=N({r.helper("账龄天数")})', INT)]
    hidden_names(ws, items, 'S', 'T')
    ws.freeze_panes = 'A5'
    setup_print(ws, landscape=False)


def md_v(k, f):
    """本月 (f='m') or 本年累计 (f='y') of a 月度底稿 column"""
    return f'INDEX(md_{k},首_月)' if f == 'm' else f'SUMIFS(md_{k},md_mo,"<="&首_月)'


# ───────────────────────────── 利润表
LR_ROWS = [  # (text, md column, kind)  kind: h 大项（粗体）, d 明细, i 说明（不加总）, p 毛利率
    ('一、营业收入', 'inc', 'h'), ('　商品销售收入', 'rev', 'd'), ('　减：销售折让', 'zr', 'd'), ('　其他业务收入', 'o7', 'd'),
    ('　（国补订单的销售额）', 'gbs', 'i'), ('　（其中国补补贴）', 'sub', 'i'),
    ('二、营业成本', 'cost', 'h'), ('　商品销售成本（移动加权平均）', 'cogs', 'd'), ('　盘亏、报损（盘盈为负）', 'adj', 'd'),
    ('　进货差价（没有库存时的补差价、只记金额的进货）', 'cx', 'd'), ('　减：厂家返利、价保', 'fl', 'd'),
    ('三、毛利', 'gp', 'h'), ('　毛利率', None, 'p'),
    ('　税金及附加', 'tax', 'd'), ('　销售费用', 'sell', 'd'), ('　管理费用（含折旧）', 'adm', 'd'), ('　　其中：固定资产折旧', 'dep', 'i'),
    ('　财务费用（减利息收入）', 'fin', 'd'),
    ('四、营业利润', 'op', 'h'), ('　加：营业外收入', 'nin', 'd'), ('　减：营业外支出', 'nout', 'd'),
    ('　　其中：坏账核销', 'bad', 'i'), ('　　　　　资产处置损失', 'fal', 'i'),
    ('五、利润总额', 'tot', 'h'), ('　减：所得税费用', 'itx', 'd'), ('六、净利润', 'np', 'h')]


def sheet_lr(ws, r):
    ws.sheet_properties.tabColor = TAB_BLUE
    page_title(ws, '=IF(报_店名="","",报_店名&"  ")&"利润表"', 'P',
               '本月、本年累计（1 月到选的月）和每个月。收入、成本按含税金额（内帐口径），税费按实际交的记「税金及附加」。'
               '营业成本＝卖出去的成本（移动加权平均）＋盘亏报损－盘盈＋进货差价－厂家返利价保。', 36)
    put(ws, 'A3', period_text(), font=F_TOTAL)
    ws.merge_cells('A3:P3')
    hdrs(ws, 4, 'A', ['项目', '行次', '本月', '本年累计'] + [f'{k}月' for k in range(1, 13)], height=24)
    for i, (txt, k, kind) in enumerate(LR_ROWS):
        x = 5 + i
        plain(ws, x, 'A', txt)
        plain(ws, x, 'B', i + 1, INT).alignment = CENTER
        for j, col_ in enumerate(['C', 'D'] + [CL(5 + m) for m in range(12)]):
            if kind == 'p':
                v = f'=IF({col_}{5}=0,"",{col_}{5 + 11}/{col_}{5})'
                cell = plain(ws, x, col_, v, PCTZ)
            else:
                if j == 0:
                    v = '=' + md_v(k, 'm')
                elif j == 1:
                    v = '=' + md_v(k, 'y')
                else:
                    v = f'=INDEX(md_{k},{j - 1})'
                cell = plain(ws, x, col_, v, MONEYZ)
            if kind == 'h':
                cell.font = F_TOTAL
                cell.fill = FILL_TOTAL
            elif kind == 'i':
                cell.font = F_NOTE
        if kind == 'h':
            ws[f'A{x}'].font = F_TOTAL
            ws[f'A{x}'].fill = FILL_TOTAL
        elif kind == 'i':
            ws[f'A{x}'].font = F_NOTE
    widths(ws, {'A': 40, 'B': 6, 'C': 14, 'D': 15, **{CL(5 + m): 13 for m in range(12)}})
    ws.freeze_panes = 'C5'
    setup_print(ws)
    ROWS['lr'] = {k: 5 + i for i, (t, k, kind) in enumerate(LR_ROWS) if k}


# ───────────────────────────── 资产负债表
def sheet_zc(ws, r):
    ws.sheet_properties.tabColor = TAB_BLUE
    page_title(ws, '=IF(报_店名="","",报_店名&"  ")&"资产负债表"', 'H',
               '期末＝选的那个月最后一天，年初＝那一年的 1 月 1 日（开账那年＝开账那天）。应收、预收按每个客户分正负，应付、预付按每个供应商分正负，'
               '往来款按每个收支类别分正负；未分配利润＝开账倒算＋开账以来的净利润－股东取款。最下面的核对要是 0。', 44)
    put(ws, 'A3', period_text(), font=F_TOTAL)
    ws.merge_cells('A3:H3')
    hdrs(ws, 4, 'A', ['资产', '行次', '期末', '年初', '负债和所有者权益', '行次', '期末', '年初'], height=24)
    E, B = '首_月末', '首_年初点'
    pend = lambda x: f'-SUMIFS(zjm_net,zjm_ok,1,zjm_cls,0,{le("zjm_du", x)})'
    left = [('货币资金', '=SUM(wa_cash_e)', '=SUM(wa_cash_b)'),
            ('应收账款', '=SUM(wc_arp_e)', '=SUM(wc_arp_b)'),
            ('应收国补补贴', '=SUM(wc_gbp_e)', '=SUM(wc_gbp_b)'),
            ('预付账款', '=SUM(ws_aneg_e)', '=SUM(ws_aneg_b)'),
            ('其他应收款', '=SUM(wk_oth_r_e)', '=SUM(wk_oth_r_b)'),
            ('待查（资金台帐分不了类的）', f'={pend(E)}', f'={pend(B)}'),
            ('存货', f'={inv_at(E)}', f'={inv_at(B)}'),
            ('流动资产合计', 'SUM1', 'SUM1'),
            ('固定资产原值', '=SUM(fam_ce)', '=SUM(fam_cb)'),
            ('减：累计折旧', '=SUM(fam_dpe)', '=SUM(fam_dpb)'),
            ('固定资产净值', 'FA', 'FA'),
            ('资产总计', 'TOT', 'TOT')]
    cum_e = f'md0_np+{md_v("np", "y")}'
    right = [('应付账款', '=SUM(ws_apos_e)', '=SUM(ws_apos_b)'),
             ('预收账款', '=SUM(wc_arn_e)', '=SUM(wc_arn_b)'),
             ('其他应付款', '=SUM(wk_oth_p_e)+SUM(wa_neg_e)', '=SUM(wk_oth_p_b)+SUM(wa_neg_b)'),
             ('应付设备款（负数＝预付）', f'=SUM(fam_pe)+SUMIFS(zjm_net,zjm_cls,{CT["购置资产"]},{le("zjm_du", E)})',
              f'=SUM(fam_pb)+SUMIFS(zjm_net,zjm_cls,{CT["购置资产"]},{le("zjm_du", B)})'),
             ('短期借款', f'=SUMIFS(wk_bale,wk_ct,{CT["借款"]})', f'=SUMIFS(wk_balb,wk_ct,{CT["借款"]})'),
             ('负债合计', 'SUMR1', 'SUMR1'),
             ('实收资本', f'=SUMIFS(wk_bale,wk_ct,{CT["股东投入"]})', f'=SUMIFS(wk_balb,wk_ct,{CT["股东投入"]})'),
             ('未分配利润', f'=报_开账倒算+{cum_e}-SUMIFS(wk_bale,wk_ct,{CT["股东取款"]})',
              f'=报_开账倒算+md0_np-SUMIFS(wk_balb,wk_ct,{CT["股东取款"]})'),
             ('所有者权益合计', 'EQ', 'EQ'),
             ('负债和所有者权益总计', 'RT', 'RT')]
    for i, (t, fe, fb) in enumerate(left):
        x = 5 + i
        plain(ws, x, 'A', t)
        plain(ws, x, 'B', i + 1, INT).alignment = CENTER
        for col_, f in (('C', fe), ('D', fb)):
            if f == 'SUM1':
                f = f'=SUM({col_}5:{col_}11)'
            elif f == 'FA':
                f = f'={col_}13-{col_}14'
            elif f == 'TOT':
                f = f'={col_}12+{col_}15'
            cell = plain(ws, x, col_, f, MONEYZ)
            if t in ('流动资产合计', '固定资产净值', '资产总计'):
                cell.font, cell.fill = F_TOTAL, FILL_TOTAL
        if t in ('流动资产合计', '固定资产净值', '资产总计'):
            ws[f'A{x}'].font, ws[f'A{x}'].fill = F_TOTAL, FILL_TOTAL
    for i, (t, fe, fb) in enumerate(right):
        x = 5 + i
        plain(ws, x, 'E', t)
        plain(ws, x, 'F', 13 + i, INT).alignment = CENTER
        for col_, f in (('G', fe), ('H', fb)):
            if f == 'SUMR1':
                f = f'=SUM({col_}5:{col_}9)'
            elif f == 'EQ':
                f = f'={col_}11+{col_}12'
            elif f == 'RT':
                f = f'={col_}10+{col_}13'
            cell = plain(ws, x, col_, f, MONEYZ)
            if t in ('负债合计', '所有者权益合计', '负债和所有者权益总计'):
                cell.font, cell.fill = F_TOTAL, FILL_TOTAL
        if t in ('负债合计', '所有者权益合计', '负债和所有者权益总计'):
            ws[f'E{x}'].font, ws[f'E{x}'].fill = F_TOTAL, FILL_TOTAL
    plain(ws, 18, 'A', '核对：资产总计－负债和所有者权益总计（要是 0）').font = F_TOTAL
    ws.merge_cells('A18:B18')
    plain(ws, 18, 'C', '=C16-G14', MONEYZ)
    plain(ws, 18, 'D', '=D16-H14', MONEYZ)
    cf_bad(ws, 'C18:D18', 'ABS(C18)>0.005')
    plain(ws, 19, 'A', '开账倒算的未分配利润（开账那天的资产－负债－实收资本）')
    ws.merge_cells('A19:B19')
    plain(ws, 19, 'C', '=报_开账倒算', MONEYZ)
    nm('报_核对', f"'{ZC}'!$C$18")
    nm('报_核对年初', f"'{ZC}'!$D$18")
    opening = (f'SUMIFS(acm_open,acm_ok,1)+SUMIFS(khm_open,khm_ok,1)+SUMIFS(spm_v0,spm_ok,1)'
               f'+SUMIFS(fam_cost,fam_ok,1,fam_du,"<"&首_开账)-SUMIFS(fam_p0,fam_ok,1,fam_du,"<"&首_开账)'
               f'+SUMIFS(ctm_open,ctm_ok,1,ctm_ct,{CT["往来款"]})-SUMIFS(gym_open,gym_ok,1)'
               f'-SUMIFS(ctm_open,ctm_ok,1,ctm_ct,{CT["借款"]})-SUMIFS(ctm_open,ctm_ok,1,ctm_ct,{CT["股东投入"]})')
    helper(ws, 2, 'K', '开账倒算')
    helper(ws, 2, 'L', '=' + opening, MONEY)
    nm('报_开账倒算', f"'{ZC}'!$L$2")
    ws.column_dimensions['K'].hidden = True
    ws.column_dimensions['L'].hidden = True
    widths(ws, {'A': 30, 'B': 6, 'C': 15, 'D': 15, 'E': 26, 'F': 6, 'G': 15, 'H': 15})
    ws.freeze_panes = 'A5'
    setup_print(ws, landscape=True)


# ───────────────────────────── 资金报表
def sheet_zjb(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    page_title(ws, '=IF(报_店名="","",报_店名&"  ")&"资金报表"', 'I',
               '① 每个账户：月初、本月收入、本月支出（内部转账两边都算）、月末，和本年 1 月到选的月的收支。② 本月按收支类别的收入、支出'
               '（内部转账是转出那个账户的方向）。账户余额跟录入本【资金台帐】最后一行的余额一样（选到最后一笔那个月）。', 40)
    put(ws, 'A3', period_text(), font=F_TOTAL)
    ws.merge_cells('A3:I3')
    section(ws, 5, '① 资金账户', 'A')
    tot = {'A': '合计', 'C': '=SUM(wa_bm)', 'D': '=SUM(wa_inm)', 'E': '=SUM(wa_outm)', 'F': '=SUM(wa_be)', 'G': '=SUM(wa_iny)',
           'H': '=SUM(wa_outy)'}
    W = lambda k: (lambda i: f'INDEX(wa_{k},{i})')
    cols = [('A', '账户', lambda i: f'INDEX(acm_name,{i})', GEN),
            ('B', '类型', lambda i: f'CHOOSE(MAX(1,INDEX(wa_at,{i})),' + ','.join(f'"{t}"' for t in ACC_TYPES) + ')', GEN),
            ('C', '月初余额', W('bm'), MONEYZ), ('D', '本月收入', W('inm'), MONEYZ), ('E', '本月支出', W('outm'), MONEYZ),
            ('F', '月末余额', W('be'), MONEYZ), ('G', '本年收入', W('iny'), MONEYZ), ('H', '本年支出', W('outy'), MONEYZ)]
    first, last = listing(ws, 6, N_ACC, 'wa_fc', cols, total=tot)
    top2 = last + 3
    section(ws, top2 - 1, '② 收支类别（本月、本年）', 'A')
    tot2 = {'A': '合计', 'C': '=SUM(wk_cim)+C{z}', 'D': '=SUM(wk_com)+D{z}', 'E': '=SUM(wk_ciy)+E{z}', 'F': '=SUM(wk_coy)+F{z}'}
    K = lambda k: (lambda i: f'INDEX(wk_{k},{i})')
    cols2 = [('A', '收支类别', lambda i: f'INDEX(ctm_name,{i})', GEN),
             ('B', '类型', lambda i: f'CHOOSE(MAX(1,INDEX(wk_ct,{i})),' + ','.join(f'"{t}"' for t in CAT_TYPES) + ')', GEN),
             ('C', '本月收入', K('cim'), MONEYZ), ('D', '本月支出', K('com'), MONEYZ), ('E', '本年收入', K('ciy'), MONEYZ),
             ('F', '本年支出', K('coy'), MONEYZ)]
    zrow = top2 + 2 + N_CAT                       # 没选类别的行
    tot2 = {k: (v.format(z=zrow) if isinstance(v, str) else v) for k, v in tot2.items()}
    f2, l2 = listing(ws, top2, N_CAT, 'wk_fc2', cols2, total=tot2)
    plain(ws, zrow, 'A', '（收支类别没选或不认得的）').font = F_NOTE
    noc = lambda col, a_, b_: f'SUMIFS(zjm_{col},zjm_ok,1,zjm_cti,"<=0",{btw("zjm_du", a_, b_)})'
    for col_, (k, a_) in zip('CDEF', (('inc', '首_月初'), ('out', '首_月初'), ('inc', '首_年初'), ('out', '首_年初'))):
        plain(ws, zrow, col_, '=' + noc(k, a_, '首_月末'), MONEYZ)
    widths(ws, {'A': 22, 'B': 10, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 4})
    ws.freeze_panes = 'A5'
    setup_print(ws)


# ───────────────────────────── 往来款报表
def sheet_wl(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    page_title(ws, '=IF(报_店名="","",报_店名&"  ")&"往来款报表"', 'M',
               '① 客户应收（国补补贴记在「国补补贴」这一行）：本月增加＝销货（客户的部分、国补补贴），本月收款＝资金台帐的收货款、收国补补贴，'
               '调整＝销售折让、坏账核销；账龄按最近 30／60／90 天的销货算（先欠先还）。② 供应商应付：本月进货、付款、返利价保。'
               '③ 往来款（员工借支、押金、老板往来：正＝别人欠我们）、借款、股东投入。负数的应收＝预收、负数的应付＝预付。', 48)
    put(ws, 'A3', period_text(), font=F_TOTAL)
    ws.merge_cells('A3:M3')
    n1, n2, n3 = N_CUS, N_SUP, N_CAT
    top1 = 6
    top2 = top1 + 2 + n1 + 3
    top3 = top2 + 2 + n2 + 3
    jump(ws, 4, 'A', '→ ① 客户应收', f"'{WL}'!A{top1 - 1}")
    jump(ws, 4, 'C', '→ ② 供应商应付', f"'{WL}'!A{top2 - 1}")
    jump(ws, 4, 'F', '→ ③ 往来款、借款、股东投入', f"'{WL}'!A{top3 - 1}")
    section(ws, top1 - 1, '① 客户应收（含国补补贴）', 'A')
    C_ = lambda k: (lambda i: f'INDEX(wc_{k},{i})')
    cname = lambda i: f'IF({i}={N_CUS},"其他客户（不在客户表的）",INDEX(khm_name,{i}))'
    ckind = lambda i: f'IF({i}={N_CUS},"",CHOOSE(MAX(1,INDEX(khm_kc,{i})),' + ','.join(f'"{t}"' for t in CUS_KINDS) + '))'
    cols = [('A', '客户', cname, GEN), ('B', '类型', ckind, GEN), ('C', '月初', C_('am'), MONEYZ), ('D', '本月增加\n（销货）', C_('incm'), MONEYZ),
            ('E', '本月收款', C_('rcvm'), MONEYZ), ('F', '本月调整\n（折让、坏账）', C_('adjm'), MONEYZ), ('G', '月末\n（负＝预收）', C_('ae'), MONEYZ),
            ('H', '30 天内', C_('b30'), MONEYZ), ('I', '31～60 天', C_('b60'), MONEYZ), ('J', '61～90 天', C_('b90'), MONEYZ),
            ('K', '90 天以上', C_('b90p'), MONEYZ), ('L', '="超过"&报_账龄天数&"天"', C_('od'), MONEYZ),
            ('M', '最后收款日', lambda i: f'IF(INDEX(wc_lastr,{i})=0,"",INDEX(wc_lastr,{i}))', DATE)]
    tot = {'A': '合计', **{c_: f'=SUM(wc_{k})' for c_, k in zip('CDEFGHIJKL', ('am', 'incm', 'rcvm', 'adjm', 'ae', 'b30', 'b60', 'b90',
                                                                              'b90p', 'od'))}}
    listing(ws, top1, n1, 'wc_fc', cols, total=tot, height=34)
    section(ws, top2 - 1, '② 供应商应付', 'A')
    S_ = lambda k: (lambda i: f'INDEX(ws_{k},{i})')
    sname = lambda i: f'IF({i}={N_SUP},"其他供应商（不在供应商表的）",INDEX(gym_name,{i}))'
    cols = [('A', '供应商', sname, GEN), ('C', '月初', S_('pm_'), MONEYZ), ('D', '本月进货', S_('inm'), MONEYZ),
            ('E', '本月付款', S_('paym'), MONEYZ), ('F', '本月返利价保', S_('adjm'), MONEYZ), ('G', '月末\n（负＝预付）', S_('pe_'), MONEYZ),
            ('H', '本年进货', S_('iny'), MONEYZ), ('M', '最后付款日', lambda i: f'IF(INDEX(ws_lastp,{i})=0,"",INDEX(ws_lastp,{i}))', DATE)]
    tot = {'A': '合计', **{c_: f'=SUM(ws_{k})' for c_, k in zip('CDEFGH', ('pm_', 'inm', 'paym', 'adjm', 'pe_', 'iny'))}}
    listing(ws, top2, n2, 'ws_fc', cols, total=tot, idxcol='AY', height=34)
    section(ws, top3 - 1, '③ 往来款、借款、股东投入（按收支类别）', 'A')
    K_ = lambda k: (lambda i: f'INDEX(wk_{k},{i})')
    meaning = lambda i: (f'CHOOSE(MAX(1,MIN(3,INDEX(wk_ct,{i})-{CT["往来款"] - 1})),"正＝别人欠我们（其他应收），负＝我们欠别人（其他应付）",'
                         f'"借款余额（还欠多少）","股东投进来的本钱")')
    cols = [('A', '类别', lambda i: f'INDEX(ctm_name,{i})', GEN),
            ('B', '类型', lambda i: f'CHOOSE(MAX(1,INDEX(wk_ct,{i})),' + ','.join(f'"{t}"' for t in CAT_TYPES) + ')', GEN),
            ('C', '月初', K_('balm'), MONEYZ), ('D', '本月增加', K_('incm'), MONEYZ), ('E', '本月减少', K_('decm'), MONEYZ),
            ('F', '月末', K_('bale'), MONEYZ), ('G', '说明', meaning, GEN)]
    listing(ws, top3, n3, 'wk_fc', cols, total=None, idxcol='AX', height=24)
    for rr in range(top3 + 1, top3 + 1 + n3):
        ws.merge_cells(f'G{rr}:M{rr}')
    widths(ws, {'A': 24, 'B': 8, 'C': 13, 'D': 13, 'E': 13, 'F': 13, 'G': 13, 'H': 12, 'I': 12, 'J': 12, 'K': 12, 'L': 12, 'M': 12})
    ws.freeze_panes = 'B5'
    setup_print(ws)
