"""商砼 report book, part 2: 原材料进销存, 车辆分析, 应收账款, 客户对账单, 供应商对账单, 应付账款, 工资汇总, 折旧摊销, 资金汇总,
使用说明."""
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from rbasest import *
import guidest
from ledgerst2 import N_DZ


def _r():
    import reportst
    return reportst


def top(ws, text, last, note_text=None, note_h=40):
    title(ws, f'=公司名&" · {text}（"&期间&"）"', last)
    if note_text:
        note(ws, note_text, last, height=note_h)


def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def div(a, b):
    return f'IF(ABS({b})<0.000001,"",({a})/({b}))'


def rows_list(ws, L0, n, cum, hc, specs, last):
    """k-th row shows the 底稿 row whose running count reaches k; specs: (col, fn(idx_ref, row) → body, fmt)"""
    for k in range(1, n + 1):
        x = L0 + k - 1
        helper(ws, x, hc, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hc}{x}'
        for col_, fn, fmt in specs:
            auto(ws, x, col_, f'=IF({i}=0,"",{fn(i, x)})', fmt)
    ws.column_dimensions[hc].hidden = True
    lined(ws, f'A{L0}:{last}{L0 + n - 1}', f'${hc}{L0}>0')


def jumpto(ws, row, text, sheet, cell):
    c = ws.cell(row, 1, text)
    c.hyperlink = f"#'{sheet}'!{cell}"
    c.font = F_LINK


# ===================================================================== 原材料进销存
def build_wz(ws, r):
    last = 'T'
    top(ws, '原材料进销存', last, '每个材料（库存单位）：月初＋本月采购－理论消耗（发货方量×配合比）－盘亏＝月末；单价按每个月一次加权平均（月初金额＋本月采购）÷（月初数量＋本月采购）。'
                               '盘了的月份 盘亏＝账面－实盘（负数＝盘盈），没盘的月份当作理论消耗就是实际用的。右边是本年（1 月到选的月份）。', note_h=44)
    hd = ['材料', '单位', '月初数量', '月初金额', '本月采购数量', '本月采购金额', '本月理论消耗', '本月理论成本', '本月盘亏数量', '本月盘亏成本',
          '月末数量', '月末金额', '本月单价', '本月盘了', '本年采购数量', '本年采购金额', '本年理论消耗', '本年理论成本', '本年盘亏数量', '本年损耗率']
    heads(ws, 4, 'A', hd, height=44)
    widths(ws, {'A': 14, 'B': 7, **{CL(3 + i): 12 for i in range(len(hd) - 2)}})
    I = lambda k: lambda i, x: f'INDEX(wld_{k},{i})'
    specs = [('A', I('name'), GEN), ('B', I('unit'), GEN), ('C', I('qb'), QTY), ('D', I('ab'), MONEY), ('E', I('pq'), QTY), ('F', I('pa'), MONEY),
             ('G', I('tq'), QTY), ('H', I('tc'), MONEY), ('I', I('lq'), QTY), ('J', I('lc'), MONEY), ('K', I('qe'), QTY), ('L', I('ae'), MONEY),
             ('M', I('ub'), '#,##0.00##'), ('N', lambda i, x: f'IF(INDEX(wld_hcm,{i})>0,"盘了","")', GEN),
             ('O', I('pqy'), QTY), ('P', I('pay'), MONEY), ('Q', I('tqy'), QTY), ('R', I('tcy'), MONEY), ('S', I('lqy'), QTY),
             ('T', lambda i, x: div(f'INDEX(wld_lqy,{i})', f'INDEX(wld_tqy,{i})'), RATE)]
    L0 = 6
    total(ws, 5, 'A', '合计（金额）')
    for col_, k in (('D', 'ab'), ('F', 'pa'), ('H', 'tc'), ('J', 'lc'), ('L', 'ae'), ('P', 'pay'), ('R', 'tcy')):
        total(ws, 5, col_, f'=SUM(wld_{k})', MONEY)
    rows_list(ws, L0, N_ML, 'wld_kk', 'V', specs, last)
    cf_bad(ws, f'K{L0}:K{L0 + N_ML - 1}', f'AND($V{L0}>0,N(K{L0})<-0.000001)')
    ROWS['wz_list'] = L0
    ws.freeze_panes = 'C6'
    landscape(ws)
    PRINT[WZ] = f"'{WZ}'!$A$1:INDEX('{WZ}'!$T$1:$T${L0 + N_ML - 1},MAX({L0},{L0}-1+MAX(wld_kk)))"


# ===================================================================== 车辆分析
CF_COLS = [('t', '趟数', HEADS), ('vo', '运送方量', VOLN), ('km', '里程（公里）', NUM), ('fu', '加油（升）', NUM), ('zf', '燃料动力', MONEY),
           ('zr', '维修配件', MONEY), ('zo', '其他费用', MONEY), ('fy', '费用登记（保险、月结…）', MONEY), ('dp', '折旧', MONEY),
           ('pc', '计件工资', MONEY), ('tot', '合计', MONEY)]


def build_clf(ws, r):
    last = 'P'
    top(ws, '车辆分析', last, '每台车：车辆月报的趟数、方量、里程、加油，资金流水和费用登记填了车号的费用，固定资产填了车号的折旧，车辆月报算的计件工资（司机的基本工资'
                           '没分到车）。单方成本＝合计÷运送方量；百公里油耗＝加油÷里程×100。B3 选本月或本年（空＝本月）。', note_h=44)
    plain(ws, 3, 'A', '期间（本月／本年）')
    _r().period_pick(ws, 'B3', '车辆期间')
    hd = ['车号', '类型', '归属'] + [h for _, h, _ in CF_COLS] + ['单方成本', '每公里成本']
    heads(ws, 5, 'A', hd, height=44)
    widths(ws, {'A': 12, 'B': 8, 'C': 7, **{CL(4 + i): 12 for i in range(len(CF_COLS) + 2)}})
    pick = lambda k: lambda i, x: f'IF(车辆期间=2,INDEX(cld_{k}y,{i}),INDEX(cld_{k}m,{i}))'
    specs = [('A', lambda i, x: f'INDEX(cld_no,{i})', GEN),
             ('B', lambda i, x: f'IFERROR(CHOOSE(INDEX(cld_kind_i,{i}),{",".join(chr(34) + t + chr(34) for t in CL_KINDS)}),"")', GEN),
             ('C', lambda i, x: f'IFERROR(CHOOSE(INDEX(cld_own_i,{i}),{",".join(chr(34) + t + chr(34) for t in CL_OWNS)}),"")', GEN)]
    for j, (k, _, fm) in enumerate(CF_COLS):
        specs.append((CL(4 + j), pick(k), fm))
    tc, vc, kc, fc = CL(4 + len(CF_COLS) - 1), CL(5), CL(6), CL(7)
    specs.append((CL(4 + len(CF_COLS)), lambda i, x: div(f'{tc}{x}', f'{vc}{x}'), UNIT))
    specs.append((CL(5 + len(CF_COLS)), lambda i, x: div(f'{tc}{x}', f'{kc}{x}'), UNIT))
    total(ws, 6, 'A', '合计')
    for j, (k, _, fm) in enumerate(CF_COLS):
        total(ws, 6, CL(4 + j), f'=IF(车辆期间=2,SUM(cld_{k}y),SUM(cld_{k}m))', fm)
    total(ws, 6, CL(4 + len(CF_COLS)), '=' + div(f'{tc}6', f'{vc}6'), UNIT)
    total(ws, 6, CL(5 + len(CF_COLS)), '=' + div(f'{tc}6', f'{kc}6'), UNIT)
    L0 = 7
    rows_list(ws, L0, N_CL, 'cld_kk', 'R', specs + [('Q', lambda i, x: div(f'{fc}{x}*100', f'{kc}{x}'), NUM)], 'Q')
    head(ws, 5, 'Q', '百公里油耗（升）')
    ws.column_dimensions['Q'].width = 11
    total(ws, 6, 'Q', '=' + div(f'{fc}6*100', f'{kc}6'), NUM)
    ROWS['clf_list'] = L0
    ws.freeze_panes = 'B7'
    landscape(ws)
    PRINT[CLF] = f"'{CLF}'!$A$1:INDEX('{CLF}'!$Q$1:$Q${L0 + N_CL - 1},MAX({L0},{L0}-1+MAX(cld_kk)))"


# ===================================================================== 应收账款
def build_ys(ws, r):
    last = 'Q'
    top(ws, '应收账款', last, '① 每个项目（月末）：欠款＝期初应收＋结算金额－应收调整－收款；账龄按发货先后（收款先冲最早的）；按合同该收的＝（期初应收＋账期以前送的货）'
                           '×付款比例－已收－调整，没收到的是逾期；欠款超过信用额度（垫资上限）标红。② 每个客户（所有工地加起来，没填项目的收款也算；负数＝预收）。', note_h=58)
    jumpto(ws, 3, '↓ ② 每个客户', YS, f'A{8 + N_XM + 2}')
    hd = ['项目', '客户', '月末欠款', '30 天以内', '31～90 天', '91～180 天', '181～365 天', '一年以上', '按合同该收', '逾期', '信用额度',
          '超出额度', '回款率', '本月结算', '本月收款', '本年收款', '状态']
    heads(ws, 5, 'A', hd, height=36)
    widths(ws, {'A': 22, 'B': 16, **{CL(3 + i): 12 for i in range(len(hd) - 3)}, 'Q': 9})
    total(ws, 6, 'A', '合计')
    for col_, k in (('C', 'are'), ('D', 'b1'), ('E', 'b2'), ('F', 'b3'), ('G', 'b4'), ('H', 'b5'), ('J', 'od'), ('L', 'olim'),
                    ('N', 'am'), ('O', 'gotm'), ('P', 'goty')):
        total(ws, 6, col_, f'=SUMPRODUCT((xmd_act=1)*xmd_{k})', MONEY)
    I = lambda k: lambda i, x: f'INDEX(xmd_{k},{i})'
    states = ','.join(chr(34) + t + chr(34) for t in XM_STATES)
    specs = [('A', I('name'), GEN), ('B', I('cust'), GEN), ('C', I('are'), MONEY), ('D', I('b1'), MONEY), ('E', I('b2'), MONEY),
             ('F', I('b3'), MONEY), ('G', I('b4'), MONEY), ('H', I('b5'), MONEY), ('I', lambda i, x: f'MAX(0,INDEX(xmd_due,{i}))', MONEY),
             ('J', I('od'), MONEY), ('K', lambda i, x: f'IF(INDEX(xmd_limit,{i})>0,INDEX(xmd_limit,{i}),"不限")', MONEY),
             ('L', I('olim'), MONEY), ('M', I('rate'), RATE), ('N', I('am'), MONEY), ('O', I('gotm'), MONEY), ('P', I('goty'), MONEY),
             ('Q', lambda i, x: f'IFERROR(CHOOSE(INDEX(xmd_state_i,{i}),{states}),"")', GEN)]
    L0 = 8
    head(ws, 7, 'A', '① 每个项目（本年有发货、收款或者还欠钱的）')
    ws.merge_cells(f'A7:{last}7')
    rows_list(ws, L0, N_XM, 'xmd_kk', 'S', specs, last)
    cf_bad(ws, f'L{L0}:L{L0 + N_XM - 1}', f'AND($S{L0}>0,N(L{L0})>0)')
    cf_remind(ws, f'J{L0}:J{L0 + N_XM - 1}', f'AND($S{L0}>0,N(J{L0})>0)')
    ROWS['ys_list'] = L0
    # ② 每个客户
    r2 = L0 + N_XM + 2
    section(ws, r2, '② 每个客户（所有工地加起来；负数＝预收）', 'A')
    hd2 = ['客户', '年初欠款', '本年结算', '本年调整', '本年收款', '月末欠款', '本月结算', '本月收款', '项目个数']
    heads(ws, r2 + 1, 'A', hd2, height=36)
    W = lambda k: lambda i, x: f'INDEX(wlg_{k},{i})'
    specs2 = [('A', W('name'), GEN), ('B', W('hs'), MONEY), ('C', W('billy'), MONEY), ('D', W('adjy'), MONEY), ('E', W('goty'), MONEY),
              ('F', W('he'), MONEY), ('G', W('billm'), MONEY), ('H', W('gotm'), MONEY),
              ('I', lambda i, x: f'COUNTIFS(xmd_cust_i,{i},xmd_ok,1)', HEADS)]
    total(ws, r2 + 2, 'A', '合计')
    for col_, k in (('B', 'hs'), ('C', 'billy'), ('D', 'adjy'), ('E', 'goty'), ('F', 'he'), ('G', 'billm'), ('H', 'gotm')):
        total(ws, r2 + 2, col_, f'=SUMPRODUCT((wlg_actc=1)*wlg_{k})', MONEY)
    rows_list(ws, r2 + 3, N_DW, 'wlg_kc', 'S', specs2, 'I')
    ROWS['ys_cust'] = r2 + 3
    ws.freeze_panes = 'C6'
    landscape(ws)
    ws.print_area = f'A1:{last}{r2 + 2 + N_DW}'


# ===================================================================== 客户对账单、供应商对账单
def statement_names(kdz, gdz, r):
    """selector cells of the two statements (and their short names, used by 对账底稿)"""
    for ws, cells in ((kdz, 'BDFH'), (gdz, 'BFH')):
        for c_ in cells:
            inp(ws, 3, c_, None, DATE_CN if c_ in 'FH' else None)
    items = [('对_项目序', f"=IF(TRIM('{KDZ}'!$B$3&\"\")=\"\",0,IFERROR(MATCH(TRIM('{KDZ}'!$B$3&\"\"),xmd_name,0),0))", INT),
             ('对_客户序', (f"=IF(对_项目序>0,INDEX(xmd_cust_i,对_项目序),IF(TRIM('{KDZ}'!$D$3&\"\")=\"\",0,"
                         f"IFERROR(MATCH(TRIM('{KDZ}'!$D$3&\"\"),wlg_name,0),0)))"), INT),
             ('对_模式', '=IF(对_项目序>0,1,IF(对_客户序>0,2,0))', INT),
             ('对_起', f"=IF(ISNUMBER('{KDZ}'!$F$3),INT('{KDZ}'!$F$3),月初)", DATE),
             ('对_止', f"=IF(ISNUMBER('{KDZ}'!$H$3),INT('{KDZ}'!$H$3),月末)", DATE)]
    hidden_names(kdz, items, 'Y', 'Z')
    items = [('供_单位序', f"=IF(TRIM('{GDZ}'!$B$3&\"\")=\"\",0,IFERROR(MATCH(TRIM('{GDZ}'!$B$3&\"\"),wlg_name,0),0))", INT),
             ('供_起', f"=IF(ISNUMBER('{GDZ}'!$F$3),INT('{GDZ}'!$F$3),月初)", DATE),
             ('供_止', f"=IF(ISNUMBER('{GDZ}'!$H$3),INT('{GDZ}'!$H$3),月末)", DATE)]
    hidden_names(gdz, items, 'Y', 'Z')


def _dv(ws, ref, cell):
    d = DataValidation(type='list', formula1=ref, allow_blank=True)
    d.showErrorMessage = False
    ws.add_data_validation(d)
    d.add(cell)


def build_kdz(ws, r):
    last = 'L'
    title(ws, '=公司名&" · 混凝土供货对账单"', last)
    note(ws, 'B3 选项目（一个工地）；或者项目空着、D3 选客户（他所有工地加起来）。F3、H3 是起止日期（空＝首页选的月份）。上面是对账汇总和签章，下面按日期列送货、'
             '应收调整和收款（同一天先送货后收款），余额＝上一行＋应收金额－收款。', last, height=44)
    plain(ws, 3, 'A', '项目')
    plain(ws, 3, 'C', '客户')
    plain(ws, 3, 'E', '起始日期')
    plain(ws, 3, 'G', '截止日期')
    _dv(ws, f"'{XMD}'!$C${D0}:$C${D0 + N_XM - 1}", 'B3')
    _dv(ws, f"'{WLG}'!$C${D0}:$C${D0 + N_DW - 1}", 'D3')
    widths(ws, {'A': 14, 'B': 24, 'C': 18, 'D': 16, 'E': 10, 'F': 16, 'G': 10, 'H': 16, 'I': 14, 'J': 14, 'K': 14, 'L': 16})
    x = lambda k: r.fh(k)
    # 汇总
    rows = {'cust': 5, 'proj': 6, 'per': 7, 'open': 8, 'bill': 9, 'adj': 10, 'got': 11, 'end': 12, 'up': 13, 'sign': 15, 'date': 16}
    plain(ws, 5, 'A', '客户名称')
    auto(ws, 5, 'B', '=IF(对_客户序=0,"（选项目或客户）",INDEX(wlg_name,对_客户序))', GEN)
    ws.merge_cells('B5:D5')
    plain(ws, 6, 'A', '项目')
    auto(ws, 6, 'B', '=IF(对_模式=1,INDEX(xmd_name,对_项目序),IF(对_模式=2,"全部工地",""))', GEN)
    ws.merge_cells('B6:D6')
    plain(ws, 7, 'A', '对账期间')
    auto(ws, 7, 'B', '=TEXT(对_起,"yyyy年m月d日")&" 至 "&TEXT(对_止,"yyyy年m月d日")', GEN)
    ws.merge_cells('B7:D7')
    op1 = (f'INDEX(xmd_ar0,对_项目序)+SUMIFS({x("amt")},{x("x")},对_项目序,{x("mi")},">0",{x("date_u")},"<"&对_起)'
           f'-SUMIFS({r.tz("ar")},{r.tz("x")},对_项目序,{r.tz("date_u")},"<"&对_起)'
           f'-SUMIFS({r.zj("net")},{r.zj("x")},对_项目序,{r.zj("eff")},{CT["收客户款"]},{r.zj("date_u")},"<"&对_起)')
    op2 = (f'SUMIFS(xmd_ar0,xmd_cust_i,对_客户序,xmd_ok,1)+SUMIFS({x("amt")},{x("c")},对_客户序,{x("mi")},">0",{x("date_u")},"<"&对_起)'
           f'-SUMIFS({r.tz("ar")},{r.tz("c")},对_客户序,{r.tz("date_u")},"<"&对_起)'
           f'-SUMIFS({r.zj("net")},{r.zj("hu")},对_客户序,{r.zj("eff")},{CT["收客户款"]},{r.zj("date_u")},"<"&对_起)')
    L0 = 20
    L1 = L0 + N_DZ - 1
    labs = [('open', '上期结转（起始日期以前欠的）', f'=IF(对_模式=0,0,IF(对_模式=1,{op1},{op2}))'),
            ('bill', '本期送货金额', f'=SUM(H{L0}:H{L1})-SUMIFS(H{L0}:H{L1},$M${L0}:$M${L1},2)'),
            ('adj', '本期应收调整（方量差、价差、折让、抵款…，减少为负）', f'=SUMIFS(H{L0}:H{L1},$M${L0}:$M${L1},2)'),
            ('got', '本期收款', f'=SUM(I{L0}:I{L1})'),
            ('end', '期末欠款', f'=F8+F9+F10-F11'),
            ('up', '期末欠款（大写）', '=' + cn_upper('F12'))]
    for k, lab, f_ in labs:
        rr = rows[k]
        (total if k in ('end',) else plain)(ws, rr, 'E', lab)
        if k == 'up':
            auto(ws, rr, 'F', f_, GEN)
            ws.merge_cells(f'F{rr}:L{rr}')
        else:
            (total if k == 'end' else auto)(ws, rr, 'F', f_, MONEY)
    plain(ws, rows['sign'], 'A', '供货单位（签章）：')
    plain(ws, rows['sign'], 'G', '客户单位（签章）：')
    plain(ws, rows['date'], 'A', '日期：')
    plain(ws, rows['date'], 'G', '日期：')
    ws.column_dimensions['E'].width = 44
    ROWS['kdz'] = rows
    # 明细
    hd = ['日期', '单号／摘要', '项目', '强度等级', '浇筑部位', '泵送', '方量（结算）', '应收金额', '收款', '余额', '综合单价', '备注']
    heads(ws, L0 - 1, 'A', hd, height=30)
    for k in range(1, N_DZ + 1):
        rr = L0 + k - 1
        src, row = f'$M{rr}', f'$N{rr}'
        helper(ws, rr, 'M', f'=INDEX(dzd_src,{k})', INT)
        helper(ws, rr, 'N', f'=INDEX(dzd_row,{k})', INT)
        fh = lambda c: f'INDEX({r.fh(c)},{row})'
        tz = lambda c: f'INDEX({r.tz(c)},{row})'
        zj = lambda c: f'INDEX({r.zj(c)},{row})'
        ch = lambda a, b, c: f'CHOOSE({src},{a},{b},{c})'
        g = lambda body: f'=IF({src}=0,"",{body})'
        auto(ws, rr, 'A', g(f'INT(INDEX(dzd_key,{k})/100000)'), DATE_CN)
        auto(ws, rr, 'B', g(ch(f'{fh("no")}&""', f'{tz("type")}&IF(TRIM({tz("note")}&"")="",""," "&{tz("note")})',
                               f'IF(TRIM({zj("memo")}&"")="","收款",{zj("memo")}&"")')), GEN)
        auto(ws, rr, 'C', g(ch(f'{fh("proj")}&""', f'{tz("proj")}&""', f'IF(TRIM({zj("proj")}&"")="","（没填项目）",{zj("proj")}&"")')), GEN)
        auto(ws, rr, 'D', g(ch(f'{fh("prod")}&""', '""', '""')), GEN)
        auto(ws, rr, 'E', g(ch(f'{fh("part")}&""', '""', '""')), GEN)
        auto(ws, rr, 'F', g(ch(f'{fh("pump")}&""', '""', '""')), GEN)
        auto(ws, rr, 'G', g(ch(f'N({fh("svol")})', '""', '""')), VOLN)
        auto(ws, rr, 'H', g(ch(f'N({fh("amt")})', f'-N({tz("ar")})', '""')), MONEY)
        auto(ws, rr, 'I', g(ch('""', '""', f'N({zj("net")})')), MONEY)
        prev = 'F8' if k == 1 else f'J{rr - 1}'
        auto(ws, rr, 'J', g(f'{prev}+N(H{rr})-N(I{rr})'), MONEY)
        auto(ws, rr, 'K', g(ch(f'N({fh("price")})+N({fh("over")})+N({fh("extra")})+N({fh("pprice")})', '""', '""')), UNIT)
        auto(ws, rr, 'L', g(ch(f'{fh("note")}&""', '""', f'{zj("note")}&""')), GEN)
    for c_ in ('M', 'N'):
        ws.column_dimensions[c_].hidden = True
    lined(ws, f'A{L0}:L{L1}', f'$M{L0}>0')
    plain(ws, L1 + 2, 'A', f'最多列 {N_DZ} 行；超过的分几段对账（改起止日期）。')
    ws.freeze_panes = f'A{L0}'
    landscape(ws)
    ws.print_title_rows = f'{L0 - 1}:{L0 - 1}'
    PRINT[KDZ] = f"'{KDZ}'!$A$1:INDEX('{KDZ}'!$L$1:$L${L1},MAX({L0},{L0}-1+COUNTIF(dzd_key,\">0\")))"


def build_gdz(ws, r):
    last = 'J'
    title(ws, '=公司名&" · 供应商对账单"', last)
    note(ws, 'B3 选供应商（水泥厂、砂石料场、外加剂厂、车队…）；F3、H3 是起止日期（空＝首页选的月份）。上面是对账汇总和签章，下面按日期列采购入库、费用登记、'
             '抵债资产抵付和付款，余额＝上一行＋应付增加－付款（正数＝我们欠他）。', last, height=44)
    plain(ws, 3, 'A', '供应商')
    plain(ws, 3, 'E', '起始日期')
    plain(ws, 3, 'G', '截止日期')
    _dv(ws, f"'{WLG}'!$C${D0}:$C${D0 + N_DW - 1}", 'B3')
    widths(ws, {'A': 14, 'B': 22, 'C': 14, 'D': 11, 'E': 44, 'F': 16, 'G': 10, 'H': 16, 'I': 14, 'J': 16})
    rows = {'sup': 5, 'per': 6, 'open': 8, 'buy': 9, 'pay': 10, 'end': 11, 'up': 12, 'sign': 14, 'date': 15}
    plain(ws, 5, 'A', '供应商')
    auto(ws, 5, 'B', '=IF(供_单位序=0,"（选供应商）",INDEX(wlg_name,供_单位序))', GEN)
    ws.merge_cells('B5:D5')
    plain(ws, 6, 'A', '对账期间')
    auto(ws, 6, 'B', '=TEXT(供_起,"yyyy年m月d日")&" 至 "&TEXT(供_止,"yyyy年m月d日")', GEN)
    ws.merge_cells('B6:D6')
    j = '供_单位序'
    op = (f'IF({j}=0,0,INDEX(wlg_ap0,{j})+SUMIFS({r.cg("amt")},{r.cg("sp")},{j},{r.cg("mi")},">0",{r.cg("date_u")},"<"&供_起)'
          f'+SUMIFS({r.fy("ae")},{r.fy("p_i")},{j},{r.fy("date_u")},"<"&供_起)-SUMIFS({r.tz("ap")},{r.tz("p_i")},{j},{r.tz("date_u")},"<"&供_起)'
          f'+SUMIFS({r.zj("net")},{r.zj("hu")},{j},{r.zj("eff")},{CT["付供应商款"]},{r.zj("date_u")},"<"&供_起))')
    L0 = 19
    L1 = L0 + N_DZ - 1
    labs = [('open', '上期结转（起始日期以前欠他的；预付是负数）', '=' + op),
            ('buy', '本期应付增加（采购、费用）', f'=SUM(G{L0}:G{L1})'),
            ('pay', '本期付款、抵付', f'=SUM(H{L0}:H{L1})'),
            ('end', '期末应付', '=F8+F9-F10'),
            ('up', '期末应付（大写）', '=' + cn_upper('F11'))]
    for k, lab, f_ in labs:
        rr = rows[k]
        (total if k == 'end' else plain)(ws, rr, 'E', lab)
        if k == 'up':
            auto(ws, rr, 'F', f_, GEN)
            ws.merge_cells(f'F{rr}:J{rr}')
        else:
            (total if k == 'end' else auto)(ws, rr, 'F', f_, MONEY)
    plain(ws, rows['sign'], 'A', '我方（签章）：')
    plain(ws, rows['sign'], 'G', '供应商（签章）：')
    plain(ws, rows['date'], 'A', '日期：')
    plain(ws, rows['date'], 'G', '日期：')
    ROWS['gdz'] = rows
    hd = ['日期', '单号／摘要', '材料／类别', '数量', '单价', '说明', '应付增加', '付款、抵付', '余额', '备注']
    heads(ws, L0 - 1, 'A', hd, height=30)
    for k in range(1, N_DZ + 1):
        rr = L0 + k - 1
        src, row = f'$K{rr}', f'$L{rr}'
        helper(ws, rr, 'K', f'=INDEX(dzd_ssrc,{k})', INT)
        helper(ws, rr, 'L', f'=INDEX(dzd_srow,{k})', INT)
        cg = lambda c: f'INDEX({r.cg(c)},{row})'
        fy = lambda c: f'INDEX({r.fy(c)},{row})'
        tz = lambda c: f'INDEX({r.tz(c)},{row})'
        zj = lambda c: f'INDEX({r.zj(c)},{row})'
        ch = lambda a, b, c, d: f'CHOOSE({src},{a},{b},{c},{d})'
        g = lambda body: f'=IF({src}=0,"",{body})'
        auto(ws, rr, 'A', g(f'INT(INDEX(dzd_skey,{k})/100000)'), DATE_CN)
        auto(ws, rr, 'B', g(ch(f'{cg("no")}&""', f'{fy("memo")}&""', '"抵债资产抵付"', f'IF(TRIM({zj("memo")}&"")="","付款",{zj("memo")}&"")')), GEN)
        auto(ws, rr, 'C', g(ch(f'{cg("item")}&""', f'{fy("cat")}&""', f'{tz("what")}&""', '""')), GEN)
        auto(ws, rr, 'D', g(ch(f'N({cg("sqty")})', '""', '""', '""')), QTY)
        auto(ws, rr, 'E', g(ch(f'N({cg("price")})', '""', '""', '""')), '#,##0.00##')
        auto(ws, rr, 'F', g(ch(f'IF(N({cg("deduct")})<>0,"扣杂 "&TEXT({cg("deduct")},"0.0%"),"")', '"费用登记"', '""', '""')), GEN)
        auto(ws, rr, 'G', g(ch(f'N({cg("amt")})', f'N({fy("ae")})', '""', '""')), MONEY)
        auto(ws, rr, 'H', g(ch('""', '""', f'N({tz("ap")})', f'-N({zj("net")})')), MONEY)
        prev = 'F8' if k == 1 else f'I{rr - 1}'
        auto(ws, rr, 'I', g(f'{prev}+N(G{rr})-N(H{rr})'), MONEY)
        auto(ws, rr, 'J', g(ch(f'{cg("note")}&""', f'{fy("note")}&""', f'{tz("note")}&""', f'{zj("note")}&""')), GEN)
    for c_ in ('K', 'L'):
        ws.column_dimensions[c_].hidden = True
    lined(ws, f'A{L0}:J{L1}', f'$K{L0}>0')
    plain(ws, L1 + 2, 'A', f'最多列 {N_DZ} 行；超过的分几段对账（改起止日期）。')
    ws.freeze_panes = f'A{L0}'
    landscape(ws)
    ws.print_title_rows = f'{L0 - 1}:{L0 - 1}'
    PRINT[GDZ] = f"'{GDZ}'!$A$1:INDEX('{GDZ}'!$J$1:$J${L1},MAX({L0},{L0}-1+COUNTIF(dzd_skey,\">0\")))"


# ===================================================================== 应付账款
def build_yf(ws, r):
    last = 'K'
    top(ws, '应付账款', last, '每个供应商（水泥厂、砂石料场、外加剂、车队、修理厂…）和员工、个人：应付＝期初＋采购入库＋费用登记－付款－抵债资产抵付（正数＝我们欠他，'
                           '负数＝预付）。本年＝1 月到选的月份。对账看【供应商对账单】。', note_h=44)
    hd = ['单位', '类型', '年初应付', '本年采购、费用', '本年付款', '本年抵付', '月末应付', '本月采购、费用', '本月付款', '本月抵付', '其他往来（押金借支，正＝他欠我们）']
    heads(ws, 4, 'A', hd, height=44)
    widths(ws, {'A': 22, 'B': 8, **{CL(3 + i): 13 for i in range(len(hd) - 2)}, 'K': 16})
    types = ','.join(chr(34) + t + chr(34) for t in DW_TYPES)
    W = lambda k, sign=1: lambda i, x: f'{"-" if sign < 0 else ""}INDEX(wlg_{k},{i})'
    specs = [('A', W('name'), GEN), ('B', lambda i, x: f'IFERROR(CHOOSE(INDEX(wlg_type_i,{i}),{types}),"")', GEN),
             ('C', W('hs', -1), MONEY), ('D', W('buyy'), MONEY), ('E', W('payy'), MONEY), ('F', W('offy'), MONEY), ('G', W('he', -1), MONEY),
             ('H', W('buym'), MONEY), ('I', W('paym'), MONEY), ('J', W('offm'), MONEY), ('K', W('oe'), MONEY)]
    total(ws, 5, 'A', '合计')
    for col_, k, sg in (('C', 'hs', -1), ('D', 'buyy', 1), ('E', 'payy', 1), ('F', 'offy', 1), ('G', 'he', -1), ('H', 'buym', 1),
                        ('I', 'paym', 1), ('J', 'offm', 1), ('K', 'oe', 1)):
        total(ws, 5, col_, f'={"-" if sg < 0 else ""}SUMPRODUCT((wlg_acts=1)*wlg_{k})', MONEY)
    L0 = 6
    rows_list(ws, L0, N_DW, 'wlg_ks', 'M', specs, last)
    ROWS['yf_list'] = L0
    ws.freeze_panes = 'B6'
    landscape(ws)
    PRINT[YF] = f"'{YF}'!$A$1:INDEX('{YF}'!$K$1:$K${L0 + N_DW - 1},MAX({L0},{L0}-1+MAX(wlg_ks)))"


# ===================================================================== 工资汇总
GZ_COLS = [('base', '基本工资'), ('allow', '岗位补贴'), ('piece', '计件工资'), ('bonus', '加班、奖金'), ('ded', '扣款'), ('gross', '应发'),
           ('soc_p', '个人社保'), ('tax', '个税'), ('net', '实发'), ('soc_c', '公司社保'), ('cost', '人工成本')]


def build_gzh(ws, r):
    last = CL(4 + len(GZ_COLS))
    top(ws, '工资汇总', last, '① 每个成本中心的人工成本（应发＋公司社保）：本月、本年；② 每个人本年（1 月到选的月份）的工资，最右是本月实发。工资表红字的行不算。', note_h=30)
    section(ws, 3, '① 按归属（成本中心）', 'A')
    heads(ws, 4, 'A', ['归属', '本月人工成本', '本年人工成本', '本年人数（人次）'], height=30)
    for c_ in range(1, 6):
        rr = 4 + c_
        plain(ws, rr, 'A', USES[c_ - 1])
        auto(ws, rr, 'B', f'=SUMIFS({r.gz("cost")},{r.gz("use_i")},{c_},{r.gz("mi")},本月序)', MONEY)
        auto(ws, rr, 'C', f'=SUMIFS({r.gz("cost")},{r.gz("use_i")},{c_},{mrange(r.gz("mi"), "年起序", "末序")})', MONEY)
        auto(ws, rr, 'D', f'=COUNTIFS({r.gz("use_i")},{c_},{r.gz("ok")},1,{mrange(r.gz("mi"), "年起序", "末序")})', HEADS)
    total(ws, 10, 'A', '合计')
    for col_, fm in (('B', MONEY), ('C', MONEY), ('D', HEADS)):
        total(ws, 10, col_, f'=SUM({col_}5:{col_}9)', fm)
    r2 = 12
    section(ws, r2, '② 每个人（本年）', 'A')
    heads(ws, r2 + 1, 'A', ['姓名', '归属', '月数'] + [h for _, h in GZ_COLS] + ['本月实发'], height=30)
    widths(ws, {'A': 12, 'B': 14, 'C': 7, **{CL(4 + i): 11 for i in range(len(GZ_COLS) + 1)}})
    # hidden helper: each employee's row count this year and the running count
    hc_a, hc_k, hc_i = 'T', 'U', 'V'
    yr = lambda e: f'{r.gz("emp_i")},{e},{r.gz("ok")},1,{mrange(r.gz("mi"), "年起序", "末序")}'
    for e in range(1, N_YG + 1):
        rr = r2 + 2 + e - 1
        helper(ws, rr, hc_a, f'=IF(COUNTIFS({yr(e)})>0,1,0)', INT)
        helper(ws, rr, hc_k, f'={"0" if e == 1 else hc_k + str(rr - 1)}+{hc_a}{rr}', INT)
    L0 = r2 + 2
    cum = f'${hc_k}${L0}:${hc_k}${L0 + N_YG - 1}'
    for k in range(1, N_YG + 1):
        rr = L0 + k - 1
        helper(ws, rr, hc_i, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hc_i}{rr}'
        g = lambda body: f'=IF({i}=0,"",{body})'
        auto(ws, rr, 'A', g(f'INDEX({r.yg("name")},{i})&""'), GEN)
        auto(ws, rr, 'B', g(f'INDEX({r.yg("use")},{i})&""'), GEN)
        auto(ws, rr, 'C', g(f'COUNTIFS({yr(i)})'), HEADS)
        for j, (k_, _) in enumerate(GZ_COLS):
            auto(ws, rr, CL(4 + j), g(f'SUMIFS({r.gz(k_)},{yr(i)})'), MONEY)
        auto(ws, rr, CL(4 + len(GZ_COLS)), g(f'SUMIFS({r.gz("net")},{r.gz("emp_i")},{i},{r.gz("ok")},1,{r.gz("mi")},本月序)'), MONEY)
    for c_ in (hc_a, hc_k, hc_i):
        ws.column_dimensions[c_].hidden = True
    lined(ws, f'A{L0}:{last}{L0 + N_YG - 1}', f'${hc_i}{L0}>0')
    ROWS['gzh_list'] = L0
    ws.freeze_panes = 'B5'
    landscape(ws)
    PRINT[GZH] = f"'{GZH}'!$A$1:INDEX('{GZH}'!${last}$1:${last}${L0 + N_YG - 1},MAX({L0},{L0}-1+MAX({cum})))"


# ===================================================================== 折旧摊销
def build_zjt(ws, r):
    last = 'L'
    top(ws, '折旧摊销', last, '固定资产（次月起提）、长期待摊（当月起摊）：原值、本月、本年的折旧（摊销）、月末累计和净值。提满为止，最后一个月补尾差；处置那个月照提。'
                           '只算到最后一笔记录那个月。', note_h=30)
    hd = ['编号', '名称', '类别', '归属', '车号', '原值', '本月', '本年', '月末累计', '月末净值', '状态', '开账后买的']
    heads(ws, 4, 'A', hd, height=30)
    widths(ws, {'A': 10, 'B': 20, 'C': 9, 'D': 14, 'E': 10, 'F': 13, 'G': 12, 'H': 12, 'I': 13, 'J': 13, 'K': 11, 'L': 9})
    uses = ','.join(chr(34) + t + chr(34) for t in USES)
    Z = lambda k: lambda i, x: f'INDEX(zcd_{k},{i})'
    specs = [('A', Z('no'), GEN), ('B', Z('name'), GEN), ('C', lambda i, x: f'IF(INDEX(zcd_src,{i})=1,"固定资产","长期待摊")', GEN),
             ('D', lambda i, x: f'IFERROR(CHOOSE(INDEX(zcd_use_i,{i}),{uses}),"")', GEN), ('E', Z('veh'), GEN),
             ('F', Z('cost'), MONEY), ('G', Z('depm'), MONEY), ('H', Z('depy'), MONEY),
             ('I', lambda i, x: f'IF(INDEX(zcd_ine,{i})=1,INDEX(zcd_acce,{i}),"")', MONEY),
             ('J', lambda i, x: f'IF(INDEX(zcd_ine,{i})=1,INDEX(zcd_cost,{i})-INDEX(zcd_acce,{i}),"")', MONEY),
             ('K', lambda i, x: f'IF(INDEX(zcd_ine,{i})=0,"本年处置","在用")', GEN),
             ('L', lambda i, x: f'IF(INDEX(zcd_isnew,{i})=1,"是","")', GEN)]
    total(ws, 5, 'A', '合计')
    total(ws, 5, 'F', '=SUMPRODUCT((zcd_ine=1)*zcd_cost)', MONEY)
    total(ws, 5, 'G', '=SUM(zcd_depm)', MONEY)
    total(ws, 5, 'H', '=SUM(zcd_depy)', MONEY)
    total(ws, 5, 'I', '=SUMPRODUCT((zcd_ine=1)*zcd_acce)', MONEY)
    total(ws, 5, 'J', '=F5-I5', MONEY)
    L0 = 6
    rows_list(ws, L0, N_GZC + N_TX, 'zcd_kk', 'N', specs, last)
    ROWS['zjt_list'] = L0
    ws.freeze_panes = 'C6'
    landscape(ws)
    PRINT[ZJT] = f"'{ZJT}'!$A$1:INDEX('{ZJT}'!$L$1:$L${L0 + N_GZC + N_TX - 1},MAX({L0},{L0}-1+MAX(zcd_kk)))"


# ===================================================================== 资金汇总
def build_zjh(ws, r):
    last = 'L'
    top(ws, '资金汇总', last, '① 每个账户：年初、月初、本月收入支出、内部转账转入转出、月末；本年收入支出。② 本月、本年每个收支类别的收入、支出（内部转账不算）。', note_h=30)
    section(ws, 3, '① 每个账户', 'A')
    hd = ['账户', '类型', '年初', '月初', '本月收入', '本月支出', '本月转入', '本月转出', '月末', '本年收入', '本年支出', '本年转入转出（净）']
    heads(ws, 4, 'A', hd, height=36)
    widths(ws, {'A': 18, 'B': 9, **{CL(3 + i): 13 for i in range(len(hd) - 2)}})
    types = ','.join(chr(34) + t + chr(34) for t in ACC_TYPES)
    Z = lambda k: lambda i, x: f'INDEX(zhd_{k},{i})'
    specs = [('A', Z('name'), GEN), ('B', lambda i, x: f'IFERROR(CHOOSE(INDEX(zhd_type_i,{i}),{types}),"")', GEN),
             ('C', Z('bs'), MONEY), ('D', Z('bb'), MONEY), ('E', Z('inm'), MONEY), ('F', Z('outm'), MONEY), ('G', Z('tim'), MONEY),
             ('H', Z('tom'), MONEY), ('I', Z('be'), MONEY), ('J', Z('iny'), MONEY), ('K', Z('outy'), MONEY),
             ('L', lambda i, x: f'INDEX(zhd_tiy,{i})-INDEX(zhd_toy,{i})', MONEY)]
    L0 = 5
    rows_list(ws, L0, N_ACC, 'zhd_kk', 'N', specs, last)
    tr_ = L0 + N_ACC
    total(ws, tr_, 'A', '合计')
    for col_ in 'CDEFGHIJKL':
        total(ws, tr_, col_, f'=SUM({col_}{L0}:{col_}{tr_ - 1})', MONEY)
    ROWS['zjh_acc'] = L0
    ROWS['zjh_tot'] = tr_
    r2 = tr_ + 2
    section(ws, r2, '② 每个收支类别（内部转账不算；分不了类的算「待查」）', 'A')
    heads(ws, r2 + 1, 'A', ['收支类别', '类型', '本月收入', '本月支出', '本年收入', '本年支出'], height=30)
    ctypes = ','.join(chr(34) + t + chr(34) for t in CAT_TYPES)
    T = CT['内部转账']
    for k in range(1, N_CAT + 2):
        rr = r2 + 1 + k
        if k <= N_CAT:
            nm_ = f'INDEX({r.cat("name")},{k})'
            ok = f'TRIM({nm_}&"")<>""'
            crit = f'{r.zj("cat_i")},{k},{r.zj("eff")},"<>{T}",{r.zj("ok")},1'
            lab = f'=IF({ok},{nm_}&"","")'
            typ = f'=IF({ok},IFERROR(CHOOSE(INDEX({r.cat("type_i")},{k}),{ctypes}),""),"")'
        else:
            ok = 'TRUE'
            crit = f'{r.zj("eff")},0,{r.zj("ok")},1'
            lab, typ = '待查（分不了类的）', ''
        auto(ws, rr, 'A', lab, GEN)
        auto(ws, rr, 'B', typ, GEN)
        mm = lambda sign: f'{crit},{r.zj("net")},"{sign}0",{r.zj("mi")},本月序'
        yy = lambda sign: f'{crit},{r.zj("net")},"{sign}0",{mrange(r.zj("mi"), "年起序", "末序")}'
        for col_, body in (('C', f'SUMIFS({r.zj("net")},{mm(">")})'), ('D', f'-SUMIFS({r.zj("net")},{mm("<")})'),
                           ('E', f'SUMIFS({r.zj("net")},{yy(">")})'), ('F', f'-SUMIFS({r.zj("net")},{yy("<")})')):
            auto(ws, rr, col_, f'=IF({ok},{body},"")', MONEY)
    ROWS['zjh_cat'] = r2 + 2
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{r2 + 2 + N_CAT}'


# ===================================================================== 使用说明
def build_sm(ws, r):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 使用说明（报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guidest.REPORT_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
