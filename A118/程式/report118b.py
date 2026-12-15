"""A118 report book, part b: 经营分析 (with charts), 维修单回款, 应收账款, 客户对账单, 应付账款, 供应商对账单."""
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from rbase118 import *
from ledger118 import M, colof
from ledger118b import md_sum

T = CT


def dv_sel(ws, ref, formula):
    d = DataValidation(type='list', formula1=formula, allow_blank=True)
    d.showErrorMessage = False
    ws.add_data_validation(d)
    d.add(ref)


NO_TOTAL = ('days', 'age', 'rate', 'n', 'rate_u', 'pct')


def table(ws, cols, r_head, r0, n, cum, hc, body, total_row=None, wrap_h=44, start=1):
    """a list: header at r_head, rows r0..r0+n−1 show the k-th row whose running count `cum` reaches k; body(key, i) → formula.
    cols: (key, header, width, fmt). total_row: 合计 of the money / count columns (above the list)."""
    for j, (k, h, w, f) in enumerate(cols):
        L_ = CL(start + j)
        head(ws, r_head, L_, h)
        ws.column_dimensions[L_].width = max(ws.column_dimensions[L_].width or 0, w)
    ws.row_dimensions[r_head].height = wrap_h
    for k in range(1, n + 1):
        rr = r0 + k - 1
        helper(ws, rr, hc, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hc}{rr}'
        for j, (key, h, w, f) in enumerate(cols):
            c = ws.cell(rr, start + j, f'=IF({i}=0,"",{body(key, i)})')
            c.number_format = f or GEN
            c.font = F_AUTO
    ws.column_dimensions[hc].hidden = True
    lined(ws, CL(start), r0, r0 + n - 1, CL(start), CL(start + len(cols) - 1))
    if total_row:
        c = ws.cell(total_row, start, '合计')
        c.font, c.fill, c.border = F_TOTAL, FILL_TOTAL, BORDER
        for j, (key, h, w, f) in enumerate(cols):
            L_ = CL(start + j)
            if f in (MONEYZ, MONEY, CNT) and j > 0 and key not in NO_TOTAL:
                total(ws, total_row, L_, f'=SUM({L_}{r0}:{L_}{r0 + n - 1})', f)
            elif j > 0:
                total(ws, total_row, L_)
    return CL(start + len(cols) - 1)


def btype_name(x):
    return chooser(BTYPES, f'MAX(1,{x})')


# ===================================================================== 经营分析
def sheet_jy(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=报账套名&"　汽修经营分析　"&期间名', 'N')
    note(ws, '① 按业务类型（事故维修分保险、自费；保养；维修）：完工的维修单台次、产值（维修单合计金额，工时和配件不分开）、配件成本（领料成本按车牌对到维修单）、'
             '配件毛利（产值－配件成本，没扣人工和费用）、单车产值、回款（收修车的钱按维修单算到月末：已收、还欠）。② 按付款方（保险公司、挂账单位、自费）。'
             '③ 选的那年每个月（利润表口径）。④ 保险管理费、外勤绩效。下面三张图跟着首页选的年月变。', 'N', height=56)
    _w = {'A': 18, **{CL(c): 12 for c in range(2, 15)}}
    widths(ws, _w)
    # ① 按业务类型
    section(ws, 4, '① 按业务类型（本月：完工在选的那个月的；本年：1 月到选的月份）')
    hdr = ['业务类型', '本月台次', '本月产值', '本月配件成本', '本月配件毛利', '毛利率', '单车产值',
           '本年台次', '本年产值', '本年配件成本', '本年配件毛利', '毛利率', '本年已收', '本年还欠']
    heads(ws, 5, 'A', hdr, height=36)
    mo = 'dd_mi,本月序'
    yr = between('dd_mi', '年起序', '末序')

    def block(r_first, labels, crit):
        rows = []
        for j, lab in enumerate(labels):
            rr = r_first + j
            rows.append(rr)
            plain(ws, rr, 'A', lab)
            cr = crit(j)
            for col_, f, fm in (('B', f'COUNTIFS({cr},{mo})', CNT), ('C', f'SUMIFS(dd_amt,{cr},{mo})', MONEYZ),
                                ('D', f'SUMIFS(dd_cost,{cr},{mo})', MONEYZ), ('E', f'C{rr}-D{rr}', MONEYZ),
                                ('F', div(f'E{rr}', f'C{rr}'), PCTZ), ('G', div(f'C{rr}', f'B{rr}'), MONEYZ),
                                ('H', f'COUNTIFS({cr},{yr})', CNT), ('I', f'SUMIFS(dd_amt,{cr},{yr})', MONEYZ),
                                ('J', f'SUMIFS(dd_cost,{cr},{yr})', MONEYZ), ('K', f'I{rr}-J{rr}', MONEYZ),
                                ('L', div(f'K{rr}', f'I{rr}'), PCTZ), ('M', f'SUMIFS(dd_got,{cr},{yr})', MONEYZ),
                                ('N', f'SUMIFS(dd_due,{cr},{yr})', MONEYZ)):
                auto(ws, rr, col_, '=' + f, fm)
        tr_ = r_first + len(labels)
        total(ws, tr_, 'A', '合计')
        for col_ in 'BCDEHIJKMN':
            fm = CNT if col_ in 'BH' else MONEYZ
            total(ws, tr_, col_, f'=SUM({col_}{r_first}:{col_}{tr_ - 1})', fm)
        total(ws, tr_, 'F', '=' + div(f'E{tr_}', f'C{tr_}'), PCTZ)
        total(ws, tr_, 'G', '=' + div(f'C{tr_}', f'B{tr_}'), MONEYZ)
        total(ws, tr_, 'L', '=' + div(f'K{tr_}', f'I{tr_}'), PCTZ)
        return rows, tr_
    rows1, t1 = block(6, BTYPES, lambda j: f'dd_tc,{j + 1}')
    ROWS['jy1'] = (6, t1)
    # ② 按付款方
    r2 = t1 + 2
    section(ws, r2, '② 按付款方（保险公司付的、挂账单位月结的、自费的）')
    heads(ws, r2 + 1, 'A', ['付款方'] + hdr[1:], height=36)
    rows2, t2 = block(r2 + 2, ['保险公司', '挂账单位', '自费（散客、客户…）'], lambda j: f'dd_kind,{j + 1}')
    ROWS['jy2'] = (r2 + 2, t2)
    # ③ 每个月
    r3 = t2 + 2
    section(ws, r3, '③ 选的那年每个月（利润表口径：完工那个月算收入）')
    mh = ['月份', '台次'] + BTYPES + ['产值合计', '营业收入', '毛利', '净利润', '收修车的钱']
    heads(ws, r3 + 1, 'A', mh, height=36)
    m0 = r3 + 2
    for m in range(1, 13):
        rr = m0 + m - 1
        mi = f'(年基序+{m})'
        plain(ws, rr, 'A', f'{m}月')
        keys = ['cnt', 'r1', 'r2', 'r3', 'r4', 'r5']
        for j, k in enumerate(keys):
            fm = CNT if k == 'cnt' else MONEYZ
            auto(ws, rr, CL(2 + j), f'=IF(OR({mi}>末序,{mi}<1),"",{md_sum(k, mi, mi)})', fm)
        auto(ws, rr, 'H', f'=IF(OR({mi}>末序,{mi}<1),"",SUM(C{rr}:G{rr}))', MONEYZ)
        for j, k in enumerate(['rev', 'gross', 'np', 'cash']):
            auto(ws, rr, CL(9 + j), f'=IF(OR({mi}>末序,{mi}<1),"",{md_sum(k, mi, mi)})', MONEYZ)
    mt = m0 + 12
    total(ws, mt, 'A', '全年')
    for c in range(2, 13):
        total(ws, mt, CL(c), f'=SUM({CL(c)}{m0}:{CL(c)}{mt - 1})', CNT if c == 2 else MONEYZ)
    ROWS['jy3'] = (m0, mt)
    # ④ 保险管理费、外勤绩效
    r4 = mt + 2
    section(ws, r4, '④ 保险管理费、外勤绩效')
    items = [('本年保险公司转入的管理费', '=SUMIFS(zj_gin,' + between('zj_mi', '年起序', '末序') + ')'),
             ('本年退回保险公司的', '=SUMIFS(zj_gout,' + between('zj_mi', '年起序', '末序') + ')'),
             ('月末还没退回的（保险管理费表）', '=SUMIFS(wl_mE,wl_mE,">0")'),
             ('超过提醒天数还没退的', '=SUMIFS(zj_gin,zj_du,"<="&(月末日-报管理费天数),zj_mi,">=1")'
                                    '-SUMIFS(zj_gret,zj_du,"<="&(月末日-报管理费天数),zj_mi,">=1")'),
             ('本月外勤接的车（台次）', '=COUNTIFS(wb_pmi,本月序,wb_e,">0")'),
             ('本月外勤绩效合计', '=SUMIFS(wb_perfu,wb_pmi,本月序)'),
             ('本月扣的客户返点＋施救费', '=SUMIFS(wb_reb,wb_pmi,本月序,wb_e,">0")+SUMIFS(wb_res,wb_pmi,本月序,wb_e,">0")')]
    for j, (lab, f) in enumerate(items):
        rr = r4 + 1 + j
        ws.merge_cells(f'A{rr}:C{rr}')
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'D', f, CNT if '台次' in lab else MONEYZ)
    ROWS['jy4'] = r4 + 1
    # 图
    rc = r4 + len(items) + 3
    ch = BarChart()
    ch.type = 'col'
    ch.grouping = 'stacked'
    ch.overlap = 100
    ch.title = '每个月的维修产值（按业务类型）'
    ch.y_axis.title = '元'
    data = Reference(ws, min_col=3, max_col=7, min_row=r3 + 1, max_row=m0 + 11)
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=m0, max_row=m0 + 11))
    ch.height, ch.width = 8, 17
    ws.add_chart(ch, f'A{rc}')
    pie = PieChart()
    pie.title = '本年产值（按业务类型）'
    pie.add_data(Reference(ws, min_col=9, min_row=5, max_row=10), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=6, max_row=10))
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = False
    pie.dataLabels.showCatName = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLeaderLines = False
    pie.height, pie.width = 8, 11
    ws.add_chart(pie, f'H{rc}')
    ln = LineChart()
    ln.title = '每个月的营业收入、毛利、净利润'
    ln.add_data(Reference(ws, min_col=9, max_col=11, min_row=r3 + 1, max_row=m0 + 11), titles_from_data=True)
    ln.set_categories(Reference(ws, min_col=1, min_row=m0, max_row=m0 + 11))
    ln.height, ln.width = 8, 17
    ws.add_chart(ln, f'A{rc + 17}')
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:$N${rc + 34}")


# ===================================================================== 维修单回款
HK_COLS = [('du', '完工日期', 12, DATE), ('doc', '单号', 16, GEN), ('plate', '车牌', 11, GEN), ('owner', '车主', 12, GEN),
           ('payer', '付款方', 18, GEN), ('btype', '业务类型', 15, GEN), ('amt', '产值\n（维修单合计）', 13, MONEYZ),
           ('got', '已收', 13, MONEYZ), ('due', '还欠\n（负数＝多收）', 13, MONEYZ), ('age', '完工几天', 9, CNT), ('wq', '外勤', 9, GEN),
           ('state', '状态', 9, GEN)]


def sheet_hk(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(HK_COLS))
    title(ws, '="维修单回款　至"&TEXT(月末日,"yyyy-m-d")', last)
    label(ws, 'A3', '付款方（空＝全部）')
    ws.merge_cells('B3:C3')
    sel(ws, 'B3')
    label(ws, 'D3', '只看还欠的（是）')
    sel(ws, 'E3')
    dv_sel(ws, 'B3', '=L_报单位')
    dv_sel(ws, 'E3', '"是"')
    ws.merge_cells(f'F3:{last}3')
    c = ws['F3']
    c.value = ('=IF(回_单位序<0,"付款方不在往来单位表",IF(COUNTIF(dd_hkc,">0")>' + str(N_OLIST) +
               ',"只列了前 ' + str(N_OLIST) + ' 张（选一个付款方，或只看还欠的）",""))')
    c.font = F_WARN
    note(ws, '每张完工的维修单（汽修_销售导入）收了多少、还欠多少（算到首页选的那个月月底）：资金流水收修车的钱填了车牌或单号的，先算到那张单（单号对得上，'
             '或者这台车完工在收钱以前最近的一张）；没填的按付款方先欠先还（先冲开账时欠的，再按完工先后冲）。列出选的那年完工的和以前还欠的。', last, row=2, height=44)
    body = lambda k, i: {
        'du': f'INDEX(dd_du,{i})', 'doc': f'MID(INDEX(dd_dk,{i}),2,99)', 'plate': f'MID(INDEX(dd_pk,{i}),2,99)',
        'owner': f'INDEX(dd_owner,{i})', 'payer': f'INDEX(dw_name,MAX(1,INDEX(dd_pu,{i})))',
        'btype': btype_name(f'INDEX(dd_tc,{i})'), 'amt': f'INDEX(dd_amt,{i})', 'got': f'INDEX(dd_got,{i})', 'due': f'INDEX(dd_due,{i})',
        'age': f'IF(INDEX(dd_due,{i})>0.005,INDEX(dd_age,{i}),"")', 'wq': f'INDEX(dd_wq,{i})',
        'state': (f'IF(INDEX(dd_due,{i})<-0.005,"多收",IF(INDEX(dd_due,{i})<=0.005,"已收清",'
                  f'IF(INDEX(dd_age,{i})>INDEX(dw_days_u,MAX(1,INDEX(dd_pu,{i}))),"超账期",IF(INDEX(dd_got,{i})>0.005,"部分收","未收"))))')}[k]
    table(ws, HK_COLS, 5, 7, N_OLIST, 'dd_hkc', CL(len(HK_COLS) + 2), body, total_row=6)
    cf_bad(ws, f'L7:L{6 + N_OLIST}', 'L7="超账期"')
    cf_remind(ws, f'L7:L{6 + N_OLIST}', 'L7="多收"')
    ws.freeze_panes = 'C7'
    helper(ws, 2, CL(len(HK_COLS) + 3), f'=MAX(7,6+MIN({N_OLIST},COUNTIF(dd_hkc,">0")))', INT)
    ws.column_dimensions[CL(len(HK_COLS) + 3)].hidden = True
    ROWS['hk'] = 7
    hc = CL(len(HK_COLS) + 3)
    page(ws, rows='5:5', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${6 + N_OLIST},'{ws.title}'!${hc}$2)")
    cf_first(ws)


# ===================================================================== 应收账款
YSR_COLS = [('name', '单位', 20, GEN), ('type', '类型', 9, GEN), ('days', '账期\n（天）', 6, CNT), ('hY', '年初余额', 13, MONEYZ),
            ('sy', '本年维修产值', 13, MONEYZ), ('ry', '本年收款\n（含优惠）', 13, MONEYZ), ('oth', '其他增减\n（登记、退款…）', 12, MONEYZ),
            ('hE', '月末余额\n（负数＝预收）', 13, MONEYZ), ('a1', '30 天以内', 12, MONEYZ), ('a2', '31～60 天', 12, MONEYZ),
            ('a3', '61～90 天', 12, MONEYZ), ('a4', '90 天以上', 12, MONEYZ), ('unp0', '开账时欠的\n还没收', 12, MONEYZ),
            ('rest', '其他\n（登记、预收…）', 12, MONEYZ), ('over', '超过账期\n没收的', 12, MONEYZ), ('mE', '保险管理费\n还没退的', 12, MONEYZ)]


def sheet_ysr(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(YSR_COLS))
    title(ws, '="应收账款（保险公司、挂账单位、客户）　"&期间名&"月末"', last)
    note(ws, '客户、挂账单位、保险公司、挂靠修理厂：年初欠多少、选的那年修了多少（维修单完工的）、收了多少、月末还欠多少（负数＝预收）。账龄按维修单完工日期'
             '（维修单回款的还欠），开账时欠的单独一栏；「其他」＝应收应付登记、退款、预收这些没对到维修单的。超过账期＝完工超过往来单位的账期还没收的。'
             '保险公司另列还没退回的管理费（不是我们的钱，要退回去）。', last, height=44)

    def body(k, i):
        if k == 'type':
            return chooser(DW_TYPES, f'MAX(1,INDEX(dw_type_i,{i}))')
        if k == 'days':
            return f'INDEX(dw_days_u,{i})'
        if k == 'oth':
            return f'INDEX(wl_hE,{i})-(INDEX(wl_hY,{i})+INDEX(wl_sy,{i})-INDEX(wl_ry,{i}))'
        if k == 'rest':
            return (f'INDEX(wl_hE,{i})-(INDEX(wl_a1,{i})+INDEX(wl_a2,{i})+INDEX(wl_a3,{i})+INDEX(wl_a4,{i})+INDEX(wl_unp0,{i}))')
        if k == 'mE':
            return f'IF(INDEX(dw_type_i,{i})=3,INDEX(wl_mE,{i}),"")'
        if k == 'name':
            return f'INDEX(dw_name,{i})'
        return f'INDEX(wl_{k},{i})'
    table(ws, YSR_COLS, 4, 6, N_PLIST, 'wl_arc', CL(len(YSR_COLS) + 2), body, total_row=5)
    ws.freeze_panes = 'B6'
    cf_bad(ws, f'O6:O{5 + N_PLIST}', 'AND(ISNUMBER(O6),O6>0.005)')
    hc = CL(len(YSR_COLS) + 3)
    helper(ws, 2, hc, f'=MAX(6,5+MAX(wl_arc))', INT)
    ws.column_dimensions[hc].hidden = True
    ROWS['ysr'] = 6
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${5 + N_PLIST},'{ws.title}'!${hc}$2)")
    cf_first(ws)


# ===================================================================== 应付账款（供应商、其他往来、借款）
YF_COLS = [('name', '单位', 20, GEN), ('type', '类型', 9, GEN), ('pY', '年初应付\n（负数＝预付）', 13, MONEYZ),
           ('by', '本年进货\n（入库、补录）', 13, MONEYZ), ('yy', '本年登记应付\n（外修费等）', 13, MONEYZ), ('py', '本年付款\n（含优惠）', 13, MONEYZ),
           ('oth', '其他增减\n（退款、维修单…）', 12, MONEYZ), ('pE', '月末应付\n（负数＝预付）', 13, MONEYZ)]
YO_COLS = [('name', '单位', 20, GEN), ('type', '类型', 9, GEN), ('oY', '年初\n（正＝他欠我们）', 13, MONEYZ),
           ('chg', '本年变动', 13, MONEYZ), ('oE', '月末\n（正＝他欠我们）', 13, MONEYZ)]
DK_COLS = [('id', '贷款号', 12, GEN), ('lender', '出借方', 16, GEN), ('principal', '本金', 13, MONEYZ), ('rate', '年利率', 8, '0.00%'),
           ('n', '期数', 6, CNT), ('rem0', '开账时\n剩余本金', 13, MONEYZ), ('lb', '借入', 13, MONEYZ), ('lp', '已还本金', 13, MONEYZ),
           ('intr', '已付利息', 12, MONEYZ), ('rem', '月末剩余本金', 13, MONEYZ)]


def _party_body(k, i):
    if k == 'name':
        return f'INDEX(dw_name,{i})'
    if k == 'type':
        return chooser(DW_TYPES, f'MAX(1,INDEX(dw_type_i,{i}))')
    if k == 'pY':
        return f'-INDEX(wl_hY,{i})'
    if k == 'pE':
        return f'-INDEX(wl_hE,{i})'
    if k == 'yy':
        return f'-INDEX(wl_yy,{i})'
    if k == 'oth':
        return f'-INDEX(wl_hE,{i})-(-INDEX(wl_hY,{i})+INDEX(wl_by,{i})-INDEX(wl_yy,{i})-INDEX(wl_py,{i}))'
    if k == 'chg':
        return f'INDEX(wl_oE,{i})-INDEX(wl_oY,{i})'
    return f'INDEX(wl_{k},{i})'


def sheet_yf(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(YF_COLS))
    title(ws, '="应付账款（供应商、外修厂…）　"&期间名&"月末"', last)
    note(ws, '供应商、外修厂、股东、其他：年初欠多少（负数＝预付）、选的那年进了多少货（汽修_采购导入、补录）、登记的应付（外修费、答应返的点…）、付了多少，'
             '月末还欠多少。押金、借出借入和借款在【往来借款】。', last, height=40)
    table(ws, YF_COLS, 4, 6, N_PLIST, 'wl_apc', CL(len(YF_COLS) + 2), _party_body, total_row=5)
    ws.freeze_panes = 'B6'
    hc = CL(len(YF_COLS) + 3)
    helper(ws, 2, hc, f'=MAX(6,5+MAX(wl_apc))', INT)
    ws.column_dimensions[hc].hidden = True
    ROWS['yf'] = 6
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${5 + N_PLIST},'{ws.title}'!${hc}$2)")


N_OLIST2 = 40 if SMALL else 200     # 往来借款①最多列几家


def sheet_wj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    s2 = len(YO_COLS) + 2                     # 借款从这一栏起（中间空一栏）
    last = CL(s2 + len(DK_COLS) - 1)
    title(ws, '="其他往来、借款　"&期间名&"月末"', last)
    note(ws, '左边：押金、借出借入、代收代付（资金流水「往来款」，往来单位期初其他往来），正＝他欠我们（其他应收），负＝我们欠他（其他应付）。'
             '右边：借款——贷款台账每一笔（借入、按台账拆的本金、利息），和没有台账的借款（期初余额、资金流水借款没填贷款号的）。', last, height=40)
    section(ws, 3, '① 其他往来')
    table(ws, YO_COLS, 4, 6, N_OLIST2, 'wl_oc', CL(s2 + len(DK_COLS) + 1), _party_body, total_row=5)
    section(ws, 3, '② 借款', CL(s2))
    up = upto('zj_mi', '末序')

    def body3(k, i):
        if k in ('id', 'lender', 'principal', 'rate', 'n', 'rem0'):
            return f'INDEX(dk_{k},{i})'
        if k in ('lb', 'lp', 'intr'):
            return f'SUMIFS(zj_{k},zj_lr,{i},{up})'
        return f'ROUND(INDEX(dk_rem0,{i})+SUMIFS(zj_lb,zj_lr,{i},{up})-SUMIFS(zj_lp,zj_lr,{i},{up}),2)'
    nd = N_DK
    table(ws, DK_COLS, 4, 6, nd, 'dk_lc', CL(s2 + len(DK_COLS) + 2), body3, total_row=5, start=s2)
    ws.column_dimensions[CL(s2 - 1)].width = 2
    z = 6 + nd
    L0, LJ = CL(s2), CL(s2 + len(DK_COLS) - 1)
    plain(ws, z, L0, '没有台账的借款（期初余额＋资金流水借款没填贷款号的）')
    ws.merge_cells(f'{L0}{z}:{CL(s2 + len(DK_COLS) - 2)}{z}')
    auto(ws, z, LJ, f'=ROUND(SUMIFS(qc_amt,qc_ok,1,qc_it,5)+SUMIFS(zj_lb,zj_lr,0,{up})-SUMIFS(zj_lp,zj_lr,0,{up}),2)', MONEYZ)
    total(ws, z + 1, L0, '借款合计（＝资产负债表的借款）')
    ws.merge_cells(f'{L0}{z + 1}:{CL(s2 + len(DK_COLS) - 2)}{z + 1}')
    total(ws, z + 1, LJ, f'={LJ}5+{LJ}{z}', MONEYZ)
    ROWS['wj'] = dict(r0=6, s2=s2, z=z)
    hc = CL(s2 + len(DK_COLS) + 3)
    helper(ws, 2, hc, f'=MAX({z + 1},5+MAX(wl_oc))', INT)
    ws.column_dimensions[hc].hidden = True
    ws.freeze_panes = 'A6'
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${max(z + 1, 5 + N_OLIST2)},'{ws.title}'!${hc}$2)")


# ===================================================================== 对账单（客户、供应商）
ST_COLS = [('date', '日期', 12, DATE), ('kind', '类型', 14, GEN), ('doc', '单号', 16, GEN), ('item', '车牌／品名', 16, GEN),
           ('memo', '摘要', 30, GEN), ('inc', '增加', 14, MONEYZ), ('dec', '减少', 14, MONEYZ), ('bal', '余额', 15, MONEY)]


def _h_at(u, op, d):
    """往来 h of unit u for dates op d (op '<' or '<='): opening h0 + every source by date"""
    return (f'INDEX(wl_h0,{u})+SUMIFS(xs_amt,xs_pu,{u},xs_ok,1,xs_date,"{op}"&{d})+SUMIFS(ys_hamt,ys_p,{u},ys_du,"{op}"&{d})'
            f'-SUMIFS(cg_amt,cg_p,{u},cg_ok,1,cg_date,"{op}"&{d})-SUMIFS(bl_ap,bl_p,{u},bl_du,"{op}"&{d})'
            f'-SUMIFS(zj_hn,zj_pu,{u},zj_du,"{op}"&{d})')


def sheet_stmt(ws, kind):
    """kind 'kd' 客户对账单 (余额＝他欠我们) or 'gd' 供应商对账单 (余额＝我们欠他)"""
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(ST_COLS))
    pre = '客' if kind == 'kd' else '供'
    sign = '' if kind == 'kd' else '-'
    u, a, b = f'{pre}_单位序', f'{pre}_起', f'{pre}_止'
    who = '客户对账单' if kind == 'kd' else '供应商对账单'
    title(ws, f'=报账套名&"　{who}　"&IF({u}>0,INDEX(dw_name,{u}),"")&"　"&TEXT({a},"yyyy-m-d")&"～"&TEXT({b},"yyyy-m-d")', last)
    label(ws, 'A3', '单位')
    sel(ws, 'B3')
    label(ws, 'C3', '起始日期')
    sel(ws, 'D3', DATE)
    label(ws, 'E3', '截止日期')
    sel(ws, 'F3', DATE)
    dv_sel(ws, 'B3', '=L_报单位')
    ws.merge_cells(f'G3:{last}3')
    c = ws['G3']
    dflt = '应收账款第一个单位' if kind == 'kd' else '应付账款第一个单位'
    c.value = f'=IF({u}=0,"单位不在往来单位表","单位空着＝{dflt}，日期空着＝首页那个月")'
    c.font = F_NOTE
    if kind == 'kd':
        txt = ('维修单（汽修_销售导入，完工日期）、应收应付登记、收付款（资金流水），按日期排；余额＝他欠我们（负数＝预收）。'
               '同一天先维修单、登记，收款最后。')
        inc_h, dec_h, bal_h = '增加\n（他欠我们的）', '减少\n（收到的、优惠）', '余额\n（正＝他欠我们）'
    else:
        txt = ('入库单（汽修_采购导入）、补录调整、应收应付登记、付款（资金流水），按日期排；余额＝我们欠他（负数＝预付）。')
        inc_h, dec_h, bal_h = '增加\n（我们欠他的）', '减少\n（付给他的、优惠）', '余额\n（正＝我们欠他）'
    note(ws, txt, last, row=2, height=30)
    x = 5
    before = f'IF({u}<=0,0,ROUND({sign}({_h_at(u, "<", a)}),2))'
    after = f'IF({u}<=0,0,ROUND({sign}({_h_at(u, "<=", b)}),2))'
    r_head = x + 4
    r0 = r_head + 1
    n = N_STMT
    labels = [('期初余额', f'={before}'), ('本期增加', f'=SUM(F{r0}:F{r0 + n - 1})'), ('本期减少', f'=SUM(G{r0}:G{r0 + n - 1})'),
              ('期末余额', f'={after}')]
    for j, (lab, f) in enumerate(labels):
        col_ = CL(1 + 2 * j)
        plain(ws, x, col_, lab).font = F_TOTAL
        c = auto(ws, x, CL(2 + 2 * j), f, MONEY)
        c.font = F_TOTAL
        c.alignment = Alignment(horizontal='right', vertical='center', shrink_to_fit=True)
    plain(ws, x + 1, 'A', '期末大写')
    ws.merge_cells(start_row=x + 1, start_column=2, end_row=x + 1, end_column=6)
    neg = '（他欠我们的是负数：预收）' if kind == 'kd' else '（我们欠他的是负数：预付）'
    c = ws.cell(x + 1, 2, f'=IF(H{x}<0,"{neg}","")&{cn_upper(f"ABS(H{x})")}')
    c.font = F_TOTAL
    chk = ws.cell(x + 1, 7, f'=IF(ABS(B{x}+D{x}-F{x}-H{x})>0.005,"明细只列了前 {n} 行","")')
    chk.font = F_WARN
    ws.merge_cells(start_row=x + 1, start_column=7, end_row=x + 1, end_column=8)
    plain(ws, x + 2, 'A', '对方确认（签章）：')
    plain(ws, x + 2, 'E', '日期：')
    plain(ws, x + 2, 'F', '　　年　　月　　日')
    for j, (k, h, w, f) in enumerate(ST_COLS):
        hh = {'inc': inc_h, 'dec': dec_h, 'bal': bal_h}.get(k, h)
        head(ws, r_head, CL(1 + j), hh)
        ws.column_dimensions[CL(1 + j)].width = w
    ws.row_dimensions[r_head].height = 44
    srcs = [('xs', '维修单'), ('ys', '登记'), ('cg', '入库单'), ('bl', '补录'), ('zj', '收付款')]
    pfx = 'kd' if kind == 'kd' else 'gd'
    for k in range(1, n + 1):
        rr = r0 + k - 1
        key, s_, i = f'INDEX({pfx}_key,{k})', f'INDEX({pfx}_src,{k})', f'INDEX({pfx}_row,{k})'
        pick = lambda *v: f'CHOOSE(MAX(1,{s_}),' + ','.join(v) + ')'
        date = f'INT({key}/100000)'
        kindt = pick(f'"维修单（"&{btype_name(f"INDEX(xs_tc,{i})")}&"）"', f'IF(INDEX(ys_kind_i,{i})=1,"登记应收","登记应付")', '"入库单"',
                     f'{chooser(BL_KINDS, f"MAX(1,INDEX(bl_kind_i,{i}))")}',
                     f'IF(INDEX(zj_eff,{i})={T["收款"]},"收款","付款")&IF(INDEX(zj_dsc,{i})<>0,"（含优惠 "&TEXT(INDEX(zj_dsc,{i}),"0.00")&"）","")')
        doc = pick(f'MID(INDEX(xs_dk,{i}),2,99)', f'INDEX(ys_doc,{i})', f'MID(INDEX(cg_dkc,{i}),2,99)', f'INDEX(bl_doc,{i})', '""')
        item = pick(f'MID(INDEX(xs_pk,{i}),2,99)', f'INDEX(ys_ref,{i})', f'INDEX(cg_item,{i})', f'INDEX(bl_item,{i})', f'INDEX(zj_ref,{i})')
        memo = pick(f'INDEX(xs_owner,{i})', f'INDEX(ys_memo,{i})', '""', '""', f'INDEX(zj_memo,{i})&"（"&INDEX(zj_acct,{i})&"）"')
        delta = pick(f'INDEX(xs_otot,{i})', f'INDEX(ys_hamt,{i})', f'-INDEX(cg_otot,{i})', f'-INDEX(bl_ap,{i})', f'-INDEX(zj_hn,{i})')
        helper(ws, rr, 'J', f'=IF({key}=0,0,{sign}({delta}))', MONEY)
        prev_bal = f'$B${x}' if k == 1 else f'H{rr - 1}'
        vals = {'date': date, 'kind': kindt, 'doc': doc, 'item': item, 'memo': memo,
                'inc': f'IF(J{rr}>0,J{rr},"")', 'dec': f'IF(J{rr}<0,-J{rr},"")', 'bal': f'ROUND({prev_bal}+J{rr},2)'}
        for j, (k2, h, w, f) in enumerate(ST_COLS):
            c = ws.cell(rr, 1 + j, f'=IF({key}=0,"",{vals[k2]})')
            c.number_format = f
            c.font = F_AUTO
    ws.column_dimensions['J'].hidden = True
    lined(ws, 'A', r0, r0 + n - 1, 'A', last)
    helper(ws, 2, 'K', f'=MAX({r0},{r0}+COUNTIF({pfx}_key,">0")-1)', INT)
    ws.column_dimensions['K'].hidden = True
    ROWS[pfx] = dict(x=x, r0=r0)
    page(ws, landscape=False, rows=f'{r_head}:{r_head}',
         area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${r0 + n - 1},'{ws.title}'!$K$2)")
