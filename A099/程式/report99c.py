"""A099 report book, part 3: 销售业绩 (员工、店铺、每个月), 资金汇总 (每个账户、线下收款核对、平台往来在途、按收支类别),
费用明细 (利润表的费用项目、收支类别、平台流水归类 × 每个月), 工资汇总 (本月每个人、本年每个月), 使用说明."""
from openpyxl.formatting.rule import FormulaRule
from rbase99 import *
from report99b import table_head, put_row
import guide99

YR = '">"&年初序'          # 本年＝月序 年初序+1 .. 月末序
YR2 = '"<="&月末序'


def yr(rng):
    return f'{rng},{YR},{rng},{YR2}'


def mon_idx(m):
    return mi_of('选年', m)


def in_range(idx):
    return f'AND({idx}>=1,{idx}<={N_MON},{idx}<=月末序)'


def compact(ws, flag_fn, n, col_flag, col_cum, row0, name):
    """hidden flag + running count (rows row0..row0+n-1) so a list can show only the rows that have something"""
    for i in range(n):
        rr = row0 + i
        helper(ws, rr, col_flag, flag_fn(i + 1), INT)
        helper(ws, rr, col_cum, f'={col_flag}{rr}' if i == 0 else f'={col_cum}{rr - 1}+{col_flag}{rr}', INT)
    ws.column_dimensions[col_flag].hidden = True
    ws.column_dimensions[col_cum].hidden = True
    nm(name, loc(ws.title, col_cum, row0, row0 + n - 1))


def shown(ws, r0, r1, c1, hc):
    ws.conditional_formatting.add(f'A{r0}:{c1}{r1}', FormulaRule(formula=[f'${hc}{r0}>0'], border=BORDER))


# ===================================================================== 销售业绩
def sheet_yj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '销售业绩（开单金额按开单日期、发货金额按发货日期；撤单不算）', 'L')
    ws['A2'] = '="看的月份："&选年&"年"&选月&"月（在【首页】换）　本年＝"&选年&"年 1 月到这个月"'
    ws['A2'].font = F_PLAIN
    ws.freeze_panes = 'B5'
    section(ws, 3, '① 销售员、主播（工资表的业绩也是这样算：零售、经销商、回购按「销售员」，主播业绩按「主播」）')
    cols = [('员工', 12), ('部门', 9), ('本月开单数\n（销售员）', 10), ('零售', 13), ('经销商', 13), ('回购', 12), ('本月开单合计', 14),
            ('主播业绩\n（本月）', 13), ('本年开单合计', 14), ('本年主播业绩', 14), ('本月提成\n（工资表）', 12)]
    table_head(ws, 4, cols, height=40)
    live = 'kd_live,1'
    rows = []
    for e in range(1, N_YG + 1):
        rows.append(e)
    fm = [GEN, GEN, CNT] + [MONEYZ] * 8
    keys = ['n', 'r1', 'r2', 'r3', 'sum', 'an', 'ysum', 'yan', 'comm']
    put_row(ws, 5, ['合计', ''] + [f'=SUM({CL(3 + j)}6:{CL(3 + j)}{6 + N_YG})' for j in range(len(keys))], fm, bold=True)
    for i, e in enumerate(rows):
        rr = 6 + i
        on = f'AND(INDEX(yg_ok,{e})=1,INDEX(yg_name,{e})<>"")'
        sl = f'kd_sl_i,{e},kd_om,月末序,{live}'
        cells = [f'=IF({on},INDEX(yg_name,{e}),"")', f'=IF({on},INDEX(yg_dept,{e}),"")',
                 f'=IF({on},COUNTIFS({sl}),"")',
                 f'=IF({on},SUMIFS(kd_amt,{sl},kd_kd_i,1),"")', f'=IF({on},SUMIFS(kd_amt,{sl},kd_kd_i,2),"")',
                 f'=IF({on},SUMIFS(kd_amt,{sl},kd_kd_i,3),"")', f'=IF({on},SUMIFS(kd_amt,{sl}),"")',
                 f'=IF({on},SUMIFS(kd_amt,kd_an_i,{e},kd_om,月末序,{live}),"")',
                 f'=IF({on},SUMIFS(kd_amt,kd_sl_i,{e},{yr("kd_om")},{live}),"")',
                 f'=IF({on},SUMIFS(kd_amt,kd_an_i,{e},{yr("kd_om")},{live}),"")',
                 f'=IF({on},SUMIFS(gz_comm,gz_e_i,{e},gz_mi,月末序,gz_ok,1),"")']
        put_row(ws, rr, cells, fm)
    rr = 6 + N_YG
    sl = f'kd_sl_i,"<=0",kd_om,月末序,{live}'
    put_row(ws, rr, ['（没填销售员、不在员工表的）', '', f'=COUNTIFS({sl})', f'=SUMIFS(kd_amt,{sl},kd_kd_i,1)',
                     f'=SUMIFS(kd_amt,{sl},kd_kd_i,2)', f'=SUMIFS(kd_amt,{sl},kd_kd_i,3)', f'=SUMIFS(kd_amt,{sl})', '',
                     f'=SUMIFS(kd_amt,kd_sl_i,"<=0",{yr("kd_om")},{live})', '', ''], fm)
    lined(ws, None, 'A', 6, 6 + N_YG, 'A', 'K')
    ROWS['yj_1'] = 5
    r2 = 8 + N_YG
    jump(ws, 3, 'M', '↓ ② 店铺', f"'{ws.title}'!A{r2}")
    section(ws, r2, '② 店铺／渠道（净销售额＝发货金额－平台退款＋改价＋不用开单的到账，就是利润表的营业收入）')
    cols2 = [('店铺', 12), ('类型', 9), ('本月开单数', 10), ('本月开单金额', 14), ('本月发货数', 10), ('本月发货金额', 14), ('本月平台退款\n（扣收入的）', 13),
             ('本月改价', 12), ('本月净销售额', 14), ('本年开单金额', 14), ('本年发货金额', 14), ('本年净销售额', 14)]
    table_head(ws, r2 + 1, cols2, height=40)
    fm2 = [GEN, GEN, CNT, MONEYZ, CNT] + [MONEYZ] * 7
    top = r2 + 3
    put_row(ws, r2 + 2, ['合计', ''] + [f'=SUM({CL(3 + j)}{top}:{CL(3 + j)}{top + N_ST - 1})' for j in range(10)], fm2, bold=True)
    for s in range(1, N_ST + 1):
        rr = top + s - 1
        on = f'INDEX(sd_used,{s})=1'
        sd = lambda k: f'INDEX(sd_{k},{s})'
        ys = (f'SUMIFS(kd_rev,kd_s_i,{s},{yr("kd_sm")})-SUMIFS(tk_amt,tk_ks,{s},{yr("tk_rm")})'
              f'+SUMIFS(gj_amt,gj_s_i,{s},gj_ok,1,{yr("gj_rmi")})+SUMIFS(ls_wv,ls_st,{s},ls_fd,1,{yr("ls_mi")})')
        cells = [f'=IF({on},{sd("name")},"")',
                 f'=IF({on},IF({sd("type")}=0,"",CHOOSE({sd("type")},{",".join(chr(34) + t + chr(34) for t in ST_TYPES)})),"")',
                 f'=IF({on},{sd("n_open")},"")', f'=IF({on},{sd("a_open")},"")', f'=IF({on},{sd("n_ship")},"")',
                 f'=IF({on},{sd("a_ship")},"")', f'=IF({on},{sd("tk_rec")},"")', f'=IF({on},{sd("adj")},"")',
                 f'=IF({on},{sd("a_ship")}-{sd("tk_rec")}+{sd("adj")}+{sd("fd")},"")',
                 f'=IF({on},SUMIFS(kd_amt,kd_s_i,{s},{yr("kd_om")},kd_live,1),"")',
                 f'=IF({on},SUMIFS(kd_rev,kd_s_i,{s},{yr("kd_sm")}),"")', f'=IF({on},{ys},"")']
        put_row(ws, rr, cells, fm2)
    lined(ws, None, 'A', top, top + N_ST - 1, 'A', 'L')
    ROWS['yj_2'] = r2 + 2
    r3 = top + N_ST + 1
    jump(ws, 3, 'O', '↓ ③ 每个月', f"'{ws.title}'!A{r3}")
    section(ws, r3, '③ 每个月（全部店铺；选的年份）')
    ROWS['yj_3'] = r3 + 1
    cols3 = [('月份', 12), ('开单数', 9), ('开单金额', 14), ('发货数', 10), ('发货金额', 14), ('平台退款\n（扣收入的）', 13), ('改价', 12),
             ('净销售额\n（营业收入）', 14), ('毛利', 13), ('毛利率', 9)]
    table_head(ws, r3 + 1, cols3, height=40)
    fm3 = [GEN, CNT, MONEYZ, CNT, MONEYZ, MONEYZ, MONEYZ, MONEYZ, MONEYZ, PCTZ]
    for m in range(1, 13):
        rr = r3 + 1 + m
        idx = mon_idx(m)
        ok = in_range(idx)
        md = lambda k: f'IF({ok},INDEX(md_{k},{idx}),"")'
        cells = [f'=选年&"年{m}月"', md('n_open'), f'=IF({ok},SUMIFS(kd_amt,kd_om,{idx},kd_live,1),"")', md('n_ship'), md('rev'), md('ref'),
                 md('adj'), md('inc'), md('gp'), f'=IF({ok},IF(INDEX(md_inc,{idx})=0,"",INDEX(md_gp,{idx})/INDEX(md_inc,{idx})),"")']
        put_row(ws, rr, [c if c.startswith('=') else '=' + c for c in cells], fm3)
        for j in range(10):
            ws.cell(rr, 1 + j).border = BORDER
    rt = r3 + 14
    put_row(ws, rt, ['本年合计'] + [f'=SUM({CL(2 + j)}{r3 + 2}:{CL(2 + j)}{r3 + 13})' for j in range(8)]
            + [f'=IF(H{rt}=0,"",I{rt}/H{rt})'], fm3, bold=True)
    note(ws, '说明：①开单金额按开单日期算（撤单不算），这是工资表的业绩；②③发货金额按发货日期算（就是收入）。平台退款按订单号对到开单，'
             '已经发货的订单在 MAX(退款日期, 发货日期) 那个月扣；改价在 MAX(改价日期, 发货日期) 那个月算。', 'L', row=rt + 2, height=40)
    page(ws, area=f"'{ws.title}'!$A$1:$L${rt + 2}", rows='1:2')


# ===================================================================== 资金汇总
def sheet_zjh(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '资金汇总（每个账户的余额、本月收支；线下收款核对；平台往来在途）', 'H')
    ws['A2'] = '="看的月份："&选年&"年"&选月&"月（在【首页】换）　内部转账两边都算（转出的账户算支出、转进的算收入）"'
    ws['A2'].font = F_PLAIN
    ws.freeze_panes = 'B5'
    n = N_ACC
    section(ws, 3, '① 每个账户（平台钱包＝期初＋平台流水）')
    cols = [('账户', 16), ('类型', 9), ('年初余额', 14), ('月初余额', 14), ('本月收入', 14), ('本月支出', 14), ('月末余额', 14), ('核对\n（月初＋收－支－月末）', 12)]
    table_head(ws, 4, cols, height=40)
    fm = [GEN, GEN] + [MONEYZ] * 6
    put_row(ws, 5, ['合计', ''] + [f'=SUM({CL(3 + j)}6:{CL(3 + j)}{5 + n})' for j in range(6)], fm, bold=True)
    types = ','.join(chr(34) + t + chr(34) for t in ACC_TYPES)
    for a in range(1, n + 1):
        rr = 5 + a
        on = f'INDEX(zh_used,{a})=1'
        z = lambda k: f'INDEX(zh_{k},{a})'
        cells = [f'=IF({on},{z("name")},"")', f'=IF({on},IF({z("type")}=0,"",CHOOSE({z("type")},{types})),"")',
                 f'=IF({on},{z("by")},"")', f'=IF({on},{z("b0")},"")', f'=IF({on},{z("inm")},"")', f'=IF({on},{z("outm")},"")',
                 f'=IF({on},{z("b1")},"")', f'=IF({on},ROUND({z("b0")}+{z("inm")}-{z("outm")}-{z("b1")},2),"")']
        put_row(ws, rr, cells, fm)
        cf_bad(ws, f'H{rr}', f'AND(ISNUMBER(H{rr}),ABS(N(H{rr}))>=0.005)')
        cf_bad(ws, f'G{rr}', f'AND(ISNUMBER(G{rr}),N(G{rr})<=-0.005,INDEX(zh_type,{a})<>6)')
    lined(ws, None, 'A', 6, 5 + n, 'A', 'H')
    ROWS['zjh_1'] = 5
    r2 = 7 + n
    jump(ws, 3, 'I', '↓ ② 收款核对', f"'{ws.title}'!A{r2}")
    section(ws, r2, '② 线下收款核对（本月：资金台帐记的「销售收款」－开单填的定金、尾款；不是 0 的是收款还没分到订单，或者分错账户）')
    cols2 = [('账户', 16), ('', 9), ('资金台帐\n销售收款、退客户款', 16), ('开单填的\n定金、尾款', 14), ('差额', 14)]
    table_head(ws, r2 + 1, cols2, height=40)
    fm2 = [GEN, GEN, MONEYZ, MONEYZ, MONEYZ]
    top = r2 + 3
    put_row(ws, r2 + 2, ['合计', '', f'=SUM(C{top}:C{top + n})', f'=SUM(D{top}:D{top + n})', f'=C{r2 + 2}-D{r2 + 2}'], fm2, bold=True)
    for a in range(1, n + 1):
        rr = top + a - 1
        on = f'INDEX(zh_used,{a})=1'
        z = lambda k: f'INDEX(zh_{k},{a})'
        put_row(ws, rr, [f'=IF({on},{z("name")},"")', '', f'=IF({on},{z("sk_in")},"")', f'=IF({on},{z("alloc_m")},"")',
                         f'=IF({on},{z("sk_in")}-{z("alloc_m")},"")'], fm2)
    rr = top + n
    na = '(SUMIFS(kd_dep,kd_a1,0,kd_m1,月末序,kd_ok,1)+SUMIFS(kd_bal,kd_a2,0,kd_m2,月末序,kd_ok,1))'
    put_row(ws, rr, ['（开单没填账户的定金、尾款）', '', 0, f'={na}', f'=-{na}'], fm2)
    lined(ws, None, 'A', top, top + n, 'A', 'E')
    ws.cell(r2 + 2, 7, f"=\"月末累计没分到订单的：\"&TEXT('{ZC}'!B{ROWS['zc_pool']},\"#,##0.00\")").font = F_TOTAL
    ROWS['zjh_2'] = r2 + 2
    r3 = top + n + 2
    jump(ws, 3, 'K', '↓ ③ 在途', f"'{ws.title}'!A{r3}")
    section(ws, r3, '③ 平台往来在途（平台流水的提现、充值和资金台帐的「平台往来」要对上；月末不是 0＝提现了银行还没记、或记错店铺）')
    cols3 = [('店铺', 16), ('结算账户', 12), ('本月平台流水\n提现、充值', 15), ('本月资金台帐\n平台往来', 15), ('月末在途\n（累计）', 14)]
    table_head(ws, r3 + 1, cols3, height=40)
    fm3 = [GEN, GEN, MONEYZ, MONEYZ, MONEYZ]
    top3 = r3 + 3
    put_row(ws, r3 + 2, ['合计', '', f'=SUM(C{top3}:C{top3 + N_ST})', f'=SUM(D{top3}:D{top3 + N_ST})', f'=SUM(E{top3}:E{top3 + N_ST})'],
            fm3, bold=True)
    pt = CT['平台往来']
    for s in range(1, N_ST + 1):
        rr = top3 + s - 1
        on = f'AND(INDEX(sd_used,{s})=1,INDEX(sd_type,{s})>=1,INDEX(sd_type,{s})<=4)'
        sd = lambda k: f'INDEX(sd_{k},{s})'
        put_row(ws, rr, [f'=IF({on},{sd("name")},"")', f'=IF(AND({on},{sd("acc")}>0),INDEX(ac_name,{sd("acc")}),"")',
                         f'=IF({on},{sd("wd")},"")', f'=IF({on},SUMIFS(zj_net,zj_eff,{pt},zj_s_i,{s},zj_mi,月末序),"")',
                         f'=IF({on},{sd("transit")},"")'], fm3)
        cf_remind(ws, f'E{rr}', f'AND(ISNUMBER(E{rr}),ABS(N(E{rr}))>=0.005)')
    rr = top3 + N_ST
    put_row(ws, rr, ['（资金台帐平台往来没填店铺）', '', 0, f'=SUMIFS(zj_net,zj_eff,{pt},zj_s_i,0,zj_mi,月末序)',
                     f'=-SUMIFS(zj_net,zj_eff,{pt},zj_s_i,0,{le("zj_mi", "月末序")})'], fm3)
    lined(ws, None, 'A', top3, top3 + N_ST, 'A', 'E')
    ROWS['zjh_3'] = r3 + 2
    r4 = top3 + N_ST + 2
    jump(ws, 3, 'M', '↓ ④ 按收支类别', f"'{ws.title}'!A{r4}")
    section(ws, r4, '④ 资金台帐按收支类别（本月、本年；平台流水不在这里，看【费用明细】③）')
    cols4 = [('收支类别', 16), ('类型', 9), ('本月收入', 14), ('本月支出', 14), ('本年收入', 14), ('本年支出', 14)]
    table_head(ws, r4 + 1, cols4, height=30)
    fm4 = [GEN, GEN] + [MONEYZ] * 4
    top4 = r4 + 3
    put_row(ws, r4 + 2, ['合计', ''] + [f'=SUM({CL(3 + j)}{top4}:{CL(3 + j)}{top4 + N_CAT})' for j in range(4)], fm4, bold=True)
    ctypes = ','.join(chr(34) + t + chr(34) for t in CAT_TYPES)
    for k in range(1, N_CAT + 1):
        rr = top4 + k - 1
        on = f'AND(INDEX(ca_catok,{k})=1,INDEX(ca_name,{k})<>"")'
        base = f'zj_cat_i,{k},zj_ok,1'
        cells = [f'=IF({on},INDEX(ca_name,{k}),"")',
                 f'=IF({on},IF(INDEX(ca_cattype,{k})=0,"",CHOOSE(INDEX(ca_cattype,{k}),{ctypes})),"")',
                 f'=IF({on},SUMIFS(zj_net,{base},zj_mi,月末序,zj_net,">0"),"")', f'=IF({on},-SUMIFS(zj_net,{base},zj_mi,月末序,zj_net,"<0"),"")',
                 f'=IF({on},SUMIFS(zj_net,{base},{yr("zj_mi")},zj_net,">0"),"")', f'=IF({on},-SUMIFS(zj_net,{base},{yr("zj_mi")},zj_net,"<0"),"")']
        put_row(ws, rr, cells, fm4)
    rr = top4 + N_CAT
    base = 'zj_cat_i,"<=0",zj_ok,1'
    put_row(ws, rr, ['（没选类别、类别不对的）', '', f'=SUMIFS(zj_net,{base},zj_mi,月末序,zj_net,">0")',
                     f'=-SUMIFS(zj_net,{base},zj_mi,月末序,zj_net,"<0")', f'=SUMIFS(zj_net,{base},{yr("zj_mi")},zj_net,">0")',
                     f'=-SUMIFS(zj_net,{base},{yr("zj_mi")},zj_net,"<0")'], fm4)
    lined(ws, None, 'A', top4, top4 + N_CAT, 'A', 'F')
    ROWS['zjh_4'] = r4 + 2
    note(ws, '说明：①余额＝期初＋资金台帐（内部转账转出减、转进加）＋平台流水（平台钱包）；②线下订单每一单收了多少在【销售开单】填定金、尾款（账户、日期），'
             '资金台帐照银行流水记「销售收款」（可以一天一笔），两边按账户、月份比；③平台提现到银行：平台流水记「提现」，资金台帐记「平台往来」（填店铺），'
             '两边加起来是 0。', 'H', row=rr + 2, height=52)
    page(ws, area=f"'{ws.title}'!$A$1:$H${rr + 2}", rows='1:2')


# ===================================================================== 费用明细
FY_ITEMS = [('现付成本（零星采购、补件）', 'c1', 1), ('平台扣点（订单结算的差额）', 'f', 1), ('平台服务费、补贴（流水、资金台帐）', 'i2', 1),
            ('推广费（千川、直播充值）', 'i3', 1), ('运费', 'i4', 1), ('礼品及售后', 'i5', 1), ('工资（销售）', 'w1', 1), ('工资外奖励提成', 'i6', 1),
            ('其他销售费用', 'i7', 1), ('工资（管理）', 'w2', 1), ('房租水电', 'i8', 1), ('办公及其他管理费用', 'i9', 1), ('财务费用', 'i10', 1),
            ('税金及附加', 'i11', 1), ('营业外支出', 'i14', 1), ('所得税', 'i15', 1)]
FY_INC = [('其他收入（待确认）', 'i12'), ('营业外收入', 'i13')]


def sheet_fym(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '费用明细（每个月：利润表的费用项目、收支类别、平台流水归类）', 'O')
    ws['A2'] = '="看的年份："&选年&"年（到"&选月&"月；在【首页】换）　金额：费用为正数"'
    ws['A2'].font = F_PLAIN
    widths(ws, {'A': 36, 'B': 13, 'C': 14, **{CL(3 + j): 11 for j in range(1, 13)}})
    ws.freeze_panes = 'B4'
    hdr = ['项目', '本月', '本年累计'] + [f'{m}月' for m in range(1, 13)]

    def heads_at(row):
        for j, h in enumerate(hdr):
            head(ws, row, CL(1 + j), h)
        ws.row_dimensions[row].height = 22

    def month_cells(fn):
        """fn(idx) -> amount of month idx; returns cells 本月、本年、1..12 月"""
        cur = f'=IF(月可算=1,{fn("月末序")},0)'
        cells = [cur, None]
        for m in range(1, 13):
            idx = mon_idx(m)
            cells.append(f'=IF({in_range(idx)},{fn(idx)},"")')
        return cells

    section(ws, 3, '① 利润表的费用项目（跟利潤表一样）')
    ROWS['fym_1'] = 5
    heads_at(4)
    r = 5
    first = r
    for text, k, _ in FY_ITEMS:
        cells = month_cells(lambda idx, k=k: f'INDEX(md_{k},{idx})')
        cells[1] = f'={LG_sum(k)}'
        plain(ws, r, 'A', text)
        for j, f in enumerate(cells):
            c = ws.cell(r, 2 + j, f)
            c.number_format = MONEYZ
            c.border = BORDER
            c.font = F_AUTO
        r += 1
    total(ws, r, 'A', '费用合计')
    for j in range(14):
        L_ = CL(2 + j)
        total(ws, r, L_, f'=IF(COUNT({L_}{first}:{L_}{r - 1})=0,"",SUM({L_}{first}:{L_}{r - 1}))', MONEYZ)
    ROWS['fym_total'] = r
    r += 1
    for text, k in FY_INC:
        cells = month_cells(lambda idx, k=k: f'INDEX(md_{k},{idx})')
        cells[1] = f'={LG_sum(k)}'
        plain(ws, r, 'A', text + '（收入）')
        for j, f in enumerate(cells):
            c = ws.cell(r, 2 + j, f)
            c.number_format = MONEYZ
            c.border = BORDER
            c.font = F_AUTO
        r += 1
    # ② 收支类别
    r += 1
    r2 = r
    jump(ws, 1, 'P', '↓ ② 收支类别', f"'{ws.title}'!A{r2}")
    section(ws, r2, '② 收支类别（资金台帐＋应付登记；只列现付成本、费用、其他收入、税费类；收入类是正数）')
    heads_at(r2 + 1)
    hc_f, hc_c = 'AA', 'AB'
    top = r2 + 2
    ROWS['fym_2'] = top
    compact(ws, lambda k: f'=IF(AND(INDEX(ca_catok,{k})=1,INDEX(ca_name,{k})<>"",INDEX(ca_catitem,{k})>0),1,0)', N_CAT, hc_f, hc_c, top,
            '报费用类别累计')
    for i in range(N_CAT):
        rr = top + i
        helper(ws, rr, 'AC', f'=IFERROR(MATCH({i + 1},报费用类别累计,0),0)', INT)
        K = f'$AC{rr}'
        sign = f'IF(OR(INDEX(ca_catitem,{K})={INCOME_ITEMS[0]},INDEX(ca_catitem,{K})={INCOME_ITEMS[1]}),1,-1)'

        def amt(idx, K=K, sign=sign):
            return f'{sign}*(SUMIFS(zj_net,zj_cat_i,{K},zj_mi,{idx},zj_eff,">=5")-SUMIFS(yf_amt,yf_cat_i,{K},yf_mi,{idx},yf_ok,1))'

        def amt_y(K=K, sign=sign):
            return (f'{sign}*(SUMIFS(zj_net,zj_cat_i,{K},{yr("zj_mi")},zj_eff,">=5")'
                    f'-SUMIFS(yf_amt,yf_cat_i,{K},{yr("yf_mi")},yf_ok,1))')
        cells = [f'=IF({K}=0,"",INDEX(ca_name,{K}))', f'=IF({K}=0,"",IF(月可算=1,{amt("月末序")},0))', f'=IF({K}=0,"",{amt_y()})']
        for m in range(1, 13):
            idx = mon_idx(m)
            cells.append(f'=IF({K}=0,"",IF({in_range(idx)},{amt(idx)},""))')
        for j, f in enumerate(cells):
            c = ws.cell(rr, 1 + j, f)
            c.number_format = GEN if j == 0 else MONEYZ
            c.font = F_AUTO
    ws.column_dimensions['AC'].hidden = True
    shown(ws, top, top + N_CAT - 1, 'O', 'AC')
    # ③ 平台流水归类
    r3 = top + N_CAT + 1
    jump(ws, 1, 'R', '↓ ③ 平台流水', f"'{ws.title}'!A{r3}")
    section(ws, r3, '③ 平台流水按归类（钱包变动：进钱包为正、出钱包为负；货款到账、退款、提现、保证金不是费用，一起列出来对数）')
    heads_at(r3 + 1)
    rr = r3 + 2
    first3 = rr
    for k in list(range(1, len(LS_CLS))) + [0]:
        text = LS_CLS[k - 1] if k else '未归类（待查）'

        def lsamt(idx, k=k):
            return f'SUMIFS(ls_wv,ls_cl,{k},ls_mi,{idx},ls_sv,1)'
        cells = [f'=IF(月可算=1,{lsamt("月末序")},0)', f'=SUMIFS(ls_wv,ls_cl,{k},{yr("ls_mi")},ls_sv,1)']
        for m in range(1, 13):
            idx = mon_idx(m)
            cells.append(f'=IF({in_range(idx)},{lsamt(idx)},"")')
        plain(ws, rr, 'A', text)
        for j, f in enumerate(cells):
            c = ws.cell(rr, 2 + j, f)
            c.number_format = MONEYZ
            c.border = BORDER
            c.font = F_AUTO
        rr += 1
    total(ws, rr, 'A', '钱包变动合计')
    for j in range(14):
        L_ = CL(2 + j)
        total(ws, rr, L_, f'=IF(COUNT({L_}{first3}:{L_}{rr - 1})=0,"",SUM({L_}{first3}:{L_}{rr - 1}))', MONEYZ)
    ROWS['fym_3'] = r3 + 2
    note(ws, '说明：①跟利润表的费用一样（平台扣点＝平台订单结算以后应收－已收的差额，记在结算那个月；工资按工资表的应发合计）；②是资金台帐、应付登记按'
             '收支类别加起来的（不含平台流水、平台扣点、工资表）；③平台流水每一类的钱包变动（推广费、服务费、运费险、赔付、补贴、贴息、其他收入支出进利润表，'
             '货款到账、退款冲订单，提现、充值跟资金台帐对，保证金算资产）。', 'O', row=rr + 2, height=52)
    page(ws, area=f"'{ws.title}'!$A$1:$O${rr + 2}", rows='1:4')


def LG_sum(k):
    from ledger99 import md_sum
    return md_sum(k, '年初序', '月末序')


# ===================================================================== 工资汇总
GZH_COLS = [('姓名', 'name', 10, GEN), ('部门', 'dept', 8, GEN), ('基本工资', 'base', 11, MONEYZ), ('出勤天数', 'att', 8, CNT),
            ('请假天数', 'leave', 8, CNT), ('零售业绩', 'p_rt', 12, MONEYZ), ('经销商业绩', 'p_dl', 12, MONEYZ), ('回购业绩', 'p_rb', 12, MONEYZ),
            ('主播业绩', 'p_an', 12, MONEYZ), ('退款扣业绩', 'p_ref', 11, MONEYZ), ('提成', 'comm', 11, MONEYZ), ('加班工资', 'ot', 10, MONEYZ),
            ('全勤奖', 'fullb', 9, MONEYZ), ('其他补贴', 'allow', 9, MONEYZ), ('扣款\n（迟到、请假、其他）', 'ded', 12, MONEYZ),
            ('应发合计', 'gross', 12, MONEYZ), ('预支扣回', 'adv', 11, MONEYZ), ('实发工资', 'net', 12, MONEYZ),
            ('预支借支余额\n（月末，正数＝欠公司）', 'or', 14, MONEYZ)]


def sheet_gzh(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(GZH_COLS))
    title(ws, '工资汇总（本月每个人；本年每个月的应发）', last)
    ws['A2'] = '="看的月份："&选年&"年"&选月&"月（在【首页】换）　按【工资表】这个月的那一行"'
    ws['A2'].font = F_PLAIN
    ws.freeze_panes = 'B5'
    section(ws, 3, '① 本月每个人（工资表有这个人这个月的那一行才列）')
    table_head(ws, 4, [(h, w) for h, _, w, _ in GZH_COLS], height=44)
    fm = [f for _, _, _, f in GZH_COLS]
    n = N_YG
    top = 6
    compact(ws, lambda e: f'=IF(COUNTIFS(gz_e_i,{e},gz_mi,月末序,gz_ok,1)>0,1,0)', n, 'AA', 'AB', top, '报工资人累计')
    put_row(ws, 5, ['合计', ''] + [f'=SUM({CL(3 + j)}{top}:{CL(3 + j)}{top + n - 1})' for j in range(len(GZH_COLS) - 2)], fm, bold=True)
    for i in range(n):
        rr = top + i
        helper(ws, rr, 'AC', f'=IFERROR(MATCH({i + 1},报工资人累计,0),0)', INT)
        E = f'$AC{rr}'

        def gz(k, E=E):
            return f'SUMIFS(gz_{k},gz_e_i,{E},gz_mi,月末序,gz_ok,1)'
        cells = []
        for _, k, _, _ in GZH_COLS:
            if k == 'name':
                v = f'INDEX(yg_name,{E})'
            elif k == 'dept':
                v = f'INDEX(yg_dept,{E})'
            elif k == 'ded':
                v = f'{gz("late")}+{gz("lv")}+{gz("oth")}'
            elif k == 'or':
                v = f'INDEX(wl_or1,{N_DW}+{E})'
            else:
                v = gz(k)
            cells.append(f'=IF({E}=0,"",{v})')
        put_row(ws, rr, cells, fm)
    ws.column_dimensions['AC'].hidden = True
    shown(ws, top, top + n - 1, last, 'AC')
    ROWS['gzh_1'] = 5
    r2 = top + n + 1
    jump(ws, 3, CL(len(GZH_COLS) + 1), '↓ ② 本年每个月', f"'{ws.title}'!A{r2}")
    section(ws, r2, '② 本年每个月的应发合计（工资表）')
    hdr = ['姓名', '本年合计'] + [f'{m}月' for m in range(1, 13)]
    for j, h in enumerate(hdr):
        head(ws, r2 + 1, CL(1 + j), h)
    top2 = r2 + 3
    ROWS['gzh_2'] = top2
    compact(ws, lambda e: f'=IF(COUNTIFS(gz_e_i,{e},{yr("gz_mi")},gz_ok,1)>0,1,0)', n, 'AD', 'AE', top2, '报工资人年累计')
    put_row(ws, r2 + 2, ['合计'] + [f'=SUM({CL(2 + j)}{top2}:{CL(2 + j)}{top2 + n - 1})' for j in range(13)], [GEN] + [MONEYZ] * 13, bold=True)
    for i in range(n):
        rr = top2 + i
        helper(ws, rr, 'AF', f'=IFERROR(MATCH({i + 1},报工资人年累计,0),0)', INT)
        E = f'$AF{rr}'
        cells = [f'=IF({E}=0,"",INDEX(yg_name,{E}))', f'=IF({E}=0,"",SUMIFS(gz_gross,gz_e_i,{E},{yr("gz_mi")},gz_ok,1))']
        for m in range(1, 13):
            idx = mon_idx(m)
            cells.append(f'=IF({E}=0,"",IF({in_range(idx)},SUMIFS(gz_gross,gz_e_i,{E},gz_mi,{idx},gz_ok,1),""))')
        put_row(ws, rr, cells, [GEN] + [MONEYZ] * 13)
    ws.column_dimensions['AF'].hidden = True
    shown(ws, top2, top2 + n - 1, 'N', 'AF')
    r3 = top2 + n + 1
    section(ws, r3, '③ 应付工资（月末）')
    ROWS['gzh_3'] = r3
    items = [('本月工资费用（销售）', '=IF(月可算=1,INDEX(md_w1,月末序),0)'), ('本月工资费用（管理）', '=IF(月可算=1,INDEX(md_w2,月末序),0)'),
             ('本月预支扣回', '=SUMIFS(gz_adv,gz_mi,月末序,gz_ok,1)'),
             ('本月资金台帐发工资', f'=-SUMIFS(zj_net,zj_eff,{CT["发工资"]},zj_mi,月末序)'),
             ('月末应付工资（资产负债表）', f"='{ZC}'!B{ROWS['zc_wage']}")]
    for i, (text, f) in enumerate(items):
        plain(ws, r3 + 1 + i, 'A', text)
        ws.merge_cells(f'A{r3 + 1 + i}:C{r3 + 1 + i}')
        c = ws.cell(r3 + 1 + i, 4, f)
        c.number_format = MONEYZ
        c.border = BORDER
        c.font = F_TOTAL if i == len(items) - 1 else F_AUTO
    end = r3 + len(items)
    note(ws, '说明：应发合计＝基本工资＋提成＋加班＋全勤＋补贴－迟到缺卡－请假－其他扣款，记这个月的工资费用（员工表「工资计入」销售费用或管理费用）；'
             '实发＝应发－预支扣回；应付工资＝期初＋应发－预支扣回－资金台帐「发工资」。预支借支余额是资金台帐记的预支借支减掉工资表扣回的（正数＝员工还欠公司）。',
             last, row=end + 2, height=40)
    page(ws, area=f"'{ws.title}'!$A$1:${last}${end + 2}", rows='1:2')


# ===================================================================== 使用说明
def sheet_sm(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 使用说明（报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide99.REPORT_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(15, 15 * (1 + int(_width(line) // 118)))
            x += 1
        x += 1
    page(ws, landscape=False, area=f"'{ws.title}'!$A$1:$B${x}")


def _width(s):
    return sum(2 if ord(ch) > 255 else 1 for ch in s)
