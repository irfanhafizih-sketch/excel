"""A118 report book, part c: 保险管理费, 外勤绩效, 工资汇总, 费用明细, 资金汇总, 配件库存, 使用说明."""
from rbase118 import *
from ledger118b import md_sum
from report118b import table, dv_sel, btype_name
import guide118

T = CT
N_INS = 20 if SMALL else 40         # 保险管理费①最多几家保险公司
N_GX = 20 if SMALL else 60          # ③对不上的退回最多列几笔
N_EMP = 30 if SMALL else 60         # 外勤绩效、工资汇总按人的最多几个人
N_GZL = 40 if SMALL else 100        # 工资汇总本月最多几行


# ===================================================================== 保险管理费
GL1_COLS = [('name', '保险公司', 20, GEN), ('mY', '年初还没退', 13, MONEYZ), ('giy', '本年转入', 13, MONEYZ), ('goy', '本年退回', 13, MONEYZ),
            ('mE', '月末还没退', 13, MONEYZ), ('late', '超过提醒天数\n还没退的', 14, MONEYZ)]
GL2_COLS = [('du', '转入日期', 12, DATE), ('ins', '保险公司', 18, GEN), ('kk', '车牌／编号', 14, GEN), ('memo', '摘要', 26, GEN),
            ('gin', '转入', 13, MONEYZ), ('gret', '已退回', 13, MONEYZ), ('left', '还没退', 13, MONEYZ), ('days', '已经几天', 9, CNT),
            ('state', '状态', 12, GEN)]
GL3_COLS = [('du', '退回日期', 12, DATE), ('ins', '保险公司', 18, GEN), ('kk', '车牌／编号', 14, GEN), ('gx', '多退的\n（对不上转入）', 14, MONEYZ)]


def sheet_gl(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(max(len(GL2_COLS), len(GL1_COLS) + 1 + len(GL3_COLS)))
    title(ws, '="保险管理费（保险公司转入、以后要退回的）　至"&TEXT(月末日,"yyyy-m-d")', last)
    note(ws, '保险公司转入的管理费不是收入，记成欠保险公司的钱，退回去就冲掉。资金流水「收-保险管理费」「支-退保险管理费」填保险公司和车牌（或编号）：同一个保险公司、'
             '同一个车牌／编号先进先退（车牌／编号空着的退回先冲开账时还没退的）。① 每家保险公司；② 每一笔转入退了多少、还剩多少（选的那年转入的，和以前还没退完的）；'
             '③ 退的比转入多、对不上的（车牌／编号写得不一样？）。超过【基础资料】提醒天数（默认 60 天）还没退的标红。', last, height=56)
    section(ws, 3, '① 每家保险公司')
    late = lambda i: (f'SUMIFS(zj_gin,zj_pu,{i},zj_du,"<="&(月末日-报管理费天数),zj_mi,">=1")'
                      f'-SUMIFS(zj_gret,zj_pu,{i},zj_du,"<="&(月末日-报管理费天数),zj_mi,">=1")')
    body1 = lambda k, i: f'INDEX(dw_name,{i})' if k == 'name' else late(i) if k == 'late' else f'INDEX(wl_{k},{i})'
    table(ws, GL1_COLS, 4, 6, N_INS, 'wl_mc', 'R', body1, total_row=5)
    cf_bad(ws, f'F6:F{5 + N_INS}', 'AND(ISNUMBER(F6),F6>0.005)')
    # ③ 对不上的（放在右边）
    s3 = len(GL1_COLS) + 2
    section(ws, 3, '③ 对不上的退回', CL(s3))
    zi = lambda k, i, t=False: f'INDEX(zj_{k},{i})' + ('&""' if t else '')
    body3 = lambda k, i: {'du': zi('du', i), 'ins': f'INDEX(dw_name,MAX(1,{zi("pu", i)}))',
                          'kk': f'IF({zi("kk", i)}="","（空）",MID({zi("kk", i)},2,99))', 'gx': zi('gx', i)}[k]
    table(ws, GL3_COLS, 4, 6, N_GX, 'zj_gxc', 'S', body3, total_row=5, start=s3)
    # ② 每一笔转入
    x = 6 + max(N_INS, N_GX) + 1
    section(ws, x, '② 每一笔转入')
    body2 = lambda k, i: {
        'du': zi('du', i), 'ins': f'INDEX(dw_name,MAX(1,{zi("pu", i)}))', 'kk': f'IF({zi("kk", i)}="","",MID({zi("kk", i)},2,99))',
        'memo': zi('memo', i, True), 'gin': zi('gin', i), 'gret': zi('gret', i), 'left': f'ROUND({zi("gin", i)}-{zi("gret", i)},2)',
        'days': f'IF({zi("gin", i)}-{zi("gret", i)}>0.005,月末日-{zi("du", i)},"")',
        'state': (f'IF({zi("gin", i)}-{zi("gret", i)}<=0.005,"已退完",IF(月末日-{zi("du", i)}>报管理费天数,"超过天数没退",'
                  f'IF({zi("gret", i)}>0.005,"退了一部分","还没退")))')}[k]
    r_head = x + 1
    table(ws, GL2_COLS, r_head, x + 3, N_GLIST, 'zj_glc', 'T', body2, total_row=x + 2)
    cf_bad(ws, f'I{x + 3}:I{x + 2 + N_GLIST}', f'I{x + 3}="超过天数没退"')
    ROWS['gl'] = dict(r1=6, r2=x + 3, r3=6, s3=s3)
    helper(ws, 2, 'U', f'=MAX({x + 3},{x + 2}+MAX(zj_glc))', INT)
    for c_ in 'RSTU':
        ws.column_dimensions[c_].hidden = True
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${x + 2 + N_GLIST},'{ws.title}'!$U$2)")
    cf_first(ws)


# ===================================================================== 外勤绩效
WQ1_COLS = [('name', '外勤', 12, GEN), ('n', '台次', 7, CNT), ('base', '计绩效产值', 14, MONEYZ), ('gross', '应提\n（产值×比例）', 13, MONEYZ),
            ('reb', '客户返点', 12, MONEYZ), ('res', '施救费', 12, MONEYZ), ('perf', '外勤绩效', 13, MONEYZ),
            ('gz', '工资表里的\n外勤绩效', 13, MONEYZ), ('diff', '差额\n（工资表－绩效）', 13, MONEYZ)]
WQ2_COLS = [('rd', '接车日期', 12, DATE), ('plate', '车牌', 11, GEN), ('doc', '单号', 16, GEN), ('fd', '完工日期', 12, DATE),
            ('payer', '付款方', 16, GEN), ('btype', '业务类型', 15, GEN), ('emp', '外勤', 9, GEN), ('base', '计绩效产值', 13, MONEYZ),
            ('rate_u', '比例', 7, '0.0%'), ('gross', '应提\n（产值×比例）', 12, MONEYZ), ('reb', '客户返点', 11, MONEYZ),
            ('res', '施救费', 11, MONEYZ), ('perf', '外勤绩效', 12, MONEYZ)]


def sheet_wq(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(WQ2_COLS))
    title(ws, '="外勤绩效　"&期间名', last)
    label(ws, 'A3', '外勤（空＝全部）')
    ws.merge_cells('B3:C3')
    sel(ws, 'B3')
    dv_sel(ws, 'B3', '=L_报外勤')
    ws.merge_cells(f'D3:{last}3')
    c = ws['D3']
    c.value = '=IF(外_员工序<0,"这个人不在员工表","")'
    c.font = F_WARN
    note(ws, '外勤绩效（每台车）＝计绩效产值（默认＝维修单产值）×比例（默认 5%）－客户返点－施救费（资金流水「支-业务费」「支-背车费」填了这台车的车牌）。'
             '按【维修单补充】的绩效月份（默认＝完工那个月）算。① 选的那个月每个外勤，跟工资表的外勤绩效对一下；② 那个月每台车怎么算的；'
             '③ 选的那年每个月。', last, row=2, height=44)
    up_m = 'wb_pmi,本月序'
    s1 = 4
    section(ws, s1, '① 本月每个外勤')

    def body1(k, i):
        if k == 'name':
            return f'INDEX(yg_name,{i})'
        if k == 'n':
            return f'COUNTIFS(wb_e,{i},{up_m})'
        if k == 'gross':
            return (f'SUMIFS(wb_perfu,wb_e,{i},{up_m})+SUMIFS(wb_reb,wb_e,{i},{up_m})+SUMIFS(wb_res,wb_e,{i},{up_m})')
        if k == 'perf':
            return f'SUMIFS(wb_perfu,wb_e,{i},{up_m})'
        if k == 'gz':
            return f'SUMIFS(gz_perf,gz_e,{i},gz_mi,本月序,gz_ok,1)'
        if k == 'diff':
            return f'ROUND(SUMIFS(gz_perf,gz_e,{i},gz_mi,本月序,gz_ok,1)-SUMIFS(wb_perfu,wb_e,{i},{up_m}),2)'
        return f'SUMIFS(wb_{k},wb_e,{i},{up_m})'
    table(ws, WQ1_COLS, s1 + 1, s1 + 3, N_EMP, 'yg_wqc', 'Q', body1, total_row=s1 + 2)
    cf_remind(ws, f'I{s1 + 3}:I{s1 + 2 + N_EMP}', f'AND(ISNUMBER(I{s1 + 3}),ABS(I{s1 + 3})>0.005)')
    # ③ 本年每个月（放在 ① 下面）
    s3 = s1 + 3 + N_EMP + 1
    section(ws, s3, '③ 选的那年每个月的外勤绩效（工资表的外勤）')
    heads(ws, s3 + 1, 'A', ['外勤'] + [f'{m}月' for m in range(1, 13)] + ['全年'], height=24)
    for k in range(1, N_EMP + 1):
        rr = s3 + 1 + k
        helper(ws, rr, 'R', f'=IFERROR(MATCH({k},yg_xcum,0),0)', INT)
        i = f'$R{rr}'
        ws.cell(rr, 1, f'=IF({i}=0,"",INDEX(yg_name,{i}))').font = F_AUTO
        for m in range(1, 13):
            mi = f'(年基序+{m})'
            c = ws.cell(rr, 1 + m, f'=IF(OR({i}=0,{mi}>末序,{mi}<1),"",SUMIFS(wb_perfu,wb_e,{i},wb_pmi,{mi}))')
            c.number_format, c.font = MONEYZ, F_AUTO
        c = ws.cell(rr, 14, f'=IF({i}=0,"",SUM(B{rr}:M{rr}))')
        c.number_format, c.font = MONEYZ, F_AUTO
    lined(ws, 'A', s3 + 2, s3 + 1 + N_EMP, 'A', 'N')
    # ② 本月每台车
    s2 = s3 + 2 + N_EMP + 1
    section(ws, s2, '② 本月每台车（选了外勤就只看他的）')
    w = lambda k, i, t=False: f'INDEX(wb_{k},{i})' + ('&""' if t else '')
    body2 = lambda k, i: {
        'rd': w('du', i), 'plate': w('plate', i, True), 'doc': f'MID({w("mdocf", i)},2,99)', 'fd': f'IF({w("fdate", i)}=0,"",{w("fdate", i)})',
        'payer': w('payer', i, True), 'btype': w('btype', i, True), 'emp': w('emp', i, True), 'base': w('base', i),
        'rate_u': w('rate_u', i), 'gross': f'ROUND({w("base", i)}*{w("rate_u", i)},2)', 'reb': w('reb', i), 'res': w('res', i),
        'perf': w('perfu', i)}[k]
    table(ws, WQ2_COLS, s2 + 1, s2 + 3, N_WLIST, 'wb_wlc', 'S', body2, total_row=s2 + 2)
    cf_bad(ws, f'M{s2 + 3}:M{s2 + 2 + N_WLIST}', f'AND(ISNUMBER(M{s2 + 3}),M{s2 + 3}<0)')
    ROWS['wq'] = dict(r1=s1 + 3, r3=s3 + 2, r2=s2 + 3)
    helper(ws, 2, 'T', f'=MAX({s2 + 3},{s2 + 2}+MAX(wb_wlc))', INT)
    for c_ in 'QRST':
        ws.column_dimensions[c_].hidden = True
    ws.freeze_panes = 'B4'
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${s2 + 2 + N_WLIST},'{ws.title}'!$T$2)")
    cf_first(ws)


# ===================================================================== 工资汇总
GZ1_COLS = [('name', '姓名', 10, GEN), ('post', '岗位', 9, GEN), ('to', '计入', 9, GEN), ('base', '基本工资', 11, MONEYZ),
            ('perf', '外勤绩效', 11, MONEYZ), ('allow', '生活补贴', 11, MONEYZ), ('other', '加班其他', 11, MONEYZ),
            ('deduct', '扣款', 10, MONEYZ), ('gross', '应发', 12, MONEYZ), ('ssp', '社保（个人）', 11, MONEYZ), ('tax', '个税', 10, MONEYZ),
            ('net', '实发', 12, MONEYZ), ('ssc', '社保（公司）', 11, MONEYZ), ('cost', '人工成本', 12, MONEYZ)]
GZ2_COLS = [('name', '姓名', 10, GEN), ('w0', '开账时欠的', 12, MONEYZ), ('net', '开账以来\n实发', 13, MONEYZ),
            ('paid', '开账以来\n发给他的', 13, MONEYZ), ('owe', '月末还欠他', 12, MONEYZ)]


def sheet_gzh(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(GZ1_COLS))
    title(ws, '="工资汇总　"&期间名', last)
    note(ws, '① 选的那年每个月：人工成本按工资计入（营业成本＝车间人工、销售费用、管理费用），已发＝资金流水「支-工资社保」「支-应付生活补贴」（发工资类）。'
             '② 每个人到月末：开账时欠的＋开账以来的实发（工资表）－发给他的（资金流水往来单位填了他名字的）＝还欠他；社保、个税（个人和公司的）'
             '－没填名字的发工资、交社保＝还没交的。两项加起来＝资产负债表应付职工薪酬。③ 选的那个月的工资表。', last, height=44)
    section(ws, 3, '① 选的那年每个月')
    heads(ws, 4, 'A', ['月份', '车间人工\n（营业成本）', '销售费用\n（外勤、前台）', '管理费用', '人工成本合计', '已发'], height=36)
    for m in range(1, 13):
        rr = 4 + m
        mi = f'(年基序+{m})'
        plain(ws, rr, 'A', f'{m}月')
        for j, k in enumerate(['lab1', 'lab2', 'lab3']):
            auto(ws, rr, CL(2 + j), f'=IF(OR({mi}>末序,{mi}<1),"",{md_sum(k, mi, mi)})', MONEYZ)
        auto(ws, rr, 'E', f'=IF(OR({mi}>末序,{mi}<1),"",SUM(B{rr}:D{rr}))', MONEYZ)
        auto(ws, rr, 'F', f'=IF(OR({mi}>末序,{mi}<1),"",SUMIFS(zj_wg,zj_mi,{mi}))', MONEYZ)
    total(ws, 17, 'A', '全年')
    for c_ in 'BCDEF':
        total(ws, 17, c_, f'=SUM({c_}5:{c_}16)', MONEYZ)
    # ② 每个人
    s2 = 19
    section(ws, s2, '② 每个人到月末还欠多少工资')
    up_g, up_z = upto('gz_mi', '末序'), upto('zj_mi', '末序')
    body2 = lambda k, i: {'name': f'INDEX(yg_name,{i})', 'w0': f'INDEX(yg_w0,{i})', 'net': f'SUMIFS(gz_net,gz_e,{i},{up_g})',
                          'paid': f'SUMIFS(zj_wg,zj_e,{i},{up_z})',
                          'owe': f'ROUND(INDEX(yg_w0,{i})+SUMIFS(gz_net,gz_e,{i},{up_g})-SUMIFS(zj_wg,zj_e,{i},{up_z}),2)'}[k]
    table(ws, GZ2_COLS, s2 + 1, s2 + 3, N_EMP, 'yg_cum', 'Q', body2, total_row=s2 + 2)
    z = s2 + 3 + N_EMP
    plain(ws, z, 'A', '社保、个税（个人＋公司）－没填名字的发工资、交社保')
    ws.merge_cells(f'A{z}:B{z}')
    auto(ws, z, 'C', f'=SUMIFS(gz_ssp,{up_g})+SUMIFS(gz_tax,{up_g})+SUMIFS(gz_ssc,{up_g})', MONEYZ)
    auto(ws, z, 'D', f'=SUMIFS(zj_wg,zj_e,"<=0",{up_z})', MONEYZ)
    auto(ws, z, 'E', f'=ROUND(C{z}-D{z},2)', MONEYZ)
    total(ws, z + 1, 'A', '应付职工薪酬合计（＝资产负债表）')
    ws.merge_cells(f'A{z + 1}:D{z + 1}')
    total(ws, z + 1, 'E', f'=E{s2 + 2}+E{z}', MONEYZ)
    # ③ 本月工资表
    s3 = z + 3
    section(ws, s3, '③ 选的那个月的工资表')
    g = lambda k, i: f'INDEX(gz_{k},{i})'
    body3 = lambda k, i: {'name': f'INDEX(yg_name,MAX(1,{g("e", i)}))', 'post': f'INDEX(yg_post,MAX(1,{g("e", i)}))',
                          'to': chooser(WAGE_TO, f'MAX(1,{g("to_i", i)})')}.get(k, g(k, i))
    table(ws, GZ1_COLS, s3 + 1, s3 + 3, N_GZL, 'gz_mc', 'R', body3, total_row=s3 + 2)
    ROWS['gzh'] = dict(m0=5, r2=s2 + 3, z=z, r3=s3 + 3)
    helper(ws, 2, 'S', f'=MAX({s3 + 3},{s3 + 2}+MAX(gz_mc))', INT)
    for c_ in 'QRS':
        ws.column_dimensions[c_].hidden = True
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${s3 + 2 + N_GZL},'{ws.title}'!$S$2)")
    cf_first(ws)


# ===================================================================== 费用明细（每个损益类别）
def sheet_fym(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '="费用明细（每个损益类别，收入为正、支出为负）　"&选年&"年"', 'P')
    note(ws, '资金流水和应收应付登记里损益类的收支类别（洗车、年检、外修费、租金、业务费…）：本月、本年累计、选的那年每个月（按记账日期）。'
             '维修收入、配件成本、工资在利润表（不在这里）。', 'P', height=30)
    heads(ws, 4, 'A', ['收支类别', '利润表项目', '本月', '本年累计'] + [f'{m}月' for m in range(1, 13)], height=24)
    widths(ws, {'A': 18, 'B': 13, 'C': 13, 'D': 13, **{CL(4 + m): 11 for m in range(1, 13)}})
    n = N_CAT
    r0 = 6
    val = lambda i, mi: f'SUMIFS(zj_pl,zj_cat_i,{i},zj_mi,{mi})+SUMIFS(ys_hamt,ys_cat_i,{i},ys_mi,{mi})'
    rng_ = lambda i, a, b: (f'SUMIFS(zj_pl,zj_cat_i,{i},{between("zj_mi", a, b)})+SUMIFS(ys_hamt,ys_cat_i,{i},{between("ys_mi", a, b)})')
    for k in range(1, n + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'R', f'=IFERROR(MATCH({k},lb_pcum,0),0)', INT)
        i = f'$R{rr}'
        cells = [('A', f'INDEX(lb_name,{i})', GEN), ('B', chooser(PL_ITEMS, f'MAX(1,INDEX(lb_plc,{i}))'), GEN),
                 ('C', val(i, '本月序'), MONEYZ), ('D', rng_(i, '年起序', '末序'), MONEYZ)]
        for m in range(1, 13):
            mi = f'(年基序+{m})'
            cells.append((CL(4 + m), f'IF(OR({mi}>末序,{mi}<1),"",{val(i, mi)})', MONEYZ))
        for col_, f, fm in cells:
            c = ws[f'{col_}{rr}']
            c.value = f'=IF({i}=0,"",{f})'
            c.number_format, c.font = fm, F_AUTO
    ws.column_dimensions['R'].hidden = True
    total(ws, 5, 'A', '合计')
    total(ws, 5, 'B')
    for c in range(3, 17):
        total(ws, 5, CL(c), f'=SUM({CL(c)}{r0}:{CL(c)}{r0 + n - 1})', MONEYZ)
    lined(ws, 'A', r0, r0 + n - 1, 'A', 'P')
    ws.freeze_panes = 'C6'
    helper(ws, 2, 'S', f'=MAX({r0},{r0 - 1}+MAX(lb_pcum))', INT)
    ws.column_dimensions['S'].hidden = True
    ROWS['fym'] = r0
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$P$1:$P${r0 + n - 1},'{ws.title}'!$S$2)")


# ===================================================================== 资金汇总
ZH_COLS = [('name', '账户', 14, GEN), ('type', '类型', 8, GEN), ('bY', '年初余额', 13, MONEY), ('bP', '月初余额', 13, MONEY),
           ('inm', '本月收入', 13, MONEYZ), ('outm', '本月支出', 13, MONEYZ), ('tinm', '本月转入\n（内部调账）', 13, MONEYZ),
           ('toutm', '本月转出\n（内部调账）', 13, MONEYZ), ('bE', '月末余额', 13, MONEY)]


def sheet_zjh(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(ZH_COLS))
    title(ws, '="资金汇总（每个账户）　"&期间名', last)
    note(ws, '每个账户（对公、个人卡、备用金、现金…）：年初、月初余额，这个月收入、支出，自己账户之间转进转出（内部调账），月末余额。备用金、个人卡是负数的＝他垫了钱'
             '（资产负债表算其他应付）。下面是选的那年每个月月末的余额。', last, height=40)
    body = lambda k, i: chooser(ACC_TYPES, f'MAX(1,INDEX(ac_acc_t,{i}))') if k == 'type' else (
        f'INDEX(ac_name,{i})' if k == 'name' else f'INDEX(zh_{k},{i})')
    n = N_ACC
    table(ws, ZH_COLS, 4, 6, n, 'zh_ac', 'L', body, total_row=5)
    x = 6 + n + 1
    section(ws, x, '每个月月末的余额')
    heads(ws, x + 1, 'A', ['账户'] + [f'{m}月末' for m in range(1, 13)], height=24)
    for k in range(1, n + 1):
        rr = x + 1 + k
        helper(ws, rr, 'O', f'=IFERROR(MATCH({k},zh_ac,0),0)', INT)
        i = f'$O{rr}'
        ws.cell(rr, 1, f'=IF({i}=0,"",INDEX(ac_name,{i}))').font = F_AUTO
        for m in range(1, 13):
            c = ws.cell(rr, 1 + m, f'=IF(OR({i}=0,年基序+{m}<1),"",INDEX(zh_b{m},{i}))')
            c.number_format, c.font = MONEY, F_AUTO
            ws.column_dimensions[CL(1 + m)].width = max(ws.column_dimensions[CL(1 + m)].width or 0, 12)
    tr_ = x + 2 + n
    total(ws, tr_, 'A', '合计')
    for m in range(1, 13):
        L_ = CL(1 + m)
        total(ws, tr_, L_, f'=IF(OR(年基序+{m}>末序,年基序+{m}<1),"",SUM({L_}{x + 2}:{L_}{x + 1 + n}))', MONEY)
    lined(ws, 'A', x + 2, x + 1 + n, 'A', 'M')
    for c_ in ('L', 'O'):
        ws.column_dimensions[c_].hidden = True
    ws.column_dimensions['M'].width = 12
    ROWS['zjh'] = dict(r0=6, x=x)
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:$M${tr_}")
    cf_first(ws)


# ===================================================================== 配件库存
def sheet_kcb(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '="配件库存（只算金额）　"&选年&"年"', 'K')
    note(ws, '月初＋采购入库（汽修_采购导入，仓库是入库存的）＋补录入库－领料成本（汽修_领料导入）－补录直接领用（从库存拿、系统没记领料的）＋盘盈－盘亏±其他调整＝月末。'
             '直接进成本的采购（油漆辅料这种仓库）不进库存，列在最右边参考。月末库存跟资产负债表的存货一样。', 'K', height=40)
    heads(ws, 4, 'A', ['月份', '月初库存', '采购入库', '补录入库', '领料成本', '补录直接领用', '盘盈', '盘亏', '其他调整', '月末库存',
                       '直接进成本的采购'], height=36)
    widths(ws, {'A': 9, **{CL(c): 13 for c in range(2, 12)}})
    qc1 = 'SUMIFS(qc_amt,qc_ok,1,qc_it,1)'
    inv_at = lambda t: (f'({qc1}+SUMIFS(cg_amt,cg_mode_i,1,{upto("cg_mi", t)})+SUMIFS(bl_inv,{upto("bl_mi", t)})'
                        f'-SUMIFS(ll_cost,{upto("ll_mi", t)}))')
    for m in range(1, 13):
        rr = 4 + m
        mi = f'(年基序+{m})'
        g = lambda f: f'=IF(OR({mi}>末序,{mi}<1),"",{f})'
        plain(ws, rr, 'A', f'{m}月')
        auto(ws, rr, 'B', g(f'ROUND({inv_at(f"({mi}-1)")},2)'), MONEYZ)
        auto(ws, rr, 'C', g(f'SUMIFS(cg_amt,cg_mode_i,1,cg_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'D', g(f'SUMIFS(bl_inv,bl_kind_i,1,bl_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'E', g(f'SUMIFS(ll_cost,ll_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'F', g(f'-SUMIFS(bl_inv,bl_kind_i,2,bl_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'G', g(f'SUMIFS(bl_inv,bl_kind_i,3,bl_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'H', g(f'-SUMIFS(bl_inv,bl_kind_i,4,bl_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'I', g(f'SUMIFS(bl_inv,bl_kind_i,5,bl_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'J', g(f'ROUND(B{rr}+C{rr}+D{rr}-E{rr}-F{rr}+G{rr}-H{rr}+I{rr},2)'), MONEYZ)
        auto(ws, rr, 'K', g(f'SUMIFS(cg_amt,cg_mode_i,2,cg_mi,{mi})+SUMIFS(bl_cost,bl_kind_i,2,bl_mi,{mi})'), MONEYZ)
    total(ws, 17, 'A', '全年')
    for c_ in 'CDEFGHIK':
        total(ws, 17, c_, f'=SUM({c_}5:{c_}16)', MONEYZ)
    plain(ws, 19, 'A', '核对：月末库存（选的那个月）－资产负债表存货＝')
    ws.merge_cells('A19:I19')
    auto(ws, 19, 'J', f"=IF(末序<1,0,ROUND(N(INDEX(J5:J16,MAX(1,MIN(12,末序-年基序))))-'{ZC}'!B{ROWS['zc']['inv']},2))", MONEYZ)
    ROWS['kcb'] = 5
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:$K$19")


# ===================================================================== 使用说明
def sheet_sm(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '=报账套名&"　报表本使用说明"', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide118.REPORT_GUIDE:
        c = ws.cell(x, 1, head_)
        c.font = F_SECTION
        x += 1
        for line in body:
            c = ws.cell(x, 2, line)
            c.alignment = A_WRAP
            c.font = F_PLAIN
            ws.row_dimensions[x].height = 15 * max(1, (len(line) + 69) // 70)
            x += 1
        x += 1
    page(ws, landscape=False)
