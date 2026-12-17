"""A118 report book (第二版), part c: 保险管理费, 员工提成, 工资汇总, 费用明细, 资金汇总, 配件库存, 使用说明."""
from rbase118 import *
from ledger118b import md_sum
from report118b import table, dv_sel, btype_name
import guide118

T = CT
N_EMP = 30 if SMALL else 60         # 员工提成、工资汇总按人的最多几个人
N_GZL = 40 if SMALL else 100        # 工资汇总本月最多几行
N_TDL = 30 if SMALL else 60         # 员工提成④⑤最多列几笔扣减


# ===================================================================== 保险管理费（每个月计提，下个月实付，差额转收入）
GL1_COLS = [('name', '保险公司', 20, GEN), ('rate', '管理费\n比例', 8, '0.0%'), ('mY', '年初还要付', 13, MONEYZ),
            ('ay', '本年计提', 13, MONEYZ), ('iy', '本年另外转来', 13, MONEYZ), ('py', '本年实付', 13, MONEYZ),
            ('ty', '本年差额转收入\n（付多了为负）', 14, MONEYZ), ('mE', '月末还要付\n（本月计提的）', 13, MONEYZ),
            ('am', '本月计提', 12, MONEYZ), ('pm', '本月实付\n（付上个月的）', 13, MONEYZ)]


def sheet_gl(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(GL1_COLS))
    title(ws, '="保险管理费（每个月计提，下个月实付，差额转收入）　"&期间名', last)
    note(ws, '每家保险公司每个月计提一次：录入本【管理费计提】填了那家那个月的按填的，没填＝往来单位的管理费比例×那个月收到这家的钱（或者产值，'
             '【基础资料】① 选）；资金流水「收-保险管理费」（保险公司另外转来、要退回的）也算进那个月要付的。下个月资金流水「支-退保险管理费」'
             '实际付的，跟上个月要付的差额转收入（付多了是负数）；这个月没付，上个月要付的就全部转收入（以后再付算付多了）。'
             '月末还要付＝这个月计提的＋另外转来的。最后记账那个月以后不再算。', last, height=56)
    section(ws, 3, '① 每家保险公司')
    yr = between('gl_m', '年起序', '末序')

    def body1(k, i):
        if k == 'name':
            return f'INDEX(dw_name,{i})'
        if k == 'rate':
            return f'INDEX(dw_mrate_u,{i})'
        if k in ('mY', 'mE'):
            return f'INDEX(wl_{k},{i})'
        g = {'ay': 'A', 'iy': 'I', 'py': 'P', 'ty': 'T', 'am': 'A', 'pm': 'P'}[k]
        crit = yr if k.endswith('y') else 'gl_m,本月序'
        return f'SUMIFS(gl_{g},gl_u,{i},{crit})'
    table(ws, GL1_COLS, 4, 6, N_INS, 'wl_insc', 'R', body1, total_row=5)
    # ② 每个月（所有保险公司）
    x = 6 + N_INS + 1
    section(ws, x, '② 选的那年每个月（所有保险公司）')
    heads(ws, x + 1, 'A', ['月份', '计提', '另外转来', '实付\n（付上个月的）', '差额转收入\n（付多了为负）', '月末还要付'], height=30)
    for m in range(1, 13):
        rr = x + 1 + m
        mi = f'(年基序+{m})'
        g = lambda f: f'=IF(OR({mi}>末序,{mi}<1),"",{f})'
        plain(ws, rr, 'A', f'{m}月')
        for j, h in enumerate(('A', 'I', 'P', 'T', 'L')):
            auto(ws, rr, CL(2 + j), g(f'SUMIFS(gl_{h},gl_m,{mi})'), MONEYZ)
    tr_ = x + 14
    total(ws, tr_, 'A', '全年')
    for c_ in 'BCDE':
        total(ws, tr_, c_, f'=SUM({c_}{x + 2}:{c_}{x + 13})', MONEYZ)
    # ③④ 每家每个月的计提、实付
    blocks = []
    y = tr_ + 2
    for title_, g in (('③ 每家保险公司每个月的计提', 'A'), ('④ 每家保险公司每个月实付的（付上个月的）', 'P')):
        section(ws, y, title_)
        heads(ws, y + 1, 'A', ['保险公司'] + [f'{m}月' for m in range(1, 13)] + ['全年'], height=24)
        for k in range(1, N_INS + 1):
            rr = y + 1 + k
            hc = 'S' if g == 'A' else 'T'
            helper(ws, rr, hc, f'={kth(k, "wl_insc")}', INT)
            u = f'${hc}{rr}'
            ws.cell(rr, 1, f'=IF({u}=0,"",INDEX(dw_name,{u}))').font = F_AUTO
            for m in range(1, 13):
                mi = f'(年基序+{m})'
                c = ws.cell(rr, 1 + m, f'=IF(OR({u}=0,{mi}>末序,{mi}<1),"",SUMIFS(gl_{g},gl_u,{u},gl_m,{mi}))')
                c.number_format, c.font = MONEYZ, F_AUTO
            c = ws.cell(rr, 14, f'=IF({u}=0,"",SUM(B{rr}:M{rr}))')
            c.number_format, c.font = MONEYZ, F_AUTO
        lined(ws, 'A', y + 2, y + 1 + N_INS, 'A', 'N')
        blocks.append(y + 2)
        y = y + 2 + N_INS + 1
    for c_ in 'RST':
        ws.column_dimensions[c_].hidden = True
    for c in range(2, 15):
        ws.column_dimensions[CL(c)].width = max(ws.column_dimensions[CL(c)].width or 0, 12)
    ROWS['gl'] = dict(r1=6, r2=x + 2, r3=blocks[0], r4=blocks[1])
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:$N${y - 1}")
    cf_first(ws)


# ===================================================================== 员工提成
TC1_COLS = [('name', '姓名', 12, GEN), ('n', '单数', 7, CNT), ('base', '计提成产值\n（两个人分的算一半）', 14, MONEYZ),
            ('gross', '应提\n（结算单）', 13, MONEYZ), ('ded', '扣的返点、\n施救费', 12, MONEYZ), ('net', '应发提成', 13, MONEYZ),
            ('gz', '工资表里的\n提成', 13, MONEYZ), ('diff', '差额（工资表\n－应发）', 13, MONEYZ)]
TC3_COLS = [('rd', '收入日期', 12, DATE), ('plate', '车牌', 11, GEN), ('model', '车型', 16, GEN), ('payer', '付款方', 16, GEN),
            ('btype', '业务类型', 15, GEN), ('amt', '应收金额', 13, MONEYZ), ('baseu', '计提成产值', 13, MONEYZ), ('er', '接车人', 10, GEN),
            ('sh', '份额', 6, '0%'), ('comm', '提成', 12, MONEYZ)]
TC4_COLS = [('du', '日期', 12, DATE), ('emp', '员工', 10, GEN), ('cat', '收支类别', 14, GEN), ('ref', '车牌', 11, GEN),
            ('memo', '内容', 26, GEN), ('dza', '扣的提成', 12, MONEYZ)]


def sheet_tc(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(TC3_COLS))
    title(ws, '="员工提成（接车人）　"&期间名', last)
    label(ws, 'A3', '员工')
    ws.merge_cells('B3:C3')
    sel(ws, 'B3')
    dv_sel(ws, 'B3', '=L_报提成员工')
    ws.merge_cells(f'D3:{last}3')
    c = ws['D3']
    c.value = '=IF(提_员工序<0,"这个人不在员工表",IF(提_员工序=0,"空着＝全部员工",""))'
    c.font = F_WARN
    note(ws, '结算单每张单的接车人：计提成产值（默认＝应收金额，结算单 AB 栏可以改）×提成比例（员工表，空＝基础资料 5%），写两个人的（周/蒋）各一半。'
             '资金流水、应收应付登记里的客户返点（支-业务费）、施救费（支-背车费）填了员工的，从他那个月的提成扣。'
             '应发提成＝应提－扣的，工资表的提成默认就是这个数。① 选的那个月每个人；② 选的那年每个月的应发提成；③ 那个月每张单；④⑤ 扣的返点、施救费。',
         last, row=2, height=56)
    s1 = 4
    section(ws, s1, '① 本月每个人')
    mo = 'js_pm,本月序'

    def body1(k, i):
        if k == 'name':
            return f'INDEX(yg_name,{i})'
        if k == 'n':
            return f'COUNTIFS(js_e1,{i},{mo})+COUNTIFS(js_e2,{i},{mo})'
        if k == 'base':
            return f'SUMIFS(js_bsh,js_e1,{i},{mo})+SUMIFS(js_bsh,js_e2,{i},{mo})'
        gross = f'(SUMIFS(js_c1,js_e1,{i},{mo})+SUMIFS(js_c2,js_e2,{i},{mo}))'
        ded = f'(SUMIFS(zj_dza,zj_e,{i},zj_mi,本月序)+SUMIFS(ys_dza,ys_e,{i},ys_mi,本月序))'
        gz = f'SUMIFS(gz_perf,gz_e,{i},gz_mi,本月序,gz_ok,1)'
        return {'gross': gross, 'ded': ded, 'net': f'ROUND({gross}-{ded},2)', 'gz': gz,
                'diff': f'ROUND({gz}-({gross}-{ded}),2)'}[k]
    table(ws, TC1_COLS, s1 + 1, s1 + 3, N_EMP, 'yg_tcc', 'Q', body1, total_row=s1 + 2)
    cf_remind(ws, f'H{s1 + 3}:H{s1 + 2 + N_EMP}', f'AND(ISNUMBER(H{s1 + 3}),ABS(H{s1 + 3})>0.005)')
    # ② 本年每个月
    s2 = s1 + 3 + N_EMP + 1
    section(ws, s2, '② 选的那年每个月的应发提成（应提－扣的返点、施救费）')
    heads(ws, s2 + 1, 'A', ['员工'] + [f'{m}月' for m in range(1, 13)] + ['全年'], height=24)
    for k in range(1, N_EMP + 1):
        rr = s2 + 1 + k
        helper(ws, rr, 'R', f'={kth(k, "yg_tcc")}', INT)
        i = f'$R{rr}'
        ws.cell(rr, 1, f'=IF({i}=0,"",INDEX(yg_name,{i}))').font = F_AUTO
        for m in range(1, 13):
            mi = f'(年基序+{m})'
            f = (f'ROUND(SUMIFS(js_c1,js_e1,{i},js_pm,{mi})+SUMIFS(js_c2,js_e2,{i},js_pm,{mi})'
                 f'-SUMIFS(zj_dza,zj_e,{i},zj_mi,{mi})-SUMIFS(ys_dza,ys_e,{i},ys_mi,{mi}),2)')
            c = ws.cell(rr, 1 + m, f'=IF(OR({i}=0,{mi}>末序,{mi}<1),"",{f})')
            c.number_format, c.font = MONEYZ, F_AUTO
        c = ws.cell(rr, 14, f'=IF({i}=0,"",SUM(B{rr}:M{rr}))')
        c.number_format, c.font = MONEYZ, F_AUTO
    lined(ws, 'A', s2 + 2, s2 + 1 + N_EMP, 'A', 'N')
    # ③ 本月每张单
    s3 = s2 + 2 + N_EMP + 1
    section(ws, s3, '③ 本月每张单（选了员工就只看他的；提成是他的那一份）')
    jx = lambda k, i, t=False: f'INDEX(js_{k},{i})' + ('&""' if t else '')
    me = lambda i: (f'IF(提_员工序>0,IF({jx("e1", i)}=提_员工序,{jx("c1", i)},0)+IF({jx("e2", i)}=提_员工序,{jx("c2", i)},0),'
                    f'{jx("c1", i)}+{jx("c2", i)})')
    body3 = lambda k, i: {
        'rd': jx('rd', i), 'plate': jx('plate', i, True), 'model': jx('model', i, True),
        'payer': f'INDEX(dw_name,MAX(1,{jx("pa", i)}))', 'btype': btype_name(jx('tc', i)), 'amt': jx('amt', i),
        'baseu': jx('baseu', i), 'er': jx('er', i, True), 'sh': jx('sh', i), 'comm': me(i)}[k]
    table(ws, TC3_COLS, s3 + 1, s3 + 3, N_TLIST, 'js_tlc', 'S', body3, total_row=s3 + 2)
    # ④⑤ 扣的返点、施救费
    s4 = s3 + 3 + N_TLIST + 1
    section(ws, s4, '④ 本月从提成扣的返点、施救费（资金流水）')
    zx = lambda k, i: f'INDEX(zj_{k},{i})'
    body4 = lambda k, i: {'du': zx('du', i), 'emp': f'{zx("emp", i)}&""', 'cat': f'{zx("cat", i)}&""', 'ref': f'{zx("ref", i)}&""',
                          'memo': f'{zx("memo", i)}&""', 'dza': zx('dza', i)}[k]
    table(ws, TC4_COLS, s4 + 1, s4 + 3, N_TDL, 'zj_tdc', 'T', body4, total_row=s4 + 2)
    s5 = s4 + 3 + N_TDL + 1
    section(ws, s5, '⑤ 本月从提成扣的返点、施救费（应收应付登记）')
    yx = lambda k, i: f'INDEX(ys_{k},{i})'
    body5 = lambda k, i: {'du': yx('du', i), 'emp': f'INDEX(yg_name,MAX(1,{yx("e", i)}))', 'cat': f'INDEX(lb_name,MAX(1,{yx("cat_i", i)}))',
                          'ref': f'{yx("ref", i)}&""', 'memo': f'{yx("memo", i)}&""', 'dza': yx('dza', i)}[k]
    table(ws, TC4_COLS, s5 + 1, s5 + 3, N_TDL, 'ys_tdc', 'U', body5, total_row=s5 + 2)
    ROWS['tc'] = dict(r1=s1 + 3, r2=s2 + 2, r3=s3 + 3, r4=s4 + 3, r5=s5 + 3)
    hc = 'V'
    helper(ws, 2, hc, f'=MAX({s5 + 3},{s5 + 2}+MIN({N_TDL},ys_tdc_n))', INT)
    for c_ in 'QRSTUV':
        ws.column_dimensions[c_].hidden = True
    ws.freeze_panes = 'B4'
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${s5 + 2 + N_TDL},'{ws.title}'!${hc}$2)")
    cf_first(ws)


# ===================================================================== 工资汇总
GZ1_COLS = [('name', '姓名', 10, GEN), ('post', '岗位', 9, GEN), ('to', '计入', 9, GEN), ('base', '基本工资', 11, MONEYZ),
            ('perf', '提成', 11, MONEYZ), ('allow', '生活补贴', 11, MONEYZ), ('other', '加班其他', 11, MONEYZ),
            ('deduct', '扣款', 10, MONEYZ), ('gross', '应发', 12, MONEYZ), ('ssp', '社保（个人）', 11, MONEYZ), ('tax', '个税', 10, MONEYZ),
            ('net', '实发', 12, MONEYZ), ('ssc', '社保（公司）', 11, MONEYZ), ('cost', '人工成本', 12, MONEYZ)]
GZ2_COLS = [('name', '姓名', 10, GEN), ('w0', '开账时欠的', 12, MONEYZ), ('net', '开账以来\n实发', 13, MONEYZ),
            ('paid', '开账以来\n发给他的', 13, MONEYZ), ('owe', '月末还欠他', 12, MONEYZ)]


def sheet_gzh(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(GZ1_COLS))
    title(ws, '="工资汇总　"&期间名', last)
    note(ws, '① 选的那年每个月：人工成本按工资计入（营业成本＝车间人工、管理费用），已发＝资金流水「支-工资社保」「支-应付生活补贴」（发工资类）。'
             '② 每个人到月末：开账时欠的＋开账以来的实发（工资表）－发给他的（资金流水员工栏填了他的）＝还欠他；社保、个税（个人和公司的）'
             '－没填员工的发工资、交社保＝还没交的。两项加起来＝资产负债表应付职工薪酬。③ 选的那个月的工资表。', last, height=44)
    section(ws, 3, '① 选的那年每个月')
    heads(ws, 4, 'A', ['月份', '车间人工\n（营业成本）', '管理费用', '人工成本合计', '已发'], height=36)
    for m in range(1, 13):
        rr = 4 + m
        mi = f'(年基序+{m})'
        plain(ws, rr, 'A', f'{m}月')
        for j, k in enumerate(['lab1', 'lab2']):
            auto(ws, rr, CL(2 + j), f'=IF(OR({mi}>末序,{mi}<1),"",{md_sum(k, mi, mi)})', MONEYZ)
        auto(ws, rr, 'D', f'=IF(OR({mi}>末序,{mi}<1),"",SUM(B{rr}:C{rr}))', MONEYZ)
        auto(ws, rr, 'E', f'=IF(OR({mi}>末序,{mi}<1),"",SUMIFS(zj_wg,zj_mi,{mi}))', MONEYZ)
    total(ws, 17, 'A', '全年')
    for c_ in 'BCDE':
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


# ===================================================================== 配件库存（已买还没算进结算单成本的）
def sheet_kcb(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '="配件（只算金额：已买还没算进结算单成本的）　"&选年&"年"', 'K')
    note(ws, '配件买了就用，不记采购、领料：月初＋现买现付的（资金流水支-采购配件）＋赊的（应收应付登记配件月结）＋补录入库－结算单的成本'
             '－补录直接领用（从已买的拿的）＋盘盈－盘亏±其他调整＝月末。月末是负数＝结算单的成本比买的多（期初配件、买的没记全？）。'
             '月末跟资产负债表的存货一样。', 'K', height=44)
    heads(ws, 4, 'A', ['月份', '月初', '现买现付\n（支-采购配件）', '赊的\n（配件月结）', '补录入库', '结算单成本', '补录直接领用',
                       '盘盈', '盘亏', '其他调整', '月末'], height=36)
    widths(ws, {'A': 9, **{CL(c): 13 for c in range(2, 12)}})
    qc1 = 'SUMIFS(qc_amt,qc_ok,1,qc_it,1)'
    inv_at = lambda t: (f'({qc1}+SUMIFS(zj_pj,{upto("zj_mi", t)})+SUMIFS(ys_pj,{upto("ys_mi", t)})+SUMIFS(bl_inv,{upto("bl_mi", t)})'
                        f'-SUMIFS(js_cost,{upto("js_mi", t)}))')
    for m in range(1, 13):
        rr = 4 + m
        mi = f'(年基序+{m})'
        g = lambda f: f'=IF(OR({mi}>末序,{mi}<1),"",{f})'
        plain(ws, rr, 'A', f'{m}月')
        auto(ws, rr, 'B', g(f'ROUND({inv_at(f"({mi}-1)")},2)'), MONEYZ)
        auto(ws, rr, 'C', g(f'SUMIFS(zj_pj,zj_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'D', g(f'SUMIFS(ys_pj,ys_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'E', g(f'SUMIFS(bl_inv,bl_kind_i,1,bl_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'F', g(f'SUMIFS(js_cost,js_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'G', g(f'-SUMIFS(bl_inv,bl_kind_i,2,bl_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'H', g(f'SUMIFS(bl_inv,bl_kind_i,3,bl_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'I', g(f'-SUMIFS(bl_inv,bl_kind_i,4,bl_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'J', g(f'SUMIFS(bl_inv,bl_kind_i,5,bl_mi,{mi})'), MONEYZ)
        auto(ws, rr, 'K', g(f'ROUND(B{rr}+C{rr}+D{rr}+E{rr}-F{rr}-G{rr}+H{rr}-I{rr}+J{rr},2)'), MONEYZ)
    total(ws, 17, 'A', '全年')
    for c_ in 'CDEFGHIJ':
        total(ws, 17, c_, f'=SUM({c_}5:{c_}16)', MONEYZ)
    cf_bad(ws, 'K5:K16', 'AND(ISNUMBER(K5),K5<-0.005)')
    plain(ws, 19, 'A', '核对：月末（选的那个月）－资产负债表存货＝')
    ws.merge_cells('A19:J19')
    auto(ws, 19, 'K', f"=IF(末序<1,0,ROUND(N(INDEX(K5:K16,MAX(1,MIN(12,末序-年基序))))-'{ZC}'!B{ROWS['zc']['inv']},2))", MONEYZ)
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
