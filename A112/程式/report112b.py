"""A112 report book, part 2: 单车利润, 车辆台账, 证照提醒, 客户统计, 商贸汇总, 费用明细."""
from openpyxl.worksheet.datavalidation import DataValidation
from rbase112 import *
from ledger112 import M, colof
from ledger112b import (D0, md_sum, md_at, CVc, WLc, VG as _VG, TX_N)

T = CT
N_DC = 40 if SMALL else N_CL      # 单车利润最多列几台


def _dv(ws, ref, formula):
    d = DataValidation(type='list', formula1=formula, allow_blank=True)
    d.showErrorMessage = False
    ws.add_data_validation(d)
    d.add(ref)


# ===================================================================== 单车利润
DC_COLS = [('no', '车号', 11, None), ('own', '类别', 6, None), ('drv', '驾驶员', 14, None), ('n', '趟数', 7, CNT), ('wt', '净重', 11, QTYZ),
           ('vol', '方数', 11, QTYZ), ('rev', '运费收入', 14, MONEYZ), ('ext', '外部车运费', 13, MONEYZ), ('g1', '加气', 13, MONEYZ),
           ('g2', '维修保养', 13, MONEYZ), ('g3', '路桥过磅\n信息费', 13, MONEYZ), ('g4', '保险审验', 13, MONEYZ), ('g5', '其他', 12, MONEYZ),
           ('wage', '工资\n（提成＋\n工资表）', 13, MONEYZ), ('dep', '折旧', 12, MONEYZ), ('adj', '折让扣款\n（＋收入）', 12, MONEYZ),
           ('pro', '利润', 14, MONEYZ)]
DC_NUM = [k for k, _, _, f in DC_COLS if f and k != 'n'] + ['n']


def sheet_dc(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    last = CL(len(DC_COLS))
    title(ws, '="单车利润　"&段名', last)
    note(ws, '每台车（主车；挂车的费用算到主车）在首页选的范围（本月、本年、开账以来）的收入、费用、利润。运费收入含商贸自运的内部运费；外部车的费用从它的运费扣的不算'
             '（不是我们的成本）；车辆费用按摊销月数算（保险一个月算 1/12）；工资＝自有车司机的提成＋工资表算到这台车的。上面是合计，下面每台车一行（自有车都列，外部车有数的才列）。',
         last, height=44)
    for j, (k, h, w, f) in enumerate(DC_COLS):
        head(ws, 4, CL(1 + j), h)
        ws.column_dimensions[CL(1 + j)].width = w
    ws.row_dimensions[4].height = 44
    ws.freeze_panes = 'D5'
    col = {k: CL(1 + j) for j, (k, _, _, _) in enumerate(DC_COLS)}
    # 合计行
    summary = [('自有车合计', 'lo'), ('外部车合计', 'le')]
    x = 5
    for text, flag in summary:
        ws.cell(x, 1, text).font = F_TOTAL
        for k in DC_NUM:
            c = total(ws, x, col[k], f'=SUMIFS(cv_{k},cv_{flag},1)', dict((a, f) for a, _, _, f in DC_COLS)[k])
        ROWS.setdefault('dc', {})[text] = x
        x += 1
    ws.cell(x, 1, '不分车的（运输杂费、税金、没填车号的…）').font = F_TOTAL
    total(ws, x, col['pro'], f'={md_sum("t_pro", "段起", "段止")}-{col["pro"]}5-{col["pro"]}6', MONEYZ)
    ROWS['dc']['不分车的'] = x
    x += 1
    ws.cell(x, 1, '运输利润（＝利润表的运输利润）').font = F_TOTAL
    total(ws, x, col['pro'], f'={md_sum("t_pro", "段起", "段止")}', MONEYZ)
    for k in ('n', 'wt', 'vol', 'rev', 'ext'):
        total(ws, x, col[k], f'={col[k]}5+{col[k]}6', dict((a, f) for a, _, _, f in DC_COLS)[k])
    ROWS['dc']['运输利润'] = x
    for c_ in range(1, 4):
        ws.merge_cells(start_row=5 + (c_ - 1), start_column=1, end_row=5 + (c_ - 1), end_column=3) if False else None
    x += 2
    r0 = x
    head(ws, x - 1, 'A', '车号')
    for j, (k, h, w, f) in enumerate(DC_COLS):
        head(ws, x - 1, CL(1 + j), h.replace('\n', ''))
    hc = CL(len(DC_COLS) + 2)
    nown = f'MAX(cv_co)'
    for k in range(1, N_DC + 1):
        rr = r0 + k - 1
        idx = (f'IF({k}<={nown},IFERROR(MATCH({k},cv_co,0),0),IFERROR(MATCH({k}-{nown},cv_ce,0),0))')
        helper(ws, rr, hc, f'={idx}', INT)
        i = f'${hc}{rr}'
        for k2, h, w, f in DC_COLS:
            if k2 == 'own':
                body = f'IF(INDEX(cv_own,{i})=1,"自有","外部")'
            elif k2 in ('no', 'drv'):
                body = f'INDEX(cv_{k2},{i})'
            else:
                body = f'INDEX(cv_{k2},{i})'
            c = ws.cell(rr, CI(col[k2]), f'=IF({i}=0,"",{body})')
            c.number_format = f or GEN
            c.font = F_AUTO
    ws.column_dimensions[hc].hidden = True
    lined(ws, 'A', r0, r0 + N_DC - 1, 'A', last)
    pc = col['pro']
    cf_bad(ws, f'{pc}{r0}:{pc}{r0 + N_DC - 1}', f'AND(ISNUMBER({pc}{r0}),{pc}{r0}<0)')
    helper(ws, 2, hc, f'=MAX({r0},{r0}+MAX(cv_co)+MAX(cv_ce)-1)', INT)
    ROWS['dc_r0'] = r0
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${r0 + N_DC - 1},'{ws.title}'!${hc}$2)")


# ===================================================================== 车辆台账
TZ_COLS = [('date', '日期', 12, DATE), ('kind', '类型', 9, None), ('memo', '内容', 40, None), ('wt', '净重', 9, QTYZ), ('vol', '方数', 9, QTYZ),
           ('inc', '收入', 12, MONEYZ), ('out', '支出\n（登记的）', 12, MONEYZ), ('cnt', '本期计入\n（算进利润的支出）', 13, MONEYZ),
           ('note', '说明', 22, None)]


def sheet_tz(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    last = CL(len(TZ_COLS))
    title(ws, '="车辆台账　"&台_车号&"　"&TEXT(台_起,"yyyy-m-d")&"～"&TEXT(台_止,"yyyy-m-d")', last)
    label(ws, 'A3', '车号（主车）')
    sel(ws, 'B3')
    label(ws, 'C3', '起始日期（空＝首页范围）')
    sel(ws, 'D3', DATE)
    label(ws, 'E3', '截止日期')
    sel(ws, 'F3', DATE)
    _dv(ws, 'B3', '=L_报车辆')
    hide = 'K'
    items = [('台_车号', '=IF(TRIM($B$3&"")="",INDEX(cv_lst,1),TRIM($B$3&""))', GEN),
             ('台_车辆序', '=IFERROR(MATCH(台_车号,cv_no,0),0)', INT),
             ('台_起', '=IF(ISNUMBER($D$3),INT($D$3),段起日)', DATE),
             ('台_止', '=IF(ISNUMBER($F$3),INT($F$3),段止日)', DATE),
             ('台_起序', f'=MAX(1,{mon("台_起", "报开账日")})', INT),
             ('台_止序', f'=MIN({N_MON},{mon("台_止", "报开账日")})', INT)]
    hidden_names(ws, items, 'K', 'L', row0=3)
    for c_ in 'KL':
        ws.column_dimensions[c_].hidden = True
    x = 5
    section(ws, x, '这台车这段时间')
    x += 1
    sums = [('趟数', '=COUNTIFS(ly_tk,">0")', CNT), ('净重（吨）', '=SUMIFS(ly_net,ly_tk,">0")', QTYZ), ('方数', '=SUMIFS(ly_vol,ly_tk,">0")', QTYZ),
            ('运费收入', '=SUMIFS(ly_fnet,ly_tk,">0")', MONEYZ), ('外部车运费', '=SUMIFS(ly_eu,ly_tk,">0")', MONEYZ)]
    for g in range(1, N_VG + 1):
        sums.append((VG[g - 1], f'=SUMIFS(fy_amt_t,fy_v,台_车辆序,fy_grp,{g})+SUMIFS(zj_vc,zj_tk,">0",zj_grp,{g})', MONEYZ))
    sums += [('工资（提成＋工资表）', '=SUMIFS(ly_cu,ly_tk,">0")+SUMIFS(gz_total,gz_tk,">0")', MONEYZ),
             ('折旧', 'DEP', MONEYZ),
             ('折让扣款（＋收入）', '=SUMIFS(tz_amt,tz_tk,">0",tz_typ,5)-SUMIFS(tz_amt,tz_tk,">0",tz_typ,1)+SUMIFS(tz_amt,tz_tk,">0",tz_typ,2)', MONEYZ),
             ('利润', 'PRO', MONEYZ)]
    pos = {}
    for i, (text, f_, fmt) in enumerate(sums):
        rr = x + i // 4
        cc = 1 + (i % 4) * 2
        plain(ws, rr, CL(cc), text)
        pos[text] = f'{CL(cc + 1)}{rr}'
    j = '台_车辆序'
    at = lambda k: f'INDEX(cl_{k},MAX(1,{j}))'
    dcum = lambda t: (f'IF(OR({j}=0,{at("fa")}=0,{t}<{at("s1")}),0,{at("mdep")}*(MIN({at("end")},{t})-{at("s1")}+1)'
                      f'+IF(AND({at("adjm")}>0,{at("adjm")}<={t}),{at("adj")},0))')
    for i, (text, f_, fmt) in enumerate(sums):
        if f_ == 'DEP':
            f_ = f'=MAX(0,{dcum("MIN(台_止序,报最后月序)")}-{dcum("MIN(台_起序-1,报最后月序)")})'
        elif f_ == 'PRO':
            costs = '+'.join(pos[t] for t in ['外部车运费'] + VG + ['工资（提成＋工资表）', '折旧'])
            f_ = f'={pos["运费收入"]}-({costs})+{pos["折让扣款（＋收入）"]}'
        c = auto(ws, int(pos[text][1:]) if pos[text][1:].isdigit() else None, pos[text][0], f_, fmt) if False else None
        ref = pos[text]
        col_letter = ''.join(ch for ch in ref if ch.isalpha())
        row_no = int(''.join(ch for ch in ref if ch.isdigit()))
        c = auto(ws, row_no, col_letter, f_, fmt)
        if text == '利润':
            c.font = F_TOTAL
    ROWS['tz_sum'] = pos
    x += (len(sums) + 3) // 4 + 1
    hr = x
    for jx, (k, h, w, f) in enumerate(TZ_COLS):
        head(ws, hr, CL(1 + jx), h)
        ws.column_dimensions[CL(1 + jx)].width = max(ws.column_dimensions[CL(1 + jx)].width or 0, w)
    ws.row_dimensions[hr].height = 36
    r0 = hr + 1
    ROWS['tz_r0'] = r0
    srcs = ['ly', 'fy', 'zj', 'gz', 'tz']
    for k in range(1, N_TLIST + 1):
        rr = r0 + k - 1
        s_ = f'INDEX(tk_src,{k})'
        i = f'INDEX(tk_row,{k})'
        key = f'INDEX(tk_key,{k})'

        def pick(ly=None, fy=None, zj=None, gz=None, tz=None, default='""'):
            parts = [ly, fy, zj, gz, tz]
            return 'CHOOSE(' + s_ + ',' + ','.join(p if p is not None else default for p in parts) + ')'
        date = f'IF({s_}=4,INT({key}/100000),{pick(ly=f"INDEX(ly_du,{i})", fy=f"INDEX(fy_du,{i})", zj=f"INDEX(zj_du,{i})", tz=f"INDEX(tz_du,{i})", default="0")})'
        kind = pick(ly='"拉运"', fy='"车辆费用"', zj='"资金台帐"', gz='"工资"', tz='"往来调整"')
        memo = pick(ly=(f'INDEX(ly_goods,{i})&" "&INDEX(ly_from,{i})&"→"&INDEX(ly_to,{i})&IF(INDEX(ly_cust,{i})="",""," "&INDEX(ly_cust,{i}))'
                        f'&IF(INDEX(ly_isin,{i})=1,"（商贸自运）","")'),
                    fy=f'INDEX(fy_cat,{i})&" "&INDEX(fy_unit,{i})&" "&INDEX(fy_memo,{i})',
                    zj=f'INDEX(zj_cat,{i})&" "&INDEX(zj_party,{i})&" "&INDEX(zj_memo,{i})',
                    gz=f'"工资表："&IFERROR(INDEX(ry_name,INDEX(gz_d,{i})),"")',
                    tz=f'INDEX(tz_type,{i})&" "&INDEX(tz_memo,{i})')
        wt = pick(ly=f'INDEX(ly_net,{i})', default='""')
        vol = pick(ly=f'INDEX(ly_vol,{i})', default='""')
        inc = pick(ly=f'INDEX(ly_fnet,{i})', tz=f'IF(INDEX(tz_typ,{i})=5,INDEX(tz_amt,{i}),IF(INDEX(tz_typ,{i})=1,-INDEX(tz_amt,{i}),0))',
                   default='0')
        out = pick(ly=f'INDEX(ly_eu,{i})+INDEX(ly_cu,{i})', fy=f'INDEX(fy_amt,{i})', zj=f'INDEX(zj_vc,{i})', gz=f'INDEX(gz_total,{i})',
                   tz=f'IF(INDEX(tz_typ,{i})=2,-INDEX(tz_amt,{i}),0)', default='0')
        cntd = pick(ly=f'INDEX(ly_eu,{i})+INDEX(ly_cu,{i})', fy=f'INDEX(fy_amt_t,{i})', zj=f'INDEX(zj_vc,{i})', gz=f'INDEX(gz_total,{i})',
                    tz=f'IF(INDEX(tz_typ,{i})=2,-INDEX(tz_amt,{i}),0)', default='0')
        note_ = pick(ly=(f'IF(INDEX(ly_eu,{i})<>0,"外部车运费",IF(INDEX(ly_cu,{i})<>0,"提成（"&INDEX(ly_drv,{i})&"）",""))'),
                     fy=f'IF(INDEX(fy_n,{i})>1,"分 "&INDEX(fy_n,{i})&" 个月摊","")&IF(INDEX(fy_costf,{i})=0,"从外部车运费扣（不算成本）","")',
                     default='""')
        vals = {'date': date, 'kind': kind, 'memo': memo, 'wt': wt, 'vol': vol, 'inc': inc, 'out': out, 'cnt': cntd, 'note': note_}
        for jx, (k2, h, w, f) in enumerate(TZ_COLS):
            c = ws.cell(rr, 1 + jx, f'=IF({key}=0,"",{vals[k2]})')
            c.number_format = f or GEN
            c.font = F_AUTO
    lined(ws, 'A', r0, r0 + N_TLIST - 1, 'A', last)
    helper(ws, 2, 'M', f'=MAX({r0},{r0}+COUNTIF(tk_key,">0")-1)', INT)
    ws.column_dimensions['M'].hidden = True
    page(ws, area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${r0 + N_TLIST - 1},'{ws.title}'!$M$2)", rows=f'{hr}:{hr}')


# ===================================================================== 证照提醒
def sheet_zz(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '="证照、保险到期提醒（提醒日期 "&TEXT(报提醒日,"yyyy-m-d")&"，"&报提醒天数&" 天内到期的都列）"', 'I')
    note(ws, '车辆信息的行驶证、营运证、加气本、交强险、商业险、意外险，人员的驾驶证、从业资格证：已经过期的（还有几天是负数）、快到期的，按到期日排。办好了在录入本改成新的日期就不列了。'
             '提醒日期、提前天数在录入本【基础资料】① 改（提醒日期空着＝今天）。', 'I', height=44)
    cols = [('序号', 6), ('类别', 8), ('车号／姓名', 14), ('项目', 12), ('到期日', 13), ('还有几天\n（负数＝过期）', 12), ('状态', 9),
            ('驾驶员', 12), ('电话', 14)]
    for j, (h, w) in enumerate(cols):
        head(ws, 4, CL(1 + j), h)
        ws.column_dimensions[CL(1 + j)].width = w
    ws.row_dimensions[4].height = 36
    ws.freeze_panes = 'A5'
    r0 = 5
    zeros = 'COUNTIF(tx_key,0)'
    hc = 'K'
    for k in range(1, N_ZLIST + 1):
        rr = r0 + k - 1
        helper(ws, rr, hc, f'=IF({k}>COUNTIF(tx_key,">0"),0,IFERROR(MATCH(SMALL(tx_key,{zeros}+{k}),tx_key,0),0))', INT)
        i = f'${hc}{rr}'
        kind = f'INDEX(tx_kind,{i})'
        jj = f'INDEX(tx_j,{i})'
        vals = [f'{k}', f'IF({kind}=1,IF(INDEX(cl_own_i,{jj})=1,"自有车","外部车"),"人员")', f'INDEX(tx_name,{i})', f'INDEX(tx_item,{i})',
                f'INDEX(tx_due,{i})', f'INDEX(tx_days,{i})', f'IF(INDEX(tx_days,{i})<0,"已过期","快到期")',
                f'IF({kind}=1,INDEX(cl_drv,{jj}),INDEX(ry_name,{jj}))', f'IF({kind}=1,INDEX(cl_phone,{jj}),INDEX(ry_phone,{jj}))']
        fmts = [INT, GEN, GEN, GEN, DATE, INT, GEN, GEN, GEN]
        for j, (v, f) in enumerate(zip(vals, fmts)):
            c = ws.cell(rr, 1 + j, f'=IF({i}=0,"",{v})')
            c.number_format = f
            c.font = F_AUTO
    ws.column_dimensions[hc].hidden = True
    lined(ws, 'A', r0, r0 + N_ZLIST - 1, 'A', 'I')
    cf_bad(ws, f'E{r0}:G{r0 + N_ZLIST - 1}', f'$G{r0}="已过期"')
    cf_remind(ws, f'E{r0}:G{r0 + N_ZLIST - 1}', f'$G{r0}="快到期"')
    helper(ws, 2, 'L', f'=MAX({r0},{r0}+COUNTIF(tx_key,">0")-1)', INT)
    ws.column_dimensions['L'].hidden = True
    ROWS['zz_r0'] = r0
    page(ws, landscape=False, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$I$1:$I${r0 + N_ZLIST - 1},'{ws.title}'!$L$2)")


# ===================================================================== 客户统计（按公司）
KH_COLS = [('contact', '联系人', 9, GEN), ('name', '单位', 18, GEN), ('n_trip', '趟数', 7, CNT), ('n_wt', '净重', 10, QTYZ),
           ('n_vol', '方数', 10, QTYZ), ('p_fee', '运费', 13, MONEYZ), ('p_mat', '料款', 11, MONEYZ), ('p_xs', '商贸销售', 12, MONEYZ),
           ('inc', '收入合计', 13, MONEYZ), ('k_ext', '外部车运费\n（他的车次）', 12, MONEYZ), ('k_comm', '司机提成\n（他的车次）', 11, MONEYZ),
           ('k_buy', '商贸进货\n（给他进的）', 12, MONEYZ), ('k_in', '自运运费\n（内部）', 11, MONEYZ), ('k_tax', '税金', 10, MONEYZ),
           ('gp', '直接毛利', 13, MONEYZ), ('p_rec', '本段收款', 13, MONEYZ), ('he', '月末欠款\n（负数＝预收）', 13, MONEYZ)]


def sheet_kh(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    last = CL(len(KH_COLS))
    title(ws, '="客户统计（按公司）　"&段名', last)
    note(ws, '每个结账单位（公司）在首页选的范围：拉了多少车、运费、料款、商贸销售，跟它直接有关的成本（它那些车次的外部车运费、司机提成，给它进的货、商贸自运的运费、税金），'
             '直接毛利（不含自有车的加气、修车这些分不到客户的），收了多少、月末还欠多少。', last, height=44)
    for j, (k, h, w, f) in enumerate(KH_COLS):
        head(ws, 4, CL(1 + j), h)
        ws.column_dimensions[CL(1 + j)].width = w
    ws.row_dimensions[4].height = 44
    ws.freeze_panes = 'C6'
    col = {k: CL(1 + j) for j, (k, _, _, _) in enumerate(KH_COLS)}
    # 合计行
    ws.cell(5, 1, '合计').font = F_TOTAL
    for k, h, w, f in KH_COLS[2:]:
        total(ws, 5, col[k], f'=SUM({col[k]}6:{col[k]}{6 + N_DW - 1})', f)
    r0 = 6
    hc = CL(len(KH_COLS) + 2)
    for k in range(1, N_DW + 1):
        rr = r0 + k - 1
        helper(ws, rr, hc, f'=IFERROR(MATCH({k},wl_ck,0),0)', INT)
        i = f'${hc}{rr}'
        for k2, h, w, f in KH_COLS:
            if k2 == 'inc':
                body = f'INDEX(wl_p_fee,{i})+INDEX(wl_p_mat,{i})+INDEX(wl_p_xs,{i})'
            elif k2 == 'gp':
                body = (f'INDEX(wl_p_fee,{i})+INDEX(wl_p_mat,{i})+INDEX(wl_p_xs,{i})-INDEX(wl_k_ext,{i})-INDEX(wl_k_comm,{i})-INDEX(wl_k_buy,{i})'
                        f'-INDEX(wl_k_in,{i})-INDEX(wl_k_tax,{i})')
            else:
                body = f'INDEX(wl_{k2},{i})'
            c = ws.cell(rr, CI(col[k2]), f'=IF({i}=0,"",{body})')
            c.number_format = f
            c.font = F_AUTO
    ws.column_dimensions[hc].hidden = True
    lined(ws, 'B', r0, r0 + N_DW - 1, 'A', last)
    helper(ws, 2, hc, f'=MAX({r0},{r0}+MAX(wl_ck)-1)', INT)
    ROWS['kh_r0'] = r0
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${r0 + N_DW - 1},'{ws.title}'!${hc}$2)")


# ===================================================================== 商贸汇总
def sheet_smh(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '="商贸汇总　"&段名', 'H')
    note(ws, '① 每种货物在首页选的范围进了多少、卖了多少（进销差不含库存变动，库存变动看利润表的商贸进货成本）；② 每个客户：销售（含料款）、给他进的货、自运运费、税金、利润；'
             '③ 选的那一年每个月的商贸收入、成本、利润。', 'H', height=44)
    widths(ws, {'A': 18, 'B': 12, 'C': 14, 'D': 12, 'E': 14, 'F': 14, 'G': 14, 'H': 14})
    x = 4
    section(ws, x, '① 按货物')
    x += 1
    for j, h in enumerate(['货物', '进货数量', '进货金额（含运费）', '销售数量', '销售金额（含运费）', '进销差']):
        head(ws, x, CL(1 + j), h)
    x += 1
    r_g = x
    for k in range(1, N_GOODS + 1):
        rr = x + k - 1
        g = f'INDEX(hw_list,{k})'
        crit = f'{esc(g)}'
        ws.cell(rr, 1, f'={g}').font = F_AUTO
        vals = [f'SUMIFS(cg_net,cg_gk,{crit},{between("cg_mi", "段起", "段止")})',
                f'SUMIFS(cg_cost,cg_gk,{crit},{between("cg_mi", "段起", "段止")})',
                f'SUMIFS(xs_net,xs_gk,{crit},{between("xs_mi", "段起", "段止")})',
                f'SUMIFS(xs_rv,xs_gk,{crit},{between("xs_mi", "段起", "段止")})']
        for j, v in enumerate(vals):
            c = ws.cell(rr, 2 + j, f'=IF({g}="","",{v})')
            c.number_format = QTYZ if j in (0, 2) else MONEYZ
            c.font = F_AUTO
        c = ws.cell(rr, 6, f'=IF({g}="","",E{rr}-C{rr})')
        c.number_format = MONEYZ
        c.font = F_AUTO
    lined(ws, 'A', x, x + N_GOODS - 1, 'A', 'F')
    ROWS['smh_g'] = x
    x += N_GOODS + 1
    section(ws, x, '② 按客户')
    x += 1
    for j, h in enumerate(['客户', '商贸销售', '料款', '给他进的货', '自运运费', '税金', '利润']):
        head(ws, x, CL(1 + j), h)
    x += 1
    ws.cell(x, 1, '合计').font = F_TOTAL
    r_tot = x
    x += 1
    r_c = x
    nlist = N_DW
    hc = 'J'
    for k in range(1, nlist + 1):
        rr = x + k - 1
        helper(ws, rr, hc, f'=IFERROR(MATCH({k},wl_cs2,0),0)', INT)
        i = f'${hc}{rr}'
        vals = [f'INDEX(wl_name,{i})', f'INDEX(wl_p_xs,{i})', f'INDEX(wl_p_mat,{i})', f'INDEX(wl_k_buy,{i})', f'INDEX(wl_k_in,{i})',
                f'INDEX(wl_s_tax,{i})']
        for j, v in enumerate(vals):
            c = ws.cell(rr, 1 + j, f'=IF({i}=0,"",{v})')
            c.number_format = GEN if j == 0 else MONEYZ
            c.font = F_AUTO
        c = ws.cell(rr, 7, f'=IF({i}=0,"",B{rr}+C{rr}-D{rr}-E{rr}-F{rr})')
        c.number_format = MONEYZ
        c.font = F_AUTO
    lined(ws, 'A', x, x + nlist - 1, 'A', 'G')
    end_c = x + nlist - 1
    noassign = f'SUMIFS(cg_cost,cg_b,0,cg_ok,1,{between("cg_mi", "段起", "段止")})'
    for j, cl in enumerate('BCDEFG'):
        total(ws, r_tot, cl, f'=SUM({cl}{r_c}:{cl}{end_c})', MONEYZ)
    ws.column_dimensions[hc].hidden = True
    x = end_c + 1
    plain(ws, x, 'A', '没指定客户的进货（购买方空着）')
    auto(ws, x, 'D', f'={noassign}', MONEYZ)
    ROWS['smh_c'] = (r_tot, r_c, x)
    x += 2
    section(ws, x, '③ 每个月（选的那一年）')
    x += 1
    for j, h in enumerate(['月份', '商贸收入', '商贸成本费用', '商贸利润']):
        head(ws, x, CL(1 + j), h)
    x += 1
    r_m = x
    for m in range(1, 13):
        rr = x + m - 1
        idx = mi_of('选年', m)
        ws.cell(rr, 1, f'{m}月').font = F_PLAIN
        for j, k in enumerate(['s_inc', 's_cost', 's_pro']):
            c = ws.cell(rr, 2 + j, f'=IF(AND({idx}>=1,{idx}<={N_MON},{idx}<=月末序),INDEX(md_{k},{idx}),"")')
            c.number_format = MONEYZ
            c.font = F_AUTO
            c.border = BORDER
    ROWS['smh_m'] = r_m
    page(ws, landscape=False, area=f"'{ws.title}'!$A$1:$H${r_m + 11}")


# ===================================================================== 费用明细
def sheet_fym(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '="费用明细　"&选年&"年（车辆费用按摊销月数算；外部车从运费扣的不算）"', 'P')
    widths(ws, {'A': 18, 'B': 10, 'C': 8, **{CL(3 + m): 12 for m in range(1, 13)}, 'P': 14})
    for j, h in enumerate(['费用类别', '类型', '板块'] + [f'{m}月' for m in range(1, 13)] + ['本年合计']):
        head(ws, 3, CL(1 + j), h)
    ws.freeze_panes = 'D4'
    # 类别清单：车辆费用、费用两种类型、有效的
    hc, cc = 'R', 'S'
    for j in range(1, N_CAT + 1):
        rr = 3 + j
        helper(ws, rr, hc, (f'=IF(AND(INDEX(ca_catok,{j})=1,OR(INDEX(ca_cattype,{j})={T["车辆费用"]},INDEX(ca_cattype,{j})={T["费用"]})),1,0)'), INT)
        helper(ws, rr, cc, f'={hc}{rr}' if j == 1 else f'={cc}{rr - 1}+{hc}{rr}', INT)
    cum = f'${cc}$4:${cc}${3 + N_CAT}'
    r0 = 4
    ic = 'T'
    for k in range(1, N_CAT + 1):
        rr = r0 + k - 1
        helper(ws, rr, ic, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${ic}{rr}'
        ws.cell(rr, 1, f'=IF({i}=0,"",INDEX(ca_name,{i}))').font = F_AUTO
        ws.cell(rr, 2, f'=IF({i}=0,"",IF(INDEX(ca_cattype,{i})={T["车辆费用"]},"车辆费用","费用"))').font = F_AUTO
        ws.cell(rr, 3, f'=IF({i}=0,"",CHOOSE(MAX(1,INDEX(ca_catbk,{i})),"运输","商贸","公共"))').font = F_AUTO
        for m in range(1, 13):
            idx = mi_of('选年', m)
            veh = (f'SUMIFS(fy_mamt,fy_s,"<="&{idx},fy_e,">"&{idx},fy_costf,1,fy_cat_i,{i})+SUMIFS(fy_last,fy_e,{idx},fy_costf,1,fy_cat_i,{i})'
                   f'+SUMIFS(zj_vc,zj_mi,{idx},zj_cat_i,{i})')
            fee = f'-SUMIFS(zj_net,zj_mi,{idx},zj_eff,{T["费用"]},zj_cat_i,{i})'
            c = ws.cell(rr, 3 + m, (f'=IF(OR({i}=0,{idx}<1,{idx}>{N_MON},{idx}>月末序),"",IF(INDEX(ca_cattype,{i})={T["车辆费用"]},{veh},{fee}))'))
            c.number_format = MONEYZ
            c.font = F_AUTO
        c = ws.cell(rr, 16, f'=IF({i}=0,"",SUM(D{rr}:O{rr}))')
        c.number_format = MONEYZ
        c.font = F_TOTAL
    for c_ in (hc, cc, ic):
        ws.column_dimensions[c_].hidden = True
    lined(ws, 'A', r0, r0 + N_CAT - 1, 'A', 'P')
    tr_ = r0 + N_CAT
    ws.cell(tr_, 1, '合计').font = F_TOTAL
    for m in range(1, 14):
        total(ws, tr_, CL(3 + m), f'=SUM({CL(3 + m)}{r0}:{CL(3 + m)}{tr_ - 1})', MONEYZ)
    ROWS['fym'] = (r0, tr_)
    page(ws, rows='3:3', area=f"'{ws.title}'!$A$1:$P${tr_}")
