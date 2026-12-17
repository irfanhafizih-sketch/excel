"""A118 report book (第二版), part d: 资金日报 (所有账户每天的收支余额), 单车利润 (每辆车的汇总), 单车明细 (选一辆车), 发票跟踪
(每个单位收了多少钱、开了多少票；选一个单位看每一笔收款开票没有)."""
from rbase118 import *
from report118b import table, dv_sel, btype_name

T = CT
N_DACC = min(N_ACC, 12)          # 资金日报③每天的余额最多列几个账户


# ===================================================================== 资金日报
ZR1_COLS = [('name', '账户', 16, GEN), ('type', '类型', 8, GEN), ('dB', '昨日余额', 14, MONEY), ('din', '今日收入', 13, MONEYZ),
            ('dout', '今日支出', 13, MONEYZ), ('dtin', '今日转入\n（内部调账）', 13, MONEYZ), ('dtout', '今日转出\n（内部调账）', 13, MONEYZ),
            ('dE', '今日余额', 14, MONEY)]
ZR2_COLS = [('memo', '内容（摘要）', 24, GEN), ('cat', '收支类别', 14, GEN), ('inc', '收入', 13, MONEYZ), ('out', '支出', 13, MONEYZ),
            ('acct', '账户', 13, GEN), ('peer', '对方账户', 13, GEN), ('party', '往来单位', 14, GEN), ('emp', '员工', 9, GEN),
            ('ref', '车牌', 11, GEN), ('note', '备注', 14, GEN), ('bal', '本账户余额', 14, MONEY)]


def sheet_zr(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(ZR2_COLS))
    title(ws, '="资金日报　"&TEXT(日_日,"yyyy年m月d日")', last)
    note(ws, '所有账户每天的收入、支出、余额（收付实现，跟资金流水一样）。选一天（空着＝最后记账那天，在首页选的那个月里；不然＝那个月的月底）：'
             '① 那一天每个账户昨日余额、今日收入、支出、自己账户之间转进转出、今日余额；② 那一天的每一笔；③ 那个月每天：所有账户的收入、支出和'
             '记完那天的结余合计，后面是每个账户那天记完的余额。', last, row=2, height=44)
    label(ws, 'A3', '日期')
    sel(ws, 'B3', DATE)
    ws.merge_cells(f'C3:{last}3')
    c = ws['C3']
    c.value = '="现在看："&TEXT(日_日,"yyyy年m月d日")&"（空着＝最后记账那天；年、月在首页选）"'
    c.font = F_NOTE
    # ① 那一天每个账户
    section(ws, 4, '① 那一天每个账户')
    body1 = lambda k, i: (chooser(ACC_TYPES, f'MAX(1,INDEX(ac_acc_t,{i}))') if k == 'type' else
                          f'INDEX(ac_name,{i})' if k == 'name' else f'INDEX(zh_{k},{i})')
    table(ws, ZR1_COLS, 5, 7, N_ACC, 'zh_ac', 'N', body1, total_row=6)
    # ② 那一天的每一笔
    x = 7 + N_ACC + 1
    section(ws, x, '② 那一天的每一笔')
    zi = lambda k, i, t=False: f'INDEX(zj_{k},{i})' + ('&""' if t else '')
    body2 = lambda k, i: {
        'memo': zi('memo', i, True), 'cat': zi('cat', i, True), 'inc': f'IF({zi("inc", i)}=0,"",{zi("inc", i)})',
        'out': f'IF({zi("outp", i)}=0,"",{zi("outp", i)})', 'acct': zi('acct', i, True), 'peer': zi('peer', i, True),
        'party': zi('party', i, True), 'emp': zi('emp', i, True), 'ref': zi('ref', i, True), 'note': zi('note', i, True),
        'bal': zi('bal', i)}[k]
    table(ws, ZR2_COLS, x + 1, x + 3, N_DLIST, 'zj_dlc', 'O', body2, total_row=x + 2)
    # ③ 那个月每天
    y = x + 3 + N_DLIST + 1
    section(ws, y, '③ 那个月每天（所有账户；后面是每个账户那天记完的余额）')
    hdr = ['日期', '收入\n（不含内部调账）', '支出\n（不含内部调账）', '内部调账\n（转出的钱）', '结余合计\n（所有账户）']
    heads(ws, y + 1, 'A', hdr, height=36)
    for j in range(N_DACC):
        L_ = CL(6 + j)
        head(ws, y + 1, L_, '')
        ws[f'{L_}{y + 1}'] = f'={kth_name(j + 1)}'
        ws.column_dimensions[L_].width = max(ws.column_dimensions[L_].width or 0, 13)
    acc_cols = [CL(6 + j) for j in range(N_DACC)]
    open_all = 'SUMIFS(ac_open,ac_acc_ok,1)'
    for d in range(1, 32):
        rr = y + 1 + d
        day = f'(日_月初+{d - 1})'
        ok_ = f'MONTH({day})=MONTH(日_月初)'
        c = ws.cell(rr, 1, f'=IF({ok_},{day},"")')
        c.number_format, c.font = DATE, F_AUTO
        cells = [(2, f'SUMIFS(zj_net,zj_eff,"<>{T["内部调账"]}",zj_net,">0",zj_du,{day})'),
                 (3, f'-SUMIFS(zj_net,zj_eff,"<>{T["内部调账"]}",zj_net,"<0",zj_du,{day})'),
                 (4, f'SUMIFS(zj_outp,zj_eff,{T["内部调账"]},zj_du,{day})'),
                 (5, f'ROUND({open_all}+SUMIFS(zj_net,zj_du,"<="&{day},zj_peer_i,0),2)')]
        for cc, f in cells:
            c = ws.cell(rr, cc, f'=IF({ok_},{f},"")')
            c.number_format, c.font = MONEYZ if cc < 5 else MONEY, F_AUTO
        for j, L_ in enumerate(acc_cols):
            a = f'({kth(j + 1, "zh_ac")})'
            f = (f'=IF(AND({ok_},{a}>0),ROUND(INDEX(ac_open,MAX(1,{a}))+SUMIFS(zj_net,zj_acc_i,{a},zj_du,"<="&{day})'
                 f'-SUMIFS(zj_net,zj_peer_i,{a},zj_du,"<="&{day}),2),"")')
            c = ws.cell(rr, 6 + j, f)
            c.number_format, c.font = MONEY, F_AUTO
    lined(ws, 'A', y + 2, y + 32, 'A', CL(5 + N_DACC))
    tr_ = y + 33
    total(ws, tr_, 'A', '全月')
    for c_ in 'BCD':
        total(ws, tr_, c_, f'=SUM({c_}{y + 2}:{c_}{y + 32})', MONEYZ)
    w = ws.cell(tr_ + 1, 1, f'=IF(zh_ac_n>{N_DACC},"账户超过 {N_DACC} 个：③只列了前 {N_DACC} 个的余额（①有全部的）","")')
    w.font = F_WARN
    ROWS['zr'] = dict(r1=7, r2=x + 3, r3=y + 2)
    for c_ in 'NO':
        ws.column_dimensions[c_].hidden = True
    ws.freeze_panes = 'A4'
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:${CL(max(len(ZR2_COLS), 5 + N_DACC))}${tr_ + 1}")
    cf_first(ws)


def kth_name(j):
    """header of the j-th account column (资金日报③)"""
    return f'IF(zh_ac_n<{j},"",INDEX(ac_name,MATCH({j},zh_ac,0))&"")'


# ===================================================================== 单车利润（每辆车）
DC_COLS = [('plate', '车牌', 11, GEN), ('model', '车型', 16, GEN), ('cnt', '次数', 6, CNT), ('rev', '收入\n（应收金额）', 13, MONEYZ),
           ('cost', '成本', 12, MONEYZ), ('gp', '毛利', 12, MONEYZ), ('comm', '应提成', 11, MONEYZ), ('reb', '客户返点', 11, MONEYZ),
           ('res', '施救费', 11, MONEYZ), ('dedc', '其中从提成\n扣的', 11, MONEYZ), ('mf', '保险管理费\n（估）', 12, MONEYZ),
           ('profit', '单车利润', 13, MONEYZ), ('last', '最后一次', 12, DATE)]


def car_parts(p, lo='车_起', hi='车_止'):
    """formulas of one car (plate key p) for the period: dict key -> formula"""
    crit = f'dd_pk,{p},dd_inp,1'
    zr = lambda code, col_='zj_pl': f'SUMIFS({col_},zj_kk,{p},zj_dd,{code},zj_du,">="&{lo},zj_du,"<="&{hi})'
    yr = lambda code, col_='ys_hamt': f'SUMIFS({col_},ys_kk,{p},ys_dd,{code},ys_du,">="&{lo},ys_du,"<="&{hi})'
    out = {'cnt': f'COUNTIFS({crit})', 'rev': f'SUMIFS(dd_amt,{crit})', 'cost': f'SUMIFS(dd_cost,{crit})',
           'comm': f'SUMIFS(dd_c,{crit})', 'mf': f'SUMIFS(dd_mf,{crit})',
           'reb': f'-({zr(1)}+{yr(1)})', 'res': f'-({zr(2)}+{yr(2)})',
           'dedc': (f'(SUMIFS(zj_dza,zj_kk,{p},zj_du,">="&{lo},zj_du,"<="&{hi})'
                    f'+SUMIFS(ys_dza,ys_kk,{p},ys_du,">="&{lo},ys_du,"<="&{hi}))'),
           'last': f'_xlfn.MAXIFS(dd_du,{crit})'}
    out['gp'] = f'ROUND({out["rev"]}-{out["cost"]},2)'
    out['profit'] = (f'ROUND({out["rev"]}-{out["cost"]}-{out["comm"]}-({out["reb"]})-({out["res"]})+{out["dedc"]}-{out["mf"]},2)')
    return out


def sheet_dc(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = CL(len(DC_COLS))
    title(ws, '="单车利润（每辆车）　"&TEXT(车_起,"yyyy-m-d")&"～"&TEXT(车_止,"yyyy-m-d")', last)
    note(ws, '每辆车选的期间里（空着＝选的那年 1 月 1 日到首页选的月底）修了几次：收入（结算单应收金额）－成本（结算单成本）＝毛利；－接车人应提成'
             '－客户返点－施救费（资金流水、应收应付登记填了这辆车车牌的）＋其中从提成扣的（返点、施救费填了员工的，提成已经少发了，不重复算）'
             '－保险管理费（估：保险公司付的单×这家的管理费比例）＝单车利润。工资、房租这些不分到车上。选一辆车看明细在【单车明细】。',
         last, row=2, height=56)
    label(ws, 'A3', '起始日期')
    sel(ws, 'B3', DATE)
    label(ws, 'C3', '截止日期')
    sel(ws, 'D3', DATE)
    ws.merge_cells(f'E3:{last}3')
    c = ws['E3']
    c.value = f'=IF(dd_pfc_n>{N_CARL},"只列了前 {N_CARL} 辆车（期间选短一点）","")'
    c.font = F_WARN
    body = lambda k, i: {'plate': f'INDEX(dd_plate,{i})', 'model': f'INDEX(dd_model,{i})'}.get(k) or car_parts(f'INDEX(dd_pk,{i})')[k]
    table(ws, DC_COLS, 4, 6, N_CARL, 'dd_pfc', 'O', body, total_row=5)
    cf_bad(ws, f'L6:L{5 + N_CARL}', 'AND(ISNUMBER(L6),L6<-0.005)')
    hc = 'P'
    helper(ws, 2, hc, f'=MAX(6,5+MIN({N_CARL},dd_pfc_n))', INT)
    ws.column_dimensions[hc].hidden = True
    ws.freeze_panes = 'C6'
    ROWS['dc'] = 6
    page(ws, rows='4:4', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${5 + N_CARL},'{ws.title}'!${hc}$2)")
    cf_first(ws)


# ===================================================================== 单车明细（选一辆车）
DM2_COLS = [('du', '收入日期', 12, DATE), ('itxt', '进厂时间', 16, GEN), ('model', '车型', 16, GEN), ('cust', '客户', 12, GEN),
            ('payer', '付款方', 16, GEN), ('btype', '业务类型', 15, GEN), ('er', '接车人', 9, GEN), ('amt', '收入', 12, MONEYZ),
            ('cost', '成本', 12, MONEYZ), ('gp', '毛利', 12, MONEYZ), ('c', '应提成', 11, MONEYZ), ('mf', '保险管理费\n（估）', 12, MONEYZ)]
DM3_COLS = [('du', '日期', 12, DATE), ('cat', '收支类别', 14, GEN), ('memo', '内容', 26, GEN), ('emp', '员工', 9, GEN),
            ('amt', '金额', 12, MONEYZ), ('dza', '从提成扣的', 12, MONEYZ)]


def sheet_dcm(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = CL(len(DM2_COLS))
    title(ws, '="单车明细　"&MID(车_车牌键,2,99)&"　"&TEXT(车_起,"yyyy-m-d")&"～"&TEXT(车_止,"yyyy-m-d")', last)
    note(ws, '选一辆车（空着＝【单车利润】第一辆），期间跟【单车利润】一样（在那张表选）。① 这辆车的单车利润；② 每一次修车（结算单）；'
             '③④ 填了这辆车车牌的客户返点、施救费。', last, row=2, height=30)
    label(ws, 'A3', '车牌')
    sel(ws, 'B3')
    ws.merge_cells(f'C3:{last}3')
    c = ws['C3']
    c.value = '=IF(AND(车_车牌键<>"",COUNTIFS(dd_pk,车_车牌键,dd_inp,1)=0),"这辆车在这个期间没有计入的结算单","")'
    c.font = F_WARN
    section(ws, 4, '① 这辆车')
    heads(ws, 5, 'A', [h for _, h, _, _ in DC_COLS[2:]], height=36)
    parts = car_parts('车_车牌键')
    for j, (k, h, w, f) in enumerate(DC_COLS[2:]):
        c = auto(ws, 6, CL(1 + j), f'=IF(车_车牌键="","",{parts[k]})', f)
        c.font = F_TOTAL
    for j, (k, h, w, f) in enumerate(DC_COLS[2:]):
        ws.column_dimensions[CL(1 + j)].width = max(ws.column_dimensions[CL(1 + j)].width or 0, w)
    x = 8
    section(ws, x, '② 每一次修车（结算单）')
    dx = lambda k, i: f'INDEX(dd_{k},{i})'
    body2 = lambda k, i: {'payer': f'INDEX(dw_name,MAX(1,{dx("pu", i)}))', 'btype': btype_name(dx('tc', i)),
                          'gp': f'ROUND({dx("amt", i)}-{dx("cost", i)},2)'}.get(k) or dx(k, i)
    table(ws, DM2_COLS, x + 1, x + 3, N_CDL, 'dd_cdo', 'O', body2, total_row=x + 2)
    y = x + 3 + N_CDL + 1
    section(ws, y, '③ 客户返点、施救费（资金流水）')
    zi = lambda k, i: f'INDEX(zj_{k},{i})'
    body3 = lambda k, i: {'du': zi('du', i), 'cat': f'{zi("cat", i)}&""', 'memo': f'{zi("memo", i)}&""', 'emp': f'{zi("emp", i)}&""',
                          'amt': f'-{zi("pl", i)}', 'dza': zi('dza', i)}[k]
    table(ws, DM3_COLS, y + 1, y + 3, N_CDL, 'zj_cdl', 'P', body3, total_row=y + 2)
    z = y + 3 + N_CDL + 1
    section(ws, z, '④ 客户返点、施救费（应收应付登记）')
    yi = lambda k, i: f'INDEX(ys_{k},{i})'
    body4 = lambda k, i: {'du': yi('du', i), 'cat': f'INDEX(lb_name,MAX(1,{yi("cat_i", i)}))', 'memo': f'{yi("memo", i)}&""',
                          'emp': f'IF({yi("e", i)}>0,INDEX(yg_name,{yi("e", i)})&"","")', 'amt': f'-{yi("hamt", i)}',
                          'dza': yi('dza', i)}[k]
    table(ws, DM3_COLS, z + 1, z + 3, N_CDL, 'ys_cdl', 'Q', body4, total_row=z + 2)
    ROWS['dcm'] = dict(r1=6, r2=x + 3, r3=y + 3, r4=z + 3)
    for c_ in 'OPQ':
        ws.column_dimensions[c_].hidden = True
    dv_sel(ws, 'B3', '=L_报车牌')
    ws.freeze_panes = 'A4'
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:${last}${z + 2 + N_CDL}")
    cf_first(ws)


# ===================================================================== 发票跟踪
FP1_COLS = [('name', '单位', 20, GEN), ('type', '类型', 9, GEN), ('inv', '要开票', 7, GEN), ('iv0', '开账时已收\n没开票的', 12, MONEYZ),
            ('rcvE', '开账以来\n收的钱', 13, MONEYZ), ('xivE', '开账以来\n开的票', 13, MONEYZ), ('xgap', '已收钱\n还没开票的', 13, MONEYZ),
            ('rcvYr', '本年收的钱', 13, MONEYZ), ('xivYr', '本年开的票', 13, MONEYZ), ('lr', '最近收钱', 12, DATE),
            ('li', '最近开票', 12, DATE)]
FP2_COLS = [('name', '单位', 20, GEN), ('type', '类型', 9, GEN), ('iv0', '开账时已付\n没收票的', 12, MONEYZ),
            ('payE', '开账以来\n付的钱', 13, MONEYZ), ('jivE', '开账以来\n收的票', 13, MONEYZ), ('jgap', '已付钱\n还没收票的', 13, MONEYZ),
            ('payYr', '本年付的钱', 13, MONEYZ), ('jivYr', '本年收的票', 13, MONEYZ), ('li', '最近收票', 12, DATE)]
FP3_COLS = [('du', '收钱日期', 12, DATE), ('ref', '车牌', 11, GEN), ('memo', '内容', 24, GEN), ('acct', '账户', 12, GEN),
            ('rcv', '收的钱\n（含优惠）', 13, MONEYZ), ('ino', '发票号码\n（流水填的）', 16, GEN), ('done', '算开了票的', 13, MONEYZ),
            ('left', '还没开票的', 13, MONEYZ), ('state', '状态', 12, GEN)]
FP4_COLS = [('date_u', '开票日期', 12, DATE), ('no', '发票号码', 22, GEN), ('other', '购方名称', 28, GEN), ('amt', '金额', 13, MONEYZ),
            ('tax', '税额', 11, MONEYZ), ('total', '价税合计', 13, MONEYZ)]


def sheet_fp(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = CL(len(FP1_COLS))
    title(ws, '="发票跟踪　至"&TEXT(月末日,"yyyy-m-d")', last)
    note(ws, '① 销项：每个客户、保险公司开账以来（到首页选的月底）收了多少钱、开了多少票（录入本【销项发票】贴的），已收钱还没开票的＝开账时已收没开票的'
             '＋收的钱－开的票（负数＝先开了票、钱还没收）；跨年也一直累计。保险公司各地分公司开的票按往来单位的「开票名称关键词」都算这家。'
             '② 进项：每个供应商付了多少钱、收了多少票（负数＝票先到、钱还没付，月结的配件商常常这样）。③ 选一个单位（空着＝①第一家），每一笔收款按先收先开对（资金流水填了发票号码的按号码），'
             '列出还没开票的；④ 这个单位的每一张票。', last, row=2, height=56)
    label(ws, 'A3', '单位（③④）')
    ws.merge_cells('B3:C3')
    sel(ws, 'B3')
    dv_sel(ws, 'B3', '=L_报单位')
    ws.merge_cells(f'D3:{last}3')
    c = ws['D3']
    c.value = '=IF(票_单位序<=0,"单位不在往来单位表","现在看："&INDEX(dw_name,票_单位序))'
    c.font = F_NOTE
    section(ws, 4, '① 销项（开给客户、保险公司的票）')

    def body1(k, i):
        if k == 'name':
            return f'INDEX(dw_name,{i})'
        if k == 'type':
            return chooser(DW_TYPES, f'MAX(1,INDEX(dw_type_i,{i}))')
        if k == 'inv':
            return f'IF(INDEX(dw_inv_i,{i})=1,"要","不要")'
        if k == 'iv0':
            return f'INDEX(dw_iv0,{i})'
        if k == 'lr':
            return (f'IF(_xlfn.MAXIFS(zj_du,zj_pu,{i},zj_eff,{T["收款"]},zj_mi,">=1",zj_mi,"<="&末序)=0,"",'
                    f'_xlfn.MAXIFS(zj_du,zj_pu,{i},zj_eff,{T["收款"]},zj_mi,">=1",zj_mi,"<="&末序))')
        if k == 'li':
            return (f'IF(_xlfn.MAXIFS(xf_date_u,xf_party_i,{i},xf_use,1,xf_mi,"<="&末序)=0,"",'
                    f'_xlfn.MAXIFS(xf_date_u,xf_party_i,{i},xf_use,1,xf_mi,"<="&末序))')
        return f'INDEX(wl_{k},{i})'
    table(ws, FP1_COLS, 5, 7, N_FPU, 'wl_xlc', 'N', body1, total_row=6)
    cf_remind(ws, f'G7:G{6 + N_FPU}', 'AND(ISNUMBER(G7),G7>0.005)')
    x = 7 + N_FPU + 1
    section(ws, x, '② 进项（供应商开给我们的票）')

    def body2(k, i):
        if k == 'li':
            return (f'IF(_xlfn.MAXIFS(jf_date_u,jf_party_i,{i},jf_use,1,jf_mi,"<="&末序)=0,"",'
                    f'_xlfn.MAXIFS(jf_date_u,jf_party_i,{i},jf_use,1,jf_mi,"<="&末序))')
        return body1(k, i)
    table(ws, FP2_COLS, x + 1, x + 3, N_FPU, 'wl_jlc', 'O', body2, total_row=x + 2)
    cf_remind(ws, f'F{x + 3}:F{x + 2 + N_FPU}', f'AND(ISNUMBER(F{x + 3}),F{x + 3}>0.005)')
    # ③ 选的单位每一笔收款
    y = x + 3 + N_FPU + 1
    section(ws, y, '③ 这个单位每一笔收款（最早收的先算开了票；流水填了发票号码的按号码算）')
    u = '票_单位序'
    up = upto('zj_mi', '末序')
    tagged = f'SUMIFS(zj_rcv,zj_pu,{u},zj_tg,1,{up})'
    hc = 'Q'
    helper(ws, y, hc, f'=IF({u}<=0,0,MAX(0,ROUND(INDEX(wl_xivE,{u})-{tagged}-INDEX(dw_iv0,{u}),2)))', MONEY)
    nm('报票池', f"'{ws.title}'!${hc}${y}")
    zi = lambda k, i: f'INDEX(zj_{k},{i})'
    done = lambda i: f'IF({zi("tg", i)}=1,{zi("rcv", i)},MIN({zi("rcv", i)},MAX(0,报票池-{zi("rpre", i)})))'
    body3 = lambda k, i: {
        'du': zi('du', i), 'ref': f'{zi("ref", i)}&""', 'memo': f'{zi("memo", i)}&""', 'acct': f'{zi("acct", i)}&""',
        'rcv': zi('rcv', i), 'ino': f'{zi("ino", i)}&""', 'done': done(i), 'left': f'ROUND({zi("rcv", i)}-{done(i)},2)',
        'state': (f'IF(AND({zi("ino", i)}&""<>"",{zi("tg", i)}=0),"发票号码没找到",IF({zi("rcv", i)}-{done(i)}<=0.005,"已开票",'
                  f'IF({done(i)}>0.005,"开了一部分","还没开票")))')}[k]
    table(ws, FP3_COLS, y + 1, y + 3, N_RLIST, 'zj_rlc', 'R', body3, total_row=y + 2)
    cf_remind(ws, f'I{y + 3}:I{y + 2 + N_RLIST}', f'OR(I{y + 3}="还没开票",I{y + 3}="开了一部分",I{y + 3}="发票号码没找到")')
    # ④ 选的单位的每一张票
    z = y + 3 + N_RLIST + 1
    section(ws, z, '④ 这个单位的每一张票（销项发票）')
    xi = lambda k, i: f'INDEX(xf_{k},{i})'
    body4 = lambda k, i: {'date_u': xi('date_u', i), 'no': f'MID({xi("no", i)},2,99)', 'other': f'{xi("other", i)}&""',
                          'amt': xi('amt', i), 'tax': xi('tax', i), 'total': xi('total', i)}[k]
    table(ws, FP4_COLS, z + 1, z + 3, N_RLIST, 'xf_ilc', 'S', body4, total_row=z + 2)
    ROWS['fp'] = dict(r1=7, r2=x + 3, r3=y + 3, r4=z + 3)
    for c_ in 'NOPQRS':
        ws.column_dimensions[c_].hidden = True
    ws.freeze_panes = 'A4'
    page(ws, rows=None, area=f"'{ws.title}'!$A$1:${last}${z + 2 + N_RLIST}")
    cf_first(ws)
