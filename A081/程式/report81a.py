"""A081 report book, part 1: 首页 (经营看板), 利润表, 月度利润, 资产负债表."""
from rbase81 import *
from ledger81 import md_sum, WDc, MDc

# 利润表 lines: (label, spec, kind); spec = md key | [(sign, key), ...] | ('ratio', num, den); kind: 'b' bold, '' normal, '%' ratio
PL = [
    ('一、营业收入', [(1, 'rev_ext'), (1, 'rev_int'), (1, 'rev_oth')], 'b'),
    ('　　煤炭销售收入（对外）', 'rev_ext', ''),
    ('　　煤炭销售收入（卖给集团内公司）', 'rev_int', ''),
    ('　　其他业务收入（加工、装卸、铲车…）', 'rev_oth', ''),
    ('二、营业成本', 'cogs', 'b'),
    ('　　直发成本（这一车的进价＋运费＋进货费用）', 'c_direct', ''),
    ('　　出库成本（移动加权平均＋运费）', 'c_stock', ''),
    ('　　采购调价、内部调价', 'c_adj', ''),
    ('　　调拨运费', 'c_xfer', ''),
    ('　　盘盈盘亏（库存差异，盘亏为正）', 'c_diff', ''),
    ('　　损耗', 'c_loss', ''),
    ('　　没分摊出去的进货费用、加工费用', 'c_pool', ''),
    ('　　其他业务成本', 'c_oth', ''),
    ('三、毛利', 'gross', 'b'),
    ('　　毛利率', ('ratio', 'gross', [(1, 'rev_ext'), (1, 'rev_int'), (1, 'rev_oth')]), '%'),
    ('四、税金及附加（城建、教育附加、印花税）', 'tax_sur', ''),
    ('五、期间费用', [(1, 'e_sell'), (1, 'e_admin'), (1, 'e_fin')], 'b'),
    ('　　销售费用', 'e_sell', ''),
    ('　　管理费用（含管理人员工资、折旧）', 'e_admin', ''),
    ('　　财务费用（利息收入冲减）', 'e_fin', ''),
    ('六、合作分成（合作人应分的利润）', 'coop', ''),
    ('七、营业外收支（收入－支出＋资产处置）', [(1, 'nonop_in'), (-1, 'nonop_out'), (1, 'disp_pl')], ''),
    ('八、利润总额', 'pbt', 'b'),
    ('九、所得税费用（按本年累计利润试算）', 'cit', ''),
    ('十、净利润', 'net', 'b'),
    ('　　净利率', ('ratio', 'net', [(1, 'rev_ext'), (1, 'rev_int'), (1, 'rev_oth')]), '%'),
    ('补充：销售数量（吨）', 'qty_sale', 'q'),
    ('　　　吨煤毛利（元/吨）', ('ratio', 'gross', 'qty_sale'), 'm'),
    ('　　　采购数量（吨）', 'qty_buy', 'q'),
]


def spec_expr(spec, k, lo, hi):
    if isinstance(spec, str):
        return md_sum(spec, k, lo, hi)
    if isinstance(spec, list):
        out = ''
        for sg, key in spec:
            out += ('+' if sg > 0 else '-') + md_sum(key, k, lo, hi)
        return out.lstrip('+')
    _, num, den = spec
    a, b = spec_expr(num, k, lo, hi), spec_expr(den, k, lo, hi)
    return f'IFERROR(({a})/({b}),0)'


def pl_fmt(kind):
    return PCT if kind == '%' else (QTY if kind == 'q' else MONEY)


# ===================================================================================== 利润表
def build_lr(ws, r):
    title(ws, '利润表（内部管理用）', 'K')
    note(ws, '首页选的月份、公司：B 列本月、C 列本年累计（1 月～选的月）。右边是每家公司本年累计、合计，再把集团内部买卖抵掉＝集团合并'
             '（母公司卖给子公司的收入、子公司买进的成本互相抵掉，子公司库存里还没卖出去的那部分内部利润也扣掉）。金额都不含税；'
             '税金及附加、所得税是按税费试算估的，跟代账会计申报的数可能不一样。', 'K', height=50)
    ws['A3'] = '=集团名称&"　"&月份名&"　"&IF(选司序=0,"全部公司合计",选司)'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['项目', '本月', '本年累计', ''] + [f'=IF(司名{k}="","公司 {k}",司名{k})&"（本年）"' for k in range(1, N_CO + 1)]
          + ['合计（本年）', '内部交易抵销', '集团合并（本年）'], height=36)
    widths(ws, {'A': 40, 'B': 14, 'C': 14, 'D': 2, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 14, 'K': 14})
    ws.freeze_panes = 'B6'
    # 内部利润：子公司库存里来自集团内部的部分 × 内部销售毛利率
    hb = 'P'
    helper(ws, 4, hb, '未实现内部利润（月末、年初）')
    rows = {}
    for i, (label, spec, kind) in enumerate(PL):
        rr = 6 + i
        rows[label] = rr
        bold = kind == 'b'
        fn = total if bold else plain
        fn(ws, rr, 'A', label)
        fm = pl_fmt(kind)
        fn(ws, rr, 'B', '=' + spec_expr(spec, 'sel', '本月', '本月'), fm)
        fn(ws, rr, 'C', '=' + spec_expr(spec, 'sel', '年初月', '本月'), fm)
        for k in range(1, N_CO + 1):
            fn(ws, rr, CL(4 + k), f'=IF(司名{k}="","",' + spec_expr(spec, k, '年初月', '本月') + ')', fm)
        fn(ws, rr, 'I', '=' + spec_expr(spec, 'all', '年初月', '本月'), fm)
    ROWS['lr'] = rows
    # 内部交易抵销
    def unreal(crit):
        parts = []
        for k in range(1, N_CO + 1):
            inv = f'(SUMIFS({r.qk("amt")},{r.qk("co_i")},{k})+SUMIFS(ls_dv,ls_co,{k},ls_ym,{crit}))'
            ii = f'SUMIFS(ls_dv,ls_co,{k},ls_typ,"内部入库",ls_ym,{crit})'
            ib = f'(SUMIFS({r.qk("amt")},{r.qk("co_i")},{k})+SUMIFS(ls_dv,ls_co,{k},ls_typ,"采购入库",ls_ym,{crit}))'
            parts.append(f'MAX(0,{inv})*IFERROR({ii}/({ii}+{ib}),0)')
        margin = f'MAX(0,IFERROR(SUMIFS(cc_gp_v,cc_int,1,cc_ym,{crit})/SUMIFS(cc_rev_v,cc_int,1,cc_ym,{crit}),0))'
        return f'ROUND(({"+".join(parts)})*{margin},2)'
    helper(ws, 5, hb, '=' + unreal('c_le'), MONEY)
    helper(ws, 6, hb, '=' + unreal('c_lty'), MONEY)
    helper(ws, 7, hb, f'={hb}5-{hb}6', MONEY)
    helper(ws, 8, hb, '=SUMIFS(md_rev_int,md_ym,">="&年初月,md_ym,"<="&本月)', MONEY)
    nm('内部未实现', f"'{LR}'!${hb}$7")
    nm('内部收入', f"'{LR}'!${hb}$8")
    elim = {'一、营业收入': '-内部收入', '　　煤炭销售收入（卖给集团内公司）': '-内部收入', '二、营业成本': '-内部收入+内部未实现',
            '三、毛利': '-内部未实现', '八、利润总额': '-内部未实现', '十、净利润': '-内部未实现'}
    for label, rr in rows.items():
        kind = [x for x in PL if x[0] == label][0][2]
        fn = total if kind == 'b' else plain
        if label in elim:
            fn(ws, rr, 'J', '=' + elim[label], MONEY)
        else:
            fn(ws, rr, 'J', None)
        if kind == '%':
            base = rows['一、营业收入']
            num = rows['三、毛利'] if '毛利率' in label else rows['十、净利润']
            fn(ws, rr, 'K', f'=IFERROR(K{num}/K{base},0)', PCT)
        elif kind == 'm':
            fn(ws, rr, 'K', f'=IFERROR(K{rows["三、毛利"]}/K{rows["补充：销售数量（吨）"]},0)', MONEY)
        else:
            fn(ws, rr, 'K', f'=I{rr}+N(J{rr})', pl_fmt(kind))
    last = 6 + len(PL)
    plain(ws, last + 1, 'A', '核对：营业收入－营业成本－税金及附加－期间费用－合作分成＋营业外－所得税＝净利润（应为 0）').font = F_HELPER
    chk = (f'=ROUND(C{rows["一、营业收入"]}-C{rows["二、营业成本"]}-C{rows["四、税金及附加（城建、教育附加、印花税）"]}'
           f'-C{rows["五、期间费用"]}-C{rows["六、合作分成（合作人应分的利润）"]}+C{rows["七、营业外收支（收入－支出＋资产处置）"]}'
           f'-C{rows["九、所得税费用（按本年累计利润试算）"]}-C{rows["十、净利润"]},2)')
    plain(ws, last + 1, 'C', chk, MONEY)
    ROWS['lr_check'] = last + 1
    note_r = last + 3
    section(ws, note_r, '说明')
    texts = [
        '收入：日报的销售、直发、销售调价（不含税）；卖给集团内公司的单独一行，集团合并时抵掉。其他业务收入＝资金台帐、费用登记里利润表归属选「其他业务收入」的（加工费、装卸、铲车收入）。',
        '直发成本：这一车的进价（不含税）＋运费成本＋当月进货费用按吨数分摊的；出库成本：从煤场出库按移动加权平均价（库存流水），加这一车的运费。',
        '进货费用（装卸车、倒短、化验…）按当月采购吨数分到每一车，进库存或进直发成本；加工费用（加工人工、耗材、电、铲车、加工设备折旧）按当月加工产出吨数分到加工后的煤。当月没有采购或加工产出的，费用留在「没分摊出去的」。',
        '税金及附加、所得税按【税费试算】的口径估算；工资按工资表（加工岗位的进加工费用，管理、销售的进管理费用、销售费用）。',
        '集团合并：内部销售收入和子公司买进的成本抵掉；子公司月末库存里从集团内部买进的那部分，按内部销售的毛利率扣掉还没实现的利润（估算）。',
    ]
    for i, t in enumerate(texts):
        c = ws.cell(note_r + 1 + i, 1, t)
        c.font = F_NOTE
        c.alignment = A_WRAP
        ws.merge_cells(f'A{note_r + 1 + i}:K{note_r + 1 + i}')
        ws.row_dimensions[note_r + 1 + i].height = 30
    ws.column_dimensions[hb].hidden = True


# ===================================================================================== 月度利润
def build_mr(ws, r):
    title(ws, '月度利润（首页选的年份、公司，每个月一栏）', 'O')
    note(ws, '每个月的利润表，看哪个月赚得多、哪个月亏；首页选的月份以后的月份空着。全年＝1 月～首页选的月份。', 'O', height=30)
    ws['A3'] = '=集团名称&"　"&选年&"年　"&IF(选司序=0,"全部公司合计",选司)'
    ws['A3'].font = F_SECTION
    head(ws, 5, 'A', '项目')
    for m in range(1, 13):
        h = head(ws, 5, CL(1 + m), f'{m}月')
    head(ws, 5, 'N', '全年（到选的月）')
    widths(ws, dict({'A': 40, 'N': 15}, **{CL(1 + m): 12 for m in range(1, 13)}))
    ws.freeze_panes = 'B6'
    rows = {}
    for i, (label, spec, kind) in enumerate(PL):
        rr = 6 + i
        rows[label] = rr
        fn = total if kind == 'b' else plain
        fn(ws, rr, 'A', label)
        for m in range(1, 13):
            ym = f'(选年*100+{m})'
            fn(ws, rr, CL(1 + m), f'=IF({m}>选月,"",' + spec_expr(spec, 'sel', ym, ym) + ')', pl_fmt(kind))
        fn(ws, rr, 'N', '=' + spec_expr(spec, 'sel', '年初月', '本月'), pl_fmt(kind))
    ROWS['mr'] = rows


# ===================================================================================== 资产负债表
BS_LINES = ['货币资金', '应收账款', '预付账款', '其他应收款', '存货', '应交税费借方余额（留抵、多交）', '固定资产净值', '资产合计', None,
            '短期借款', '应付账款', '预收账款', '应付职工薪酬', '应交税费', '其他应付款', '负债合计', None,
            '实收资本', '未分配利润', '　　其中：开账时（倒算）', '　　　　　开账以来累计利润', '　　　　　分红', '所有者权益合计', None,
            '负债和所有者权益合计', '核对：资产－负债－权益（应为 0）']


def build_bs(ws, r):
    title(ws, '资产负债表（内部管理用，首页选的月底）', 'H')
    note(ws, '每家公司一栏，合计＝几家公司加起来（集团内部互相欠的没抵掉，下面单独列出来）。应收应付按每个单位算：客户欠我们的是应收、多收的是预收；'
             '欠供应商、承运商的是应付、多付的是预付；押金、借支、往来款、合作人的钱在其他应收／其他应付。存货＝库存流水月底的结存金额；'
             '应交税费＝开账余额＋按车次算的增值税（销项－进项）＋附加税、印花税、所得税试算＋代扣个税－已交的。最后一行核对应为 0。', 'H', height=58)
    ws['A3'] = '=集团名称&"　"&TEXT(月末,"yyyy年m月d日")'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['项目'] + [f'=IF(司名{k}="","公司 {k}",司名{k})' for k in range(1, N_CO + 1)] + ['合计', '说明'], height=30)
    widths(ws, {'A': 36, 'B': 15, 'C': 15, 'D': 15, 'E': 15, 'F': 15, 'G': 40})
    ws.freeze_panes = 'B6'
    rb, zj, gz, gd, qk = r.rb, r.zj, r.gz, r.gd, r.qk
    # 固定资产辅助（隐藏）：每台设备月底的净值
    fa0, fac = 6, ['K', 'L', 'M', 'N', 'O', 'P', 'Q']
    for c_, h in zip(fac, ['公司序', '有效', '购入序', '处置序', '原值', '月底累计折旧', '月底净值']):
        head(ws, 5, c_, h, helper=True)
    for i in range(GD1 - R0 + 1):
        rr, er = fa0 + i, R0 + i
        e = lambda k: r.cell(GD, GDc[k], er)
        helper(ws, rr, 'K', f'=N({e("co_i")})')
        helper(ws, rr, 'L', f'=N({e("ok")})')
        helper(ws, rr, 'M', f'=N({e("acq")})')
        helper(ws, rr, 'N', f'=N({e("di")})')
        helper(ws, rr, 'O', f'=N({e("cost")})')
        acc = (f'=IF(L{rr}=0,0,N({e("base")})+N({e("mdep")})*MAX(0,MIN(本月序,N({e("end")}))-N({e("s0")})+1)*(N({e("n")})>0)'
               f'+IF(AND(N({e("n")})>0,N({e("last")})<=本月序,N({e("last")})<=N({e("di")})),N({e("last_adj")}),0))')
        helper(ws, rr, 'P', acc)
        helper(ws, rr, 'Q', f'=IF(AND(L{rr}=1,M{rr}<=本月序,N{rr}>本月序),O{rr}-P{rr},0)')
    fa1 = fa0 + GD1 - R0
    for c_ in fac:
        ws.column_dimensions[c_].hidden = True
    # 个人代付账户（隐藏）：每个账户月底的余额；个人代付的不算货币资金，正数＝他拿着公司的钱（其他应收），负数＝公司欠他（其他应付）
    pac = ['R', 'S', 'T']
    for c_, h in zip(pac, ['账户公司序', '个人代付', '月底余额']):
        head(ws, 5, c_, h, helper=True)
    zjr = r.zj
    for i in range(ACC1 - ACC0 + 1):
        rr, er = fa0 + i, ACC0 + i
        e = lambda k: r.cell(JC, ACCc[k], er)
        helper(ws, rr, 'R', f'=IF({e("name")}="",0,IFERROR(MATCH({e("co_u")},' + r.c(JC, COc['name'], CO0, CO0 + N_CO - 1) + ',0),0))')
        helper(ws, rr, 'S', f'=IF({e("type")}="个人代付",1,0)')
        tr_ = lambda col_: (f'SUMIFS({zjr(col_)},{zjr("peer_i")},{i + 1},{zjr("type")},"内部转账",{zjr("ok")},1,{zjr("chk")},0,'
                            f'{zjr("ym")},c_le)')
        helper(ws, rr, 'T', f'=IF(S{rr}=0,0,N({e("open")})+SUMIFS({zjr("net")},{zjr("acct_i")},{i + 1},{zjr("ok")},1,{zjr("ym")},c_le)'
                            f'+{tr_("out")}-{tr_("inc")})')
    pa1 = fa0 + ACC1 - ACC0
    for c_ in pac:
        ws.column_dimensions[c_].hidden = True
    pers = lambda k, sign: f'SUMIFS($T${fa0}:$T${pa1},$R${fa0}:$R${pa1},{k},$S${fa0}:$S${pa1},1,$T${fa0}:$T${pa1},"{sign}0")'
    rows = {}
    rr = 6
    for line in BS_LINES:
        if line is None:
            rr += 1
            continue
        rows[line] = rr
        rr += 1
    ROWS['bs'] = rows
    qo = lambda item, k: r.cell(QC, CL(CI(QOc['c1']) + k - 1), QO0 + [x for x, _ in QC_ITEMS].index(item))
    zt = lambda k, typ, extra='': f'SUMIFS({zj("net")},{zj("co_i")},{k},{zj("type")},"{typ}",{zj("ok")},1,{zj("chk")},0,{zj("ym")},c_le{extra})'
    mds = lambda key, k: f'SUMIFS(md_{key},md_k,{k},md_ym,"<="&本月)'
    for k in range(1, N_CO + 1):
        col_ = CL(1 + k)
        h, o = f'wd_h{k}', f'wd_o{k}'
        eq_dev = (f'(SUMIFS({gd("pay")},{gd("co_i")},{k},{gd("ok")},1,{gd("vendor_i")},0,{gd("acq")},">="&开账序,{gd("acq")},"<="&本月序)'
                  f'+{zt(k, "资产购置", f",{zj("party_i")},0")}'
                  f'-SUMIFS({gd("disp_amt")},{gd("co_i")},{k},{gd("ok")},1,{gd("di")},">="&开账序,{gd("di")},"<="&本月序)'
                  f'+{zt(k, "资产处置")})')
        dc = f'SUMIFS({zj("net")},{zj("co_i")},{k},{zj("ok")},1,{zj("chk")},1,{zj("ym")},c_le)'
        si = f'({qo("其他应付-社保公积金", k)}+{mds("wage_si", k)}+{zt(k, "社保公积金")})'
        tax = (f'({qo("应交税费", k)}+{mds("vat_book", k)}+{mds("city", k)}+{mds("edu", k)}+{mds("edu2", k)}+{mds("stamp", k)}+{mds("cit", k)}'
               f'+{mds("iit", k)}+{zt(k, "税费")})')
        f = {
            '货币资金': (f'SUMIFS({r.acc("open")},{r.acc("co_u")},司名{k})+SUMIFS({zj("net")},{zj("co_i")},{k},{zj("ok")},1,{zj("ym")},c_le)'
                     f'-SUMIFS({zj("net")},{zj("peer_co")},{k},{zj("type")},"内部转账",{zj("ok")},1,{zj("chk")},0,{zj("ym")},c_le)'
                     f'-{pers(k, ">")}-{pers(k, "<")}'),
            '应收账款': f'SUMIFS({h},wd_kind,"客户",{h},">0")+SUMIFS({h},wd_kind,"内部公司",{h},">0")',
            '预付账款': f'SUMIFS({h},{h},">0")-SUMIFS({h},wd_kind,"客户",{h},">0")-SUMIFS({h},wd_kind,"内部公司",{h},">0")',
            '其他应收款': f'SUMIFS({o},{o},">0")+MAX(0,-{eq_dev})+MAX(0,-{dc})+{pers(k, ">")}',
            '存货': f'SUMIFS({qk("amt")},{qk("co_i")},{k})+SUMIFS(ls_dv,ls_co,{k},ls_ym,c_le)',
            '应交税费借方余额（留抵、多交）': f'MAX(0,-{tax})',
            '固定资产净值': f'SUMIFS($Q${fa0}:$Q${fa1},$K${fa0}:$K${fa1},{k})',
            '短期借款': f'{qo("短期借款", k)}+{zt(k, "借入")}+{zt(k, "还款")}',
            '应付账款': f'-SUMIFS({h},wd_kind,"<>客户",{h},"<0")',
            '预收账款': f'-SUMIFS({h},wd_kind,"客户",{h},"<0")',
            '应付职工薪酬': f'{qo("应付职工薪酬", k)}+{mds("wage_net", k)}+{zt(k, "发工资")}',
            '应交税费': f'MAX(0,{tax})',
            '其他应付款': f'-SUMIFS({o},{o},"<0")+{si}+MAX(0,{eq_dev})+MAX(0,{dc})-{pers(k, "<")}',
            '实收资本': f'{qo("实收资本", k)}+{zt(k, "股东投入")}',
            '　　其中：开账时（倒算）': f'N({r.cell(QC, CL(CI(QOc["c1"]) + k - 1), QO_RE)})',
            '　　　　　开账以来累计利润': mds('net', k),
            '　　　　　分红': zt(k, '分红'),
        }
        for line, ex in f.items():
            plain(ws, rows[line], col_, f'=IF(司名{k}="","",ROUND({ex},2))', MONEY)
        cl = lambda line: f'N({col_}{rows[line]})'
        sums = {'资产合计': '+'.join(cl(x) for x in BS_LINES[:7]),
                '负债合计': '+'.join(cl(x) for x in BS_LINES[9:15]),
                '未分配利润': '+'.join(cl(x) for x in ('　　其中：开账时（倒算）', '　　　　　开账以来累计利润', '　　　　　分红')),
                }
        for line, ex in sums.items():
            total(ws, rows[line], col_, f'=IF(司名{k}="","",{ex})', MONEY)
        total(ws, rows['所有者权益合计'], col_, f'=IF(司名{k}="","",{cl("实收资本")}+{cl("未分配利润")})', MONEY)
        total(ws, rows['负债和所有者权益合计'], col_, f'=IF(司名{k}="","",{cl("负债合计")}+{cl("所有者权益合计")})', MONEY)
        total(ws, rows['核对：资产－负债－权益（应为 0）'], col_, f'=IF(司名{k}="","",ROUND({cl("资产合计")}-{cl("负债和所有者权益合计")},2))', MONEY)
    for line, rr_ in rows.items():
        fn = total if line in ('资产合计', '负债合计', '所有者权益合计', '负债和所有者权益合计', '核对：资产－负债－权益（应为 0）', '未分配利润') else plain
        fn(ws, rr_, 'A', line)
        fn(ws, rr_, 'F', f'=SUM(B{rr_}:E{rr_})', MONEY)
    for line, txt in (('货币资金', '账户开账余额＋资金台帐的收支（两家公司账户互转按账户算；个人代付账户不算）'), ('存货', '库存流水月底的结存金额（期初库存＋所有进出）'),
                      ('其他应收款', '押金、借支、往来款、借给别家公司的、待查的钱、个人代付账户是正数的'), ('其他应付款', '合作人的钱、往来款、代扣的社保公积金、设备款、待查的钱、个人代付账户（公司欠垫钱的人）'),
                      ('应交税费', '负数放到资产那边的「应交税费借方余额」'), ('未分配利润', '开账倒算＋开账以来每个月的净利润－分红')):
        plain(ws, rows[line], 'G', txt).font = F_HELPER
    chk = rows['核对：资产－负债－权益（应为 0）']
    cf_bad(ws, f'B{chk}:F{chk}', f'AND(ISNUMBER(B{chk}),ABS(B{chk})>0.005)')
    # 集团内部往来
    r2 = chk + 2
    section(ws, r2, '集团内部往来（两家公司互相欠的钱：两边记的应该一样，一正一负加起来是 0）')
    heads(ws, r2 + 1, 'A', ['两家公司', '前一家记的（对方欠它）', '后一家记的（对方欠它）', '加起来（应为 0）', '', '', '说明'])
    pairs = [(a, b) for a in range(1, N_CO + 1) for b in range(a + 1, N_CO + 1)]
    for i, (a, b) in enumerate(pairs):
        rr_ = r2 + 2 + i
        side = lambda x, y: (f'SUMIFS(wd_h{x},wd_pco,{y})+SUMIFS(wd_o{x},wd_pco,{y})')
        plain(ws, rr_, 'A', f'=IF(OR(司名{a}="",司名{b}=""),"",司名{a}&" ↔ "&司名{b})')
        plain(ws, rr_, 'B', f'=IF(OR(司名{a}="",司名{b}=""),"",{side(a, b)})', MONEY)
        plain(ws, rr_, 'C', f'=IF(OR(司名{a}="",司名{b}=""),"",{side(b, a)})', MONEY)
        plain(ws, rr_, 'D', f'=IF(OR(司名{a}="",司名{b}=""),"",ROUND(B{rr_}+C{rr_},2))', MONEY)
        plain(ws, rr_, 'G', f'=IF(N(D{rr_})=0,"","对不上：一边漏记了（例如母公司收了子公司的货款，子公司没记付款）")')
        cf_bad(ws, f'D{rr_}', f'AND(ISNUMBER(D{rr_}),ABS(D{rr_})>0.005)')
    ROWS['bs_pairs'] = (r2 + 2, r2 + 1 + len(pairs))


# ===================================================================================== 首页（经营看板）
def build_home(ws, r):
    title(ws, '=集团名称&" · 煤炭经营看板"', 'J', height=30)
    note(ws, '黄格选年份、月份、公司（选「合计」＝所有公司加起来）；所有报表跟着变。下面先看本月和本年的关键数，再看谁欠我们、我们欠谁、库存压了多少、'
             '费用花在哪；最下面「要处理的问题」有红字就去对应的表改。点表名可以跳过去。', 'J', height=44)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(N({r.at(JC, "$C$" + str(SET["open"]))})>0,IF(ISNUMBER({r.at(JC, "$B$" + str(SET["open"]))}),'
                       f'"✔ 录入本已连上","✘ 录入本基础资料的开账日期没填"),{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:F3')
    for c_, t in (('A', '年份'), ('C', '月份'), ('E', '公司')):
        plain(ws, 4, c_, t).font = F_TOTAL
    plain(ws, 4, 'G', '=月份名&"　"&IF(选司序=0,"所有公司合计",选司)&"　开账："&TEXT(开账日,"yyyy-mm-dd")').font = F_SECTION
    widths(ws, {'A': 36, 'B': 15, 'C': 15, 'D': 15, 'E': 28, 'F': 15, 'G': 15, 'H': 15, 'I': 15, 'J': 22})
    ws.freeze_panes = 'A5'
    lr = ROWS['lr']
    rr = 6
    section(ws, rr, '① 关键数（' + '本月、本年累计）')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年累计', '', '项目', '月底余额'])
    key = [('销售数量（吨）', '补充：销售数量（吨）', QTY), ('煤炭销售收入（不含税）', None, MONEY), ('毛利', '三、毛利', MONEY),
           ('毛利率', '　　毛利率', PCT), ('吨煤毛利', '　　　吨煤毛利（元/吨）', MONEY), ('净利润', '十、净利润', MONEY),
           ('采购数量（吨）', '　　　采购数量（吨）', QTY)]
    for i, (label, line, fm) in enumerate(key):
        r_ = rr + 2 + i
        plain(ws, r_, 'A', label)
        if line:
            plain(ws, r_, 'B', f"='{LR}'!B{lr[line]}", fm)
            plain(ws, r_, 'C', f"='{LR}'!C{lr[line]}", fm)
        else:
            plain(ws, r_, 'B', f"='{LR}'!B{lr['　　煤炭销售收入（对外）']}+'{LR}'!B{lr['　　煤炭销售收入（卖给集团内公司）']}", fm)
            plain(ws, r_, 'C', f"='{LR}'!C{lr['　　煤炭销售收入（对外）']}+'{LR}'!C{lr['　　煤炭销售收入（卖给集团内公司）']}", fm)
    bs = ROWS['bs']
    bsel = lambda line: (f"=IF(选司序=0,'{BSH}'!F{bs[line]},INDEX('{BSH}'!B{bs[line]}:E{bs[line]},选司序))")
    right = [('客户欠我们（应收账款）', '应收账款', MONEY), ('我们欠供应商、运费（应付账款）', '应付账款', MONEY), ('资金余额（银行＋现金）', '货币资金', MONEY),
             ('库存金额', '存货', MONEY), ('库存数量（吨）', None, QTY), ('应交税费', '应交税费', MONEY), ('资产负债表核对（应为 0）', '核对：资产－负债－权益（应为 0）', MONEY)]
    for i, (label, line, fm) in enumerate(right):
        r_ = rr + 2 + i
        plain(ws, r_, 'E', label)
        if line:
            plain(ws, r_, 'F', bsel(line), fm)
        else:
            plain(ws, r_, 'F', '=SUMIFS(qk_qty_all,qk_co_all,司条件)+SUMIFS(ls_dq,ls_co,司条件,ls_ym,c_le)', fm)
    nm('qk_qty_all', r.qk('qty'))
    nm('qk_co_all', r.qk('co_i'))
    hidden_names(ws, [('司条件', '=IF(选司序=0,">0",选司序)', None)], col_label='V', col_value='W', row0=2)
    rr = rr + 2 + len(key) + 1
    ROWS['home_key'] = rr
    # ② 谁欠我们 ③ 我们欠谁（前 8）
    ROWS['home_ar'] = rr + 2
    section(ws, rr, '② 谁欠我们最多（应收，前 8）')
    section(ws, rr, '③ 我们欠谁最多（应付，前 8）', 'E')
    heads(ws, rr + 1, 'A', ['单位', '欠我们', '信用额度', ''])
    heads(ws, rr + 1, 'E', ['单位', '我们欠', '类型'])
    wcol = lambda k: f"'{WD}'!${WDc[k]}${D0}:${WDc[k]}${D0 + WL1 - R0}"
    for i in range(8):
        r_ = rr + 2 + i
        ar = f'LARGE(wd_ar_rank,{i + 1})'
        plain(ws, r_, 'B', f'=IFERROR(IF({ar}<=0.005,"",ROUND({ar},2)),"")', MONEY)
        plain(ws, r_, 'A', f'=IF(B{r_}="","",INDEX(wd_name,MATCH({ar},wd_ar_rank,0)))')
        plain(ws, r_, 'C', f'=IF(B{r_}="","",INDEX(wd_credit,MATCH({ar},wd_ar_rank,0)))', MONEY)
        plain(ws, r_, 'D', f'=IF(B{r_}="","",IF(AND(N(C{r_})>0,B{r_}>C{r_}),"超额度",""))')
        ap = f'LARGE(wd_ap_rank,{i + 1})'
        plain(ws, r_, 'F', f'=IFERROR(IF({ap}<=0.005,"",ROUND({ap},2)),"")', MONEY)
        plain(ws, r_, 'E', f'=IF(F{r_}="","",INDEX(wd_name,MATCH({ap},wd_ap_rank,0)))')
        plain(ws, r_, 'G', f'=IF(F{r_}="","",INDEX(wd_kind,MATCH({ap},wd_ap_rank,0)))')
    cf_bad(ws, f'D{rr + 2}:D{rr + 9}', f'D{rr + 2}="超额度"')
    rr += 11
    # ④ 库存 ⑤ 费用
    ROWS['home_kc'] = rr + 2
    section(ws, rr, '④ 库存（月底，按金额前 8）')
    section(ws, rr, '⑤ 本月费用（前 8）', 'F')
    heads(ws, rr + 1, 'A', ['煤种', '吨数', '金额', '均价'])
    heads(ws, rr + 1, 'F', ['类别', '本月', '本年'])
    for i in range(8):
        r_ = rr + 2 + i
        v = f'LARGE(kc_rank,{i + 1})'
        plain(ws, r_, 'C', f'=IFERROR(IF({v}<=0.005,"",ROUND({v},2)),"")', MONEY)
        plain(ws, r_, 'A', f'=IF(C{r_}="","",INDEX(kc_name,MATCH({v},kc_rank,0)))')
        plain(ws, r_, 'B', f'=IF(C{r_}="","",INDEX(kc_qty,MATCH({v},kc_rank,0)))', QTY)
        plain(ws, r_, 'D', f'=IF(C{r_}="","",IFERROR(C{r_}/B{r_},""))', MONEY)
        e_ = f'LARGE(fyr_rank,{i + 1})'
        plain(ws, r_, 'G', f'=IFERROR(IF({e_}<=0.005,"",ROUND({e_},2)),"")', MONEY)
        plain(ws, r_, 'F', f'=IF(G{r_}="","",INDEX(fyr_name,MATCH({e_},fyr_rank,0)))')
        plain(ws, r_, 'H', f'=IF(G{r_}="","",INDEX(fyr_year,MATCH({e_},fyr_rank,0)))', MONEY)
    rr += 11
    # ⑥ 各公司本月对比
    ROWS['home_co'] = rr + 2
    section(ws, rr, '⑥ 各公司（本年累计）')
    heads(ws, rr + 1, 'A', ['项目'] + [f'=IF(司名{k}="","公司 {k}",司名{k})' for k in range(1, N_CO + 1)] + ['合计', '集团合并'])
    comp = [('销售数量（吨）', '补充：销售数量（吨）', QTY), ('营业收入', '一、营业收入', MONEY), ('毛利', '三、毛利', MONEY), ('净利润', '十、净利润', MONEY)]
    for i, (label, line, fm) in enumerate(comp):
        r_ = rr + 2 + i
        plain(ws, r_, 'A', label)
        for k in range(1, N_CO + 1):
            plain(ws, r_, CL(1 + k), f"='{LR}'!{CL(4 + k)}{lr[line]}", fm)
        plain(ws, r_, 'F', f"='{LR}'!I{lr[line]}", fm)
        plain(ws, r_, 'G', f"='{LR}'!K{lr[line]}", fm)
    for i, (label, line) in enumerate((('应收账款（月底）', '应收账款'), ('存货（月底）', '存货'), ('货币资金（月底）', '货币资金'))):
        r_ = rr + 2 + len(comp) + i
        plain(ws, r_, 'A', label)
        for k in range(1, N_CO + 1):
            plain(ws, r_, CL(1 + k), f"='{BSH}'!{CL(1 + k)}{bs[line]}", MONEY)
        plain(ws, r_, 'F', f"='{BSH}'!F{bs[line]}", MONEY)
    rr += 2 + len(comp) + 3 + 1
    # ⑦ 本年每个月
    section(ws, rr, '⑦ 本年每个月（销售、毛利、净利润）')
    head(ws, rr + 1, 'A', '项目')
    for m in range(1, 13):
        head(ws, rr + 1, CL(1 + m), f'{m}月')
    mr = ROWS['mr']
    trend = [('销售数量（吨）', '补充：销售数量（吨）', QTY), ('营业收入', '一、营业收入', MONEY), ('毛利', '三、毛利', MONEY), ('净利润', '十、净利润', MONEY)]
    for i, (label, line, fm) in enumerate(trend):
        r_ = rr + 2 + i
        plain(ws, r_, 'A', label)
        for m in range(1, 13):
            plain(ws, r_, CL(1 + m), f"='{MR}'!{CL(1 + m)}{mr[line]}", fm)
    ROWS['home_trend'] = (rr + 2, rr + 1 + len(trend))
    for m in range(1, 13):
        ws.column_dimensions[CL(1 + m)].width = max(ws.column_dimensions[CL(1 + m)].width or 0, 12)
    rr += 2 + len(trend) + 1
    # ⑧ 要处理的问题
    section(ws, rr, '⑧ 要处理的问题（数字不是 0 就去那张表看）')
    heads(ws, rr + 1, 'A', ['问题', '个数／金额', '去哪里看'])
    probs = [
        ('日报明细有红字要改的行', f'=SUMPRODUCT(({r.rb("tip")}<>"")*(LEFT({r.rb("tip")},2)<>"注意")*(LEFT({r.rb("tip")},1)<>"（"))', RB),
        ('资金台帐有红字要改的行', f'=SUMPRODUCT(({r.zj("tip")}<>"")*(LEFT({r.zj("tip")},2)<>"注意")*(LEFT({r.zj("tip")},1)<>"（"))', ZJ),
        ('加工单、盘点损耗、费用登记有红字的行',
         f'=SUMPRODUCT(({r.jg("tip")}<>"")*(LEFT({r.jg("tip")},2)<>"注意")*(LEFT({r.jg("tip")},1)<>"（"))'
         f'+SUMPRODUCT(({r.pd("tip")}<>"")*(LEFT({r.pd("tip")},2)<>"注意")*(LEFT({r.pd("tip")},1)<>"（"))'
         f'+SUMPRODUCT(({r.fy("tip")}<>"")*(LEFT({r.fy("tip")},2)<>"注意")*(LEFT({r.fy("tip")},1)<>"（"))', JG),
        ('负库存出库（卖的比库存多，成本是估的）', f'=SUMPRODUCT((LEFT({loc(LS, "Q", D0, D0 + NL - 1)},3)="负库存")*1)', LS),
        ('待查的资金（类别、单位、对方账户没填对），金额', f'=SUMIFS({r.zj("net")},{r.zj("chk")},1,{r.zj("ok")},1)', ZJ),
        ('超过信用额度的客户', f'=SUMPRODUCT((wd_credit>0)*(wd_ar_rank>wd_credit))', XSH),
        ('集团内部往来对不上的（两家公司记的不一样）',
         f"=COUNTIF('{BSH}'!D{ROWS['bs_pairs'][0]}:D{ROWS['bs_pairs'][1]},\">0.005\")+COUNTIF('{BSH}'!D{ROWS['bs_pairs'][0]}:D{ROWS['bs_pairs'][1]},\"<-0.005\")", BSH),
        ('本月没分摊出去的进货费用、加工费用', '=' + md_sum('c_pool', 'sel', '本月', '本月'), JGB),
        ('资产负债表不平（核对不是 0）', f"=COUNTIF('{BSH}'!B{bs['核对：资产－负债－权益（应为 0）']}:E{bs['核对：资产－负债－权益（应为 0）']},\">0.005\")"
                                   f"+COUNTIF('{BSH}'!B{bs['核对：资产－负债－权益（应为 0）']}:E{bs['核对：资产－负债－权益（应为 0）']},\"<-0.005\")", BSH),
    ]
    for i, (label, f_, sheet) in enumerate(probs):
        r_ = rr + 2 + i
        plain(ws, r_, 'A', label)
        plain(ws, r_, 'B', f_, MONEY if '金额' in label or '费用' in label else INT)
        c_ = plain(ws, r_, 'C', f'=HYPERLINK("#\'{sheet}\'!A1","→ {sheet}")')
        c_.font = F_LINK
        cf_bad(ws, f'B{r_}', f'AND(ISNUMBER(B{r_}),ABS(B{r_})>0.005)')
    ROWS['home_probs'] = (rr + 2, rr + 1 + len(probs))
    rr += 2 + len(probs) + 1
    # ⑨ 报表目录
    section(ws, rr, '⑨ 报表（点名字跳过去）')
    links = [LR, MR, BSH, KC, PDB, JGB, CC, LS, XSH, CGH, YFH, DZ, ZJB, FYF, SF, SFH, HTZ, CXQ, HZB, SM]
    for i, n in enumerate(links):
        c_ = ws.cell(rr + 1 + i // 5, 1 + 2 * (i % 5), f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
