"""Report book, part B: 车队对账, 电价计算 (how the power company's prices and bill add up, the platform's prices), 电损分析, 度电成本
(变动成本、基本电费、固定成本摊到每一度；保本、利用率、规模情景、保本定价)."""
from rbase96 import *
from report96 import top, mon_hdr, lined, table

N_LIST = 30 if SMALL else 80


# ===================================================================== 车队对账
def build_cd(ws, r):
    last = 'O'
    top(ws, '车队对账（预存余额、平台余额、充电量、收入）', last,
        '每个车队（和拉卡拉、散客）：月初预存＋本月收款－本月消费（售电登记的订单总额）＝月末预存（正数＝车队预存在我们这里的钱；负数＝车队欠我们）。'
        '平台余额＝售电登记里这个车队到选的月份最后一行的本期平台余额；差额＝月末预存－平台余额（钱到了还没充到平台、平台先充了钱还没到…）。'
        '收入是不含税的。', note_h=58)
    widths(ws, {'A': 30, 'B': 10, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 14, 'K': 14, 'L': 14, 'M': 14, 'N': 14,
                'O': 14})
    W = lambda k: lambda i: f'INDEX(wlg_{k},{i})'
    tname = lambda i: f'CHOOSE(MAX(1,INDEX(wlg_t,{i})),{",".join(chr(34) + x + chr(34) for x in DW_TYPES)})'
    cols = [('A', '车队／客户', W('name'), None, False), ('B', '类型', tname, None, False),
            ('C', '月初预存', lambda i: f'-INDEX(wlg_hb,{i})', MONEY, True),
            ('D', '本月收款', W('rcvm'), MONEY, True), ('E', '本月消费\n（订单总额）', W('conm'), MONEY, True),
            ('F', '月末预存', lambda i: f'-INDEX(wlg_he,{i})', MONEY, True),
            ('G', '平台余额\n（售电登记）', lambda i: f'IF(INDEX(wlg_pbal,{i})="","",INDEX(wlg_pbal,{i}))', MONEY, True),
            ('H', '差额\n（月末预存－\n平台余额）', lambda i: f'IF(INDEX(wlg_pbal,{i})="","",-INDEX(wlg_he,{i})-INDEX(wlg_pbal,{i}))', MONEY, True),
            ('I', '本月充电量\n（度）', W('kwm'), KWH, True), ('J', '本月收入\n（不含税）', W('revm'), MONEY, True),
            ('K', '本年收款', W('rcvy'), MONEY, True), ('L', '本年消费', W('cony'), MONEY, True), ('M', '本年充电量\n（度）', W('kwy'), KWH, True),
            ('N', '本年收入\n（不含税）', W('revy'), MONEY, True),
            ('O', '平均单价\n（本年，含税\n元/度）', lambda i: div(f'INDEX(wlg_cony,{i})', f'INDEX(wlg_kwy,{i})'), UPRICE, False)]
    first, end = table(ws, 4, cols, N_LIST, 'wlg_cc', 'Q')
    ws.row_dimensions[4].height = 50
    ROWS['cd_first'] = first
    ROWS['cd_total'] = first - 1
    total(ws, first - 1, 'O', '=' + div(f'L{first - 1}', f'M{first - 1}'), UPRICE)
    cf_bad(ws, f'H{first}:H{end}', f'AND(ISNUMBER(H{first}),ABS(H{first})>0.005)')
    ws.freeze_panes = f'B{first}'
    landscape(ws)
    ws.print_area = f'A1:{last}{end}'


# ===================================================================== 电价计算
def build_djs(ws, r):
    last = 'G'
    top(ws, '电价计算（供电局的电价、账单，平台的售价）', last,
        '一步一步算给你看：① 供电局的分时电度电价＝代理购电价格＋上网环节线损电价＋电度输配电价＋政府性基金及附加＋系统运行费折价（电价表里选的月份最近的一行）；'
        '② 本月账单每一项＝电量×单价，跟账单上的数比（差额一般是系统运行费按实际分摊、功率因数调整、电价表不是这个月的）；③ 平台的售价：分时电量×（电费单价＋服务费单价），'
        '跟平台实收比；④ 每度电的购电价、售价、价差。', note_h=72)
    widths(ws, {'A': 50, 'B': 16, 'C': 16, 'D': 16, 'E': 16, 'F': 16, 'G': 56})
    # 电价表那一行
    best = f'_xlfn.MAXIFS({r.dj("mi")},{r.dj("ok")},1,{r.dj("mi")},"<="&月序)'
    nxt = f'_xlfn.MINIFS({r.dj("mi")},{r.dj("ok")},1,{r.dj("mi")},">"&月序)'
    hidden = [('报_价前', f'=COUNTIFS({r.dj("ok")},1,{r.dj("mi")},"<="&月序)', INT),
              ('报_价行', f'=IF(报_价前>0,IFERROR(MATCH({best},{r.dj("mi")},0),0),IF(COUNTIFS({r.dj("ok")},1)=0,0,'
                         f'IFERROR(MATCH({nxt},{r.dj("mi")},0),0)))', INT)]
    for k in ('p1', 'p2', 'p3', 'p4', 'p5', 'p6', 'p7', 'tp', 'tf', 'tv', 'pd', 'pc', 'ep', 'ef', 'ev', 'sp', 'sf', 'sv'):
        hidden.append((f'价_{k}', f'=IF(报_价行=0,0,N(INDEX({r.dj(k)},报_价行)))', PRICE6))
    hidden.append(('价_月', f'=IF(报_价行=0,"",TEXT(INDEX({r.dj("month")},报_价行),"yyyy年m月"))', None))
    from rbase96 import hidden_names
    hidden_names(ws, hidden, 'X', 'Y')
    auto(ws, 3, 'A', '=IF(报_价行=0,"电价表还没有电价（先填【电价表】）",IF(报_价前>0,"用的电价表：起用月份 "&价_月,'
                     '"选的月份以前没有电价表，先用以后月份的（起用 "&价_月&"）：按单价算跟账单的差，有一部分是两个月电价不一样"))', None)
    ws.merge_cells('A3:G3')
    # ① 分时电价
    x = 5
    section(ws, x, '① 供电局分时电度电价的构成（元/千瓦时）', 'A')
    heads(ws, x + 1, 'A', ['项目', '峰时段', '平时段', '谷时段', '', '', '说明'], height=24)
    rows1 = [('① 代理购电价格', '价_p1', '价_p2', '价_p3', '每月公布，含平均上网电价、历史偏差电费折价'),
             ('④ 上网环节线损电价', '价_p4', '价_p4', '价_p4', '三个时段一样'), ('⑤ 电度输配电价', '价_p5', '价_p5', '价_p5', '按电压等级（35kV 两部制）'),
             ('⑥ 政府性基金及附加', '价_p6', '价_p6', '价_p6', ''), ('⑦ 系统运行费折价', '价_p7', '价_p7', '价_p7', '账单上按实际分五项收')]
    for i, (lab, a, b, c, txt) in enumerate(rows1):
        rr = x + 2 + i
        plain(ws, rr, 'A', lab)
        for col_, v in (('B', a), ('C', b), ('D', c)):
            auto(ws, rr, col_, f'={v}', PRICE6)
        plain(ws, rr, 'G', txt)
    rr = x + 2 + len(rows1)
    total(ws, rr, 'A', '分时电度电价＝①＋④＋⑤＋⑥＋⑦')
    for col_ in 'BCD':
        total(ws, rr, col_, f'=SUM({col_}{x + 2}:{col_}{rr - 1})', PRICE6)
    auto(ws, rr, 'G', '="峰＝"&TEXT(价_p1,"0.0000##")&"＋"&TEXT(价_p4,"0.0000##")&"＋"&TEXT(价_p5,"0.0000##")&"＋"&TEXT(价_p6,"0.0000##")'
                      '&"＋"&TEXT(价_p7,"0.0000##")&"＝"&TEXT(B' + str(rr) + ',"0.0000##")', None)
    ROWS['djs_tou'] = rr
    plain(ws, rr + 1, 'A', '基本电费单价（两部制）')
    auto(ws, rr + 1, 'B', '=价_pd', '0.00')
    plain(ws, rr + 1, 'C', '元/kW·月（需量）')
    auto(ws, rr + 1, 'D', '=价_pc', '0.00')
    plain(ws, rr + 1, 'E', '元/kVA·月（容量）')
    # ② 账单逐项
    x = rr + 3
    section(ws, x, '② 本月供电局账单逐项核算（购电登记）', 'A')
    heads(ws, x + 1, 'A', ['项目', '电量／数量', '单价', '按单价算', '账单上', '差额', '说明'], height=24)
    M = lambda k: at_now(f'ydd_{k}')
    lines = [('代理购电电费·峰', M('kbp'), '价_p1', None, ''), ('代理购电电费·平', M('kbf'), '价_p2', None, ''),
             ('代理购电电费·谷', M('kbv'), '价_p3', None, ''),
             ('(1) 代理购电电费合计', None, None, 'SUM3', M('agent'), '峰平谷电量×代理购电价格'),
             ('(2) 上网环节线损费用', M('kbuy'), '价_p4', None, M('lossf'), '本期电量×④'),
             ('(3) 输配电费', M('kbuy'), '价_p5', None, M('trans'), '本期电量×⑤'),
             ('(4) 系统运行费（五项合计）', M('kbuy'), '价_p7', None, M('sys'), '按实际分摊的五项，跟⑦折价会有差'),
             ('(5) 政府性基金及附加', M('kbuy'), '价_p6', None, M('fund'), '本期电量×⑥'),
             ('(6) 其他费用', None, None, None, M('other'), ''),
             ('(7) 功率因数调整电费', None, None, None, M('pf'), '功率因数高于标准有奖励（负数）'),
             ('基本电费（需量／容量）', None, '价_pd', None, M('basic'), '计费需量×需量电价（或容量×容量电价）')]
    r0 = x + 2
    for i, ln in enumerate(lines):
        rr = r0 + i
        lab = ln[0]
        plain(ws, rr, 'A', lab)
        if len(ln) == 5:
            q_, p_, _, txt = ln[1], ln[2], ln[3], ln[4]
            auto(ws, rr, 'B', '=' + q_, KWH)
            auto(ws, rr, 'C', f'={p_}', PRICE6)
            auto(ws, rr, 'D', f'=ROUND(B{rr}*C{rr},2)', MONEY)
            plain(ws, rr, 'G', txt)
            continue
        q_, p_, how, billv, txt = ln[1], ln[2], ln[3], ln[4], ln[5]
        if how == 'SUM3':
            auto(ws, rr, 'D', f'=SUM(D{r0}:D{r0 + 2})', MONEY)
        elif q_ is not None:
            auto(ws, rr, 'B', '=' + q_, KWH)
            auto(ws, rr, 'C', f'={p_}', PRICE6)
            auto(ws, rr, 'D', f'=ROUND(B{rr}*C{rr},2)', MONEY)
        else:
            if p_:
                auto(ws, rr, 'C', f'={p_}', PRICE6)
            auto(ws, rr, 'D', f'=E{rr}', MONEY)
        auto(ws, rr, 'E', '=' + billv, MONEY)
        auto(ws, rr, 'F', f'=E{rr}-D{rr}', MONEY)
        plain(ws, rr, 'G', txt)
    rr = r0 + len(lines)
    total(ws, rr, 'A', '本期电费合计')
    sumrows = [r0 + 3] + list(range(r0 + 4, r0 + len(lines)))
    total(ws, rr, 'D', '=' + '+'.join(f'D{k}' for k in sumrows), MONEY)
    total(ws, rr, 'E', '=' + M('bill'), MONEY)
    total(ws, rr, 'F', f'=E{rr}-D{rr}', MONEY)
    ROWS['djs_bill'] = rr
    tp = '(1+报_购电税率)'
    avg = [('每度平均购电价（含税）＝合计÷本期电量', div(M('bill'), M('kbuy')), UPRICE),
           ('每度平均购电价（不含税）', div(M('bill'), M('kbuy') + '*' + tp), UPRICE),
           ('其中电度电费（不含税，元/度）', div(M('ce'), M('kbuy')), UPRICE),
           ('其中基本电费（不含税，元/度）', div(M('cb'), M('kbuy')), UPRICE),
           ('按分时电度电价算的电度电费（峰×峰价＋平×平价＋谷×谷价）', f'ROUND({M("kbp")}*价_tp+{M("kbf")}*价_tf+{M("kbv")}*价_tv,2)', MONEY)]
    for i, (lab, f, fmt) in enumerate(avg):
        plain(ws, rr + 1 + i, 'A', lab)
        auto(ws, rr + 1 + i, 'D', '=' + f, fmt)
    ROWS['djs_avg'] = rr + 1
    # ③ 平台售价
    x = rr + len(avg) + 2
    section(ws, x, '③ 平台售价（平台统计；没填按售电登记）', 'A')
    heads(ws, x + 1, 'A', ['时段', '充电量（度）', '电费单价', '服务费单价', '电费', '服务费', '说明'], height=24)
    tou = [('峰时', 'kpp', '价_ep', '价_sp'), ('平时', 'kpf', '价_ef', '价_sf'), ('谷时', 'kpv', '价_ev', '价_sv')]
    r1 = x + 2
    for i, (lab, k, pe, ps) in enumerate(tou):
        rr = r1 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + M(k), KWH)
        auto(ws, rr, 'C', f'={pe}', PRICE6)
        auto(ws, rr, 'D', f'={ps}', PRICE6)
        auto(ws, rr, 'E', f'=ROUND(B{rr}*C{rr},2)', MONEY)
        auto(ws, rr, 'F', f'=ROUND(B{rr}*D{rr},2)', MONEY)
    rr = r1 + 3
    total(ws, rr, 'A', '按单价算')
    for col_ in 'BEF':
        total(ws, rr, col_, f'=SUM({col_}{r1}:{col_}{rr - 1})', KWH if col_ == 'B' else MONEY)
    plat = [('平台统计：电费原价、服务费原价', M('pfe'), M('pfs')), ('平台统计：优惠券减免＋其他优惠', M('pcp') + '+' + M('pdo'), None),
            ('平台统计：充电费实收', M('ppaid'), None), ('售电登记：订单总额（含税）', M('order'), None),
            ('售电登记：充电量（度）', M('ksd'), None)]
    for i, (lab, a, b) in enumerate(plat):
        plain(ws, rr + 1 + i, 'A', lab)
        auto(ws, rr + 1 + i, 'E', '=' + a, KWH if '度' in lab else MONEY)
        if b:
            auto(ws, rr + 1 + i, 'F', '=' + b, MONEY)
    ROWS['djs_plat'] = rr
    # ④ 每度电
    x = rr + len(plat) + 2
    section(ws, x, '④ 每度电的售价、成本、价差（不含税，元/度，按电站输出电量）', 'A')
    per = [('电站输出电量（度）', M('kout'), KWH),
           ('平均售价（不含税）＝售电收入÷输出电量', div(M('re') + '+' + M('rs'), M('kout')), UPRICE),
           ('　其中电费部分', div(M('re'), M('kout')), UPRICE), ('　其中服务费部分', div(M('rs'), M('kout')), UPRICE),
           ('平均购电成本（不含税，含电损）＝购电成本÷输出电量', div(M('ce') + '+' + M('cb'), M('kout')), UPRICE),
           ('每度价差（售价－购电成本）', f'IF(OR(B{x + 2}="",B{x + 5}=""),"",B{x + 2}-B{x + 5})', UPRICE)]
    for i, (lab, f, fmt) in enumerate(per):
        plain(ws, x + 1 + i, 'A', lab)
        auto(ws, x + 1 + i, 'B', '=' + f, fmt)
    ROWS['djs_per'] = x + 1
    landscape(ws, portrait=True)
    ws.print_area = f'A1:{last}{x + len(per)}'


# ===================================================================== 电损分析
def build_ds(ws, r):
    last = 'I'
    top(ws, '电损分析（供电局电量－电站总输出电量）', last,
        '电损量＝供电局电量（购电登记的本期电量）－电站总输出电量（平台统计的充电量；没填按售电登记）；电损率＝电损量÷供电局电量×100%。'
        '例：供电局电量 69,300 度、电站总输出 65,379.0764 度，电损 3,920.9236 度，电损率 3,920.9236÷69,300×100%＝5.66%。'
        '电损成本＝电损量×每度电度电费（不含税）。电损率超过基础资料的提醒值标橙色。', note_h=58)
    widths(ws, {'A': 10, 'B': 16, 'C': 16, 'D': 16, 'E': 12, 'F': 16, 'G': 16, 'H': 16, 'I': 24})
    heads(ws, 4, 'A', ['月份', '供电局电量\n（度）', '电站输出电量\n（度）', '电损量（度）', '电损率', '每度电度电费\n（不含税）', '电损成本\n（不含税）',
                       '电度电费\n（不含税）', '说明'], height=44)
    for j in range(13):
        rr = 5 + j
        if j < 12:
            plain(ws, rr, 'A', f'{j + 1}月')
            buy, out, ce = at_m('ydd_kbuy', j + 1), at_m('ydd_kout', j + 1), at_m('ydd_ce', j + 1)
            fn = auto
        else:
            total(ws, rr, 'A', '本年')
            buy, out, ce = year_sum('ydd_kbuy'), year_sum('ydd_kout'), year_sum('ydd_ce')
            fn = total
        fn(ws, rr, 'B', '=' + buy, KWH)
        fn(ws, rr, 'C', '=' + out, KWH)
        fn(ws, rr, 'D', f'=IF(B{rr}<=0,0,B{rr}-C{rr})', KWH)
        fn(ws, rr, 'E', f'=IF(B{rr}<=0,"",D{rr}/B{rr})', RATE)
        fn(ws, rr, 'F', f'=IF(B{rr}<=0,"",H{rr}/B{rr})', UPRICE)
        fn(ws, rr, 'G', f'=IF(B{rr}<=0,0,ROUND(D{rr}*N(F{rr}),2))', MONEY)
        fn(ws, rr, 'H', '=' + ce, MONEY)
        auto(ws, rr, 'I', f'=IF(AND(B{rr}>0,C{rr}<=0),"没有输出电量（平台统计、售电登记都没填）",IF(AND(B{rr}<=0,C{rr}>0),"没有供电局账单",""))', None)
    cf_remind(ws, 'E5:E17', 'AND(ISNUMBER(E5),E5>报_电损提醒)')
    ROWS['ds_first'] = 5
    x = 19
    section(ws, x, '本月电损的算法（照抄你给的算例的写法）', 'A')
    M = lambda k: at_now(f'ydd_{k}')
    lines = [('供电局电量', '=' + M('kbuy'), KWH), ('电站总输出电量', '=' + M('kout'), KWH),
             ('电差额＝供电局电量－电站总输出电量', f'=B{x + 1}-B{x + 2}', KWH),
             ('电损率＝电差额÷供电局电量×100%', f'=IF(B{x + 1}<=0,"",B{x + 3}/B{x + 1})', RATE)]
    for i, (lab, f, fmt) in enumerate(lines):
        plain(ws, x + 1 + i, 'A', lab)
        ws.merge_cells(start_row=x + 1 + i, start_column=1, end_row=x + 1 + i, end_column=1)
        auto(ws, x + 1 + i, 'B', f, fmt)
    ws.column_dimensions['A'].width = 34
    num4 = lambda c: f'IF(ROUND({c},4)=INT(ROUND({c},4)),TEXT({c},"#,##0"),TEXT({c},"#,##0.0000"))'
    auto(ws, x + 5, 'A', f'="电损率："&{num4(f"B{x + 3}")}&"÷"&{num4(f"B{x + 1}")}&"×100%＝"&TEXT(N(B{x + 4}),"0.00%")', None)
    ws.merge_cells(f'A{x + 5}:F{x + 5}')
    ROWS['ds_calc'] = x + 1
    landscape(ws)
    ws.print_area = f'A1:{last}{x + 5}'


# ===================================================================== 度电成本
def build_dc(ws, r):
    last = 'G'
    top(ws, '度电成本（变动成本、基本电费、固定成本摊到每一度；量本利）', last,
        '按电站输出电量（售出的度数）算，都不含税。变动成本＝电度电费（含电损，跟售电量一起变）；基本电费（需量／容量）不随电量变；固定成本＝折旧、长期待摊、'
        '待摊（租金、暖气）、人工、运维、水电、租金、平台软件和其他费用（利润表里营业成本、期间费用中除了购电以外的）。电量越大，基本电费和固定成本摊得越薄。'
        '保本电量＝（基本电费＋固定成本）÷（每度售价－每度变动成本）。利用率＝售电量÷（总功率×24 小时×当月天数），总功率按基础资料的桩数×单桩功率。', note_h=72)
    widths(ws, {'A': 52, 'B': 16, 'C': 14, 'D': 16, 'E': 14, 'F': 4, 'G': 40})
    heads(ws, 4, 'A', ['项目', '本月金额', '本月每度', '本年金额', '本年每度', '', '说明'], height=30)
    M = lambda k: at_now(f'ydd_{k}')
    Yy = lambda k: year_sum(f'ydd_{k}')
    rows = [('售电量（电站输出，度）', 'kout', KWH, ''), ('购电量（供电局，度）', 'kbuy', KWH, ''),
            ('售电收入（不含税）', 'REV', MONEY, '电费＋服务费'),
            ('变动成本：电度电费（不含税）', 'ce', MONEY, '含电损'),
            ('　其中电损成本', 'LOSS', MONEY, '电损量×每度电度电费'),
            ('基本电费（需量／容量）', 'cb', MONEY, '两部制，不随电量变'),
            ('固定成本：折旧', 'dep', MONEY, '固定资产（充电设备、办公设备…）'),
            ('　长期待摊摊销', 'amo', MONEY, '场地工程、装修、硬化'),
            ('　待摊（租金、暖气）', 'ppd', MONEY, '年租金、暖气费按月摊'),
            ('　人工', 'g1', MONEY, '工资、社保、福利'),
            ('　运维维修', 'g2', MONEY, ''), ('　水电暖', 'g3', MONEY, '办公楼的水电、暖气（直接付的）'),
            ('　租金', 'g4', MONEY, '高压线路租金等（直接付的）'), ('　平台软件', 'g5', MONEY, ''), ('　其他费用', 'g6', MONEY, '办公、招待、差旅…'),
            ('　利息收入（冲减）', 'INT', MONEY, '银行结息'),
            ('固定成本合计', 'fix', MONEY, ''),
            ('总成本＝电度电费＋基本电费＋固定成本', 'TOT', MONEY, ''),
            ('利润（售电收入＋其他业务收入－总成本）', 'PROFIT', MONEY, '＝营业利润')]
    rowof = {}
    for i, (lab, k, fmt, txt) in enumerate(rows):
        rr = 5 + i
        rowof[k] = rr
        bold = k in ('fix', 'TOT', 'PROFIT')
        (total if bold else plain)(ws, rr, 'A', lab)
        plain(ws, rr, 'G', txt)
    for col_, F, qcol in (('B', M, 'B'), ('D', Yy, 'D')):
        for lab, k, fmt, txt in rows:
            rr = rowof[k]
            if k == 'REV':
                v = f'{F("re")}+{F("rs")}'
            elif k == 'LOSS':
                v = f'IF({F("kbuy")}<=0,0,MAX(0,{F("kbuy")}-{F("kout")})*{F("ce")}/{F("kbuy")})'
            elif k == 'INT':
                v = f'{F("z1")}+{F("z2")}+{F("z3")}+{F("z4")}+{F("z5")}-(' + '+'.join(F(f'g{g}') for g in range(1, N_CG + 1)) + ')'
            elif k == 'TOT':
                v = f'{qcol}{rowof["ce"]}+{qcol}{rowof["cb"]}+{qcol}{rowof["fix"]}'
            elif k == 'PROFIT':
                v = f'{qcol}{rowof["REV"]}+{F("ro")}-{qcol}{rowof["TOT"]}'
            else:
                v = F(k)
            bold = k in ('fix', 'TOT', 'PROFIT')
            (total if bold else auto)(ws, rr, col_, '=' + v, fmt)
            if k not in ('kout', 'kbuy'):
                pcol = CL(CI(col_) + 1)
                (total if bold else auto)(ws, rr, pcol, '=' + div(f'{col_}{rr}', f'{qcol}{rowof["kout"]}'), UPRICE)
    ROWS['dc_rows'] = rowof
    # 量本利
    x = 5 + len(rows) + 1
    section(ws, x, '量本利（保本）', 'A')
    heads(ws, x + 1, 'A', ['项目', '本月', '', '本年', '', '', '说明'], height=24)
    p_ = lambda col_: f'{col_}{rowof["REV"]}'
    q_ = lambda col_: f'{col_}{rowof["kout"]}'
    cbf = lambda col_: f'({col_}{rowof["cb"]}+{col_}{rowof["fix"]})'
    lines = [('每度售价（不含税）', lambda c: div(p_(c), q_(c)), UPRICE, ''),
             ('每度变动成本（电度电费）', lambda c: div(f'{c}{rowof["ce"]}', q_(c)), UPRICE, ''),
             ('每度边际贡献＝售价－变动成本', lambda c: f'IF(OR({c}{x + 2}="",{c}{x + 3}=""),"",{c}{x + 2}-{c}{x + 3})', UPRICE, ''),
             ('保本电量（度）＝（基本电费＋固定成本）÷边际贡献', lambda c: f'IF(N({c}{x + 4})<=0,"",{cbf(c)}/{c}{x + 4})', KWH, '边际贡献是负数就保不了本'),
             ('保本售价（不含税）＝总成本÷售电量', lambda c: div(f'{c}{rowof["TOT"]}', q_(c)), UPRICE, ''),
             ('保本售价（含税，按实际税负）', lambda c: f'IF({c}{x + 6}="","",{c}{x + 6}*IF({p_(c)}=0,1,{"(" + at_now("ydd_order") + ")" if c == "B" else "(" + year_sum("ydd_order") + ")"}/{p_(c)}))', UPRICE, '用订单总额÷不含税收入换算'),
             ('安全边际率＝（售电量－保本电量）÷售电量', lambda c: f'IF(OR({c}{x + 5}="",N({q_(c)})=0),"",({q_(c)}-{c}{x + 5})/{q_(c)})', RATE, '负数＝还没到保本')]
    for i, (lab, fn, fmt, txt) in enumerate(lines):
        rr = x + 2 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + fn('B'), fmt)
        auto(ws, rr, 'D', '=' + fn('D'), fmt)
        plain(ws, rr, 'G', txt)
    ROWS['dc_bep'] = x + 2
    # 利用率（本月）
    y = x + 2 + len(lines) + 1
    section(ws, y, '利用率（本月）', 'A')
    ul = [('总功率（kW）＝桩数×单桩功率', '=报_总功率', INT), ('当月天数', '=当月天数', INT),
          ('满负荷能充的电量（度）＝总功率×24×天数', '=报_总功率*24*当月天数', KWH),
          ('利用率＝售电量÷满负荷电量', f'={div("B" + str(rowof["kout"]), "B" + str(y + 3))}', RATE),
          ('单桩日均充电量（度）', f'={div("B" + str(rowof["kout"]), "报_桩数*当月天数")}', KWH),
          ('保本利用率＝保本电量÷满负荷电量', f'=IF(OR(B{x + 5}="",N(B{y + 3})=0),"",B{x + 5}/B{y + 3})', RATE)]
    for i, (lab, f, fmt) in enumerate(ul):
        plain(ws, y + 1 + i, 'A', lab)
        auto(ws, y + 1 + i, 'B', f, fmt)
    ROWS['dc_util'] = y + 1
    # 规模情景
    z = y + len(ul) + 2
    section(ws, z, '规模情景（本月的价格和成本不变，只改售电量）', 'A')
    heads(ws, z + 1, 'A', ['售电量是本月的', '售电量（度）', '每度总成本', '月利润', '', '', '说明'], height=24)
    for i, k in enumerate((0.5, 0.75, 1, 1.25, 1.5, 2, 3)):
        rr = z + 2 + i
        plain(ws, rr, 'A', f'{int(k * 100)}%')
        auto(ws, rr, 'B', f'=B{rowof["kout"]}*{k}', KWH)
        auto(ws, rr, 'C', f'=IF(B{rr}<=0,"",N(B{x + 3})+(B{rowof["cb"]}+B{rowof["fix"]})/B{rr})', UPRICE)
        auto(ws, rr, 'D', f'=IF(B{rr}<=0,"",B{rr}*N(B{x + 4})-(B{rowof["cb"]}+B{rowof["fix"]}))', MONEY)
    ROWS['dc_scale'] = z + 2
    # 保本定价
    w = z + 2 + 7 + 1
    section(ws, w, '保本定价（黄格可以改）', 'A')
    plain(ws, w + 1, 'A', '目标利润率（占不含税收入）')
    inp(ws, w + 1, 'B', 0.2, RATE)
    plain(ws, w + 2, 'A', '建议售价（不含税）＝每度总成本÷(1－目标利润率)')
    auto(ws, w + 2, 'B', f'=IF(OR(C{rowof["TOT"]}="",B{w + 1}>=1),"",C{rowof["TOT"]}/(1-B{w + 1}))', UPRICE)
    plain(ws, w + 3, 'A', '建议售价（含税）')
    auto(ws, w + 3, 'B', f'=IF(B{w + 2}="","",B{w + 2}*IF(B{rowof["REV"]}=0,1,{at_now("ydd_order")}/B{rowof["REV"]}))', UPRICE)
    plain(ws, w + 4, 'A', '其中电费（按本月每度电度电费，含税）')
    auto(ws, w + 4, 'B', f'=IF(B{rowof["kout"]}=0,"",B{rowof["ce"]}/B{rowof["kout"]}*(1+报_购电税率))', UPRICE)
    plain(ws, w + 5, 'A', '其中服务费＝建议售价－电费')
    auto(ws, w + 5, 'B', f'=IF(OR(B{w + 3}="",B{w + 4}=""),"",B{w + 3}-B{w + 4})', UPRICE)
    ROWS['dc_price'] = w + 1
    landscape(ws, portrait=True)
    ws.print_area = f'A1:{last}{w + 5}'
