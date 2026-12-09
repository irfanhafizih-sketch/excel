"""Report book, part B: 站点经营分析, 站点月度趋势, 电费分析, 场地租金分成, 平台对账."""
from rbase114 import *
from report114 import top, mon_hdr, lined, table

NL = 12 if SMALL else N_ST                 # 每张表最多列几个站点
D_ = lambda k: lambda i: f'INDEX(zdd_{k},{i})'


def _ratio_total(ws, rr, col_, num, den, fmt=RATE):
    auto(ws, rr, col_, '=' + div(num, den), fmt)
    ws.cell(rr, CI(col_)).font = F_TOTAL
    ws.cell(rr, CI(col_)).fill = FILL_TOTAL


# ===================================================================== 站点经营分析
def build_jy(ws, r):
    last = 'S'
    title(ws, '=公司名&" · 站点经营分析（"&段名&"）"', last)
    note(ws, '每个站点：订单数、充电量、售电收入（电费＋服务费实收）、平均售价、利用率（充电量÷(总功率×24 小时×天数)，站点信息没填总功率的空着）、电费、度电电费、'
             '场地费（租金＋分成）、毛利、净利润，投资成本（资产登记这个站点的原值）、开账以来净利润和回本进度。期间在首页 F4 选；公共的费用不在这里（看站点利润表）。',
         last, height=44)
    widths(ws, {'A': 6, 'B': 26, 'C': 8, 'D': 12, 'E': 10, 'F': 13, 'G': 14, 'H': 11, 'I': 10, 'J': 13, 'K': 11, 'L': 13, 'M': 14,
                'N': 13, 'O': 14, 'P': 14, 'Q': 14, 'R': 12, 'S': 8})      # N 毛利率：刚开的站收入很少时比率很大（-134,310.97%）
    sal = lambda i: f'(INDEX(zdd_p_re,{i})+INDEX(zdd_p_rs,{i}))'
    cols = [('A', '序号', D_('k'), INT, False), ('B', '站点', D_('name'), None, False), ('C', '类型', D_('kind'), None, False),
            ('D', '竣工日期', lambda i: f'IF(INDEX(zdd_done,{i})>0,INDEX(zdd_done,{i}),"")', DATE, False),
            ('E', '订单数', D_('p_ord'), '#,##0', True), ('F', '充电量（度）', D_('p_kwh'), KWH, True),
            ('G', '售电收入', sal, MONEY, True), ('H', '平均售价\n（元/度）', lambda i: div(sal(i), f'INDEX(zdd_p_kwh,{i})'), UPRICE, False),
            ('I', '利用率', lambda i: div(f'INDEX(zdd_p_kwh,{i})', f'INDEX(zdd_kw,{i})*24*段天数'), RATE, False),
            ('J', '电费', D_('p_ce'), MONEY, True), ('K', '度电电费\n（元/度）', lambda i: div(f'INDEX(zdd_p_ce,{i})', f'INDEX(zdd_p_kwh,{i})'), UPRICE, False),
            ('L', '场地费\n（租金＋分成）', lambda i: f'INDEX(zdd_p_rent,{i})+INDEX(zdd_p_shr,{i})', MONEY, True),
            ('M', '毛利', D_('p_gp'), MONEY, True), ('N', '毛利率', lambda i: div(f'INDEX(zdd_p_gp,{i})', f'INDEX(zdd_p_rev,{i})'), RATE, False),
            ('O', '净利润', D_('p_np'), MONEY, True), ('P', '投资成本', D_('inv'), MONEY, True), ('Q', '开账以来\n净利润', D_('c_np'), MONEY, True),
            ('R', '回本进度', lambda i: div(f'INDEX(zdd_c_np,{i})', f'INDEX(zdd_inv,{i})'), RATE, False),
            ('S', '净利润\n排名', lambda i: '""', INT, False)]
    first, end = table(ws, 4, cols, NL, 'zdd_cnt', 'U', total_label='全部站点')
    tr_ = first - 1
    _ratio_total(ws, tr_, 'H', f'G{tr_}', f'F{tr_}', UPRICE)
    _ratio_total(ws, tr_, 'I', f'F{tr_}', 'SUM(zdd_kw)*24*段天数')
    _ratio_total(ws, tr_, 'K', f'J{tr_}', f'F{tr_}', UPRICE)
    _ratio_total(ws, tr_, 'N', f'M{tr_}', f'SUM(zdd_p_rev)')
    _ratio_total(ws, tr_, 'R', f'Q{tr_}', f'P{tr_}')
    for rr in range(first, end + 1):
        ws.cell(rr, CI('S')).value = f'=IF($U{rr}=0,"",RANK(O{rr},$O${first}:$O${end}))'
    cf_bad(ws, f'O{first}:O{end}', f'AND(ISNUMBER(O{first}),O{first}<0)')
    ROWS['jy_first'] = first
    ws.freeze_panes = f'C{first}'
    landscape(ws)
    ws.print_title_rows = '4:4'
    ws.print_area = f'A1:{last}{end}'


# ===================================================================== 站点月度趋势
def build_qs(ws, r):
    last = 'O'
    top(ws, '站点月度趋势（选的年份每个月）', last, '每个站点每个月的售电收入（电费＋服务费实收）、充电量、净利润（不含公共费用）。上面是合计，往下是每个站点。', note_h=30)
    widths(ws, {'A': 6, 'B': 26})
    for j in range(13):
        ws.column_dimensions[CL(3 + j)].width = 12
    blocks = [('售电收入', lambda i, m: f'INDEX(zdm_re,{i})+INDEX(zdm_rs,{i})', MONEY),
              ('充电量（度）', lambda i, m: f'INDEX(zdm_kwh,{i})', KWH),
              ('净利润（不含公共）', lambda i, m: f'INDEX(zdm_np,{i})', MONEY)]
    x = 4
    hcols = ['V', 'W', 'X']
    for bi, (lab, fn, fmt) in enumerate(blocks):
        section(ws, x, f'{"①②③"[bi]} {lab}', 'A')
        heads(ws, x + 1, 'A', ['序号', '站点'], height=24)
        for j in range(12):
            head(ws, x + 1, CL(3 + j), f'{j + 1}月')
        head(ws, x + 1, 'O', '全年')
        tr_ = x + 2
        total(ws, tr_, 'A', '')
        total(ws, tr_, 'B', '全部站点')
        first = tr_ + 1
        end = first + NL - 1
        for j in range(13):
            col_ = CL(3 + j)
            total(ws, tr_, col_, f'=SUM({col_}{first}:{col_}{end})', fmt)
        hc = hcols[bi]
        for k in range(1, NL + 1):
            rr = first + k - 1
            helper(ws, rr, hc, f'=IFERROR(MATCH({k},zdd_cnt,0),0)', INT)
            i = f'${hc}{rr}'
            auto(ws, rr, 'A', f'=IF({i}=0,"",{i})', INT)
            auto(ws, rr, 'B', f'=IF({i}=0,"",INDEX(zdd_name,{i}))', None)
            for j in range(12):
                m = ym(j + 1)
                pos_ = f'({i}-1)*{N_MON}+{m}'
                auto(ws, rr, CL(3 + j), f'=IF(OR({i}=0,{m}<1,{m}>{N_MON}),"",{fn(pos_, m)})', fmt)
            auto(ws, rr, 'O', f'=IF({i}=0,"",SUM(C{rr}:N{rr}))', fmt)
        ws.column_dimensions[hc].hidden = True
        lined(ws, f'A{first}:O{end}', f'${hc}{first}>0')
        ROWS[f'qs_first{bi}'] = first
        x = end + 2
    ws.freeze_panes = 'C4'
    landscape(ws)
    ws.print_area = f'A1:{last}{x - 2}'


# ===================================================================== 电费分析
def build_df(ws, r):
    last = 'N'
    title(ws, '=公司名&" · 电费分析（"&段名&"）"', last)
    note(ws, '① 每个站点：平台充电量跟电费账单的购电量比（电损＝购电量－充电量），电费单价＝电费÷购电量，售电单价＝售电收入÷充电量，度电价差＝售电单价－电费÷充电量，'
             '电费占售电收入多少。合并电费账单（几个站点共用一个电表的）按那个月平台电量分到站点。没有电费账单的站点、电损率超过基础资料提醒值的有红字；'
             '「注意：充电量比购电量多」＝电费账单的账期跟平台月份对不上，或者账单还没记全。② 全公司每个月（选的年份）。', 'N', height=58)
    widths(ws, {'A': 6, 'B': 26, 'C': 13, 'D': 13, 'E': 12, 'F': 10, 'G': 13, 'H': 11, 'I': 11, 'J': 11, 'K': 11, 'L': 24, 'M': 13, 'N': 13})
    sal = lambda i: f'(INDEX(zdd_p_re,{i})+INDEX(zdd_p_rs,{i}))'
    kwh = lambda i: f'INDEX(zdd_p_kwh,{i})'
    kb = lambda i: f'INDEX(zdd_p_kb,{i})'
    ce = lambda i: f'INDEX(zdd_p_ce,{i})'
    loss = lambda i: div(f'{kb(i)}-{kwh(i)}', kb(i))
    tip = lambda i: (f'IF(AND({kwh(i)}>0,{kb(i)}=0,{ce(i)}=0),"有充电量、没有电费账单",IF({kb(i)}<=0,"",IF(({kb(i)}-{kwh(i)})/{kb(i)}>报_电损提醒,'
                     f'"电损率超过提醒值",IF({kwh(i)}>{kb(i)},"注意：充电量比购电量多",""))))')
    cols = [('A', '序号', D_('k'), INT, False), ('B', '站点', D_('name'), None, False), ('C', '充电量（度）', kwh, KWH, True),
            ('D', '购电量（度）', kb, KWH, True), ('E', '电损（度）', lambda i: f'{kb(i)}-{kwh(i)}', KWH, True), ('F', '电损率', loss, RATE, False),
            ('G', '电费', ce, MONEY, True), ('H', '电费单价\n（元/度）', lambda i: div(ce(i), kb(i)), UPRICE, False),
            ('I', '售电单价\n（元/度）', lambda i: div(sal(i), kwh(i)), UPRICE, False),
            ('J', '度电价差\n（元/度）', lambda i: f'IF({kwh(i)}=0,"",({sal(i)}-{ce(i)})/{kwh(i)})', UPRICE, False),
            ('K', '电费占\n售电收入', lambda i: div(ce(i), sal(i)), RATE, False), ('L', '提醒', tip, None, False)]
    section(ws, 3, '① 每个站点', 'A')
    first, end = table(ws, 4, cols, NL, 'zdd_cnt', 'P', total_label='全部站点')     # P 隐藏（② 的 12 个月在 C～N）
    tr_ = first - 1
    _ratio_total(ws, tr_, 'F', f'D{tr_}-C{tr_}', f'D{tr_}')
    _ratio_total(ws, tr_, 'H', f'G{tr_}', f'D{tr_}', UPRICE)
    _ratio_total(ws, tr_, 'I', 'SUM(zdd_p_re)+SUM(zdd_p_rs)', f'C{tr_}', UPRICE)
    _ratio_total(ws, tr_, 'K', f'G{tr_}', 'SUM(zdd_p_re)+SUM(zdd_p_rs)')
    cf_bad(ws, f'L{first}:L{end}', f'AND(L{first}<>"",LEFT(L{first},2)<>"注意")')
    cf_remind(ws, f'L{first}:L{end}', f'LEFT(L{first},2)="注意"')
    x = end + 1
    plain(ws, x, 'B', '公共（没分到站点的电费账单）')
    auto(ws, x, 'D', f'={seg_sum("ydd_kb")}-D{tr_}', KWH)
    auto(ws, x, 'G', f'={seg_sum("ydd_ce")}-G{tr_}', MONEY)
    ROWS['df_pub'] = x
    ROWS['df_first'] = first
    y = x + 2
    section(ws, y, '② 全公司每个月（选的年份）', 'A')
    heads(ws, y + 1, 'A', ['', '项目'], height=24)
    for j in range(12):
        head(ws, y + 1, CL(3 + j), f'{j + 1}月')
    rows = [('kwh', '充电量（度）', KWH), ('kb', '购电量（度）', KWH), ('loss', '电损率', RATE), ('ce', '电费', MONEY),
            ('pce', '电费单价（元/度）', UPRICE), ('pse', '售电单价（元/度）', UPRICE)]
    rowof = {k: y + 2 + n for n, (k, *_) in enumerate(rows)}
    for k, lab, fmt in rows:
        rr = rowof[k]
        plain(ws, rr, 'B', lab)
        for j in range(12):
            col_ = CL(3 + j)
            if k in ('kwh', 'kb', 'ce'):
                e = at_m(f'ydd_{k}', j + 1)
            elif k == 'loss':
                e = div(f'{col_}{rowof["kb"]}-{col_}{rowof["kwh"]}', f'{col_}{rowof["kb"]}')
            elif k == 'pce':
                e = div(f'{col_}{rowof["ce"]}', f'{col_}{rowof["kb"]}')
            else:
                e = div(f'{at_m("ydd_re", j + 1)}+{at_m("ydd_rs", j + 1)}', f'{col_}{rowof["kwh"]}')
            auto(ws, rr, col_, '=' + e, fmt)
    ROWS['df_m'] = rowof
    ws.freeze_panes = f'C{first}'
    landscape(ws)
    ws.print_area = f'A1:N{rowof["pse"]}'


# ===================================================================== 场地租金分成
def build_cdz(ws, r):
    last = 'O'
    title(ws, '=公司名&" · 场地租金分成（"&段名&"，余额到"&期间&"月末）"', last)
    note(ws, '① 每个站点：合作方式、房东、年租金或分成比例、起租日期、租期到，本期（首页 F4 选的期间）计提的租金和分成，开账以来计提的、资金台帐付给房东（填了这个站点）的，'
             '差额正数＝预付、负数＝还欠；租金的「已付到」＝起租那个月起按每月租金算付到哪个月，比选的月份早＝欠租。② 每个房东：年初余额－本年计提的租金分成－本年电费账单'
             '（物业、酒店代收电费的房东）＋本年付的（含电费）＝月末余额（负数＝还欠他的）。',
         last, height=58)
    widths(ws, {'A': 6, 'B': 26, 'C': 8, 'D': 26, 'E': 13, 'F': 13, 'G': 13, 'H': 13, 'I': 13, 'J': 14, 'K': 14, 'L': 14, 'M': 13, 'N': 10,
                'O': 3})
    D = D_
    start = lambda i: f'INDEX(zdd_start,{i})'
    covered = lambda i: f'INT(INDEX(zdd_c_paid,{i})/INDEX(zdd_mrent,{i})+0.0001)'
    paidto = lambda i: (f'IF(OR(INDEX(zdd_mrent,{i})<=0,INDEX(zdd_smi,{i})<=0),"",IF(INDEX(zdd_c_paid,{i})<=0,"没付",IF({covered(i)}=0,"不到一个月",'
                        f'DATE(YEAR(开账日期),MONTH(开账日期)+INDEX(zdd_smi,{i})+{covered(i)}-2,1))))')
    endm = lambda i: (f'IF(OR(INDEX(zdd_smi,{i})<=0,INDEX(zdd_emi,{i})>={FAR}),"",DATE(YEAR(开账日期),MONTH(开账日期)+INDEX(zdd_emi,{i})-1,1))')
    cols = [('A', '序号', D('k'), INT, False), ('B', '站点', D('name'), None, False), ('C', '合作\n方式', D('mtext'), None, False),
            ('D', '房东', D('owner'), None, False), ('E', '年租金', D('renty'), MONEY, True),
            ('F', '分成比例', lambda i: f'IF(INDEX(zdd_mi,{i})=2,INDEX(zdd_rate,{i}),"")', RATE, False),
            ('G', '起租日期', lambda i: f'IF({start(i)}>0,{start(i)},"")', DATE, False),
            ('H', '租期到\n（月份）', endm, MONTH_CN, False),
            ('I', '本期计提', lambda i: f'INDEX(zdd_p_rent,{i})+INDEX(zdd_p_shr,{i})', MONEY, True),
            ('J', '开账以来\n计提', D('c_lease'), MONEY, True), ('K', '开账以来\n已付', D('c_paid'), MONEY, True),
            ('L', '差额\n（正＝预付、\n负＝还欠）', lambda i: f'INDEX(zdd_c_paid,{i})-INDEX(zdd_c_lease,{i})', MONEY, True),
            ('M', '租金已付到\n（月份）', paidto, MONTH_CN, False),
            ('N', '状态', lambda i: (f'IF(INDEX(zdd_mi,{i})=0,"",IF(AND(INDEX(zdd_mi,{i})=1,INDEX(zdd_smi,{i})>0,INDEX(zdd_smi,{i})<=末序,'
                                     f'INDEX(zdd_c_paid,{i})<INDEX(zdd_c_lease,{i})-0.005),"欠租",IF(INDEX(zdd_c_paid,{i})<INDEX(zdd_c_lease,{i})-0.005,"欠分成","")))'),
             None, False)]
    section(ws, 3, '① 每个站点', 'A')
    first, end = table(ws, 4, cols, NL, 'zdd_cnt', 'Q', total_label='全部站点')
    cf_bad(ws, f'N{first}:N{end}', f'N{first}<>""')
    ROWS['cdz_first'] = first
    x = end + 2
    section(ws, x, '② 每个房东（往来单位）', 'A')
    W = lambda k: lambda i: f'INDEX(wlg_{k},{i})'
    cols2 = [('A', '', lambda i: '""', None, False), ('B', '房东', W('name'), None, False), ('C', '站点数', W('nst'), INT, True),
             ('D', '年初余额\n（负＝欠他）', W('hs'), MONEY, True), ('E', '本年计提\n（租金、分成）', W('leasey'), MONEY, True),
             ('F', '本年电费账单\n（代收电费的）', W('billy'), MONEY, True), ('G', '本年付的\n（含电费）', lambda i: f'-INDEX(wlg_rcvy,{i})', MONEY, True),
             ('H', '月末余额\n（负＝还欠）', W('he'), MONEY, True)]
    # 房东：站点信息里用到的往来单位
    n2 = 10 if SMALL else 60
    hdr = x + 1
    for col_, h, fn, fmt, sm in cols2:
        head(ws, hdr, col_, h)
    ws.row_dimensions[hdr].height = 30
    tr_ = hdr + 1
    total(ws, tr_, 'B', '合计')
    first2 = tr_ + 1
    for col_, h, fn, fmt, sm in cols2:
        if sm:
            total(ws, tr_, col_, f'=SUM({col_}{first2}:{col_}{first2 + n2 - 1})', fmt)
    for k in range(1, n2 + 1):
        rr = first2 + k - 1
        nxt = f'IFERROR(_xlfn.MINIFS(wlg_j,wlg_nst,">0",wlg_j,">"&{"0" if k == 1 else f"R{rr - 1}"}),0)'
        helper(ws, rr, 'R', f'={nxt}' if k == 1 else f'=IF(R{rr - 1}=0,0,{nxt})', INT)
        i = f'$R{rr}'
        for col_, h, fn, fmt, sm in cols2:
            if col_ == 'A':
                continue
            auto(ws, rr, col_, f'=IF({i}=0,"",{fn(i)})', fmt)
    ws.column_dimensions['R'].hidden = True
    lined(ws, f'B{first2}:H{first2 + n2 - 1}', f'$R{first2}>0')
    ROWS['cdz_first2'] = first2
    ws.freeze_panes = f'C{first}'
    landscape(ws)
    ws.print_area = f'A1:N{first2 + n2 - 1}'


# ===================================================================== 平台对账
def build_ptd(ws, r):
    last = 'J'
    top(ws, '平台对账（选的年份每个月）', last,
        '平台收入＝订单本那个月的经营列表的总费用（含对不上站点的），记在基础资料选的平台单位（平台待结算款）；结算到账＝资金台帐收款记到这个单位的（随行付、'
        '互联互通平台结算到公户的）；月末待结算＝平台还没结算给我们的钱（负数＝结算得比收入多）。其他售电记到这个单位的也算在里面。', note_h=58)
    widths(ws, {'A': 12, 'B': 10, 'C': 13, 'D': 14, 'E': 14, 'F': 13, 'G': 14, 'H': 14, 'I': 14, 'J': 26})
    heads(ws, 4, 'A', ['月份', '订单数', '充电量（度）', '平台收入\n（总费用）', '其中：对不上\n站点的', '其他售电\n（记到平台的）', '结算到账', '本月增减',
                       '月末待结算', '经营列表'], height=44)
    p = '报_平台单位序'
    plain(ws, 5, 'A', '年初')
    auto(ws, 5, 'I', f'=IF({p}=0,0,INDEX(wlg_hs,{p}))', MONEY)
    for j in range(12):
        rr = 6 + j
        m = ym(j + 1)
        inb = f'AND({m}>=1,{m}<={N_MON},{m}<=末序)'
        auto(ws, rr, 'A', f'=DATE(选年,{j + 1},1)', MONTH_CN)
        auto(ws, rr, 'B', f'=IF({inb},INDEX(ydd_ord,{m}),"")', '#,##0')
        auto(ws, rr, 'C', f'=IF({inb},INDEX(ydd_okwh,{m}),"")', KWH)
        auto(ws, rr, 'D', f'=IF({inb},INDEX(ydd_ptot,{m}),"")', MONEY)
        auto(ws, rr, 'E', f'=IF({inb},INDEX(ydd_utot,{m}),"")', MONEY)
        auto(ws, rr, 'F', f'=IF(AND({inb},{p}>0),SUMIFS({r.sd("amt")},{r.sd("p_i")},{p},{r.sd("mi")},{m}),"")', MONEY)
        auto(ws, rr, 'G', f'=IF(AND({inb},{p}>0),SUMIFS({r.zj("net")},{r.zj("hu")},{p},{r.zj("mi")},{m}),"")', MONEY)
        auto(ws, rr, 'H', f'=IF({inb},N(D{rr})+N(F{rr})-N(G{rr}),"")', MONEY)
        auto(ws, rr, 'I', f'=IF({inb},I$5+SUM(H$6:H{rr}),"")', MONEY)
        auto(ws, rr, 'J', f'=IF(NOT({inb}),"",IF(INDEX(ydd_ohas,{m})=1,"已贴","还没贴"))', None)
    rt = 18
    total(ws, rt, 'A', '本年')
    for col_ in 'BCDEFGH':
        total(ws, rt, col_, f'=SUM({col_}6:{col_}17)', '#,##0' if col_ == 'B' else KWH if col_ == 'C' else MONEY)
    total(ws, rt, 'I', f'=IF({p}=0,0,INDEX(wlg_he,{p}))', MONEY)
    total(ws, rt, 'J', f'=IF(ABS(N(I{rt})-N(I5)-N(H{rt}))>0.005,"注意：平台单位还有别的往来（电费、资产、调整）","")', None)
    cf_remind(ws, 'J6:J17', 'J6="还没贴"')
    ROWS['ptd_first'] = 6
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{rt}'
