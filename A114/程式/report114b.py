"""Report book, part B: 电费分析 (① 每个站点 ② 全公司每个月 ③ 分时电量核对), 场地租金分成, 平台对账. (站点经营分析、站点月度趋势 are in report114d.)"""
from rbase114 import *
from report114 import top, mon_hdr, lined, table

NL = 12 if SMALL else N_ST                 # 每张表最多列几个站点
D_ = lambda k: lambda i: f'INDEX(zdd_{k},{i})'


def _ratio_total(ws, rr, col_, num, den, fmt=RATE):
    auto(ws, rr, col_, '=' + div(num, den), fmt)
    ws.cell(rr, CI(col_)).font = F_TOTAL
    ws.cell(rr, CI(col_)).fill = FILL_TOTAL


# ===================================================================== 电费分析
DF_GROUPS = [('B', 'G', '成本'), ('H', 'J', '收入'), ('K', 'M', '盈亏')]     # 两层表头（照老板要的截图：序号、成本、收入、盈亏）


def build_df(ws, r):
    from report114d import pv
    last = 'P'
    title(ws, '=公司名&" · 电费分析（"&电费段名&"）"', last)
    note(ws, '① 每个站点（期间在第 3 行选：月度、年度、累计）：成本＝电费账单的购电量、电费，电损＝购电量－充电量（没有电费账单的站点空着，合计只加有账单的），电损率＝电损÷购电量，电费单价＝电费÷购电量；'
             '收入：充电量是平台的，售电收入＝电费收入＋服务费收入（平台的总收入，【站点经营分析】是分开两栏的，这里合成一栏，看别的表不要再加服务费），'
             '售电单价＝售电收入÷充电量；盈亏：售电利润＝售电收入－电费，实际毛利价差／度电价差＝售电利润÷充电量（每卖一度电赚多少）。'
             '合并电费账单（几个站点共用一个电表的）按那个月平台电量分到站点。没有电费账单的站点、电损率超过基础资料提醒值的有红字；'
             '「注意：充电量比购电量多」＝电费账单的账期跟平台月份对不上，或者账单还没记全。② 全公司每个月（首页选的年份；电损率只算那个月有电费账单的站点）。'
             '③ 分时电量核对：每个站点平台的尖峰平谷跟电费单的尖峰平谷（谷＝谷＋深谷）比，期间跟①一样；平台四段加起来跟充电量的差、没填分段的账单列在「未分时」。',
         'P', height=86)
    widths(ws, {'A': 6, 'B': 26, 'C': 13, 'D': 12, 'E': 10, 'F': 13, 'G': 11, 'H': 13, 'I': 14, 'J': 11, 'K': 13, 'L': 14, 'M': 26, 'N': 13})
    local_period(ws, 3, '电费', 'B', 'C', 'D', 'P', ('W', 'X'))
    lo, hi = '电费段起', '电费段止'
    V = lambda key: (lambda i: pv(key, i, lo, hi))
    kwh, kb, ce = V('kwh'), V('kb'), V('ce')
    sal = lambda i: f'({pv("re", i, lo, hi)}+{pv("rs", i, lo, hi)})'
    loss = lambda i: div(f'{kb(i)}-{kwh(i)}', kb(i))
    tip = lambda i: (f'IF(AND({kwh(i)}>0,{kb(i)}=0,{ce(i)}=0),"有充电量、没有电费账单",IF({kb(i)}<=0,"",IF(({kb(i)}-{kwh(i)})/{kb(i)}>报_电损提醒,'
                     f'"电损率超过提醒值",IF({kwh(i)}>{kb(i)},"注意：充电量比购电量多",""))))')
    cols = [('A', '序号', D_('k'), INT, False), ('B', '站点', D_('name'), None, False),
            ('C', '购电量\n（度）', kb, KWH, True), ('D', '电损\n（度）', lambda i: f'IF({kb(i)}<=0,"",{kb(i)}-{kwh(i)})', KWH, True), ('E', '电损率', loss, RATE, False),
            ('F', '电费', ce, MONEY, True), ('G', '电费单价\n（元/度）', lambda i: div(ce(i), kb(i)), UPRICE, False),
            ('H', '充电量（度）', kwh, KWH, True), ('I', '售电收入', sal, MONEY, True),
            ('J', '售电单价\n（元/度）', lambda i: div(sal(i), kwh(i)), UPRICE, False),
            ('K', '售电利润', lambda i: f'{sal(i)}-{ce(i)}', MONEY, True),
            ('L', '实际毛利价差/\n度电价差\n（元/度）', lambda i: f'IF({kwh(i)}=0,"",({sal(i)}-{ce(i)})/{kwh(i)})', UPRICE, False),
            ('M', '提醒', tip, None, False)]
    section(ws, 4, '="① 每个站点（"&电费段名&"）"', 'A')
    first, end = table(ws, 6, cols, NL, 'zdd_cnt', 'U', total_label='全部站点')     # U 隐藏（② 的 12 个月在 C～N，③ 到 P）
    ws.row_dimensions[6].height = 46
    # 两层表头：第 5 行 序号（跟第 6 行合并）、成本、收入、盈亏
    head(ws, 5, 'A', '序号')
    ws['A6'].value = None
    ws.merge_cells('A5:A6')
    for c1, c2, lab in DF_GROUPS:
        for k in range(CI(c1), CI(c2) + 1):
            head(ws, 5, CL(k), lab if k == CI(c1) else None)
        ws.merge_cells(f'{c1}5:{c2}5')
    ws.row_dimensions[5].height = 22
    tr_ = first - 1
    _ratio_total(ws, tr_, 'E', f'D{tr_}', f'C{tr_}')
    _ratio_total(ws, tr_, 'G', f'F{tr_}', f'C{tr_}', UPRICE)
    _ratio_total(ws, tr_, 'J', f'I{tr_}', f'H{tr_}', UPRICE)
    _ratio_total(ws, tr_, 'L', f'K{tr_}', f'H{tr_}', UPRICE)
    cf_bad(ws, f'M{first}:M{end}', f'AND(M{first}<>"",LEFT(M{first},2)<>"注意")')
    cf_remind(ws, f'M{first}:M{end}', f'LEFT(M{first},2)="注意"')
    x = end + 1
    plain(ws, x, 'B', '公共（没分到站点的电费账单）')
    loc_sum = lambda name: f'SUMIFS({name},ydd_m,">="&{lo},ydd_m,"<="&{hi})'
    auto(ws, x, 'C', f'={loc_sum("ydd_kb")}-C{tr_}', KWH)
    auto(ws, x, 'F', f'={loc_sum("ydd_ce")}-F{tr_}', MONEY)
    ROWS['df_pub'] = x
    ROWS['df_first'] = first
    ROWS['df_total'] = tr_
    y = x + 2
    section(ws, y, '② 全公司每个月（首页选的年份）', 'A')
    heads(ws, y + 1, 'A', ['', '项目'], height=24)
    for j in range(12):
        head(ws, y + 1, CL(3 + j), f'{j + 1}月')
    rows = [('kb', '购电量（度）', KWH), ('loss', '电损率（有电费账单的站点）', RATE), ('ce', '电费', MONEY), ('pce', '电费单价（元/度）', UPRICE),
            ('kwh', '充电量（度）', KWH), ('sal', '售电收入（电费＋服务费）', MONEY), ('pse', '售电单价（元/度）', UPRICE),
            ('gpm', '售电利润', MONEY), ('gpd', '度电价差（元/度）', UPRICE)]
    rowof = {k: y + 2 + n for n, (k, *_) in enumerate(rows)}
    for k, lab, fmt in rows:
        rr = rowof[k]
        plain(ws, rr, 'B', lab)
        for j in range(12):
            col_ = CL(3 + j)
            if k in ('kwh', 'kb', 'ce'):
                e = at_m(f'ydd_{k}', j + 1)
            elif k == 'loss':                  # 只算那个月有电费账单的站点（没有账单的站点、公共的账单不算）
                e = div(f'{at_m("ydd_stkb", j + 1)}-{at_m("ydd_stkwhb", j + 1)}', at_m('ydd_stkb', j + 1))
            elif k == 'pce':
                e = div(f'{col_}{rowof["ce"]}', f'{col_}{rowof["kb"]}')
            elif k == 'sal':
                e = f'{at_m("ydd_re", j + 1)}+{at_m("ydd_rs", j + 1)}'
            elif k == 'pse':
                e = div(f'{col_}{rowof["sal"]}', f'{col_}{rowof["kwh"]}')
            elif k == 'gpm':
                e = f'{col_}{rowof["sal"]}-{col_}{rowof["ce"]}'
            else:
                e = div(f'{col_}{rowof["gpm"]}', f'{col_}{rowof["kwh"]}')
            auto(ws, rr, col_, '=' + e, fmt)
    ROWS['df_m'] = rowof
    # ③ 分时电量核对（每个站点，期间跟①一样）
    y3 = rowof['gpd'] + 2
    section(ws, y3, '="③ 分时电量核对（"&电费段名&"；电费单的谷＝谷＋深谷）"', 'A')
    P = lambda k: lambda i: pv(k, i, lo, hi)
    psum = lambda i: '+'.join(pv(f'k{j}', i, lo, hi) for j in range(1, 5))
    bsum = lambda i: '+'.join(pv(f'b{j}', i, lo, hi) for j in range(1, 6))
    bseg = {'尖': lambda i: P('b1')(i), '峰': lambda i: P('b2')(i), '平': lambda i: P('b3')(i),
            '谷': lambda i: f'{pv("b4", i, lo, hi)}+{pv("b5", i, lo, hi)}'}
    cols3 = [('A', '序号', D_('k'), INT, False), ('B', '站点', D_('name'), None, False)]
    for j, (seg, col_) in enumerate(zip(TOU, 'CDEF'), 1):
        cols3.append((col_, f'平台\n{seg}段', P(f'k{j}'), KWH, True))
    cols3.append(('G', '平台\n未分时', lambda i: f'{kwh(i)}-({psum(i)})', KWH, True))
    for seg, col_ in zip(TOU, 'HIJK'):
        cols3.append((col_, f'电费单\n{seg}段' + ('\n（含深谷）' if seg == '谷' else ''), bseg[seg], KWH, True))
    cols3.append(('L', '电费单\n未分时', lambda i: f'{kb(i)}-({bsum(i)})', KWH, True))
    for j, (seg, col_) in enumerate(zip(TOU, 'MNOP'), 1):
        cols3.append((col_, f'差额 {seg}段\n（电费单－平台）', lambda i, seg=seg, j=j: f'{bseg[seg](i)}-{pv(f"k{j}", i, lo, hi)}', KWH, True))
    first3, end3 = table(ws, y3 + 1, cols3, NL, 'zdd_cnt', 'V', total_label='全部站点')
    ws.row_dimensions[y3 + 1].height = 44
    ROWS['df_first3'] = first3
    for c_ in ('U', 'V'):
        ws.column_dimensions[c_].hidden = True
    widths(ws, {'O': 13, 'P': 13})
    ws.freeze_panes = f'C{first}'
    landscape(ws)
    ws.print_title_rows = '5:6'
    ws.print_area = f'A1:P{end3}'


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
        '平台收入＝订单本那个月的运营明细的总收入（以前的经营列表是总费用；含对不上站点的），记在基础资料选的平台单位（平台待结算款）；结算到账＝资金台帐收款记到这个单位的（随行付、'
        '互联互通平台结算到公户的）；月末待结算＝平台还没结算给我们的钱（负数＝结算得比收入多）。其他售电记到这个单位的也算在里面。', note_h=58)
    widths(ws, {'A': 12, 'B': 10, 'C': 13, 'D': 14, 'E': 14, 'F': 13, 'G': 14, 'H': 14, 'I': 14, 'J': 26})
    heads(ws, 4, 'A', ['月份', '订单数', '充电量（度）', '平台收入\n（总收入）', '其中：对不上\n站点的', '其他售电\n（记到平台的）', '结算到账', '本月增减',
                       '月末待结算', '运营明细'], height=44)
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
