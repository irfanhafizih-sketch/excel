"""Report book, part A: 利润表 (汇总), 资产负债表 (总表), 站点利润表 (30 栏站点＋合计、公共、没有列出来的), 首页."""
from rbase114 import *
from report114 import top, mon_hdr, lined
from order114 import STc as OT_C

# ===================================================================== 利润表（汇总）
EXTRA_LR = [('kwh', '充电量（度）', KWH), ('ord', '订单数量', '#,##0'), ('kb', '购电量（度，电费账单）', KWH), ('loss', '电损率（购电量－充电量）÷购电量', RATE),
            ('avgp', '平均售价（元/度）', UPRICE), ('avgc', '度电电费（电费÷充电量，元/度）', UPRICE), ('gpr', '毛利率', RATE), ('npr', '净利率', RATE)]


def build_lr(ws, r):
    last = 'P'
    top(ws, '利润表（全部站点＋公共）', last,
        '收入、成本都含税（内账）：售电收入（电费）、服务费收入＝订单本平台运营明细的电费、服务费（有优惠的先冲服务费）＋其他售电；电费＝电费账单（用电月份）；场地租金按年租金÷12 从起租那个月'
        '起计提，场地分成＝分成比例×服务费（或充电总收入）；费用按资金台帐的归属月份；折旧摊销按资产登记每月提。本年＝1 月到选的月份，开账以来＝从开账到选的月份；'
        '右边是选的年份每个月。每个站点的在【站点利润表】。', note_h=58)
    widths(ws, {'A': 42, 'B': 15, 'C': 15, 'D': 16})
    for i in range(12):
        ws.column_dimensions[CL(5 + i)].width = 13
    heads(ws, 4, 'A', ['项目', '本月', '本年累计', '开账以来'], height=30)
    mon_hdr(ws, 4, 5)
    ws.freeze_panes = 'B5'
    for i, (k, lab) in enumerate(PL_LINES):
        rr = 5 + i
        bold = k in SUBT
        (total if bold else plain)(ws, rr, 'A', lab)
        nmk = f'ydd_{k}'
        cells = {'B': '=' + at_now(nmk), 'C': '=' + year_sum(nmk), 'D': '=' + cum_sum(nmk)}
        for j in range(12):
            cells[CL(5 + j)] = '=' + at_m(nmk, j + 1)
        for col_, v in cells.items():
            (total if bold else auto)(ws, rr, col_, v, MONEY)
        ROWS[f'lr_{k}'] = rr
    rr = 5 + len(PL_LINES) + 1
    section(ws, rr, '参考指标', 'A')
    rr += 1
    cols = ['B', 'C', 'D'] + [CL(5 + j) for j in range(12)]
    for k, lab, fmt in EXTRA_LR:
        plain(ws, rr, 'A', lab)
        ROWS[f'lr_{k}'] = rr
        for idx_, col_ in enumerate(cols):
            if k in ('kwh', 'ord', 'kb'):
                nmk = f'ydd_{k}'
                v = at_now(nmk) if idx_ == 0 else year_sum(nmk) if idx_ == 1 else cum_sum(nmk) if idx_ == 2 else at_m(nmk, idx_ - 2)
            elif k == 'loss':
                v = div(f'{col_}{ROWS["lr_kb"]}-{col_}{ROWS["lr_kwh"]}', f'{col_}{ROWS["lr_kb"]}')
            elif k == 'avgp':
                v = div(f'{col_}{ROWS["lr_re"]}+{col_}{ROWS["lr_rs"]}', f'{col_}{ROWS["lr_kwh"]}')
            elif k == 'avgc':
                v = div(f'{col_}{ROWS["lr_ce"]}', f'{col_}{ROWS["lr_kwh"]}')
            elif k == 'gpr':
                v = div(f'{col_}{ROWS["lr_gp"]}', f'{col_}{ROWS["lr_rev"]}')
            else:
                v = div(f'{col_}{ROWS["lr_np"]}', f'{col_}{ROWS["lr_rev"]}')
            auto(ws, rr, col_, '=' + v, fmt)
        rr += 1
    landscape(ws)
    ws.print_area = f'A1:{last}{rr - 1}'


# ===================================================================== 资产负债表（总表）
BS_ROWS = [
    ('h', '资产'), ('cash', '货币资金（工商银行、赣州银行、现金…）'), ('ar', '应收账款（平台还没结算的、客户欠的）'),
    ('pre', '预付账款（预付电费、租金、设备款）'), ('oar', '其他应收款（押金、备用金、借支）'), ('chk_a', '待查（资金台帐分不了类、付出去的）'),
    ('ppx', '预付费用（跨月：已付、还没到归属月份）'), ('ppd', '待摊费用（一次付一年的服务器、软件还没摊完的）'),
    ('fa_c', '固定资产原值'), ('fa_a', '　减：累计折旧'), ('fa_n', '　固定资产净值'), ('ia', '无形资产（平台软件，减已摊销）'),
    ('lt', '长期待摊费用（还没摊完的工程、装修）'), ('ta', '资产合计'),
    ('h2', '负债'), ('ap', '应付账款（欠电费、场地费、设备款）'), ('adv', '预收账款'), ('wage', '应付职工薪酬'), ('tax', '应交税费'),
    ('acr', '预提费用（跨月：已归属、还没付）'), ('eqp', '应付资产款（没填供应商的资产、站点投资）'),
    ('loan_s', '借款—股东借款'), ('loan_o', '借款—其他'), ('oap', '其他应付款'), ('chk_l', '待查（资金台帐分不了类、收进来的）'),
    ('tl', '负债合计'), ('h3', '所有者权益'), ('cap', '实收资本'), ('re', '未分配利润'), ('te', '所有者权益合计'),
    ('tle', '负债和所有者权益合计'), ('chk', '核对（资产－负债－所有者权益，应该是 0）')]
BS_ASSET = ['cash', 'ar', 'pre', 'oar', 'chk_a', 'ppx', 'ppd', 'fa_n', 'ia', 'lt']
BS_LIAB = ['ap', 'adv', 'wage', 'tax', 'acr', 'eqp', 'loan_s', 'loan_o', 'oap', 'chk_l']


def bs_values(r, col_, n, which, rowof):
    """formulas of every 资产负债表 line for one column: n = the 月序 cell (0 = 开账), which = '0' / 's' / 'e' (开账、年初、月末)"""
    W = lambda k: f'wlg_{k}'
    hcol, ocol, lcol = {'0': ('h0', 'o0', 'l0'), 's': ('hs', 'os', 'ls'), 'e': ('he', 'oe', 'le')}[which]
    acct = {'0': 'zhd_b0', 's': 'zhd_bs', 'e': 'zhd_be'}[which]
    inb, accd, eqc = {'0': ('zcd_in0', 'zcd_acc0', 'zcd_eq0'), 's': ('zcd_ins', 'zcd_accs', 'zcd_eqs'),
                      'e': ('zcd_ine', 'zcd_acce', 'zcd_eqe')}[which]
    pos = lambda cond, x: f'SUMPRODUCT(({cond})*({x}>0)*{x})'
    neg = lambda cond, x: f'SUMPRODUCT(({cond})*({x}<0)*-{x})'
    t = W('t')
    cust = f'(({t}=1)+({t}=2))'
    supp = f'({t}>=3)*({t}<=7)'
    qc = lambda it: f'SUMIFS({r.qc("amt")},{r.qc("it")},{it},{r.qc("ok")},1)'
    zjsum = lambda eff: f'SUMIFS({r.zj("net")},{r.zj("eff")},{eff},{upto(r.zj("mi"), n)})'
    pend = f'SUMIFS({r.zj("net")},{r.zj("ok")},1,{r.zj("eff")},0,{upto(r.zj("mi"), n)})'
    eq = f'(SUM({eqc})+SUMIFS({r.zj("net")},{r.zj("eff")},{CT["购置资产"]},{r.zj("as_i")},0,{upto(r.zj("mi"), n)}))'
    gsum = lambda g: f'SUMPRODUCT((zcd_grp={g})*({inb}=1)*(zcd_cost-{accd}))'
    v = {
        'cash': f'SUMPRODUCT((zhd_ok=1)*(zhd_type<>5)*{acct})+{pos("zhd_type=5", acct)}',
        'ar': pos(cust, W(hcol)),
        'pre': pos(supp, W(hcol)),
        'chk_a': f'MAX(0,-{pend})',
        'ppx': f'-SUMIFS({r.zj("net")},{r.zj("k")},">0",{r.zj("mi")},">0",{r.zj("mi")},"<="&{n},{r.zj("gi")},">"&{n})',
        'ppd': gsum(3),
        'fa_c': f'SUMPRODUCT((zcd_grp=1)*({inb}=1)*zcd_cost)',
        'fa_a': f'SUMPRODUCT((zcd_grp=1)*({inb}=1)*{accd})',
        'ia': gsum(4),
        'lt': gsum(2),
        'ap': neg(supp, W(hcol)),
        'adv': neg(cust, W(hcol)),
        'wage': f'{neg(f"{t}={DT["员工"]}", W(hcol))}+{qc(6)}',
        'tax': qc(3),
        'acr': f'-SUMIFS({r.zj("net")},{r.zj("k")},">0",{r.zj("gi")},"<="&{n},{r.zj("mi")},">"&{n})',
        'eqp': f'MAX(0,{eq})',
        'loan_s': f'SUMPRODUCT(({t}={DT["股东"]})*{W(lcol)})',
        'loan_o': f'SUMPRODUCT(({t}<>{DT["股东"]})*{W(lcol)})+{qc(2)}',
        'chk_l': f'MAX(0,{pend})',
        'cap': f'{qc(1)}+{zjsum(CT["股东投入"])}',
    }
    v['oar'] = f'{pos(f"{t}>=8", W(hcol))}+{pos("1", W(ocol))}+{qc(4)}+MAX(0,-{eq})'
    v['oap'] = f'{neg(f"({t}={DT["股东"]})+({t}={DT["其他"]})", W(hcol))}+{neg("1", W(ocol))}+{qc(5)}+{neg("zhd_type=5", acct)}'
    v['fa_n'] = f'{col_}{rowof["fa_c"]}-{col_}{rowof["fa_a"]}'
    v['ta'] = '+'.join(f'{col_}{rowof[k]}' for k in BS_ASSET)
    v['tl'] = '+'.join(f'{col_}{rowof[k]}' for k in BS_LIAB)
    if which == '0':
        v['re'] = f'{col_}{rowof["ta"]}-{col_}{rowof["tl"]}-{col_}{rowof["cap"]}'
    else:
        v['re'] = f'开账倒算+IF({n}<1,0,INDEX(ydd_cnp,{n}))+{zjsum(CT["股东取款"])}'
    v['te'] = f'{col_}{rowof["cap"]}+{col_}{rowof["re"]}'
    v['tle'] = f'{col_}{rowof["tl"]}+{col_}{rowof["te"]}'
    v['chk'] = f'ROUND({col_}{rowof["ta"]}-{col_}{rowof["tle"]},2)'
    return v


def build_zc(ws, r):
    last = 'C'
    top(ws, '资产负债表', last, '期末＝选的月份的月底，年初＝那年 1 月 1 日（开账那一年＝开账那天）。往来按每个单位的余额分：平台、客户正数＝应收（平台还没结算的）、'
                           '负数＝预收；电费单位、房东、设备商、施工方、供应商正数＝预付、负数＝应付（欠的电费、场地费、设备款）；股东、员工、其他正数＝其他应收、'
                           '负数＝其他应付（员工＝应付职工薪酬）。内账含税：交的税记费用，应交税费只有期初。未分配利润＝开账倒算＋开账以来的净利润－股东取款。'
                           '最后一行核对是 0 才对。', note_h=86)
    widths(ws, {'A': 44, 'B': 17, 'C': 17, 'D': 17})
    heads(ws, 4, 'A', ['项目', '期末', '年初'], height=30)
    head(ws, 4, 'D', '开账那天', helper=True)
    rowof = {k: 5 + i for i, (k, _) in enumerate(BS_ROWS)}
    for col_, n, which in (('B', '末序', 'e'), ('C', '初序', 's'), ('D', '0', '0')):
        vals = bs_values(r, col_, n, which, rowof)
        for k, lab in BS_ROWS:
            rr = rowof[k]
            if col_ == 'B':
                if k in ('h', 'h2', 'h3'):
                    section(ws, rr, lab, 'A')
                else:
                    (total if k in ('ta', 'tl', 'te', 'tle', 'chk') else plain)(ws, rr, 'A', lab)
            if k in vals:
                cell_fn = helper if col_ == 'D' else (total if k in ('ta', 'tl', 'te', 'tle', 'chk', 'fa_n') else auto)
                cell_fn(ws, rr, col_, '=' + vals[k], MONEY)
    for k in rowof:
        ROWS[f'zc_{k}'] = rowof[k]
    nm('开账倒算', f"'{ws.title}'!$D${rowof['re']}")
    cf_bad(ws, f'B{rowof["chk"]}:C{rowof["chk"]}', f'ABS(B{rowof["chk"]})>0.005')
    ws.column_dimensions['D'].hidden = True
    ws.freeze_panes = 'B5'
    landscape(ws, portrait=True)
    ws.print_area = f'A1:{last}{rowof["chk"]}'


# ===================================================================== 站点利润表
SC0 = 5                                    # 第一栏站点（E）
LAST_ST = CL(SC0 + N_ST - 1)               # 站点栏最多到这一栏（CZ：100 个站点）
ZEXTRA = [('kwh', '充电量（度）', KWH), ('ord', '订单数量', '#,##0'), ('kb', '购电量（度，电费账单）', KWH),
          ('loss', '电损率', RATE), ('avgp', '每度电收入（元/度）', UPRICE), ('avgc', '每度电电费（元/度）', UPRICE),
          ('gpr', '毛利率', RATE), ('npr', '净利率', RATE), ('inv', '投资成本（资产登记）', MONEY), ('cnp', '开账以来净利润', MONEY),
          ('pay', '回本进度（开账以来净利润÷投资成本）', RATE)]


def build_zlr(ws, r):
    lastc = CL(SC0 + N_SHOW - 1)
    title(ws, '=公司名&" · 站点利润表（"&段名&"）"', lastc)
    note(ws, f'每个站点一栏（第 5 行的序号＝录入本【站点信息】的序号，第 4 行自动带出站点名称）。合计＝利润表（全部站点＋公共），公共＝没有填站点的费用、收入'
             f'（工资、平台软件、商标、手续费…）和订单本里对不上站点的收入，「没有列出来的站点」＝还没有加栏的站点加起来。期间在【首页】F4 选（本月、本年累计、开账以来）。'
             f'增加站点：选中最后一栏站点（{lastc} 栏）整栏复制，贴到右边一栏，把第 5 行的序号改成新站点的序号就好（最多到 {LAST_ST} 栏，{N_ST} 个站点）；'
             '同一个序号不要放两栏。公共的损益要分到站点的，在录入本【基础资料】① 选按收入或按电量分（看下面「分摊公共损益」两行，合计不变）。',
         lastc, height=72)
    auto(ws, 3, 'A', '="期间："&段名&"（首页 F4 改：月度／年度／累计）"', None)
    ws.cell(3, 1).font = F_TOTAL
    ws.merge_cells('A3:D3')
    widths(ws, {'A': 38, 'B': 15, 'C': 15, 'D': 15})
    for j in range(N_ST):
        ws.column_dimensions[CL(SC0 + j)].width = 14
    heads(ws, 4, 'A', ['项目', '合计\n（＝利润表）', '公共\n（没分到站点的）', '没有列出来的\n站点'], height=44)
    plain(ws, 5, 'A', '站点序号（录入本站点信息的序号）')
    for col_ in 'BCD':
        plain(ws, 5, col_, None)
    for j in range(N_SHOW):
        col_ = CL(SC0 + j)
        inp(ws, 5, col_, j + 1, INT)
        okn = f'AND(ISNUMBER({col_}$5),{col_}$5>=1,{col_}$5<={N_ST})'
        c4 = auto(ws, 4, col_, f'=IF(NOT({okn}),"",IF(INDEX(zdd_ok,{col_}$5)=1,INDEX(zdd_name,{col_}$5),"（序号"&{col_}$5&"还没有站点）"))', None)
        c4.font, c4.fill, c4.alignment = F_HEAD, FILL_HEAD, A_HEAD
    ws.row_dimensions[5].height = 18
    rows = {}
    x = 6
    for k, lab in PL_LINES:
        rows[k] = x
        x += 1
    x += 1
    section(ws, x, '参考', 'A')
    x += 1
    for k, lab, fmt in ZEXTRA:
        rows[k] = x
        x += 1
    x += 1
    section(ws, x, '分摊公共损益（录入本基础资料① 选了按收入或按电量分才有数）', 'A')
    x += 1
    rows['al'] = x
    rows['npa'] = x + 1
    xlast = x + 1
    ROWS['zlr_rows'] = rows
    ROWS['zlr_sc0'] = SC0
    allc = lambda k: f'SUM(zdd_{k})'
    rng = lambda rr: f'{CL(SC0)}{rr}:{LAST_ST}{rr}'

    def put_row(rr, k, lab, fmt, bold, fb, fall, fst):
        """fb: 合计 formula; fall: sum over all stations; fst(col): one station column"""
        (total if bold else plain)(ws, rr, 'A', lab)
        cell = total if bold else auto
        cell(ws, rr, 'B', '=' + fb, fmt)
        cell(ws, rr, 'C', f'=B{rr}-{fall}', fmt)
        cell(ws, rr, 'D', f'={fall}-SUM({rng(rr)})', fmt)
        for j in range(N_SHOW):
            col_ = CL(SC0 + j)
            okn = f'AND(ISNUMBER({col_}$5),{col_}$5>=1,{col_}$5<={N_ST})'
            cell(ws, rr, col_, f'=IF(NOT({okn}),"",{fst(col_)})', fmt)
    for k, lab in PL_LINES:
        rr = rows[k]
        put_row(rr, k, lab, MONEY, k in SUBT, seg_sum(f'ydd_{k}'), allc(f'p_{k}'), lambda col_, k=k: f'INDEX(zdd_p_{k},{col_}$5)')
    for k, lab, fmt in ZEXTRA:
        rr = rows[k]
        if k in ('kwh', 'ord', 'kb'):
            put_row(rr, k, lab, fmt, False, seg_sum(f'ydd_{k}'), allc(f'p_{k}'), lambda col_, k=k: f'INDEX(zdd_p_{k},{col_}$5)')
            continue
        plain(ws, rr, 'A', lab)
        for col_ in ['B', 'C', 'D'] + [CL(SC0 + j) for j in range(N_SHOW)]:
            R_ = lambda kk: f'{col_}{rows[kk]}'
            if k == 'loss':
                e = div(f'N({R_("kb")})-N({R_("kwh")})', f'N({R_("kb")})')
            elif k == 'avgp':
                e = div(f'N({R_("re")})+N({R_("rs")})', f'N({R_("kwh")})')
            elif k == 'avgc':
                e = div(f'N({R_("ce")})', f'N({R_("kwh")})')
            elif k == 'gpr':
                e = div(f'N({R_("gp")})', f'N({R_("rev")})')
            elif k == 'npr':
                e = div(f'N({R_("np")})', f'N({R_("rev")})')
            elif k == 'inv':
                e = {'B': 'SUM(zdd_inv)', 'C': '""', 'D': f'SUM(zdd_inv)-SUM({rng(rr)})'}.get(col_, f'INDEX(zdd_inv,{col_}$5)')
            elif k == 'cnp':
                e = {'B': 'IF(末序<1,0,INDEX(ydd_cnp,末序))', 'C': f'B{rr}-SUM(zdd_c_np)', 'D': f'SUM(zdd_c_np)-SUM({rng(rr)})'}.get(
                    col_, f'INDEX(zdd_c_np,{col_}$5)')
            else:
                e = '""' if col_ in 'BC' else div(f'N({R_("cnp")})', f'N({R_("inv")})')
            if col_ not in 'BCD':
                okn = f'AND(ISNUMBER({col_}$5),{col_}$5>=1,{col_}$5<={N_ST})'
                e = f'IF(NOT({okn}),"",{e})'
            auto(ws, rr, col_, '=' + e, fmt)
    # 分摊公共损益
    ra, rn = rows['al'], rows['npa']
    plain(ws, ra, 'A', '分摊公共损益（按收入或电量分）')
    total(ws, rn, 'A', '分摊后净利润')
    sab = 'SUM(zdd_ab)'
    pub = f'$C${rows["np"]}'
    auto(ws, ra, 'B', '=0', MONEY)
    auto(ws, ra, 'C', f'=IF({sab}>0,-{pub},0)', MONEY)
    auto(ws, ra, 'D', f'=IF({sab}>0,{pub},0)-SUM({rng(ra)})', MONEY)
    for col_ in ['B', 'C', 'D'] + [CL(SC0 + j) for j in range(N_SHOW)]:
        if col_ not in 'BCD':
            okn = f'AND(ISNUMBER({col_}$5),{col_}$5>=1,{col_}$5<={N_ST})'
            auto(ws, ra, col_, f'=IF(NOT({okn}),"",IF({sab}>0,INDEX(zdd_ab,{col_}$5)/{sab}*{pub},0))', MONEY)
            total(ws, rn, col_, f'=IF(NOT({okn}),"",N({col_}{rows["np"]})+N({col_}{ra}))', MONEY)
        else:
            total(ws, rn, col_, f'=N({col_}{rows["np"]})+N({col_}{ra})', MONEY)
    for rr in range(6, xlast + 1):
        for col_ in ('B',):
            ws.cell(rr, CI(col_)).fill = FILL_TOTAL
    dup = f'SUMPRODUCT(({CL(SC0)}5:{LAST_ST}5<>"")*(COUNTIF({CL(SC0)}5:{LAST_ST}5,{CL(SC0)}5:{LAST_ST}5)>1))'
    auto(ws, 3, 'E', f'=IF({dup}>0,"第 5 行有重复的序号（同一个站点放了两栏，合计会算两次）",IF(ABS(N(D{rows["np"]}))+ABS(N(D{rows["rev"]}))>0.005,'
                     f'"「没有列出来的站点」有数：还有站点没加栏（复制最后一栏贴到右边，改第 5 行的序号）",""))', None)
    ws.cell(3, 5).font = F_WARN
    ws.freeze_panes = f'{CL(SC0)}6'
    landscape(ws)
    ws.print_title_cols = 'A:A'
    ws.print_area = f'A1:{lastc}{xlast}'


# ===================================================================== 首页
def build_home(ws, r):
    last = 'H'
    title(ws, '=公司名&" · 首页（"&期间&"）"', last)
    note(ws, '在 B4 填年份、D4 填月份（空着＝最后记账的那个月），F4 选站点报表看月度、年度还是累计（开账以来；空着＝年度），所有报表跟着变；'
             '【电费分析】【站点经营分析】第 3 行可以另外选（空着＝这里的）。数字从录入本、订单本取：三本放在同一个文件夹，打开报表本时选「更新链接」。',
         last, height=44)
    widths(ws, {'A': 46, 'B': 16, 'C': 14, 'D': 16, 'E': 16, 'F': 34, 'G': 34, 'H': 4})
    plain(ws, 4, 'A', '选年份（空＝最后记账的年份）')
    plain(ws, 4, 'C', '月份')
    plain(ws, 4, 'E', '站点报表期间（月度／年度／累计）')
    from openpyxl.worksheet.datavalidation import DataValidation
    d = DataValidation(type='list', formula1='"' + ','.join(PERIODS) + '"', allow_blank=True)
    ws.add_data_validation(d)
    d.add('F4')
    auto(ws, 5, 'A', '="报表期间："&期间&"（开账 "&TEXT(开账日期,"yyyy-mm-dd")&"，最后记账 "&TEXT(最后记录日期,"yyyy-mm-dd")&"）；站点报表："&段名', None)
    ws.merge_cells('A5:H5')
    section(ws, 7, '本月和本年', 'A')
    heads(ws, 8, 'A', ['项目', '本月', '本年累计'], height=24)
    items = [('充电量（度）', 'ydd_kwh', KWH), ('营业收入', 'ydd_rev', MONEY), ('电费', 'ydd_ce', MONEY),
             ('场地租金、分成', None, MONEY), ('毛利', 'ydd_gp', MONEY), ('净利润', 'ydd_np', MONEY)]
    for i, (lab, nmk, fmt) in enumerate(items):
        rr = 9 + i
        plain(ws, rr, 'A', lab)
        if nmk:
            auto(ws, rr, 'B', '=' + at_now(nmk), fmt)
            auto(ws, rr, 'C', '=' + year_sum(nmk), fmt)
        else:
            auto(ws, rr, 'B', f'={at_now("ydd_rent")}+{at_now("ydd_shr")}', fmt)
            auto(ws, rr, 'C', f'={year_sum("ydd_rent")}+{year_sum("ydd_shr")}', fmt)
        ROWS[f'home_{nmk or "lease"}'] = rr
    zb = lambda k: f"'{ZCB}'!$B${ROWS['zc_' + k]}"
    section(ws, 7, '月末余额', 'F')
    heads(ws, 8, 'F', ['项目', '月末'], height=24)
    bal = [('货币资金', zb('cash')), ('应收账款（平台还没结算的）', zb('ar')), ('预付账款（预付电费、租金）', zb('pre')),
           ('应付账款（欠电费、场地费、设备款）', zb('ap')), ('借款（股东借款＋其他）', f"{zb('loan_s')}+{zb('loan_o')}"),
           ('固定资产净值', zb('fa_n')), ('资产负债表核对（应该是 0）', zb('chk'))]
    for i, (lab, f) in enumerate(bal):
        plain(ws, 9 + i, 'F', lab)
        auto(ws, 9 + i, 'G', '=' + f, MONEY)
        ROWS[f'home_bal{i}'] = 9 + i
    cf_bad(ws, f'G{9 + len(bal) - 1}', f'ABS(G{9 + len(bal) - 1})>0.005')
    # 录入本、订单本的问题
    x = 18
    section(ws, x, '要处理的（红字的行不算；资金台帐红字的钱算待查）', 'A')
    heads(ws, x + 1, 'A', ['表', '红字行数', '说明'], height=24)
    head(ws, x + 1, 'D', '')
    head(ws, x + 1, 'E', '')
    ws.merge_cells(f'C{x + 1}:E{x + 1}')
    red = lambda sh, col_, r1: (f'SUMPRODUCT((LEN({r.c(sh, col_, R0, r1)})>0)*(LEFT({r.c(sh, col_, R0, r1)},2)<>"注意")'
                                f'*(LEFT({r.c(sh, col_, R0, r1)},1)<>"（"))')
    tipcol = f"{r.O(OT)}${OT_C['tip']}${OB0}:${OT_C['tip']}${OB0 + N_MON - 1}"
    checks = [(f'录入本·{ZJ}', red(ZJ, ZJc['tip'], ZJ1), '钱照样算在账户上，分类算待查'), (f'录入本·{GJ}', red(GJ, GJc['tip'], GJ1), ''),
              (f'录入本·{SD}', red(SD, SDc['tip'], SD1), ''), (f'录入本·{ZC}', red(ZC, ZCc['tip'], ZC1), ''),
              (f'录入本·{ZD}', red(ZD, ZDc['tip'], ZD1), '站点那一行有红字，这个站点不算（收入算公共）'),
              (f'录入本·{DW}', red(DW, DWc['tip'], DW1), ''), (f'录入本·{YW}', red(YW, YWc['tip'], YW1), ''),
              (f'录入本·{QC}', red(QC, QCc['tip'], QC1), ''),
              ('订单本·平台统计（有提示的月份）', f'SUMPRODUCT((LEN({tipcol})>0)*(LEFT({tipcol},2)<>"注意"))', '到订单本【平台统计】看')]
    for i, (sh, f, txt) in enumerate(checks):
        rr = x + 2 + i
        plain(ws, rr, 'A', sh)
        auto(ws, rr, 'B', '=' + f, INT)
        plain(ws, rr, 'C', txt)
        plain(ws, rr, 'D')
        plain(ws, rr, 'E')
        ws.merge_cells(f'C{rr}:E{rr}')
        cf_bad(ws, f'B{rr}', f'B{rr}>0')
    ROWS['home_red0'] = x + 2
    y = x + 2 + len(checks) + 1
    section(ws, y, '提醒', 'A')
    zl = ROWS['zlr_rows']
    rem = [('待查的钱（资产负债表两行）', f"{zb('chk_a')}+{zb('chk_l')}", MONEY),
           ('对不上站点的平台收入（本年，算公共）', f'SUMIFS(ydd_utot,{mrange("ydd_m", "年起序", "末序")})', MONEY),
           ('站点信息没有的站点的平台收入（本年，算公共）',
            f'SUMIFS(ydd_otot,{mrange("ydd_m", "年起序", "末序")})-SUMIFS(ydd_utot,{mrange("ydd_m", "年起序", "末序")})'
            f'-SUMIFS(zdm_otot,zdm_g,1,{mrange("zdm_i", "年起序", "末序")})', MONEY),
           ('订单本起始月份跟开账月份不一样（要重新产生订单本）',
            'IF(订单起始月份=0,0,IF(OR(YEAR(订单起始月份)<>YEAR(开账日期),MONTH(订单起始月份)<>MONTH(开账日期)),1,0))', INT),
           ('本月订单本还没有贴运营明细', 'IF(本月序<1,0,IF(INDEX(ydd_ohas,本月序)=1,0,1))', INT),
           ('本月没有电费账单', f'IF(本月序<1,0,IF(COUNTIFS({r.gj("mi")},本月序)=0,1,0))', INT),
           ('本月电损率超过提醒值', f'IF(本月序<1,0,IF(INDEX(ydd_stkb,本月序)<=0,0,IF((INDEX(ydd_stkb,本月序)-INDEX(ydd_stkwhb,本月序))/INDEX(ydd_stkb,本月序)>报_电损提醒,1,0)))', INT),
           ('站点利润表还有站点没加栏（没有列出来的站点）', f"IF(ABS(N('{ZLR}'!$D${zl['np']}))+ABS(N('{ZLR}'!$D${zl['rev']}))>0.005,1,0)", INT)]
    for i, (lab, f, fmt) in enumerate(rem):
        rr = y + 1 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + f, fmt)
        cf_remind(ws, f'B{rr}', f'ABS(N(B{rr}))>0.005')
    ROWS['home_rem0'] = y + 1
    # 目录
    z = 18
    section(ws, z, '报表目录（点名字跳过去）', 'F')
    toc = [(ZLR, '每个站点的利润（30 栏，可以加栏）'), (LR, '全部站点＋公共，每个月'), (ZCB, '期末、年初（总表）'),
           (JY, '每个站点本月、本年、累计和回本周期'), (FS, '一个站点的尖峰平谷电量和收入结构'), (QK, '每个站点的枪口利用率'),
           (QS, '一个站点每个月的趋势和盈利'), (DF, '电损、电费单价、分时电量核对'), (CDZ, '租金、分成计提和已付'), (PTD, '平台收入和结算到账'),
           (ZL, '应收应付账龄'), (ZJH, '每个账户'), (FYM, '每个费用类别每个月'), (ZJM, '每项资产'), (GD_, '股东投入、借款'), (SM, '怎么看')]
    for i, (sh, txt) in enumerate(toc):
        jump(ws, z + 1 + i, 'F', sh, f"'{sh}'!A1")
        plain(ws, z + 1 + i, 'G', txt)
    landscape(ws)
    ws.print_area = f'A1:{last}{max(y + len(rem), z + len(toc)) + 1}'
