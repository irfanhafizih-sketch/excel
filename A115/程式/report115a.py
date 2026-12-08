"""Report book, part A: 利润表, 资产负债表, 经营看板 (with charts), 首页."""
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from rbase115 import *
from report115 import top, mon_hdr, lined

# ===================================================================== 利润表
EXTRA_LR = [('kout', '售电量（度）', KWH), ('kbuy', '购电量（度）', KWH), ('avgp', '平均售价（含税，元/度）', UPRICE),
            ('avgc', '平均购电成本（含税，按售电量，元/度）', UPRICE), ('gpr', '毛利率', RATE), ('npr', '净利率', RATE)]


def build_lr(ws, r):
    last = 'P'
    top(ws, '利润表', last, '收入、成本都按含税金额：售电收入＝售电登记的订单总额（拆成电费实收、服务费实收）；购电成本＝供电局电费账单的电度电费、基本电费；'
                         '交的增值税记税金及附加。费用按资金台帐的归属月份（报销 5 月发生 6 月付的算 5 月）；折旧、长期待摊、待摊（租金、暖气）按资产登记每月摊；'
                         '按月计提的借款利息记财务费用；手工凭证记到损益科目的也算（例如计提的企业所得税）。本年＝1 月到选的月份，开账以来＝从开账到选的月份；'
                         '右边是选的年份每个月。每月月底的结转损益凭证就是这里的净利润转进本年利润。', note_h=72)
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
            if k in ('kout', 'kbuy'):
                nmk = f'ydd_{k}'
                v = at_now(nmk) if idx_ == 0 else year_sum(nmk) if idx_ == 1 else cum_sum(nmk) if idx_ == 2 else at_m(nmk, idx_ - 2)
            elif k == 'avgp':
                v = div(f'{col_}{ROWS["lr_re"]}+{col_}{ROWS["lr_rs"]}', f'{col_}{ROWS["lr_kout"]}')
            elif k == 'avgc':
                v = div(f'{col_}{ROWS["lr_ce"]}+{col_}{ROWS["lr_cb"]}', f'{col_}{ROWS["lr_kout"]}')
            elif k == 'gpr':
                v = div(f'{col_}{ROWS["lr_gp"]}', f'{col_}{ROWS["lr_rev"]}')
            else:
                v = div(f'{col_}{ROWS["lr_np"]}', f'{col_}{ROWS["lr_rev"]}')
            auto(ws, rr, col_, '=' + v, fmt)
        rr += 1
    landscape(ws)
    ws.print_area = f'A1:{last}{rr - 1}'


# ===================================================================== 资产负债表
BS_ROWS = [
    ('h', '资产'), ('cash', '货币资金（公户、备用金、微信…）'), ('bill', '应收票据（承兑汇票账户）'), ('ar', '应收账款（客户欠的）'),
    ('pre', '预付账款（预付电费、设备款、工程款）'), ('oar', '其他应收款（押金、代垫、借支）'),
    ('chk_a', '待查（资金台帐分不了类、付出去的）'), ('ppx', '预付费用（跨月：已付、还没到归属月份）'), ('ppd', '待摊费用（租金、暖气等还没摊完的）'),
    ('fa_c', '固定资产原值'), ('fa_a', '　减：累计折旧'), ('fa_n', '　固定资产净值'), ('lt', '长期待摊费用（还没摊完的工程、装修）'), ('ta', '资产合计'),
    ('h2', '负债'), ('ap', '应付账款（欠供应商：设备款、工程款、电费）'), ('adv', '预收账款（车队预存）'), ('wage', '应付职工薪酬'),
    ('tax', '应交税费（手工凭证计提的税）'), ('int', '应付利息（按月计提的借款利息）'), ('acr', '预提费用（跨月：已归属、还没付）'),
    ('eqp', '应付资产款（没填供应商的资产）'), ('loan_s', '短期借款'), ('loan_h', '股东借款'), ('loan_l', '长期借款'), ('oap', '其他应付款'),
    ('chk_l', '待查（资金台帐分不了类、收进来的）'), ('tl', '负债合计'), ('h3', '所有者权益'), ('cap', '实收资本'),
    ('re', '未分配利润（含本年利润）'), ('te', '所有者权益合计'), ('tle', '负债和所有者权益合计'), ('chk', '核对（资产－负债－所有者权益，应该是 0）')]
BS_ASSET = ['cash', 'bill', 'ar', 'pre', 'oar', 'chk_a', 'ppx', 'ppd', 'fa_n', 'lt']
BS_LIAB = ['ap', 'adv', 'wage', 'tax', 'int', 'acr', 'eqp', 'loan_s', 'loan_h', 'loan_l', 'oap', 'chk_l']


def bs_values(r, col_, n, which, rowof):
    """formulas of every 资产负债表 line for one column: which = '0' / 's' / 'e' (开账、年初、月末). Every line is a 科目余额 from 科目底稿
    (一级科目按资产负债表项目加起来); 往来那一组科目按每个单位分正负（往来底稿：客户正＝应收、负＝预收，供应商正＝预付、负＝应付，
    员工负＝应付职工薪酬，股东和其他正＝其他应收、负＝其他应付）；资金账户按类型（个人卡负数＝其他应付）。"""
    from ledger115b import kmd_bs
    W = lambda k: f'wlg_{k}'
    hcol, ocol = {'0': ('h0', 'o0'), 's': ('hs', 'os'), 'e': ('he', 'oe')}[which]
    acct = {'0': 'zhd_b0', 's': 'zhd_bs', 'e': 'zhd_be'}[which]
    pos = lambda cond, x: f'SUMPRODUCT(({cond})*({x}>0)*{x})'
    neg = lambda cond, x: f'SUMPRODUCT(({cond})*({x}<0)*-{x})'
    t = W('t')
    cust = f'({t}>=1)*({t}<=3)'
    supp = f'({t}>=4)*({t}<=7)'
    K = lambda item: kmd_bs(BI[item], which)
    v = {
        'cash': f'SUMPRODUCT((zhd_ok=1)*(zhd_type<>5)*(zhd_type<>6)*{acct})+{pos("zhd_type=6", acct)}',
        'bill': f'SUMPRODUCT((zhd_type=5)*{acct})',
        'ar': f'{pos(cust, W(hcol))}+{K("应收账款")}',
        'pre': f'{pos(supp, W(hcol))}+{K("预付账款")}',
        'oar': f'{pos(f"{t}>=8", W(hcol))}+{pos("1", W(ocol))}+{K("其他应收款")}+MAX(0,{K("应付资产款")})',
        'chk_a': f'MAX(0,{K("待查")})',
        'ppx': K('预付费用（跨月）'),
        'ppd': K('待摊费用'),
        'fa_c': K('固定资产原值'),
        'fa_a': f'-{K("累计折旧")}',
        'lt': K('长期待摊费用'),
        'ap': f'{neg(supp, W(hcol))}-{K("应付账款")}',
        'adv': f'{neg(cust, W(hcol))}-{K("预收账款")}',
        'wage': f'{neg(f"{t}={DT["员工"]}", W(hcol))}-{K("应付职工薪酬")}',
        'tax': f'-{K("应交税费")}',
        'int': f'-{K("应付利息")}',
        'acr': f'-{K("预提费用（跨月）")}',
        'eqp': f'MAX(0,-{K("应付资产款")})',
        'loan_s': f'-{K("短期借款")}',
        'loan_h': f'-{K("股东借款")}',
        'loan_l': f'-{K("长期借款")}',
        'oap': f'{neg(f"({t}={DT["股东"]})+({t}={DT["其他"]})", W(hcol))}+{neg("1", W(ocol))}-{K("其他应付款")}+{neg("zhd_type=6", acct)}',
        'chk_l': f'MAX(0,-{K("待查")})',
        'cap': f'-{K("实收资本")}',
        're': f'-{K("未分配利润")}',
    }
    v['fa_n'] = f'{col_}{rowof["fa_c"]}-{col_}{rowof["fa_a"]}'
    v['ta'] = '+'.join(f'{col_}{rowof[k]}' for k in BS_ASSET)
    v['tl'] = '+'.join(f'{col_}{rowof[k]}' for k in BS_LIAB)
    v['te'] = f'{col_}{rowof["cap"]}+{col_}{rowof["re"]}'
    v['tle'] = f'{col_}{rowof["tl"]}+{col_}{rowof["te"]}'
    v['chk'] = f'ROUND({col_}{rowof["ta"]}-{col_}{rowof["tle"]},2)'
    return v


def build_zc(ws, r):
    last = 'C'
    top(ws, '资产负债表', last, '期末＝选的月份的月底，年初＝那年 1 月 1 日（开账那一年＝开账那天）。每一行是科目余额表的数（一级科目按「资产负债表项目」加起来）。'
                           '往来按每个单位的余额分：客户正数＝应收、负数＝预收（车队预存）；供应商正数＝预付（预付电费、设备款）、负数＝应付；股东、员工、其他正数＝其他应收、'
                           '负数＝其他应付（员工＝应付职工薪酬）。交的增值税记费用（税金及附加），应交税费只有手工凭证计提的（例如企业所得税）。'
                           '未分配利润＝开账倒算＋开账以来的净利润（每月结转本年利润，12 月转未分配利润）－股东取款分红。最后一行核对是 0 才对。', note_h=86)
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
    cf_bad(ws, f'B{rowof["chk"]}:C{rowof["chk"]}', f'ABS(B{rowof["chk"]})>0.005')
    ws.column_dimensions['D'].hidden = True
    ws.freeze_panes = 'B5'
    landscape(ws, portrait=True)
    ws.print_area = f'A1:{last}{rowof["chk"]}'


# ===================================================================== 经营看板
KPI = [('本月售电量（度）', '=' + at_now('ydd_kout'), KWH), ('本月营业收入（含税）', '=' + at_now('ydd_rev'), MONEY),
       ('本月毛利', '=' + at_now('ydd_gp'), MONEY), ('本月净利润', '=' + at_now('ydd_np'), MONEY),
       ('本年营业收入', '=' + year_sum('ydd_rev'), MONEY), ('本年净利润', '=' + year_sum('ydd_np'), MONEY),
       ('本月平均售价（含税，元/度）', '=' + div(at_now('ydd_re') + '+' + at_now('ydd_rs'), at_now('ydd_kout')), UPRICE),
       ('本月度电成本（含固定成本，元/度）', '=' + div(at_now('ydd_ce') + '+' + at_now('ydd_cb') + '+' + at_now('ydd_fix'), at_now('ydd_kout')), UPRICE),
       ('本月电损率', '=' + div(at_now('ydd_kbuy') + '-' + at_now('ydd_kout'), at_now('ydd_kbuy')), RATE),
       ('本月利用率', '=' + div(at_now('ydd_kout'), '报_总功率*24*当月天数'), RATE)]


def build_kb(ws, r):
    last = 'N'
    top(ws, '经营看板', last, '选的年份每个月的收入、毛利、净利润、售电量和本年的成本结构（图是按下面的表画的）。收入、成本都是含税金额。', note_h=30)
    widths(ws, {'A': 30, 'B': 16, 'C': 3, 'D': 10, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 14, 'K': 12, 'L': 3, 'M': 26, 'N': 16})
    section(ws, 3, '关键指标', 'A')
    for i, (lab, f, fmt) in enumerate(KPI):
        plain(ws, 4 + i, 'A', lab)
        auto(ws, 4 + i, 'B', f, fmt)
        ROWS[f'kb_kpi{i}'] = 4 + i
    # 每月数据
    section(ws, 3, '每个月（选的年份）', 'D')
    heads(ws, 4, 'D', ['月份', '售电量（度）', '购电量（度）', '营业收入', '营业成本', '毛利', '净利润', '电损率'], height=30)
    for j in range(12):
        rr = 5 + j
        plain(ws, rr, 'D', f'{j + 1}月')
        auto(ws, rr, 'E', '=' + at_m('ydd_kout', j + 1), KWH)
        auto(ws, rr, 'F', '=' + at_m('ydd_kbuy', j + 1), KWH)
        auto(ws, rr, 'G', '=' + at_m('ydd_rev', j + 1), MONEY)
        auto(ws, rr, 'H', '=' + at_m('ydd_cogs', j + 1), MONEY)
        auto(ws, rr, 'I', '=' + at_m('ydd_gp', j + 1), MONEY)
        auto(ws, rr, 'J', '=' + at_m('ydd_np', j + 1), MONEY)
        auto(ws, rr, 'K', f'=IF(F{rr}<=0,0,(F{rr}-E{rr})/F{rr})', RATE)
    ROWS['kb_m0'] = 5
    # 成本结构
    section(ws, 3, '本年成本结构', 'M')
    heads(ws, 4, 'M', ['成本项目', '本年金额'], height=30)
    parts = [('电度电费', year_sum('ydd_ce')), ('基本电费', year_sum('ydd_cb')), ('折旧', year_sum('ydd_dep')),
             ('长期待摊摊销', year_sum('ydd_amo')), ('租金、暖气等待摊', year_sum('ydd_ppd'))]
    parts += [(CG_NAMES[g - 1] + '（资金台帐）', year_sum(f'ydd_g{g}')) for g in range(1, N_CG + 1)]
    for i, (lab, f) in enumerate(parts):
        plain(ws, 5 + i, 'M', lab)
        auto(ws, 5 + i, 'N', f'=MAX(0,{f})', MONEY)
    ROWS['kb_c0'] = 5
    n_parts = len(parts)
    # 图
    ch = BarChart()
    ch.type = 'col'
    ch.title = '每月营业收入、毛利、净利润（元）'
    ch.y_axis.title = '元'
    data = Reference(ws, min_col=7, max_col=7, min_row=4, max_row=16)
    ch.add_data(data, titles_from_data=True)
    ch.add_data(Reference(ws, min_col=9, max_col=10, min_row=4, max_row=16), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=4, min_row=5, max_row=16))
    ch.height, ch.width = 8, 17
    ws.add_chart(ch, 'A19')
    lc = LineChart()
    lc.title = '每月售电量、购电量（度）'
    lc.add_data(Reference(ws, min_col=5, max_col=6, min_row=4, max_row=16), titles_from_data=True)
    lc.set_categories(Reference(ws, min_col=4, min_row=5, max_row=16))
    lc.height, lc.width = 8, 17
    ws.add_chart(lc, 'H19')
    pc = PieChart()
    pc.title = '本年成本结构'
    pc.add_data(Reference(ws, min_col=14, min_row=4, max_row=4 + n_parts), titles_from_data=True)
    pc.set_categories(Reference(ws, min_col=13, min_row=5, max_row=4 + n_parts))
    pc.dataLabels = DataLabelList()
    pc.dataLabels.showPercent = True
    pc.dataLabels.showVal = False
    pc.dataLabels.showCatName = False
    pc.dataLabels.showSerName = False
    pc.dataLabels.showLegendKey = False
    pc.height, pc.width = 9, 17
    ws.add_chart(pc, 'A37')
    landscape(ws)
    ws.print_area = f'A1:{last}56'


# ===================================================================== 首页
def build_home(ws, r):
    last = 'H'
    title(ws, '=公司名&" · 首页（"&期间&"）"', last)
    note(ws, '在 B4 填年份、D4 填月份（空着＝最后记账的那个月），所有报表跟着变。数字从录入本和订单本取：三本放在同一个文件夹，打开报表本时选「更新链接」。', last, height=30)
    widths(ws, {'A': 46, 'B': 16, 'C': 14, 'D': 16, 'E': 4, 'F': 30, 'G': 32, 'H': 4})
    plain(ws, 4, 'A', '选年份 ／ 月份（空＝最后记账的月份）')
    plain(ws, 4, 'C', '月份')
    auto(ws, 5, 'A', '="报表期间："&期间&"（开账 "&TEXT(开账日期,"yyyy-mm-dd")&"，最后记账 "&TEXT(最后记录日期,"yyyy-mm-dd")&"）"', None)
    ws.merge_cells('A5:D5')
    section(ws, 7, '本月和本年', 'A')
    heads(ws, 8, 'A', ['项目', '本月', '本年累计'], height=24)
    items = [('售电量（度）', 'ydd_kout', KWH), ('营业收入（含税）', 'ydd_rev', MONEY), ('毛利', 'ydd_gp', MONEY), ('净利润', 'ydd_np', MONEY),
             ('购电量（度）', 'ydd_kbuy', KWH)]
    for i, (lab, nmk, fmt) in enumerate(items):
        rr = 9 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + at_now(nmk), fmt)
        auto(ws, rr, 'C', '=' + year_sum(nmk), fmt)
        ROWS[f'home_{nmk}'] = rr
    rr = 9 + len(items)
    plain(ws, rr, 'A', '电损率')
    auto(ws, rr, 'B', '=' + div(at_now('ydd_kbuy') + '-' + at_now('ydd_kout'), at_now('ydd_kbuy')), RATE)
    auto(ws, rr, 'C', '=' + div(year_sum('ydd_kbuy') + '-' + year_sum('ydd_kout'), year_sum('ydd_kbuy')), RATE)
    ROWS['home_loss'] = rr
    zb = lambda k: f"'{ZCB}'!$B${ROWS['zc_' + k]}"
    section(ws, 7, '月末余额', 'F')
    heads(ws, 8, 'F', ['项目', '月末'], height=24)
    bal = [('货币资金', zb('cash')), ('车队预存（预收账款）', zb('adv')), ('预付账款（预付电费、设备款）', zb('pre')), ('应付账款（设备款、工程款）', zb('ap')),
           ('借款（短期＋股东＋长期）', f"{zb('loan_s')}+{zb('loan_h')}+{zb('loan_l')}"), ('固定资产净值', zb('fa_n')),
           ('资产负债表核对（应该是 0）', zb('chk'))]
    for i, (lab, f) in enumerate(bal):
        plain(ws, 9 + i, 'F', lab)
        auto(ws, 9 + i, 'G', '=' + f, MONEY)
        ROWS[f'home_bal{i}'] = 9 + i
    cf_bad(ws, f'G{9 + len(bal) - 1}', f'ABS(G{9 + len(bal) - 1})>0.005')
    # 录入本的问题
    x = 18
    section(ws, x, '录入本要处理的（红字的行不算；资金台帐红字的钱算待查）', 'A')
    heads(ws, x + 1, 'A', ['表', '红字行数', '说明', ''], height=24)
    ws.merge_cells(f'C{x + 1}:D{x + 1}')
    red = lambda sh, col_, r1: (f'SUMPRODUCT((LEN({r.c(sh, col_, R0, r1)})>0)*(LEFT({r.c(sh, col_, R0, r1)},2)<>"注意")'
                                f'*(LEFT({r.c(sh, col_, R0, r1)},1)<>"（"))')
    ored = lambda sh, col_, r0, r1: (f'SUMPRODUCT((LEN({r.O(sh)}${col_}${r0}:${col_}${r1})>0)'
                                     f'*(LEFT({r.O(sh)}${col_}${r0}:${col_}${r1},2)<>"注意"))')
    from order115 import STc as OSTc
    checks = [(ZJ, red(ZJ, ZJc['tip'], ZJ1), '钱照样算在账户上，分类算待查'), (SD, red(SD, SDc['tip'], SD1), '平台以外的售电'),
              (GJ, red(GJ, GJc['tip'], GJ1), ''), (DJ, red(DJ, DJc['tip'], DJ1), ''), (ZC, red(ZC, ZCc['tip'], ZC1), ''),
              (HT, red(HT, HTc['tip'], HT1), ''), (DW, red(DW, DWc['tip'], DW1), ''), (QC, red(QC, QCc['tip'], QC1), ''),
              (KM, red(KM, KMc['tip'], KM1), ''), (LN, red(LN, LNc['tip'], LN1), ''), (SG, red(SG, SGc['tip'], SG1), '整张凭证不算'),
              ('订单本：' + OT, ored(OT, OSTc['tip'], OB0, OB0 + N_MON - 1), '有提示的月份数（看平台统计）'),
              ('订单本：' + OJ, f"{ored(OJ, OBc['btip'], OB0, OB_B1)}+{ored(OJ, OBc['gtip'], OB0, OB_G1)}", '客户绑定、充电枪')]
    for i, (sh, f, txt) in enumerate(checks):
        rr = x + 2 + i
        plain(ws, rr, 'A', sh)
        auto(ws, rr, 'B', '=' + f, INT)
        plain(ws, rr, 'C', txt)
        plain(ws, rr, 'D', None)
        ws.merge_cells(f'C{rr}:D{rr}')
        cf_bad(ws, f'B{rr}', f'B{rr}>0')
    ROWS['home_red0'] = x + 2
    y = x + 2 + len(checks) + 1
    section(ws, y, '提醒', 'A')
    rem = [('待查的钱（资产负债表两行）', f"{zb('chk_a')}+{zb('chk_l')}", MONEY),
           ('本月没有电价表（电价计算按以前的）', f'IF(本月序<1,0,IF(COUNTIFS({r.dj("ok")},1,{r.dj("mi")},本月序)=0,1,0))', INT),
           ('本月订单本没有订单（那个月的表还没贴）', f'IF(本月序<1,0,IF(COUNTIFS(obm_ok,1,obm_mi,本月序)=0,1,0))', INT),
           ('本月没绑定往来单位的授信订单（金额，算待查）', f'SUMIFS(sdd_order,sdd_src,4,sdd_mi,本月序)', MONEY),
           ('微信小程序（财付通）月末还没到公户的钱', f"IF(obm_wxp=0,0,INDEX(wlg_he,obm_wxp))", MONEY),
           ('本月没有供电局账单', f'IF(本月序<1,0,IF(COUNTIFS({r.gj("mi")},本月序)=0,1,0))', INT),
           ('电损率超过提醒值', f'IF(AND(ISNUMBER(B{ROWS["home_loss"]}),N(B{ROWS["home_loss"]})>报_电损提醒),1,0)', INT),
           ('科目余额表借贷不平（应该是 0）', f"IF(LEFT('{KMB}'!$A$3,4)=\"借贷不平\",1,0)", INT),
           ('结转损益核对（应该是 0）', at_now('ydd_plchk'), MONEY)]
    for i, (lab, f, fmt) in enumerate(rem):
        rr = y + 1 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + f, fmt)
        cf_remind(ws, f'B{rr}', f'ABS(B{rr})>0.005')
    ROWS['home_rem0'] = y + 1
    # 目录
    z = 18
    section(ws, z, '报表目录（点名字跳过去）', 'F')
    toc = [(LR, '每月利润（含税）'), (ZCB, '期末、年初'), (KMB, '每个科目的余额、发生额'), (MXZ, '选科目、起止日期查明细'),
           (PZL, '这个月的全部凭证'), (PZ, '一张一张看、打印凭证'), (KB, '图表'), (FPG, '尖峰平谷电量、电费、服务费'),
           (KHF, '每个客户（集团）的电量、收入'), (QGF, '每把充电枪的电量、收入'), (WXD, '微信收款一天一天对公户到账'),
           (CD, '客户预存、消费'), (DJS, '电价怎么算出来的'),
           (DS, '每月电损率'), (DC, '每度电的成本、保本'), (ZL, '应收应付账龄'), (DKM, '每笔贷款的本金、利息'), (YC, '以后几个月的资金'),
           (GD_, '两家股东的投入'), (HTR, '合同已付已收'), (FYM, '每个费用项目每月'), (ZJH, '每个账户'), (ZJM, '每项资产'), (SM, '怎么看')]
    for i, (sh, txt) in enumerate(toc):
        jump(ws, z + 1 + i, 'F', sh, f"'{sh}'!A1")
        plain(ws, z + 1 + i, 'G', txt)
    landscape(ws)
    ws.print_area = f'A1:{last}{max(y + len(rem), z + len(toc)) + 1}'
