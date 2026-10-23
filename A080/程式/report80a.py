"""A080 report book, part 1: 首页 (经营看板), 营收表, 利润表, 现金流量表, 资产负债表."""
from rbase80 import *
from ledger80 import MDc, wd_sum, KIND_INV

K = {k: i + 1 for i, k in enumerate(WL_KINDS)}           # 往来类型 → index (wd_kind)
CUS, SUP, OTH = [K['挂账客户']], [K['供应商'], K['运输']], [0, K['员工'], K['个人'], K['其他'], K['借款'], K['自用']]
O_CLS = [0, K['挂账客户'], K['供应商'], K['运输'], K['员工'], K['个人'], K['其他'], K['自用']]   # 其他往来 (o), not 投资人 / 借款


def sp_m(spec, jexpr):
    """value of a line spec for one month offset: spec = md key | [(sign, key), ...]"""
    if isinstance(spec, str):
        return md(f'md_{spec}', jexpr)
    return ''.join(('+' if s > 0 else '-') + md(f'md_{k}', jexpr) for s, k in spec).lstrip('+')


def sp_sum(spec, j0, j1):
    if isinstance(spec, str):
        return md_sum(f'md_{spec}', j0, j1)
    return ''.join(('+' if s > 0 else '-') + md_sum(f'md_{k}', j0, j1) for s, k in spec).lstrip('+')


def month_cell(m):
    """IF wrapper: blank for months after the 首页 month or before 开账"""
    return lambda body: f'=IF(OR({m}>选月,年初j+{m - 1}<0),"",{body})'


# 利润表 lines: (label, spec, kind); kind: 'b' bold total, 's' section header, '%' ratio (num, den), 'q' litres, '' normal
REV = [(1, 'g_amt'), (1, 'd_amt'), (1, 'sp_amt'), (-1, 'disc_rb'), (-1, 'disc_ga')]
PL = [
    ('一、营业收入', None, 's'),
    ('　　汽油销售收入', 'g_amt', ''),
    ('　　柴油销售收入', 'd_amt', ''),
    ('　　非油品销售收入', 'sp_amt', ''),
    ('　　减：优惠（当场优惠＋挂账优惠）', [(1, 'disc_rb'), (1, 'disc_ga')], ''),
    ('营业收入合计', 'rev', 'b'),
    ('二、营业成本', None, 's'),
    ('　　汽油成本', 'g_cost', ''),
    ('　　柴油成本', 'd_cost', ''),
    ('　　油品损溢（盘亏为正、盘盈为负）', 'loss', ''),
    ('　　非油品成本', 'sp_cost', ''),
    ('　　商品报损、盘亏', 'sp_loss', ''),
    ('营业成本合计', 'cogs', 'b'),
    ('三、毛利', 'gp', 'b'),
    ('　　毛利率', ('gp', 'rev'), '%'),
    ('四、税金及附加', None, 's'),
    ('　　增值税', 't_vat', ''),
    ('　　城建税及附加', 't_sur', ''),
    ('　　印花税', 't_stamp', ''),
    ('　　房产税、土地使用税', 't_prop', ''),
    ('　　工会经费', 't_union', ''),
    ('　　其他税费', 't_other', ''),
    ('税金及附加合计', 't_tot', 'b'),
    ('五、期间费用', None, 's'),
] + [(f'　　{it}', f'x{i}', '') for i, it in enumerate(EXP_ITEMS)] + [
    ('　　财务费用（手续费－利息收入）', 'fin', ''),
    ('期间费用合计', 'exp_tot', 'b'),
    ('六、营业利润', 'op', 'b'),
    ('　　加：其他收入', 'oth_inc', ''),
    ('　　加：营业外收入（含营业款长款、核销的欠款）', 'op_inc', ''),
    ('　　减：营业外支出（含营业款短款、核销的挂账）', 'op_exp', ''),
    ('七、利润总额', 'profit', 'b'),
    ('　　减：所得税', 't_cit', ''),
    ('八、净利润', 'net', 'b'),
    ('　　净利率', ('net', 'rev'), '%'),
    ('补充：汽油销量（升）', 'g_qty', 'q'),
    ('　　　柴油销量（升）', 'd_qty', 'q'),
    ('　　　回罐升数（计量、测试，不算销售）', 'ret', 'q'),
    ('　　　油品每升毛利（元/升）', ('fuel_gp', 'fuel_qty'), 'm'),
    ('　　　新站项目投入（不算本站利润）', 'new_paid', ''),
]
FUEL_GP = [(1, 'g_amt'), (1, 'd_amt'), (-1, 'disc_rb'), (-1, 'disc_ga'), (-1, 'g_cost'), (-1, 'd_cost'), (-1, 'loss')]
FUEL_QTY = [(1, 'g_qty'), (1, 'd_qty')]


def _ratio_parts(a, b):
    a = FUEL_GP if a == 'fuel_gp' else a
    b = FUEL_QTY if b == 'fuel_qty' else b
    return a, b


def fmt_of(kind):
    return PCT if kind == '%' else (QTY if kind == 'q' else (MONEY if kind != 'm' else '0.000'))


# ===================================================================================== 利润表
def build_lr(ws, r):
    title(ws, '利润表（内部管理用，含税口径）', 'N')
    note(ws, '首页选的年份：1～12 月每个月一列（首页月份以后的空着），最右边本年累计（1 月～首页月份）。收入、成本都是含税的（跟实际收的钱、付的钱一样）；'
             '营业成本＝每个罐卖出去的升数×当时的平均成本（移动加权平均，进油当时就换新成本价）；油品损溢＝月底量油跟账面的差。税金按基础资料的税金口径：'
             '实缴＝资金流水「税费」按所属月份，估算＝增值税、附加按税费测算。费用：一次付了要用好几个月的（保险、检测报告、应急预案、预交网费）按摊销月数分到每个月；'
             '工资按员工表每个月计提（不管哪天发）。', 'N', height=64)
    ws['A3'] = '=站名&"　"&选年&"年（截至"&选月&"月）"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['项目'] + [None] * 12 + ['本年累计'], height=30)
    months_head(ws, 5, 'B')
    widths(ws, dict({'A': 42, 'N': 14}, **{CL(2 + i): 11.5 for i in range(12)}))
    ws.freeze_panes = 'B6'
    rows = {}
    for i, (label, spec, kind) in enumerate(PL):
        rr = 6 + i
        rows[label] = rr
        if kind == 's':
            section(ws, rr, label)
            continue
        fn = total if kind == 'b' else plain
        fn(ws, rr, 'A', label)
        fm = fmt_of(kind)
        for m in range(1, 13):
            jx = f'年初j+{m - 1}'
            if kind in ('%', 'm'):
                a, b = _ratio_parts(*spec)
                body = f'IFERROR(({sp_m(a, jx)})/({sp_m(b, jx)}),0)'
            else:
                body = sp_m(spec, jx)
            fn(ws, rr, CL(1 + m), month_cell(m)(body), fm)
        if kind in ('%', 'm'):
            a, b = _ratio_parts(*spec)
            fn(ws, rr, 'N', f'=IFERROR(({sp_sum(a, "年初j", "本月j")})/({sp_sum(b, "年初j", "本月j")}),0)', fm)
        else:
            fn(ws, rr, 'N', '=' + sp_sum(spec, '年初j', '本月j'), fm)
    ROWS['lr'] = rows
    last = 6 + len(PL)
    plain(ws, last + 1, 'A', '核对：营业收入－营业成本－税金及附加－期间费用＋其他收入＋营业外收入－营业外支出－所得税－净利润（应为 0）').font = F_HELPER
    rw = rows
    total(ws, last + 1, 'N', f'=ROUND(N{rw["营业收入合计"]}-N{rw["营业成本合计"]}-N{rw["税金及附加合计"]}-N{rw["期间费用合计"]}'
                             f'+N{rw["　　加：其他收入"]}+N{rw["　　加：营业外收入（含营业款长款、核销的欠款）"]}'
                             f'-N{rw["　　减：营业外支出（含营业款短款、核销的挂账）"]}-N{rw["　　减：所得税"]}-N{rw["八、净利润"]},2)', MONEY)
    ROWS['lr_chk'] = last + 1
    ws.print_area = f'A1:N{last + 1}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 现金流量表
CF = [
    ('期初现金（资金账户合计）', 'begin', 'b'),
    ('一、经营活动', None, 's'),
    ('　　销售油品、商品收到的现金（营业款到账、收回挂账、预付油款）', 'cf_sale', ''),
    ('　　收到的其他与经营活动有关的现金', 'cf_oin', ''),
    ('　　经营活动现金流入小计', [(1, 'cf_sale'), (1, 'cf_oin')], 'b'),
    ('　　购买油品、商品支付的现金（调油费、运费、过磅费、货款）', 'cf_buy', ''),
    ('　　支付给职工的现金（工资）', 'cf_staff', ''),
    ('　　支付的各项税费', 'cf_tax', ''),
    ('　　支付的其他与经营活动有关的现金（费用、报销、往来）', 'cf_oout', ''),
    ('　　经营活动现金流出小计', [(1, 'cf_buy'), (1, 'cf_staff'), (1, 'cf_tax'), (1, 'cf_oout')], 'b'),
    ('经营活动产生的现金流量净额', [(1, 'cf_sale'), (1, 'cf_oin'), (-1, 'cf_buy'), (-1, 'cf_staff'), (-1, 'cf_tax'), (-1, 'cf_oout')], 'b'),
    ('二、投资活动', None, 's'),
    ('　　新站项目投入', 'cf_new', ''),
    ('　　购置设备等资产', 'cf_ast', ''),
    ('投资活动产生的现金流量净额', [(-1, 'cf_new'), (-1, 'cf_ast')], 'b'),
    ('三、筹资活动', None, 's'),
    ('　　投资人投入', 'cf_iin', ''),
    ('　　投资人取回', 'cf_iout', ''),
    ('　　借款收到的现金', 'cf_lin', ''),
    ('　　归还借款支付的现金', 'cf_lout', ''),
    ('筹资活动产生的现金流量净额', [(1, 'cf_iin'), (-1, 'cf_iout'), (1, 'cf_lin'), (-1, 'cf_lout')], 'b'),
    ('四、内部转款没配上（只记了一边，要查）', 'cf_x', ''),
    ('五、现金净增加', 'cf_net', 'b'),
    ('期末现金（资金账户合计）', 'cash', 'b'),
]


def build_xl(ws, r):
    title(ws, '现金流量表（直接法，所有资金账户合计）', 'N')
    note(ws, '每一笔资金流水按收支类别的「现金流量」归类（空着按类型）：营业款、收回挂账、预付油款＝销售收到的现金；付油厂、运输、商品货款＝购买支付；'
             '发工资；税费；费用、报销、往来＝其他。新站项目单独一行（不算本站成本但钱花出去了）。内部转款（自己账户之间）不算；只记了一边的会出现在'
             '「内部转款没配上」，要去资金流水把另一边补上。期末现金＝所有资金账户（公户、私户、现金、员工代收）的余额合计。', 'N', height=56)
    ws['A3'] = '=站名&"　"&选年&"年（截至"&选月&"月）"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['项目'] + [None] * 12 + ['本年累计'], height=30)
    months_head(ws, 5, 'B')
    widths(ws, dict({'A': 52, 'N': 14}, **{CL(2 + i): 11.5 for i in range(12)}))
    ws.freeze_panes = 'B6'
    rows = {}
    for i, (label, spec, kind) in enumerate(CF):
        rr = 6 + i
        rows[label] = rr
        if kind == 's':
            section(ws, rr, label)
            continue
        fn = total if kind == 'b' else plain
        fn(ws, rr, 'A', label)
        for m in range(1, 13):
            jx = f'年初j+{m - 1}'
            if spec == 'begin':
                body = f'IF({jx}=0,账户期初合计,{md("md_cash", jx + "-1")})'
            elif spec == 'cash':
                body = md('md_cash', jx)
            else:
                body = sp_m(spec, jx)
            fn(ws, rr, CL(1 + m), month_cell(m)(body), MONEY)
        if spec == 'begin':
            fn(ws, rr, 'N', f'=IF(年初j<=0,账户期初合计,{md("md_cash", "年初j-1")})', MONEY)
        elif spec == 'cash':
            fn(ws, rr, 'N', '=' + md('md_cash', '本月j'), MONEY)
        else:
            fn(ws, rr, 'N', '=' + sp_sum(spec, '年初j', '本月j'), MONEY)
    ROWS['xl'] = rows
    last = 6 + len(CF)
    plain(ws, last + 1, 'A', '核对：期初＋净增加－期末（应为 0）').font = F_HELPER
    total(ws, last + 1, 'N', f'=ROUND(N{rows["期初现金（资金账户合计）"]}+N{rows["五、现金净增加"]}-N{rows["期末现金（资金账户合计）"]},2)', MONEY)
    ROWS['xl_chk'] = last + 1
    ws.print_area = f'A1:N{last + 1}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 资产负债表
def bs_items(J, w):
    """balance-sheet expressions at month offset J (yyyymm grid end) and 往来底稿 point w ('1' 月末 / '0' 年初)"""
    S = lambda key: md_sum(f'md_{key}', 0, J)
    dzh = f'(待到账期初+{S("dzh")})'
    pend = f'({S("pend")})'
    dt = f'(SUM({R_DT_AMT})+{S("exp_paid")}-{S("am_exp")})'
    h, o = f'h{w}', f'o{w}'
    return {
        '货币资金': f'账户期初合计+{S("cf_net")}',
        '营业款在途（待核对营业款）': f'MAX(0,{dzh})',
        '应收账款（挂账客户欠的）': wd_sum(h, CUS, 1),
        '预付账款（预付油款、货款）': wd_sum(h, SUP, 1),
        '其他应收款（员工、个人等欠的）': f'{wd_sum(h, OTH, 1)}+{wd_sum(o, O_CLS + [K["借款"]], 1)}',
        '待查款项（钱出去了、单位或类别没选对）': f'MAX(0,{pend})',
        '存货：油品（各罐）': f'罐期初金额+{S("oil_v")}',
        '存货：非油品': f'商品期初金额+{S("sp_v")}',
        '待摊费用（已付、还没摊完）': f'MAX(0,{dt})',
        '固定资产（设备，减折旧）': f'{S("ast_paid")}-{S("am_ast")}',
        '新站项目投入（不算本站成本）': S('new_paid'),
        '应付账款（欠油厂、运输、供应商的）': wd_sum(h, SUP, -1),
        '预收账款（客户预付的油款）': wd_sum(h, CUS, -1),
        '应付职工薪酬（欠的工资）': f'欠薪期初+{S("wage_acc")}-{S("wage_paid")}',
        '应交税费': f'期初应交税费+{S("t_tot")}+{S("t_cit")}-{S("tax_paid")}',
        '其他应付款（员工垫付、个人等）': f'{wd_sum(h, OTH, -1)}+{wd_sum(o, O_CLS, -1)}',
        '营业款多收（待核对）': f'MAX(0,-{dzh})',
        '待查款项（钱进来了、单位或类别没选对）': f'MAX(0,-{pend})',
        '预提费用（费用记了、钱还没付）': f'MAX(0,-{dt})',
        '短期借款': wd_sum(o, [K['借款']], -1),
        '实收资本': '实收资本',
        '投资人往来（投入为正；法人自用油、取用为负）': f'-(SUMIFS(wd_{h},wd_kind,{KIND_INV})+SUMIFS(wd_{o},wd_kind,{KIND_INV}))',
        '未分配利润': f'开账未分配+{S("net")}',
    }


R_DT_AMT = 'mdt_amt'
BS_A = ['货币资金', '营业款在途（待核对营业款）', '应收账款（挂账客户欠的）', '预付账款（预付油款、货款）', '其他应收款（员工、个人等欠的）',
        '待查款项（钱出去了、单位或类别没选对）', '存货：油品（各罐）', '存货：非油品', '待摊费用（已付、还没摊完）']
BS_A2 = ['固定资产（设备，减折旧）', '新站项目投入（不算本站成本）']
BS_L = ['应付账款（欠油厂、运输、供应商的）', '预收账款（客户预付的油款）', '应付职工薪酬（欠的工资）', '应交税费', '其他应付款（员工垫付、个人等）',
        '营业款多收（待核对）', '待查款项（钱进来了、单位或类别没选对）', '预提费用（费用记了、钱还没付）', '短期借款']
BS_E = ['实收资本', '投资人往来（投入为正；法人自用油、取用为负）', '未分配利润']


def build_bs(ws, r):
    title(ws, '资产负债表（内部管理用）', 'D')
    note(ws, '月末＝首页选的月份月底；年初＝今年 1 月 1 日（开账在今年的＝开账那天）。挂账客户的余额正数＝应收、负数＝预收；油厂、运输负数＝应付、正数＝预付；'
             '员工、个人的＝其他应收／其他应付；投资人（法人加油记账不付款、投资人借来借去）放在所有者权益。营业款在途＝加油日报算出来该收的钱（扣掉挂账）'
             '减掉资金流水到账的营业款，正常是一两天的扫码还没到账；数大了要到营收表核对。未分配利润＝开账时倒算的＋开账以来每个月的净利润。'
             '最下面核对应为 0。', 'D', height=64)
    ws['A3'] = '=站名&"　"&月份名&"末"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['项目', '月末', '年初', '说明'], height=26)
    widths(ws, {'A': 44, 'B': 15, 'C': 15, 'D': 40})
    ws.freeze_panes = 'B6'
    e1, e0 = bs_items('本月j', '1'), bs_items('年初点-开账序', '0')
    rows = {}
    rr = 6

    def line(label, kind=''):
        nonlocal rr
        fn = total if kind == 'b' else plain
        fn(ws, rr, 'A', label if kind == 'b' else '　　' + label)
        fn(ws, rr, 'B', '=' + e1[label], MONEY)
        fn(ws, rr, 'C', '=' + e0[label], MONEY)
        rows[label] = rr
        rr += 1

    def tot(label, items):
        nonlocal rr
        total(ws, rr, 'A', label)
        for cc in 'BC':
            total(ws, rr, cc, '=' + '+'.join(f'{cc}{rows[x]}' for x in items), MONEY)
        rows[label] = rr
        rr += 1

    section(ws, rr, '资产'); rr += 1
    for x in BS_A:
        line(x)
    tot('流动资产合计', BS_A)
    for x in BS_A2:
        line(x)
    tot('非流动资产合计', BS_A2)
    tot('资产总计', ['流动资产合计', '非流动资产合计'])
    rr += 1
    section(ws, rr, '负债'); rr += 1
    for x in BS_L:
        line(x)
    tot('负债合计', BS_L)
    rr += 1
    section(ws, rr, '所有者权益'); rr += 1
    for x in BS_E:
        line(x)
    plain(ws, rr, 'A', '　　　　其中：本年净利润')
    plain(ws, rr, 'B', '=' + md_sum('md_net', '年初j', '本月j'), MONEY)
    plain(ws, rr, 'C', None)
    rows['本年净利润'] = rr
    rr += 1
    tot('所有者权益合计', BS_E)
    tot('负债和所有者权益总计', ['负债合计', '所有者权益合计'])
    rr += 1
    total(ws, rr, 'A', '核对：资产－负债－所有者权益（应为 0）')
    for cc in 'BC':
        total(ws, rr, cc, f'=ROUND({cc}{rows["资产总计"]}-{cc}{rows["负债和所有者权益总计"]},2)', MONEY)
    cf_bad(ws, f'B{rr}:C{rr}', f'ABS(B{rr})>0.005')
    rows['核对'] = rr
    notes = {'货币资金': '所有资金账户（公户、私户、现金、员工代收）合计，明细看资金报表',
             '营业款在途（待核对营业款）': '营收表最下面有每天的核对',
             '存货：油品（各罐）': '明细看油罐进销存（升数×平均成本）',
             '应交税费': '开账时欠的＋计提的－交了的',
             '未分配利润': '开账倒算＋开账以来的净利润'}
    for k, v in notes.items():
        plain(ws, rows[k], 'D', v).font = F_HELPER
    ROWS['bs'] = rows
    ws.print_area = f'A1:D{rr}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 营收表
def build_ys(ws, r):
    title(ws, '营收表（本月：各油品、收款、每天核对）', 'P')
    note(ws, '首页选的月份。① 各油品：销售升数＝止码－起码－回罐；成本＝升数×这个罐当时的平均成本；每升毛利＝(净收入－成本)÷升数。'
             '② 收款：加油日报算出来该收的（扣掉挂账）跟资金流水的营业款（到账＋手续费，按营业日期）比，差额＝还没到账的、少收的。'
             '③ 每天：跟原来的每日销售记录一样一天一行，差额大的（超过基础资料设的数）标红，要查是扫码没到账、挂账没记，还是少收了；'
             '确定少收（多收）的在其他调整记「营业款短款／长款」。', 'P', height=64)
    ws['A3'] = '=站名&"　"&月份名'
    ws['A3'].font = F_SECTION
    widths(ws, dict({'A': 12}, **{CL(2 + i): 11.5 for i in range(15)}))
    ws.freeze_panes = 'B6'
    # ① 各油品
    rr = 5
    section(ws, rr, '① 各油品（本月）')
    heads(ws, rr + 1, 'A', ['油品', '油类', '销售升数', '回罐升数', '销售金额（牌价）', '优惠', '净收入', '平均单价', '成本', '毛利', '毛利率',
                            '每升毛利'], height=36)
    r0 = rr + 2
    for p in range(1, N_PR + 1):
        x = r0 + p - 1
        name = f'INDEX({r.pr("name")},{p})'
        plain(ws, x, 'A', f'={name}&""')
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'B', g(f'INDEX({r.pr("kind")},{p})&""'))
        plain(ws, x, 'C', g(f'SUMIFS(rd_qty,rd_prod,{p},rd_ym,本月)'), QTY)
        plain(ws, x, 'D', g(f'SUMIFS(rd_ret,rd_prod,{p},rd_ym,本月)'), QTY)
        plain(ws, x, 'E', g(f'SUMIFS(rd_amt,rd_prod,{p},rd_ym,本月)'), MONEY)
        plain(ws, x, 'F', g(f'SUMIFS(rd_disc,rd_prod,{p},rd_ym,本月)+SUMIFS({r.ga("disc")},{r.ga("prod_i")},{p},{r.ga("ym")},本月,{r.ga("ok")},1)'),
              MONEY)
        plain(ws, x, 'G', g(f'E{x}-F{x}'), MONEY)
        plain(ws, x, 'H', g(f'IFERROR(G{x}/C{x},0)'), '0.00')
        plain(ws, x, 'I', g(f'SUMIFS(rd_cost,rd_prod,{p},rd_ym,本月)'), MONEY)
        plain(ws, x, 'J', g(f'G{x}-I{x}'), MONEY)
        plain(ws, x, 'K', g(f'IFERROR(J{x}/G{x},0)'), PCT)
        plain(ws, x, 'L', g(f'IFERROR(J{x}/C{x},0)'), '0.000')
    x = r0 + N_PR
    plain(ws, x, 'A', '非油品')
    plain(ws, x, 'B', '商品')
    plain(ws, x, 'C', '=SUMIFS(ss_qty,ss_ym,本月,ss_t,2)', QTY)
    plain(ws, x, 'D', None)
    plain(ws, x, 'E', '=SUMIFS(sd_amt,sd_ym,本月,sd_t,2)', MONEY)
    plain(ws, x, 'F', f'=SUMIFS({r.ga("disc")},{r.ga("goods_i")},">0",{r.ga("ym")},本月,{r.ga("ok")},1)', MONEY)
    plain(ws, x, 'G', f'=E{x}-F{x}', MONEY)
    plain(ws, x, 'H', None)
    plain(ws, x, 'I', '=SUMIFS(ss_cost,ss_ym,本月,ss_t,2)', MONEY)
    plain(ws, x, 'J', f'=G{x}-I{x}', MONEY)
    plain(ws, x, 'K', f'=IFERROR(J{x}/G{x},0)', PCT)
    plain(ws, x, 'L', None)
    xt = x + 1
    total(ws, xt, 'A', '合计')
    total(ws, xt, 'B', None)
    for cc in 'CDEFGIJ':
        total(ws, xt, cc, f'=SUM({cc}{r0}:{cc}{x})', MONEY if cc not in 'CD' else QTY)
    total(ws, xt, 'H', None)
    total(ws, xt, 'K', f'=IFERROR(J{xt}/G{xt},0)', PCT)
    total(ws, xt, 'L', None)
    plain(ws, xt + 1, 'A', '（没写进油品表的优惠：挂账登记里油品／商品空着的那些优惠在这个合计里没有，看下面收款的「优惠」）').font = F_HELPER
    ROWS['ys_prod'] = (r0, xt)
    # ② 收款（本月）
    rr = xt + 3
    section(ws, rr, '② 收款（本月）')
    # 营业款类别（收支类别里类型＝营业款的，前 4 个）
    hb = 'R'
    helper(ws, rr, hb, '营业款类别')
    lb_cnt = f'cx_lb'
    for k in range(1, 5):
        helper(ws, rr + k, hb, f'=IFERROR(INDEX({r.lb("name")},MATCH({k},{lb_cnt},0))&"","")')
        nm(f'营业款{k}', f"'{YS}'!${hb}${rr + k}")
    ws.column_dimensions[hb].hidden = True
    heads(ws, rr + 1, 'A', ['', '项目', '本月', '说明'], height=24)
    ws.merge_cells(start_row=rr + 1, start_column=4, end_row=rr + 1, end_column=8)
    items = [
        ('油品销售金额（牌价）', '=SUMIFS(rd_amt,rd_ym,本月)', '加油日报的销售金额'),
        ('非油品销售', '=SUMIFS(sd_amt,sd_ym,本月,sd_t,2)', '商品进出的销售'),
        ('减：当场优惠', '=SUMIFS(rd_disc,rd_ym,本月)', '加油日报的优惠金额'),
        ('减：挂账（原价金额）', f'=SUMIFS({r.ga("amt")},{r.ga("ym")},本月,{r.ga("ok")},1)', '挂账登记的金额（挂账客户、法人自用、本站自用）'),
        ('应收现款', None, '＝上面四行'),
    ]
    for k in range(1, 5):
        items.append((f'=IF(营业款{k}="","（营业款类别 {k}）",营业款{k})',
                      f'=IF(营业款{k}="",0,SUMIFS({r.zj("inc")},{r.zj("cat")},营业款{k},{r.zj("bday")},">="&月初,{r.zj("bday")},"<="&月末,'
                      f'{r.zj("ok")},1)-SUMIFS({r.zj("out")},{r.zj("cat")},营业款{k},{r.zj("bday")},">="&月初,{r.zj("bday")},"<="&月末,{r.zj("ok")},1)'
                      f'+SUMIFS({r.zj("fee")},{r.zj("cat")},营业款{k},{r.zj("bday")},">="&月初,{r.zj("bday")},"<="&月末,{r.zj("ok")},1))',
                      '资金流水这个营业款类别（到账＋手续费，按营业日期）'))
    items.append(('其他营业款类别', None, '营业款类别超过 4 个的合在这里'))
    items.append(('收到的营业款合计', None, '按营业日期算的'))
    items.append(('　其中：手续费', f'=SUMIFS({r.zj("fee")},{r.zj("type")},"营业款",{r.zj("bday")},">="&月初,{r.zj("bday")},"<="&月末,{r.zj("ok")},1)',
                  '扫码、刷卡扣的手续费（利润表财务费用）'))
    items.append(('本月差额（应收现款－收到）', None, '正数＝还没到账或少收了，负数＝多收了（或者是上个月的营业款）'))
    items.append(('营业款长短款登记（短款－长款）', f'=SUMIFS({r.tz("amt")},{r.tz("t_i")},1,{r.tz("ym")},本月,{r.tz("ok")},1)'
                                       f'-SUMIFS({r.tz("amt")},{r.tz("t_i")},2,{r.tz("ym")},本月,{r.tz("ok")},1)', '其他调整里记的'))
    rws = {}
    for i, (label, f, expl) in enumerate(items):
        x = rr + 2 + i
        plain(ws, x, 'B', label)
        if f:
            plain(ws, x, 'C', f, MONEY)
        plain(ws, x, 'D', expl).font = F_HELPER
        rws[i] = x
    # fill the computed ones
    ia = {lab: rws[i] for i, (lab, _, _) in enumerate(items) if not lab.startswith('=')}
    c = lambda lab: f'C{ia[lab]}'
    ws[f'C{ia["应收现款"]}'] = f'={c("油品销售金额（牌价）")}+{c("非油品销售")}-{c("减：当场优惠")}-{c("减：挂账（原价金额）")}'
    ch = [rws[5 + k] for k in range(4)]
    allyyk = (f'SUMIFS({r.zj("inc")},{r.zj("type")},"营业款",{r.zj("bday")},">="&月初,{r.zj("bday")},"<="&月末,{r.zj("ok")},1)'
              f'-SUMIFS({r.zj("out")},{r.zj("type")},"营业款",{r.zj("bday")},">="&月初,{r.zj("bday")},"<="&月末,{r.zj("ok")},1)'
              f'+SUMIFS({r.zj("fee")},{r.zj("type")},"营业款",{r.zj("bday")},">="&月初,{r.zj("bday")},"<="&月末,{r.zj("ok")},1)')
    ws[f'C{ia["其他营业款类别"]}'] = f'={allyyk}-' + '-'.join(f'C{x}' for x in ch)
    ws[f'C{ia["收到的营业款合计"]}'] = '=' + allyyk
    ws[f'C{ia["本月差额（应收现款－收到）"]}'] = f'={c("应收现款")}-{c("收到的营业款合计")}'
    for lab in ('应收现款', '收到的营业款合计', '本月差额（应收现款－收到）', '其他营业款类别'):
        ws[f'C{ia[lab]}'].number_format = MONEY
        if lab != '其他营业款类别':
            ws[f'B{ia[lab]}'].font = F_TOTAL
    ROWS['ys_cash'] = ia
    # ③ 每天
    rr = rr + 2 + len(items) + 1
    section(ws, rr, '③ 每天（按营业日期）')
    hdr = ['日期', '汽油升数', '汽油金额', '柴油升数', '柴油金额', '回罐金额', '当场优惠', '非油品', '挂账', '应收现款',
           '=IF(营业款1="","类别 1",营业款1)', '=IF(营业款2="","类别 2",营业款2)', '=IF(营业款3="","类别 3",营业款3)', '其他营业款', '差额', '累计差额']
    heads(ws, rr + 1, 'A', hdr, height=36)
    d0 = rr + 2
    zjd = lambda col_, cat, d: (f'SUMIFS({r.zj(col_)},{r.zj("cat")},{cat},{r.zj("bday")},{d},{r.zj("ok")},1)')
    for dd in range(1, 32):
        x = d0 + dd - 1
        dte = f'A{x}'
        plain(ws, x, 'A', f'=IF({dd}>DAY(月末),"",DATE(选年,选月,{dd}))', 'm-d')
        g = lambda body: f'=IF({dte}="","",{body})'
        plain(ws, x, 'B', g(f'SUMIFS(rd_qty,rd_date,{dte},rd_kind,1)'), QTY)
        plain(ws, x, 'C', g(f'SUMIFS(rd_amt,rd_date,{dte},rd_kind,1)'), MONEY)
        plain(ws, x, 'D', g(f'SUMIFS(rd_qty,rd_date,{dte},rd_kind,2)'), QTY)
        plain(ws, x, 'E', g(f'SUMIFS(rd_amt,rd_date,{dte},rd_kind,2)'), MONEY)
        plain(ws, x, 'F', g(f'SUMIFS(rd_retamt,rd_date,{dte})'), MONEY)
        plain(ws, x, 'G', g(f'SUMIFS(rd_disc,rd_date,{dte})'), MONEY)
        plain(ws, x, 'H', g(f'SUMIFS(sd_amt,sd_date,{dte},sd_t,2)'), MONEY)
        plain(ws, x, 'I', g(f'SUMIFS({r.ga("amt")},{r.ga("date")},{dte},{r.ga("ok")},1)'), MONEY)
        plain(ws, x, 'J', g(f'C{x}+E{x}-G{x}+H{x}-I{x}'), MONEY)
        for k, cc in enumerate('KLM'):
            cat = f'营业款{k + 1}'
            plain(ws, x, cc, g(f'IF({cat}="",0,{zjd("inc", cat, dte)}-{zjd("out", cat, dte)}+{zjd("fee", cat, dte)})'), MONEY)
        tot_d = (f'SUMIFS({r.zj("inc")},{r.zj("type")},"营业款",{r.zj("bday")},{dte},{r.zj("ok")},1)'
                 f'-SUMIFS({r.zj("out")},{r.zj("type")},"营业款",{r.zj("bday")},{dte},{r.zj("ok")},1)'
                 f'+SUMIFS({r.zj("fee")},{r.zj("type")},"营业款",{r.zj("bday")},{dte},{r.zj("ok")},1)')
        plain(ws, x, 'N', g(f'{tot_d}-K{x}-L{x}-M{x}'), MONEY)
        plain(ws, x, 'O', g(f'J{x}-K{x}-L{x}-M{x}-N{x}'), MONEY)
        plain(ws, x, 'P', g(f'O{x}' if dd == 1 else f'N(P{x - 1})+O{x}'), MONEY)
    xt = d0 + 31
    total(ws, xt, 'A', '合计')
    for cc in 'BCDEFGHIJKLMNO':
        total(ws, xt, cc, f'=SUM({cc}{d0}:{cc}{xt - 1})', QTY if cc in 'BD' else MONEY)
    total(ws, xt, 'P', None)
    cf_bad(ws, f'O{d0}:O{xt - 1}', f'AND(ISNUMBER(O{d0}),ABS(O{d0})>差额提示)')
    ROWS['ys_day'] = (d0, xt)
    ws.print_area = f'A1:P{xt}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 首页
ENTRY_TIPS = [(RB, RBc['tip'], RB1), (GA, GAc['tip'], GA1), (JH, JHc['tip'], JH1), (PD, PDc['tip'], PD1), (SPJ, SPJc['tip'], SPJ1),
              (ZJ, ZJc['tip'], ZJ1), (FY, FYc['tip'], FY1), (TZ, TZc['tip'], TZ1), (SB, SBc['tip'], SB1),
              (WL, WLc['tip'], WL1), (LB, LBc['tip'], LB1), (SPZ, SPZc['tip'], SPZ1)]


def build_home(ws, r):
    title(ws, '=站名&" · 经营看板"', 'H', height=30)
    note(ws, '黄格选年份、月份，所有报表跟着变。先看本月、本年的关键数，再看钱、挂账、油罐；最下面「要处理的问题」有红字就去对应的录入表改。'
             '点表名可以跳过去。两本要放同一个文件夹，先打开录入本，再打开这本、点「更新链接」。', 'H', height=44)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(N({r.cell(JC, HELPc, 6)})>0,IF(ISNUMBER({r.setting("open")}),'
                       f'"✔ 录入本已连上","✘ 录入本基础资料的开账日期没填"),{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:F3')
    plain(ws, 4, 'A', '年份').font = F_TOTAL
    plain(ws, 4, 'C', '月份').font = F_TOTAL
    plain(ws, 4, 'E', '="开账："&TEXT(开账日,"yyyy-mm-dd")&"　税金口径："&IF(估算口径=1,"估算","实缴")').font = F_SECTION
    widths(ws, {'A': 30, 'B': 14, 'C': 14, 'D': 14, 'E': 30, 'F': 14, 'G': 14, 'H': 16})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 关键数')
    heads(ws, rr + 1, 'A', ['项目', '本月', '上月', '本年累计'])
    key = [('汽油销量（升）', 'g_qty', QTY), ('柴油销量（升）', 'd_qty', QTY), ('营业收入', 'rev', MONEY), ('营业成本', 'cogs', MONEY),
           ('毛利', 'gp', MONEY), ('毛利率', ('gp', 'rev'), PCT), ('油品每升毛利（元/升）', ('fuel_gp', 'fuel_qty'), '0.000'),
           ('税金及附加', 't_tot', MONEY), ('期间费用', 'exp_tot', MONEY), ('净利润', 'net', MONEY)]
    for i, (label, spec, fm) in enumerate(key):
        x = rr + 2 + i
        plain(ws, x, 'A', label)
        for cc, j in (('B', '本月j'), ('C', '本月j-1')):
            if isinstance(spec, tuple):
                a, b = _ratio_parts(*spec)
                plain(ws, x, cc, f'=IFERROR(({sp_m(a, j)})/({sp_m(b, j)}),0)', fm)
            else:
                plain(ws, x, cc, '=' + sp_m(spec, j), fm)
        if isinstance(spec, tuple):
            a, b = _ratio_parts(*spec)
            plain(ws, x, 'D', f'=IFERROR(({sp_sum(a, "年初j", "本月j")})/({sp_sum(b, "年初j", "本月j")}),0)', fm)
        else:
            plain(ws, x, 'D', '=' + sp_sum(spec, '年初j', '本月j'), fm)
    ROWS['home_key'] = rr + 2
    bs = ROWS['bs']
    section(ws, rr, '② 月底的钱和欠款', 'E')
    heads(ws, rr + 1, 'E', ['项目', '月底'])
    right = [('资金余额（所有账户）', '货币资金'), ('挂账客户欠我们（应收账款）', '应收账款（挂账客户欠的）'),
             ('我们欠油厂、运输（应付账款）', '应付账款（欠油厂、运输、供应商的）'), ('营业款在途（待核对）', '营业款在途（待核对营业款）'),
             ('油品库存金额', '存货：油品（各罐）'), ('欠的工资', '应付职工薪酬（欠的工资）'), ('应交税费', '应交税费'),
             ('投资人往来（法人自用油为负）', '投资人往来（投入为正；法人自用油、取用为负）'), ('资产负债表核对（应为 0）', '核对')]
    for i, (label, line) in enumerate(right):
        x = rr + 2 + i
        plain(ws, x, 'E', label)
        plain(ws, x, 'F', f"='{BSH}'!B{bs[line]}", MONEY)
    rr = rr + 2 + max(len(key), len(right)) + 1
    # ③ 油罐
    section(ws, rr, '③ 油罐（月底账面）')
    heads(ws, rr + 1, 'A', ['油罐', '账面升数', '平均成本（元/升）', '金额', '最近一次量油', '实测升数', '安全库存', '提示'])
    ROWS['home_tank'] = rr + 2
    for t in range(1, N_TK + 1):
        x = rr + 1 + t
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'A', f'=INDEX({r.tk("name")},{t})&""')
        q = (f'INDEX(jt_q0,{t})+SUMIFS(jd_lit,jd_tank,{t},jd_ym,"<="&本月)-SUMIFS(rd_qty,rd_tank,{t},rd_ym,"<="&本月)'
             f'+SUMIFS(pdd_adj,pdd_tank,{t},pdd_ym,"<="&本月)')
        v = (f'INDEX(jt_v0,{t})+SUMIFS(jd_share,jd_ym,"<="&本月,jd_tank,{t})-SUMIFS(rd_cost,rd_tank,{t},rd_ym,"<="&本月)'
             f'+SUMIFS(pdd_adjval,pdd_tank,{t},pdd_ym,"<="&本月)')
        plain(ws, x, 'B', g(q), QTY)
        plain(ws, x, 'D', g(v), MONEY)
        plain(ws, x, 'C', g(f'IFERROR(D{x}/B{x},0)'), '0.0000')
        lk = f'_xlfn.MAXIFS(pdd_key,pdd_tank,{t},pdd_date,"<="&月末)'
        plain(ws, x, 'E', g(f'IF({lk}=0,"",INDEX(pdd_date,MATCH({lk},pdd_key,0)))'), DATE)
        plain(ws, x, 'F', g(f'IF({lk}=0,"",INDEX(pdd_qty,MATCH({lk},pdd_key,0)))'), QTY)
        plain(ws, x, 'G', g(f'N(INDEX({r.tk("safe")},{t}))'), QTY)
        plain(ws, x, 'H', g(f'IF(AND(G{x}>0,B{x}<G{x}),"低于安全库存，该进油了",IF(B{x}<0,"账面是负数：进油或开账升数漏记",""))'))
        cf_bad(ws, f'H{x}', f'H{x}<>""')
    rr = rr + 2 + N_TK + 1
    # ④ 要处理的问题
    section(ws, rr, '④ 要处理的问题（录入表里红字提示的行数；橙色「注意」的不算）')
    heads(ws, rr + 1, 'A', ['录入表', '红字行数', '橙色注意', ''])
    ROWS['home_tips'] = rr + 2
    for i, (sh, cl, r1) in enumerate(ENTRY_TIPS):
        x = rr + 2 + i
        rng = r.c(sh, cl, R0, r1)
        c_ = plain(ws, x, 'A', f'=HYPERLINK("[{ENTRY_FILE}]\'{sh}\'!A1","{sh}")' if r.ext else sh)
        if r.ext:
            c_.font = F_LINK
        plain(ws, x, 'B', f'=SUMPRODUCT((LEN({rng})>0)*(LEFT({rng},2)<>"注意")*(LEFT({rng},1)<>"（"))', INT)
        plain(ws, x, 'C', f'=SUMPRODUCT((LEFT({rng},2)="注意")*1)', INT)
        cf_bad(ws, f'B{x}', f'B{x}>0')
    x = rr + 2 + len(ENTRY_TIPS)
    plain(ws, x, 'A', '资产负债表核对')
    plain(ws, x, 'B', f"=IF(ABS('{BSH}'!B{bs['核对']})>0.005,\"不平：\"&TEXT('{BSH}'!B{bs['核对']},\"0.00\"),\"平\")")
    cf_bad(ws, f'B{x}', f'B{x}<>"平"')
    plain(ws, x + 1, 'A', '内部转款没配上（本年）')
    plain(ws, x + 1, 'B', '=' + md_sum('md_cf_x', '年初j', '本月j'), MONEY)
    cf_bad(ws, f'B{x + 1}', f'ABS(B{x + 1})>0.005')
    plain(ws, x + 2, 'A', '待查款项（月底）')
    plain(ws, x + 2, 'B', f"='{BSH}'!B{bs['待查款项（钱出去了、单位或类别没选对）']}-'{BSH}'!B{bs['待查款项（钱进来了、单位或类别没选对）']}",
          MONEY)
    cf_bad(ws, f'B{x + 2}', f'ABS(B{x + 2})>0.005')
    rr = x + 4
    # ⑤ 报表目录
    section(ws, rr, '⑤ 报表目录（点名字跳过去）')
    for i, n in enumerate(VISIBLE[1:]):
        x = rr + 1 + i // 4
        cc = 'ACEG'[i % 4]
        c_ = plain(ws, x, cc, f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    ws.print_area = f'A1:H{rr + 1 + len(VISIBLE) // 4}'
