"""A097 report book, the statements: 首页, 利润表, 资产负债表, 现金流量表, 公司汇总."""
from base97 import *
from ledger97 import yd_row, YD_H, YD_R0, YDL, BDL, bd_col, bdn

B = 3
YDS = f"'{YD}'!"


def yd_pick(line, colidx):
    """value of `line` for the chosen company (or 合计) in 月度底稿, colidx 1 = 年前, 2..13 = month 1..12, 14 = 本年"""
    return f'INDEX({YDS}$B${YD_R0}:$O${YD_R0 + (N_CO + 1) * YD_H},(选块-1)*{YD_H}+{YDL[line] + 1},{colidx})'


def bd_pick(t, line):
    return f'INDEX({bdn(t, line)},选块)'


def sheet_head(ws, text, last, sub=None):
    ws.merge_cells(f'A1:{last}1')
    c = ws['A1']
    c.value = f'=帐套名称3&IF(帐套名称3="",""," · ")&"{text}"'
    c.font, c.fill, c.alignment = F_TITLE, FILL_TITLE, A_VC
    ws.row_dimensions[1].height = 26
    ws.merge_cells(f'A2:{last}2')
    c = ws['A2']
    c.value = sub or '=选公司名&"　·　"&选年&"年"&选月&"月（在【首页】选年、月、公司）"'
    c.font = F_NOTE
    c.fill = FILL_NOTE
    c.alignment = A_VC
    ws.row_dimensions[2].height = 20


# ===================================================================== 首页
def build_home(ws, ctx):
    ws.sheet_properties.tabColor = TAB_NAVY
    widths(ws, {'A': 16, 'B': 14, 'C': 12, 'D': 14, 'E': 10, 'F': 16, 'G': 40, 'H': 14})
    ws.merge_cells('A1:H1')
    c = ws['A1']
    c.value = '=帐套名称3&IF(帐套名称3="",""," · ")&"经营报表（建筑业多公司）"'
    c.font, c.fill, c.alignment = F_TITLE, FILL_TITLE, A_VC
    ws.row_dimensions[1].height = 28
    note(ws, '三本放在同一个资料夹：A097-1_资金台帐、A097-2_工程合同、A097-3_报表本（这一本）。打开时选「更新链接」才读到最新的数。'
             '下面选年、月、公司：年月空着＝最后一笔记录的月份，公司空着＝全部公司合计。', 'H', height=40)
    plain(ws, 4, 'A', '年份')
    inp(ws, 4, 'B', None, INTF)
    plain(ws, 4, 'C', '月份')
    inp(ws, 4, 'D', None, INTF)
    plain(ws, 4, 'E', '公司')
    inp(ws, 4, 'F')
    dv(ws, '=L3_公司', 'F4')
    ws['G4'] = '=" 正在看："&选年&"年"&选月&"月 · "&选公司名'
    ws['G4'].font = F_WARN
    section(ws, 6, '① 这个月、今年（选的公司）', 1)
    for col_, t in [('A', '项目'), ('B', '本月'), ('C', ''), ('D', '本年累计')]:
        head(ws, 7, col_, t)
    rows = [('营业收入', '营业收入'), ('营业成本', '营业成本合计'), ('毛利', '毛利'), ('净利润', '净利润')]
    for i, (label, line) in enumerate(rows):
        r = 8 + i
        plain(ws, r, 'A', label)
        auto(ws, r, 'B', f'={yd_pick(line, "1+选月")}', MONEYF)
        auto(ws, r, 'D', f'={yd_pick(line, 14)}', MONEYF)
    section(ws, 13, '② 月末余额（选的公司）', 1)
    for i, (label, line) in enumerate([('货币资金', '货币资金'), ('应收账款', '应收账款'), ('预收账款', '预收账款'),
                                         ('应付账款', '应付账款'), ('资产合计', '资产合计'), ('资产负债表核对（0 才对）', '核对')]):
        r = 14 + i
        plain(ws, r, 'A', label)
        auto(ws, r, 'B', f'={bd_pick("2", line)}', MONEYF)
    cf_bad(ws, 'B19', 'ABS($B$19)>0.005')
    section(ws, 21, '③ 要处理的问题（红字行数、待查的钱；0 才对）', 1)
    fund_code = ctx.rng(FJ, FJh['code'], FJ0, FJ1)
    probs = [
        ('资金台帐红字行', f'=COUNTIFS({fund_code},">=1",{fund_code},"<200")', CNT),
        ('待查的钱（全部公司）', f'=INDEX({bdn("2", "待查")},{N_CO + 1})', MONEYF),
        ('内部转账没对平（全部公司）', f'=INDEX({bdn("2", "内部转账未达")},{N_CO + 1})', MONEYF),
        ('公司间往来没对平（全部公司：应收－应付）', f'=INDEX({bdn("2", "内部往来（应收）")},{N_CO + 1})-INDEX({bdn("2", "内部往来（应付）")},{N_CO + 1})', MONEYF),
        ('资产负债表核对（每家公司的绝对值加起来）', f'=SUMPRODUCT(ABS({bdn("2", "核对")}))-ABS(INDEX({bdn("2", "核对")},{N_CO + 1}))', MONEYF),
        ('账户设置红字', f'=SUMPRODUCT((LEN({ctx.rng(FS, ACCc["tip"], ACC0, ACC1)})>0)*(LEFT({ctx.rng(FS, ACCc["tip"], ACC0, ACC1)},2)<>"注意"))', CNT),
    ]
    con = [('合同台账红字', HT, HTc['code'], HT0, HT1), ('产值确认红字', CZ, CZc['code'], CZ0, CZ1),
           ('成本登记红字', CB, CBc['code'], CB0, CB1), ('往来调整红字', TZ, TZc['code'], TZ0, TZ1)]
    for label, sheet, col_, a, b in con:
        rng_ = ctx.rng(sheet, col_, a, b)
        probs.append((label, f'=COUNTIFS({rng_},">=1",{rng_},"<200")', CNT))
    probs.append(('销项发票红字', f'=SUM({ctx.rng(XX, FPc["err"], XX0, XX1)})', CNT))
    probs.append(('进项发票红字', f'=SUM({ctx.rng(JX, FPc["err"], JX0, JX1)})', CNT))
    for i, (label, f, fmt) in enumerate(probs):
        r = 22 + i
        plain(ws, r, 'A', label)
        ws.merge_cells(f'A{r}:C{r}')
        auto(ws, r, 'D', f, fmt)
        cf_bad(ws, f'D{r}', f'ABS($D${r})>0.005')
    r = 22 + len(probs) + 1
    section(ws, r, '④ 各张表', 1)
    links = [(PL, '利润表：本月、本年、1～12 月'), (BS, '资产负债表：月末、年初'), (CFS, '现金流量表'), (COS, '公司汇总：每家公司一栏'),
             (GCL, '工程利润：每个项目'), (XMM, '项目明细：选一个项目'), (ARP, '应收账款：每个合同'), (APP, '应付账款：每个供应商'),
             (WLR, '往来余额：其他往来'), (ZJH, '资金汇总：每个账户'), (TAXC, '税费计算：销项、进项、增值税、附加、印花、所得税'),
             (TAXA, '税负分析：每家公司、每个项目'), (FPH, '发票汇总'), (RG, '使用说明')]
    for i, (sheet, text) in enumerate(links):
        link(ws, r + 1 + i, 'A', sheet, sheet)
        plain(ws, r + 1 + i, 'B', text)
        ws.merge_cells(f'B{r + 1 + i}:G{r + 1 + i}')
    ws.freeze_panes = 'A5'


# ===================================================================== 利润表
PL_ROWS = ([('一、营业收入', '营业收入', 1), ('减：营业成本', '营业成本合计', 1)] +
           [(f'　　其中：{k}' if i == 0 else f'　　　　　{k}', f'营业成本-{k}', 0) for i, k in enumerate(COST_CLASSES)] +
           [('二、毛利', '毛利', 1), ('　　毛利率', None, 0), ('减：税金及附加', '税金及附加', 0), ('　　销售费用', '销售费用', 0),
            ('　　管理费用', 'MGT', 0), ('　　　其中：职工薪酬', '管理费用-职工薪酬', 0), ('　　　　　　其他', '管理费用-其他', 0),
            ('　　财务费用', '财务费用', 0), ('三、营业利润', '营业利润', 1), ('加：营业外收入', '营业外收入', 0),
            ('减：营业外支出', '营业外支出', 0), ('四、利润总额', '利润总额', 1), ('减：所得税费用', '所得税费用', 0),
            ('五、净利润', '净利润', 1)])


def build_pl(ws, ctx):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = 'O'
    sheet_head(ws, '利润表', last)
    ws['A3'] = '=IF(税金口径3=2,"税金口径＝估算（按发票算的增值税、附加、印花、所得税）","税金口径＝实缴（资金台帐交的税）")&"；收入、成本含税（内帐口径）"'
    ws['A3'].font = F_NOTE
    head(ws, 4, 'A', '项目')
    head(ws, 4, 'B', '本月')
    head(ws, 4, 'C', '本年累计')
    for j in range(1, 13):
        head(ws, 4, CL(3 + j), f'{j}月')
    ws.row_dimensions[4].height = 22
    widths(ws, {'A': 24, 'B': 15, 'C': 16, **{CL(3 + j): 13 for j in range(1, 13)}})
    for i, (label, line, bold) in enumerate(PL_ROWS):
        r = 5 + i
        (total if bold else plain)(ws, r, 'A', label)
        for k in range(14):
            col_ = CL(2 + k)
            colidx = '1+选月' if k == 0 else (14 if k == 1 else 1 + (k - 1))
            if line is None:
                rev = f'{col_}5'
                gp = f'{col_}{5 + [x[1] for x in PL_ROWS].index("毛利")}'
                f = f'=IF({rev}=0,"",{gp}/{rev})'
                fmt = PCTF
            elif line == 'MGT':
                f = f'={yd_pick("管理费用-职工薪酬", colidx)}+{yd_pick("管理费用-其他", colidx)}'
                fmt = MONEYF
            else:
                f = f'={yd_pick(line, colidx)}'
                fmt = MONEYF
            (total if bold else auto)(ws, r, col_, f, fmt)
    ws.freeze_panes = 'B5'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:$O${4 + len(PL_ROWS)}"


# ===================================================================== 资产负债表
BS_ROWS = [('资产', None), ('货币资金', '货币资金'), ('应收票据及应收款项融资', '应收票据及应收款项融资'), ('应收账款', '应收账款'),
           ('预付账款', '预付账款'), ('其他应收款（含待查）', '其他应收款'), ('内部往来（应收）', '内部往来（应收）'),
           ('内部转账未达', '内部转账未达'), ('固定资产', '固定资产'), ('其他资产', '其他资产'), ('资产合计', '资产合计'),
           ('负债', None), ('短期借款', '短期借款'), ('长期借款', '长期借款'), ('应付票据', '应付票据'), ('应付账款', '应付账款'),
           ('预收账款', '预收账款'), ('其他应付款（含待查、个人卡透支）', '其他应付款'), ('内部往来（应付）', '内部往来（应付）'),
           ('应交税费', '应交税费'), ('其他负债', '其他负债'), ('负债合计', '负债合计'),
           ('所有者权益', None), ('实收资本', '实收资本'), ('未分配利润', '未分配利润'), ('所有者权益合计', '所有者权益合计'),
           ('负债和所有者权益合计', '负债和所有者权益合计'), ('核对（资产－负债和所有者权益，0 才对）', '核对')]
BS_BOLD = {'资产合计', '负债合计', '所有者权益合计', '负债和所有者权益合计', '核对'}


def build_bs(ws, ctx):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_head(ws, '资产负债表', 'C')
    head(ws, 4, 'A', '项目')
    head(ws, 4, 'B', '=选年&"年"&选月&"月末"')
    head(ws, 4, 'C', '=IF(年初序=0,"开账日","年初")')
    widths(ws, {'A': 34, 'B': 17, 'C': 17})
    for i, (label, line) in enumerate(BS_ROWS):
        r = 5 + i
        if line is None:
            section(ws, r, label, 1)
            continue
        bold = line in BS_BOLD
        (total if bold else plain)(ws, r, 'A', label)
        (total if bold else auto)(ws, r, 'B', f'={bd_pick("2", line)}', MONEYF)
        (total if bold else auto)(ws, r, 'C', f'={bd_pick("0", line)}', MONEYF)
    rr = 5 + len(BS_ROWS) - 1
    cf_bad(ws, f'B{rr}:C{rr}', f'ABS(B{rr})>0.005')
    ws.cell(rr + 2, 1, '其他应收／其他应付按每个往来单位分正负；内部往来＝跟我们别的公司的往来（合计时两边都记了就抵掉）；'
                       '内部转账未达＝自己账户之间转账只记了一边。').font = F_NOTE
    ws.freeze_panes = 'B5'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:$C${rr}"


# ===================================================================== 现金流量表
CF_GROUPS = [('一、经营活动', [1, 2, 3, 4, 5, 6]), ('二、投资活动', [7, 8]), ('三、筹资活动', [9, 10, 11, 12]),
             ('四、集团内公司往来', [13, 14]), ('五、其他', [15, 16])]


def build_cfs(ws, ctx):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_head(ws, '现金流量表', 'O')
    ws['A3'] = '只算资金（银行存款、现金、其他货币资金、个人卡）；票据、保理不算。正数＝流入，负数＝流出。'
    ws['A3'].font = F_NOTE
    head(ws, 4, 'A', '项目')
    head(ws, 4, 'B', '本月')
    head(ws, 4, 'C', '本年累计')
    for j in range(1, 13):
        head(ws, 4, CL(3 + j), f'{j}月')
    widths(ws, {'A': 34, 'B': 15, 'C': 16, **{CL(3 + j): 13 for j in range(1, 13)}})
    r = 5
    sub_rows = []
    for gname, items in CF_GROUPS:
        section(ws, r, gname, 1)
        r += 1
        first = r
        for k in items:
            plain(ws, r, 'A', '　' + CF_ITEMS[k - 1])
            for kk in range(14):
                col_ = CL(2 + kk)
                colidx = '1+选月' if kk == 0 else (14 if kk == 1 else kk)
                auto(ws, r, col_, f'={yd_pick("现金-" + CF_ITEMS[k - 1], colidx)}', MONEYF)
            r += 1
        total(ws, r, 'A', f'　{gname[2:]}现金净额')
        for kk in range(14):
            col_ = CL(2 + kk)
            total(ws, r, col_, f'=SUM({col_}{first}:{col_}{r - 1})', MONEYF)
        sub_rows.append(r)
        r += 2
    total(ws, r, 'A', '六、现金净增加额')
    for kk in range(14):
        col_ = CL(2 + kk)
        total(ws, r, col_, '=' + '+'.join(f'{col_}{x}' for x in sub_rows), MONEYF)
    net = r
    cash = lambda t: f'INDEX(资负{t}_现金,选块)'
    plain(ws, r + 1, 'A', '期初资金')
    auto(ws, r + 1, 'B', f'={cash("1")}', MONEYF)
    auto(ws, r + 1, 'C', f'={cash("0")}', MONEYF)
    plain(ws, r + 2, 'A', '期末资金')
    auto(ws, r + 2, 'B', f'={cash("2")}', MONEYF)
    auto(ws, r + 2, 'C', f'={cash("2")}', MONEYF)
    total(ws, r + 3, 'A', '核对（期初＋净增加－期末，0 才对）')
    total(ws, r + 3, 'B', f'=ROUND(B{r + 1}+B{net}-B{r + 2},2)', MONEYF)
    total(ws, r + 3, 'C', f'=ROUND(C{r + 1}+C{net}-C{r + 2},2)', MONEYF)
    cf_bad(ws, f'B{r + 3}:C{r + 3}', f'ABS(B{r + 3})>0.005')
    ws.freeze_panes = 'B5'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:$O${r + 3}"


def build_cash_names(ws_bd):
    """资金 (cash in the cash-flow sense: account types 1..4, signed) per company at 上月末 / 年初 / 月末 (row below 资产负债底稿)"""
    r0 = D0 + 40
    for i, (t, acc) in enumerate((('2', '账_me'), ('1', '账_pm'), ('0', '账_y0'))):
        r = r0 + i
        ws_bd.cell(r, 1, f'现金{t}')
        for c in range(1, N_CO + 2):
            col_ = CL(1 + c)
            if c > N_CO:
                f = f'=SUM(B{r}:{CL(N_CO + 1)}{r})'
            else:
                f = f'=SUMIFS({acc},账_ci,{c},账_tc,"<=4")'
            ws_bd[f'{col_}{r}'] = f
            ws_bd[f'{col_}{r}'].number_format = MONEYF
        nm(f'资负{t}_现金', f"'{ws_bd.title}'!$B${r}:${CL(N_CO + 2)}${r}", B)


# ===================================================================== 公司汇总
def build_cos(ws, ctx):
    ws.sheet_properties.tabColor = TAB_BLUE
    cols = [('公司', None), ('本月收入', ('yd', '营业收入', '1+选月')), ('本年收入', ('yd', '营业收入', 14)), ('本年毛利', ('yd', '毛利', 14)),
            ('本年净利润', ('yd', '净利润', 14)), ('月末货币资金', ('bd', '货币资金')), ('应收账款', ('bd', '应收账款')),
            ('预收账款', ('bd', '预收账款')), ('应付账款', ('bd', '应付账款')), ('资产合计', ('bd', '资产合计')),
            ('负债合计', ('bd', '负债合计')), ('所有者权益', ('bd', '所有者权益合计')), ('核对', ('bd', '核对'))]
    last = CL(len(cols))
    sheet_head(ws, '公司汇总（每家公司一行，最下面合计）', last, sub='=选年&"年"&选月&"月（在【首页】选年、月）"')
    for j, (h, _) in enumerate(cols):
        head(ws, 4, CL(1 + j), h)
    widths(ws, {'A': 14, **{CL(2 + j): 15 for j in range(len(cols) - 1)}})
    for c in range(1, N_CO + 2):
        r = 4 + c
        if c > N_CO:
            total(ws, r, 'A', '全部公司合计')
        else:
            auto(ws, r, 'A', f'=IF(INDEX(列表公司,{c})="","（第{c}家）",INDEX(列表公司,{c})&"")')
        for j, (h, spec) in enumerate(cols[1:], 1):
            col_ = CL(1 + j)
            if spec[0] == 'yd':
                f = f'=INDEX({YDS}$B${YD_R0}:$O${YD_R0 + (N_CO + 1) * YD_H},{(c - 1) * YD_H + YDL[spec[1]] + 1},{spec[2]})'
            else:
                f = f'=INDEX({bdn("2", spec[1])},{c})'
            (total if c > N_CO else auto)(ws, r, col_, f, MONEYF)
    cf_bad(ws, f'{last}5:{last}{4 + N_CO + 1}', f'ABS(${last}5)>0.005')
    ws.freeze_panes = 'B5'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:${last}${4 + N_CO + 1}"
