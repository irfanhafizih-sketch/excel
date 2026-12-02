"""A097 report book, the lists: 工程利润, 项目明细, 应收账款, 应付账款, 往来余额, 资金汇总, 税费计算, 税负分析, 发票汇总, 使用说明."""
from base97 import *
from ledger97 import yd_row, YD_H, YD_R0, YDL, bdn
from report97a import sheet_head, yd_pick, YDS

B = 3


def list_block(ws, r0, n, cnt_name, cols, pos_col, total_row=None, fmts=None):
    """rows r0..r0+n-1 list the items whose running count (cnt_name) reaches 1..n; cols = [(col, source name or callable(pos)), ...]"""
    fmts = fmts or {}
    for k in range(1, n + 1):
        r = r0 + k - 1
        helper(ws, r, pos_col, f'=IFERROR(MATCH({k},{cnt_name},0),0)', INTF)
        p = f'${pos_col}{r}'
        for col_, src in cols:
            if src == '#':
                f = f'=IF({p}=0,"",{k})'
            elif callable(src):
                f = '=' + src(p)
            else:
                f = f'=IF({p}=0,"",INDEX({src},{p}))'
            auto(ws, r, col_, f, fmts.get(col_))
    ws.column_dimensions[pos_col].hidden = True
    if total_row:
        for col_, src in cols:
            if fmts.get(col_) == MONEYF:
                total(ws, total_row, col_, f'=SUM({col_}{r0}:{col_}{r0 + n - 1})', MONEYF)


# ===================================================================== 工程利润
def build_gcl(ws, ctx):
    ws.sheet_properties.tabColor = TAB_ORANGE
    spec = [('#', '序号', 5), ('项_name', '项目名称', 18), ('项_co', '公司', 9), ('项_mgr', '负责人', 8), ('项_state', '状态', 7),
            ('项_nh', '合同数', 6), ('项_amt', '合同金额', 14), ('项_settle', '结算金额', 14), ('项_v2', '累计产值', 14),
            ('项_i2', '累计开票', 14), ('项_c2', '累计收款', 14), ('项_ar2', '应收（＋）\n预收（－）', 14),
            (lambda p: f'IF({p}=0,"",INDEX(项_v2,{p})-INDEX(项_i2,{p}))', '未开票\n（产值－开票）', 13), ('项_qamt', '质保金', 12),
            ('项_r2', '累计收入', 14), ('项_cost', '累计成本', 14), ('项_gp', '累计毛利', 14), ('项_gpr', '毛利率', 8),
            ('项_yrev', '本年收入', 14), ('项_ycost', '本年成本', 14), ('项_ygp', '本年毛利', 14), ('项_est', '预计税费\n（原算法）', 12)]
    spec += [(f'项_k{k}', COST_CLASSES[k - 1], 14) for k in range(1, N_CC + 1)]
    spec += [(f'项_k{N_CC + 1}', '期间费用\n（挂项目的）', 14), ('项_oc', '开账前成本', 14)]
    last = CL(len(spec))
    sheet_head(ws, '工程利润（每个项目：合同、产值、开票、收款、应收、成本、毛利）', last)
    ws['A3'] = ('收入＝每个合同按它的收入口径（产值／开票／收款）累计到月末；成本＝资金台帐的项目成本＋成本登记＋代付劳务＋开账前成本；'
                '首页选了公司就只列那家公司的项目。预计税费＝原来项目汇总的算法（按累计产值）。')
    ws['A3'].font = F_NOTE
    for j, (_s, h, w) in enumerate(spec):
        head(ws, 4, CL(1 + j), h)
        ws.column_dimensions[CL(1 + j)].width = w
    ws.row_dimensions[4].height = 34
    pos = CL(len(spec) + 2)
    fm = {CL(1 + j): (PCTF if s == '项_gpr' else (CNT if s == '项_nh' else MONEYF)) for j, (s, h, w) in enumerate(spec)
          if j >= 5}
    total(ws, 5, 'A', '')
    total(ws, 5, 'B', '合计')
    list_block(ws, 6, N_PJ, '项_cnt', [(CL(1 + j), s) for j, (s, h, w) in enumerate(spec)], pos, total_row=5, fmts=fm)
    gp, rev = CL(1 + [s for s, h, w in spec].index('项_gp')), CL(1 + [s for s, h, w in spec].index('项_r2'))
    gpr = CL(1 + [s for s, h, w in spec].index('项_gpr'))
    total(ws, 5, gpr, f'=IF({rev}5=0,"",{gp}5/{rev}5)', PCTF)
    lined(ws, f'A6:{last}{5 + N_PJ}', f'${pos}6>0')
    ws.freeze_panes = 'C6'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:${last}$" + f'{5 + N_PJ}'


# ===================================================================== 项目明细
def build_xmm(ws, ctx):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_head(ws, '项目明细（选一个项目：每个合同、每个月）', 'O', sub='=选年&"年（首页的年份）"')
    plain(ws, 3, 'A', '选项目')
    inp(ws, 3, 'B')
    ws.merge_cells('B3:D3')
    dv(ws, '=L3_项目', 'B3')
    ws['E3'] = '=IF(选项目=0,"← 选一个项目（空着＝看不到）","")'
    ws['E3'].font = F_WARN
    widths(ws, {'A': 14, 'B': 16, 'C': 14, 'D': 12, **{CL(4 + j): 13 for j in range(12)}})
    info = [('公司', '项_co', None), ('负责人', '项_mgr', None), ('状态', '项_state', None), ('合同数', '项_nh', CNT),
            ('合同金额', '项_amt', MONEYF), ('累计产值', '项_v2', MONEYF), ('累计开票', '项_i2', MONEYF), ('累计收款', '项_c2', MONEYF),
            ('应收（＋）预收（－）', '项_ar2', MONEYF), ('累计成本', '项_cost', MONEYF), ('累计毛利', '项_gp', MONEYF),
            ('预计税费（原算法）', '项_est', MONEYF)]
    for j, (h, src, fmt) in enumerate(info):
        col_ = CL(1 + j)
        head(ws, 5, col_, h)
        auto(ws, 6, col_, f'=IF(选项目=0,"",INDEX({src},选项目))', fmt)
    ws.row_dimensions[5].height = 30
    section(ws, 8, '① 这个项目的合同', 1)
    hc = [('合同编号', '合_no', None), ('合同方', '合_party', None), ('公司', '合_co', None), ('口径', None, None), ('合同金额', '合_amt', MONEYF),
          ('结算金额', '合_settle', MONEYF), ('累计产值', '合_v2', MONEYF), ('累计开票', '合_i2', MONEYF), ('累计收款', '合_c2', MONEYF),
          ('累计收入', '合_r2', MONEYF), ('应收（＋）预收（－）', '合_ar2', MONEYF), ('质保金', '合_qamt', MONEYF),
          ('质保到期', '合_qdue', DATE), ('状态', '合_state', None)]
    for j, (h, src, fmt) in enumerate(hc):
        head(ws, 9, CL(1 + j), h)
    ws.row_dimensions[9].height = 30
    cols = []
    fm = {}
    for j, (h, src, fmt) in enumerate(hc):
        col_ = CL(1 + j)
        if src is None:
            cols.append((col_, lambda p: f'IF({p}=0,"",CHOOSE(MAX(1,INDEX(合_bc,{p})),"产值","开票","收款"))'))
        else:
            cols.append((col_, src))
        if fmt:
            fm[col_] = fmt
    list_block(ws, 10, 20, '合_pcnt', cols, 'Q', fmts=fm)
    section(ws, 32, '② 选的年份每个月（产值、开票、成本）', 1)
    head(ws, 33, 'A', '项目')
    head(ws, 33, 'B', '年前')
    for j in range(1, 13):
        head(ws, 33, CL(2 + j), f'{j}月')
    head(ws, 33, 'O', '本年')
    rows = [('产值', ('镜产_amt', '镜产_kpm', 1000)), ('开票（价税合计）', ('镜销_total', '镜销_kpj', 1000))]
    rows += [(f'成本-{k}', ('流_项目额', '流_项目键', i + 1)) for i, k in enumerate(COST_CLASSES)]
    rows += [('成本-期间费用（挂项目）', ('流_项目额', '流_项目键', N_CC + 1))]
    for i, (label, (sr, kr, mode)) in enumerate(rows):
        r = 34 + i
        plain(ws, r, 'A', label)
        for s in range(13):
            col_ = CL(2 + s)
            lo = '1' if s == 0 else f'年初序+{s}'
            hi = '年初序' if s == 0 else f'年初序+{s}'
            k0 = f'选项目*{KM}' if mode == 1000 else f'(选项目*100+{mode})*{KM}'
            auto(ws, r, col_, f'=IF(选项目=0,0,SUMIFS({sr},{kr},">="&{k0}+{lo},{kr},"<="&{k0}+{hi}))', MONEYF)
        auto(ws, r, 'O', f'=SUM(C{r}:N{r})', MONEYF)
    r = 34 + len(rows)
    total(ws, r, 'A', '成本合计')
    for s in range(14):
        col_ = CL(2 + s)
        total(ws, r, col_, f'=SUM({col_}36:{col_}{r - 1})', MONEYF)
    ws.freeze_panes = 'A4'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:$O${r}"


# ===================================================================== 应收账款
def build_arp(ws, ctx):
    ws.sheet_properties.tabColor = TAB_ORANGE
    spec = [('#', '序号', 5), ('合_no', '合同编号', 12), ('合_pj', '项目', 16), ('合_party', '合同方', 16), ('合_co', '公司', 9),
            (lambda p: f'IF({p}=0,"",CHOOSE(MAX(1,INDEX(合_bc,{p})),"产值","开票","收款"))', '口径', 6),
            ('合_amt', '合同金额', 14), ('合_settle', '结算金额', 14), ('合_v2', '累计产值', 14), ('合_i2', '累计开票', 14),
            ('合_c2', '累计收款', 14), ('合_r2', '累计确认收入', 14), ('合_ar2', '应收（＋）\n预收（－）', 14),
            (lambda p: f'IF({p}=0,"",INDEX(合_v2,{p})-INDEX(合_i2,{p}))', '未开票\n（产值－开票）', 13), ('合_qamt', '质保金', 12),
            ('合_qdue', '质保到期', 12), (lambda p: f'IF({p}=0,"",INDEX(合_c2,{p})-INDEX(合_c1,{p}))', '本月收款', 15),
            (lambda p: f'IF({p}=0,"",INDEX(合_c2,{p})-INDEX(合_c0,{p}))', '本年收款', 15), ('合_state', '状态', 8)]
    last = CL(len(spec))
    sheet_head(ws, '应收账款（每个合同：累计确认的收入－累计收到的钱）', last)
    ws['A3'] = '应收＝累计确认收入（按合同的收入口径）－累计收款（都含开账前累计）；负数＝预收。首页选了公司就只列那家公司的合同。'
    ws['A3'].font = F_NOTE
    for j, (_s, h, w) in enumerate(spec):
        head(ws, 4, CL(1 + j), h)
        ws.column_dimensions[CL(1 + j)].width = w
    ws.row_dimensions[4].height = 34
    pos = CL(len(spec) + 2)
    fm = {CL(1 + j): MONEYF for j in range(6, len(spec) - 1)}
    fm[CL(1 + [h for _s, h, _w in spec].index('质保到期'))] = DATE
    total(ws, 5, 'B', '合计')
    list_block(ws, 6, N_HT, '合_cnt', [(CL(1 + j), s) for j, (s, h, w) in enumerate(spec)], pos, total_row=5, fmts=fm)
    qd = CL(1 + [h for _s, h, _w in spec].index('质保到期'))
    ws[f'{qd}5'] = None
    lined(ws, f'A6:{last}{5 + N_HT}', f'${pos}6>0')
    ws.freeze_panes = 'C6'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:${last}$" + f'{5 + N_HT}'


# ===================================================================== 应付账款、往来余额
def build_app(ws, ctx):
    ws.sheet_properties.tabColor = TAB_ORANGE
    spec = [('#', '序号', 5), ('往_name', '单位', 22), ('往_type', '类型', 9), ('往_ap0s', '年初余额', 15), ('往_apadd', '本年新增应付\n（成本登记）', 15),
            ('往_appay', '本年付款\n（资金台帐）', 15),
            (lambda p: f'IF({p}=0,"",INDEX(往_ap2s,{p})-INDEX(往_ap0s,{p})-INDEX(往_apadd,{p})+INDEX(往_appay,{p}))', '本年其他\n（抵账、调整）', 14),
            ('往_ap2s', '月末余额', 15), (lambda p: f'IF({p}=0,"",IF(INDEX(往_ap2s,{p})>=0,"应付","预付"))', '状态', 7)]
    last = CL(len(spec))
    sheet_head(ws, '应付账款（每个供应商：正数＝我们欠他，负数＝预付给他）', last)
    ws['A3'] = '应付＝期初应付＋成本登记－资金台帐「付供应商款」－抵账。首页选了公司就只看那家公司的；没选＝全部公司加起来。'
    ws['A3'].font = F_NOTE
    for j, (_s, h, w) in enumerate(spec):
        head(ws, 4, CL(1 + j), h)
        ws.column_dimensions[CL(1 + j)].width = w
    ws.row_dimensions[4].height = 34
    pos = CL(len(spec) + 2)
    fm = {CL(1 + j): MONEYF for j in range(3, 8)}
    total(ws, 5, 'B', '合计')
    list_block(ws, 6, N_UN, '往_cnt_ap', [(CL(1 + j), s) for j, (s, h, w) in enumerate(spec)], pos, total_row=5, fmts=fm)
    lined(ws, f'A6:{last}{5 + N_UN}', f'${pos}6>0')
    ws.freeze_panes = 'C6'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:${last}$" + f'{5 + N_UN}'


def build_wlr(ws, ctx):
    ws.sheet_properties.tabColor = TAB_ORANGE
    spec = [('#', '序号', 5), ('往_name', '单位', 22), ('往_type', '类型', 9),
            (lambda p: f'IF({p}=0,"",IF(INDEX(往_oi,{p})>0,INDEX(列表公司,INDEX(往_oi,{p}))&"",""))', '对应公司', 10),
            ('往_wl0s', '年初余额\n（他欠我们＋）', 15), ('往_wlout', '本年付出\n（借出、还款）', 15), ('往_wlin', '本年收到', 15),
            (lambda p: f'IF({p}=0,"",INDEX(往_wl2s,{p})-INDEX(往_wl0s,{p})-INDEX(往_wlout,{p})+INDEX(往_wlin,{p}))', '本年调整', 14),
            ('往_wl2s', '月末余额', 15)]
    last = CL(len(spec))
    sheet_head(ws, '往来余额（公司往来、个人往来、备用金：正数＝他欠我们，负数＝我们欠他）', last)
    ws['A3'] = '对应公司＝我们自己的公司：跟本公司的往来是自己账户之间转账（应该是 0），跟别的公司的是公司间往来。首页选了公司就只看那家公司的。'
    ws['A3'].font = F_NOTE
    for j, (_s, h, w) in enumerate(spec):
        head(ws, 4, CL(1 + j), h)
        ws.column_dimensions[CL(1 + j)].width = w
    ws.row_dimensions[4].height = 34
    pos = CL(len(spec) + 2)
    fm = {CL(1 + j): MONEYF for j in range(4, 9)}
    total(ws, 5, 'B', '合计')
    list_block(ws, 6, N_UN, '往_cnt_wl', [(CL(1 + j), s) for j, (s, h, w) in enumerate(spec)], pos, total_row=5, fmts=fm)
    lined(ws, f'A6:{last}{5 + N_UN}', f'${pos}6>0')
    ws.freeze_panes = 'C6'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:${last}$" + f'{5 + N_UN}'


# ===================================================================== 资金汇总
def build_zjh(ws, ctx):
    ws.sheet_properties.tabColor = TAB_ORANGE
    types = ','.join(f'"{t}"' for t in ACC_TYPES)
    spec = [('#', '序号', 5), ('账_name', '账户', 16), (lambda p: f'IF({p}=0,"",IF(INDEX(账_ci,{p})>0,INDEX(列表公司,INDEX(账_ci,{p}))&"",""))', '公司', 10),
            (lambda p: f'IF({p}=0,"",CHOOSE(INDEX(账_tc,{p}),{types}))', '类型', 10), ('账_y0', '年初余额', 15), ('账_min', '本月收入', 14),
            ('账_mout', '本月支出', 14), ('账_me', '月末余额', 15), ('账_yin', '本年收入', 15), ('账_yout', '本年支出', 15),
            ('账_state', '状态', 7)]
    last = CL(len(spec))
    sheet_head(ws, '资金汇总（每个账户，最下面每家公司）', last)
    for j, (_s, h, w) in enumerate(spec):
        head(ws, 4, CL(1 + j), h)
        ws.column_dimensions[CL(1 + j)].width = w
    pos = CL(len(spec) + 2)
    fm = {CL(1 + j): MONEYF for j in range(4, 10)}
    total(ws, 5, 'B', '合计')
    list_block(ws, 6, N_ACC, '账_cnt', [(CL(1 + j), s) for j, (s, h, w) in enumerate(spec)], pos, total_row=5, fmts=fm)
    lined(ws, f'A6:{last}{5 + N_ACC}', f'${pos}6>0')
    r0 = 5 + N_ACC + 3
    section(ws, r0 - 1, '每家公司（资金＝银行存款、现金、其他货币资金、个人卡；票据保理另列）', 1)
    for j, h in enumerate(['公司', '资金年初', '资金月末', '票据保理月末']):
        head(ws, r0, CL(2 + j), h)
    for c in range(1, N_CO + 2):
        r = r0 + c
        if c > N_CO:
            total(ws, r, 'B', '全部公司合计')
            for j in range(3):
                col_ = CL(3 + j)
                total(ws, r, col_, f'=SUM({col_}{r0 + 1}:{col_}{r0 + N_CO})', MONEYF)
            continue
        auto(ws, r, 'B', f'=IF(INDEX(列表公司,{c})="","（第{c}家）",INDEX(列表公司,{c})&"")')
        auto(ws, r, 'C', f'=SUMIFS(账_y0,账_ci,{c},账_tc,"<=4")', MONEYF)
        auto(ws, r, 'D', f'=SUMIFS(账_me,账_ci,{c},账_tc,"<=4")', MONEYF)
        auto(ws, r, 'E', f'=SUMIFS(账_me,账_ci,{c},账_tc,">=5")', MONEYF)
    ws.freeze_panes = 'C6'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:${last}$" + f'{r0 + N_CO + 1}'


# ===================================================================== 税费计算、税负分析、发票汇总
TAX_ROWS = [('销项金额（不含税）', '销项金额'), ('销项税额', '销项税额'), ('进项金额（不含税）', '进项金额'), ('可抵扣进项税额（专票）', '进项税额'),
            ('应交增值税（估算，留抵往后接）', '估算增值税'), ('附加（估算）', '估算附加'), ('印花税（估算）', '估算印花'),
            ('估算税金合计', '估算税金合计'), ('企业所得税（估算）', '估算所得税'), ('实缴增值税及附加', '实缴增值税及附加'),
            ('实缴企业所得税', '实缴企业所得税'), ('实缴其他税费', '实缴其他税费')]


def build_taxc(ws, ctx):
    ws.sheet_properties.tabColor = TAB_PURPLE
    sheet_head(ws, '税费计算（按发票自动算，跟实际交的比）', 'O')
    ws['A3'] = ('增值税＝销项税额－可抵扣进项税额（专票），不够抵的留到下个月接着抵；附加＝增值税×附加税率；印花＝(销项金额＋进项金额)×印花税率×减征；'
                '所得税＝开账以来累计利润总额×所得税率（亏损往后抵）。税率在【工程合同 → 公司设置】。')
    ws['A3'].font = F_NOTE
    head(ws, 4, 'A', '项目')
    head(ws, 4, 'B', '年前')
    for j in range(1, 13):
        head(ws, 4, CL(2 + j), f'{j}月')
    head(ws, 4, 'O', '本年')
    widths(ws, {'A': 32, **{CL(2 + j): 13 for j in range(14)}})
    for i, (label, line) in enumerate(TAX_ROWS):
        r = 5 + i
        bold = line in ('估算税金合计',)
        (total if bold else plain)(ws, r, 'A', label)
        for k in range(14):
            col_ = CL(2 + k)
            (total if bold else auto)(ws, r, col_, f'={yd_pick(line, k + 1)}', MONEYF)
    r = 5 + len(TAX_ROWS)
    total(ws, r, 'A', '实缴合计')
    for k in range(14):
        col_ = CL(2 + k)
        total(ws, r, col_, f'={col_}{r - 3}+{col_}{r - 2}+{col_}{r - 1}', MONEYF)
    total(ws, r + 1, 'A', '估算－实缴（正数＝可能少交了）')
    for k in range(14):
        col_ = CL(2 + k)
        total(ws, r + 1, col_, f'={col_}12+{col_}13-{col_}{r}', MONEYF)
    plain(ws, r + 3, 'A', '月末还没抵完的进项税（留抵）')
    auto(ws, r + 3, 'B', '=-IF(选公司=0,SUMIFS(税_carry,税_m,月末序),SUMIFS(税_carry,税_c,选公司,税_m,月末序))', MONEYF)
    ws.freeze_panes = 'B5'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:$O${r + 3}"


def build_taxa(ws, ctx):
    ws.sheet_properties.tabColor = TAB_PURPLE
    cols = [('公司', None), ('营业收入\n（含税）', ('yd', '营业收入')), ('销项金额\n（不含税）', ('yd', '销项金额')), ('销项税额', ('yd', '销项税额')),
            ('可抵扣\n进项税额', ('yd', '进项税额')), ('应交增值税\n（估算）', ('yd', '估算增值税')), ('增值税\n税负率', 'R1'),
            ('实缴税费\n合计', 'PAID'), ('综合税负率\n（实缴÷收入）', 'R2'), ('本年产值', 'OV'), ('预计税费\n（原算法）', 'EST'), ('预计税负率', 'R3')]
    last = CL(len(cols))
    sheet_head(ws, '税负分析（本年：每家公司、每个项目）', last, sub='=选年&"年 1～"&选月&"月（在【首页】选年、月）"')
    ws['A3'] = ('增值税税负率＝应交增值税÷销项金额；综合税负率＝实缴税费（增值税及附加、所得税、其他）÷营业收入；'
                '预计税费＝原来项目汇总的算法：产值/(1+13%)×13%×20%＋附加＋水利基金＋印花＋所得税（参数在【工程合同 → 公司设置】）。')
    ws['A3'].font = F_NOTE
    for j, (h, _s) in enumerate(cols):
        head(ws, 4, CL(1 + j), h)
    ws.row_dimensions[4].height = 34
    widths(ws, {'A': 14, **{CL(2 + j): 14 for j in range(len(cols) - 1)}})
    ydr = lambda c, line: f'INDEX({YDS}$B${YD_R0}:$O${YD_R0 + (N_CO + 1) * YD_H},{(c - 1) * YD_H + YDL[line] + 1},14)'
    for c in range(1, N_CO + 2):
        r = 4 + c
        if c > N_CO:
            total(ws, r, 'A', '全部公司合计')
        else:
            auto(ws, r, 'A', f'=IF(INDEX(列表公司,{c})="","（第{c}家）",INDEX(列表公司,{c})&"")')
        sty = total if c > N_CO else auto
        for j, (h, s) in enumerate(cols[1:], 1):
            col_ = CL(1 + j)
            L = lambda name: CL(1 + [x[0] for x in cols].index(name))
            if isinstance(s, tuple):
                f, fmt = f'={ydr(c, s[1])}', MONEYF
            elif s == 'PAID':
                f = '=' + '+'.join(ydr(c, x) for x in ('实缴增值税及附加', '实缴企业所得税', '实缴其他税费'))
                fmt = MONEYF
            elif s == 'OV':
                if c > N_CO:
                    f = f'=SUM({col_}5:{col_}{4 + N_CO})'
                else:
                    f = f'=SUMIFS(镜产_amt,镜产_kcm,">="&{c}*{KM}+年初序+1,镜产_kcm,"<="&{c}*{KM}+月末序)'
                fmt = MONEYF
            elif s == 'EST':
                v = f'{L("本年产值")}{r}'
                vat = f'{v}/(1+估_增值税率)*估_增值税率*估_增值比例'
                f = (f'=IF({v}=0,0,{vat}+{vat}*估_附加*估_附加减+{v}/(1+估_增值税率)*估_水利*估_水利比+{v}*估_印花*估_印花减'
                     f'+{v}/(1+估_增值税率)*估_利润率*估_所得税)')
                fmt = MONEYF
            elif s == 'R1':
                f, fmt = f'=IF({L("销项金额\n（不含税）")}{r}=0,"",{L("应交增值税\n（估算）")}{r}/{L("销项金额\n（不含税）")}{r})', RATE2
            elif s == 'R2':
                f, fmt = f'=IF({L("营业收入\n（含税）")}{r}=0,"",{L("实缴税费\n合计")}{r}/{L("营业收入\n（含税）")}{r})', RATE2
            else:
                f, fmt = f'=IF({L("本年产值")}{r}=0,"",{L("预计税费\n（原算法）")}{r}/{L("本年产值")}{r})', RATE2
            sty(ws, r, col_, f, fmt)
    r0 = 4 + N_CO + 4
    section(ws, r0 - 1, '每个项目（累计到月末；首页选了公司就只列那家公司的项目）', 1)
    pspec = [('#', '序号', 5), ('项_name', '项目', 18), ('项_co', '公司', 9), ('项_v2', '累计产值', 14), ('项_xamt', '销项金额', 14),
             ('项_xtax', '销项税额', 13), ('项_jtax', '可抵扣进项税', 13),
             (lambda p: f'IF({p}=0,"",INDEX(项_xtax,{p})-INDEX(项_jtax,{p}))', '增值税（销项－进项）', 14),
             (lambda p: f'IF({p}=0,"",IF(INDEX(项_xamt,{p})=0,"",(INDEX(项_xtax,{p})-INDEX(项_jtax,{p}))/INDEX(项_xamt,{p})))', '增值税税负率', 10),
             ('项_est', '预计税费（原算法）', 14),
             (lambda p: f'IF({p}=0,"",IF(INDEX(项_v2,{p})=0,"",INDEX(项_est,{p})/INDEX(项_v2,{p})))', '预计税负率', 10)]
    for j, (_s, h, w) in enumerate(pspec):
        head(ws, r0, CL(1 + j), h)
    ws.row_dimensions[r0].height = 30
    fm = {CL(1 + j): MONEYF for j in range(3, len(pspec))}
    fm[CL(9)] = RATE2
    fm[CL(11)] = RATE2
    list_block(ws, r0 + 1, N_PJ, '项_cnt', [(CL(1 + j), s) for j, (s, h, w) in enumerate(pspec)], CL(len(cols) + 3), fmts=fm)
    lined(ws, f'A{r0 + 1}:{CL(len(pspec))}{r0 + N_PJ}', f'${CL(len(cols) + 3)}{r0 + 1}>0')
    ws.freeze_panes = 'B5'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:${last}${4 + N_CO + 1}"


def build_fph(ws, ctx):
    ws.sheet_properties.tabColor = TAB_PURPLE
    sheet_head(ws, '发票汇总（每家公司：本月、本年的销项、进项）', 'I', sub='=选年&"年"&选月&"月（在【首页】选年、月）"')
    hdr = ['公司', '本月销项金额', '本月销项税额', '本月进项金额', '本月可抵扣进项税', '本年销项金额', '本年销项税额', '本年进项金额', '本年可抵扣进项税']
    for j, h in enumerate(hdr):
        head(ws, 4, CL(1 + j), h)
    ws.row_dimensions[4].height = 30
    widths(ws, {'A': 14, **{CL(2 + j): 15 for j in range(8)}})
    lines = ['销项金额', '销项税额', '进项金额', '进项税额']
    for c in range(1, N_CO + 2):
        r = 4 + c
        sty = total if c > N_CO else auto
        if c > N_CO:
            total(ws, r, 'A', '全部公司合计')
        else:
            auto(ws, r, 'A', f'=IF(INDEX(列表公司,{c})="","（第{c}家）",INDEX(列表公司,{c})&"")')
        for j, line in enumerate(lines):
            base = f'{YDS}$B${YD_R0}:$O${YD_R0 + (N_CO + 1) * YD_H}'
            rowi = (c - 1) * YD_H + YDL[line] + 1
            sty(ws, r, CL(2 + j), f'=INDEX({base},{rowi},1+选月)', MONEYF)
            sty(ws, r, CL(6 + j), f'=INDEX({base},{rowi},14)', MONEYF)
    ws.freeze_panes = 'B5'
    PRINT[B][ws.title] = f"'{ws.title}'!$A$1:$I${4 + N_CO + 1}"


def build_rg(ws, ctx):
    import guide97
    guide97.guide_report(ws)
