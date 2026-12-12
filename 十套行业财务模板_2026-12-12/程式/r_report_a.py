"""Report book, part 1: 利润表, 月度收支表 (现金, 照之前登记的格式), 收支年表, 资产负债表, 费用明细."""
from rbase import *
from r_ledger import ydm, ydy, ydc, NCH, WL

PL_LINES = None


def pl_lines():
    """(key, label, kind): kind 'h' = 合计行 (bold), 'd' = 明细, 'ch' = 收入项目 k, 'pct' = 毛利率"""
    out = [('rev', '一、营业收入', 'h')]
    for k in range(1, NCH + 1):
        out.append((f'rev{k}', k, 'ch'))
    out += [('revx', '  其他收入项目', 'd'), ('orev', '  其他业务收入', 'd'), ('radj', '  减：销售折让及抹零', 'd'),
            ('cost', '二、营业成本', 'h'), ('cogs', '  销售成本（卖出去的货）', 'd'), ('fee', '  进货运费及差价', 'd'),
            ('adj', '  盘亏报损（盘盈为负）', 'd'), ('reb', '  采购返利减免（冲成本）', 'd')]
    if KT_EXTRA:
        out.append(('use', '  物料领用（' + '、'.join(CFG.get('use_label', ['包装、辅料'])) + '）', 'd'))
    out += [('ocat', '  其他营业成本', 'd')]
    if 'mfg' in CFG.get('pl_show', ()):
        out.append(('mfg', '  制造费用（没分到产品的）' if HAS_PROD else '  制造费用（车间人工、房租、水电这些）', 'd'))
    if 'proj' in CFG.get('pl_show', ()):
        out.append(('proj', '  项目成本', 'd'))
    out += [('gross', '三、毛利', 'h'), ('gpct', '  毛利率', 'pct'), ('taxf', '  减：税金及附加', 'd'), ('sell', '  减：销售费用', 'd'),
            ('adm', '  减：管理费用', 'd'), ('fin', '  减：财务费用', 'd'), ('op', '四、营业利润', 'h'), ('oinc', '  加：其他收益', 'd'),
            ('noi', '  加：营业外收入', 'd'), ('noe', '  减：营业外支出', 'd'), ('tot', '五、利润总额', 'h'), ('itax', '  减：所得税', 'd'),
            ('np', '六、净利润', 'h')]
    return out


def build_lr(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    top(ws, LR, 'O', CFG.get('lr_note', '权责发生制：卖了就算收入（不管收没收到钱），' + ('成本按卖出去的货的加权平均成本，' if HAS_INV else '')
                             + '费用按归属月份。') + ('首页选了公司就只看那家公司。' if MULTI else '') + '净利润是正数＝赚了，负数＝亏了。', 30)
    heads(ws, 4, 'A', ['项目', '本月', '本年累计'])
    mon_hdr(ws, 4, 4)
    widths(ws, {'A': 28, 'B': 15, 'C': 16})
    for i in range(12):
        ws.column_dimensions[CL(4 + i)].width = 13
    ws.freeze_panes = 'B5'
    rows = {}
    x = 5
    lines = pl_lines()
    for key, label, kind in lines:
        rows[key] = x
        x += 1
    for key, label, kind in lines:
        x = rows[key]
        if kind == 'ch':
            k = label
            lab = f'=IF(INDEX(lsm_ch,{k})="","","  "&INDEX(lsm_ch,{k}))'
            plain(ws, x, 'A', lab)
            vals = lambda col: f'=IF(INDEX(lsm_ch,{k})="","",{col})'
        else:
            (total if kind == 'h' else plain)(ws, x, 'A', label)
            vals = lambda col: f'={col}'
        put_ = total if kind == 'h' else auto
        if key == 'revx':
            parts = '-'.join([''] + [f'{{v{k}}}' for k in range(1, NCH + 1)])
            for c_, src in (('B', lambda kk: ydm(kk, '本月序')), ('C', lambda kk: ydy(kk))):
                put_(ws, x, c_, '=' + src('revall') + ''.join(f'-{src(f"rev{k}")}' for k in range(1, NCH + 1)), MONEY)
            for i in range(1, 13):
                src = lambda kk: ydm(kk, ym(i))
                put_(ws, x, CL(3 + i), '=' + src('revall') + ''.join(f'-{src(f"rev{k}")}' for k in range(1, NCH + 1)), MONEY)
            continue
        if kind == 'pct':
            g_, r_ = rows['gross'], rows['rev']
            for c_ in ['B', 'C'] + [CL(3 + i) for i in range(1, 13)]:
                auto(ws, x, c_, f'=IF(ABS({c_}{r_})<0.005,"",{c_}{g_}/{c_}{r_})', RATE)
            continue
        put_(ws, x, 'B', vals(ydm(key, '本月序')), MONEY)
        put_(ws, x, 'C', vals(ydy(key)), MONEY)
        for i in range(1, 13):
            put_(ws, x, CL(3 + i), vals(ydm(key, ym(i))), MONEY)
    last = max(rows.values())
    x = last + 1
    total(ws, x, 'A', '赚了还是亏了')
    for c_ in ['B', 'C'] + [CL(3 + i) for i in range(1, 13)]:
        total(ws, x, c_, f'=IF({c_}{rows["np"]}>0.005,"赚了",IF({c_}{rows["np"]}<-0.005,"亏了","持平"))')
    cf_bad(ws, f'B{x}:O{x}', f'B{x}="亏了"')
    cf_good(ws, f'B{x}:O{x}', f'B{x}="赚了"')
    rows['win'] = x
    ROWS['lr'] = rows
    landscape(ws)
    ws.print_title_rows = '4:4'


# ===================================================================== 月度收支表
def _cat_list(ws, r0, n, cum, hc, cols):
    """rows r0..r0+n−1 listing 类别底稿 rows by running count cum (cols: (col, fn(i) → formula, fmt))"""
    listing(ws, r0, n, cum, hc, cols)
    lined(ws, f'A{r0}:E{r0 + n - 1}', f'${hc}{r0}>0')


def _all_sk(m):
    """all 收款-type money of month m (formula)"""
    cond = ',zjm_co,公司条件' if MULTI else ''
    return f'SUMIFS(zjm_v,zjm_ct,{T_SK},zjm_mi,{m}{cond})'


def _split(month_i):
    """(月账收入, 旧账收回) of month i (1..12) of the selected year: 旧账＝每个客户收的钱先冲上个月底的欠款，月账＝其余的收款"""
    return f'{_all_sk(ym(month_i))}-SUM(wld_D{month_i})', f'SUM(wld_D{month_i})'


def _split_sel():
    return ('CHOOSE(选月,' + ','.join(_split(i)[0] for i in range(1, 13)) + ')',
            'CHOOSE(选月,' + ','.join(_split(i)[1] for i in range(1, 13)) + ')')


def _vc(ws, ref):
    from openpyxl.styles import Alignment
    ws[ref].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


def build_sz(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    top(ws, '月度收支表', 'E', '现金：当月账户里实际进来、付出去的钱（资金台帐，按付款的月份）。资金缺口＝当月进来的钱－付出去的钱（不含借款、老板投入取款、'
                            '自己账户之间转账）：正数＝够付，负数＝不够付（差多少）。销售额是卖出去的货（权责）。', 44)
    heads(ws, 4, 'A', ['类别', '项目', '本月金额（元）', '本年累计', '备注'])
    widths(ws, {'A': 14, 'B': 30, 'C': 16, 'D': 16, 'E': 46, 'F': 2})
    ws.freeze_panes = 'C5'
    rows = {}
    nc = N_CAT
    m_new, m_old = _split_sel()
    y_new = f'SUMIFS(zjm_v,zjm_ct,{T_SK},zjm_mi,">="&年起序,zjm_mi,"<="&末序' + (',zjm_co,公司条件' if MULTI else '') + ')-(' + \
        '+'.join(f'IF(选月>={i},SUM(wld_D{i}),0)' for i in range(1, 13)) + ')'
    y_old = '+'.join(f'IF(选月>={i},{_split(i)[1]},0)' for i in range(1, 13))
    x = 5
    # ---- 销售额
    section_rows = [
        ('sale_m', '销售额', '本月销售额', '=' + ydm('rev', '本月序'), '=' + ydy('rev'), '卖出去的货（含没收到钱的）'),
        ('sale_b', '', '本年以前月份', f'={ydy("rev")}-{ydm("rev", "本月序")}', '', '1 月到上个月'),
        ('sale_y', '', '全年销售合计', '=' + ydy('rev'), '', ''),
    ]
    for key, cat, lab, f1, f2, note_ in section_rows:
        rows[key] = x
        plain(ws, x, 'A', cat)
        (total if key == 'sale_y' else plain)(ws, x, 'B', lab)
        (total if key == 'sale_y' else auto)(ws, x, 'C', f1, MONEY)
        auto(ws, x, 'D', f2 or None, MONEY)
        plain(ws, x, 'E', note_)
        x += 1
    ws.merge_cells(f'A{rows["sale_m"]}:A{rows["sale_y"]}')
    _vc(ws, f'A{rows["sale_m"]}')
    # ---- 收入（汇总）
    rows['inc_new'] = x
    plain(ws, x, 'A', '本月收入')
    plain(ws, x, 'B', '月账收入')
    auto(ws, x, 'C', '=' + m_new, MONEY)
    auto(ws, x, 'D', '=' + y_new, MONEY)
    plain(ws, x, 'E', '当月卖货直接收到的钱（先冲旧账，剩下的）')
    x += 1
    rows['inc_old'] = x
    plain(ws, x, 'B', '旧账收回（应收账款收回）')
    auto(ws, x, 'C', '=' + m_old, MONEY)
    auto(ws, x, 'D', '=' + y_old, MONEY)
    plain(ws, x, 'E', '以前月份卖的货，这个月收回来的')
    x += 1
    rows['inc_oth'] = x
    plain(ws, x, 'B', '其他收入、往来款收回')
    x += 1
    rows['inc_tot'] = x
    total(ws, x, 'B', '收入合计')
    x += 1
    ws.merge_cells(f'A{rows["inc_new"]}:A{rows["inc_tot"]}')
    _vc(ws, f'A{rows["inc_new"]}')
    rows['exp_tot'] = x
    plain(ws, x, 'A', '本月支出')
    total(ws, x, 'B', '支出合计（不含借款）')
    x += 1
    rows['gap'] = x
    plain(ws, x, 'A', '资金缺口')
    total(ws, x, 'B', '当月进来的钱够不够付')
    x += 1
    rows['fin_h'] = x
    plain(ws, x, 'A', '不算在上面的')
    fins = [('borrow', '借进来的钱', 'pos', T_JK), ('repay', '还掉的借款', 'neg', T_JK), ('inv', '老板投入', 'pos', T_TR),
            ('draw', '老板取款', 'neg', T_TQ)]
    for key, lab, side, ty in fins:
        rows[key] = x
        plain(ws, x, 'B', lab)
        fm = f'SUMIFS(lbd_{side}M,lbd_type,{ty})'
        fy = f'SUMIFS(lbd_{side}Y,lbd_type,{ty})'
        if ty == T_TR:
            fm = f'SUMIFS(lbd_posM,lbd_type,{T_TR})+SUMIFS(lbd_posM,lbd_type,{T_TQ})'
            fy = f'SUMIFS(lbd_posY,lbd_type,{T_TR})+SUMIFS(lbd_posY,lbd_type,{T_TQ})'
        if ty == T_TQ:
            fm = f'SUMIFS(lbd_negM,lbd_type,{T_TQ})+SUMIFS(lbd_negM,lbd_type,{T_TR})'
            fy = f'SUMIFS(lbd_negY,lbd_type,{T_TQ})+SUMIFS(lbd_negY,lbd_type,{T_TR})'
        auto(ws, x, 'C', '=' + fm, MONEY)
        auto(ws, x, 'D', '=' + fy, MONEY)
        x += 1
    rows['susp'] = x
    plain(ws, x, 'B', '没分类的钱（待查，净额）')
    cond = ',zjm_co,公司条件' if MULTI else ''
    sus = lambda per: f'SUMIFS(zjm_v,zjm_ci,"<=0",{per}{cond})+SUMIFS(zjm_v,zjm_ct,{T_NZ},zjm_pe,0,{per}{cond})'
    auto(ws, x, 'C', '=' + sus('zjm_mi,本月序'), MONEY)
    auto(ws, x, 'D', '=' + sus('zjm_mi,">="&年起序,zjm_mi,"<="&末序'), MONEY)
    plain(ws, x, 'E', '资金台帐里收支类别没选、不对，或者内部转账没填对方账户，改好就没了')
    x += 1
    if MULTI:
        rows['xfer'] = x
        plain(ws, x, 'B', '公司之间转账（净额）')
        xf = lambda per: (f'SUMIFS(zjm_v,zjm_ct,{T_NZ},zjm_pe,">0",{per},zjm_co,公司条件)'
                          f'-SUMIFS(zjm_v,zjm_ct,{T_NZ},zjm_pe,">0",{per},zjm_c2,公司条件)')
        auto(ws, x, 'C', '=' + xf('zjm_mi,本月序'), MONEY)
        auto(ws, x, 'D', '=' + xf('zjm_mi,">="&年起序,zjm_mi,"<="&末序'), MONEY)
        plain(ws, x, 'E', '自己的账户之间转账：选了一家公司时，转给别家公司的算转出')
        x += 1
    ws.merge_cells(f'A{rows["fin_h"]}:A{x - 1}')
    _vc(ws, f'A{rows["fin_h"]}')
    rows['bal_b'] = x
    plain(ws, x, 'A', '资金')
    plain(ws, x, 'B', '月初资金（所有账户）')
    acc_f = ',zhd_f,1'
    auto(ws, x, 'C', f'=SUMIFS(zhd_balM{acc_f})', MONEY)
    auto(ws, x, 'D', f'=SUMIFS(zhd_balB{acc_f})', MONEY)
    plain(ws, x, 'E', '本年累计那一栏＝年初资金')
    x += 1
    rows['bal_e'] = x
    total(ws, x, 'B', '月末资金（所有账户）')
    total(ws, x, 'C', f'=SUMIFS(zhd_balE{acc_f})', MONEY)
    total(ws, x, 'D', f'=SUMIFS(zhd_balE{acc_f})', MONEY)
    plain(ws, x, 'E', '＝月初＋收入－支出＋借款和老板的钱＋没分类的（下面有核对）')
    x += 1
    rows['bal_chk'] = x
    plain(ws, x, 'B', '核对（0 才对）')
    x += 1
    ws.merge_cells(f'A{rows["bal_b"]}:A{rows["bal_chk"]}')
    _vc(ws, f'A{rows["bal_b"]}')
    x += 1
    # ---- 收入明细
    rows['inc_h'] = x
    section(ws, x, '收入明细（本月进来的钱）', 'A')
    x += 1
    heads(ws, x, 'A', ['类别', '项目', '本月金额（元）', '本年累计', '备注'])
    x += 1
    rows['inc_l0'] = x
    ninc = nc + 1
    hc1 = 'H'
    _cat_list(ws, x, nc, 'lbd_cI', hc1, [
        ('B', lambda i: f'INDEX(lbd_name,{i})&IF(INDEX(lbd_type,{i})={T_WL},"（收回）","")', None),
        ('C', lambda i: f'INDEX(lbd_posM,{i})-IF(INDEX(lbd_type,{i})={T_QS},INDEX(lbd_negM,{i}),0)', MONEY),
        ('D', lambda i: f'INDEX(lbd_posY,{i})-IF(INDEX(lbd_type,{i})={T_QS},INDEX(lbd_negY,{i}),0)', MONEY),
        ('E', lambda i: f'IF(INDEX(lbd_type,{i})={T_QS},"其他收入","往来款收回")', None),
    ])
    rows['inc_l1'] = x + nc - 1
    x += nc
    rows['inc_un'] = x
    plain(ws, x, 'B', '没分类的收入（待查）')
    sp_ = lambda per, sg: (f'SUMIFS(zjm_v,zjm_ci,"<=0",zjm_v,"{sg}0",{per}{cond})'
                           f'+SUMIFS(zjm_v,zjm_ct,{T_NZ},zjm_pe,0,zjm_v,"{sg}0",{per}{cond})')
    auto(ws, x, 'C', '=' + sp_('zjm_mi,本月序', '>'), MONEY)
    auto(ws, x, 'D', '=' + sp_('zjm_mi,">="&年起序,zjm_mi,"<="&末序', '>'), MONEY)
    x += 2
    # ---- 支出明细
    rows['exp_h'] = x
    section(ws, x, '支出明细（本月付出去的钱，不含借款）', 'A')
    x += 1
    heads(ws, x, 'A', ['类别', '项目', '本月金额（元）', '本年累计', '备注'])
    x += 1
    rows['exp_l0'] = x
    hc2 = 'I'
    _cat_list(ws, x, nc, 'lbd_cE', hc2, [
        ('A', lambda i: f'CHOOSE(INDEX(lbd_type,{i}),"","付货款","费用","","往来款","","","","买资产","")', None),
        ('B', lambda i: f'INDEX(lbd_name,{i})&IF(INDEX(lbd_type,{i})={T_WL},"（付出）","")', None),
        ('C', lambda i: f'INDEX(lbd_negM,{i})-IF(INDEX(lbd_type,{i})={T_WL},0,INDEX(lbd_posM,{i}))', MONEY),
        ('D', lambda i: f'INDEX(lbd_negY,{i})-IF(INDEX(lbd_type,{i})={T_WL},0,INDEX(lbd_posY,{i}))', MONEY),
    ])
    rows['exp_l1'] = x + nc - 1
    x += nc
    rows['exp_un'] = x
    plain(ws, x, 'B', '没分类的支出（待查）')
    auto(ws, x, 'C', '=-(' + sp_('zjm_mi,本月序', '<') + ')', MONEY)
    auto(ws, x, 'D', '=-(' + sp_('zjm_mi,">="&年起序,zjm_mi,"<="&末序', '<') + ')', MONEY)
    ws.column_dimensions[hc1].hidden = True
    ws.column_dimensions[hc2].hidden = True
    # ---- totals (top)
    io, l0, l1 = rows['inc_oth'], rows['inc_l0'], rows['inc_l1']
    for c_ in 'CD':
        auto(ws, io, c_, f'=SUM({c_}{l0}:{c_}{l1})', MONEY)
        total(ws, rows['inc_tot'], c_, f'={c_}{rows["inc_new"]}+{c_}{rows["inc_old"]}+{c_}{io}+{c_}{rows["inc_un"]}', MONEY)
        e0, e1 = rows['exp_l0'], rows['exp_l1']
        total(ws, rows['exp_tot'], c_, f'=SUM({c_}{e0}:{c_}{e1})+{c_}{rows["exp_un"]}', MONEY)
        total(ws, rows['gap'], c_, f'={c_}{rows["inc_tot"]}-{c_}{rows["exp_tot"]}', MONEY)
    plain(ws, io, 'E', '明细见下面')
    plain(ws, rows['exp_tot'], 'E', '明细见下面（付货款、费用、买资产、往来款付出）')
    auto(ws, rows['gap'], 'E', f'=IF(C{rows["gap"]}>=0,"够付，还多 "&TEXT(C{rows["gap"]},"#,##0.00"),"不够付，差 "&TEXT(-C{rows["gap"]},"#,##0.00"))')
    cf_bad(ws, f'C{rows["gap"]}:E{rows["gap"]}', f'$C${rows["gap"]}<0')
    cf_good(ws, f'C{rows["gap"]}:E{rows["gap"]}', f'$C${rows["gap"]}>=0')
    # 收入合计 doesn't include the 待查 income; the balance check adds 待查 net and the transfers (0)
    chk = rows['bal_chk']
    auto(ws, chk, 'C', (f'=ROUND(C{rows["bal_b"]}+C{rows["inc_tot"]}-C{rows["exp_tot"]}+C{rows["borrow"]}-C{rows["repay"]}+C{rows["inv"]}'
                        f'-C{rows["draw"]}{"+C" + str(rows["xfer"]) if MULTI else ""}-C{rows["bal_e"]},2)'), MONEY)
    auto(ws, chk, 'D', (f'=ROUND(D{rows["bal_b"]}+D{rows["inc_tot"]}-D{rows["exp_tot"]}+D{rows["borrow"]}-D{rows["repay"]}+D{rows["inv"]}'
                        f'-D{rows["draw"]}{"+D" + str(rows["xfer"]) if MULTI else ""}-D{rows["bal_e"]},2)'), MONEY)
    plain(ws, chk, 'E', '月初＋收入－支出＋借款＋老板＝月末（自己账户之间转账不算）')
    cf_bad(ws, f'C{chk}:D{chk}', f'ABS(C{chk})>0.005')
    ROWS['sz'] = rows
    landscape(ws, portrait=True)
    PRINT[SZ] = f"'{SZ}'!$A$1:$E${rows['exp_un']}"


def build_szn(ws):
    """收支年表: the same lines as 月度收支表, 1～12 月 side by side"""
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, f'=公司名&" · 收支年表（"&选年&"年，现金：每个月进来、付出去多少）"', 'P')
    note(ws, '跟月度收支表一样的算法，一个月一栏：收入（月账收入＝当月卖货收到的钱，旧账收回＝以前的应收收回来的）、支出、资金缺口（正数＝够付）。'
             '借款、老板投入取款、自己账户之间转账不算在收入支出里。', 'P', height=32)
    heads(ws, 4, 'A', ['项目', '本年合计'])
    head(ws, 4, 'C', '')
    mon_hdr(ws, 4, 4)
    widths(ws, {'A': 30, 'B': 15, 'C': 2})
    for i in range(12):
        ws.column_dimensions[CL(4 + i)].width = 13
    ws.freeze_panes = 'B5'
    rows = {}
    x = 5
    cond = ',zjm_co,公司条件' if MULTI else ''

    def line(key, label, fn, bold=False):
        nonlocal x
        rows[key] = x
        (total if bold else plain)(ws, x, 'A', label)
        for i in range(1, 13):
            (total if bold else auto)(ws, x, CL(3 + i), f'=IF(选月<{i},"",{fn(i)})', MONEY)
        (total if bold else auto)(ws, x, 'B', f'=SUM(D{x}:O{x})', MONEY)
        x += 1
    line('sale', '销售额（卖出去的货）', lambda i: ydm('rev', ym(i)))
    x += 1
    line('new', '月账收入（当月卖货收到的）', lambda i: _split(i)[0])
    line('old', '旧账收回（应收账款收回）', lambda i: _split(i)[1])
    rows['oth0'] = x
    hc = 'Q'
    listing(ws, x, N_CAT, 'lbd_cI', hc, [('A', lambda i: f'"  "&INDEX(lbd_name,{i})', None)] + [
        (CL(3 + k), (lambda kk: lambda i: f'IF(选月<{kk},"",INDEX(lbd_pos{kk},{i})-IF(INDEX(lbd_type,{i})={T_QS},INDEX(lbd_neg{kk},{i}),0))')(k),
         MONEY) for k in range(1, 13)])
    for r_ in range(x, x + N_CAT):
        auto(ws, r_, 'B', f'=IF(${hc}{r_}=0,"",SUM(D{r_}:O{r_}))', MONEY)
    lined(ws, f'A{x}:O{x + N_CAT - 1}', f'${hc}{x}>0')
    x += N_CAT
    rows['oth1'] = x - 1
    line('un_in', '没分类的收入（待查）', lambda i: (f'SUMIFS(zjm_v,zjm_ci,"<=0",zjm_v,">0",zjm_mi,{ym(i)}{cond})'
                                                f'+SUMIFS(zjm_v,zjm_ct,{T_NZ},zjm_pe,0,zjm_v,">0",zjm_mi,{ym(i)}{cond})'))
    line('inc', '收入合计', lambda i: (f'{CL(3 + i)}{rows["new"]}+{CL(3 + i)}{rows["old"]}+SUM({CL(3 + i)}{rows["oth0"]}:{CL(3 + i)}{rows["oth1"]})'
                                    f'+{CL(3 + i)}{rows["un_in"]}'), bold=True)
    x += 1
    rows['exp0'] = x
    hc2 = 'R'
    listing(ws, x, N_CAT, 'lbd_cE', hc2, [('A', lambda i: f'"  "&INDEX(lbd_name,{i})', None)] + [
        (CL(3 + k), (lambda kk: lambda i: f'IF(选月<{kk},"",INDEX(lbd_neg{kk},{i})-IF(INDEX(lbd_type,{i})={T_WL},0,INDEX(lbd_pos{kk},{i})))')(k),
         MONEY) for k in range(1, 13)])
    for r_ in range(x, x + N_CAT):
        auto(ws, r_, 'B', f'=IF(${hc2}{r_}=0,"",SUM(D{r_}:O{r_}))', MONEY)
    lined(ws, f'A{x}:O{x + N_CAT - 1}', f'${hc2}{x}>0')
    x += N_CAT
    rows['exp1'] = x - 1
    line('un_out', '没分类的支出（待查）', lambda i: (f'-SUMIFS(zjm_v,zjm_ci,"<=0",zjm_v,"<0",zjm_mi,{ym(i)}{cond})'
                                                 f'-SUMIFS(zjm_v,zjm_ct,{T_NZ},zjm_pe,0,zjm_v,"<0",zjm_mi,{ym(i)}{cond})'))
    line('exp', '支出合计（不含借款）', lambda i: f'SUM({CL(3 + i)}{rows["exp0"]}:{CL(3 + i)}{rows["exp1"]})+{CL(3 + i)}{rows["un_out"]}', bold=True)
    line('gap', '资金缺口（正数＝够付）', lambda i: f'{CL(3 + i)}{rows["inc"]}-{CL(3 + i)}{rows["exp"]}', bold=True)
    for k in range(4, 16):
        c_ = CL(k)
        cf_bad(ws, f'{c_}{rows["gap"]}', f'AND(ISNUMBER({c_}{rows["gap"]}),{c_}{rows["gap"]}<0)')
    cf_bad(ws, f'B{rows["gap"]}', f'B{rows["gap"]}<0')
    x += 1
    line('loan', '借款（借进来－还掉的）', lambda i: f'SUMIFS(lbd_pos{i},lbd_type,{T_JK})-SUMIFS(lbd_neg{i},lbd_type,{T_JK})')
    line('owner', '老板（投入－取款）', lambda i: (f'SUMIFS(lbd_pos{i},lbd_type,{T_TR})+SUMIFS(lbd_pos{i},lbd_type,{T_TQ})'
                                               f'-SUMIFS(lbd_neg{i},lbd_type,{T_TR})-SUMIFS(lbd_neg{i},lbd_type,{T_TQ})'))
    ws.column_dimensions[hc].hidden = True
    ws.column_dimensions[hc2].hidden = True
    ROWS['szn'] = rows
    landscape(ws)
    ws.print_title_rows = '4:4'


# ===================================================================== 资产负债表
def build_zcb(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=报_帐套名称&" · 资产负债表（"&期间&"末）"', 'F')
    note(ws, '期末＝首页选的那个月底；年初＝那一年 1 月 1 日（开账那一年＝开账那天）。' + ('几家公司合计。' if MULTI else '')
             + '往来按每个单位分：客户欠我们的是应收、先收的是预收；欠供应商的是应付、先付的是预付。最后一行核对是 0 才对。', 'F', height=36)
    heads(ws, 4, 'A', ['资产', '期末', '年初', '负债和所有者权益', '期末', '年初'])
    widths(ws, {'A': 30, 'B': 16, 'C': 16, 'D': 32, 'E': 16, 'F': 16})
    ws.freeze_panes = 'A5'
    s = lambda k, sfx: f'SUM(wld_{k}{sfx})'
    pc = lambda t: f'SUMPRODUCT((zhd_type<>6)*zhd_bal{t})+SUMPRODUCT((zhd_type=6)*(zhd_bal{t}>0)*zhd_bal{t})'
    pneg = lambda t: f'-SUMPRODUCT((zhd_type=6)*(zhd_bal{t}<0)*zhd_bal{t})'
    QQ = lambda acct, t, ent=None: (QE if t == 'E' else QB)(acct, ent)
    pos0 = lambda acct, t: f'MAX(0,{QQ(acct, t, 0)})'
    neg0 = lambda acct, t: f'MAX(0,-({QQ(acct, t, 0)}))'
    fap = lambda t, sgn: (f'SUMPRODUCT((zcm_fap{t}{">" if sgn > 0 else "<"}0)*zcm_fap{t})' if HAS_FA else '0')
    assets = [
        ('cash', '货币资金', lambda t: pc(t)),
        ('ar', '应收账款', lambda t: s('ar', t)),
        ('pp', '预付账款', lambda t: s('pp', t)),
        ('oar', '其他应收款', lambda t: (f'{s("oh", t)}+SUMPRODUCT((wld_o{t}>0)*wld_o{t})+SUMPRODUCT((wld_l{t}>0)*wld_l{t})+{pos0(OTH, t)}'
                                         f'+{pos0(LOAN, t)}+{fap(t, 1)}+MAX(0,{QQ(SUSP, t)})')),
        ('susp_a', '  其中：待查（收支类别没选对的钱）', lambda t: f'MAX(0,{QQ(SUSP, t)})'),
        ('inv', '存货', lambda t: f'{QQ(INVM, t)}+{QQ(INVP, t)}+{QQ(WIP, t)}'),
        ('prep', '待摊费用', lambda t: f'SUMPRODUCT((lbd_prep{t}>0)*lbd_prep{t})+{pos0(PREP, t)}'),
        ('fav', '固定资产原值', lambda t: QQ(FAV, t)),
        ('fad', '减：累计折旧', lambda t: f'-({QQ(FAD, t)})'),
        ('fan', '固定资产净值', None),
        ('ota', '其他资产', lambda t: QQ(OTA, t)),
    ]
    liabs = [
        ('loan', '短期借款', lambda t: f'-SUMPRODUCT((wld_l{t}<0)*wld_l{t})+{neg0(LOAN, t)}'),
        ('ap', '应付账款', lambda t: s('ap', t)),
        ('pre', '预收账款', lambda t: s('pre', t)),
        ('oap', '其他应付款', lambda t: (f'{s("ol", t)}-SUMPRODUCT((wld_o{t}<0)*wld_o{t})+{neg0(OTH, t)}+{pneg(t)}-{fap(t, -1)}'
                                         f'+MAX(0,-({QQ(SUSP, t)}))')),
        ('susp_l', '  其中：待查（收支类别没选对的钱）', lambda t: f'MAX(0,-({QQ(SUSP, t)}))'),
        ('acc', '预提费用', lambda t: f'-SUMPRODUCT((lbd_prep{t}<0)*lbd_prep{t})+{neg0(PREP, t)}'),
        ('tax', '应交税费', lambda t: f'-({QQ(TAX, t)})'),
        ('otl', '其他负债', lambda t: f'-({QQ(OTL, t)})'),
        ('liab', '负债合计', None),
        ('cap', '实收资本', lambda t: f'-({QQ(CAP, t)})'),
        ('open', '未分配利润（开账时倒算）', lambda t: f'-({QQ(OPEN, t)})'),
        ('pl', '开账以来的利润', lambda t: f'-({(QE if t == "E" else QB)([(">=", 41)])})'),
        ('draw', '减：老板取款', lambda t: QQ(DRAW, t)),
        ('eq', '所有者权益合计', None),
    ]
    rows = {}
    x = 5
    for key, lab, fn in assets:
        rows[key] = x
        (total if fn is None else plain)(ws, x, 'A', lab)
        for c_, t in (('B', 'E'), ('C', 'B')):
            if fn:
                auto(ws, x, c_, f'={fn(t)}', MONEY)
        x += 1
    rows['a_tot'] = x
    y = 5
    for key, lab, fn in liabs:
        rows[key] = y
        (total if fn is None else plain)(ws, y, 'D', lab)
        for c_, t in (('E', 'E'), ('F', 'B')):
            if fn:
                auto(ws, y, c_, f'={fn(t)}', MONEY)
        y += 1
    rows['l_tot'] = max(x, y)
    a = rows
    for c_ in 'BC':
        total(ws, a['fan'], c_, f'={c_}{a["fav"]}-{c_}{a["fad"]}', MONEY)
    for c_ in 'EF':
        total(ws, a['liab'], c_, f'=SUM({c_}{a["loan"]}:{c_}{a["otl"]})-{c_}{a["susp_l"]}', MONEY)
        total(ws, a['eq'], c_, f'={c_}{a["cap"]}+{c_}{a["open"]}+{c_}{a["pl"]}-{c_}{a["draw"]}', MONEY)
    xt = rows['l_tot'] + 1
    rows['tot'] = xt
    total(ws, xt, 'A', '资产合计')
    total(ws, xt, 'D', '负债和所有者权益合计')
    for c_ in 'BC':
        total(ws, xt, c_, f'={c_}{a["cash"]}+{c_}{a["ar"]}+{c_}{a["pp"]}+{c_}{a["oar"]}+{c_}{a["inv"]}+{c_}{a["prep"]}+{c_}{a["fan"]}+{c_}{a["ota"]}',
              MONEY)
    for c_ in 'EF':
        total(ws, xt, c_, f'={c_}{a["liab"]}+{c_}{a["eq"]}', MONEY)
    rows['chk'] = xt + 1
    plain(ws, xt + 1, 'A', '核对（资产－负债－所有者权益，0 才对）')
    for c_, c2 in (('B', 'E'), ('C', 'F')):
        auto(ws, xt + 1, c_, f'=ROUND({c_}{xt}-{c2}{xt},2)', MONEY)
    cf_bad(ws, f'B{xt + 1}:C{xt + 1}', f'ABS(B{xt + 1})>0.005')
    ROWS['bs'] = rows
    landscape(ws, portrait=True)


# ===================================================================== 费用明细
def build_fym(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, f'=公司名&" · 费用明细（"&选年&"年，按归属月份）"', 'P')
    note(ws, '每个费用、其他收入类别每个月多少（权责：按归属月份，费用登记分摊的按月摊；跟资金台帐付钱的月份不一定一样）。下面另列折旧、坏账、'
             '进货运费、盘亏这些不是收支类别的。', 'P', height=32)
    heads(ws, 4, 'A', ['类别', '利润表项目', '本年累计'])
    mon_hdr(ws, 4, 4)
    widths(ws, {'A': 22, 'B': 13, 'C': 15})
    for i in range(12):
        ws.column_dimensions[CL(4 + i)].width = 12
    ws.freeze_panes = 'D5'
    x = 5
    hc = 'Q'
    total(ws, x, 'A', '合计（费用）')
    rows = {'tot': x}
    x += 1
    rows['l0'] = x
    pl_names = '"' + '","'.join(PL_ITEMS) + '"'
    listing(ws, x, N_CAT, 'lbd_cF', hc, [
        ('A', lambda i: f'INDEX(lbd_name,{i})&""', None),
        ('B', lambda i: f'INDEX(ctm_plname,{i})&""', None),
        ('P', lambda i: f'INDEX(lbd_type,{i})', INT),
        ('C', lambda i: f'INDEX(lbd_accY,{i})', MONEY)] + [
        (CL(3 + k), (lambda kk: lambda i: f'IF(选月<{kk},"",INDEX(lbd_acc{kk},{i}))')(k), MONEY) for k in range(1, 13)])
    lined(ws, f'A{x}:O{x + N_CAT - 1}', f'${hc}{x}>0')
    x += N_CAT
    rows['l1'] = x - 1
    x += 1
    rows['sp0'] = x
    section(ws, x, '不是收支类别的（自动算的）', 'A')
    x += 1
    specials = [(E_DEP, '折旧费', [SELL, ADM, MFG, PROJ]), (E_BAD, '坏账损失', [ADM]), (E_DISP, '资产处置损益', [NOE]),
                (E_FEE, '进货运费及差价', [OCOST]), (E_ADJ, '盘亏报损（盘盈为负）', [OCOST]), (E_REB, '采购返利减免', [OCOST])]
    if KT_EXTRA:
        specials.append((E_USE, '物料领用', [OCOST]))
    if HAS_PROD:
        specials.append((E_ALLOC, '制造费用分到产品（转进存货，负数）', [MFG]))
    if HAS_PROJ:
        specials += [(E_PMAT, '项目材料（采购、领用）', [PROJ]), (E_P0, '开账前已发生的项目成本', [PROJ])]
    for ent, lab, accts in specials:
        plain(ws, x, 'A', lab)
        fm = lambda m: '+'.join(f'({Q(a, ent=ent, m=m)})' for a in accts)
        for i in range(1, 13):
            auto(ws, x, CL(3 + i), f'=IF(选月<{i},"",IF(AND({ym(i)}>=1,{ym(i)}<={N_MON}),{fm(ym(i))},0))', MONEY)
        auto(ws, x, 'C', f'=SUM(D{x}:O{x})', MONEY)
        rows[f'sp{ent}'] = x
        x += 1
    ws.column_dimensions[hc].hidden = True
    ws.column_dimensions['P'].hidden = True
    for c_ in ['C'] + [CL(3 + i) for i in range(1, 13)]:
        l0, l1 = rows['l0'], rows['l1']
        total(ws, rows['tot'], c_, f'=SUMIF($P{l0}:$P{l1},{T_FY},{c_}{l0}:{c_}{l1})', MONEY)
    ROWS['fym'] = rows
    landscape(ws)
    ws.print_title_rows = '4:4'
