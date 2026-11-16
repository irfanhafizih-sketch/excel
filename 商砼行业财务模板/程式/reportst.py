"""Build the 商砼 report book (商砼-2_报表本.xlsx): 首页, 利润表, 资产负债表, 方量统计, 单方成本, 项目毛利, 运距分析 (this file),
原材料进销存, 车辆分析, 应收账款, 客户对账单, 供应商对账单, 应付账款, 工资汇总, 折旧摊销, 资金汇总, 使用说明 (reportst2), and the hidden
底稿 (ledgerst*). ext=True: formulas point at the entry book through an external link ('[1]sheet'!); ext=False: local refs (merged
test copy)."""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from rbasest import *
import ledgerst
import ledgerst2
import reportst2

TABS = {HOME: TAB_NAVY, LR: TAB_BLUE, ZC: TAB_BLUE, FL: TAB_GREEN, DF: TAB_GREEN, XMM: TAB_GREEN, YJ: TAB_GREEN, WZ: TAB_ORANGE,
        CLF: TAB_ORANGE, YS: TAB_PURPLE, KDZ: TAB_PURPLE, GDZ: TAB_PURPLE, YF: TAB_PURPLE, GZH: TAB_ORANGE, ZJT: TAB_ORANGE, ZJH: TAB_PURPLE,
        SM: TAB_GRAY}


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS), set(REPORT_SHEETS) & set(ENTRY_SHEETS)
    r = R(ext)
    s = {}
    for n in REPORT_SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    home_names(s[HOME], r)
    reportst2.statement_names(s[KDZ], s[GDZ], r)
    ledgerst.build_pbd(s[PBD], r)
    ledgerst.build_wld(s[WLD], r)
    ledgerst.build_fhd(s[FHD], r)
    ledgerst.build_ydd(s[YDD], r)
    ledgerst2.build_xmd(s[XMD], r)
    ledgerst2.build_wlg(s[WLG], r)
    ledgerst2.build_cld(s[CLD], r)
    ledgerst2.build_zcd(s[ZCD], r)
    ledgerst2.build_zhd(s[ZHD], r)
    ledgerst2.build_dzd(s[DZD], r)
    build_lr(s[LR], r)
    build_zc(s[ZC], r)
    build_fl(s[FL], r)
    build_df(s[DF], r)
    build_xmm(s[XMM], r)
    build_yj(s[YJ], r)
    reportst2.build_wz(s[WZ], r)
    reportst2.build_clf(s[CLF], r)
    reportst2.build_ys(s[YS], r)
    reportst2.build_kdz(s[KDZ], r)
    reportst2.build_gdz(s[GDZ], r)
    reportst2.build_yf(s[YF], r)
    reportst2.build_gzh(s[GZH], r)
    reportst2.build_zjt(s[ZJT], r)
    reportst2.build_zjh(s[ZJH], r)
    reportst2.build_sm(s[SM], r)
    build_home(s[HOME], r)
    for n in VISIBLE:
        if n not in (HOME, SM):
            widen(s[n])
    for n in REPORT_SHEETS:
        cf_first(s[n])
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def widen(ws):
    """money columns at least 15 wide, quantity columns 12: a plant's yearly figures run to 8 digits (12,345,678.90), bold totals
    need one more (LibreOffice shows ### otherwise)"""
    need = {}
    for row in ws.iter_rows(min_row=4, max_row=ws.max_row):
        for c in row:
            if c.value is None:
                continue
            nf = c.number_format
            w = 15 if nf in (MONEY, UNIT) else 12 if nf in (VOLN, NUM, QTY) else 0
            if w:
                need[c.column_letter] = max(need.get(c.column_letter, 0), w)
    for col_, w in need.items():
        d = ws.column_dimensions[col_]
        if not d.hidden and (d.width or 0) < w:
            d.width = w


def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def cf_first(ws):
    """LibreOffice applies only one conditional format to a cell (the first block that covers it); Excel and WPS apply all of them.
    Put each highlight block that lies inside a border-only block ahead of it, give its rules the border too: every app then shows
    the same thing."""
    items = list(ws.conditional_formatting._cf_rules.items())
    if len(items) < 2:
        return
    border_only = []
    for cf, rules in items:
        if all(getattr(x.dxf, 'border', None) is not None and getattr(x.dxf, 'fill', None) is None and
               getattr(x.dxf, 'font', None) is None for x in rules):
            border_only.append(cf)
    if not border_only:
        return
    hi = [(cf, rules) for cf, rules in items if cf not in border_only]
    bo = [(cf, rules) for cf, rules in items if cf in border_only]
    for cf, rules in hi:
        for x in rules:
            if x.dxf is not None and x.dxf.border is None:
                x.dxf.border = BORDER
    ws.conditional_formatting._cf_rules.clear()
    for cf, rules in hi + bo:
        ws.conditional_formatting._cf_rules[cf] = rules


def top(ws, text, last, note_text=None, note_h=40):
    title(ws, f'=公司名&" · {text}（"&期间&"）"', last)
    if note_text:
        note(ws, note_text, last, height=note_h)


def mon_hdr(ws, row, col0):
    """12 month headers: 1月 … 12月 of the year picked on 首页"""
    for i in range(12):
        head(ws, row, col0 + i, f'{i + 1}月')


def ym(i):
    """月序 of month i (1..12) of the year picked on 首页"""
    return f'(年初月序+{i - 1})'


def at_m(name, i):
    """value of a 月度底稿 column in month i of the year (0 outside the book's months)"""
    return f'IF(AND({ym(i)}>=1,{ym(i)}<={N_MON}),INDEX({name},{ym(i)}),0)'


def div(a, b):
    return f'IF(ABS({b})<0.000001,"",({a})/({b}))'


def period_pick(ws, cell, name):
    """B3 本月／本年 selector of a sheet (empty = 本月); name = 1 本月, 2 本年"""
    c = inp(ws, int(cell[1:]), cell[0], None)
    d = DataValidation(type='list', formula1='"本月,本年"', allow_blank=True)
    ws.add_data_validation(d)
    d.add(cell)
    hidden_names(ws, [(name, f"=IF(TRIM('{ws.title}'!${cell[0]}${cell[1:]}&\"\")=\"本年\",2,1)", INT)], 'AY', 'AZ', row0=2)
    return c


def listing(ws, r0, n, cum, hc, specs, flag_cols=None):
    """k-th row (r0 + k − 1) shows the 底稿 row whose running count `cum` reaches k. specs: (col, fn(idx) → formula body | 'K', fmt)."""
    for k in range(1, n + 1):
        x = r0 + k - 1
        helper(ws, x, hc, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hc}{x}'
        for col_, fn, fmt in specs:
            body = f'{k}' if fn == 'K' else fn(i)
            auto(ws, x, col_, f'=IF({i}=0,"",{body})', fmt)
    ws.column_dimensions[hc].hidden = True


# ===================================================================== 利润表
def build_lr(ws, r):
    last = 'O'
    top(ws, '利润表', last, '内账口径（含税；增值税、附加按实际交的记税金及附加）。收入按发货汇总的结算金额（混凝土、泵送、超距、其他加价）、应收调整的方量差价差折让；'
                         '原材料按配合比的理论消耗×当月加权单价，盘点出来的损耗另一行；生产、运输、泵送是营业成本，管理、销售、财务费用和税金及附加是期间费用。'
                         '本年＝1 月到选的月份；右边是选的年份每个月。', note_h=44)
    widths(ws, {'A': 36, 'B': 15, 'C': 15})
    for i in range(12):
        ws.column_dimensions[CL(4 + i)].width = 13
    heads(ws, 4, 'A', ['项目', '本月', '本年累计'], height=30)
    mon_hdr(ws, 4, 4)
    ws.freeze_panes = 'B5'
    for i, (k, lab) in enumerate(PL_LINES):
        rr = 5 + i
        bold = k in SUBTOTALS
        (total if bold else plain)(ws, rr, 'A', lab)
        nmk = f'ydd_{k}'
        cells = {'B': '=' + at_now(nmk), 'C': '=' + year_sum(nmk)}
        for j in range(12):
            cells[CL(4 + j)] = '=' + at_m(nmk, j + 1)
        for col_, v in cells.items():
            (total if bold else auto)(ws, rr, col_, v, MONEY)
        ROWS[f'lr_{k}'] = rr
    rr = 5 + len(PL_LINES) + 1
    plain(ws, rr, 'A', '毛利率')
    auto(ws, rr, 'B', '=' + div(f'B{ROWS["lr_gp"]}', f'B{ROWS["lr_rev"]}'), RATE)
    auto(ws, rr, 'C', '=' + div(f'C{ROWS["lr_gp"]}', f'C{ROWS["lr_rev"]}'), RATE)
    for j in range(12):
        col_ = CL(4 + j)
        auto(ws, rr, col_, '=' + div(f'{col_}{ROWS["lr_gp"]}', f'{col_}{ROWS["lr_rev"]}'), RATE)
    ROWS['lr_gpr'] = rr
    landscape(ws)
    ws.print_area = f'A1:{last}{rr}'


# ===================================================================== 资产负债表
BS_ROWS = [
    ('h', '资产'), ('cash', '货币资金'), ('bill', '应收票据（承兑汇票）'), ('ar', '应收账款'), ('pre', '预付账款'), ('oar', '其他应收款'),
    ('chk_a', '待查（资金流水分不了类、付出去的）'), ('inv', '存货—原材料'), ('off', '抵债资产（以房抵款、以物抵款）'),
    ('ppd', '待摊费用（费用登记已登记没摊完）'), ('fa_c', '固定资产原值'), ('fa_a', '　减：累计折旧'), ('fa_n', '　固定资产净值'),
    ('ltp', '长期待摊费用'), ('ta', '资产合计'),
    ('h2', '负债'), ('ap', '应付账款'), ('adv', '预收账款'), ('wage', '应付职工薪酬'), ('wh', '代扣社保个税'), ('eqp', '应付设备款'),
    ('loan', '借款'), ('oap', '其他应付款'), ('acc', '预提费用（费用登记先摊了还没登记的）'), ('chk_l', '待查（资金流水分不了类、收进来的）'),
    ('tl', '负债合计'), ('h3', '所有者权益'), ('cap', '实收资本'), ('re', '未分配利润'), ('te', '所有者权益合计'), ('tle', '负债和所有者权益合计'),
    ('chk', '核对（资产－负债－所有者权益，应该是 0）')]
BS_ASSET = ['cash', 'bill', 'ar', 'pre', 'oar', 'chk_a', 'inv', 'off', 'ppd', 'fa_n', 'ltp']
BS_LIAB = ['ap', 'adv', 'wage', 'wh', 'eqp', 'loan', 'oap', 'acc', 'chk_l']


def bs_values(r, col_, n, which, rowof):
    """formulas of every 资产负债表 line for one column: n = the 月序 cell (0 = 开账), which = '0' / 's' / 'e' (开账、年初、月末
    columns of the 底稿 sheets)"""
    W = lambda k: f'wlg_{k}'
    hcol, ocol = {'0': ('h0', 'oo'), 's': ('hs', 'os'), 'e': ('he', 'oe')}[which]
    acct = {'0': 'zhd_open', 's': 'zhd_bs', 'e': 'zhd_be'}[which]
    inb, accd = {'0': ('zcd_in0', 'zcd_acc0'), 's': ('zcd_ins', 'zcd_accs'), 'e': ('zcd_ine', 'zcd_acce')}[which]
    pos = lambda cond, x: f'SUMPRODUCT(({cond})*({x}>0)*{x})'
    neg = lambda cond, x: f'SUMPRODUCT(({cond})*({x}<0)*-{x})'
    qc = lambda it: f'SUMIFS({r.qc("amt")},{r.qc("it")},{it},{r.qc("ok")},1)'
    zjsum = lambda eff: f'SUMIFS({r.zj("net")},{r.zj("eff")},{eff},{upto(r.zj("mi"), n)})'
    pend = f'(-SUMIFS({r.zj("net")},{r.zj("eff")},0,{r.zj("ok")},1,{upto(r.zj("mi"), n)}))'          # paid out unknown = positive
    ppd = f'(SUMIFS({r.fy("ae")},{upto(r.fy("mi"), n)})-IF({n}<1,0,INDEX(ydd_cFA,MIN({n},最后月序号))))'
    fy_np = f'SUMIFS({r.fy("ae")},{r.fy("p_i")},0,{upto(r.fy("mi"), n)})'
    eq = (f'({qc(4)}+SUMPRODUCT((zcd_isnew=1)*(zcd_acq<={n})*zcd_cost)-SUMPRODUCT((zcd_di<={n})*zcd_damt)'
          f'+{zjsum(CT["购置资产"])})')
    v = {
        'cash': f'SUMIFS({acct},zhd_type_i,"<>5",zhd_type_i,"<>6",zhd_ok,1)+{pos("zhd_type_i=6", acct)}',
        'bill': f'SUMIFS({acct},zhd_type_i,5,zhd_ok,1)',
        'ar': pos(f'{W("type_i")}=1', W(hcol)),
        'pre': pos(f'{W("type_i")}=2', W(hcol)),
        'chk_a': f'MAX(0,{pend})',
        'inv': {'0': 'SUM(wld_oa)', 's': 'SUM(wld_as)', 'e': 'SUM(wld_ae)'}[which],
        'off': f'{qc(7)}+SUMIFS({r.tz("off")},{upto(r.tz("mi"), n)})-{zjsum(CT["抵债资产变现"])}',
        'ppd': f'MAX(0,{ppd})',
        'fa_c': f'SUMPRODUCT((zcd_src=1)*({inb}=1)*zcd_cost)',
        'fa_a': f'SUMPRODUCT((zcd_src=1)*({inb}=1)*{accd})',
        'ltp': f'SUMPRODUCT((zcd_src=2)*({inb}=1)*(zcd_cost-{accd}))',
        'ap': neg(f'{W("type_i")}=2', W(hcol)),
        'adv': neg(f'{W("type_i")}=1', W(hcol)),
        'wage': f'{qc(1)}+SUMIFS({r.gz("net")},{upto(r.gz("mi"), n)})+{zjsum(CT["发工资"])}',
        'wh': f'{qc(2)}+SUMIFS({r.gz("wh")},{upto(r.gz("mi"), n)})+{zjsum(CT["缴社保个税"])}',
        'eqp': f'MAX(0,{eq})',
        'loan': f'{qc(3)}+{zjsum(CT["借款"])}',
        'acc': f'MAX(0,-{ppd})',
        'chk_l': f'MAX(0,-{pend})',
        'cap': f'{qc(8)}+{zjsum(CT["股东投入"])}',
    }
    v['oar'] = f'{pos(W("type_i") + ">=3", W(hcol))}+{pos("1", W(ocol))}+{qc(5)}+MAX(0,-{eq})'
    v['oap'] = f'{neg(W("type_i") + ">=3", W(hcol))}+{neg("1", W(ocol))}+{qc(6)}+{fy_np}+{neg("zhd_type_i=6", acct)}'
    v['fa_n'] = f'{col_}{rowof["fa_c"]}-{col_}{rowof["fa_a"]}'
    v['ta'] = '+'.join(f'{col_}{rowof[k]}' for k in BS_ASSET)
    v['tl'] = '+'.join(f'{col_}{rowof[k]}' for k in BS_LIAB)
    v['re'] = f'开账倒算+IF({n}<1,0,INDEX(ydd_cnp,{n}))+{zjsum(CT["分红取款"])}'
    v['te'] = f'{col_}{rowof["cap"]}+{col_}{rowof["re"]}'
    v['tle'] = f'{col_}{rowof["tl"]}+{col_}{rowof["te"]}'
    v['chk'] = f'ROUND({col_}{rowof["ta"]}-{col_}{rowof["tle"]},2)'
    return v


def build_zc(ws, r):
    last = 'D'
    top(ws, '资产负债表', last, '月末＝选的月份月底；年初＝选的年份 1 月 1 日（开账那一年＝开账那天）；开账＝开账那天（未分配利润按开账那天的资产－负债－实收资本倒算）。'
                            '往来按每个单位分正负：客户（所有工地加起来）欠的＝应收、多收的＝预收；供应商多付的＝预付、欠的＝应付；员工、个人、其他和押金借支＝其他应收应付。'
                            '承兑汇票账户＝应收票据；老板个人卡负数＝站里欠老板（其他应付）。最后一行核对要是 0。', note_h=58)
    widths(ws, {'A': 42, 'B': 16, 'C': 16, 'D': 16})
    heads(ws, 4, 'A', ['项目', '月末', '年初', '开账那天'], height=30)
    for col_, f in (('B', '=末序'), ('C', '=初序'), ('D', '=0')):
        helper(ws, 3, col_, f, INT)
    rowof = {k: 5 + i for i, (k, _) in enumerate(BS_ROWS)}
    ROWS.update({f'zc_{k}': v for k, v in rowof.items()})
    for col_, which in (('B', 'e'), ('C', 's'), ('D', '0')):
        vals = bs_values(r, col_, f'{col_}$3', which, rowof)
        for k, lab in BS_ROWS:
            rr = rowof[k]
            if k in ('h', 'h2', 'h3'):
                section(ws, rr, lab)
                continue
            bold = k in ('ta', 'tl', 'te', 'tle', 'chk')
            if col_ == 'B':
                (total if bold else plain)(ws, rr, 'A', lab)
            (total if bold else auto)(ws, rr, col_, '=' + vals[k], MONEY)
    rr = rowof['chk'] + 2
    plain(ws, rr, 'A', '开账倒算的未分配利润（开账那天资产－负债－实收资本）')
    auto(ws, rr, 'B', f'=D{rowof["ta"]}-D{rowof["tl"]}-D{rowof["cap"]}', MONEY)
    nm('开账倒算', f"'{ws.title}'!$B${rr}")
    ROWS['zc_open_re'] = rr
    cf_bad(ws, f'B{rowof["chk"]}:D{rowof["chk"]}', f'ABS(B{rowof["chk"]})>0.005')
    ws.freeze_panes = 'B5'
    landscape(ws, portrait=True)
    ws.print_area = f'A1:{last}{rr}'


# ===================================================================== 方量统计
FL_ROWS = [('TR', '车数（趟）', HEADS), ('V', '发货方量', VOLN), ('SV', '结算方量', VOLN), ('PV', '泵送方量', VOLN),
           ('RV1', '混凝土收入', MONEY), ('RV2', '泵送收入', MONEY), ('RV3', '超距加价收入', MONEY), ('RV4', '其他加价收入', MONEY),
           ('AMT', '结算金额合计', MONEY), ('AVG', '单方结算价（结算金额÷结算方量）', UNIT)]


def build_fl(ws, r):
    last = 'O'
    top(ws, '方量统计', last, '① 每个月的车数、方量、结算金额（发货汇总加起来）；② 每个强度等级：方量、结算金额、单方均价、单方理论材料成本（配合比×当月材料单价）、'
                           '单方材料毛利；③ 每种泵送方式。本年＝1 月到选的月份。', note_h=44)
    widths(ws, {'A': 34, 'B': 14, 'C': 14})
    for i in range(12):
        ws.column_dimensions[CL(4 + i)].width = 12
    section(ws, 3, '① 每个月', 'A')
    heads(ws, 4, 'A', ['项目', '本月', '本年累计'], height=30)
    mon_hdr(ws, 4, 4)
    rows = {}
    for i, (k, lab, fm) in enumerate(FL_ROWS):
        rr = 5 + i
        rows[k] = rr
        bold = k in ('AMT', 'V')
        (total if bold else plain)(ws, rr, 'A', lab)
        cols = ['B', 'C'] + [CL(4 + j) for j in range(12)]
        for ci, col_ in enumerate(cols):
            if k == 'AMT':
                v = '+'.join(f'{col_}{rows[x]}' for x in ('RV1', 'RV2', 'RV3', 'RV4'))
            elif k == 'AVG':
                v = div(f'{col_}{rows["AMT"]}', f'{col_}{rows["SV"]}')
            else:
                nmk = f'ydd_{k}'
                v = at_now(nmk) if ci == 0 else year_sum(nmk) if ci == 1 else at_m(nmk, ci - 1)
            (total if bold else auto)(ws, rr, col_, '=' + v, fm)
    ROWS.update({f'fl_{k}': v for k, v in rows.items()})
    # ② 强度等级
    r2 = 5 + len(FL_ROWS) + 2
    section(ws, r2, '② 每个强度等级（本年有发货的）', 'A')
    hd = ['强度等级', '本月方量', '本月结算金额', '本月单方均价', '本月单方材料成本', '本月单方材料毛利', '本年方量', '本年结算金额', '本年单方均价',
          '本年单方材料成本', '本年单方材料毛利']
    heads(ws, r2 + 1, 'A', hd, height=36)
    L0 = r2 + 2
    ROWS['fl_grade'] = L0
    mc_m = lambda i: f'IF(本月序<1,0,INDEX(pbd_U,{i},本月序))'
    vy = lambda i: f'SUMIFS({r.fh("vol")},{r.fh("p")},{i},{mrange(r.fh("mi"), "年起序", "末序")})'
    my = lambda i: (f'SUMPRODUCT((pbd_hdr>=年起序)*(pbd_hdr<=末序)*INDEX(pbd_V,{i},0)*INDEX(pbd_U,{i},0))')
    specs = [('A', lambda i: f'INDEX(pbd_name,{i})', GEN),
             ('B', lambda i: f'SUMIFS({r.fh("vol")},{r.fh("p")},{i},{r.fh("mi")},本月序)', VOLN),
             ('C', lambda i: f'SUMIFS({r.fh("amt")},{r.fh("p")},{i},{r.fh("mi")},本月序)', MONEY),
             ('D', lambda i: div(f'SUMIFS({r.fh("amt")},{r.fh("p")},{i},{r.fh("mi")},本月序)',
                                 f'SUMIFS({r.fh("svol")},{r.fh("p")},{i},{r.fh("mi")},本月序)'), UNIT),
             ('E', lambda i: mc_m(i), UNIT),
             ('F', lambda i: f'IF(N(D{{row}})=0,"",D{{row}}-E{{row}})', UNIT),
             ('G', lambda i: vy(i), VOLN),
             ('H', lambda i: f'SUMIFS({r.fh("amt")},{r.fh("p")},{i},{mrange(r.fh("mi"), "年起序", "末序")})', MONEY),
             ('I', lambda i: div(f'SUMIFS({r.fh("amt")},{r.fh("p")},{i},{mrange(r.fh("mi"), "年起序", "末序")})',
                                 f'SUMIFS({r.fh("svol")},{r.fh("p")},{i},{mrange(r.fh("mi"), "年起序", "末序")})'), UNIT),
             ('J', lambda i: div(my(i), vy(i)), UNIT),
             ('K', lambda i: f'IF(N(I{{row}})=0,"",I{{row}}-J{{row}})', UNIT)]
    hc = 'Q'
    for k in range(1, N_PR + 1):
        x = L0 + k - 1
        helper(ws, x, hc, f'=IFERROR(MATCH({k},pbd_kk,0),0)', INT)
        i = f'${hc}{x}'
        for col_, fn, fmt in specs:
            body = fn(i).replace('{row}', str(x))
            auto(ws, x, col_, f'=IF({i}=0,"",{body})', fmt)
    ws.column_dimensions[hc].hidden = True
    lined(ws, f'A{L0}:K{L0 + N_PR - 1}', f'${hc}{L0}>0')
    # ③ 泵送方式
    r3 = L0 + N_PR + 1
    section(ws, r3, '③ 每种泵送方式', 'A')
    heads(ws, r3 + 1, 'A', ['泵送方式', '本月方量', '本月泵送收入', '本月单方泵送价', '本年方量', '本年泵送收入', '本年单方泵送价'], height=36)
    for k in range(1, N_PM + 1):
        x = r3 + 1 + k
        nm_ = f'INDEX({r.pm("name")},{k})'
        okp = f'AND(TRIM({nm_}&"")<>"",N(INDEX({r.pm("first")},{k}))=1)'
        vm = f'SUMIFS({r.fh("vol")},{r.fh("pm")},{k},{r.fh("mi")},本月序)'
        am = f'SUMIFS({r.fh("rv2")},{r.fh("pm")},{k},{r.fh("mi")},本月序)'
        vyy = f'SUMIFS({r.fh("vol")},{r.fh("pm")},{k},{mrange(r.fh("mi"), "年起序", "末序")})'
        ayy = f'SUMIFS({r.fh("rv2")},{r.fh("pm")},{k},{mrange(r.fh("mi"), "年起序", "末序")})'
        for col_, v, fm in (('A', f'{nm_}&""', GEN), ('B', vm, VOLN), ('C', am, MONEY), ('D', div(am, vm), UNIT), ('E', vyy, VOLN),
                            ('F', ayy, MONEY), ('G', div(ayy, vyy), UNIT)):
            auto(ws, x, col_, f'=IF({okp},{v},"")', fm)
    ROWS['fl_pump'] = r3 + 2
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{r3 + 1 + N_PM}'


# ===================================================================== 单方成本
DF_ROWS = [('V', '发货方量', VOLN, None), ('MT', '原材料（理论）', MONEY, 'V'), ('ML', '原材料盘亏', MONEY, 'V'),
           ('CC1', '生产成本（搅拌站）', MONEY, 'V'), ('CC2', '运输成本（罐车）', MONEY, 'V'), ('CC3', '泵送成本（泵车）', MONEY, 'V'),
           ('cogs', '营业成本合计', MONEY, 'V'), ('rev', '营业收入', MONEY, 'V'), ('gp', '毛利', MONEY, 'V'),
           ('per', '期间费用（销售、管理、财务、税金）', MONEY, 'V'), ('np', '净利润', MONEY, 'V')]


def build_df(ws, r):
    last = 'O'
    top(ws, '单方成本', last, '每一项都按发货方量算单方（÷发货方量）；泵送的另外看每泵送方。① 每个月的金额和单方；② 选的月份每个成本中心按性质（人工、燃料动力、维修配件、'
                           '折旧摊销、外雇、其他）。本年＝1 月到选的月份。', note_h=44)
    widths(ws, {'A': 34, 'B': 14, 'C': 14})
    for i in range(12):
        ws.column_dimensions[CL(4 + i)].width = 12
    section(ws, 3, '① 每个月（上面金额，下面每方）', 'A')
    heads(ws, 4, 'A', ['项目', '本月', '本年累计'], height=30)
    mon_hdr(ws, 4, 4)
    cols = ['B', 'C'] + [CL(4 + j) for j in range(12)]
    val = lambda key, ci: (at_now(f'ydd_{key}') if ci == 0 else year_sum(f'ydd_{key}') if ci == 1 else at_m(f'ydd_{key}', ci - 1))
    rows = {}
    rr = 5
    for k, lab, fm, _ in DF_ROWS:
        rows[k] = rr
        bold = k in ('cogs', 'gp', 'np')
        (total if bold else plain)(ws, rr, 'A', lab)
        for ci, col_ in enumerate(cols):
            if k == 'per':
                v = '+'.join(val(x, ci) for x in ('e1', 'e2', 'e3', 'e4'))
            else:
                v = val(k, ci)
            (total if bold else auto)(ws, rr, col_, '=' + v, fm)
        rr += 1
    rr += 1
    section(ws, rr, '每方（按发货方量）', 'A')
    rr += 1
    for k, lab, fm, base in DF_ROWS:
        if base is None:
            continue
        rows['u_' + k] = rr
        bold = k in ('cogs', 'gp', 'np')
        (total if bold else plain)(ws, rr, 'A', f'单方{lab}')
        for col_ in cols:
            (total if bold else auto)(ws, rr, col_, '=' + div(f'{col_}{rows[k]}', f'{col_}{rows[base]}'), UNIT)
        rr += 1
    rows['u_pump'] = rr
    plain(ws, rr, 'A', '每泵送方的泵送成本（泵送成本÷泵送方量）')
    for ci, col_ in enumerate(cols):
        auto(ws, rr, col_, '=' + div(val('CC3', ci), val('PV', ci)), UNIT)
    rr += 1
    rows['u_pumprev'] = rr
    plain(ws, rr, 'A', '每泵送方的泵送收入')
    for ci, col_ in enumerate(cols):
        auto(ws, rr, col_, '=' + div(val('RV2', ci), val('PV', ci)), UNIT)
    ROWS.update({f'df_{k}': v for k, v in rows.items()})
    # ② 本月 成本中心×性质
    r2 = rr + 2
    section(ws, r2, '② 选的月份：每个成本中心按性质', 'A')
    heads(ws, r2 + 1, 'A', ['性质'] + USES + ['合计', '生产每方', '运输每方', '泵送每泵送方'], height=36)
    for n_ in range(1, N_NAT + 2):
        x = r2 + 1 + n_
        lab = NATURES[n_ - 1] if n_ <= N_NAT else '合计'
        (total if n_ > N_NAT else plain)(ws, x, 'A', lab)
        for c_ in range(1, 6):
            col_ = CL(1 + c_)
            v = at_now(f'ydd_K{c_}{n_}') if n_ <= N_NAT else at_now(f'ydd_CC{c_}')
            (total if n_ > N_NAT else auto)(ws, x, col_, '=' + v, MONEY)
        (total if n_ > N_NAT else auto)(ws, x, 'G', f'=SUM(B{x}:F{x})', MONEY)
        (total if n_ > N_NAT else auto)(ws, x, 'H', '=' + div(f'B{x}', at_now('ydd_V')), UNIT)
        (total if n_ > N_NAT else auto)(ws, x, 'I', '=' + div(f'C{x}', at_now('ydd_V')), UNIT)
        (total if n_ > N_NAT else auto)(ws, x, 'J', '=' + div(f'D{x}', at_now('ydd_PV')), UNIT)
    ROWS['df_nat'] = r2 + 2
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{r2 + 2 + N_NAT}'


# ===================================================================== 项目毛利
XM_COLS = [('v', '发货方量', VOLN), ('sv', '结算方量', VOLN), ('rev', '收入（含调整）', MONEY), ('mc', '原材料（理论）', MONEY),
           ('ls', '盘亏分摊', MONEY), ('pr', '生产分摊', MONEY), ('tr', '运输分摊', MONEY), ('pu', '泵送分摊', MONEY),
           ('d1', '直接成本（填了项目的）', MONEY), ('gp', '毛利', MONEY)]


def build_xmm(ws, r):
    last = 'R'
    top(ws, '项目毛利', last, '每个工地：收入（结算金额＋应收调整的方量差价差折让）－理论材料成本（按配合比和当月单价）－盘亏（按理论材料成本分）－生产（按发货方量分）'
                           '－运输（按方公里或方量分）－泵送（按泵送方量分）－直接成本（资金流水、费用登记填了这个项目的生产、运输、泵送费用）＝毛利；'
                           '再减直接期间费用（填了项目的管理、销售费用）＝项目利润。B3 选本月或本年（空＝本月）。那个月没有发货的成本分不出去，下面单独一行。', note_h=58)
    plain(ws, 3, 'A', '期间（本月／本年）')
    period_pick(ws, 'B3', '毛利期间')
    widths(ws, {'A': 24, 'B': 16})
    for col_ in 'CDEFGHIJKLMNOPQR':
        ws.column_dimensions[col_].width = 12
    hd = ['项目', '客户', '发货方量', '结算方量', '收入（含调整）', '原材料（理论）', '盘亏分摊', '生产分摊', '运输分摊', '泵送分摊', '直接成本',
          '毛利', '毛利率', '单方收入', '单方成本', '单方毛利', '直接期间费用', '项目利润']
    # ① 合计和核对（上面）
    sel = lambda k: f'IF(毛利期间=2,SUM(xmd_{k}y),SUM(xmd_{k}m))'
    pl = lambda k: f'IF(毛利期间=2,{year_sum("ydd_" + k)},{at_now("ydd_" + k)})'
    heads(ws, 5, 'A', ['汇总', ''] + hd[2:], height=36)
    rows = {'tot': 6, 'ua': 7, 'oth': 8, 'pl': 9, 'chk': 10}
    total(ws, 6, 'A', '所有项目合计')
    for i, (k, _, fm) in enumerate(XM_COLS):
        total(ws, 6, CL(3 + i), '=' + sel(k), fm)
    total(ws, 6, 'M', '=' + div('L6', 'E6'), RATE)
    total(ws, 6, 'N', '=' + div('E6', 'C6'), UNIT)
    total(ws, 6, 'O', '=' + div('E6-L6', 'C6'), UNIT)
    total(ws, 6, 'P', '=' + div('L6', 'C6'), UNIT)
    total(ws, 6, 'Q', '=' + sel('d2'), MONEY)
    total(ws, 6, 'R', '=L6-Q6', MONEY)
    plain(ws, 7, 'A', '减：没分出去的成本（那个月没有发货、没有泵送）')
    auto(ws, 7, 'L', '=' + pl('UA'), MONEY)
    plain(ws, 8, 'A', '加：其他业务收入－其他业务成本')
    auto(ws, 8, 'L', f'={pl("r6")}-{pl("c6")}', MONEY)
    plain(ws, 9, 'A', '利润表的毛利')
    auto(ws, 9, 'L', '=' + pl('gp'), MONEY)
    total(ws, 10, 'A', '核对（合计－没分出去＋其他业务－利润表毛利，应该是 0）')
    total(ws, 10, 'L', '=ROUND(L6-L7+L8-L9,2)', MONEY)
    cf_bad(ws, 'L10', 'ABS($L$10)>0.005')
    for rr in (7, 8, 9, 10):
        ws.merge_cells(f'A{rr}:K{rr}')
    ROWS.update({f'xmm_{k}': v for k, v in rows.items()})
    # ② 每个项目
    section(ws, 12, '② 每个项目（本年有发货、有应收的）', 'A')
    heads(ws, 13, 'A', hd, height=36)
    L0 = 14
    ROWS['xmm_list'] = L0
    pick = lambda k: lambda i: f'IF(毛利期间=2,INDEX(xmd_{k}y,{i}),INDEX(xmd_{k}m,{i}))'
    specs = [('A', lambda i: f'INDEX(xmd_name,{i})', GEN), ('B', lambda i: f'INDEX(xmd_cust,{i})', GEN)]
    for j, (k, _, fm) in enumerate(XM_COLS):
        specs.append((CL(3 + j), pick(k), fm))
    hc = 'T'
    for k in range(1, N_XM + 1):
        x = L0 + k - 1
        helper(ws, x, hc, f'=IFERROR(MATCH({k},xmd_kk,0),0)', INT)
        i = f'${hc}{x}'
        for col_, fn, fmt in specs:
            auto(ws, x, col_, f'=IF({i}=0,"",{fn(i)})', fmt)
        auto(ws, x, 'M', f'=IF({i}=0,"",{div(f"L{x}", f"E{x}")})', RATE)
        auto(ws, x, 'N', f'=IF({i}=0,"",{div(f"E{x}", f"C{x}")})', UNIT)
        auto(ws, x, 'O', f'=IF({i}=0,"",{div(f"E{x}-L{x}", f"C{x}")})', UNIT)
        auto(ws, x, 'P', f'=IF({i}=0,"",{div(f"L{x}", f"C{x}")})', UNIT)
        auto(ws, x, 'Q', f'=IF({i}=0,"",{pick("d2")(i)})', MONEY)
        auto(ws, x, 'R', f'=IF({i}=0,"",L{x}-Q{x})', MONEY)
    ws.column_dimensions[hc].hidden = True
    lined(ws, f'A{L0}:R{L0 + N_XM - 1}', f'${hc}{L0}>0')
    cf_bad(ws, f'L{L0}:L{L0 + N_XM - 1}', f'AND(${hc}{L0}>0,N(L{L0})<0)')
    ws.freeze_panes = 'C14'
    landscape(ws)
    PRINT[XMM] = f"'{XMM}'!$A$1:INDEX('{XMM}'!$R$1:$R${L0 + N_XM - 1},MAX({L0},{L0}-1+MAX(xmd_kk)))"


# ===================================================================== 运距分析
YJ_COLS = [('vol', '发货方量', VOLN), ('fk', '方公里', NUM), ('avg', '平均运距（公里）', NUM), ('rev', '结算金额', MONEY), ('over', '其中超距加价', MONEY),
           ('mc', '原材料（理论）', MONEY), ('ls', '盘亏', MONEY), ('pr', '生产', MONEY), ('tr', '运输', MONEY), ('pu', '泵送', MONEY),
           ('gp', '毛利（不含直接成本）', MONEY), ('urev', '单方收入', UNIT), ('utr', '单方运输成本', UNIT), ('ugp', '单方毛利', UNIT)]


def build_yj(ws, r):
    last = CL(1 + len(YJ_COLS))
    top(ws, '运距分析', last, '按运距分段（【基础资料】① 设的分段）看方量、收入和成本：运输成本按方公里（或方量）分到每一车，运得越远单方运输成本越高；'
                           '毛利＝结算金额－原材料－盘亏－生产－运输－泵送（项目直接成本不算在这里）。B3 选本月或本年（空＝本月）。', note_h=44)
    plain(ws, 3, 'A', '期间（本月／本年）')
    period_pick(ws, 'B3', '运距期间')
    widths(ws, {'A': 22})
    for i in range(len(YJ_COLS)):
        ws.column_dimensions[CL(2 + i)].width = 13
    heads(ws, 5, 'A', ['运距（公里）'] + [h for _, h, _ in YJ_COLS], height=36)
    bands = [('-1E9', '报_分段1'), ('报_分段1', '报_分段2'), ('报_分段2', '报_分段3'), ('报_分段3', '报_分段4'), ('报_分段4', '1E9')]
    labels = ['="0～"&报_分段1', '=报_分段1&"～"&报_分段2', '=报_分段2&"～"&报_分段3', '=报_分段3&"～"&报_分段4', '=报_分段4&" 以上"']
    per = lambda rg: f'IF(运距期间=2,{mrange(rg, "年起序", "末序")},{rg},本月序)'
    for b, ((lo, hi), lab) in enumerate(zip(bands, labels)):
        x = 6 + b
        plain(ws, x, 'A', lab)
        ext = lambda k: (f'IF(运距期间=2,SUMIFS({r.fh(k)},{r.fh("km")},">"&{lo},{r.fh("km")},"<="&{hi},{mrange(r.fh("mi"), "年起序", "末序")}),'
                         f'SUMIFS({r.fh(k)},{r.fh("km")},">"&{lo},{r.fh("km")},"<="&{hi},{r.fh("mi")},本月序))')
        lc = lambda k: (f'IF(运距期间=2,SUMIFS(fhd_{k},fhd_km,">"&{lo},fhd_km,"<="&{hi},{mrange("fhd_m", "年起序", "末序")}),'
                        f'SUMIFS(fhd_{k},fhd_km,">"&{lo},fhd_km,"<="&{hi},fhd_m,本月序))')
        v = {'vol': ext('vol'), 'fk': ext('fk'), 'rev': ext('amt'), 'over': ext('rv3'), 'mc': lc('mc'), 'ls': lc('ls'), 'pr': lc('pr'),
             'tr': lc('tr'), 'pu': lc('pu')}
        cols = {k: CL(2 + i) for i, (k, _, _) in enumerate(YJ_COLS)}
        v['avg'] = div(f'{cols["fk"]}{x}', f'{cols["vol"]}{x}')
        v['gp'] = f'{cols["rev"]}{x}-' + '-'.join(f'{cols[k]}{x}' for k in ('mc', 'ls', 'pr', 'tr', 'pu'))
        v['urev'] = div(f'{cols["rev"]}{x}', f'{cols["vol"]}{x}')
        v['utr'] = div(f'{cols["tr"]}{x}', f'{cols["vol"]}{x}')
        v['ugp'] = div(f'{cols["gp"]}{x}', f'{cols["vol"]}{x}')
        for k, _, fm in YJ_COLS:
            auto(ws, x, cols[k], '=' + v[k], fm)
    x = 11
    total(ws, x, 'A', '合计')
    cols = {k: CL(2 + i) for i, (k, _, _) in enumerate(YJ_COLS)}
    for k, _, fm in YJ_COLS:
        col_ = cols[k]
        if k in ('avg',):
            v = div(f'{cols["fk"]}{x}', f'{cols["vol"]}{x}')
        elif k in ('urev', 'utr', 'ugp'):
            base = {'urev': 'rev', 'utr': 'tr', 'ugp': 'gp'}[k]
            v = div(f'{cols[base]}{x}', f'{cols["vol"]}{x}')
        else:
            v = f'SUM({col_}6:{col_}10)'
        total(ws, x, col_, '=' + v, fm)
    ROWS['yj_rows'] = 6
    ROWS['yj_cols'] = cols
    plain(ws, 13, 'A', '说明：运距是发货汇总每一行的运距（淡绿＝工程项目的运距）；分段 1 包括运距 0（没填运距的）。')
    ws.merge_cells(f'A13:{last}13')
    ws.freeze_panes = 'B6'
    landscape(ws)
    ws.print_area = f'A1:{last}13'


# ===================================================================== 首页
def build_home(ws, r):
    last = 'H'
    title(ws, '=公司名&" · 首页（"&期间&"）"', last)
    note(ws, '选年份、月份（空着＝最后一笔记录的月份），所有报表都跟着变。录入本有红字的行不算（改好就算）。这一页的数都是报表本算的，看明细到各张报表。', last, height=30)
    plain(ws, 4, 'A', '年份')
    plain(ws, 4, 'C', '月份')
    plain(ws, 4, 'E', '（空着＝最后一笔记录的月份）')
    widths(ws, {'A': 44, 'B': 16, 'C': 16, 'D': 4, 'E': 44, 'F': 16, 'G': 10, 'H': 10})
    section(ws, 6, '① 经营（本月、本年）', 'A')
    heads(ws, 7, 'A', ['项目', '本月', '本年'], height=24)
    vol = lambda f_: f_('ydd_V')
    biz = [('发货方量（方）', lambda f_: f_('ydd_V'), VOLN), ('结算方量（方）', lambda f_: f_('ydd_SV'), VOLN),
           ('营业收入', lambda f_: f_('ydd_rev'), MONEY), ('营业成本', lambda f_: f_('ydd_cogs'), MONEY), ('毛利', lambda f_: f_('ydd_gp'), MONEY),
           ('单方收入（按发货方量）', lambda f_: div(f_('ydd_rev'), vol(f_)), UNIT),
           ('单方成本（按发货方量）', lambda f_: div(f_('ydd_cogs'), vol(f_)), UNIT),
           ('单方毛利', lambda f_: div(f_('ydd_gp'), vol(f_)), UNIT),
           ('期间费用（销售、管理、财务、税金）', lambda f_: '+'.join(f_(f'ydd_{x}') for x in EXP), MONEY),
           ('净利润', lambda f_: f_('ydd_np'), MONEY)]
    for i, (lab, fn, fm) in enumerate(biz):
        rr = 8 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + fn(at_now), fm)
        auto(ws, rr, 'C', '=' + fn(year_sum), fm)
        ROWS[f'home_biz_{i}'] = rr
    section(ws, 6, '② 应收和垫资（月末）', 'E')
    heads(ws, 7, 'E', ['项目', '数'], height=24)
    ar = [('应收账款（跟资产负债表一样）', f"'{ZC}'!$B${{zc_ar}}", MONEY),
          ('各工地欠款加起来（没分到工地的收款没减）', 'SUMPRODUCT((xmd_ok=1)*(xmd_are>0)*xmd_are)', MONEY),
          ('其中：按合同已经逾期的', 'SUM(xmd_od)', MONEY),
          ('其中：一年以上的', 'SUM(xmd_b5)', MONEY),
          ('超过信用额度的工地（个）', 'SUMPRODUCT((xmd_olim>0)*1)', HEADS),
          ('超过信用额度的金额', 'SUM(xmd_olim)', MONEY),
          ('本月收工程款', 'SUMIFS(wlg_gotm,wlg_ok,1)', MONEY),
          ('本年收工程款', 'SUMIFS(wlg_goty,wlg_ok,1)', MONEY)]
    for i, (lab, f_, fm) in enumerate(ar):
        rr = 8 + i
        plain(ws, rr, 'E', lab)
        auto(ws, rr, 'F', '=' + f_.replace('{zc_ar}', str(ROWS['zc_ar'])), fm)
        ROWS[f'home_ar_{i}'] = rr
    cf_remind(ws, 'F10:F13', 'N(F10)>0')
    section(ws, 19, '③ 资金和存货（月末）', 'A')
    heads(ws, 20, 'A', ['项目', '数'], height=24)
    zr = lambda k: f"'{ZC}'!$B${ROWS['zc_' + k]}"
    money = [('货币资金', zr('cash')), ('应收票据（承兑汇票）', zr('bill')), ('原材料库存', zr('inv')), ('应付账款', zr('ap')), ('借款', zr('loan')),
             ('资产负债表核对（月末，应该是 0）', zr('chk')), ('资产负债表核对（年初，应该是 0）', f"'{ZC}'!$C${ROWS['zc_chk']}")]
    for i, (lab, f_) in enumerate(money):
        rr = 21 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + f_, MONEY)
        ROWS[f'home_money_{i}'] = rr
    cf_bad(ws, 'B26:B27', 'ABS(B26)>0.005')
    section(ws, 19, '④ 材料和成本（选的月份）', 'E')
    heads(ws, 20, 'E', ['项目', '数'], height=24)
    mat = [('本月原材料（理论）', at_now('ydd_MT'), MONEY), ('本月原材料盘亏', at_now('ydd_ML'), MONEY),
           ('盘亏占理论材料的比例', div(at_now('ydd_ML'), at_now('ydd_MT')), RATE),
           ('本月生产成本', at_now('ydd_CC1'), MONEY), ('本月运输成本', at_now('ydd_CC2'), MONEY), ('本月泵送成本', at_now('ydd_CC3'), MONEY),
           ('本月没分出去的成本', at_now('ydd_UA'), MONEY)]
    for i, (lab, f_, fm) in enumerate(mat):
        rr = 21 + i
        plain(ws, rr, 'E', lab)
        auto(ws, rr, 'F', '=' + f_, fm)
        ROWS[f'home_mat_{i}'] = rr
    # ⑤ 要处理的问题
    r5 = 30
    section(ws, r5, '⑤ 要处理的问题（录入本红字的行不算，改好就算）', 'A')
    heads(ws, r5 + 1, 'A', ['检查', '数', '说明'], height=24)
    ws.merge_cells(f'C{r5 + 1}:H{r5 + 1}')
    red = lambda sheet, col_, r1, r0=R0: (f'SUMPRODUCT((LEN({r.c(sheet, col_, r0, r1)})>0)*(LEFT({r.c(sheet, col_, r0, r1)},2)<>"注意")'
                                          f'*(LEFT({r.c(sheet, col_, r0, r1)},1)<>"（"))')
    checks = [(f'【{n_}】红字的行', red(sh, cm['tip'], r1), '到那张表看「问题提示」')
              for n_, sh, cm, r1 in ((FH, FH, FHc, FH1), (CG, CG, CGc, CG1), (PD, PD, PDc, PD1), (CY, CY, CYc, CY1), (GZ, GZ, GZc, GZ1),
                                     (ZJ, ZJ, ZJc, ZJ1), (FY, FY, FYc, FY1), (TZ, TZ, TZc, TZ1), (XM, XM, XMc, XM1), (JG, JG, JGc, JG1),
                                     (ML, ML, MLc, ML1), (PB, PB, PBc, PB1), (CLV, CLV, CLc, CL1), (YG, YG, YGc, YG1), (GZC, GZC, GDc, GZC1),
                                     (TX, TX, TXc, TX1), (DW, DW, DWc, DW1), (QC, QC, QCc, QC1))]
    checks += [
        ('【基础资料】红字（设置、账户、收支类别、泵送方式）',
         f'{red(JC, ACCc["tip"], ACC1, ACC0)}+{red(JC, CATc["tip"], CAT1, CAT0)}+{red(JC, PMc["tip"], PM1, PM0)}+'
         f'IF(LEN({r.cell(JC, "A", max(SET.values()) + 1)})>0,1,0)', '到【基础资料】看提示（① 设置下面的红字、账户、收支类别、泵送方式）'),
        ('资金流水分不了类的（待查）笔数', f'SUMIFS({r.zj("ok")},{r.zj("ok")},1,{r.zj("eff")},0)', '收支类别、往来单位、项目、对方账户、资产编号没选对；钱照样算在账户上'),
        ('原材料月末库存是负数的个数', 'SUMPRODUCT((wld_ok=1)*(wld_qe<-0.000001))', '理论消耗、盘亏比买的多：漏记采购？配合比用量太大？看【原材料进销存】'),
        ('原材料用了却没有单价的个数', 'SUMPRODUCT((wld_nc>0)*1)', '还没采购过、也没有期初金额：理论成本是 0'),
        ('配合比第 3 行的材料不在【原材料】的栏数', 'SUMPRODUCT((pbd_hn=1)*(pbd_js=0))', '那一栏不算成本（水可以不管）'),
        ('本年没分出去的成本', year_sum('ydd_UA'), '那个月没有发货、没有泵送：费用池分不到项目（照样算在利润表营业成本）'),
        ('超过信用额度的项目', 'SUMPRODUCT((xmd_olim>0)*1)', '欠款超过【工程项目】的信用额度（垫资上限）：看【应收账款】'),
        ('资产负债表核对（月末）', zr('chk'), '应该是 0'),
    ]
    for i, (lab, f_, tip) in enumerate(checks):
        rr = r5 + 2 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + f_, MONEY if '没分出去' in lab or '核对' in lab else HEADS)
        plain(ws, rr, 'C', tip)
        ws.merge_cells(f'C{rr}:H{rr}')
        if '超过信用额度' in lab:
            cf_remind(ws, f'B{rr}', f'ABS(B{rr})>0.005')
        else:
            cf_bad(ws, f'B{rr}', f'ABS(B{rr})>0.005')
        ROWS[f'home_chk_{i}'] = rr
    ROWS['home_checks'] = [lab for lab, _, _ in checks]
    ws.freeze_panes = 'A5'
    landscape(ws, portrait=True)
    ws.print_area = f'A1:{last}{r5 + 1 + len(checks)}'
