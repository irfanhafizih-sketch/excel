"""Build the report book (运输租赁矿产-2_报表本.xlsx): 首页, 利润表, 资产负债表, 版块利润, 项目利润, 项目明细 (this file), 车辆设备分析, 应收账款,
应付账款, 往来对账单, 承兑汇票, 资金汇总, 费用明细, 进销存, 折旧明细, 使用说明 (reportyz2), and the hidden 底稿 (ledgeryz*).
ext=True: formulas point at the entry book through an external link ('[1]sheet'!); ext=False: local refs (merged test copy)."""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from rbaseyz import *
import ledgeryz as LA
import ledgeryz2 as LB_
import reportyz2

TABS = {HOME: TAB_NAVY, LR: TAB_BLUE, ZC: TAB_BLUE, BKL: TAB_GREEN, XML: TAB_GREEN, XMX: TAB_GREEN, CLF: TAB_GREEN, YS: TAB_PURPLE,
        YF: TAB_PURPLE, DZ: TAB_PURPLE, PJH: TAB_PURPLE, ZJH: TAB_ORANGE, FYM: TAB_ORANGE, JXC: TAB_ORANGE, ZJM: TAB_ORANGE, SM: TAB_GRAY}


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    r = R(ext)
    s = {}
    for n in REPORT_SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    home_names(s[HOME], r)
    reportyz2.selector_names(s, r)
    LA.build_lb(s[LB], r)
    LA.build_wld(s[WLD], r)
    LA.build_xsd(s[XSD], r)
    LA.build_zcd(s[ZCD], r)
    LA.build_ydd(s[YDD], r)
    LB_.build_wlg(s[WLG], r)
    LB_.build_cld(s[CLD], r)
    LB_.build_pjd(s[PJD], r)
    LB_.build_zhd(s[ZHD], r)
    LB_.build_xmd(s[XMD], r)
    LB_.build_dzd(s[DZD], r)
    LB_.build_mxd(s[MXD], r)
    build_lr(s[LR], r)
    build_zc(s[ZC], r)
    build_bkl(s[BKL], r)
    build_xml(s[XML], r)
    build_xmx(s[XMX], r)
    reportyz2.build_all(s, r)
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
        check_name(k)
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def widen(ws):
    """money columns at least 15 wide, quantity columns 12: yearly figures run to 8 digits (12,345,678.90), bold totals need one more
    (LibreOffice shows ### otherwise)"""
    need = {}
    for row in ws.iter_rows(min_row=4, max_row=ws.max_row):
        for c in row:
            if c.value is None:
                continue
            nf = c.number_format
            w = 15 if nf in (MONEY, UNIT) else 12 if nf in (NUM, QTY) else 0
            if w:
                need[c.column_letter] = max(need.get(c.column_letter, 0), w)
    for col_, w in need.items():
        d = ws.column_dimensions[col_]
        if not d.hidden and (d.width or 0) < w:
            d.width = w


def lined(ws, rng_, flag):
    """borders on a list block only where the row is in use (flag: formula on the first cell of the row); the empty rows lose their
    static border and grey fill (A091)"""
    from openpyxl.styles import Border, PatternFill
    from openpyxl.utils.cell import range_boundaries
    c1, r1, c2, r2 = range_boundaries(rng_)
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for c in row:
            c.border = Border()
            c.fill = PatternFill()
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
    for i in range(12):
        head(ws, row, col0 + i, f'{i + 1}月')


def lab_of(k, lab):
    if k.startswith('r') and k[1:].isdigit():
        return f'="营业收入—"&版块名{k[1:]}'
    if k.startswith('c') and k[1:].isdigit():
        return f'="营业成本—"&版块名{k[1:]}'
    return lab


# ===================================================================== 利润表
def build_lr(ws, r):
    last = 'O'
    top(ws, '利润表', last, '内账口径（含税；增值税、附加按实际交的记税金及附加）。营业收入、营业成本按版块列：收入登记、销售出库的收入，矿产品的销售成本（每月一次加权平均）、'
                         '存货盘亏，资金台帐、费用登记、折旧里利润表项目是营业成本的；内部服务（自己的车队、装载机、场地给自己的版块干活）两边抵掉，不在这里（版块利润看得到）。'
                         '本年＝1 月到选的月份；右边是选的年份每个月。', note_h=58)
    widths(ws, {'A': 38, 'B': 15, 'C': 15})
    for i in range(12):
        ws.column_dimensions[CL(4 + i)].width = 13
    heads(ws, 4, 'A', ['项目', '本月', '本年累计'], height=30)
    mon_hdr(ws, 4, 4)
    ws.freeze_panes = 'B5'
    for i, (k, lab) in enumerate(PL_LINES):
        rr = 5 + i
        bold = k in SUBT
        (total if bold else plain)(ws, rr, 'A', lab_of(k, lab))
        nmk = f'ydd_{k}'
        cells = {'B': '=' + at_now(nmk), 'C': '=' + year_sum(nmk)}
        for j in range(12):
            cells[CL(4 + j)] = '=' + at_m(nmk, j + 1)
        for col_, v in cells.items():
            (total if bold else auto)(ws, rr, col_, v, MONEY)
        ROWS[f'lr_{k}'] = rr
    rr = 5 + len(PL_LINES) + 1
    plain(ws, rr, 'A', '毛利率')
    for col_ in ['B', 'C'] + [CL(4 + j) for j in range(12)]:
        auto(ws, rr, col_, '=' + div(f'{col_}{ROWS["lr_gp"]}', f'{col_}{ROWS["lr_rev"]}'), RATE)
    ROWS['lr_gpr'] = rr
    landscape(ws)
    ws.print_area = f'A1:{last}{rr}'


# ===================================================================== 资产负债表
BS_ROWS = [
    ('h', '资产'), ('cash', '货币资金'), ('bill', '应收票据（手上的承兑汇票）'), ('ar', '应收账款'), ('pre', '预付账款'), ('oar', '其他应收款'),
    ('chk_a', '待查（资金台帐分不了类、付出去的）'), ('inv', '存货（矿产品）'), ('ppd', '待摊费用（费用登记还没摊完的）'),
    ('fa_c', '固定资产原值（车辆设备）'), ('fa_a', '　减：累计折旧'), ('fa_n', '　固定资产净值'), ('ta', '资产合计'),
    ('h2', '负债'), ('npay', '应付票据（开出的承兑汇票还没兑付的）'), ('ap', '应付账款'), ('adv', '预收账款'), ('wage', '应付职工薪酬'),
    ('tax', '应交税费'), ('eqp', '应付设备款'), ('loan', '借款'), ('oap', '其他应付款'), ('chk_l', '待查（资金台帐分不了类、收进来的）'),
    ('tl', '负债合计'), ('h3', '所有者权益'), ('cap', '实收资本'), ('re', '未分配利润'), ('te', '所有者权益合计'), ('tle', '负债和所有者权益合计'),
    ('chk', '核对（资产－负债－所有者权益，应该是 0）')]
BS_ASSET = ['cash', 'bill', 'ar', 'pre', 'oar', 'chk_a', 'inv', 'ppd', 'fa_n']
BS_LIAB = ['npay', 'ap', 'adv', 'wage', 'tax', 'eqp', 'loan', 'oap', 'chk_l']


def bs_values(r, col_, n, which, rowof):
    """formulas of every 资产负债表 line for one column: n = the 月序 cell (0 = 开账), which = '0' / 's' / 'e' (开账、年初、月末)"""
    W = lambda k: f'wlg_{k}'
    hcol, ocol = {'0': ('h0', 'o0'), 's': ('hs', 'os'), 'e': ('he', 'oe')}[which]
    acct = {'0': 'zhd_open', 's': 'zhd_bs', 'e': 'zhd_be'}[which]
    inb, accd, eqc = {'0': ('zcd_in0', 'zcd_acc0', 'zcd_eq0'), 's': ('zcd_ins', 'zcd_accs', 'zcd_eqs'),
                      'e': ('zcd_ine', 'zcd_acce', 'zcd_eqe')}[which]
    pos = lambda cond, x: f'SUMPRODUCT(({cond})*({x}>0)*{x})'
    neg = lambda cond, x: f'SUMPRODUCT(({cond})*({x}<0)*-{x})'
    t = W('type_i')
    qc = lambda it: f'SUMIFS({r.qc("amt")},{r.qc("it")},{it},{r.qc("ok")},1)'
    zjsum = lambda eff: f'SUMIFS({r.zj("net")},{r.zj("eff")},{eff},{upto(r.zj("mi"), n)})'
    pend = f'SUMIFS({r.zj("net")},{r.zj("ok")},1,{r.zj("eff")},0,{upto(r.zj("mi"), n)})'
    ppd = (f'(SUMIFS({r.fy("tot")},{r.fy("ok")},1,{r.fy("rm")},"<="&{n})-IF({n}<1,0,INDEX(ydd_cfy,MIN({n},最后月序号))))')
    bill = {'0': 'SUM(pjd_h0)', 's': 'SUM(pjd_hs)', 'e': 'SUM(pjd_he)'}[which]
    npr = {'0': f'SUMIFS(pjd_amt,pjd_ok,1,pjd_dir,2,pjd_mg,0)', 's': 'SUM(pjd_iss)', 'e': 'SUM(pjd_ise)'}[which]
    trn = {'0': '0', 's': 'SUM(pjd_trs)', 'e': 'SUM(pjd_tre)'}[which]
    eq = f'({qc(6)}+SUM({eqc}))'
    v = {
        'cash': f'SUMIFS({acct},zhd_type_i,"<>5",zhd_ok,1)+{pos("zhd_type_i=5", acct)}',
        'bill': bill,
        'ar': pos(f'({t}=1)+({t}=3)', W(hcol)),
        'pre': pos(f'{t}=2', W(hcol)),
        'chk_a': f'MAX(0,-{pend})',
        'inv': {'0': 'SUM(wld_oa)', 's': 'SUM(wld_as)', 'e': 'SUM(wld_ae)'}[which],
        'ppd': f'MAX(0,{ppd})',
        'fa_c': f'SUMPRODUCT(({inb}=1)*zcd_cost)',
        'fa_a': f'SUMPRODUCT(({inb}=1)*{accd})',
        'npay': f'MAX(0,{npr})',
        'ap': neg(f'({t}=2)+({t}=3)', W(hcol)),
        'adv': neg(f'{t}=1', W(hcol)),
        'wage': f'{neg(f"{t}=4", W(hcol))}+{qc(4)}',
        'tax': qc(5),
        'eqp': f'MAX(0,{eq})',
        'loan': f'{qc(3)}+{zjsum(CT["借款"])}',
        'chk_l': f'MAX(0,{pend})',
        'cap': f'{qc(7)}+{zjsum(CT["股东投入"])}',
    }
    v['oar'] = (f'{pos(f"({t}>=4)", W(hcol))}+{pos("1", W(ocol))}+{qc(1)}+MAX(0,{trn})+MAX(0,-{npr})+MAX(0,-{eq})')
    v['oap'] = (f'{neg(f"({t}>=5)", W(hcol))}+{neg("1", W(ocol))}+{qc(2)}+MAX(0,-{trn})+{neg("zhd_type_i=5", acct)}+MAX(0,-{ppd})')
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
    top(ws, '资产负债表', last, '期末＝选的月份的月底，年初＝那年 1 月 1 日（开账那一年＝开账那天）。往来按每个单位的余额分：客户正数＝应收、负数＝预收；供应商正数＝预付、负数＝应付；'
                           '员工负数＝应付职工薪酬；个人、其他正数＝其他应收、负数＝其他应付。未分配利润＝开账倒算（开账那天的资产－负债－实收资本）＋开账以来的净利润－股东取款。'
                           '最后一行核对是 0 才对。', note_h=72)
    widths(ws, {'A': 40, 'B': 17, 'C': 17, 'D': 17})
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


# ===================================================================== 版块利润
BK_LINES = ([('rx', '营业收入（对外）'), ('ro', '其他业务收入'), ('ri', '内部服务收入'), ('rvt', '收入合计'),
             ('cg', '矿产品销售成本'), ('cl', '存货盘亏')] + [(f'n{i}', f'　{NATURES[i - 1]}') for i in range(1, N_NAT + 1)]
            + [('ci', '内部服务成本（用别的版块的）'), ('cgt', '营业成本合计'), ('gpb', '毛利'), ('gpr', '毛利率'),
               ('et', '税金及附加'), ('es', '销售费用'), ('ea', '管理费用'), ('ef', '财务费用'), ('opb', '营业利润（分摊前）'),
               ('al', '分摊公共费用'), ('opa', '营业利润（分摊后）'), ('oth', '营业外收支、所得税等'), ('npa', '净利润（分摊后）')])
BK_BOLD = {'rvt', 'cgt', 'gpb', 'opb', 'opa', 'npa'}


def bk_cell(b, k, at):
    """one 版块利润 cell: b = 1..5, at = 'M' (本月) / 'Y' (本年); returns the formula body"""
    pick = (lambda nm_: at_now(nm_)) if at == 'M' else (lambda nm_: year_sum(nm_))
    leaf = lambda kk: pick(f'yb{b}_{kk}')
    if k in LF:
        return leaf(k)
    if k == 'rvt':
        return pick(f'ydd_rv{b}')
    if k == 'cgt':
        return pick(f'ydd_gc{b}')
    if k == 'opb':
        return pick(f'ydd_op{b}')
    if k == 'al':
        return pick(f'ydd_al{b}')
    if k == 'npa':
        return pick(f'ydd_np{b}')
    raise KeyError(k)


def build_bkl(ws, r):
    last = 'M'
    top(ws, '版块利润', last, '每个版块的收入、成本、利润（本月、本年）。内部服务：自己的车队、装载机、场地给别的版块干活，干活的版块记内部服务收入、用的版块记内部服务成本，'
                         '合计里两边抵掉。公共＝管理部门和没分到版块的；公共费用分到版块按【基础资料】① 选的方式（不分／按收入／按比例，每个月分），只在这张表看，'
                         '利润表、资产负债表不变。下面 ② 是每个月的收入和分摊后净利润。', note_h=58)
    widths(ws, {'A': 34})
    for i in range(12):
        ws.column_dimensions[CL(2 + i)].width = 14
    section(ws, 3, '① 本月（左）、本年（右）', 'A')
    heads(ws, 4, 'A', ['项目'], height=44)
    for blk, c0 in (('M', 2), ('Y', 8)):
        for i, b in enumerate(BKS):
            head(ws, 4, c0 + i, f'={bkname(b)}&"{"·本月" if blk == "M" else "·本年"}"')
        head(ws, 4, c0 + PUB, '合计·本月' if blk == 'M' else '合计·本年')
    for i, (k, lab) in enumerate(BK_LINES):
        rr = 5 + i
        bold = k in BK_BOLD
        (total if bold else plain)(ws, rr, 'A', lab)
        ROWS[f'bkl_{k}'] = rr
    R_ = lambda k: ROWS[f'bkl_{k}']
    for blk, c0 in (('M', 2), ('Y', 8)):
        for i, b in enumerate(BKS + ['T']):
            col_ = CL(c0 + i)
            for k, lab in BK_LINES:
                rr = R_(k)
                if b == 'T':
                    body = f'SUM({CL(c0)}{rr}:{CL(c0 + PUB - 1)}{rr})' if k != 'gpr' else div(f'{col_}{R_("gpb")}', f'{col_}{R_("rvt")}')
                elif k == 'gpb':
                    body = f'{col_}{R_("rvt")}-{col_}{R_("cgt")}'
                elif k == 'gpr':
                    body = div(f'{col_}{R_("gpb")}', f'{col_}{R_("rvt")}')
                elif k == 'opa':
                    body = f'{col_}{R_("opb")}+{col_}{R_("al")}'
                elif k == 'oth':
                    body = f'{col_}{R_("npa")}-{col_}{R_("opa")}'
                else:
                    body = bk_cell(b, k, blk)
                fmt = RATE if k == 'gpr' else MONEY
                (total if k in BK_BOLD else auto)(ws, rr, col_, '=' + body, fmt)
    rr0 = 5 + len(BK_LINES) + 2
    section(ws, rr0, '② 每个月（选的年份）：收入合计、净利润（分摊后）', 'A')
    heads(ws, rr0 + 1, 'A', ['版块'], height=30)
    mon_hdr(ws, rr0 + 1, 2)
    head(ws, rr0 + 1, 14, '本年')
    x = rr0 + 2
    for b in BKS + ['T']:
        for what, nm_ in (('收入', 'rv'), ('净利润', 'np')):
            lab = f'="合计·{what}"' if b == 'T' else f'={bkname(b)}&"·{what}"'
            (total if b == 'T' else plain)(ws, x, 'A', lab)
            for j in range(12):
                if b == 'T':
                    body = '+'.join(at_m(f'ydd_{nm_}{bb}', j + 1) for bb in BKS)
                else:
                    body = at_m(f'ydd_{nm_}{b}', j + 1)
                (total if b == 'T' else auto)(ws, x, CL(2 + j), '=' + body, MONEY)
            (total if b == 'T' else auto)(ws, x, 'N', f'=SUM(B{x}:M{x})', MONEY)
            ROWS[f'bkm_{b}_{nm_}'] = x
            x += 1
    ws.column_dimensions['N'].width = 15
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:N{x - 1}'


# ===================================================================== 项目利润
XP_COLS = [('name', '项目', 22), ('bk', '版块', 11), ('cust', '客户', 16), ('state', '状态', 7), ('revM', '本月收入', 13),
           ('costM', '本月成本', 13), ('gpM', '本月毛利', 13), ('revY', '本年收入', 14), ('costY', '本年成本', 14), ('gpY', '本年毛利', 14),
           ('gpr', '本年毛利率', 9), ('revC', '开账以来收入', 15), ('costC', '开账以来成本', 15), ('gpC', '开账以来毛利', 15),
           ('cont', '合同金额', 14), ('rinY', '其中：本年内部收入', 13), ('cinY', '其中：本年内部成本', 13)]


def build_xml(ws, r):
    last = CL(len(XP_COLS))
    top(ws, '项目利润', last, '收入＝收入登记、销售出库（含内部服务收入）减收入折让；成本＝矿产品销售成本、送货运费、资金台帐和费用登记里填了这个项目的营业成本、成本折让、'
                         '用别的版块的车和设备（内部服务成本）。期间费用（管理、销售、财务费用…）、折旧、存货盘亏不分到项目，在 ① 每个版块「没填项目的」那一行；'
                         '① 的版块合计跟【版块利润】的收入合计、营业成本合计一样。', note_h=58)
    for i, (k, h, w) in enumerate(XP_COLS):
        ws.column_dimensions[CL(1 + i)].width = w
    section(ws, 3, '① 每个版块（项目＋没填项目的）', 'A')
    heads(ws, 4, 'A', [h for _, h, _ in XP_COLS[:4]] + [h for _, h, _ in XP_COLS[4:14]], height=36)
    x = 5
    num_cols = {k: CL(1 + i) for i, (k, _, _) in enumerate(XP_COLS)}
    seg_rows = {}
    for b in BKS:
        for kind in ('all', 'none'):
            lab = f'={bkname(b)}&"　合计"' if kind == 'all' else '="　其中：没填项目的"'
            (total if kind == 'all' else plain)(ws, x, 'A', lab)
            vals = {}
            for p in ('M', 'Y', 'C'):
                pick = {'M': at_now, 'Y': year_sum, 'C': lambda nm_: f'SUMIFS({nm_},ydd_m,">=1",ydd_m,"<="&末序)'}[p]
                rv, gc = pick(f'ydd_rv{b}'), pick(f'ydd_gc{b}')
                if kind == 'none':
                    rv = f'{rv}-SUMIFS(xmd_rev{p},xmd_bk,{b})'
                    gc = f'{gc}-SUMIFS(xmd_cost{p},xmd_bk,{b})'
                vals[f'rev{p}'] = rv
                vals[f'cost{p}'] = gc
            for p in ('M', 'Y', 'C'):
                fn = total if kind == 'all' else auto
                fn(ws, x, num_cols[f'rev{p}'], '=' + vals[f'rev{p}'], MONEY)
                fn(ws, x, num_cols[f'cost{p}'], '=' + vals[f'cost{p}'], MONEY)
                fn(ws, x, num_cols[f'gp{p}'], f'={num_cols["rev" + p]}{x}-{num_cols["cost" + p]}{x}', MONEY)
            (total if kind == 'all' else auto)(ws, x, num_cols['gpr'], '=' + div(f'{num_cols["gpY"]}{x}', f'{num_cols["revY"]}{x}'), RATE)
            seg_rows[(b, kind)] = x
            x += 1
    total(ws, x, 'A', '合计')
    for k in ('revM', 'costM', 'gpM', 'revY', 'costY', 'gpY', 'revC', 'costC', 'gpC'):
        total(ws, x, num_cols[k], '=' + '+'.join(f'{num_cols[k]}{seg_rows[(b, "all")]}' for b in BKS), MONEY)
    total(ws, x, num_cols['gpr'], '=' + div(f'{num_cols["gpY"]}{x}', f'{num_cols["revY"]}{x}'), RATE)
    ROWS['xml_seg'] = seg_rows
    ROWS['xml_tot'] = x
    x += 2
    section(ws, x, '② 每个项目（按版块排）', 'A')
    heads(ws, x + 1, 'A', [h for _, h, _ in XP_COLS], height=36)
    L0 = x + 2
    ROWS['xml_L0'] = L0
    spec = []
    for k, h, w in XP_COLS:
        if k == 'bk':
            spec.append((num_cols[k], lambda i: f'IF(INDEX(xmd_bk,{i})<1,"",CHOOSE(INDEX(xmd_bk,{i}),版块名1,版块名2,版块名3,版块名4,"{PUB_NAME}"))', GEN))
        elif k == 'gpr':
            spec.append((num_cols[k], lambda i: div(f'INDEX(xmd_gpY,{i})', f'INDEX(xmd_revY,{i})'), RATE))
        elif k in ('name', 'cust', 'state'):
            spec.append((num_cols[k], (lambda kk: lambda i: f'INDEX(xmd_{kk},{i})')(k), GEN))
        else:
            spec.append((num_cols[k], (lambda kk: lambda i: f'INDEX(xmd_{kk},{i})')(k), MONEY))
    nl = min(N_XM, LB_.N_LIST)
    small_list(ws, L0, nl, None, 'AA', spec, 'xmd_sk')
    lined(ws, f'A{L0}:{last}{L0 + nl - 1}', f'$A{L0}<>""')
    ws.freeze_panes = 'B5'
    landscape(ws)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${L0 + nl - 1},MAX({L0},{L0}-1+COUNTIF(xmd_sk,\">0\")))"


# ===================================================================== 项目明细
MX_COLS = [('date', '日期', 12), ('src', '来源', 12), ('no', '单号', 12), ('memo', '内容', 30), ('qty', '数量', 11), ('price', '单价', 11),
           ('rev', '收入', 14), ('cost', '成本', 14), ('cum', '累计毛利', 15)]


def build_xmx(ws, r):
    last = CL(len(MX_COLS))
    title(ws, '=公司名&" · 项目明细（"&明_名称&"）"', last)
    note(ws, 'B3 选项目（空着＝第一个项目），D3、F3 起止日期（空着＝首页那年 1 月 1 日到选的月底）。列出这个项目的每一笔收入和成本：收入登记、内部服务（别的版块给它干的活）、'
             '销售出库（成本＝数量×当月加权平均单价＋送货运费）、资金台帐和费用登记填了这个项目的营业成本、往来调整的折让。', last, height=46)
    for i, (k, h, w) in enumerate(MX_COLS):
        ws.column_dimensions[CL(1 + i)].width = w
    plain(ws, 3, 'A', '项目')
    inp(ws, 3, 'B', None)
    plain(ws, 3, 'C', '起始日期')
    inp(ws, 3, 'D', None, DATE)
    plain(ws, 3, 'E', '截止日期')
    inp(ws, 3, 'F', None, DATE)
    d = DataValidation(type='list', formula1='L_报项目', allow_blank=True)
    d.errorStyle = 'warning'
    ws.add_data_validation(d)
    d.add('B3')
    heads(ws, 5, 'A', [h for _, h, _ in MX_COLS], height=30)
    # 合计行（第 4 行）
    total(ws, 4, 'D', '本期合计')
    L0 = 6
    n = LB_.N_MX
    total(ws, 4, 'G', f'=SUM(G{L0}:G{L0 + n - 1})', MONEY)
    total(ws, 4, 'H', f'=SUM(H{L0}:H{L0 + n - 1})', MONEY)
    total(ws, 4, 'I', '=G4-H4', MONEY)
    auto(ws, 4, 'A', f'=IF(INDEX(mxd_key,{n})>0,"还有没列出来的（最多 {n} 行）","")', None)
    src_names = ['收入登记', '内部服务', '销售出库', '资金台帐', '费用登记', '往来调整']
    for k in range(1, n + 1):
        x = L0 + k - 1
        s_, w_ = f'INDEX(mxd_src,{k})', f'INDEX(mxd_row,{k})'
        helper(ws, x, 'K', f'={s_}', INT)
        helper(ws, x, 'L', f'={w_}', INT)
        S, Wr = f'$K{x}', f'$L{x}'
        I = lambda t, col_: f'INDEX({getattr(r, t)(col_)},{Wr})'
        auto(ws, x, 'A', f'=IF({S}=0,"",INT(INDEX(mxd_key,{k})/100000))', DATE)
        auto(ws, x, 'B', f'=IF({S}=0,"",CHOOSE({S},{",".join(chr(34) + t + chr(34) for t in src_names)}))', GEN)
        auto(ws, x, 'C', (f'=IF({S}=0,"",CHOOSE({S},{I("sr", "no")}&"",{I("sr", "no")}&"",{I("xs", "no")}&"","","",""))'), GEN)
        memo = (f'CHOOSE({S},{I("sr", "memo")}&IF(N({I("sr", "isin")})=1,"（内部服务）",""),'
                f'"给它干活的："&IF(N({I("sr", "x")})>0,INDEX({r.xm("name")},MAX(1,N({I("sr", "x")})))&"",'
                f'IF(N({I("sr", "bk_i")})>=1,CHOOSE(MIN({N_BK},N({I("sr", "bk_i")})),版块名1,版块名2,版块名3,版块名4),""))&" "&{I("sr", "memo")},'
                f'{I("xs", "item")}&" "&{I("xs", "memo")},{I("zj", "cat")}&" "&{I("zj", "memo")},{I("fy", "cat")}&" "&{I("fy", "memo")},'
                f'{I("tz", "type")}&" "&{I("tz", "memo")})')
        auto(ws, x, 'D', f'=IF({S}=0,"",TRIM({memo}))', GEN)
        auto(ws, x, 'E', f'=IF({S}=0,"",CHOOSE({S},N({I("sr", "qty")}),N({I("sr", "qty")}),N({I("xs", "qty")}),"","",""))', NUM)
        auto(ws, x, 'F', f'=IF({S}=0,"",CHOOSE({S},{I("sr", "price")},{I("sr", "price")},{I("xs", "price")},"","",""))', MONEY)
        rev = (f'CHOOSE({S},N({I("sr", "amt")}),0,N({I("xs", "amt")}),0,0,IF(N({I("tz", "typ")})=1,N({I("tz", "kamt")}),0))')
        cost = (f'CHOOSE({S},0,N({I("sr", "amt")}),INDEX(xsd_cost,{Wr})+N({I("xs", "fee")}),N({I("zj", "amt")}),N({I("fy", "tot")}),'
                f'IF(N({I("tz", "typ")})=2,N({I("tz", "kamt")}),0))')
        auto(ws, x, 'G', f'=IF({S}=0,"",{rev})', MONEY)
        auto(ws, x, 'H', f'=IF({S}=0,"",{cost})', MONEY)
        prev = '0' if k == 1 else f'N(I{x - 1})'
        auto(ws, x, 'I', f'=IF({S}=0,"",{prev}+N(G{x})-N(H{x}))', MONEY)
    for c_ in ('K', 'L'):
        ws.column_dimensions[c_].hidden = True
    lined(ws, f'A{L0}:{last}{L0 + n - 1}', f'$A{L0}<>""')
    ROWS['xmx_L0'] = L0
    ws.freeze_panes = f'A{L0}'
    landscape(ws)
    last_row = f'MAX({L0},{L0}-1+COUNTIF(mxd_key,">0"))'
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${L0 + n - 1},{last_row})"


# ===================================================================== 首页
def build_home(ws, r):
    last = 'H'
    title(ws, '=公司名&" · 首页（"&期间&"）"', last)
    note(ws, 'B4 选年份、D4 选月份（空着＝最后记录的那个月），所有报表跟着变。下面是这个月和本年的数、月底的余额、每个版块，最后是录入本里要处理的问题'
             '（红字＝那一行先不算，要改；注意＝看一下）。', last, height=40)
    widths(ws, {'A': 40, 'B': 15, 'C': 15, 'D': 15, 'E': 15, 'F': 15, 'G': 15, 'H': 30})
    plain(ws, 4, 'A', '年份')
    plain(ws, 4, 'C', '月份')
    auto(ws, 4, 'E', '="现在看："&期间&"（开账 "&TEXT(开账日期,"yyyy-mm-dd")&"，最后记录 "&TEXT(最后记录日期,"yyyy-mm-dd")&"）"', None)
    ws.merge_cells('E4:H4')
    d = DataValidation(type='whole', operator='between', formula1='2000', formula2='2100', allow_blank=True)
    ws.add_data_validation(d)
    d.add('B4')
    d2 = DataValidation(type='list', formula1='"1,2,3,4,5,6,7,8,9,10,11,12"', allow_blank=True)
    ws.add_data_validation(d2)
    d2.add('D4')
    x = 6
    section(ws, x, '① 利润（本月、本年）', 'A')
    heads(ws, x + 1, 'A', ['项目', '本月', '本年'], height=24)
    x += 2
    for k, lab in (('rev', '营业收入'), ('cogs', '营业成本'), ('gp', '毛利'), ('op', '营业利润'), ('np', '净利润')):
        plain(ws, x, 'A', lab)
        auto(ws, x, 'B', f"='{LR}'!B{ROWS['lr_' + k]}", MONEY)
        auto(ws, x, 'C', f"='{LR}'!C{ROWS['lr_' + k]}", MONEY)
        ROWS[f'home_{k}'] = x
        x += 1
    x += 1
    section(ws, x, '② 月底的余额', 'A')
    heads(ws, x + 1, 'A', ['项目', '月底'], height=24)
    x += 2
    for k, lab in (('cash', '货币资金'), ('bill', '手上的承兑汇票'), ('ar', '应收账款'), ('inv', '存货（矿产品）'), ('ap', '应付账款'),
                   ('npay', '开出没兑付的承兑汇票'), ('loan', '借款'), ('chk', '资产负债表核对（应该是 0）')):
        plain(ws, x, 'A', lab)
        auto(ws, x, 'B', f"='{ZC}'!B{ROWS['zc_' + k]}", MONEY)
        ROWS[f'home_bs_{k}'] = x
        x += 1
    cf_bad(ws, f'B{x - 1}', f'ABS(B{x - 1})>0.005')
    x += 1
    section(ws, x, '③ 每个版块（本年）', 'A')
    heads(ws, x + 1, 'A', ['版块', '收入合计', '营业成本合计', '毛利', '营业利润（分摊前）', '净利润（分摊后）'], height=30)
    x += 2
    for i, b in enumerate(BKS + ['T']):
        c0 = 8 + i
        col_ = CL(c0)
        plain(ws, x, 'A', f'={bkname(b)}' if b != 'T' else '合计')
        for j, k in enumerate(('rvt', 'cgt', 'gpb', 'opb', 'npa')):
            auto(ws, x, CL(2 + j), f"='{BKL}'!{col_}{ROWS['bkl_' + k]}", MONEY)
        ROWS[f'home_bk_{b}'] = x
        x += 1
    x += 1
    section(ws, x, '④ 要处理的问题（录入本）', 'A')
    heads(ws, x + 1, 'A', ['表', '红字（要改）', '注意（看一下）', '说明'], height=24)
    x += 2
    ROWS['home_q0'] = x
    note_of = lambda t: f'SUMPRODUCT(--(LEFT({t},2)="注意"))'
    red_of = lambda t: f'SUMPRODUCT((LEN({t})>0)*(LEFT({t},2)<>"注意")*(LEFT({t},1)<>"（"))'
    sheets = [(JC, None, None), (DW, r.dw('tip'), None), (XM, r.xm('tip'), None), (CLV, r.cl('tip'), None), (ML, r.ml('tip'), None),
              (SR, r.sr('tip'), r.sr('err')), (XS, r.xs('tip'), r.xs('err')), (CG, r.cg('tip'), r.cg('err')), (PD, r.pd('tip'), None),
              (ZJ, r.zj('tip'), r.zj('err')), (FY, r.fy('tip'), r.fy('err')), (TZ, r.tz('tip'), r.tz('err')), (PJ, r.pj('tip'), r.pj('err')),
              (QC, r.qc('tip'), None)]
    for sh, tip, err in sheets:
        plain(ws, x, 'A', f'【{sh}】')
        if sh == JC:
            jc_tips = [r.cell(JC, 'A', max(SET.values()) + 1)]
            acc = nm('jc_acctip', r.c(JC, ACCc['tip'], ACC0, ACC1))
            cat = nm('jc_cattip', r.c(JC, CATc['tip'], CAT0, CAT1))
            bkt = nm('jc_bktip', r.c(JC, BKc['tip'], BK0, BK1))
            red = (f'IF(LEN({jc_tips[0]}&"")>0,IF(LEFT({jc_tips[0]}&"",2)="注意",0,1),0)+{red_of(acc)}+{red_of(cat)}+{red_of(bkt)}')
            nte = f'IF(LEFT({jc_tips[0]}&"",2)="注意",1,0)+{note_of(acc)}+{note_of(cat)}+{note_of(bkt)}'
        else:
            red = f'SUM({err})' if err else red_of(tip)
            nte = note_of(tip)
        auto(ws, x, 'B', '=' + red, INT)
        auto(ws, x, 'C', '=' + nte, INT)
        cf_bad(ws, f'B{x}', f'B{x}>0')
        cf_remind(ws, f'C{x}', f'C{x}>0')
        x += 1
    checks = [
        ('待查的钱（资金台帐分不了类）', f"='{ZC}'!B{ROWS['zc_chk_a']}+'{ZC}'!B{ROWS['zc_chk_l']}", '资金台帐红字的行改好就没了'),
        ('营业成本没分到版块（本年）', f"='{LR}'!C{ROWS['lr_cpub']}", '资金台帐、费用登记填项目、车辆设备或版块'),
        ('库存是负数的品种', '=SUM(wld_neg)', '看【进销存】：卖的比进的多，查采购入库有没有漏记'),
        ('出库没有单价的（品种·月）', '=SUM(wld_nc)', '那个品种没库存也没进货：在【矿产品】填参考成本单价'),
        ('快到期的承兑汇票（张）', '=SUMPRODUCT(((pjd_he>0)+(pjd_ise>0.005)>0)*(pjd_due-月末<=报_提醒天数))',
         '看【承兑汇票】②③：手上的、开出没兑付的，离月底不到提醒天数或已经到期'),
        ('贴现、托收没到账的（元）', '=SUM(pjd_tre)', '资金台帐记「承兑汇票到账」填票据号'),
        ('超过账期的应收（元）', '=SUM(wlg_due)', '看【应收账款】'),
    ]
    ROWS['home_c0'] = x
    for lab, f_, nt in checks:
        plain(ws, x, 'A', lab)
        auto(ws, x, 'B', f_, MONEY if '元' in lab or '钱' in lab or '营业成本' in lab else INT)
        plain(ws, x, 'D', nt)
        cf_remind(ws, f'B{x}', f'ABS(B{x})>0.005')
        x += 1
    ws.freeze_panes = 'A5'
    landscape(ws, portrait=True)
    ws.print_area = f'A1:{last}{x}'
