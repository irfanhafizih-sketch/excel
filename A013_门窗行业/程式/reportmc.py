"""Build A013门窗-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 year B4 / month D4
(空着＝录入本最后一笔记录的那个月): balances at that month end, flows of that month, that year and since 开账."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Alignment, Font
from openpyxl.workbook.defined_name import DefinedName
from rbasemc import *
import ledgermc as L
from ledgermc import md, MD_ROW, EXP_ITEMS, ZDc, WDc, ADc
import guidemc

TABS = {HOME: TAB_NAVY, PL: TAB_GREEN, BS: TAB_GREEN, DB_: TAB_ORANGE, WG: TAB_BLUE, KDZ: TAB_BLUE, GDZ: TAB_BLUE, ZB: TAB_BLUE,
        FY: TAB_PURPLE, JHH: TAB_PURPLE, XSH: TAB_PURPLE, ZJB: TAB_GRAY, TZH: TAB_GRAY, SM: TAB_GRAY}
BOLD = Font(name=FONT, size=10, bold=True)


def build_report(wb, ext=True):
    import reportmc2 as R2
    import stmtmc as ST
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
    L.build_zd(s[ZD], r)
    L.build_wd(s[WD], r)
    L.build_xd(s[XD], r)
    L.build_ad(s[AD], r)
    L.build_md(s[MD], r)
    build_pl(s[PL], r)
    build_bs(s[BS], r)
    build_db(s[DB_], r)
    build_zb(s[ZB], r)
    R2.build_wg(s[WG], r)
    ST.build_st(s[KDZ], r, 'kh')
    ST.build_st(s[GDZ], r, 'gy')
    R2.build_fy(s[FY], r)
    R2.build_jhh(s[JHH], r)
    R2.build_xsh(s[XSH], r)
    R2.build_zjb(s[ZJB], r)
    R2.build_tzh(s[TZH], r)
    build_sm(s[SM])
    build_home(s[HOME], r)
    for n in VISIBLE:
        if n != SM:
            fit_widths(s[n], money=15)      # a bold eight-digit total shows ### in LibreOffice at 14
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = {k.lower() for k in NAMES} & {k.lower() for k in wb.defined_names.keys()}
    assert not clash, clash
    from entrymc import names_of
    clash2 = {k.lower() for k in NAMES} & {k.lower() for k in names_of()}
    assert not clash2, clash2
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def landscape(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def period_line(ws, row, last, extra=None):
    ws.merge_cells(f'A{row}:{last}{row}')
    txt = f'"期间："&期间&"（在【首页】改年份、月份{"；" + extra if extra else ""}）"'
    c = plain(ws, row, 'A', '=' + txt)
    c.font = F_SECTION
    c.border = Border()


def cf_status(ws, rng_, formula, fill_, font_):
    """a status colour that also draws the cell border (LibreOffice applies only one of two overlapping conditional formats)"""
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[formula], fill=fill_, font=font_, border=BORDER))


def listing(ws, r_head, n, kname, cols, hid, height=36, border_to=None):
    """a list under header row r_head: row x shows the x-th item (MATCH(x, running count)); cols = (letter, header, width, fmt,
    fn(i, x) -> formula body of item i); returns the last row"""
    heads(ws, r_head, cols[0][0], [c_[1] for c_ in cols], height=height)
    for colx, _, w, _, _ in cols:
        if w:
            ws.column_dimensions[colx].width = w
    for x in range(1, n + 1):
        rr = r_head + x
        helper(ws, rr, hid, f'=IFERROR(MATCH({x},{kname},0),0)', INT)
        i = f'${hid}{rr}'
        for colx, _, _, fm, fn in cols:
            body = fn(i, x)
            plain(ws, rr, colx, f'=IF({i}=0,"",{body})', fm).border = Border()
    last = r_head + n
    lined(ws, f'{cols[0][0]}{r_head + 1}:{border_to or cols[-1][0]}{last}', f'${hid}{r_head + 1}>0')
    ws.column_dimensions[hid].hidden = True
    return last


# ===================================================================================== 利润表
PL_SPEC = [  # key in 月度底稿, label, kind (b = bold total, n = normal, s = 其中 line not added up), sign
    ('rev', '一、营业收入', 'b', 1), ('rev_cash', '　　现款销售（资金台帐）', 'n', 1), ('rev_credit', '　　赊销（销售登记）', 'n', 1),
    ('cost', '减：营业成本', 'b', 1), ('mat', '　　材料（进货±库存变化）', 'n', 1), ('buy_cash', '　　　　其中：现付进货', 's', 1),
    ('buy_credit', '　　　　　　　赊购（进货登记）', 's', 1), ('dst', '　　　　　减：库存增加（月末库存盘点）', 's', 1),
    ('it1', '　　人工（工资）', 'n', 1), ('it2', '　　安装外包', 'n', 1), ('it3', '　　其他成本', 'n', 1),
    ('gp', '二、毛利', 'b', 1), ('gpr', '　　毛利率', 'p', 1),
    ('sales_exp', '减：销售费用', 'b', 1), ('it4', '　　运费物流', 'n', 1), ('it5', '　　销售返利', 'n', 1), ('it6', '　　广告宣传', 'n', 1),
    ('admin_exp', '　　管理费用', 'b', 1), ('it7', '　　伙食生活', 'n', 1), ('it8', '　　房租', 'n', 1), ('it9', '　　水电', 'n', 1),
    ('it10', '　　通讯网费', 'n', 1), ('it11', '　　办公', 'n', 1), ('it12', '　　招待', 'n', 1), ('it13', '　　差旅交通', 'n', 1),
    ('it14', '　　维修', 'n', 1), ('it15', '　　证照税费', 'n', 1), ('it16', '　　其他管理费用', 'n', 1), ('dep', '　　折旧', 'n', 1),
    ('fin', '　　财务费用（手续费、利息；利息收入冲减）', 'b', 1),
    ('op', '三、营业利润', 'b', 1),
    ('oi', '加：营业外收入', 'b', 1), ('it18', '　　卖废料', 'n', -1), ('it19', '　　其他收入', 'n', -1), ('gain', '　　资产处置收益', 'n', 1),
    ('oe', '减：营业外支出', 'b', 1), ('it20', '　　营业外支出（罚款等）', 'n', 1), ('loss', '　　资产处置损失', 'n', 1),
    ('tp', '四、利润总额', 'b', 1), ('tax', '减：所得税费用', 'n', 1), ('np', '五、净利润', 'b', 1)]
PL_PERIODS = ['本月', '本年'] + [f'{m}月' for m in range(1, 13)] + ['开账以来']


def build_pl(ws, r):
    last = CL(1 + len(PL_PERIODS))
    title(ws, '="利润表 · "&公司名', last)
    note(ws, '营业收入＝资金台帐的现款销售（退款冲减）＋销售登记的赊销（退货冲减）。材料成本＝现付进货＋赊购－库存增加（【月末库存】盘点了的月份按盘点算，没盘的当进货'
             '都用掉了）；人工、安装外包和各项费用按资金台帐收支类别的「利润表项目」；折旧按【固定资产】直线法算。本月、本年累计、每个月是【首页】选的年月，'
             '「开账以来」＝开账日到选的月末。还没到的月份空着。', last, height=48)
    period_line(ws, 3, last)
    hdr = ['项目', '本月', '本年累计'] + [f'{m}月' for m in range(1, 13)] + ['开账以来']
    heads(ws, 4, 'A', hdr, height=22)
    ws.column_dimensions['A'].width = 40
    for j in range(2, 2 + len(PL_PERIODS)):
        ws.column_dimensions[CL(j)].width = 13
    ws.freeze_panes = 'B5'
    ROWS['pl'] = {}
    for i, (k, lab, kind, sign) in enumerate(PL_SPEC):
        rr = 5 + i
        ROWS['pl'][k] = rr
        c = plain(ws, rr, 'A', lab)
        if kind == 'b':
            c.font = BOLD
        elif kind == 's':
            c.font = F_HELPER
        for j, p in enumerate(PL_PERIODS):
            col_ = CL(2 + j)
            val = md(k, p) if sign == 1 else f'-{md(k, p)}'
            if p.endswith('月') and p not in ('本月',):
                m = int(p[:-1])
                f = f'=IF({m}>选月,"",{val})'
            else:
                f = '=' + val
            cell = plain(ws, rr, col_, f, PCT if kind == 'p' else MONEY)
            if kind == 'b':
                cell.font = BOLD
                cell.fill = FILL_TOTAL
            elif kind == 's':
                cell.font = F_HELPER
        if kind == 'b':
            ws[f'A{rr}'].fill = FILL_TOTAL
    end = 5 + len(PL_SPEC) - 1
    ws.print_area = f'A1:{last}{end}'
    ws.print_title_cols = 'A:A'
    landscape(ws)


# ===================================================================================== 资产负债表
def bs_lines(r):
    """(key, label, kind, formula(p) for p in me / y0 / e0); kind b = total, n = line, s = sub line (inside the line above)"""
    zsum = lambda k: lambda p: f'SUM(zd_{k}_{p})'
    wsum = lambda k: lambda p: f'SUM(wd_{k}_{p})'
    asum = lambda k: lambda p: f'SUM(ad_{k}_{p})'
    date = {'me': '月末日', 'y0': '年初点', 'e0': '报_开账前'}
    pend = lambda p: f'SUMIFS({r.zj("pend")},{r.zj("date_u")},"<="&{date[p]})'
    kkey = r.kc('key')
    stock = lambda p: (f'IF(_xlfn.MAXIFS({kkey},{kkey},"<="&(YEAR({date[p]})*100+MONTH({date[p]})))=0,报_期初库存,'
                       f'SUMIFS({r.kc("amt")},{kkey},_xlfn.MAXIFS({kkey},{kkey},"<="&(YEAR({date[p]})*100+MONTH({date[p]})))))')
    profit = {'me': md('np', '开账以来'), 'y0': md('np', '年前'), 'e0': '0'}
    return [
        ('h_a', '资产', 'h', None),
        ('cash', '货币资金（公司账户、现金、微信支付宝、管钱人保管的钱）', 'n', zsum('cash')),
        ('ar', '应收账款（客户欠的）', 'n', wsum('ar')),
        ('pre', '预付账款（预付给供应商的）', 'n', wsum('pre')),
        ('orc', '其他应收款', 'n', None),
        ('orc1', '　　往来款（押金、借支等，对方欠我们）', 's', lambda p: f'SUM(wd_orc_{p})+MAX(0,报_未指定往来)+MAX(0,-报_未指定借款)'),
        ('orc2', '　　代垫报销人手上的备用金', 's', zsum('recv')),
        ('orc3', '　　设备款（预付、处置价款没收到的）', 's', asum('aprc')),
        ('orc4', '　　待查（钱出去了，类别、单位没对上）', 's', lambda p: f'MAX(0,-{pend(p)})'),
        ('stock', '存货（月末库存）', 'n', stock),
        ('fa', '固定资产原值', 'n', asum('cost')),
        ('dep', '减：累计折旧', 'n', asum('acc')),
        ('nbv', '固定资产净值', 'n', None),
        ('ta', '资产合计', 'b', None),
        ('h_l', '负债', 'h', None),
        ('loan', '借款', 'n', lambda p: f'SUM(wd_loan_{p})+MAX(0,报_未指定借款)'),
        ('ap', '应付账款（欠供应商的）', 'n', wsum('ap')),
        ('dep_r', '预收账款（预收订金）', 'n', wsum('dep')),
        ('opy', '其他应付款', 'n', None),
        ('opy1', '　　往来款（我们欠对方的）', 's', lambda p: f'SUM(wd_opy_{p})+MAX(0,-报_未指定往来)'),
        ('opy2', '　　待报销（代垫报销人垫的钱）', 's', zsum('dz')),
        ('opy3', '　　管钱人垫付（个人保管账户是负数）', 's', zsum('gq')),
        ('opy4', '　　待查（钱进来了，类别、单位没对上）', 's', lambda p: f'MAX(0,{pend(p)})'),
        ('fap', '应付设备款（固定资产还欠的）', 'n', asum('apay')),
        ('tl', '负债合计', 'b', None),
        ('h_e', '所有者权益', 'h', None),
        ('cap', '实收资本（前期投资＋开账以后投入－取款）', 'n', None),
        ('ret', '未分配利润', 'n', None),
        ('ret1', '　　开账倒算（开账那天：资产－负债－实收资本）', 's', lambda p: '报_倒算'),
        ('ret2', '　　开账以来的利润', 's', lambda p: profit[p]),
        ('te', '所有者权益合计', 'b', None),
        ('tle', '负债和所有者权益合计', 'b', None),
        ('chk', '核对（资产合计－负债和所有者权益合计，应该是 0）', 'b', None),
    ]


def build_bs(ws, r):
    last = 'D'
    title(ws, '="资产负债表 · "&公司名', last)
    note(ws, '月末＝【首页】选的那个月的最后一天；年初＝那一年的 1 月 1 日以前（开账那一年＝开账那天）；开账时＝开账那天的期初。应收、预收订金按每个客户分正负，'
             '应付、预付按每个供应商分；个人保管账户（管钱人）负数＝他自己垫了钱，个人垫付账户（代垫报销人）负数＝待报销；实收资本按出资人（看【投资汇总】）。'
             '最后一行核对应该是 0。', last, height=48)
    period_line(ws, 3, last)
    heads(ws, 4, 'A', ['项目', '月末', '年初', '开账时'], height=22)
    widths(ws, {'A': 52, 'B': 16, 'C': 16, 'D': 16})
    ws.freeze_panes = 'B5'
    lines = bs_lines(r)
    rows = {}
    rr = 5
    inv_rows = []
    for k, lab, kind, fn in lines:
        rows[k] = rr
        rr += 1
        if k == 'cap':
            for j in range(1, N_INV + 1):
                inv_rows.append(rr)
                rr += 1
    ROWS['bs'] = rows
    ROWS['bs_inv'] = inv_rows
    ROWS['bs_check'] = rows['chk']
    cols = {'me': 'B', 'y0': 'C', 'e0': 'D'}
    dates = {'me': '月末日', 'y0': '年初点', 'e0': '报_开账前'}
    for k, lab, kind, fn in lines:
        x = rows[k]
        c = plain(ws, x, 'A', lab)
        if kind == 'h':
            c.font = F_SECTION
            c.border = Border()
            continue
        if kind == 'b':
            c.font = BOLD
            c.fill = FILL_TOTAL
        if kind == 's':
            c.font = F_HELPER
        for p, col_ in cols.items():
            R_ = lambda key: f'{col_}{rows[key]}'
            if fn is not None:
                f = f'=ROUND({fn(p)},2)'
            elif k == 'orc':
                f = f'={R_("orc1")}+{R_("orc2")}+{R_("orc3")}+{R_("orc4")}'
            elif k == 'nbv':
                f = f'={R_("fa")}-{R_("dep")}'
            elif k == 'ta':
                f = f'={R_("cash")}+{R_("ar")}+{R_("pre")}+{R_("orc")}+{R_("stock")}+{R_("nbv")}'
            elif k == 'opy':
                f = f'={R_("opy1")}+{R_("opy2")}+{R_("opy3")}+{R_("opy4")}'
            elif k == 'tl':
                f = f'={R_("loan")}+{R_("ap")}+{R_("dep_r")}+{R_("opy")}+{R_("fap")}'
            elif k == 'cap':
                f = f'=SUM({col_}{inv_rows[0]}:{col_}{inv_rows[-1]})'
            elif k == 'ret':
                f = f'={R_("ret1")}+{R_("ret2")}'
            elif k == 'te':
                f = f'={R_("cap")}+{R_("ret")}'
            elif k == 'tle':
                f = f'={R_("tl")}+{R_("te")}'
            elif k == 'chk':
                f = f'=ROUND({R_("ta")}-{R_("tle")},2)'
            cell = plain(ws, x, col_, f, MONEY)
            if kind == 'b':
                cell.font = BOLD
                cell.fill = FILL_TOTAL
            if kind == 's':
                cell.font = F_HELPER
    # 实收资本 by investor (the 出资人 block of 投资登记, in order)
    z = r.zj
    r.inv('name'); r.inv('lk'); r.inv('paid'); r.inv('first')
    hid = 'F'
    for j, x in enumerate(inv_rows, 1):
        helper(ws, x, hid, f'=IFERROR(MATCH({j},inv_lk,0),0)', INT)
        i = f'${hid}{x}'
        plain(ws, x, 'A', f'=IF({i}=0,"","　　"&INDEX(inv_name,{i}))').font = F_HELPER
        for p, col_ in cols.items():
            d = dates[p]
            body = (f'ROUND(SUMIFS({r.tz("paid_u")},{r.tz("inv_i")},{i},{r.tz("ok")},1)'
                    f'+SUMIFS({z("cap")},{z("inv_i")},{i},{z("date_u")},"<="&{d}),2)')
            plain(ws, x, col_, f'=IF({i}=0,"",{body})', MONEY).font = F_HELPER
    ws.column_dimensions[hid].hidden = True
    cf_bad(ws, f'B{rows["chk"]}:D{rows["chk"]}', f'ABS(N(B{rows["chk"]}))>=0.01')
    ws.print_area = f'A1:D{rows["chk"]}'
    landscape(ws, portrait=True)


# ===================================================================================== 收支对比
DB_LEFT = ([('c_buy_cash', '进货（现付，资金台帐）'), ('c_buy_credit', '进货（赊购，进货登记）')] +
           [(f'c_exp{k}', '支出：' + PL_ITEMS[k - 1][0]) for k in EXP_ITEMS] +
           [('c_exp_other', '支出：其他（往来款等归进支出的）'), ('c_fa', '购置设备'),
            ('c_refund', '销售退款（现款退款、赊销退货）')])
DB_RIGHT = [('c_cash_sale', '现款销售（当场收的）'), ('c_paid', '赊销已收（含订金冲掉的）'),
            ('c_unpaid', '赊销未收（应收款）')]
DB_RULES = [
    '统计口径：',
    '1．左边「进货＋所有支出」：资金台帐的现付进货（退回来的冲减）＋进货登记的赊购（退货冲减），加上资金台帐每一项费用（按收支类别的利润表项目分行，'
    '代垫报销人垫的在垫的那天算）、购置设备、销售退款。',
    '2．右边「销售」：现款销售＋销售登记的赊销；赊销按先欠先还分成已收（截至选的月末收到的钱冲到的）和未收（应收款）。订金在交货、登销售那天才算销售'
    '（收订金的时候不算）；开账以前的欠款收回来不算这一段的销售。',
    '3．不算：前期投资和开账以后的股东投入（不是收入）、股东取款、借款和还款、内部转账、报销转款（管钱人转给代垫报销人，费用在垫的时候已经算了）、'
    '付赊的货款（进货已经在进货登记算了）、退订金、押金借支等往来款（收支类别的「收支对比归类」可以改成支出）。',
    '4．其他收入（卖废料、返利等）单独列，基础资料选「算进收入」才加进右边；购置设备按付款算（基础资料可以改成按固定资产的原值）。',
    '5．折旧、库存变化不算（这一页比的是进出的钱和货，利润看【利润表】）。待查的钱（类别没选对的）没算进来，下面单独列。',
]


def verdict(x):
    return (f'IF({x}>0.005,"收入大于支出 "&TEXT({x},"#,##0.00")&" 元",IF({x}<-0.005,"支出大于收入 "&TEXT(-{x},"#,##0.00")&" 元",'
            f'"收支相等"))')


def build_db(ws, r):
    last = 'O'
    title(ws, '="收支对比（进货＋所有支出 跟 销售（已收＋应收款））· "&公司名', last)
    note(ws, '看这一段时间进的货、花出去的钱，跟卖出去的（收到的钱和还没收的应收款）哪个大。①是本月、本年累计、开账以来，②是选的那一年每个月，'
             '③是统计口径（哪些算、哪些不算）。资金余额只是参考（投资、借款进来的钱也在里面）。', last, height=40)
    period_line(ws, 3, last)
    widths(ws, {'A': 46, 'B': 17, 'C': 17, 'D': 17})
    rr = 5
    section(ws, rr, '① 对比（本月、本年累计、开账以来）')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年累计', '开账以来'], height=22)
    per3 = ['本月', '本年', '开账以来']
    rows = {}
    x = rr + 2

    def line(key, lab, bold=False, val=None, fmt=MONEY, helper_font=False):
        nonlocal x
        c = plain(ws, x, 'A', lab)
        if bold:
            c.font = BOLD
            c.fill = FILL_TOTAL
        if helper_font:
            c.font = F_HELPER
        for j, p in enumerate(per3):
            col_ = CL(2 + j)
            f = '=' + (val(p) if val else md(key, p))
            cell = plain(ws, x, col_, f, fmt)
            if bold:
                cell.font = BOLD
                cell.fill = FILL_TOTAL
            if helper_font:
                cell.font = F_HELPER
        rows[key] = x
        x += 1

    sub = plain(ws, x, 'A', '进货＋所有支出')
    sub.font = F_SECTION
    sub.border = Border()
    x += 1
    for k, lab in DB_LEFT:
        line(k, '　　' + lab)
    line('c_left', '进货＋所有支出 合计', bold=True)
    x += 1
    sub = plain(ws, x, 'A', '销售（已收＋应收款）')
    sub.font = F_SECTION
    sub.border = Border()
    x += 1
    for k, lab in DB_RIGHT:
        line(k, '　　' + lab)
    line('c_sales', '销售合计（已收＋应收款）', bold=True)
    line('c_oi', '　　其他收入（卖废料、返利等，单独列）')
    line('c_right', '收入方合计', bold=True)
    x += 1
    line('c_diff', '差额（收入方合计－进货＋所有支出）', bold=True)
    c = plain(ws, x, 'A', '结论')
    c.font = BOLD
    for j, p in enumerate(per3):
        col_ = CL(2 + j)
        c_ = plain(ws, x, col_, '=' + verdict(md('c_diff', p)), wrap=True)
        c_.font = BOLD
    ws.row_dimensions[x].height = 30
    rows['verdict'] = x
    cf_good(ws, f'B{x}:D{x}', f'LEFT(B{x},4)="收入大于"')
    cf_bad(ws, f'B{x}:D{x}', f'LEFT(B{x},4)="支出大于"')
    x += 1
    line('c_diff_oi', '　　加上其他收入以后的差额（参考）', helper_font=True)
    x += 1
    sub = plain(ws, x, 'A', '参考')
    sub.font = F_SECTION
    sub.border = Border()
    x += 1
    begin = {'本月': 'SUM(zd_b_mb)', '本年': 'SUM(zd_b_y0)', '开账以来': 'SUM(zd_open)'}
    line('m_begin', '　　期初资金余额（月初、年初、开账时）', val=lambda p: begin[p])
    line('m_end', '　　期末资金余额（所有账户，到选的月末）', val=lambda p: 'SUM(zd_b_me)')
    line('c_rc_cash', '　　这一段收到的客户款：现金')
    line('c_rc_bank', '　　这一段收到的客户款：转账、微信等')
    line('c_rc_none', '　　这一段收到的客户款：没写方式的')
    line('c_pend_in', '　　待查收入（没对上，没算进上面）')
    line('c_pend_out', '　　待查支出（没对上，没算进上面）')
    ROWS['db'] = rows
    for k in ('c_pend_in', 'c_pend_out'):
        cf_bad(ws, f'B{rows[k]}:D{rows[k]}', f'ABS(N(B{rows[k]}))>=0.01')
    # ② 每个月
    x += 1
    section(ws, x, '② 每个月（选的那一年；还没到的月份空着）')
    x += 1
    heads(ws, x, 'A', ['项目'] + [f'{m}月' for m in range(1, 13)] + ['本年累计'], height=22)
    for j in range(2, 15):
        ws.column_dimensions[CL(j)].width = max(ws.column_dimensions[CL(j)].width or 0, 13)
    x += 1
    mrows = {}
    mon = [('c_buy', '进货（现付＋赊购）', lambda p: f'{md("c_buy_cash", p)}+{md("c_buy_credit", p)}'),
           ('c_spend', '所有支出（费用、设备、销售退款）', lambda p: f'{md("c_exp", p)}+{md("c_fa", p)}+{md("c_refund", p)}'),
           ('c_left', '进货＋所有支出', None), ('c_sales', '销售（已收＋应收款）', None), ('c_cash_paid', '　　其中已收（现款＋赊销已收）',
                                                                        lambda p: f'{md("c_cash_sale", p)}+{md("c_paid", p)}'),
           ('c_unpaid', '　　其中未收（应收款）', None), ('c_oi', '其他收入（单独列）', None), ('c_diff', '差额（收入方合计－进货支出）', None)]
    for key, lab, fn in mon:
        c = plain(ws, x, 'A', lab)
        if key in ('c_left', 'c_sales', 'c_diff'):
            c.font = BOLD
        for m in range(1, 14):
            p = f'{m}月' if m <= 12 else '本年'
            col_ = CL(1 + m)
            val = fn(p) if fn else md(key, p)
            f = f'=IF({m}>选月,"",{val})' if m <= 12 else '=' + val
            cell = plain(ws, x, col_, f, MONEY)
            if key in ('c_left', 'c_sales', 'c_diff'):
                cell.font = BOLD
        mrows[key] = x
        x += 1
    c = plain(ws, x, 'A', '哪边大')
    c.font = BOLD
    for m in range(1, 14):
        p = f'{m}月' if m <= 12 else '本年'
        col_ = CL(1 + m)
        d = md('c_diff', p)
        val = f'IF({d}>0.005,"收入大",IF({d}<-0.005,"支出大","相等"))'
        plain(ws, x, col_, f'=IF({m}>选月,"",{val})' if m <= 12 else '=' + val).alignment = Alignment(horizontal='center')
    mrows['which'] = x
    cf_good(ws, f'B{x}:N{x}', f'B{x}="收入大"')
    cf_bad(ws, f'B{x}:N{x}', f'B{x}="支出大"')
    ROWS['db_m'] = mrows
    x += 2
    section(ws, x, '③ 统计口径')
    x += 1
    for t in DB_RULES:
        ws.merge_cells(f'A{x}:{last}{x}')
        c = plain(ws, x, 'A', t, wrap=True)
        c.border = Border()
        ws.row_dimensions[x].height = 18 if len(t) < 90 else 32
        x += 1
    ROWS['db_rules'] = x - len(DB_RULES)
    ws.print_area = f'A1:{last}{x - 1}'
    ws.freeze_panes = 'B5'
    landscape(ws)


# ===================================================================================== 资金报表
ACC_TYPE_LIST = ','.join(chr(34) + t + chr(34) for t in ACC_TYPES)


def build_zb(ws, r):
    last = 'M'
    title(ws, '="资金报表（每个账户的收支和余额）· "&公司名', last)
    note(ws, '每个资金账户：年初、本年收入支出、月初、本月收入支出、月末余额（内部转账、报销转款也算进收入支出：转出的账户记支出，转进的记收入）。'
             '个人保管（管钱人）负数＝他自己垫了钱；个人垫付（代垫报销人）负数＝待报销，正数＝他手上的备用金。②是选的那一年每个月月末的余额。', last, height=40)
    period_line(ws, 3, last)
    section(ws, 5, '① 收支和余额')
    cols = [('A', '账户', 22, None, lambda i, x: 'INDEX(zd_name,{0})'.format(i)),
            ('B', '类型', 11, None, lambda i, x: f'IF(INDEX(zd_type,{i})=0,"",CHOOSE(INDEX(zd_type,{i}),{ACC_TYPE_LIST}))'),
            ('C', '保管人', 10, None, lambda i, x: f'INDEX(zd_holder,{i})'),
            ('D', '年初余额', 14, MONEY, lambda i, x: f'INDEX(zd_b_y0,{i})'),
            ('E', '本年收入', 14, MONEY, lambda i, x: f'INDEX(zd_in_y,{i})'),
            ('F', '本年支出', 14, MONEY, lambda i, x: f'INDEX(zd_out_y,{i})'),
            ('G', '月初余额', 14, MONEY, lambda i, x: f'INDEX(zd_b_mb,{i})'),
            ('H', '本月收入', 14, MONEY, lambda i, x: f'INDEX(zd_in_m,{i})'),
            ('I', '本月支出', 14, MONEY, lambda i, x: f'INDEX(zd_out_m,{i})'),
            ('J', '月末余额', 14, MONEY, lambda i, x: f'INDEX(zd_b_me,{i})'),
            ('K', '说明', 34, None, lambda i, x: (f'IF(INDEX(zd_type,{i})={AT["个人垫付"]},IF(INDEX(zd_b_me,{i})<-0.005,"待报销 "&'
                                                 f'TEXT(-INDEX(zd_b_me,{i}),"#,##0.00"),IF(INDEX(zd_b_me,{i})>0.005,"手上的备用金","已报销清")),'
                                                 f'IF(AND(INDEX(zd_type,{i})={AT["个人保管"]},INDEX(zd_b_me,{i})<-0.005),"管钱人自己垫了 "&'
                                                 f'TEXT(-INDEX(zd_b_me,{i}),"#,##0.00"),""))'))]
    end = listing(ws, 6, N_ACCR, 'zd_lk', cols, 'M')
    tot = end + 1
    total(ws, tot, 'A', '合计')
    for col_ in 'DEFGHIJ':
        total(ws, tot, col_, f'=SUM({col_}7:{col_}{end})', MONEY)
    ROWS['zb'] = {'first': 7, 'tot': tot}
    x = tot + 2
    section(ws, x, '② 每个月月末的余额（选的那一年；开账以前、还没到的月份空着）')
    x += 1
    cols2 = [('A', '账户', None, None, lambda i, x_: f'INDEX(zd_name,{i})')]
    for m in range(1, 13):
        cols2.append((CL(1 + m), f'{m}月', 13, MONEY,
                      (lambda mm: lambda i, x_: f'IF(OR({mm}>选月,DATE(选年,{mm}+1,0)<报_开账前),"",INDEX(zd_m{mm},{i}))')(m)))
    end2 = listing(ws, x, N_ACCR, 'zd_lk', cols2, 'N')
    tot2 = end2 + 1
    total(ws, tot2, 'A', '合计')
    for m in range(1, 13):
        col_ = CL(1 + m)
        total(ws, tot2, col_, f'=IF(OR({m}>选月,DATE(选年,{m}+1,0)<报_开账前),"",SUM({col_}{x + 1}:{col_}{end2}))', MONEY)
    ROWS['zb2'] = {'first': x + 1, 'tot': tot2}
    ws.print_area = f'A1:{last}{tot2}'
    ws.freeze_panes = 'B5'
    landscape(ws)


# ===================================================================================== 报表说明
def build_sm(ws):
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 报表说明', 'A')
    ws.column_dimensions['A'].width = 130
    row = 3
    for sec, lines in guidemc.REPORT_GUIDE:
        section(ws, row, sec)
        row += 1
        for t in lines:
            c = ws.cell(row, 1, t)
            c.font = F_PLAIN
            c.alignment = A_WRAP
            ws.row_dimensions[row].height = max(18, 16 * (len(t) // 62 + 1))
            row += 1
        row += 1
    ws.print_area = f'A1:A{row}'
    landscape(ws, portrait=True)


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（资金账户）', JC, ACCc['tip'], ACC0, ACC1), ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1),
              ('往来单位', WL, WLc['tip'], R0, WL1), ('投资登记（出资人）', TZ, INVc['tip'], INV0, INV1),
              ('投资登记（前期投资）', TZ, TZc['tip'], TZ0, TZ1), ('销售登记', XS, XSc['tip'], R0, XS1), ('进货登记', JH, JHc['tip'], R0, JH1),
              ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1), ('固定资产', GZ, GDc['tip'], R0, GZ1), ('月末库存', KC, KCc['tip'], R0, KC1),
              ('期初余额', QC, QCc['tip'], R0, QC1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页"', 'H', height=30)
    note(ws, '黄格选年份、月份（空着＝录入本最后一笔记录的那个月），所有报表都跟着变：资产负债表是那个月月末的，利润表是那个月和那一年到那个月的。'
             '天天记的都在录入本：资金台帐（每一笔钱）、销售登记（赊的销售）、进货登记（赊的进货）。两本放同一个文件夹，先打开录入本，再打开这本、'
             '点「更新链接」（「启用内容」）。点名字可以跳过去。', 'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(报_开账日>0,"✔ 录入本已连上（开账日期："&TEXT(报_开账日,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '年份（空＝最后一笔记录的年）').font = F_TOTAL
    plain(ws, 4, 'C', '月份（空＝最后一笔的月）').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="现在看的是："&期间').font = F_SECTION
    widths(ws, {'A': 34, 'B': 16, 'C': 22, 'D': 16, 'E': 3, 'F': 40, 'G': 16, 'H': 10})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 利润（本月、本年累计）')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年累计'])
    pl = ROWS['pl']
    left = [('营业收入', 'rev'), ('营业成本', 'cost'), ('毛利', 'gp'), ('销售费用', 'sales_exp'), ('管理费用（含折旧）', 'admin_exp'),
            ('财务费用', 'fin'), ('营业外收入', 'oi'), ('营业外支出', 'oe'), ('净利润', 'np')]
    for i, (label, k) in enumerate(left):
        x = rr + 2 + i
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{PL}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, x, 'B', f"='{PL}'!B{pl[k]}", MONEY)
        plain(ws, x, 'C', f"='{PL}'!C{pl[k]}", MONEY)
    ROWS['home_pl'] = rr + 2
    section(ws, rr, '② 月末', 'F')
    heads(ws, rr + 1, 'F', ['项目', '金额'])
    bs = ROWS['bs']
    right = [('货币资金', f"='{BS}'!B{bs['cash']}", BS),
             ('应收账款（客户欠的）', f"='{BS}'!B{bs['ar']}", WG),
             ('预收订金', f"='{BS}'!B{bs['dep_r']}", WG),
             ('应付账款（欠供应商的）', f"='{BS}'!B{bs['ap']}", WG),
             ('预付账款', f"='{BS}'!B{bs['pre']}", WG),
             ('待报销（代垫报销人垫的）', f"='{BS}'!B{bs['opy2']}", ZB),
             ('管钱人账户余额', f'=SUMIFS(zd_b_me,zd_type,{AT["个人保管"]})', ZB),
             ('实收资本', f"='{BS}'!B{bs['cap']}", TZH),
             ('资产负债表核对（应为 0）', f"='{BS}'!B{bs['chk']}", BS),
             ('待查（钱进来没对上的－出去没对上的）', f"='{BS}'!B{bs['opy4']}-'{BS}'!B{bs['orc4']}", BS)]
    for i, (label, f, sh) in enumerate(right):
        x = rr + 2 + i
        c_ = plain(ws, x, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, x, 'G', f, MONEY)
    for x in range(rr + 2 + 8, rr + 2 + 10):
        cf_bad(ws, f'G{x}', f'ABS(N(G{x}))>=0.01')
    ROWS['home_right'] = rr + 2
    # the two personal accounts in plain words (only when there is something to say)
    gq = f'SUMIFS(zd_b_me,zd_type,{AT["个人保管"]})'
    dz = f'SUMIFS(zd_b_me,zd_type,{AT["个人垫付"]})'
    x0 = rr + 2 + max(len(left), len(right))
    msgs = [(f'=IF({gq}<-0.005,"管钱人（个人保管）的账户月末是负数 "&TEXT(-{gq},"#,##0.00")&" 元：照资金台帐，付出去的比收进来的多，'
             f'多出来的钱是谁出的账上没有记（例如还没投的增资、借的钱、股东另外拿的钱）；资产负债表先算在其他应付款—管钱人垫付。问清楚以后在资金台帐记'
             f'「股东投入」或「借入款」，这个负数就没了。","")'),
            (f'=IF({dz}<-0.005,"代垫报销人垫的钱还有 "&TEXT(-{dz},"#,##0.00")&" 元没报销（费用已经算了）：管钱人转款给他时，资金台帐记「报销转款」、'
             f'对方账户选代垫报销人。","")')]
    ROWS['home_msgs'] = x0
    for k, f in enumerate(msgs):
        ws.merge_cells(f'A{x0 + k}:H{x0 + k}')
        c_ = ws.cell(x0 + k, 1, f)
        c_.font = F_WARN
        c_.alignment = A_WRAP
        ws.row_dimensions[x0 + k].height = 30
    rr = x0 + len(msgs) + 1
    section(ws, rr, '③ 收支对比（进货＋所有支出 跟 销售（已收＋应收款））')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年累计', '开账以来'])
    db = ROWS['db']
    items = [('进货＋所有支出', 'c_left'), ('销售（已收＋应收款）', 'c_sales'), ('其他收入（单独列）', 'c_oi'),
             ('差额（收入方合计－进货支出）', 'c_diff'), ('结论', 'verdict')]
    for i, (label, k) in enumerate(items):
        x = rr + 2 + i
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{DB_}\'!A1","{label}")')
        c_.font = F_LINK
        for j, col_ in enumerate('BCD'):
            plain(ws, x, col_, f"='{DB_}'!{CL(2 + j)}{db[k]}", None if k == 'verdict' else MONEY, wrap=k == 'verdict')
        if k == 'verdict':
            ws.row_dimensions[x].height = 30
    ROWS['home_db'] = rr + 2
    vx = rr + 2 + 4
    cf_good(ws, f'B{vx}:D{vx}', f'LEFT(B{vx},4)="收入大于"')
    cf_bad(ws, f'B{vx}:D{vx}', f'LEFT(B{vx},4)="支出大于"')
    section(ws, rr, '④ 要处理的问题（红字＝要改，注意＝看一下）', 'F')
    heads(ws, rr + 1, 'F', ['录入表', '红字', '注意'])
    ROWS['home_tips'] = rr + 2
    for i, (label, sh, cl, r0, r1) in enumerate(ENTRY_TIPS):
        x = rr + 2 + i
        rng_ = r.c(sh, cl, r0, r1)
        c_ = plain(ws, x, 'F', f'=HYPERLINK("[{ENTRY_FILE}]\'{sh}\'!A1","{label}")' if r.ext else label)
        if r.ext:
            c_.font = F_LINK
        plain(ws, x, 'G', f'=SUMPRODUCT((LEN({rng_})>0)*(LEFT({rng_},2)<>"注意")*(LEFT({rng_},1)<>"（"))', INT)
        plain(ws, x, 'H', f'=SUMPRODUCT((LEFT({rng_},2)="注意")*1)', INT)
        cf_bad(ws, f'G{x}', f'G{x}>0')
        cf_remind(ws, f'H{x}', f'H{x}>0')
    rr = max(rr + 2 + len(items), rr + 2 + len(ENTRY_TIPS)) + 1
    section(ws, rr, '⑤ 开账那天（录入本【基础资料】）')
    heads(ws, rr + 1, 'A', ['项目', '金额'])
    opening = [('开账时的资产', '报_开账资产'), ('开账时的负债', '报_开账负债'), ('开账时的实收资本（投资登记的实缴）', '报_开账资本'),
               ('倒算的未分配利润', '报_倒算')]
    for i, (label, n_) in enumerate(opening):
        x = rr + 2 + i
        plain(ws, x, 'A', label)
        plain(ws, x, 'B', '=' + n_, MONEY)
    ROWS['home_open'] = rr + 2
    section(ws, rr, '⑥ 报表目录（点名字跳过去）', 'F')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, rr + 1 + i, 'F', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    end = max(rr + 2 + len(opening), rr + len(VISIBLE))
    ws.print_area = f'A1:H{end}'
    landscape(ws)
