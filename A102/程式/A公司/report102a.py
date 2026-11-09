"""Build A102-A公司-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or
local references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 年／月:
flows are 本月 and 本年 (1 月 to the month picked), balances are as of 月末 (and 年初 = the day before 1 月 1 日, not before 开账)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font
from openpyxl.workbook.defined_name import DefinedName
from rbase102a import *
import ledger102a
import stmt102a
import guide102a

TABS = {HOME: TAB_NAVY, LR: TAB_GREEN, ZCB: TAB_GREEN, SCT: TAB_BLUE, CB: TAB_BLUE, DZ: TAB_ORANGE, JS: TAB_ORANGE, YF: TAB_ORANGE,
        GQ: TAB_PURPLE, ZJB: TAB_GRAY, GZH: TAB_GRAY, ZB: TAB_BLUE, FPH: TAB_PURPLE, SM: TAB_GRAY}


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
    ledger102a.build_yd(s[YD], r)
    ledger102a.build_kd(s[KD], r)
    ledger102a.build_gyd(s[GYD], r)
    ledger102a.build_ad(s[AD], r)
    ledger102a.build_ed(s[ED], r)
    ledger102a.build_jd(s[JD], r)
    build_zb(s[ZB], r)
    build_gq(s[GQ], r)
    build_lr(s[LR], r)
    build_zcb(s[ZCB], r)
    build_sct(s[SCT], r)
    build_cb(s[CB], r)
    build_party(s[DZ], r, 'kh')
    build_party(s[YF], r, 'gy')
    stmt102a.build_js(s[JS], r)
    build_zjb(s[ZJB], r)
    build_gzh(s[GZH], r)
    build_fph(s[FPH], r)
    build_sm(s[SM], r)
    build_home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


def period_line(ws, row, last, text=None):
    ws.merge_cells(f'A{row}:{last}{row}')
    plain(ws, row, 'A', text or '="期间："&期间&"（在【首页】改年份、月份；本年＝1 月到选的月份，余额都算到月末）"').font = F_SECTION
    ws[f'A{row}'].border = Border()


def listing(ws, r_head, n, kname, cols, hid, height=36, skip=0):
    """a list under header row r_head (skip = rows left free between the header and the list, e.g. a totals row): row x shows the
    x-th item (MATCH(x, running count)); cols = (letter, header, width, fmt, fn(i, x) -> formula body of item i); returns the last row"""
    heads(ws, r_head, cols[0][0], [c[1] for c in cols], height=height)
    for colx, _, w, _, _ in cols:
        if w:
            ws.column_dimensions[colx].width = w
    r_head += skip
    for x in range(1, n + 1):
        rr = r_head + x
        helper(ws, rr, hid, f'=IFERROR(MATCH({x},{kname},0),0)', INT)
        i = f'${hid}{rr}'
        for colx, _, _, fm, fn in cols:
            body = fn(i, x)
            plain(ws, rr, colx, f'=IF({i}=0,"",{body})', fm).border = Border()
    last = r_head + n
    lined(ws, f'{cols[0][0]}{r_head + 1}:{cols[-1][0]}{last}', f'${hid}{r_head + 1}>0')
    ws.column_dimensions[hid].hidden = True
    return last


def print_rows(ws, hc, top, kname, last_col, last_row, first=1):
    """print down to the last listed row: hc2 = the row number"""
    helper(ws, 2, hc, f'={top}+MAX(1,MAX({kname}))', INT)
    ws.column_dimensions[hc].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A${first}:INDEX('{t}'!${last_col}$1:${last_col}${last_row},'{t}'!${hc}$2)"


def month_cols(ws, row, label_col='A', first='B', total=True, total_label='本年合计'):
    """header: 1月..12月 (+ 本年合计)"""
    c0 = CI(first)
    for m in range(1, 13):
        head(ws, row, c0 + m - 1, f'{m}月')
    if total:
        head(ws, row, c0 + 12, total_label)


def gray_after(ws, rng_, first_col):
    """months after the one picked on 首页: gray"""
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'COLUMN({first_col})-{CI(first_col.rstrip("0123456789")) - 1}>选月'],
                                                    font=Font(color='FFA6A6A6')))


def ytd(row, c0='B'):
    """本年合计: months 1 .. 选月 of a B..M row"""
    c1 = CL(CI(c0) + 11)
    return f'=SUMPRODUCT((COLUMN({c0}{row}:{c1}{row})-{CI(c0) - 1}<=选月)*{c0}{row}:{c1}{row})'


# ===================================================================================== 利润表
LR_LINES = [  # label, key in 月度底稿 (or expression), bold, note
    ('一、营业收入', 'sales', True, None),
    ('　　加工收入', 'rev', False, '生产日报的加工费（产量／投料×单价）'),
    ('　　加工收入调整（扣款、折让、结算差额）', 'adj', False, '收入调整（不含坏账核销）'),
    ('　　其他业务收入', 'oi', False, '资金台帐其他收入（废料……）'),
    ('二、营业成本（加工成本）', 'cogs', True, None),
] + [(f'　　{e}', f'e{k}', False, n_) for k, (e, n_) in enumerate(zip(ELEM, [
    '工资表计入生产的（应发＋公司社保）＋临时工', '采购费用登记＋直接付的电费', None, '锤头、板锤、衬板、筛网、皮带……', None, None,
    '降尘、洒水、绿化、环保检测', '生产设备的折旧（【固定资产】自动算）', '运输装卸、水费、劳保……']), 1)] + [
    ('三、毛利', 'gross', True, None),
    ('　　毛利率', 'RATE', False, None),
    ('四、期间费用', 'admin+sell+fin', True, None),
    ('　　管理费用', 'admin', False, '办公、招待、差旅＋管理人员工资＋管理用的折旧'),
    ('　　销售费用', 'sell', False, None),
    ('　　财务费用', 'fin', False, '手续费、利息－利息收入'),
    ('税金及附加', 'taxs', False, '资金台帐交的税费（增值税、附加……按实际交的）'),
    ('五、营业利润', 'op', True, None),
    ('　　营业外收入', 'nin', False, None),
    ('　　营业外支出', 'nout', False, '罚款赔偿＋坏账核销'),
    ('　　资产处置损益', 'disp', False, '卖掉、报废设备：处置价款－净值'),
    ('六、利润总额', 'pbt', True, None),
    ('所得税', 'it', False, None),
    ('七、净利润', 'net', True, None),
    (None, None, False, None),
    ('参考：产量（吨）', 'out', False, None),
    ('参考：投料（吨）', 'feed', False, None),
    ('参考：每吨加工收入（元／吨）', 'PT:rev', False, '加工收入÷产量'),
    ('参考：每吨加工成本（元／吨）', 'PT:cogs', False, '营业成本÷产量'),
    ('参考：每吨净利润（元／吨）', 'PT:net', False, None),
    ('参考：收客户款', 'recv', False, '资金台帐收客户款'),
    ('参考：付供应商款', 'paid', False, None),
]
TONS = ('out', 'feed')


def build_lr(ws, r):
    title(ws, '利润表（按月，年份在【首页】改；加工费按生产日报的日期算）', 'O')
    note(ws, '每个月的收入、成本从录入本直接算：加工收入＝生产日报的加工费，成本＝工资表、采购费用登记、资金台帐的成本类、固定资产折旧，'
             '柴油、配件有登【月末库存】的按用掉的算。期间费用按资金台帐、采购费用登记的日期，工资按工资月份。'
             '内账口径：金额都含税，增值税按实际交的记在税金及附加。本年合计＝1 月到首页选的月份（后面的月份灰色，只是参考）。', 'O', height=48)
    period_line(ws, 3, 'O', '="年份："&选年&"年（本年合计到 "&选月&" 月）"')
    head(ws, 5, 'A', '项目')
    month_cols(ws, 5)
    head(ws, 5, 'O', '说明')
    ws.row_dimensions[5].height = 24
    widths(ws, {'A': 40, **{CL(1 + m): 11 for m in range(1, 13)}, 'N': 13, 'O': 44})
    row = 6
    pos = {}
    for label, key, bold, note_ in LR_LINES:
        if label is None:
            row += 1
            continue
        pos[key] = row
        cell = plain(ws, row, 'A', label)
        if bold:
            cell.font = F_TOTAL
        fm = PCT if key == 'RATE' else TON if key in TONS else MONEY
        for m in range(1, 13):
            col_ = CL(1 + m)
            if key == 'RATE':
                f = f'=IF(N({col_}{pos["sales"]})=0,"",{col_}{pos["gross"]}/{col_}{pos["sales"]})'
            elif key.startswith('PT:'):
                f = f'=IF(N(INDEX(yd_out,{m + 1}))=0,"",INDEX(yd_{key[3:]},{m + 1})/INDEX(yd_out,{m + 1}))'
            else:
                f = '=' + '+'.join(f'INDEX(yd_{k},{m + 1})' for k in key.split('+'))
            (total if bold else plain)(ws, row, col_, f, fm)
        if key == 'RATE':
            fN = f'=IF(N(N{pos["sales"]})=0,"",N{pos["gross"]}/N{pos["sales"]})'
        elif key.startswith('PT:'):
            fN = f'=IF(N(N{pos["out"]})=0,"",N{pos[{"rev": "rev", "cogs": "cogs", "net": "net"}[key[3:]]]}/N{pos["out"]})'
        else:
            fN = ytd(row)
        (total if bold else plain)(ws, row, 'N', fN, fm)
        plain(ws, row, 'O', note_ or '').font = F_HELPER
        row += 1
    ws.conditional_formatting.add(f'B6:M{row}', FormulaRule(formula=['COLUMN(B6)-1>选月'], font=Font(color='FFA6A6A6')))
    ws.freeze_panes = 'B6'
    landscape(ws)
    ROWS['lr'] = pos
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$O${row - 1}"


# ===================================================================================== 资产负债表
def build_zcb(ws, r):
    title(ws, '资产负债表（管理口径，月末；月份在【首页】改）', 'D')
    note(ws, '每一行都从录入本算：货币资金＝资金汇总的账户余额（私户负数算其他应付）；应收、预收按每个客户分正负，应付、预付按每个供应商分；'
             '其他应收、其他应付＝往来款类别、股东往来、设备款（没填供应商的设备、卖设备的钱）按正负分；存货＝【月末库存】；'
             '未分配利润＝开账时倒算＋开账以后的利润－宣告的分红。待查＝资金台帐、采购费用登记类别没选对的（改好就没了）。最后一行核对应该是 0。',
         'D', height=56)
    period_line(ws, 3, 'D', '="月末："&TEXT(月末,"yyyy年m月d日")&"；年初栏＝"&TEXT(年初日,"yyyy年m月d日")&IF(年初<=开账日期,"（开账时）","")')
    heads(ws, 5, 'A', ['项目', '月末', '年初', '说明'], height=24)
    for c, w in zip('ABCD', [38, 16, 16, 52]):
        ws.column_dimensions[c].width = w
    # hidden helpers: 月末库存 of each element at 月末 / 年初日 / 开账前一天 (F..H), 开账倒算 (J)
    helper(ws, 4, 'F', '库存·月末')
    helper(ws, 4, 'G', '库存·年初')
    helper(ws, 4, 'H', '库存·开账')
    for n_, k in enumerate(KC_IDX):
        helper(ws, 5 + n_, 'E', ELEM[k - 1])
        helper(ws, 5 + n_, 'F', '=' + stock_at(r, k, '月末'), MONEY)
        helper(ws, 5 + n_, 'G', '=' + stock_at(r, k, '年初日'), MONEY)
        helper(ws, 5 + n_, 'H', '=' + stock_at(r, k, '(开账日期-1)'), MONEY)
    s0, s1 = 5, 4 + len(KC_IDX)
    nm('库存月末', f"'{ws.title}'!$F${s0}:$F${s1}")
    nm('库存年初', f"'{ws.title}'!$G${s0}:$G${s1}")
    nm('库存开账', f"'{ws.title}'!$H${s0}:$H${s1}")
    zj = r.zj
    L = lambda d: (f'(SUMIFS({r.zc("eq_u")},{upto(r.zc("bdate"), d)})-SUMIFS({r.zc("dp_u")},{upto(r.zc("dd"), d)})'
                   f'+SUMIFS({zj("net")},{zj("ct")},{CT["资产购置处置"]},{upto(zj("date_u"), d)}))')
    T = lambda d: f'(SUMIFS({r.cg("tbd")},{upto(r.cg("date_u"), d)})-SUMIFS({zj("tbd")},{upto(zj("date_u"), d)}))'
    zsum = lambda ct_, d: f'SUMIFS({zj("net")},{zj("ct")},{ct_},{upto(zj("date_u"), d)})'

    def mk(c):
        d = c['d']
        return dict(
            cash=f'SUMIFS({c["zb"]},zb_pt,0)+SUMIFS({c["zb"]},zb_pt,1,{c["zb"]},">0")',
            ar=f'SUMIF({c["kd"]},">0")',
            pre=f'-SUMIF({c["gy"]},"<0")',
            oth_r=(f'SUMIFS({c["wl"]},wl_ct,{CT["往来款"]},{c["wl"]},">0")+SUMIF({c["cur"]},">0")-SUMIF({c["divp"]},"<0")'
                   f'+MAX(0,-{L(d)})'),
            tbd_r=f'MAX(0,{T(d)})',
            stock=f'SUM({c["stock"]})',
            fa=f'SUM({c["fa"]})',
            dep=f'SUM({c["dep"]})',
            loan=f'-SUMIFS({c["wl"]},wl_ct,{CT["借款"]})',
            ap=f'SUMIF({c["gy"]},">0")',
            adv=f'-SUMIF({c["kd"]},"<0")',
            wage=f'期初应付薪酬+SUMIFS({r.gz("net")},{r.gz("ok")},1,{upto(r.gz("mu"), d)})+{zsum(CT["发工资"], d)}',
            wh=f'期初代扣+SUMIFS({r.gz("wh")},{upto(r.gz("mu"), d)})+{zsum(CT["缴社保个税"], d)}',
            divp=f'SUMIF({c["divp"]},">0")',
            oth_p=(f'-SUMIFS({c["wl"]},wl_ct,{CT["往来款"]},{c["wl"]},"<0")-SUMIF({c["cur"]},"<0")+MAX(0,{L(d)})'
                   f'-SUMIFS({c["zb"]},zb_pt,1,{c["zb"]},"<0")'),
            tbd_p=f'MAX(0,-{T(d)})',
            cap=f'SUM({c["paid"]})',
            re=f'开账倒算+{c["profit"]}-SUMIFS({r.fh("amt_u")},{upto(r.fh("date_u"), d)})',
        )
    month = mk(dict(d='月末', zb='zb_m1', kd='kd_bal_m1', gy='gyd_bal_m1', wl='wl_m1', cur='gq_cur_m1', divp='gq_divp_m1',
                    stock='库存月末', fa='ad_cost_m1', dep='ad_accm1', paid='gq_paid_m1',
                    profit='(INDEX(yd_net,1)+SUMIFS(yd_net,yd_m,">=1",yd_m,"<="&选月))'))
    year0 = mk(dict(d='年初日', zb='zb_y0', kd='kd_bal_y0', gy='gyd_bal_y0', wl='wl_y0', cur='gq_cur_y0', divp='gq_divp_y0',
                    stock='库存年初', fa='ad_cost_y0', dep='ad_accy0', paid='gq_paid_y0', profit='INDEX(yd_net,1)'))
    lines = [
        ('资产', None, True, None),
        ('货币资金', 'cash', False, '公户、现金、微信等＋私户的正数（资金汇总）'),
        ('应收账款', 'ar', False, '客户欠的加工费（按客户，正数加起来）'),
        ('预付账款', 'pre', False, '多付给供应商的'),
        ('其他应收款', 'oth_r', False, '押金、借支等往来款（正数）、股东欠公司的、多付的分红、卖设备还没收的钱'),
        ('其他应收款（待查）', 'tbd_r', False, '资金台帐、采购费用登记类别没选对的'),
        ('存货（柴油、配件）', 'stock', False, '【月末库存】'),
        ('固定资产原值', 'fa', False, '【固定资产】在册的'),
        ('减：累计折旧', 'dep', False, None),
        ('固定资产净值', 'NBV', False, None),
        ('资产合计', 'SUMA', True, None),
        (None, None, False, None),
        ('负债', None, True, None),
        ('短期借款', 'loan', False, '借款类收支类别：期初＋借入－归还'),
        ('应付账款', 'ap', False, '欠供应商的（按供应商，正数加起来；含开账后买设备记应付的）'),
        ('预收账款', 'adv', False, '客户先付的加工费'),
        ('应付职工薪酬', 'wage', False, '期初＋工资表实发－发工资'),
        ('应交税费（代扣代缴社保、个税）', 'wh', False, '期初＋工资表扣的和公司交的社保－已交的'),
        ('应付股利', 'divp', False, '宣告了还没付的分红（按股东）'),
        ('其他应付款', 'oth_p', False, '往来款（负数）、公司欠股东的、没填供应商的设备还没付的钱、私户垫的钱'),
        ('其他应付款（待查）', 'tbd_p', False, '资金台帐类别没选对的收入'),
        ('负债合计', 'SUML', True, None),
        (None, None, False, None),
        ('所有者权益', None, True, None),
        ('实收资本', 'cap', False, '股东实缴出资：期初实缴＋资金台帐股东投入'),
        ('未分配利润', 're', False, '开账时倒算＋开账以后的净利润－宣告的分红'),
        ('所有者权益合计', 'SUME', True, None),
        ('负债和所有者权益合计', 'SUMLE', True, None),
        (None, None, False, None),
        ('核对（资产－负债－权益，应为 0）', 'CHK', True, None),
    ]
    row = 6
    pos = {}
    for label, key, bold, note_ in lines:
        if label is None:
            row += 1
            continue
        pos[key or label] = row
        if key is None:
            section(ws, row, label)
            row += 1
            continue
        plain(ws, row, 'A', label).font = F_TOTAL if bold else F_PLAIN
        for col_, src in (('B', month), ('C', year0)):
            p = lambda k: f'{col_}{pos[k]}'
            if key == 'NBV':
                f = f'={p("fa")}-{p("dep")}'
            elif key == 'SUMA':
                f = f'={p("cash")}+{p("ar")}+{p("pre")}+{p("oth_r")}+{p("tbd_r")}+{p("stock")}+{p("NBV")}'
            elif key == 'SUML':
                f = f'=SUM({p("loan")}:{p("tbd_p")})'
            elif key == 'SUME':
                f = f'={p("cap")}+{p("re")}'
            elif key == 'SUMLE':
                f = f'={p("SUML")}+{p("SUME")}'
            elif key == 'CHK':
                f = f'=ROUND({p("SUMA")}-{p("SUMLE")},2)'
            else:
                f = '=' + src[key]
            (total if bold else plain)(ws, row, col_, f, MONEY)
        plain(ws, row, 'D', note_ or '').font = F_HELPER
        row += 1
    chk = pos['CHK']
    cf_bad(ws, f'B{chk}:C{chk}', f'ABS(B{chk})>0.005')
    for k in ('wage', 'wh'):
        cf_remind(ws, f'B{pos[k]}:C{pos[k]}', f'B{pos[k]}<-0.005')
    # 开账倒算: opening assets − liabilities − 期初实缴 (hidden J3)
    helper(ws, 2, 'J', '开账倒算')
    helper(ws, 3, 'J', (f'=ROUND(SUM(zb_open)+SUM(kd_open)-SUM(gyd_open)+SUM(wl_open)+SUM(gq_cur0)-SUM(gq_div0)+SUM(库存开账)'
                        f'+SUMIFS({r.zc("cost_u")},{r.zc("bdate")},"<"&开账日期)-SUMIFS({r.zc("pre_u")},{r.zc("bdate")},"<"&开账日期)'
                        f'-期初应付薪酬-期初代扣-SUM(gq_paid0),2)'), MONEY)
    nm('开账倒算', f"'{ws.title}'!$J$3")
    for c in 'EFGHJ':
        ws.column_dimensions[c].hidden = True
    ws.freeze_panes = 'B6'
    landscape(ws, portrait=True)
    ROWS['zcb'] = pos
    nm('zcb_chk', f"'{ws.title}'!$B${chk}")
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$D${row - 1}"


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last_col = 'L'
    title(ws, '资金汇总（每个账户的收支、余额；月份在【首页】改）', last_col)
    note(ws, '① 每个账户：月初余额＋本月收入－本月支出＋转入－转出＝月末余额，跟资金台帐那个账户记到月末的余额一样；内部转账（账户之间倒钱）只算转入、转出。'
             '② 本月、本年每个收支类别的收入、支出。③ 借款、往来款类别的余额（正数＝别人欠我们，负数＝我们欠别人），资产负债表的短期借款、'
             '其他应收、其他应付从这里取。这不是利润表：付供应商款、股东投入、借款都算在里面。', last_col, height=48)
    period_line(ws, 3, last_col)
    z = r.zj
    section(ws, 5, '① 账户')
    heads(ws, 6, 'A', ['账户', '类型', '年初余额', '月初余额', '本月收入', '本月支出', '本月转入', '本月转出', '月末余额', '本年收入', '本年支出',
                       '账号'], height=36)
    at = 7
    a0 = at + 1
    pm = lambda rng: per(rng, '月初', '月末')
    py = lambda rng: per(rng, '(年初日+1)', '月末')
    acc_name, acc_type = r.acc('name'), r.acc('type')
    bal = lambda jj, d: (f'ROUND(N(INDEX({r.acc("open")},{jj}))+SUMIFS({z("net")},{z("acct_i")},{jj},{upto(z("date_u"), d)})'
                         f'-SUMIFS({z("net")},{z("peer_i")},{jj},{upto(z("date_u"), d)}),2)')
    for jj in range(1, N_ACC + 1):
        x = a0 + jj - 1
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'A', f'={tr(f"INDEX({acc_name},{jj})")}').border = Border()
        plain(ws, x, 'B', g(f'{tr(f"INDEX({acc_type},{jj})")}')).border = Border()
        plain(ws, x, 'C', g(bal(jj, '年初日')), MONEY).border = Border()
        plain(ws, x, 'D', g(bal(jj, '(月初-1)')), MONEY).border = Border()
        inc = lambda P: f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},0,{z("net")},">0",{P})'
        out = lambda P: f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},0,{z("net")},"<0",{P})'
        plain(ws, x, 'E', g(inc(pm(z('date_u')))), MONEY).border = Border()
        plain(ws, x, 'F', g(out(pm(z('date_u')))), MONEY).border = Border()
        plain(ws, x, 'G', g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},">0",{z("net")},">0",{pm(z("date_u"))})'
                            f'-SUMIFS({z("net")},{z("peer_i")},{jj},{z("net")},"<0",{pm(z("date_u"))})'), MONEY).border = Border()
        plain(ws, x, 'H', g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},">0",{z("net")},"<0",{pm(z("date_u"))})'
                            f'+SUMIFS({z("net")},{z("peer_i")},{jj},{z("net")},">0",{pm(z("date_u"))})'), MONEY).border = Border()
        plain(ws, x, 'I', g(f'ROUND(D{x}+E{x}-F{x}+G{x}-H{x},2)'), MONEY).border = Border()
        plain(ws, x, 'J', g(inc(py(z('date_u')))), MONEY).border = Border()
        plain(ws, x, 'K', g(out(py(z('date_u')))), MONEY).border = Border()
        plain(ws, x, 'L', g(f'INDEX({r.acc("no")},{jj})&""')).border = Border()
        helper(ws, x, 'N', f'=IF($A{x}="",0,N(INDEX({r.acc("open")},{jj})))', MONEY)
        helper(ws, x, 'O', f'=IF($A{x}="",0,N(INDEX({r.acc("t")},{jj})))', INT)
        helper(ws, x, 'P', f'=N(C{x})', MONEY)
        helper(ws, x, 'Q', f'=N(I{x})', MONEY)
    a1 = a0 + N_ACC - 1
    lined(ws, f'A{a0}:L{a1}', f'$A{a0}<>""')
    total(ws, at, 'A', '合计')
    total(ws, at, 'B')
    for cc in 'CDEFGHIJK':
        total(ws, at, cc, f'=SUM({cc}{a0}:{cc}{a1})', MONEY)
    total(ws, at, 'L')
    for k, cc in (('zb_open', 'N'), ('zb_pt', 'O'), ('zb_y0', 'P'), ('zb_m1', 'Q')):
        nm(k, f"'{ws.title}'!${cc}${a0}:${cc}${a1}")
    ROWS['zb'] = dict(a0=a0, at=at)
    # ② 收支类别
    s0 = a1 + 2
    section(ws, s0, '② 本月、本年收支类别（本年有收支的）')
    heads(ws, s0 + 1, 'A', ['收支类别', '类型', '本月收入', '本月支出', '本年收入', '本年支出', '本年笔数'], height=24)
    i1 = s0 + 2
    for jj in range(1, N_CAT + 1):
        x = i1 + jj - 1
        e = lambda k: f'INDEX({r.cat(k)},{jj})'
        helper(ws, x, 'S', f'=IF({tr(e("name"))}="",0,IF(COUNTIFS({z("cat_i")},{jj},{z("ok")},1,{py(z("date_u"))})>0,1,0))', INT)
        helper(ws, x, 'T', f'=SUM($S${i1}:S{x})', INT)
        helper(ws, x, 'U', f'=IFERROR(MATCH({jj},$T${i1}:$T${i1 + N_CAT - 1},0),0)', INT)
        it = f'$U{x}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        cs = lambda sign, P: f'{"-" if sign < 0 else ""}SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},"{">" if sign > 0 else "<"}0",{z("peer_i")},0,{P})'
        plain(ws, x, 'A', g(f'INDEX({r.cat("name")},{it})&""')).border = Border()
        plain(ws, x, 'B', g(f'INDEX({r.cat("type")},{it})&""')).border = Border()
        plain(ws, x, 'C', g(cs(1, pm(z('date_u')))), MONEY).border = Border()
        plain(ws, x, 'D', g(cs(-1, pm(z('date_u')))), MONEY).border = Border()
        plain(ws, x, 'E', g(cs(1, py(z('date_u')))), MONEY).border = Border()
        plain(ws, x, 'F', g(cs(-1, py(z('date_u')))), MONEY).border = Border()
        plain(ws, x, 'G', g(f'COUNTIFS({z("cat_i")},{it},{z("ok")},1,{py(z("date_u"))})'), INT).border = Border()
    i9 = i1 + N_CAT - 1
    lined(ws, f'A{i1}:G{i9}', f'$U{i1}>0')
    ROWS['zb']['cat0'] = i1
    # ③ 借款、往来款余额
    w0 = i9 + 2
    section(ws, w0, '③ 借款、往来款余额（正数＝别人欠我们，负数＝我们欠别人）')
    heads(ws, w0 + 1, 'A', ['收支类别', '类型', '年初余额', '本年付出去', '本年收回来', '月末余额'], height=24)
    j1 = w0 + 2
    for jj in range(1, N_CAT + 1):
        x = j1 + jj - 1
        e = lambda k: f'INDEX({r.cat(k)},{jj})'
        ctc = f'$X{x}'
        helper(ws, x, 'X', f'=N({e("ct")})', INT)
        helper(ws, x, 'Y', f'=IF(OR({ctc}={CT["借款"]},{ctc}={CT["往来款"]}),N({e("open")}),0)', MONEY)
        helper(ws, x, 'Z', f'=IF(OR({ctc}={CT["借款"]},{ctc}={CT["往来款"]}),ROUND($Y{x}-SUMIFS({z("net")},{z("cat_i")},{jj},'
                           f'{upto(z("date_u"), "年初日")}),2),0)', MONEY)
        helper(ws, x, 'AA', f'=IF(OR({ctc}={CT["借款"]},{ctc}={CT["往来款"]}),ROUND($Y{x}-SUMIFS({z("net")},{z("cat_i")},{jj},'
                            f'{upto(z("date_u"), "月末")}),2),0)', MONEY)
        helper(ws, x, 'AB', (f'=IF(AND({tr(e("name"))}<>"",OR({ctc}={CT["借款"]},{ctc}={CT["往来款"]}),OR($Y{x}<>0,ABS($Z{x})>0.005,'
                             f'ABS($AA{x})>0.005,COUNTIFS({z("cat_i")},{jj},{z("ok")},1,{py(z("date_u"))})>0)),1,0)'), INT)
        helper(ws, x, 'AC', f'=SUM($AB${j1}:AB{x})', INT)
        helper(ws, x, 'AD', f'=IFERROR(MATCH({jj},$AC${j1}:$AC${j1 + N_CAT - 1},0),0)', INT)
        it = f'$AD{x}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        plain(ws, x, 'A', g(f'INDEX({r.cat("name")},{it})&""')).border = Border()
        plain(ws, x, 'B', g(f'INDEX({r.cat("type")},{it})&""')).border = Border()
        plain(ws, x, 'C', g(f'INDEX($Z${j1}:$Z${j1 + N_CAT - 1},{it})'), MONEY).border = Border()
        plain(ws, x, 'D', g(f'-SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},"<0",{py(z("date_u"))})'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},">0",{py(z("date_u"))})'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'INDEX($AA${j1}:$AA${j1 + N_CAT - 1},{it})'), MONEY).border = Border()
    j9 = j1 + N_CAT - 1
    lined(ws, f'A{j1}:F{j9}', f'$AD{j1}>0')
    for k, cc in (('wl_ct', 'X'), ('wl_open', 'Y'), ('wl_y0', 'Z'), ('wl_m1', 'AA')):
        nm(k, f"'{ws.title}'!${cc}${j1}:${cc}${j9}")
    ROWS['zb']['wl0'] = j1
    for cc in ('N', 'O', 'P', 'Q', 'S', 'T', 'U', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD'):
        ws.column_dimensions[cc].hidden = True
    widths(ws, {'A': 18, 'B': 12, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 15, 'J': 14, 'K': 14, 'L': 22})
    helper(ws, 2, 'M', f'={j1 - 1}+MAX(1,MAX(AC{j1}:AC{j9}))', INT)
    ws.column_dimensions['M'].hidden = True
    ws.freeze_panes = 'B5'
    landscape(ws)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$L$1:$L${j9},'{t}'!$M$2)"


# ===================================================================================== 股东权益
def build_gq(ws, r):
    last_col = 'M'
    title(ws, '股东权益（合资各方：出资、应享利润、分红、往来；月份在【首页】改）', last_col)
    note(ws, '① 每个股东：实缴出资（期初实缴＋资金台帐股东投入）、按持股比例应享的利润和未分配利润、宣告的分红、还没付的分红（应付股利）、'
             '往来余额（正数＝他欠公司，负数＝公司欠他）。权益合计＝实缴出资＋应享的未分配利润（分红宣告以后从未分配利润转到应付股利）。'
             '② 可分配利润：未分配利润＝开账时的未分配利润（倒算）＋开账以后的净利润－宣告的分红。③ 本年的利润分配记录。'
             '应享利润按【股东】表现在的持股比例算，比例中途变过的要另外算。', last_col, height=60)
    period_line(ws, 3, last_col)
    section(ws, 5, '① 各股东')
    heads(ws, 6, 'A', ['股东', '持股比例', '认缴出资', '年初实缴', '本年投入', '月末实缴', '未实缴', '本年应享利润', '应享的\n未分配利润',
                       '权益合计', '本年宣告分红', '应付股利\n（月末）', '往来余额\n（月末；正＝他欠公司）'], height=48)
    z, fh = r.zj, r.fh
    p0 = 7
    hc = dict(pct='O', paid0='P', cur0='Q', div0='R', paid_y0='S', paid_m1='T', cur_y0='U', cur_m1='V', divp_y0='W', divp_m1='X',
              decl_y='Y', show='Z')
    for k, cc in hc.items():
        helper(ws, p0 - 1, cc, k)
    zs = lambda ct_, j, d: f'SUMIFS({z("net")},{z("ct")},{ct_},{z("ptn_i")},{j},{upto(z("date_u"), d)})'
    decl = lambda j, d: f'SUMIFS({fh(SK[j - 1])},{fh("ok")},1,{upto(fh("date_u"), d)})'
    for j in range(1, NG + 1):
        x = p0 + j - 1
        e = lambda k: f'INDEX({r.gd(k)},{j})'
        h = lambda k: f'${hc[k]}{x}'
        helper(ws, x, hc['pct'], f'=N({e("pct_u")})', PCT)
        helper(ws, x, hc['paid0'], f'=N({e("paid0")})', MONEY)
        helper(ws, x, hc['cur0'], f'=N({e("cur0")})', MONEY)
        helper(ws, x, hc['div0'], f'=N({e("div0")})', MONEY)
        helper(ws, x, hc['paid_y0'], f'=ROUND({h("paid0")}+{zs(CT["股东投入"], j, "年初日")},2)', MONEY)
        helper(ws, x, hc['paid_m1'], f'=ROUND({h("paid0")}+{zs(CT["股东投入"], j, "月末")},2)', MONEY)
        helper(ws, x, hc['cur_y0'], f'=ROUND({h("cur0")}-{zs(CT["股东往来"], j, "年初日")},2)', MONEY)
        helper(ws, x, hc['cur_m1'], f'=ROUND({h("cur0")}-{zs(CT["股东往来"], j, "月末")},2)', MONEY)
        helper(ws, x, hc['divp_y0'], f'=ROUND({h("div0")}+{decl(j, "年初日")}+{zs(CT["支付分红"], j, "年初日")},2)', MONEY)
        helper(ws, x, hc['divp_m1'], f'=ROUND({h("div0")}+{decl(j, "月末")}+{zs(CT["支付分红"], j, "月末")},2)', MONEY)
        helper(ws, x, hc['decl_y'], f'=ROUND({decl(j, "月末")}-{decl(j, "年初日")},2)', MONEY)
        helper(ws, x, hc['show'], (f'=IF(OR({tr(e("name"))}<>"",{h("pct")}<>0,{h("paid0")}<>0,{h("cur0")}<>0,{h("div0")}<>0,'
                                   f'{h("paid_m1")}<>0,{h("cur_m1")}<>0,{h("divp_m1")}<>0,{h("decl_y")}<>0),1,0)'), INT)
        g = lambda body: f'=IF({h("show")}=0,"",{body})'
        for cc, body, fm in (('A', f'IF({tr(e("name"))}="","（第{j}行没名字）",{tr(e("name"))})', None), ('B', h('pct'), PCT2),
                             ('C', f'IF(ISNUMBER({e("sub")}),{e("sub")},"")', MONEY), ('D', h('paid_y0'), MONEY),
                             ('E', f'{h("paid_m1")}-{h("paid_y0")}', MONEY), ('F', h('paid_m1'), MONEY),
                             ('G', f'IF(ISNUMBER({e("sub")}),ROUND({e("sub")}-{h("paid_m1")},2),"")', MONEY),
                             ('H', f'ROUND(本年净利润*{h("pct")},2)', MONEY), ('I', f'ROUND(月末未分配利润*{h("pct")},2)', MONEY),
                             ('J', f'ROUND({h("paid_m1")}+月末未分配利润*{h("pct")},2)', MONEY), ('K', h('decl_y'), MONEY),
                             ('L', h('divp_m1'), MONEY), ('M', h('cur_m1'), MONEY)):
            plain(ws, x, cc, g(body), fm).border = Border()
    p9 = p0 + NG - 1
    lined(ws, f'A{p0}:M{p9}', f'${hc["show"]}{p0}=1')
    tt = p9 + 1
    total(ws, tt, 'A', '合计')
    total(ws, tt, 'B', f'=SUM({hc["pct"]}{p0}:{hc["pct"]}{p9})', PCT2)
    total(ws, tt, 'C', f'=SUM(C{p0}:C{p9})', MONEY)
    for cc, k in (('D', 'paid_y0'), ('F', 'paid_m1'), ('K', 'decl_y'), ('L', 'divp_m1'), ('M', 'cur_m1')):
        total(ws, tt, cc, f'=SUM({hc[k]}{p0}:{hc[k]}{p9})', MONEY)
    total(ws, tt, 'E', f'=F{tt}-D{tt}', MONEY)
    for cc in 'GHIJ':
        total(ws, tt, cc, f'=SUM({cc}{p0}:{cc}{p9})', MONEY)
    cf_remind(ws, f'B{tt}', f'ABS(B{tt}-1)>0.00005')
    for k, cc in hc.items():
        if k != 'show':
            nm(f'gq_{k}', f"'{ws.title}'!${cc}${p0}:${cc}${p9}")
    ROWS['gq'] = dict(p0=p0, tt=tt)
    # ② 可分配利润
    b0 = tt + 2
    section(ws, b0, '② 可分配利润（未分配利润）')
    heads(ws, b0 + 1, 'A', ['项目', '', '', '金额'], height=24)
    ws.merge_cells(f'A{b0 + 1}:C{b0 + 1}')
    items = [('开账时的未分配利润（开账倒算）', '=开账倒算'),
             ('开账以后的净利润（到月末）', '=INDEX(yd_net,1)+SUMIFS(yd_net,yd_m,">=1",yd_m,"<="&选月)'),
             ('开账以后宣告的分红（到月末）', f'=SUMIFS({fh("amt_u")},{upto(fh("date_u"), "月末")})'),
             ('未分配利润（月末）', f'=ROUND(D{b0 + 2}+D{b0 + 3}-D{b0 + 4},2)'),
             ('其中：本年净利润（1 月到选的月份）', '=SUMIFS(yd_net,yd_m,">=1",yd_m,"<="&选月)'),
             ('本年宣告的分红', f'=SUMIFS({fh("amt_u")},{per(fh("date_u"), "(年初日+1)", "月末")})')]
    for k, (lab, f) in enumerate(items):
        x = b0 + 2 + k
        ws.merge_cells(f'A{x}:C{x}')
        plain(ws, x, 'A', lab).font = F_TOTAL if k == 3 else F_PLAIN
        (total if k == 3 else plain)(ws, x, 'D', f, MONEY)
    nm('月末未分配利润', f"'{ws.title}'!$D${b0 + 5}")
    nm('本年净利润', f"'{ws.title}'!$D${b0 + 6}")
    ROWS['gq']['b0'] = b0 + 2
    # ③ 利润分配记录（本年）
    d0 = b0 + 2 + len(items) + 1
    section(ws, d0, '③ 本年的利润分配记录（宣告日期在 1 月到选的月份）')
    gd_name = r.gd('name')
    for j in range(1, NG + 1):
        ws.cell(d0 + 1, 3 + j, f'=IF({tr(f"INDEX({gd_name},{j})")}="","股东{j}",'
                               f'{tr(f"INDEX({gd_name},{j})")})')
    heads(ws, d0 + 1, 'A', ['宣告日期', '说明', '分给股东合计'], height=30)
    for j in range(1, NG + 1):
        c_ = ws.cell(d0 + 1, 3 + j)
        c_.font, c_.fill, c_.alignment, c_.border = F_HEAD, FILL_HEAD, A_HEAD, BORDER
    l0 = d0 + 2
    for jj in range(1, N_FH + 1):
        x = l0 + jj - 1
        helper(ws, x, 'AF', f'=IF(AND(INDEX({fh("ok")},{jj})=1,INDEX({fh("date_u")},{jj})>年初日,INDEX({fh("date_u")},{jj})<=月末),1,0)', INT)
        helper(ws, x, 'AG', f'=SUM($AF${l0}:AF{x})', INT)
        helper(ws, x, 'AH', f'=IFERROR(MATCH({jj},$AG${l0}:$AG${l0 + N_FH - 1},0),0)', INT)
        it = f'$AH{x}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        plain(ws, x, 'A', g(f'INDEX({fh("date_u")},{it})'), DATE).border = Border()
        plain(ws, x, 'B', g(f'INDEX({fh("memo")},{it})&""')).border = Border()
        plain(ws, x, 'C', g(f'INDEX({fh("amt_u")},{it})'), MONEY).border = Border()
        for j in range(1, NG + 1):
            plain(ws, x, 3 + j, g(f'N(INDEX({fh(SK[j - 1])},{it}))'), MONEY).border = Border()
    l9 = l0 + N_FH - 1
    lined(ws, f'A{l0}:M{l9}', f'$AH{l0}>0')
    ROWS['gq']['l0'] = l0
    for cc in list(hc.values()) + ['AF', 'AG', 'AH']:
        ws.column_dimensions[cc].hidden = True
    widths(ws, {'A': 16, 'B': 22, 'C': 14, **{CL(3 + j): 13 for j in range(1, NG + 1)}})
    ws.column_dimensions['B'].width = 22
    helper(ws, 2, 'N', f'={l0 - 1}+MAX(1,MAX(AG{l0}:AG{l9}))', INT)
    ws.column_dimensions['N'].hidden = True
    ws.freeze_panes = 'B5'
    landscape(ws)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$M$1:$M${l9},'{t}'!$N$2)"


# ===================================================================================== 生产统计
def prod_names(r):
    return [f'=INDEX({r.pr("show")},{k})&"（吨）"' for k in range(1, NP + 1)]


def build_sct(ws, r):
    last_col = 'Q'
    title(ws, '生产统计（产量、投料、成品率、开机、用电、柴油；年份、月份在【首页】改）', last_col)
    note(ws, '① 首页年份每个月的原石进场、投料、各产品产量、成品率（产量÷投料）。② 每个月的运行小时、停机小时、开机率、台时产量（产量÷运行小时）、'
             '用电、柴油和每吨消耗，电费、柴油费（加工成本里的）和单价。③ 首页选的那个月每一天。④ 那个月每个客户（原石是客户的，'
             '月末原石结存＝期初＋进场－投料，只记吨数对账）。数都从【生产日报】来（开账以前的、客户不对的行不算）。', last_col, height=48)
    period_line(ws, 3, last_col)
    yd = lambda k, m: f'INDEX(yd_{k},{m + 1})'
    names = prod_names(r)
    # ① 产量
    section(ws, 5, '① 产量（按月，吨）')
    heads(ws, 6, 'A', ['月份', '原石进场', '投料'], height=40)
    for k, f in enumerate(names):
        head(ws, 6, 4 + k, f)
    head(ws, 6, 4 + NP, '产量合计')
    head(ws, 6, 5 + NP, '成品率')
    m0 = 7
    pc = [CL(4 + k) for k in range(NP)]
    out_c, yld_c = CL(4 + NP), CL(5 + NP)
    for m in range(1, 13):
        x = m0 + m - 1
        plain(ws, x, 'A', f'=选年&"年{m}月"')
        plain(ws, x, 'B', '=' + yd('stone', m), TON)
        plain(ws, x, 'C', '=' + yd('feed', m), TON)
        for k in range(NP):
            plain(ws, x, pc[k], '=' + yd(f'o{k + 1}', m), TON)
        plain(ws, x, out_c, '=' + yd('out', m), TON)
        plain(ws, x, yld_c, f'=IF(N(C{x})=0,"",{out_c}{x}/C{x})', PCT)
    t1 = m0 + 12
    total(ws, t1, 'A', '本年（到选的月份）')
    for cc in ['B', 'C'] + pc + [out_c]:
        total(ws, t1, cc, f'=SUMPRODUCT((ROW({cc}{m0}:{cc}{t1 - 1})-{m0 - 1}<=选月)*{cc}{m0}:{cc}{t1 - 1})', TON)
    total(ws, t1, yld_c, f'=IF(N(C{t1})=0,"",{out_c}{t1}/C{t1})', PCT)
    ws.conditional_formatting.add(f'A{m0}:{yld_c}{t1 - 1}', FormulaRule(formula=[f'ROW(A{m0})-{m0 - 1}>选月'], font=Font(color='FFA6A6A6')))
    # ② 指标
    s2 = t1 + 2
    section(ws, s2, '② 生产指标（按月）')
    heads(ws, s2 + 1, 'A', ['月份', '运行小时', '停机小时', '开机率', '台时产量\n（吨/小时）', '用电（度）', '每吨用电\n（度/吨）', '电费',
                            '电价\n（元/度）', '柴油（升）', '每吨柴油\n（升/吨）', '柴油费', '油价\n（元/升）'], height=40)
    i0 = s2 + 2
    for m in range(1, 14):
        x = i0 + m - 1
        if m <= 12:
            plain(ws, x, 'A', f'=选年&"年{m}月"')
            vals = {'B': yd('hours', m), 'C': yd('down', m), 'F': yd('kwh', m), 'H': yd('e2', m), 'J': yd('oil', m), 'L': yd('e3', m)}
            for cc, v in vals.items():
                plain(ws, x, cc, '=' + v, QTY if cc in 'BCFJ' else MONEY)
            o = yd('out', m)
            put_ = plain
        else:
            total(ws, x, 'A', '本年（到选的月份）')
            for cc in 'BCFHJL':
                total(ws, x, cc, f'=SUMPRODUCT((ROW({cc}{i0}:{cc}{x - 1})-{i0 - 1}<=选月)*{cc}{i0}:{cc}{x - 1})', QTY if cc in 'BCFJ' else MONEY)
            o = f'{out_c}{t1}'
            put_ = total
        put_(ws, x, 'D', f'=IF(N(B{x})+N(C{x})=0,"",B{x}/(B{x}+C{x}))', PCT)
        put_(ws, x, 'E', f'=IF(N(B{x})=0,"",{o}/B{x})', RATIO)
        put_(ws, x, 'G', f'=IF(N({o})=0,"",F{x}/{o})', RATIO)
        put_(ws, x, 'I', f'=IF(N(F{x})=0,"",H{x}/F{x})', RATIO)
        put_(ws, x, 'K', f'=IF(N({o})=0,"",J{x}/{o})', RATIO)
        put_(ws, x, 'M', f'=IF(N(J{x})=0,"",L{x}/J{x})', RATIO)
    i9 = i0 + 12
    ws.conditional_formatting.add(f'A{i0}:M{i9 - 1}', FormulaRule(formula=[f'ROW(A{i0})-{i0 - 1}>选月'], font=Font(color='FFA6A6A6')))
    # ③ 每天
    s3 = i9 + 2
    section(ws, s3, '="③ "&选年&"年"&选月&"月每天"')
    heads(ws, s3 + 1, 'A', ['日期', '原石进场', '投料'], height=40)
    for k, f in enumerate(names):
        head(ws, s3 + 1, 4 + k, f)
    dh = ['产量合计', '运行小时', '停机小时', '用电（度）', '柴油（升）']
    for k, h in enumerate(dh):
        head(ws, s3 + 1, 4 + NP + k, h)
    d0 = s3 + 2
    dcols = [('B', 'recv'), ('C', 'feed')] + [(pc[k], QK[k]) for k in range(NP)] + [(CL(4 + NP + k), key) for k, key in
                                                                                  enumerate(['qsum', 'hours', 'down', 'kwh', 'oil'])]
    for d in range(1, 32):
        x = d0 + d - 1
        helper(ws, x, 'S', f'=IF(月初+{d - 1}<=月末,月初+{d - 1},0)', DATE)
        dd = f'$S{x}'
        plain(ws, x, 'A', f'=IF({dd}=0,"",{dd})', MD)
        for cc, key in dcols:
            plain(ws, x, cc, f'=IF({dd}=0,"",SUMIFS({r.sc(key)},{r.sc("ok")},1,{r.sc("date_u")},{dd}))',
                  TON if key not in ('hours', 'down', 'kwh', 'oil') else QTY)
    d9 = d0 + 30
    total(ws, d9 + 1, 'A', '本月合计')
    for cc, key in dcols:
        total(ws, d9 + 1, cc, f'=SUM({cc}{d0}:{cc}{d9})', TON if key not in ('hours', 'down', 'kwh', 'oil') else QTY)
    ws.column_dimensions['S'].hidden = True
    # ④ 客户
    s4 = d9 + 3
    section(ws, s4, '="④ "&选年&"年"&选月&"月按客户"')
    K = lambda key: (lambda i, x: f'INDEX(kd_{key},{i})')
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '客户', None, None, K('name')), ('C', '原石进场（吨）', None, TON, K('stone_m')),
            ('D', '投料（吨）', None, TON, K('feed_m')), ('E', '产量（吨）', None, TON, K('out_m')), ('F', '加工费', None, MONEY, K('fee_m')),
            ('G', '月末原石结存（吨）', None, TON, K('stone_m1'))]
    l9 = listing(ws, s4 + 1, N_KH, 'kd_k_p', cols, 'T', height=30)
    ROWS['sct'] = dict(m0=m0, t1=t1, i0=i0, d0=d0, l0=s4 + 2, pc=pc, out=out_c, yld=yld_c)
    widths(ws, {'A': 16, 'B': 13, 'C': 12, **{c_: 11 for c_ in pc}, out_c: 12, yld_c: 9, 'O': 10, 'P': 11, 'Q': 11})
    ws.freeze_panes = 'B5'
    landscape(ws)
    print_rows(ws, 'U', s4 + 1, 'kd_k_p', last_col, l9)


# ===================================================================================== 单位成本
CB_ROWS = ([('产量（吨）', 'out', TON, True), ('投料（吨）', 'feed', TON, False), ('加工收入', 'rev', MONEY, False),
            ('每吨加工收入（元/吨）', 'PT:rev', MONEY, True), (None, '每吨成本（元/吨，按产量）', None, False)]
           + [(f'　　{e}', f'PT:e{k}', MONEY, False) for k, e in enumerate(ELEM, 1)]
           + [('营业成本／吨', 'PT:cogs', MONEY, True), ('期间费用／吨（管理、销售、财务、税金）', 'PT:per', MONEY, False),
              ('每吨毛利', 'PT:gross', MONEY, True), ('每吨净利润', 'PT:net', MONEY, True), (None, '成本金额', None, False)]
           + [(f'　　{e}', f'e{k}', MONEY, False) for k, e in enumerate(ELEM, 1)]
           + [('营业成本合计', 'cogs', MONEY, True), ('期间费用合计', 'per', MONEY, False), (None, '消耗', None, False),
              ('用电（度）', 'kwh', QTY, False), ('每吨用电（度/吨）', 'PT:kwh', RATIO, False), ('电价（元/度）', 'UP:e2/kwh', RATIO, False),
              ('柴油（升）', 'oil', QTY, False), ('每吨柴油（升/吨）', 'PT:oil', RATIO, False), ('油价（元/升）', 'UP:e3/oil', RATIO, False),
              ('运行小时', 'hours', QTY, False), ('台时产量（吨/小时）', 'UP:out/hours', RATIO, False)])
PER = ('admin', 'sell', 'fin', 'taxs')


def build_cb(ws, r):
    title(ws, '单位成本（每吨的加工成本，按成本要素；年份在【首页】改）', 'N')
    note(ws, '每吨成本＝这个月的成本÷这个月的产量（产量合计）。成本要素：人工（工资表计入生产的＋临时工）、电费、柴油、易损件、配件维修、'
             '场地租金、环保费、折旧（生产设备）、其他制造费用，跟利润表的营业成本一样（柴油、配件按【月末库存】算用掉的）。'
             '期间费用＝管理费用＋销售费用＋财务费用＋税金及附加。本年＝1 月到首页选的月份的合计再除。', 'N', height=48)
    period_line(ws, 3, 'N', '="年份："&选年&"年（本年到 "&选月&" 月）"')
    head(ws, 5, 'A', '项目')
    month_cols(ws, 5, total_label='本年')
    widths(ws, {'A': 34, **{CL(1 + m): 11 for m in range(1, 13)}, 'N': 13})
    pos = {}
    row = 6
    for label, key, fm, bold in CB_ROWS:
        if label is not None:
            pos[key] = row
        row += 1
    end = row

    def amt(k, m, col_):
        if k in pos:
            return f'{col_}{pos[k]}'
        parts = PER if k == 'per' else (k,)
        if m <= 12:
            return '(' + '+'.join(f'INDEX(yd_{p_},{m + 1})' for p_ in parts) + ')'
        return '(' + '+'.join(f'SUMIFS(yd_{p_},yd_m,">=1",yd_m,"<="&选月)' for p_ in parts) + ')'
    row = 6
    for label, key, fm, bold in CB_ROWS:
        if label is None:
            section(ws, row, key)
            row += 1
            continue
        plain(ws, row, 'A', label).font = F_TOTAL if bold else F_PLAIN
        put_ = total if bold else plain
        for m in range(1, 14):
            col_ = CL(1 + m)
            if key.startswith('PT:'):
                o = f'{col_}{pos["out"]}'
                f = f'=IF(N({o})=0,"",{amt(key[3:], m, col_)}/{o})'
            elif key.startswith('UP:'):
                a_, b_ = key[3:].split('/')
                f = f'=IF(N({amt(b_, m, col_)})=0,"",{amt(a_, m, col_)}/{amt(b_, m, col_)})'
            elif m <= 12:
                parts = PER if key == 'per' else (key,)
                f = '=' + '+'.join(f'INDEX(yd_{p_},{m + 1})' for p_ in parts)
            else:
                f = ytd(row)
            put_(ws, row, col_, f, fm)
        row += 1
    ws.conditional_formatting.add(f'B6:M{end}', FormulaRule(formula=['COLUMN(B6)-1>选月'], font=Font(color='FFA6A6A6')))
    ws.freeze_panes = 'B6'
    landscape(ws)
    ROWS['cb'] = pos
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$N${end - 1}"


# ===================================================================================== 加工收入对账 / 应付账款
def build_party(ws, r, kind):
    kh = kind == 'kh'
    p = 'kd' if kh else 'gyd'
    I = lambda key: (lambda i, x: f'INDEX({p}_{key},{i})')
    if kh:
        cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '客户', 14, None, I('name')),
                ('C', '月初应收', 13, MONEY, I('bal_m0')), ('D', '本月投料\n（吨）', 11, TON, I('feed_m')),
                ('E', '本月产量\n（吨）', 11, TON, I('out_m')), ('F', '本月加工费', 13, MONEY, I('fee_m')),
                ('G', '本月调整\n（扣款、折让…）', 12, MONEY, I('adj_m')), ('H', '本月收款', 13, MONEY, I('rcv_m')),
                ('I', '月末应收\n（负数＝预收）', 14, MONEY, I('bal_m1')), ('J', '还没到期', 12, MONEY, I('nd')),
                ('K', '逾期\n3 个月内', 11, MONEY, lambda i, x: f'INDEX(kd_u0,{i})-INDEX(kd_u3,{i})'),
                ('L', '逾期\n3～6 个月', 11, MONEY, lambda i, x: f'INDEX(kd_u3,{i})-INDEX(kd_u6,{i})'),
                ('M', '逾期\n6～12 个月', 11, MONEY, lambda i, x: f'INDEX(kd_u6,{i})-INDEX(kd_u12,{i})'),
                ('N', '逾期\n1 年以上', 11, MONEY, I('u12')), ('O', '本年加工费', 13, MONEY, I('fee_y')),
                ('P', '本年收款', 13, MONEY, I('rcv_y')), ('Q', '未开票\n（月末）', 12, MONEY, I('ni_m1')),
                ('R', '原石结存\n（吨）', 11, TON, I('stone_m1')),
                ('S', '最近收款', 11, DATE, lambda i, x: nz_date(f'INDEX(kd_last,{i})'))]
        last_col = 'S'
        title(ws, '加工收入对账（按客户：加工吨数、加工费、收款、欠款、账龄；月份在【首页】改）', last_col)
        note(ws, '每个有往来的客户一行：月初应收＋本月加工费＋本月调整－本月收款＝月末应收（负数＝客户先付的）。逾期：每个月的加工费到第「账期」'
                 '个月的月底要收齐（账期在【客户】表，空着按默认），过了没收就算逾期；这家所有的收款先冲最早的。未开票＝要发票的加工费－已开的发票'
                 '（不要发票的客户只扣开了的）。原石结存＝期初＋进场－投料（吨，只记数对账）。打印给客户的结算单看【加工结算单】。', last_col, height=48)
        sums = {'C': 'bal_m0', 'D': 'feed_m', 'E': 'out_m', 'F': 'fee_m', 'G': 'adj_m', 'H': 'rcv_m', 'I': 'bal_m1', 'J': 'nd', 'N': 'u12',
                'O': 'fee_y', 'P': 'rcv_y', 'Q': 'ni_m1', 'R': 'stone_m1'}
        buckets = {'K': ('u0', 'u3'), 'L': ('u3', 'u6'), 'M': ('u6', 'u12')}
        line4 = (f'="共 "&MAX(kd_k)&" 个客户；月末客户欠我们 "&{money_text("SUMIF(kd_bal_m1,{q}>0{q})".format(q=chr(34)))}'
                 f'&"，其中逾期 "&{money_text("SUM(kd_u0)")}&"，逾期 3 个月以上 "&{money_text("SUM(kd_u3)")}')
        hid, pc_ = 'U', 'V'
    else:
        cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '供应商', 14, None, I('name')),
                ('C', '月初应付', 13, MONEY, I('bal_m0')), ('D', '本月采购\n（含买设备记应付的）', 14, MONEY, I('buy_m')),
                ('E', '本月付款', 13, MONEY, I('pay_m')), ('F', '月末应付\n（负数＝预付）', 14, MONEY, I('bal_m1')),
                ('G', '还没到期', 12, MONEY, I('nd')),
                ('H', '到期没付\n3 个月内', 11, MONEY, lambda i, x: f'INDEX(gyd_u0,{i})-INDEX(gyd_u3,{i})'),
                ('I', '到期没付\n3～6 个月', 11, MONEY, lambda i, x: f'INDEX(gyd_u3,{i})-INDEX(gyd_u6,{i})'),
                ('J', '到期没付\n6～12 个月', 11, MONEY, lambda i, x: f'INDEX(gyd_u6,{i})-INDEX(gyd_u12,{i})'),
                ('K', '到期没付\n1 年以上', 11, MONEY, I('u12')), ('L', '本年采购', 13, MONEY, I('buy_y')),
                ('M', '本年付款', 13, MONEY, I('pay_y')), ('N', '未收票\n（月末）', 12, MONEY, I('ni_m1')),
                ('O', '最近付款', 11, DATE, lambda i, x: nz_date(f'INDEX(gyd_last,{i})')), ('P', '联系人', 10, None, I('contact'))]
        last_col = 'P'
        title(ws, '应付账款（按供应商：采购、付款、欠款、到期；月份在【首页】改）', last_col)
        note(ws, '每个有往来的供应商一行：月初应付＋本月采购（采购费用登记＋开账后买设备记应付的）－本月付款＝月末应付（负数＝我们先付的）。'
                 '到期没付：每笔采购到第「账期」个月的月底要付（账期在【供应商】表，空着按默认），过了没付的；付款先冲最早的。'
                 '未收票＝要发票的采购－已收的进项发票。', last_col, height=48)
        sums = {'C': 'bal_m0', 'D': 'buy_m', 'E': 'pay_m', 'F': 'bal_m1', 'G': 'nd', 'K': 'u12', 'L': 'buy_y', 'M': 'pay_y', 'N': 'ni_m1'}
        buckets = {'H': ('u0', 'u3'), 'I': ('u3', 'u6'), 'J': ('u6', 'u12')}
        line4 = (f'="共 "&MAX(gyd_k)&" 个供应商；月末欠供应商 "&{money_text("SUMIF(gyd_bal_m1,{q}>0{q})".format(q=chr(34)))}'
                 f'&"，其中到期没付 "&{money_text("SUM(gyd_u0)")}')
        hid, pc_ = 'R', 'S'
    period_line(ws, 3, last_col)
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', line4).font = F_PLAIN
    ws['A4'].border = Border()
    n = N_KH if kh else N_GY
    last = listing(ws, 5, n, f'{p}_k', cols, hid, height=48, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for colx, key in sums.items():
        total(ws, 6, colx, f'=SUM({p}_{key})', TON if key in ('feed_m', 'out_m', 'stone_m1') else MONEY)
    for colx, (a, b) in buckets.items():
        total(ws, 6, colx, f'=SUM({p}_{a})-SUM({p}_{b})', MONEY)
    for colx, *_ in cols:
        if colx not in sums and colx not in buckets and colx not in 'AB':
            total(ws, 6, colx)
    rng_ = f'{list(buckets)[0]}7:{"N" if kh else "K"}{last}'
    cf_remind(ws, rng_, f'N({list(buckets)[0]}7)>0.005')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, pc_, 6, f'{p}_k', last_col, last)
    ROWS[f'party_{kind}'] = dict(list0=7, cols={c[0]: c[1] for c in cols})


# ===================================================================================== 固定资产折旧
def build_zjb(ws, r):
    last_col = 'N'
    title(ws, '固定资产折旧（每台设备：原值、月折旧、本月、本年、累计折旧、净值；月份在【首页】改）', last_col)
    note(ws, '列出到月末已经买了、本年还在用（或者本年才处置）的设备。折旧按月直线法，买的下个月开始提，提满为止，处置的那个月照提；'
             '生产设备的折旧算加工成本，折旧计入选管理的算管理费用。合计行只算月末还在册的原值、累计折旧、净值（跟资产负债表一样）。', last_col, height=36)
    period_line(ws, 3, last_col)
    A = lambda key: (lambda i, x: f'INDEX(ad_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '编号', 9, None, A('no')), ('C', '名称', 16, None, A('name')),
            ('D', '类别', 10, None, A('cat')), ('E', '购置日期', 12, DATE, lambda i, x: nz_date(f'INDEX(ad_bdate,{i})')),
            ('F', '原值', 13, MONEY, A('cost')), ('G', '年限', 6, INT, A('years')), ('H', '月折旧额', 11, MONEY, A('md')),
            ('I', '本月折旧', 11, MONEY, A('dep_m')), ('J', '本年折旧', 12, MONEY, A('dep_y')),
            ('K', '累计折旧\n（月末）', 13, MONEY, A('acc_m1')),
            ('L', '净值\n（月末）', 13, MONEY, lambda i, x: f'IF(INDEX(ad_in_m1,{i})=1,INDEX(ad_cost,{i})-INDEX(ad_acc_m1,{i}),0)'),
            ('M', '状态', 8, None, A('state')),
            ('N', '计入', 6, None, lambda i, x: f'IF(INDEX(ad_line,{i})=2,"管理","生产")')]
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', f'="共 "&MAX(ad_k)&" 台；本月折旧 "&{money_text("SUM(ad_dep_m)")}&"（生产 "&{money_text("SUMIFS(ad_dep_m,ad_line,1)")}'
                      f'&"，管理 "&{money_text("SUMIFS(ad_dep_m,ad_line,2)")}&"），本年折旧 "&{money_text("SUM(ad_dep_y)")}').font = F_PLAIN
    ws['A4'].border = Border()
    last = listing(ws, 5, N_ZC, 'ad_k', cols, 'P', height=36, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C', '（月末在册）')
    for cc in 'DEGHMN':
        total(ws, 6, cc)
    total(ws, 6, 'F', '=SUM(ad_cost_m1)', MONEY)
    total(ws, 6, 'I', '=SUM(ad_dep_m)', MONEY)
    total(ws, 6, 'J', '=SUM(ad_dep_y)', MONEY)
    total(ws, 6, 'K', '=SUM(ad_accm1)', MONEY)
    total(ws, 6, 'L', '=SUM(ad_cost_m1)-SUM(ad_accm1)', MONEY)
    cf_remind(ws, f'M7:M{last}', 'M7="已处置"')
    ws.freeze_panes = 'D7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'Q', 6, 'ad_k', last_col, last)


# ===================================================================================== 工资汇总
def build_gzh(ws, r):
    last_col = 'L'
    title(ws, '工资汇总（按月、按人；年份、月份在【首页】改）', last_col)
    note(ws, '① 首页年份每个月：人数、应发、个人社保、个税、实发、公司社保、工资费用（应发＋公司社保：生产的算加工成本，管理的算管理费用）、'
             '资金台帐「发工资」付了多少、月末还欠员工的工资（应付职工薪酬）。② 首页选的那个月每个人的工资和本年（1 月到选的月份）合计。',
         last_col, height=36)
    period_line(ws, 3, last_col)
    section(ws, 5, '① 按月')
    heads(ws, 6, 'A', ['月份', '人数', '应发', '个人社保', '个税', '实发', '公司社保', '工资费用·生产', '工资费用·管理', '发工资（资金台帐）',
                       '月末欠发工资', '月末代扣代缴'], height=40)
    gz, z = r.gz, r.zj
    m0 = 7
    for m in range(1, 13):
        x = m0 + m - 1
        me = f'DATE(选年,{m + 1},0)'
        mb = f'DATE(选年,{m},1)'
        s_ = lambda k: f'SUMIFS({gz(k)},{gz("ok")},1,{gz("mu")},{me})'
        plain(ws, x, 'A', f'=选年&"年{m}月"')
        plain(ws, x, 'B', f'=COUNTIFS({gz("ok")},1,{gz("mu")},{me})', INT)
        for cc, k in (('C', 'gross'), ('D', 'soc_p'), ('E', 'tax'), ('F', 'net'), ('G', 'soc_c')):
            plain(ws, x, cc, '=' + s_(k), MONEY)
        plain(ws, x, 'H', f'=SUMIFS({gz("cost")},{gz("line_i")},1,{gz("mu")},{me})', MONEY)
        plain(ws, x, 'I', f'=SUMIFS({gz("cost")},{gz("line_i")},2,{gz("mu")},{me})', MONEY)
        plain(ws, x, 'J', f'=-SUMIFS({z("net")},{z("ct")},{CT["发工资"]},{per(z("date_u"), mb, me)})', MONEY)
        plain(ws, x, 'K', (f'=IF({me}<开账日期,"",ROUND(期初应付薪酬+SUMIFS({gz("net")},{gz("ok")},1,{upto(gz("mu"), me)})'
                           f'+SUMIFS({z("net")},{z("ct")},{CT["发工资"]},{upto(z("date_u"), me)}),2))'), MONEY)
        plain(ws, x, 'L', (f'=IF({me}<开账日期,"",ROUND(期初代扣+SUMIFS({gz("wh")},{upto(gz("mu"), me)})'
                           f'+SUMIFS({z("net")},{z("ct")},{CT["缴社保个税"]},{upto(z("date_u"), me)}),2))'), MONEY)
    t1 = m0 + 12
    total(ws, t1, 'A', '本年（到选的月份）')
    for cc in 'BCDEFGHIJ':
        total(ws, t1, cc, f'=SUMPRODUCT((ROW({cc}{m0}:{cc}{t1 - 1})-{m0 - 1}<=选月)*{cc}{m0}:{cc}{t1 - 1})', INT if cc == 'B' else MONEY)
    total(ws, t1, 'K')
    total(ws, t1, 'L')
    ws.conditional_formatting.add(f'A{m0}:L{t1 - 1}', FormulaRule(formula=[f'ROW(A{m0})-{m0 - 1}>选月'], font=Font(color='FFA6A6A6')))
    s2 = t1 + 2
    section(ws, s2, '="② "&选年&"年"&选月&"月每个人（本年＝1 月到 "&选月&" 月）"')
    E = lambda key: (lambda i, x: f'INDEX(ed_{key},{i})')
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '姓名', None, None, E('name')), ('C', '岗位', None, None, E('post')),
            ('D', '计入', None, None, E('line')), ('E', '出勤天数', None, QTY, E('days_m')), ('F', '应发', None, MONEY, E('gross_m')),
            ('G', '个人社保', None, MONEY, E('socp_m')), ('H', '个税', None, MONEY, E('tax_m')), ('I', '实发', None, MONEY, E('net_m')),
            ('J', '公司社保', None, MONEY, E('socc_m')), ('K', '本年应发', None, MONEY, E('gross_y')), ('L', '本年实发', None, MONEY, E('net_y'))]
    last = listing(ws, s2 + 1, N_YG, 'ed_k', cols, 'N', height=30)
    ROWS['gzh'] = dict(m0=m0, t1=t1, l0=s2 + 2)
    widths(ws, {'A': 16, 'B': 9, 'C': 13, 'D': 13, 'E': 11, 'F': 12, 'G': 12, 'H': 14, 'I': 14, 'J': 15, 'K': 14, 'L': 14})
    ws.freeze_panes = 'B5'
    landscape(ws)
    print_rows(ws, 'O', s2 + 1, 'ed_k', last_col, last)


# ===================================================================================== 发票汇总
RATE_LABELS = ['13%', '9%', '6%', '3%', '1%', '0%', '其他']


def build_fph(ws, r):
    last_col = 'J'
    title(ws, '发票汇总（开出的销项发票、收到的进项发票；年份、月份在【首页】改）', last_col)
    note(ws, '把电子税务局导出的发票整张贴到录入本【销项发票】【进项发票】，这里自动汇总（作废的不算，红字发票照算，不是本公司的票不算）。'
             '① 首页年份每个月；销项税额－进项税额只是参考（增值税按实际交的记在利润表的税金及附加）。② 本年（1 月到选的月份）按税率。'
             '③④ 按客户、供应商：未开票＝要发票的加工费（采购）－已开（收）的发票，期初未开票填在【客户】【供应商】表。', last_col, height=48)
    period_line(ws, 3, last_col)
    x, j = r.xx, r.jx
    ws.merge_cells(f'A4:{last_col}4')
    py = lambda rg: per(rg, '年初', '月末')
    plain(ws, 4, 'A', f'=IF(COUNTIFS({x("use")},1,{x("party_i")},0,{py(x("date_u"))})+COUNTIFS({j("use")},1,{j("party_i")},0,{py(j("date_u"))})=0,'
                      f'"✔ 本年的发票都认出了客户、供应商","✘ 有发票没认出客户或供应商：到录入本发票表看红字，手选「对应客户」「对应供应商」")')
    ws['A4'].border = Border()
    cf_bad(ws, 'A4', 'LEFT($A$4,1)="✘"')
    section(ws, 6, '① 按月')
    heads(ws, 7, 'A', ['月份', '销项张数', '销项金额', '销项税额', '销项价税合计', '进项张数', '进项金额', '进项税额', '进项价税合计',
                       '销项税额－进项税额\n（参考）'], height=36)
    m0 = 8
    for m in range(1, 13):
        rr = m0 + m - 1
        inm = lambda rg: per(rg, f'DATE(选年,{m},1)', f'DATE(选年,{m + 1},0)')
        plain(ws, rr, 'A', f'=选年&"年{m}月"')
        plain(ws, rr, 'B', f'=COUNTIFS({x("first")},1,{inm(x("date_u"))})', INT)
        plain(ws, rr, 'C', f'=SUMIFS({x("amt")},{x("use")},1,{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({x("tax")},{x("use")},1,{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({x("total")},{x("use")},1,{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'F', f'=COUNTIFS({j("first")},1,{inm(j("date_u"))})', INT)
        plain(ws, rr, 'G', f'=SUMIFS({j("amt")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'H', f'=SUMIFS({j("tax")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'I', f'=SUMIFS({j("total")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'J', f'=ROUND(D{rr}-H{rr},2)', MONEY)
    mt = m0 + 12
    total(ws, mt, 'A', '本年（到选的月份）')
    for cc in 'BCDEFGHIJ':
        total(ws, mt, cc, f'=SUMPRODUCT((ROW({cc}{m0}:{cc}{mt - 1})-{m0 - 1}<=选月)*{cc}{m0}:{cc}{mt - 1})', INT if cc in 'BF' else MONEY)
    ws.conditional_formatting.add(f'A{m0}:J{mt - 1}', FormulaRule(formula=[f'ROW(A{m0})-{m0 - 1}>选月'], font=Font(color='FFA6A6A6')))
    s2 = mt + 2
    section(ws, s2, '② 本年按税率（1 月到选的月份）')
    heads(ws, s2 + 1, 'A', ['税率', '销项张数', '销项金额', '销项税额', '销项价税合计', '进项张数', '进项金额', '进项税额', '进项价税合计'],
          height=30)
    b0 = s2 + 2
    for k, lab in enumerate(RATE_LABELS, 1):
        rr = b0 + k - 1
        plain(ws, rr, 'A', lab)
        plain(ws, rr, 'B', f'=COUNTIFS({x("first")},1,{x("rb")},{k},{py(x("date_u"))})', INT)
        plain(ws, rr, 'C', f'=SUMIFS({x("amt")},{x("use")},1,{x("rb")},{k},{py(x("date_u"))})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({x("tax")},{x("use")},1,{x("rb")},{k},{py(x("date_u"))})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({x("total")},{x("use")},1,{x("rb")},{k},{py(x("date_u"))})', MONEY)
        plain(ws, rr, 'F', f'=COUNTIFS({j("first")},1,{j("rb")},{k},{py(j("date_u"))})', INT)
        plain(ws, rr, 'G', f'=SUMIFS({j("amt")},{j("use")},1,{j("rb")},{k},{py(j("date_u"))})', MONEY)
        plain(ws, rr, 'H', f'=SUMIFS({j("tax")},{j("use")},1,{j("rb")},{k},{py(j("date_u"))})', MONEY)
        plain(ws, rr, 'I', f'=SUMIFS({j("total")},{j("use")},1,{j("rb")},{k},{py(j("date_u"))})', MONEY)
    bt = b0 + len(RATE_LABELS)
    total(ws, bt, 'A', '合计')
    for cc in 'BCDEFGHI':
        total(ws, bt, cc, f'=SUM({cc}{b0}:{cc}{bt - 1})', INT if cc in 'BF' else MONEY)
    sec = []
    top = bt + 2
    for kind, label, verb in (('kd', '③ 按客户（要开票的、或者开了票的）', '开'), ('gyd', '④ 按供应商（要收票的、或者收了票的）', '收')):
        section(ws, top, label)
        P = lambda key: (lambda i, xx: f'INDEX({kind}_{key},{i})')
        cols = [('A', '序号', None, INT, lambda i, xx: str(xx)), ('B', '客户' if kind == 'kd' else '供应商', None, None, P('name')),
                ('C', f'年初未{verb}票', None, MONEY, P('ni_y0')), ('D', f'本年应{verb}票', None, MONEY, P('need_y')),
                ('E', f'本年已{verb}票', None, MONEY, P('inv_y')), ('F', f'月末未{verb}票', None, MONEY, P('ni_m1')),
                ('G', '状态', None, None, lambda i, xx: (f'IF(ABS(INDEX({kind}_ni_m1,{i}))<0.005,"已{verb}齐",IF(INDEX({kind}_ni_m1,{i})>0,'
                                                        f'"还要{verb} "&{money_text(f"INDEX({kind}_ni_m1,{i})")},"多{verb}了 "&'
                                                        f'{money_text(f"-INDEX({kind}_ni_m1,{i})")}))'))]
        n = N_KH if kind == 'kd' else N_GY
        last = listing(ws, top + 1, n, f'{kind}_k_i', cols, 'L' if kind == 'kd' else 'M')
        cf_remind(ws, f'G{top + 2}:G{last}', f'LEFT(G{top + 2},2)="还要"')
        cf_bad(ws, f'G{top + 2}:G{last}', f'LEFT(G{top + 2},1)="多"')
        sec.append(dict(top=top, list0=top + 2, last=last))
        top = last + 2
    ROWS['fph'] = dict(m0=m0, mt=mt, b0=b0, bt=bt, sec=sec)
    widths(ws, {'A': 16, 'B': 14, 'C': 14, 'D': 14, 'E': 15, 'F': 14, 'G': 18, 'H': 14, 'I': 15, 'J': 16})
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'N', f'={sec[1]["list0"] - 1}+MAX(1,MAX(gyd_k_i))', INT)
    ws.column_dimensions['N'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$J$1:$J${sec[1]['last']},'{t}'!$N$2)"


# ===================================================================================== 使用说明
def build_sm(ws, r):
    title(ws, f'{CO} · 使用说明（录入本＋报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide102a.GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(16, 16 * (1 + len(line) // 68))
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（产品）', JC, PRc['tip'], PR0, PR1), ('基础资料（账户）', JC, ACCc['tip'], ACC0, ACC1),
              ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1), ('客户', KH, KHc['tip'], R0, KH1), ('供应商', GY, GYc['tip'], R0, GY1),
              ('股东', GD, GDc['tip'], R0, GD1), ('员工', YG, YGc['tip'], R0, YG1), ('加工单价', DJ, DJc['tip'], R0, DJ1),
              ('生产日报', SC, SCc['tip'], R0, SC1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1), ('采购费用登记', CG, CGc['tip'], R0, CG1),
              ('收入调整', TZ, TZc['tip'], R0, TZ1), ('工资表', GZ, GZc['tip'], R0, GZ1), ('固定资产', ZC, ZCc['tip'], R0, ZC1),
              ('利润分配', FH, FHc['tip'], R0, FH1), ('月末库存', KC, KCc['tip'], R0, KC1), ('销项发票', XX, FPc['tip'], R0, XX1),
              ('进项发票', JX, FPc['tip'], R0, JX1)]
HOME_LEFT = [  # label, 本月 formula, 本年 formula, format, sheet
    ('产量（吨）', 'INDEX(yd_out,选月+1)', 'SUMIFS(yd_out,yd_m,">=1",yd_m,"<="&选月)', TON, SCT),
    ('投料（吨）', 'INDEX(yd_feed,选月+1)', 'SUMIFS(yd_feed,yd_m,">=1",yd_m,"<="&选月)', TON, SCT),
    ('加工收入', 'INDEX(yd_rev,选月+1)', 'SUMIFS(yd_rev,yd_m,">=1",yd_m,"<="&选月)', MONEY, LR),
    ('营业收入', 'INDEX(yd_sales,选月+1)', 'SUMIFS(yd_sales,yd_m,">=1",yd_m,"<="&选月)', MONEY, LR),
    ('营业成本（加工成本）', 'INDEX(yd_cogs,选月+1)', 'SUMIFS(yd_cogs,yd_m,">=1",yd_m,"<="&选月)', MONEY, LR),
    ('毛利', 'INDEX(yd_gross,选月+1)', 'SUMIFS(yd_gross,yd_m,">=1",yd_m,"<="&选月)', MONEY, LR),
    ('期间费用（含税金）', '(INDEX(yd_admin,选月+1)+INDEX(yd_sell,选月+1)+INDEX(yd_fin,选月+1)+INDEX(yd_taxs,选月+1))',
     '(SUMIFS(yd_admin,yd_m,">=1",yd_m,"<="&选月)+SUMIFS(yd_sell,yd_m,">=1",yd_m,"<="&选月)+SUMIFS(yd_fin,yd_m,">=1",yd_m,"<="&选月)'
     '+SUMIFS(yd_taxs,yd_m,">=1",yd_m,"<="&选月))', MONEY, LR),
    ('净利润', 'INDEX(yd_net,选月+1)', 'SUMIFS(yd_net,yd_m,">=1",yd_m,"<="&选月)', MONEY, LR),
    ('每吨加工成本（元/吨）', 'IF(N(B{o})=0,"",B{c}/B{o})', 'IF(N(C{o})=0,"",C{c}/C{o})', MONEY, CB),
    ('收客户款', 'INDEX(yd_recv,选月+1)', 'SUMIFS(yd_recv,yd_m,">=1",yd_m,"<="&选月)', MONEY, ZB),
    ('付供应商款', 'INDEX(yd_paid,选月+1)', 'SUMIFS(yd_paid,yd_m,">=1",yd_m,"<="&选月)', MONEY, YF),
]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页（砂石加工）"', 'H', height=30)
    note(ws, '黄格改年份、月份：空着＝最后记账的那个月。本月、本年（1 月到选的月份）的产量、收入、成本、利润，月末的应收、应付、资金、股东权益都跟着变。'
             '天天记的都在录入本：生产日报（每天的投料、产量）、资金台帐（每一笔钱）、采购费用登记（赊的电费、柴油、配件），'
             '发票从电子税务局导出整张贴进去。两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」（「启用内容」）。点名字可以跳过去。', 'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '年份（空＝最后记账的年份）').font = F_TOTAL
    plain(ws, 4, 'C', '月份（空＝最后记账的月份）').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="期间："&期间&"（本年＝1 月到 "&选月&" 月）"').font = F_SECTION
    widths(ws, {'A': 30, 'B': 16, 'C': 30, 'D': 16, 'E': 3, 'F': 32, 'G': 16, 'H': 12})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 本月、本年')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年'])
    pos_o = rr + 2
    pos_c = rr + 2 + 4
    for i, (label, fm_, fy_, fmt, sh) in enumerate(HOME_LEFT):
        x = rr + 2 + i
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, x, 'B', '=' + fm_.format(o=pos_o, c=pos_c), fmt)
        plain(ws, x, 'C', '=' + fy_.format(o=pos_o, c=pos_c), fmt)
    ROWS['home_left'] = rr + 2
    section(ws, rr, '② 月末', 'F')
    heads(ws, rr + 1, 'F', ['项目', '金额'])
    zp = ROWS['zcb']
    right = [('应收账款（客户欠的加工费）', f"='{ZCB}'!B{zp['ar']}", DZ), ('其中逾期', '=SUM(kd_u0)', DZ),
             ('预收账款', f"='{ZCB}'!B{zp['adv']}", DZ), ('应付账款', f"='{ZCB}'!B{zp['ap']}", YF), ('其中到期没付', '=SUM(gyd_u0)', YF),
             ('资金余额（所有账户）', f"='{ZB}'!I{ROWS['zb']['at']}", ZB), ('存货（柴油、配件）', f"='{ZCB}'!B{zp['stock']}", ZCB),
             ('固定资产净值', f"='{ZCB}'!B{zp['NBV']}", ZJB), ('应付职工薪酬（欠的工资）', f"='{ZCB}'!B{zp['wage']}", GZH),
             ('应付股利（宣告了没付的分红）', f"='{ZCB}'!B{zp['divp']}", GQ), ('未分配利润', f"='{ZCB}'!B{zp['re']}", GQ),
             ('资产负债表核对（应为 0）', '=zcb_chk', ZCB)]
    for i, (label, f, sh) in enumerate(right):
        c_ = plain(ws, rr + 2 + i, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'G', f, MONEY)
    chk_row = rr + 2 + len(right) - 1
    cf_bad(ws, f'G{chk_row}', f'ABS(G{chk_row})>0.005')
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(HOME_LEFT), len(right)) + 1
    section(ws, rr, '③ 股东（月末）')
    heads(ws, rr + 1, 'A', ['股东', '持股比例', '实缴出资', '应享的未分配利润'])
    g0 = ROWS['gq']['p0']
    ROWS['home_gq'] = rr + 2
    for j in range(NG):
        x = rr + 2 + j
        plain(ws, x, 'A', f"='{GQ}'!A{g0 + j}&\"\"").border = Border()
        plain(ws, x, 'B', f"=IF(A{x}=\"\",\"\",'{GQ}'!B{g0 + j})", PCT2).border = Border()
        plain(ws, x, 'C', f"=IF(A{x}=\"\",\"\",'{GQ}'!F{g0 + j})", MONEY).border = Border()
        plain(ws, x, 'D', f"=IF(A{x}=\"\",\"\",'{GQ}'!I{g0 + j})", MONEY).border = Border()
    lined(ws, f'A{rr + 2}:D{rr + 1 + NG}', f'$A{rr + 2}<>""')
    section(ws, rr, '④ 要处理的问题（录入表里红字的行数；橙色「注意」看一下就行）', 'F')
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
    rr = max(rr + 2 + NG, rr + 2 + len(ENTRY_TIPS)) + 1
    section(ws, rr, '⑤ 资金账户（月末余额）')
    heads(ws, rr + 1, 'A', ['账户', '余额', '类型'])
    a0 = ROWS['zb']['a0']
    ROWS['home_acc'] = rr + 2
    for j in range(N_ACC):
        x = rr + 2 + j
        plain(ws, x, 'A', f"='{ZB}'!A{a0 + j}&\"\"").border = Border()
        plain(ws, x, 'B', f"=IF(A{x}=\"\",\"\",'{ZB}'!I{a0 + j})", MONEY).border = Border()
        plain(ws, x, 'C', f"=IF(A{x}=\"\",\"\",'{ZB}'!B{a0 + j})").border = Border()
    lined(ws, f'A{rr + 2}:C{rr + 1 + N_ACC}', f'$A{rr + 2}<>""')
    section(ws, rr, '⑥ 报表目录（点名字跳过去）', 'F')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, rr + 1 + i, 'F', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    end = max(rr + 1 + N_ACC, rr + len(VISIBLE))
    ws.print_area = f'A1:H{end}'
    landscape(ws)
