"""Build A085-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests).
首页, 项目汇总, 应收汇总, 完工结算单, 项目成本明细, 完工结算损益表, 利润表, 资产负债表, 应付汇总, 往来对账单, 发票跟踪, 薪资汇总,
借款汇总, 资金汇总, 费用汇总, 使用说明; hidden 项目底稿, 单位底稿, 月度底稿, 借款底稿, 结算底稿, 对账底稿."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from openpyxl.workbook.defined_name import DefinedName
from rbase85 import *
import ledger85
import stmt85
import guide85

TABS = {HOME: TAB_NAVY, XH: TAB_BLUE, YS: TAB_GREEN, JS: TAB_ORANGE, CB: TAB_ORANGE, WS: TAB_ORANGE, LR: TAB_BLUE, ZC: TAB_BLUE,
        YF: TAB_GREEN, DZ: TAB_ORANGE, FP: TAB_PURPLE, GZH: TAB_PURPLE, JKH: TAB_PURPLE, ZB: TAB_BLUE, FY: TAB_BLUE, SM: TAB_GRAY}
LIST0 = 7                # first list row of the listing sheets (header row 5, 合计 row 6)
A_C = Alignment(horizontal='center', vertical='center')


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS), set(REPORT_SHEETS) & set(ENTRY_SHEETS)   # the merged copy holds both books
    r = R(ext)
    s = {}
    for n in REPORT_SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    home_names(s[HOME], r)
    ledger85.build_xmd(s[XMD], r)
    ledger85.build_dwd(s[DWD], r)
    ledger85.build_jkd(s[JKD], r)
    ledger85.build_ydd(s[YDD], r)
    stmt85.build_js(s[JS], r)                  # defines 选结算项目序 (结算底稿)
    stmt85.build_cb(s[CB], r)                  # defines 选成本项目序
    stmt85.build_dz(s[DZ], r)                  # defines 选对账单位序 / 对账起 / 对账止 (对账底稿)
    ledger85.build_jsd(s[JSD], r)
    ledger85.build_dzd(s[DZD], r)
    build_xh(s[XH], r)
    build_ys(s[YS], r)
    build_ws(s[WS], r)                         # defines 结算表起 / 结算表止 (项目底稿)
    build_lr(s[LR], r)
    build_zb(s[ZB], r)
    build_zc(s[ZC], r)
    build_yf(s[YF], r)
    build_fp(s[FP], r)
    build_gzh(s[GZH], r)
    build_jkh(s[JKH], r)
    build_fy(s[FY], r)
    guide85.build_sm(s[SM])
    build_home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash                     # entry-book names in the merged copy
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def lined(ws, rng, flag):
    """listing rows: borders only on the rows in use (conditional formatting)"""
    ws.conditional_formatting.add(rng, FormulaRule(formula=[flag], border=BORDER))


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


def period_line(ws, last, text):
    ws.merge_cells(f'A3:{last}3')
    plain(ws, 3, 'A', text).font = F_SECTION
    ws['A3'].border = Border()


def list_block(ws, cols, kname, prefix, nrows, hid, list0=LIST0, tot_row=6, tot_label_col=None):
    """rows of a listing: the k-th row shows the 底稿 row whose running count kname reaches k.
    cols = (letter, header, width, format, key or callable(i) -> formula body, total?)"""
    heads(ws, list0 - 2, cols[0][0], [c[1] for c in cols], height=44)
    for colx, _, w, fm, key, tot in cols:
        ws.column_dimensions[colx].width = w
        total(ws, tot_row, colx, f'=SUM({colx}{list0}:{colx}{list0 + nrows - 1})' if tot else None, fm)
    total(ws, tot_row, tot_label_col or cols[1][0], '合计')
    r1 = list0 + nrows - 1
    for k in range(1, nrows + 1):
        x = list0 + k - 1
        helper(ws, x, hid, f'=IFERROR(MATCH({k},{kname},0),0)', INT)
        i = f'${hid}{x}'
        for colx, _, _, fm, key, _ in cols:
            if key == 'K':
                f = f'=IF({i}=0,"",{k})'
            elif callable(key):
                f = f'=IF({i}=0,"",{key(i)})'
            elif fm == DATE:
                f = f'=IF({i}=0,"",{nz_date(f"INDEX({prefix}_{key},{i})")})'
            else:
                f = f'=IF({i}=0,"",INDEX({prefix}_{key},{i}))'
            plain(ws, x, colx, f, fm).border = Border()
    lined(ws, f'{cols[0][0]}{list0}:{cols[-1][0]}{r1}', f'${hid}{list0}>0')
    ws.column_dimensions[hid].hidden = True
    return r1


def listing(ws, r, cols, kname, prefix, nrows, last, title_text, note_text, line4, note_h=48):
    hid = CL(CI(last) + 2)
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)
    period_line(ws, last, '="月份："&期间&"（在【首页】改）"')
    ws.merge_cells(f'A4:{last}4')
    plain(ws, 4, 'A', line4).font = F_PLAIN
    ws['A4'].border = Border()
    r1 = list_block(ws, cols, kname, prefix, nrows, hid)
    pc = CL(CI(hid) + 1)
    helper(ws, 2, pc, f'={LIST0 - 1}+MAX(1,MAX({kname}))', INT)
    ws.column_dimensions[pc].hidden = True
    ws.freeze_panes = f'C{LIST0}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${pc}$2)"
    return hid


def X(k):
    return lambda i: f'INDEX(xmd_{k},{i})'


# ===================================================================================== 项目汇总 / 应收汇总
def build_xh(ws, r):
    st = lambda i: f'IF(INDEX(xmd_st,{i})=0,"",{chooser(STATUS, f"INDEX(xmd_st,{i})")})'
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '合同编号', 8, None, 'no', False), ('C', '签单日期', 11, DATE, 'sign', False),
            ('D', '客户', 8, None, 'cus', False), ('E', '项目', 18, None, 'name', False), ('F', '装修方式', 8, None, 'mode', False),
            ('G', '设计师', 7, None, 'designer', False), ('H', '项目经理', 7, None, 'pm', False), ('I', '状态（月末）', 8, None, st, False),
            ('J', '完工确认', 11, DATE, 'sd', False), ('K', '合同造价', 13, MONEY, 'price', True), ('L', '设计费', 10, MONEY, 'dfee', True),
            ('M', '增减项', 11, MONEY, 'chg', True), ('N', '应收总额', 13, MONEY, 'total', True), ('O', '已收', 13, MONEY, 'rcv', True),
            ('P', '未收', 12, MONEY, lambda i: f'INDEX(xmd_total,{i})-INDEX(xmd_rcv,{i})', True),
            ('Q', '收款进度', 7, '0%', lambda i: f'IF(INDEX(xmd_total,{i})=0,"",INDEX(xmd_rcv,{i})/INDEX(xmd_total,{i}))', False),
            ('R', '材料', 12, MONEY, 'mat', True), ('S', '工费', 12, MONEY, 'lab', True),
            ('T', '项目费用、扣款、开账前成本', 12, MONEY, lambda i: f'INDEX(xmd_exp,{i})+INDEX(xmd_ded,{i})+INDEX(xmd_c0,{i})', True),
            ('U', '提成', 10, MONEY, 'com', True), ('V', '成本合计', 13, MONEY, 'cost', True),
            ('W', '毛利（到月末）', 12, MONEY, lambda i: f'INDEX(xmd_total,{i})-INDEX(xmd_cost,{i})', True),
            ('X', '毛利率', 7, PCT, lambda i: f'IF(INDEX(xmd_total,{i})=0,"",(INDEX(xmd_total,{i})-INDEX(xmd_cost,{i}))/INDEX(xmd_total,{i}))', False),
            ('Y', '主辅材未付（参考）', 12, MONEY, 'pm_mat', True), ('Z', '施工费未付（参考）', 12, MONEY, 'pm_lab', True)]
    hid = listing(ws, r, cols, 'xmd_k_xh', 'xmd', N_XM, 'Z', '项目汇总（每个工地的收款、成本、毛利，记到【首页】月末）',
                  '列出：月末以前签的、还没完工的、今年完工的、还有应收的项目。应收总额＝合同造价＋设计费＋增减项；已收＝开账前已收＋资金台帐'
                  '这个项目的客户款；成本＝材料（采购净额）＋工费＋项目费用＋提成－供应商扣款冲减（＋开账前成本），都记到月末。'
                  '没完工的项目毛利还不完整（成本还会增加）；完工的看【完工结算损益表】，一个项目的每一笔看【项目成本明细】。'
                  '最右边两栏（像原来的应收应付统计）：主辅材未付＝这个项目的材料采购净额－付材料款，施工费未付＝工费－付工费，'
                  '只减得掉资金台帐付款时选了这个项目的（没选项目的付款只冲材料商、项目经理的总欠款）。',
                  f'="共 "&MAX(xmd_k_xh)&" 个项目：施工中、未开工 "&COUNTIFS(xmd_k_xh,">0",xmd_act_xh,1,xmd_st,"<3")'
                  f'&" 个，已完工 "&COUNTIFS(xmd_act_xh,1,xmd_st,3)&" 个；月末预收（没完工收的钱） "&{money_text("-SUMIF(xmd_ar,\"<0\")")}'
                  f'&"，应收（完工没收的） "&{money_text("SUMIF(xmd_ar,\">0\")")}&"，未完工项目成本 "&{money_text("SUM(xmd_wip)")}')
    cf_good(ws, f'I{LIST0}:I{LIST0 + N_XM - 1}', f'$I{LIST0}="已完工"')
    ROWS['xh'] = dict(list0=LIST0, hid=hid, cols={c[1]: c[0] for c in cols})


def build_ys(ws, r):
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '客户', 9, None, 'cus', False), ('C', '项目', 18, None, 'name', False),
            ('D', '完工确认', 11, DATE, 'sd', False), ('E', '应收总额（已确认）', 13, MONEY, 'recog', True),
            ('F', '已收', 13, MONEY, 'rcv', True), ('G', '应收余额', 13, MONEY, 'ar', True), ('H', '本月收款', 12, MONEY, 'rcv_m', True),
            ('I', '完工天数', 7, INT, 'days', False),
            ('J', '逾期', 6, None, lambda i: f'IF(INDEX(xmd_days,{i})>逾期天数,"逾期","")', False),
            ('K', '最近收款', 11, DATE, 'last_rcv', False), ('L', '项目经理', 8, None, 'pm', False), ('M', '电话', 13, None, 'tel', False)]
    hid = listing(ws, r, cols, 'xmd_k_ys', 'xmd', N_XM, 'M', '应收汇总（完工了还没收清的项目，到【首页】月末）',
                  '完工结算（确认收入）以后，客户还欠的钱：应收余额＝合同造价＋设计费＋增减项－已收（开账前已收＋资金台帐客户款，都到月末）。'
                  '完工天数超过【基础资料】的逾期天数标「逾期」。没完工的项目收的钱是预收，在【项目汇总】看。要打给客户的到【完工结算单】选项目。',
                  f'="共 "&MAX(xmd_k_ys)&" 个项目还没收清，合计 "&{money_text("SUMIF(xmd_ar,\">0\")")}&"；其中逾期 "'
                  f'&COUNTIFS(xmd_ar,">0.005",xmd_days,">"&逾期天数)&" 个 "&{money_text("SUMIFS(xmd_ar,xmd_ar,\">0.005\",xmd_days,\">\"&逾期天数)")}')
    cf_bad(ws, f'J{LIST0}:J{LIST0 + N_XM - 1}', f'$J{LIST0}="逾期"')
    ROWS['ys'] = dict(list0=LIST0, hid=hid, cols={c[1]: c[0] for c in cols})


# ===================================================================================== 完工结算损益表
def build_ws(ws, r):
    last = 'X'
    hid = 'Z'
    title(ws, '完工结算损益表（选的期间完工结算的项目，一个项目一行）', last)
    note(ws, '黄格填起止日期（空着＝【首页】的月份）：列出这段期间完工结算（结算日期，没填按完工日期）的项目。结算收入＝合同造价＋设计费＋增减项，'
             '成本＝这个项目到截止日的材料（采购净额）、项目经理工费、项目费用、提成、供应商扣款冲减、开账前成本；毛利＝结算收入－成本。'
             '标准产值、完工标准产值（＝标准产值＋增减项）是算提成的基数。合计行就是利润表这段期间的工程收入和项目成本（不含公共的）。', last, height=56)
    plain(ws, 3, 'A', '起始日').font = F_TOTAL
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B', None, DATE_CN)
    plain(ws, 3, 'D', '截止日').font = F_TOTAL
    ws.merge_cells('E3:F3')
    inp(ws, 3, 'E', None, DATE_CN)
    ws.merge_cells('G3:N3')
    plain(ws, 3, 'G', '="现在看："&TEXT(结算表起,"yyyy年m月d日")&" 至 "&TEXT(结算表止,"yyyy年m月d日")&"（空着＝首页的月份）"').font = F_SECTION
    hidden_names(ws, [('结算表起', '=IF(ISNUMBER($B$3),INT($B$3),月初)', DATE), ('结算表止', '=IF(ISNUMBER($E$3),INT($E$3),月末)', DATE)],
                 'AB', 'AC', row0=3)
    ws.merge_cells(f'A4:{last}4')
    plain(ws, 4, 'A', '="共 "&MAX(xmd_k_ws)&" 个项目完工结算"').border = Border()
    w = lambda k: f'INDEX(xmd_{k},{{i}})'
    rev = f'(INDEX(xmd_base,{{i}})+INDEX(xmd_w_chg,{{i}}))'
    cost = (f'(INDEX(xmd_c0,{{i}})+INDEX(xmd_w_mat,{{i}})+INDEX(xmd_w_lab,{{i}})+INDEX(xmd_w_ded,{{i}})+INDEX(xmd_w_exp,{{i}})'
            f'+INDEX(xmd_w_com,{{i}}))')
    F = lambda body: (lambda i: body.replace('{i}', i))
    ratio = lambda num: F(f'IF({rev}=0,"",{num}/{rev})')
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '设计师', 7, None, 'designer', False), ('C', '客户经理', 7, None, 'manager', False),
            ('D', '客户', 8, None, 'cus', False),
            ('E', '签单月份', 8, None, F('IF(INDEX(xmd_sign,{i})=0,"",TEXT(INDEX(xmd_sign,{i}),"yy.m")&"月")'), False),
            ('F', '项目', 18, None, 'name', False), ('G', '完工确认', 11, DATE, 'sd', False),
            ('H', '合同造价', 13, MONEY, 'price', True), ('I', '设计费', 10, MONEY, 'dfee', True), ('J', '增减项', 11, MONEY, 'w_chg', True),
            ('K', '结算收入（实际工程造价）', 13, MONEY, F(rev), True), ('L', '标准产值', 13, MONEY, 'std', True),
            ('M', '完工标准产值', 13, MONEY, F('INDEX(xmd_std,{i})+INDEX(xmd_w_chg,{i})'), True),
            ('N', '材料', 12, MONEY, 'w_mat', True), ('O', '材料占比', 7, PCT, ratio(w('w_mat')), False),
            ('P', '项目经理工费', 12, MONEY, 'w_lab', True), ('Q', '工费占比', 7, PCT, ratio(w('w_lab')), False),
            ('R', '项目费用、扣款、开账前成本', 12, MONEY, F('INDEX(xmd_w_exp,{i})+INDEX(xmd_w_ded,{i})+INDEX(xmd_c0,{i})'), True),
            ('S', '提成', 11, MONEY, 'w_com', True), ('T', '提成占比', 7, PCT, ratio(w('w_com')), False),
            ('U', '成本合计', 13, MONEY, F(cost), True), ('V', '毛利', 12, MONEY, F(f'{rev}-{cost}'), True),
            ('W', '毛利率', 7, PCT, ratio(f'({rev}-{cost})'), False), ('X', '优惠合计（参考）', 11, MONEY, 'disc', True)]
    r1 = list_block(ws, cols, 'xmd_k_ws', 'xmd', N_XM, hid)
    for colx, num in (('O', 'N'), ('Q', 'P'), ('T', 'S'), ('W', 'V')):
        total(ws, 6, colx, f'=IF(K6=0,"",{num}6/K6)', PCT)
    pc = 'AA'
    helper(ws, 2, pc, f'={LIST0 - 1}+MAX(1,MAX(xmd_k_ws))', INT)
    ws.column_dimensions[pc].hidden = True
    ws.freeze_panes = f'G{LIST0}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${pc}$2)"
    ROWS['ws'] = dict(list0=LIST0, hid=hid, cols={c[1]: c[0] for c in cols})


# ===================================================================================== 利润表
LR_LINES = [  # label, key in 月度底稿 (or expression over keys), bold, note
    ('一、营业收入', 'sales', True, None),
    ('　　工程收入（完工结算）', 'rv', False, '这个月完工结算的项目：合同造价＋设计费＋增减项'),
    ('　　供应商扣款收入', 'ko', False, '进场费、水电费、刷卡手续费、罚款'),
    ('　　其他业务收入', 'oi', False, '资金台帐收入类'),
    ('二、营业成本', 'cogs', True, None),
    ('　　材料', 'c_mat', False, '完工项目的材料采购净额（没选项目的按日期）'),
    ('　　项目工费', 'c_lab', False, '完工项目的项目经理工费'),
    ('　　项目费用', 'c_exp', False, '资金台帐项目费用类（家具家电、垃圾外运、售后……）'),
    ('　　提成（项目）', 'c_com', False, '提成登记选了项目的'),
    ('　　供应商扣款冲减', 'c_ded', False, '返点、下浮、让利（负数）'),
    ('　　开账前已发生的成本', 'c_c0', False, '开账时没完工的项目，开账前的成本'),
    ('　　工资（计入营业成本的部门）', 'c_wage', False, '部门的工资计入选营业成本的'),
    ('三、毛利', 'gross', True, None),
    ('　　毛利率', 'RATE', False, None),
    ('四、期间费用', 'e_sell+e_admin+e_fin', True, None),
    ('　　销售费用', 'e_sell', False, '投流、推广、奖励＋销售部门的工资、没分项目的提成'),
    ('　　管理费用', 'e_admin', False, '房租、办公、招待＋管理部门的工资、社保'),
    ('　　财务费用', 'e_fin', False, '手续费、利息（按月计提的按月末余额算）'),
    ('税金及附加', 'e_tax', False, None),
    ('五、营业利润', 'op', True, None),
    ('　　营业外收入', 'nin', False, None),
    ('　　营业外支出', 'nout', False, None),
    ('六、利润总额', 'pbt', True, None),
    ('所得税', 'e_it', False, None),
    ('七、净利润', 'net', True, None),
    (None, None, False, None),
    ('参考：完工结算项目（个）', 'n_done', False, None),
    ('参考：签单（份）', 'n_sign', False, None),
    ('参考：签单合同额', 'sign_amt', False, None),
    ('参考：收客户款', 'rcv', False, '资金台帐客户款（没完工的是预收，不算收入）'),
    ('参考：付材料款、工费、质保金', 'pay', False, None),
    ('参考：资金收入（不含内部转账）', 'cash_in', False, None),
    ('参考：资金支出（不含内部转账）', 'cash_out', False, None),
]
COUNTS = ('n_done', 'n_sign')


def build_lr(ws, r):
    title(ws, '利润表（按月，年份在【首页】改；收入、成本按完工结算确认）', 'P')
    note(ws, '工程收入和项目的成本都在项目完工结算那天（结算日期，没填按完工日期）确认：没完工的项目收的钱是预收、花的成本是未完工项目成本'
             '（资产负债表的存货）。公共的材料、工费、项目费用（没选项目的）按日期算营业成本；期间费用按资金台帐日期，工资按工资月份。'
             '本年合计＝1 月到首页选的月份（后面的月份灰色，只是参考）。', 'P', height=48)
    period_line(ws, 'P', '="年份："&选年&"年（本年合计到 "&选月&" 月）"')
    heads(ws, 5, 'A', ['项目'] + [f'{m}月' for m in range(1, 13)] + ['本年合计', '说明'], height=24)
    ws.column_dimensions['A'].width = 30
    for m in range(1, 13):
        ws.column_dimensions[CL(1 + m)].width = 11
    ws.column_dimensions['N'].width = 13
    ws.column_dimensions['O'].width = 44
    ws.column_dimensions['P'].width = 2
    row = 6
    pos = {}
    for label, key, bold, note_ in LR_LINES:
        if label is None:
            row += 1
            continue
        pos[label] = row
        cell = plain(ws, row, 'A', label)
        if bold:
            cell.font = F_TOTAL
        fm = PCT if key == 'RATE' else INT if key in COUNTS else MONEY
        for m in range(1, 13):
            col_ = CL(1 + m)
            if key == 'RATE':
                f = f'=IF(N({col_}{pos["一、营业收入"]})=0,"",{col_}{pos["三、毛利"]}/{col_}{pos["一、营业收入"]})'
            else:
                f = '=' + '+'.join(f'INDEX(ydd_{k},{m + 1})' for k in key.split('+'))
            (total if bold else plain)(ws, row, col_, f, fm)
        if key == 'RATE':
            fN = f'=IF(N(N{pos["一、营业收入"]})=0,"",N{pos["三、毛利"]}/N{pos["一、营业收入"]})'
        else:
            fN = f'=SUMPRODUCT((COLUMN(B{row}:M{row})-1<=选月)*B{row}:M{row})'
        (total if bold else plain)(ws, row, 'N', fN, fm)
        plain(ws, row, 'O', note_ or '').font = F_HELPER
        row += 1
    ws.conditional_formatting.add(f'B6:M{row}', FormulaRule(formula=['COLUMN(B6)-1>选月'], font=Font(color='FFA6A6A6')))
    ws.freeze_panes = 'B6'
    landscape(ws)
    ROWS['lr'] = pos
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$O${row - 1}"


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last = 'M'
    title(ws, '资金汇总（每个账户、每个收支类别；月份在【首页】改）', last)
    note(ws, '每个账户：年初、本年收入支出、月初、本月收入支出、手续费、月末余额（内部转账两边都算：转出的算支出、转进的算收入）。'
             '私户＝老板个人卡替公司收付，负数＝他垫的钱（资产负债表算其他应付）；备用金＝员工手上的公司钱（算其他应收）。'
             '下面是每个收支类别本月、本年收了多少、付了多少，再下面是每个月合计。', last, height=44)
    period_line(ws, last, '="月份："&期间&"（在【首页】改）"')
    heads(ws, 5, 'A', ['序号', '账户', '类型', '年初余额', '本年收入', '本年支出', '本年手续费', '月初余额', '本月收入', '本月支出',
                       '本月手续费', '月末余额', '现在余额（记到最后）'], height=36)
    for c, w in zip('ABCDEFGHIJKLM', [5, 14, 7, 13, 13, 13, 10, 13, 13, 13, 10, 13, 14]):
        ws.column_dimensions[c].width = w
    zj = r.zj
    na, ap, nt = r.acc('name'), r.acc('type'), r.acc('open')
    bal = lambda i, d: (f'ROUND(N(INDEX({nt},{i}))+SUMIFS({zj("net")},{zj("acct_i")},{i},{upto(zj("date_u"), d)})'
                        f'+SUMIFS({zj("xfer")},{zj("peer_i")},{i},{upto(zj("date_u"), d)}),2)')
    inflow = lambda i, a, b: (f'SUMIFS({zj("gross")},{zj("acct_i")},{i},{zj("gross")},">0",{per(zj("date_u"), a, b)})'
                              f'+SUMIFS({zj("xfer")},{zj("peer_i")},{i},{zj("xfer")},">0",{per(zj("date_u"), a, b)})')
    outflow = lambda i, a, b: (f'-SUMIFS({zj("gross")},{zj("acct_i")},{i},{zj("gross")},"<0",{per(zj("date_u"), a, b)})'
                               f'-SUMIFS({zj("xfer")},{zj("peer_i")},{i},{zj("xfer")},"<0",{per(zj("date_u"), a, b)})')
    fee = lambda i, a, b: f'SUMIFS({zj("fee_u")},{zj("acct_i")},{i},{per(zj("date_u"), a, b)})'
    r0 = 7
    for i in range(1, N_ACC + 1):
        x = r0 + i - 1
        nm_ = f'INDEX({na},{i})&""'
        e = lambda body: f'=IF({nm_}="","",{body})'
        vals = {'A': e(str(i)), 'B': e(nm_), 'C': e(f'IF(INDEX({ap},{i})&""="","公户",INDEX({ap},{i})&"")'),
                'D': e(bal(i, '年初-1')), 'E': e(inflow(i, '年初', '月末')), 'F': e(outflow(i, '年初', '月末')), 'G': e(fee(i, '年初', '月末')),
                'H': e(bal(i, '月初-1')), 'I': e(inflow(i, '月初', '月末')), 'J': e(outflow(i, '月初', '月末')), 'K': e(fee(i, '月初', '月末')),
                'L': e(bal(i, '月末')), 'M': e(bal(i, '2958465'))}
        for c, f in vals.items():
            plain(ws, x, c, f, None if c in 'BC' else INT if c == 'A' else MONEY).border = Border()
    r1 = r0 + N_ACC - 1
    lined(ws, f'A{r0}:M{r1}', f'$B{r0}<>""')
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    for c in 'DEFGHIJKLM':
        total(ws, 6, c, f'=SUM({c}{r0}:{c}{r1})', MONEY)
    nm('zb_y0', loc(ws.title, 'D', r0, r1))
    nm('zb_m1', loc(ws.title, 'L', r0, r1))
    nm('zb_type', loc(ws.title, 'C', r0, r1))
    # by 收支类别 (listed when it moved this year)
    c0 = r1 + 3
    section(ws, c0 - 1, '每个收支类别（资金台帐）')
    heads(ws, c0, 'A', ['序号', '收支类别', '类型', '本月收入', '本月支出', '本年收入', '本年支出'], height=24)
    hidc, flagc = 'O', 'P'
    for j in range(1, N_LB + 2):
        x = c0 + j
        jj = j if j <= N_LB else 0                     # last row: rows without a category
        mv = lambda sign, a, b: (f'{"" if sign == ">" else "-"}SUMIFS({zj("gross")},{zj("cat_i")},{jj},{zj("gross")},"{sign}0",'
                                 f'{per(zj("date_u"), a, b)})')
        helper(ws, x, flagc, f'=IF(OR({mv(">", "年初", "月末")}<>0,{mv("<", "年初", "月末")}<>0),1,0)', INT)
        helper(ws, x, hidc, f'={"0" if j == 1 else hidc + str(x - 1)}+{flagc}{x}', INT)
    cr1 = c0 + N_LB + 1
    for k in range(1, N_LB + 2):
        x = c0 + k
        pos_ = f'IFERROR(MATCH({k},${hidc}${c0 + 1}:${hidc}${cr1},0),0)'
        helper(ws, x, 'Q', f'={pos_}', INT)
        p = f'$Q{x}'
        jj = f'IF({p}={N_LB + 1},0,{p})'
        mv = lambda sign, a, b: (f'{"" if sign == ">" else "-"}SUMIFS({zj("gross")},{zj("cat_i")},{jj},{zj("gross")},"{sign}0",'
                                 f'{per(zj("date_u"), a, b)})')
        e = lambda body: f'=IF({p}=0,"",{body})'
        vals = {'A': e(str(k)), 'B': e(f'IF({p}={N_LB + 1},"（没选类别或类别不对）",INDEX({r.lb("name")},{p})&"")'),
                'C': e(f'IF({p}={N_LB + 1},"",IFERROR({chooser(LB_TYPES, "INDEX(" + r.lb("kind") + "," + p + ")")},""))'),
                'D': e(mv('>', '月初', '月末')), 'E': e(mv('<', '月初', '月末')), 'F': e(mv('>', '年初', '月末')), 'G': e(mv('<', '年初', '月末'))}
        for c, f in vals.items():
            plain(ws, x, c, f, None if c in 'BC' else INT if c == 'A' else MONEY).border = Border()
    lined(ws, f'A{c0 + 1}:G{cr1}', f'$Q{c0 + 1}>0')
    total(ws, cr1 + 1, 'B', '合计')
    for c in 'DEFG':
        total(ws, cr1 + 1, c, f'=SUM({c}{c0 + 1}:{c}{cr1})', MONEY)
    # monthly totals
    m0 = cr1 + 4
    section(ws, m0 - 1, '每个月所有账户合计（不含内部转账）')
    heads(ws, m0, 'A', ['月', '', '', '收入', '支出', '净流入'], height=22)
    for m in range(1, 13):
        x = m0 + m
        plain(ws, x, 'A', f'{m}月')
        plain(ws, x, 'D', f'=INDEX(ydd_cash_in,{m + 1})', MONEY)
        plain(ws, x, 'E', f'=INDEX(ydd_cash_out,{m + 1})', MONEY)
        plain(ws, x, 'F', f'=D{x}-E{x}', MONEY)
    x = m0 + 13
    total(ws, x, 'A', '合计')
    for c in 'DEF':
        total(ws, x, c, f'=SUM({c}{m0 + 1}:{c}{m0 + 12})', MONEY)
    for c in (hidc, flagc, 'Q'):
        ws.column_dimensions[c].hidden = True
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['zb'] = dict(row0=r0, c0=c0, m0=m0)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$M${m0 + 13}"


# ===================================================================================== 资产负债表
def build_zc(ws, r):
    title(ws, '资产负债表（管理口径，月末；月份在【首页】改）', 'D')
    note(ws, '每一行都从录入本算：货币资金＝资金汇总的账户余额（私户负数、备用金另算）；应收、预收按每个项目分正负（完工确认了还没收的是应收，'
             '没完工收的钱是预收）；存货＝没完工项目的成本；应付、预付、质保金按每个往来单位分；未分配利润＝开账时倒算＋以前年度利润＋本年利润。'
             '待查＝资金台帐类别、项目、往来单位没选对的（改好就没了）。最后一行核对应该是 0。', 'D', height=56)
    period_line(ws, 'D', '="月末："&TEXT(月末,"yyyy年m月d日")&"；年初栏＝"&TEXT(MAX(年初-1,开账日期-1),"yyyy年m月d日")&IF(年初<=开账日期,"（开账时）","")')
    heads(ws, 5, 'A', ['项目', '月末', '年初', '说明'], height=24)
    for c, w in zip('ABCD', [36, 16, 16, 50]):
        ws.column_dimensions[c].width = w
    zj = r.zj
    zsum = lambda kind, d: f'SUMIFS({zj("gross")},{zj("kind")},{kind},{upto(zj("date_u"), d)})'
    tbd = lambda d: f'SUMIFS({zj("tbd")},{upto(zj("date_u"), d)})'
    wages = lambda d: (f'期初应付薪酬+SUMIFS({r.gz("net")},{r.gz("ok")},1,{upto(r.gz("mu"), d)})+SUMIFS({r.tc("amt_u")},{r.tc("inpay")},0,'
                       f'{upto(r.tc("mu"), d)})+{zsum(K["发工资"], d)}')
    wh = lambda d: f'期初代扣代缴+SUMIFS({r.gz("wh")},{upto(r.gz("mu"), d)})+{zsum(K["缴社保个税"], d)}'
    mk = lambda c: dict(
        cash=f'SUMIFS({c["zb"]},zb_type,"<>私户",zb_type,"<>备用金")+SUMIFS({c["zb"]},zb_type,"私户",{c["zb"]},">0")',
        ar=f'SUMIF({c["ar"]},">0")',
        pre=f'-SUMIF({c["apx"]},"<0")',
        oth_r=f'SUMIF({c["o"]},">0")+SUMIFS({c["zb"]},zb_type,"备用金",{c["zb"]},">0")',
        tbd_r=f'MAX(0,{tbd(c["d"])})',
        wip=f'SUM({c["wip"]})',
        loan=f'SUM(jkd_bal0)+{zsum(K["借款本金"], c["d"])}',
        ap=f'SUMIF({c["apx"]},">0")',
        ret=f'SUM({c["retp"]})',
        adv=f'-SUMIF({c["ar"]},"<0")',
        wage=wages(c['d']),
        wh=wh(c['d']),
        intr=f'SUM({c["due"]})',
        oth_p=f'-SUMIF({c["o"]},"<0")',
        own=f'-SUMIFS({c["zb"]},zb_type,"私户",{c["zb"]},"<0")-SUMIFS({c["zb"]},zb_type,"备用金",{c["zb"]},"<0")',
        tbd_p=f'MAX(0,-{tbd(c["d"])})',
        cap=f'期初实收资本+{zsum(K["股东"], c["d"])}',
        re=f'开账倒算+INDEX(ydd_net,1)+{c["ytd"]}',
    )
    month = mk(dict(zb='zb_m1', ar='xmd_ar', apx='dwd_apx_m1', retp='dwd_retp_m1', o='dwd_o_m1', wip='xmd_wip', due='jkd_due_m1',
                    d='月末', ytd='SUMIFS(ydd_net,ydd_m,">=1",ydd_m,"<="&选月)'))
    year0 = mk(dict(zb='zb_y0', ar='xmd_ar_y0', apx='dwd_apx_y0', retp='dwd_retp_y0', o='dwd_o_y0', wip='xmd_wip_y0', due='jkd_due_y0',
                    d='(年初-1)', ytd='0'))
    lines = [
        ('资产', None, True, None),
        ('货币资金', 'cash', False, '公户、现金、微信等＋私户的正数'),
        ('应收账款', 'ar', False, '完工确认了、客户还没付的（按项目，正数加起来）'),
        ('预付账款', 'pre', False, '我们多付给材料商、项目经理的'),
        ('其他应收款', 'oth_r', False, '借支、代付（资金台帐往来类，正数）＋备用金'),
        ('其他应收款（待查）', 'tbd_r', False, '资金台帐类别、项目、往来单位没选对的支出'),
        ('存货（未完工项目成本）', 'wip', False, '还没完工结算的项目已经发生的材料、工费、费用、提成'),
        ('资产合计', 'SUMA', True, None),
        (None, None, False, None),
        ('负债', None, True, None),
        ('短期借款', 'loan', False, '【短期借款】开账时余额＋借入－还本'),
        ('应付账款', 'ap', False, '欠材料商、项目经理的（按单位，正数加起来）'),
        ('应付质保金', 'ret', False, '扣着项目经理、材料商的质保金'),
        ('预收账款', 'adv', False, '没完工的项目收的钱（按项目）'),
        ('应付职工薪酬', 'wage', False, '工资表实发＋单独的提成－发工资'),
        ('应交税费（代扣代缴社保、公积金、个税）', 'wh', False, '工资表扣的和公司要交的－已交的'),
        ('应付利息', 'intr', False, '按月计提的借款：计提－已付'),
        ('其他应付款', 'oth_p', False, '代收代付、借入（资金台帐往来类，负数）'),
        ('其他应付款（私户垫付、备用金）', 'own', False, '老板个人卡替公司付多了（私户余额负数）'),
        ('其他应付款（待查）', 'tbd_p', False, '资金台帐类别、项目、往来单位没选对的收入'),
        ('负债合计', 'SUML', True, None),
        (None, None, False, None),
        ('所有者权益', None, True, None),
        ('实收资本', 'cap', False, '期初实收资本＋股东投入－退股、股东取款'),
        ('未分配利润', 're', False, '开账时倒算＋以前年度利润＋本年利润（1 月到选的月份）'),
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
        pos[label] = row
        if key is None:
            section(ws, row, label)
            row += 1
            continue
        plain(ws, row, 'A', label).font = F_TOTAL if bold else F_PLAIN
        for col_, src in (('B', month), ('C', year0)):
            if key == 'SUMA':
                f = f'=SUM({col_}{pos["货币资金"]}:{col_}{pos["存货（未完工项目成本）"]})'
            elif key == 'SUML':
                f = f'=SUM({col_}{pos["短期借款"]}:{col_}{pos["其他应付款（待查）"]})'
            elif key == 'SUME':
                f = f'={col_}{pos["实收资本"]}+{col_}{pos["未分配利润"]}'
            elif key == 'SUMLE':
                f = f'={col_}{pos["负债合计"]}+{col_}{pos["所有者权益合计"]}'
            elif key == 'CHK':
                f = f'=ROUND({col_}{pos["资产合计"]}-{col_}{pos["负债和所有者权益合计"]},2)'
            else:
                f = '=' + src[key]
            (total if bold else plain)(ws, row, col_, f, MONEY)
        plain(ws, row, 'D', note_ or '').font = F_HELPER
        row += 1
    chk = pos['核对（资产－负债－权益，应为 0）']
    cf_bad(ws, f'B{chk}:C{chk}', f'ABS(B{chk})>0.005')
    for lab_ in ('应付职工薪酬', '应交税费（代扣代缴社保、公积金、个税）'):
        cf_remind(ws, f'B{pos[lab_]}:C{pos[lab_]}', f'B{pos[lab_]}<-0.005')
    # 开账倒算: opening assets − liabilities − 期初实收资本 (hidden helper)
    helper(ws, 2, 'F', '开账倒算')
    helper(ws, 3, 'F', (f'=ROUND(SUM({r.acc("open")})+SUM(xmd_ar_o)+SUM(xmd_wip_o)-SUM(dwd_apo)-SUM(dwd_ret0)+SUM(dwd_o0)-SUM(jkd_bal0)'
                        f'-期初应付薪酬-期初代扣代缴-期初实收资本,2)'), MONEY)
    nm('开账倒算', f"'{ws.title}'!$F$3")
    ws.column_dimensions['F'].hidden = True
    ws.freeze_panes = 'B6'
    landscape(ws, portrait=True)
    ROWS['zc'] = pos
    nm('zc_check', f"'{ws.title}'!$B${chk}")
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$D${row - 1}"


# ===================================================================================== 应付汇总
def build_yf(ws, r):
    neg_types = ','.join(f'"{t}"' for t in DW_TYPES)
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '单位', 16, None, 'name', False),
            ('C', '类型', 7, None, lambda i: f'IF(INDEX(dwd_type_i,{i})=0,"",CHOOSE(INDEX(dwd_type_i,{i}),{neg_types}))', False),
            ('D', '材料类别', 8, None, 'cat', False), ('E', '月初应付', 12, MONEY, 'ap_m0', True), ('F', '本月采购（净额）', 12, MONEY, 'm_pur', True),
            ('G', '本月工费', 11, MONEY, 'm_lab', True), ('H', '本月扣款', 10, MONEY, 'm_ded', True), ('I', '本月付款', 12, MONEY, 'm_pay', True),
            ('J', '月末应付（负数＝预付）', 13, MONEY, 'ap_m1', True), ('K', '质保金余额', 11, MONEY, 'ret_m1', True),
            ('L', '其他往来（正数＝他欠我们）', 12, MONEY, 'o_m1', True), ('M', '本年采购', 12, MONEY, 'y_pur', True),
            ('N', '本年工费', 12, MONEY, 'y_lab', True), ('O', '本年付款', 12, MONEY, 'y_pay', True), ('P', '最近付款', 10, DATE, 'last_pay', False),
            ('Q', '电话', 12, None, 'phone', False)]
    hid = listing(ws, r, cols, 'dwd_k_yf', 'dwd', N_DW, 'Q', '应付汇总（材料商、项目经理、往来单位；月份在【首页】改）',
                  '每个有往来的单位一行：月初应付＝这个月 1 号以前欠他的（含【往来单位】的期初），本月采购＝【材料采购】净额，工费＝【项目工费】'
                  '（扣下的质保金已经减掉），扣款＝【供应商扣款】，付款＝【资金台帐】付材料款、付项目经理工费；月末应付＝月初＋采购＋工费－扣款－付款'
                  '（负数＝我们预付）。质保金＝扣着他的（退的时候选「退质保金」）。其他往来＝代收代付、借支（正数＝他欠我们）。要跟他对账到【往来对账单】。',
                  f'="共 "&MAX(dwd_k_yf)&" 个单位；月末我们欠 "&{money_text("SUMIF(dwd_apx_m1,\">0\")")}&"，预付 "'
                  f'&{money_text("-SUMIF(dwd_apx_m1,\"<0\")")}&"，扣着的质保金 "&{money_text("SUM(dwd_retp_m1)")}')
    ROWS['yf'] = dict(list0=LIST0, hid=hid, cols={c[1]: c[0] for c in cols})


# ===================================================================================== 发票跟踪
def build_fp(ws, r):
    last = 'P'
    title(ws, '发票跟踪（只看有发票的：开给客户的、材料商开来的；到【首页】月末）', last)
    note(ws, '左边：【项目台账】标了需要发票的项目（或已经开过票的），应收总额、已收、已开票（【销项发票】），未开票（按收款）＝已收－已开，'
             '未开票（按合同）＝应收总额－已开。右边：【材料采购】标了需要发票的净额（按材料商），已收票（【进项发票】），未收票＝要票的采购－已收票。'
             '都记到月末；本月开票、本月收票是这个月的。', last, height=44)
    period_line(ws, last, '="月份："&期间&"（在【首页】改）"')
    ws.merge_cells(f'A4:{last}4')
    plain(ws, 4, 'A', (f'="销项：未开票（按收款） "&{money_text("SUMPRODUCT((xmd_act_fp=1)*(xmd_rcv-xmd_inv_m1))")}&"；进项：未收票 "'
                       f'&{money_text("SUMPRODUCT((dwd_act_fp=1)*(dwd_inv_need-dwd_inv_got))")}')).border = Border()
    left = [('A', '序号', 5, INT, 'K', False), ('B', '项目', 18, None, 'name', False), ('C', '客户', 8, None, 'cus', False),
            ('D', '应收总额', 12, MONEY, 'total', True), ('E', '已收', 12, MONEY, 'rcv', True), ('F', '已开票', 12, MONEY, 'inv_m1', True),
            ('G', '本月开票', 11, MONEY, 'inv_m', True),
            ('H', '未开票（按收款）', 12, MONEY, lambda i: f'INDEX(xmd_rcv,{i})-INDEX(xmd_inv_m1,{i})', True),
            ('I', '未开票（按合同）', 12, MONEY, lambda i: f'INDEX(xmd_total,{i})-INDEX(xmd_inv_m1,{i})', True)]
    right = [('K', '序号', 5, INT, 'K', False), ('L', '材料商／单位', 16, None, 'name', False),
             ('M', '要票的采购（净额）', 12, MONEY, 'inv_need', True), ('N', '已收票', 12, MONEY, 'inv_got', True),
             ('O', '本月收票', 11, MONEY, 'inv_m', True),
             ('P', '未收票', 12, MONEY, lambda i: f'INDEX(dwd_inv_need,{i})-INDEX(dwd_inv_got,{i})', True)]
    r1 = list_block(ws, left, 'xmd_k_fp', 'xmd', N_XM, 'R')
    r2 = list_block(ws, right, 'dwd_k_fp', 'dwd', N_DW, 'S')
    ws.column_dimensions['J'].width = 2
    cf_remind(ws, f'H{LIST0}:H{r1}', f'N($H{LIST0})>0.005')
    cf_remind(ws, f'P{LIST0}:P{r2}', f'N($P{LIST0})>0.005')
    pc = 'T'
    helper(ws, 2, pc, f'={LIST0 - 1}+MAX(1,MAX(xmd_k_fp),MAX(dwd_k_fp))', INT)
    ws.column_dimensions[pc].hidden = True
    ws.freeze_panes = f'A{LIST0}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${max(r1, r2)},'{t}'!${pc}$2)"
    ROWS['fp'] = dict(list0=LIST0, left={c[1]: c[0] for c in left}, right={c[1]: c[0] for c in right})


# ===================================================================================== 薪资汇总
GZ_KEYS = [('base', '基本工资'), ('perf', '绩效'), ('comm', '提成'), ('allow', '津贴补贴'), ('ded', '扣款（考勤＋其他）'), ('gross', '应发工资'),
           ('socp', '个人社保公积金'), ('tax', '个税'), ('net', '实发工资'), ('socc', '公司社保公积金'), ('y_gross', '本年应发'),
           ('y_net', '本年实发'), ('y_cost', '本年人工成本'), ('act', '有'), ('k', '累计')]


def build_gzh(ws, r):
    last = 'P'
    title(ws, '薪资汇总（首页选的月份每个人的工资；下面是每个月合计）', last)
    note(ws, '上面：【工资表】首页这个月每个人一行（提成是【提成登记】这个人这个月的），本年＝1 月到这个月；人工成本＝应发＋公司社保公积金。'
             '下面：每个月合计和月末还欠员工的工资（应付职工薪酬＝期初＋工资表实发＋单独的提成－资金台帐发工资）、还没交的社保个税'
             '（代扣代缴＝期初＋工资表扣的和公司交的－资金台帐缴社保公积金个税）。', last, height=44)
    period_line(ws, last, '="月份："&期间&"（在【首页】改）"')
    gz = r.gz
    cols_ = [('A', '序号', 5, INT), ('B', '姓名', 8, None), ('C', '部门', 8, None)] + [
        (CL(4 + j), h, 10 if k not in ('gross', 'net', 'y_gross', 'y_net', 'y_cost') else 12, MONEY)
        for j, (k, h) in enumerate(GZ_KEYS[:13])]
    heads(ws, 5, 'A', [c[1] for c in cols_], height=36)
    for c in cols_:
        ws.column_dimensions[c[0]].width = c[2]
    H = {k: CL(20 + j) for j, (k, _) in enumerate(GZ_KEYS)}          # T ..
    for k, h in GZ_KEYS:
        head(ws, 5, H[k], h, helper=True)
    for e in range(1, N_YG + 1):
        x = LIST0 + e - 1
        mon = f'{gz("emp_i")},{e},{gz("ok")},1,{gz("mu")},月末'
        yr = f'{gz("emp_i")},{e},{gz("ok")},1,{per(gz("mu"), "年初", "月末")}'
        S = lambda k, crit: f'SUMIFS({gz(k)},{crit})'
        f = {
            'base': f'={S("base", mon)}', 'perf': f'={S("perf", mon)}', 'comm': f'={S("comm", mon)}', 'allow': f'={S("allow", mon)}',
            'ded': f'={S("absent", mon)}+{S("other", mon)}', 'gross': f'={S("gross", mon)}',
            'socp': f'={S("soc_p", mon)}+{S("fund_p", mon)}', 'tax': f'={S("tax", mon)}', 'net': f'={S("net", mon)}',
            'socc': f'={S("soc_c", mon)}+{S("fund_c", mon)}', 'y_gross': f'={S("gross", yr)}', 'y_net': f'={S("net", yr)}',
            'y_cost': f'={S("gross", yr)}+{S("soc_c", yr)}+{S("fund_c", yr)}',
            'act': f'=IF(COUNTIFS({yr})>0,1,0)',
            'k': f'={"0" if e == 1 else H["k"] + str(x - 1)}+{H["act"]}{x}',
        }
        for k, v in f.items():
            helper(ws, x, H[k], v, INT if k in ('act', 'k') else MONEY)
    r1 = LIST0 + N_YG - 1
    krng = f'${H["k"]}${LIST0}:${H["k"]}${r1}'
    hidp = 'R'
    for k in range(1, N_YG + 1):
        x = LIST0 + k - 1
        helper(ws, x, hidp, f'=IFERROR(MATCH({k},{krng},0),0)', INT)
        p = f'${hidp}{x}'
        g = lambda key: f'INDEX(${H[key]}${LIST0}:${H[key]}${r1},{p})'
        vals = {'A': str(k), 'B': f'INDEX({r.yg("name")},{p})&""', 'C': f'INDEX({r.yg("dept")},{p})&""'}
        for j, (key, _) in enumerate(GZ_KEYS[:13]):
            vals[CL(4 + j)] = g(key)
        for c in cols_:
            plain(ws, x, c[0], f'=IF({p}=0,"",{vals[c[0]]})', c[3]).border = Border()
    lined(ws, f'A{LIST0}:P{r1}', f'${hidp}{LIST0}>0')
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    for c in cols_[3:]:
        total(ws, 6, c[0], f'=SUM({c[0]}{LIST0}:{c[0]}{r1})', MONEY)
    # monthly
    m0 = r1 + 3
    section(ws, m0 - 1, '每个月合计（首页选的年份）')
    heads(ws, m0, 'A', ['月', '人数', '', '应发工资', '其中提成', '实发工资', '公司社保公积金', '人工成本', '工资费用（不含提成）',
                        '单独记的提成', '发工资（资金台帐）', '缴社保个税（资金台帐）', '月末应付职工薪酬', '月末代扣代缴'], height=36)
    zj = r.zj
    for m in range(1, 13):
        x = m0 + m
        me = f'DATE(选年,{m + 1},0)'
        mm = f'{gz("ok")},1,{gz("mu")},{me}'
        plain(ws, x, 'A', f'{m}月')
        plain(ws, x, 'B', f'=COUNTIFS({mm})', INT)
        vals = {'D': f'=SUMIFS({gz("gross")},{mm})', 'E': f'=SUMIFS({gz("comm")},{mm})', 'F': f'=SUMIFS({gz("net")},{mm})',
                'G': f'=SUMIFS({gz("soc_c")},{mm})+SUMIFS({gz("fund_c")},{mm})', 'H': f'=D{x}+G{x}',
                'I': f'=SUMIFS({gz("cost")},{gz("mu")},{me})',
                'J': f'=SUMIFS({r.tc("amt_u")},{r.tc("inpay")},0,{r.tc("mu")},{me})',
                'K': f'=-SUMIFS({zj("gross")},{zj("kind")},{K["发工资"]},{per(zj("date_u"), f"DATE(选年,{m},1)", me)})',
                'L': f'=-SUMIFS({zj("gross")},{zj("kind")},{K["缴社保个税"]},{per(zj("date_u"), f"DATE(选年,{m},1)", me)})',
                'M': (f'=IF({me}<开账日期,"",期初应付薪酬+SUMIFS({gz("net")},{gz("ok")},1,{upto(gz("mu"), me)})+SUMIFS({r.tc("amt_u")},'
                      f'{r.tc("inpay")},0,{upto(r.tc("mu"), me)})+SUMIFS({zj("gross")},{zj("kind")},{K["发工资"]},{upto(zj("date_u"), me)}))'),
                'N': (f'=IF({me}<开账日期,"",期初代扣代缴+SUMIFS({gz("wh")},{upto(gz("mu"), me)})+SUMIFS({zj("gross")},{zj("kind")},'
                      f'{K["缴社保个税"]},{upto(zj("date_u"), me)}))')}
        for c, f in vals.items():
            plain(ws, x, c, f, MONEY)
    x = m0 + 13
    total(ws, x, 'A', '合计')
    for c in 'BDEFGHIJKL':
        total(ws, x, c, f'=SUM({c}{m0 + 1}:{c}{m0 + 12})', INT if c == 'B' else MONEY)
    for c in [hidp] + list(H.values()):
        ws.column_dimensions[c].hidden = True
    ws.freeze_panes = f'D{LIST0}'
    landscape(ws)
    ROWS['gzh'] = dict(list0=LIST0, m0=m0, H=H)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$P${m0 + 13}"


# ===================================================================================== 借款汇总
def build_jkh(ws, r):
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '借款编号', 9, None, 'no', False), ('C', '出借方', 12, None, 'lender', False),
            ('D', '借款日期', 10, DATE, 'bdate', False), ('E', '合同金额', 12, MONEY, 'amt', True), ('F', '年利率', 7, RATE, 'rate', False),
            ('G', '到期日', 10, DATE, 'due', False),
            ('H', '利息怎么记', 8, None, lambda i: f'IF(INDEX(jkd_mode,{i})=1,"按月计提","付息时记")', False),
            ('I', '月初余额', 12, MONEY, 'bal_m0', True), ('J', '本月借入', 12, MONEY, 'lent_m', True), ('K', '本月还本', 12, MONEY, 'rep_m', True),
            ('L', '月末余额', 12, MONEY, 'bal_m1', True), ('M', '本年利息（计提或支付）', 12, MONEY, 'int_y', True),
            ('N', '本年已付利息', 11, MONEY, 'paid_y', True), ('O', '应付利息（月末）', 11, MONEY, 'due_m1', True),
            ('P', '状态（月末）', 8, None, 'status', False)]
    hid = listing(ws, r, cols, 'jkd_k', 'jkd', N_JK, 'P', '借款汇总（每笔短期借款；月份在【首页】改）',
                  '【短期借款】每一笔：开账时余额＋资金台帐「借款」－「还借款」＝余额；按月计提的每月利息＝月末余额×年利率÷12，记财务费用和应付利息，'
                  '付利息冲应付利息；付息时记的付了才算财务费用。状态：已到期（到期日在月末以前还没还清）、快到期（【基础资料】提醒天数以内）。',
                  f'="月末借款余额 "&{money_text("SUM(jkd_bal_m1)+没选编号借款")}&IF(没选编号借款=0,"","（其中资金台帐没选借款编号的 "'
                  f'&{money_text("没选编号借款")}&"）")&"；应付利息 "&{money_text("SUM(jkd_due_m1)")}')
    hidden_names(ws, [('没选编号借款', f'=SUMIFS({r.zj("gross")},{r.zj("kind")},{K["借款本金"]},{r.zj("loan_i")},0,'
                                       f'{upto(r.zj("date_u"), "月末")})', MONEY)], 'U', 'V', row0=2)
    cf_bad(ws, f'P{LIST0}:P{LIST0 + N_JK - 1}', f'$P{LIST0}="已到期"')
    cf_remind(ws, f'P{LIST0}:P{LIST0 + N_JK - 1}', f'$P{LIST0}="快到期"')
    ROWS['jkh'] = dict(list0=LIST0, hid=hid, cols={c[1]: c[0] for c in cols})


# ===================================================================================== 费用汇总
def build_fy(ws, r):
    last = 'P'
    title(ws, '费用汇总（资金台帐费用、收入、项目费用按类别按月；部门费用）', last)
    note(ws, '上面：【资金台帐】费用、收入、项目费用类的每个收支类别一行，每个月付了多少（收入类是收了多少；退回的算冲减），按付款日期算'
             '（项目费用进利润表要等项目完工）。下面：每个部门本月、本年的费用（资金台帐填了部门的费用＋工资表这个部门的工资和公司社保）。', last,
         height=44)
    period_line(ws, last, '="年份："&选年&"年；部门费用看 "&期间')
    heads(ws, 5, 'A', ['收支类别', '类型'] + [f'{m}月' for m in range(1, 13)] + ['全年合计', ''], height=24)
    ws.column_dimensions['A'].width = 16
    ws.column_dimensions['B'].width = 9
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 10
    ws.column_dimensions['O'].width = 12
    ws.column_dimensions['P'].width = 2
    zj = r.zj
    hid, flagc = 'R', 'S'
    r0 = 7
    kinds = (K['费用'], K['收入'], K['项目费用'])
    lbk = r.lb('kind')
    for j in range(1, N_LB + 1):
        x = r0 + j - 1
        flag = f'IF(OR(INDEX({lbk},{j})={kinds[0]},INDEX({lbk},{j})={kinds[1]},INDEX({lbk},{j})={kinds[2]}),1,0)'
        helper(ws, x, flagc, f'={"0" if j == 1 else flagc + str(x - 1)}+{flag}', INT)
    for k in range(1, N_LB + 1):
        x = r0 + k - 1
        helper(ws, x, hid, f'=IFERROR(MATCH({k},${flagc}${r0}:${flagc}${r0 + N_LB - 1},0),0)', INT)
        j = f'${hid}{x}'
        e = lambda body: f'=IF({j}=0,"",{body})'
        kd = f'INDEX({lbk},{j})'
        sign = f'IF({kd}={K["收入"]},1,-1)'
        plain(ws, x, 'A', e(f'INDEX({r.lb("name")},{j})&""')).border = Border()
        plain(ws, x, 'B', e(f'IF({kd}={K["项目费用"]},"项目费用",IF({kd}={K["收入"]},"收入",'
                            f'INDEX({{{",".join(chr(34) + t + chr(34) for t in PL_ITEMS)}}},MAX(1,INDEX({r.lb("pl_i")},{j})))))')).border = Border()
        for m in range(1, 13):
            d0, d1 = f'DATE(选年,{m},1)', f'DATE(选年,{m + 1},0)'
            plain(ws, x, CL(2 + m), e(f'{sign}*SUMIFS({zj("gross")},{zj("cat_i")},{j},{zj("kind")},{kd},{per(zj("date_u"), d0, d1)})'),
                  MONEY).border = Border()
        plain(ws, x, 'O', e(f'SUM(C{x}:N{x})'), MONEY).border = Border()
    r1 = r0 + N_LB - 1
    lined(ws, f'A{r0}:O{r1}', f'${hid}{r0}>0')
    total(ws, 6, 'A', '合计（收入类是负数）')
    total(ws, 6, 'B')
    for m in range(1, 14):
        c = CL(2 + m)
        total(ws, 6, c, f'=SUMIF($B{r0}:$B{r1},"<>收入",{c}{r0}:{c}{r1})-SUMIF($B{r0}:$B{r1},"收入",{c}{r0}:{c}{r1})', MONEY)
    # departments
    x0 = r1 + 3
    section(ws, x0 - 1, '部门费用（首页选的月份、本年 1 月到这个月）')
    heads(ws, x0, 'A', ['部门', '工资计入', '本月费用（资金台帐）', '本月工资（含公司社保）', '本月合计', '本年费用（资金台帐）',
                        '本年工资（含公司社保）', '本年合计'], height=36)
    for d in range(1, N_BM + 2):
        x = x0 + d
        dd = d if d <= N_BM else 0
        nm_ = f'INDEX({r.bm("name")},{d})&""' if d <= N_BM else '"（没填部门）"'
        e = lambda body: f'=IF({nm_}="","",{body})'
        exp = lambda a, b: f'-SUMIFS({zj("gross")},{zj("kind")},{K["费用"]},{zj("dept_i")},{dd},{per(zj("date_u"), a, b)})'
        wag = lambda a, b: f'SUMIFS({r.gz("cost")},{r.gz("dept_i")},{dd},{per(r.gz("mu"), a, b)})'
        lines_ = ','.join(chr(34) + t + chr(34) for t in WAGE_LINES)
        vals = {'A': e(nm_), 'B': e(f'IFERROR(CHOOSE(INDEX({r.bm("line_i")},{d}),{lines_}),"")') if d <= N_BM else '=""',
                'C': e(exp('月初', '月末')), 'D': e(wag('月初', '月末')), 'E': e(f'C{x}+D{x}'),
                'F': e(exp('年初', '月末')), 'G': e(wag('年初', '月末')), 'H': e(f'F{x}+G{x}')}
        for c, f in vals.items():
            plain(ws, x, c, f, None if c in 'AB' else MONEY).border = Border()
    xd1 = x0 + N_BM + 1
    lined(ws, f'A{x0 + 1}:H{xd1}', f'$A{x0 + 1}<>""')
    total(ws, xd1 + 1, 'A', '合计')
    for c in 'CDEFGH':
        total(ws, xd1 + 1, c, f'=SUM({c}{x0 + 1}:{c}{xd1})', MONEY)
    for c in (hid, flagc):
        ws.column_dimensions[c].hidden = True
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['fy'] = dict(row0=r0, hid=hid, x0=x0)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$O${xd1 + 1}"


# ===================================================================================== 首页
def build_home(ws, r):
    title(ws, f'{CO} 装修、全屋定制 · 首页（报表本）', 'H')
    ws['A2'] = '录入本连接：'
    ws['A2'].font = F_TOTAL
    ws.merge_cells('B2:H2')
    ws['B2'] = (f'=IF(ISERROR({r.setting("open")}),"✘ 找不到录入本：两本要放在同一个资料夹、文件名别改",'
                f'"录入本已连上（数取自 {ENTRY_FILE}）；最后一笔："&IF(最后记录日=0,"还没有",TEXT(最后记录日,"yyyy年m月d日")))')
    cf_bad(ws, 'B2', 'LEFT($B$2,1)="✘"')
    ws.merge_cells('A3:H3')
    ws['A3'] = ('用法：签单、增减项、材料采购、项目工费、收付款、工资都在录入本记（项目台账、资金台帐最常用），这本只看报表。两本放同一个资料夹、'
                '文件名别改。下面年份、月份可以改（空着＝最后一笔那个月）；完工结算单、项目成本明细、往来对账单另外选项目、单位和日期。')
    ws['A3'].font, ws['A3'].alignment = F_NOTE, A_WRAP
    ws.row_dimensions[3].height = 32
    plain(ws, 4, 'A', '年份').font = F_TOTAL
    plain(ws, 4, 'C', '月份').font = F_TOTAL
    plain(ws, 4, 'E', '="现在看："&期间&"（"&TEXT(月初,"m月d日")&"～"&TEXT(月末,"m月d日")&"）"').font = F_SECTION
    for c, w in zip('ABCDEFGH', [44, 14, 14, 4, 30, 15, 14, 40]):
        ws.column_dimensions[c].width = w
    heads(ws, 6, 'A', ['经营', '本月', '本年累计'], height=22)
    ym = lambda k: f'INDEX(ydd_{k},选月+1)'
    yy = lambda k: f'SUMIFS(ydd_{k},ydd_m,">=1",ydd_m,"<="&选月)'
    left = [('签单（份）', 'n_sign', INT), ('签单合同额', 'sign_amt', MONEY), ('完工结算（个）', 'n_done', INT),
            ('工程收入（完工结算）', 'rv', MONEY), ('营业收入', 'sales', MONEY), ('营业成本', 'cogs', MONEY), ('毛利', 'gross', MONEY),
            ('毛利率', 'RATE', PCT), ('期间费用和税金', 'e_sell+e_admin+e_fin+e_tax', MONEY), ('净利润', 'net', MONEY),
            ('收客户款', 'rcv', MONEY), ('付材料款、工费、质保金', 'pay', MONEY)]
    rows_ = {}
    for n_, (label, key, fm) in enumerate(left):
        x = 7 + n_
        rows_[key] = x
        plain(ws, x, 'A', label)
        if key == 'RATE':
            plain(ws, x, 'B', f'=IF(B{rows_["sales"]}=0,"",B{rows_["gross"]}/B{rows_["sales"]})', fm)
            plain(ws, x, 'C', f'=IF(C{rows_["sales"]}=0,"",C{rows_["gross"]}/C{rows_["sales"]})', fm)
        else:
            plain(ws, x, 'B', '=' + '+'.join(ym(k) for k in key.split('+')), fm)
            plain(ws, x, 'C', '=' + '+'.join(yy(k) for k in key.split('+')), fm)
    heads(ws, 6, 'E', ['月末余额', '金额', '说明'], height=22)
    ws.merge_cells('G6:H6')
    zc = ROWS['zc']
    B = lambda lab_: f"='{ZC}'!B{zc[lab_]}"
    right = [('资金合计（货币资金）', B('货币资金'), '看【资金汇总】'),
             ('应收账款（完工了还没收的）', B('应收账款'), '看【应收汇总】、【完工结算单】'),
             ('预收账款（没完工收的钱）', B('预收账款'), '看【项目汇总】'),
             ('未完工项目成本', B('存货（未完工项目成本）'), '看【项目汇总】、【项目成本明细】'),
             ('应付账款（材料商、项目经理）', B('应付账款'), '看【应付汇总】、【往来对账单】'),
             ('应付质保金', B('应付质保金'), None),
             ('应付职工薪酬', B('应付职工薪酬'), '看【薪资汇总】'),
             ('短期借款', B('短期借款'), '看【借款汇总】'),
             ('其他应收（含待查）', f"='{ZC}'!B{zc['其他应收款']}+'{ZC}'!B{zc['其他应收款（待查）']}", None),
             ('其他应付（含私户垫付、待查）', f"='{ZC}'!B{zc['其他应付款']}+'{ZC}'!B{zc['其他应付款（私户垫付、备用金）']}"
                                       f"+'{ZC}'!B{zc['其他应付款（待查）']}", None),
             ('本年净利润', f'={yy("net")}', '看【利润表】'),
             ('资产负债表核对（应为 0）', '=zc_check', None)]
    for n_, (label, f, note_) in enumerate(right):
        x = 7 + n_
        plain(ws, x, 'E', label)
        plain(ws, x, 'F', f, MONEY)
        ws.merge_cells(f'G{x}:H{x}')
        plain(ws, x, 'G', note_ or '').font = F_HELPER
    chk_row = 7 + len(right) - 1
    cf_bad(ws, f'F{chk_row}', f'ABS($F${chk_row})>0.005')
    # alerts
    a0 = 7 + max(len(left), len(right)) + 2
    section(ws, a0 - 1, '要处理的（有数字就去看）')
    heads(ws, a0, 'A', ['提示', '笔数', '金额', '', '去哪里看、怎么处理'], height=22)
    ws.merge_cells(f'E{a0}:H{a0}')
    errs = lambda k: f'SUM({k})'
    zj = r.zj
    unpaid_inv = 'SUMPRODUCT((xmd_act_fp=1)*(xmd_rcv-xmd_inv_m1>0.005)*(xmd_rcv-xmd_inv_m1))'
    unrcv_inv = 'SUMPRODUCT((dwd_act_fp=1)*(dwd_inv_need-dwd_inv_got>0.005)*(dwd_inv_need-dwd_inv_got))'
    alerts = [
        ('项目台账、增减项有红字的行', f'={errs(r.xm("err"))}+{errs(r.zx("err"))}', None, '录入本问题提示是红字的行（缺项目名称、合同造价，日期不对……）'),
        ('材料采购、工费、扣款有红字（没算进报表）', f'={errs(r.cg("err"))}+{errs(r.gf("err"))}+{errs(r.kk("err"))}', None,
         '缺材料商、项目经理，项目不在项目台账……'),
        ('资金台帐待查（类别、项目、往来单位没选对）', f'=COUNTIFS({zj("ok")},1,{zj("kind")},0)', f'=SUMPRODUCT(ABS({zj("tbd")}))',
         '录入本【资金台帐】问题提示是红字的行；改好就不算待查了'),
        ('资金台帐其他红字', f'={errs(zj("err"))}-COUNTIFS({zj("ok")},1,{zj("kind")},0)', None, '缺账户、没填金额、日期不对……'),
        ('工资表、提成登记、短期借款、发票有红字', f'={errs(r.gz("err"))}+{errs(r.tc("err"))}+{errs(r.jk("err"))}+{errs(r.xp("err"))}+{errs(r.jp("err"))}',
         None, '这几张表问题提示是红字的行'),
        ('完工超过逾期天数还没收清', f'=COUNTIFS(xmd_ar,">0.005",xmd_days,">"&逾期天数)', '=SUMIFS(xmd_ar,xmd_ar,">0.005",xmd_days,">"&逾期天数)',
         '看【应收汇总】（标「逾期」的），打【完工结算单】给客户'),
        ('借款已到期、快到期（还没还清）', '=COUNTIFS(jkd_status,"已到期",jkd_bal_m1,">0.005")+COUNTIFS(jkd_status,"快到期",jkd_bal_m1,">0.005")',
         '=SUMIFS(jkd_bal_m1,jkd_status,"已到期",jkd_bal_m1,">0.005")+SUMIFS(jkd_bal_m1,jkd_status,"快到期",jkd_bal_m1,">0.005")', '看【借款汇总】'),
        ('销项：收了钱还没开票', f'=SUMPRODUCT((xmd_act_fp=1)*(xmd_rcv-xmd_inv_m1>0.005))', f'={unpaid_inv}', '看【发票跟踪】左边'),
        ('进项：要票的采购还没收到票', f'=SUMPRODUCT((dwd_act_fp=1)*(dwd_inv_need-dwd_inv_got>0.005))', f'={unrcv_inv}', '看【发票跟踪】右边'),
        ('应付职工薪酬、代扣代缴是负数', f"=IF('{ZC}'!B{zc['应付职工薪酬']}<-0.005,1,0)+IF('{ZC}'!B{zc['应交税费（代扣代缴社保、公积金、个税）']}<-0.005,1,0)",
         None, '发的工资、交的社保个税比工资表算的多：工资表漏记了，或社保没在工资表填'),
        ('资产负债表对不上', '=IF(ABS(zc_check)>0.005,1,0)', '=zc_check', '正常不会发生；有数字请把录入本传给我查'),
    ]
    for n_, (label, fa, fb, note_) in enumerate(alerts):
        x = a0 + 1 + n_
        plain(ws, x, 'A', label)
        plain(ws, x, 'B', fa, INT)
        plain(ws, x, 'C', fb, MONEY)
        ws.merge_cells(f'E{x}:H{x}')
        plain(ws, x, 'E', note_).font = F_HELPER
        cf_bad(ws, f'B{x}', f'N($B{x})>0')
    ROWS['home'] = dict(left0=7, right0=7, alert0=a0 + 1, left=rows_, n_right=len(right))
    ws.freeze_panes = 'A6'
    landscape(ws)
