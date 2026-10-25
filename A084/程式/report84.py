"""Build A084-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). 首页, 应收账款汇总, 应付账款汇总, 客户对账单,
供应商对账单, 销项发票汇总, 进项发票汇总, 资金汇总, 使用说明; hidden 客户底稿, 供应商底稿, 对账底稿. No 利润表 (she does not want one)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font
from openpyxl.workbook.defined_name import DefinedName
from rbase84 import *
import ledger84
import stmt84
import guide84

TABS = {HOME: TAB_NAVY, YS: TAB_GREEN, YF: TAB_GREEN, KD: TAB_ORANGE, GD: TAB_ORANGE, XFH: TAB_PURPLE, JFH: TAB_PURPLE, ZB: TAB_BLUE,
        SM: TAB_GRAY}
LIST0 = 7                # first list row of the two 汇总 sheets (header row 5, 合计 row 6)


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
    ledger84.build_pd(s[KHD], r, 'kh')
    ledger84.build_pd(s[GYD], r, 'gy')
    stmt84.build_st(s[KD], r, 'kh')             # defines 选客户序 / 客户对账起 / 客户对账止 used by 对账底稿
    stmt84.build_st(s[GD], r, 'gy')
    ledger84.build_dz(s[DZD], r)
    build_hz(s[YS], r, 'kh')
    build_hz(s[YF], r, 'gy')
    build_fph(s[XFH], r, 'kh')
    build_fph(s[JFH], r, 'gy')
    build_zb(s[ZB], r)
    build_sm(s[SM], r)
    build_home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash                     # entry-book names in the merged copy
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def landscape(ws):
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def lined(ws, rng, flag):
    """listing rows: borders only on the rows in use (conditional formatting)"""
    ws.conditional_formatting.add(rng, FormulaRule(formula=[flag], border=BORDER))


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


# ===================================================================================== 应收 / 应付账款汇总
def build_hz(ws, r, kind):
    kh = kind == 'kh'
    who = '客户' if kh else '供应商'
    p = 'khd' if kh else 'gyd'
    if kh:
        cols = [('A', '序号', 5, INT, 'K'), ('B', '客户', 16, None, 'name'), ('C', '结算方式', 8, None, 'settle'),
                ('D', '期初未收', 13, MONEY, 'bal0'), ('E', '本期销售', 13, MONEY, 'tr'), ('F', '本期收款', 13, MONEY, 'cash'),
                ('G', '期末未收（负数＝客户预付）', 15, MONEY, 'bal1'), ('H', '本期销售笔数', 8, INT, 'cnt'),
                ('I', '最近一次销售', 13, DATE, 'last_tr'), ('J', '最近一次收款', 13, DATE, 'last_cash'), ('K', '联系人', 10, None, 'contact'),
                ('L', '电话', 14, None, 'phone')]
    else:
        cols = [('A', '序号', 5, INT, 'K'), ('B', '供应商', 16, None, 'name'), ('C', '结算方式', 8, None, 'settle'),
                ('D', '期初未付', 13, MONEY, 'bal0'), ('E', '本期采购', 13, MONEY, 'tr'), ('F', '本期付款', 13, MONEY, 'cash'),
                ('G', '期末未付（负数＝我们预付）', 15, MONEY, 'bal1'), ('H', '本期平方数', 10, QTY, 'sqm'), ('I', '本期采购笔数', 8, INT, 'cnt'),
                ('J', '最近一次采购', 13, DATE, 'last_tr'), ('K', '最近一次付款', 13, DATE, 'last_cash'), ('L', '联系人', 10, None, 'contact'),
                ('M', '电话', 14, None, 'phone')]
    last = cols[-1][0]
    hid = CL(CI(last) + 2)
    title(ws, f'{"应收" if kh else "应付"}账款汇总（按{who}，期间在【首页】改）', last)
    note(ws, (f'每个有往来的{who}一行：期初未{"收" if kh else "付"}＝起始日以前{"欠我们" if kh else "欠他"}的（含【{who}】表的期初），'
              f'本期{"销售" if kh else "采购"}＝【{"销售明细" if kh else "采购明细"}】，本期{"收款" if kh else "付款"}＝【资金台帐】{who}栏选了他的'
              f'（一次{"收" if kh else "付"}好几笔记一行就行，按{who}算总数，不用一笔对一笔），期末＝期初＋本期{"销售" if kh else "采购"}－本期'
              f'{"收款" if kh else "付款"}。{"月结、季结" if kh else "结算方式"}只是显示，不另外算帐期。要看明细、打给{who}核对，到【{who}对账单】选他。'),
         last, height=48)
    ws.merge_cells(f'A3:{last}3')
    plain(ws, 3, 'A', '="期间："&期间&"（在【首页】改起止日期）"').font = F_SECTION
    ws['A3'].border = Border()
    n = f'MAX({p}_k)'
    ws.merge_cells(f'A4:{last}4')
    plain(ws, 4, 'A', f'="共 "&{n}&" 个{who}有往来；期末{"客户欠我们" if kh else "我们欠供应商"} "&{money_text(f"SUMIF({p}_bal1,{chr(34)}>0{chr(34)})")}'
                      f'&"，{"客户预付" if kh else "我们预付"}（负数） "&{money_text(f"-SUMIF({p}_bal1,{chr(34)}<0{chr(34)})")}').font = F_PLAIN
    ws['A4'].border = Border()
    heads(ws, 5, 'A', [c[1] for c in cols], height=36)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for colx, _, w, fm, k in cols[2:]:
        if k in ('bal0', 'tr', 'cash', 'bal1', 'cnt', 'sqm'):
            total(ws, 6, colx, f'=SUM({p}_{k})', fm)
        else:
            total(ws, 6, colx)
    for colx, _, w, _, _ in cols:
        ws.column_dimensions[colx].width = w
    r1 = LIST0 + N_PT - 1
    for k in range(1, N_PT + 1):
        x = LIST0 + k - 1
        helper(ws, x, hid, f'=IFERROR(MATCH({k},{p}_k,0),0)', INT)
        i = f'${hid}{x}'
        for colx, _, _, fm, key in cols:
            if key == 'K':
                f = f'=IF({i}=0,"",{k})'
            elif fm == DATE:
                f = f'=IF({i}=0,"",{nz_date(f"INDEX({p}_{key},{i})")})'
            else:
                f = f'=IF({i}=0,"",INDEX({p}_{key},{i}))'
            plain(ws, x, colx, f, fm).border = Border()
    lined(ws, f'A{LIST0}:{last}{r1}', f'${hid}{LIST0}>0')
    ws.column_dimensions[hid].hidden = True
    helper(ws, 2, CL(CI(hid) + 1), f'={LIST0 - 1}+MAX(1,{n})', INT)       # last printed row
    ws.column_dimensions[CL(CI(hid) + 1)].hidden = True
    ws.freeze_panes = f'C{LIST0}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${CL(CI(hid) + 1)}$2)"
    ROWS[f'hz_{kind}'] = dict(list0=LIST0, cols={c[4]: c[0] for c in cols}, hid=hid)


# ===================================================================================== 销项 / 进项发票汇总
def build_fph(ws, r, kind):
    kh = kind == 'kh'
    who, p = ('客户', 'khd') if kh else ('供应商', 'gyd')
    F, T = (r.xx, r.xs) if kh else (r.jx, r.cg)
    v, tr_ = ('开', '销售') if kh else ('收', '采购')
    side = '销项' if kh else '进项'
    title(ws, f'{side}发票汇总（只算需要发票的{tr_}；期间在【首页】改）', 'I')
    note(ws, f'把电子税务局导出的{"开具" if kh else "取得"}发票整张贴到录入本【{side}发票】，这里自动汇总。「需{v}票的{tr_}」只算是否需要发票＝是的'
             f'{tr_}（空着按【{who}】的默认要发票），不要发票的{tr_}不进这张表。未{v}票＝期初未{v}票＋需{v}票的{tr_}－已{v}的发票（价税合计）：'
             f'正数＝还要{v}，负数＝多{v}了（或者{v}了不要票的那笔）。发票按{"购方" if kh else "销方"}名称对{who}，对不上的看第 4 行。'
             '作废的票不算，红字发票（负数）照算。', 'I', height=48)
    ws.merge_cells('A3:I3')
    plain(ws, 3, 'A', '="期间："&期间&"（在【首页】改起止日期）"').font = F_SECTION
    ws['A3'].border = Border()
    ws.merge_cells('A4:I4')
    n1, a1 = f'COUNTIFS({F("first")},1,{F("party_i")},0)', f'SUMIFS({F("total")},{F("use")},1,{F("party_i")},0)'
    plain(ws, 4, 'A', f'=IF({n1}=0,"✔ 发票都对上了{who}","✘ 对不上{who}的发票 "&{n1}&" 张（价税合计 "&{money_text(a1)}'
                      f'&"）：到录入本【{side}发票】的「对应{who}」手选，或者在【{who}】表填开票名称")').border = Border()
    cf_bad(ws, 'A4', 'LEFT($A$4,1)="✘"')
    # ① by month
    section(ws, 6, f'="① 按月（截止日期那一年："&YEAR(止日)&" 年；发票按开票日期、{tr_}按日期）"')
    heads(ws, 7, 'A', ['月份', f'需{v}票的{tr_}', '发票价税合计', '其中金额', '其中税额', f'需{v}－已{v}', '发票张数'], height=30)
    m0 = 8
    for m in range(1, 13):
        x = m0 + m - 1
        helper(ws, x, 'W', f'=DATE(YEAR(止日),{m},1)', DATE)
        helper(ws, x, 'X', f'=DATE(YEAR(止日),{m + 1},1)-1', DATE)
        inm = lambda rng: f'{rng},">="&$W{x},{rng},"<="&$X{x}'
        plain(ws, x, 'A', f'=YEAR(止日)&"年{m}月"')
        plain(ws, x, 'B', f'=SUMIFS({T("amt_u")},{T("ok")},1,{T("inv_u")},1,{inm(T("date_u"))})', MONEY)
        plain(ws, x, 'C', f'=SUMIFS({F("total")},{F("use")},1,{inm(F("date_u"))})', MONEY)
        plain(ws, x, 'D', f'=SUMIFS({F("amt")},{F("use")},1,{inm(F("date_u"))})', MONEY)
        plain(ws, x, 'E', f'=SUMIFS({F("tax")},{F("use")},1,{inm(F("date_u"))})', MONEY)
        plain(ws, x, 'F', f'=ROUND(B{x}-C{x},2)', MONEY)
        plain(ws, x, 'G', f'=COUNTIFS({F("first")},1,{inm(F("date_u"))})', INT)
    mt = m0 + 12
    total(ws, mt, 'A', '全年')
    for cc in 'BCDEFG':
        total(ws, mt, cc, f'=SUM({cc}{m0}:{cc}{mt - 1})', INT if cc == 'G' else MONEY)
    ws.column_dimensions['W'].hidden = True
    ws.column_dimensions['X'].hidden = True
    # ② by party
    s0 = mt + 2
    L0 = s0 + 3
    ROWS[f'fph_{kind}'] = dict(m0=m0, mt=mt, sec=s0, head=s0 + 1, tot=s0 + 2, list0=L0)
    r1 = L0 + N_PT - 1
    section(ws, s0, f'② 按{who}（只列要{v}票的、或者{v}了票的{who}）')
    heads(ws, s0 + 1, 'A', ['序号', who, f'期初未{v}票', f'本期需{v}票的{tr_}', f'本期已{v}票', f'期末未{v}票', '本期发票张数',
                            f'最近{v}票日期', '状态'], height=36)
    total(ws, s0 + 2, 'A')
    total(ws, s0 + 2, 'B', '合计')
    for cc, key in (('C', 'inv0'), ('D', 'need'), ('E', 'invd'), ('F', 'inv1'), ('G', 'ninv')):
        total(ws, s0 + 2, cc, f'=SUM({p}_{key})', INT if key == 'ninv' else MONEY)
    total(ws, s0 + 2, 'H')
    total(ws, s0 + 2, 'I')
    hid = 'U'
    for k in range(1, N_PT + 1):
        x = L0 + k - 1
        helper(ws, x, hid, f'=IFERROR(MATCH({k},{p}_k_inv,0),0)', INT)
        i = f'${hid}{x}'
        g = lambda body: f'=IF({i}=0,"",{body})'
        vals = [(str(k), INT), (f'INDEX({p}_name,{i})', None), (f'INDEX({p}_inv0,{i})', MONEY), (f'INDEX({p}_need,{i})', MONEY),
                (f'INDEX({p}_invd,{i})', MONEY), (f'INDEX({p}_inv1,{i})', MONEY), (f'INDEX({p}_ninv,{i})', INT),
                (nz_date(f'INDEX({p}_last_inv,{i})'), DATE),
                (f'IF(ABS(F{x})<0.005,"已{v}齐",IF(F{x}>0,"还要{v} "&{money_text("F" + str(x))},"多{v}了 "&{money_text("-F" + str(x))}))', None)]
        for j, (f, fm) in enumerate(vals):
            plain(ws, x, CL(1 + j), g(f), fm).border = Border()
    lined(ws, f'A{L0}:I{r1}', f'${hid}{L0}>0')
    cf_remind(ws, f'I{L0}:I{r1}', f'LEFT(I{L0},2)="还要"')
    cf_bad(ws, f'I{L0}:I{r1}', f'LEFT(I{L0},1)="多"')
    ws.column_dimensions[hid].hidden = True
    widths(ws, {'A': 11, 'B': 18, 'C': 14, 'D': 15, 'E': 14, 'F': 14, 'G': 9, 'H': 13, 'I': 18})
    helper(ws, 2, 'Y', f'={L0 - 1}+MAX(1,MAX({p}_k_inv))', INT)
    ws.column_dimensions['Y'].hidden = True
    ws.freeze_panes = 'A6'
    landscape(ws)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$I$1:$I${r1},'{t}'!$Y$2)"


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    title(ws, '资金汇总（每个账户的收支、余额；收支按分类；期间在【首页】改）', 'I')
    note(ws, '① 每个账户：期初余额（起始日以前，含【基础资料】的期初余额）＋本期收入－本期支出＋转入－转出＝期末余额，跟资金台帐那个账户最后一行的余额一样。'
             '内部转账（账户之间倒钱）只在转入、转出，不算收入、支出。② 收支按资金台帐的分类：收客户款（退给客户的算支出）、付供应商款'
             '（供应商退回的算收入）、费用项目；客户、供应商、费用项目都没选（或者费用项目不在表里）的算「没分类」。'
             '这不是利润表：付货款、借款、老板投入、取用都算在里面。', 'I', height=48)
    ws.merge_cells('A3:I3')
    plain(ws, 3, 'A', '="期间："&期间&"（在【首页】改起止日期）"').font = F_SECTION
    ws['A3'].border = Border()
    z = r.zj
    pz = f'{z("date_u")},">="&起日,{z("date_u")},"<="&止日'
    section(ws, 5, '① 账户')
    heads(ws, 6, 'A', ['账户', '类型', '期初余额', '本期收入', '本期支出', '转入（内部转账）', '转出（内部转账）', '期末余额', '账号'], height=36)
    at = 7                                     # 合计 on top, the accounts below
    a0 = at + 1
    for j in range(1, N_ACC + 1):
        x = a0 + j - 1
        nmx = f'$A{x}'
        g = lambda body: f'=IF({nmx}="","",{body})'
        plain(ws, x, 'A', f'=TRIM(INDEX({r.acc("name")},{j})&"")').border = Border()
        plain(ws, x, 'B', g(f'INDEX({r.acc("type")},{j})&""')).border = Border()
        plain(ws, x, 'C', g(f'ROUND(N(INDEX({r.acc("open")},{j}))+SUMIFS({z("net")},{z("acct_i")},{j},{z("date_u")},"<"&起日)'
                            f'-SUMIFS({z("net")},{z("peer_i")},{j},{z("date_u")},"<"&起日),2)'), MONEY).border = Border()
        plain(ws, x, 'D', g(f'SUMIFS({z("net")},{z("acct_i")},{j},{z("peer_i")},0,{z("net")},">0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'-SUMIFS({z("net")},{z("acct_i")},{j},{z("peer_i")},0,{z("net")},"<0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'SUMIFS({z("net")},{z("acct_i")},{j},{z("peer_i")},">0",{z("net")},">0",{pz})'
                            f'-SUMIFS({z("net")},{z("peer_i")},{j},{z("net")},"<0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'G', g(f'-SUMIFS({z("net")},{z("acct_i")},{j},{z("peer_i")},">0",{z("net")},"<0",{pz})'
                            f'+SUMIFS({z("net")},{z("peer_i")},{j},{z("net")},">0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'H', g(f'ROUND(C{x}+D{x}-E{x}+F{x}-G{x},2)'), MONEY).border = Border()
        plain(ws, x, 'I', g(f'INDEX({r.acc("no")},{j})&""')).border = Border()
    a1 = a0 + N_ACC - 1
    lined(ws, f'A{a0}:I{a1}', f'$A{a0}<>""')
    total(ws, at, 'A', '合计')
    total(ws, at, 'B')
    for cc in 'CDEFGH':
        total(ws, at, cc, f'=SUM({cc}{a0}:{cc}{a1})', MONEY)
    total(ws, at, 'I')
    ROWS['zb_acc'] = (a0, at)
    # ② 收支分类
    s0 = a1 + 2
    section(ws, s0, '② 收支分类（本期）')
    heads(ws, s0 + 1, 'A', ['分类', '收入', '支出', '收入－支出', '笔数'], height=30)
    t0 = s0 + 2
    total(ws, t0, 'A', '合计（不含内部转账）')
    rows_ = [('收客户款（冲应收）', KIND['客户']), ('付供应商款（冲应付）', KIND['供应商']), ('没分类', KIND['其他']),
             ('内部转账（合计不算）', KIND['内部转账'])]
    for j, (label, kd) in enumerate(rows_):
        x = t0 + 1 + j
        plain(ws, x, 'A', label)
        plain(ws, x, 'B', f'=SUMIFS({z("net")},{z("kind")},{kd},{z("net")},">0",{pz})', MONEY)
        plain(ws, x, 'C', f'=-SUMIFS({z("net")},{z("kind")},{kd},{z("net")},"<0",{pz})', MONEY)
        plain(ws, x, 'D', f'=ROUND(B{x}-C{x},2)', MONEY)
        plain(ws, x, 'E', f'=COUNTIFS({z("kind")},{kd},{pz})', INT)
    xt = t0 + len(rows_)                       # 内部转账 row
    # 内部转账: the money only moves between accounts — show the amount on both sides
    plain(ws, xt, 'B', f'=SUMIFS({z("net")},{z("kind")},{KIND["内部转账"]},{z("net")},">0",{pz})'
                       f'-SUMIFS({z("net")},{z("kind")},{KIND["内部转账"]},{z("net")},"<0",{pz})', MONEY)
    plain(ws, xt, 'C', f'=B{xt}', MONEY)
    i0 = xt + 1
    section(ws, i0, '费用项目（本期有收支的）', 'A').font = F_TOTAL
    i1 = i0 + 1
    for j in range(1, N_IT + 1):
        x = i1 + j - 1
        e = lambda k: r.cell(JC, ITc[k], IT0 + j - 1)
        helper(ws, x, 'K', f'=IF(TRIM({e("name")}&"")="",0,IF(COUNTIFS({z("kind")},{KIND["费用项目"]},{z("item_i")},{j},{pz})>0,1,0))', INT)
        helper(ws, x, 'L', f'=SUM($K${i1}:K{x})', INT)
        helper(ws, x, 'M', f'=IFERROR(MATCH({j},$L${i1}:$L${i1 + N_IT - 1},0),0)', INT)
        it = f'$M{x}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        plain(ws, x, 'A', g(f'"　"&INDEX({r.it("name")},{it})')).border = Border()
        plain(ws, x, 'B', g(f'SUMIFS({z("net")},{z("kind")},{KIND["费用项目"]},{z("item_i")},{it},{z("net")},">0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'C', g(f'-SUMIFS({z("net")},{z("kind")},{KIND["费用项目"]},{z("item_i")},{it},{z("net")},"<0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'D', g(f'ROUND(B{x}-C{x},2)'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'COUNTIFS({z("kind")},{KIND["费用项目"]},{z("item_i")},{it},{pz})'), INT).border = Border()
    i9 = i1 + N_IT - 1
    lined(ws, f'A{i1}:E{i9}', f'$M{i1}>0')
    for cc in 'KLM':
        ws.column_dimensions[cc].hidden = True
    total(ws, t0, 'B', f'=B{t0 + 1}+B{t0 + 2}+B{t0 + 3}+SUM(B{i1}:B{i9})', MONEY)
    total(ws, t0, 'C', f'=C{t0 + 1}+C{t0 + 2}+C{t0 + 3}+SUM(C{i1}:C{i9})', MONEY)
    total(ws, t0, 'D', f'=ROUND(B{t0}-C{t0},2)', MONEY)
    total(ws, t0, 'E', f'=E{t0 + 1}+E{t0 + 2}+E{t0 + 3}+SUM(E{i1}:E{i9})', INT)
    ROWS['zb_cat'] = dict(tot=t0, kh=t0 + 1, gy=t0 + 2, other=t0 + 3, tr=xt, it0=i1)
    widths(ws, {'A': 34, 'B': 13, 'C': 15, 'D': 15, 'E': 13, 'F': 15, 'G': 15, 'H': 15, 'I': 20})
    helper(ws, 2, 'N', f'={i1 - 1}+MAX(1,MAX(L{i1}:L{i9}))', INT)
    ws.column_dimensions['N'].hidden = True
    ws.freeze_panes = 'B5'
    landscape(ws)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$I$1:$I${i9},'{t}'!$N$2)"


# ===================================================================================== 使用说明
def build_sm(ws, r):
    title(ws, f'{CO} · 使用说明（录入本＋报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide84.GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(16, 16 * (1 + len(line) // 70))
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（账户）', JC, ACCc['tip'], ACC0, ACC1), ('基础资料（费用项目）', JC, ITc['tip'], IT0, IT1),
              ('客户', KH, PTc['tip'], R0, PT1), ('供应商', GY, PTc['tip'], R0, PT1), ('销售明细', XS, XSc['tip'], R0, XS1),
              ('采购明细', CG, CGc['tip'], R0, CG1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1), ('销项发票', XX, FPc['tip'], R0, FP1),
              ('进项发票', JX, FPc['tip'], R0, FP1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页"', 'H', height=30)
    note(ws, '黄格改起止日期（空着＝今年 1 月 1 日到最后一笔），应收应付汇总、发票汇总、资金汇总、对账单都跟着变。'
             '天天记的在录入本：销售明细、采购明细、资金台帐（收付款）；发票从电子税务局导出整张贴进录入本的销项发票、进项发票。'
             '两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」（「启用内容」）。点表名可以跳过去。', 'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(N({r.cell(JC, HELPc, 6)})>0,IF(ISNUMBER({r.setting("open")}),'
                       f'"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）","✘ 录入本基础资料的开账日期没填"),{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '起始日期（空＝今年 1 月 1 日）').font = F_TOTAL
    plain(ws, 4, 'C', '截止日期（空＝最后一笔）').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="期间："&期间').font = F_SECTION
    widths(ws, {'A': 30, 'B': 16, 'C': 24, 'D': 16, 'E': 3, 'F': 30, 'G': 16, 'H': 10})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 本期（起始日～截止日）')
    heads(ws, rr + 1, 'A', ['项目', '金额'])
    tot = ROWS['zb_acc'][1]
    left = [('销售（销售明细）', '=SUM(khd_tr)'), ('收客户款（资金台帐）', '=SUM(khd_cash)'), ('采购（采购明细）', '=SUM(gyd_tr)'),
            ('付供应商款（资金台帐）', '=SUM(gyd_cash)'), ('资金收入（不含内部转账）', f"='{ZB}'!D{tot}"),
            ('资金支出（不含内部转账）', f"='{ZB}'!E{tot}"), ('需要开票的销售', '=SUM(khd_need)'),
            ('开出的销项发票（价税合计）', f'=SUMIFS({r.xx("total")},{r.xx("use")},1,{r.xx("date_u")},">="&起日,{r.xx("date_u")},"<="&止日)'),
            ('需要收票的采购', '=SUM(gyd_need)'),
            ('收到的进项发票（价税合计）', f'=SUMIFS({r.jx("total")},{r.jx("use")},1,{r.jx("date_u")},">="&起日,{r.jx("date_u")},"<="&止日)')]
    for i, (label, f) in enumerate(left):
        plain(ws, rr + 2 + i, 'A', label)
        plain(ws, rr + 2 + i, 'B', f, MONEY)
    section(ws, rr, '② 截止日的余额', 'F')
    heads(ws, rr + 1, 'F', ['项目', '金额'])
    right = [('客户欠我们（应收）', '=SUMIF(khd_bal1,">0")', YS), ('客户预付（预收）', '=-SUMIF(khd_bal1,"<0")', YS),
             ('我们欠供应商（应付）', '=SUMIF(gyd_bal1,">0")', YF), ('我们预付供应商', '=-SUMIF(gyd_bal1,"<0")', YF),
             ('资金余额（所有账户）', f"='{ZB}'!H{tot}", ZB), ('销项还没开票', '=SUM(khd_inv1)', XFH), ('进项还没收到票', '=SUM(gyd_inv1)', JFH)]
    for i, (label, f, sh) in enumerate(right):
        c_ = plain(ws, rr + 2 + i, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'G', f, MONEY)
    ROWS['home_left'] = rr + 2
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(left), len(right)) + 1
    # ③ problems
    section(ws, rr, '③ 要处理的问题（录入表里红字提示的行数；橙色「注意」看一下就行）')
    heads(ws, rr + 1, 'A', ['录入表', '红字行数', '橙色注意'])
    ROWS['home_tips'] = rr + 2
    for i, (label, sh, cl, r0, r1) in enumerate(ENTRY_TIPS):
        x = rr + 2 + i
        rng = r.c(sh, cl, r0, r1)
        c_ = plain(ws, x, 'A', f'=HYPERLINK("[{ENTRY_FILE}]\'{sh}\'!A1","{label}")' if r.ext else label)
        if r.ext:
            c_.font = F_LINK
        plain(ws, x, 'B', f'=SUMPRODUCT((LEN({rng})>0)*(LEFT({rng},2)<>"注意")*(LEFT({rng},1)<>"（"))', INT)
        plain(ws, x, 'C', f'=SUMPRODUCT((LEFT({rng},2)="注意")*1)', INT)
        cf_bad(ws, f'B{x}', f'B{x}>0')
        cf_remind(ws, f'C{x}', f'C{x}>0')
    # ④ accounts
    section(ws, rr, '④ 资金账户（截止日余额）', 'F')
    heads(ws, rr + 1, 'F', ['账户', '余额', '类型'])
    a0 = ROWS['zb_acc'][0]
    ROWS['home_acc'] = rr + 2
    for j in range(N_ACC):
        x = rr + 2 + j
        plain(ws, x, 'F', f"='{ZB}'!A{a0 + j}&\"\"").border = Border()
        plain(ws, x, 'G', f"=IF(F{x}=\"\",\"\",'{ZB}'!H{a0 + j})", MONEY).border = Border()
        plain(ws, x, 'H', f"=IF(F{x}=\"\",\"\",'{ZB}'!B{a0 + j})").border = Border()
    lined(ws, f'F{rr + 2}:H{rr + 1 + N_ACC}', f'$F{rr + 2}<>""')
    x = rr + 2 + len(ENTRY_TIPS) + 1
    # ⑤ contents
    section(ws, x, '⑤ 报表目录（点名字跳过去）')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, x + 1 + i // 3, 'ABC'[i % 3], f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    end = max(x + 1 + (len(VISIBLE) - 2) // 3, rr + 1 + N_ACC)
    ws.print_area = f'A1:H{end}'
    landscape(ws)
