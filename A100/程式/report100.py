"""Build A100-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 dates
(起始日期 B4, 截止日期 D4): flows are 起始～截止, balances, overdue, 质保金 and 发票 are as of 截止."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border
from openpyxl.workbook.defined_name import DefinedName
from rbase100 import *
from calc100 import esc, mod_name
import ledger100
import guide100

TABS = {HOME: TAB_NAVY, PLS: TAB_NAVY, BSS: TAB_NAVY, XMS: TAB_NAVY, XDS: TAB_NAVY, YS: TAB_GREEN, YF: TAB_GREEN, HT: TAB_GREEN,
        DZS: TAB_GREEN, ZBJ: TAB_ORANGE, FPG: TAB_PURPLE, FPH: TAB_PURPLE, WBG: TAB_ORANGE, WFS: TAB_ORANGE, TCS: TAB_ORANGE,
        MK: TAB_BLUE, ZB: TAB_BLUE, RJS: TAB_BLUE, CDS: TAB_BLUE, WLS: TAB_BLUE, SM: TAB_GRAY}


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
    import ledger100b
    import report100b as rb
    home_names(s[HOME], r)
    ledger100.build_hd(s[HD], r)
    ledger100.build_pd(s[KD], r, 'kh')
    ledger100.build_pd(s[GD], r, 'gy')
    ledger100.build_fd(s[FD], r)
    ledger100.build_td(s[TD], r)
    ledger100b.build_ld(s[LD], r)
    ledger100b.build_pl_base(s[PD], r)
    ledger100b.build_xd(s[XD], r)
    rb.build_pl(s[PLS], r)
    rb.build_bs(s[BSS], r)
    rb.build_xm(s[XMS], r)
    rb.build_xdt(s[XDS], r)
    build_party(s[YS], r, 'kh')
    build_party(s[YF], r, 'gy')
    build_ht(s[HT], r)
    rb.build_dz(s[DZS], r)
    build_zbj(s[ZBJ], r)
    build_fpg(s[FPG], r)
    build_fph(s[FPH], r)
    build_wbg(s[WBG], r)
    rb.build_wf(s[WFS], r)
    rb.build_tc(s[TCS], r)
    build_mk(s[MK], r)
    build_zb(s[ZB], r)
    rb.build_rj(s[RJS], r)
    rb.build_cd(s[CDS], r)
    rb.build_wl(s[WLS], r)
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


def landscape(ws):
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


def period_line(ws, row, last):
    ws.merge_cells(f'A{row}:{last}{row}')
    plain(ws, row, 'A', '="期间："&期间&"（在【首页】改起止日期；余额、逾期、质保金、发票都算到截止日期）"').font = F_SECTION
    ws[f'A{row}'].border = Border()


def listing(ws, r_head, n, kname, cols, hid, height=36, skip=0):
    """a list under header row r_head (skip = rows left free between the header and the list, e.g. a totals row): row x shows the
    x-th item (MATCH(x, running count)); cols = (letter, header, width, fmt, fn(i) -> formula body of item i); returns the last row"""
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


def print_rows(ws, hc, top, kname, last_col, last_row):
    """print down to the last listed row: hc2 = the row number"""
    helper(ws, 2, hc, f'={top}+MAX(1,MAX({kname}))', INT)
    ws.column_dimensions[hc].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${last_row},'{t}'!${hc}$2)"


# ===================================================================================== 应收账款 / 应付账款
def build_party(ws, r, kind):
    kh = kind == 'kh'
    who, p = ('客户', 'khd') if kh else ('供应商', 'gyd')
    v, od = ('收', '逾期') if kh else ('付', '到期没付')
    I = lambda key: (lambda i, x: f'INDEX({p}_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', who, 16, None, I('name')),
            ('C', f'期初应{v}', 13, MONEY, I('bal0')), ('D', f'本期应{v}\n（合同节点{"、维保费" if kh else ""}、{"收费单" if kh else "配件单"}、检验费、调整）', 15, MONEY, I('bill')),
            ('E', f'本期{v}款', 13, MONEY, I('cash')), ('F', f'期末应{v}\n（负数＝预{v}）', 14, MONEY, I('bal1')),
            ('G', '还没到期', 13, MONEY, I('nd')), ('H', f'{od}\n3 个月内', 12, MONEY, lambda i, x: f'INDEX({p}_u0,{i})-INDEX({p}_u3,{i})'),
            ('I', f'{od}\n3～6 个月', 12, MONEY, lambda i, x: f'INDEX({p}_u3,{i})-INDEX({p}_u6,{i})'),
            ('J', f'{od}\n6～12 个月', 12, MONEY, lambda i, x: f'INDEX({p}_u6,{i})-INDEX({p}_u12,{i})'),
            ('K', f'{od}\n1 年以上', 12, MONEY, I('u12')), ('L', f'质保金未{v}\n（还没到期的也算）', 13, MONEY, I('hret')),
            ('M', f'最近一次{v}款', 13, DATE, lambda i, x: nz_date(f'INDEX({p}_last_cash,{i})')), ('N', '联系人', 10, None, I('contact'))]
    last_col = 'N'
    title(ws, f'{"应收" if kh else "应付"}账款（按{who}；期间、截止日期在【首页】改）', last_col)
    note(ws, (f'每个有往来的{who}一行。期初＝起始日以前{"欠我们" if kh else "我们欠他"}的（含【{who}】表的期初），本期应{v}＝这段期间到了节点的'
              f'合同款{"、维保费" if kh else ""}、{"收费单" if kh else "配件单"}、检验检测费和调整，本期{v}款＝【资金台帐】{"收客户款" if kh else "付供应商款"}，'
              f'期末＝期初＋本期应{v}－本期{v}款。{od}按账期算（每份合同、每张单的账期），这家所有的{v}款先冲最早到期的；'
              f'还没到期的质保金不算在应{v}里，单独列在「质保金未{v}」。每份合同的明细看【合同执行】。'), last_col, height=48)
    period_line(ws, 3, last_col)
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', f'="共 "&MAX({p}_k)&" 个{who}；期末{"客户欠我们" if kh else "我们欠供应商"} "&{money_text(f"SUMIF({p}_bal1,{chr(34)}>0{chr(34)})")}'
                      f'&"，其中{od} "&{money_text(f"SUM({p}_u0)")}&"，{od} 3 个月以上 "&{money_text(f"SUM({p}_u3)")}').font = F_PLAIN
    ws['A4'].border = Border()
    n = N_KH if kh else N_GY
    last = listing(ws, 5, n, f'{p}_k', cols, 'P', height=60, skip=1)       # header row 5, 合计 row 6, the list from row 7
    sums = {'C': 'bal0', 'D': 'bill', 'E': 'cash', 'F': 'bal1', 'G': 'nd', 'K': 'u12', 'L': 'hret'}
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for colx, key in sums.items():
        total(ws, 6, colx, f'=SUM({p}_{key})', MONEY)
    total(ws, 6, 'H', f'=SUM({p}_u0)-SUM({p}_u3)', MONEY)
    total(ws, 6, 'I', f'=SUM({p}_u3)-SUM({p}_u6)', MONEY)
    total(ws, 6, 'J', f'=SUM({p}_u6)-SUM({p}_u12)', MONEY)
    total(ws, 6, 'M')
    total(ws, 6, 'N')
    cf_remind(ws, f'H7:K{last}', 'N(H7)>0.005')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'Q', 6, f'{p}_k', last_col, last)
    ROWS[f'party_{kind}'] = dict(list0=7, cols={'name': 'B', 'bal0': 'C', 'bill': 'D', 'cash': 'E', 'bal1': 'F', 'nd': 'G', 'b03': 'H',
                                               'b36': 'I', 'b612': 'J', 'u12': 'K', 'hret': 'L', 'last_cash': 'M', 'contact': 'N'})


# ===================================================================================== 合同执行
def build_ht(ws, r):
    H = lambda key: (lambda i, x: f'INDEX(hd_{key},{i})')
    side_txt = lambda a, b: (lambda i, x: f'IF(INDEX(hd_side,{i})=1,"{a}","{b}")')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)),
            ('B', '类型', 8, None, lambda i, x: f'CHOOSE(INDEX(hd_typ,{i}),"销售安装","维保","采购")'),
            ('C', '合同号', 14, None, H('no')), ('D', '客户／供应商', 14, None, H('party')), ('E', '业务模块', 8, None, H('mod')),
            ('F', '公司', 8, None, H('co')), ('G', '签订日期', 12, DATE, lambda i, x: nz_date(f'INDEX(hd_sdate,{i})')),
            ('H', '合同额\n（结算额）', 13, MONEY, H('total')),
            ('I', '本期应收／应付', 13, MONEY, lambda i, x: f'INDEX(hd_b1,{i})-INDEX(hd_b0,{i})'),
            ('J', '应收／应付\n（到截止日）', 13, MONEY, H('b1')), ('K', '已收／已付', 13, MONEY, H('r1')),
            ('L', '未收／未付\n（负数＝预收付）', 13, MONEY, H('bal1')), ('M', '其中逾期／\n到期没付', 12, MONEY, H('od')),
            ('N', '已开票／\n已收票', 13, MONEY, H('inv1')),
            ('O', '未开票／\n未收票', 12, MONEY, lambda i, x: f'IF(INDEX(hd_need,{i})=0,"不要票",INDEX(hd_uninv,{i}))'),
            ('P', '质保金\n未收／未付', 12, MONEY, lambda i, x: f'IF(INDEX(hd_ret,{i})=0,"",INDEX(hd_retl,{i}))'),
            ('Q', '合同还没收／付\n（含没到节点的）', 14, MONEY, H('left')), ('R', '状态', 15, None, H('state'))]
    last_col = 'R'
    title(ws, '合同执行（销售安装、维保、采购合同，截止日期在【首页】改）', last_col)
    note(ws, '每份有往来或还在执行的合同一行：销售安装、维保合同是应收（我们收），采购合同是应付（我们付）。应收／应付＝到了节点的钱（销售安装、采购：签订、'
             '排产、到货、验收、质保到期；维保：到了收费日的期；挂在合同上的收费单、配件单、调整也算），已收／已付＝资金台帐关联单号填了这个合同号的，'
             '已开票＝发票填了对应这个合同号的。不要票的合同显示「不要票」。没填合同号的收付款、发票只算在单位的总账（【应收账款】【应付账款】）。'
             '标题行可以筛选（按类型、单位、状态）。', last_col, height=48)
    period_line(ws, 3, last_col)
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', '="销售安装合同 "&COUNTIFS(hd_typ,1,hd_act_c,1)&" 份、维保合同 "&COUNTIFS(hd_typ,2,hd_act_c,1)&" 份、采购合同 "'
                      '&COUNTIFS(hd_typ,3,hd_act_c,1)&" 份"').font = F_PLAIN
    ws['A4'].border = Border()
    last = listing(ws, 5, N_HD, 'hd_k_c', cols, 'T', height=44)
    cf_remind(ws, f'M6:M{last}', 'N(M6)>0.005')
    ws.freeze_panes = 'D6'
    ws.auto_filter.ref = f'A5:{last_col}{last}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'U', 5, 'hd_k_c', last_col, last)
    ROWS['ht'] = dict(list0=6, last=last)


# ===================================================================================== 质保金跟踪
def build_zbj(ws, r):
    last_col = 'J'
    title(ws, '质保金跟踪（销售安装合同要收的、采购合同要付的；截止日期在【首页】改）', last_col)
    note(ws, '质保金＝合同的最后一笔（结算金额×质保金%），验收日期＋质保期＝质保到期日，到期以前不算应收应付。合同的收付款先冲前面的节点，'
             '最后才冲质保金：已收（付）超过其他节点的部分就是质保金收（付）了的。只列还没收（付）清的。', last_col, height=36)
    period_line(ws, 3, last_col)
    sec = []
    top = 5
    for side, kname, label, verb in ((1, 'hd_k_r1', '① 要收的质保金（销售安装合同）', '收'), (2, 'hd_k_r2', '② 要付的质保金（采购合同）', '付')):
        section(ws, top, label)
        ws.merge_cells(f'A{top + 1}:{last_col}{top + 1}')
        plain(ws, top + 1, 'A', f'="共 "&MAX({kname})&" 份，没{verb}的 "&{money_text(f"SUMIFS(hd_retl,hd_act_r{side},1)")}&"，其中已经到期 "'
                                f'&{money_text(f"SUMIFS(hd_retl,hd_act_r{side},1,hd_d5,{chr(34)}<={chr(34)}&止日,hd_d5,{chr(34)}>0{chr(34)})")}').font = F_PLAIN
        ws[f'A{top + 1}'].border = Border()
        H = lambda key: (lambda i, x: f'INDEX(hd_{key},{i})')
        cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '合同号', 14, None, H('no')),
                ('C', '客户' if side == 1 else '供应商', 16, None, H('party')),
                ('D', '验收日期', 12, DATE, lambda i, x: nz_date(f'INDEX(hd_d4,{i})')),
                ('E', '质保到期日', 12, DATE, lambda i, x: nz_date(f'INDEX(hd_d5,{i})')),
                ('F', '质保金', 13, MONEY, H('ret')), ('G', f'已{verb}', 13, MONEY, H('retr')), ('H', f'没{verb}', 13, MONEY, H('retl')),
                ('I', '状态', 11, None, H('rstat')), ('J', '过了几天', 9, INT, H('rdays'))]
        n = N_XA if side == 1 else N_CA
        last = listing(ws, top + 2, n, kname, cols, 'L' if side == 1 else 'M')
        cf_remind(ws, f'I{top + 3}:I{last}', f'LEFT(I{top + 3},2)="到期"')
        sec.append(dict(top=top, list0=top + 3, last=last))
        top = last + 2
    ROWS['zbj'] = sec
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'N', f'={sec[1]["list0"] - 1}+MAX(1,MAX(hd_k_r2))', INT)
    ws.column_dimensions['N'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$J$1:$J${sec[1]['last']},'{t}'!$N$2)"


# ===================================================================================== 发票跟踪
def build_fpg(ws, r):
    last_col = 'K'
    title(ws, '发票跟踪（只列要发票的合同；截止日期在【首页】改）', last_col)
    note(ws, '要发票的合同（合同表「要发票」空着按客户、供应商的设置）一份一行：应开票＝到了节点的钱（跟应收、应付一样），已开票＝发票「对应合同／单号」'
             '填了这个合同号的，未开票＝应开票－已开票（负数＝先开了）。不要发票的合同不列。收费单、配件单和没填合同号的发票按单位算，'
             '看【发票汇总】③④。', last_col, height=36)
    period_line(ws, 3, last_col)
    sec = []
    top = 5
    for side, kname, label, verb in ((1, 'hd_k_i1', '① 销项：要开给客户的（销售安装、维保合同）', '开'), (2, 'hd_k_i2', '② 进项：要供应商开来的（采购合同）', '收')):
        section(ws, top, label)
        ws.merge_cells(f'A{top + 1}:{last_col}{top + 1}')
        plain(ws, top + 1, 'A', f'="共 "&MAX({kname})&" 份，还没{verb}票 "&{money_text(f"SUMIFS(hd_uninv,hd_act_i{side},1,hd_uninv,{chr(34)}>0{chr(34)})")}'
                                f'&"，先{verb}了的 "&{money_text(f"-SUMIFS(hd_uninv,hd_act_i{side},1,hd_uninv,{chr(34)}<0{chr(34)})")}').font = F_PLAIN
        ws[f'A{top + 1}'].border = Border()
        H = lambda key: (lambda i, x: f'INDEX(hd_{key},{i})')
        cols = [('A', '序号', 5, INT, lambda i, x: str(x)),
                ('B', '类型', 8, None, lambda i, x: f'CHOOSE(INDEX(hd_typ,{i}),"销售安装","维保","采购")'),
                ('C', '合同号', 14, None, H('no')), ('D', '客户' if side == 1 else '供应商', 16, None, H('party')),
                ('E', '开票公司' if side == 1 else '我方公司', 9, None, H('co')),
                ('F', '税率', 7, '0%', lambda i, x: f'INDEX(hd_rate,{i})'),
                ('G', f'应{verb}票\n（到截止日）', 13, MONEY, H('nb1')), ('H', f'已{verb}票', 13, MONEY, H('inv1')),
                ('I', f'未{verb}票', 13, MONEY, H('uninv')), ('J', '其中本期应' + verb, 13, MONEY, lambda i, x: f'INDEX(hd_nb1,{i})-INDEX(hd_nb0,{i})'),
                ('K', f'本期已{verb}', 13, MONEY, lambda i, x: f'INDEX(hd_inv1,{i})-INDEX(hd_inv0,{i})')]
        n = N_XA + N_WB if side == 1 else N_CA
        last = listing(ws, top + 2, n, kname, cols, 'M' if side == 1 else 'N')
        cf_remind(ws, f'I{top + 3}:I{last}', f'N(I{top + 3})>0.005')
        cf_bad(ws, f'I{top + 3}:I{last}', f'N(I{top + 3})<-0.005')
        sec.append(dict(top=top, list0=top + 3, last=last))
        top = last + 2
    ROWS['fpg'] = sec
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'O', f'={sec[1]["list0"] - 1}+MAX(1,MAX(hd_k_i2))', INT)
    ws.column_dimensions['O'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$K$1:$K${sec[1]['last']},'{t}'!$O$2)"


# ===================================================================================== 发票汇总
def build_fph(ws, r):
    last_col = 'K'
    title(ws, '发票汇总（三家公司开出、收到的发票；期间在【首页】改）', last_col)
    note(ws, '把电子税务局导出的发票整张贴到录入本【销项发票】【进项发票】，这里自动汇总。① 本期按开票公司、税率：张数、金额、税额、价税合计（作废的不算，'
             '红字发票照算）；税率按发票上的税率（基础信息格式没有税率就按税额÷金额）。② 截止日期那一年每个月。③④ 按客户、供应商（只列要发票的、'
             '或者开了票的）：未开票＝期初未开票＋到了节点要开票的合同款、收费单、调整－已开的发票。', last_col, height=48)
    period_line(ws, 3, last_col)
    x = r.xx
    j = r.jx
    nx, uc = f'COUNTIFS({x("first")},1,{x("co_i")},0,{per(x("date_u"))})', f'COUNTIFS({x("use")},1,{x("party_i")},0,{per(x("date_u"))})'
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', f'=IF({nx}+{uc}+COUNTIFS({j("use")},1,{j("co_i")},0,{per(j("date_u"))})+COUNTIFS({j("use")},1,{j("party_i")},0,'
                      f'{per(j("date_u"))})=0,"✔ 本期的发票都认出了单位和公司","✘ 有发票没认出我们的公司或对方单位：到录入本发票表看红字，手选「对应单位」「开票公司」")')
    ws['A4'].border = Border()
    cf_bad(ws, 'A4', 'LEFT($A$4,1)="✘"')
    # ① company × rate
    section(ws, 6, '① 本期按开票公司、税率')
    F = lambda key: (lambda i, xx: f'INDEX(fd_{key},{i})')
    cols = [('A', '开票公司', 12, None, F('co')), ('B', '税率', 7, None, F('rl')), ('C', '销项张数', 8, INT, F('xn')),
            ('D', '销项金额', 13, MONEY, F('xa')), ('E', '销项税额', 12, MONEY, F('xt')), ('F', '销项价税合计', 14, MONEY, F('xs')),
            ('G', '进项张数', 8, INT, F('jn')), ('H', '进项金额', 13, MONEY, F('ja')), ('I', '进项税额', 12, MONEY, F('jt')),
            ('J', '进项价税合计', 14, MONEY, F('js')), ('K', '销项税额－进项税额', 14, MONEY, lambda i, xx: f'INDEX(fd_xt,{i})-INDEX(fd_jt,{i})')]
    n = ROWS['fd_n']
    last1 = listing(ws, 7, n, 'fd_k', cols, 'M')
    tr_ = last1 + 1
    total(ws, tr_, 'A', '合计')
    total(ws, tr_, 'B')
    for colx, key in (('C', 'xn'), ('D', 'xa'), ('E', 'xt'), ('F', 'xs'), ('G', 'jn'), ('H', 'ja'), ('I', 'jt'), ('J', 'js')):
        total(ws, tr_, colx, f'=SUM(fd_{key})', INT if key in ('xn', 'jn') else MONEY)
    total(ws, tr_, 'K', f'=SUM(fd_xt)-SUM(fd_jt)', MONEY)
    # ② by month
    m_sec = tr_ + 2
    section(ws, m_sec, '="② 按月（截止日期那一年："&YEAR(止日)&" 年）"')
    heads(ws, m_sec + 1, 'A', ['月份', '销项价税合计', '销项税额', '进项价税合计', '进项税额', '销项税额－进项税额', '销项张数', '进项张数'], height=30)
    m0 = m_sec + 2
    for m in range(1, 13):
        rr = m0 + m - 1
        helper(ws, rr, 'W', f'=DATE(YEAR(止日),{m},1)', DATE)
        helper(ws, rr, 'X', f'=DATE(YEAR(止日),{m + 1},1)-1', DATE)
        inm = lambda rng_: f'{rng_},">="&$W{rr},{rng_},"<="&$X{rr}'
        plain(ws, rr, 'A', f'=YEAR(止日)&"年{m}月"')
        plain(ws, rr, 'B', f'=SUMIFS({x("total")},{x("use")},1,{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'C', f'=SUMIFS({x("tax")},{x("use")},1,{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({j("total")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({j("tax")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'F', f'=ROUND(C{rr}-E{rr},2)', MONEY)
        plain(ws, rr, 'G', f'=COUNTIFS({x("first")},1,{inm(x("date_u"))})', INT)
        plain(ws, rr, 'H', f'=COUNTIFS({j("first")},1,{inm(j("date_u"))})', INT)
    mt = m0 + 12
    total(ws, mt, 'A', '全年')
    for cc in 'BCDEFGH':
        total(ws, mt, cc, f'=SUM({cc}{m0}:{cc}{mt - 1})', INT if cc in 'GH' else MONEY)
    ws.column_dimensions['W'].hidden = True
    ws.column_dimensions['X'].hidden = True
    # ③ ④ by party
    sec = []
    top = mt + 2
    for kind, label, verb in (('kh', '③ 按客户（要开票的、或者开了票的）', '开'), ('gy', '④ 按供应商（要收票的、或者收了票的）', '收')):
        p = 'khd' if kind == 'kh' else 'gyd'
        section(ws, top, label)
        P = lambda key: (lambda i, xx: f'INDEX({p}_{key},{i})')
        cols = [('A', '序号', None, INT, lambda i, xx: str(xx)), ('B', '客户' if kind == 'kh' else '供应商', 16, None, P('name')),
                ('C', f'期初未{verb}票', 13, MONEY, P('ninv0')), ('D', f'本期应{verb}票', 13, MONEY, P('needp')),
                ('E', f'本期已{verb}票', 13, MONEY, P('invd')), ('F', f'期末未{verb}票', 13, MONEY, P('ninv1')),
                ('G', '状态', 16, None, lambda i, xx: (f'IF(ABS(INDEX({p}_ninv1,{i}))<0.005,"已{verb}齐",IF(INDEX({p}_ninv1,{i})>0,"还要{verb} "&'
                                                         f'{money_text(f"INDEX({p}_ninv1,{i})")},"多{verb}了 "&{money_text(f"-INDEX({p}_ninv1,{i})")}))'))]
        n = N_KH if kind == 'kh' else N_GY
        last = listing(ws, top + 1, n, f'{p}_k_i', cols, 'N' if kind == 'kh' else 'O')
        cf_remind(ws, f'G{top + 2}:G{last}', f'LEFT(G{top + 2},2)="还要"')
        cf_bad(ws, f'G{top + 2}:G{last}', f'LEFT(G{top + 2},1)="多"')
        sec.append(dict(top=top, list0=top + 2, last=last))
        top = last + 2
    ROWS['fph'] = dict(list1=8, tot=tr_, m0=m0, mt=mt, sec=sec)
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'P', f'={sec[1]["list0"] - 1}+MAX(1,MAX(gyd_k_i))', INT)
    ws.column_dimensions['P'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$K$1:$K${sec[1]['last']},'{t}'!$P$2)"


# ===================================================================================== 维保管理
def build_wbg(ws, r):
    last_col = 'I'
    title(ws, '维保管理（截止日期在【首页】改）', last_col)
    note(ws, '① 截止日期那天的维保情况。② 截止日期那个月要收费的维保合同（这个月到了收费日的期）：发票、催款照这张表做。③ 快到期（提醒天数以内）'
             '和刚到期的合同：要续签的，新合同另登一行，电梯台账改挂新合同。④ 年检快到、已经过期的电梯（停保的不列）。', last_col, height=36)
    period_line(ws, 3, last_col)
    section(ws, 5, '① 截止日期那天')
    ws.merge_cells('A6:E6')
    heads(ws, 6, 'A', ['项目'], height=24)
    heads(ws, 6, 'F', ['数'], height=24)
    wbrow = lambda: f'hd_typ,2,hd_ok,1'
    items = [('执行中的维保合同（份）', f'=COUNTIFS({wbrow()},hd_S,"<="&止日,hd_E,">="&止日)', INT),
             ('这些合同的电梯台数（合同上填的）', f'=SUMIFS(hd_units,{wbrow()},hd_S,"<="&止日,hd_E,">="&止日)', INT),
             ('电梯台账里在保的（台）', '=SUM(td_inb)', INT),
             ('这个月要收的维保费', '=SUMIFS(hd_billm,hd_typ,2)', MONEY),
             ('维保应收（到截止日还没收的）', '=SUMIFS(hd_bal1,hd_typ,2,hd_bal1,">0")', MONEY),
             ('其中逾期', '=SUMIFS(hd_od,hd_typ,2)', MONEY),
             ('="快到期、刚到期的合同（"&提醒天&" 天内）"', '=MAX(hd_k_e)', INT),
             ('="年检快到、过期的电梯（"&提醒天&" 天内）"', '=MAX(td_k)', INT)]
    for k, (lab, f, fm) in enumerate(items):
        ws.merge_cells(f'A{7 + k}:E{7 + k}')
        plain(ws, 7 + k, 'A', lab)
        plain(ws, 7 + k, 'F', f, fm)
    ROWS['wbg_top'] = 7
    H = lambda key: (lambda i, x: f'INDEX(hd_{key},{i})')
    top = 7 + len(items) + 1
    sec = {}
    section(ws, top, '="② "&YEAR(止日)&"年"&MONTH(止日)&"月要收的维保费"')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '合同号', 14, None, H('no')), ('C', '客户', 16, None, H('party')),
            ('D', '项目名称／地址', 22, None, H('proj')), ('E', '台数', 6, INT, H('units')), ('F', '这个月应收', 13, MONEY, H('billm')),
            ('G', '要发票', 7, None, lambda i, x: f'IF(INDEX(hd_need,{i})=1,"要","不要")'), ('H', '到截止日未收', 13, MONEY, H('bal1')),
            ('I', '下次收费日', 12, DATE, lambda i, x: nz_date(f'INDEX(hd_nextd,{i})'))]
    last = listing(ws, top + 1, N_WB, 'hd_k_b', cols, 'K')
    sec['bill'] = dict(top=top, list0=top + 2, last=last)
    top = last + 2
    section(ws, top, '③ 快到期、刚到期的维保合同')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '合同号', 14, None, H('no')), ('C', '客户', 16, None, H('party')),
            ('D', '项目名称／地址', 22, None, H('proj')), ('E', '台数', 6, INT, H('units')),
            ('F', '终止日期', 12, DATE, lambda i, x: nz_date(f'INDEX(hd_E,{i})')), ('G', '还有几天', 8, INT, H('days')),
            ('H', '状态', 13, None, H('state')), ('I', '到截止日未收', 13, MONEY, H('bal1'))]
    last = listing(ws, top + 1, N_WB, 'hd_k_e', cols, 'L')
    sec['exp'] = dict(top=top, list0=top + 2, last=last)
    top = last + 2
    section(ws, top, '④ 年检快到、已经过期的电梯')
    T = lambda key: (lambda i, x: f'INDEX(td_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '出厂编号', 14, None, T('no')), ('C', '使用单位', 16, None, T('user')),
            ('D', '所属辖区', 22, None, T('area')), ('E', '维保人', 6, None, T('wr')),
            ('F', '下次年检', 12, DATE, lambda i, x: nz_date(f'INDEX(td_insp,{i})')), ('G', '还有几天', 8, INT, T('days')),
            ('H', '状态', 13, None, lambda i, x: f'IF(INDEX(td_days,{i})<0,"已经过期","快到了")'),
            ('I', '维保合同号', 13, None, T('con'))]
    last = listing(ws, top + 1, N_DT, 'td_k', cols, 'M')
    cf_bad(ws, f'H{top + 2}:H{last}', f'H{top + 2}="已经过期"')
    sec['insp'] = dict(top=top, list0=top + 2, last=last)
    ROWS['wbg'] = sec
    ws.column_dimensions['E'].width = 10
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'N', f'={sec["insp"]["list0"] - 1}+MAX(1,MAX(td_k))', INT)
    ws.column_dimensions['N'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$I$1:$I${sec['insp']['last']},'{t}'!$N$2)"


# ===================================================================================== 业务模块汇总
MOD_ROWS = ['销售安装', '维修保养', '配件', '公共', '没分模块']


def build_mk(ws, r):
    last_col = 'I'
    title(ws, '业务模块汇总（销售安装、维修保养、配件；期间在【首页】改）', last_col)
    note(ws, '① 本期每个模块：新签的销售合同额（销售安装合同的合同金额、维保合同的合同总额，按签订日期）、本期应收（到了节点的合同款、维保费、'
             '收费单、调整）、本期收客户款、本期应付（采购合同节点、配件单、调整）、本期付供应商款、本期费用（资金台帐费用类，按业务模块）、其他收入，'
             '最后一栏是现金：收款＋其他收入－付款－费用。收付款的模块按资金台帐那一行的业务模块（按合同自动带）。② 截止日期那一年每个月的现金。'
             '这不是利润表（应收应付、付货款都按发生算，没分摊费用）：利润看【利润表】【项目损益】。', last_col, height=48)
    period_line(ws, 3, last_col)
    section(ws, 5, '① 本期')
    heads(ws, 6, 'A', ['业务模块', '新签销售合同额', '本期应收', '本期收客户款', '本期应付', '本期付供应商款', '本期费用', '本期其他收入',
                       '现金净额\n（收－付－费用＋其他收入）'], height=36)
    z = r.zj
    for k, name in enumerate(MOD_ROWS):
        rr = 7 + k
        m = (k + 1) if k < 4 else 0
        plain(ws, rr, 'A', name)
        hd_sum = lambda col_, side: f'SUMIFS(hd_{col_},hd_side,{side},hd_mod_i,{m},hd_ok,1)'
        new = (f'SUMIFS(hd_total,hd_side,1,hd_mod_i,{m},hd_ok,1,hd_sdate,">="&起日,hd_sdate,"<="&止日)')
        sf_alone = (f'SUMIFS({r.sf("amt_u")},{r.sf("ok")},1,{r.sf("lt")},0,{r.sf("mod_i")},{m},{per(r.sf("date_u"))})')
        pj_alone = (f'SUMIFS({r.pj("amt_u")},{r.pj("ok")},1,{r.pj("lt")},0,{r.pj("mod_i")},{m},{per(r.pj("date_u"))})')
        tz = lambda side: (f'SUMIFS({r.tz("amt_u")},{r.tz("ok")},1,{r.tz("sd")},{side},{r.tz("ink")},0,{r.tz("mod_i")},{m},'
                           f'{per(r.tz("date_u"))})')
        plain(ws, rr, 'B', f'={new}', MONEY)
        plain(ws, rr, 'C', f'=ROUND({hd_sum("b1", 1)}-{hd_sum("b0", 1)}+{sf_alone}+{tz(1)},2)', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({z("recv")},{z("mod_i")},{m},{per(z("date_u"))})', MONEY)
        plain(ws, rr, 'E', f'=ROUND({hd_sum("b1", 2)}-{hd_sum("b0", 2)}+{pj_alone}+{tz(2)},2)', MONEY)
        plain(ws, rr, 'F', f'=SUMIFS({z("paid")},{z("mod_i")},{m},{per(z("date_u"))})', MONEY)
        plain(ws, rr, 'G', f'=SUMIFS({z("exp")},{z("mod_i")},{m},{per(z("date_u"))})', MONEY)
        plain(ws, rr, 'H', f'=SUMIFS({z("net")},{z("ct")},4,{z("mod_i")},{m},{per(z("date_u"))})', MONEY)
        plain(ws, rr, 'I', f'=ROUND(D{rr}+H{rr}-F{rr}-G{rr},2)', MONEY)
    tr_ = 7 + len(MOD_ROWS)
    total(ws, tr_, 'A', '合计')
    for cc in 'BCDEFGHI':
        total(ws, tr_, cc, f'=SUM({cc}7:{cc}{tr_ - 1})', MONEY)
    ROWS['mk'] = dict(r0=7, tot=tr_)
    # ② by month (cash)
    m_sec = tr_ + 2
    section(ws, m_sec, '="② 按月现金（截止日期那一年："&YEAR(止日)&" 年）"')
    heads(ws, m_sec + 1, 'A', ['月份', '收客户款', '付供应商款', '费用', '其他收入', '现金净额'] + MOD_ROWS[:3], height=30)
    ws.cell(m_sec + 1, 7).value = '其中销售安装净额'
    ws.cell(m_sec + 1, 8).value = '其中维修保养净额'
    ws.cell(m_sec + 1, 9).value = '其中配件净额'
    m0 = m_sec + 2
    for m in range(1, 13):
        rr = m0 + m - 1
        helper(ws, rr, 'W', f'=DATE(YEAR(止日),{m},1)', DATE)
        helper(ws, rr, 'X', f'=DATE(YEAR(止日),{m + 1},1)-1', DATE)
        inm = lambda rng_: f'{rng_},">="&$W{rr},{rng_},"<="&$X{rr}'
        plain(ws, rr, 'A', f'=YEAR(止日)&"年{m}月"')
        plain(ws, rr, 'B', f'=SUMIFS({z("recv")},{inm(z("date_u"))})', MONEY)
        plain(ws, rr, 'C', f'=SUMIFS({z("paid")},{inm(z("date_u"))})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({z("exp")},{inm(z("date_u"))})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({z("net")},{z("ct")},4,{inm(z("date_u"))})', MONEY)
        plain(ws, rr, 'F', f'=ROUND(B{rr}+E{rr}-C{rr}-D{rr},2)', MONEY)
        for j_, cc in enumerate('GHI'):
            m_ = j_ + 1
            plain(ws, rr, cc, (f'=ROUND(SUMIFS({z("recv")},{z("mod_i")},{m_},{inm(z("date_u"))})+SUMIFS({z("net")},{z("ct")},4,{z("mod_i")},{m_},'
                               f'{inm(z("date_u"))})-SUMIFS({z("paid")},{z("mod_i")},{m_},{inm(z("date_u"))})-SUMIFS({z("exp")},{z("mod_i")},{m_},'
                               f'{inm(z("date_u"))}),2)'), MONEY)
    mt = m0 + 12
    total(ws, mt, 'A', '全年')
    for cc in 'BCDEFGHI':
        total(ws, mt, cc, f'=SUM({cc}{m0}:{cc}{mt - 1})', MONEY)
    ROWS['mk']['m0'] = m0
    ws.column_dimensions['W'].hidden = True
    ws.column_dimensions['X'].hidden = True
    widths(ws, {'A': 16, 'B': 15, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 16})
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:I{mt}'


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last_col = 'I'
    title(ws, '资金汇总（每个账户的收支、余额；期间在【首页】改）', last_col)
    note(ws, '① 每个账户：期初余额（起始日以前，含【基础资料】的期初余额）＋本期收入－本期支出＋转入－转出＝期末余额，跟资金台帐那个账户记到截止日的余额一样。'
             '内部转账（账户之间倒钱）只算转入、转出。下面按所属公司加总。② 本期每个收支类别的收入、支出。这不是利润表：付货款、股东投入、借款都算在里面。',
             last_col, height=36)
    period_line(ws, 3, last_col)
    z = r.zj
    pz = per(z('date_u'))
    section(ws, 5, '① 账户')
    heads(ws, 6, 'A', ['账户', '所属公司', '期初余额', '本期收入', '本期支出', '转入（内部转账）', '转出（内部转账）', '期末余额', '账号'], height=36)
    at = 7
    a0 = at + 1
    for jj in range(1, N_ACC + 1):
        x = a0 + jj - 1
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'A', f'=TRIM(INDEX({r.acc("name")},{jj})&"")').border = Border()
        plain(ws, x, 'B', g(f'TRIM(INDEX({r.acc("co")},{jj})&"")')).border = Border()
        plain(ws, x, 'C', g(f'ROUND(N(INDEX({r.acc("open")},{jj}))+SUMIFS({z("net")},{z("acct_i")},{jj},{z("date_u")},"<"&起日)'
                            f'-SUMIFS({z("net")},{z("peer_i")},{jj},{z("date_u")},"<"&起日),2)'), MONEY).border = Border()
        plain(ws, x, 'D', g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},0,{z("net")},">0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},0,{z("net")},"<0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},">0",{z("net")},">0",{pz})'
                            f'-SUMIFS({z("net")},{z("peer_i")},{jj},{z("net")},"<0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'G', g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},">0",{z("net")},"<0",{pz})'
                            f'+SUMIFS({z("net")},{z("peer_i")},{jj},{z("net")},">0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'H', g(f'ROUND(C{x}+D{x}-E{x}+F{x}-G{x},2)'), MONEY).border = Border()
        plain(ws, x, 'I', g(f'INDEX({r.acc("no")},{jj})&""')).border = Border()
    a1 = a0 + N_ACC - 1
    lined(ws, f'A{a0}:I{a1}', f'$A{a0}<>""')
    total(ws, at, 'A', '合计')
    total(ws, at, 'B')
    for cc in 'CDEFGH':
        total(ws, at, cc, f'=SUM({cc}{a0}:{cc}{a1})', MONEY)
    total(ws, at, 'I')
    # by company
    c0 = a1 + 2
    section(ws, c0, '按所属公司（期末余额）')
    heads(ws, c0 + 1, 'A', ['所属公司', '期初余额', '本期收入', '本期支出', '期末余额'], height=24)
    for k in range(N_CO + 1):
        x = c0 + 2 + k
        if k < N_CO:
            plain(ws, x, 'A', f'=INDEX({r.co("name")},{k + 1})&""')
        else:
            plain(ws, x, 'A', '个人／其他')
        crit = f'$B${a0}:$B${a1},$A{x}' if k < N_CO else None
        for cc, src in (('B', 'C'), ('C', 'D'), ('D', 'E'), ('E', 'H')):
            if k < N_CO:
                plain(ws, x, cc, f'=IF($A{x}="","",SUMIFS(${src}${a0}:${src}${a1},{crit}))', MONEY)
            else:
                plain(ws, x, cc, f'={src}{at}-SUM({cc}{c0 + 2}:{cc}{x - 1})', MONEY)
    cz = c0 + 2 + N_CO
    ROWS['zb'] = dict(a0=a0, at=at, c0=c0 + 2)
    # ② 收支类别
    s0 = cz + 2
    section(ws, s0, '② 本期收支类别（有收支的）')
    heads(ws, s0 + 1, 'A', ['收支类别', '类型', '收入', '支出', '收入－支出', '笔数'], height=24)
    i1 = s0 + 2
    for jj in range(1, N_CAT + 1):
        x = i1 + jj - 1
        e = lambda k: r.cell(JC, CATc[k], CAT0 + jj - 1)
        helper(ws, x, 'K', f'=IF(TRIM({e("name")}&"")="",0,IF(COUNTIFS({z("cat_i")},{jj},{z("ok")},1,{pz})>0,1,0))', INT)
        helper(ws, x, 'L', f'=SUM($K${i1}:K{x})', INT)
        helper(ws, x, 'M', f'=IFERROR(MATCH({jj},$L${i1}:$L${i1 + N_CAT - 1},0),0)', INT)
        it = f'$M{x}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        plain(ws, x, 'A', g(f'INDEX({r.cat("name")},{it})&""')).border = Border()
        plain(ws, x, 'B', g(f'INDEX({r.cat("type")},{it})&""')).border = Border()
        plain(ws, x, 'C', g(f'SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},">0",{z("peer_i")},0,{pz})'), MONEY).border = Border()
        plain(ws, x, 'D', g(f'-SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},"<0",{z("peer_i")},0,{pz})'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'ROUND(C{x}-D{x},2)'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'COUNTIFS({z("cat_i")},{it},{z("ok")},1,{pz})'), INT).border = Border()
    i9 = i1 + N_CAT - 1
    lined(ws, f'A{i1}:F{i9}', f'$M{i1}>0')
    for cc in 'KLM':
        ws.column_dimensions[cc].hidden = True
    ROWS['zb']['cat0'] = i1
    widths(ws, {'A': 18, 'B': 12, 'C': 14, 'D': 14, 'E': 14, 'F': 15, 'G': 15, 'H': 15, 'I': 22})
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
    for head_, body in guide100.GUIDE:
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
ENTRY_TIPS = [('基础资料（开票公司）', JC, COc['tip'], CO0, CO1), ('基础资料（账户）', JC, ACCc['tip'], ACC0, ACC1),
              ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1), ('客户', KH, PTc['tip'], R0, KH1), ('供应商', GY, PTc['tip'], R0, GY1),
              ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1), ('销售安装合同', XA, XAc['tip'], R0, XA1), ('维保合同', WB, WBc['tip'], R0, WB1),
              ('电梯台账', DT, DTc['tip'], R0, DT1), ('采购合同', CA, CAc['tip'], R0, CA1), ('收费单', SF, SFc['tip'], R0, SF1),
              ('配件单', PJ, PJc['tip'], R0, PJ1), ('检验检测费', JY, JYc['tip'], R0, JY1), ('应收应付调整', TZ, TZc['tip'], R0, TZ1),
              ('销项发票', XX, FPc['tip'], R0, XX1), ('进项发票', JX, FPc['tip'], R0, JX1), ('基础资料（人员）', JC, RYc['tip'], RY0, RY1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页"', 'H', height=30)
    note(ws, '黄格改起止日期：起始日期空着＝今年 1 月 1 日，截止日期空着＝录入本【基础资料】的截止日期（那里也空着＝今天）。本期的收付、开单、开票按起止日期，'
             '应收应付、逾期、质保金、发票、维保都算到截止日期。天天记的都在录入本：资金台帐（每一笔钱）、合同、收费单、配件单，发票从电子税务局导出整张贴进去。'
             '两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」（「启用内容」）。点表名可以跳过去。', 'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '起始日期（空＝今年 1 月 1 日）').font = F_TOTAL
    plain(ws, 4, 'C', '截止日期（空＝录入本的截止日期）').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="期间："&期间').font = F_SECTION
    widths(ws, {'A': 32, 'B': 16, 'C': 30, 'D': 16, 'E': 3, 'F': 32, 'G': 16, 'H': 12})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 本期（起始日～截止日）')
    heads(ws, rr + 1, 'A', ['项目', '金额'])
    mk = ROWS['mk']['tot']
    z = r.zj
    left = [('开单（节点应收、维保费、收费单）', f"='{MK}'!C{mk}", MK), ('收客户款', f"='{MK}'!D{mk}", MK),
            ('采购（到了节点的应付、配件单）', f"='{MK}'!E{mk}", MK), ('付供应商款', f"='{MK}'!F{mk}", MK),
            ('费用支出', f"='{MK}'!G{mk}", MK), ('新签销售合同额', f"='{MK}'!B{mk}", MK),
            ('开出的销项发票（价税合计）', '=SUM(fd_xs)', FPH), ('收到的进项发票（价税合计）', '=SUM(fd_js)', FPH)]
    for i, (label, f, sh) in enumerate(left):
        c_ = plain(ws, rr + 2 + i, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'B', f, MONEY)
    section(ws, rr, '② 截止日', 'F')
    heads(ws, rr + 1, 'F', ['项目', '金额'])
    right = [('应收（客户欠我们）', '=SUMIF(khd_bal1,">0")', YS), ('预收（客户先付的）', '=-SUMIF(khd_bal1,"<0")', YS),
             ('其中逾期', '=SUM(khd_u0)', YS), ('逾期 3 个月以上', '=SUM(khd_u3)', YS),
             ('质保金未收（已经到期的）', '=SUM(khd_hretd)', ZBJ), ('质保金未收（还没到期的）', '=SUM(khd_hret)-SUM(khd_hretd)', ZBJ),
             ('应付（我们欠供应商）', '=SUMIF(gyd_bal1,">0")', YF), ('其中到期没付', '=SUM(gyd_u0)', YF), ('质保金未付', '=SUM(gyd_hret)', ZBJ),
             ('资金余额（所有账户）', f"='{ZB}'!H{ROWS['zb']['at']}", ZB),
             ('还没开的票（要发票的）', '=SUMIF(khd_ninv1,">0")', FPH), ('还没收到的票', '=SUMIF(gyd_ninv1,">0")', FPH)]
    for i, (label, f, sh) in enumerate(right):
        c_ = plain(ws, rr + 2 + i, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'G', f, MONEY)
    ROWS['home_left'] = rr + 2
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(left), len(right)) + 1
    section(ws, rr, '③ 维保（截止日）')
    heads(ws, rr + 1, 'A', ['项目', '数'])
    wt = ROWS['wbg_top']
    labels = ['执行中的维保合同（份）', '合同上的电梯台数', '电梯台账在保的（台）', '这个月要收的维保费', '维保应收（还没收的）', '其中逾期',
              '快到期、刚到期的合同（份）', '年检快到、过期的电梯（台）']
    for k, lab in enumerate(labels):
        c_ = plain(ws, rr + 2 + k, 'A', f'=HYPERLINK("#\'{WBG}\'!A1","{lab}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + k, 'B', f"='{WBG}'!F{wt + k}", MONEY if k in (3, 4, 5) else INT)
    ROWS['home_wb'] = rr + 2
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
    rr = max(rr + 2 + len(labels), rr + 2 + len(ENTRY_TIPS)) + 1
    section(ws, rr, '⑤ 资金账户（截止日余额）')
    heads(ws, rr + 1, 'A', ['账户', '余额', '所属公司'])
    a0 = ROWS['zb']['a0']
    ROWS['home_acc'] = rr + 2
    for j in range(N_ACC):
        x = rr + 2 + j
        plain(ws, x, 'A', f"='{ZB}'!A{a0 + j}&\"\"").border = Border()
        plain(ws, x, 'B', f"=IF(A{x}=\"\",\"\",'{ZB}'!H{a0 + j})", MONEY).border = Border()
        plain(ws, x, 'C', f"=IF(A{x}=\"\",\"\",'{ZB}'!B{a0 + j})").border = Border()
    lined(ws, f'A{rr + 2}:C{rr + 1 + N_ACC}', f'$A{rr + 2}<>""')
    section(ws, rr, '⑥ 报表目录（点名字跳过去）', 'F')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, rr + 1 + i, 'F', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    # ⑦ 本期利润 and the balance sheet check
    pr = rr + 2 + N_ACC + 1
    section(ws, pr, '⑦ 本期利润（内账含税口径，看【利润表】【项目损益】）')
    heads(ws, pr + 1, 'A', ['项目', '金额'])
    plr = ROWS['pl']['rows']
    bsr = ROWS['bs']['rows']
    pl_items = [('营业收入', f"='{PLS}'!C{plr[('tot', 1)]}", PLS), ('营业成本', f"='{PLS}'!C{plr[('tot', 8)]}", PLS),
                ('毛利', f"='{PLS}'!C{plr[('gp', None)]}", PLS), ('净利润（本期）', f"='{PLS}'!C{plr[('np', None)]}", PLS),
                ('净利润（本年累计）', f"='{PLS}'!D{plr[('np', None)]}", PLS),
                ('在建项目成本（没验收的项目已经花的）', f"='{BSS}'!B{bsr['wip']}", BSS),
                ('预收款（没验收项目的、预收维保费）', f"='{BSS}'!B{bsr['adv']}", BSS),
                ('应付维保提成（还没付的）', f"='{BSS}'!B{bsr['tc']}", TCS)]
    for i, (label, f, sh) in enumerate(pl_items):
        c_ = plain(ws, pr + 2 + i, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, pr + 2 + i, 'B', f, MONEY)
    chk = pr + 2 + len(pl_items)
    ws.merge_cells(f'A{chk}:D{chk}')
    bc, yc = f"'{BSS}'!B{bsr['chk']}", f"'{BSS}'!C{bsr['chk']}"
    plain(ws, chk, 'A', (f'=IF(AND(ABS(N({bc}))<0.005,ABS(N({yc}))<0.005),"✔ 资产负债表平（期末、年初核对都是 0）",'
                         f'"✘ 资产负债表不平：期末差 "&TEXT(N({bc}),"#,##0.00")&"，年初差 "&TEXT(N({yc}),"#,##0.00"))')).font = F_SECTION
    ws[f'A{chk}'].border = Border()
    cf_bad(ws, f'A{chk}', f'LEFT($A${chk},1)="✘"')
    ROWS['home_pl'] = pr + 2
    ROWS['home_bschk'] = chk
    end = max(chk, rr + len(VISIBLE))
    ws.print_area = f'A1:H{end}'
    landscape(ws)
