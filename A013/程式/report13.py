"""Build A013-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests).
首页, 客户结算单, 厂商结算单, 应收汇总, 应付汇总, 销售汇总, 利润表, 资产负债表, 资金汇总, 费用汇总, 使用说明;
hidden 单位底稿, 月度底稿, 结算底稿, 厂商底稿."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from openpyxl.workbook.defined_name import DefinedName
from rbase13 import *
import ledger13
from ledger13 import per
import stmt13
import guide13

TABS = {HOME: TAB_NAVY, KJ: TAB_ORANGE, CJ: TAB_ORANGE, YS: TAB_GREEN, YF: TAB_GREEN, XH: TAB_GREEN, LR: TAB_BLUE, ZC: TAB_BLUE,
        ZB: TAB_BLUE, FH: TAB_BLUE, SM: TAB_GRAY}
LIST0 = 7                # first list row of the listing sheets (header row 5, 合计 row 6)
CUS = DWT['客户']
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
    ledger13.build_dwd(s[DWD], r)
    ledger13.build_ydd(s[YDD], r)
    stmt13.build_kj(s[KJ], r)                  # defines 选客户序 / 客户结算起 / 客户结算止 used by 结算底稿
    stmt13.build_cj(s[CJ], r)                  # defines 选厂商序 / 厂商结算起 / 厂商结算止 used by 厂商底稿
    ledger13.build_jsd(s[JSD], r)
    ledger13.build_csd(s[CSD], r)
    build_ys(s[YS], r)
    build_yf(s[YF], r)
    build_xh(s[XH], r)
    build_lr(s[LR], r)
    build_zb(s[ZB], r)
    build_zc(s[ZC], r)
    build_fh(s[FH], r)
    guide13.build_sm(s[SM])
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


def listing(ws, r, cols, kname, nrows, last, title_text, note_text, line4, note_h=48):
    """a list of the 单位底稿 rows whose running count is kname (dwd_k_ar / dwd_k_ap): cols = (letter, header, width, format, key or
    callable(i) -> formula body, total?)"""
    hid = CL(CI(last) + 2)
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)
    period_line(ws, last, '="月份："&期间&"（在【首页】改）"')
    ws.merge_cells(f'A4:{last}4')
    plain(ws, 4, 'A', line4).font = F_PLAIN
    ws['A4'].border = Border()
    heads(ws, 5, 'A', [c[1] for c in cols], height=40)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    r1 = LIST0 + nrows - 1
    for colx, _, w, fm, key, tot in cols[2:]:
        total(ws, 6, colx, f'=SUM({colx}{LIST0}:{colx}{r1})' if tot else None, fm)
    for colx, _, w, _, _, _ in cols:
        ws.column_dimensions[colx].width = w
    for k in range(1, nrows + 1):
        x = LIST0 + k - 1
        helper(ws, x, hid, f'=IFERROR(MATCH({k},{kname},0),0)', INT)
        i = f'${hid}{x}'
        for colx, _, _, fm, key, _ in cols:
            if key == 'K':
                f = f'=IF({i}=0,"",{k})'
            elif callable(key):
                f = f'=IF({i}=0,"",{key(i)})'
            elif fm == DATE:
                f = f'=IF({i}=0,"",{nz_date(f"INDEX(dwd_{key},{i})")})'
            else:
                f = f'=IF({i}=0,"",INDEX(dwd_{key},{i}))'
            plain(ws, x, colx, f, fm).border = Border()
    lined(ws, f'A{LIST0}:{last}{r1}', f'${hid}{LIST0}>0')
    ws.column_dimensions[hid].hidden = True
    pc = CL(CI(hid) + 1)
    helper(ws, 2, pc, f'={LIST0 - 1}+MAX(1,MAX({kname}))', INT)
    ws.column_dimensions[pc].hidden = True
    ws.freeze_panes = f'C{LIST0}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${pc}$2)"
    return hid


# ===================================================================================== 应收汇总 / 应付汇总
def build_ys(ws, r):
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '客户', 18, None, 'name', False),
            ('C', '月初未收', 13, MONEY, 'h_m0', True), ('D', '本月货款', 13, MONEY, 'm_sale', True),
            ('E', '本月饲料（吨）', 9, NUM, 'm_qty', True), ('F', '本月收款', 13, MONEY, 'm_cash', True),
            ('G', '本月直付厂家', 12, MONEY, 'm_zfc', True), ('H', '月末未收（负数＝预收）', 14, MONEY, 'h_m1', True),
            ('I', '本年货款', 13, MONEY, 'y_sale', True), ('J', '本年收款（含直付厂家）', 14, MONEY, lambda i: f'INDEX(dwd_y_cash,{i})+INDEX(dwd_y_zfc,{i})', True),
            ('K', '没收到的订单（现在）', 13, MONEY, 'unpaid', True), ('L', '笔数', 6, INT, 'n_unpaid', True),
            ('M', '最近订货', 11, DATE, 'last_ord', False), ('N', '最近收款', 11, DATE, 'last_cash', False), ('O', '电话', 13, None, 'phone', False)]
    hid = listing(ws, r, cols, 'dwd_k_ar', N_DW, 'O', '应收汇总（按客户，月份在【首页】改）',
                  '每个有往来的客户一行：月初未收＝这个月 1 号以前欠我们的（含【往来单位】的期初应收），本月货款＝【订货台账】这个月拉货的'
                  '（没填拉货日期按订货日期），本月收款＝【资金台帐】客户回款，直付厂家＝【客户直付厂家】；月末未收＝月初＋货款－收款－直付。'
                  '「没收到的订单」是订货台账按先欠先还算到现在还没收清的（订货台账「收款情况」那一栏）。要打给客户看明细，到【客户结算单】选他。',
                  f'="共 "&MAX(dwd_k_ar)&" 个客户有往来；月末客户欠我们 "&{money_text(f"SUMIFS(dwd_h_m1,dwd_type_i,{CUS},dwd_h_m1,{chr(34)}>0{chr(34)})")}'
                  f'&"，预收（客户多付的） "&{money_text(f"-SUMIFS(dwd_h_m1,dwd_type_i,{CUS},dwd_h_m1,{chr(34)}<0{chr(34)})")}')
    ROWS['ys'] = dict(list0=LIST0, cols={(c[4] if isinstance(c[4], str) else c[1]): c[0] for c in cols}, hid=hid)


def build_yf(ws, r):
    neg = lambda k: (lambda i: f'-INDEX(dwd_{k},{i})')
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '单位', 18, None, 'name', False),
            ('C', '类型', 8, None, lambda i: f'CHOOSE(MAX(1,INDEX(dwd_type_i,{i})),{",".join(chr(34) + t + chr(34) for t in DW_TYPES)})', False),
            ('D', '月初应付', 13, MONEY, neg('h_m0'), True), ('E', '本月厂商加工（配方价）', 13, MONEY, 'm_cost', True),
            ('F', '本月厂商杂项', 12, MONEY, 'm_misc', True), ('G', '本月采购', 12, MONEY, 'm_buy', True),
            ('H', '本月付款', 13, MONEY, neg('m_cash'), True), ('I', '本月客户直付', 12, MONEY, 'm_zfm', True),
            ('J', '月末应付（负数＝我们预付）', 14, MONEY, neg('h_m1'), True), ('K', '本年应付增加', 13, MONEY, 'y_chg', True),
            ('L', '本年付款（含客户直付）', 14, MONEY, lambda i: f'-INDEX(dwd_y_cash,{i})+INDEX(dwd_y_zfm,{i})', True),
            ('M', '最近付款', 11, DATE, 'last_cash', False), ('N', '电话', 13, None, 'phone', False)]
    hid = listing(ws, r, cols, 'dwd_k_ap', N_DW, 'N', '应付汇总（按生产厂商、供应商，月份在【首页】改）',
                  '每个有往来的厂商、供应商（客户以外的往来单位）一行：月初应付＝这个月 1 号以前我们欠他的（含【往来单位】的期初应付），'
                  '本月厂商加工＝【订货台账】这个月他做的订单数量×配方价，杂项＝【厂商杂项】，采购＝【原料采购】，付款＝【资金台帐】付厂商货款、'
                  '付供应商款，客户直付＝客户直接打给厂商的；月末应付＝月初＋加工＋杂项＋采购－付款－客户直付（负数＝我们预付）。'
                  '要跟厂商对账，到【厂商结算单】选他。',
                  f'="共 "&MAX(dwd_k_ap)&" 个单位有往来；月末我们欠 "&{money_text(f"-SUMIFS(dwd_h_m1,dwd_type_i,{chr(34)}<>{CUS}{chr(34)},dwd_h_m1,{chr(34)}<0{chr(34)})")}'
                  f'&"，我们预付 "&{money_text(f"SUMIFS(dwd_h_m1,dwd_type_i,{chr(34)}<>{CUS}{chr(34)},dwd_h_m1,{chr(34)}>0{chr(34)})")}')
    ROWS['yf'] = dict(list0=LIST0, cols={c[1]: c[0] for c in cols}, hid=hid)


# ===================================================================================== 销售汇总
XH_PROD = [('qm', '本月数量'), ('am', '本月货款'), ('cm', '本月厂商金额'), ('gm', '本月毛利'), ('qy', '本年数量'), ('ay', '本年货款'),
           ('cy', '本年厂商金额'), ('gy', '本年毛利'), ('nc', '没配方价（笔）'), ('act', '有'), ('k', '累计')]


def build_xh(ws, r):
    title(ws, '销售汇总（按产品、按客户；月份在【首页】改）', 'U')
    note(ws, '左边按产品、右边按客户，看这个月和今年到这个月的销量、货款、厂商金额（数量×配方价）、毛利。毛利只算有配方价的订单'
             '（饲料）；自购转卖的商品（克酸、胃肠康）成本按【原料采购】算，在利润表看。没配方价的订单毛利先空着。', 'U', height=40)
    period_line(ws, 'U', '="月份："&期间&"（在【首页】改）；本年＝今年 1 月到这个月"')
    # products: A..K visible, hidden helpers W..AG (one row per product, same order as 【产品】)
    pcols = [('A', '序号', 5, INT), ('B', '产品', 22, None), ('C', '单位', 5, None), ('D', '本月数量', 9, NUM), ('E', '本月货款', 12, MONEY),
             ('F', '本月厂商金额', 12, MONEY), ('G', '本月毛利', 11, MONEY), ('H', '本年数量', 9, NUM), ('I', '本年货款', 13, MONEY),
             ('J', '本年厂商金额', 13, MONEY), ('K', '本年毛利', 12, MONEY)]
    ccols = [('M', '客户', 16, None), ('N', '本月饲料（吨）', 9, NUM), ('O', '本月货款', 12, MONEY), ('P', '本月毛利', 11, MONEY),
             ('Q', '本年饲料（吨）', 9, NUM), ('R', '本年货款', 13, MONEY), ('S', '本年毛利', 12, MONEY), ('T', '月末未收', 12, MONEY),
             ('U', '序', 4, INT)]
    heads(ws, 5, 'A', [c[1] for c in pcols], height=36)
    heads(ws, 5, 'M', [c[1] for c in ccols], height=36)
    for c in pcols + ccols:
        ws.column_dimensions[c[0]].width = c[2]
    ws.column_dimensions['L'].width = 2
    H = {k: CL(23 + j) for j, (k, _) in enumerate(XH_PROD)}          # W ..
    for k, h in XH_PROD:
        head(ws, 5, H[k], h, helper=True)
    dh = r.dh
    for p in range(1, N_CP + 1):
        x = LIST0 + p - 1
        mon = per(dh('date_u'), '月初', '月末')
        yr = per(dh('date_u'), '年初', '月末')
        f = {
            'qm': f'=SUMIFS({dh("qty_u")},{dh("prod_i")},{p},{dh("ok")},1,{mon})',
            'am': f'=SUMIFS({dh("amt_u")},{dh("prod_i")},{p},{mon})',
            'cm': f'=SUMIFS({dh("cost_u")},{dh("prod_i")},{p},{mon})',
            'gm': f'=SUMIFS({dh("amt_u")},{dh("prod_i")},{p},{dh("cost_ok")},1,{mon})-{H["cm"]}{x}',
            'qy': f'=SUMIFS({dh("qty_u")},{dh("prod_i")},{p},{dh("ok")},1,{yr})',
            'ay': f'=SUMIFS({dh("amt_u")},{dh("prod_i")},{p},{yr})',
            'cy': f'=SUMIFS({dh("cost_u")},{dh("prod_i")},{p},{yr})',
            'gy': f'=SUMIFS({dh("amt_u")},{dh("prod_i")},{p},{dh("cost_ok")},1,{yr})-{H["cy"]}{x}',
            'nc': f'=COUNTIFS({dh("prod_i")},{p},{dh("ok")},1,{dh("cat_i")},{CPT["饲料"]},{dh("cost_ok")},0,{yr})',
            'act': f'=IF(OR({H["qy"]}{x}<>0,{H["ay"]}{x}<>0,{H["cy"]}{x}<>0),1,0)',
            'k': f'={"0" if p == 1 else H["k"] + str(x - 1)}+{H["act"]}{x}',
        }
        for k, v in f.items():
            helper(ws, x, H[k], v, NUM if k in ('qm', 'qy') else INT if k in ('nc', 'act', 'k') else MONEY)
    pr1 = LIST0 + N_CP - 1
    krng = f'${H["k"]}${LIST0}:${H["k"]}${pr1}'
    for k in range(1, N_CP + 1):
        x = LIST0 + k - 1
        hp = 'V'
        helper(ws, x, hp, f'=IFERROR(MATCH({k},{krng},0),0)', INT)
        p = f'$V{x}'
        g = lambda key: f'INDEX(${H[key]}${LIST0}:${H[key]}${pr1},{p})'
        feed = f'INDEX({r.cp("cat_i")},{p})={CPT["饲料"]}'
        vals = {'A': str(k), 'B': f'INDEX({r.cp("name")},{p})&""', 'C': f'INDEX({r.cp("unit")},{p})&""', 'D': g('qm'), 'E': g('am'),
                'F': f'IF({feed},{g("cm")},"")', 'G': f'IF({feed},{g("gm")},"（按采购算）")', 'H': g('qy'), 'I': g('ay'),
                'J': f'IF({feed},{g("cy")},"")', 'K': f'IF({feed},{g("gy")},"（按采购算）")'}
        for c in pcols:
            plain(ws, x, c[0], f'=IF({p}=0,"",{vals[c[0]]})', c[3]).border = Border()
    lined(ws, f'A{LIST0}:K{pr1}', f'$V{LIST0}>0')
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    for c, key in (('D', 'qm'), ('E', 'am'), ('F', 'cm'), ('G', 'gm'), ('H', 'qy'), ('I', 'ay'), ('J', 'cy'), ('K', 'gy')):
        total(ws, 6, c, f'=SUM({H[key]}{LIST0}:{H[key]}{pr1})', NUM if key in ('qm', 'qy') else MONEY)
    # customers: same list as 应收汇总
    total(ws, 6, 'M', '合计')
    cr1 = LIST0 + N_DW - 1
    for k in range(1, N_DW + 1):
        x = LIST0 + k - 1
        helper(ws, x, 'U', f'=IFERROR(MATCH({k},dwd_k_ar,0),0)', INT)
        i = f'$U{x}'
        g = lambda key: f'INDEX(dwd_{key},{i})'
        vals = {'M': g('name'), 'N': g('m_qty'), 'O': g('m_sale'), 'P': f'{g("m_camt")}-{g("m_ocost")}', 'Q': g('y_qty'),
                'R': g('y_sale'), 'S': f'{g("y_camt")}-{g("y_ocost")}', 'T': g('h_m1')}
        for c in ccols[:-1]:
            plain(ws, x, c[0], f'=IF({i}=0,"",{vals[c[0]]})', c[3]).border = Border()
    for c in ('N', 'O', 'P', 'Q', 'R', 'S', 'T'):
        total(ws, 6, c, f'=SUM({c}{LIST0}:{c}{cr1})', NUM if c in ('N', 'Q') else MONEY)
    lined(ws, f'M{LIST0}:T{cr1}', f'$U{LIST0}>0')
    for c in ['U', 'V'] + list(H.values()):
        ws.column_dimensions[c].hidden = True
    ws.freeze_panes = f'A{LIST0}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    ROWS['xh'] = dict(list0=LIST0, H=H)


# ===================================================================================== 利润表
LR_LINES = [  # label, key in 月度底稿 (or expression over keys), bold, note
    ('一、营业收入', 'sales', True, '订货台账的货款（按拉货日期）'),
    ('　　饲料销售', 's1', False, '产品类别＝饲料'),
    ('　　商品销售', 's2', False, '自购转卖的（克酸、胃肠康）'),
    ('　　其他（另收的运费等）', 's3', False, '产品类别＝其他'),
    ('二、营业成本', 'cogs', True, None),
    ('　　厂商加工（数量×配方价）', 'c_mfr', False, '订货台账的厂商金额'),
    ('　　厂商杂项', 'c_misc', False, '标签、卸车、用厂里原料等'),
    ('　　自购原料、商品', 'c_mat', False, '原料采购（原料、商品）＋资金台帐「原料采购（现付）」'),
    ('　　包装袋、标签', 'c_pack', False, '原料采购（包装标签）＋资金台帐包装袋标签'),
    ('　　原料运费、装卸', 'c_frt', False, '资金台帐原料运费装卸'),
    ('　　减：放在厂里的结存增加', 'd_st', False, '原料月末结存的变化（没填的月份当买了就用掉）'),
    ('三、毛利', 'gross', True, None),
    ('　　毛利率', 'RATE', False, None),
    ('四、期间费用', 'e_sell+e_admin+e_fin', True, None),
    ('　　销售费用', 'e_sell', False, '运费、差旅、招待、车辆'),
    ('　　管理费用', 'e_admin', False, '办公、工资、房租水电'),
    ('　　财务费用', 'e_fin', False, '手续费、利息'),
    ('税金及附加', 'e_tax', False, None),
    ('五、其他收入', 'oth', False, None),
    ('六、利润总额', 'pbt', True, None),
    ('所得税', 'e_it', False, None),
    ('七、净利润', 'net', True, None),
    (None, None, False, None),
    ('参考：饲料数量（吨）', 'qty', False, '订货台账饲料的数量'),
    ('参考：订单毛利（有配方价的订单）', 'og', False, '货款－厂商金额，只算填了配方价的订单'),
    ('参考：还没配方价的订单（笔）', 'nc_n', False, '厂商账单来了要补，补了营业成本才完整'),
    ('参考：资金收入（不含内部转账）', 'cash_in', False, None),
    ('参考：资金支出（不含内部转账）', 'cash_out', False, None),
]


def build_lr(ws, r):
    title(ws, '利润表（按月，年份在【首页】改）', 'P')
    note(ws, '每个月的收入、成本、费用，按【订货台账】拉货日期（没填按订货日期）、【资金台帐】日期、【原料采购】【厂商杂项】日期算。'
             '营业成本＝厂商按配方价收的加工钱＋厂商杂项＋自己买的原料、包装、运费（减掉月底还放在厂里的结存增加）。'
             '本年合计＝1 月到首页选的月份（后面的月份灰色，只是参考）。', 'P', height=40)
    period_line(ws, 'P', '="年份："&选年&"年（本年合计到 "&选月&" 月）"')
    heads(ws, 5, 'A', ['项目'] + [f'{m}月' for m in range(1, 13)] + ['本年合计', '说明'], height=24)
    ws.column_dimensions['A'].width = 30
    for m in range(1, 13):
        ws.column_dimensions[CL(1 + m)].width = 11
    ws.column_dimensions['N'].width = 13
    ws.column_dimensions['O'].width = 40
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
        for m in range(1, 13):
            col_ = CL(1 + m)
            if key == 'RATE':
                f = f'=IF(N({col_}{pos["一、营业收入"]})=0,"",{col_}{pos["三、毛利"]}/{col_}{pos["一、营业收入"]})'
            else:
                f = '=' + '+'.join(f'INDEX(ydd_{k},{m + 1})' for k in key.split('+'))
            c_ = (total if bold else plain)(ws, row, col_, f, PCT if key == 'RATE' else INT if key == 'nc_n' else NUM if key == 'qty' else MONEY)
        if key == 'RATE':
            fN = f'=IF(N(N{pos["一、营业收入"]})=0,"",N{pos["三、毛利"]}/N{pos["一、营业收入"]})'
        else:
            fN = f'=SUMPRODUCT((COLUMN(B{row}:M{row})-1<=选月)*B{row}:M{row})'
        (total if bold else plain)(ws, row, 'N', fN, PCT if key == 'RATE' else INT if key == 'nc_n' else NUM if key == 'qty' else MONEY)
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
    title(ws, '资金汇总（每个账户；月份在【首页】改）', 'K')
    note(ws, '每个账户：年初、本年收入支出、月初、本月收入支出、月末余额（内部转账两边都算：转出的算支出、转进的算收入）。'
             '私户＝老板个人的卡、微信替公司收付，负数＝他垫的钱（资产负债表算其他应付）。下面是每个月所有账户合计的收入、支出（不含内部转账）。',
             'K', height=40)
    period_line(ws, 'K', '="月份："&期间&"（在【首页】改）"')
    heads(ws, 5, 'A', ['序号', '账户', '类型', '年初余额', '本年收入', '本年支出', '月初余额', '本月收入', '本月支出', '月末余额',
                       '现在余额（记到最后）'], height=36)
    for c, w in zip('ABCDEFGHIJK', [5, 18, 7, 13, 13, 13, 13, 13, 13, 13, 14]):
        ws.column_dimensions[c].width = w
    zj = r.zj
    na, ap, nt = r.acc('name'), r.acc('type'), r.acc('open')
    bal = lambda i, d: (f'ROUND(N(INDEX({nt},{i}))+SUMIFS({zj("net")},{zj("acct_i")},{i},{zj("date_u")},"<="&{d})'
                        f'-SUMIFS({zj("net")},{zj("peer_i")},{i},{zj("date_u")},"<="&{d}),2)')
    inflow = lambda i, a, b: (f'SUMIFS({zj("net")},{zj("acct_i")},{i},{zj("net")},">0",{per(zj("date_u"), a, b)})'
                              f'-SUMIFS({zj("net")},{zj("peer_i")},{i},{zj("net")},"<0",{per(zj("date_u"), a, b)})')
    outflow = lambda i, a, b: (f'-SUMIFS({zj("net")},{zj("acct_i")},{i},{zj("net")},"<0",{per(zj("date_u"), a, b)})'
                               f'+SUMIFS({zj("net")},{zj("peer_i")},{i},{zj("net")},">0",{per(zj("date_u"), a, b)})')
    r0 = 7
    for i in range(1, N_ACC + 1):
        x = r0 + i - 1
        nm_ = f'INDEX({na},{i})&""'
        e = lambda body: f'=IF({nm_}="","",{body})'
        vals = {'A': e(str(i)), 'B': e(nm_), 'C': e(f'IF(INDEX({ap},{i})&""="","公户",INDEX({ap},{i})&"")'),
                'D': e(bal(i, '年初-1')), 'E': e(inflow(i, '年初', '月末')), 'F': e(outflow(i, '年初', '月末')),
                'G': e(bal(i, '月初-1')), 'H': e(inflow(i, '月初', '月末')), 'I': e(outflow(i, '月初', '月末')),
                'J': e(bal(i, '月末')), 'K': e(bal(i, '99999'))}
        for c, f in vals.items():
            plain(ws, x, c, f, None if c in 'BC' else INT if c == 'A' else MONEY).border = Border()
    r1 = r0 + N_ACC - 1
    lined(ws, f'A{r0}:K{r1}', f'$B{r0}<>""')
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    for c in 'DEFGHIJK':
        total(ws, 6, c, f'=SUM({c}{r0}:{c}{r1})', MONEY)
    nm('zb_y0', loc(ws.title, 'D', r0, r1))
    nm('zb_m1', loc(ws.title, 'J', r0, r1))
    nm('zb_type', loc(ws.title, 'C', r0, r1))
    # monthly totals
    m0 = r1 + 3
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
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['zb'] = dict(row0=r0, m0=m0)


# ===================================================================================== 资产负债表
def build_zc(ws, r):
    title(ws, '资产负债表（管理口径，月末；月份在【首页】改）', 'D')
    note(ws, '每一行都从录入本算：货币资金＝资金汇总的账户余额（私户负数算其他应付）；应收、应付按每个往来单位分正负（客户多付的算预收，'
             '我们多付厂商、供应商的算预付）；存货＝放在厂里的自购原料、包装（原料月末结存）；未分配利润＝开账时倒算＋以前年度利润＋本年利润。'
             '待查＝资金台帐类别、往来单位没选对的（改好就没了）。最后一行核对应该是 0。', 'D', height=56)
    period_line(ws, 'D', '="月末："&TEXT(月末,"yyyy年m月d日")&"；年初栏＝"&TEXT(MAX(年初-1,开账日期-1),"yyyy年m月d日")&IF(年初<=开账日期,"（开账时）","")')
    heads(ws, 5, 'A', ['项目', '月末', '年初', '说明'], height=24)
    for c, w in zip('ABCD', [34, 16, 16, 46]):
        ws.column_dimensions[c].width = w
    zj = r.zj
    tbd = lambda d: f'SUMIFS({zj("tbd")},{zj("date_u")},"<="&{d})'
    cap = lambda d: f'期初实收资本+SUMIFS({zj("cap")},{zj("date_u")},"<="&{d})'
    cus = DWT['客户']
    mk = lambda col_: dict(
        cash=f'SUMIFS({col_["zb"]},zb_type,"<>私户")+SUMIFS({col_["zb"]},zb_type,"私户",{col_["zb"]},">0")',
        ar=f'SUMIFS({col_["h"]},dwd_type_i,{cus},{col_["h"]},">0")',
        pre=f'SUMIFS({col_["h"]},dwd_type_i,"<>{cus}",{col_["h"]},">0")',
        oth_r=f'SUMIF({col_["o"]},">0")',
        tbd_r=f'MAX(0,{tbd(col_["d"])})',
        stock=stock_at(col_['d']),
        ap=f'-SUMIFS({col_["h"]},dwd_type_i,"<>{cus}",{col_["h"]},"<0")',
        adv=f'-SUMIFS({col_["h"]},dwd_type_i,{cus},{col_["h"]},"<0")',
        oth_p=f'-SUMIF({col_["o"]},"<0")',
        own=f'-SUMIFS({col_["zb"]},zb_type,"私户",{col_["zb"]},"<0")',
        tbd_p=f'MAX(0,-{tbd(col_["d"])})',
        cap=cap(col_['d']),
        re=f'开账倒算+INDEX(ydd_net,1)+{col_["ytd"]}',
    )
    month = mk(dict(zb='zb_m1', h='dwd_h_m1', o='dwd_o_m1', d='月末', ytd='SUMIFS(ydd_net,ydd_m,">=1",ydd_m,"<="&选月)'))
    year0 = mk(dict(zb='zb_y0', h='dwd_h_y0', o='dwd_o_y0', d='(年初-1)', ytd='0'))
    lines = [
        ('资产', None, True, None),
        ('货币资金', 'cash', False, '公户、现金、微信等＋私户的正数'),
        ('应收账款', 'ar', False, '客户欠我们的（按客户，正数加起来）'),
        ('预付账款', 'pre', False, '我们多付给厂商、供应商的'),
        ('其他应收款', 'oth_r', False, '借出、代垫（资金台帐往来类，正数）'),
        ('其他应收款（待查）', 'tbd_r', False, '资金台帐类别、往来单位没选对的支出'),
        ('存货（放在厂里的自购原料、包装）', 'stock', False, '基础资料的原料月末结存'),
        ('资产合计', 'SUMA', True, None),
        (None, None, False, None),
        ('负债', None, True, None),
        ('应付账款', 'ap', False, '欠厂商、供应商的'),
        ('预收账款', 'adv', False, '客户多付的'),
        ('其他应付款', 'oth_p', False, '借入、别人替我们垫的（资金台帐往来类，负数）'),
        ('其他应付款（私户垫付）', 'own', False, '老板个人账户替公司付多了（私户余额负数）'),
        ('其他应付款（待查）', 'tbd_p', False, '资金台帐类别、往来单位没选对的收入'),
        ('负债合计', 'SUML', True, None),
        (None, None, False, None),
        ('所有者权益', None, True, None),
        ('实收资本', 'cap', False, '期初实收资本＋股东投入－股东取款'),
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
                f = f'=SUM({col_}{pos["货币资金"]}:{col_}{pos["存货（放在厂里的自购原料、包装）"]})'
            elif key == 'SUML':
                f = f'=SUM({col_}{pos["应付账款"]}:{col_}{pos["其他应付款（待查）"]})'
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
    cf_bad(ws, f'B{pos["核对（资产－负债－权益，应为 0）"]}:C{pos["核对（资产－负债－权益，应为 0）"]}',
           f'ABS(B{pos["核对（资产－负债－权益，应为 0）"]})>0.005')
    # 开账倒算: opening assets − liabilities − 期初实收资本 (hidden helper)
    helper(ws, 2, 'F', '开账倒算')
    acc_open = f'SUM({r.acc("open")})'
    helper(ws, 3, 'F', f'=ROUND({acc_open}+SUM(dwd_h0)+SUM(dwd_o0)+期初结存-期初实收资本,2)', MONEY)
    nm('开账倒算', f"'{ws.title}'!$F$3")
    ws.column_dimensions['F'].hidden = True
    ws.freeze_panes = 'B6'
    landscape(ws, portrait=True)
    ROWS['zc'] = pos
    nm('zc_check', f"'{ws.title}'!$B${pos['核对（资产－负债－权益，应为 0）']}")
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$D${row - 1}"


# ===================================================================================== 费用汇总
def build_fh(ws, r):
    title(ws, '费用汇总（成本、费用、收入按类别按月；年份在【首页】改）', 'P')
    note(ws, '【资金台帐】成本、费用、收入类的每个收支类别一行，每个月花了多少（收入类是收了多少；费用类记了收入的算冲减）；'
             '下面加上【原料采购】【厂商杂项】，跟利润表的成本对得上。', 'P', height=34)
    period_line(ws, 'P', '="年份："&选年&"年"')
    heads(ws, 5, 'A', ['收支类别', '利润表项目'] + [f'{m}月' for m in range(1, 13)] + ['全年合计', ''], height=24)
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 11
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 10
    ws.column_dimensions['O'].width = 12
    ws.column_dimensions['P'].width = 2
    zj = r.zj
    hid = 'R'
    r0 = 7
    kinds = (KIND['成本'], KIND['费用'], KIND['收入'])
    # running count of the categories that go to the 利润表 (hidden S, list position R)
    for j in range(1, N_LB + 1):
        x = r0 + j - 1
        flag = f'IF(OR(INDEX({r.lb("kind")},{j})={kinds[0]},INDEX({r.lb("kind")},{j})={kinds[1]},INDEX({r.lb("kind")},{j})={kinds[2]}),1,0)'
        helper(ws, x, 'S', f'={"0" if j == 1 else "S" + str(x - 1)}+{flag}', INT)
    for k in range(1, N_LB + 1):
        x = r0 + k - 1
        helper(ws, x, hid, f'=IFERROR(MATCH({k},$S${r0}:$S${r0 + N_LB - 1},0),0)', INT)
        j = f'${hid}{x}'
        e = lambda body: f'=IF({j}=0,"",{body})'
        plain(ws, x, 'A', e(f'INDEX({r.lb("name")},{j})&""')).border = Border()
        plain(ws, x, 'B', e(f'INDEX({{{",".join(chr(34) + t + chr(34) for t in PL_ITEMS)}}},INDEX({r.lb("pl_i")},{j}))')).border = Border()
        for m in range(1, 13):
            d0, d1 = f'DATE(选年,{m},1)', f'DATE(选年,{m + 1},0)'
            plain(ws, x, CL(2 + m), e(f'SUMIFS({zj("pl_amt")},{zj("cat_i")},{j},{zj("kind")},">2",{zj("kind")},"<6",'
                                      f'{per(zj("date_u"), d0, d1)})'), MONEY).border = Border()
        plain(ws, x, 'O', e(f'SUM(C{x}:N{x})'), MONEY).border = Border()
    r1 = r0 + N_LB - 1
    lined(ws, f'A{r0}:O{r1}', f'${hid}{r0}>0')
    total(ws, 6, 'A', '合计（资金台帐）')
    total(ws, 6, 'B')
    for m in range(1, 14):
        c = CL(2 + m)
        total(ws, 6, c, f'=SUM({c}{r0}:{c}{r1})', MONEY)
    # extra rows: 原料采购 by 类别, 厂商杂项
    x0 = r1 + 2
    section(ws, x0, '另外（不经过资金台帐的成本）')
    extras = [('原料采购：原料、商品', r.cg('amt_u'), r.cg('cat_i'), PL['原料商品'], r.cg('date_u')),
              ('原料采购：包装标签', r.cg('amt_u'), r.cg('cat_i'), PL['包装标签'], r.cg('date_u')),
              ('厂商杂项', r.zx('amt_u'), None, None, r.zx('date_u'))]
    for n_, (label, amt, crng, cv, drng) in enumerate(extras):
        x = x0 + 1 + n_
        plain(ws, x, 'A', label)
        for m in range(1, 13):
            d0, d1 = f'DATE(选年,{m},1)', f'DATE(选年,{m + 1},0)'
            crit = f',{crng},{cv}' if crng else ''
            plain(ws, x, CL(2 + m), f'=SUMIFS({amt}{crit},{per(drng, d0, d1)})', MONEY)
        plain(ws, x, 'O', f'=SUM(C{x}:N{x})', MONEY)
    for c in (hid, 'S'):
        ws.column_dimensions[c].hidden = True
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['fh'] = dict(row0=r0, hid=hid, x0=x0)


# ===================================================================================== 首页
def build_home(ws, r):
    title(ws, f'{CO} 委外生产直配客户 · 首页（报表本）', 'H')
    ws['A2'] = '录入本连接：'
    ws['A2'].font = F_TOTAL
    ws.merge_cells('B2:H2')
    ws['B2'] = (f'=IF(ISERROR({r.setting("open")}),"✘ 找不到录入本：两本要放在同一个资料夹、文件名别改",'
                f'"录入本已连上（数取自 {ENTRY_FILE}）；最后一笔："&IF(最后日=0,"还没有",TEXT(最后日,"yyyy年m月d日")))')
    cf_bad(ws, 'B2', 'LEFT($B$2,1)="✘"')
    ws.merge_cells('A3:H3')
    ws['A3'] = ('用法：订货、收付款、采购都在录入本记（订货台账、资金台帐最常用），这本只看报表。两本放同一个资料夹、文件名别改。'
                '下面年份、月份可以改（空着＝最后一笔那个月）；客户结算单、厂商结算单另外选客户、厂商和日期。')
    ws['A3'].font, ws['A3'].alignment = F_NOTE, A_WRAP
    ws.row_dimensions[3].height = 32
    plain(ws, 4, 'A', '年份').font = F_TOTAL
    plain(ws, 4, 'C', '月份').font = F_TOTAL
    plain(ws, 4, 'E', '="现在看："&期间&"（"&TEXT(月初,"m月d日")&"～"&TEXT(月末,"m月d日")&"）"').font = F_SECTION
    for c, w in zip('ABCDEFGH', [36, 14, 14, 4, 28, 14, 14, 44]):
        ws.column_dimensions[c].width = w
    # left: 本月 / 本年
    heads(ws, 6, 'A', ['经营', '本月', '本年累计'], height=22)
    ym = lambda k: f'INDEX(ydd_{k},选月+1)'
    yy = lambda k: f'SUMIFS(ydd_{k},ydd_m,">=1",ydd_m,"<="&选月)'
    left = [('饲料数量（吨）', 'qty', NUM), ('营业收入（货款）', 'sales', MONEY), ('营业成本', 'cogs', MONEY), ('毛利', 'gross', MONEY),
            ('毛利率', 'RATE', PCT), ('期间费用和税金', 'e_sell+e_admin+e_fin+e_tax', MONEY), ('其他收入', 'oth', MONEY),
            ('净利润', 'net', MONEY), ('订单毛利（有配方价的）', 'og', MONEY)]
    for n_, (label, key, fm) in enumerate(left):
        x = 7 + n_
        plain(ws, x, 'A', label)
        if key == 'RATE':
            plain(ws, x, 'B', '=IF(B8=0,"",B10/B8)', fm)
            plain(ws, x, 'C', '=IF(C8=0,"",C10/C8)', fm)
        else:
            plain(ws, x, 'B', '=' + '+'.join(ym(k) for k in key.split('+')), fm)
            plain(ws, x, 'C', '=' + '+'.join(yy(k) for k in key.split('+')), fm)
    # right: balances at month end
    heads(ws, 6, 'E', ['月末余额', '金额', '说明'], height=22)
    ws.merge_cells('G6:H6')
    zc = ROWS['zc']
    right = [('资金合计（货币资金）', f"='{ZC}'!B{zc['货币资金']}", '看【资金汇总】'),
             ('客户欠我们（应收）', f"='{ZC}'!B{zc['应收账款']}", '看【应收汇总】、【客户结算单】'),
             ('客户预付（预收）', f"='{ZC}'!B{zc['预收账款']}", None),
             ('我们欠厂商、供应商（应付）', f"='{ZC}'!B{zc['应付账款']}", '看【应付汇总】、【厂商结算单】'),
             ('我们预付厂商、供应商', f"='{ZC}'!B{zc['预付账款']}", None),
             ('放在厂里的自购原料、包装', f"='{ZC}'!B{zc['存货（放在厂里的自购原料、包装）']}", None),
             ('私户垫付（欠老板）', f"='{ZC}'!B{zc['其他应付款（私户垫付）']}", None),
             ('资产负债表核对（应为 0）', '=zc_check', None)]
    for n_, (label, f, note_) in enumerate(right):
        x = 7 + n_
        plain(ws, x, 'E', label)
        plain(ws, x, 'F', f, MONEY)
        ws.merge_cells(f'G{x}:H{x}')
        plain(ws, x, 'G', note_ or '').font = F_HELPER
    cf_bad(ws, 'F14', 'ABS($F$14)>0.005')
    # alerts
    a0 = 18
    section(ws, a0 - 1, '要处理的（有数字就去看）')
    heads(ws, a0, 'A', ['提示', '笔数', '金额', '', '去哪里看、怎么处理'], height=22)
    ws.merge_cells(f'E{a0}:H{a0}')
    errs = lambda k: f'SUM({k})'
    alerts = [
        ('订货台账有红字的行（没算进报表）', f'={errs(r.dh("err"))}', None, '录入本【订货台账】问题提示是红字的行（缺客户、产品，日期不对……）'),
        ('订单还没配方价（厂商金额先算 0）', f'=COUNTIFS({r.dh("ok")},1,{r.dh("cat_i")},{CPT["饲料"]},{r.dh("cost_ok")},0)',
         f'=SUMIFS({r.dh("qty_u")},{r.dh("ok")},1,{r.dh("cat_i")},{CPT["饲料"]},{r.dh("cost_ok")},0)',
         '金额栏是数量；厂商账单来了在【配方价】填，或在订货台账直接填配方价'),
        ('资金台帐待查（类别、往来单位没选对）', f'=COUNTIFS({r.zj("ok")},1,{r.zj("kind")},0)', f'=SUMPRODUCT(ABS({r.zj("tbd")}))',
         '录入本【资金台帐】问题提示是红字的行'),
        ('资金台帐其他红字', f'={errs(r.zj("err"))}-COUNTIFS({r.zj("ok")},1,{r.zj("kind")},0)', None, '缺账户、没填金额、日期不对……'),
        ('配方价、厂商杂项、原料采购、客户直付有红字', f'={errs(r.pf("err"))}+{errs(r.zx("err"))}+{errs(r.cg("err"))}+{errs(r.zf("err"))}',
         None, '这几张表问题提示是红字的行'),
        ('订单还没收清（现在）', f'=COUNTIF({r.dh("unpaid")},">0.005")', f'=SUM({r.dh("unpaid")})', '订货台账「收款情况」；按客户看【应收汇总】'),
    ]
    for n_, (label, fa, fb, note_) in enumerate(alerts):
        x = a0 + 1 + n_
        plain(ws, x, 'A', label)
        plain(ws, x, 'B', fa, INT)
        plain(ws, x, 'C', fb, NUM if n_ == 1 else MONEY)
        ws.merge_cells(f'E{x}:H{x}')
        plain(ws, x, 'E', note_).font = F_HELPER
        cf_bad(ws, f'B{x}', f'N($B{x})>0')
    ROWS['home'] = dict(left0=7, right0=7, alert0=a0 + 1)
    ws.freeze_panes = 'A6'
    landscape(ws)
