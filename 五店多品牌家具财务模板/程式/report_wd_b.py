"""报表本: 订单毛利、客户应收预收、客户对账单、国补跟踪."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout_wd import *
from calc_wd import esc, tr
from rbase_wd import *
from ledger_wd import ODC, KHC, KHD, NB, NS

N_LIST = N_ORD
N_STMT = 40 if SMALL else 300


def oc(k, i):
    return f'INDEX(od_{k},{i})'


def brand_text(i):
    return f'IF({oc("ob", i)}>0,INDEX(lb_brand,{oc("ob", i)})&"",IF({oc("b1", i)}>0,"多个品牌",""))'


def shop_text(i):
    return f'IF({oc("sq", i)}>0,INDEX(lb_shop,{oc("sq", i)})&"","")'


def date_or_blank(v):
    return f'IF({v}>0,{v},"")'


# ---------------------------------------------------------------- 订单毛利
def build_ddm(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    top(ws, '订单毛利明细', 'V', '本期有交货（或退货、订单费用）的每一张订单：交货收入、销售成本、毛利；订单费用＝资金流水、费用登记里填了这个订单号的费用（送货、安装…）。'
                               '一单几个品牌、分几批交货都合在一张订单。右边按客户合计。', note_h=40)
    section(ws, 3, '① 每张订单', 1)
    cols = [('A', '订单号', lambda i: f'{oc("no", i)}&""', GEN, False),
            ('B', '签单日期', lambda i: date_or_blank(oc('du', i)), DATE, False),
            ('C', '客户', lambda i: f'{oc("ck", i)}&""', GEN, False),
            ('D', '门店', shop_text, GEN, False),
            ('E', '品牌', brand_text, GEN, False),
            ('F', '本期交货收入', lambda i: oc('revP', i), MONEY, True),
            ('G', '销售成本', lambda i: oc('costP', i), MONEY, True),
            ('H', '毛利', lambda i: oc('gpP', i), MONEY, True),
            ('I', '毛利率', lambda i: div(oc('gpP', i), oc('revP', i)), RATE, False),
            ('J', '订单费用', lambda i: oc('expP', i), MONEY, True),
            ('K', '订单利润', lambda i: f'{oc("gpP", i)}-{oc("expP", i)}', MONEY, True),
            ('L', '交货情况', lambda i: f'{oc("st", i)}&""', GEN, False),
            ('M', '最后交货日', lambda i: date_or_blank(oc('lastd', i)), DATE, False)]
    f0, f1 = table(ws, 4, cols, N_LIST, 'od_cpf', 'N')
    for x in (5,):
        total(ws, x, 'I', f'={div(f"H{x}", f"F{x}")}', RATE)
    warn_cell(ws, 3, 'F', f'=IF(MAX(od_cpf)>{N_LIST},"只列了前 {N_LIST} 张订单","")')
    section(ws, 3, '② 按客户合计', CI('P'))
    kcols = [('P', '客户', lambda i: f'INDEX(kh_name,{i})&""', GEN, False),
             ('Q', '订单数', lambda i: f'INDEX(kh_n_p,{i})', INT, True),
             ('R', '交货收入', lambda i: f'INDEX(kh_revP,{i})', MONEY, True),
             ('S', '销售成本', lambda i: f'INDEX(kh_costP,{i})', MONEY, True),
             ('T', '毛利', lambda i: f'INDEX(kh_gpP,{i})', MONEY, True),
             ('U', '订单费用', lambda i: f'INDEX(kh_expP,{i})', MONEY, True),
             ('V', '订单利润', lambda i: f'INDEX(kh_gpP,{i})-INDEX(kh_expP,{i})', MONEY, True)]
    table(ws, 4, kcols, N_LIST, 'kh_cfp', 'W')
    print_rows(ws, DDM, 'V', 'N3', f'=MAX(6,5+MIN({N_LIST},MAX(od_cpf)),5+MIN({N_LIST},MAX(kh_cfp)))', 5 + N_LIST)
    ROWS['ddm'] = dict(total=5, first=6)
    widths(ws, {'A': 14, 'B': 12, 'C': 16, 'D': 9, 'E': 11, 'F': 14, 'G': 14, 'H': 13, 'I': 8, 'J': 12, 'K': 13, 'L': 10, 'M': 12, 'N': 2,
                'O': 2, 'P': 16, 'Q': 8, 'R': 14, 'S': 14, 'T': 13, 'U': 12, 'V': 13})
    ws.freeze_panes = 'B6'
    landscape(ws)


# ---------------------------------------------------------------- 客户应收预收
def build_kys(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    top(ws, '客户应收、预收及尾款明细（截止期末）', 'AB',
        '截止首页截止月月底还没结清的订单：合同金额（含国补）、顾客要付（扣掉国补）、已交货、顾客已付（订金＋尾款＋开账前已收，退款减掉）。客户还欠＝交了货的部分顾客'
        '该付的－已付；预收＝付了还没交货的；尾款＝合同里顾客还要付的（还没交货的也算）。国补：交了货的国补－已到账的＝国补未到。提醒天数在录入本【基础资料】①设。',
        note_h=48)
    section(ws, 3, '① 每张订单', 1)

    def remind(i):
        return (f'TRIM(IF(N({oc("dt", i)})>报_尾款天数,"尾款"&{oc("dt", i)}&"天没收清 ","")&IF(N({oc("dg", i)})>报_国补天数,'
                f'"国补"&{oc("dg", i)}&"天没到 ","")&IF(N({oc("dw", i)})>报_交付天数,"签单"&{oc("dw", i)}&"天没交完",""))')
    cols = [('A', '订单号', lambda i: f'{oc("no", i)}&""', GEN, False),
            ('B', '签单日期', lambda i: date_or_blank(oc('du', i)), DATE, False),
            ('C', '客户', lambda i: f'{oc("ck", i)}&""', GEN, False),
            ('D', '门店', shop_text, GEN, False),
            ('E', '合同金额', lambda i: oc('cE', i), MONEY, True),
            ('F', '其中国补', lambda i: oc('gcE', i), MONEY, True),
            ('G', '顾客要付', lambda i: f'{oc("cE", i)}-{oc("gcE", i)}', MONEY, True),
            ('H', '已交货', lambda i: oc('dE', i), MONEY, True),
            ('I', '交货情况', lambda i: f'{oc("st", i)}&""', GEN, False),
            ('J', '顾客已付', lambda i: oc('pE', i), MONEY, True),
            ('K', '客户还欠（交了货的）', lambda i: oc('arE', i), MONEY, True),
            ('L', '预收（付了没交货）', lambda i: oc('avE', i), MONEY, True),
            ('M', '尾款（合同还要收）', lambda i: oc('tail', i), MONEY, True),
            ('N', '国补（交了货的）', lambda i: oc('gdE', i), MONEY, True),
            ('O', '国补已到', lambda i: oc('qE', i), MONEY, True),
            ('P', '国补未到', lambda i: oc('gbE', i), MONEY, True),
            ('Q', '最后交货日', lambda i: date_or_blank(oc('lastd', i)), DATE, False),
            ('R', '最后收款日', lambda i: date_or_blank(oc('lastp', i)), DATE, False),
            ('S', '提醒', remind, GEN, False)]
    table(ws, 4, cols, N_LIST, 'od_copen', 'T')
    warn_cell(ws, 3, 'E', f'=IF(MAX(od_copen)>{N_LIST},"只列了前 {N_LIST} 张订单","")')
    cf_bad(ws, f'S6:S{5 + N_LIST}', 'LEN($S6)>0')
    section(ws, 3, '② 按客户合计', CI('V'))
    kcols = [('V', '客户', lambda i: f'INDEX(kh_name,{i})&""', GEN, False),
             ('W', '订单数', lambda i: f'INDEX(kh_n_open,{i})', INT, True),
             ('X', '合同金额', lambda i: f'INDEX(kh_cE,{i})', MONEY, True),
             ('Y', '顾客已付', lambda i: f'INDEX(kh_pE,{i})', MONEY, True),
             ('Z', '尾款', lambda i: f'INDEX(kh_tail,{i})', MONEY, True),
             ('AA', '客户还欠', lambda i: f'INDEX(kh_arE,{i})', MONEY, True),
             ('AB', '预收', lambda i: f'INDEX(kh_avE,{i})', MONEY, True)]
    table(ws, 4, kcols, N_LIST, 'kh_cfo', 'AC')
    print_rows(ws, KYS, 'AB', 'T3', f'=MAX(6,5+MIN({N_LIST},MAX(od_copen)),5+MIN({N_LIST},MAX(kh_cfo)))', 5 + N_LIST)
    ROWS['kys'] = dict(total=5, first=6)
    widths(ws, {'A': 14, 'B': 12, 'C': 16, 'D': 9, 'E': 13, 'F': 11, 'G': 13, 'H': 13, 'I': 10, 'J': 13, 'K': 13, 'L': 13, 'M': 13,
                'N': 11, 'O': 11, 'P': 11, 'Q': 12, 'R': 12, 'S': 26, 'T': 2, 'U': 2, 'V': 16, 'W': 8, 'X': 13, 'Y': 13, 'Z': 13,
                'AA': 13, 'AB': 13})
    ws.freeze_panes = 'B6'
    landscape(ws)


# ---------------------------------------------------------------- 客户对账单
def build_kdz(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '=报_账套名称&" · 客户对账单"', 'J')
    note(ws, 'B3 选客户（空着＝第一个还有余额的客户），D3、F3 填起止日期（空着＝开账到首页截止月底）。上面是这个客户的订单，下面是交货、收款的明细，余额＝'
             '顾客还欠（交了货的部分顾客该付的－已付；负数＝预收）。', 'J', height=40)
    plain(ws, 3, 'A', '客户')
    inp(ws, 3, 'B', None)
    plain(ws, 3, 'C', '起始日期')
    inp(ws, 3, 'D', None, DATE)
    plain(ws, 3, 'E', '截止日期')
    inp(ws, 3, 'F', None, DATE)
    from openpyxl.worksheet.datavalidation import DataValidation
    d = DataValidation(type='list', formula1=f"'{KHD}'!${KHC['name']}${D0}:${KHC['name']}${D0 + N_ORD - 1}", allow_blank=True)
    d.showErrorMessage = False
    ws.add_data_validation(d)
    d.add('B3')
    names = [('选客户序', f'=IF(TRIM($B$3&"")="",IFERROR(MATCH(1,kh_fo,0),1),IFERROR(MATCH({esc(tr("$B$3"))},kh_name,0),0))', INT),
             ('选客户名', '=IF(选客户序>0,INDEX(kh_name,选客户序)&"","（客户名对不上）")', None),
             ('对账起', '=IF(ISNUMBER($D$3),INT($D$3),开账日期)', DATE),
             ('对账止', '=IF(ISNUMBER($F$3),INT($F$3),期末日)', DATE)]
    for j, (n_, f, fmt) in enumerate(names):
        helper(ws, 2 + j, 'M', n_)
        helper(ws, 2 + j, 'N', f, fmt)
        nm(n_, f"'{KDZ}'!$N${2 + j}")
    ws.column_dimensions['M'].hidden = True
    ws.column_dimensions['N'].hidden = True
    auto(ws, 4, 'A', '="客户："&选客户名&"（"&TEXT(对账起,"yyyy-mm-dd")&"～"&TEXT(对账止,"yyyy-mm-dd")&"）"')
    ws.merge_cells('A4:J4')
    section(ws, 5, '① 这个客户的订单（截止期末）', 1)
    ocols = [('A', '订单号', lambda i: f'{oc("no", i)}&""', GEN, False),
             ('B', '签单日期', lambda i: date_or_blank(oc('du', i)), DATE, False),
             ('C', '门店', shop_text, GEN, False),
             ('D', '合同金额', lambda i: oc('cE', i), MONEY, True),
             ('E', '其中国补', lambda i: oc('gcE', i), MONEY, True),
             ('F', '已交货', lambda i: oc('dE', i), MONEY, True),
             ('G', '顾客已付', lambda i: oc('pE', i), MONEY, True),
             ('H', '尾款', lambda i: oc('tail', i), MONEY, True),
             ('I', '客户还欠（负＝预收）', lambda i: oc('xE', i), MONEY, True),
             ('J', '国补未到', lambda i: oc('gbE', i), MONEY, True)]
    n_ord = 20 if SMALL else 30
    table(ws, 6, ocols, n_ord, 'od_cksel', 'L')
    r = 6 + n_ord + 3
    section(ws, r, '② 交货、收款明细（上面两行是期初和本期合计，下面一笔一笔按日期）', 1)
    heads(ws, r + 1, 'A', ['日期', '摘要', '订单号', '交货金额', '其中国补', '顾客应付', '收款（退款为负）', '余额（顾客还欠，负＝预收）'], height=30)
    xo = r + 2
    xt = r + 3
    first = r + 6
    last = first + N_STMT - 1
    plain(ws, xo, 'A', '期初')
    plain(ws, xo, 'B', '=TEXT(对账起,"yyyy-mm-dd")&" 以前"')
    open_bal = ('SUM(xs_kpre)' if A else 'SUM(od_kdx)') + '-SUMIFS(od_pp,od_cs,选客户序)-SUM(zj_kpre)'
    auto(ws, xo, 'H', f'={open_bal}', MONEY)
    total(ws, xt, 'A', '本期合计')
    total(ws, xt, 'B', '=TEXT(对账起,"yyyy-mm-dd")&"～"&TEXT(对账止,"yyyy-mm-dd")')
    for c in 'DEFG':
        total(ws, xt, c, f'=SUM({c}{first}:{c}{last})', MONEY)
    total(ws, xt, 'H', f'=H{xo}+F{xt}-G{xt}', MONEY)
    plain(ws, xt + 1, 'A', '对账人：')
    plain(ws, xt + 1, 'E', '客户确认：')
    warn_cell(ws, xt + 1, 'H', f'=IF(N(K{last})>0,"只列了前 {N_STMT} 笔","")')
    src_line = 'xs' if A else 'dx'
    stmt_chain(ws, first, N_STMT, [f'{src_line}_kk', 'zj_kk'], 'K', ['O', 'P'])
    for t in range(N_STMT):
        x = first + t
        k = f'$K{x}'
        cash = f'MOD({k},100000)>=50000'
        row = f'(MOD({k},100000)-IF({cash},50000,0))'
        lrow = f'MOD({k},100000)'
        auto(ws, x, 'A', f'=IF({k}=0,"",INT({k}/100000))', DATE)
        if A:
            line_txt = f'IF(INDEX(xs_va,{lrow})<0,"退货 ","交货 ")&INDEX(lb_brand,MAX(1,INDEX(xs_bq,{lrow})))&""'
            line_no = f'INDEX(xs_no,{lrow})'
            line_amt = f'INDEX(xs_va,{lrow})'
            line_gb = f'INDEX(xs_vg,{lrow})'
        else:
            line_txt = f'IF(INDEX(dx_va,{lrow})<0,"退货 ","交货 ")&INDEX(lb_brand,MAX(1,INDEX(dx_bq,{lrow})))&""'
            line_no = f'INDEX(dx_r_no,{lrow})'
            line_amt = f'INDEX(dx_va,{lrow})'
            oq = f'INDEX(dx_oq,{lrow})'
            r_ = f'INDEX(od_ratio,MAX(1,{oq}))'
            cb = f'(INDEX(od_kdb,MAX(1,{oq}))+SUMIFS(dx_va,dx_oq,{oq},dx_kk,">0",dx_kk,"<"&{k}))'
            line_gb = f'ROUND({r_}*({cb}+{line_amt}),2)-ROUND({r_}*{cb},2)'
        cash_txt = f'IF(INDEX(zj_net,{row})<0,"退款 ","收款 ")&INDEX(lb_acc,MAX(1,INDEX(zj_aq,{row})))&" "&INDEX(zj_memo,{row})'
        auto(ws, x, 'B', f'=IF({k}=0,"",IF({cash},{cash_txt},{line_txt}))')
        auto(ws, x, 'C', f'=IF({k}=0,"",IF({cash},INDEX(zj_no,{row}),{line_no}))')
        auto(ws, x, 'D', f'=IF(OR({k}=0,{cash}),"",{line_amt})', MONEY)
        auto(ws, x, 'E', f'=IF(OR({k}=0,{cash}),"",{line_gb})', MONEY)
        auto(ws, x, 'F', f'=IF(OR({k}=0,{cash}),"",D{x}-E{x})', MONEY)
        auto(ws, x, 'G', f'=IF({k}=0,"",IF({cash},INDEX(zj_net,{row}),""))', MONEY)
        prev_bal = f'H{xo}' if t == 0 else f'N(H{x - 1})'
        auto(ws, x, 'H', f'=IF({k}=0,"",{prev_bal}+N(F{x})-N(G{x}))', MONEY)
    lined(ws, f'A{first}:H{last}', f'$K{first}>0')
    print_rows(ws, KDZ, 'J', 'N7', f'=MAX({xt + 1},{first - 1}+COUNTIF(K{first}:K{last},">0"))', last)
    ROWS['kdz'] = dict(open=xo, first=first, total=xt, ord_first=8)
    widths(ws, {'A': 12, 'B': 30, 'C': 14, 'D': 13, 'E': 12, 'F': 13, 'G': 15, 'H': 17, 'I': 15, 'J': 12})
    landscape(ws)


# ---------------------------------------------------------------- 国补跟踪
def build_gbt(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    top(ws, '国补跟踪', 'R', '有国补的订单：合同里的国补、交了货的国补（交了货才能申请）、已经到账的（资金流水「国补到账」填了订单号的算那一单；没填订单号的按订单的先后分）、'
                           '还没到的。右边是这一年每个月签的国补和到账的国补。', note_h=40)
    section(ws, 3, '① 每张有国补的订单（截止期末）', 1)

    def remind(i):
        return f'IF(N({oc("dg", i)})>报_国补天数,"交货"&{oc("dg", i)}&"天还没到","")'
    cols = [('A', '订单号', lambda i: f'{oc("no", i)}&""', GEN, False),
            ('B', '客户', lambda i: f'{oc("ck", i)}&""', GEN, False),
            ('C', '门店', shop_text, GEN, False),
            ('D', '签单日期', lambda i: date_or_blank(oc('du', i)), DATE, False),
            ('E', '合同国补', lambda i: oc('gcE', i), MONEY, True),
            ('F', '交了货的国补', lambda i: oc('gdE', i), MONEY, True),
            ('G', '已到（填了订单号）', lambda i: oc('qsE', i), MONEY, True),
            ('H', '已到（按先后分到的）', lambda i: oc('aE', i), MONEY, True),
            ('I', '还没到（交了货的）', lambda i: oc('gbE', i), MONEY, True),
            ('J', '最后交货日', lambda i: date_or_blank(oc('lastd', i)), DATE, False),
            ('K', '提醒', remind, GEN, False)]
    table(ws, 4, cols, N_LIST, 'od_cgf', 'L')
    cf_bad(ws, f'K6:K{5 + N_LIST}', 'LEN($K6)>0')
    section(ws, 3, '② 这一年每个月', CI('N'))
    heads(ws, 4, 'N', ['月份', '新签订单的国补', '国补到账'], height=40)
    for i in range(1, 13):
        x = 4 + i
        auto(ws, x, 'N', f'=选年&"年{i}月"')
        m = ym(i)
        auto(ws, x, 'O', f'=IF(AND({m}>=1,{m}<={N_MON}),INDEX(yd_newg,{m}),0)', MONEY)
        auto(ws, x, 'P', f'=IF(AND({m}>=1,{m}<={N_MON}),INDEX(yd_grall,{m}),0)', MONEY)
    total(ws, 17, 'N', '合计')
    total(ws, 17, 'O', '=SUM(O5:O16)', MONEY)
    total(ws, 17, 'P', '=SUM(P5:P16)', MONEY)
    x = 19
    plain(ws, x, 'N', '没填订单号的国补到账（到期末）')
    auto(ws, x, 'P', '=国补池末', MONEY)
    plain(ws, x + 1, 'N', '其中分到了订单的')
    auto(ws, x + 1, 'P', '=SUM(od_aE)', MONEY)
    plain(ws, x + 2, 'N', '多到的（还没有订单可以分）')
    auto(ws, x + 2, 'P', f'=P{x}-P{x + 1}', MONEY)
    cf_bad(ws, f'P{x + 2}', f'P{x + 2}>0.005')
    print_rows(ws, GBT, 'P', 'L3', f'=MAX({x + 2},5+MIN({N_LIST},MAX(od_cgf)))', max(x + 2, 5 + N_LIST))
    ROWS['gbt'] = dict(total=5, first=6, surplus=x + 2)
    widths(ws, {'A': 14, 'B': 16, 'C': 9, 'D': 12, 'E': 12, 'F': 12, 'G': 13, 'H': 13, 'I': 13, 'J': 12, 'K': 18, 'L': 2, 'M': 2,
                'N': 26, 'O': 14, 'P': 14})
    ws.freeze_panes = 'B6'
    landscape(ws)
