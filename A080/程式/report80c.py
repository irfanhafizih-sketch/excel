"""A080 report book, part 3: 挂账对账, 往来余额, 费用分析, 摊销明细, 工资汇总, 税费测算, 使用说明."""
from rbase80 import *
from ledger80 import WDc, MDc, party_bal, KIND_INV, KIND_SELF

NG_LIST, NZ_LIST, NT_LIST = 300, 80, 20
NW_LIST = 150
NA_Z, NA_F = 60, 30


# ===================================================================================== 挂账对账
def build_gzd(ws, r):
    title(ws, '挂账对账单（选客户、起止日期，可以打印给客户对账）', 'I')
    note(ws, '黄格选客户（往来单位里的名字）和起止日期（默认今年 1 月 1 日到首页月底）。期初＝起始日前欠的；本期加油＝挂账登记；本期回款＝资金流水的「收回挂账款」'
             '「客户预付油款」（退钱给客户的是负数）；核销＝其他调整的挂账核销。期末＝期初＋加油－回款－核销，正数＝客户欠我们，负数＝客户预付还没加完的。', 'I',
         height=52)
    plain(ws, 3, 'A', '客户').font = F_TOTAL
    inp(ws, 3, 'B', '米老板')
    plain(ws, 3, 'D', '起始日').font = F_TOTAL
    inp(ws, 3, 'E', '=MAX(年初日,开账日)', DATE)
    plain(ws, 3, 'F', '截止日').font = F_TOTAL
    inp(ws, 3, 'G', '=月末', DATE)
    # local copy of the 往来单位 names for the dropdown
    for i in range(1, N_WL + 1):
        helper(ws, i, 'Z', f'=INDEX({r.wl("name")},{i})&""')
    ws.column_dimensions['Z'].hidden = True
    dv_list(ws, f"='{GZD}'!$Z$1:$Z${N_WL}", 'B3')
    nm('选客户', f"'{GZD}'!$B$3")
    nm('对账起', f"'{GZD}'!$E$3")
    nm('对账止', f"'{GZD}'!$G$3")
    hidden_names(ws, [('选客户序', f'=IFERROR(MATCH(选客户,{r.wl("name")},0),0)', INT)], col_label='X', col_value='Y', row0=2)
    widths(ws, {'A': 12, 'B': 16, 'C': 10, 'D': 11, 'E': 12, 'F': 12, 'G': 12, 'H': 14, 'I': 26})
    ws['A4'] = '=站名&"　挂账对账单"'
    ws['A4'].font = F_SECTION
    rr = 5
    p = '选客户序'
    h_before = f'IF({p}=0,0,N(INDEX({r.wl("ar0")},{p}))-N(INDEX({r.wl("ap0")},{p}))+{party_bal(r, p, "(对账起-1)", "h")})'
    h_end = f'IF({p}=0,0,N(INDEX({r.wl("ar0")},{p}))-N(INDEX({r.wl("ap0")},{p}))+{party_bal(r, p, "对账止", "h")})'
    plain(ws, rr, 'A', '期初余额').font = F_TOTAL
    total(ws, rr, 'B', '=' + h_before, MONEY)
    plain(ws, rr, 'D', '="（"&TEXT(对账起-1,"yyyy-mm-dd")&" 以前欠的；客户类型："&IF(选客户序=0,"",INDEX(' + r.wl('kind') + ',MAX(1,选客户序)))&"）"')
    ROWS['gzd_open'] = rr
    # 本期加油
    rr += 2
    section(ws, rr, '本期加油（挂账登记）')
    heads(ws, rr + 1, 'A', ['日期', '油品／商品', '数量', '单价', '金额', '优惠', '应收', '车号／加油人', '备注'], height=24)
    g0 = rr + 2
    ga = r.ga
    for k in range(1, NG_LIST + 1):
        x = g0 + k - 1
        helper(ws, x, 'K', f'=IFERROR(MATCH({k},cx_ga,0),0)', INT)
        i = f'$K{x}'
        g = lambda body: f'=IF({i}=0,"",{body})'
        e = lambda col_: f'INDEX({ga(col_)},{i})'
        plain(ws, x, 'A', g(e('date')), DATE)
        plain(ws, x, 'B', g(e('item') + '&""'))
        plain(ws, x, 'C', g(f'N({e("qty")})'), QTY)
        plain(ws, x, 'D', g(f'N({e("price_u")})'), '0.00')
        plain(ws, x, 'E', g(f'N({e("amt")})'), MONEY)
        plain(ws, x, 'F', g(f'N({e("disc")})'), MONEY)
        plain(ws, x, 'G', g(f'N({e("due")})'), MONEY)
        plain(ws, x, 'H', g(e('car') + '&""'))
        plain(ws, x, 'I', g(e('note') + '&""'))
    ws.column_dimensions['K'].hidden = True
    gt = g0 + NG_LIST
    total(ws, gt, 'A', '小计')
    for cc in 'CEFG':
        total(ws, gt, cc, f'=SUM({cc}{g0}:{cc}{gt - 1})', QTY if cc == 'C' else MONEY)
    plain(ws, gt + 1, 'A', f'=IF(MAX(cx_ga)>{NG_LIST},"挂账超过 {NG_LIST} 笔，只列前 {NG_LIST} 笔（小计不全，期末余额是对的）","")').font = F_HELPER
    # 本期回款
    rr = gt + 3
    section(ws, rr, '本期回款（资金流水）')
    heads(ws, rr + 1, 'A', ['日期', '账户', '收支类别', '摘要', '回款（负数＝退给客户）', '', '', '凭证号', '备注'], height=24)
    z0 = rr + 2
    zj = r.zj
    for k in range(1, NZ_LIST + 1):
        x = z0 + k - 1
        helper(ws, x, 'K', f'=IFERROR(MATCH({k},cx_zj,0),0)', INT)
        i = f'$K{x}'
        g = lambda body: f'=IF({i}=0,"",{body})'
        e = lambda col_: f'INDEX({zj(col_)},{i})'
        plain(ws, x, 'A', g(e('date')), DATE)
        plain(ws, x, 'B', g(e('acct') + '&""'))
        plain(ws, x, 'C', g(e('cat') + '&""'))
        plain(ws, x, 'D', g(e('memo') + '&""'))
        plain(ws, x, 'E', g(f'N({e("inc")})-N({e("out")})'), MONEY)
        plain(ws, x, 'H', g(e('vno') + '&""'))
        plain(ws, x, 'I', g(e('note') + '&""'))
    zt = z0 + NZ_LIST
    total(ws, zt, 'A', '小计')
    total(ws, zt, 'E', f'=SUM(E{z0}:E{zt - 1})', MONEY)
    plain(ws, zt + 1, 'A', f'=IF(MAX(cx_zj)>{NZ_LIST},"回款超过 {NZ_LIST} 笔，只列前 {NZ_LIST} 笔","")').font = F_HELPER
    # 核销
    rr = zt + 3
    section(ws, rr, '本期核销（其他调整：挂账核销是减少，应付核销是增加）')
    heads(ws, rr + 1, 'A', ['日期', '类型', '金额', '摘要'], height=24)
    t0 = rr + 2
    tz = r.tz
    for k in range(1, NT_LIST + 1):
        x = t0 + k - 1
        helper(ws, x, 'K', f'=IFERROR(MATCH({k},cx_tz,0),0)', INT)
        i = f'$K{x}'
        g = lambda body: f'=IF({i}=0,"",{body})'
        e = lambda col_: f'INDEX({tz(col_)},{i})'
        plain(ws, x, 'A', g(e('date')), DATE)
        plain(ws, x, 'B', g(e('type') + '&""'))
        plain(ws, x, 'C', g(f'IF(N({e("t_i")})=3,-1,1)*N({e("amt")})'), MONEY)
        plain(ws, x, 'D', g(e('memo') + '&""'))
    tt = t0 + NT_LIST
    total(ws, tt, 'A', '小计')
    total(ws, tt, 'C', f'=SUM(C{t0}:C{tt - 1})', MONEY)
    rr = tt + 2
    plain(ws, rr, 'A', '期末余额').font = F_TOTAL
    total(ws, rr, 'B', '=' + h_end, MONEY)
    plain(ws, rr, 'D', '="（"&TEXT(对账止,"yyyy-mm-dd")&"；正数＝客户欠我们，负数＝预付还没加完）"')
    plain(ws, rr + 1, 'A', '大写').font = F_TOTAL
    plain(ws, rr + 1, 'B', f'=IF(B{rr}<0,"预付余额","")&IF(ROUND(ABS(B{rr}),2)=0,"零元整",TEXT(INT(ABS(B{rr})),"[DBNum2][$-804]0")&"元"'
                            f'&IF(MOD(ROUND(ABS(B{rr})*100,0),100)=0,"整",TEXT(INT(MOD(ROUND(ABS(B{rr})*100,0),100)/10),"[DBNum2][$-804]0")&"角"'
                            f'&TEXT(MOD(ROUND(ABS(B{rr})*100,0),10),"[DBNum2][$-804]0")&"分"))')
    ws.merge_cells(start_row=rr + 1, start_column=2, end_row=rr + 1, end_column=7)
    plain(ws, rr + 2, 'A', '核对：期初＋加油－回款＋核销－期末（应为 0）').font = F_HELPER
    total(ws, rr + 2, 'G', f'=ROUND(B{ROWS["gzd_open"]}+G{gt}-E{zt}+C{tt}-B{rr},2)', MONEY)
    plain(ws, rr + 4, 'A', '客户签字：').font = F_TOTAL
    plain(ws, rr + 4, 'E', '加油站：').font = F_TOTAL
    plain(ws, rr + 4, 'F', '=站名')
    ROWS['gzd'] = dict(g0=g0, gt=gt, z0=z0, zt=zt, t0=t0, tt=tt, end=rr, chk=rr + 2)
    lined_rows(ws, g0, gt - 1, 1, 9)
    lined_rows(ws, z0, zt - 1, 1, 9)
    ws.print_area = f'A1:I{rr + 4}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def lined_rows(ws, r0, r1, c0, c1):
    """listing rows: no borders on the unused (blank) rows when printed — borders come from conditional formatting on used rows"""
    from openpyxl.styles import Border
    from openpyxl.formatting.rule import FormulaRule
    for rr in range(r0, r1 + 1):
        for cc in range(c0, c1 + 1):
            ws.cell(rr, cc).border = Border()
    ws.conditional_formatting.add(f'{CL(c0)}{r0}:{CL(c1)}{r1}', FormulaRule(formula=[f'$A{r0}<>""'], border=BORDER))


# ===================================================================================== 往来余额
def build_wly(ws, r):
    title(ws, '往来余额（所有往来单位：年初、月末）', 'H')
    note(ws, '货款＝挂账、油款、货款、员工垫付的报销（正数＝对方欠我们，负数＝我们欠对方）；其他往来＝借来借去、个人使用（同样正数＝对方欠我们）。'
             '投资人的（法人加油记账不付款）在资产负债表的投资人往来。只列有余额的单位。', 'H', height=44)
    ws['A3'] = '=站名&"　"&月份名&"末"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['往来单位', '类型', '年初货款', '年初其他往来', '月末货款', '月末其他往来', '月末合计', '说明'], height=30)
    widths(ws, {'A': 26, 'B': 9, 'C': 13, 'D': 13, 'E': 13, 'F': 13, 'G': 13, 'H': 26})
    ws.freeze_panes = 'B6'
    for k in range(1, NW_LIST + 1):
        x = 5 + k
        helper(ws, x, 'J', f'=IFERROR(MATCH({k},cx_wd,0),0)', INT)
        i = f'$J{x}'
        g = lambda body: f'=IF({i}=0,"",{body})'
        plain(ws, x, 'A', g('INDEX(wd_name,{0})'.format(i)))
        plain(ws, x, 'B', g(f'INDEX({r.wl("kind")},{i})&""'))
        plain(ws, x, 'C', g(f'INDEX(wd_h0,{i})'), MONEY)
        plain(ws, x, 'D', g(f'INDEX(wd_o0,{i})'), MONEY)
        plain(ws, x, 'E', g(f'INDEX(wd_h1,{i})'), MONEY)
        plain(ws, x, 'F', g(f'INDEX(wd_o1,{i})'), MONEY)
        plain(ws, x, 'G', g(f'E{x}+F{x}'), MONEY)
        plain(ws, x, 'H', g(f'IF(B{x}="投资人","所有者权益（投资人往来）",IF(G{x}>0,"对方欠我们",IF(G{x}<0,"我们欠对方","")))'))
    ws.column_dimensions['J'].hidden = True
    xt = 6 + NW_LIST
    total(ws, xt, 'A', '合计')
    for cc in 'CDEFG':
        total(ws, xt, cc, f'=SUM({cc}6:{cc}{xt - 1})', MONEY)
    plain(ws, xt + 1, 'A', f'=IF(MAX(cx_wd)>{NW_LIST},"有余额的单位超过 {NW_LIST} 个，只列前 {NW_LIST} 个","")').font = F_HELPER
    ROWS['wly'] = (6, xt)
    ws.print_area = f'A1:H{xt}'


# ===================================================================================== 费用分析
def build_fyf(ws, r):
    title(ws, '费用分析（每个月；摊销后的）', 'N')
    note(ws, '上面按利润表的费用项目，下面按收支类别（资金流水、费用登记的费用类，含摊销）。一次付的保险、检测费、应急预案、预交网费按摊销月数分到每个月；'
             '工资按员工表计提。手续费含营业款到账扣的。', 'N', height=40)
    ws['A3'] = '=站名&"　"&选年&"年（截至"&选月&"月）"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['费用项目'] + [None] * 12 + ['本年累计'], height=26)
    months_head(ws, 5, 'B')
    widths(ws, dict({'A': 22, 'N': 13}, **{CL(2 + i): 11 for i in range(12)}))
    ws.freeze_panes = 'B6'
    items = [(it, f'md_x{i}') for i, it in enumerate(EXP_ITEMS)] + [('财务费用（手续费－利息收入）', 'md_fin')]
    for i, (lab, name) in enumerate(items):
        x = 6 + i
        plain(ws, x, 'A', lab)
        for m in range(1, 13):
            plain(ws, x, CL(1 + m), f'=IF(OR({m}>选月,年初j+{m - 1}<0),"",{md(name, f"年初j+{m - 1}")})', MONEY)
        plain(ws, x, 'N', '=' + md_sum(name, '年初j', '本月j'), MONEY)
    xt = 6 + len(items)
    total(ws, xt, 'A', '合计')
    for m in range(1, 14):
        cc = CL(1 + m)
        total(ws, xt, cc, f'=IF(COUNT({cc}6:{cc}{xt - 1})=0,"",SUM({cc}6:{cc}{xt - 1}))', MONEY)
    ROWS['fyf_item'] = (6, xt)
    # 按收支类别
    rr = xt + 2
    section(ws, rr, '按收支类别（费用、资产购置类；含摊销）')
    heads(ws, rr + 1, 'A', ['收支类别'] + [None] * 12 + ['本年累计'], height=26)
    months_head(ws, rr + 1, 'B')
    c0 = rr + 2
    zj, fy = r.zj, r.fy
    for i in range(1, N_LB + 1):
        x = c0 + i - 1
        plain(ws, x, 'A', f'=IF(OR(INDEX({r.lb("typ_u")},{i})="费用",INDEX({r.lb("typ_u")},{i})="资产购置"),INDEX({r.lb("name")},{i})&"","")')
        for m in range(1, 13):
            sq = f'(年初序+{m - 1})'
            am = (f'SUMIFS({zj("mon")},{zj("cat_i")},{i},{zj("s")},"<="&{sq},{zj("e")},">="&{sq})+SUMIFS({zj("tail")},{zj("cat_i")},{i},{zj("e")},{sq})'
                  f'+SUMIFS({fy("mon")},{fy("cat_i")},{i},{fy("s")},"<="&{sq},{fy("e")},">="&{sq})+SUMIFS({fy("tail")},{fy("cat_i")},{i},{fy("e")},{sq})')
            plain(ws, x, CL(1 + m), f'=IF(OR($A{x}="",{m}>选月,{sq}<开账序),"",{am})', MONEY)
        plain(ws, x, 'N', f'=IF($A{x}="","",SUM(B{x}:M{x}))', MONEY)
    ct = c0 + N_LB
    total(ws, ct, 'A', '合计')
    for m in range(1, 14):
        cc = CL(1 + m)
        total(ws, ct, cc, f'=SUM({cc}{c0}:{cc}{ct - 1})', MONEY)
    plain(ws, ct + 1, 'A', '（按类别的合计不含工资计提、赠品领用、本站自用油、营业款手续费、期初待摊，所以比上面少）').font = F_HELPER
    ROWS['fyf_cat'] = (c0, ct)
    ws.print_area = f'A1:N{xt}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 摊销明细
def build_txm(ws, r):
    title(ws, '摊销明细（一次付了、分几个月进费用的；设备折旧）', 'L')
    note(ws, '摊销月数＞1 的费用（资金流水、费用登记）、资产购置、开账时的期初待摊。每月摊＝金额÷月数（分以下的尾差放最后一个月），从所属月份（空＝付款月）开始摊；'
             '本年摊销＝今年 1 月到首页月份，累计已摊＝到首页月底，未摊余额在资产负债表的待摊费用（设备是固定资产）。', 'L', height=44)
    ws['A3'] = '=站名&"　"&月份名&"末"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['来源', '日期', '收支类别', '摘要', '利润表项目', '金额', '起摊月', '月数', '每月摊', '本年摊销', '累计已摊', '未摊余额'], height=30)
    widths(ws, {'A': 9, 'B': 11, 'C': 12, 'D': 28, 'E': 11, 'F': 12, 'G': 9, 'H': 6, 'I': 11, 'J': 12, 'K': 12, 'L': 12})
    ws.freeze_panes = 'C6'
    zj, fy = r.zj, r.fy

    def amort_to(mon, tail, s, e, upto):
        """amortized from s to min(e, upto)"""
        n = f'MAX(0,MIN({e},{upto})-{s}+1)'
        return f'({mon})*{n}+IF({upto}>={e},{tail},0)'

    x = 6
    for src, cnt, n_, fn, sh in (('资金流水', 'cx_amz', NA_Z, zj, ZJ), ('费用登记', 'cx_amf', NA_F, fy, FY)):
        for k in range(1, n_ + 1):
            helper(ws, x, 'N', f'=IFERROR(MATCH({k},{cnt},0),0)', INT)
            i = f'$N{x}'
            g = lambda body: f'=IF({i}=0,"",{body})'
            e = lambda col_: f'INDEX({fn(col_)},{i})'
            amt = f'(N({e("out")})-N({e("inc")}))' if sh == ZJ else f'N({e("amt")})'
            plain(ws, x, 'A', g(f'"{src}"'))
            plain(ws, x, 'B', g(e('date')), DATE)
            plain(ws, x, 'C', g(e('cat') + '&""'))
            plain(ws, x, 'D', g(e('memo') + '&""'))
            plain(ws, x, 'E', g(e('item') + '&""'))
            plain(ws, x, 'F', g(amt), MONEY)
            s_, e_ = e('s'), e('e')
            plain(ws, x, 'G', g(f'INT({s_}/12)&"-"&TEXT(MOD({s_},12)+1,"00")'))
            plain(ws, x, 'H', g(f'N({e("am")})'), INT)
            plain(ws, x, 'I', g(f'N({e("mon")})'), MONEY)
            mon, tail = f'N({e("mon")})', f'N({e("tail")})'
            plain(ws, x, 'J', g(f'{amort_to(mon, tail, s_, e_, "本月序")}-{amort_to(mon, tail, s_, e_, "年初序-1")}'), MONEY)
            plain(ws, x, 'K', g(amort_to(mon, tail, s_, e_, '本月序')), MONEY)
            plain(ws, x, 'L', g(f'F{x}-K{x}'), MONEY)
            x += 1
    for k in range(1, N_DT + 1):
        g = lambda body: f'=IF(N(INDEX(mdt_amt,{k}))=0,"",{body})'
        e = lambda col_: f'INDEX(mdt_{col_},{k})'
        plain(ws, x, 'A', g('"期初待摊"'))
        plain(ws, x, 'B', g('开账日'), DATE)
        plain(ws, x, 'C', None)
        plain(ws, x, 'D', g(f'INDEX({r.dt("name")},{k})&""'))
        plain(ws, x, 'E', g(f'INDEX({r.dt("item")},{k})&""'))
        plain(ws, x, 'F', g(e('amt')), MONEY)
        plain(ws, x, 'G', g(f'INT({e("s")}/12)&"-"&TEXT(MOD({e("s")},12)+1,"00")'))
        plain(ws, x, 'H', g(f'{e("e")}-{e("s")}+1'), INT)
        plain(ws, x, 'I', g(e('mon')), MONEY)
        plain(ws, x, 'J', g(f'{amort_to(e("mon"), e("tail"), e("s"), e("e"), "本月序")}-{amort_to(e("mon"), e("tail"), e("s"), e("e"), "年初序-1")}'),
              MONEY)
        plain(ws, x, 'K', g(amort_to(e('mon'), e('tail'), e('s'), e('e'), '本月序')), MONEY)
        plain(ws, x, 'L', g(f'F{x}-K{x}'), MONEY)
        x += 1
    ws.column_dimensions['N'].hidden = True
    total(ws, x, 'A', '合计')
    for cc in 'FJKL':
        total(ws, x, cc, f'=SUM({cc}6:{cc}{x - 1})', MONEY)
    plain(ws, x + 1, 'A', f'=IF(OR(MAX(cx_amz)>{NA_Z},MAX(cx_amf)>{NA_F}),"摊销的项目太多，只列了前面的（资金流水 {NA_Z} 笔、费用登记 {NA_F} 笔）","")').font = F_HELPER
    ROWS['txm'] = (6, x)
    lined_rows(ws, 6, x - 1, 1, 12)
    ws.print_area = f'A1:L{x}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 工资汇总
def build_gzh(ws, r):
    title(ws, '工资汇总（员工表每月计提，资金流水「发工资」冲掉）', 'P')
    note(ws, '应发＝员工表的月工资（起薪月份～止薪月份）；已发＝资金流水「发工资」选这个员工的，按所属月份（营业日期／所属月份那一格，空＝付钱的月份）放在那个月；'
             '欠的工资＝开账时欠的＋开账以来应发－已发（到首页月底付的）。没选员工的发工资在最下面一行。', 'P', height=44)
    ws['A3'] = '=站名&"　"&选年&"年（截至"&选月&"月）"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['员工', '月工资', '本年应发', '本年已发', '月底欠的工资'] + [None] * 12, height=30)
    for m in range(1, 13):
        h = head(ws, 5, CL(5 + m), f'{m}月已发')
    widths(ws, dict({'A': 12, 'B': 10, 'C': 12, 'D': 12, 'E': 13}, **{CL(6 + i): 10 for i in range(12)}))
    ws.freeze_panes = 'B6'
    zj = r.zj
    pw = lambda nm_, crit: (f'SUMIFS({zj("out")},{zj("type")},"发工资",{zj("party")},{nm_},{crit},{zj("ok")},1)'
                            f'-SUMIFS({zj("inc")},{zj("type")},"发工资",{zj("party")},{nm_},{crit},{zj("ok")},1)')
    for i in range(1, N_EMP + 1):
        x = 5 + i
        nm_ = f'$A{x}'
        g = lambda body: f'=IF({nm_}="","",{body})'
        plain(ws, x, 'A', f'=INDEX({r.emp("name")},{i})&""')
        plain(ws, x, 'B', g(f'N(INDEX({r.emp("wage")},{i}))'), MONEY)
        s_, e_ = f'INDEX({r.emp("s")},{i})', f'INDEX({r.emp("e")},{i})'
        n_year = f'MAX(0,MIN({e_},本月序)-MAX({s_},年初序,开账序)+1)'
        n_all = f'MAX(0,MIN({e_},本月序)-MAX({s_},开账序)+1)'
        plain(ws, x, 'C', g(f'B{x}*{n_year}'), MONEY)
        plain(ws, x, 'D', g(pw(nm_, f'{zj("bym")},">="&年初月,{zj("bym")},"<="&本月')), MONEY)
        plain(ws, x, 'E', g(f'N(INDEX({r.emp("owe")},{i}))+B{x}*{n_all}-({pw(nm_, zj("date") + ",\"<=\"&月末")})'), MONEY)
        for m in range(1, 13):
            plain(ws, x, CL(5 + m), g(f'IF({m}>选月,"",{pw(nm_, zj("bym") + "," + "选年*100+" + str(m))})'), MONEY)
    x = 6 + N_EMP
    plain(ws, x, 'A', '（没选员工）')
    unk = lambda crit: (f'SUMIFS({zj("out")},{zj("type")},"发工资",{zj("party_i")},0,{crit},{zj("ok")},1)'
                        f'-SUMIFS({zj("inc")},{zj("type")},"发工资",{zj("party_i")},0,{crit},{zj("ok")},1)')
    plain(ws, x, 'D', '=' + unk(f'{zj("bym")},">="&年初月,{zj("bym")},"<="&本月'), MONEY)
    plain(ws, x, 'E', f'=-({unk(zj("date") + ",\"<=\"&月末")})', MONEY)
    xt = x + 1
    total(ws, xt, 'A', '合计')
    for cc in ['C', 'D', 'E'] + [CL(5 + m) for m in range(1, 13)]:
        total(ws, xt, cc, f'=SUM({cc}6:{cc}{x})', MONEY)
    ROWS['gzh'] = (6, xt)
    ws.print_area = f'A1:Q{xt}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 税费测算
SF_LINES = [
    ('含税销售（营业收入）', 'rev', MONEY),
    ('计税销售额（不含税；申报的或估算）', 'e_taxable', MONEY),
    ('销项税额', 'e_out', MONEY),
    ('进项税额（油品进货专票，或申报的）', 'e_in', MONEY),
    ('进项税额转出', 'e_xfer', MONEY),
    ('上期留抵', 'e_cp', MONEY),
    ('应纳增值税（估算）', 'e_vat', MONEY),
    ('期末留抵', 'e_cr', MONEY),
    ('附加税费（估算）', 'e_sur', MONEY),
]


def build_sfc(ws, r):
    title(ws, '税费测算（增值税留抵、应纳估算；跟实缴对比）', 'N')
    note(ws, '销项＝计税销售额×税率（税费申报填了的用申报数；没填的：基础资料选「按全部销售计税」＝含税销售÷(1+税率)，否则算 0）；进项＝当月油品进货的专票进项税'
             '（或申报数）；应纳＝销项－进项＋转出－上期留抵，不够抵的留到下个月；附加＝应纳×（城建＋教育＋地方教育＋其他附加）。下面是资金流水「税费」按所属月份的实缴，'
             '最下面是估算－实缴的差。基础资料的税金口径选「估算」时，利润表的增值税、附加按这里的估算数。', 'N', height=56)
    ws['A3'] = '=站名&"　"&选年&"年"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['项目'] + [None] * 12 + ['本年合计'], height=26)
    months_head(ws, 5, 'B')
    widths(ws, dict({'A': 36, 'N': 13}, **{CL(2 + i): 11 for i in range(12)}))
    ws.freeze_panes = 'B6'
    rows = {}
    x = 6
    for lab, key, fm in SF_LINES:
        plain(ws, x, 'A', lab)
        for m in range(1, 13):
            plain(ws, x, CL(1 + m), f'=IF(OR({m}>选月,年初j+{m - 1}<0),"",{md("md_" + key, f"年初j+{m - 1}")})', fm)
        if key in ('e_cp', 'e_cr'):
            plain(ws, x, 'N', None)
        else:
            plain(ws, x, 'N', '=' + md_sum('md_' + key, '年初j', '本月j'), fm)
        rows[key] = x
        x += 1
    x += 1
    section(ws, x, '实缴（资金流水「税费」，按所属月份）')
    x += 1
    a0 = x
    for i, kd in enumerate(TAX_KINDS):
        plain(ws, x, 'A', kd)
        for m in range(1, 13):
            plain(ws, x, CL(1 + m), f'=IF(OR({m}>选月,年初j+{m - 1}<0),"",{md(f"md_a{i}", f"年初j+{m - 1}")})', MONEY)
        plain(ws, x, 'N', '=' + md_sum(f'md_a{i}', '年初j', '本月j'), MONEY)
        rows['a_' + kd] = x
        x += 1
    total(ws, x, 'A', '实缴合计')
    for m in range(1, 14):
        cc = CL(1 + m)
        total(ws, x, cc, f'=IF(COUNT({cc}{a0}:{cc}{x - 1})=0,"",SUM({cc}{a0}:{cc}{x - 1}))', MONEY)
    x += 2
    total(ws, x, 'A', '增值税＋附加：估算－实缴')
    for m in range(1, 14):
        cc = CL(1 + m)
        total(ws, x, cc, f'=IF({cc}{rows["e_vat"]}="","",{cc}{rows["e_vat"]}+{cc}{rows["e_sur"]}-{cc}{rows["a_增值税"]}-{cc}{rows["a_附加税费"]})',
              MONEY)
    rows['diff'] = x
    ROWS['sfc'] = rows
    ws.print_area = f'A1:N{x}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 使用说明
def build_sm(ws, r):
    from guide80 import GUIDE
    title(ws, '使用说明（加油站帐套：录入本＋报表本）', 'B')
    widths(ws, {'A': 16, 'B': 120})
    x = 3
    for head_, body in GUIDE:
        if head_:
            section(ws, x, head_)
            x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(16, 16 * (1 + len(line) // 70))
            x += 1
        x += 1
