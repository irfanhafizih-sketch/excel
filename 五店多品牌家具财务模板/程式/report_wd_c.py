"""报表本: 品牌库存周转、供应商往来、供应商对账单、费用汇总、资金汇总、经营分析（图表）、结转、使用说明、首页."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.chart import BarChart, LineChart, PieChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout_wd import *
from calc_wd import esc, tr, chooser
from rbase_wd import *
from ledger_wd import (KCC, WLC, ZHC, YDC, NB, NS, N_DW, N_FY, kc_at, kc_sum, ysum, yrange, ycum, WLD, QJ, qj)
import guide_wd as G

N_STMT = 40 if SMALL else 300


# ---------------------------------------------------------------- 品牌库存周转
def build_kcz(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'O'
    top(ws, '各品牌库存余额及周转', last,
        '库存按品牌算金额（两个仓库合计）：期初＋进货－退货－销售成本±库存调整＝期末。平均库存＝(期初＋期末)÷2；周转次数＝本期销售成本÷平均库存；周转天数＝本期天数÷'
        '周转次数（越小卖得越快）；库存可卖月数＝期末库存÷本期每月平均销售成本。' + ('下面③跟系统导出的库存余额核对。' if B else ''), note_h=48)
    section(ws, 3, '① 本期', 1)
    hd = ['品牌', '期初库存', '进货', '退货', '实际进货', '销售成本', '库存调整', '期末库存', '平均库存', '周转次数', '周转天数', '库存占比',
          '库存可卖月数']
    heads(ws, 4, 'A', hd, height=40)
    months = f'MAX(1,末序-起序+1)'
    for b in range(1, NB + 1):
        x = 4 + b
        auto(ws, x, 'A', f'=INDEX(lb_brand,{b})&""')
        blank = f'AND(A{x}="",ABS({kc_at("end", b, "末序")})<0.005,ABS({kc_at("end", b, "起前序")})<0.005)'
        vals = [('B', kc_at('end', b, '起前序'), MONEY), ('C', kc_sum('buy', b, '起序', '末序'), MONEY),
                ('D', kc_sum('ret', b, '起序', '末序'), MONEY), ('E', f'C{x}-D{x}', MONEY), ('F', kc_sum('cogs', b, '起序', '末序'), MONEY),
                ('G', kc_sum('adj', b, '起序', '末序'), MONEY), ('H', kc_at('end', b, '末序'), MONEY), ('I', f'(B{x}+H{x})/2', MONEY),
                ('J', div(f'F{x}', f'I{x}'), TIMES), ('K', f'IF(N(J{x})>0,期间天数/J{x},"")', DAYS),
                ('L', div(f'H{x}', f'$H${5 + NB}'), RATE), ('M', f'IF(F{x}>0,H{x}/(F{x}/{months}),"")', '0.0"个月"')]
        for col_, v, fmt in vals:
            auto(ws, x, col_, f'=IF({blank},"",{v})', fmt)
    xt = 5 + NB
    lined(ws, f'A5:M{xt - 1}', '$B5<>""')
    total(ws, xt, 'A', '合计')
    for c in 'BCDEFGHI':
        total(ws, xt, c, f'=SUM({c}5:{c}{xt - 1})', MONEY)
    total(ws, xt, 'J', f'={div(f"F{xt}", f"I{xt}")}', TIMES)
    total(ws, xt, 'K', f'=IF(N(J{xt})>0,期间天数/J{xt},"")', DAYS)
    total(ws, xt, 'L', f'={div(f"H{xt}", f"H{xt}")}', RATE)
    total(ws, xt, 'M', f'=IF(F{xt}>0,H{xt}/(F{xt}/{months}),"")', '0.0"个月"')
    cf_bad(ws, f'H5:H{xt}', 'AND(ISNUMBER(H5),H5<-0.005)')
    xc = xt + 1
    plain(ws, xc, 'A', '负库存的品牌（期末库存是负数：查期初库存、进货、销售成本）')
    auto(ws, xc, 'H', f'=COUNTIF(H5:H{xt - 1},"<-0.005")', INT)
    cf_bad(ws, f'H{xc}', f'H{xc}>0')
    r = xc + 2
    section(ws, r, '② 这一年每个月月底的库存', 1)
    heads(ws, r + 1, 'A', ['品牌'] + [f'{i}月' for i in range(1, 13)], height=24)
    for b in range(1, NB + 1):
        x = r + 1 + b
        auto(ws, x, 'A', f'=INDEX(lb_brand,{b})&""')
        for i in range(1, 13):
            m = ym(i)
            auto(ws, x, CL(1 + i), f'=IF(AND(A{x}<>"",{m}>=0,{m}<={N_MON}),{kc_at("end", b, m)},"")', MONEY)
    x = r + 2 + NB
    lined(ws, f'A{r + 2}:M{x - 1}', f'$A{r + 2}<>""')
    total(ws, x, 'A', '合计')
    for i in range(1, 13):
        total(ws, x, CL(1 + i), f'=SUM({CL(1 + i)}{r + 2}:{CL(1 + i)}{x - 1})', MONEY)
    ROWS['kcz'] = dict(first=5, total=xt, neg=xc, month0=r + 2)
    if B:
        r = x + 2
        section(ws, r, '③ 跟系统导出的库存余额核对（最近一次贴的、截止月底以前的）', 1)
        helper(ws, r, 'O', f'=IF(COUNTIFS(kc_sysany,">0",kc_m,"<="&末序)=0,-1,_xlfn.MAXIFS(kc_m,kc_sysany,">0",kc_m,"<="&末序))', INT)
        snap = f'$O${r}'
        plain(ws, r + 1, 'A', '=IF(' + snap + '<0,"还没有贴系统的库存余额","库存日期："&TEXT(EDATE(开账日期,' + snap + ')-1,"yyyy-mm-dd"))')
        heads(ws, r + 2, 'A', ['品牌', '系统库存', '账上库存（那个月底）', '差额（账上－系统）'], height=30)
        for b in range(1, NB + 1):
            xx = r + 2 + b
            auto(ws, xx, 'A', f'=INDEX(lb_brand,{b})&""')
            auto(ws, xx, 'B', f'=IF({snap}<0,"",{kc_at("sys", b, snap)})', MONEY)
            auto(ws, xx, 'C', f'=IF({snap}<0,"",{kc_at("end", b, snap)})', MONEY)
            auto(ws, xx, 'D', f'=IF({snap}<0,"",C{xx}-B{xx})', MONEY)
        xx = r + 3 + NB
        total(ws, xx, 'A', '合计')
        for c in 'BCD':
            total(ws, xx, c, f'=SUM({c}{r + 3}:{c}{xx - 1})', MONEY)
        cf_bad(ws, f'D{r + 3}:D{xx}', f'ABS(N(D{r + 3}))>0.005')
        ws.column_dimensions['O'].hidden = True
        ROWS['kcz']['sys'] = dict(first=r + 3, total=xx, snap=r)
    widths(ws, {'A': 14, 'B': 14, 'C': 13, 'D': 12, 'E': 13, 'F': 14, 'G': 12, 'H': 14, 'I': 14, 'J': 10, 'K': 10, 'L': 9, 'M': 11})
    for i in range(1, 13):
        d = ws.column_dimensions[CL(1 + i)]
        d.width = max(d.width or 0, 13)
    ws.freeze_panes = 'B5'
    landscape(ws)


# ---------------------------------------------------------------- 供应商往来
TYPES_ALL = UNIT_TYPES


def build_gyw(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    top(ws, '供应商应付、预付及其他往来', 'M',
        '货款：期初欠款＋本期进货－本期退货－本期付款＋本期退款＝期末欠款（正＝我们欠他＝应付，负＝预付给他）。其他往来（押金、借支、计提的工资、欠的税…）：'
        '正＝他欠我们（其他应收），负＝我们欠他（其他应付）。只列有余额或本期有往来的。', note_h=48)
    cols = [('A', '往来单位', lambda i: f'INDEX(wl_name,{i})&""', GEN, False),
            ('B', '类型', lambda i: f'IF(INDEX(wl_tcode,{i})>0,{chooser(TYPES_ALL, f"INDEX(wl_tcode,{i})")},"")', GEN, False),
            ('C', '期初欠款', lambda i: f'-INDEX(wl_hS,{i})', MONEY, True),
            ('D', '本期进货', lambda i: f'INDEX(wl_buyP,{i})', MONEY, True),
            ('E', '本期退货', lambda i: f'INDEX(wl_retP,{i})', MONEY, True),
            ('F', '本期付款', lambda i: f'INDEX(wl_payP,{i})', MONEY, True),
            ('G', '本期退款', lambda i: f'INDEX(wl_refP,{i})', MONEY, True),
            ('H', '期末欠款', lambda i: f'-INDEX(wl_hE,{i})', MONEY, True),
            ('I', '其中应付', lambda i: f'MAX(0,-INDEX(wl_hE,{i}))', MONEY, True),
            ('J', '其中预付', lambda i: f'MAX(0,INDEX(wl_hE,{i}))', MONEY, True),
            ('K', '其他往来期末（正＝他欠我们）', lambda i: f'INDEX(wl_oE,{i})', MONEY, True),
            ('L', '其他应收', lambda i: f'MAX(0,INDEX(wl_oE,{i}))', MONEY, True),
            ('M', '其他应付', lambda i: f'MAX(0,-INDEX(wl_oE,{i}))', MONEY, True)]
    table(ws, 4, cols, N_DW + 1, 'wl_cfl', 'N')
    print_rows(ws, GYW, 'M', 'N3', f'=MAX(6,5+MIN({N_DW + 1},MAX(wl_cfl)))', 5 + N_DW + 1)
    ROWS['gyw'] = dict(total=5, first=6)
    widths(ws, {'A': 20, 'B': 8, 'C': 14, 'D': 14, 'E': 12, 'F': 14, 'G': 12, 'H': 14, 'I': 14, 'J': 13, 'K': 15, 'L': 13, 'M': 13})
    ws.freeze_panes = 'B6'
    landscape(ws)


# ---------------------------------------------------------------- 供应商对账单
def build_gdz(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '=报_账套名称&" · 供应商对账单"', 'H')
    note(ws, 'B3 选供应商（空着＝第一个有往来的），D3、F3 填起止日期（空着＝开账到首页截止月底）。余额＝我们欠他的货款（负数＝预付给他的）。'
             '上面两行是期初和本期合计，下面一笔一笔按日期。', 'H', height=30)
    plain(ws, 3, 'A', '供应商')
    inp(ws, 3, 'B', None)
    plain(ws, 3, 'C', '起始日期')
    inp(ws, 3, 'D', None, DATE)
    plain(ws, 3, 'E', '截止日期')
    inp(ws, 3, 'F', None, DATE)
    d = DataValidation(type='list', formula1=f"'{WLD}'!${WLC['name']}${D0}:${WLC['name']}${D0 + N_DW}", allow_blank=True)
    d.showErrorMessage = False
    ws.add_data_validation(d)
    d.add('B3')
    names = [('选单位序', f'=IF(TRIM($B$3&"")="",IFERROR(MATCH(1,wl_fl,0),1),IFERROR(MATCH({esc(tr("$B$3"))},wl_name,0),0))', INT),
             ('选单位uq', f'=IF(选单位序={N_DW + 1},0,IF(选单位序=0,-1,选单位序))', INT),
             ('选单位名', '=IF(选单位序>0,INDEX(wl_name,选单位序)&"","（供应商对不上）")', None),
             ('单位起', '=IF(ISNUMBER($D$3),INT($D$3),开账日期)', DATE),
             ('单位止', '=IF(ISNUMBER($F$3),INT($F$3),期末日)', DATE)]
    for j, (n_, f, fmt) in enumerate(names):
        helper(ws, 2 + j, 'K', n_)
        helper(ws, 2 + j, 'L', f, fmt)
        nm(n_, f"'{GDZ}'!$L${2 + j}")
    ws.column_dimensions['K'].hidden = True
    ws.column_dimensions['L'].hidden = True
    auto(ws, 4, 'A', '="供应商："&选单位名&"（"&TEXT(单位起,"yyyy-mm-dd")&"～"&TEXT(单位止,"yyyy-mm-dd")&"）"')
    ws.merge_cells('A4:H4')
    heads(ws, 5, 'A', ['日期', '摘要', '单据号', '进货', '退货', '付款', '退款', '余额（我们欠他）'], height=30)
    xo, xt = 6, 7
    first = 10
    last = first + N_STMT - 1
    src = 'cg' if A else 'dr'
    plain(ws, xo, 'A', '期初')
    plain(ws, xo, 'B', '=TEXT(单位起,"yyyy-mm-dd")&" 以前"')
    auto(ws, xo, 'H', f'=-IF(选单位序>0,INDEX(wl_h0,选单位序),0)+SUM({src}_kgpre)+SUM(zj_kgpre)', MONEY)
    total(ws, xt, 'A', '本期合计')
    total(ws, xt, 'B', '=TEXT(单位起,"yyyy-mm-dd")&"～"&TEXT(单位止,"yyyy-mm-dd")')
    for c in 'DEFG':
        total(ws, xt, c, f'=SUM({c}{first}:{c}{last})', MONEY)
    total(ws, xt, 'H', f'=H{xo}+D{xt}-E{xt}-F{xt}+G{xt}', MONEY)
    plain(ws, xt + 1, 'A', '对账人：')
    plain(ws, xt + 1, 'E', '供应商确认：')
    warn_cell(ws, xt + 1, 'H', f'=IF(N(J{last})>0,"只列了前 {N_STMT} 笔","")')
    stmt_chain(ws, first, N_STMT, [f'{src}_kg', 'zj_kg'], 'J', ['M', 'N'])
    for t in range(N_STMT):
        x = first + t
        k = f'$J{x}'
        cash = f'MOD({k},100000)>=50000'
        row = f'(MOD({k},100000)-IF({cash},50000,0))'
        lrow = f'MOD({k},100000)'
        auto(ws, x, 'A', f'=IF({k}=0,"",INT({k}/100000))', DATE)
        cash_txt = f'IF(INDEX(zj_net,{row})<0,"付款 ","退款 ")&INDEX(lb_acc,MAX(1,INDEX(zj_aq,{row})))&" "&INDEX(zj_memo,{row})'
        if A:
            line_txt = (f'IF(AND(INDEX(cg_vb,{lrow})=0,INDEX(cg_vr,{lrow})>0),"退货 ","进货 ")'
                        f'&INDEX(lb_brand,MAX(1,INDEX(cg_bq,{lrow})))&""')
            buy = f'INDEX(cg_vb,{lrow})'
            ret = f'INDEX(cg_vr,{lrow})'
            no = f'INDEX(cg_no,{lrow})'
        else:
            dk = f'INDEX(dr_dkey,{lrow})'
            amt = f'SUMIFS(dr_va,dr_dkey,{esc(dk)})'
            line_txt = f'IF({amt}<0,"退货 ","进货 ")&INDEX(lb_brand,MAX(1,INDEX(dr_bq,{lrow})))&""'
            buy = f'MAX(0,{amt})'
            ret = f'MAX(0,-{amt})'
            no = f'IF(LEFT({dk},1)="@","",MID({dk},2,FIND("|",{dk}&"|")-2))'
        auto(ws, x, 'B', f'=IF({k}=0,"",IF({cash},{cash_txt},{line_txt}))')
        auto(ws, x, 'C', f'=IF(OR({k}=0,{cash}),"",{no})')
        auto(ws, x, 'D', f'=IF(OR({k}=0,{cash}),"",{buy})', MONEY)
        auto(ws, x, 'E', f'=IF(OR({k}=0,{cash}),"",{ret})', MONEY)
        auto(ws, x, 'F', f'=IF({k}=0,"",IF({cash},MAX(0,-INDEX(zj_net,{row})),""))', MONEY)
        auto(ws, x, 'G', f'=IF({k}=0,"",IF({cash},MAX(0,INDEX(zj_net,{row})),""))', MONEY)
        prev_bal = f'H{xo}' if t == 0 else f'N(H{x - 1})'
        auto(ws, x, 'H', f'=IF({k}=0,"",{prev_bal}+N(D{x})-N(E{x})-N(F{x})+N(G{x}))', MONEY)
    lined(ws, f'A{first}:H{last}', f'$J{first}>0')
    print_rows(ws, GDZ, 'H', 'L8', f'=MAX({xt + 1},{first - 1}+COUNTIF(J{first}:J{last},">0"))', last)
    ROWS['gdz'] = dict(open=xo, first=first, total=xt)
    widths(ws, {'A': 12, 'B': 34, 'C': 14, 'D': 14, 'E': 12, 'F': 14, 'G': 12, 'H': 17})
    landscape(ws)


# ---------------------------------------------------------------- 费用汇总
def build_fyh(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'O'
    top(ws, '费用汇总', last,
        '① 本期每一类费用在各店铺：资金流水、费用登记填了店铺（或订单号）的算那个店；只填了品牌的、店铺品牌都没填（公共）的各一栏。其他收入类是负数（冲减）。'
        '折旧按固定资产的店铺；库存盘盈盘亏报损、赠品按库存调整的店铺。② 这一年每个月。只列【基础资料】⑤里类型是费用、其他收入的类别。', note_h=48)
    section(ws, 3, '① 本期按店铺', 1)
    heads(ws, 4, 'A', ['费用类别', '利润表项目'] + [f'=INDEX(lb_shop,{s})&""' for s in range(1, NS + 1)] + ['只填了品牌的', '公共', '合计'],
          height=36)
    hc = CL(6 + NS)                                   # hidden: which item this row shows (1..N_CAT a 收支类别, then the three specials)
    spec_names = [SPECIAL[X_DEP], SPECIAL[X_ADJ], SPECIAL[X_GIFT]]
    spec_pl = ['管理费用、销售费用', '管理费用', '销售费用']
    kt = lambda pl, crit: f'SUMIFS(kt_cost,kt_pl,{pl},{crit},kt_mi,">="&起序,kt_mi,"<="&末序)'
    choose = lambda i, items: f'CHOOSE({i}-{N_CAT},' + ','.join(items) + ')'
    xt, f0 = 5, 6
    total(ws, xt, 'A', '合计')
    for c in range(3, 6 + NS):
        total(ws, xt, CL(c), f'=SUM({CL(c)}{f0}:{CL(c)}{f0 + N_FY - 1})', MONEY)
    for j in range(1, N_FY + 1):
        x = f0 + j - 1
        helper(ws, x, hc, f'=IFERROR(MATCH({j},lb_fyc,0),0)', INT)
        i = f'${hc}{x}'
        auto(ws, x, 'A', f'=IF({i}=0,"",IF({i}<={N_CAT},INDEX(lb_cat,{i})&"",{choose(i, [chr(34) + t + chr(34) for t in spec_names])}))')
        auto(ws, x, 'B', f'=IF({i}=0,"",IF({i}<={N_CAT},IF(INDEX(lb_cpl,{i})>0,{chooser(PL_ITEMS, f"INDEX(lb_cpl,{i})")},""),'
                         f'{choose(i, [chr(34) + t + chr(34) for t in spec_pl])}))')
        for s_ in range(1, NS + 1):
            items = [f'SUMIFS(zd_depP,zd_sq,{s_})', kt(P_ADM, f'kt_sq,{s_}'), kt(P_SELL, f'kt_sq,{s_}')]
            auto(ws, x, CL(2 + s_), f'=IF({i}=0,"",IF({i}<={N_CAT},{amt_se(i, s_)},{choose(i, items)}))', MONEY)
        items = ['0', kt(P_ADM, 'kt_sq,0,kt_bq,">0"'), kt(P_SELL, 'kt_sq,0,kt_bq,">0"')]
        auto(ws, x, CL(3 + NS), f'=IF({i}=0,"",IF({i}<={N_CAT},{amt_brand(i)},{choose(i, items)}))', MONEY)
        items = ['SUMIFS(zd_depP,zd_sq,0)', kt(P_ADM, 'kt_sq,0,kt_bq,0'), kt(P_SELL, 'kt_sq,0,kt_bq,0')]
        auto(ws, x, CL(4 + NS), f'=IF({i}=0,"",IF({i}<={N_CAT},{amt_pub(i)},{choose(i, items)}))', MONEY)
        auto(ws, x, CL(5 + NS), f'=IF(A{x}="","",SUM(C{x}:{CL(4 + NS)}{x}))', MONEY)
    lined(ws, f'A{f0}:{CL(5 + NS)}{f0 + N_FY - 1}', f'$A{f0}<>""')
    ws.column_dimensions[hc].hidden = True
    ROWS['fyh'] = dict(first=f0, total=xt, item=hc)
    r = f0 + N_FY + 1
    section(ws, r, '② 这一年每个月', 1)
    heads(ws, r + 1, 'A', ['费用类别', '利润表项目'] + [f'{i}月' for i in range(1, 13)] + ['合计'], height=24)
    xt2, f2 = r + 2, r + 3
    total(ws, xt2, 'A', '合计')
    for c in range(3, 16):
        total(ws, xt2, CL(c), f'=SUM({CL(c)}{f2}:{CL(c)}{f2 + N_FY - 1})', MONEY)
    for j in range(1, N_FY + 1):
        x = f2 + j - 1
        i = f'${hc}{f0 + j - 1}'
        auto(ws, x, 'A', f'=A{f0 + j - 1}')
        auto(ws, x, 'B', f'=B{f0 + j - 1}')
        for mi in range(1, 13):
            m = ym(mi)
            v = (f'SUMIFS(zj_em,zj_cq,{i},zj_ea,"<="&{m},zj_ez,">="&{m})+SUMIFS(fy_em,fy_cq,{i},fy_ea,"<="&{m},fy_ez,">="&{m})')
            items = [f'INDEX(yd_dep_s,{m})+INDEX(yd_dep_a,{m})', f'INDEX(yd_kt_a,{m})', f'INDEX(yd_kt_s,{m})']
            auto(ws, x, CL(2 + mi), f'=IF(OR({i}=0,{m}<1,{m}>{N_MON}),"",IF({i}<={N_CAT},{v},{choose(i, items)}))', MONEY)
        auto(ws, x, 'O', f'=IF(A{x}="","",SUM(C{x}:N{x}))', MONEY)
    lined(ws, f'A{f2}:O{f2 + N_FY - 1}', f'$A{f2}<>""')
    ROWS['fyh'].update(m_first=f2, m_total=xt2)
    print_rows(ws, FYH, last, f'{hc}2', f'=MAX({xt2},{f2 - 1}+MAX(lb_fyc))', f2 + N_FY - 1)
    widths(ws, {'A': 18, 'B': 11})
    for c in range(3, 6 + NS):
        ws.column_dimensions[CL(c)].width = 12
    ws.column_dimensions[CL(5 + NS)].width = 15
    ws.freeze_panes = 'C5'
    landscape(ws)


def amt_se(c, s):
    return f'SUMIFS(zj_pa,zj_cq,{c},zj_se,{s})+SUMIFS(fy_pa,fy_cq,{c},fy_se,{s})'


def amt_brand(c):
    return f'SUMIFS(zj_pa,zj_cq,{c},zj_se,0,zj_be,">0")+SUMIFS(fy_pa,fy_cq,{c},fy_se,0,fy_be,">0")'


def amt_pub(c):
    return f'SUMIFS(zj_pa,zj_cq,{c},zj_se,0,zj_be,0)+SUMIFS(fy_pa,fy_cq,{c},fy_se,0,fy_be,0)'


# ---------------------------------------------------------------- 资金汇总
def build_zjh(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    top(ws, '资金汇总', 'L', '① 每个账户本期的收入、支出、转入、转出（内部转账只算转入转出）。② 这一年每个月的收付款（按类型）和月底所有账户的钱。', note_h=30)
    section(ws, 3, '① 各账户', 1)
    heads(ws, 4, 'A', ['账户', '类型', '期初余额', '收入', '支出', '转入', '转出', '期末余额'], height=30)
    for a in range(1, N_ACC + 1):
        x = 4 + a
        z = lambda k: f'INDEX(zh_{k},{a})'
        show = f'INDEX(zh_ex,{a})=1'
        auto(ws, x, 'A', f'=IF({show},{z("name")}&"","")')
        auto(ws, x, 'B', f'=IF(AND({show},{z("type")}>0),{chooser(ACC_TYPES, z("type"))},"")')
        for col_, v in (('C', z('bS')), ('D', z('incP')), ('E', z('expP')), ('F', z('tinP')), ('G', z('toutP')), ('H', z('bE'))):
            auto(ws, x, col_, f'=IF({show},{v},"")', MONEY)
    xt = 5 + N_ACC
    total(ws, xt, 'A', '合计')
    for c in 'CDEFGH':
        total(ws, xt, c, f'=SUM({c}5:{c}{xt - 1})', MONEY)
    lined(ws, f'A5:H{xt - 1}', '$A5<>""')
    ROWS['zjh'] = dict(first=5, total=xt)
    r = xt + 2
    section(ws, r, '② 这一年每个月', 1)
    keys = [('kr', '客户收款'), ('grall', '国补到账'), ('gf', '付供应商'), ('fee', '费用和其他收入'), ('wl', '往来款'), ('jk', '借款'),
            ('tr', '股东投入'), ('tq', '股东取款'), ('zc', '买卖资产'), ('sus', '待查'), ('cashnet', '合计（净流入）'), ('cash', '月底资金')]
    heads(ws, r + 1, 'A', ['月份'] + [h for _, h in keys], height=30)
    for i in range(1, 13):
        x = r + 1 + i
        m = ym(i)
        auto(ws, x, 'A', f'=选年&"年{i}月"')
        for j, (k, _) in enumerate(keys):
            auto(ws, x, CL(2 + j), f'=IF(AND({m}>=1,{m}<={N_MON}),INDEX(yd_{k},{m}),"")', MONEY)
    ROWS['zjh'].update(m_first=r + 2)
    widths(ws, {'A': 14, 'B': 12})
    for c in range(3, 14):
        ws.column_dimensions[CL(c)].width = 13
    ws.freeze_panes = 'B5'
    landscape(ws)


# ---------------------------------------------------------------- 经营分析 (charts)
def _bar(title_, ytitle, cats, series, anchor, ws, w=17, h=8.5, line=None, horizontal=False):
    ch = BarChart()
    ch.type = 'bar' if horizontal else 'col'
    ch.title = title_
    ch.y_axis.title = ytitle
    ch.height, ch.width = h, w
    for ref, name in series:
        ch.add_data(ref, titles_from_data=True)
    ch.set_categories(cats)
    ch.y_axis.majorGridlines = None
    if line:
        lc = LineChart()
        for ref, name in line:
            lc.add_data(ref, titles_from_data=True)
        lc.set_categories(cats)
        ch += lc
    ws.add_chart(ch, anchor)
    return ch


def build_jyf(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    top(ws, '经营分析', 'Z', '本期的几个关键数，和这一年每个月、各店、各品牌的对比图（图的数在左边的表）。', note_h=24)
    section(ws, 3, '① 本期关键数', 1)
    oper = yrange('oper', '起序', '末序')
    inc = yrange('inc', '起序', '末序')
    kpis = [('营业收入', inc, MONEY), ('毛利率', div(yrange('gp', '起序', '末序'), inc), RATE),
            ('费用率（税金、销售、管理、财务费用÷营业收入）', div(f'({yrange("tax", "起序", "末序")}+{yrange("sell", "起序", "末序")}'
                                                        f'+{yrange("adm", "起序", "末序")}+{yrange("fin", "起序", "末序")})', inc), RATE),
            ('营业利润率', div(oper, inc), RATE), ('净利率', div(yrange('np', '起序', '末序'), inc), RATE),
            ('交货的订单数', 'COUNTIFS(od_pf,1,od_revP,">0")', INT),
            ('客单价（交货收入÷订单数）', div('SUMIFS(od_revP,od_pf,1,od_revP,">0")', 'COUNTIFS(od_pf,1,od_revP,">0")'), MONEY),
            ('本期新签合同额', yrange('newc', '起序', '末序'), MONEY),
            ('期末预收（订金、付了没交货）', 'SUM(od_avE)', MONEY), ('期末客户还欠', 'SUM(od_arE)', MONEY),
            ('期末国补未到', 'SUM(od_gdE)-SUM(od_qsE)-国补池末', MONEY),
            ('期末合同尾款（还要收的）', 'SUMIFS(od_tail,od_tail,">0")', MONEY),
            ('期末库存', '+'.join(kc_at('end', b, '末序') for b in range(1, NB + 1)), MONEY),
            ('库存周转天数（本期）', f"'{KCZ}'!K{5 + NB}", DAYS)]
    for j, (lab, v, fmt) in enumerate(kpis):
        x = 4 + j
        plain(ws, x, 'A', lab)
        auto(ws, x, 'B', f'={v}', fmt)
    ROWS['jyf'] = dict(kpi=4)
    # data blocks (A..F from row 20), charts to the right
    r = 20
    section(ws, r, '② 这一年每个月（图 1、图 5）', 1)
    heads(ws, r + 1, 'A', ['月份', '营业收入', '毛利', '净利润', '收款（客户＋国补）', '交货收入'], height=30)
    for i in range(1, 13):
        x = r + 1 + i
        m = ym(i)
        ok = f'AND({m}>=1,{m}<={N_MON})'
        plain(ws, x, 'A', f'{i}月')
        for col_, k in (('B', 'inc'), ('C', 'gp'), ('D', 'np'), ('F', 'rev')):
            auto(ws, x, col_, f'=IF({ok},INDEX(yd_{k},{m}),0)', MONEY)
        auto(ws, x, 'E', f'=IF({ok},INDEX(yd_kr,{m})+INDEX(yd_grall,{m}),0)', MONEY)
    m0, m1 = r + 2, r + 13
    cats = Reference(ws, min_col=1, min_row=m0, max_row=m1)
    _bar('图1 每月营业收入、毛利、净利润', '元', cats, [(Reference(ws, min_col=2, min_row=r + 1, max_row=m1), None)], 'H3', ws,
         line=[(Reference(ws, min_col=3, min_row=r + 1, max_row=m1), None), (Reference(ws, min_col=4, min_row=r + 1, max_row=m1), None)])
    r2 = m1 + 2
    section(ws, r2, '③ 各店本期（图 2）', 1)
    heads(ws, r2 + 1, 'A', ['门店', '销售收入', '营业利润'], height=24)
    for s in range(1, NS + 1):
        x = r2 + 1 + s
        auto(ws, x, 'A', f'=INDEX(lb_shop,{s})&""')
        auto(ws, x, 'B', f"=N('{DPL}'!B{4 + s})", MONEY)
        auto(ws, x, 'C', f"=N('{DPL}'!I{4 + s})", MONEY)
    s0, s1 = r2 + 2, r2 + 1 + NS
    _bar('图2 各店销售收入和营业利润', '元', Reference(ws, min_col=1, min_row=s0, max_row=s1),
         [(Reference(ws, min_col=2, min_row=r2 + 1, max_row=s1), None), (Reference(ws, min_col=3, min_row=r2 + 1, max_row=s1), None)],
         'H21', ws)
    r3 = s1 + 2
    section(ws, r3, '④ 各品牌本期（图 3、图 4）', 1)
    heads(ws, r3 + 1, 'A', ['品牌', '销售收入', '毛利率', '期末库存', '周转天数'], height=24)
    for b in range(1, NB + 1):
        x = r3 + 1 + b
        auto(ws, x, 'A', f'=INDEX(lb_brand,{b})&""')
        auto(ws, x, 'B', f"=N('{PPL}'!B{4 + b})", MONEY)
        auto(ws, x, 'C', f"=N('{PPL}'!E{4 + b})", RATE)
        auto(ws, x, 'D', f"=N('{KCZ}'!H{4 + b})", MONEY)
        auto(ws, x, 'E', f"=N('{KCZ}'!K{4 + b})", '0')
    b0, b1 = r3 + 2, r3 + 1 + NB
    pie = PieChart()
    pie.title = '图3 各品牌销售收入占比'
    pie.height, pie.width = 8.5, 13
    pie.add_data(Reference(ws, min_col=2, min_row=r3 + 1, max_row=b1), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=b0, max_row=b1))
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = False
    pie.dataLabels.showCatName = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLegendKey = False
    ws.add_chart(pie, 'H39')
    _bar('图4 各品牌期末库存', '元', Reference(ws, min_col=1, min_row=b0, max_row=b1),
         [(Reference(ws, min_col=4, min_row=r3 + 1, max_row=b1), None)], 'P39', ws, w=15)
    _bar('图5 每月收款和交货收入', '元', cats, [(Reference(ws, min_col=5, min_row=r + 1, max_row=m1), None),
                                          (Reference(ws, min_col=6, min_row=r + 1, max_row=m1), None)], 'P3', ws, w=15)
    r4 = b1 + 2
    section(ws, r4, '⑤ 本期费用结构（图 6）', 1)
    heads(ws, r4 + 1, 'A', ['项目', '金额'], height=24)
    items = [('销售费用', 'sell'), ('管理费用', 'adm'), ('财务费用', 'fin'), ('税金及附加', 'tax')]
    for j, (lab, k) in enumerate(items):
        x = r4 + 2 + j
        plain(ws, x, 'A', lab)
        auto(ws, x, 'B', f'=MAX(0,{yrange(k, "起序", "末序")})', MONEY)
    pie2 = PieChart()
    pie2.title = '图6 本期费用结构'
    pie2.height, pie2.width = 8.5, 13
    pie2.add_data(Reference(ws, min_col=2, min_row=r4 + 1, max_row=r4 + 5), titles_from_data=True)
    pie2.set_categories(Reference(ws, min_col=1, min_row=r4 + 2, max_row=r4 + 5))
    pie2.dataLabels = DataLabelList()
    pie2.dataLabels.showPercent = True
    pie2.dataLabels.showVal = False
    pie2.dataLabels.showCatName = False
    pie2.dataLabels.showSerName = False
    pie2.dataLabels.showLegendKey = False
    ws.add_chart(pie2, 'P21')
    widths(ws, {'A': 34, 'B': 15, 'C': 13, 'D': 13, 'E': 15, 'F': 13})
    landscape(ws)


# ---------------------------------------------------------------- 结转
def build_jz(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    top(ws, '结转（另开新的一本时的期初）', 'F',
        '这一本满了（或年底想另开一本）：新的一本开账日期填下个月 1 号，基础资料④账户期初、③品牌期初库存、往来单位的期初欠款和预付、期初余额照下面填；'
        '还没结清的订单在新一本照原来的签单日期记，开账前已收填「顾客已付」（见【客户应收预收】）。', note_h=48)
    r = 4
    section(ws, r, '① 资金账户', 1)
    heads(ws, r + 1, 'A', ['账户', '期末余额'], height=24)
    for a in range(1, N_ACC + 1):
        x = r + 1 + a
        auto(ws, x, 'A', f'=IF(INDEX(zh_ex,{a})=1,INDEX(zh_name,{a})&"","")')
        auto(ws, x, 'B', f'=IF(INDEX(zh_ex,{a})=1,INDEX(zh_bE,{a}),"")', MONEY)
    lined(ws, f'A{r + 2}:B{r + 1 + N_ACC}', f'$A{r + 2}<>""')
    r = r + 2 + N_ACC + 1
    section(ws, r, '② 品牌期末库存', 1)
    heads(ws, r + 1, 'A', ['品牌', '期末库存'], height=24)
    for b in range(1, NB + 1):
        x = r + 1 + b
        auto(ws, x, 'A', f'=INDEX(lb_brand,{b})&""')
        auto(ws, x, 'B', f'=IF(A{x}="","",{kc_at("end", b, "末序")})', MONEY)
    lined(ws, f'A{r + 2}:B{r + 1 + NB}', f'$A{r + 2}<>""')
    r = r + 2 + NB + 1
    section(ws, r, '③ 往来单位（期末）', 1)
    heads(ws, r + 1, 'A', ['往来单位', '欠他的货款', '预付给他的', '其他应收', '其他应付'], height=24)
    for k, col_, v in (('A', 'A', None),):
        pass
    cols = [('A', '往来单位', lambda i: f'INDEX(wl_name,{i})&""', GEN, False),
            ('B', '欠他的货款', lambda i: f'MAX(0,-INDEX(wl_hE,{i}))', MONEY, True),
            ('C', '预付给他的', lambda i: f'MAX(0,INDEX(wl_hE,{i}))', MONEY, True),
            ('D', '其他应收', lambda i: f'MAX(0,INDEX(wl_oE,{i}))', MONEY, True),
            ('E', '其他应付', lambda i: f'MAX(0,-INDEX(wl_oE,{i}))', MONEY, True)]
    table(ws, r + 1, cols, N_DW + 1, 'wl_cfl', 'G')
    print_rows(ws, JZ, 'E', 'G3', f'=MAX({r + 2},{r + 2}+MIN({N_DW + 1},MAX(wl_cfl)))', r + 2 + N_DW + 1)
    widths(ws, {'A': 24, 'B': 15, 'C': 15, 'D': 14, 'E': 14})
    landscape(ws, portrait=True)


# ---------------------------------------------------------------- 使用说明
def build_sm(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    t = ws.cell(1, 1, f'{VER_NAME} · 报表本使用说明')
    t.font = F_TITLE
    t.fill = FILL_TITLE
    ws.merge_cells('A1:B1')
    r = 3
    if G.DEMO[0]:
        c = ws.cell(2, 1, G.BANNER)
        c.font = F_WARN
        ws.merge_cells('A2:B2')
    lines = [
        ('怎么看', [
            '首页 B4 选年份、D4 起始月、F4 截止月（空着＝最后记账那一年、1 月到最后记账那个月），各张报表都按这个期间；余额（资产负债表、客户应收预收、库存…）'
            '都是截止月月底的。H4 选公共费用不分摊还是按收入分摊（只影响店铺、品牌、交叉利润的归属，不改公司的利润）。',
            '这一本从录入本读数：两本放同一个资料夹；打开时问要不要更新链接选更新（或「数据」→「编辑链接」→「更新值」）。报表本不用填什么，黄格是选择。',
            '利润表：收入、成本按交货算；资产负债表最后一行核对要是 0；店铺利润、品牌利润、交叉利润的合计都等于利润表的营业利润（下面有核对）。']),
        ('各张表', [
            '店铺利润、品牌利润：所选期间每个店（品牌）的收入、成本、毛利，直接的费用和分过来的费用，营业利润。',
            '店铺品牌交叉：每个店卖每个品牌的收入、毛利、费用、利润（费用怎么分见那张表上面的说明）。',
            '订单毛利：本期交货的每张订单的毛利（右边按客户合计）；客户应收预收：每张没结清的订单（合同、顾客已付、客户还欠、预收、尾款、国补未到、提醒）；'
            '客户对账单：选一个客户；国补跟踪：每张有国补的订单国补到了多少。',
            '品牌库存周转：各品牌期初、进货、销售成本、期末、周转次数和天数' + ('，跟系统导出的库存余额核对' if B else '') + '；供应商往来、供应商对账单；'
            '费用汇总（按店铺、按月）；资金汇总（按账户、按月）；经营分析（关键数和图）；结转（另开新一本时的期初）。']),
        ('要确认的', G.CONFIRM),
    ]
    for sec, ls in lines:
        c = ws.cell(r, 1, sec)
        c.font = F_SECTION
        r += 1
        for i, line in enumerate(ls, 1):
            ws.cell(r, 1, i).font = F_PLAIN
            c = ws.cell(r, 2, line)
            c.font = F_PLAIN
            c.alignment = A_WRAP
            ws.row_dimensions[r].height = max(20, 16 * (1 + len(line) // 60))
            r += 1
        r += 1
    widths(ws, {'A': 5, 'B': 120})
    ws.sheet_view.showGridLines = False


# ---------------------------------------------------------------- 首页
def build_home(ws, r):
    ws.sheet_properties.tabColor = TAB_ORANGE
    last = 'I'
    title(ws, '=报_账套名称&" · 首页（"&期间&"）"', last)
    if G.DEMO[0]:
        c = ws.cell(2, 1, G.BANNER)
        c.font = F_WARN
        ws.merge_cells(f'A2:{last}2')
    else:
        note(ws, f'{VER_NAME}。选好下面的年份、月份，各张报表都跟着变；余额都是截止月底的。', last, height=24)
    plain(ws, 4, 'A', '年份')
    inp(ws, 4, 'B', None, '0"年"')
    plain(ws, 4, 'C', '起始月')
    inp(ws, 4, 'D', None, '0"月"')
    plain(ws, 4, 'E', '截止月')
    inp(ws, 4, 'F', None, '0"月"')
    plain(ws, 4, 'G', '公共费用')
    inp(ws, 4, 'H', None)
    dv = DataValidation(type='list', formula1='"不分摊,按收入分摊"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add('H4')
    auto(ws, 5, 'A', '="（空着的：年份＝"&YEAR(报_最后记录日)&"，起始月＝1，截止月＝最后记账那个月；现在看的是 "&期间&"）"')
    ws.merge_cells(f'A5:{last}5')
    home_names(ws, r)
    section(ws, 7, '① 本期经营', 1)
    k1 = [('销售收入', yrange('rev', '起序', '末序'), MONEY), ('销售成本', yrange('cost', '起序', '末序'), MONEY),
          ('毛利', yrange('gp', '起序', '末序'), MONEY), ('毛利率', div(yrange('gp', '起序', '末序'), yrange('inc', '起序', '末序')), RATE),
          ('营业利润', yrange('oper', '起序', '末序'), MONEY), ('净利润', yrange('np', '起序', '末序'), MONEY),
          ('交货的订单数', 'COUNTIFS(od_pf,1,od_revP,">0")', INT), ('新签合同额', yrange('newc', '起序', '末序'), MONEY)]
    heads(ws, 8, 'A', [k for k, _, _ in k1], height=30)
    for j, (_, v, fmt) in enumerate(k1):
        auto(ws, 9, CL(1 + j), f'={v}', fmt, big=True)
    section(ws, 11, '② 截止月底的余额', 1)
    k2 = [('资金余额', "N('" + ZCB + "'!B" + str(ROWS['bs']['rows']['货币资金（各账户）']) + ')', MONEY),
          ('存货', "N('" + ZCB + "'!B" + str(ROWS['bs']['rows']['存货（各品牌库存）']) + ')', MONEY),
          ('客户还欠', 'SUM(od_arE)', MONEY), ('预收订金', 'SUM(od_avE)', MONEY),
          ('国补未到', 'SUM(od_gdE)-SUM(od_qsE)-国补池末', MONEY), ('合同尾款', 'SUMIFS(od_tail,od_tail,">0")', MONEY),
          ('欠供应商', "N('" + ZCB + "'!B" + str(ROWS['bs']['rows']['应付账款（欠供应商的货款）']) + ')', MONEY),
          ('预付供应商', "N('" + ZCB + "'!B" + str(ROWS['bs']['rows']['预付账款（预付给供应商的）']) + ')', MONEY)]
    heads(ws, 12, 'A', [k for k, _, _ in k2], height=30)
    for j, (_, v, fmt) in enumerate(k2):
        auto(ws, 13, CL(1 + j), f'={v}', fmt, big=True)
    ROWS['home'] = dict(k1=9, k2=13)
    section(ws, 15, '③ 要处理的问题（红字是 0 就没问题；「注意」的行算了，看一下对不对）', 1)
    heads(ws, 16, 'A', ['检查', '', '', '', '', '红字／数量／金额', '注意', '去看'], height=30)
    ws.merge_cells('A16:E16')
    checks = _checks(r)
    for j, (lab, v, fmt, target, warn) in enumerate(checks):
        x = 17 + j
        c = ws.cell(x, 1, lab)
        c.font = F_PLAIN
        c.alignment = A_WRAP
        c.border = BORDER
        ws.merge_cells(f'A{x}:E{x}')
        auto(ws, x, 'F', f'={v}', fmt)
        auto(ws, x, 'G', f'={warn}' if warn else None, INT)
        if target:
            jump(ws, x, 'H', target, f"'{target}'!A1")
        cf_bad(ws, f'F{x}', f'ABS(N(F{x}))>0.005')
        if warn:
            cf_remind(ws, f'G{x}', f'N(G{x})>0')
    ROWS['home']['checks'] = (17, 17 + len(checks) - 1)
    r0 = 17 + len(checks) + 1
    section(ws, r0, '④ 报表目录', 1)
    toc = [(LR, '利润表：本期、本年累计、每个月'), (ZCB, '资产负债表：期末、年初'), (DPL, '各店铺利润对比'), (PPL, '各品牌利润对比'),
           (JCL, '各店铺各品牌交叉利润（费用怎么分）'), (DDM, '每张订单的毛利（按客户合计）'), (KYS, '客户应收、预收、尾款、国补未到'),
           (KDZ, '客户对账单（选一个客户）'), (GBT, '国补跟踪'), (KCZ, '各品牌库存余额及周转'), (GYW, '供应商应付、预付、其他往来'),
           (GDZ, '供应商对账单（选一个供应商）'), (FYH, '费用汇总（按店铺、按月）'), (ZJH, '资金汇总（按账户、按月）'), (JYF, '经营分析（图表）'),
           (JZ, '结转（另开新一本时的期初）'), (SM, '使用说明')]
    for j, (s, d) in enumerate(toc):
        x = r0 + 1 + j
        jump(ws, x, 'A', s, f"'{s}'!A1")
        plain(ws, x, 'B', d)
        ws.merge_cells(f'B{x}:F{x}')
    widths(ws, {'A': 18, 'B': 18, 'C': 18, 'D': 18, 'E': 18, 'F': 18, 'G': 18, 'H': 18, 'I': 4})
    ws.freeze_panes = 'A6'
    landscape(ws)


def _checks(r):
    """(label, value, format, sheet to look at, 注意 count or None)"""
    red = lambda sheet, col_: f'N({r.cell(sheet, col_, 1)})'
    warn = lambda sheet, col_: f'N({r.cell(sheet, col_, 2)})'
    out = [('资产负债表核对（期末、年初；0 才对）',
            f"ABS(N('{ZCB}'!B{ROWS['bs']['chk']}))+ABS(N('{ZCB}'!C{ROWS['bs']['chk']}))", MONEY, ZCB, None),
           ('店铺利润、品牌利润、交叉利润跟利润表核对（0 才对）',
            f"ABS(N('{DPL}'!I{ROWS['dpl']['chk']}))+ABS(N('{PPL}'!I{ROWS['ppl']['chk']}))+ABS(N('{JCL}'!{CL(3 + NS)}{ROWS['jcl']['chk']}))",
            MONEY, JCL, None)]
    sheets = ([(XS, XS_T), (CG, CG_T)] if A else [(BC, BC_T)]) + [(ZJ, ZJ_T), (FY, FY_T), (KT, KT_T), (ZC, ZC_T), (QC, QC_T), (DW, DW_T)]
    if B:
        sheets = [(s, IMP_COL[s]) for s in (DO, DX, DR, DK, DS)] + sheets
    for s, t in sheets:
        col_ = t['err'] if isinstance(t, dict) else t.c['err']
        out.append((f'录入本【{s}】有红字的行（不算进报表，改好就算）', red(s, col_), INT, None, warn(s, col_)))
    out.append(('录入本【基础资料】有红字的格子', red(JC, JC_H['misc']), INT, None, warn(JC, JC_H['misc'])))
    out += [('资金流水里还没分类的钱（待查：要改收支类别、订单号、往来单位）', 'COUNTIFS(zj_sus,1,zj_ok,1)', INT, ZJH, None),
            ('期末库存是负数的品牌', f"N('{KCZ}'!H{ROWS['kcz']['neg']})", INT, KCZ, None),
            ('交货以后尾款超过提醒天数还没收清的订单', 'COUNTIFS(od_dt,">"&报_尾款天数)', INT, KYS, None),
            ('交货以后国补超过提醒天数还没到的订单', 'COUNTIFS(od_dg,">"&报_国补天数)', INT, GBT, None),
            ('签单超过提醒天数还没交完货的订单', 'COUNTIFS(od_dw,">"&报_交付天数)', INT, KYS, None),
            ('国补多到的（没有订单可以分）', f"N('{GBT}'!P{ROWS['gbt']['surplus']})", MONEY, GBT, None)]
    if B:
        out.append(('系统库存跟账上库存的差额（最近一次贴的）', f"ABS(N('{KCZ}'!D{ROWS['kcz']['sys']['total']}))", MONEY, KCZ, None))
    out.append((f'订单超过报表本能列的数量（{N_ORD} 张）', f'MAX(0,{"MAX(xs_oq)" if A else "MAX(MAX(do_oq),MAX(bc_oq))"}-{N_ORD})',
                INT, None, None))
    return out
