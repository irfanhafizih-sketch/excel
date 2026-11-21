"""A091 book 1 (进销存): the sheets to look at — 进销存汇总表 (her format, 含税), 库存日报 (for the boss), 供应商对账, 损耗表, 问题清单.
They read 库存计算 / 批次计算 / 入库计算 (same book)."""
from openpyxl.utils import get_column_letter as CL
from base91 import *

B1 = 1
HZ0 = 5                                        # 进销存汇总表: first dynamic row
NHZ = 4 * (N_GY + 1)
SEC_NAMES = ['一、期初库存', '二、本期入库', '三、本期出库', '四、期末库存']
TOT_NAMES = ['期初库存合计：', '本期采购到场合计：', '出库合计：', '期末库存合计：']
SEC_KEYS = [('bq', 'bc', 'bf'), ('inq', 'inc', 'inf'), ('outq', 'outc', 'outf'), ('eq', 'ec', 'ef')]
HQ = '#,##0.00;[Red]-#,##0.00;'
HEAT = '0;-0;;@'
SULF = '0.00;-0.00;;@'


def nest(sec, parts):
    """IF(sec=1,parts[0],IF(sec=2,parts[1],…))"""
    f = '""'
    for k in range(len(parts), 0, -1):
        f = f'IF({sec}={k},{parts[k - 1]},{f})'
    return f


# ===================================================================== 进销存汇总表
def build_hz(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '=发站&"站台进销存汇总表"', 'L')
    plain(ws, 2, 'A', '起始日期')
    inp(ws, 2, 'B', None, DATE_CN)
    plain(ws, 2, 'C', '截止日期')
    inp(ws, 2, 'D', None, DATE_CN)
    ws.merge_cells('E2:L2')
    c = ws['E2']
    c.value = '="       所属日期："&TEXT(汇总起,"yyyy.m.d")&"～"&TEXT(汇总止,"yyyy.m.d")&"            单位：吨，元（含税）"'
    c.font = F_SECTION
    note(ws, '起始、截止空着＝截止那个月的 1 号到最后一笔到场／出库那天（【库存日报】看的也是截止那天，【损耗表】也是这个期间）。'
             '单价计算规则：同一个供应商不同单价的煤按移动加权平均算含税单位采购成本（入库单价已含税，不含税的×1.13）；运费按平台收的'
             '含税总运费（含服务费）。数量＝站收净重。', 'L', row=3, height=40)
    heads_at(ws, 4, [('A', '项目'), ('B', '供应商'), ('C', '煤种'), ('D', '数量（吨）'), ('E', '单价（元/吨）'), ('F', '金额总计'),
                     ('G', '运费单价'), ('H', '运费总价'), ('I', '热卡'), ('J', '硫'), ('K', '灰'), ('L', '备注')], height=30)
    # hidden helpers N..R: t, sec, pos, kind, item
    helper(ws, 4, 'N', 't')
    helper(ws, 4, 'O', 'sec')
    helper(ws, 4, 'P', 'pos')
    helper(ws, 4, 'Q', 'kind')
    helper(ws, 4, 'R', 'item')
    m = [f'MAX(汇总n{k},1)' for k in (1, 2, 3, 4)]
    o2 = f'({m[0]}+1)'
    o3 = f'({o2}+{m[1]}+1)'
    o4 = f'({o3}+{m[2]}+1)'
    end = f'({o4}+{m[3]}+1)'
    for j in range(1, NHZ + 1):
        r = HZ0 + j - 1
        t, sec, pos, kind, item = (f'${x}{r}' for x in 'NOPQR')
        helper(ws, r, 'N', j - 1, '0')
        helper(ws, r, 'O', f'=IF({t}<{o2},1,IF({t}<{o3},2,IF({t}<{o4},3,IF({t}<{end},4,0))))', '0')
        helper(ws, r, 'P', f'=IF({sec}=0,0,{t}-{nest(sec, ["0", o2, o3, o4])}+1)', '0')
        helper(ws, r, 'Q', f'=IF({sec}=0,0,IF({pos}<={nest(sec, m)},IF({nest(sec, ["汇总n1", "汇总n2", "汇总n3", "汇总n4"])}=0,2,1),'
                           f'IF({pos}={nest(sec, m)}+1,3,0)))', '0')
        helper(ws, r, 'R', f'=IF({kind}<>1,0,{nest(sec, [f"IFERROR(MATCH({pos},kc_c{k},0),0)" for k in (1, 2, 3, 4)])})', '0')
        val = lambda idx: nest(sec, [f'INDEX(kc_{SEC_KEYS[s][idx]},{item})' for s in range(4)])
        tot = lambda idx: nest(sec, [f'SUM(kc_{SEC_KEYS[s][idx]})' for s in range(4)])
        qv = f'IF({kind}=1,{val(0)},IF({kind}=3,{tot(0)},""))'
        cv = f'IF({kind}=1,{val(1)},IF({kind}=3,{tot(1)},""))'
        fv = f'IF({kind}=1,{val(2)},IF({kind}=3,{tot(2)},""))'
        qcol = lambda s: f'kc_{SEC_KEYS[s][0]}'
        wavg = lambda attr: nest(sec, [f'IFERROR(SUMPRODUCT(kc_{attr},{qcol(s)})/SUMPRODUCT((kc_{attr}>0)*{qcol(s)}),"")'
                                       for s in range(4)])
        item_attr = lambda attr: f'INDEX(kc_{attr},{item})'
        plain(ws, r, 'A', f'=IF(OR(AND({kind}=1,{pos}=1),{kind}=2),{nest(sec, [chr(34) + x + chr(34) for x in SEC_NAMES])},'
                          f'IF({kind}=3,{nest(sec, [chr(34) + x + chr(34) for x in TOT_NAMES])},""))')
        plain(ws, r, 'B', f'=IF({kind}=1,INDEX(kc_name,{item}),IF({kind}=2,"（没有）",""))')
        plain(ws, r, 'C', f'=IF({kind}=1,INDEX(kc_kind,{item}),"")')
        plain(ws, r, 'D', f'={qv}', HQ)
        plain(ws, r, 'F', f'={cv}', HQ)
        plain(ws, r, 'H', f'={fv}', HQ)
        plain(ws, r, 'E', f'=IF(AND(OR({kind}=1,{kind}=3),N(D{r})<>0),F{r}/D{r},"")', HQ)
        plain(ws, r, 'G', f'=IF(AND(OR({kind}=1,{kind}=3),N(D{r})<>0),H{r}/D{r},"")', HQ)
        plain(ws, r, 'I', f'=IF({kind}=1,{item_attr("heat")},IF({kind}=3,{wavg("heat")},""))', HEAT)
        plain(ws, r, 'J', f'=IF({kind}=1,{item_attr("s")},IF({kind}=3,{wavg("s")},""))', SULF)
        plain(ws, r, 'K', f'=IF({kind}=1,{item_attr("ash")},"")', SULF)
        plain(ws, r, 'L', f'=IF(AND({kind}=1,{sec}=2),INDEX(kc_it_p,{item})&"车，矿发 "&TEXT(INDEX(kc_ifw_p,{item}),"0.00"),'
                          f'IF(AND({kind}=3,{sec}=2),SUM(kc_it_p)&"车，矿发 "&TEXT(SUM(kc_ifw_p),"0.00"),""))')
        for col_ in 'ABCDEFGHIJKL':
            ws[f'{col_}{r}'].border = Border()
    rng_ = f'A{HZ0}:L{HZ0 + NHZ - 1}'
    lined(ws, rng_, f'$Q{HZ0}>0')
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'$Q{HZ0}=3'], fill=FILL_TOTAL, font=Font(bold=True)))
    ws.conditional_formatting.add(f'A{HZ0}:A{HZ0 + NHZ - 1}', FormulaRule(formula=[f'AND($Q{HZ0}<>3,$A{HZ0}<>"")'],
                                                                         font=Font(bold=True, color='FF1F4E79')))
    for col_ in 'NOPQR':
        ws.column_dimensions[col_].hidden = True
    widths(ws, {'A': 18, 'B': 18, 'C': 8, 'D': 13, 'E': 11, 'F': 16, 'G': 10, 'H': 14, 'I': 8, 'J': 7, 'K': 7, 'L': 24})
    ws.freeze_panes = 'A5'
    PRINT[1][HZ] = f"'{HZ}'!$A$1:INDEX('{HZ}'!$L$1:$L${HZ0 + NHZ - 1},MAX(5,{HZ0 - 1}+{end}))"
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 库存日报（给老板看）
RB1_HDR, RB1_0 = 5, 6
RB1_N = N_MZ + 2                               # kinds + （其他） + 合计
RB2_SEC = RB1_0 + RB1_N + 1
RB2_HDR, RB2_0 = RB2_SEC + 1, RB2_SEC + 2
RB2_N = N_RBL + 1
RB3_SEC = RB2_0 + RB2_N + 1
RB3_HDR, RB3_0 = RB3_SEC + 1, RB3_SEC + 2


def build_rb(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '=发站&"站台库存日报"', 'K')
    ws.merge_cells('A2:K2')
    c = ws['A2']
    c.value = ('="日期："&TEXT(汇总止,"yyyy年m月d日")&"  "&CHOOSE(WEEKDAY(汇总止),"星期日","星期一","星期二","星期三","星期四",'
               '"星期五","星期六")&"            单位：吨，元（含税）            本月："&TEXT(汇总起,"m月d日")&"～"&TEXT(汇总止,"m月d日")')
    c.font = F_SECTION
    note(ws, '日期跟【进销存汇总表】一样：在那张表的 D2 改（空着＝最后一笔到场／出库那天）；「本月」是那张表的起始日期到这一天。'
             '今日库存＝昨日库存＋今日到场－今日出库（数量按站收净重）。', 'K', row=3, height=30)
    section(ws, 4, '一、按煤种')
    heads_at(ws, RB1_HDR, [('A', '煤种'), ('B', '昨日库存'), ('C', '今日到场\n（车）'), ('D', '今日到场\n（吨）'), ('E', '今日出库'),
                           ('F', '今日库存'), ('G', '库存金额\n（含税）'), ('H', '本月到场\n（吨）'), ('I', '本月出库\n（吨）')], height=32)
    for k in range(1, RB1_N + 1):
        r = RB1_0 + k - 1
        it = f'$M{r}'
        helper(ws, r, 'M', f'=IF({k}<=日报n1,IFERROR(MATCH({k},mz_c,0),0),IF({k}=日报n1+1,-1,0))', '0')
        s = lambda key: f'SUMIFS(kc_{key},kc_kind_i,{it})'
        t = lambda key: f'SUM(kc_{key})'
        v = lambda key: f'=IF({it}>0,{s(key)},IF({it}=-1,{t(key)},""))'
        plain(ws, r, 'A', f'=IF({it}>0,INDEX(mz_name,{it}),IF({it}=-1,"合计",""))')
        plain(ws, r, 'B', v('yq'), HQ)
        plain(ws, r, 'C', v('it_d'), '#,##0;-#,##0;')
        plain(ws, r, 'D', v('iq_d'), HQ)
        plain(ws, r, 'E', v('oq_d'), HQ)
        plain(ws, r, 'F', v('eq'), HQ)
        plain(ws, r, 'G', f'=IF({it}>0,{s("ec")}+{s("ef")},IF({it}=-1,{t("ec")}+{t("ef")},""))', HQ)
        plain(ws, r, 'H', v('inq'), HQ)
        plain(ws, r, 'I', v('outq'), HQ)
        for col_ in 'ABCDEFGHI':
            ws[f'{col_}{r}'].border = Border()
    lined(ws, f'A{RB1_0}:I{RB1_0 + RB1_N - 1}', f'$M{RB1_0}<>0')
    ws.conditional_formatting.add(f'A{RB1_0}:I{RB1_0 + RB1_N - 1}', FormulaRule(formula=[f'$M{RB1_0}=-1'], fill=FILL_TOTAL,
                                                                              font=Font(bold=True)))
    section(ws, RB2_SEC, '二、按供应商（今天有库存或者有进出的）')
    heads_at(ws, RB2_HDR, [('A', '煤种'), ('B', '供应商'), ('C', '昨日库存'), ('D', '今日到场\n（车）'), ('E', '今日到场\n（吨）'),
                           ('F', '今日出库'), ('G', '今日库存'), ('H', '单位成本\n（含税含运费）'), ('I', '库存金额\n（含税）'),
                           ('J', '热卡'), ('K', '硫')], height=32)
    for k in range(1, RB2_N + 1):
        r = RB2_0 + k - 1
        it = f'$M{r}'
        helper(ws, r, 'M', f'=IF({k}<=日报n2,IFERROR(MATCH({k},kc_rk5,0),0),IF({k}=日报n2+1,-1,0))', '0')
        g = lambda key: f'INDEX(kc_{key},{it})'
        t = lambda key: f'SUM(kc_{key})'
        v = lambda key: f'=IF({it}>0,{g(key)},IF({it}=-1,{t(key)},""))'
        plain(ws, r, 'A', f'=IF({it}>0,IF({g("kind")}="","（没填煤种）",{g("kind")}),IF({it}=-1,"合计",""))')
        plain(ws, r, 'B', f'=IF({it}>0,{g("name")},"")')
        plain(ws, r, 'C', v('yq'), HQ)
        plain(ws, r, 'D', v('it_d'), '#,##0;-#,##0;')
        plain(ws, r, 'E', v('iq_d'), HQ)
        plain(ws, r, 'F', v('oq_d'), HQ)
        plain(ws, r, 'G', v('eq'), HQ)
        plain(ws, r, 'H', f'=IF({it}>0,IF(ABS({g("eq")})>0.005,({g("ec")}+{g("ef")})/{g("eq")},""),"")', HQ)
        plain(ws, r, 'I', f'=IF({it}>0,{g("ec")}+{g("ef")},IF({it}=-1,{t("ec")}+{t("ef")},""))', HQ)
        plain(ws, r, 'J', f'=IF({it}>0,{g("heat")},"")', HEAT)
        plain(ws, r, 'K', f'=IF({it}>0,{g("s")},"")', SULF)
        for col_ in 'ABCDEFGHIJK':
            ws[f'{col_}{r}'].border = Border()
    lined(ws, f'A{RB2_0}:K{RB2_0 + RB2_N - 1}', f'$M{RB2_0}<>0')
    ws.conditional_formatting.add(f'A{RB2_0}:K{RB2_0 + RB2_N - 1}', FormulaRule(formula=[f'$M{RB2_0}=-1'], fill=FILL_TOTAL,
                                                                              font=Font(bold=True)))
    ws.conditional_formatting.add(f'G{RB2_0}:G{RB2_0 + RB2_N - 1}', FormulaRule(formula=[f'AND(ISNUMBER(G{RB2_0}),G{RB2_0}<-0.005)'],
                                                                              font=BAD_FONT, fill=BAD_FILL))
    section(ws, RB3_SEC, '三、今天发运／出库的')
    heads_at(ws, RB3_HDR, [('A', '出库日期'), ('B', '发运日期'), ('C', '到站／列次'), ('D', '收货单位'), ('E', '吨位'),
                           ('F', '状态'), ('G', '出库类型')], height=24)
    for k in range(1, N_RBT + 1):
        r = RB3_0 + k - 1
        it = f'$M{r}'
        helper(ws, r, 'M', f'=IF({k}<=日报n3,IFERROR(MATCH({k},批次_c_rb,0),0),0)', '0')
        g = lambda key: f'INDEX(批次_{key},{it})'
        plain(ws, r, 'A', f'=IF({it}>0,{g("date")},"")', DATE_CN)
        plain(ws, r, 'B', f'=IF({it}>0,{g("ship")},"")', DATE_CN)
        plain(ws, r, 'C', f'=IF({it}>0,{g("lie")},"")')
        plain(ws, r, 'D', f'=IF({it}>0,{g("cus2")},"")')
        plain(ws, r, 'E', f'=IF({it}>0,{g("qty")},"")', HQ)
        plain(ws, r, 'F', f'=IF({it}>0,CHOOSE({g("st")}+1,"","已结算","暂估","未定价"),"")')
        plain(ws, r, 'G', f'=IF({it}>0,CHOOSE(MAX(1,{g("typ")}),"销售","调出","损耗"),"")')
        for col_ in 'ABCDEFG':
            ws[f'{col_}{r}'].border = Border()
    lined(ws, f'A{RB3_0}:G{RB3_0 + N_RBT - 1}', f'$M{RB3_0}>0')
    ws.column_dimensions['M'].hidden = True
    widths(ws, {'A': 14, 'B': 16, 'C': 13, 'D': 13, 'E': 12, 'F': 12, 'G': 13, 'H': 13, 'I': 15, 'J': 8, 'K': 7})
    ws.freeze_panes = 'A4'
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 供应商对账
DZ1_HDR, DZ1_0 = 6, 7
DZ1_T = DZ1_0 + N_DAYS
DZ2_SEC = DZ1_T + 2
DZ2_HDR, DZ2_0 = DZ2_SEC + 1, DZ2_SEC + 2
DZ2_T = DZ2_0 + N_DAYS
DZ3_SEC = DZ2_T + 2
DZ3_HDR, DZ3_0 = DZ3_SEC + 1, DZ3_SEC + 2


def build_dz(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '供应商对账（按天核对到场的车数、吨数、金额）', 'M')
    note(ws, '选供应商和起止日期（空着＝截止那个月；截止空着＝【进销存汇总表】的截止日期）。①按到场日期：每天到了几车、矿发、站收、亏涨、'
             '含税金额、运费。②按发货日期：运单编号里的日期（或入库明细的发货日期）是哪天发的，当天到、第二天到、第三天以后到，跟【供应商发货】'
             '报的车数比，还没到几车。③一天的明细：H3 那天到的每一车（空着＝截止那天）。开账以前的车也列（灰字）。', 'M', height=52)
    plain(ws, 3, 'A', '供应商')
    inp(ws, 3, 'B')
    plain(ws, 3, 'C', '起始日期')
    inp(ws, 3, 'D', None, DATE_CN)
    plain(ws, 3, 'E', '截止日期')
    inp(ws, 3, 'F', None, DATE_CN)
    plain(ws, 3, 'G', '明细看哪天')
    inp(ws, 3, 'H', None, DATE_CN)
    ws.merge_cells('I3:M3')
    c = ws['I3']
    c.value = ('=IF(TRIM($B$3&"")="","← 先选供应商",IF(对账k=0,"供应商不在【供应商】表里",对账名&"："&TEXT(对账起,"yyyy-m-d")&"～"&'
               'TEXT(对账止,"yyyy-m-d")&IF(对账止-对账起+1>' + str(N_DAYS) + ',"（只列前' + str(N_DAYS) + '天）","")))')
    c.font = F_SECTION
    dv(ws, '=L_供应商', 'B3', warn=True)
    key = lambda d: f'对账k*100000+{d}'
    section(ws, DZ1_HDR - 1, '① 按到场日期')
    heads_at(ws, DZ1_HDR, [('A', '日期'), ('B', '车数'), ('C', '矿发净重'), ('D', '站收净重'), ('E', '亏涨吨\n（站收－矿发）'),
                           ('F', '结算金额\n（含税）'), ('G', '平均单价\n（含税/矿发吨）'), ('H', '含税总运费'), ('I', '备注')], height=32)
    for j in range(1, N_DAYS + 1):
        r = DZ1_0 + j - 1
        d = f'$A{r}'
        plain(ws, r, 'A', f'=IF(OR(对账k=0,{j}>对账天数),"",对账起+{j - 1})', DATE_CN)
        cnt = f'COUNTIF(rk_dkey,{key(d)})'
        plain(ws, r, 'B', f'=IF({d}="","",{cnt})', '#,##0;-#,##0;')
        plain(ws, r, 'C', f'=IF({d}="","",SUMIFS({loc(RK, RKc["fw"], R0, RK1)},rk_dkey,{key(d)}))', HQ)
        plain(ws, r, 'D', f'=IF({d}="","",SUMIFS({loc(RK, RKc["gw"], R0, RK1)},rk_dkey,{key(d)}))', HQ)
        plain(ws, r, 'E', f'=IF({d}="","",D{r}-C{r})', HQ)
        plain(ws, r, 'F', f'=IF({d}="","",SUMIFS(rk_amt,rk_dkey,{key(d)}))', HQ)
        plain(ws, r, 'G', f'=IF({d}="","",IF(N(C{r})=0,"",F{r}/C{r}))', HQ)
        plain(ws, r, 'H', f'=IF({d}="","",SUMIFS(rk_fr,rk_dkey,{key(d)}))', HQ)
        plain(ws, r, 'I', f'=IF({d}="","",IF({d}<开账,"开账以前",""))')
        for col_ in 'ABCDEFGHI':
            ws[f'{col_}{r}'].border = Border()
    lined(ws, f'A{DZ1_0}:I{DZ1_0 + N_DAYS - 1}', f'$A{DZ1_0}<>""')
    r = DZ1_T
    total(ws, r, 'A', '合计')
    for col_ in 'BCDEFH':
        total(ws, r, col_, f'=SUM({col_}{DZ1_0}:{col_}{DZ1_T - 1})', '#,##0;-#,##0;' if col_ == 'B' else HQ)
    total(ws, r, 'G', f'=IF(N(C{r})=0,"",F{r}/C{r})', HQ)
    section(ws, DZ2_SEC, '② 按发货日期（运单编号里的日期）')
    heads_at(ws, DZ2_HDR, [('A', '发货日期'), ('B', '供应商报\n车数'), ('C', '供应商报\n吨数'), ('D', '已到车数'), ('E', '当天到'),
                           ('F', '第二天到'), ('G', '第三天以后到'), ('H', '到场矿发吨'), ('I', '还没到\n（车）')], height=32)
    FHr = lambda k: loc(FH, FHc[k], R0, FH1)
    for j in range(1, N_DAYS + 1):
        r = DZ2_0 + j - 1
        d = f'$A{r}'
        plain(ws, r, 'A', f'=IF(OR(对账k=0,{j}>对账天数),"",对账起+{j - 1})', DATE_CN)
        plain(ws, r, 'B', f'=IF({d}="","",SUMIFS({FHr("cars")},{FHr("date")},{d},{FHr("sup")},{esc("对账名")}))', '#,##0;-#,##0;')
        plain(ws, r, 'C', f'=IF({d}="","",SUMIFS({FHr("tons")},{FHr("date")},{d},{FHr("sup")},{esc("对账名")}))', HQ)
        plain(ws, r, 'D', f'=IF({d}="","",COUNTIF(rk_fkey,{key(d)}))', '#,##0;-#,##0;')
        plain(ws, r, 'E', f'=IF({d}="","",COUNTIFS(rk_fkey,{key(d)},rk_dkey,{key(d)}))', '#,##0;-#,##0;')
        plain(ws, r, 'F', f'=IF({d}="","",COUNTIFS(rk_fkey,{key(d)},rk_dkey,{key(d + "+1")}))', '#,##0;-#,##0;')
        plain(ws, r, 'G', f'=IF({d}="","",D{r}-E{r}-F{r})', '#,##0;-#,##0;')
        plain(ws, r, 'H', f'=IF({d}="","",SUMIFS({loc(RK, RKc["fw"], R0, RK1)},rk_fkey,{key(d)}))', HQ)
        plain(ws, r, 'I', f'=IF({d}="","",IF(N(B{r})=0,"",B{r}-D{r}))', '#,##0;[Red]-#,##0;0')
        for col_ in 'ABCDEFGHI':
            ws[f'{col_}{r}'].border = Border()
    lined(ws, f'A{DZ2_0}:I{DZ2_0 + N_DAYS - 1}', f'$A{DZ2_0}<>""')
    r = DZ2_T
    total(ws, r, 'A', '合计')
    for col_ in 'BCDEFGHI':
        total(ws, r, col_, f'=SUM({col_}{DZ2_0}:{col_}{DZ2_T - 1})', HQ if col_ in 'CH' else '#,##0;-#,##0;')
    cf_remind(ws, f'I{DZ2_0}:I{DZ2_T - 1}', f'AND(ISNUMBER(I{DZ2_0}),I{DZ2_0}<>0)')
    section(ws, DZ3_SEC, '③ 一天的明细')
    ws.merge_cells(f'D{DZ3_SEC}:M{DZ3_SEC}')
    c = ws[f'D{DZ3_SEC}']
    c.value = '=IF(对账k=0,"",对账名&"  "&TEXT(对账日,"yyyy年m月d日")&" 到场的车（共 "&COUNTIF(rk_dkey,对账k*100000+对账日)&" 车）")'
    c.font = F_SECTION
    cols3 = [('A', '序号', None), ('B', '运单编号', 'no'), ('C', '车牌号', 'plate'), ('D', '矿发净重', 'fw'), ('E', '站收净重', 'gw'),
             ('F', '亏涨', None), ('G', '过毛时间', 'time'), ('H', '结算单价', 'price'), ('I', '结算金额\n（含税）', None),
             ('J', '运费单价', 'fprice'), ('K', '含税总运费', None), ('L', '运输平台', 'plat'), ('M', '备注', 'note')]
    heads_at(ws, DZ3_HDR, [(c_, h) for c_, h, _k in cols3], height=32)
    kk = '对账k*100000+对账日'
    for j in range(1, N_TRUCK + 1):
        r = DZ3_0 + j - 1
        p = f'$N{r}'
        if j == 1:
            helper(ws, r, 'N', f'=IF(对账k=0,0,IFERROR(MATCH({kk},rk_dkey,0),0))', '0')
        else:
            helper(ws, r, 'N', f'=IF(N{r - 1}=0,0,IFERROR(N{r - 1}+MATCH({kk},INDEX(rk_dkey,N{r - 1}+1):INDEX(rk_dkey,{N_RK}),0),0))',
                   '0')
        for c_, h, k in cols3:
            if c_ == 'A':
                f = f'=IF({p}=0,"",{j})'
                fm = '0'
            elif c_ == 'F':
                f = f'=IF({p}=0,"",N(E{r})-N(D{r}))'
                fm = HQ
            elif c_ == 'I':
                f = f'=IF({p}=0,"",INDEX(rk_amt,{p}))'
                fm = HQ
            elif c_ == 'K':
                f = f'=IF({p}=0,"",INDEX(rk_fr,{p}))'
                fm = HQ
            else:
                f = f'=IF({p}=0,"",INDEX({loc(RK, RKc[k], R0, RK1)},{p})&"")' if k in ('no', 'plate', 'plat', 'note', 'time') else \
                    f'=IF({p}=0,"",INDEX({loc(RK, RKc[k], R0, RK1)},{p}))'
                fm = HQ if k in ('fw', 'gw', 'price', 'fprice') else None
            cell = plain(ws, r, c_, f, fm)
            cell.border = Border()
    lined(ws, f'A{DZ3_0}:M{DZ3_0 + N_TRUCK - 1}', f'$N{DZ3_0}>0')
    ws.column_dimensions['N'].hidden = True
    widths(ws, {'A': 13, 'B': 19, 'C': 11, 'D': 11, 'E': 12, 'F': 13, 'G': 19, 'H': 13, 'I': 13, 'J': 9, 'K': 12, 'L': 9, 'M': 16})
    ws.freeze_panes = 'A4'


# ===================================================================== 损耗表
SH1_HDR, SH1_0 = 6, 7
SH1_T = SH1_0 + N_SHB
SH2_SEC = SH1_T + 2
SH2_HDR, SH2_0 = SH2_SEC + 1, SH2_SEC + 2
SH2_N = cap(60, 20)
SH2_T = SH2_0 + SH2_N
SH3_SEC = SH2_T + 2
SH3_HDR, SH3_0 = SH3_SEC + 1, SH3_SEC + 2
SH3_N = cap(120, 30)
SH3_T = SH3_0 + SH3_N
SH4_SEC = SH3_T + 2
SH4_HDR, SH4_0 = SH4_SEC + 1, SH4_SEC + 2
SH4_N = 30


def build_sh(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '损耗表（出库数量跟客户实收的差、汽运亏涨）', 'M')
    ws.merge_cells('A2:M2')
    c = ws['A2']
    c.value = '="期间："&TEXT(汇总起,"yyyy年m月d日")&"～"&TEXT(汇总止,"yyyy年m月d日")&"（跟【进销存汇总表】的起始、截止一样）"'
    c.font = F_SECTION
    note(ws, '①每一列火车：出库吨位（出库表加起来）跟客户实收（轨道衡，在【销售管理】填）比，损耗吨＝出库－实收（负数＝涨），损耗金额＝损耗吨'
             '×这一列的单位成本（已经算在这一列的煤炭成本里，这里只是列出来）；损耗率超过基础资料的提醒值标橙色。②按收货单位加总。③汽运亏涨：'
             '入库的矿发净重跟站收净重的差。④出库类型填「损耗」的（盘亏、前期已用），成本记在利润表的库存损耗。', 'M', row=3, height=52)
    section(ws, SH1_HDR - 1, '① 每一列（销售）')
    heads_at(ws, SH1_HDR, [('A', '出库日期'), ('B', '发运日期'), ('C', '到站／列次'), ('D', '收货单位'), ('E', '出库吨位'),
                           ('F', '起票吨位'), ('G', '轨道衡\n（客户实收）'), ('H', '损耗吨\n（出库－实收）'), ('I', '损耗率'),
                           ('J', '单位成本\n（含税）'), ('K', '损耗金额'), ('L', '起票－实收'), ('M', '状态')], height=32)
    for k in range(1, N_SHB + 1):
        r = SH1_0 + k - 1
        it = f'$O{r}'
        helper(ws, r, 'O', f'=IF({k}<=损耗n1,IFERROR(MATCH({k},批次_c_sh,0),0),0)', '0')
        g = lambda key: f'INDEX(批次_{key},{it})'
        vals = [('A', f'{g("date")}', DATE_CN), ('B', f'{g("ship")}', DATE_CN), ('C', f'{g("lie")}', None), ('D', f'{g("cus2")}', None),
                ('E', f'{g("qty")}', HQ), ('F', f'{g("tk")}', HQ), ('G', f'{g("rw")}', HQ), ('H', f'{g("loss")}', HQ),
                ('I', f'{g("lossr")}', PCTF), ('J', f'IF({g("qty")}=0,"",({g("cc")}+{g("cf")})/{g("qty")})', HQ),
                ('K', f'{g("lamt")}', HQ), ('L', f'IF(AND(ISNUMBER({g("tk")}),ISNUMBER({g("rw")})),{g("tk")}-{g("rw")},"")', HQ),
                ('M', f'CHOOSE({g("st")}+1,"","已结算","暂估","未定价")', None)]
        for col_, f, fm in vals:
            plain(ws, r, col_, f'=IF({it}=0,"",{f})', fm).border = Border()
    lined(ws, f'A{SH1_0}:M{SH1_T - 1}', f'$O{SH1_0}>0')
    cf_remind(ws, f'H{SH1_0}:I{SH1_T - 1}', f'AND(ISNUMBER($I{SH1_0}),ABS($I{SH1_0})>损耗提醒)')
    r = SH1_T
    total(ws, r, 'A', '合计')
    total(ws, r, 'E', '=SUMIFS(批次_qty,批次_f_sh,1)', HQ)
    total(ws, r, 'F', '=SUMIFS(批次_tk,批次_f_sh,1)', HQ)
    total(ws, r, 'G', '=SUMIFS(批次_rw,批次_f_sh,1)', HQ)
    total(ws, r, 'H', '=SUMIFS(批次_loss,批次_f_sh,1)', HQ)
    total(ws, r, 'I', f'=IFERROR(H{r}/SUMIFS(批次_lq,批次_f_sh,1),"")', PCTF)
    total(ws, r, 'K', '=SUMIFS(批次_lamt,批次_f_sh,1)', HQ)
    section(ws, SH2_SEC, '② 按收货单位')
    heads_at(ws, SH2_HDR, [('A', '收货单位'), ('B', '列数'), ('C', '出库吨位'), ('D', '有实收的\n出库吨位'), ('E', '客户实收'),
                           ('F', '损耗吨'), ('G', '损耗率'), ('H', '损耗金额')], height=32)
    for k in range(1, SH2_N + 1):
        r = SH2_0 + k - 1
        it = f'$O{r}'
        helper(ws, r, 'O', f'=IF({k}<=损耗n2,IFERROR(MATCH({k},wl_c,0),0),0)', '0')
        s = lambda key: f'SUMIFS(批次_{key},批次_cus_i,{it},批次_f_sh,1)'
        vals = [('A', f'INDEX(wl_name,{it})', None), ('B', f'COUNTIFS(批次_cus_i,{it},批次_f_sh,1)', '0'), ('C', s('qty'), HQ),
                ('D', s('lq'), HQ), ('E', s('rw'), HQ), ('F', s('loss'), HQ), ('G', f'IF(D{r}=0,"",F{r}/D{r})', PCTF),
                ('H', s('lamt'), HQ)]
        for col_, f, fm in vals:
            plain(ws, r, col_, f'=IF({it}=0,"",{f})', fm).border = Border()
    lined(ws, f'A{SH2_0}:H{SH2_T - 1}', f'$O{SH2_0}>0')
    section(ws, SH3_SEC, '③ 汽运亏涨（入库，按供应商）')
    heads_at(ws, SH3_HDR, [('A', '供应商'), ('B', '车数'), ('C', '矿发净重'), ('D', '站收净重'), ('E', '亏涨吨\n（站收－矿发）'),
                           ('F', '亏涨率')], height=32)
    for k in range(1, SH3_N + 1):
        r = SH3_0 + k - 1
        it = f'$O{r}'
        helper(ws, r, 'O', f'=IF({k}<=汇总n2,IFERROR(MATCH({k},kc_c2,0),0),0)', '0')
        g = lambda key: f'INDEX(kc_{key},{it})'
        vals = [('A', g('name'), None), ('B', g('it_p'), '0'), ('C', g('ifw_p'), HQ), ('D', g('inq'), HQ),
                ('E', f'{g("inq")}-{g("ifw_p")}', HQ), ('F', f'IF({g("ifw_p")}=0,"",({g("inq")}-{g("ifw_p")})/{g("ifw_p")})', PCTF)]
        for col_, f, fm in vals:
            plain(ws, r, col_, f'=IF({it}=0,"",{f})', fm).border = Border()
    lined(ws, f'A{SH3_0}:F{SH3_T - 1}', f'$O{SH3_0}>0')
    section(ws, SH4_SEC, '④ 损耗调整（出库类型＝损耗）')
    heads_at(ws, SH4_HDR, [('A', '出库日期'), ('B', '列次／备注'), ('C', '吨位'), ('D', '成本（含税）')], height=24)
    for k in range(1, SH4_N + 1):
        r = SH4_0 + k - 1
        it = f'$O{r}'
        helper(ws, r, 'O', f'=IF({k}<=损耗n4,IFERROR(MATCH({k},批次_c_ls,0),0),0)', '0')
        g = lambda key: f'INDEX(批次_{key},{it})'
        vals = [('A', g('date'), DATE_CN), ('B', g('label'), None), ('C', g('qty'), HQ), ('D', f'{g("cc")}+{g("cf")}', HQ)]
        for col_, f, fm in vals:
            plain(ws, r, col_, f'=IF({it}=0,"",{f})', fm).border = Border()
    lined(ws, f'A{SH4_0}:D{SH4_0 + SH4_N - 1}', f'$O{SH4_0}>0')
    ws.column_dimensions['O'].hidden = True
    widths(ws, {'A': 16, 'B': 16, 'C': 14, 'D': 13, 'E': 12, 'F': 11, 'G': 12, 'H': 13, 'I': 9, 'J': 11, 'K': 13, 'L': 11, 'M': 8})
    ws.freeze_panes = 'A4'


# ===================================================================== 问题清单
def build_wt(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '问题清单（红＝这一行不算，要改；橙＝注意，看一下）', 'E')
    note(ws, '每一种问题有几行、第一行在哪一行（入库明细的行会标红、橙；出库、销售管理的「问题提示」栏有字）。资金台帐、发票的问题在报表本'
             '【数据检查】。', 'E', height=30)
    heads_at(ws, 3, [('A', '表'), ('B', '问题'), ('C', '几行'), ('D', '第一行在'), ('E', '红／橙')], height=24)
    rows = []
    for code, t in sorted(RK_CODES.items(), key=lambda kv: (kv[0] < 0, kv[0])):
        rows.append((RK, t, f'COUNTIF(rk_pc,{code})', f'IFERROR(MATCH({code},rk_pc,0)+{R0 - 1},"")',
                     '红' if 0 < code < 50 else ('橙' if code >= 50 else '灰')))
    for code, t in sorted(CK_CODES.items()):
        rows.append((CK, t, f'COUNTIF(ck_pc,{code})', f'IFERROR(MATCH({code},ck_pc,0)+{R0 - 1},"")', '红' if code < 50 else '橙'))
    for code, t in sorted(XG_CODES.items()):
        rows.append((XG, t, f'COUNTIF(xgj_pc,{code})', f'IFERROR(MATCH({code},xgj_pc,0)+{R0 - 1},"")', '红' if code < 50 else '橙'))
    rows += [
        (JC, '开账日期没填（先按 2026-01-01 算）', f'IF({isdate("开账日")},0,1)', '""', '红'),
        (JC, '火车运费付给的单位不在【往来单位】表里', f'IF({idx_of("铁路单位", "往来名")}=0,1,0)', '""', '红'),
        (JC, '站台服务费付给的单位不在【往来单位】表里', f'IF({idx_of("站台单位", "往来名")}=0,1,0)', '""', '红'),
        (JC, '运输平台的结算单位不在【往来单位】表里', 'SUMPRODUCT((平台名<>"")*(平台_party=0))', '""', '红'),
        (GY, '供应商名字重复（只算第一个）', 'SUMPRODUCT((kc_name<>"")*(kc_ok=0))', '""', '红'),
        (GY, '结算单位不在【往来单位】表里', 'SUMPRODUCT((kc_ok=1)*(kc_party=0))', '""', '红'),
        (WL, '名字重复（只算第一个）', 'SUM(wl_dup)', '""', '红'),
        (WL, '没填类型（客户、供应商…）', 'SUMPRODUCT((wl_name<>"")*(wl_t=0))', '""', '橙'),
        (QK, '供应商不在【供应商】表里', 'SUM(qk_bad)', f'IFERROR(MATCH(1,qk_bad,0)+{R0 - 1},"")', '红'),
        (HZ, '截止日期库存是负数的供应商', 'SUMPRODUCT((kc_ok=1)*(kc_eq<-0.005))', '""', '橙'),
    ]
    for j, (sh, t, cnt, first, color) in enumerate(rows):
        r = 4 + j
        link(ws, r, 'A', sh, sh)
        plain(ws, r, 'B', t, wrap=True)
        plain(ws, r, 'C', f'={cnt}', '#,##0;-#,##0;')
        plain(ws, r, 'D', f'=IF(C{r}=0,"",{first})', '0')
        plain(ws, r, 'E', color)
        if color == '红':
            cf_bad(ws, f'B{r}:C{r}', f'$C{r}>0')
        elif color == '橙':
            cf_remind(ws, f'B{r}:C{r}', f'$C{r}>0')
    nm('进销存红字', f"'{WT}'!$C$4:$C${4 + len(rows) - 1}", B1)
    nm('进销存颜色', f"'{WT}'!$E$4:$E${4 + len(rows) - 1}", B1)
    widths(ws, {'A': 12, 'B': 58, 'C': 9, 'D': 10, 'E': 7})
    ws.freeze_panes = 'A4'
    return 4 + len(rows) - 1
