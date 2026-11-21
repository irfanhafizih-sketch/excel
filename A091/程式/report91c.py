"""运费跟踪, 发票跟踪, 资金报表, 费用明细, 数据检查, 结转, 报表说明 of the A091 report book."""
from rbase91 import *

N_FP = cap(150, 20)


# ===================================================================== 运费跟踪（平台运费、运费发票）
def build_yfg(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="运费跟踪（运输平台收的含税总运费、付款、运费发票）  "&期间', 'K')
    note(ws, '含税总运费＝平台收的（含服务费，入库明细填的；没填按运费单价×吨×(1＋服务费率)估算）；司机运费＝运费单价×吨（矿发、站收较小的）；'
             '服务费＝含税总运费－司机运费。付款＝资金台帐付给平台的（充值也算）；运费发票＝进项发票里对到这个平台的。应付余额负数＝预付（充值还没用完）。',
             'K', height=40)
    heads_at(ws, 4, [('A', '运输平台'), ('B', '本月车数'), ('C', '本月含税总运费'), ('D', '本月司机运费'), ('E', '本月服务费'),
                     ('F', '本月估算的车数'), ('G', '本月付款'), ('H', '本月收到运费发票'), ('I', '应付余额（月末）'),
                     ('J', '未收运费发票（月末）'), ('K', '本年含税总运费')], height=34)
    pm = lambda: f'{xr("rk_dk")},">="&月初,{xr("rk_dk")},"<="&月末'
    for i in range(1, N_PT + 1):
        r = 4 + i
        nmc = f'INDEX(rpl_name,{i})'
        pty = f'INDEX(rpl_party,{i})'
        z = lambda body: f'=IF({nmc}="","",{body})'
        plain(ws, r, 'A', f'={nmc}')
        plain(ws, r, 'B', z(f'COUNTIFS({xr("rk_pf")},{i},{pm()})'), '0')
        plain(ws, r, 'C', z(f'SUMIFS({xr("rk_fr")},{xr("rk_pf")},{i},{pm()})'), MONEYF)
        plain(ws, r, 'D', z(f'SUMIFS({xr("rk_drv")},{xr("rk_pf")},{i},{pm()})'), MONEYF)
        plain(ws, r, 'E', z(f'C{r}-D{r}'), MONEYF)
        plain(ws, r, 'F', z(f'COUNTIFS({xr("rk_pf")},{i},{xr("rk_pc")},52,{pm()})'), '0')
        plain(ws, r, 'G', z(f'IF({pty}=0,0,-SUMIFS({xr("zc_net")},{xr("zc_p")},{pty},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=2",'
                            f'{xr("zc_d")},">="&月初,{xr("zc_d")},"<="&月末))'), MONEYF)
        plain(ws, r, 'H', z(f'IF({pty}=0,0,SUMIFS({xr("jx_total")},{xr("jx_party_i")},{pty},{xr("jx_use")},1,'
                            f'{xr("jx_date_u")},">="&月初,{xr("jx_date_u")},"<="&月末))'), MONEYF)
        plain(ws, r, 'I', z(f'IF({pty}=0,"",-INDEX(wd_hm,{pty}))'), MONEYF)
        plain(ws, r, 'J', z(f'IF({pty}=0,"",INDEX(wd_np,{pty}))'), MONEYF)
        plain(ws, r, 'K', z(f'SUMIFS({xr("rk_fr")},{xr("rk_pf")},{i},{xr("rk_dk")},">="&DATE(选年,1,1),{xr("rk_dk")},"<="&月末)'),
              MONEYF)
    r = 5 + N_PT
    total(ws, r, 'A', '合计')
    for c_ in 'BCDEFGHIJK':
        total(ws, r, c_, f'=SUM({c_}5:{c_}{r - 1})', '0' if c_ in 'BF' else MONEYF)
    plain(ws, r + 1, 'A', '没填运输平台（或平台不在基础资料）的运费')
    auto(ws, r + 1, 'C', f'=SUMIFS({xr("rk_fr")},{xr("rk_pf")},"<=0",{pm()})', MONEYF)
    # by month
    r2 = r + 4
    section(ws, r2 - 1, '这一年每个月（所有平台）')
    heads_at(ws, r2, [('A', '月份'), ('B', '车数'), ('C', '含税总运费'), ('D', '司机运费'), ('E', '服务费'), ('F', '服务费率')],
             height=24)
    for m in range(1, 13):
        rr = r2 + m
        lo, hi = f'DATE(选年,{m},1)', f'EOMONTH(DATE(选年,{m},1),0)'
        per_ = f'{xr("rk_dk")},">="&{lo},{xr("rk_dk")},"<="&{hi}'
        plain(ws, rr, 'A', f'{m}月')
        plain(ws, rr, 'B', f'=COUNTIFS({xr("rk_pf")},">0",{per_})', '0')
        plain(ws, rr, 'C', f'=SUMIFS({xr("rk_fr")},{xr("rk_pf")},">0",{per_})', MONEYF)
        plain(ws, rr, 'D', f'=SUMIFS({xr("rk_drv")},{xr("rk_pf")},">0",{per_})', MONEYF)
        plain(ws, rr, 'E', f'=C{rr}-D{rr}', MONEYF)
        plain(ws, rr, 'F', f'=IF(N(D{rr})=0,"",E{rr}/D{rr})', PCTF)
    widths(ws, {'A': 22, 'B': 9, 'C': 15, 'D': 14, 'E': 13, 'F': 10, 'G': 14, 'H': 14, 'I': 15, 'J': 15, 'K': 15})
    ws.freeze_panes = 'B5'


# ===================================================================== 发票跟踪
def build_fpg(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="发票跟踪（到 "&TEXT(月末,"yyyy年m月d日")&"）"', 'F')
    note(ws, '①进项：应收的票＝开账以来买的煤（含税）、平台运费、火车运费、站台服务费；已收＝【进项发票】对到这个单位的价税合计；'
             '期初未收＝【期初往来】填的。②销项：应开＝已结算的收入（暂估的还不用开）；已开＝【销项发票】。③对不上单位的发票在资金台帐'
             '那两张表的「问题提示」看。', 'F', height=40)
    section(ws, 4, '① 进项（还没收到的票）')
    heads_at(ws, 5, [('A', '单位'), ('B', '期初未收'), ('C', '应收的票'), ('D', '已收到'), ('E', '未收'), ('F', '类型')], height=24)
    for j in list(range(1, N_FP + 1)) + [0]:
        r = 6 + j
        it = f'$H{r}'
        if j >= 1:
            helper(ws, r, 'H', f'=IFERROR(MATCH({j},wd_c_jx,0),0)', '0')
            g = lambda key: f'INDEX(wd_{key},{it})'
            z = lambda body: f'=IF({it}=0,"",{body})'
            plain(ws, r, 'A', z(g('name')))
            plain(ws, r, 'B', z(g('np0')), MONEYF)
            plain(ws, r, 'C', z(g('buyinv_c')), MONEYF)
            plain(ws, r, 'D', z(g('jx_c')), MONEYF)
            plain(ws, r, 'E', z(g('np')), MONEYF)
            plain(ws, r, 'F', z(f'IF({g("t")}=0,"",INDEX({{{",".join(chr(34) + t + chr(34) for t in WL_TYPES)}}},{g("t")}))'))
        else:
            total(ws, r, 'A', '合计')
            for c_ in 'BCDE':
                total(ws, r, c_, f'=SUM({c_}7:{c_}{6 + N_FP})', MONEYF)
    unborder(ws, 'ABCDEF', 7, 6 + N_FP)
    lined(ws, f'A7:F{6 + N_FP}', '$H7>0')
    r2 = 5 + N_FP + 4
    section(ws, r2 - 1, '② 销项（还没开的票）')
    heads_at(ws, r2, [('A', '客户'), ('B', '期初未开'), ('C', '应开（已结算）'), ('D', '已开'), ('E', '未开')], height=24)
    for j in list(range(1, N_FP + 1)) + [0]:
        r = r2 + 1 + j
        it = f'$H{r}'
        if j >= 1:
            helper(ws, r, 'H', f'=IFERROR(MATCH({j},wd_c_xx,0),0)', '0')
            g = lambda key: f'INDEX(wd_{key},{it})'
            z = lambda body: f'=IF({it}=0,"",{body})'
            plain(ws, r, 'A', z(g('name')))
            plain(ws, r, 'B', z(g('ni0')), MONEYF)
            plain(ws, r, 'C', z(g('sale_c')), MONEYF)
            plain(ws, r, 'D', z(g('xx_c')), MONEYF)
            plain(ws, r, 'E', z(g('ni')), MONEYF)
        else:
            total(ws, r, 'A', '合计')
            for c_ in 'BCDE':
                total(ws, r, c_, f'=SUM({c_}{r2 + 2}:{c_}{r2 + 1 + N_FP})', MONEYF)
    unborder(ws, 'ABCDE', r2 + 2, r2 + 1 + N_FP)
    lined(ws, f'A{r2 + 2}:E{r2 + 1 + N_FP}', f'$H{r2 + 2}>0')
    r3 = r2 + N_FP + 4
    section(ws, r3 - 1, '③ 没算进来的发票')
    for j, (lab, f) in enumerate([('进项发票：对不上单位、日期认不出来的', f'SUM({xr("jx_err")})'),
                                  ('销项发票：对不上单位、日期认不出来的', f'SUM({xr("xx_err")})')]):
        plain(ws, r3 + j, 'A', lab)
        auto(ws, r3 + j, 'B', f'={f}', '0')
    ws.column_dimensions['H'].hidden = True
    widths(ws, {'A': 26, 'B': 15, 'C': 16, 'D': 15, 'E': 15, 'F': 10})
    ws.freeze_panes = 'B7'


# ===================================================================== 资金报表
def build_zjr(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="资金报表  "&期间', 'I')
    note(ws, '每个账户：月初余额＋本月收入－本月支出＋内部转入＝月末余额（内部转账：资金台帐「对方账户」那一边）。下面按收支类别列本月、本年。',
         'I', height=30)
    heads_at(ws, 4, [('A', '账户'), ('B', '月初余额'), ('C', '本月收入'), ('D', '本月支出'), ('E', '内部转入'), ('F', '月末余额'),
                     ('G', '本年收入'), ('H', '本年支出'), ('I', '类型')], height=24)
    for i in range(1, N_ACC + 1):
        r = 4 + i
        okc = f'INDEX(ra_ok,{i})'
        z = lambda body: f'=IF({okc}=0,"",{body})'
        bal = lambda X: (f'INDEX(ra_open,{i})+SUMIFS({xr("zc_net")},{xr("zc_a")},{i},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=10",'
                         f'{xr("zc_d")},{le(X)},{xr("zc_d")},{ge("报_开账")})-SUMIFS({xr("zc_net")},{xr("zc_pe")},{i},'
                         f'{xr("zc_cls")},9,{xr("zc_d")},{le(X)},{xr("zc_d")},{ge("报_开账")})')
        per = lambda lo, hi: f'{xr("zc_d")},">"&{lo},{xr("zc_d")},"<="&{hi}'
        plain(ws, r, 'A', f'=IF({okc}=0,"",INDEX(ra_name,{i}))')
        plain(ws, r, 'B', z(bal('月初前')), MONEYF)
        plain(ws, r, 'C', z(f'SUMIFS({xr("zc_inc")},{xr("zc_a")},{i},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=10",{per("月初前", "月末")})'),
              MONEYF)
        plain(ws, r, 'D', z(f'SUMIFS({xr("zc_out")},{xr("zc_a")},{i},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=10",{per("月初前", "月末")})'),
              MONEYF)
        plain(ws, r, 'E', z(f'-SUMIFS({xr("zc_net")},{xr("zc_pe")},{i},{xr("zc_cls")},9,{per("月初前", "月末")})'), MONEYF)
        plain(ws, r, 'F', z(bal('月末')), MONEYF)
        plain(ws, r, 'G', z(f'SUMIFS({xr("zc_inc")},{xr("zc_a")},{i},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=10",{per("年初点", "月末")})'),
              MONEYF)
        plain(ws, r, 'H', z(f'SUMIFS({xr("zc_out")},{xr("zc_a")},{i},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=10",{per("年初点", "月末")})'),
              MONEYF)
        plain(ws, r, 'I', z(f'IF(INDEX(ra_tp,{i})=0,"",INDEX({{{",".join(chr(34) + t + chr(34) for t in ACC_TYPES)}}},INDEX(ra_tp,{i})))'))
    r = 5 + N_ACC
    total(ws, r, 'A', '合计')
    for c_ in 'BCDEFGH':
        total(ws, r, c_, f'=SUM({c_}5:{c_}{r - 1})', MONEYF)
    r2 = r + 3
    section(ws, r2 - 1, '按收支类别')
    heads_at(ws, r2, [('A', '收支类别'), ('B', '类型'), ('C', '本月收入'), ('D', '本月支出'), ('E', '本年收入'), ('F', '本年支出')], height=24)
    for i in range(1, N_CAT + 1):
        rr = r2 + i
        okc = f'INDEX(rcat_ok,{i})'
        z = lambda body: f'=IF({okc}=0,"",{body})'
        per = lambda lo: f'{xr("zc_d")},">"&{lo},{xr("zc_d")},"<="&月末'
        plain(ws, rr, 'A', f'=IF({okc}=0,"",INDEX(rcat_name,{i}))')
        plain(ws, rr, 'B', z(f'IF(INDEX(rcat_t,{i})=0,"",INDEX({{{",".join(chr(34) + t + chr(34) for t in CAT_TYPES)}}},INDEX(rcat_t,{i})))'))
        for c_, k, lo in (('C', 'inc', '月初前'), ('D', 'out', '月初前'), ('E', 'inc', '年初点'), ('F', 'out', '年初点')):
            plain(ws, rr, c_, z(f'SUMIFS({xr("zc_" + k)},{xr("zc_cat")},{i},{xr("zc_cls")},"<11",{per(lo)})'), MONEYF)
    rr = r2 + N_CAT + 1
    plain(ws, rr, 'A', '待查（类别、单位、对方账户没对上的）')
    for c_, k, lo in (('C', 'inc', '月初前'), ('D', 'out', '月初前'), ('E', 'inc', '年初点'), ('F', 'out', '年初点')):
        auto(ws, rr, c_, f'=SUMIFS({xr("zc_" + k)},{xr("zc_cls")},10,{xr("zc_d")},">"&{lo},{xr("zc_d")},"<="&月末)', MONEYF)
    widths(ws, {'A': 24, 'B': 15, 'C': 15, 'D': 15, 'E': 15, 'F': 15, 'G': 15, 'H': 15, 'I': 10})
    ws.freeze_panes = 'B5'


# ===================================================================== 费用明细
def build_fym(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="费用明细（资金台帐的费用、其他收入类）  "&选年&"年"', 'O')
    heads_at(ws, 3, [('A', '收支类别'), ('B', '利润表项目')] + [(CL(2 + m), f'{m}月') for m in range(1, 13)] + [('O', '本年')],
             height=24)
    for i in range(1, N_CAT + 1):
        r = 4 + i
        okc = f'AND(INDEX(rcat_ok,{i})=1,OR(INDEX(rcat_t,{i})={CT["费用"]},INDEX(rcat_t,{i})={CT["其他收入"]}))'
        plain(ws, r, 'A', f'=IF({okc},INDEX(rcat_name,{i}),"")')
        plain(ws, r, 'B', f'=IF(AND({okc},INDEX(rcat_it,{i})>0),INDEX({{{",".join(chr(34) + t + chr(34) for t in PL_ITEMS)}}},'
                          f'INDEX(rcat_it,{i})),"")')
        for m in range(1, 13):
            lo, hi = f'DATE(选年,{m},1)', f'EOMONTH(DATE(选年,{m},1),0)'
            f = (f'-SUMIFS({xr("zc_net")},{xr("zc_cat")},{i},{xr("zc_cls")},"<11",{xr("zc_d")},">="&{lo},{xr("zc_d")},"<="&{hi},'
                 f'{xr("zc_d")},{ge("报_开账")})')
            plain(ws, r, CL(2 + m), f'=IF({okc},{f},"")', MONEYF)
        plain(ws, r, 'O', f'=IF(A{r}="","",SUM(C{r}:N{r}))', MONEYF)
    r = 4
    total(ws, r, 'A', '合计（支出为正、收入为负）')
    for c_ in [CL(2 + m) for m in range(1, 14)]:
        total(ws, r, c_, f'=SUM({c_}5:{c_}{4 + N_CAT})', MONEYF)
    widths(ws, {'A': 22, 'B': 12, 'O': 15})
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 12
    ws.freeze_panes = 'C5'


# ===================================================================== 数据检查
def build_sjj(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '数据检查（红＝要改；橙＝注意）', 'D')
    heads_at(ws, 3, [('A', '在哪一本'), ('B', '问题'), ('C', '几个'), ('D', '红／橙')], height=24)
    rows = [
        ('进销存', '进销存【问题清单】里的红字（入库、出库、销售管理、基础资料）',
         f'SUMIFS({xr("进销存红字")},{xr("进销存颜色")},"红")', '红'),
        ('资金台帐', '资金台帐分不清的（类别没选、要填往来单位没填、对方账户不对：算待查）',
         f'SUM({xr("zc_err")})', '红'),
        ('资金台帐', '往来调整没填对的（日期、单位、类型）', f'SUM({xr("zt_err")})', '红'),
        ('资金台帐', '期初往来没填对的（项目、单位）', f'SUM({xr("zq_err")})', '红'),
        ('资金台帐', '进项、销项发票对不上单位的', f'SUM({xr("jx_err")})+SUM({xr("xx_err")})', '橙'),
        ('报表本', '单位不在往来单位表里的货款（供应商的结算单位、平台、收货单位）', f'IF(ABS(INDEX(wd_hm,{PU}))>0.005,1,0)', '红'),
        ('报表本', '还没定价的列次（成本挂在发出商品）', f'COUNTIFS({xr("批次_st")},3,{xr("批次_typ")},1)', '橙'),
        ('报表本', '暂估的列次（只有合同单价）', f'COUNTIF({xr("批次_st")},2)', '橙'),
        ('报表本', '资产负债表核对（月末）不是 0', 'IF(ABS(资产核对月末)>0.005,1,0)', '红'),
        ('报表本', '资产负债表核对（年初）不是 0', 'IF(ABS(资产核对年初)>0.005,1,0)', '红'),
    ]
    for j, (book, t, f, color) in enumerate(rows):
        r = 4 + j
        plain(ws, r, 'A', book)
        plain(ws, r, 'B', t, wrap=True)
        plain(ws, r, 'C', f'={f}', '0')
        plain(ws, r, 'D', color)
        if color == '红':
            cf_bad(ws, f'B{r}:C{r}', f'$C{r}>0')
        else:
            cf_remind(ws, f'B{r}:C{r}', f'$C{r}>0')
    r1 = 4 + len(rows) - 1
    total(ws, r1 + 1, 'B', '红字合计')
    total(ws, r1 + 1, 'C', f'=SUMIFS(C4:C{r1},D4:D{r1},"红")', '0')
    total(ws, r1 + 2, 'B', '橙字合计')
    total(ws, r1 + 2, 'C', f'=SUMIFS(C4:C{r1},D4:D{r1},"橙")', '0')
    nm('数据检查红', f"'{SJJ}'!$C${r1 + 1}", B3)
    nm('数据检查橙', f"'{SJJ}'!$C${r1 + 2}", B3)
    widths(ws, {'A': 10, 'B': 62, 'C': 8, 'D': 7})


# ===================================================================== 结转（换新的一套用）
def build_jz(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '="结转（到 "&TEXT(月末,"yyyy年m月d日")&"，新的一套的期初照这个填）"', 'H')
    note(ws, '入库明细满了（或者到年底想换一套）的时候用：新的一套的开账日期填这一天的下一天，①库存填进【期初库存】（库存按【进销存汇总表】的'
             '截止日期算，结转以前先把那里的截止日期设成同一天），②往来填进【期初往来】（正数、负数分应收／应付…），③账户余额填进【账户和类别】。'
             '还没定价的列次（发出商品）要先定价或者记在新的一套。', 'H', height=52)
    section(ws, 4, '① 库存（进销存汇总表截止那天）')
    heads_at(ws, 5, [('A', '供应商'), ('B', '数量（吨）'), ('C', '含税单价'), ('D', '含税金额'), ('E', '运费单价'), ('F', '运费金额')], height=24)
    n1 = cap(150, 30)
    for j in range(1, n1 + 1):
        r = 5 + j
        it = f'$J{r}'
        helper(ws, r, 'J', f'=IFERROR(MATCH({j},{xr("kc_c4")},0),0)', '0')
        g = lambda key: f'INDEX({xr("kc_" + key)},{it})'
        z = lambda body: f'=IF({it}=0,"",{body})'
        plain(ws, r, 'A', z(g('name')))
        plain(ws, r, 'B', z(g('eq')), QTYF)
        plain(ws, r, 'C', z(f'IF(ABS({g("eq")})<0.005,"",{g("ec")}/{g("eq")})'), PRICEF)
        plain(ws, r, 'D', z(g('ec')), MONEYF)
        plain(ws, r, 'E', z(f'IF(ABS({g("eq")})<0.005,"",{g("ef")}/{g("eq")})'), PRICEF)
        plain(ws, r, 'F', z(g('ef')), MONEYF)
    lined(ws, f'A6:F{5 + n1}', '$J6>0')
    r2 = 5 + n1 + 3
    section(ws, r2 - 1, '② 往来（月末）')
    heads_at(ws, r2, [('A', '往来单位'), ('B', '项目'), ('C', '金额'), ('D', '其他往来'), ('E', '借款'), ('F', '未收票'), ('G', '未开票')],
             height=24)
    n2 = cap(300, 40)
    for j in range(1, n2 + 1):
        r = r2 + j
        it = j
        okc = f'AND(INDEX(wd_ok,{it})=1,OR(ABS(INDEX(wd_hm,{it}))>0.005,ABS(INDEX(wd_om,{it}))>0.005,ABS(INDEX(wd_lm,{it}))>0.005,'
        okc += f'ABS(INDEX(wd_np,{it}))>0.005,ABS(INDEX(wd_ni,{it}))>0.005))'
        h = f'INDEX(wd_hm,{it})'
        plain(ws, r, 'A', f'=IF({okc},INDEX(wd_name,{it}),"")')
        plain(ws, r, 'B', f'=IF({okc},IF(INDEX(wd_cls,{it})=1,IF({h}>=0,"应收账款","预收账款"),IF({h}>=0,"预付账款","应付账款")),"")')
        plain(ws, r, 'C', f'=IF({okc},ABS({h}),"")', MONEYF)
        plain(ws, r, 'D', f'=IF({okc},INDEX(wd_om,{it}),"")', MONEYF)
        plain(ws, r, 'E', f'=IF({okc},INDEX(wd_lm,{it}),"")', MONEYF)
        plain(ws, r, 'F', f'=IF({okc},INDEX(wd_np,{it}),"")', MONEYF)
        plain(ws, r, 'G', f'=IF({okc},INDEX(wd_ni,{it}),"")', MONEYF)
    r3 = r2 + n2 + 3
    section(ws, r3 - 1, '③ 账户余额（月末）')
    heads_at(ws, r3, [('A', '账户'), ('B', '余额')], height=24)
    for i in range(1, N_ACC + 1):
        r = r3 + i
        plain(ws, r, 'A', f"=IF(INDEX(ra_ok,{i})=0,\"\",INDEX(ra_name,{i}))")
        plain(ws, r, 'B', f"=IF(A{r}=\"\",\"\",'{ZJR}'!F{4 + i})", MONEYF)
    ws.column_dimensions['J'].hidden = True
    widths(ws, {'A': 24, 'B': 14, 'C': 15, 'D': 15, 'E': 13, 'F': 14, 'G': 14})


# ===================================================================== 报表说明
REPORT_TEXT = [
    ('三本怎么连', ['A091-1_进销存（入库、出库、销售管理、库存）、A091-2_资金台帐（收钱付钱、发票）、A091-3_报表本（这一本）放在同一个资料夹，'
                    '打开报表本时选「更新连结」；资金台帐的往来单位下拉清单也是从进销存读的。改了进销存或资金台帐以后，先存档，报表本再更新连结。']),
    ('口径', ['内账，全部按含税：入库单价已经含税（不含税的×1.13），运费是平台收的含税总运费（含服务费），交的税按实际记在税金及附加。',
              '每一列火车在发运日期（没填＝出库日期）算收入和成本：已结算的按结算金额，没结算的按合同单价暂估，没有单价的不算'
              '（成本挂在资产负债表的发出商品）。成本＝出库的煤（每个供应商移动加权平均）＋汽运运费＋火车运费＋站台服务费。',
              '往来：每个单位一个货款余额（客户：发货＋，收款－；供应商：到场的煤款－，付款＋；平台：运费－，付款＋；铁路、站台：'
              '火车运费、站台服务费－，付款＋），资产负债表按正负分应收／预收、应付／预付。']),
    ('每张报表', ['首页：选年、月；利润表：本月、本年、每个月；资产负债表：月末、年初；客户利润：按收货单位每个月；应收账款、应付账款：'
                  '这个月的期初、增加、收付款、期末；客户对账单、供应商对账单：选单位和起止日期，一笔一行；运费跟踪：平台运费、服务费、付款、'
                  '运费发票；发票跟踪：还没收、还没开的票；资金报表、费用明细；数据检查；结转。']),
]


def build_bsm(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '报表说明', 'B')
    r = 3
    for head_, lines in REPORT_TEXT:
        section(ws, r, head_)
        r += 1
        for t in lines:
            c = ws.cell(r, 2, t)
            c.font = F_PLAIN
            c.alignment = A_WRAP
            ws.row_dimensions[r].height = max(18, 15 * (len(t) // 52 + 1))
            r += 1
        r += 1
    widths(ws, {'A': 4, 'B': 110})
