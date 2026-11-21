"""首页, 利润表, 资产负债表, 客户利润 of the A091 report book."""
from rbase91 import *

PL_LINES = [
    ('rev', '一、营业收入（煤炭销售）', 'b'),
    ('cost', '二、营业成本', 'b'),
    ('coal', '煤炭采购成本（含税）', 'l'),
    ('frt', '汽运运费（含税，含平台服务费）', 'l'),
    ('rail', '火车运费', 'l'),
    ('stn', '站台服务费', 'l'),
    ('loss', '库存损耗（出库类型＝损耗）', 'l'),
    ('cadj', '成本调整（供应商、平台扣款）', 'l'),
    ('gp', '三、毛利', 'b'),
    ('pl4', '减：税金及附加', 'l'),
    ('pl1', '销售费用', 'l'),
    ('pl2', '管理费用', 'l'),
    ('pl3', '财务费用', 'l'),
    ('pl5', '加：其他收益', 'l'),
    ('pl6', '营业外收入', 'l'),
    ('pl7', '减：营业外支出', 'l'),
    ('tp', '四、利润总额', 'b'),
    ('pl8', '减：所得税费用', 'l'),
    ('profit', '五、净利润', 'b'),
]
PL_ROW0 = 5
PL_ROW = {k: PL_ROW0 + i for i, (k, _l, _t) in enumerate(PL_LINES)}
MEMO0 = PL_ROW0 + len(PL_LINES) + 1


def kmonth(m):
    return f'(选年*12+{m}-开账mi+1)'


def build_pl(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=报_公司名&"  利润表（内账，含税）"', 'Q')
    ws['A2'] = '="期间："&期间&"            单位：元"'
    ws['A2'].font = F_TOTAL
    heads_at(ws, 4, [('A', '项目'), ('B', '行次'), ('C', '本月'), ('D', '本年累计')]
             + [(CL(4 + m), f'{m}月') for m in range(1, 13)] + [('Q', '说明')], height=30)
    for i, (k, label, t) in enumerate(PL_LINES):
        rr = PL_ROW[k]
        c = plain(ws, rr, 'A', label if t == 'b' else '    ' + label)
        if t == 'b':
            c.font = F_TOTAL
        plain(ws, rr, 'B', i + 1)
        if k == 'tp':
            f = lambda col_: (f'={col_}{PL_ROW["gp"]}-{col_}{PL_ROW["pl4"]}-{col_}{PL_ROW["pl1"]}-{col_}{PL_ROW["pl2"]}-'
                              f'{col_}{PL_ROW["pl3"]}+{col_}{PL_ROW["pl5"]}+{col_}{PL_ROW["pl6"]}-{col_}{PL_ROW["pl7"]}')
            cells = {'C': f('C'), 'D': f('D')}
            for m in range(1, 13):
                col_ = CL(4 + m)
                cells[col_] = f'=IF({col_}{PL_ROW["gp"]}="","",{f(col_)[1:]})'
        else:
            cells = {'C': f'={mval(k, "选k")}', 'D': f'={year_sum(k)}'}
            for m in range(1, 13):
                km = kmonth(m)
                cells[CL(4 + m)] = f'=IF(AND({km}>=1,{km}<={NM},{m}<=选月),INDEX(md_{k},{km}),"")'
        for col_, f in cells.items():
            (total if t == 'b' else auto)(ws, rr, col_, f, MONEYF)
    notes = {'rev': '已结算的按结算金额，没结算的按合同单价暂估（销售管理）；没有单价的列次不算（成本在发出商品）',
             'coal': '出库的移动加权平均成本（含税）', 'frt': '平台收的含税总运费（含服务费），按出库摊进成本',
             'rail': '销售管理的火车运费', 'stn': '销售管理的站台服务费（空＝起票吨位×单价，没有起票吨位按出库吨位）',
             'gp': '按客户看【客户利润】', 'pl2': '资金台帐「费用」类，按收支类别的利润表项目'}
    for k, t in notes.items():
        ws.cell(PL_ROW[k], 17, t).font = F_NOTE
    r = MEMO0
    section(ws, r, '附：')
    memo = [('发运吨位（算进利润的列次，出库吨位）', 'qty', CNT.replace('#,##0', '#,##0.00')),
            ('列数', 'nb', '0')]
    for j, (lab, key, fm) in enumerate(memo):
        rr = r + 1 + j
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'C', f'={mval(key, "选k")}', QTYF)
        auto(ws, rr, 'D', f'={year_sum(key)}', QTYF)
        for m in range(1, 13):
            km = kmonth(m)
            auto(ws, rr, CL(4 + m), f'=IF(AND({km}>=1,{km}<={NM},{m}<=选月),INDEX(md_{key},{km}),"")', QTYF)
    rr = r + 1 + len(memo)
    plain(ws, rr, 'A', '单吨毛利')
    for col_ in ['C', 'D'] + [CL(4 + m) for m in range(1, 13)]:
        auto(ws, rr, col_, f'=IF(N({col_}{r + 1})=0,"",{col_}{PL_ROW["gp"]}/{col_}{r + 1})', PRICEF)
    rr += 1
    plain(ws, rr, 'A', '没有单价的列次（成本先挂发出商品，没算进来）')
    auto(ws, rr, 'C', f'={S("批次_ccf", ("批次_typ", "1"), ("批次_st", "3"), ("批次_cd", ge("月初")), ("批次_cd", le("月末")))}', MONEYF)
    auto(ws, rr, 'D', f'={S("批次_ccf", ("批次_typ", "1"), ("批次_st", "3"), ("批次_cd", ge("DATE(选年,1,1)")), ("批次_cd", le("月末")))}', MONEYF)
    widths(ws, {'A': 34, 'B': 5, 'C': 15, 'D': 15, 'Q': 46})
    for m in range(1, 13):
        ws.column_dimensions[CL(4 + m)].width = 14
    ws.freeze_panes = 'C5'
    PRINT[3][PLS] = f"'{PLS}'!$A$1:$P${rr}"
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 资产负债表
BS_ASSET = ['cash', 'ar', 'pre', 'oar', 'inv', 'ship', 'tq_a', 'ta']
BS_LIAB = ['ap', 'adv', 'oap', 'loan', 'tq_l', 'tl', 'cap', 'ret', 'te', 'tle']
BS_LABEL = {'cash': '货币资金', 'ar': '应收账款', 'pre': '预付账款', 'oar': '其他应收款', 'inv': '存货（站台上的煤，含税含运费）',
            'ship': '发出商品（还没定价的列次）', 'tq_a': '待查（资金台帐分不清的、单位不在表里的）', 'ta': '资产合计',
            'ap': '应付账款', 'adv': '预收账款', 'oap': '其他应付款', 'loan': '短期借款', 'tq_l': '待查（资金台帐分不清的、单位不在表里的）',
            'tl': '负债合计', 'cap': '实收资本', 'ret': '未分配利润', 'te': '所有者权益合计', 'tle': '负债和所有者权益合计'}
BS0 = 5


def bs_values(X, col):
    """formulas of every line at day X (col = 'm' for 月末, 'y' for 年初点)"""
    h = f'wd_h{col}'
    o = f'wd_o{col}'
    lcol = f'wd_l{col}'
    cash = (f'SUMIFS(ra_open,ra_ok,1)+SUMIFS({xr("zc_net")},{xr("zc_cls")},">=1",{xr("zc_cls")},"<=8",{xr("zc_d")},{le(X)},'
            f'{xr("zc_d")},{ge("报_开账")})+SUMIFS({xr("zc_net")},{xr("zc_cls")},10,{xr("zc_d")},{le(X)},{xr("zc_d")},{ge("报_开账")})')
    inv = (f'SUMIFS({xr("qk_c")},{xr("qk_k")},">0")+SUMIFS({xr("qk_f")},{xr("qk_k")},">0")'
           f'+SUMIFS({xr("rk_amt")},{xr("rk_dk")},{le(X)})+SUMIFS({xr("rk_fr")},{xr("rk_dk")},{le(X)})'
           f'-SUMIFS({xr("ck_ccost")},{xr("ck_okd")},{le(X)})-SUMIFS({xr("ck_cfrt")},{xr("ck_okd")},{le(X)})')
    ship = (f'SUMIFS({xr("批次_ccf")},{xr("批次_typ")},1,{xr("批次_st")},3,{xr("批次_date")},{le(X)},{xr("批次_used")},1)'
            f'+SUMIFS({xr("批次_ccf")},{xr("批次_typ")},1,{xr("批次_st")},">=1",{xr("批次_st")},"<=2",{xr("批次_date")},{le(X)},'
            f'{xr("批次_cd")},{gt(X)},{xr("批次_used")},1)'
            f'+SUMIFS({xr("批次_rs")},{xr("批次_typ")},1,{xr("批次_st")},3,{xr("批次_cd")},{le(X)},{xr("批次_used")},1)')
    tq = (f'(INDEX({h},{PU})-SUMIFS({xr("zc_net")},{xr("zc_cls")},10,{xr("zc_d")},{le(X)},{xr("zc_d")},{ge("报_开账")}))')
    cap = (f'SUMIFS({xr("zq_amt")},{xr("zq_it")},{QI["实收资本"]},{xr("zq_err")},0)'
           f'+SUMIFS({xr("zc_net")},{xr("zc_cls")},7,{xr("zc_d")},{le(X)},{xr("zc_d")},{ge("报_开账")})')
    ret = (f'开账倒算+SUMIFS(md_profit,md_me,"<="&{X})'
           f'+SUMIFS({xr("zc_net")},{xr("zc_cls")},8,{xr("zc_d")},{le(X)},{xr("zc_d")},{ge("报_开账")})')
    return {
        'cash': cash,
        'ar': f'SUMIFS({h},wd_cls,1,{h},">0",wd_ok,1)',
        'pre': f'SUMIFS({h},wd_cls,2,{h},">0",wd_ok,1)',
        'oar': f'SUMIFS({o},{o},">0",wd_ok,1)',
        'inv': inv,
        'ship': ship,
        'tq_a': f'MAX(0,{tq})',
        'ap': f'-SUMIFS({h},wd_cls,2,{h},"<0",wd_ok,1)',
        'adv': f'-SUMIFS({h},wd_cls,1,{h},"<0",wd_ok,1)',
        'oap': f'-SUMIFS({o},{o},"<0",wd_ok,1)',
        'loan': f'SUMIFS({lcol},wd_ok,1)',
        'tq_l': f'MAX(0,-{tq})',
        'cap': cap,
        'ret': ret,
    }


def build_bs(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=报_公司名&"  资产负债表（内账，含税）"', 'G')
    ws['A2'] = '="月末："&TEXT(月末,"yyyy年m月d日")&"        年初："&TEXT(年初点,"yyyy年m月d日")&"        单位：元"'
    ws['A2'].font = F_TOTAL
    note(ws, '年初＝选的那一年 1 月 1 日的前一天（开账那一年＝开账前一天，就是期初）。应收、预收按每个客户的余额分正负；应付、预付按每个'
             '供应商（结算单位）、平台、铁路、站台分正负。未分配利润＝开账那天倒算（资产－负债－实收资本）＋开账以来的利润－股东取款。'
             '最下面的核对应该是 0。', 'G', row=3, height=40)
    heads_at(ws, 4, [('A', '资产'), ('B', '月末'), ('C', '年初'), ('E', '负债和所有者权益'), ('F', '月末'), ('G', '年初')], height=24)
    vm, vy = bs_values('月末', 'm'), bs_values('年初点', 'y')
    rows = {}
    for j, k in enumerate(BS_ASSET):
        r = BS0 + j
        rows[k] = r
        bold = k == 'ta'
        (total if bold else plain)(ws, r, 'A', BS_LABEL[k])
        if k == 'ta':
            for col_ in 'BC':
                total(ws, r, col_, f'=SUM({col_}{BS0}:{col_}{r - 1})', MONEYF)
        else:
            auto(ws, r, 'B', f'={vm[k]}', MONEYF)
            auto(ws, r, 'C', f'={vy[k]}', MONEYF)
    for j, k in enumerate(BS_LIAB):
        r = BS0 + j
        rows[k] = r
        bold = k in ('tl', 'te', 'tle')
        (total if bold else plain)(ws, r, 'E', BS_LABEL[k])
        if k == 'tl':
            for col_ in 'FG':
                total(ws, r, col_, f'=SUM({col_}{BS0}:{col_}{r - 1})', MONEYF)
        elif k == 'te':
            for col_ in 'FG':
                total(ws, r, col_, f'={col_}{rows["cap"]}+{col_}{rows["ret"]}', MONEYF)
        elif k == 'tle':
            for col_ in 'FG':
                total(ws, r, col_, f'={col_}{rows["tl"]}+{col_}{rows["te"]}', MONEYF)
        else:
            auto(ws, r, 'F', f'={vm[k]}', MONEYF)
            auto(ws, r, 'G', f'={vy[k]}', MONEYF)
    rc = BS0 + max(len(BS_ASSET), len(BS_LIAB)) + 1
    total(ws, rc, 'A', '核对：资产－负债和权益（应该是 0）')
    total(ws, rc, 'B', f'=ROUND(B{rows["ta"]}-F{rows["tle"]},2)', MONEYF)
    total(ws, rc, 'C', f'=ROUND(C{rows["ta"]}-G{rows["tle"]},2)', MONEYF)
    cf_bad(ws, f'B{rc}:C{rc}', f'ABS(B{rc})>0.005')
    nm('资产核对月末', f"'{BSS}'!$B${rc}", B3)
    nm('资产核对年初', f"'{BSS}'!$C${rc}", B3)
    for k in ('cash', 'ar', 'pre', 'inv', 'ship', 'ap', 'adv', 'tq_a', 'tq_l', 'ret', 'ta'):
        col_ = 'B' if k in BS_ASSET else 'F'
        nm(f'BS_{k}', f"'{BSS}'!${col_}${rows[k]}", B3)
    # 开账倒算 (the opening equity worked out)
    r0 = rc + 2
    section(ws, r0, '开账那天（倒算未分配利润）')
    items = [('账户期初合计', 'SUMIFS(ra_open,ra_ok,1)'),
             ('期初库存（含税含运费）', f'SUMIFS({xr("qk_c")},{xr("qk_k")},">0")+SUMIFS({xr("qk_f")},{xr("qk_k")},">0")'),
             ('期初往来（货款：应收＋预付－应付－预收）', 'SUMIFS(wd_h0,wd_ok,1)'),
             ('期初其他往来（其他应收－其他应付）', 'SUMIFS(wd_o0,wd_ok,1)'),
             ('期初借款', '-SUMIFS(wd_l0,wd_ok,1)'),
             ('期初实收资本', f'-SUMIFS({xr("zq_amt")},{xr("zq_it")},{QI["实收资本"]},{xr("zq_err")},0)')]
    for j, (lab, f) in enumerate(items):
        plain(ws, r0 + 1 + j, 'A', lab)
        auto(ws, r0 + 1 + j, 'B', f'={f}', MONEYF)
    rt = r0 + 1 + len(items)
    total(ws, rt, 'A', '开账倒算的未分配利润')
    total(ws, rt, 'B', f'=SUM(B{r0 + 1}:B{rt - 1})', MONEYF)
    nm('开账倒算', f"'{BSS}'!$B${rt}", B3)
    widths(ws, {'A': 40, 'B': 16, 'C': 16, 'D': 2, 'E': 40, 'F': 16, 'G': 16})
    ws.freeze_panes = 'A5'
    PRINT[3][BSS] = f"'{BSS}'!$A$1:$G${rt}"


# ===================================================================== 客户利润（按收货单位，按月）
N_KHL = cap(60, 15)
KH_COLS = [('B', '列数', 'n'), ('C', '出库吨位', 'qty'), ('D', '收入（含税）', 'rev'), ('E', '煤炭成本', 'cc'), ('F', '汽运运费', 'cf'),
           ('G', '火车运费', 'rail'), ('H', '站台服务费', 'stn'), ('I', '收入调整\n（折让，往来调整）', 'adj'), ('J', '毛利', 'gp'),
           ('K', '毛利率', 'gpr'), ('L', '单吨毛利', 'gpt'), ('M', '其中暂估收入', 'est')]


def kh_adj(who, lo, hi):
    """收入调整 (往来调整 type 1, a 折让) of the customer `who` (None = every one) with 日期 in [lo, hi], as a negative number"""
    p_ = f'{xr("zt_p")},{who},' if who else ''
    return (f'-SUMIFS({xr("zt_amt")},{p_}{xr("zt_tt")},1,{xr("zt_err")},0,{xr("zt_d")},">="&{lo},{xr("zt_d")},"<="&{hi})')


def kh_block(ws, r_hdr, lo, hi, label):
    """one block: 合计 right under the header, then the customers (wd_c_kh list) × the columns, for batches with 确认日 in
    [lo, hi]"""
    section(ws, r_hdr - 1, label)
    heads_at(ws, r_hdr, [('A', '收货单位')] + [(c_, h) for c_, h, _k in KH_COLS], height=30)
    st12 = f'{xr("批次_st")},">=1",{xr("批次_st")},"<=2"'
    per_ = f'{xr("批次_cd")},">="&{lo},{xr("批次_cd")},"<="&{hi}'
    for j in range(0, N_KHL + 1):
        r = r_hdr + 1 + j
        it = f'$O{r}'
        if j >= 1:
            helper(ws, r, 'O', f'=IFERROR(MATCH({j},wd_c_kh,0),0)', '0')
            cus = f'{xr("批次_cus_i")},{it}'
            g = lambda body: f'=IF({it}=0,"",{body})'
            plain(ws, r, 'A', g(f'INDEX(wd_name,{it})'))
        else:
            helper(ws, r, 'O', '=-1', '0')
            cus = f'{xr("批次_used")},1'
            g = lambda body: f'={body}'
            total(ws, r, 'A', '合计')
        s_ = lambda key: f'SUMIFS({xr("批次_" + key)},{cus},{st12},{per_})'
        adj = kh_adj(it if j >= 1 else None, lo, hi)
        vals = {'n': f'COUNTIFS({cus},{st12},{per_})', 'qty': s_('qty'), 'rev': s_('rev'), 'cc': s_('cc'), 'cf': s_('cf'),
                'rail': s_('rail'), 'stn': s_('stn'), 'adj': adj, 'gp': f'{s_("gp")}+{adj}',
                'gpr': f'IF(N(D{r})=0,"",J{r}/D{r})', 'gpt': f'IF(N(C{r})=0,"",J{r}/C{r})',
                'est': f'SUMIFS({xr("批次_rev")},{cus},{xr("批次_st")},2,{per_})'}
        for c_, h, k in KH_COLS:
            fm = PCTF if k == 'gpr' else ('0' if k == 'n' else (QTYF if k == 'qty' else MONEYF))
            (total if j == 0 else plain)(ws, r, c_, g(vals[k]), fm)
    unborder(ws, 'ABCDEFGHIJKLM', r_hdr + 2, r_hdr + 1 + N_KHL)
    lined(ws, f'A{r_hdr + 2}:M{r_hdr + 1 + N_KHL}', f'$O{r_hdr + 2}>0')
    return r_hdr + N_KHL + 1


def build_khl(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="客户利润（按收货单位，含税）  "&期间', 'M')
    note(ws, '每一列火车算在发运日期（没填发运日期＝出库日期）那个月。收入：已结算的按结算金额，没结算的按合同单价暂估（「其中暂估收入」）；'
             '没有单价的列次不算（成本先挂发出商品，下面列出来）。成本＝出库的煤炭成本（移动加权平均，含税）＋汽运运费＋火车运费＋站台服务费；'
             '给这个客户的折让（往来调整「收入调整」）在毛利里扣掉。库存损耗、成本调整（供应商、平台扣款）不分客户，只在利润表。'
             '③是这一年每个月的毛利。', 'M', height=40)
    r = kh_block(ws, 5, '月初', '月末', '① 本月')
    r = kh_block(ws, r + 3, 'DATE(选年,1,1)', '月末', '② 本年累计（1 月到选的月份）')
    r3 = r + 3
    section(ws, r3 - 1, '③ 每个月的毛利')
    heads_at(ws, r3, [('A', '收货单位')] + [(CL(1 + m), f'{m}月') for m in range(1, 13)] + [('N', '全年')], height=24)
    st12 = f'{xr("批次_st")},">=1",{xr("批次_st")},"<=2"'
    for j in range(0, N_KHL + 1):
        rr = r3 + 1 + j
        it = f'$P{rr}'
        if j >= 1:
            helper(ws, rr, 'P', f'=IFERROR(MATCH({j},wd_c_kh,0),0)', '0')
            cus = f'{xr("批次_cus_i")},{it}'
            plain(ws, rr, 'A', f'=IF({it}=0,"",INDEX(wd_name,{it}))')
        else:
            cus = f'{xr("批次_used")},1'
            total(ws, rr, 'A', '合计')
        for m in range(1, 13):
            lo, hi = f'DATE(选年,{m},1)', f'EOMONTH(DATE(选年,{m},1),0)'
            f = (f'SUMIFS({xr("批次_gp")},{cus},{st12},{xr("批次_cd")},">="&{lo},{xr("批次_cd")},"<="&{hi})'
                 f'+{kh_adj(it if j >= 1 else None, lo, hi)}')
            (total if j == 0 else plain)(ws, rr, CL(1 + m), f'=IF({it}=0,"",{f})' if j >= 1 else f'={f}', MONEYF)
        (total if j == 0 else plain)(ws, rr, 'N', f'=IF(A{rr}="","",SUM(B{rr}:M{rr}))', MONEYF)
    unborder(ws, 'ABCDEFGHIJKLMN', r3 + 2, r3 + 1 + N_KHL)
    lined(ws, f'A{r3 + 2}:N{r3 + 1 + N_KHL}', f'$P{r3 + 2}>0')
    r4 = r3 + N_KHL + 4
    section(ws, r4 - 1, '④ 本月还没定价的列次（成本先挂发出商品）')
    heads_at(ws, r4, [('A', '批次'), ('B', '收货单位'), ('C', '出库吨位'), ('D', '成本（含税）')], height=24)
    for j in range(1, 31):
        rr = r4 + j
        prev = '0' if j == 1 else f'$Q{rr - 1}'
        helper(ws, rr, 'Q', (f'=IFERROR(_xlfn.MINIFS({xr("批次_skey")},{xr("批次_st")},3,{xr("批次_typ")},1,{xr("批次_skey")},">"&{prev},'
                             f'{xr("批次_cd")},">="&月初,{xr("批次_cd")},"<="&月末),0)') if j == 1 else
               (f'=IF({prev}=0,0,IFERROR(_xlfn.MINIFS({xr("批次_skey")},{xr("批次_st")},3,{xr("批次_typ")},1,'
                f'{xr("批次_skey")},">"&{prev},{xr("批次_cd")},">="&月初,{xr("批次_cd")},"<="&月末),0))'), '0')
        b = f'MOD($Q{rr},100000)'
        g = lambda key: f'INDEX({xr("批次_" + key)},{b})'
        plain(ws, rr, 'A', f'=IF($Q{rr}=0,"",{g("label")})')
        plain(ws, rr, 'B', f'=IF($Q{rr}=0,"",{g("cus2")})')
        plain(ws, rr, 'C', f'=IF($Q{rr}=0,"",{g("qty")})', QTYF)
        plain(ws, rr, 'D', f'=IF($Q{rr}=0,"",{g("ccf")})', MONEYF)
    unborder(ws, 'ABCD', r4 + 1, r4 + 30)
    lined(ws, f'A{r4 + 1}:D{r4 + 30}', f'$Q{r4 + 1}>0')
    for col_ in 'OPQ':
        ws.column_dimensions[col_].hidden = True
    ws.column_dimensions['P'].hidden = True
    ws.column_dimensions['Q'].hidden = True
    widths(ws, {'A': 22, 'B': 13, 'C': 13, 'D': 15, 'E': 15, 'F': 13, 'G': 13, 'H': 13, 'I': 13, 'J': 15, 'K': 11, 'L': 13, 'M': 14,
                'N': 15})
    ws.freeze_panes = 'B5'


# ===================================================================== 首页
def build_home(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=报_公司名&"  财务报表（煤炭贸易，含税内账）"', 'H')
    note(ws, '三本放在同一个资料夹：A091-1_进销存、A091-2_资金台帐、A091-3_报表本（这一本），打开时选「更新连结」。年、月选要看的月份；'
             '空着＝最后一笔记录的那个月。', 'H', height=30)
    plain(ws, 4, 'A', '年')
    inp(ws, 4, 'B', None, '0')
    plain(ws, 4, 'C', '月')
    inp(ws, 4, 'D', None, '0')
    ws.merge_cells('E4:H4')
    ws['E4'] = '="看 "&期间&"（"&TEXT(月初,"m月d日")&"～"&TEXT(月末,"m月d日")&"）"'
    ws['E4'].font = F_SECTION
    heads_at(ws, 6, [('A', '项目'), ('B', '本月'), ('C', '本年累计')], height=22)
    lines = [('营业收入（含税）', 'rev'), ('营业成本', 'cost'), ('毛利', 'gp'), ('净利润', 'profit'), ('发运吨位（算进利润的）', 'qty')]
    for j, (lab, k) in enumerate(lines):
        r = 7 + j
        plain(ws, r, 'A', lab)
        auto(ws, r, 'B', f'={mval(k, "选k")}', QTYF if k == 'qty' else MONEYF)
        auto(ws, r, 'C', f'={year_sum(k)}', QTYF if k == 'qty' else MONEYF)
    r = 7 + len(lines) + 1
    heads_at(ws, r, [('A', '月末'), ('B', '金额')], height=22)
    bsl = [('货币资金', 'BS_cash'), ('存货（站台上的煤）', 'BS_inv'), ('发出商品（还没定价的列次）', 'BS_ship'), ('应收账款', 'BS_ar'),
           ('应付账款', 'BS_ap'), ('预付账款', 'BS_pre'), ('预收账款', 'BS_adv'), ('资产合计', 'BS_ta')]
    for j, (lab, n) in enumerate(bsl):
        rr = r + 1 + j
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', f'={n}', MONEYF)
    r = r + 1 + len(bsl) + 1
    heads_at(ws, r, [('A', '检查'), ('B', '结果')], height=22)
    checks = [('资产负债表核对（月末，应该是 0）', '=资产核对月末', MONEYF),
              ('资产负债表核对（年初，应该是 0）', '=资产核对年初', MONEYF),
              ('要处理的问题（数据检查红字）', '=数据检查红', '0'),
              ('注意（数据检查橙字）', '=数据检查橙', '0')]
    for j, (lab, f, fm) in enumerate(checks):
        rr = r + 1 + j
        plain(ws, rr, 'A', lab)
        c = auto(ws, rr, 'B', f, fm)
        cf_bad(ws, f'B{rr}', f'ABS(N(B{rr}))>0.005' if j < 3 else 'FALSE')
    r = r + len(checks) + 2
    section(ws, r, '各张报表')
    for j, sh in enumerate([PLS, BSS, KHL, YSZ, KDZ, YFZ, GDZ, YFG, FPG, ZJR, FYM, SJJ, JZ, BSM]):
        link(ws, r + 1 + j // 4, 'A' if j % 4 == 0 else CL(1 + j % 4), sh, sh)
    widths(ws, {'A': 34, 'B': 16, 'C': 16, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14})
    ws.freeze_panes = 'A5'
