"""Report book, part A: 首页, 利润表 (本月、本年 × 版块一、版块二、公共、合计), 月度利润 (12 months, 版块 picked in C3), 资产负债表 (月末、年初 ×
版块一、版块二、公共、合计; 内部资金往来 balances each 版块), 版块分析 (each business's figures side by side, 12-month trend)."""
from rbase116 import *
import ledger116 as LG
import ledger116b as LB

PL_LINES = [('r1', '礼品卡销售收入（订单交付）'), ('r2', '超市卡收入（兑换；或售卡）'), ('r3', '减：售卡折扣（面值－售价）'),
            ('r4', '超市卡过期余额转收入'), ('r5', '减：销售折让'), ('r6', '其他业务收入'), ('rev', '一、营业收入'),
            ('c1', '商品采购成本'), ('c2', '减：库存增加（月末盘点）'), ('c3', '开票税点'), ('c4', '减：采购返利'),
            ('c5', '其他营业成本（快递物流等）'), ('cogs', '二、营业成本'), ('gp', '三、毛利'),
            ('e1', '人工成本（工资、社保公积金）'), ('e2', '税金及附加（交的增值税、附加等）'), ('e3', '销售费用'), ('e4', '管理费用'),
            ('e5', '财务费用（手续费－利息收入）'), ('op', '四、营业利润'), ('o1', '加：其他收益（补贴）'), ('o2', '加：营业外收入（含应付核销）'),
            ('o3', '减：营业外支出（含坏账核销）'), ('pbt', '五、利润总额'), ('it', '减：所得税'), ('np', '六、净利润')]
SUBT = {'rev', 'cogs', 'gp', 'op', 'pbt', 'np'}
EXTRA = [('gm', '毛利率'), ('nm', '净利率'), ('al', '公共费用分摊（按【基础资料】①）'), ('npa', '分摊后净利润')]


def _pl_cell(k, s, fn):
    """the 利润表 number of line k, 版块 s (1..3, 4 = 合计), fn = at_now / year_sum"""
    if k in ('al', 'npa'):
        if s == 4:
            return '0' if k == 'al' else fn('ydd_t_np')
        return fn(f'ydd_{k}_{s}')
    if s == 4:
        return fn(f'ydd_t_{k}')
    return fn(f'ydd_{k}_{s}')


# ===================================================================== 利润表
def build_lr(ws, r):
    top(ws, '利润表', 'I', '内账含税：收入、成本都按含税金额，交的增值税、附加记税金及附加。礼品卡订单在交付那天算收入，跟着订单的采购那个月算成本；超市卡按'
                         '【基础资料】① 兑换时（兑换的面值算收入，打折卖的差额售卡那个月记售卡折扣）或售卡时算。公共＝不分版块的工资、房租、办公等，'
                         '最下面两行按设置分到两个版块（资产负债表不分）。', note_h=48)
    widths(ws, {'A': 34, **{CL(c): 14 for c in range(2, 10)}})
    ws.merge_cells('B4:E4')
    ws.merge_cells('F4:I4')
    head(ws, 4, 'B', '="本月（"&期间&"）"')
    head(ws, 4, 'F', '="本年（"&选年&"年1～"&选月&"月）"')
    for c in range(3, 10):
        if c != 6:
            head(ws, 4, c, None)
    head(ws, 4, 'A', '项目')
    head(ws, 5, 'A', '')
    for i, s in enumerate((1, 2, 3, 4)):
        head(ws, 5, CL(2 + i), seg_label(s))
        head(ws, 5, CL(6 + i), seg_label(s))
    ws.row_dimensions[5].height = 20
    rows = {}
    x = 6
    for k, label in PL_LINES + EXTRA:
        if k == 'al':
            x += 1
        rows[k] = x
        c = plain(ws, x, 'A', label)
        if k in SUBT or k == 'npa':
            c.font = F_TOTAL
        for i, s in enumerate((1, 2, 3, 4)):
            for col0, fn in ((2, at_now), (6, year_sum)):
                col_ = CL(col0 + i)
                if k == 'gm':
                    f = f'={div(f"{col_}{rows["gp"]}", f"{col_}{rows["rev"]}")}'
                    cc = auto(ws, x, col_, f, RATE)
                elif k == 'nm':
                    f = f'={div(f"{col_}{rows["np"]}", f"{col_}{rows["rev"]}")}'
                    cc = auto(ws, x, col_, f, RATE)
                else:
                    f = '=' + _pl_cell(k, s, fn)
                    cc = (total if k in SUBT or k == 'npa' else auto)(ws, x, col_, f, MONEY)
        x += 1
    ROWS['lr'] = rows
    ws.freeze_panes = 'B6'
    landscape(ws)
    ws.print_area = f'A1:I{x}'


# ===================================================================== 月度利润
def build_yl(ws, r):
    top(ws, '月度利润', 'N', '选的那一年 12 个月。C3 选版块（空＝合计；可以选两个版块的名称或「公共」），看那个版块每个月的利润。', note_h=30)
    plain(ws, 3, 'B', '版块：')
    inp(ws, 3, 'C', None)
    ws.merge_cells('C3:D3')
    nm('月度选版块', f"'{YL}'!$AA$1")
    helper(ws, 1, 'AA', f"=IF(TRIM($C$3&\"\")=\"\",0,IF(TRIM($C$3&\"\")=版块1,1,IF(TRIM($C$3&\"\")=版块2,2,IF(TRIM($C$3&\"\")=\"公共\",3,0))))", INT)
    ws.column_dimensions['AA'].hidden = True
    auto(ws, 3, 'E', '=IF(月度选版块=0,"（合计）",IF(月度选版块=3,"公共","版块："&$C$3))', None)
    widths(ws, {'A': 34, **{CL(c): 13 for c in range(2, 15)}})
    head(ws, 4, 'A', '项目')
    mon_hdr(ws, 4, 2)
    head(ws, 4, 'N', '本年')
    rows = {}
    x = 5
    for k, label in PL_LINES + EXTRA:
        if k == 'al':
            x += 1
        rows[k] = x
        c = plain(ws, x, 'A', label)
        if k in SUBT or k == 'npa':
            c.font = F_TOTAL
        for i in range(1, 14):
            col_ = CL(1 + i)
            if k in ('gm', 'nm'):
                num_ = 'gp' if k == 'gm' else 'np'
                auto(ws, x, col_, f'={div(f"{col_}{rows[num_]}", f"{col_}{rows["rev"]}")}', RATE)
                continue
            if i == 13:
                f = f'=SUM(B{x}:M{x})' if k not in ('gm', 'nm') else None
            else:
                pick = lambda s: _pl_cell(k, s, lambda nm_: at_m(nm_, i))
                f = f'=IF(月度选版块=0,{pick(4)},CHOOSE(月度选版块,{pick(1)},{pick(2)},{pick(3)}))'
            (total if k in SUBT or k == 'npa' else auto)(ws, x, col_, f, MONEY)
        x += 1
    ROWS['yl'] = rows
    dv_list(ws, '=版块清单报', 'C3')
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:N{x}'


# ===================================================================== 资产负债表
BS_LINES = [('h_a', '资产'), ('a1', '货币资金'), ('a2', '应收账款'), ('a3', '预付账款'), ('a4', '其他应收款（押金、借支、待查）'),
            ('a5', '未交付订单的采购'), ('a6', '库存商品'), ('a7', '预付费用（跨月）'), ('a8', '其他资产'), ('at', '资产合计'),
            ('h_l', '负债'), ('l1', '应付账款'), ('l2', '预收账款'), ('l3', '预收卡款（超市卡未兑换余额）'), ('l4', '应付员工垫付款'),
            ('l5', '应付职工薪酬'), ('l6', '应交代扣社保个税'), ('l7', '其他应付款（押金、借支、个人卡、待查）'), ('l8', '预提费用（跨月）'),
            ('l9', '短期借款'), ('l10', '其他负债'), ('l11', '内部资金往来（版块用了公司的钱）'), ('lt', '负债合计'),
            ('h_q', '所有者权益'), ('q1', '实收资本'), ('q2', '未分配利润'), ('qt', '所有者权益合计'), ('lqt', '负债和所有者权益合计'),
            ('chk', '核对（资产－负债－所有者权益，0 才对）')]


def _bs(k, s, t):
    """资产负债表 line k, 版块 s (1, 2, 3 = 公共), at month t (末序 / 初序); '' when the line has nothing in that column"""
    T = 'E' if t == '末序' else 'B'
    biz = s in (1, 2)
    if k == 'a1':
        return f'SUMIFS(zh_b{T},zh_type,"<>5")+SUMIFS(zh_b{T},zh_type,5,zh_b{T},">0")' if s == 3 else ''
    if k == 'a2' and biz:
        return (f'SUMIFS(wl_h{s}{T},wl_type,{DT["客户"]},wl_h{s}{T},">0")'
                f'+SUMIFS(wl_h{s}{T},wl_type,{DT["客户兼供应商"]},wl_h{s}{T},">0")')
    if k == 'a3' and biz:
        return f'SUMIFS(wl_h{s}{T},wl_type,{DT["供应商"]},wl_h{s}{T},">0")'
    if k == 'a4':
        if biz:
            return f'SUMIFS(wl_h{s}{T},wl_type,{DT["其他"]},wl_h{s}{T},">0")-SUMIFS(yg_E{s}{T},yg_E{s}{T},"<0")'
        return f'SUMIFS(wl_o{T},wl_o{T},">0")+SUMIFS(yg_o{T},yg_o{T},">0")+MAX(0,SUMIFS(zjm_dq,zjm_mi,"<="&{t}))'
    if k == 'a5' and biz:
        return f'SUMIFS(cgm_pend,cgm_seg_i,{s},cgm_ok,1,cgm_mi,"<="&{t},cgm_rm,">"&{t})'
    if k == 'a6' and biz:
        return f'IF({t}=0,期初库存{s},INDEX(ydd_k_{s},{t}))'
    if k in ('a7', 'l8'):
        x_ = f'(SUMIFS(zjm_net,zjm_pls,{s},zjm_gi,"<="&{t})-SUMIFS(zjm_net,zjm_pls,{s},zjm_mi,"<="&{t}))'
        return f'MAX(0,{x_})' if k == 'a7' else f'MAX(0,-{x_})'
    if k == 'a8':
        return f'SUMIFS(qcm_amtu,qcm_it,{QI["其他资产"]})' if s == 3 else ''
    if k == 'l1' and biz:
        return (f'-SUMIFS(wl_h{s}{T},wl_type,{DT["供应商"]},wl_h{s}{T},"<0")'
                f'-SUMIFS(wl_h{s}{T},wl_type,{DT["客户兼供应商"]},wl_h{s}{T},"<0")')
    if k == 'l2' and biz:
        return f'-SUMIFS(wl_h{s}{T},wl_type,{DT["客户"]},wl_h{s}{T},"<0")'
    if k == 'l3':
        return f'IF(报_卡收入方式=1,开账卡余额+{cum_sum("ydd_cl", t)},0)' if s == 2 else ''
    if k == 'l4' and biz:
        return f'SUMIFS(yg_E{s}{T},yg_E{s}{T},">0")'
    if k == 'l5':
        return (f'SUMIFS(qcm_amtu,qcm_it,{QI["应付职工薪酬"]})+SUMIFS(gzm_netu,gzm_mi,"<="&{t})-SUMIFS(zjm_wv,zjm_mi,"<="&{t})'
                if s == 3 else '')
    if k == 'l6':
        return (f'SUMIFS(qcm_amtu,qcm_it,{QI["应交代扣社保个税"]})+SUMIFS(gzm_wh,gzm_mi,"<="&{t})-SUMIFS(zjm_sv,zjm_mi,"<="&{t})'
                if s == 3 else '')
    if k == 'l7':
        if biz:
            return f'-SUMIFS(wl_h{s}{T},wl_type,{DT["其他"]},wl_h{s}{T},"<0")'
        return (f'-SUMIFS(wl_o{T},wl_o{T},"<0")-SUMIFS(yg_o{T},yg_o{T},"<0")+MAX(0,-SUMIFS(zjm_dq,zjm_mi,"<="&{t}))'
                f'-SUMIFS(zh_b{T},zh_type,5,zh_b{T},"<0")')
    if k == 'l9':
        return f'SUMIFS(qcm_amtu,qcm_it,{QI["借款"]},qcm_p_i,0)+SUM(wl_l{T})' if s == 3 else ''
    if k == 'l10':
        return f'SUMIFS(qcm_amtu,qcm_it,{QI["其他负债"]})' if s == 3 else ''
    if k == 'q1':
        return f'SUMIFS(qcm_amtu,qcm_it,{QI["实收资本"]})+SUMIFS(zjm_cap,zjm_mi,"<="&{t})' if s == 3 else ''
    if k == 'q2':
        if biz:
            return cum_sum(f'ydd_np_{s}', t)
        return f'开账倒算+{cum_sum("ydd_np_3", t)}-SUMIFS(zjm_draw,zjm_mi,"<="&{t})'
    return ''


def build_zc(ws, r):
    top(ws, '资产负债表', 'I', '月末、年初各一组（开账那一年的年初＝开账那天）。每个版块一栏：应收、预收、应付、预付、员工垫付、预收卡款、未交付订单的采购、库存按版块；'
                           '钱、工资、社保、借款、实收资本放公共。内部资金往来＝这个版块的资产比它的负债和利润多出来的（用了公司的钱；负数＝赚给公司的），'
                           '三栏加起来是 0。最后一行核对 0 才对。', note_h=48)
    widths(ws, {'A': 36, **{CL(c): 14 for c in range(2, 10)}})
    ws.merge_cells('B4:E4')
    ws.merge_cells('F4:I4')
    head(ws, 4, 'A', '项目')
    head(ws, 4, 'B', '="月末（"&TEXT(月末,"yyyy-mm-dd")&"）"')
    head(ws, 4, 'F', '="年初（"&TEXT(MAX(年初,开账日期)-IF(年初<=开账日期,0,1),"yyyy-mm-dd")&"）"')
    for c in range(3, 10):
        if c != 6:
            head(ws, 4, c, None)
    head(ws, 5, 'A', '')
    for i, s in enumerate((1, 2, 3, 4)):
        head(ws, 5, CL(2 + i), seg_label(s))
        head(ws, 5, CL(6 + i), seg_label(s))
    rows = {}
    x = 6
    for k, label in BS_LINES:
        rows[k] = x
        x += 1
    ROWS['bs'] = rows
    sums = {'at': ['a1', 'a2', 'a3', 'a4', 'a5', 'a6', 'a7', 'a8'], 'lt': [f'l{i}' for i in range(1, 12)], 'qt': ['q1', 'q2']}
    for k, label in BS_LINES:
        x = rows[k]
        c = plain(ws, x, 'A', label)
        if k.startswith('h_'):
            c.font = F_SECTION
            continue
        if k in ('at', 'lt', 'qt', 'lqt', 'chk'):
            c.font = F_TOTAL
        for col0, t in ((2, '末序'), (6, '初序')):
            cols = [CL(col0 + i) for i in range(4)]
            for i, s in enumerate((1, 2, 3, 4)):
                col_ = cols[i]
                if k in sums:
                    f = '=' + '+'.join(f'{col_}{rows[z]}' for z in sums[k])
                    total(ws, x, col_, f, MONEY)
                    continue
                if k == 'lqt':
                    total(ws, x, col_, f'={col_}{rows["lt"]}+{col_}{rows["qt"]}', MONEY)
                    continue
                if k == 'chk':
                    total(ws, x, col_, f'=ROUND({col_}{rows["at"]}-{col_}{rows["lqt"]},2)', MONEY)
                    continue
                if k == 'l11':
                    if s in (1, 2):
                        others = '+'.join(f'{col_}{rows[f"l{j}"]}' for j in range(1, 11))
                        f = f'={col_}{rows["at"]}-({others})-({col_}{rows["q1"]}+{col_}{rows["q2"]})'
                    elif s == 3:
                        f = f'=-({cols[0]}{x}+{cols[1]}{x})'
                    else:
                        f = f'={cols[0]}{x}+{cols[1]}{x}+{cols[2]}{x}'
                    auto(ws, x, col_, f, MONEY)
                    continue
                if s == 4:
                    f = f'={cols[0]}{x}+{cols[1]}{x}+{cols[2]}{x}'
                else:
                    body = _bs(k, s, t)
                    f = f'={body}' if body else None
                auto(ws, x, col_, f, MONEY)
    cf_bad(ws, f'B{rows["chk"]}:I{rows["chk"]}', f'ABS(B{rows["chk"]})>0.005')
    ws.freeze_panes = 'B6'
    landscape(ws)
    ws.print_area = f'A1:I{rows["chk"]}'


def open_equity():
    """开账那天倒算的未分配利润（资产－负债－实收资本）"""
    return ('=SUM(zh_open)+SUMIFS(qcm_hv,qcm_ok,1)+SUMIFS(qcm_ov,qcm_ok,1)+期初库存1+期初库存2'
            f'+SUMIFS(qcm_amtu,qcm_it,{QI["其他资产"]})+SUMIFS(cgm_pend,cgm_ok,1,cgm_mi,"<=0",cgm_rm,">0")'
            f'-SUMIFS(qcm_ev,qcm_ok,1)-SUMIFS(qcm_amtu,qcm_it,{QI["借款"]})-SUMIFS(qcm_amtu,qcm_it,{QI["应付职工薪酬"]})'
            f'-SUMIFS(qcm_amtu,qcm_it,{QI["应交代扣社保个税"]})-SUMIFS(qcm_amtu,qcm_it,{QI["其他负债"]})-IF(报_卡收入方式=1,开账卡余额,0)'
            f'-SUMIFS(qcm_amtu,qcm_it,{QI["实收资本"]})')


# ===================================================================== 版块分析
def build_bk(ws, r):
    top(ws, '版块分析', 'N', '两个业务版块并排：利润、礼品卡订单、超市卡售卡兑换、收付款、往来余额（本月、本年；余额是月末的）。下面是选的那一年每个月的收入和利润。',
        note_h=30)
    widths(ws, {'A': 34, **{CL(c): 14 for c in range(2, 15)}})
    ws.merge_cells('B4:E4')
    ws.merge_cells('F4:I4')
    head(ws, 4, 'A', '①')
    head(ws, 4, 'B', '="本月（"&期间&"）"')
    head(ws, 4, 'F', '="本年（"&选年&"年1～"&选月&"月）"')
    for c in range(3, 10):
        if c != 6:
            head(ws, 4, c, None)
    head(ws, 5, 'A', '项目')
    for i, s in enumerate((1, 2, 3, 4)):
        head(ws, 5, CL(2 + i), seg_label(s))
        head(ws, 5, CL(6 + i), seg_label(s))
    pl = lambda k: (lambda s, fn: _pl_cell(k, s, fn))
    now_lo, now_hi = '本月序', '本月序'
    yr_lo, yr_hi = '年起序', '末序'

    def cnt_orders(lo, hi):
        return f'COUNTIFS(lpm_rmo,">="&{lo},lpm_rmo,"<="&{hi},lpm_rmo,">0")'

    def flows(eff, s, lo, hi):
        return f'-SUMIFS(zjm_net,zjm_eff,{eff},zjm_seg_i,{s},zjm_mi,">="&{lo},zjm_mi,"<="&{hi})'
    rows_spec = [
        ('rev', '营业收入', pl('rev'), MONEY),
        ('cogs', '营业成本', pl('cogs'), MONEY),
        ('gp', '毛利', pl('gp'), MONEY),
        ('gm', '毛利率', None, RATE),
        ('exp', '期间费用（含人工、税金）', lambda s, fn: '+'.join(_pl_cell(k, s, fn) for k in ('e1', 'e2', 'e3', 'e4', 'e5')), MONEY),
        ('np', '净利润', pl('np'), MONEY),
        ('al', '公共费用分摊', pl('al'), MONEY),
        ('npa', '分摊后净利润', pl('npa'), MONEY),
        ('n_ord', '礼品卡：交付的订单（单）', lambda s, fn: (cnt_orders(now_lo, now_hi) if fn is at_now else cnt_orders(yr_lo, yr_hi)) if s in (1, 4) else '0', INT),
        ('n_open', '礼品卡：月末还没交付的订单（单）',
         lambda s, fn: f'COUNTIFS(lpm_ok,1,lpm_du,"<="&月末,lpm_dmi,">"&末序)' if s in (1, 4) else '0', INT),
        ('v_open', '礼品卡：月末还没交付的订单金额',
         lambda s, fn: f'SUMIFS(lpm_amtu,lpm_ok,1,lpm_du,"<="&月末,lpm_dmi,">"&末序)' if s in (1, 4) else '0', MONEY),
        ('k_sold', '超市卡：卖出的面值',
         lambda s, fn: (f'SUMIFS(skm_fu,skm_mi,{now_lo})' if fn is at_now else f'SUMIFS(skm_fu,skm_mi,">="&{yr_lo},skm_mi,"<="&{yr_hi})')
         if s in (2, 4) else '0', MONEY),
        ('k_red', '超市卡：兑换的面值',
         lambda s, fn: (f'SUMIFS(dhm_amtu,dhm_mi,{now_lo})' if fn is at_now else f'SUMIFS(dhm_amtu,dhm_mi,">="&{yr_lo},dhm_mi,"<="&{yr_hi})')
         if s in (2, 4) else '0', MONEY),
        ('k_bal', '超市卡：月末未兑换余额', lambda s, fn: f'开账卡余额+{cum_sum("ydd_kbal")}' if s in (2, 4) else '0', MONEY),
        ('rc', '收客户的钱', lambda s, fn: (flows(CT['收款'], s, now_lo, now_hi) if fn is at_now else flows(CT['收款'], s, yr_lo, yr_hi)).replace(
            '-SUMIFS', 'SUMIFS') if s in (1, 2) else ('0' if s == 3 else None), MONEY),
        ('py', '付供应商的钱', lambda s, fn: (flows(CT['付款'], s, now_lo, now_hi) if fn is at_now else flows(CT['付款'], s, yr_lo, yr_hi))
         if s in (1, 2) else ('0' if s == 3 else None), MONEY),
        ('rb', '报销给员工的垫付', lambda s, fn: (flows(CT['员工报销'], s, now_lo, now_hi) if fn is at_now else flows(CT['员工报销'], s, yr_lo, yr_hi))
         if s in (1, 2) else ('0' if s == 3 else None), MONEY),
    ]
    bal_spec = [('ar', '月末应收（减预收）', lambda s: f'{_bs("a2", s, "末序")}-{_bs("l2", s, "末序")}' if s in (1, 2) else ''),
                ('ap', '月末应付（减预付）', lambda s: f'{_bs("l1", s, "末序")}-{_bs("a3", s, "末序")}' if s in (1, 2) else ''),
                ('eo', '月末还欠员工的垫付', lambda s: _bs('l4', s, '末序') if s in (1, 2) else ''),
                ('pend', '未交付订单的采购', lambda s: _bs('a5', s, '末序') if s in (1, 2) else '')]
    rows = {}
    x = 6
    for k, label, fn, fmt in rows_spec:
        rows[k] = x
        plain(ws, x, 'A', label)
        for col0, which in ((2, at_now), (6, year_sum)):
            for i, s in enumerate((1, 2, 3, 4)):
                col_ = CL(col0 + i)
                if k == 'gm':
                    auto(ws, x, col_, f'={div(f"{col_}{rows["gp"]}", f"{col_}{rows["rev"]}")}', fmt)
                    continue
                body = fn(s, which)
                if body is None:
                    body = '+'.join(f'{CL(col0 + j)}{x}' for j in range(3))
                auto(ws, x, col_, f'={body}', fmt)
        x += 1
    for k, label, fn in bal_spec:
        rows[k] = x
        plain(ws, x, 'A', label)
        for i, s in enumerate((1, 2, 3, 4)):
            col_ = CL(2 + i)
            body = fn(s) if s < 4 else '+'.join(f'{CL(2 + j)}{x}' for j in range(3))
            auto(ws, x, col_, f'={body}' if body else None, MONEY)
        x += 1
    ROWS['bk'] = rows
    x += 1
    section(ws, x, '② 选的那一年每个月（收入、净利润）')
    x += 1
    head(ws, x, 'A', '项目')
    mon_hdr(ws, x, 2)
    head(ws, x, 'N', '本年')
    x += 1
    trend = [('t_rev1', '="版块一 "&版块1&" 营业收入"', 'ydd_rev_1'), ('t_np1', '="版块一 "&版块1&" 净利润"', 'ydd_np_1'),
             ('t_rev2', '="版块二 "&版块2&" 营业收入"', 'ydd_rev_2'), ('t_np2', '="版块二 "&版块2&" 净利润"', 'ydd_np_2'),
             ('t_np3', '公共 净利润（费用为负）', 'ydd_np_3'), ('t_np', '合计 净利润', 'ydd_t_np')]
    for k, label, name in trend:
        rows[k] = x
        plain(ws, x, 'A', label)
        for i in range(1, 13):
            auto(ws, x, CL(1 + i), f'={at_m(name, i)}', MONEY)
        total(ws, x, 'N', f'=SUMPRODUCT((COLUMN(B{x}:M{x})-1<=选月)*B{x}:M{x})', MONEY)
        x += 1
    ROWS['bk'] = rows
    ws.freeze_panes = 'B6'
    landscape(ws)
    ws.print_area = f'A1:N{x}'
