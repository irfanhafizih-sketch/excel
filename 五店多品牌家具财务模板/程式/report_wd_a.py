"""报表本: 首页、利润表、资产负债表、店铺利润、品牌利润、店铺品牌交叉."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout_wd import *
from rbase_wd import *
from ledger_wd import (QJ, qj, ysum, yrange, ycum, kc_at, ODC, NB, NS)
import guide_wd as G

PER = '本期'


def lr_val(key, how, i=None):
    """利润表 cell: how = 'P' (period), 'Y' (year to date), 'M' (month i of the selected year)"""
    if how == 'P':
        return yrange(key, '起序', '末序')
    if how == 'Y':
        return yrange(key, '年起序', '末序')
    m = ym(i)
    return f'IF(AND({m}>=1,{m}<={N_MON}),INDEX(yd_{key},{m}),0)'


LR_LINES = [('一、营业收入', 'inc', 'T'), ('　其中：销售收入（交货的订单）', 'rev', ''), ('　　　　其他业务收入', 'orev', ''),
            ('二、营业成本（销售成本）', 'cost', 'T'), ('三、毛利', 'gp', 'T'), ('　毛利率', 'gpr', 'R'), ('减：税金及附加', 'tax', ''),
            ('　　销售费用', 'sell', ''), ('　　管理费用', 'adm', ''), ('　　财务费用', 'fin', ''), ('四、营业利润', 'oper', 'T'),
            ('加：营业外收入', 'noi', ''), ('减：营业外支出', 'noe', ''), ('五、利润总额', 'pbt', 'T'), ('减：所得税费用', 'itax', ''),
            ('六、净利润', 'np', 'T'), ('　净利率', 'npr', 'R')]


def build_lr(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = 'O'
    top(ws, '利润表', last, '收入、成本按交货（交付日期）那个月算，没交货的订单收的钱是预收、不算收入；费用按归属月份（分摊的按月平均）。本期＝首页选的起始月到截止月，'
                           '本年累计＝1 月到截止月；右边是这一年每个月。内账口径：收入、成本含税，交的税记税金及附加。', note_h=40)
    heads(ws, 4, 'A', ['项目', '本期', '本年累计'] + [f'{i}月' for i in range(1, 13)], height=30)
    rows = {}
    for j, (lab, key, kind) in enumerate(LR_LINES):
        x = 5 + j
        rows[key] = x
        c = ws.cell(x, 1, lab)
        c.font = F_TOTAL if kind == 'T' else F_PLAIN
        c.border = BORDER
        for col_, how, i in [('B', 'P', None), ('C', 'Y', None)] + [(CL(3 + i), 'M', i) for i in range(1, 13)]:
            if kind == 'R':
                num_, den = ('gp', 'inc') if key == 'gpr' else ('np', 'inc')
                v = f'={div(f"{col_}{rows[num_]}", f"{col_}{rows[den]}")}'
                auto(ws, x, col_, v, RATE)
            elif key == 'orev':
                v = f'={col_}{rows["inc"]}-{col_}{rows["rev"]}'
                auto(ws, x, col_, v, MONEY)
            else:
                v = '=' + lr_val(key, how, i)
                (total if kind == 'T' else auto)(ws, x, col_, v, MONEY)
    ROWS['lr'] = rows
    widths(ws, {'A': 30, 'B': 15, 'C': 15})
    for i in range(1, 13):
        ws.column_dimensions[CL(3 + i)].width = 13
    ws.freeze_panes = 'B5'
    landscape(ws)


# ---------------------------------------------------------------- 资产负债表
def gbnet(t):
    s = 'E' if t == '末序' else 'B'
    pool = '国补池末' if t == '末序' else '国补池初'
    return f'(SUM(od_gd{s})-SUM(od_qs{s})-{pool})'


def fa_payable(t):
    return (f'(SUMIFS(qc_amt,qc_iq,{Q_FAP},qc_ok,1)+SUMIFS(zd_orig,zd_ok,1,zd_post,1,zd_mi,"<="&{t})'
            f'-SUMIFS(zd_price,zd_ok,1,zd_me,"<="&{t})+{ysum("zc", t)})')


def susp(t):
    return f'({ysum("sus", t)})'


def build_zcb(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    top(ws, '资产负债表', 'C', '期末＝首页截止月的月底；年初＝这一年 1 月 1 日的余额（开账那一年＝开账那天）。客户：按订单算，交了货还没收的是应收、'
                             '收了钱还没交货的是预收（同一单不会两边都有）。最后一行核对要是 0。', note_h=48)
    heads(ws, 4, 'A', ['项目', '=期末文字', '=IF(初序=0,"开账那天","年初")'], height=30)
    pk = ACC_TYPES.index('个人卡') + 1
    qc = lambda iq: f'SUMIFS(qc_amt,qc_iq,{iq},qc_ok,1)'
    stock = lambda t: '+'.join(kc_at('end', b, t) for b in range(1, NB + 1))
    L = [
        ('资产', None, 'S'),
        ('货币资金（各账户）', lambda s, t: f'SUMIFS(zh_b{s},zh_ex,1,zh_type,"<>{pk}")+SUMIFS(zh_b{s},zh_ex,1,zh_type,{pk},zh_b{s},">0")', ''),
        ('应收账款—客户（交了货还没收的）', lambda s, t: f'SUM(od_ar{s})', ''),
        ('应收账款—国补（交了货、国补还没到）', lambda s, t: f'MAX(0,{gbnet(t)})', ''),
        ('预付账款（预付给供应商的）', lambda s, t: f'SUMIFS(wl_h{s},wl_h{s},">0")', ''),
        ('其他应收款（押金、借支…）', lambda s, t: f'SUMIFS(wl_o{s},wl_o{s},">0")', ''),
        ('应收设备处置款', lambda s, t: f'MAX(0,-{fa_payable(t)})', ''),
        ('待查（付出去的钱还没分类）', lambda s, t: f'MAX(0,-{susp(t)})', ''),
        ('存货（各品牌库存）', lambda s, t: stock(t), ''),
        ('预付费用（跨月：付了还没到月份的）', lambda s, t: f'-SUMIFS(zj_x{s},zj_x{s},"<0")-SUMIFS(fy_x{s},fy_x{s},"<0")', ''),
        ('固定资产原值', lambda s, t: f'SUM(zd_orig{s})', 'G'),
        ('减：累计折旧', lambda s, t: f'SUM(zd_acc{s})', 'G'),
        ('固定资产净值', lambda s, t: f'SUM(zd_orig{s})-SUM(zd_acc{s})', ''),
        ('其他资产', lambda s, t: qc(Q_OTA), ''),
        ('资产合计', 'SUMA', 'T'),
        ('负债', None, 'S'),
        ('应付账款（欠供应商的货款）', lambda s, t: f'-SUMIFS(wl_h{s},wl_h{s},"<0")', ''),
        ('预收账款—客户（订金、付了还没交货的）', lambda s, t: f'SUM(od_av{s})', ''),
        ('预收国补（国补先到、还没交货的）', lambda s, t: f'MAX(0,-{gbnet(t)})', ''),
        ('其他应付款（工资、税、押金…）', lambda s, t: f'-SUMIFS(wl_o{s},wl_o{s},"<0")', ''),
        ('个人卡垫付（老板个人卡是负数的）', lambda s, t: f'-SUMIFS(zh_b{s},zh_ex,1,zh_type,{pk},zh_b{s},"<0")', ''),
        ('待查（收进来的钱还没分类）', lambda s, t: f'MAX(0,{susp(t)})', ''),
        ('预提费用（跨月：算了费用还没付的）', lambda s, t: f'SUMIFS(zj_x{s},zj_x{s},">0")+SUMIFS(fy_x{s},fy_x{s},">0")', ''),
        ('应付设备款', lambda s, t: f'MAX(0,{fa_payable(t)})', ''),
        ('短期借款', lambda s, t: f'{qc(Q_LOAN)}+{ysum("jk", t)}', ''),
        ('其他负债', lambda s, t: qc(Q_OTL), ''),
        ('负债合计', 'SUML', 'T'),
        ('所有者权益', None, 'S'),
        ('实收资本', lambda s, t: f'{qc(Q_CAP)}+{ysum("tr", t)}', ''),
        ('未分配利润（开账倒算＋开账以来的利润－股东取款＋库存更正）',
         lambda s, t: f'开账倒算+{ycum("cnp", t)}-{ycum("cdraw", t)}+{ycum("ccorr", t)}', ''),
        ('所有者权益合计', 'SUMQ', 'T'),
        ('负债和所有者权益合计', 'SUMLQ', 'T'),
        ('核对（资产合计－负债和所有者权益合计，0 才对）', 'CHK', 'C'),
    ]
    rows = {}
    sec = None
    groups = {'资产': [], '负债': [], '所有者权益': []}
    for j, (lab, fn, kind) in enumerate(L):
        x = 5 + j
        rows[lab] = x
        if kind == 'S':
            sec = lab
            c = ws.cell(x, 1, lab)
            c.font = F_SECTION
            continue
        c = ws.cell(x, 1, lab)
        c.font = F_TOTAL if kind in ('T', 'C') else F_PLAIN
        c.border = BORDER
        for col_, s, t in (('B', 'E', '末序'), ('C', 'B', '初序')):
            if fn == 'SUMA':
                v = '+'.join(f'{col_}{rr}' for rr in groups['资产'])
            elif fn == 'SUML':
                v = '+'.join(f'{col_}{rr}' for rr in groups['负债'])
            elif fn == 'SUMQ':
                v = '+'.join(f'{col_}{rr}' for rr in groups['所有者权益'])
            elif fn == 'SUMLQ':
                v = f'{col_}{rows["负债合计"]}+{col_}{rows["所有者权益合计"]}'
            elif fn == 'CHK':
                v = f'ROUND({col_}{rows["资产合计"]}-{col_}{rows["负债和所有者权益合计"]},2)'
            else:
                v = fn(s, t)
            (total if kind in ('T', 'C') else auto)(ws, x, col_, '=' + v, MONEY)
        if kind == '' and sec:
            groups[sec].append(x)
        if kind == 'G':
            pass
    # the 净值 line is in the asset sum, not 原值 / 累计折旧
    ROWS['bs'] = dict(rows=rows, tot=rows['资产合计'], chk=rows['核对（资产合计－负债和所有者权益合计，0 才对）'])
    cf_bad(ws, f'B{ROWS["bs"]["chk"]}:C{ROWS["bs"]["chk"]}', f'ABS(B{ROWS["bs"]["chk"]})>0.005')
    # 开账倒算 (hidden on the right)
    pre_fa = 'SUMIFS(zd_orig,zd_ok,1,zd_post,0)-SUMIFS(zd_pre,zd_ok,1,zd_post,0)'
    d0 = 'SUMIFS(xs_va,xs_md,"<=0")' if A else 'SUMIFS(dx_va,dx_md,"<=0")'
    helper(ws, 4, 'E', '开账那天倒算的未分配利润')
    helper(ws, 5, 'E', f'=SUM(lb_aopen)+SUM(lb_bopen)+SUM(wl_h0)+SUM(wl_o0)+{d0}-SUM(od_pp)-SUM(od_pq)+{pre_fa}'
                       f'+{qc(Q_OTA)}-{qc(Q_LOAN)}-{qc(Q_FAP)}-{qc(Q_OTL)}-{qc(Q_CAP)}', MONEY)
    nm('开账倒算', f"'{ZCB}'!$E$5")
    ws.column_dimensions['E'].hidden = True
    widths(ws, {'A': 58, 'B': 18, 'C': 18})
    landscape(ws, portrait=True)


# ---------------------------------------------------------------- 店铺利润、品牌利润
def _rowsum(bl, s, b0=1, b1=NB):
    base = QJ['base'][bl]
    return f"SUM('{QJD}'!${CL(2 + b0)}${base + s}:${CL(2 + b1)}${base + s})"


def _colsum(bl, b, s0=1, s1=NS):
    base = QJ['base'][bl]
    return f"SUM('{QJD}'!${CL(2 + b)}${base + s0}:${CL(2 + b)}${base + s1})"


def build_dpl(ws, shops=True):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = 'L'
    what = '店铺' if shops else '品牌'
    other = '品牌' if shops else '店铺'
    top(ws, f'{what}利润对比', last,
        f'所选期间每个{what}的收入、成本按交货的那一行；费用：{what}填了的直接算（店铺、品牌都填的也在这里），只填了{other}的按{other}在各{what}的收入分过来，'
        '公共费用（店铺、品牌都没填）首页选「按收入分摊」才分过来，选「不分摊」单独一行。分不出去的（那个' + other + '本期没有收入）单独一行，'
        '合计＝利润表的营业利润。', note_h=48)
    hd = [what, '销售收入', '销售成本', '毛利', '毛利率', f'本{"店" if shops else "品牌"}的费用', f'分到的{other}费用', '分到的公共费用',
          '营业利润', '利润率', '收入占比', '有交货的订单数' if shops else '交货的订单行数']
    heads(ws, 4, 'A', hd, height=44)
    n = NS if shops else NB
    rows = {}
    for i in range(1, n + 1):
        x = 4 + i
        rows[i] = x
        name = f'INDEX(lb_shop,{i})&""' if shops else f'INDEX(lb_brand,{i})&""'
        auto(ws, x, 'A', '=' + name)
        if shops:
            rev, cst = _rowsum('R', i), _rowsum('C', i)
            direct = _rowsum('E', i, 0, NB)
            alloc_o, alloc_p = _rowsum('AC', i), _rowsum('AD', i)
            cnt = f'COUNTIFS(od_sq,{i},od_pf,1)'
        else:
            rev, cst = _colsum('R', i), _colsum('C', i)
            direct = _colsum('E', i, 0, NS)
            alloc_o, alloc_p = _colsum('AB', i), _colsum('AD', i)
            cnt = (f'COUNTIFS(xs_bq,{i},xs_md,">="&起序,xs_md,"<="&末序,xs_ok,1)' if A else
                   f'COUNTIFS(dx_bq,{i},dx_md,">="&起序,dx_md,"<="&末序,dx_ok,1)')
        blank = f'AND(A{x}="",ABS({rev})<0.005,ABS({direct})<0.005)'
        vals = [('B', rev, MONEY), ('C', cst, MONEY), ('D', f'B{x}-C{x}', MONEY), ('E', div(f'D{x}', f'B{x}'), RATE),
                ('F', direct, MONEY), ('G', alloc_o, MONEY), ('H', alloc_p, MONEY), ('I', f'D{x}-F{x}-G{x}-H{x}', MONEY),
                ('J', div(f'I{x}', f'B{x}'), RATE), ('K', div(f'B{x}', f'$B${4 + n + 3}'), RATE), ('L', cnt, INT)]
        for col_, v, fmt in vals:
            auto(ws, x, col_, f'=IF({blank},"",{v})', fmt)
    lined(ws, f'A5:L{4 + n}', '$B5<>""')
    x = 4 + n + 1
    if shops:
        lab1, v1 = '只填了品牌的费用里分不到店铺的（那个品牌本期没有收入）', '+'.join(qj('P', 0, b) for b in range(1, NB + 1))
    else:
        lab1, v1 = '只填了店铺的费用里分不到品牌的（那个店本期没有收入）', '+'.join(qj('P', s, 0) for s in range(1, NS + 1))
    plain(ws, x, 'A', lab1, wrap=True)
    auto(ws, x, 'I', f'={v1}', MONEY)
    ws.row_dimensions[x].height = 30
    x2 = x + 1
    plain(ws, x2, 'A', '=IF(分摊公共=1,"公共费用（按收入分摊以后还剩的：本期没有收入）","公共费用（不分摊）")', wrap=True)
    auto(ws, x2, 'I', f'={qj("P", 0, 0)}', MONEY)
    ws.row_dimensions[x2].height = 30
    xt = x2 + 1
    total(ws, xt, 'A', '合计')
    for col_ in 'BCDFGHIL':
        total(ws, xt, col_, f'=SUM({col_}5:{col_}{x2})', INT if col_ == 'L' else MONEY)
    total(ws, xt, 'E', f'={div(f"D{xt}", f"B{xt}")}', RATE)
    total(ws, xt, 'J', f'={div(f"I{xt}", f"B{xt}")}', RATE)
    total(ws, xt, 'K', f'={div(f"B{xt}", f"B{xt}")}', RATE)
    xc = xt + 1
    plain(ws, xc, 'A', '跟利润表的营业利润核对（0 才对）')
    auto(ws, xc, 'I', f'=ROUND(I{xt}-({yrange("oper", "起序", "末序")}),2)', MONEY)
    cf_bad(ws, f'I{xc}', f'ABS(I{xc})>0.005')
    ROWS['dpl' if shops else 'ppl'] = dict(first=5, total=xt, chk=xc)
    widths(ws, {'A': 30 if not shops else 30, 'B': 15, 'C': 15, 'D': 14, 'E': 9, 'F': 14, 'G': 14, 'H': 14, 'I': 15, 'J': 9, 'K': 9, 'L': 11})
    ws.freeze_panes = 'B5'
    landscape(ws)


# ---------------------------------------------------------------- 店铺品牌交叉
def build_jcl(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    last = 'M'
    top(ws, '各店铺各品牌交叉利润', last,
        '每一格＝这个店卖这个品牌：收入、成本按交货的那一行。费用怎么归：店铺和品牌都填的直接算那一格；只填店铺的（房租、店员工资…）按这个店各品牌的收入分；'
        '只填品牌的（品牌推广…）按这个品牌在各店的收入分；公共费用（店铺、品牌都没填：办公、财务…）首页选「按收入分摊」才按收入占比分到每一格，选「不分摊」放在'
        '右下角。那个店（品牌）本期没有收入、分不下去的放在「未分到品牌」行（「未分到店铺」栏）。所以全部格子加起来＝利润表的营业利润。', note_h=64)
    blocks = [('① 销售收入', 'R'), ('② 毛利（收入－销售成本）', 'GP'), ('③ 费用（直接的＋分到的）', 'EX'), ('④ 营业利润（分摊以后）', 'P')]
    r = 4
    pos = {}
    for lab, key in blocks:
        section(ws, r, lab, 1)
        r += 1
        heads(ws, r, 'A', ['品牌 ＼ 门店'] + [f'=INDEX(lb_shop,{s})&""' for s in range(1, NS + 1)] + ['未分到店铺', '合计'], height=30)
        r += 1
        r0 = r
        for b in range(1, NB + 2):
            x = r
            if b <= NB:
                auto(ws, x, 'A', f'=INDEX(lb_brand,{b})&""')
            else:
                plain(ws, x, 'A', '未分到品牌')
            for s in range(1, NS + 2):
                col_ = CL(1 + s)
                ss = s if s <= NS else 0
                bb = b if b <= NB else 0
                v = _cross(key, ss, bb)
                auto(ws, x, col_, f'={v}' if v else None, MONEY)
            auto(ws, x, CL(3 + NS), f'=SUM(B{x}:{CL(2 + NS)}{x})', MONEY)
            r += 1
        total(ws, r, 'A', '合计')
        for c in range(2, 4 + NS):
            total(ws, r, CL(c), f'=SUM({CL(c)}{r0}:{CL(c)}{r - 1})', MONEY)
        pos[key] = (r0, r)
        r += 2
    xc = r
    plain(ws, xc, 'A', '④的合计跟利润表的营业利润核对（0 才对）')
    auto(ws, xc, CL(3 + NS), f'=ROUND({CL(3 + NS)}{pos["P"][1]}-({yrange("oper", "起序", "末序")}),2)', MONEY)
    cf_bad(ws, f'{CL(3 + NS)}{xc}', f'ABS({CL(3 + NS)}{xc})>0.005')
    ROWS['jcl'] = dict(pos=pos, chk=xc)
    widths(ws, {'A': 14})
    for c in range(2, 4 + NS):
        ws.column_dimensions[CL(c)].width = 13
    ws.freeze_panes = 'B4'
    landscape(ws)


def _cross(key, s, b):
    """cell of the cross matrices: s, b = 1..10, 0 = the 未分到 row / column"""
    if key == 'R':
        return qj('R', s, b) if s and b else '0'
    if key == 'GP':
        return f"{qj('R', s, b)}-{qj('C', s, b)}" if s and b else '0'
    if key == 'EX':
        if s and b:
            return f"{qj('E', s, b)}+{qj('AB', s, b)}+{qj('AC', s, b)}+{qj('AD', s, b)}"
        return f"-{qj('P', s, b)}"
    return qj('P', s, b)
