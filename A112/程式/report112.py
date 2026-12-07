"""A112 report book, part 1: 首页, 利润表, 月度利润, 资产负债表, and build_report (puts every sheet together)."""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from rbase112 import *
import ledger112 as LG
import ledger112b as LB2
from ledger112b import md_sum, md_at, D0
import report112b
import report112c
import guide112

T = CT

# 利润表：(项目, 样式 1＝合计行, {栏: [(符号, 月度底稿栏)]})；栏 t 运输 s 商贸 p 公共 x 抵销
PL = [
    ('一、收入', 1, {'t': [('+', 't_inc')], 's': [('+', 's_inc')], 'p': [('+', 'p_inc')], 'x': [('-', 't_ri')]}),
    ('    运费收入（对外）', 0, {'t': [('+', 't_rx')]}),
    ('    内部运费收入（商贸自运）', 0, {'t': [('+', 't_ri')], 'x': [('-', 't_ri')]}),
    ('    商贸销售收入（货款）', 0, {'s': [('+', 's_rv')]}),
    ('    料款（料＋运的）', 0, {'s': [('+', 's_mat')]}),
    ('    减：收入折让', 0, {'t': [('-', 't_disc')], 's': [('-', 's_disc')]}),
    ('    其他收入', 0, {'t': [('+', 't_oi')], 's': [('+', 's_oi')], 'p': [('+', 'p_oi')]}),
    ('    外部车扣款收入（罚款、管理费）', 0, {'t': [('+', 't_xk')]}),
    ('二、成本费用', 1, {'t': [('+', 't_cost')], 's': [('+', 's_cost')], 'p': [('+', 'p_cost')], 'x': [('-', 't_ri')]}),
    ('    外部车运费', 0, {'t': [('+', 't_ext')]}),
    ('    加气', 0, {'t': [('+', 'g1')]}),
    ('    维修保养（修车、轮胎、保养）', 0, {'t': [('+', 'g2')]}),
    ('    路桥、过磅、信息费', 0, {'t': [('+', 'g3')]}),
    ('    保险、审验', 0, {'t': [('+', 'g4')]}),
    ('    其他车辆费用（罚款、停车…）', 0, {'t': [('+', 'g5')]}),
    ('    司机提成', 0, {'t': [('+', 't_comm')]}),
    ('    工资（工资表）', 0, {'t': [('+', 't_gz')], 's': [('+', 's_gz')], 'p': [('+', 'p_gz')]}),
    ('    车辆折旧', 0, {'t': [('+', 't_dep')]}),
    ('    商贸进货成本（含库存变动）', 0, {'s': [('+', 's_cogs')]}),
    ('    商贸自运运费（内部）', 0, {'s': [('+', 't_ri')], 'x': [('-', 't_ri')]}),
    ('    税金（按税点算的）', 0, {'t': [('+', 't_ftax')], 's': [('+', 's_tax')]}),
    ('    其他费用', 0, {'t': [('+', 't_fee')], 's': [('+', 's_fee')], 'p': [('+', 'p_fee')]}),
    ('    坏账核销', 0, {'p': [('+', 'p_bad')]}),
    ('    减：成本折让', 0, {'t': [('-', 't_cd')], 's': [('-', 's_cd')]}),
    ('    减：车辆处置收益', 0, {'t': [('-', 't_disp')]}),
    ('三、利润', 1, {'t': [('+', 't_pro')], 's': [('+', 's_pro')], 'p': [('+', 'p_pro')]}),
    ('    公共费用分到板块（基础资料选「按收入」）', 0, {'t': [('+', 'a_t')], 's': [('+', 'a_s')], 'p': [('-', 'a_t'), ('-', 'a_s')]}),
    ('四、分摊后利润', 1, {'t': [('+', 't_pro'), ('+', 'a_t')], 's': [('+', 's_pro'), ('+', 'a_s')],
                         'p': [('+', 'p_pro'), ('-', 'a_t'), ('-', 'a_s')]}),
    ('（参考）趟数', 2, {'t': [('+', 'n_trip')]}),
    ('（参考）净重（吨）', 2, {'t': [('+', 'n_wt')]}),
    ('（参考）方数', 2, {'t': [('+', 'n_vol')]}),
]
SEGS = ['t', 's', 'p', 'x']
SEG_NAMES = ['运输', '商贸', '公共', '内部抵销', '合计']


def _expr(parts, val):
    if not parts:
        return '0'
    return ''.join(('+' if s == '+' else '-') + val(k) for s, k in parts).lstrip('+') or '0'


def sheet_lr(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '利润表（运输、商贸分开算；内账、含税）', 'K')
    ws['A2'] = '="编制单位："&报账套名&"　　"&选年&"年"&选月&"月　　单位：元"'
    ws['A2'].font = F_PLAIN
    widths(ws, {'A': 40, **{CL(1 + j): 14 for j in range(1, 11)}})
    ws.freeze_panes = 'B5'
    ws.merge_cells('B3:F3')
    ws.merge_cells('G3:K3')
    head(ws, 3, 'A', '项　　目')
    head(ws, 3, 'B', '本月')
    head(ws, 3, 'G', '本年累计')
    for j, h in enumerate(SEG_NAMES * 2):
        head(ws, 4, CL(2 + j), h)
    head(ws, 4, 'A', '')
    ws.merge_cells('A3:A4')
    vm = lambda k: md_at(k, '本月序')
    vy = lambda k: md_sum(k, '年起序', '末序')
    rr = 5
    for text, style, segs in PL:
        c = ws.cell(rr, 1, text)
        c.font = F_TOTAL if style == 1 else F_PLAIN
        c.border = BORDER
        for blk, val in ((0, vm), (1, vy)):
            exprs = [_expr(segs.get(s, []), val) for s in SEGS]
            base = 2 + blk * 5
            for j, e in enumerate(exprs):
                cc = ws.cell(rr, base + j, f'={e}')
            tot = ws.cell(rr, base + 4, f'=SUM({CL(base)}{rr}:{CL(base + 3)}{rr})')
            for j in range(5):
                cc = ws.cell(rr, base + j)
                cc.number_format = QTYZ if style == 2 else MONEYZ
                cc.border = BORDER
                cc.font = F_TOTAL if style == 1 else F_AUTO
                if style == 1:
                    cc.fill = FILL_TOTAL
            if style == 2:
                for j in (1, 2, 3):
                    ws.cell(rr, base + j).value = None
                ws.cell(rr, base + 4).value = f'={CL(base)}{rr}'
        if text.startswith('三、') or text.startswith('四、'):
            ROWS.setdefault('lr_rows', {})[text[:2]] = rr
        ROWS.setdefault('lr_lines', []).append((text, rr))
        rr += 1
    ws.cell(rr + 1, 1, '说明：运输＝拉运的运费减外部车运费、车辆费用、司机工资、折旧；商贸＝销售（含料款）减进货成本、自运运费、税金；公共＝管理费用这些不分板块的。'
                        '商贸自运的运费在运输算收入、在商贸算成本，公司合计抵掉（内部抵销栏）。').font = F_NOTE
    ws.merge_cells(start_row=rr + 1, start_column=1, end_row=rr + 1, end_column=11)
    ws.cell(rr + 1, 1).alignment = A_WRAP
    ws.row_dimensions[rr + 1].height = 34
    page(ws, area=f"'{ws.title}'!$A$1:$K${rr + 1}")


YL_ROWS = [('运输收入', 't_inc', 0), ('运输成本费用', 't_cost', 0), ('运输利润', 't_pro', 1), ('商贸收入', 's_inc', 0),
           ('商贸成本费用', 's_cost', 0), ('商贸利润', 's_pro', 1), ('公共收入', 'p_inc', 0), ('公共费用', 'p_cost', 0), ('公共利润', 'p_pro', 1),
           ('公司利润', 'c_pro', 1), ('运输分摊后利润', ('t_pro', 'a_t'), 0), ('商贸分摊后利润', ('s_pro', 'a_s'), 0),
           ('趟数', 'n_trip', 2), ('净重（吨）', 'n_wt', 2), ('方数', 'n_vol', 2), ('外部车运费', 't_ext', 0), ('车辆费用（加气、维修…）', 'veh', 0),
           ('商贸销售（含料款）', 'sm', 0)]


def sheet_yl(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '月度利润（选的那一年每个月）', 'N')
    ws['A2'] = '="编制单位："&报账套名&"　　"&选年&"年　　单位：元（开账以前、选的月份以后的月份空着）"'
    ws['A2'].font = F_PLAIN
    widths(ws, {'A': 24, **{CL(1 + j): 13 for j in range(1, 14)}})
    ws.freeze_panes = 'B4'
    head(ws, 3, 'A', '项　　目')
    for m in range(1, 13):
        head(ws, 3, CL(1 + m), f'{m}月')
    head(ws, 3, 'N', '本年合计')
    rr = 4
    for text, k, style in YL_ROWS:
        c = ws.cell(rr, 1, text)
        c.font = F_TOTAL if style == 1 else F_PLAIN
        c.border = BORDER
        for m in range(1, 13):
            idx = mi_of('选年', m)
            if isinstance(k, tuple):
                body = '+'.join(f'INDEX(md_{x},{idx})' for x in k)
            elif k == 'veh':
                body = '+'.join(f'INDEX(md_g{g},{idx})' for g in range(1, N_VG + 1))
            elif k == 'sm':
                body = f'INDEX(md_s_rv,{idx})+INDEX(md_s_mat,{idx})'
            else:
                body = f'INDEX(md_{k},{idx})'
            cc = ws.cell(rr, 1 + m, f'=IF(AND({idx}>=1,{idx}<={N_MON},{idx}<=月末序),{body},"")')
            cc.number_format = QTYZ if style == 2 else MONEYZ
            cc.border = BORDER
            cc.font = F_TOTAL if style == 1 else F_AUTO
        cc = ws.cell(rr, 14, f'=SUM(B{rr}:M{rr})')
        cc.number_format = QTYZ if style == 2 else MONEYZ
        cc.border = BORDER
        cc.font = F_TOTAL
        cc.fill = FILL_TOTAL
        ROWS.setdefault('yl_rows', {})[text] = rr
        rr += 1
    page(ws, area=f"'{ws.title}'!$A$1:$N${rr - 1}")


def _qc(k):
    return f'SUMIFS(qc_amt,qc_it,{k},qc_ok,1)'


def bs_items(t, side):
    """资产负债表 items at month t (side 'e' 月末 / 'y' 年初); (label, formula, style)"""
    wl_h = 'wl_he' if side == 'e' else 'wl_hy'
    wl_o = 'wl_oe' if side == 'e' else 'wl_oy'
    zh = 'zh_be' if side == 'e' else 'zh_by'
    rd_b = 'rd_be' if side == 'e' else 'rd_by'
    rd_w = 'rd_we' if side == 'e' else 'rd_wy'
    pp = 'fy_ppe' if side == 'e' else 'fy_ppy'
    nbv = 'cv_nbv_e' if side == 'e' else 'cv_nbv_y'
    isnew = 'cv_isnew_e' if side == 'e' else 'cv_isnew_y'
    disp = 'cv_disp_e' if side == 'e' else 'cv_disp_y'
    cum = lambda rng: f'SUMIFS({rng},{rng.replace("_net", "_mi")},">=1",{rng.replace("_net", "_mi")},"<="&{t})'
    zsum = lambda eff: f'SUMIFS(zj_net,zj_eff,{eff},zj_mi,">=1",zj_mi,"<="&{t})'
    car = f'({_qc(6)}+SUM({isnew})-SUM({disp})+{zsum(T["购车"])})'
    dc = f'(-SUMIFS(zj_net,zj_ok,1,zj_eff,0,zj_mi,">=1",zj_mi,"<="&{t}))'
    stock = f'IF({t}<1,报开账库存,INDEX(md_s_stock,{t}))'
    tax = f'({_qc(3)}+{md_sum("t_ftax", 1, t)}+{md_sum("s_tax", 1, t)}+{zsum(T["缴税"])})'
    return [
        ('资产', None, 3),
        ('货币资金（对公、现金、微信、私卡正数）', f'SUMIFS({zh},zh_type,"<>2")+SUMIFS({zh},zh_type,2,{zh},">0")', 0),
        ('应收账款（客户欠的运费、货款）', f'SUMIFS({wl_h},wl_type,1,{wl_h},">0")', 0),
        ('预付账款（预存加气站、预付供应商…）', f'SUMIFS({wl_h},wl_type,"<>1",{wl_h},">0")', 0),
        ('司机备用金（司机手上公司的钱）', f'SUMIFS({rd_b},{rd_b},">0")', 0),
        ('其他应收款（押金、借支）', f'SUMIFS({wl_o},{wl_o},">0")+{_qc(4)}', 0),
        ('应收车款（卖车还没收的）', f'MAX(0,-{car})', 0),
        ('待查（资金台帐没分对类的，钱出去了）', f'MAX(0,{dc})', 0),
        ('商贸库存', stock, 0),
        ('待摊费用（保险等还没摊完的）', f'SUM({pp})', 0),
        ('车辆净值（原值－累计折旧）', f'SUM({nbv})', 0),
        ('资产合计', 'SUM_ASSET', 1),
        ('负债', None, 3),
        ('应付账款（欠加气站、修理厂、外部车、供应商）', f'-SUMIFS({wl_h},wl_type,"<>1",{wl_h},"<0")', 0),
        ('预收账款（客户预付的）', f'-SUMIFS({wl_h},wl_type,1,{wl_h},"<0")', 0),
        ('应付工资', f'SUM({rd_w})', 0),
        ('公司欠司机的报销款', f'-SUMIFS({rd_b},{rd_b},"<0")', 0),
        ('应交税费（按税点算的－交的）', tax, 0),
        ('借款', f'{_qc(1)}+{zsum(T["借款"])}', 0),
        ('其他应付款（押金、私卡垫付…）', f'-SUMIFS({wl_o},{wl_o},"<0")+{_qc(5)}-SUMIFS({zh},zh_type,2,{zh},"<0")', 0),
        ('应付车款（买车还没付的）', f'MAX(0,{car})', 0),
        ('待查（资金台帐没分对类的，钱进来了）', f'MAX(0,-{dc})', 0),
        ('负债合计', 'SUM_LIAB', 1),
        ('所有者权益', None, 3),
        ('实收资本', f'{_qc(2)}+{zsum(T["股东投入"])}', 0),
        ('未分配利润（开账倒算＋开账以来利润－股东取款）', f'开账未分配+{md_sum("c_pro", 1, t)}+{zsum(T["股东取款"])}', 0),
        ('所有者权益合计', 'SUM_EQ', 1),
        ('负债和所有者权益合计', 'SUM_LE', 1),
        ('核对（资产合计－负债和所有者权益合计，要是 0）', 'CHECK', 1),
    ]


def sheet_zc(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '资产负债表（月末、年初）', 'C')
    ws['A2'] = '="编制单位："&报账套名&"　　"&TEXT(月末日,"yyyy年m月d日")&"　　单位：元"'
    ws['A2'].font = F_PLAIN
    widths(ws, {'A': 48, 'B': 16, 'C': 16})
    head(ws, 3, 'A', '项　　目')
    head(ws, 3, 'B', '="月末（"&TEXT(月末日,"m月d日")&"）"')
    head(ws, 3, 'C', '="年初（"&TEXT(MAX(年初日-1,报开账日-1),"yyyy-m-d")&"）"')
    ws.freeze_panes = 'B4'
    ie, iy = bs_items('末序', 'e'), bs_items('年初序', 'y')
    rr = 4
    pos = {}
    for (text, fe, style), (_, fy, _) in zip(ie, iy):
        c = ws.cell(rr, 1, text)
        c.font = F_SECTION if style == 3 else F_TOTAL if style == 1 else F_PLAIN
        c.border = BORDER
        pos[text] = rr
        if style != 3:
            for col_, f_ in (('B', fe), ('C', fy)):
                cc = ws[f'{col_}{rr}']
                cc.value = f'={f_}'
                cc.number_format = MONEYZ
                cc.border = BORDER
                cc.font = F_TOTAL if style == 1 else F_AUTO
                if style == 1:
                    cc.fill = FILL_TOTAL
        rr += 1
    labels = [t for t, _, _ in ie]
    a0, a1 = labels.index('资产') + 1, labels.index('资产合计')
    l0, l1 = labels.index('负债') + 1, labels.index('负债合计')
    e0, e1 = labels.index('所有者权益') + 1, labels.index('所有者权益合计')
    for col_ in 'BC':
        r_ = lambda t: pos[t]
        ws[f'{col_}{r_("资产合计")}'] = f'=SUM({col_}{4 + a0}:{col_}{4 + a1 - 1})'
        ws[f'{col_}{r_("负债合计")}'] = f'=SUM({col_}{4 + l0}:{col_}{4 + l1 - 1})'
        ws[f'{col_}{r_("所有者权益合计")}'] = f'=SUM({col_}{4 + e0}:{col_}{4 + e1 - 1})'
        ws[f'{col_}{r_("负债和所有者权益合计")}'] = f'={col_}{r_("负债合计")}+{col_}{r_("所有者权益合计")}'
        ws[f'{col_}{r_("核对（资产合计－负债和所有者权益合计，要是 0）")}'] = (f'=ROUND({col_}{r_("资产合计")}-{col_}{r_("负债和所有者权益合计")},2)')
    chk = pos['核对（资产合计－负债和所有者权益合计，要是 0）']
    cf_bad(ws, f'B{chk}:C{chk}', f'ABS(B{chk})>0.005')
    ROWS['zc'] = pos
    ROWS['zc_check'] = chk
    # 开账倒算的未分配利润（隐藏的单格）
    open_net = (f'SUM(zh_open)+SUMIFS(wl_h0,wl_ok,1)+SUMIFS(dw_o0,dw_ok,1)+SUMIFS(ry_b0,ry_ok,1)-SUMIFS(ry_w0,ry_ok,1)'
                f'+SUMIFS(cl_onet,cl_ok,1)+报开账库存+SUM(fy_ppo)+{_qc(4)}-{_qc(1)}-{_qc(3)}-{_qc(5)}-{_qc(6)}')
    helper(ws, 2, 'E', '开账净资产')
    helper(ws, 2, 'F', f'={open_net}', MONEY)
    helper(ws, 3, 'E', '开账未分配')
    helper(ws, 3, 'F', f'=F2-{_qc(2)}', MONEY)
    nm('开账未分配', f"'{ws.title}'!$F$3")
    for c_ in 'EF':
        ws.column_dimensions[c_].hidden = True
    page(ws, landscape=False, area=f"'{ws.title}'!$A$1:$C${rr - 1}")


# ===================================================================== 首页
def sheet_home(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="首页　"&报账套名&"　"&段名', 'H')
    note(ws, '黄格选年份（B4）、月份（D4；空着＝最后记账的那个月）、范围（F4：本月、本年、开账以来；单车利润、客户统计、应收应付、外部车结算、司机汇总、商贸汇总按这个范围）。'
             '打开时选「更新链接」，录入本要在同一个资料夹。', 'H', height=44)
    widths(ws, {'A': 30, 'B': 16, 'C': 16, 'D': 16, 'E': 16, 'F': 14, 'G': 16, 'H': 30})
    label(ws, 'A4', '年份')
    sel(ws, 'B4', '0"年"')
    label(ws, 'C4', '月份')
    sel(ws, 'D4', '0"月"')
    label(ws, 'E4', '范围')
    sel(ws, 'F4')
    d = DataValidation(type='list', formula1='"本月,本年,开账以来"', allow_blank=True)
    ws.add_data_validation(d)
    d.add('F4')
    ws['G4'] = '="最后记账："&IF(报最后日>0,TEXT(报最后日,"yyyy-m-d"),"还没有")'
    ws['G4'].font = F_PLAIN
    x = 6
    section(ws, x, '① 利润（运输、商贸分开）')
    x += 1
    for j, h in enumerate(['', '本月', '本年累计']):
        head(ws, x, CL(1 + j), h)
    x += 1
    items = [('运输收入', 't_inc'), ('运输利润', 't_pro'), ('商贸收入', 's_inc'), ('商贸利润', 's_pro'), ('公共费用（净）', '-p_pro'),
             ('公司利润', 'c_pro')]
    for text, k in items:
        plain(ws, x, 'A', text)
        neg = k.startswith('-')
        kk = k.lstrip('-')
        for col_, f_ in (('B', md_at(kk, '本月序')), ('C', md_sum(kk, '年起序', '末序'))):
            c = auto(ws, x, col_, f'={"-" if neg else ""}{f_}', MONEYZ)
            if text == '公司利润':
                c.font = F_TOTAL
        ROWS.setdefault('home', {})[text] = x
        x += 1
    x += 1
    section(ws, x, '② 月末余额')
    x += 1
    zc = ROWS['zc']
    zref = lambda t: f"'{ZC}'!$B${zc[t]}"
    bal = [('资金（所有账户）', f'=SUM(zh_be)'),
           ('应收账款', f'={zref("应收账款（客户欠的运费、货款）")}'),
           ('应付账款（含外部车）', f'={zref("应付账款（欠加气站、修理厂、外部车、供应商）")}'),
           ('其中：外部车主还没付的', f'=-SUMIFS(wl_he,wl_type,3,wl_he,"<0")'),
           ('司机备用金（司机手上的）', f'={zref("司机备用金（司机手上公司的钱）")}'),
           ('公司欠司机的报销款', f'={zref("公司欠司机的报销款")}'),
           ('应付工资', f'={zref("应付工资")}'),
           ('商贸库存', f'={zref("商贸库存")}'),
           ('资产负债表核对（要是 0）', f"='{ZC}'!$B${ROWS['zc_check']}")]
    for text, f_ in bal:
        plain(ws, x, 'A', text)
        c = auto(ws, x, 'B', f_, MONEYZ)
        ROWS.setdefault('home', {})[text] = x
        if text.startswith('资产负债表核对'):
            cf_bad(ws, f'B{x}', f'ABS(B{x})>0.005')
        x += 1
    x += 1
    section(ws, x, '③ 证照、保险到期提醒')
    x += 1
    plain(ws, x, 'A', '已经过期的')
    c = auto(ws, x, 'B', '=COUNTIFS(tx_flag,1,tx_days,"<0")', CNT)
    cf_bad(ws, f'B{x}', f'B{x}>0')
    ROWS.setdefault('home', {})['已经过期的'] = x
    jump(ws, x, 'C', '看【证照提醒】', f"'{ZZ}'!A1")
    x += 1
    plain(ws, x, 'A', '="快到期的（"&报提醒天数&"天内）"')
    c = auto(ws, x, 'B', '=COUNTIFS(tx_flag,1,tx_days,">=0")', CNT)
    cf_remind(ws, f'B{x}', f'B{x}>0')
    ROWS.setdefault('home', {})['快到期的'] = x
    x += 1
    plain(ws, x, 'A', '="提醒日期："&TEXT(报提醒日,"yyyy-m-d")')
    x += 2
    section(ws, x, '④ 要处理的（录入本每张表的红字、注意）')
    x += 1
    for j, h in enumerate(['表', '红字\n（这一行不算）', '注意\n（照样算）']):
        head(ws, x, CL(1 + j), h)
    ws.row_dimensions[x].height = 30
    x += 1
    for i, s_ in enumerate(COUNT_SHEETS):
        plain(ws, x, 'A', s_)
        c1 = auto(ws, x, 'B', f'=INDEX(红字数,{i + 1})', CNT)
        c2 = auto(ws, x, 'C', f'=INDEX(注意数,{i + 1})', CNT)
        cf_bad(ws, f'B{x}', f'B{x}>0')
        cf_remind(ws, f'C{x}', f'C{x}>0')
        ROWS.setdefault('home_cnt', {})[s_] = x
        x += 1
    plain(ws, x, 'A', '资金台帐待查的钱（没分对类）')
    c = auto(ws, x, 'B', '=-SUMIFS(zj_net,zj_ok,1,zj_eff,0)', MONEYZ)
    cf_bad(ws, f'B{x}', f'ABS(B{x})>0.005')
    ROWS.setdefault('home', {})['待查'] = x
    x += 2
    section(ws, x, '⑤ 报表目录')
    x += 1
    for s_ in VISIBLE[1:]:
        jump(ws, x, 'A', s_, f"'{s_}'!A1")
        x += 1
    page(ws, landscape=False, area=f"'{ws.title}'!$A$1:$H${x}")


def sheet_sm(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '使用说明（报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide112.REPORT_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    page(ws, landscape=False, area=f"'{ws.title}'!$A$1:$B${x}")


# ===================================================================== workbook
def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    LG.M.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    LG.sheet_lb(s[LB], r)
    LG.sheet_mly(s[MLY], r)
    LG.sheet_mfy(s[MFY], r)
    LG.sheet_mzj(s[MZJ], r)
    LG.sheet_mxb(s[MXB], r)
    LB2.build_md(s[MD])
    LB2.build_cld(s[CLD])
    LB2.build_wld(s[WLD])
    LB2.build_ryd(s[RYD])
    LB2.build_zhd(s[ZHD])
    LB2.build_txd(s[TXD])
    LB2.build_dzd(s[DZD])
    LB2.build_tzd(s[TZD])
    LB2.build_hwd(s[HWD], r)
    sheet_lr(s[LR])
    sheet_yl(s[YL])
    sheet_zc(s[ZC])
    report112b.sheet_dc(s[DC])
    report112b.sheet_tz(s[TZB])
    report112b.sheet_zz(s[ZZ])
    report112b.sheet_kh(s[KH])
    report112b.sheet_smh(s[SM_])
    report112b.sheet_fym(s[FYM])
    report112c.sheet_ys(s[YS])
    report112c.sheet_yf(s[YF])
    report112c.sheet_wb(s[WB])
    report112c.sheet_dz(s[DZ], r)
    report112c.sheet_sj(s[SJ])
    report112c.sheet_zjr(s[ZJR])
    sheet_sm(s[SMS])
    sheet_home(s[HOME])
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    entry_names = set(wb.defined_names.keys()) if not ext else set()
    for k, v in NAMES.items():
        assert k not in entry_names, ('report name clashes with an entry name', k)
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb
