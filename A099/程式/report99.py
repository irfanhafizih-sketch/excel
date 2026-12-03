"""A099 report book, part 1: 首页, 利润表, 资产负债表, and build_report (puts every sheet together)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from rbase99 import *
import ledger99 as LG
from ledger99 import md_sum, le

PL_LINES = [
    ('一、营业收入', 'inc', 1), ('    销售收入（按发货确认）', 'rev', 0), ('    减：平台退款（已发货的订单）', 'ref', 0),
    ('    加：改价（加价＋、减价－）', 'adj', 0), ('    加：不用开单的后台订单到账（直播福袋等）', 'fd', 0),
    ('二、营业成本', 'ccost', 1), ('    产品成本（开单：对账成本优先，没有按预估）', 'cost', 0), ('    现付成本（零星采购、补件）', 'c1', 0),
    ('三、毛利', 'gp', 1),
    ('四、销售费用', 'sales', 1), ('    平台扣点及服务费', 'fee', 0), ('    推广费（千川、直播充值）', 'i3', 0), ('    运费', 'i4', 0),
    ('    礼品及售后', 'i5', 0), ('    工资（销售）', 'w1', 0), ('    工资外奖励提成', 'i6', 0), ('    其他销售费用', 'i7', 0),
    ('五、管理费用', 'mgmt', 1), ('    工资（管理）', 'w2', 0), ('    房租水电', 'i8', 0), ('    办公及其他管理费用', 'i9', 0),
    ('六、财务费用（手续费、贴息）', 'fin', 1), ('七、税金及附加', 'tax', 1), ('八、营业利润', 'op', 1),
    ('    加：其他收入（待确认）', 'i12', 0), ('    加：营业外收入', 'i13', 0), ('    减：营业外支出', 'i14', 0),
    ('九、利润总额', 'ebt', 1), ('    减：所得税', 'i15', 0), ('十、净利润', 'np', 1),
    ('（参考）发货单数', 'n_ship', 2), ('（参考）开单数（不含撤单）', 'n_open', 2), ('（参考）毛利率', 'gp%', 3)]


def month_of(k, idx):
    """利润表栏 k 第 idx 个月（没开账、超过容量的月份是空的）"""
    return f'IF(AND({idx}>=1,{idx}<={N_MON},{idx}<=月末序),INDEX(md_{k},{idx}),"")'


def sheet_lr(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '利润表（内帐、含税）', 'O')
    ws['A2'] = '="编制单位："&报账套名&"　　"&选年&"年"&选月&"月　　单位：元"'
    ws['A2'].font = F_PLAIN
    widths(ws, {'A': 46, 'B': 15, 'C': 16, **{CL(3 + j): 14 for j in range(1, 13)}})     # 粗体的 7 位数合计在 12 宽里 LibreOffice 显示 ###
    ws.freeze_panes = 'B4'
    for j, h in enumerate(['项　　目', '本月', '本年累计'] + [f'{m}月' for m in range(1, 13)]):
        head(ws, 3, CL(1 + j), h)
    ws.row_dimensions[3].height = 24
    rr = 4
    for text, k, style in PL_LINES:
        c = ws.cell(rr, 1, text)
        c.font = F_TOTAL if style == 1 else F_PLAIN
        c.border = BORDER
        if k == 'gp%':
            cur = f'IF(INDEX(md_inc,MAX(1,月末序))=0,"",INDEX(md_gp,MAX(1,月末序))/INDEX(md_inc,MAX(1,月末序)))'
            yr = f'IF({md_sum("inc", "年初序", "月末序")}=0,"",{md_sum("gp", "年初序", "月末序")}/{md_sum("inc", "年初序", "月末序")})'
            cells = [f'=IF(月可算=1,{cur},"")', f'={yr}']
            for m in range(1, 13):
                idx = mi_of('选年', m)
                cells.append(f'=IF(AND({idx}>=1,{idx}<={N_MON},{idx}<=月末序),IF(INDEX(md_inc,{idx})=0,"",INDEX(md_gp,{idx})/INDEX(md_inc,{idx})),"")')
            fmt = PCTZ
        else:
            cells = [f'=IF(月可算=1,INDEX(md_{k},月末序),0)', f'={md_sum(k, "年初序", "月末序")}']
            cells += [f'={month_of(k, mi_of("选年", m))}' for m in range(1, 13)]
            fmt = CNT if style == 2 else MONEYZ
        for j, f in enumerate(cells):
            cc = ws.cell(rr, 2 + j, f)
            cc.number_format = fmt
            cc.border = BORDER
            cc.font = F_TOTAL if style == 1 else F_AUTO
            if style == 1:
                cc.fill = FILL_TOTAL
        if style == 1:
            ws.cell(rr, 1).fill = FILL_TOTAL
        ROWS[f'lr_{k}'] = rr
        rr += 1
    note(ws, '说明：收入按发货日期确认（没发货的不算）；平台退款、改价记在 MAX(退款／改价日期, 发货日期) 那个月；不用开单的后台订单（商品名有【基础资料】①'
             '写的字，直播福袋等）按平台到账那个月算收入；产品成本＝发货订单的成本（工厂对账单的'
             '对账成本优先，没有按预估成本）。平台订单结算以后，应收－已收的差额记「平台扣点及服务费」（结算那个月）。资金台帐、应付登记、平台流水的费用按'
             '收支类别、归类的利润表项目。工资按【工资表】的应发合计（工资计入销售费用或管理费用）。', 'O', row=rr + 1, height=48)
    page(ws, area=f"'{ws.title}'!$A$1:$O${rr + 1}")


# ===================================================================== 资产负债表
def bs_parts(col):
    """time point of a column: 月末 (B)、年初 (C)、开账 (D)"""
    return {'B': ('月末序', 'ar1', 'ap1', 'or1', 'b1'), 'C': ('年初序', 'ary', 'apy', 'ory', 'by'),
            'D': ('0', 'aro', 'apo', 'oro', 'bo')}[col]


def sheet_zc(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '资产负债表（内帐）', 'D')
    ws['A2'] = '="编制单位："&报账套名&"　　"&TEXT(月末日,"yyyy年m月d日")&"　　单位：元"'
    ws['A2'].font = F_PLAIN
    widths(ws, {'A': 46, 'B': 16, 'C': 16, 'D': 16})
    for j, h in enumerate(['项　　目', '月末', '年初', '开账那天']):
        head(ws, 3, CL(1 + j), h)
    ws.freeze_panes = 'B4'

    def acc_sum(cond, b):
        return f'SUMPRODUCT(zh_used*({cond})*zh_{b})'

    def store_pos(cond, ar, sign):
        return f'SUMPRODUCT(sd_used*({cond})*(sd_{ar}*{sign}>0)*sd_{ar})*{sign}'

    rows = []
    for col in 'BCD':
        t, ar, ap, or_, b = bs_parts(col)
        plat = '(sd_type>=1)*(sd_type<=4)'
        off = '(sd_type>=5)'
        v = {
            'bank': acc_sum('zh_type=1', b), 'cash': acc_sum('(zh_type=2)+(zh_type=3)+(zh_type=4)+(zh_type=7)', b),
            'wallet': acc_sum('zh_type=5', b), 'pcard': f'SUMPRODUCT(zh_used*(zh_type=6)*(zh_{b}>0)*zh_{b})',
            'transit': (f'(-SUMIFS(ls_wv,ls_cl,3,{le("ls_mi", t)})-SUMIFS(ls_wv,ls_cl,4,{le("ls_mi", t)})'
                        f'-SUMIFS(zj_net,zj_eff,{CT["平台往来"]},{le("zj_mi", t)}))'),
            'ar_p': store_pos(plat, ar, 1), 'ar_o': store_pos(off, ar, 1),
            'prepaid': f'SUMPRODUCT((wl_{ap}<0)*wl_{ap})*-1',
            'or_pos': f'SUMPRODUCT((wl_{or_}>0)*wl_{or_})',
            'deposit': f'-SUMIFS(ls_wv,ls_cl,{LC["保证金"]},{le("ls_mi", t)})',
            'tbd': f'(-SUMIFS(zj_net,zj_ok,1,zj_eff,0,{le("zj_mi", t)})-SUMIFS(ls_wv,ls_cl,0,ls_sv,1,{le("ls_mi", t)}))',
            'stock': 'SUMIFS(qc_amt,qc_it,3,qc_ok,1)', 'prep_exp': 'SUMIFS(qc_amt,qc_it,4,qc_ok,1)', 'oasset': 'SUMIFS(qc_amt,qc_it,5,qc_ok,1)',
            'ap': f'SUMPRODUCT((wl_{ap}>0)*wl_{ap})',
            'adv': store_pos(f'{plat}+{off}', ar, -1),
            'pool': (f'(SUMIFS(zj_net,zj_eff,{CT["销售收款"]},{le("zj_mi", t)})+SUMIFS(zj_net,zj_eff,{CT["退客户款"]},{le("zj_mi", t)})'
                     f'-SUMIFS(kd_dep,kd_ok,1,{le("kd_m1", t)})-SUMIFS(kd_bal,kd_ok,1,{le("kd_m2", t)}))'),
            'wage': (f'(SUMIFS(qc_amt,qc_it,6,qc_ok,1)+SUMIFS(gz_gross,gz_ok,1,{le("gz_mi", t)})-SUMIFS(gz_adv,gz_ok,1,{le("gz_mi", t)})'
                     f'+SUMIFS(zj_net,zj_eff,{CT["发工资"]},{le("zj_mi", t)}))'),
            'or_neg': f'SUMPRODUCT((wl_{or_}<0)*wl_{or_})*-1',
            'pcard_neg': f'SUMPRODUCT(zh_used*(zh_type=6)*(zh_{b}<0)*zh_{b})*-1',
            'oliab': 'SUMIFS(qc_amt,qc_it,7,qc_ok,1)',
            'cap': f'(SUMIFS(qc_amt,qc_it,8,qc_ok,1)+SUMIFS(zj_net,zj_eff,{CT["股东投入"]},{le("zj_mi", t)}))',
            'draw': f'SUMIFS(zj_net,zj_eff,{CT["股东取款"]},{le("zj_mi", t)})',
            'np': md_sum('np', '0', t),
        }
        rows.append(v)
    layout = [('资产', None, 1), ('    银行存款', 'bank', 0), ('    现金、微信、支付宝', 'cash', 0), ('    平台钱包（平台流水算的余额）', 'wallet', 0),
              ('    个人卡（余额是正数的）', 'pcard', 0), ('    货币资金合计', 'cashsum', 2),
              ('    平台往来在途（提现、充值还没到账）', 'transit', 0),
              ('    应收账款－平台订单待结算（按店铺）', 'ar_p', 0), ('    应收账款－线下订单未收（按渠道）', 'ar_o', 0),
              ('    预付账款（工厂、供应商）', 'prepaid', 0), ('    其他应收（借支、往来、押金）', 'or_pos', 0),
              ('    平台保证金', 'deposit', 0), ('    待查（资金台帐、平台流水没分类的；负数＝收进来没分类的）', 'tbd', 0),
              ('    存货（期初）', 'stock', 0), ('    待摊费用（期初）', 'prep_exp', 0), ('    其他资产（期初）', 'oasset', 0),
              ('资产合计', 'asum', 1),
              ('负债', None, 1), ('    应付账款（工厂、供应商：发货订单的成本＋应付登记－付款）', 'ap', 0),
              ('    预收账款（收了钱还没发货、多收的；按店铺）', 'adv', 0),
              ('    收款没分到订单（资金台帐销售收款－开单的定金尾款）', 'pool', 0), ('    应付工资', 'wage', 0),
              ('    其他应付（往来、个人卡透支、其他负债）', 'oap', 0), ('负债合计', 'lsum', 1),
              ('所有者权益', None, 1), ('    实收资本', 'cap', 0), ('    未分配利润（开账倒算＋开账以来的净利润－股东取款）', 'ret', 0),
              ('所有者权益合计', 'esum', 1), ('负债和所有者权益合计', 'total', 1), ('核对（资产－负债－权益，应该是 0）', 'chk', 1)]
    rr = 4
    pos = {}
    for text, k, style in layout:
        c = ws.cell(rr, 1, text)
        c.font = F_TOTAL if style else F_PLAIN
        c.border = BORDER
        if k:
            pos[k] = rr
        rr += 1
    for j, col in enumerate('BCD'):
        v = rows[j]
        P = lambda k: f'{col}{pos[k]}'
        f = dict(v)
        f['cashsum'] = f'{P("bank")}+{P("cash")}+{P("wallet")}+{P("pcard")}'
        f['asum'] = '+'.join(P(k) for k in ('cashsum', 'transit', 'ar_p', 'ar_o', 'prepaid', 'or_pos', 'deposit', 'tbd', 'stock', 'prep_exp', 'oasset'))
        f['oap'] = f'{v["or_neg"]}+{v["pcard_neg"]}+{v["oliab"]}'
        f['lsum'] = '+'.join(P(k) for k in ('ap', 'adv', 'pool', 'wage', 'oap'))
        open_eq = f'(D{pos["asum"]}-D{pos["lsum"]}-D{pos["cap"]})'
        f['ret'] = f'{open_eq}+{v["np"]}+{v["draw"]}'
        f['esum'] = f'{P("cap")}+{P("ret")}'
        f['total'] = f'{P("lsum")}+{P("esum")}'
        f['chk'] = f'ROUND({P("asum")}-{P("total")},2)'
        if col == 'D':
            f['ret'] = f'D{pos["asum"]}-D{pos["lsum"]}-D{pos["cap"]}'
        for k, rrow in pos.items():
            if k in f:
                cc = ws[f'{col}{rrow}']
                cc.value = '=' + f[k]
                cc.number_format = MONEYZ
                cc.border = BORDER
                cc.font = F_TOTAL if k in ('asum', 'lsum', 'esum', 'total', 'chk', 'cashsum') else F_AUTO
    for k in ('asum', 'lsum', 'esum', 'total', 'chk'):
        for col in 'ABCD':
            ws[f'{col}{pos[k]}'].fill = FILL_TOTAL
    cf_bad(ws, f'B{pos["chk"]}:D{pos["chk"]}', f'ABS(B{pos["chk"]})>=0.005')
    ROWS.update({f'zc_{k}': r_ for k, r_ in pos.items()})
    note(ws, '说明：货币资金＝每个账户的余额（平台钱包＝期初＋平台流水）；应收账款按店铺算（发货的成交金额＋改价－平台退款－平台扣点－到账、定金尾款），'
             '每家店是正数算应收、负数算预收；应付按往来单位算（发货订单的成本＋应付登记－付款），负数算预付；其他应收应付按往来对象（往来单位、员工）算。'
             '开账那天的未分配利润自动倒算（资产－负债－实收资本）。最后一行核对要是 0。', 'D', row=rr + 1, height=64)
    page(ws, landscape=False, area=f"'{ws.title}'!$A$1:$D${rr + 1}")


# ===================================================================== 首页
def sheet_home(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, f'{CO} 报表本 · 首页', 'H')
    ws['A2'] = '="账套："&报账套名&"　　开账："&TEXT(报开账日,"yyyy-mm-dd")&"　　截止："&TEXT(报截止日,"yyyy-mm-dd")'
    ws['A2'].font = F_PLAIN
    widths(ws, {'A': 38, 'B': 14, 'C': 10, 'D': 14, 'E': 6, 'F': 30, 'G': 16, 'H': 16})
    label(ws, 'A4', '选年份（空着＝最后记账的那一年）：')
    sel(ws, 'B4', INT)
    label(ws, 'C4', '月份：')
    sel(ws, 'D4', INT)
    ws['F4'] = '="现在看："&选年&"年"&选月&"月"&IF(月可算=1,"","（超过这套帐的月份）")'
    ws['F4'].font = F_TOTAL
    section(ws, 6, '本月和本年')
    for j, h in enumerate(['项目', '本月', '', '本年累计']):
        if h:
            head(ws, 7, CL(1 + j), h)
    items = [('营业收入', 'inc'), ('营业成本', 'ccost'), ('毛利', 'gp'), ('销售费用', 'sales'), ('管理费用', 'mgmt'), ('净利润', 'np'),
             ('发货单数', 'n_ship'), ('开单数', 'n_open')]
    rr = 8
    for text, k in items:
        plain(ws, rr, 'A', text)
        c1 = ws.cell(rr, 2, f'=IF(月可算=1,INDEX(md_{k},月末序),0)')
        c2 = ws.cell(rr, 4, f'={md_sum(k, "年初序", "月末序")}')
        for c_ in (c1, c2):
            c_.number_format = CNT if k.startswith('n_') else MONEYZ
            c_.border = BORDER
            c_.font = F_AUTO
        ROWS[f'home_{k}'] = rr
        rr += 1
    section(ws, 6, '月底的余额', 'F')
    head(ws, 7, 'F', '项目')
    head(ws, 7, 'G', '月末')
    bal = [('货币资金', 'cashsum'), ('应收－平台订单待结算', 'ar_p'), ('应收－线下订单未收', 'ar_o'), ('预收账款', 'adv'),
           ('应付账款（工厂、供应商）', 'ap'), ('收款没分到订单', 'pool'), ('平台往来在途', 'transit'), ('待查', 'tbd')]
    for i, (text, k) in enumerate(bal):
        plain(ws, 8 + i, 'F', text)
        c_ = ws.cell(8 + i, 7, f"='{ZC}'!B{ROWS['zc_' + k]}")
        c_.number_format = MONEYZ
        c_.border = BORDER
        ROWS[f'home_bal_{k}'] = 8 + i
    rr = 18
    section(ws, rr, '要处理的（0 才对；不是 0 的到那张表看）')
    head(ws, rr + 1, 'A', '检查')
    head(ws, rr + 1, 'B', '数量／金额')
    checks = [('资产负债表核对（月末）', f"='{ZC}'!B{ROWS['zc_chk']}", MONEYZ),
              ('本月：后台有付款的订单、开单没有', f'=SUMPRODUCT(sd_used*sd_n_bkun)', CNT),
              ('本月：平台到账对不上开单的金额', f'=SUMPRODUCT(sd_used*sd_pun)', MONEYZ),
              ('发货超过提醒天数还没收清的订单', f'=SUMPRODUCT(sd_used*sd_n_old)', CNT),
              ('已发货、还没填对账成本的订单', '=SUM(wl_n_unrec)', CNT),
              ('收款没分到订单（月末）', f"='{ZC}'!B{ROWS['zc_pool']}", MONEYZ),
              ('平台往来在途（月末）', f"='{ZC}'!B{ROWS['zc_transit']}", MONEYZ),
              ('待查（月末）', f"='{ZC}'!B{ROWS['zc_tbd']}", MONEYZ)]
    for i, (text, f, fmt) in enumerate(checks):
        r_ = rr + 2 + i
        plain(ws, r_, 'A', text)
        c_ = ws.cell(r_, 2, f)
        c_.number_format = fmt
        c_.border = BORDER
        ROWS[f'home_chk{i}'] = r_
        cf_bad(ws, f'B{r_}', f'ABS(N(B{r_}))>=0.005')
    r2 = rr + 2 + len(checks) + 1
    section(ws, r2, '录入本每张表：红字（要改）几行、注意几行', 'A')
    head(ws, r2 + 1, 'A', '录入本的表')
    head(ws, r2 + 1, 'B', '红字')
    head(ws, r2 + 1, 'D', '注意')
    for i, s_ in enumerate(COUNT_SHEETS):
        r_ = r2 + 2 + i
        plain(ws, r_, 'A', s_)
        c1 = ws.cell(r_, 2, f'=INDEX(红字数,{i + 1})')
        c2 = ws.cell(r_, 4, f'=INDEX(注意数,{i + 1})')
        for c_ in (c1, c2):
            c_.number_format = CNT
            c_.border = BORDER
        cf_bad(ws, f'B{r_}', f'N(B{r_})>0')
        cf_remind(ws, f'D{r_}', f'N(D{r_})>0')
    ROWS['home_cnt0'] = r2 + 2
    r3 = rr
    section(ws, r3, '各张报表', 'F')
    for i, (s_, why) in enumerate([(LR, '每个月、本年的利润'), (ZC, '月末、年初、开账那天'), (PT, '每家店的发货、后台、到账、钱包'),
                                   (GZ_T, '没收清、没发货、没对账的订单'), (GC, '工厂、供应商的应付和对账'), (YJ, '销售员、主播、店铺的业绩'),
                                   (ZJH, '每个账户、收款核对'), (FYM, '每个月的费用'), (GZH, '每个人的工资'), (SM, '怎么看')]):
        jump(ws, r3 + 1 + i, 'F', s_, f"'{s_}'!A1")
        ws.cell(r3 + 1 + i, 7, why).font = F_NOTE
    ws.freeze_panes = 'A5'
    page(ws, landscape=False, area=f"'{ws.title}'!$A$1:$H${r2 + 2 + len(COUNT_SHEETS)}")


def build_report(wb, ext=True):
    import report99b
    import report99c
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    LG.M.clear()
    r = R(ext)
    have = set(wb.sheetnames)
    for s in REPORT_SHEETS:
        if s not in have:
            wb.create_sheet(s)
    LG.sheet_lb(wb[LB], r)
    LG.sheet_mkd(wb[MKD], r)
    LG.sheet_mzj(wb[MZJ], r)
    LG.sheet_mxb(wb[MXB], r)
    LG.sheet_mdd(wb[MDD], r)
    LG.sheet_mls(wb[MLS], r)
    LG.sheet_mtk(wb[MTK], r)
    LG.sheet_md(wb[MD])
    LG.sheet_sd(wb[SD])
    LG.sheet_wl(wb[WL])
    LG.sheet_zh(wb[ZH])
    sheet_lr(wb[LR])
    sheet_zc(wb[ZC])
    sheet_home(wb[HOME])
    report99b.sheet_pt(wb[PT])
    report99b.sheet_gzt(wb[GZ_T])
    report99b.sheet_gc(wb[GC])
    report99c.sheet_yj(wb[YJ])
    report99c.sheet_zjh(wb[ZJH])
    report99c.sheet_fym(wb[FYM])
    report99c.sheet_gzh(wb[GZH])
    report99c.sheet_sm(wb[SM])
    for s in HIDDEN:
        wb[s].sheet_state = 'hidden'
    entry_names = set(wb.defined_names.keys()) if not ext else set()
    clash = entry_names & set(NAMES)
    assert not clash, ('报表本的名称跟录入本一样', clash)
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    order = [s for s in wb.sheetnames if s not in REPORT_SHEETS] + REPORT_SHEETS
    wb._sheets = [wb[s] for s in order]
    if ext:
        wb.active = 0
    return wb
