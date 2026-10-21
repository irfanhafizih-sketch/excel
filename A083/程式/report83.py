"""Build A083-2_报表本.xlsx sheets (ext=True: '[1]Sheet' links to the entry book; ext=False: local refs for testing).
Every figure is computed from the entry book; each row of the entry book belongs to one store (or is split by weights), so every
report can be shown per store: 利润表、资产负债表、现金流量表 show the three stores and 合计 side by side, the others follow 首页 门店."""
from openpyxl.styles import Alignment, Font, Border
from openpyxl.formatting.rule import FormulaRule
from rbase83 import *
from ledger83 import (build_kd, build_ad, build_vd, build_wd, build_md, MDc, md_col, kd_row, ADc, VDc, WDc, slot_keys, SLOT_GROUPS, ref)
import guide83

STC = ['C', 'D', 'E', 'F']              # 本月 / 期末 columns: 店1..店3, 合计
STY = ['G', 'H', 'I', 'J']              # 本年 / 年初 columns
N_DC, N_KC, N_WL, N_CX, N_MODEL, N_STAFF, N_DEMO, N_AD, N_DET = 500, 800, 300, 300, 60, 40, 100, 120, 100


def build_report(wb, ext):
    NAMES.clear()
    ROWS.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    home_names(s[HOME], r)
    build_kd(s[KD], r)
    build_ad(s[AD], r)
    build_vd(s[VD], r)
    build_wd(s[WD], r)
    build_md(s[MD], r)
    _zy(s[ZY], r)
    _lr(s[LR])
    _mr(s[MR])
    _bs(s[BSH], r)
    _cf(s[CFS], r)
    _dc(s[DCH], r)
    _kc(s[KCB], r)
    _xf(s[XF], s[CD], r)
    _sf(s[SF], r)
    _jy(s[JY])
    _cj(s[CJ], r)
    _wdv(s[WDV], s[CD], r)
    _fyf(s[FYF])
    _zjt(s[ZJT], r)
    _cxq(s[CXQ], s[CD], r)
    guide83.build_guide(s[SM])
    _home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def store_heads(ws, row, cols, suffix=''):
    for k, c in enumerate(cols[:N_ST], 1):
        head(ws, row, c, f'=店名{k}&"{suffix}"')
    head(ws, row, cols[N_ST], '合计' + suffix)


def md_block(key, k):
    r_ = MDc[key]
    return f"'{MD}'!${md_col(k, 1)}${r_}:${md_col(k, 12)}${r_}"


def md_month(key, k):
    r_ = MDc[key]
    return f"INDEX('{MD}'!${md_col(1, 1)}${r_}:${md_col(N_ST, 12)}${r_},{(k - 1) * 12}+选月)"


def cf_hide_blank(ws, rr, last_col, label_col='A'):
    """a spare 收支类别 line (no category yet) looks like an empty row"""
    ws.conditional_formatting.add(f'{label_col}{rr}:{last_col}{rr}', FormulaRule(formula=[f'${label_col}${rr}=""'], font=Font(color='FFFFFFFF'),
                                                                              fill=fill('FFFFFFFF'), border=Border()))


# ===================================================================================== 利润表 / 月度利润
def _slots(grp):
    return [(k, None) for k in slot_keys(grp)]


PL_LINES = ([('sec', '一、营业收入'), ('car_rev', '新车销售收入'), ('pt_rev', '配套业务收入（精品、装潢、保险、上牌、金融服务、延保…）'),
             ('pt_reb', '保险、金融返佣收入'), ('sh_rev', '售后维修收入'), ('rev', '营业收入合计', 'total'),
             ('sec', '二、营业成本'), ('car_cost', '新车销售成本'), ('rebate', '减：厂家返利'), ('pt_cost', '配套业务成本'),
             ('sh_cost', '售后成本（配件、外协）'), ('pj_diff', '配件盘点差异（盘亏为正）'), ('cost', '营业成本合计', 'total'),
             ('gross', '三、毛利', 'total'), ('gp_car', '　其中：新车毛利（含返利）', 'info'), ('gp_pt', '　　　　配套毛利（含返佣）', 'info'),
             ('gp_sh', '　　　　售后毛利', 'info'), ('sec', '四、销售费用')] + _slots('销售费用') +
            [('demo_dep', '试驾车折旧'), ('inner', '内部维修整备（配件、外协）'), ('exp_s', '销售费用合计', 'total'), ('sec', '五、管理费用')] +
            _slots('管理费用') + [('exp_x', '其他费用类别（超出上面的）'), ('fa_dep', '固定资产折旧'), ('tx_amort', '长期待摊摊销'),
                               ('exp_g', '管理费用合计', 'total'), ('sec', '六、财务费用')] + _slots('财务费用') +
            [('exp_f', '财务费用合计', 'total'), ('sec', '七、税金及附加')] + _slots('税金及附加') +
            [('exp_t', '税金及附加合计', 'total'), ('opex', '期间费用合计', 'total'), ('op', '八、营业利润', 'total'), ('sec', '九、营业外收支')] +
            _slots('收入') + [('inc_x', '其他收入类别（超出上面的）'), ('disp_fa', '固定资产处置损益'), ('disp_demo', '试驾车处置损益'),
                             ('other', '营业外收支合计', 'total'), ('profit', '十、利润', 'total'), ('sec', '参考'),
                             ('units', '新车销量（台）', 'int'), ('sh_cnt', '售后台次', 'int')])


def pl_rows(ws, put_values, label_col='A', r0=5, last_col='K'):
    """write the 利润表 lines; put_values(row, key, kind) writes the numbers; returns {key: row}"""
    rows = {}
    rr = r0
    for item in PL_LINES:
        key, label = item[0], item[1]
        kind = item[2] if len(item) > 2 else 'auto'
        if key == 'sec':
            c = ws.cell(rr, col(label_col), label)
            c.font = F_SECTION
            rr += 1
            continue
        if label is None:
            c = auto(ws, rr, label_col, f"='{MD}'!$B${MDc[key]}&\"\"")
            c.alignment = Alignment(indent=1, vertical='center')
            cf_hide_blank(ws, rr, last_col, label_col)
        elif kind == 'total':
            total(ws, rr, label_col, label)
        elif kind == 'info':
            c = plain(ws, rr, label_col, label)
            c.font = F_NOTE
        else:
            c = auto(ws, rr, label_col, label)
            c.alignment = Alignment(indent=1, vertical='center')
        put_values(rr, key, kind)
        rows[key] = rr
        rr += 1
    return rows


def _lr(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 利润表（三家店分开；本月＝首页月份，本年＝1 月到首页月份）', 'K')
    note(ws, '收入：新车销售收入（销售出库的成交价，试驾车卖掉的不算）、配套业务（精品、装潢、保险、上牌、金融服务…）、保险金融返佣、售后维修（结算单应收合计，内部的不算）。'
             '成本：新车采购成本（含附加成本）－厂家返利（返利登记）、配套成本、售后配件和外协成本、配件盘点差异。费用：资金台帐、运营费用里的费用类别（公共的按分摊权重分），'
             '加上试驾车折旧、内部维修、固定资产折旧、长期待摊摊销。金额都是含税的（内账口径），税费按实际缴纳记在税金及附加。', 'K', height=72)
    widths(ws, {'A': 40, 'B': 2, 'K': 9})
    for c in STC + STY:
        ws.column_dimensions[c].width = 13
    ws.freeze_panes = 'C5'
    ws.merge_cells('C3:F3')
    ws.merge_cells('G3:J3')
    head(ws, 3, 'C', '="本月（"&月份名&"）"')
    head(ws, 3, 'G', '="本年累计（1～"&选月&"月）"')
    head(ws, 4, 'A', '项目')
    store_heads(ws, 4, STC)
    store_heads(ws, 4, STY)
    head(ws, 4, 'K', '本年\n占收入%')
    ws.row_dimensions[4].height = 30

    def put(rr, key, kind):
        p = total if kind == 'total' else auto
        fmt = INT if kind == 'int' else MONEY
        for k in range(1, N_ST + 1):
            p(ws, rr, STC[k - 1], f'={md_month(key, k)}', fmt)
            p(ws, rr, STY[k - 1], f'=SUM({md_block(key, k)})', fmt)
        p(ws, rr, STC[N_ST], f'=SUM(C{rr}:E{rr})', fmt)
        p(ws, rr, STY[N_ST], f'=SUM(G{rr}:I{rr})', fmt)
        if kind == 'info':
            for c_ in STC + STY:
                ws[f'{c_}{rr}'].font = F_NOTE
    rows = pl_rows(ws, put)
    for key, rr in rows.items():
        if key not in ('units', 'sh_cnt'):
            auto(ws, rr, 'K', f'=IF(N($J${rows["rev"]})=0,"",J{rr}/$J${rows["rev"]})', PCT)
    rr = max(rows.values()) + 1
    plain(ws, rr, 'A', '单车综合毛利（新车毛利＋配套毛利）÷销量')
    for c_, u in zip(STC + STY, STC + STY):
        auto(ws, rr, c_, f'=IF(N({u}{rows["units"]})=0,"",({u}{rows["gp_car"]}+{u}{rows["gp_pt"]})/{u}{rows["units"]})', MONEY)
    rows['unit_gp'] = rr
    pr = rows['profit']
    cf_bad(ws, f'C{pr}:J{pr}', f'N(C{pr})<0')
    ROWS['lr'] = rows


def _mr(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 月度利润（首页选的门店，合计＝三家店；按月）', 'O')
    note(ws, '跟利润表同样的项目，按月排开，看首页选的门店（选「合计」看三家店加起来）。首页月份以后的月份不显示。', 'O', height=30)
    widths(ws, {'A': 40, 'B': 2, 'O': 14})
    ws.freeze_panes = 'C5'
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年"')
    c.font = F_SECTION
    head(ws, 4, 'A', '项目')
    months_head(ws, 4, 'C')
    head(ws, 4, 'O', '本年累计')
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 11.5

    def put(rr, key, kind):
        p = total if kind == 'total' else auto
        fmt = INT if kind == 'int' else MONEY
        r_ = MDc[key]
        for m in range(1, 13):
            cl = CL(2 + m)
            allst = '+'.join(f"'{MD}'!{md_col(k, m)}{r_}" for k in range(1, N_ST + 1))
            one = f"INDEX('{MD}'!${md_col(1, m)}${r_}:${md_col(N_ST, 12)}${r_},(选店序-1)*12+1)"
            p(ws, rr, cl, f'=IF({m}>选月,"",IF(选店序=0,{allst},{one}))', fmt)
        p(ws, rr, 'O', f'=SUM(C{rr}:N{rr})', fmt)
        if kind == 'info':
            for m in range(1, 14):
                ws[f'{CL(2 + m)}{rr}'].font = F_NOTE
    ROWS['mr'] = pl_rows(ws, put, last_col='O')


# ===================================================================================== 资金余额表
ZY0 = 6


def _zy(ws, r):
    zj = r.zj
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 资金余额表（每个账户的余额按店分开；本月资金流向）', 'M')
    note(ws, '每个账户月末的钱属于哪家店（几家店共用一个账户时，按每笔流水的门店分开；公共的按分摊权重分）。本月收入、支出不含内部转账。'
             '个人代付账户的余额为负＝公司欠他（资产负债表算其他应付款）。下面是本月资金流向（按收支类别的类型，每家店）。账户名称重复的，流水只算在第一个。', 'M', height=48)
    widths(ws, {'A': 14, 'B': 9, 'C': 13, 'D': 13, 'E': 13, 'F': 14, 'G': 14, 'H': 13, 'I': 13, 'J': 12, 'K': 12, 'L': 14, 'M': 26})
    ws.freeze_panes = 'B6'
    heads(ws, 5, 'A', ['账户', '类型'])
    store_heads(ws, 5, ['C', 'D', 'E', 'F'], '月末')
    heads(ws, 5, 'G', ['合计月初', '本月收入', '本月支出', '本月转入', '本月转出', '年初合计', '备注'])
    hid = {('A', 1): 'O', ('A', 2): 'P', ('A', 3): 'Q', ('B', 1): 'R', ('B', 2): 'S', ('B', 3): 'T'}   # 年初 / 月初 per store
    for c_, t in (('O', '店1年初'), ('P', '店2年初'), ('Q', '店3年初'), ('R', '店1月初'), ('S', '店2月初'), ('T', '店3月初'), ('U', '第一个')):
        head(ws, 5, c_, t, helper=True)
    n_acc = ACC1 - ACC0 + 1
    last = ZY0 + n_acc - 1
    for i in range(n_acc):
        rr = ZY0 + i
        a = f'$A{rr}'
        jc = lambda key: r.at(JC, f'${ACCc[key]}${ACC0 + i}')
        auto(ws, rr, 'A', f'={jc("name")}&""')
        auto(ws, rr, 'B', f'={jc("type")}&""')
        helper(ws, rr, 'U', f'=IF({a}="",0,IF(COUNTIF($A$5:A{rr - 1},{a})=0,1,0))', INT)
        fo = f'$U{rr}'

        def bal(k, crit):
            return (f'N({jc("o" + str(k))})+{fo}*(SUMIFS({zj("a" + str(k))},{zj("acct")},{a},{zj("ym")},{crit})'
                    f'-SUMIFS({zj("a" + str(k))},{zj("peer")},{a},{zj("type")},"内部转账",{zj("pst")},0,{zj("ym")},{crit})'
                    f'-SUMIFS({zj("net")},{zj("peer")},{a},{zj("type")},"内部转账",{zj("pst")},{k},{zj("ym")},{crit}))')
        for k in range(1, N_ST + 1):
            auto(ws, rr, STC[k - 1], '=' + bal(k, 'c_le'), MONEY)
            helper(ws, rr, hid[('A', k)], '=' + bal(k, 'c_lty'), MONEY)
            helper(ws, rr, hid[('B', k)], '=' + bal(k, 'c_ltm'), MONEY)
        auto(ws, rr, 'F', f'=SUM(C{rr}:E{rr})', MONEY)
        auto(ws, rr, 'G', f'=SUM(R{rr}:T{rr})', MONEY)
        mc = f'{zj("ym")},本月'
        auto(ws, rr, 'H', f'={fo}*SUMIFS({zj("inc")},{zj("acct")},{a},{zj("type")},"<>内部转账",{mc})', MONEY)
        auto(ws, rr, 'I', f'={fo}*SUMIFS({zj("out")},{zj("acct")},{a},{zj("type")},"<>内部转账",{mc})', MONEY)
        auto(ws, rr, 'J', f'={fo}*(SUMIFS({zj("inc")},{zj("acct")},{a},{zj("type")},"内部转账",{mc})+SUMIFS({zj("out")},{zj("peer")},{a},{zj("type")},"内部转账",{mc}))', MONEY)
        auto(ws, rr, 'K', f'={fo}*(SUMIFS({zj("out")},{zj("acct")},{a},{zj("type")},"内部转账",{mc})+SUMIFS({zj("inc")},{zj("peer")},{a},{zj("type")},"内部转账",{mc}))', MONEY)
        auto(ws, rr, 'L', f'=SUM(O{rr}:Q{rr})', MONEY)
        auto(ws, rr, 'M', f'=IF({a}="","",IF({fo}=0,"名称重复了（流水只算在第一个）",IF($B{rr}="个人代付",IF($F{rr}<0,"公司欠他（其他应付款）",IF($F{rr}>0,"他欠公司（其他应收款）","")),'
                          f'IF(AND($F{rr}<0,$B{rr}<>""),"余额为负，请检查",""))))')
    cf_bad(ws, f'F{ZY0}:F{last}', f'AND($B{ZY0}<>"个人代付",$F{ZY0}<-0.005)')
    cf_bad(ws, f'M{ZY0}:M{last}', f'OR(LEFT($M{ZY0},2)="名称",LEFT($M{ZY0},2)="余额")')
    t = last + 1
    total(ws, t, 'A', '合计'); total(ws, t, 'B'); total(ws, t, 'M')
    for c_ in 'CDEFGHIJKLOPQRST':
        total(ws, t, c_, f'=SUM({c_}{ZY0}:{c_}{last})', MONEY)
    plain(ws, t + 1, 'A', '其中：货币资金'); plain(ws, t + 2, 'A', '　　　个人代付')
    for c_ in 'CDEFGLOPQRST':
        auto(ws, t + 1, c_, f'=SUMIFS({c_}{ZY0}:{c_}{last},$B${ZY0}:$B${last},"<>个人代付")', MONEY)
        auto(ws, t + 2, c_, f'=SUMIFS({c_}{ZY0}:{c_}{last},$B${ZY0}:$B${last},"个人代付")', MONEY)
    cf_bad(ws, f'C{t + 1}:F{t + 1}', f'C{t + 1}<-0.005')
    plain(ws, t + 3, 'A', '几家店共用的账户，每家店的那一栏是负数＝这家店用了别家店的钱（合计不是负数就没关系；要在店和店之间结算，记内部转账并填对方门店）')
    ws[f'A{t + 3}'].font = F_NOTE
    ws.merge_cells(f'A{t + 3}:M{t + 3}')
    for c_ in 'OPQRSTU':
        ws.column_dimensions[c_].hidden = True
    rg = lambda c_: f"'{ZY}'!${c_}${ZY0}:${c_}${last}"
    nm('zy_type', rg('B'))
    nm('zy_name', rg('A'))
    nm('zy_first', rg('U'))
    for k in range(1, N_ST + 1):
        nm(f'zy_bal{k}M', rg(STC[k - 1]))
        nm(f'zy_bal{k}A', rg(hid[('A', k)]))
        nm(f'zy_bal{k}B', rg(hid[('B', k)]))
    ROWS['zy_total'] = t
    # 资金流向（本月，按类型，每家店）
    r0 = t + 5
    section(ws, r0, '本月资金流向（收入为正、支出为负；按收支类别的类型）')
    heads(ws, r0 + 1, 'A', ['类型', ''])
    store_heads(ws, r0 + 1, ['C', 'D', 'E', 'F'])
    types = [x for x in LB_TYPES if x != '内部转账'] + ['待查']
    rr = r0 + 2
    ROWS['zy_flow0'] = rr
    for ty in types:
        plain(ws, rr, 'A', ty)
        for k in range(1, N_ST + 1):
            auto(ws, rr, STC[k - 1], f'=SUMIFS({zj("a" + str(k))},{zj("type")},"{ty}",{zj("ym")},本月)', MONEY)
        auto(ws, rr, 'F', f'=SUM(C{rr}:E{rr})', MONEY)
        rr += 1
    plain(ws, rr, 'A', '店间结算、对方账户不对的转账')
    for k in range(1, N_ST + 1):
        auto(ws, rr, STC[k - 1], '=' + interstore(r, k, '本月'), MONEY)
    auto(ws, rr, 'F', f'=SUM(C{rr}:E{rr})', MONEY)
    rr += 1
    total(ws, rr, 'A', '本月资金净增减'); total(ws, rr, 'B')
    for c_ in 'CDEF':
        total(ws, rr, c_, f'=SUM({c_}{r0 + 2}:{c_}{rr - 1})', MONEY)
    plain(ws, rr + 1, 'A', '核对：月末－月初（应等于上面）')
    for k, c_ in enumerate('CDE', 1):
        auto(ws, rr + 1, c_, f'=ROUND({c_}{t}-{"RST"[k - 1]}{t}-{c_}{rr},2)', MONEY)
    auto(ws, rr + 1, 'F', f'=ROUND(F{t}-G{t}-F{rr},2)', MONEY)
    cf_bad(ws, f'C{rr + 1}:F{rr + 1}', f'ABS(C{rr + 1})>=0.01')
    ROWS['zy_flow_check'] = rr + 1


def interstore(r, k, crit, crit2=None):
    """内部转账 money that moved between stores (店间结算) or left for an account that is not in the list, store k, ym = crit"""
    zj = r.zj
    y = f'{zj("ym")},{crit}' + (f',{zj("ym")},{crit2}' if crit2 else '')
    return (f'SUMIFS({zj("a" + str(k))},{zj("type")},"内部转账",{y})'
            f'-SUMIFS({zj("a" + str(k))},{zj("type")},"内部转账",{zj("pst")},0,{zj("peer_ok")},1,{y})'
            f'-SUMIFS({zj("net")},{zj("type")},"内部转账",{zj("pst")},{k},{zj("peer_ok")},1,{y})')


# ===================================================================================== 资产负债表
def _bs(ws, r):
    zj = r.zj
    a, w, vd = ADc.nm, WDc.nm, VDc.nm
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 资产负债表（三家店分开；期末＝首页月份的月末，年初＝上年末，开账那年＝开账时）', 'J')
    note(ws, '全部按录入本自动算。货币资金＝每个账户属于这家店的钱（个人代付账户除外）；应收应付按每个往来单位分正负（客户、金融机构、保险公司：正＝应收、负＝预收；'
             '厂家、供应商、服务方：负＝应付、正＝预付）；返利返佣未收、押金保证金在其他应收款；库存融资、承兑、借款在短期借款；整车库存＝月末还没卖、没转试驾车的车；'
             '试驾车在固定资产；未分配利润＝开账倒算＋以前年度利润＋本年利润－分红。右边是计算明细，最下面核对应为 0。', 'J', height=72)
    widths(ws, {'A': 34, 'B': 2, 'L': 38})
    for c_ in STC + STY + ['M', 'N', 'O', 'P', 'Q', 'R']:
        ws.column_dimensions[c_].width = 13.5
    ws.freeze_panes = 'C5'
    ws.merge_cells('C3:F3'); ws.merge_cells('G3:J3')
    head(ws, 3, 'C', '="期末（"&TEXT(月末,"yyyy-mm-dd")&"）"')
    head(ws, 3, 'G', '="年初（"&选年&"年初）"')
    head(ws, 4, 'A', '项目')
    store_heads(ws, 4, STC)
    store_heads(ws, 4, STY)
    HC = {('M', 1): 'M', ('M', 2): 'N', ('M', 3): 'O', ('A', 1): 'P', ('A', 2): 'Q', ('A', 3): 'R'}
    head(ws, 4, 'L', '计算明细')
    for (d, k), c_ in HC.items():
        head(ws, 4, c_, f'=店名{k}&"{"期末" if d == "M" else "年初"}"')
    H = {}
    hr = [5]
    qc = lambda item, k: r.at(QC, f'${"CDE"[k - 1]}${QC0 + [x[0] for x in QC_ITEMS].index(item)}')

    def hv(key, label, fn):
        rr = hr[0]
        plain(ws, rr, 'L', label)
        for (d, k), c_ in HC.items():
            auto(ws, rr, c_, '=' + fn(k, d), MONEY)
        H[key] = rr
        hr[0] += 1

    X = lambda d: 'c_le' if d == 'M' else 'c_lty'
    zs = lambda k, typ, d: f'SUMIFS({zj("a" + str(k))},{zj("type")},"{typ}",{zj("ym")},{X(d)})'
    hv('cash', '货币资金（非个人代付账户）', lambda k, d: f'SUMIFS(zy_bal{k}{d},zy_type,"<>个人代付")')
    hv('df_pos', '个人代付账户：他欠公司', lambda k, d: f'SUMIFS(zy_bal{k}{d},zy_type,"个人代付",zy_bal{k}{d},">0")')
    hv('df_neg', '个人代付账户：公司欠他', lambda k, d: f'-SUMIFS(zy_bal{k}{d},zy_type,"个人代付",zy_bal{k}{d},"<0")')
    for cls, (pos_lab, neg_lab) in ((1, ('应收账款（客户、金融、保险）', '预收账款（定金等）')), (2, ('预付账款（厂家、供应商）', '应付账款（厂家、供应商）')),
                                    (3, ('员工欠的（借支）', '应付职工薪酬（欠员工）')), (4, ('个人、其他单位欠的', '欠个人、其他单位的'))):
        hv(f'h{cls}_pos', pos_lab, lambda k, d, cls=cls: f'SUMIFS({w(f"h{k}{d}")},{w("cls")},{cls},{w(f"h{k}{d}")},">0")')
        hv(f'h{cls}_neg', neg_lab, lambda k, d, cls=cls: f'-SUMIFS({w(f"h{k}{d}")},{w("cls")},{cls},{w(f"h{k}{d}")},"<0")')
    for t, lab in (('r', '返利返佣'), ('o', '其他往来（押金、保证金、借支）'), ('l', '融资借款')):
        hv(f'{t}_pos', f'{lab}（按单位，正数）', lambda k, d, t=t: f'SUMIF({w(f"{t}{k}{d}")},">0")')
        hv(f'{t}_neg', f'{lab}（按单位，负数取正）', lambda k, d, t=t: f'-SUMIF({w(f"{t}{k}{d}")},"<0")')
    hv('inv_car', '整车库存（还没卖、没转试驾车的）', lambda k, d: f'SUMPRODUCT(({vd("st")}={k})*{vd("stock" + d)},{vd("cost")})')
    hv('inv_pj', '配件精品库存（配件底稿）', lambda k, d: (f"'{KD}'!$P${kd_row(k, 0)}" if d == 'A' else f"INDEX('{KD}'!$P${kd_row(k, 0)}:$P${kd_row(k, 12)},选月+1)"))
    held = lambda d: a('held' + d)
    cum = lambda d: a('cum' + d)
    hv('fa_cost', '固定资产原值（不含试驾车）', lambda k, d: f'SUMPRODUCT(({a("kind")}=1)*{held(d)}*{a("p" + str(k))}*{a("cost")})')
    hv('fa_acc', '累计折旧（不含试驾车）', lambda k, d: f'SUMPRODUCT(({a("kind")}=1)*{held(d)}*{a("p" + str(k))}*{cum(d)})')
    hv('demo_cost', '试驾车原值', lambda k, d: f'SUMPRODUCT(({vd("st")}={k})*{vd("demo" + d)},{vd("cost")})')
    hv('demo_acc', '试驾车累计折旧', lambda k, d: f'SUMPRODUCT(({vd("st")}={k})*{vd("demo" + d)},{vd("acc" + d)})')
    hv('tx_net', '长期待摊费用（未摊完的）', lambda k, d: f'SUMPRODUCT(({a("kind")}=2)*{held(d)}*{a("p" + str(k))}*({a("cost")}-{cum(d)}))')
    hv('clear', '开账后的资产：原值－已付（正＝应付，负＝预付）', lambda k, d: f'SUMPRODUCT({a("p" + str(k))}*{a("new" + d)})+{zs(k, "资产购置", d)}')
    hv('disp', '资产处置款没收完的（负＝多收了）', lambda k, d: f'SUMPRODUCT({a("p" + str(k))}*{a("disp" + d)})-{zs(k, "资产处置", d)}')
    hv('cap', '实收资本（期初＋股东投入）', lambda k, d: f'N({qc("实收资本", k)})+{zs(k, "股东投入", d)}')
    hv('div', '分红／股东取款（累计）', lambda k, d: f'-{zs(k, "分红", d)}')
    hv('ic', '内部往来（正＝其他店欠本店）', lambda k, d: (f'-SUMIFS({zj("a" + str(k))},{zj("type")},"内部转账",{zj("pst")},">0",{zj("peer_ok")},1,{zj("ym")},{X(d)})'
                                                  f'+SUMIFS({zj("net")},{zj("type")},"内部转账",{zj("pst")},{k},{zj("peer_ok")},1,{zj("ym")},{X(d)})'))
    hv('dc_cash', '待查：资金台帐类别没选或不对', lambda k, d: f'-{zs(k, "待查", d)}')
    hv('dc_tr', '待查：内部转账对方账户没填或不对', lambda k, d: f'-SUMIFS({zj("a" + str(k))},{zj("type")},"内部转账",{zj("peer_ok")},0,{zj("ym")},{X(d)})')
    hv('dc_party', '待查：往来单位没选或不在表里', lambda k, d: f'u_h{k}{d}+u_r{k}{d}+u_o{k}{d}-u_l{k}{d}')
    hv('dc', '待查合计（正＝其他应收，负＝其他应付）', lambda k, d: '+'.join(f'{HC[(d, k)]}{H[x]}' for x in ('dc_cash', 'dc_tr', 'dc_party')))
    for item, key in (('其他应收款', 'qc_or'), ('应付职工薪酬', 'qc_wage'), ('应交税费', 'qc_tax'), ('其他应付款', 'qc_op')):
        hv(key, f'期初余额：{item}', lambda k, d, item=item: f'N({qc(item, k)})')
    re_open = lambda k: r.at(QC, f'${"JKL"[k - 1]}${QC_RE}')
    hv('re_open', '未分配利润：开账倒算', lambda k, d: f'N({re_open(k)})')
    hv('re_prev', '　　以前年度利润（开账到上年末）', lambda k, d: f"'{MD}'!{md_col(k, 'pre')}{MDc['profit']}")
    hv('re_year', '　　本年利润（1～首页月份）', lambda k, d: (f'SUM({md_block("profit", k)})' if d == 'M' else '0'))
    hv('re', '未分配利润', lambda k, d: f'{HC[(d, k)]}{H["re_open"]}+{HC[(d, k)]}{H["re_prev"]}+{HC[(d, k)]}{H["re_year"]}-{HC[(d, k)]}{H["div"]}')
    hx = lambda key, k, d: f'{HC[(d, k)]}{H[key]}'
    L = [('sec', '资产'),
         ('cash', '货币资金', lambda k, d: hx('cash', k, d)),
         ('ar', '应收账款', lambda k, d: hx('h1_pos', k, d)),
         ('pre', '预付账款', lambda k, d: hx('h2_pos', k, d)),
         ('or', '其他应收款', lambda k, d: '+'.join(hx(x, k, d) for x in ('h3_pos', 'h4_pos', 'r_pos', 'o_pos', 'l_neg', 'df_pos', 'qc_or'))
                                         + f'+MAX(0,{hx("disp", k, d)})+MAX(0,{hx("dc", k, d)})'),
         ('or_reb', '　其中：返利返佣未收', lambda k, d: hx('r_pos', k, d), 'info'),
         ('or_dc', '　　　　待查（请处理）', lambda k, d: f'MAX(0,{hx("dc", k, d)})', 'info'),
         ('ic_a', '内部往来（其他店欠本店）', lambda k, d: f'MAX(0,{hx("ic", k, d)})', 'ic'),
         ('inv_car', '存货：整车', lambda k, d: hx('inv_car', k, d)),
         ('inv_pj', '存货：配件精品', lambda k, d: hx('inv_pj', k, d)),
         ('ca', '流动资产合计', ['cash', 'ar', 'pre', 'or', 'ic_a', 'inv_car', 'inv_pj'], 'total'),
         ('fa_cost', '固定资产原值（含试驾车）', lambda k, d: f'{hx("fa_cost", k, d)}+{hx("demo_cost", k, d)}'),
         ('fa_acc', '减：累计折旧', lambda k, d: f'{hx("fa_acc", k, d)}+{hx("demo_acc", k, d)}'),
         ('fa_net', '固定资产净值', ['fa_cost', '-fa_acc'], 'total2'),
         ('demo_net', '　其中：试驾车净值', lambda k, d: f'{hx("demo_cost", k, d)}-{hx("demo_acc", k, d)}', 'info'),
         ('tx', '长期待摊费用', lambda k, d: hx('tx_net', k, d)),
         ('fa_pre', '预付设备款', lambda k, d: f'MAX(0,-{hx("clear", k, d)})'),
         ('nca', '非流动资产合计', ['fa_net', 'tx', 'fa_pre'], 'total'),
         ('assets', '资产总计', ['ca', 'nca'], 'total'),
         ('sec', '负债和所有者权益'),
         ('loan', '短期借款（库存融资、承兑、借款）', lambda k, d: hx('l_pos', k, d)),
         ('ap', '应付账款', lambda k, d: hx('h2_neg', k, d)),
         ('adv', '预收账款', lambda k, d: hx('h1_neg', k, d)),
         ('wage', '应付职工薪酬', lambda k, d: f'{hx("h3_neg", k, d)}+{hx("qc_wage", k, d)}'),
         ('tax', '应交税费', lambda k, d: hx('qc_tax', k, d)),
         ('op', '其他应付款', lambda k, d: '+'.join(hx(x, k, d) for x in ('h4_neg', 'r_neg', 'o_neg', 'df_neg', 'qc_op'))
                                         + f'+MAX(0,-{hx("disp", k, d)})+MAX(0,-{hx("dc", k, d)})'),
         ('op_dc', '　其中：待查（请处理）', lambda k, d: f'MAX(0,-{hx("dc", k, d)})', 'info'),
         ('fa_ap', '应付设备款', lambda k, d: f'MAX(0,{hx("clear", k, d)})'),
         ('ic_l', '内部往来（本店欠其他店）', lambda k, d: f'MAX(0,-{hx("ic", k, d)})', 'ic'),
         ('liab', '负债合计', ['loan', 'ap', 'adv', 'wage', 'tax', 'op', 'fa_ap', 'ic_l'], 'total'),
         ('cap', '实收资本', lambda k, d: hx('cap', k, d)),
         ('re', '未分配利润', lambda k, d: hx('re', k, d)),
         ('eq', '所有者权益合计', ['cap', 're'], 'total'),
         ('le', '负债和所有者权益总计', ['liab', 'eq'], 'total')]
    rows = {}
    rr = 5
    for item in L:
        if item[0] == 'sec':
            ws.cell(rr, 1, item[1]).font = F_SECTION
        else:
            rows[item[0]] = rr
        rr += 1
    for item in L:
        key = item[0]
        if key == 'sec':
            continue
        rr = rows[key]
        label, spec = item[1], item[2]
        kind = item[3] if len(item) > 3 else 'auto'
        put = total if kind in ('total', 'total2') else auto
        if kind == 'info':
            c = plain(ws, rr, 'A', label)
            c.font = F_NOTE
        else:
            put(ws, rr, 'A', label)
        for d, cols in (('M', STC), ('A', STY)):
            for k in range(1, N_ST + 1):
                if callable(spec):
                    f = '=' + spec(k, d)
                else:
                    f = '=' + '+'.join((f'-{cols[k - 1]}{rows[x[1:]]}' if x.startswith('-') else f'{cols[k - 1]}{rows[x]}') for x in spec).replace('+-', '-')
                put(ws, rr, cols[k - 1], f, MONEY)
            if kind == 'ic':
                net = '+'.join(f'{HC[(d, k)]}{H["ic"]}' for k in range(1, N_ST + 1))
                f = f'=MAX(0,{net})' if key == 'ic_a' else f'=MAX(0,-({net}))'
            elif callable(spec):
                f = f'=SUM({cols[0]}{rr}:{cols[N_ST - 1]}{rr})'
            else:
                f = '=' + '+'.join((f'-{cols[N_ST]}{rows[x[1:]]}' if x.startswith('-') else f'{cols[N_ST]}{rows[x]}') for x in spec).replace('+-', '-')
            put(ws, rr, cols[N_ST], f, MONEY)
            if kind == 'info':
                for c_ in cols:
                    ws[f'{c_}{rr}'].font = F_NOTE
    ck = max(rows.values()) + 1
    plain(ws, ck, 'A', '核对：资产总计－负债和所有者权益总计（应为 0）')
    for cols in (STC, STY):
        for c_ in cols:
            auto(ws, ck, c_, f'=ROUND({c_}{rows["assets"]}-{c_}{rows["le"]},2)', MONEY)
    cf_bad(ws, f'C{ck}:J{ck}', f'ABS(C{ck})>=0.01')
    ROWS.update({'bs': rows, 'bs_check': ck, 'bs_h': H})


# ===================================================================================== 现金流量表
def _cf(ws, r):
    zj = r.zj
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 现金流量表（直接法；三家店分开；本月、本年）', 'J')
    note(ws, '全部来自资金台帐：每一笔按收支类别的「现金流量项目」（空着按类型）归类；内部转账不算（店和店之间结算的单独一行，合计为 0）。'
             '资金余额是全部账户（含个人代付账户）的；最下面减掉个人代付账户就是资产负债表的货币资金。', 'J', height=48)
    widths(ws, {'A': 40, 'B': 2})
    for c_ in STC + STY:
        ws.column_dimensions[c_].width = 13.5
    ws.freeze_panes = 'C5'
    ws.merge_cells('C3:F3'); ws.merge_cells('G3:J3')
    head(ws, 3, 'C', '="本月（"&月份名&"）"')
    head(ws, 3, 'G', '="本年累计（1～"&选月&"月）"')
    head(ws, 4, 'A', '项目')
    store_heads(ws, 4, STC)
    store_heads(ws, 4, STY)
    rows = {}
    rr = 5
    win = {'C': ('本月', None), 'G': ('c_gey', 'c_le')}

    def put_line(rr, fn, put=auto):
        for base, cols in (('C', STC), ('G', STY)):
            for k in range(1, N_ST + 1):
                put(ws, rr, cols[k - 1], '=' + fn(k, *win[base]), MONEY)
            put(ws, rr, cols[N_ST], f'=SUM({cols[0]}{rr}:{cols[N_ST - 1]}{rr})', MONEY)

    def item_fn(i):
        return lambda k, c1, c2: (f'SUMIFS({zj("a" + str(k))},{zj("cf")},{i},{zj("ym")},{c1}' + (f',{zj("ym")},{c2}' if c2 else '') + ')')
    groups = [('经营', '一、经营活动产生的现金流量', '经营活动产生的现金流量净额'), ('投资', '二、投资活动产生的现金流量', '投资活动产生的现金流量净额'),
              ('筹资', '三、筹资活动产生的现金流量', '筹资活动产生的现金流量净额')]
    nets = []
    for g, sec, net_lab in groups:
        ws.cell(rr, 1, sec).font = F_SECTION
        rr += 1
        first = rr
        for i, (act, item) in enumerate(CF_ITEMS, 1):
            if act != g:
                continue
            c = auto(ws, rr, 'A', item)
            c.alignment = Alignment(indent=1, vertical='center')
            put_line(rr, item_fn(i))
            rows[f'cf{i}'] = rr
            rr += 1
        total(ws, rr, 'A', net_lab)
        for c_ in STC + STY:
            total(ws, rr, c_, f'=SUM({c_}{first}:{c_}{rr - 1})', MONEY)
        rows[f'net_{g}'] = rr
        nets.append(rr)
        rr += 1
    plain(ws, rr, 'A', '四、店和店之间的资金调拨（合计为 0），对方账户不对的转账')
    put_line(rr, lambda k, c1, c2: interstore(r, k, c1, c2))
    rows['inter'] = rr
    rr += 1
    total(ws, rr, 'A', '五、资金净增加额')
    for c_ in STC + STY:
        total(ws, rr, c_, '=' + '+'.join(f'{c_}{x}' for x in nets + [rows['inter']]), MONEY)
    rows['net'] = rr
    rr += 1
    plain(ws, rr, 'A', '加：期初资金余额（全部账户）')
    for k in range(1, N_ST + 1):
        auto(ws, rr, STC[k - 1], f'=SUM(zy_bal{k}B)', MONEY)
        auto(ws, rr, STY[k - 1], f'=SUM(zy_bal{k}A)', MONEY)
    for cols in (STC, STY):
        auto(ws, rr, cols[N_ST], f'=SUM({cols[0]}{rr}:{cols[N_ST - 1]}{rr})', MONEY)
    rows['open'] = rr
    rr += 1
    total(ws, rr, 'A', '六、期末资金余额（全部账户）')
    for c_ in STC + STY:
        total(ws, rr, c_, f'={c_}{rows["net"]}+{c_}{rows["open"]}', MONEY)
    rows['end'] = rr
    rr += 1
    plain(ws, rr, 'A', '核对：期末－资金余额表月末（应为 0）')
    for k in range(1, N_ST + 1):
        for cols in (STC, STY):
            auto(ws, rr, cols[k - 1], f'=ROUND({cols[k - 1]}{rows["end"]}-SUM(zy_bal{k}M),2)', MONEY)
    for cols in (STC, STY):
        auto(ws, rr, cols[N_ST], f'=ROUND({cols[N_ST]}{rows["end"]}-SUM({cols[0]}{rows["end"]}:{cols[N_ST - 1]}{rows["end"]}),2)'
             f'+SUM({cols[0]}{rr}:{cols[N_ST - 1]}{rr})', MONEY)
    cf_bad(ws, f'C{rr}:J{rr}', f'ABS(C{rr})>=0.01')
    rows['check'] = rr
    rr += 1
    plain(ws, rr, 'A', '其中：个人代付账户（不是公司的钱）')
    for k in range(1, N_ST + 1):
        for cols in (STC, STY):
            auto(ws, rr, cols[k - 1], f'=SUMIFS(zy_bal{k}M,zy_type,"个人代付")', MONEY)
    for cols in (STC, STY):
        auto(ws, rr, cols[N_ST], f'=SUM({cols[0]}{rr}:{cols[N_ST - 1]}{rr})', MONEY)
    rows['df'] = rr
    rr += 1
    plain(ws, rr, 'A', '资产负债表货币资金（期末）')
    for c_ in STC + STY:
        auto(ws, rr, c_, f'={c_}{rows["end"]}-{c_}{rows["df"]}', MONEY)
    rows['bs_cash'] = rr
    ROWS['cf'] = rows


# ===================================================================================== 单车核算
def _dc(ws, r):
    vh, xs, vd = r.vh, r.xs, VDc.nm
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 单车核算（每台卖出去的新车：毛利、返利、配套、净利、保本售价、未收款）', 'V')
    note(ws, '首页选的门店、年份；起始月、截止月不填＝首页月份那个月。前端毛利＝成交价－采购成本（含附加成本）；单车返利＝返利登记里填了这台车车架号的；配套毛利＝这台车的配套收入＋返佣－成本；'
             '综合毛利＝前端＋返利＋配套；分摊费用＝本年（1～首页月份）销售部费用＋公共费用×销售部比例，除以本年销量（每家店分开算）；单车净利＝综合毛利－分摊费用；'
             '保本售价＝成交价－单车净利（卖到这个价不赚不赔）。应收合计＝成交价＋配套收入，已收＝资金台帐填了这台车车架号的收客户款（含按揭放款）。试驾车卖掉的不在这里（算资产处置）。', 'V', height=72)
    widths(ws, {'A': 5, 'B': 11, 'C': 9, 'D': 10, 'E': 12, 'F': 19, 'G': 10, 'H': 9, 'I': 7, 'J': 12, 'K': 12, 'L': 11, 'M': 10, 'N': 10, 'O': 11,
                'P': 10, 'Q': 11, 'R': 12, 'S': 12, 'T': 12, 'U': 11, 'V': 11})
    plain(ws, 3, 'A', '起始月'); inp(ws, 3, 'C', None, INT)
    plain(ws, 3, 'D', '截止月'); inp(ws, 3, 'E', None, INT)
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'C3'); dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'E3')
    for i, (n_, f) in enumerate((('dc_from', '=选年*100+IF(ISNUMBER(C3),MAX(1,MIN(12,INT(C3))),选月)'),
                                 ('dc_to', '=选年*100+IF(ISNUMBER(E3),MAX(1,MIN(选月,INT(E3))),选月)'))):
        helper(ws, 1 + i, 'Z', f)
        nm(n_, f"'{DCH}'!$Z${1 + i}")
    # 每家店的单车分摊费用（本年）
    for k in range(1, N_ST + 1):
        exp = f'SUM({md_block("dept_s", k)})+SUM({md_block("dept_p", k)})*销售比例'
        helper(ws, 3 + k, 'Z', f'=IF(SUM({md_block("units", k)})=0,0,({exp})/SUM({md_block("units", k)}))', MONEY)
        nm(f'dc_rate{k}', f"'{DCH}'!$Z${3 + k}")
    ws.column_dimensions['Z'].hidden = True
    c = ws.cell(4, 1, '="门店："&选店&"　　期间："&选年&"年"&MOD(dc_from,100)&"～"&MOD(dc_to,100)&"月　　共 "&MAX(' + vd('dc_cnt') + ')&" 台"')
    c.font = F_SECTION
    hdr = ['序号', '销售日期', '门店', '品牌', '车型', '车架号', '客户', '销售顾问', '库龄\n(天)', '成交价', '采购成本', '前端毛利', '单车返利', '配套毛利',
           '综合毛利', '分摊费用', '单车净利', '保本售价', '应收合计', '已收', '未收', '融资未还']
    heads(ws, 6, 'A', hdr, height=36)
    ws.freeze_panes = 'G8'
    S0 = 8
    total(ws, 7, 'A', ''); total(ws, 7, 'B', '合计'); total(ws, 7, 'C')
    for c_ in 'DEFGHI':
        total(ws, 7, c_)
    for c_ in 'JKLMNOPQSTUV':
        total(ws, 7, c_, f'=SUM({c_}{S0}:{c_}{S0 + N_DC - 1})', MONEY)
    total(ws, 7, 'R', '')
    for i in range(1, N_DC + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'X', f'=IFERROR(MATCH({i},{vd("dc_cnt")},0),"")', INT)
        p_ = f'$X{rr}'
        g = lambda k: f'INDEX({vh(k)},{p_})'
        srow = f'INDEX({vh("srow")},{p_})'
        x = lambda k: f'INDEX({xs(k)},{srow})'
        e = lambda body, fmt=None, c_=None: plain(ws, rr, c_, f'=IF({p_}="","",{body})', fmt)
        e(str(i), None, 'A')
        e(g('sale_date'), DATE, 'B')
        e(g('store') + '&""', None, 'C')
        e(g('brand') + '&""', None, 'D')
        e(g('model') + '&""', None, 'E')
        e(g('vin') + '&""', None, 'F')
        e(f'IF({x("cust")}&""<>"",{x("cust")}&"",{x("payer_u")}&"")', None, 'G')
        e(x('staff') + '&""', None, 'H')
        e(f'{g("sale_date")}-{g("date")}', INT, 'I')
        e(g('sprice'), MONEY, 'J')
        e(g('cost'), MONEY, 'K')
        e(f'J{rr}-K{rr}', MONEY, 'L')
        e(g('fl_amt'), MONEY, 'M')
        e(f'{g("pt_rev")}+{g("pt_reb")}-{g("pt_cost")}', MONEY, 'N')
        e(f'L{rr}+M{rr}+N{rr}', MONEY, 'O')
        e(f'CHOOSE(MAX(1,{g("st_i")}),dc_rate1,dc_rate2,dc_rate3)', MONEY, 'P')
        e(f'O{rr}-P{rr}', MONEY, 'Q')
        e(f'J{rr}-Q{rr}', MONEY, 'R')
        e(f'J{rr}+{g("pt_rev")}', MONEY, 'S')
        e(g('recv'), MONEY, 'T')
        e(f'S{rr}-T{rr}', MONEY, 'U')
        e(g('fin_left'), MONEY, 'V')
    cf_bad(ws, f'Q{S0}:Q{S0 + N_DC - 1}', f'AND(Q{S0}<>"",N(Q{S0})<0)')
    cf_remind(ws, f'U{S0}:U{S0 + N_DC - 1}', f'N(U{S0})>0.005')
    ws.column_dimensions['X'].hidden = True
    ROWS['dc_first'] = S0


# ===================================================================================== 整车库存
def _kc(ws, r):
    vh, vd = r.vh, VDc.nm
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 整车库存（首页月份月末还没卖的车；库龄、融资、预警）', 'O')
    note(ws, '在库＝入库了、首页月份月末还没卖、也没转试驾车的车（首页选的门店）。库龄＝月末－入库日期；超过基础资料的提醒天数橙色、预警天数红色。'
             '融资未还＝融资金额－资金台帐填了这台车车架号的「归还借款」；到期日在月底以前的红色，月底后几天内到期的橙色。下面按品牌、库龄分段汇总，最后是在库明细。', 'O', height=48)
    widths(ws, {'A': 6, 'B': 10, 'C': 11, 'D': 13, 'E': 16, 'F': 19, 'G': 11, 'H': 8, 'I': 13, 'J': 9, 'K': 14, 'L': 12, 'M': 12, 'N': 11, 'O': 26})
    c = ws.cell(3, 1, '="门店："&选店&"　　"&TEXT(月末,"yyyy-mm-dd")&" 月末"')
    c.font = F_SECTION
    sel = f'({vd("sel")}=1)'
    stock = f'({vd("stockM")}=1)'
    # 按品牌
    heads(ws, 5, 'A', ['', '品牌', '在库台数', '库存金额', '融资未还', '库龄超提醒(台)', '库龄超预警(台)'])
    for i in range(BR1 - BR0 + 1):
        rr = 6 + i
        b = r.at(CX, f'${BRc["name"]}${BR0 + i}')
        brand = f'({vh("brand")}={b}&"")'
        plain(ws, rr, 'B', f'={b}&""')
        auto(ws, rr, 'C', f'=IF($B{rr}="","",SUMPRODUCT({sel}*{stock}*{brand}))', INT)
        auto(ws, rr, 'D', f'=IF($B{rr}="","",SUMPRODUCT({sel}*{stock}*{brand},{vd("cost")}))', MONEY)
        auto(ws, rr, 'E', f'=IF($B{rr}="","",SUMPRODUCT({sel}*{stock}*{brand},{vh("fin_left")}))', MONEY)
        auto(ws, rr, 'F', f'=IF($B{rr}="","",SUMPRODUCT({sel}*{stock}*{brand}*({vd("age")}>库龄1)))', INT)
        auto(ws, rr, 'G', f'=IF($B{rr}="","",SUMPRODUCT({sel}*{stock}*{brand}*({vd("age")}>库龄2)))', INT)
    t = 6 + BR1 - BR0 + 1
    total(ws, t, 'B', '合计')
    for c_, f in (('C', f'SUMPRODUCT({sel}*{stock})'), ('D', f'SUMPRODUCT({sel}*{stock},{vd("cost")})'), ('E', f'SUMPRODUCT({sel}*{stock},{vh("fin_left")})'),
                  ('F', f'SUMPRODUCT({sel}*{stock}*({vd("age")}>库龄1))'), ('G', f'SUMPRODUCT({sel}*{stock}*({vd("age")}>库龄2))')):
        total(ws, t, c_, '=' + f, INT if c_ in 'CFG' else MONEY)
    ROWS['kc_total'] = t
    # 库龄分段
    r1 = t + 2
    heads(ws, r1, 'A', ['', '库龄', '台数', '金额', '占比'])
    bands = [('30 天以内', 0, 30), ('31～60 天', 31, 60), ('61～90 天', 61, 90), ('91～180 天', 91, 180), ('180 天以上', 181, 99999)]
    for i, (lab, lo, hi) in enumerate(bands):
        rr = r1 + 1 + i
        cond = f'{sel}*{stock}*({vd("age")}>={lo})*({vd("age")}<={hi})'
        plain(ws, rr, 'B', lab)
        auto(ws, rr, 'C', f'=SUMPRODUCT({cond})', INT)
        auto(ws, rr, 'D', f'=SUMPRODUCT({cond},{vd("cost")})', MONEY)
        auto(ws, rr, 'E', f'=IF(N($D${t})=0,"",D{rr}/$D${t})', PCT)
    ROWS['kc_band0'] = r1 + 1
    # 试驾车
    r2 = r1 + len(bands) + 2
    demo = f'{sel}*({vd("demoM")}=1)'
    heads(ws, r2, 'A', ['', '试驾车（固定资产）', '台数', '原值', '累计折旧', '净值'])
    plain(ws, r2 + 1, 'B', '月末在用')
    auto(ws, r2 + 1, 'C', f'=SUMPRODUCT({demo})', INT)
    auto(ws, r2 + 1, 'D', f'=SUMPRODUCT({demo},{vd("cost")})', MONEY)
    auto(ws, r2 + 1, 'E', f'=SUMPRODUCT({demo},{vd("accM")})', MONEY)
    auto(ws, r2 + 1, 'F', f'=D{r2 + 1}-E{r2 + 1}', MONEY)
    ROWS['kc_demo'] = r2 + 1
    # 明细
    r3 = r2 + 3
    section(ws, r3, '在库明细')
    heads(ws, r3 + 1, 'A', ['序号', '门店', '品牌', '车型', '配置、颜色', '车架号', '入库日期', '库龄(天)', '采购成本', '资金方式', '融资机构', '融资金额',
                            '融资未还', '融资到期日', '提醒'], height=30)
    S0 = r3 + 2
    for i in range(1, N_KC + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({i},{vd("kc_cnt")},0),"")', INT)
        p_ = f'$Q{rr}'
        g = lambda k: f'INDEX({vh(k)},{p_})'
        e = lambda c_, body, fmt=None: plain(ws, rr, c_, f'=IF({p_}="","",{body})', fmt)
        e('A', str(i))
        e('B', g('store') + '&""'); e('C', g('brand') + '&""'); e('D', g('model') + '&""'); e('E', g('spec') + '&""'); e('F', g('vin') + '&""')
        e('G', g('date'), DATE)
        e('H', f'INDEX({vd("age")},{p_})', INT)
        e('I', g('cost'), MONEY)
        e('J', g('fund') + '&""'); e('K', g('fin_org') + '&""')
        e('L', f'N({g("fin_amt")})', MONEY); e('M', g('fin_left'), MONEY)
        e('N', f'IF(ISNUMBER({g("due")}),{g("due")},"")', DATE)
        due = f'IF(AND(M{rr}>0.005,ISNUMBER(N{rr})),IF(N{rr}<=月末,"融资月底前到期；",IF(N{rr}<=月末+到期提醒,"融资"&到期提醒&"天内到期；","")),"")'
        age = f'IF(H{rr}>库龄2,"库龄超过"&库龄2&"天",IF(H{rr}>库龄1,"库龄超过"&库龄1&"天",""))'
        e('O', f'{due}&{age}')
    cf_bad(ws, f'H{S0}:H{S0 + N_KC - 1}', f'AND(H{S0}<>"",N(H{S0})>库龄2)')
    cf_remind(ws, f'H{S0}:H{S0 + N_KC - 1}', f'AND(H{S0}<>"",N(H{S0})>库龄1)')
    cf_bad(ws, f'N{S0}:N{S0 + N_KC - 1}', f'AND(ISNUMBER(N{S0}),N(M{S0})>0.005,N{S0}<=月末)')
    cf_remind(ws, f'N{S0}:N{S0 + N_KC - 1}', f'AND(ISNUMBER(N{S0}),N(M{S0})>0.005,N{S0}<=月末+到期提醒)')
    ws.column_dimensions['Q'].hidden = True
    ws.freeze_panes = f'G{S0}'
    ROWS['kc_first'] = S0


# ===================================================================================== 销售分析
def _xf(ws, cd, r):
    xs, cx = r.xs, r.cx
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 销售分析（首页选的门店；按品牌、车型、销售顾问、月份）', 'K')
    note(ws, '只算新车销售（试驾车卖掉的不算）。综合毛利＝前端毛利（成交价－采购成本）＋单车返利（返利登记填了车架号的）＋配套毛利（这台车的配套收入＋返佣－成本）；'
             '季度、年度等没有车架号的返利不在这里分到车，在利润表、门店经营里算。', 'K', height=48)
    widths(ws, {'A': 6, 'B': 16, 'C': 9, 'D': 9, 'E': 14, 'F': 13, 'G': 12, 'H': 12, 'I': 13, 'J': 12, 'K': 12})
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年1～"&选月&"月"')
    c.font = F_SECTION
    hdr = ['', '', '本月销量', '本年销量', '本年收入', '前端毛利', '单车返利', '配套毛利', '综合毛利', '单车综合毛利', '本月综合毛利']
    yr = f'{xs("ym")},">="&年初月,{xs("ym")},"<="&本月'
    mo = f'{xs("ym")},本月'
    base = f'{xs("newsale")},1'

    def stsum(rng, crit):
        return sel3([f'SUMIFS({rng},{crit},{xs("store")},{st(k)})' for k in range(1, N_ST + 1)])

    def stcnt(crit):
        return sel3([f'COUNTIFS({crit},{xs("store")},{st(k)})' for k in range(1, N_ST + 1)])

    def row_vals(rr, crit):
        auto(ws, rr, 'C', '=' + stcnt(f'{crit},{mo}'), INT)
        auto(ws, rr, 'D', '=' + stcnt(f'{crit},{yr}'), INT)
        for c_, k in (('E', 'price'), ('F', 'gp'), ('G', 'fl'), ('H', 'ptgp'), ('I', 'comp')):
            auto(ws, rr, c_, '=' + stsum(xs(k), f'{crit},{yr}'), MONEY)
        auto(ws, rr, 'J', f'=IF(N(D{rr})=0,"",I{rr}/D{rr})', MONEY)
        auto(ws, rr, 'K', '=' + stsum(xs('comp'), f'{crit},{mo}'), MONEY)
    # 按品牌
    section(ws, 5, '一、按品牌')
    heads(ws, 6, 'A', ['序号', '品牌'] + hdr[2:])
    rr = 7
    for i in range(BR1 - BR0 + 1):
        b = r.at(CX, f'${BRc["name"]}${BR0 + i}')
        plain(ws, rr, 'A', i + 1)
        plain(ws, rr, 'B', f'={b}&""')
        row_vals(rr, f'{base},{xs("brand")},$B{rr}')
        rr += 1
    total(ws, rr, 'B', '合计')
    row_vals(rr, base)
    for c_ in 'CDEFGHIJK':
        ws[f'{c_}{rr}'].font, ws[f'{c_}{rr}'].fill = F_TOTAL, FILL_TOTAL
    ROWS['xf_brand_total'] = rr
    ROWS['xf_brand0'] = 7
    # 按车型（本年有卖的）
    rr += 2
    section(ws, rr, '二、按车型（本年有销量的）')
    heads(ws, rr + 1, 'A', ['序号', '车型'] + hdr[2:])
    m0 = rr + 2
    ROWS['xf_model0'] = m0
    # 查询底稿：车型（A..B）、销售顾问（D..E）
    heads(cd, 5, 'A', ['车型列出', '车型序', '', '顾问列出', '顾问序'])
    for i in range(CX1 - R0 + 1):
        er = R0 + i
        crr = D0 + i
        mname = r.at(CX, f'${CXc["model"]}{er}')
        cnt = stcnt(f'{base},{xs("model")},{mname}&"",{yr}')
        helper(cd, crr, 'A', f'=IF({mname}&""="",0,IF(({cnt})>0,1,0))', INT)
        helper(cd, crr, 'B', f'=A{crr}' if i == 0 else f'=B{crr - 1}+A{crr}', INT)
    nm('cd_model', loc(CD, 'B', D0, D0 + CX1 - R0))
    for i in range(1, N_MODEL + 1):
        rr = m0 + i - 1
        helper(ws, rr, 'M', f'=IFERROR(MATCH({i},cd_model,0),"")', INT)
        plain(ws, rr, 'A', f'=IF($M{rr}="","",{i})')
        plain(ws, rr, 'B', f'=IF($M{rr}="","",INDEX({cx("model")},$M{rr})&"")')
        crit = f'{base},{xs("model")},$B{rr}'
        auto(ws, rr, 'C', f'=IF($M{rr}="","",{stcnt(crit + "," + mo)})', INT)
        auto(ws, rr, 'D', f'=IF($M{rr}="","",{stcnt(crit + "," + yr)})', INT)
        for c_, k in (('E', 'price'), ('F', 'gp'), ('G', 'fl'), ('H', 'ptgp'), ('I', 'comp')):
            auto(ws, rr, c_, f'=IF($M{rr}="","",{stsum(xs(k), crit + "," + yr)})', MONEY)
        auto(ws, rr, 'J', f'=IF(N(D{rr})=0,"",I{rr}/D{rr})', MONEY)
        auto(ws, rr, 'K', f'=IF($M{rr}="","",{stsum(xs("comp"), crit + "," + mo)})', MONEY)
    # 按销售顾问（所有出现过的顾问）
    rr = m0 + N_MODEL + 1
    section(ws, rr, '三、按销售顾问')
    heads(ws, rr + 1, 'A', ['序号', '销售顾问'] + hdr[2:])
    s0 = rr + 2
    ROWS['xf_staff0'] = s0
    for i in range(XS1 - R0 + 1):
        er = R0 + i
        crr = D0 + i
        staff = r.at(XS, f'${XSc["staff"]}{er}')
        prev = r.at(XS, f'${XSc["staff"]}${R0}:{XSc["staff"]}{er - 1}') if i else None
        first = f'COUNTIF({prev},{staff})=0' if prev else 'TRUE'
        helper(cd, crr, 'D', f'=IF({staff}&""="",0,IF({first},1,0))', INT)
        helper(cd, crr, 'E', f'=D{crr}' if i == 0 else f'=E{crr - 1}+D{crr}', INT)
    nm('cd_staff', loc(CD, 'E', D0, D0 + XS1 - R0))
    for i in range(1, N_STAFF + 1):
        rr = s0 + i - 1
        helper(ws, rr, 'M', f'=IFERROR(MATCH({i},cd_staff,0),"")', INT)
        plain(ws, rr, 'A', f'=IF($M{rr}="","",{i})')
        plain(ws, rr, 'B', f'=IF($M{rr}="","",INDEX({xs("staff")},$M{rr})&"")')
        crit = f'{base},{xs("staff")},$B{rr}'
        auto(ws, rr, 'C', f'=IF($M{rr}="","",{stcnt(crit + "," + mo)})', INT)
        auto(ws, rr, 'D', f'=IF($M{rr}="","",{stcnt(crit + "," + yr)})', INT)
        for c_, k in (('E', 'price'), ('F', 'gp'), ('G', 'fl'), ('H', 'ptgp'), ('I', 'comp')):
            auto(ws, rr, c_, f'=IF($M{rr}="","",{stsum(xs(k), crit + "," + yr)})', MONEY)
        auto(ws, rr, 'J', f'=IF(N(D{rr})=0,"",I{rr}/D{rr})', MONEY)
        auto(ws, rr, 'K', f'=IF($M{rr}="","",{stsum(xs("comp"), crit + "," + mo)})', MONEY)
    ws.column_dimensions['M'].hidden = True
    # 按月（销量，三家店）
    rr = s0 + N_STAFF + 1
    section(ws, rr, '四、按月销量（三家店）')
    head(ws, rr + 1, 'A', '月')
    store_heads(ws, rr + 1, ['B', 'C', 'D', 'E'])
    for m in range(1, 13):
        r_ = rr + 1 + m
        h = plain(ws, r_, 'A', m)
        h.number_format = MONTH_HDR
        for k in range(1, N_ST + 1):
            auto(ws, r_, 'BCD'[k - 1], f"=IF({m}>选月,\"\",'{MD}'!{md_col(k, m)}{MDc['units']})", INT)
        auto(ws, r_, 'E', f'=IF({m}>选月,"",SUM(B{r_}:D{r_}))', INT)
    ROWS['xf_month0'] = rr + 2


# ===================================================================================== 售后分析
def _sf(ws, r):
    sh = r.sh
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 售后分析（首页选的门店；按维修类型、按月）', 'M')
    note(ws, '来自售后结算：产值＝工时费＋配件费＋其他收费－优惠；毛利＝产值－配件成本－外协成本（内部的不算产值，成本记销售费用）。'
             '售后满足率＝售后毛利÷期间费用（4S 店常用：售后毛利能养活多少费用）。配件盘点差异不分维修类型，在按月那一段扣。', 'M', height=48)
    widths(ws, {'A': 10, 'B': 8, 'C': 8, 'D': 12, 'E': 12, 'F': 11, 'G': 10, 'H': 13, 'I': 12, 'J': 11, 'K': 12, 'L': 8, 'M': 12})
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年1～"&选月&"月"')
    c.font = F_SECTION
    heads(ws, 5, 'A', ['维修类型', '本月台次', '本年台次', '工时费', '配件费', '其他收费', '优惠', '产值', '配件成本', '外协成本', '毛利', '毛利率', '本月产值'])
    yr = f'{sh("ym")},">="&年初月,{sh("ym")},"<="&本月'
    mo = f'{sh("ym")},本月'

    def ssum(rng, crit):
        return sel3([f'SUMIFS({rng},{crit},{sh("store")},{st(k)})' for k in range(1, N_ST + 1)])
    for i, kind in enumerate(SH_KINDS):
        rr = 6 + i
        plain(ws, rr, 'A', kind)
        crit = f'{sh("ok")},1,{sh("kind")},$A{rr}'
        auto(ws, rr, 'B', '=' + ssum(sh('cnt_u'), f'{crit},{mo}'), INT)
        auto(ws, rr, 'C', '=' + ssum(sh('cnt_u'), f'{crit},{yr}'), INT)
        for c_, k in (('D', 'labor'), ('E', 'parts'), ('F', 'other'), ('G', 'disc')):
            auto(ws, rr, c_, '=' + ssum(sh(k), f'{crit},{yr}'), MONEY)
        auto(ws, rr, 'H', f'=IF($A{rr}="内部",0,D{rr}+E{rr}+F{rr}-G{rr})', MONEY)
        auto(ws, rr, 'I', '=' + ssum(sh('pcost'), f'{crit},{yr}'), MONEY)
        auto(ws, rr, 'J', '=' + ssum(sh('ocost'), f'{crit},{yr}'), MONEY)
        auto(ws, rr, 'K', f'=IF($A{rr}="内部",0,H{rr}-I{rr}-J{rr})', MONEY)
        auto(ws, rr, 'L', f'=IF(N(H{rr})=0,"",K{rr}/H{rr})', PCT)
        auto(ws, rr, 'M', f'=IF($A{rr}="内部",0,{ssum(sh("total"), crit + "," + mo)})', MONEY)
    t = 6 + len(SH_KINDS)
    total(ws, t, 'A', '合计')
    for c_ in 'BCDEFGHIJKM':
        total(ws, t, c_, f'=SUM({c_}6:{c_}{t - 1})', INT if c_ in 'BC' else MONEY)
    total(ws, t, 'L', f'=IF(N(H{t})=0,"",K{t}/H{t})', PCT)
    ROWS['sf_total'] = t
    ROWS['sf_first'] = 6
    # 按月
    r0 = t + 2
    section(ws, r0, '按月（台次、产值、售后毛利含配件盘点差异、期间费用、售后满足率）')
    heads(ws, r0 + 1, 'A', ['月', '台次', '', '产值', '售后毛利', '期间费用', '售后满足率'])
    for m in range(1, 13):
        rr = r0 + 1 + m
        h = plain(ws, rr, 'A', m)
        h.number_format = MONTH_HDR
        v = lambda key: sel3([f"'{MD}'!{md_col(k, m)}{MDc[key]}" for k in range(1, N_ST + 1)])
        auto(ws, rr, 'B', f'=IF({m}>选月,"",{v("sh_cnt")})', INT)
        auto(ws, rr, 'D', f'=IF({m}>选月,"",{v("sh_rev")})', MONEY)
        auto(ws, rr, 'E', f'=IF({m}>选月,"",{v("gp_sh")})', MONEY)
        auto(ws, rr, 'F', f'=IF({m}>选月,"",{v("opex")})', MONEY)
        auto(ws, rr, 'G', f'=IF(OR({m}>选月,N(F{rr})=0),"",E{rr}/F{rr})', PCT)
    rr = r0 + 14
    total(ws, rr, 'A', '本年')
    for c_ in 'BDEF':
        total(ws, rr, c_, f'=SUM({c_}{r0 + 2}:{c_}{r0 + 13})', INT if c_ == 'B' else MONEY)
    total(ws, rr, 'G', f'=IF(N(F{rr})=0,"",E{rr}/F{rr})', PCT)
    ROWS['sf_month0'] = r0 + 2
    ROWS['sf_year'] = rr


# ===================================================================================== 门店经营（部门损益、保本测算）
def _jy(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 门店经营分析（销售部、售后部损益；保本台量、售后满足率）', 'J')
    note(ws, '销售部＝新车毛利（含返利）＋配套毛利（含返佣）－销售部费用（收支类别部门＝销售的，加试驾车折旧、内部维修整备）－分摊的公共费用（公共费用×基础资料的销售部比例）；'
             '售后部＝售后毛利－售后部费用－其余的公共费用。保本台量＝（期间费用－售后毛利－营业外收支）÷单车综合毛利：新车至少要卖这么多台才不亏；'
             '售后满足率＝售后毛利÷期间费用。', 'J', height=60)
    widths(ws, {'A': 36, 'B': 2})
    for c_ in STC + STY:
        ws.column_dimensions[c_].width = 13
    ws.freeze_panes = 'C5'
    ws.merge_cells('C3:F3'); ws.merge_cells('G3:J3')
    head(ws, 3, 'C', '="本月（"&月份名&"）"')
    head(ws, 3, 'G', '="本年累计（1～"&选月&"月）"')
    head(ws, 4, 'A', '项目')
    store_heads(ws, 4, STC)
    store_heads(ws, 4, STY)
    rows = {}
    lines = [('sec', '销售部'), ('units', '新车销量（台）', 'md', INT), ('car_rev', '新车销售收入', 'md'), ('gp_car', '新车毛利（含返利）', 'md'),
             ('gp_pt', '配套毛利（含返佣）', 'md'), ('gp_s', '销售综合毛利', 'calc'), ('unit_gp', '单车综合毛利', 'calc'), ('dept_s', '销售部费用', 'md'),
             ('pub_s', '分摊公共费用（销售部）', 'calc'), ('pl_s', '销售部利润', 'calc'),
             ('sec', '售后部'), ('sh_cnt', '售后台次', 'md', INT), ('sh_rev', '售后维修收入', 'md'), ('gp_sh', '售后毛利（含配件盘点差异）', 'md'),
             ('rate_sh', '售后毛利率', 'calc', PCT), ('dept_a', '售后部费用', 'md'), ('pub_a', '分摊公共费用（售后部）', 'calc'), ('pl_a', '售后部利润', 'calc'),
             ('sec', '合计'), ('dept_p', '公共费用合计', 'md'), ('opex', '期间费用合计', 'md'), ('other', '营业外收支', 'md'),
             ('profit', '利润（＝利润表）', 'calc'), ('chk', '核对：利润－利润表（应为 0）', 'calc'),
             ('sec', '保本测算'), ('cover', '要靠新车毛利养的费用（期间费用－售后毛利－营业外收支）', 'calc'), ('be', '保本台量（台）', 'calc', '0.0'),
             ('gap', '实际销量－保本台量', 'calc', '0.0'), ('sat', '售后满足率（售后毛利÷期间费用）', 'calc', PCT)]
    rr = 5
    for item in lines:
        if item[0] == 'sec':
            ws.cell(rr, 1, item[1]).font = F_SECTION
            rr += 1
            continue
        rows[item[0]] = rr
        rr += 1
    calc = {
        'gp_s': lambda c_: f'{c_}{rows["gp_car"]}+{c_}{rows["gp_pt"]}',
        'unit_gp': lambda c_: f'IF(N({c_}{rows["units"]})=0,"",{c_}{rows["gp_s"]}/{c_}{rows["units"]})',
        'pub_s': lambda c_: f'{c_}{rows["dept_p"]}*销售比例',
        'pl_s': lambda c_: f'{c_}{rows["gp_s"]}-{c_}{rows["dept_s"]}-{c_}{rows["pub_s"]}',
        'rate_sh': lambda c_: f'IF(N({c_}{rows["sh_rev"]})=0,"",{c_}{rows["gp_sh"]}/{c_}{rows["sh_rev"]})',
        'pub_a': lambda c_: f'{c_}{rows["dept_p"]}-{c_}{rows["pub_s"]}',
        'pl_a': lambda c_: f'{c_}{rows["gp_sh"]}-{c_}{rows["dept_a"]}-{c_}{rows["pub_a"]}',
        'profit': lambda c_: f'{c_}{rows["pl_s"]}+{c_}{rows["pl_a"]}+{c_}{rows["other"]}',
        'cover': lambda c_: f'{c_}{rows["opex"]}-{c_}{rows["gp_sh"]}-{c_}{rows["other"]}',
        'be': lambda c_: f'IF(N({c_}{rows["unit_gp"]})<=0,"",{c_}{rows["cover"]}/{c_}{rows["unit_gp"]})',
        'gap': lambda c_: f'IF({c_}{rows["be"]}="","",{c_}{rows["units"]}-{c_}{rows["be"]})',
        'sat': lambda c_: f'IF(N({c_}{rows["opex"]})=0,"",{c_}{rows["gp_sh"]}/{c_}{rows["opex"]})',
    }
    lr = ROWS['lr']
    for item in lines:
        key = item[0]
        if key == 'sec':
            continue
        rr = rows[key]
        kind = item[2]
        fmt = item[3] if len(item) > 3 else MONEY
        put = total if key in ('gp_s', 'pl_s', 'pl_a', 'profit', 'be') else auto
        put(ws, rr, 'A', item[1])
        for j, c_ in enumerate(STC + STY):
            k = j % 4 + 1
            if kind == 'md':
                if k <= N_ST:
                    f = f'={md_month(key, k)}' if c_ in STC else f'=SUM({md_block(key, k)})'
                else:
                    cols = STC if c_ in STC else STY
                    f = f'=SUM({cols[0]}{rr}:{cols[N_ST - 1]}{rr})'
            elif key == 'chk':
                f = f"=ROUND(N({c_}{rows['profit']})-N('{LR}'!{c_}{lr['profit']}),2)"
            else:
                f = '=' + calc[key](c_)
            put(ws, rr, c_, f, fmt)
    cf_bad(ws, f'C{rows["chk"]}:J{rows["chk"]}', f'ABS(C{rows["chk"]})>=0.01')
    cf_bad(ws, f'C{rows["gap"]}:J{rows["gap"]}', f'AND(C{rows["gap"]}<>"",N(C{rows["gap"]})<0)')
    ROWS['jy'] = rows


# ===================================================================================== 厂家往来（总部车企核算）
def _cj(ws, r):
    vh, xs, zj, fl, w, vd = r.vh, r.xs, r.zj, r.fl, WDc.nm, VDc.nm
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 厂家往来（每个品牌的厂家：车款、融资代付、返利、保证金；首页选的门店）', 'S')
    note(ws, '车款余额：正＝预付给厂家的车款还没提完车，负＝欠厂家的车款。本年提车＝车辆台账开账后入库的采购价和附加成本；融资代付＝厂家金融、银行承兑替我们付给厂家的；'
             '付车款＝资金台帐付给厂家的；返利抵货款＝返利登记兑现方式抵货款的；其他＝原厂配件入库、售后索赔、运营费用等（期末－年初－上面几项）。'
             '返利：年初未兑现＋本年计提－现金到账－抵货款＝期末未兑现。保证金＝其他往来。', 'S', height=60)
    widths(ws, {'A': 10, 'B': 18, 'C': 13, 'D': 13, 'E': 8, 'F': 12, 'G': 12, 'H': 12, 'I': 12, 'J': 13, 'K': 12, 'L': 12, 'M': 12, 'N': 12, 'O': 12,
                'P': 12, 'Q': 8, 'R': 8, 'S': 8})
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年1～"&选月&"月"')
    c.font = F_SECTION
    heads(ws, 5, 'A', ['品牌', '厂家', '车款余额\n年初', '本年提车\n金额', '本年提车\n台数', '融资代付', '付车款', '返利抵货款', '其他', '车款余额\n期末',
                       '返利未兑现\n年初', '本年计提', '现金到账', '抵货款', '返利未兑现\n期末', '保证金等\n其他往来', '本年销售\n台数', '月末在库\n台数',
                       '月末试驾车'], height=40)
    yr = lambda rng: f'{rng},">="&年初月,{rng},"<="&本月'
    for i in range(BR1 - BR0 + 1):
        rr = 6 + i
        b, mk = r.at(CX, f'${BRc["name"]}${BR0 + i}'), r.at(CX, f'${BRc["maker"]}${BR0 + i}')
        plain(ws, rr, 'A', f'={b}&""')
        plain(ws, rr, 'B', f'={mk}&""')
        wrow = f'MATCH($B{rr},{w("name")},0)'
        wv = lambda key: f'IFERROR(INDEX({w(key)},{wrow}),0)'
        g = lambda body: f'=IF($B{rr}="","",{body})'
        vst = lambda body_k: sel3([body_k(k) for k in range(1, N_ST + 1)])
        auto(ws, rr, 'C', g(wv('sel_hA')), MONEY)
        auto(ws, rr, 'D', g(vst(lambda k: f'SUMIFS({vh("price")},{vh("post")},1,{vh("st_i")},{k},{vh("maker_u")},$B{rr},{yr(vh("ym"))})'
                                         f'+SUMIFS({vh("extra")},{vh("post")},1,{vh("st_i")},{k},{vh("extra_u")},$B{rr},{yr(vh("ym"))})')), MONEY)
        auto(ws, rr, 'E', g(vst(lambda k: f'COUNTIFS({vh("post")},1,{vh("st_i")},{k},{vh("maker_u")},$B{rr},{yr(vh("ym"))})')), INT)
        auto(ws, rr, 'F', g(vst(lambda k: f'SUMIFS({vh("fin_amt")},{vh("fpost")},1,{vh("st_i")},{k},{vh("maker_u")},$B{rr},{yr(vh("fin_ym"))})')), MONEY)
        auto(ws, rr, 'G', g(vst(lambda k: f'-SUMIFS({zj("a" + str(k))},{zj("type")},"付款",{zj("party")},$B{rr},{yr(zj("ym"))})')), MONEY)
        auto(ws, rr, 'H', g(vst(lambda k: f'SUMIFS({fl("c" + str(k))},{fl("maker")},$B{rr},{yr(fl("cym"))})')), MONEY)
        auto(ws, rr, 'J', g(wv('sel_hM')), MONEY)
        auto(ws, rr, 'I', f'=IF($B{rr}="","",J{rr}-C{rr}+D{rr}-F{rr}-G{rr}-H{rr})', MONEY)
        auto(ws, rr, 'K', g(wv('sel_rA')), MONEY)
        auto(ws, rr, 'L', g(vst(lambda k: f'SUMIFS({fl("a" + str(k))},{fl("maker")},$B{rr},{yr(fl("ym"))})')), MONEY)
        auto(ws, rr, 'M', g(vst(lambda k: f'SUMIFS({zj("a" + str(k))},{zj("type")},"收返利返佣",{zj("party")},$B{rr},{yr(zj("ym"))})')), MONEY)
        auto(ws, rr, 'N', f'=H{rr}', MONEY)
        auto(ws, rr, 'O', g(wv('sel_rM')), MONEY)
        auto(ws, rr, 'P', g(wv('sel_oM')), MONEY)
        auto(ws, rr, 'Q', g(vst(lambda k: f'COUNTIFS({xs("newsale")},1,{xs("store")},{st(k)},{xs("brand")},$A{rr},{yr(xs("ym"))})')), INT)
        auto(ws, rr, 'R', g(f'SUMPRODUCT(({vd("sel")}=1)*({vd("stockM")}=1)*({vh("brand")}=$A{rr}))'), INT)
        auto(ws, rr, 'S', g(f'SUMPRODUCT(({vd("sel")}=1)*({vd("demoM")}=1)*({vh("brand")}=$A{rr}))'), INT)
    t = 6 + BR1 - BR0 + 1
    total(ws, t, 'A', '合计'); total(ws, t, 'B')
    for c_ in 'CDEFGHIJKLMNOPQRS':
        total(ws, t, c_, f'=SUM({c_}6:{c_}{t - 1})', INT if c_ in 'EQRS' else MONEY)
    plain(ws, t + 1, 'A', '核对：返利 年初＋计提－现金到账－抵货款－期末（应为 0）')
    ws.merge_cells(f'A{t + 1}:N{t + 1}')
    auto(ws, t + 1, 'O', f'=ROUND(K{t}+L{t}-M{t}-N{t}-O{t},2)', MONEY)
    cf_bad(ws, f'O{t + 1}', f'ABS(O{t + 1})>=0.01')
    ROWS['cj_first'] = 6
    ROWS['cj_total'] = t


# ===================================================================================== 往来对账
def _wdv(ws, cd, r):
    zj, w = r.zj, WDc.nm
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 往来对账（每个单位：货款年初、本年借方贷方、期末，返利返佣、其他往来、融资借款；首页选的门店）', 'L')
    note(ws, '货款余额：正＝对方欠我们（客户没付的车款、售后款；预付给厂家、供应商的），负＝我们欠对方（欠厂家、供应商、服务方的；客户交的定金）。'
             '本年借方＝卖车、配套、售后、运营费用收入记的应收，加上我们付出去的钱（含融资机构替我们付的、返利抵货款）；本年贷方＝对方付来的钱，加上提车、进配件、外协、运营费用欠的。'
             '只列有余额或本年有发生的单位。下面可以选一个单位，看它本年在资金台帐的收付款。', 'L', height=60)
    widths(ws, {'A': 5, 'B': 24, 'C': 8, 'D': 13, 'E': 13, 'F': 13, 'G': 13, 'H': 7, 'I': 13, 'J': 13, 'K': 13, 'L': 3})
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年1～"&选月&"月"')
    c.font = F_SECTION
    heads(ws, 5, 'A', ['序号', '单位', '类型', '货款年初', '本年借方', '本年贷方', '货款期末', '性质', '返利返佣\n未收', '其他往来\n(+对方欠)',
                       '融资借款\n(欠对方)'], height=36)
    cols = [('D', 'sel_hA'), ('E', 'dr_y'), ('F', 'cr_y'), ('G', 'sel_hM'), ('I', 'sel_rM'), ('J', 'sel_oM'), ('K', 'sel_lM')]
    total(ws, 6, 'A', ''); total(ws, 6, 'B', '合计（往来单位表里的）'); total(ws, 6, 'C'); total(ws, 6, 'H')
    for c_, k in cols:
        total(ws, 6, c_, f'=SUM({w(k)})', MONEY)
    plain(ws, 7, 'B', '往来单位没选或不在表里（待查）')
    sel_u = lambda t, d: sel3([f'u_{t}{k}{d}' for k in range(1, N_ST + 1)])
    for c_, t, d in (('D', 'h', 'A'), ('G', 'h', 'M'), ('I', 'r', 'M'), ('J', 'o', 'M'), ('K', 'l', 'M')):
        auto(ws, 7, c_, '=' + sel_u(t, d), MONEY)
    cf_bad(ws, 'D7:K7', 'ABS(N(D7))>=0.01')
    S0 = 9
    for i in range(1, N_WL + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'N', f'=IFERROR(MATCH({i},{w("cnt")},0),"")', INT)
        p_ = f'$N{rr}'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        for c_, k in (('B', 'name'), ('C', 'kind')):
            plain(ws, rr, c_, f'=IF({p_}="","",INDEX({w(k)},{p_})&"")')
        for c_, k in cols:
            plain(ws, rr, c_, f'=IF({p_}="","",INDEX({w(k)},{p_}))', MONEY)
        cls = f'INDEX({w("cls")},{p_})'
        plain(ws, rr, 'H', f'=IF(OR({p_}="",ABS(N(G{rr}))<0.005),"",IF(G{rr}>0,CHOOSE({cls},"应收","预付","其他应收","其他应收"),'
                           f'CHOOSE({cls},"预收","应付","应付工资","其他应付")))')
    ws.column_dimensions['N'].hidden = True
    ROWS['wdv_first'] = S0
    # 选一个单位看资金台帐收付款
    r1 = S0 + N_WL + 1
    section(ws, r1, '选一个单位看本年资金台帐收付款（含收返利返佣、往来、借款）：')
    inp(ws, r1, 'F')
    ws.merge_cells(f'F{r1}:G{r1}')
    dv_list(ws, f"='{WD}'!${WDc['name']}${D0}:${WDc['name']}${D0 + WL1 - R0}", f'F{r1}')
    helper(ws, r1, 'Z', f'=F{r1}&""')
    nm('det_party', f"'{WDV}'!$Z${r1}")
    ws.column_dimensions['Z'].hidden = True
    heads(ws, r1 + 1, 'A', ['序号', '日期', '账户', '类别', '车架号', '摘要', '收入', '支出', '本店金额'])
    n_zj = ZJ1 - R0 + 1
    heads(cd, 5, 'G', ['对账明细', '明细序'])
    for i in range(n_zj):
        er, crr = R0 + i, D0 + i
        zc = lambda k: f"{r.X(ZJ)}{ZJc[k]}{er}"
        amt = sel3([zc(f'a{k}') for k in range(1, N_ST + 1)])
        helper(cd, crr, 'G', f'=IF(AND(det_party<>"",{zc("party")}=det_party,{zc("type")}<>"",{zc("ym")}>=年初月,{zc("ym")}<=本月,ABS({amt})>0.005),1,0)', INT)
        helper(cd, crr, 'H', f'=G{crr}' if i == 0 else f'=H{crr - 1}+G{crr}', INT)
    nm('cd_det', loc(CD, 'H', D0, D0 + n_zj - 1))
    D1 = r1 + 2
    for i in range(1, N_DET + 1):
        rr = D1 + i - 1
        helper(ws, rr, 'N', f'=IFERROR(MATCH({i},cd_det,0),"")', INT)
        p_ = f'$N{rr}'
        idx = lambda k: f'INDEX({zj(k)},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        plain(ws, rr, 'B', f'=IF({p_}="","",{idx("date")})', DATE)
        for c_, k in (('C', 'acct'), ('D', 'cat'), ('E', 'vin'), ('F', 'memo')):
            plain(ws, rr, c_, f'=IF({p_}="","",{idx(k)}&"")')
        plain(ws, rr, 'G', f'=IF({p_}="","",N({idx("inc")}))', MONEY)
        plain(ws, rr, 'H', f'=IF({p_}="","",N({idx("out")}))', MONEY)
        plain(ws, rr, 'I', f'=IF({p_}="","",{sel3([idx("a" + str(k)) for k in range(1, N_ST + 1)])})', MONEY)
    ROWS['wdv_det_sel'] = r1
    ROWS['wdv_det0'] = D1


# ===================================================================================== 费用分析
def _fyf(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 费用分析（费用项目 × 月份、三家店对比、按部门）', 'O')
    note(ws, '上面：首页选的门店，每个费用项目每个月（跟月度利润一样的数）。中间：本年每个费用项目三家店对比。下面：按部门（销售部、售后部、公共）。'
             '要看明细用「流水查询」按类别筛。', 'O', height=36)
    widths(ws, {'A': 30, 'B': 2, 'O': 14})
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 11
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年"')
    c.font = F_SECTION
    head(ws, 4, 'A', '费用项目')
    months_head(ws, 4, 'C')
    head(ws, 4, 'O', '本年累计')
    keys = []
    for g, extra, tot in (('销售费用', ['demo_dep', 'inner'], 'exp_s'), ('管理费用', ['exp_x', 'fa_dep', 'tx_amort'], 'exp_g'),
                          ('财务费用', [], 'exp_f'), ('税金及附加', [], 'exp_t')):
        keys += slot_keys(g) + extra + [tot]
    keys.append('opex')
    totals = ('exp_s', 'exp_g', 'exp_f', 'exp_t', 'opex')
    mr = ROWS['mr']
    rr = 5
    for key in keys:
        src = mr[key]
        put = total if key in totals else auto
        put(ws, rr, 'A', f"='{MR}'!A{src}&\"\"")
        for m in range(1, 14):
            cl = CL(2 + m)
            put(ws, rr, cl, f"='{MR}'!{cl}{src}", MONEY)
        if key.startswith('s_'):
            cf_hide_blank(ws, rr, 'O')
        rr += 1
    rr += 1
    section(ws, rr, '本年各店对比（1～首页月份）')
    rr += 1
    head(ws, rr, 'A', '费用项目')
    store_heads(ws, rr, ['C', 'D', 'E', 'F'])
    rr += 1
    lr = ROWS['lr']
    for key in keys:
        src = lr[key]
        put = total if key in totals else auto
        put(ws, rr, 'A', f"='{LR}'!A{src}&\"\"")
        for j, c_ in enumerate('CDEF'):
            put(ws, rr, c_, f"='{LR}'!{STY[j]}{src}", MONEY)
        if key.startswith('s_'):
            cf_hide_blank(ws, rr, 'F')
        rr += 1
    rr += 1
    section(ws, rr, '本年按部门（1～首页月份）')
    rr += 1
    head(ws, rr, 'A', '部门')
    store_heads(ws, rr, ['C', 'D', 'E', 'F'])
    rr += 1
    ROWS['fyf_dept0'] = rr
    for key, lab in (('dept_s', '销售部（含试驾车折旧、内部维修）'), ('dept_a', '售后部'), ('dept_p', '公共（含折旧摊销）'), ('opex', '合计')):
        put = total if key == 'opex' else auto
        put(ws, rr, 'A', lab)
        for k in range(1, N_ST + 1):
            put(ws, rr, 'CDE'[k - 1], f'=SUM({md_block(key, k)})', MONEY)
        put(ws, rr, 'F', f'=SUM(C{rr}:E{rr})', MONEY)
        rr += 1
    ws.freeze_panes = 'C5'


# ===================================================================================== 折旧摊销
def _zjt(ws, r):
    a, vd, vh = ADc.nm, VDc.nm, r.vh
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 折旧摊销明细（固定资产、长期待摊、试驾车；首页月份）', 'O')
    note(ws, '固定资产、试驾车购置（转试驾车）的下个月开始提折旧，长期待摊开始的那个月就摊，提满为止；公共的按分摊权重分到各店。处置了的列到处置那年。'
             '试驾车按基础资料的折旧月数、残值率提，卖掉那个月照提，利润表另算处置损益。', 'O', height=48)
    widths(ws, {'A': 8, 'B': 8, 'C': 10, 'D': 18, 'E': 10, 'F': 11, 'G': 12, 'H': 11, 'I': 11, 'J': 12, 'K': 12, 'L': 12, 'M': 9, 'N': 3, 'O': 3})
    heads(ws, 4, 'A', ['种类', '编号', '门店', '名称', '类别', '购置/开始', '原值', '月折旧摊销', '本月', '本年', '累计（月末）', '净值（月末）', '状态'], height=30)
    total(ws, 5, 'A', '合计')
    for c_ in 'BCDEFHM':
        total(ws, 5, c_)
    for c_, k in (('G', 'cost'), ('I', 'dep_m'), ('J', 'dep_y')):
        total(ws, 5, c_, f'=SUMPRODUCT({a("show")},{a(k)})', MONEY)
    total(ws, 5, 'K', f'=SUMPRODUCT({a("heldM")},{a("cumM")})', MONEY)
    total(ws, 5, 'L', f'=SUMPRODUCT({a("heldM")},{a("cost")}-{a("cumM")})', MONEY)
    S0 = 6
    for i in range(1, N_AD + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({i},{a("cnt")},0),"")', INT)
        p_ = f'$Q{rr}'
        g = lambda k: f'INDEX({a(k)},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",IF({g("kind")}=1,"固定资产","长期待摊"))')
        for c_, k in (('B', 'no'), ('C', 'store'), ('D', 'name'), ('E', 'cat')):
            plain(ws, rr, c_, f'=IF({p_}="","",{g(k)}&"")')
        plain(ws, rr, 'F', f'=IF({p_}="","",{g("buy")})', DATE)
        for c_, k in (('G', 'cost'), ('H', 'mdep'), ('I', 'dep_m'), ('J', 'dep_y')):
            plain(ws, rr, c_, f'=IF({p_}="","",{g(k)})', MONEY)
        plain(ws, rr, 'K', f'=IF({p_}="","",{g("cumM")}*{g("heldM")})', MONEY)
        plain(ws, rr, 'L', f'=IF({p_}="","",({g("cost")}-{g("cumM")})*{g("heldM")})', MONEY)
        plain(ws, rr, 'M', f'=IF({p_}="","",IF({g("heldM")}=0,"已处置",IF(AND({g("n")}>0,{g("last")}<本月序),"已提完",IF({g("dep_m")}=0,"未开始","在用"))))')
    ws.column_dimensions['Q'].hidden = True
    ROWS['zjt_first'] = S0
    # 试驾车
    r1 = S0 + N_AD + 1
    section(ws, r1, '试驾车（首页选的门店；本年在用或本年卖掉的）')
    heads(ws, r1 + 1, 'A', ['序号', '门店', '车型', '车架号', '转试驾车', '原值', '月折旧', '本月', '本年', '累计（月末）', '净值（月末）', '状态'], height=30)
    D1 = r1 + 2
    ROWS['zjt_demo0'] = D1
    for i in range(1, N_DEMO + 1):
        rr = D1 + i - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({i},{vd("dm_cnt")},0),"")', INT)
        p_ = f'$Q{rr}'
        g = lambda k: f'INDEX({vh(k)},{p_})'
        gv = lambda k: f'INDEX({vd(k)},{p_})'
        e = lambda c_, body, fmt=None: plain(ws, rr, c_, f'=IF({p_}="","",{body})', fmt)
        e('A', str(i))
        e('B', g('store') + '&""'); e('C', g('model') + '&""'); e('D', g('vin') + '&""')
        e('E', g('demo_date'), DATE)
        e('F', g('cost'), MONEY); e('G', g('dmdep'), MONEY)
        dep_m = (f'IF(AND({g("dm_n")}>0,{g("dm_s0")}<=本月序,{g("dm_end")}>=本月序),{g("dmdep")},0)'
                 f'+IF(AND({g("dm_n")}>0,{g("dm_last")}=本月序,{g("dm_last")}<={g("sale_mi")}),{g("dm_adj")},0)')
        e('H', dep_m, MONEY)
        e('I', f'{gv("accM")}-{gv("accA")}', MONEY)
        e('J', f'{gv("accM")}*{gv("demoM")}', MONEY)
        e('K', f'({g("cost")}-{gv("accM")})*{gv("demoM")}', MONEY)
        e('L', f'IF({gv("demoM")}=0,"已卖掉",IF(AND({g("dm_n")}>0,{g("dm_last")}<本月序),"已提完","在用"))')


# ===================================================================================== 流水查询
def _cxq(ws, cd, r):
    zj = r.zj
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 流水查询（资金台帐按条件列出；条件空着＝不限）', 'L')
    note(ws, '在第 3、4 行选条件：门店（选了只列有分到这家店的，金额是分到这家店的）、起止月份（首页年份；空＝1 月到首页月份）、账户、类别、往来单位、车架号。最多列 300 笔。', 'L', height=36)
    widths(ws, {'A': 6, 'B': 11, 'C': 10, 'D': 12, 'E': 12, 'F': 16, 'G': 19, 'H': 26, 'I': 12, 'J': 12, 'K': 12, 'L': 3})
    labels = [('A3', '门店'), ('C3', '起始月'), ('E3', '截止月'), ('G3', '账户'), ('A4', '类别'), ('C4', '往来单位'), ('G4', '车架号')]
    for ref_, t in labels:
        plain(ws, int(ref_[1:]), ref_[0], t)
    for ref_ in ('B3', 'D3', 'F3', 'H3', 'B4', 'D4', 'H4'):
        inp(ws, int(ref_[1:]), ref_[0])
    ws.merge_cells('D4:F4')
    dv_list(ws, f"='{HOME}'!$X$2:$X${2 + N_ST}", 'B3')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'D3'); dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'F3')
    for i, (n_, f) in enumerate((('cx_st', '=IFERROR(MATCH(B3,' + r.at(JC, f'${STc["name"]}${ST0}:${STc["name"]}${ST0 + N_ST - 1}') + ',0),0)'),
                                 ('cx_from', '=选年*100+IF(ISNUMBER(D3),MAX(1,MIN(12,INT(D3))),1)'),
                                 ('cx_to', '=选年*100+IF(ISNUMBER(F3),MAX(1,MIN(12,INT(F3))),选月)'),
                                 ('cx_acct', '=H3&""'), ('cx_cat', '=B4&""'), ('cx_party', '=D4&""'), ('cx_vin', '=H4&""'))):
        helper(ws, 1 + i, 'Z', f)
        nm(n_, f"'{CXQ}'!$Z${1 + i}")
    ws.column_dimensions['Z'].hidden = True
    heads(cd, 5, 'J', ['流水', '流水序'])
    n_zj = ZJ1 - R0 + 1
    for i in range(n_zj):
        er, crr = R0 + i, D0 + i
        zc = lambda k: f"{r.X(ZJ)}{ZJc[k]}{er}"
        cond = [f'{zc("type")}<>""', f'AND({zc("ym")}>=cx_from,{zc("ym")}<=cx_to)', f'OR(cx_acct="",{zc("acct")}=cx_acct,{zc("peer")}=cx_acct)',
                f'OR(cx_cat="",{zc("cat")}=cx_cat)', f'OR(cx_party="",{zc("party")}=cx_party)', f'OR(cx_vin="",{zc("vin")}=cx_vin)',
                f'OR(cx_st=0,ABS(CHOOSE(MAX(1,cx_st),{zc("a1")},{zc("a2")},{zc("a3")}))>0.005)']
        helper(cd, crr, 'J', f'=IF(AND({",".join(cond)}),1,0)', INT)
        helper(cd, crr, 'K', f'=J{crr}' if i == 0 else f'=K{crr - 1}+J{crr}', INT)
    nm('cd_cx', loc(CD, 'K', D0, D0 + n_zj - 1))
    heads(ws, 6, 'A', ['序号', '日期', '门店', '账户', '类别', '往来单位', '车架号', '摘要', '收入', '支出', '本店金额'])
    plain(ws, 5, 'A', f'="共 "&MAX(cd_cx)&" 笔"&IF(MAX(cd_cx)>{N_CX},"（只列前 {N_CX} 笔）","")')
    for i in range(1, N_CX + 1):
        rr = 6 + i
        helper(ws, rr, 'N', f'=IFERROR(MATCH({i},cd_cx,0),"")', INT)
        p_ = f'$N{rr}'
        idx = lambda k: f'INDEX({zj(k)},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        plain(ws, rr, 'B', f'=IF({p_}="","",{idx("date")})', DATE)
        for c_, k in (('C', 'store'), ('D', 'acct'), ('E', 'cat'), ('F', 'party'), ('G', 'vin'), ('H', 'memo')):
            plain(ws, rr, c_, f'=IF({p_}="","",{idx(k)}&"")')
        plain(ws, rr, 'I', f'=IF({p_}="","",N({idx("inc")}))', MONEY)
        plain(ws, rr, 'J', f'=IF({p_}="","",N({idx("out")}))', MONEY)
        plain(ws, rr, 'K', f'=IF({p_}="","",IF(cx_st=0,{idx("net")},CHOOSE(MAX(1,cx_st),{idx("a1")},{idx("a2")},{idx("a3")})))', MONEY)
    ws.column_dimensions['N'].hidden = True
    ws.freeze_panes = 'A7'


# ===================================================================================== 首页
def _home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, f'{CO} 4S 店 · 财务报表本（首页·经营看板）', 'J')
    note(ws, '在 B4 选年份、D4 选月份、F4 选门店（合计＝三家店），所有报表跟着变。数都来自录入本（A083-1_录入本.xlsx，要放在同一个资料夹；打开时选「更新链接」）。'
             '左边是各店本月、本年的主要数字，右边是要处理的问题（红色＝要改）。各表怎么算见「使用说明」。', 'J', height=48)
    widths(ws, {'A': 28, 'B': 14, 'C': 12, 'D': 14, 'E': 14, 'F': 14, 'G': 3, 'H': 40, 'I': 14, 'J': 3})
    plain(ws, 4, 'A', '年份 →')
    plain(ws, 4, 'C', '月份 →')
    plain(ws, 4, 'E', '门店 →')
    for ref_ in ('B4', 'D4', 'F4'):
        ws[ref_].alignment = Alignment(horizontal='center', vertical='center')
    c = ws.cell(3, 1, f'=IFERROR(IF(N({r.at(JC, "$C$" + str(SET["open"]))})>0,"✔ 录入本已连上","✘ 开账日期没填"),"✘ 录入本没连上：先打开录入本，再点「更新链接」")')
    c.font = F_WARN
    ws.merge_cells('A3:D3')
    c = ws.cell(3, 5, '=公司名称')
    c.font = F_SECTION
    lr, bs, jy, kc = ROWS['lr'], ROWS['bs'], ROWS['jy'], ROWS['kc_total']
    heads(ws, 6, 'A', ['主要数字'])
    store_heads(ws, 6, ['B', 'C', 'D', 'E'])
    L_ = lambda key: (lambda j: f"='{LR}'!{STC[j]}{lr[key]}")
    Ly = lambda key: (lambda j: f"='{LR}'!{STY[j]}{lr[key]}")
    B_ = lambda key: (lambda j: f"='{BSH}'!{STC[j]}{bs[key]}")
    vd = VDc.nm
    stock_k = lambda j: (f'=SUMPRODUCT(({vd("stockM")}=1)*({vd("st")}={j + 1}))' if j < N_ST else f'=SUMPRODUCT({vd("stockM")})')
    age_k = lambda j: (f'=SUMPRODUCT(({vd("stockM")}=1)*({vd("age")}>库龄2)' + (f'*({vd("st")}={j + 1}))' if j < N_ST else ')'))
    kp = [('本月新车销量（台）', L_('units'), INT), ('本月新车收入', L_('car_rev'), MONEY), ('本月新车毛利（含返利）', L_('gp_car'), MONEY),
          ('本月单车综合毛利', lambda j: f"='{LR}'!{STC[j]}{lr['unit_gp']}", MONEY), ('本月配套毛利（含返佣）', L_('gp_pt'), MONEY),
          ('本月售后台次', L_('sh_cnt'), INT), ('本月售后收入', L_('sh_rev'), MONEY), ('本月售后毛利', L_('gp_sh'), MONEY),
          ('本月期间费用', L_('opex'), MONEY), ('本月利润', L_('profit'), MONEY), ('本年利润', Ly('profit'), MONEY),
          ('货币资金（月末）', B_('cash'), MONEY), ('整车库存（台）', stock_k, INT), ('整车库存（金额）', B_('inv_car'), MONEY),
          ('库龄超预警天数（台）', age_k, INT), ('融资借款余额', B_('loan'), MONEY), ('应收账款', B_('ar'), MONEY), ('应付账款', B_('ap'), MONEY),
          ('本年售后满足率', lambda j: f"='{JY}'!{STY[j]}{jy['sat']}", PCT)]
    for i, (lab, f, fmt) in enumerate(kp):
        rr = 7 + i
        bold = lab in ('本月利润', '本年利润')
        (total if bold else plain)(ws, rr, 'A', lab)
        for j, c_ in enumerate('BCDE'):
            (total if bold else auto)(ws, rr, c_, f(j), fmt)
    cf_bad(ws, 'B16:E17', 'N(B16)<0')
    ROWS['home_kpi0'] = 7
    ROWS['home_kpi'] = [x[0] for x in kp]
    # checks
    heads(ws, 6, 'H', ['要处理的问题', '数量／金额'])
    X = r.X
    tips = [(CX, CXc['tip'], R0, CX1, '车型品牌（车型）'), (CX, BRc['tip'], BR0, BR1, '车型品牌（品牌）'), (LB, LBc['tip'], R0, LB1, '收支类别'),
            (WL, WLc['tip'], R0, WL1, '往来单位'), (QW, QWc['tip'], R0, QW1, '期初往来'), (ZJ, ZJc['tip'], R0, ZJ1, '资金台帐'),
            (VH, VHc['tip'], R0, VH1, '车辆台账'), (XS, XSc['tip'], R0, XS1, '销售出库'), (PT, PTc['tip'], R0, PT1, '配套业务'),
            (SH, SHc['tip'], R0, SH1, '售后结算'), (PJ, PJc['tip'], R0, PJ1, '配件入库'), (PD, PDc['tip'], R0, PD1, '配件盘点'),
            (FL, FLc['tip'], R0, FL1, '返利登记'), (FY, FYc['tip'], R0, FY1, '运营费用'), (GD, GDc['tip'], R0, GD1, '固定资产'),
            (TX, TXc['tip'], R0, TX1, '长期待摊')]
    bsck, cf = ROWS['bs_check'], ROWS['cf']
    kc_first = ROWS['kc_first']
    vh = r.vh
    checks = [('资产负债表核对（期末，三家店）应为 0', f"=ABS('{BSH}'!C{bsck})+ABS('{BSH}'!D{bsck})+ABS('{BSH}'!E{bsck})", MONEY),
              ('资产负债表核对（年初，三家店）应为 0', f"=ABS('{BSH}'!G{bsck})+ABS('{BSH}'!H{bsck})+ABS('{BSH}'!I{bsck})", MONEY),
              ('现金流量表核对（应为 0）', f"=ABS('{CFS}'!F{cf['check']})+ABS('{CFS}'!J{cf['check']})", MONEY),
              ('待查金额（期末，三家店）', f"='{BSH}'!F{bs['or_dc']}+'{BSH}'!F{bs['op_dc']}", MONEY),
              ('融资月底前到期还没还完（台）', f'=SUMPRODUCT(({vd("stockM")}=1)*({vh("fin_left")}>0.005)*ISNUMBER({vh("due")})*({vh("due")}<=月末))', INT),
              ('库龄超过预警天数（台）', f'=SUMPRODUCT(({vd("stockM")}=1)*({vd("age")}>库龄2))', INT),
              ('资金流向核对（应为 0）', f"=ABS('{ZY}'!F{ROWS['zy_flow_check']})", MONEY),
              ('资金账户名称重复', '=SUMPRODUCT((zy_name<>"")*(zy_first=0))', INT)]
    for sh_, cl, a_, b_, lab in tips:
        rg = f'{X(sh_)}${cl}${a_}:${cl}${b_}'
        checks.append((f'{lab}：要改的（红色问题提示）', f'=SUMPRODUCT(({rg}<>"")*(LEFT({rg},2)<>"注意")*(LEFT({rg},1)<>"（"))', INT))
    rr = 7
    for lab, f, fmt in checks:
        plain(ws, rr, 'H', lab)
        auto(ws, rr, 'I', f, fmt)
        cf_bad(ws, f'I{rr}', f'ABS(N(I{rr}))>=0.005')
        rr += 1
    plain(ws, rr, 'H', '开账日期')
    auto(ws, rr, 'I', '=IF(开账日=0,"没填",IF(选年<YEAR(开账日),"首页年份早于开账",TEXT(开账日,"yyyy-mm-dd")))')
    cf_bad(ws, f'I{rr}', f'OR(I{rr}="没填",I{rr}="首页年份早于开账")')
    ROWS['home_checks'] = (7, rr)
    # sheet list
    r0 = max(rr, 7 + len(kp)) + 2
    heads(ws, r0, 'A', ['报表', '内容'])
    ws.merge_cells(f'B{r0}:E{r0}')
    desc = [(LR, '三家店的收入、成本、毛利、费用、利润（本月、本年）'), (MR, '首页门店按月的利润表'), (BSH, '三家店的资产负债表（期末、年初）'),
            (CFS, '三家店的现金流量表（本月、本年）'), (DCH, '每台卖出去的车：毛利、返利、配套、净利、保本售价、未收款'),
            (KCB, '月末在库的车：库龄、融资、到期提醒，按品牌、库龄汇总'), (XF, '按品牌、车型、销售顾问、月份的销量和毛利'),
            (SF, '按维修类型的台次、产值、毛利，按月的售后满足率'), (JY, '销售部、售后部损益，保本台量、售后满足率'),
            (CJ, '每个品牌的厂家：车款、融资代付、返利计提兑现、保证金'), (WDV, '每个往来单位的余额和本年发生，选单位看收付款'),
            (ZY, '每个账户的钱属于哪家店，本月资金流向'), (FYF, '费用项目×月份、三家店对比、按部门'), (ZJT, '固定资产、长期待摊、试驾车折旧明细'),
            (CXQ, '资金台帐按条件列出'), (SM, '怎么录、怎么算、报表怎么连动')]
    for i, (sh_, d) in enumerate(desc):
        rr = r0 + 1 + i
        c = ws.cell(rr, 1, sh_)
        c.hyperlink = f"#'{sh_}'!A1"
        c.font = F_LINK
        c.border = BORDER
        plain(ws, rr, 'B', d)
        ws.merge_cells(f'B{rr}:E{rr}')
    ws.freeze_panes = 'A5'
