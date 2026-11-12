"""Build A079-2_报表本.xlsx sheets (ext=True: '[1]Sheet' links to the entry book; ext=False: local refs for testing).
Every figure is computed from the entry book; each row of the entry book belongs to one store (or is split by weights), so
every report can be shown per store: 利润表 and 资产负债表 show the three stores and 合计 side by side, the others follow 首页 门店."""
from openpyxl.styles import Alignment, Font, Border
from openpyxl.formatting.rule import FormulaRule
from rbase79 import *
from ledger79 import (build_qd, build_kd, build_ad, build_wd, build_md, MDc, md_col, qd_col, qd_rng, qd_month_sum, kd_row, KDL, ADc, WDc,
                      EXPK, INCK, st, sel_sum, sel_store)
import guide79

STC = ['C', 'D', 'E', 'F']              # 本月 / 期末 columns: 店1..店3, 合计
STY = ['G', 'H', 'I', 'J']              # 本年 / 年初 columns
N_SHOW_WL, N_SHOW_LY, N_SHOW_EMP, N_SHOW_AD, N_SHOW_CX = 200, 80, 40, 120, 300
N_GYD = 30


def build_report(wb, ext):
    NAMES.clear()
    ROWS.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    home_names(s[HOME], r)
    build_qd(s[QD], r)
    build_kd(s[KD], r)
    build_ad(s[AD], r)
    build_wd(s[WD], r)
    build_md(s[MD], r)
    _zy(s[ZY], r)
    _lr(s[LR])
    _mr(s[MR])
    _bs(s[BSH], r)
    _qdv(s[QD_V], r)
    _ysf(s[YSF])
    _cxd_and_lists(s, r)
    _fyf(s[FYF])
    _lym(s[LYM])
    _jxc(s[JXC])
    _dbs(s[DBS], r)
    _zjt(s[ZJT])
    guide79.build_guide(s[SM])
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


# ===================================================================================== 利润表 / 月度利润
PL_LINES = [('sec', '一、营业收入'), ('pos', '收银销售收入（含联营商品）'), ('ly_net', '减：联营结算款（净额法才有）'),
            ('oth_biz', '供应商费用收入（新品、堆头、节庆等）'), ('rev', '营业收入合计', 'total'),
            ('sec', '二、营业成本'), ('cogs', '普通商品销售成本'), ('ly_cost', '联营商品结算成本（总额法）'), ('rebate', '减：供应商返利、负毛利冲平'),
            ('cost', '营业成本合计', 'total'), ('gross', '三、营业毛利', 'total'),
            ('sec', '四、费用'), ('loss', '商品报损（损耗）'), ('count', '盘亏（盘盈为负）及库存调整'), ('use', '商品领用（领用出库的成本）'),
            ('disc', '销售折扣（积分抵扣等）')] + \
           [(k, None) for k in EXPK] + [('exp_x', '其他费用类别（超出上面的）'), ('fee', '支付手续费（收银到账扣的）'), ('cut', '减：供应商承担的费用（水电等）'),
                                       ('dep', '固定资产折旧'), ('amort', '长期待摊费用摊销'), ('opex', '费用合计', 'total'),
                                       ('op', '五、经营利润（毛利－费用）', 'total'), ('sec', '六、其他收支')] + \
           [(k, None) for k in INCK] + [('inc_x', '其他收入类别（超出上面的）'), ('oinc', '供应商付款抹零等'), ('disp', '资产处置损益'),
                                       ('other', '其他收支合计', 'total'), ('profit', '七、利润', 'total'),
                                       ('sec', '参考（不重复计入）'), ('ly_sales', '其中：联营商品销售额'), ('ly_ret', '　　　联营结算款（返还给专柜）'),
                                       ('self_sales', '　　　自营商品销售额')]


def cf_hide_blank(ws, rr, last_col, label_col='A'):
    """a spare 收支类别 line (no category yet) looks like an empty row"""
    ws.conditional_formatting.add(f'{label_col}{rr}:{last_col}{rr}', FormulaRule(formula=[f'${label_col}${rr}=""'], font=Font(color='FFFFFFFF'),
                                                                              fill=fill('FFFFFFFF'), border=Border()))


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
    note(ws, '收入：收银汇总的销售（营业收入＝各付款方式－零钱包存入＝实际销售－抹零），联营商品按「基础资料」的总额法（收银全额算收入、返还算成本）或净额法；供应商费用收入来自供应商对账的扣款。'
             '成本：普通商品销售成本＝月初库存＋进货＋调入－调出－损耗＋盘盈盘亏±库存调整－领用－月末库存（月末库存有登记就按登记，没有按预估毛利率或进货即成本）；联营结算成本＝联营结算的返还金额。'
             '费用：商品损耗、盘亏（盘盈为负）及库存调整、商品领用（各店领用出库的成本）、资金流水和挂账登记里的费用类别（公共的按分摊权重分）、收银到账的手续费、折旧摊销。', 'K', height=72)
    widths(ws, {'A': 36, 'B': 2, 'K': 9})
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
        for k in range(1, N_ST + 1):
            p(ws, rr, STC[k - 1], f'={md_month(key, k)}', MONEY)
            p(ws, rr, STY[k - 1], f'=SUM({md_block(key, k)})', MONEY)
        p(ws, rr, STC[N_ST], f'=SUM(C{rr}:E{rr})', MONEY)
        p(ws, rr, STY[N_ST], f'=SUM(G{rr}:I{rr})', MONEY)
    rows = pl_rows(ws, put)
    for key, rr in rows.items():
        auto(ws, rr, 'K', f'=IF(N($J${rows["rev"]})=0,"",J{rr}/$J${rows["rev"]})', PCT)
    pr = rows['profit']
    cf_bad(ws, f'C{pr}:J{pr}', f'N(C{pr})<0')
    ROWS['lr'] = rows


def _mr(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 月度利润（首页选的门店，合计＝三家店；按月）', 'O')
    note(ws, '跟利润表同样的项目，按月排开，看首页选的门店（选「合计」看三家店加起来）。首页月份以后的月份不显示。', 'O', height=30)
    widths(ws, {'A': 36, 'B': 2, 'O': 14})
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
        r_ = MDc[key]
        for m in range(1, 13):
            cl = CL(2 + m)
            allst = '+'.join(f"'{MD}'!{md_col(k, m)}{r_}" for k in range(1, N_ST + 1))
            one = f"INDEX('{MD}'!${md_col(1, m)}${r_}:${md_col(N_ST, 12)}${r_},(选店序-1)*12+1)"
            p(ws, rr, cl, f'=IF({m}>选月,"",IF(选店序=0,{allst},{one}))', MONEY)
        p(ws, rr, 'O', f'=SUM(C{rr}:N{rr})', MONEY)
    ROWS['mr'] = pl_rows(ws, put, last_col='O')


# ===================================================================================== 资金余额表
ZY0 = 6


def _zy(ws, r):
    zj, acc = r.zj, r.acc
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 资金余额表（每个账户的余额按店分开；资金流向）', 'M')
    note(ws, '每个账户月末的钱属于哪家店（几家店共用一张卡时，按每笔流水的门店分开；公共的按分摊权重分）。本月收入、支出不含内部转账。'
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
    for c_ in 'CDEFGL':
        auto(ws, t + 1, c_, f'=SUMIFS({c_}{ZY0}:{c_}{last},$B${ZY0}:$B${last},"<>个人代付")', MONEY)
        auto(ws, t + 2, c_, f'=SUMIFS({c_}{ZY0}:{c_}{last},$B${ZY0}:$B${last},"个人代付")', MONEY)
    cf_bad(ws, f'C{t + 1}:F{t + 1}', f'C{t + 1}<-0.005')
    plain(ws, t + 3, 'A', '几家店共用的账户，每家店的那一栏是负数＝这家店用了别家店的钱（合计不是负数就没关系；要在店和店之间结算，记内部转账并填对方门店）')
    ws[f'A{t + 3}'].font = F_NOTE
    ws.merge_cells(f'A{t + 3}:M{t + 3}')
    for c_ in 'OPQU':
        ws.column_dimensions[c_].hidden = True
    for c_ in 'RST':
        ws.column_dimensions[c_].hidden = True
    rg = lambda c_: f"'{ZY}'!${c_}${ZY0}:${c_}${last}"
    nm('zy_type', rg('B'))
    nm('zy_name', rg('A'))
    nm('zy_first', rg('U'))
    for k in range(1, N_ST + 1):
        nm(f'zy_bal{k}M', rg(STC[k - 1]))
        nm(f'zy_bal{k}A', rg(hid[('A', k)]))
    ROWS['zy_total'] = t
    # 资金流向（本月，按类型，每家店）
    r0 = t + 5
    section(ws, r0, '本月资金流向（收入为正、支出为负；按收支类别的类型）')
    heads(ws, r0 + 1, 'A', ['类型', ''])
    store_heads(ws, r0 + 1, ['C', 'D', 'E', 'F'])
    types = ['收银到账', '收入', '费用', '付款', '收款', '预收款', '资产购置', '资产处置', '借入', '还款', '往来', '股东投入', '分红', '待查']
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
        auto(ws, rr, STC[k - 1], f'=SUMIFS({zj("a" + str(k))},{zj("type")},"内部转账",{zj("ym")},本月)'
                                f'-SUMIFS({zj("a" + str(k))},{zj("type")},"内部转账",{zj("pst")},0,{zj("peer_ok")},1,{zj("ym")},本月)'
                                f'-SUMIFS({zj("net")},{zj("type")},"内部转账",{zj("pst")},{k},{zj("peer_ok")},1,{zj("ym")},本月)', MONEY)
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


# ===================================================================================== 资产负债表
def _bs(ws, r):
    zj, sk, db = r.zj, r.sk, r.db
    a, w = ADc.nm, WDc.nm
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 资产负债表（三家店分开；期末＝首页月份的月末，年初＝上年末，开账那年＝开账时）', 'J')
    note(ws, '全部按录入本自动算。货币资金＝每个账户属于这家店的钱（个人代付账户除外）；待到账营业款＝收银了还没到账的（到账的渠道）；应收、应付按每个往来单位分正负；'
             '库存商品＝进销存的月末库存；内部往来＝店间调拨的成本、店间结算（合计栏互相抵掉）；未分配利润＝开账倒算＋以前年度利润＋本年利润－分红。右边是计算明细，最下面核对应为 0。', 'J', height=60)
    widths(ws, {'A': 32, 'B': 2, 'L': 34})
    for c_ in STC + STY + ['M', 'N', 'O', 'P', 'Q', 'R']:
        ws.column_dimensions[c_].width = 13.5
    ws.freeze_panes = 'C5'
    ws.merge_cells('C3:F3'); ws.merge_cells('G3:J3')
    head(ws, 3, 'C', '="期末（"&TEXT(月末,"yyyy-mm-dd")&"）"')
    head(ws, 3, 'G', '="年初（"&选年&"年初）"')
    head(ws, 4, 'A', '项目')
    store_heads(ws, 4, STC)
    store_heads(ws, 4, STY)
    # 计算明细 M..R: 期末 店1..3, 年初 店1..3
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
    pos_cum = lambda k, d, mode: (f'SUMPRODUCT((qd_mode="{mode}")*{qd_rng(k, 12)})' if d == 'A'
                                  else f'SUMPRODUCT((qd_mode="{mode}")*({qd_rng(k, 13)}+{qd_month_sum(k)}))')
    arr_cum = lambda k, d: (f'SUM({qd_rng(k, 14)})' if d == 'A' else f'SUM({qd_rng(k, 15)})+SUM({qd_rng(k, 16)})')
    hv('cash', '货币资金（非个人代付账户）', lambda k, d: f'SUMIFS(zy_bal{k}{d},zy_type,"<>个人代付")')
    hv('df_pos', '个人代付账户：他欠公司', lambda k, d: f'SUMIFS(zy_bal{k}{d},zy_type,"个人代付",zy_bal{k}{d},">0")')
    hv('df_neg', '个人代付账户：公司欠他', lambda k, d: f'-SUMIFS(zy_bal{k}{d},zy_type,"个人代付",zy_bal{k}{d},"<0")')
    hv('pend', '待到账营业款（期初＋到账渠道收银－已到账）', lambda k, d: f'N({qc("待到账营业款", k)})+{pos_cum(k, d, "到账")}-({arr_cum(k, d)})')
    for t, lab in (('ar', '应收'), ('ap', '应付'), ('ot', '其他往来')):
        hv(f'{t}_pos', f'{lab}（按单位，正数）', lambda k, d, t=t: f'SUMIF({w(f"{t}{k}{d}")},">0")')
        hv(f'{t}_neg', f'{lab}（按单位，负数取正）', lambda k, d, t=t: f'-SUMIF({w(f"{t}{k}{d}")},"<0")')
    hv('inv', '库存商品（进销存月末）', lambda k, d: (f"'{KD}'!${KDL['end']}${kd_row(k, 0)}" if d == 'A' else
                                                    f"INDEX('{KD}'!${KDL['end']}${kd_row(k, 0)}:${KDL['end']}${kd_row(k, 12)},选月+1)"))
    held = lambda d: a('held' + d)
    cum = lambda d: a('cum' + d)
    hv('fa_cost', '固定资产原值', lambda k, d: f'SUMPRODUCT(({a("kind")}=1)*{held(d)}*{a("p" + str(k))}*{a("cost")})')
    hv('fa_acc', '累计折旧', lambda k, d: f'SUMPRODUCT(({a("kind")}=1)*{held(d)}*{a("p" + str(k))}*{cum(d)})')
    hv('tx_net', '长期待摊费用（未摊完的）', lambda k, d: f'SUMPRODUCT(({a("kind")}=2)*{held(d)}*{a("p" + str(k))}*({a("cost")}-{cum(d)}))')
    hv('clear', '开账后的资产：原值－已付（正＝应付，负＝预付）', lambda k, d: f'SUMPRODUCT({a("p" + str(k))}*{a("new" + d)})+{zs(k, "资产购置", d)}')
    hv('disp', '资产处置款没收完的（负＝多收了）', lambda k, d: f'SUMPRODUCT({a("p" + str(k))}*{a("disp" + d)})-{zs(k, "资产处置", d)}')
    hv('loan', '借款（期初＋借入－还款）', lambda k, d: f'N({qc("短期借款", k)})+{zs(k, "借入", d)}+{zs(k, "还款", d)}')
    hv('prep', '储值卡、零钱包、购物券余额', lambda k, d: (f'N({qc("预收账款-储值卡", k)})+N({qc("预收账款-零钱包", k)})+N({qc("预收账款-购物券", k)})'
                                                    f'+SUMIFS({sk("wallet_in")},{sk("store")},店名{k},{sk("ym")},{X(d)})'
                                                    f'+SUMIFS({sk("topup")},{sk("store")},店名{k},{sk("ym")},{X(d)})+{zs(k, "预收款", d)}-{pos_cum(k, d, "冲预收")}'))
    hv('cap', '实收资本（期初＋股东投入）', lambda k, d: f'N({qc("实收资本", k)})+{zs(k, "股东投入", d)}')
    hv('div', '分红／股东取款（累计）', lambda k, d: f'-{zs(k, "分红", d)}')
    hv('ic', '内部往来（正＝其他店欠本店）', lambda k, d: (f'SUMIFS({db("val")},{db("out_u")},店名{k},{db("ym")},{X(d)},{db("use")},1)'
                                                  f'-SUMIFS({db("val")},{db("in_u")},店名{k},{db("ym")},{X(d)},{db("use")},1)'
                                                  f'-SUMIFS({zj("a" + str(k))},{zj("type")},"内部转账",{zj("pst")},">0",{zj("peer_ok")},1,{zj("ym")},{X(d)})'
                                                  f'+SUMIFS({zj("net")},{zj("type")},"内部转账",{zj("pst")},{k},{zj("peer_ok")},1,{zj("ym")},{X(d)})'))
    hv('dc_cash', '待查：资金流水类别没选或不对', lambda k, d: f'-{zs(k, "待查", d)}')
    hv('dc_tr', '待查：内部转账对方账户没填或不对', lambda k, d: f'-SUMIFS({zj("a" + str(k))},{zj("type")},"内部转账",{zj("peer_ok")},0,{zj("ym")},{X(d)})')
    hv('dc_party', '待查：往来单位没选或不在表里', lambda k, d: f'u_ar{k}{d}-u_ap{k}{d}+u_ot{k}{d}')
    all_cum = lambda k, d: (f'SUM({qd_rng(k, 12)})' if d == 'A' else f'SUM({qd_rng(k, 13)})+SUMPRODUCT({qd_month_sum(k)})')
    hv('dc_mode', '待查：收银渠道的处理方式没选', lambda k, d: f'{all_cum(k, d)}-' + '-'.join(pos_cum(k, d, m_) for m_ in CH_MODES))
    hv('dc', '待查合计（正＝其他应收，负＝其他应付）', lambda k, d: '+'.join(f'{HC[(d, k)]}{H[x]}' for x in ('dc_cash', 'dc_tr', 'dc_party', 'dc_mode')))
    for item, key in (('预付账款', 'qc_pre'), ('其他应收款', 'qc_or'), ('应付职工薪酬', 'qc_wage'), ('应交税费', 'qc_tax'), ('其他应付款', 'qc_op')):
        hv(key, f'期初余额：{item}', lambda k, d, item=item: f'N({qc(item, k)})')
    re_open = lambda k: r.at(QC, f'${"JKL"[k - 1]}${QC_RE}')
    hv('re_open', '未分配利润：开账倒算', lambda k, d: f'N({re_open(k)})')
    hv('re_prev', '　　以前年度利润（开账到上年末）', lambda k, d: f"'{MD}'!{md_col(k, 'pre')}{MDc['profit']}")
    hv('re_year', '　　本年利润（1～首页月份）', lambda k, d: (f'SUM({md_block("profit", k)})' if d == 'M' else '0'))
    hv('re', '未分配利润', lambda k, d: f'{HC[(d, k)]}{H["re_open"]}+{HC[(d, k)]}{H["re_prev"]}+{HC[(d, k)]}{H["re_year"]}-{HC[(d, k)]}{H["div"]}')
    # the statement
    L = []
    hx = lambda key, k, d: f'{HC[(d, k)]}{H[key]}'
    L.append(('sec', '资产'))
    L.append(('cash', '货币资金', lambda k, d: hx('cash', k, d)))
    L.append(('pend', '待到账营业款', lambda k, d: hx('pend', k, d)))
    L.append(('ar', '应收账款', lambda k, d: hx('ar_pos', k, d)))
    L.append(('pre', '预付账款', lambda k, d: f'{hx("ap_neg", k, d)}+{hx("qc_pre", k, d)}'))
    L.append(('or', '其他应收款', lambda k, d: f'{hx("ot_pos", k, d)}+{hx("df_pos", k, d)}+MAX(0,{hx("disp", k, d)})+MAX(0,{hx("dc", k, d)})+{hx("qc_or", k, d)}'))
    L.append(('or_dc', '　其中：待查（请处理）', lambda k, d: f'MAX(0,{hx("dc", k, d)})', 'info'))
    L.append(('ic_a', '内部往来（其他店欠本店）', lambda k, d: f'MAX(0,{hx("ic", k, d)})', 'ic'))
    L.append(('inv', '存货（库存商品）', lambda k, d: hx('inv', k, d)))
    L.append(('ca', '流动资产合计', ['cash', 'pend', 'ar', 'pre', 'or', 'ic_a', 'inv'], 'total'))
    L.append(('fa_cost', '固定资产原值', lambda k, d: hx('fa_cost', k, d)))
    L.append(('fa_acc', '减：累计折旧', lambda k, d: hx('fa_acc', k, d)))
    L.append(('fa_net', '固定资产净值', ['fa_cost', '-fa_acc'], 'total2'))
    L.append(('tx', '长期待摊费用', lambda k, d: hx('tx_net', k, d)))
    L.append(('fa_pre', '预付设备款', lambda k, d: f'MAX(0,-{hx("clear", k, d)})'))
    L.append(('nca', '非流动资产合计', ['fa_net', 'tx', 'fa_pre'], 'total'))
    L.append(('assets', '资产总计', ['ca', 'nca'], 'total'))
    L.append(('sec', '负债和所有者权益'))
    L.append(('loan', '短期借款', lambda k, d: hx('loan', k, d)))
    L.append(('ap', '应付账款', lambda k, d: hx('ap_pos', k, d)))
    L.append(('adv', '预收账款（含储值卡、零钱包、购物券）', lambda k, d: f'{hx("ar_neg", k, d)}+{hx("prep", k, d)}'))
    L.append(('wage', '应付职工薪酬', lambda k, d: hx('qc_wage', k, d)))
    L.append(('tax', '应交税费', lambda k, d: hx('qc_tax', k, d)))
    L.append(('op', '其他应付款', lambda k, d: f'{hx("ot_neg", k, d)}+{hx("df_neg", k, d)}+MAX(0,-{hx("disp", k, d)})+MAX(0,-{hx("dc", k, d)})+{hx("qc_op", k, d)}'))
    L.append(('op_dc', '　其中：待查（请处理）', lambda k, d: f'MAX(0,-{hx("dc", k, d)})', 'info'))
    L.append(('fa_ap', '应付设备款', lambda k, d: f'MAX(0,{hx("clear", k, d)})'))
    L.append(('ic_l', '内部往来（本店欠其他店）', lambda k, d: f'MAX(0,-{hx("ic", k, d)})', 'ic'))
    L.append(('liab', '负债合计', ['loan', 'ap', 'adv', 'wage', 'tax', 'op', 'fa_ap', 'ic_l'], 'total'))
    L.append(('cap', '实收资本', lambda k, d: hx('cap', k, d)))
    L.append(('re', '未分配利润', lambda k, d: hx('re', k, d)))
    L.append(('eq', '所有者权益合计', ['cap', 're'], 'total'))
    L.append(('le', '负债和所有者权益总计', ['liab', 'eq'], 'total'))
    rows = {}
    rr = 5
    for item in L:
        key = item[0]
        if key == 'sec':
            ws.cell(rr, 1, item[1]).font = F_SECTION
            rr += 1
            continue
        rows[key] = rr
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


# ===================================================================================== 收银到账核对
def _qdv(ws, r):
    zj, sk = r.zj, r.sk
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 收银到账核对（每个结算渠道：应到账、已到账、手续费、未到账；首页选的门店）', 'Q')
    note(ws, '应到账＝收银汇总按渠道的金额（到账渠道）；已到账＝资金流水「收银到账」的实收＋手续费（没选门店的按营业日期各店的收银分）；未到账＝还在路上的（月末一般是最后一两天的）。'
             '未到账跟预计手续费差不多＝手续费没记，请在到账那笔填手续费；差很多＝漏记到账或渠道选错。储值卡、零钱包、购物券、积分、赊账不用到账。下面是本月每天的应到、实到。', 'Q', height=60)
    widths(ws, {'A': 10, 'B': 8, 'C': 7, 'D': 13, 'E': 13, 'F': 13, 'G': 11, 'H': 13, 'I': 11, 'J': 2, 'K': 10, 'L': 13, 'M': 13, 'N': 13, 'O': 13})
    ws.freeze_panes = 'A5'
    c = ws.cell(3, 1, '="门店："&选店&"　　"&月份名')
    c.font = F_SECTION
    heads(ws, 4, 'A', ['渠道', '处理方式', '费率', '月初未到账', '本月应到账', '本月已到账\n(含手续费)', '其中手续费', '月末未到账', '预计手续费'], height=36)
    r0 = 5

    def pick(j):
        one = lambda k: f'INDEX({qd_rng(k, j)},$K{{rr}})'
        return one
    for i in range(1, N_CH + 1):
        rr = r0 + i - 1
        helper(ws, rr, 'K', i, INT)
        plain(ws, rr, 'A', f'=INDEX(qd_name,{i})')
        plain(ws, rr, 'B', f'=INDEX(qd_mode,{i})')
        plain(ws, rr, 'C', f'=INDEX(qd_rate,{i})', '0.00%')

        def sel(j_or_fn):
            parts = [(j_or_fn(k) if callable(j_or_fn) else f'INDEX({qd_rng(k, j_or_fn)},{i})') for k in range(1, N_ST + 1)]
            return f'IF(选店序=0,{"+".join(parts)},CHOOSE(MAX(1,选店序),{",".join(parts)}))'
        to = f'(INDEX(qd_mode,{i})="到账")'
        auto(ws, rr, 'D', f'={to}*{sel(13)}-{sel(15)}', MONEY)
        auto(ws, rr, 'E', '=' + sel(lambda k: f'INDEX({qd_month_sum(k)},{i})'), MONEY)
        auto(ws, rr, 'F', '=' + sel(16), MONEY)
        auto(ws, rr, 'G', '=' + sel(17), MONEY)
        auto(ws, rr, 'H', f'=D{rr}+{to}*E{rr}-F{rr}', MONEY)
        auto(ws, rr, 'I', f'=IF({to},E{rr}*C{rr},0)', MONEY)
    # 开账时待到账（期初余额，不分渠道）
    ro = r0 + N_CH
    qc_pend = lambda k: f"N({r.at(QC, '$' + 'CDE'[k - 1] + '$' + str(QC0 + [x[0] for x in QC_ITEMS].index('待到账营业款')))})"
    plain(ws, ro, 'A', '开账时待到账（期初余额，不分渠道）')
    ws.merge_cells(f'A{ro}:C{ro}')
    sel_qc = f'IF(选店序=0,{"+".join(qc_pend(k) for k in range(1, N_ST + 1))},CHOOSE(MAX(1,选店序),{",".join(qc_pend(k) for k in range(1, N_ST + 1))}))'
    auto(ws, ro, 'D', '=' + sel_qc, MONEY)
    for c_ in 'EFGI':
        auto(ws, ro, c_, 0, MONEY)
    auto(ws, ro, 'H', f'=D{ro}', MONEY)
    last = ro
    t = last + 1
    total(ws, t, 'A', '合计'); total(ws, t, 'B'); total(ws, t, 'C')
    for c_ in 'DEFGHI':
        total(ws, t, c_, f'=SUM({c_}{r0}:{c_}{last})', MONEY)
    ws.column_dimensions['K'].hidden = True
    ROWS['qdv_total'] = t
    ROWS['qdv_first'] = r0
    # 各店月末未到账
    r1 = t + 2
    section(ws, r1, '各店月末未到账（到账的渠道）')
    head(ws, r1 + 1, 'A', '渠道')
    store_heads(ws, r1 + 1, ['B', 'C', 'D', 'E'])
    ws.column_dimensions['B'].width = 12
    for i in range(1, N_CH + 1):
        rr = r1 + 1 + i
        plain(ws, rr, 'A', f'=INDEX(qd_name,{i})')
        for k in range(1, N_ST + 1):
            pos = f'(INDEX(qd_mode,{i})="到账")*(INDEX({qd_rng(k, 13)},{i})+INDEX({qd_month_sum(k)},{i}))'
            auto(ws, rr, 'BCD'[k - 1], f'={pos}-INDEX({qd_rng(k, 15)},{i})-INDEX({qd_rng(k, 16)},{i})', MONEY)
        auto(ws, rr, 'E', f'=SUM(B{rr}:D{rr})', MONEY)
    rr = r1 + 2 + N_CH
    plain(ws, rr, 'A', '开账时待到账（期初余额）')
    for k in range(1, N_ST + 1):
        auto(ws, rr, 'BCD'[k - 1], f'={qc_pend(k)}', MONEY)
    auto(ws, rr, 'E', f'=SUM(B{rr}:D{rr})', MONEY)
    rr += 1
    total(ws, rr, 'A', '合计（＝资产负债表待到账营业款）')
    for c_ in 'BCDE':
        total(ws, rr, c_, f'=SUM({c_}{r1 + 2}:{c_}{rr - 1})', MONEY)
    ROWS['qdv_store0'] = r1 + 2
    ROWS['qdv_store_total'] = rr
    # 每天：应到、实到（前 8 个渠道）
    r2 = rr + 2
    ROWS['qdv_daily0'] = r2 + 3
    section(ws, r2, '本月每天的应到（收银）、实到（资金流水收银到账，含手续费）')
    head(ws, r2 + 1, 'A', '日期')
    nch = 8
    for j in range(nch):
        c1, c2 = CL(2 + 2 * j), CL(3 + 2 * j)
        ws.merge_cells(f'{c1}{r2 + 1}:{c2}{r2 + 1}')
        head(ws, r2 + 1, c1, f'=INDEX(qd_name,{j + 1})')
        head(ws, r2 + 2, c1, '应到')
        head(ws, r2 + 2, c2, '实到')
    head(ws, r2 + 2, 'A', '')
    for d in range(1, 32):
        rr = r2 + 2 + d
        dt = f'(月初+{d - 1})'
        plain(ws, rr, 'A', f'=IF(DAY(月末)<{d},"",{dt})', 'mm-dd')
        for j in range(nch):
            g = sk(f'g{j + 1}')
            nmj = f'INDEX(qd_name,{j + 1})'
            pos1 = lambda k: f'SUMIFS({g},{sk("store")},店名{k},{sk("date")},{dt})'
            posall = f'SUMIFS({g},{sk("date")},{dt})'
            arr1 = lambda k: (f'SUMIFS({zj("a" + str(k))},{zj("type")},"收银到账",{zj("ch")},{nmj},{zj("date")},{dt})'
                              f'+SUMPRODUCT({zj("fee_n")},{zj("s" + str(k))},({zj("type")}="收银到账")*({zj("ch")}={nmj})*({zj("date")}={dt}))')
            arrall = (f'SUMIFS({zj("net")},{zj("type")},"收银到账",{zj("ch")},{nmj},{zj("date")},{dt})'
                      f'+SUMIFS({zj("fee_n")},{zj("type")},"收银到账",{zj("ch")},{nmj},{zj("date")},{dt})')
            plain(ws, rr, CL(2 + 2 * j), f'=IF($A{rr}="","",IF(选店序=0,{posall},CHOOSE(MAX(1,选店序),{",".join(pos1(k) for k in range(1, N_ST + 1))})))', MONEY)
            plain(ws, rr, CL(3 + 2 * j), f'=IF($A{rr}="","",IF(选店序=0,{arrall},CHOOSE(MAX(1,选店序),{",".join(arr1(k) for k in range(1, N_ST + 1))})))', MONEY)
    for j in range(2 * nch):
        ws.column_dimensions[CL(2 + j)].width = max(ws.column_dimensions[CL(2 + j)].width or 0, 11)


# ===================================================================================== 应收应付汇总
def _ysf(ws):
    w = WDc.nm
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 应收应付汇总（首页选的门店；本年＝1 月到首页月份）', 'P')
    note(ws, '应付＝期初应付＋进货（购销）＋联营结算返还＋漏录进货＋挂账费用－供应商对账扣款－付款；应收＝期初应收＋挂账收入＋收银赊账－收款；其他往来＝押金、借支、质保金等（正＝对方欠我们）。'
             '逾期＝期末应付减掉账期（往来单位填的天数）以内新增的，还剩的就是过了账期没付的。期末为负：应付为负＝预付，应收为负＝预收。只列有余额或本年有发生的单位。', 'P', height=60)
    widths(ws, {'A': 5, 'B': 26, 'C': 7, 'D': 7, 'E': 13, 'F': 13, 'G': 12, 'H': 13, 'I': 13, 'J': 12, 'K': 12, 'L': 12, 'M': 12, 'N': 12, 'O': 12, 'P': 3})
    ws.freeze_panes = 'C6'
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年1～"&选月&"月"')
    c.font = F_SECTION
    heads(ws, 4, 'A', ['序号', '单位', '类型', '经营方式', '应付年初', '本年增加', '本年扣款', '本年付款', '应付期末', '其中逾期', '应收年初', '本年增加',
                       '本年收款', '应收期末', '其他往来期末'], height=36)
    cols = [('E', 'sel_apA'), ('F', 'ap_add_y'), ('G', 'ap_ded_y'), ('H', 'ap_pay_y'), ('I', 'sel_apM'), ('J', 'overdue'), ('K', 'sel_arA'),
            ('L', 'ar_add_y'), ('M', 'ar_rec_y'), ('N', 'sel_arM'), ('O', 'sel_otM')]
    total(ws, 5, 'A', ''); total(ws, 5, 'B', '合计（往来单位表里的）'); total(ws, 5, 'C'); total(ws, 5, 'D')
    for c_, k in cols:
        total(ws, 5, c_, f'=SUM({w(k)})', MONEY)
    plain(ws, 6, 'B', '往来单位没选或不在表里（待查）')
    sel_u = lambda t, d: f'IF(选店序=0,{"+".join(f"u_{t}{k}{d}" for k in range(1, N_ST + 1))},CHOOSE(MAX(1,选店序),{",".join(f"u_{t}{k}{d}" for k in range(1, N_ST + 1))}))'
    for c_, t, d in (('E', 'ap', 'A'), ('I', 'ap', 'M'), ('K', 'ar', 'A'), ('N', 'ar', 'M'), ('O', 'ot', 'M')):
        auto(ws, 6, c_, '=' + sel_u(t, d), MONEY)
    cf_bad(ws, 'E6:O6', 'ABS(N(E6))>=0.01')
    S0 = 8
    for i in range(1, N_SHOW_WL + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'R', f'=IFERROR(MATCH({i},{w("cnt")},0),"")', INT)
        p_ = f'$R{rr}'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        for c_, k in (('B', 'name'), ('C', 'kind'), ('D', 'mode')):
            plain(ws, rr, c_, f'=IF({p_}="","",INDEX({w(k)},{p_})&"")')
        for c_, k in cols:
            plain(ws, rr, c_, f'=IF({p_}="","",INDEX({w(k)},{p_}))', MONEY)
    cf_bad(ws, f'J{S0}:J{S0 + N_SHOW_WL - 1}', f'N(J{S0})>0.005')
    ws.column_dimensions['R'].hidden = True
    ROWS['ysf_first'] = S0


# ===================================================================================== 查询底稿 + 供应商对账表 + 流水查询
def _cxd_and_lists(s, r):
    zj, jh, ly, dz = r.zj, r.jh, r.ly, r.dz
    cd = s[CD]
    cd['A1'] = '查询底稿（隐藏）：供应商对账表、流水查询要列的行（按选的单位、门店、月份）'
    heads(cd, 5, 'A', ['进货', '进货序', '', '联营', '联营序', '', '扣款', '扣款序', '', '付款', '付款序', '', '流水', '流水序'])
    # 供应商对账表 inputs (on its own sheet): 单位 B3, 起始月 D3, 截止月 F3
    g = s[GYD]
    g.sheet_properties.tabColor = TAB_PURPLE
    title(g, f'{CO} 供应商对账表（选供应商和月份；门店按首页）', 'N')
    note(g, '在 B3 选供应商（往来单位里的），起始月、截止月不填＝首页年份的 1 月到首页月份。期初应付＋本期进货、联营返还、漏录、挂账－本期扣款－本期付款＝期末应付；'
            '下面列进货、联营结算、对账扣款、付款明细（首页选的门店；合计＝三家店）。', 'N', height=48)
    widths(g, {'A': 6, 'B': 12, 'C': 12, 'D': 12, 'E': 12, 'F': 12, 'G': 12, 'H': 12, 'I': 12, 'J': 12, 'K': 12, 'L': 12, 'M': 12, 'N': 14})
    plain(g, 3, 'A', '供应商')
    inp(g, 3, 'B')
    g.merge_cells('B3:C3')
    plain(g, 3, 'D', '起始月'); inp(g, 3, 'E', None, INT)
    plain(g, 3, 'F', '截止月'); inp(g, 3, 'G', None, INT)
    dv_list(g, f"='{WD}'!${WDc['name']}${D0}:${WDc['name']}${D0 + WL1 - R0}", 'B3')
    dv_list(g, '1,2,3,4,5,6,7,8,9,10,11,12', 'E3')
    dv_list(g, '1,2,3,4,5,6,7,8,9,10,11,12', 'G3')
    for i, (n_, f) in enumerate((('对账单位', '=B3&""'), ('对账起', '=IF(ISNUMBER(E3),MAX(1,MIN(12,INT(E3))),1)'),
                                 ('对账止', '=IF(ISNUMBER(G3),MAX(1,MIN(选月,INT(G3))),选月)'), ('dz_ge', '=">="&(选年*100+对账起)'),
                                 ('dz_le', '="<="&(选年*100+对账止)'), ('dz_lt', '="<"&(选年*100+对账起)'))):
        helper(g, 1 + i, 'Z', f)
        nm(n_, f"'{GYD}'!$Z${1 + i}")
    g.column_dimensions['Z'].hidden = True
    c = g.cell(5, 1, '=公司名称&" 供应商对账　　供应商："&对账单位&"　　门店："&选店&"　　期间："&选年&"年"&对账起&"～"&对账止&"月"')
    c.font = F_SECTION
    g.merge_cells('A5:N5')
    heads(g, 6, 'A', ['', '期初应付', '本期进货', '联营返还', '漏录进货', '挂账', '本期扣款', '本期付款', '期末应付'])
    p = '对账单位'
    win = lambda rng: f'{rng},dz_ge,{rng},dz_le'
    before = lambda rng: f'{rng},dz_lt'
    vals = {
        'C': sel_sum(jh, f'{jh("sup")},{p},{win(jh("ym"))}'),
        'D': sel_store(ly('ret'), f'{ly("sup")},{p},{win(ly("ym"))}', ly('store')),
        'E': sel_store(r.kc('delta'), f'{r.kc("party")},{p},{r.kc("kind")},"漏录进货",{win(r.kc("ym"))}', r.kc('store')),
        'F': sel_sum(r.gz, f'{r.gz("party")},{p},{r.gz("type")},"费用",{win(r.gz("ym"))}'),
        'G': sel_store(dz('okt'), f'{dz("sup")},{p},{win(dz("ym"))}', dz('store')),
        'H': '-(' + sel_sum(zj, f'{zj("party")},{p},{zj("type")},"付款",{win(zj("ym"))}') + ')',
    }
    opening = ('IF(选店序=0,SUMIFS(' + r.qw('ap') + ',' + r.qw('party') + f',{p}),SUMIFS(' + r.qw('ap') + ',' + r.qw('party') + f',{p},' + r.qw('store') + ',选店))'
               + '+' + sel_sum(jh, f'{jh("sup")},{p},{before(jh("ym"))}')
               + '+' + sel_store(ly('ret'), f'{ly("sup")},{p},{before(ly("ym"))}', ly('store'))
               + '+' + sel_store(r.kc('delta'), f'{r.kc("party")},{p},{r.kc("kind")},"漏录进货",{before(r.kc("ym"))}', r.kc('store'))
               + '+' + sel_sum(r.gz, f'{r.gz("party")},{p},{r.gz("type")},"费用",{before(r.gz("ym"))}')
               + '-' + sel_store(dz('okt'), f'{dz("sup")},{p},{before(dz("ym"))}', dz('store'))
               + '+' + sel_sum(zj, f'{zj("party")},{p},{zj("type")},"付款",{before(zj("ym"))}'))
    plain(g, 7, 'A', '金额')
    total(g, 7, 'B', f'=IF({p}="",0,{opening})', MONEY)
    for c_, f in vals.items():
        total(g, 7, c_, f'=IF({p}="",0,{f})', MONEY)
    total(g, 7, 'I', '=B7+C7+D7+E7+F7-G7-H7', MONEY)
    ROWS['gyd_sum'] = 7
    plain(g, 8, 'A', '="核对：期末应付－应收应付汇总的期末＝"&TEXT(IF(对账止=选月,I7-SUMIFS(' + WDc.nm('sel_apM') + ',' + WDc.nm('name') + ',对账单位),0),"0.00")&"（截止月＝首页月份时应为 0）"')
    g['A8'].font = F_NOTE
    g.merge_cells('A8:N8')
    # flags in 查询底稿
    selamt = lambda pfx, er: f'IF(选店序=0,{pfx("a1")[0]}{er}+{pfx("a2")[0]}{er}+{pfx("a3")[0]}{er},CHOOSE(MAX(1,选店序),{pfx("a1")[0]}{er},{pfx("a2")[0]}{er},{pfx("a3")[0]}{er}))'
    X = r.X
    jhc = lambda k: (f"{X(JH)}{JHc[k]}", None)
    zjc = lambda k: (f"{X(ZJ)}{ZJc[k]}", None)
    stok = lambda store_cell: f'OR(选店序=0,{store_cell}=选店)'
    n_jh, n_ly, n_dz, n_zj = JH1 - R0 + 1, LY1 - R0 + 1, DZ1 - DZ0 + 1, ZJ1 - R0 + 1
    ymwin = lambda ymcell: f'AND({ymcell}>=选年*100+对账起,{ymcell}<=选年*100+对账止)'
    for i in range(max(n_jh, n_ly, n_dz, n_zj)):
        rr = D0 + i
        if i < n_jh:
            er = R0 + i
            jc_ = lambda k: f"{X(JH)}{JHc[k]}{er}"
            amt = f'IF(选店序=0,{jc_("a1")}+{jc_("a2")}+{jc_("a3")},CHOOSE(MAX(1,选店序),{jc_("a1")},{jc_("a2")},{jc_("a3")}))'
            helper(cd, rr, 'A', f'=IF(AND(对账单位<>"",{jc_("use")}=1,{jc_("sup")}=对账单位,{ymwin(jc_("ym"))},ABS({amt})>0.005),1,0)', INT)
            helper(cd, rr, 'B', f'=A{rr}' if i == 0 else f'=B{rr - 1}+A{rr}', INT)
        if i < n_ly:
            er = R0 + i
            lc = lambda k: f"{X(LY)}{LYc[k]}{er}"
            helper(cd, rr, 'D', f'=IF(AND(对账单位<>"",{lc("use")}=1,{lc("sup")}=对账单位,{ymwin(lc("ym"))},{stok(lc("store"))}),1,0)', INT)
            helper(cd, rr, 'E', f'=D{rr}' if i == 0 else f'=E{rr - 1}+D{rr}', INT)
        if i < n_dz:
            er = DZ0 + i
            dc_ = lambda k: f"{X(DZ)}{dict(DZc, **DZ_AFTER)[k]}{er}"
            helper(cd, rr, 'G', f'=IF(AND(对账单位<>"",{dc_("sup")}=对账单位,{ymwin(dc_("ym"))},{stok(dc_("store"))},{dc_("okt")}<>0),1,0)', INT)
            helper(cd, rr, 'H', f'=G{rr}' if i == 0 else f'=H{rr - 1}+G{rr}', INT)
        if i < n_zj:
            er = R0 + i
            zc = lambda k: f"{X(ZJ)}{ZJc[k]}{er}"
            amt = f'IF(选店序=0,{zc("net")},CHOOSE(MAX(1,选店序),{zc("a1")},{zc("a2")},{zc("a3")}))'
            helper(cd, rr, 'J', f'=IF(AND(对账单位<>"",{zc("type")}="付款",{zc("party")}=对账单位,{ymwin(zc("ym"))},ABS({amt})>0.005),1,0)', INT)
            helper(cd, rr, 'K', f'=J{rr}' if i == 0 else f'=K{rr - 1}+J{rr}', INT)
            # 流水查询
            cond = [f'{zc("type")}<>""', f'AND({zc("ym")}>=cx_from,{zc("ym")}<=cx_to)', f'OR(cx_acct="",{zc("acct")}=cx_acct,{zc("peer")}=cx_acct)',
                    f'OR(cx_cat="",{zc("cat")}=cx_cat)', f'OR(cx_party="",{zc("party")}=cx_party)', f'OR(cx_person="",{zc("person")}=cx_person)',
                    f'OR(cx_ch="",{zc("ch")}=cx_ch)', f'OR(cx_st=0,ABS(CHOOSE(MAX(1,cx_st),{zc("a1")},{zc("a2")},{zc("a3")}))>0.005)']
            helper(cd, rr, 'M', f'=IF(AND({",".join(cond)}),1,0)', INT)
            helper(cd, rr, 'N', f'=M{rr}' if i == 0 else f'=N{rr - 1}+M{rr}', INT)
    for k, c_, n_ in (('jh', 'B', n_jh), ('ly', 'E', n_ly), ('dz', 'H', n_dz), ('zj', 'K', n_zj), ('cx', 'N', n_zj)):
        nm(f'cd_{k}', loc(CD, c_, D0, D0 + n_ - 1))
    # lists on 供应商对账表
    row = 10

    def table(title_, headers, n, cnt, cells):
        nonlocal row
        section(g, row, title_)
        row += 1
        heads(g, row, 'A', headers)
        row += 1
        t0 = row
        for i in range(1, n + 1):
            rr = row
            helper(g, rr, 'P', f'=IFERROR(MATCH({i},{cnt},0),"")', INT)
            p_ = f'$P{rr}'
            plain(g, rr, 'A', f'=IF({p_}="","",{i})')
            for c_, f, fmt in cells(p_):
                plain(g, rr, c_, f'=IF({p_}="","",{f})', fmt)
            row += 1
        return t0
    idx = lambda rng, p_: f'INDEX({rng},{p_})'
    jsum = lambda p_: f'IF(选店序=0,{idx(jh("a1"), p_)}+{idx(jh("a2"), p_)}+{idx(jh("a3"), p_)},CHOOSE(MAX(1,选店序),{idx(jh("a1"), p_)},{idx(jh("a2"), p_)},{idx(jh("a3"), p_)}))'
    t0 = table('一、进货（购销）', ['序号', '入账日期', '门店', '金额', '系统已付'], N_GYD, 'cd_jh',
               lambda p_: [('B', idx(jh('d'), p_), DATE), ('C', idx(jh('store'), p_) + '&""', None), ('D', jsum(p_), MONEY), ('E', idx(jh('paid'), p_), MONEY)])
    ROWS['gyd_jh0'] = t0
    t1 = table('二、联营结算', ['序号', '开始日期', '结束日期', '门店', '销售额', '扣点', '返还金额'], N_GYD, 'cd_ly',
               lambda p_: [('B', idx(ly('d0'), p_), DATE), ('C', idx(ly('d1'), p_), DATE), ('D', idx(ly('store'), p_) + '&""', None),
                           ('E', idx(ly('sales'), p_), MONEY), ('F', idx(ly('comm'), p_), MONEY), ('G', idx(ly('ret'), p_), MONEY)])
    ROWS['gyd_ly0'] = t1
    t2 = table('三、对账扣款', ['序号', '对账日期', '门店', '账期', '应付金额', '扣款合计', '实付金额', '状态'], N_GYD, 'cd_dz',
               lambda p_: [('B', idx(dz('date'), p_), DATE), ('C', idx(dz('store'), p_) + '&""', None), ('D', idx(dz('period'), p_) + '&""', None),
                           ('E', idx(dz('due'), p_), MONEY), ('F', idx(dz('okt'), p_), MONEY), ('G', idx(dz('pay'), p_), MONEY),
                           ('H', idx(dz('status'), p_) + '&""', None)])
    ROWS['gyd_dz0'] = t2
    zsum = lambda p_: f'-IF(选店序=0,{idx(zj("net"), p_)},CHOOSE(MAX(1,选店序),{idx(zj("a1"), p_)},{idx(zj("a2"), p_)},{idx(zj("a3"), p_)}))'
    t3 = table('四、付款', ['序号', '日期', '账户', '门店', '摘要', '付款金额'], N_GYD, 'cd_zj',
               lambda p_: [('B', idx(zj('date'), p_), DATE), ('C', idx(zj('acct'), p_) + '&""', None), ('D', idx(zj('store'), p_) + '&""', None),
                           ('E', idx(zj('memo'), p_) + '&""', None), ('F', zsum(p_), MONEY)])
    ROWS['gyd_zj0'] = t3
    g.column_dimensions['P'].hidden = True
    _cx(s[CX], r)


def _cx(ws, r):
    zj = r.zj
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 流水查询（资金流水按条件列出；条件空着＝不限）', 'L')
    note(ws, '在第 3、4 行选条件：门店（选了只列有分到这家店的，金额是分到这家店的）、起止月份（首页年份；空＝1 月到首页月份）、账户、类别、往来单位、报销人员、收银渠道。最多列 300 笔。', 'L', height=36)
    widths(ws, {'A': 6, 'B': 11, 'C': 10, 'D': 12, 'E': 12, 'F': 16, 'G': 9, 'H': 26, 'I': 12, 'J': 12, 'K': 12, 'L': 3})
    labels = [('A3', '门店'), ('C3', '起始月'), ('E3', '截止月'), ('G3', '账户'), ('A4', '类别'), ('C4', '往来单位'), ('G4', '报销人员'), ('I4', '收银渠道')]
    for ref_, t in labels:
        plain(ws, int(ref_[1:]), ref_[0], t)
    for ref_ in ('B3', 'D3', 'F3', 'H3', 'B4', 'D4', 'H4', 'J4'):
        inp(ws, int(ref_[1:]), ref_[0])
    ws.merge_cells('D4:F4')
    dv_list(ws, f"='{HOME}'!$X$2:$X${2 + N_ST}", 'B3')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'D3'); dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'F3')
    for i, (n_, f) in enumerate((('cx_st', '=IFERROR(MATCH(B3,' + r.at(JC, f'${STc["name"]}${ST0}:${STc["name"]}${ST0 + N_ST - 1}') + ',0),0)'),
                                 ('cx_from', '=选年*100+IF(ISNUMBER(D3),MAX(1,MIN(12,INT(D3))),1)'),
                                 ('cx_to', '=选年*100+IF(ISNUMBER(F3),MAX(1,MIN(12,INT(F3))),选月)'),
                                 ('cx_acct', '=H3&""'), ('cx_cat', '=B4&""'), ('cx_party', '=D4&""'), ('cx_person', '=H4&""'), ('cx_ch', '=J4&""'))):
        helper(ws, 1 + i, 'Z', f)
        nm(n_, f"'{CX}'!$Z${1 + i}")
    ws.column_dimensions['Z'].hidden = True
    heads(ws, 6, 'A', ['序号', '日期', '门店', '账户', '类别', '往来单位', '报销人', '摘要', '收入', '支出', '本店金额'])
    plain(ws, 5, 'A', '="共 "&MAX(cd_cx)&" 笔"&IF(MAX(cd_cx)>300,"（只列前 300 笔）","")')
    for i in range(1, N_SHOW_CX + 1):
        rr = 6 + i
        helper(ws, rr, 'N', f'=IFERROR(MATCH({i},cd_cx,0),"")', INT)
        p_ = f'$N{rr}'
        idx = lambda k: f'INDEX({zj(k)},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        plain(ws, rr, 'B', f'=IF({p_}="","",{idx("date")})', DATE)
        for c_, k in (('C', 'store'), ('D', 'acct'), ('E', 'cat'), ('F', 'party'), ('G', 'person'), ('H', 'memo')):
            plain(ws, rr, c_, f'=IF({p_}="","",{idx(k)}&"")')
        plain(ws, rr, 'I', f'=IF({p_}="","",N({idx("inc")}))', MONEY)
        plain(ws, rr, 'J', f'=IF({p_}="","",N({idx("out")}))', MONEY)
        plain(ws, rr, 'K', f'=IF({p_}="","",IF(cx_st=0,{idx("net")},CHOOSE(MAX(1,cx_st),{idx("a1")},{idx("a2")},{idx("a3")})))', MONEY)
    ws.column_dimensions['N'].hidden = True
    ws.freeze_panes = 'A7'


# ===================================================================================== 费用分析
def _fyf(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    w = WDc.nm
    title(ws, f'{CO} 费用分析（费用项目 × 月份、门店；报销人员）', 'O')
    note(ws, '上面：首页选的门店，每个费用项目每个月（跟月度利润一样的数）。中间：本年每个费用项目三家店对比。下面：报销人员（资金流水、挂账登记的「报销人员」）本月、本年报销的费用。'
             '要看明细用「流水查询」按类别、报销人员筛。', 'O', height=36)
    widths(ws, {'A': 30, 'B': 2, 'O': 14})
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 11
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年"')
    c.font = F_SECTION
    head(ws, 4, 'A', '费用项目')
    months_head(ws, 4, 'C')
    head(ws, 4, 'O', '本年累计')
    keys = ['loss', 'count', 'use', 'disc'] + EXPK + ['exp_x', 'fee', 'cut', 'dep', 'amort']
    mr = ROWS['mr']
    rr = 5
    for key in keys + ['opex']:
        src = mr[key]
        put = total if key == 'opex' else auto
        put(ws, rr, 'A', f"='{MR}'!A{src}&\"\"")
        for m in range(1, 14):
            cl = CL(2 + m)
            put(ws, rr, cl, f"='{MR}'!{cl}{src}", MONEY)
        if key in EXPK:
            cf_hide_blank(ws, rr, 'O')
        rr += 1
    rr += 1
    section(ws, rr, '本年各店对比（1～首页月份）')
    rr += 1
    head(ws, rr, 'A', '费用项目')
    store_heads(ws, rr, ['C', 'D', 'E', 'F'])
    rr += 1
    lr = ROWS['lr']
    for key in keys + ['opex']:
        src = lr[key]
        put = total if key == 'opex' else auto
        put(ws, rr, 'A', f"='{LR}'!A{src}&\"\"")
        for j, c_ in enumerate('CDEF'):
            put(ws, rr, c_, f"='{LR}'!{STY[j]}{src}", MONEY)
        if key in EXPK:
            cf_hide_blank(ws, rr, 'F')
        rr += 1
    rr += 1
    section(ws, rr, '报销人员（首页选的门店）')
    rr += 1
    heads(ws, rr, 'A', ['报销人员', '', '本月', '本年'])
    rr += 1
    ROWS['fyf_emp0'] = rr
    for i in range(1, N_SHOW_EMP + 1):
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({i},{w("cnt_emp")},0),"")', INT)
        p_ = f'$Q{rr}'
        plain(ws, rr, 'A', f'=IF({p_}="","",INDEX({w("name")},{p_})&"")')
        plain(ws, rr, 'C', f'=IF({p_}="","",INDEX({w("exp_m")},{p_}))', MONEY)
        plain(ws, rr, 'D', f'=IF({p_}="","",INDEX({w("exp_y")},{p_}))', MONEY)
        rr += 1
    ws.column_dimensions['Q'].hidden = True
    ws.freeze_panes = 'C5'


# ===================================================================================== 联营毛利
def _lym(ws):
    w = WDc.nm
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 联营毛利（每个联营、代销专柜；首页选的门店；本年＝1 月到首页月份）', 'N')
    note(ws, '来自联营结算导入：销售额＝正常销售＋特价销售；扣点＝结算金额（超市赚的）；返还＝付给专柜的（联营成本、应付）；毛利＝销售额－返还（含扣点、租金、手续费）。'
             '联营商品不算库存，没结算的销售（例如月底几天）下次结算才算成本。', 'N', height=48)
    widths(ws, {'A': 5, 'B': 26, 'C': 7, 'D': 13, 'E': 12, 'F': 11, 'G': 11, 'H': 13, 'I': 13, 'J': 8, 'K': 7, 'L': 13, 'M': 13, 'N': 13})
    ws.freeze_panes = 'C6'
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年1～"&选月&"月"')
    c.font = F_SECTION
    heads(ws, 4, 'A', ['序号', '专柜（供应商）', '经营方式', '本年销售额', '扣点', '固定租金', '手续费', '返还金额', '毛利', '毛利率', '结算次数', '本月销售额',
                       '本月返还', '本月毛利'], height=36)
    cols = [('D', 'ly_sales_y'), ('E', 'ly_comm_y'), ('F', 'ly_rent_y'), ('G', 'ly_fees_y'), ('H', 'ly_ret_y'), ('K', 'ly_n_y'), ('L', 'ly_sales_m'), ('M', 'ly_ret_m')]
    total(ws, 5, 'A', ''); total(ws, 5, 'B', '合计'); total(ws, 5, 'C')
    for c_, k in cols:
        total(ws, 5, c_, f'=SUM({w(k)})', MONEY if c_ != 'K' else INT)
    total(ws, 5, 'I', '=D5-H5', MONEY)
    total(ws, 5, 'J', '=IF(D5=0,"",I5/D5)', PCT)
    total(ws, 5, 'N', '=L5-M5', MONEY)
    S0 = 6
    for i in range(1, N_SHOW_LY + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'P', f'=IFERROR(MATCH({i},{w("cnt_ly")},0),"")', INT)
        p_ = f'$P{rr}'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        plain(ws, rr, 'B', f'=IF({p_}="","",INDEX({w("name")},{p_})&"")')
        plain(ws, rr, 'C', f'=IF({p_}="","",INDEX({w("mode")},{p_})&"")')
        for c_, k in cols:
            plain(ws, rr, c_, f'=IF({p_}="","",INDEX({w(k)},{p_}))', MONEY if c_ != 'K' else INT)
        plain(ws, rr, 'I', f'=IF({p_}="","",D{rr}-H{rr})', MONEY)
        plain(ws, rr, 'J', f'=IF({p_}="","",IF(D{rr}=0,"",I{rr}/D{rr}))', PCT)
        plain(ws, rr, 'N', f'=IF({p_}="","",L{rr}-M{rr})', MONEY)
    ws.column_dimensions['P'].hidden = True


# ===================================================================================== 进销存
JXC_COLS = [('B', 'end', -1), ('C', 'pur', 0), ('D', 'din', 0), ('E', 'dout', 0), ('F', 'loss', 0), ('G', 'py', 0), ('H', 'kc', 0), ('I', 'lq', 0),
            ('J', 'cogs', 0), ('K', 'end', 0), ('M', 'self', 0)]


def _jxc(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 进销存（自营商品，成本金额；首页选的门店，合计＝三家店）', 'O')
    note(ws, '月初库存＋进货（购销，含退货）＋调入－调出－损耗＋盘盈盘亏（盘亏是负数）＋库存调整（含漏录进货）－领用－销售成本＝月末库存。月末库存有登记（月末库存表）就按登记、'
             '销售成本倒算；没登记的月份按预估毛利率（门店设定）或进货即成本推算（标「推算」）。联营商品不在这里。', 'O', height=48)
    widths(ws, {'A': 8, 'B': 13, 'C': 13, 'D': 12, 'E': 12, 'F': 12, 'G': 12, 'H': 12, 'I': 12, 'J': 13, 'K': 13, 'L': 8, 'M': 13, 'N': 9, 'O': 3})
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年"')
    c.font = F_SECTION
    heads(ws, 4, 'A', ['月份', '月初库存', '进货', '调入', '调出', '损耗', '盘盈盘亏', '库存调整', '领用', '销售成本', '月末库存', '月末', '自营销售',
                       '自营毛利率'], height=30)
    kd = lambda k, m, c_: f"'{KD}'!${KDL[c_]}${kd_row(k, m)}"
    for m in range(1, 13):
        rr = 4 + m
        h = plain(ws, rr, 'A', m)
        h.number_format = MONTH_HDR

        def v(key, mm=m):
            allst = '+'.join(kd(k, mm, key) for k in range(1, N_ST + 1))
            return f'IF(选店序=0,{allst},CHOOSE(MAX(1,选店序),{",".join(kd(k, mm, key) for k in range(1, N_ST + 1))}))'
        g = lambda body: f'=IF({m}>选月,"",{body})'
        for c_, key, dm in JXC_COLS:
            auto(ws, rr, c_, g(v(key, m + dm)), MONEY)
        auto(ws, rr, 'L', g(f'IF({v("reg")}>0,IF(选店序=0,IF({v("reg")}={N_ST},"登记","部分登记"),"登记"),"推算")'))
        auto(ws, rr, 'N', g(f'IF(N(M{rr})=0,"",(M{rr}-J{rr})/M{rr})'), PCT)
    total(ws, 17, 'A', '本年')
    total(ws, 17, 'B', '=B5', MONEY)
    for c_ in 'CDEFGHIJM':
        total(ws, 17, c_, f'=SUM({c_}5:{c_}16)', MONEY)
    total(ws, 17, 'K', '=INDEX(K5:K16,选月)', MONEY)
    total(ws, 17, 'L')
    total(ws, 17, 'N', '=IF(N(M17)=0,"",(M17-J17)/M17)', PCT)
    plain(ws, 18, 'A', '核对：年初＋进货＋调入－调出－损耗＋盘盈盘亏＋调整－领用－成本－月末（应为 0）')
    ws.merge_cells('A18:J18')
    auto(ws, 18, 'K', '=ROUND(B17+C17+D17-E17-F17+G17+H17-I17-J17-K17,2)', MONEY)
    cf_bad(ws, 'K18', 'ABS(K18)>=0.01')
    ROWS['jxc_check'] = 18
    ROWS['jxc_check_col'] = 'K'


# ===================================================================================== 调拨报损领用
DBS_SECTIONS = [('loss', '商品损耗（成本金额，记利润表「商品报损」）'), ('py', '盘盈盘亏（成本价盈亏金额：正数＝盘盈、负数＝盘亏）'),
                ('kc', '库存调整（库存增减，含漏录进货）'), ('lq', '商品领用（领用成本，记各店利润表「商品领用」）')]


def _dbs(ws, r):
    db = r.db
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 调拨报损领用（店间调拨、商品损耗、盘盈盘亏、库存调整、商品领用，按月、按店）', 'J')
    note(ws, '都按成本金额。调拨：调出店库存减少、调入店增加，不算收入成本，两家店之间记内部往来。损耗记「商品报损」，盘盈盘亏和库存调整记「盘亏（盘盈为负）及库存调整」，'
             '领用记「商品领用」（都在利润表的费用里，按门店）。', 'J', height=36)
    widths(ws, {'A': 8, 'B': 12, 'C': 12, 'D': 12, 'E': 12, 'F': 12, 'G': 12, 'H': 12, 'I': 12, 'J': 12})
    section(ws, 3, '店间调拨（成本金额）')
    head(ws, 4, 'A', '月份')
    for k in range(1, N_ST + 1):
        head(ws, 4, CL(2 * k), f'=店名{k}&"调出"')
        head(ws, 4, CL(2 * k + 1), f'=店名{k}&"调入"')
    for m in range(1, 13):
        rr = 4 + m
        h = plain(ws, rr, 'A', m)
        h.number_format = MONTH_HDR
        for k in range(1, N_ST + 1):
            for j, side in enumerate(('out_u', 'in_u')):
                auto(ws, rr, CL(2 * k + j), f'=IF({m}>选月,"",SUMIFS({db("val")},{db(side)},店名{k},{db("ym")},选年*100+{m},{db("use")},1))', MONEY)
    total(ws, 17, 'A', '本年')
    for c in range(2, 2 + 2 * N_ST):
        total(ws, 17, CL(c), f'=SUM({CL(c)}5:{CL(c)}16)', MONEY)
    section(ws, 19, '本月调拨：从 → 到')
    head(ws, 20, 'A', '调出＼调入')
    for k in range(1, N_ST + 1):
        head(ws, 20, CL(1 + k), f'=店名{k}')
        plain(ws, 20 + k, 'A', f'=店名{k}')
        for j in range(1, N_ST + 1):
            auto(ws, 20 + k, CL(1 + j), f'=IF({k}={j},"",SUMIFS({db("val")},{db("out_u")},店名{k},{db("in_u")},店名{j},{db("ym")},本月,{db("use")},1))', MONEY)
    expr = {'loss': lambda k, ym: f'SUMIFS({r.bs("val")},{r.bs("st_u")},店名{k},{r.bs("ym")},{ym},{r.bs("use")},1)',
            'py': lambda k, ym: f'SUMIFS({r.py("val")},{r.py("st_u")},店名{k},{r.py("ym")},{ym},{r.py("use")},1)',
            'kc': lambda k, ym: f'SUMIFS({r.kc("delta")},{r.kc("store")},店名{k},{r.kc("ym")},{ym})',
            'lq': lambda k, ym: f'SUMIFS({r.lq("val")},{r.lq("st_u")},店名{k},{r.lq("ym")},{ym},{r.lq("use")},1)'}
    pos = {}
    for i, (key, lab) in enumerate(DBS_SECTIONS):
        r0 = 25 + 16 * i
        pos[key] = r0
        section(ws, r0, lab)
        head(ws, r0 + 1, 'A', '月份')
        store_heads(ws, r0 + 1, ['B', 'C', 'D', 'E'])
        for m in range(1, 13):
            rr = r0 + 1 + m
            h = plain(ws, rr, 'A', m)
            h.number_format = MONTH_HDR
            for k in range(1, N_ST + 1):
                auto(ws, rr, CL(1 + k), f'=IF({m}>选月,"",{expr[key](k, f"选年*100+{m}")})', MONEY)
            auto(ws, rr, 'E', f'=IF({m}>选月,"",SUM(B{rr}:D{rr}))', MONEY)
        total(ws, r0 + 14, 'A', '本年')
        for c_ in 'BCDE':
            total(ws, r0 + 14, c_, f'=SUM({c_}{r0 + 2}:{c_}{r0 + 13})', MONEY)
    ROWS['dbs_sections'] = pos
    ROWS['dbs_loss_year'] = pos['loss'] + 14


# ===================================================================================== 折旧摊销
def _zjt(ws):
    a = ADc.nm
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 折旧摊销明细（固定资产、长期待摊；首页月份）', 'O')
    note(ws, '固定资产购置的下个月开始提折旧，长期待摊开始的那个月就摊，提满为止；公共的按分摊权重分到各店（下面按店的合计就是这样分的）。处置了的列到处置那年。', 'O', height=36)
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
    for i in range(1, N_SHOW_AD + 1):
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
    ws.freeze_panes = 'E6'


# ===================================================================================== 首页
def _home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, f'{CO} 三家超市 · 财务报表本（首页）', 'J')
    note(ws, '在 B4 选年份、D4 选月份、F4 选门店（合计＝三家店），所有报表跟着变。数都来自录入本（A079-1_录入本.xlsx，要放在同一个资料夹；打开时选「更新链接」）。'
             '下面是各店本月、本年的主要数字和要处理的问题（红色＝要改）。各表怎么算见「使用说明」。', 'J', height=48)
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
    lr, bs = ROWS['lr'], ROWS['bs']
    heads(ws, 6, 'A', ['主要数字'])
    store_heads(ws, 6, ['B', 'C', 'D', 'E'])
    kp = [('本月营业收入', lambda j: f"='{LR}'!{STC[j]}{lr['rev']}", MONEY), ('本月营业毛利', lambda j: f"='{LR}'!{STC[j]}{lr['gross']}", MONEY),
          ('本月毛利率', lambda j: f"=IF(N('{LR}'!{STC[j]}{lr['rev']})=0,\"\",'{LR}'!{STC[j]}{lr['gross']}/'{LR}'!{STC[j]}{lr['rev']})", PCT),
          ('本月费用合计', lambda j: f"='{LR}'!{STC[j]}{lr['opex']}", MONEY), ('本月利润', lambda j: f"='{LR}'!{STC[j]}{lr['profit']}", MONEY),
          ('本年利润', lambda j: f"='{LR}'!{STY[j]}{lr['profit']}", MONEY), ('货币资金（月末）', lambda j: f"='{BSH}'!{STC[j]}{bs['cash']}", MONEY),
          ('待到账营业款', lambda j: f"='{BSH}'!{STC[j]}{bs['pend']}", MONEY), ('库存商品', lambda j: f"='{BSH}'!{STC[j]}{bs['inv']}", MONEY),
          ('应付账款', lambda j: f"='{BSH}'!{STC[j]}{bs['ap']}", MONEY), ('应收账款', lambda j: f"='{BSH}'!{STC[j]}{bs['ar']}", MONEY),
          ('资产总计', lambda j: f"='{BSH}'!{STC[j]}{bs['assets']}", MONEY)]
    for i, (lab, f, fmt) in enumerate(kp):
        rr = 7 + i
        (total if lab in ('本月利润', '本年利润') else plain)(ws, rr, 'A', lab)
        for j, c_ in enumerate('BCDE'):
            (total if lab in ('本月利润', '本年利润') else auto)(ws, rr, c_, f(j), fmt)
    cf_bad(ws, 'B11:E12', 'N(B11)<0')
    ROWS['home_kpi0'] = 7
    # checks
    heads(ws, 6, 'H', ['要处理的问题', '数量／金额'])
    X = r.X
    tips = [(LB, LBc['tip'], R0, LB1, '收支类别'), (WL, WLc['tip'], R0, WL1, '往来单位'), (QW, QWc['tip'], R0, QW1, '期初往来'),
            (ZJ, ZJc['tip'], R0, ZJ1, '资金流水'), (SK, SK_AFTER['tip'], R0, SK1, '收银汇总'), (JH, JHc['tip'], R0, JH1, '购销进货'),
            (LY, LYc['tip'], R0, LY1, '联营结算'), (DZ, DZ_AFTER['tip'], DZ0, DZ1, '供应商对账'), (DB, DBc['tip'], R0, DB1, '店间调拨'),
            (PY, PYc['tip'], R0, PY1, '盘盈盘亏'), (BS, BSc['tip'], R0, BS1, '商品损耗'), (KC, KCc['tip'], R0, KC1, '库存调整'),
            (LQ, LQc['tip'], R0, LQ1, '商品领用'), (YK, YKc['tip'], R0, YK1, '月末库存'),
            (GZ, GZc['tip'], R0, GZ1, '挂账登记'), (GD, GDc['tip'], R0, GD1, '固定资产'), (TX, TXc['tip'], R0, TX1, '长期待摊')]
    bsck = ROWS['bs_check']
    checks = [('资产负债表核对（期末，三家店）应为 0', f"=ABS('{BSH}'!C{bsck})+ABS('{BSH}'!D{bsck})+ABS('{BSH}'!E{bsck})", MONEY),
              ('资产负债表核对（年初，三家店）应为 0', f"=ABS('{BSH}'!G{bsck})+ABS('{BSH}'!H{bsck})+ABS('{BSH}'!I{bsck})", MONEY),
              ('待查金额（期末，三家店）', f"='{BSH}'!F{bs['or_dc']}+'{BSH}'!F{bs['op_dc']}", MONEY),
              ('收银月末未到账（三家店，含开账时的）', f"='{QD_V}'!E{ROWS['qdv_store_total']}", MONEY),
              ('进销存核对（应为 0）', f"='{JXC}'!{ROWS['jxc_check_col']}{ROWS['jxc_check']}", MONEY),
              ('资金流向核对（应为 0）', f"=ABS('{ZY}'!F{ROWS['zy_flow_check']})", MONEY),
              ('资金账户名称重复', '=SUMPRODUCT((zy_name<>"")*(zy_first=0))', INT)]
    for sh, cl, a_, b_, lab in tips:
        rg = f'{X(sh)}${cl}${a_}:${cl}${b_}'
        checks.append((f'{lab}：要改的（红色问题提示）', f'=SUMPRODUCT(({rg}<>"")*(LEFT({rg},2)<>"注意")*(LEFT({rg},1)<>"（"))', INT))
    rr = 7
    for lab, f, fmt in checks:
        plain(ws, rr, 'H', lab)
        auto(ws, rr, 'I', f, fmt)
        if '未到账' not in lab:
            cf_bad(ws, f'I{rr}', f'ABS(N(I{rr}))>=0.005')
        rr += 1
    plain(ws, rr, 'H', '开账日期')
    auto(ws, rr, 'I', '=IF(开账日=0,"没填",IF(选年<YEAR(开账日),"首页年份早于开账",TEXT(开账日,"yyyy-mm-dd")))')
    cf_bad(ws, f'I{rr}', f'OR(I{rr}="没填",I{rr}="首页年份早于开账")')
    ROWS['home_checks'] = (7, rr)
    # sheet list
    r0 = 21
    heads(ws, r0, 'A', ['报表', '内容'])
    ws.merge_cells(f'B{r0}:E{r0}')
    desc = [(LR, '三家店的收入、成本、毛利、费用、利润（本月、本年）'), (MR, '首页门店按月的利润表'), (BSH, '三家店的资产负债表（期末、年初）'),
            (ZY, '每个账户的钱属于哪家店，本月资金流向'), (QD_V, '收银渠道的应到账、已到账、未到账、手续费'), (YSF, '每个供应商、客户的应付应收、逾期'),
            (GYD, '选供应商和月份，期初、进货、联营、扣款、付款、期末'), (FYF, '费用项目×月份、三家店对比、报销人员'), (LYM, '每个联营专柜的销售、扣点、返还、毛利'),
            (JXC, '库存：月初、进货、调拨、损耗、盘盈盘亏、调整、领用、销售成本、月末'), (DBS, '店间调拨、商品损耗、盘盈盘亏、库存调整、商品领用按月按店'),
            (ZJT, '固定资产折旧、长期待摊摊销明细'),
            (CX, '资金流水按条件列出'), (SM, '怎么录、怎么导入、怎么算、报表怎么连动')]
    for i, (sh, d) in enumerate(desc):
        rr = r0 + 1 + i
        c = ws.cell(rr, 1, sh)
        c.hyperlink = f"#'{sh}'!A1"
        c.font = F_LINK
        c.border = BORDER
        plain(ws, rr, 'B', d)
        ws.merge_cells(f'B{rr}:E{rr}')
    ws.freeze_panes = 'A5'
