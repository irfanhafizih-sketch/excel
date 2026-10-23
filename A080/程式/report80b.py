"""A080 report book, part 2: 油罐进销存, 进油成本, 商品进销存, 资金报表."""
from rbase80 import *
from ledger80 import JDc, JSc, PDc_, avg_at

NT_DAY = 4               # 油罐进销存 daily section: first 4 tanks
NJ_LIST = 60             # 进油成本: rows
NP_LIST = 60             # 油罐进销存: 盘点 rows


def tank_q(t, crit_ym):
    """book litres of tank t after all movements with 年月 matching crit_ym (e.g. '"<="&本月')"""
    return (f'INDEX(jt_q0,{t})+SUMIFS(jd_lit,jd_tank,{t},jd_ym,{crit_ym})-SUMIFS(rd_qty,rd_tank,{t},rd_ym,{crit_ym})'
            f'+SUMIFS(pdd_adj,pdd_tank,{t},pdd_ym,{crit_ym})')


def tank_v(t, crit_ym):
    return (f'INDEX(jt_v0,{t})+SUMIFS(jd_share,jd_tank,{t},jd_ym,{crit_ym})-SUMIFS(rd_cost,rd_tank,{t},rd_ym,{crit_ym})'
            f'+SUMIFS(pdd_adjval,pdd_tank,{t},pdd_ym,{crit_ym})')


def _tank_block(ws, r, row0, lo, hi, label):
    """per-tank movement table between two 年月 bounds (lo exclusive end of the 期初 point, hi inclusive)"""
    section(ws, row0, label)
    heads(ws, row0 + 1, 'A', ['油罐', '油类', '期初升数', '期初金额', '进油升数', '进油金额', '销售升数', '销售成本', '损溢升数', '损溢金额',
                              '期末升数', '期末金额', '期末单价', '安全库存', '提示'], height=30)
    r0 = row0 + 2
    for t in range(1, N_TK + 1):
        x = r0 + t - 1
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'A', f'=INDEX({r.tk("name")},{t})&""')
        plain(ws, x, 'B', g(f'INDEX({r.tk("kind")},{t})&""'))
        plain(ws, x, 'C', g(tank_q(t, f'"<"&{lo}')), QTY)
        plain(ws, x, 'D', g(tank_v(t, f'"<"&{lo}')), MONEY)
        rng = f'jd_ym,">="&{lo},jd_ym,"<="&{hi}'
        plain(ws, x, 'E', g(f'SUMIFS(jd_lit,jd_tank,{t},{rng})'), QTY)
        plain(ws, x, 'F', g(f'SUMIFS(jd_share,jd_tank,{t},{rng})'), MONEY)
        rr_ = f'rd_ym,">="&{lo},rd_ym,"<="&{hi}'
        plain(ws, x, 'G', g(f'SUMIFS(rd_qty,rd_tank,{t},{rr_})'), QTY)
        plain(ws, x, 'H', g(f'SUMIFS(rd_cost,rd_tank,{t},{rr_})'), MONEY)
        pr_ = f'pdd_ym,">="&{lo},pdd_ym,"<="&{hi}'
        plain(ws, x, 'I', g(f'SUMIFS(pdd_adj,pdd_tank,{t},{pr_})'), QTY)
        plain(ws, x, 'J', g(f'SUMIFS(pdd_adjval,pdd_tank,{t},{pr_})'), MONEY)
        plain(ws, x, 'K', g(f'C{x}+E{x}-G{x}+I{x}'), QTY)
        plain(ws, x, 'L', g(f'D{x}+F{x}-H{x}+J{x}'), MONEY)
        plain(ws, x, 'M', g(f'IFERROR(L{x}/K{x},0)'), '0.0000')
        plain(ws, x, 'N', g(f'N(INDEX({r.tk("safe")},{t}))'), QTY)
        plain(ws, x, 'O', g(f'IF(K{x}<0,"账面是负数（进油或开账升数漏记）",IF(AND(N{x}>0,K{x}<N{x}),"低于安全库存",""))'))
        cf_bad(ws, f'O{x}', f'O{x}<>""')
    xt = r0 + N_TK
    total(ws, xt, 'A', '合计')
    total(ws, xt, 'B', None)
    for cc in 'CDEFGHIJKL':
        total(ws, xt, cc, f'=SUM({cc}{r0}:{cc}{xt - 1})', QTY if cc in 'CEGIK' else MONEY)
    for cc in 'MNO':
        total(ws, xt, cc, None)
    return r0, xt


# ===================================================================================== 油罐进销存
def build_ygb(ws, r):
    title(ws, '油罐进销存（升数、金额、平均成本、量油损溢）', 'O')
    note(ws, '每个罐单独算：进油按实收升数、进货总额（油款＋运费＋过磅费）入库；卖出去的升数（加油日报：止码－起码－回罐）按当时罐里的平均成本出库；'
             '月底量油（油罐盘点）跟账面的差就是损溢（负数＝亏了，算进利润表的营业成本）。平均成本＝(罐里原来的油金额＋这次进油金额)÷(原来升数＋这次升数)，'
             '进油那一刻就换新成本价。下面有本月每天的进、销、账面结存（前 4 个罐）和今年每一次量油的损溢。', 'O', height=56)
    ws['A3'] = '=站名&"　"&月份名'
    ws['A3'].font = F_SECTION
    widths(ws, dict({'A': 11, 'B': 8, 'O': 30}, **{CL(3 + i): 12 for i in range(12)}))
    ws.freeze_panes = 'B5'
    a0, a1 = _tank_block(ws, r, 5, '本月', '本月', '① 本月')
    b0, b1 = _tank_block(ws, r, a1 + 2, 'MAX(年初月,开账月)', '本月', '② 本年（1 月～首页月份）')
    ROWS['ygb'] = (a0, a1, b0, b1)
    # ③ 本月每天
    rr = b1 + 2
    section(ws, rr, f'③ 本月每天（账面结存＝当天营业结束；前 {NT_DAY} 个罐）')
    hdr = ['日期']
    for t in range(1, NT_DAY + 1):
        nm_ = f'IF(INDEX({r.tk("name")},{t})="","罐{t}",INDEX({r.tk("name")},{t}))'
        hdr += [f'={nm_}&" 进油"', f'={nm_}&" 销售"', f'={nm_}&" 结存"']
    heads(ws, rr + 1, 'A', hdr, height=36)
    d0 = rr + 2
    for dd in range(1, 32):
        x = d0 + dd - 1
        dte = f'$A{x}'
        plain(ws, x, 'A', f'=IF({dd}>DAY(月末),"",DATE(选年,选月,{dd}))', 'm-d')
        for t in range(1, NT_DAY + 1):
            c0 = 2 + (t - 1) * 3
            g = lambda body: f'=IF(OR({dte}="",INDEX({r.tk("name")},{t})=""),"",{body})'
            plain(ws, x, CL(c0), g(f'SUMIFS(js_lit,js_tank,{t},js_date,{dte})'), QTY)
            plain(ws, x, CL(c0 + 1), g(f'SUMIFS(rd_qty,rd_tank,{t},rd_date,{dte})'), QTY)
            end = (f'INDEX(jt_q0,{t})+SUMIFS(js_lit,js_tank,{t},js_date,"<="&{dte})-SUMIFS(rd_qty,rd_tank,{t},rd_date,"<="&{dte})'
                   f'+SUMIFS(pdd_adj,pdd_tank,{t},pdd_date,"<="&{dte})')
            plain(ws, x, CL(c0 + 2), g(end), QTY)
    ROWS['ygb_day'] = d0
    # ④ 本年量油
    rr = d0 + 32
    section(ws, rr, '④ 本年每一次量油（油罐盘点）')
    heads(ws, rr + 1, 'A', ['日期', '油罐', '上次量油（或开账）', '中间进油', '中间销售', '账面升数', '实测升数', '损溢升数', '损溢率（对销售）',
                            '平均成本', '损溢金额'], height=36)
    p0 = rr + 2
    for k in range(1, NP_LIST + 1):
        x = p0 + k - 1
        src = f'IFERROR(MATCH({k},cx_pd,0),0)'
        helper(ws, x, 'Q', '=' + src, INT)
        s_ = f'$Q{x}'
        g = lambda body: f'=IF({s_}=0,"",{body})'
        plain(ws, x, 'A', g(f'INDEX(pdd_date,{s_})'), DATE)
        plain(ws, x, 'B', g(f'INDEX({r.tk("name")},INDEX(pdd_tank,{s_}))&""'))
        plain(ws, x, 'C', g(f'INDEX(pdd_base,{s_})'), QTY)
        plain(ws, x, 'D', g(f'INDEX(pdd_rin,{s_})'), QTY)
        plain(ws, x, 'E', g(f'INDEX(pdd_sout,{s_})'), QTY)
        plain(ws, x, 'F', g(f'INDEX(pdd_book,{s_})'), QTY)
        plain(ws, x, 'G', g(f'INDEX(pdd_qty,{s_})'), QTY)
        plain(ws, x, 'H', g(f'INDEX(pdd_adj,{s_})'), QTY)
        plain(ws, x, 'I', g(f'IFERROR(H{x}/E{x},0)'), '0.00%')
        plain(ws, x, 'J', g(f'INDEX(pdd_avg,{s_})'), '0.0000')
        plain(ws, x, 'K', g(f'INDEX(pdd_adjval,{s_})'), MONEY)
    ws.column_dimensions['Q'].hidden = True
    xt = p0 + NP_LIST
    plain(ws, xt, 'A', f'=IF(MAX(cx_pd)>{NP_LIST},"今年量油超过 {NP_LIST} 次，只列前 {NP_LIST} 次（合计在上面本年表里）","")').font = F_HELPER
    ROWS['ygb_pd'] = p0
    ws.print_area = f'A1:O{b1}'


# ===================================================================================== 进油成本
def build_jyc(ws, r):
    title(ws, '进油成本（每一车：吨数、密度、升数、成本价）', 'V')
    note(ws, '外账：按吨开票，入库升数＝吨数×税务换算标准（汽油、柴油的标准在基础资料）。内账：按实际进罐的升数（卸油后液位－卸油前液位）入库，'
             '成本＝油款＋运费＋过磅费＋其他。同样的吨数，实际密度越大、升数越少，每升成本就越高；「升数差」就是内外账数量差的原因，'
             '内账以实收升数为准（卖的也是实际的升数）。卸油后单价＝(卸油前罐里账面升数×原来的单价＋这次成本)÷(卸油前升数＋这次升数)，'
             '就是原来调油台账的「罐中油最终成本价」。', 'V', height=64)
    ws['A3'] = '=站名&"　"&选年&"年"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['日期', '油罐', '油品', '供应商', '发票', '结算吨数', '单价（元/吨）', '油款', '运费', '过磅＋其他', '进货总额（本罐）',
                       '实际密度', '实收升数', '标准升数', '升数差', '本次成本（元/升）', '按标准升数的成本（元/升）', '卸油前账面升数',
                       '卸油前单价', '卸油后单价', '进项税额', '供应商对接人'], height=48)
    widths(ws, {'A': 11, 'B': 8, 'C': 7, 'D': 14, 'E': 6, 'F': 9, 'G': 10, 'H': 12, 'I': 10, 'J': 9, 'K': 12, 'L': 8, 'M': 10, 'N': 10,
                'O': 9, 'P': 9, 'Q': 10, 'R': 11, 'S': 9, 'T': 9, 'U': 10, 'V': 12})
    ws.freeze_panes = 'C6'
    jh = r.jh
    for k in range(1, NJ_LIST + 1):
        x = 5 + k
        helper(ws, x, 'X', f'=IFERROR(MATCH({k},cx_jd,0),0)', INT)
        i = f'$X{x}'
        g = lambda body: f'=IF({i}=0,"",{body})'
        e = lambda col_: f'INDEX({jh(col_)},{i})'
        plain(ws, x, 'A', g(e('date')), DATE)
        plain(ws, x, 'B', g(e('tank') + '&""'))
        plain(ws, x, 'C', g(e('prod') + '&""'))
        plain(ws, x, 'D', g(e('sup') + '&""'))
        plain(ws, x, 'E', g(e('inv') + '&""'))
        plain(ws, x, 'F', g(f'IF(N({e("tons")})=0,"",N({e("tons")}))'), '0.000')
        plain(ws, x, 'G', g(f'IF(N({e("tprice")})=0,"",N({e("tprice")}))'), MONEY)
        plain(ws, x, 'H', g(f'N({e("oil")})'), MONEY)
        plain(ws, x, 'I', g(f'N({e("frt")})'), MONEY)
        plain(ws, x, 'J', g(f'N({e("wb")})+N({e("other")})'), MONEY)
        plain(ws, x, 'K', g(f'INDEX(jd_share,{i})'), MONEY)
        plain(ws, x, 'L', g(f'IF(N({e("dens")})=0,"",N({e("dens")}))'), '0.0000')
        plain(ws, x, 'M', g(f'INDEX(jd_lit,{i})'), QTY)
        plain(ws, x, 'N', g(f'IF(N({e("tons")})=0,"",N({e("std")}))'), QTY)
        plain(ws, x, 'O', g(f'IF(N({e("tons")})=0,"",M{x}-N{x})'), QTY)
        plain(ws, x, 'P', g(f'IFERROR(K{x}/M{x},"")'), '0.0000')
        plain(ws, x, 'Q', g(f'IF(N({e("tons")})=0,"",IFERROR(INDEX(jd_share,{i})/N({e("std")})*1,""))'), '0.0000')
        # sorted row of this delivery: rank → js row
        srow = f'INDEX(jd_rank,{i})'
        plain(ws, x, 'R', g(f'INDEX(js_qb,{srow})'), QTY)
        plain(ws, x, 'S', g(f'INDEX(js_avgp,{srow})'), '0.0000')
        plain(ws, x, 'T', g(f'INDEX(js_avg,{srow})'), '0.0000')
        plain(ws, x, 'U', g(f'N({e("vat")})'), MONEY)
        plain(ws, x, 'V', g(e('contact') + '&""'))
    ws.column_dimensions['X'].hidden = True
    xt = 6 + NJ_LIST
    total(ws, xt, 'A', '合计')
    for cc in 'HIJKMNOU':
        total(ws, xt, cc, f'=SUM({cc}6:{cc}{xt - 1})', QTY if cc in 'MNO' else MONEY)
    total(ws, xt, 'F', f'=SUM(F6:F{xt - 1})', '0.000')
    total(ws, xt, 'P', f'=IFERROR(K{xt}/M{xt},"")', '0.0000')
    plain(ws, xt + 1, 'A', f'=IF(MAX(cx_jd)>{NJ_LIST},"今年进油超过 {NJ_LIST} 次，只列前 {NJ_LIST} 次","")').font = F_HELPER
    ROWS['jyc'] = (6, xt)
    ws.print_area = f'A1:V{xt}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 商品进销存
N_SP_LIST = 40


def build_spb(ws, r):
    title(ws, '商品进销存（非油品：本年 1 月～首页月份）', 'Q')
    note(ws, '每种商品：期初＋进货－销售－赠送领用－报损＋盘盈盘亏＝期末；成本按移动加权平均。销售毛利＝销售金额－销售成本（挂账商品的优惠在营收表）。'
             '期末低于安全库存的标红，该进货了。', 'Q', height=40)
    ws['A3'] = '=站名&"　"&选年&"年1月～"&选月&"月"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['商品', '单位', '期初数量', '期初金额', '进货数量', '进货金额', '销售数量', '销售金额', '销售成本', '毛利', '赠送领用',
                       '报损', '盘盈盘亏', '期末数量', '期末金额', '安全库存', '提示'], height=36)
    widths(ws, dict({'A': 14, 'B': 6, 'Q': 22}, **{CL(3 + i): 10 for i in range(14)}))
    ws.freeze_panes = 'B6'
    lo = 'MAX(年初月,开账月)'
    for t in range(1, N_SP_LIST + 1):
        x = 5 + t
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'A', f'=INDEX({r.spz("name")},{t})&""')
        plain(ws, x, 'B', g(f'INDEX({r.spz("unit")},{t})&""'))
        before = f'ss_ym,"<"&{lo}'
        inr = f'ss_ym,">="&{lo},ss_ym,"<="&本月'
        plain(ws, x, 'C', g(f'INDEX(st_q0,{t})+SUMIFS(ss_dq,ss_item,{t},{before})'), QTY)
        plain(ws, x, 'D', g(f'INDEX(st_v0,{t})+SUMIFS(ss_amt,ss_item,{t},ss_t,1,{before})-SUMIFS(ss_cost,ss_item,{t},{before})'
                            f'+SUMIFS(ss_adjval,ss_item,{t},{before})'), MONEY)
        plain(ws, x, 'E', g(f'SUMIFS(ss_qty,ss_item,{t},ss_t,1,{inr})'), QTY)
        plain(ws, x, 'F', g(f'SUMIFS(ss_amt,ss_item,{t},ss_t,1,{inr})'), MONEY)
        plain(ws, x, 'G', g(f'SUMIFS(ss_qty,ss_item,{t},ss_t,2,{inr})'), QTY)
        plain(ws, x, 'H', g(f'SUMIFS(ss_amt,ss_item,{t},ss_t,2,{inr})'), MONEY)
        plain(ws, x, 'I', g(f'SUMIFS(ss_cost,ss_item,{t},ss_t,2,{inr})'), MONEY)
        plain(ws, x, 'J', g(f'H{x}-I{x}'), MONEY)
        plain(ws, x, 'K', g(f'SUMIFS(ss_qty,ss_item,{t},ss_t,3,{inr})'), QTY)
        plain(ws, x, 'L', g(f'SUMIFS(ss_qty,ss_item,{t},ss_t,4,{inr})'), QTY)
        plain(ws, x, 'M', g(f'SUMIFS(ss_dq,ss_item,{t},ss_t,5,{inr})'), QTY)
        plain(ws, x, 'N', g(f'C{x}+E{x}-G{x}-K{x}-L{x}+M{x}'), QTY)
        plain(ws, x, 'O', g(f'D{x}+F{x}-SUMIFS(ss_cost,ss_item,{t},{inr})+SUMIFS(ss_adjval,ss_item,{t},{inr})'), MONEY)
        plain(ws, x, 'P', g(f'N(INDEX({r.spz("safe")},{t}))'), QTY)
        plain(ws, x, 'Q', g(f'IF(N{x}<0,"账面是负数（进货漏记）",IF(AND(P{x}>0,N{x}<P{x}),"低于安全库存",""))'))
        cf_bad(ws, f'Q{x}', f'Q{x}<>""')
    xt = 6 + N_SP_LIST
    total(ws, xt, 'A', '合计')
    for cc in 'DFHIJO':
        total(ws, xt, cc, f'=SUM({cc}6:{cc}{xt - 1})', MONEY)
    plain(ws, xt + 1, 'A', f'=IF(COUNTIF({r.spz("name")},"?*")>{N_SP_LIST},"商品超过 {N_SP_LIST} 种，只列前 {N_SP_LIST} 种（合计不全）","")').font = F_HELPER
    ROWS['spb'] = (6, xt)
    ws.print_area = f'A1:Q{xt}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 资金报表
def acct_bal(r, a, T):
    """balance of account a (index) at date T (all rows with 日期 <= T)"""
    zj = r.zj
    s = lambda col_, crit_col, extra='': f'SUMIFS({zj(col_)},{zj(crit_col)},{a},{zj("date")},"<="&{T},{zj("ok")},1{extra})'
    x = f',{zj("type")},"内部转款"'
    return (f'N(INDEX({r.acc("open")},{a}))+{s("inc", "acct_i")}-{s("out", "acct_i")}'
            f'+{s("out", "peer_i", x)}-{s("inc", "peer_i", x)}')


def acct_flow(r, a, col_, d0, d1, internal):
    """收入 / 支出 of account a between dates (inclusive); internal=False: not 内部转款; True: 内部转款 incl. the 对方账户 side"""
    zj = r.zj
    rng = f'{zj("date")},">="&{d0},{zj("date")},"<="&{d1},{zj("ok")},1'
    if not internal:
        return (f'SUMIFS({zj(col_)},{zj("acct_i")},{a},{rng})'
                f'-SUMIFS({zj(col_)},{zj("acct_i")},{a},{zj("type")},"内部转款",{rng})')
    other = 'out' if col_ == 'inc' else 'inc'
    return (f'SUMIFS({zj(col_)},{zj("acct_i")},{a},{zj("type")},"内部转款",{rng})'
            f'+SUMIFS({zj(other)},{zj("peer_i")},{a},{zj("type")},"内部转款",{rng})')


def build_zjb(ws, r):
    title(ws, '资金报表（每个账户：期初、收入、支出、内部转款、期末）', 'N')
    note(ws, '收入、支出不含内部转款（自己账户之间转钱、现金存银行），内部转款另外两列。私户、员工个人微信代收的也是加油站的钱，一样列出来；'
             '个人自己的收支记在「个人使用」「个人存入」，在往来余额看这个人欠不欠加油站。最下面是每个月底的余额，跟银行对账单对。', 'N', height=44)
    ws['A3'] = '=站名&"　"&月份名'
    ws['A3'].font = F_SECTION
    widths(ws, dict({'A': 16, 'B': 9}, **{CL(3 + i): 12.5 for i in range(12)}))
    ws.freeze_panes = 'B5'
    rr = 4
    for blk, (d0, d1, label) in enumerate([('月初', '月末', '① 本月'), ('MAX(年初日,开账日)', '月末', '② 本年（1 月～首页月份）')]):
        section(ws, rr, label)
        heads(ws, rr + 1, 'A', ['账户', '类型', '期初', '收入', '支出', '内部转入', '内部转出', '期末', '核对（应为 0）'], height=30)
        r0 = rr + 2
        for a in range(1, N_ACC + 1):
            x = r0 + a - 1
            g = lambda body: f'=IF($A{x}="","",{body})'
            plain(ws, x, 'A', f'=INDEX({r.acc("name")},{a})&""')
            plain(ws, x, 'B', g(f'INDEX({r.acc("type")},{a})&""'))
            plain(ws, x, 'C', g(acct_bal(r, a, f'({d0}-1)')), MONEY)
            plain(ws, x, 'D', g(acct_flow(r, a, 'inc', d0, d1, False)), MONEY)
            plain(ws, x, 'E', g(acct_flow(r, a, 'out', d0, d1, False)), MONEY)
            plain(ws, x, 'F', g(acct_flow(r, a, 'inc', d0, d1, True)), MONEY)
            plain(ws, x, 'G', g(acct_flow(r, a, 'out', d0, d1, True)), MONEY)
            plain(ws, x, 'H', g(acct_bal(r, a, d1)), MONEY)
            plain(ws, x, 'I', g(f'ROUND(C{x}+D{x}-E{x}+F{x}-G{x}-H{x},2)'), MONEY)
        xt = r0 + N_ACC
        total(ws, xt, 'A', '合计')
        total(ws, xt, 'B', None)
        for cc in 'CDEFGHI':
            total(ws, xt, cc, f'=SUM({cc}{r0}:{cc}{xt - 1})', MONEY)
        ROWS[f'zjb{blk}'] = (r0, xt)
        rr = xt + 2
    plain(ws, rr, 'A', '内部转款没配上（本年：转入合计－转出合计，只记了一边的）').font = F_TOTAL
    r0, xt = ROWS['zjb1']
    total(ws, rr, 'H', f'=F{xt}-G{xt}', MONEY)
    cf_bad(ws, f'H{rr}', f'ABS(H{rr})>0.005')
    plain(ws, rr + 1, 'A', '核对：账户期末合计－现金流量表期末现金（应为 0）').font = F_TOTAL
    r0m, xtm = ROWS['zjb0']
    total(ws, rr + 1, 'H', f'=ROUND(H{xtm}-({md("md_cash", "本月j")}),2)', MONEY)
    cf_bad(ws, f'H{rr + 1}', f'ABS(H{rr + 1})>0.005')
    ROWS['zjb_chk'] = rr + 1
    rr += 3
    section(ws, rr, '③ 每个月底的余额（本年）')
    heads(ws, rr + 1, 'A', ['账户', '类型'] + [None] * 12, height=24)
    months_head(ws, rr + 1, 'C')
    r0 = rr + 2
    for a in range(1, N_ACC + 1):
        x = r0 + a - 1
        plain(ws, x, 'A', f'=INDEX({r.acc("name")},{a})&""')
        plain(ws, x, 'B', f'=IF($A{x}="","",INDEX({r.acc("type")},{a})&"")')
        for m in range(1, 13):
            T = f'EOMONTH(DATE(选年,{m},1),0)'
            plain(ws, x, CL(2 + m), f'=IF(OR($A{x}="",{m}>选月,{T}<开账日),"",{acct_bal(r, a, T)})', MONEY)
    xt = r0 + N_ACC
    total(ws, xt, 'A', '合计')
    total(ws, xt, 'B', None)
    for m in range(1, 13):
        cc = CL(2 + m)
        total(ws, xt, cc, f'=IF({m}>选月,"",SUM({cc}{r0}:{cc}{xt - 1}))', MONEY)
    ROWS['zjb_month'] = (r0, xt)
    ws.print_area = f'A1:N{xt}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
