"""Report book, 库存货物 (store): ① every customer with goods in the store: 月初在库, this month's 入库 and 出库, 月末在库, 吨天,
仓储单价, the fee by 吨天×单价, the 仓储费 written in 服务收入 and the difference, 装卸量 and 装卸费; ② every 库房. Tons; the month
picked on 首页."""
from rbase import *


def build_stb(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    top(ws, STB, 'L', f'客户的货（不是我们的存货）：首页选的那个月，每个客户的月初在库、入库、出库、月末在库（吨）和吨天（入库那天算、出库那天不算）。'
                      f'按吨天×仓储单价算的仓储费跟【服务收入】记的「{STORE_FEE}」比，差额不是 0 的看一下（漏记、单价不一样）。月末在库是负数＝出库记得比入库多。', 44)
    hidden_names(ws, [('仓储费序', f'=IFERROR(MATCH("{STORE_FEE}",lsm_ch,0),0)', INT),
                      ('装卸费序', f'=IFERROR(MATCH("{STORE_MOVE}",lsm_ch,0),0)', INT)], 'X', 'Y')
    rows = {}
    x = 4
    section(ws, x, '① 每个客户', 'A')
    x += 1
    n = DW_T.n
    hf, hcu = 'AA', 'AB'
    for j in range(1, n + 1):
        xx = D0 + j - 1
        helper(ws, xx, hf, f'=IF(AND(INDEX(dwm_ok,{j})=1,COUNTIFS(stm_ui,{j},stm_ok,1)>0),1,0)', INT)
        helper(ws, xx, hcu, f'={hf}{xx}' if j == 1 else f'={hcu}{xx - 1}+{hf}{xx}', INT)
    nm('stb_cum', loc(STB, hcu, D0, D0 + n - 1))
    beg = lambda key, i: f'IF(本月序<1,0,SUMIFS(stm_sq,stm_{key},{i},stm_mi,"<"&本月序))'
    mon_ = lambda col, key, i: f'SUMIFS(stm_{col},stm_{key},{i},stm_mi,本月序)'
    end = lambda key, i: f'IF(本月序<1,0,SUMIFS(stm_sq,stm_{key},{i},stm_mi,"<="&本月序))'
    tday = lambda key, i: f'IF(本月序<1,0,{beg(key, i)}*DAY(月末)+{mon_("tday", key, i)})'
    price = lambda i: f'IF(N(INDEX(dwm_sprice,{i}))=0,"",N(INDEX(dwm_sprice,{i})))'
    calc_fee = lambda i: f'IF(N(INDEX(dwm_sprice,{i}))=0,"",ROUND(({tday("ui", i)})*N(INDEX(dwm_sprice,{i})),2))'
    fee = lambda i, which: f'SUMIFS(svm_sa,svm_ui,{i},svm_chi,{which},svm_mi,本月序)'
    cols = [('A', '客户', lambda i: f'INDEX(dwm_name,{i})&""', None, False),
            ('B', '月初在库（吨）', lambda i: beg('ui', i), QTY, True),
            ('C', '本月入库', lambda i: mon_('qin', 'ui', i), QTY, True),
            ('D', '本月出库', lambda i: mon_('qout', 'ui', i), QTY, True),
            ('E', '月末在库', lambda i: end('ui', i), QTY, True),
            ('F', '本月吨天', lambda i: tday('ui', i), QTY, True),
            ('G', '仓储单价（元/吨·天）', price, '#,##0.00##', False),
            ('H', '按吨天算的仓储费', calc_fee, MONEY, True),
            ('I', f'已记的{STORE_FEE}（服务收入）', lambda i: fee(i, '仓储费序'), MONEY, True),
            ('J', '差额（已记－按吨天算）', lambda i: f'IF(N(INDEX(dwm_sprice,{i}))=0,"",{fee(i, "仓储费序")}-{calc_fee(i)})', MONEY, True),
            ('K', '本月装卸量（吨）', lambda i: mon_('qmv', 'ui', i), QTY, True),
            ('L', f'已记的{STORE_MOVE}', lambda i: fee(i, '装卸费序'), MONEY, True)]
    f1, l1 = table(ws, x, cols, n, 'stb_cum', 'Z')
    rows['c0'], rows['c1'] = f1, l1
    cf_bad(ws, f'E{f1}:E{l1}', f'AND(ISNUMBER(E{f1}),E{f1}<-0.0005)')
    cf_remind(ws, f'J{f1}:J{l1}', f'AND(ISNUMBER(J{f1}),ABS(J{f1})>0.005)')
    x = l1 + 2
    section(ws, x, '② 每个库房', 'A')
    x += 1
    hf2, hc2 = 'AD', 'AE'
    for j in range(1, N_LST + 1):
        xx = D0 + j - 1
        helper(ws, xx, hf2, f'=IF(TRIM(INDEX(lsm_sloc,{j})&"")<>"",1,0)', INT)
        helper(ws, xx, hc2, f'={hf2}{xx}' if j == 1 else f'={hc2}{xx - 1}+{hf2}{xx}', INT)
    nm('stb_lcum', loc(STB, hc2, D0, D0 + N_LST - 1))
    cols = [('A', '库房', lambda i: f'INDEX(lsm_sloc,{i})&""', None, False),
            ('B', '月初在库（吨）', lambda i: beg('li', i), QTY, True),
            ('C', '本月入库', lambda i: mon_('qin', 'li', i), QTY, True),
            ('D', '本月出库', lambda i: mon_('qout', 'li', i), QTY, True),
            ('E', '月末在库', lambda i: end('li', i), QTY, True),
            ('F', '本月吨天', lambda i: tday('li', i), QTY, True)]
    f2, l2 = table(ws, x, cols, N_LST, 'stb_lcum', 'AC')
    rows['l0'], rows['l1'] = f2, l2
    cf_bad(ws, f'E{f2}:E{l2}', f'AND(ISNUMBER(E{f2}),E{f2}<-0.0005)')
    for c_ in ('AA', 'AB', 'AD', 'AE', 'X', 'Y'):
        ws.column_dimensions[c_].hidden = True
    widths(ws, {'A': 20, 'B': 13, 'C': 12, 'D': 12, 'E': 12, 'F': 13, 'G': 12, 'H': 14, 'I': 16, 'J': 14, 'K': 13, 'L': 13})
    ws.freeze_panes = 'B6'
    ROWS['stb'] = rows
    landscape(ws)
