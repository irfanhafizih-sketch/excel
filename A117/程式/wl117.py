"""wl117.py：【往来款台账】（每个往来对象一行，从【业务明细】自动算）和【往来明细】（选一个对象，一笔一行、逐行余额）。"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font

from layout117 import WL, MX, WD1, WD2, WL_H, WL_T, WL1, MX_H, MX_T, MX_B, MX1, MX_N, YW, YW1, YW2
import style117 as S
from f117 import sel_day


def taizhang(wb):
    ws = wb.create_sheet(WL)
    S.title(ws, '往来款台账 · 每个往来对象借了多少、还了多少、还欠多少（从【业务明细】自动算）', 'S')
    S.note(ws, 'A2:S2', (
        '跟【往来单位】同一个顺序，一个对象一行。应收余额＝期初应收＋借出＋项目利润挂账－收回（他欠我们的）；'
        '应付余额＝期初应付＋借入－归还（我们欠他的）；净额正数＝他欠我们，负数＝我们欠他。利息是收回、归还时一起收付的和单独记的利息。'
        '投资人填了约定金额的，「约定还差」＝约定金额－期初应付－借入（还没到位的）。要看一个对象的每一笔，去【往来明细】。'), height=48)
    S.label(ws, 'A3', '截至日期')
    S.inp(ws, 'B3', None, fmt=S.DATE)
    S.calc(ws, 'C3', '="算到 "&TEXT($X$3,"yyyy年m月d日")&"（空着＝最后一笔记录那天）"', align='left')
    ws.merge_cells('C3:F3')
    ws['X3'] = f'={sel_day("$B$3")}'
    ws.row_dimensions[3].height = 26
    groups = [('A', 'C', '往来对象'), ('D', 'H', '应收（借给别人的）'), ('I', 'L', '应付（借别人的）'), ('M', 'M', ''),
              ('N', 'O', '利息'), ('P', 'Q', '投资人约定'), ('R', 'S', '')]
    for a, b, t in groups:
        if a != b:
            ws.merge_cells(f'{a}4:{b}4')
        S.head(ws, f'{a}4', t, color=S.C_SEC2)
    heads = ['序号', '往来对象', '类型', '期初应收', '借出\n（含垫款、工资）', '项目利润\n挂账', '收回\n（本金）', '应收余额',
             '期初应付', '借入', '归还\n（本金）', '应付余额', '净额\n（＋他欠我们 －我们欠他）', '收到的利息', '付出的利息',
             '约定金额', '约定还差\n（还没到位）', '最近一笔', '状态']
    for i, t in enumerate(heads):
        S.head(ws, f'{chr(65 + i)}{WL_H}', t)
    ws.row_dimensions[WL_H].height = 46
    x = '$X$3'
    crit = f'业务日序,"<="&{x},业务日序,">0"'
    for k in range(1, WD2 - WD1 + 2):
        r = WL1 + k - 1
        wr = WD1 + k - 1
        nm = f'$B{r}'
        first = f'往来单位!$K${wr}'
        g = f'OR({nm}="",{first}<>1)'
        S.calc(ws, f'A{r}', f'=IF({nm}="","",{k})', align='center')
        S.calc(ws, f'B{r}', f'=IF(往来单位!$B${wr}="","",往来单位!$B${wr})', align='left', color='000000')
        S.calc(ws, f'C{r}', f'=IF({nm}="","",往来单位!$C${wr}&"")', align='center')
        S.calc(ws, f'D{r}', f'=IF({g},"",ROUND(N(往来单位!$D${wr}),2))', fmt=S.MONEY0)
        for col, t in (('E', 1), ('F', 7), ('G', 2), ('J', 3), ('K', 4)):
            S.calc(ws, f'{col}{r}', f'=IF({g},"",ROUND(SUMIFS(业务金额,业务对象序,{k},业务类型码,{t},{crit}),2))', fmt=S.MONEY0)
        S.calc(ws, f'H{r}', f'=IF({g},"",ROUND(D{r}+E{r}+F{r}-G{r},2))', fmt=S.MONEY, color='000000', bold=True)
        S.calc(ws, f'I{r}', f'=IF({g},"",ROUND(N(往来单位!$E${wr}),2))', fmt=S.MONEY0)
        S.calc(ws, f'L{r}', f'=IF({g},"",ROUND(I{r}+J{r}-K{r},2))', fmt=S.MONEY, color='000000', bold=True)
        S.calc(ws, f'M{r}', f'=IF({g},"",ROUND(H{r}-L{r},2))', fmt=S.MONEY, color='000000', bold=True)
        S.calc(ws, f'N{r}', f'=IF({g},"",ROUND(SUMIFS(业务利息收入,业务对象序,{k},{crit}),2))', fmt=S.MONEY0)
        S.calc(ws, f'O{r}', f'=IF({g},"",ROUND(SUMIFS(业务利息支出,业务对象序,{k},{crit}),2))', fmt=S.MONEY0)
        S.calc(ws, f'P{r}', f'=IF(OR({g},N(往来单位!$F${wr})=0),"",ROUND(往来单位!$F${wr},2))', fmt=S.MONEY)
        S.calc(ws, f'Q{r}', f'=IF(P{r}="","",ROUND(P{r}-I{r}-J{r},2))', fmt=S.MONEY)
        S.calc(ws, f'R{r}', f'=IF({g},"",IF(_xlfn.MAXIFS(业务日序,业务对象序,{k},{crit})=0,"",'
                            f'_xlfn.MAXIFS(业务日序,业务对象序,{k},{crit})))', fmt=S.DATE)
        S.calc(ws, f'S{r}', (f'=IF({nm}="","",IF({first}<>1,"※名称重复或者不能用（这一行不算）",'
                             f'IF(AND(ABS(H{r})<0.005,ABS(L{r})<0.005),IF(R{r}="","没有往来","已结清"),'
                             f'IF(M{r}>=0.005,"他欠我们",IF(M{r}<=-0.005,"我们欠他","应收、应付相抵")))))'), align='left')
    t = WL_T
    S.put(ws, f'A{t}', '合计', font=Font(name=S.FONT, size=10, bold=True), fill_=S.C_LABEL)
    ws.merge_cells(f'A{t}:C{t}')
    last = WL1 + WD2 - WD1
    for col in 'DEFGHIJKLMNOPQ':
        S.calc(ws, f'{col}{t}', f'=ROUND(SUM({col}{WL1}:{col}{last}),2)', fmt=S.MONEY, bold=True, color='000000',
               fill_=S.C_LABEL)
    S.calc(ws, f'R{t}', f'=IF(MAX(R{WL1}:R{last})=0,"",MAX(R{WL1}:R{last}))', fmt=S.DATE, bold=True, color='000000',
           fill_=S.C_LABEL)
    S.calc(ws, f'S{t}', f'="欠我们 "&COUNTIF(S{WL1}:S{last},"他欠我们")&" 个，我们欠 "&COUNTIF(S{WL1}:S{last},"我们欠他")&" 个"',
           align='left', bold=True, fill_=S.C_LABEL)
    neg = f'AND(ISNUMBER(H{WL1}),H{WL1}<=-0.005)'
    ws.conditional_formatting.add(f'H{WL1}:H{last}', FormulaRule(formula=[neg], font=Font(color=S.C_RED, bold=True)))
    neg2 = f'AND(ISNUMBER(L{WL1}),L{WL1}<=-0.005)'
    ws.conditional_formatting.add(f'L{WL1}:L{last}', FormulaRule(formula=[neg2], font=Font(color=S.C_RED, bold=True)))
    S.hint_cf(ws, f'S{WL1}:S{last}')
    S.widths(ws, {'A': 9, 'B': 18, 'C': 9, 'D': 13, 'E': 14, 'F': 12, 'G': 13, 'H': 15, 'I': 13, 'J': 14, 'K': 13,
                  'L': 15, 'M': 16, 'N': 12, 'O': 12, 'P': 13, 'Q': 14, 'R': 12, 'S': 24})
    S.hide_cols(ws, 'X', 'X')
    ws.freeze_panes = f'C{WL1}'
    return ws


def mingxi(wb):
    ws = wb.create_sheet(MX)
    S.title(ws, '往来明细 · 选一个往来对象，看每一笔借出、收回、借入、归还、利息和余额', 'L')
    S.note(ws, 'A2:L2', '上面选往来对象（空着＝【往来单位】第一个）和起止日期（空着＝账簿启用日期到最后一笔）。'
                        '「上期结转」是起始日期以前的余额（含期初）；下面一笔一行，逐行算应收、应付余额。', height=30)
    S.label(ws, 'A3', '往来对象')
    S.inp(ws, 'B3')
    S.label(ws, 'C3', '起始日期')
    S.inp(ws, 'D3', None, fmt=S.DATE)
    S.label(ws, 'E3', '截止日期')
    S.inp(ws, 'F3', None, fmt=S.DATE)
    S.calc(ws, 'G3', ('=IF($X$3=0,"※没有这个往来对象（先去【往来单位】加上）","【"&$AA$3&"】"&TEXT($Y$3,"yyyy/m/d")&" ～ "'
                      '&TEXT($Z$3,"yyyy/m/d")&IF($AB$3>' + str(MX_N) + ',"　※只列了前 ' + str(MX_N) + ' 笔，起止日期分段看",""))'),
           align='left', color='000000', bold=True)
    ws.merge_cells('G3:L3')
    ws.row_dimensions[3].height = 26
    ws['X3'] = '=IF(TRIM($B$3&"")="",IFERROR(MATCH(1,往来首个,0),0),IFERROR(IF(INDEX(往来首个,MATCH(TRIM($B$3&""),往来名称,0))=1,MATCH(TRIM($B$3&""),往来名称,0),0),0))'
    ws['Y3'] = '=IF(ISNUMBER($D$3),INT($D$3),IF(ISNUMBER(账簿启用日),账簿启用日,0))'
    ws['Z3'] = '=IF(ISNUMBER($F$3),INT($F$3),MAX(最后记录日,$Y$3))'
    ws['AA3'] = '=IF($X$3=0,"",INDEX(往来名称,$X$3))'
    ws['AB3'] = '=IF($X$3=0,0,COUNTIFS(业务对象序,$X$3,业务键,">="&$Y$3*10000,业务键,"<"&($Z$3+1)*10000))'
    heads = ['日期', '类型', '摘要', '应收增加\n（借出、项目利润）', '应收减少\n（收回）', '应付增加\n（借入）', '应付减少\n（归还）',
             '利息\n（收到＋ 付出－）', '应收余额', '应付余额', '净额\n（＋他欠我们）', '备注']
    for i, t in enumerate(heads):
        S.head(ws, f'{chr(65 + i)}{MX_H}', t)
    ws.row_dimensions[MX_H].height = 46
    k = '$X$3'
    per = f'业务对象序,{k},业务日序,">="&$Y$3,业务日序,"<="&$Z$3'
    t, b = MX_T, MX_B
    S.put(ws, f'A{t}', '本期合计', font=Font(name=S.FONT, size=10, bold=True), fill_=S.C_LABEL)
    ws.merge_cells(f'A{t}:C{t}')
    tots = {'D': f'SUMIFS(业务应收,{per},业务应收,">0")', 'E': f'-SUMIFS(业务应收,{per},业务应收,"<0")',
            'F': f'SUMIFS(业务应付,{per},业务应付,">0")', 'G': f'-SUMIFS(业务应付,{per},业务应付,"<0")',
            'H': f'SUMIFS(业务利息收入,{per})-SUMIFS(业务利息支出,{per})'}
    for col, body in tots.items():
        S.calc(ws, f'{col}{t}', f'=IF({k}=0,"",ROUND({body},2))', fmt=S.MONEY, bold=True, color='000000', fill_=S.C_LABEL)
    S.calc(ws, f'I{t}', f'=IF({k}=0,"",ROUND(I{b}+D{t}-E{t},2))', fmt=S.MONEY, bold=True, color='000000', fill_=S.C_LABEL)
    S.calc(ws, f'J{t}', f'=IF({k}=0,"",ROUND(J{b}+F{t}-G{t},2))', fmt=S.MONEY, bold=True, color='000000', fill_=S.C_LABEL)
    S.calc(ws, f'K{t}', f'=IF({k}=0,"",ROUND(I{t}-J{t},2))', fmt=S.MONEY, bold=True, color='000000', fill_=S.C_LABEL)
    S.calc(ws, f'L{t}', '="期末余额"', align='center', fill_=S.C_LABEL)
    S.put(ws, f'A{b}', '上期结转（起始日期以前，含期初）', font=Font(name=S.FONT, size=10), fill_=S.C_VAL,
          al=Alignment(horizontal='left', vertical='center'))
    ws.merge_cells(f'A{b}:H{b}')
    before = f'业务对象序,{k},业务日序,"<"&$Y$3,业务日序,">0"'
    S.calc(ws, f'I{b}', f'=IF({k}=0,"",ROUND(N(INDEX(往来期初应收,{k}))+SUMIFS(业务应收,{before}),2))', fmt=S.MONEY,
           color='000000')
    S.calc(ws, f'J{b}', f'=IF({k}=0,"",ROUND(N(INDEX(往来期初应付,{k}))+SUMIFS(业务应付,{before}),2))', fmt=S.MONEY,
           color='000000')
    S.calc(ws, f'K{b}', f'=IF({k}=0,"",ROUND(I{b}-J{b},2))', fmt=S.MONEY, color='000000')
    S.calc(ws, f'L{b}', None)
    rng = lambda c: f'{YW}!${c}${YW1}:${c}${YW2}'
    for j in range(MX_N):
        r = MX1 + j
        if j == 0:
            ws[f'N{r}'] = (f'=IF({k}=0,0,_xlfn.MINIFS(业务键,业务对象序,{k},业务键,">="&$Y$3*10000,'
                           f'业务键,"<"&($Z$3+1)*10000))')
        else:
            ws[f'N{r}'] = (f'=IF(N{r - 1}=0,0,_xlfn.MINIFS(业务键,业务对象序,{k},业务键,">"&N{r - 1},'
                           f'业务键,"<"&($Z$3+1)*10000))')
        ws[f'O{r}'] = f'=IF(N{r}=0,0,N{r}-INT(N{r}/10000)*10000)'
        o = f'$O{r}'
        g = f'{o}=0'
        S.calc(ws, f'A{r}', f'=IF({g},"",INDEX({rng("B")},{o}))', fmt=S.DATE, color='000000')
        S.calc(ws, f'B{r}', f'=IF({g},"",INDEX({rng("C")},{o})&"")', color='000000')
        S.calc(ws, f'C{r}', f'=IF({g},"",INDEX({rng("I")},{o})&"")', align='left', color='000000')
        S.calc(ws, f'D{r}', f'=IF({g},"",MAX(0,INDEX(业务应收,{o})))', fmt=S.MONEY0)
        S.calc(ws, f'E{r}', f'=IF({g},"",MAX(0,-INDEX(业务应收,{o})))', fmt=S.MONEY0)
        S.calc(ws, f'F{r}', f'=IF({g},"",MAX(0,INDEX(业务应付,{o})))', fmt=S.MONEY0)
        S.calc(ws, f'G{r}', f'=IF({g},"",MAX(0,-INDEX(业务应付,{o})))', fmt=S.MONEY0)
        S.calc(ws, f'H{r}', f'=IF({g},"",ROUND(INDEX(业务利息收入,{o})-INDEX(业务利息支出,{o}),2))', fmt=S.MONEY0)
        prev_i, prev_j = (f'I{b}', f'J{b}') if j == 0 else (f'I{r - 1}', f'J{r - 1}')
        S.calc(ws, f'I{r}', f'=IF({g},"",ROUND({prev_i}+D{r}-E{r},2))', fmt=S.MONEY, color='000000')
        S.calc(ws, f'J{r}', f'=IF({g},"",ROUND({prev_j}+F{r}-G{r},2))', fmt=S.MONEY, color='000000')
        S.calc(ws, f'K{r}', f'=IF({g},"",ROUND(I{r}-J{r},2))', fmt=S.MONEY, color='000000')
        S.calc(ws, f'L{r}', f'=IF({g},"",INDEX({rng("J")},{o})&"")', align='left')
    S.dv_list(ws, 'B3', '往来名称')
    S.widths(ws, {'A': 12, 'B': 10, 'C': 30, 'D': 15, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 15, 'J': 15, 'K': 15,
                  'L': 22})
    S.hide_cols(ws, 'N', 'AB')
    ws.freeze_panes = f'A{MX1}'
    return ws
