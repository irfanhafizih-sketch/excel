"""day117.py：【每日账簿】（选一个月，一天一行，核对）和【流水汇总】（选一个月，账户一行、每天收／支／余额三栏，下面接往来和核对）。"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter as CL

from layout117 import RZ, LS, RZ_H, RZ1, RZ_T, LS_H, LS1, LS2, LS_T, LS_C0, LS_X1, ACC1
import style117 as S
from f117 import acc_bal, acc_bal_k, ar, ap, avail, cum, day_type, day_pl, sel_day

YEL = FormulaRule(formula=['TRUE'], fill=S.fill(S.C_YEL), font=Font(bold=True))


def month_helpers(ws, sel_cell, c_ms, c_first, c_last, c_n):
    """月初、第一天要显示的（不早于账簿启用日）、最后一天要显示的（不晚于最后记录日）、显示几天。"""
    ws[c_ms] = f'=DATE(YEAR({sel_day(sel_cell)}),MONTH({sel_day(sel_cell)}),1)'
    ws[c_first] = f'=MAX({c_ms},IF(ISNUMBER(账簿启用日),账簿启用日,0))'
    ws[c_last] = f'=MIN(EOMONTH({c_ms},0),最后记录日)'
    ws[c_n] = f'=MAX(0,{c_last}-{c_first}+1)'


def meiri(wb):
    ws = wb.create_sheet(RZ)
    S.title(ws, '每日账簿 · 选一个月，一天一行：账户余额＋往来，跟昨天＋今天的利润核对', 'S')
    S.note(ws, 'A2:S2', (
        '黄色两栏是「公司可支配余额」（不是银行余额）：今日可支配余额＝各账户余额合计＋应收（借给别人还没收回）－应付（欠别人还没还）。'
        '它应该等于昨日可支配余额＋今日利润；「差额」不是 0 的那天，就是钱进出账户（【数据录入】）和业务（【业务明细】）有一边没记、记错。'
        '利润只从【业务明细】算（利息、项目利润、经营收支），借出、收回、借入、归还只动往来，不算利润。'), height=48)
    S.label(ws, 'A3', '月份')
    S.inp(ws, 'B3', None, fmt=S.MONTH)
    S.calc(ws, 'C3', '="看 "&TEXT($U$3,"yyyy年m月")&"（空着＝最后一笔记录的那个月）"', align='left')
    ws.merge_cells('C3:E3')
    S.label(ws, 'F3', '本月利润')
    S.big(ws, 'G3', f'=IF($X$3=0,"",P{RZ_T})')
    S.label(ws, 'I3', '月末可支配余额')
    S.big(ws, 'J3', f'=IF($X$3=0,"",L{RZ_T})', fill_=S.C_YEL, color='000000')
    S.label(ws, 'L3', '本月不平的天数')
    S.big(ws, 'M3', f'=COUNTIF(S{RZ1}:S{RZ1 + 30},"※*")', fmt='0')
    ws.row_dimensions[3].height = 30
    month_helpers(ws, '$B$3', 'U3', 'V3', 'W3', 'X3')
    for c, (a, b, t) in {'acc': ('B', 'D', '各账户（【数据录入】的流水）'), 'ar': ('E', 'H', '应收（借给别人还没收回）'),
                         'ap': ('I', 'K', '应付（欠别人还没还）'), 'av': ('L', 'M', '公司可支配余额'),
                         'pl': ('N', 'P', '利润（【业务明细】）'), 'ck': ('Q', 'S', '核对')}.items():
        ws.merge_cells(f'{a}4:{b}4')
        S.head(ws, f'{a}4', t, color=S.C_SEC2)
    S.head(ws, 'A4', '', color=S.C_SEC2)
    heads = ['日期', '收入\n（不含内部转账）', '支出\n（不含内部转账）', '账户余额合计', '借出', '项目利润\n挂账', '收回\n（本金）',
             '应收余额', '借入', '归还\n（本金）', '应付余额', '今日可支配余额\n（账户＋应收－应付）', '昨日可支配余额', '收入', '支出',
             '今日利润', '差额\n（今日－昨日－利润）', '累计利润\n（开账以来）', '核对']
    for i, t in enumerate(heads):
        S.head(ws, f'{CL(i + 1)}{RZ_H}', t)
    ws.row_dimensions[RZ_H].height = 46
    for i in range(1, 32):
        r = RZ1 + i - 1
        sh = f'$T{r}=1'
        A = f'$A{r}'
        S.calc(ws, f'A{r}', f'=IF({i}<=DAY(EOMONTH($U$3,0)),$U$3+{i - 1},"")', fmt=S.MD, align='center', color='000000')
        ws[f'T{r}'] = f'=IF(AND(ISNUMBER($A{r}),$A{r}>=$V$3,$A{r}<=$W$3),1,0)'
        vals = {
            'B': f'ROUND(SUMIFS(流水收入,流水日序,{A},流水账户序,">0",流水属性,"<>内部转账"),2)',
            'C': f'ROUND(SUMIFS(流水支出,流水日序,{A},流水账户序,">0",流水属性,"<>内部转账"),2)',
            'D': f'ROUND({acc_bal(A)},2)',
            'E': f'ROUND({day_type(1, A)},2)', 'F': f'ROUND({day_type(7, A)},2)', 'G': f'ROUND({day_type(2, A)},2)',
            'H': f'ROUND({ar(A)},2)',
            'I': f'ROUND({day_type(3, A)},2)', 'J': f'ROUND({day_type(4, A)},2)',
            'K': f'ROUND({ap(A)},2)',
            'L': f'ROUND(D{r}+H{r}-K{r},2)',
            'M': (avail(f'{A}-1') if i == 1 else f'IF($T{r - 1}=1,$L{r - 1},{avail(f"{A}-1")})'),
            'N': f'ROUND(SUMIFS(业务收入,业务日序,{A}),2)', 'O': f'ROUND(SUMIFS(业务支出,业务日序,{A}),2)',
            'P': f'ROUND(N{r}-O{r},2)',
            'Q': f'ROUND(L{r}-M{r}-P{r},2)',
            'R': cum(A),
        }
        for col, body in vals.items():
            fmt = S.MONEY0 if col in 'BCEFGIJNO' else S.MONEY
            S.calc(ws, f'{col}{r}', f'=IF({sh},{body},"")', fmt=fmt,
                   color='000000' if col in 'DHKLMPR' else S.C_GRAY, bold=col in 'LMQ')
        S.calc(ws, f'S{r}', (f'=IF({A}="","",IF({sh},IF(ABS($Q{r})<0.005,"✓ 平","※ 不平，差 "&TEXT($Q{r},"#,##0.00")),'
                             f'IF(AND(ISNUMBER(账簿启用日),{A}<账簿启用日),"开账以前","")))'), align='left')
    t = RZ_T
    S.put(ws, f'A{t}', '本月合计', font=Font(name=S.FONT, size=10, bold=True), fill_=S.C_LABEL)
    for col in 'BCEFGIJNOPQ':
        S.calc(ws, f'{col}{t}', f'=IF($X$3=0,"",ROUND(SUM({col}{RZ1}:{col}{RZ1 + 30}),2))', fmt=S.MONEY, bold=True,
               color='000000', fill_=S.C_LABEL)
    ends = {'D': f'ROUND({acc_bal("$W$3")},2)', 'H': f'ROUND({ar("$W$3")},2)', 'K': f'ROUND({ap("$W$3")},2)',
            'L': f'ROUND(D{t}+H{t}-K{t},2)', 'M': avail('$V$3-1'), 'R': cum('$W$3')}
    for col, body in ends.items():
        S.calc(ws, f'{col}{t}', f'=IF($X$3=0,"",{body})', fmt=S.MONEY, bold=True, color='000000', fill_=S.C_LABEL)
    S.calc(ws, f'S{t}', (f'=IF($X$3=0,"",IF(COUNTIF(S{RZ1}:S{RZ1 + 30},"※*")=0,"✓ 本月每天都平",'
                         f'"※ 有 "&COUNTIF(S{RZ1}:S{RZ1 + 30},"※*")&" 天不平"))'), align='left', bold=True, fill_=S.C_LABEL)
    for r in range(t + 2, t + 7):
        ws.row_dimensions[r].height = 18
    tips = ['怎么看：',
            '① 「今日可支配余额」＝账户余额合计＋应收余额－应付余额（公司手上能支配的钱，借来的钱已经扣掉了）。',
            '② 它应该＝「昨日可支配余额」＋「今日利润」；差额是 0 就是那天平了。',
            '③ 不平的那天：去【数据录入】看那天每个账户的流水，去【业务明细】看那天记的业务，找出哪一笔只记了一边或者金额不一样。',
            '④ 借出、收回、借入、归还不算利润；收回、归还连本带息的利息算利润（填在【业务明细】的「利息」栏）。']
    for j, tip in enumerate(tips):
        ws.merge_cells(f'A{t + 2 + j}:S{t + 2 + j}')
        S.put(ws, f'A{t + 2 + j}', tip, font=Font(name=S.FONT, size=9, color=S.C_AMBER, bold=j == 0),
              al=Alignment(horizontal='left', vertical='center'), border=S.NOBOX)
    rng = f'L{RZ1}:M{t}'
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND($A{RZ1}<>"",L{RZ1}<>"")'], fill=S.fill(S.C_YEL)))
    ws.conditional_formatting.add(f'Q{RZ1}:Q{t}', FormulaRule(formula=[f'AND(ISNUMBER(Q{RZ1}),ABS(Q{RZ1})>=0.005)'],
                                                              font=Font(color=S.C_RED, bold=True)))
    S.hint_cf(ws, f'S{RZ1}:S{t}')
    S.widths(ws, {'A': 11, 'B': 13, 'C': 13, 'D': 15, 'E': 13, 'F': 12, 'G': 13, 'H': 15, 'I': 13, 'J': 13, 'K': 15,
                  'L': 17, 'M': 16, 'N': 12, 'O': 12, 'P': 13, 'Q': 14, 'R': 15, 'S': 24})
    S.hide_cols(ws, 'T', 'X')
    ws.freeze_panes = f'B{RZ1}'
    return ws


def day_cols(i):
    c = LS_C0 + 3 * (i - 1)
    return CL(c), CL(c + 1), CL(c + 2)


def liushui(wb):
    ws = wb.create_sheet(LS)
    L31 = day_cols(31)[2]
    tot = [CL(LS_C0 + 93), CL(LS_C0 + 94), CL(LS_C0 + 95)]          # 本月合计：收、支、月末余额
    S.title(ws, '流水汇总 · 选一个月：每个账户每天的收、支、余额，下面接往来、利润和核对（一个月一页）', 'P')
    S.note(ws, 'A2:P2', (
        '上面每个账户一行，每天三栏（收／支／余额），哪天哪个账户动了一眼就看到（收、支含内部转账）。下面是那天的应收、应付（【业务明细】）：'
        '收栏＝收回／借入，支栏＝借出（含项目利润挂账）／归还，余额栏＝余额；黄色是公司可支配余额（账户合计＋应收－应付）和昨天的；'
        '今日利润＝【业务明细】的收入－支出；差额 0＝平。'), height=48)
    S.label(ws, 'A3', '月份')
    S.inp(ws, 'B3', None, fmt=S.MONTH)
    S.calc(ws, 'C3', '="看 "&TEXT($CW$3,"yyyy年m月")&"（空着＝最后一笔记录的那个月）"', align='left')
    ws.merge_cells('C3:H3')
    ws.row_dimensions[3].height = 26
    month_helpers(ws, '$B$3', 'CW3', 'CX3', 'CY3', 'CZ3')
    ws.merge_cells(f'A{LS_H}:A{LS_H + 1}')
    S.head(ws, f'A{LS_H}', '账户')
    S.head(ws, f'A{LS_H + 1}', '')
    ws.merge_cells(f'B{LS_H}:B{LS_H + 1}')
    S.head(ws, f'B{LS_H}', '月初余额')
    S.head(ws, f'B{LS_H + 1}', '')
    for i in range(1, 32):
        a, b, c = day_cols(i)
        ws[f'{a}4'] = f'=IF(AND(ISNUMBER({a}{LS_H}),{a}{LS_H}>=$CX$3,{a}{LS_H}<=$CY$3),1,0)'
        ws.merge_cells(f'{a}{LS_H}:{c}{LS_H}')
        S.put(ws, f'{a}{LS_H}', f'=IF({i}<=DAY(EOMONTH($CW$3,0)),$CW$3+{i - 1},"")',
              font=Font(name=S.FONT, size=10, bold=True, color='FFFFFF'), fill_=S.C_SEC, fmt=S.MD)
        for col in (b, c):
            S.head(ws, f'{col}{LS_H}', None)
        for col, t in ((a, '收'), (b, '支'), (c, '余额')):
            S.head(ws, f'{col}{LS_H + 1}', t)
    ws.merge_cells(f'{tot[0]}{LS_H}:{tot[2]}{LS_H}')
    S.head(ws, f'{tot[0]}{LS_H}', '本月合计', color=S.C_SEC3)
    for col in tot[1:]:
        S.head(ws, f'{col}{LS_H}', None, color=S.C_SEC3)
    for col, t in zip(tot, ('收', '支', '月末余额')):
        S.head(ws, f'{col}{LS_H + 1}', t, color=S.C_SEC3)
    ws.row_dimensions[4].hidden = True
    lab_rng = f'$C${LS_H + 1}:${L31}${LS_H + 1}'
    for r in range(LS1, LS2 + 1):
        k = r - LS1 + 1
        S.calc(ws, f'A{r}', f'=IF(基础资料!$B${ACC1 + k - 1}="","",基础资料!$B${ACC1 + k - 1})', align='center', color='000000')
        S.calc(ws, f'B{r}', f'=IF(OR($A{r}="",$CZ$3=0),"",ROUND({acc_bal_k(k, "$CX$3-1")},2))', fmt=S.MONEY, color='000000')
        for i in range(1, 32):
            a, b, c = day_cols(i)
            g = f'OR($A{r}="",{a}$4<>1)'
            S.calc(ws, f'{a}{r}', f'=IF({g},"",ROUND(SUMIFS(流水收入,流水账户序,{k},流水日序,{a}${LS_H}),2))', fmt=S.MONEY0)
            S.calc(ws, f'{b}{r}', f'=IF({g},"",ROUND(SUMIFS(流水支出,流水账户序,{k},流水日序,{a}${LS_H}),2))', fmt=S.MONEY0)
            S.calc(ws, f'{c}{r}', f'=IF({g},"",ROUND({acc_bal_k(k, f"{a}${LS_H}")},2))', fmt=S.MONEY, color='000000')
        S.calc(ws, f'{tot[0]}{r}', f'=IF($A{r}="","",ROUND(SUMIF({lab_rng},"收",$C{r}:${L31}{r}),2))', fmt=S.MONEY0)
        S.calc(ws, f'{tot[1]}{r}', f'=IF($A{r}="","",ROUND(SUMIF({lab_rng},"支",$C{r}:${L31}{r}),2))', fmt=S.MONEY0)
        S.calc(ws, f'{tot[2]}{r}', f'=IF(OR($A{r}="",$CZ$3=0),"",ROUND({acc_bal_k(k, "$CY$3")},2))', fmt=S.MONEY,
               color='000000')
    t = LS_T
    S.put(ws, f'A{t}', '账户合计', font=Font(name=S.FONT, size=10, bold=True), fill_=S.C_LABEL)
    S.calc(ws, f'B{t}', f'=IF($CZ$3=0,"",ROUND(SUM(B{LS1}:B{LS2}),2))', fmt=S.MONEY, bold=True, color='000000',
           fill_=S.C_LABEL)
    for i in range(1, 32):
        a, b, c = day_cols(i)
        for col in (a, b, c):
            S.calc(ws, f'{col}{t}', f'=IF({a}$4<>1,"",ROUND(SUM({col}{LS1}:{col}{LS2}),2))',
                   fmt=S.MONEY if col == c else S.MONEY0, bold=True, color='000000', fill_=S.C_LABEL)
    for col in tot:
        S.calc(ws, f'{col}{t}', f'=IF($CZ$3=0,"",ROUND(SUM({col}{LS1}:{col}{LS2}),2))', fmt=S.MONEY, bold=True,
               color='000000', fill_=S.C_LABEL)
    # 往来、可支配余额、利润、核对
    x = {k: LS_X1 + j for j, k in enumerate(['ar', 'ap', 'avail', 'prev', 'pl', 'diff', 'cum'])}
    labels = {'ar': '应收（借给别人还没收回）\n收＝收回　支＝借出、项目利润挂账', 'ap': '应付（欠别人还没还）\n收＝借入　支＝归还',
              'avail': '今日可支配余额\n＝账户合计＋应收－应付', 'prev': '昨日可支配余额',
              'pl': '今日利润（【业务明细】）\n收＝收入　支＝支出', 'diff': '差额（今日－昨日－利润，0＝平）', 'cum': '累计利润（开账以来）'}
    for key, r in x.items():
        S.put(ws, f'A{r}', labels[key], font=Font(name=S.FONT, size=9, bold=True), fill_=S.C_LABEL,
              al=Alignment(horizontal='left', vertical='center', wrap_text=True))
        ws.row_dimensions[r].height = 30
    g0 = '$CZ$3=0'
    S.calc(ws, f'B{x["ar"]}', f'=IF({g0},"",ROUND({ar("$CX$3-1")},2))', fmt=S.MONEY, color='000000')
    S.calc(ws, f'B{x["ap"]}', f'=IF({g0},"",ROUND({ap("$CX$3-1")},2))', fmt=S.MONEY, color='000000')
    S.calc(ws, f'B{x["avail"]}', f'=IF({g0},"",ROUND(B{t}+B{x["ar"]}-B{x["ap"]},2))', fmt=S.MONEY, bold=True, color='000000')
    for key in ('prev', 'pl', 'diff'):
        S.calc(ws, f'B{x[key]}', None)
    S.calc(ws, f'B{x["cum"]}', f'=IF({g0},"",{cum("$CX$3-1")})', fmt=S.MONEY, color='000000')
    for i in range(1, 32):
        a, b, c = day_cols(i)
        d = f'{a}${LS_H}'
        g = f'{a}$4<>1'
        cells = {
            ('ar', a): f'ROUND({day_type(2, d)},2)', ('ar', b): f'ROUND({day_type(1, d)}+{day_type(7, d)},2)',
            ('ar', c): f'ROUND({ar(d)},2)',
            ('ap', a): f'ROUND({day_type(3, d)},2)', ('ap', b): f'ROUND({day_type(4, d)},2)', ('ap', c): f'ROUND({ap(d)},2)',
            ('avail', c): f'ROUND({c}{t}+{c}{x["ar"]}-{c}{x["ap"]},2)',
            ('prev', c): ('$B$' + str(x['avail']) if i == 1 else
                          f'IF({day_cols(i - 1)[0]}$4=1,{day_cols(i - 1)[2]}{x["avail"]},$B${x["avail"]})'),
            ('pl', a): f'ROUND(SUMIFS(业务收入,业务日序,{d}),2)', ('pl', b): f'ROUND(SUMIFS(业务支出,业务日序,{d}),2)',
            ('pl', c): f'ROUND({a}{x["pl"]}-{b}{x["pl"]},2)',
            ('diff', c): f'ROUND({c}{x["avail"]}-{c}{x["prev"]}-{c}{x["pl"]},2)',
            ('cum', c): cum(d),
        }
        for key, r in x.items():
            for col in (a, b, c):
                body = cells.get((key, col))
                if body is None:
                    S.calc(ws, f'{col}{r}', None)
                    continue
                fmt = S.MONEY if col == c else S.MONEY0
                S.calc(ws, f'{col}{r}', f'=IF({g},"",{body})', fmt=fmt, bold=key in ('avail', 'prev', 'diff'),
                       color='000000' if col == c else S.C_GRAY)
    for key, r in x.items():
        if key in ('ar', 'ap', 'pl'):
            S.calc(ws, f'{tot[0]}{r}', f'=IF({g0},"",ROUND(SUMIF({lab_rng},"收",$C{r}:${L31}{r}),2))', fmt=S.MONEY0)
            S.calc(ws, f'{tot[1]}{r}', f'=IF({g0},"",ROUND(SUMIF({lab_rng},"支",$C{r}:${L31}{r}),2))', fmt=S.MONEY0)
        else:
            S.calc(ws, f'{tot[0]}{r}', None)
            S.calc(ws, f'{tot[1]}{r}', None)
    ends = {'ar': f'ROUND({ar("$CY$3")},2)', 'ap': f'ROUND({ap("$CY$3")},2)',
            'avail': f'ROUND({tot[2]}{t}+{tot[2]}{x["ar"]}-{tot[2]}{x["ap"]},2)', 'prev': f'$B${x["avail"]}',
            'pl': f'ROUND({tot[0]}{x["pl"]}-{tot[1]}{x["pl"]},2)',
            'diff': f'ROUND(SUMIF({lab_rng},"余额",$C{x["diff"]}:${L31}{x["diff"]}),2)', 'cum': cum('$CY$3')}
    for key, body in ends.items():
        S.calc(ws, f'{tot[2]}{x[key]}', f'=IF({g0},"",{body})', fmt=S.MONEY, bold=True, color='000000')
    last = x['cum']
    ws.conditional_formatting.add(f'B{x["avail"]}:{tot[2]}{x["prev"]}',
                                  FormulaRule(formula=[f'AND(B{x["avail"]}<>"",ISNUMBER(B{x["avail"]}))'],
                                              fill=S.fill(S.C_YEL)))
    ws.conditional_formatting.add(f'C{x["diff"]}:{tot[2]}{x["diff"]}',
                                  FormulaRule(formula=[f'AND(ISNUMBER(C{x["diff"]}),ABS(C{x["diff"]})>=0.005)'],
                                              font=Font(color=S.C_RED, bold=True), fill=S.fill('FFE5E5')))
    ws.column_dimensions['A'].width = 26
    ws.column_dimensions['B'].width = 14
    for i in range(1, 32):
        a, b, c = day_cols(i)
        ws.column_dimensions[a].width = 11
        ws.column_dimensions[b].width = 11
        ws.column_dimensions[c].width = 13.5
    for col in tot:
        ws.column_dimensions[col].width = 14
    ws.column_dimensions[CL(LS_C0 + 96)].width = 2.5
    S.hide_cols(ws, 'CW', 'CZ')
    ws.freeze_panes = f'C{LS1}'
    return ws
