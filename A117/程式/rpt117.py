"""rpt117.py：【利润表】（按月、按项目，从【业务明细】算）和【首页】（看哪一天：账户余额、往来、可支配余额、利润、核对、要处理的、目录）。"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter as CL

from layout117 import (LB, SY, LB_H, LB1, LB2_0, PI_ROWS, ORDER, JC, WD, LR, YW, RZ, LS, WL, MX, HB, YD, FL, SZ, RY, ZM,
                       SJ, WD1, WD2, ACC1, ACC2, PI1, PI2, YW1, YW2, LR1, LR2)
import style117 as S
from f117 import acc_bal, ar, ap, avail, cum, day_pl, sel_day

YEAR_CELL = '$X$3'


def month_ok(ms):
    return (f'AND(最后记录日>0,EOMONTH({ms},0)>=IF(ISNUMBER(账簿启用日),账簿启用日,0),{ms}<=最后记录日)')


def lirun(wb):
    ws = wb.create_sheet(LB)
    S.title(ws, '利润表 · 按月看收入、支出、利润（从【业务明细】算），和每个月末的可支配余额', 'T')
    S.note(ws, 'A2:T2', (
        '收入＝利息收入（单独记的利息＋收回时一起收的利息）＋项目利润（被投资方分给我们的）＋经营收入；支出＝利息支出＋经营支出。'
        '借出、收回、借入、归还是往来，不算利润。月末可支配余额＝月末账户余额＋应收－应付；「本月差额」不是 0 就是那个月有对不上的天。'
        '下面②按【基础资料】的利润项目分。'), height=40)
    S.label(ws, 'A3', '年份')
    S.inp(ws, 'B3', None, fmt='0')
    S.calc(ws, 'C3', '="看 "&$X$3&" 年（空着＝【基础资料】的管理年度）"', align='left')
    ws.merge_cells('C3:F3')
    ws['X3'] = '=IF(ISNUMBER($B$3),INT($B$3),管理年度)'
    ws.row_dimensions[3].height = 26
    groups = [('B', 'E', '收入'), ('F', 'H', '支出'), ('I', 'J', '利润'), ('K', 'N', '往来（本金，不算利润）'),
              ('O', 'R', '月末余额'), ('S', 'T', '核对')]
    S.head(ws, 'A4', '', color=S.C_SEC2)
    for a, b, t in groups:
        ws.merge_cells(f'{a}4:{b}4')
        S.head(ws, f'{a}4', t, color=S.C_SEC2)
    heads = ['月份', '利息收入', '项目利润', '经营收入', '收入合计', '利息支出', '经营支出', '支出合计', '利润',
             '累计利润\n（开账以来）', '借出', '收回', '借入', '归还', '月末账户余额', '月末应收', '月末应付',
             '月末可支配余额', '本月差额\n（0＝平）', '说明']
    for i, t in enumerate(heads):
        S.head(ws, f'{CL(i + 1)}{LB_H}', t)
    ws.row_dimensions[LB_H].height = 40
    for m in range(1, 13):
        r = LB1 + m - 1
        ym = f'({YEAR_CELL}*100+{m})'
        ws[f'V{r}'] = f'=DATE({YEAR_CELL},{m},1)'
        ws[f'W{r}'] = f'=MIN(EOMONTH($V{r},0),最后记录日)'
        ws[f'Y{r}'] = f'=IF({month_ok(f"$V{r}")},1,0)'
        ws[f'Z{r}'] = f'=MAX($V{r},IF(ISNUMBER(账簿启用日),账簿启用日,0))'
        S.calc(ws, f'A{r}', f'=$V{r}', fmt='m"月"', align='center', color='000000')
        g = f'$Y{r}<>1'
        body = {
            'B': f'ROUND(SUMIFS(业务利息收入,业务月键,{ym}),2)',
            'C': f'ROUND(SUMIFS(业务金额,业务类型码,7,业务月键,{ym}),2)',
            'D': f'ROUND(SUMIFS(业务金额,业务类型码,8,业务月键,{ym}),2)',
            'E': f'ROUND(B{r}+C{r}+D{r},2)',
            'F': f'ROUND(SUMIFS(业务利息支出,业务月键,{ym}),2)',
            'G': f'ROUND(SUMIFS(业务金额,业务类型码,9,业务月键,{ym}),2)',
            'H': f'ROUND(F{r}+G{r},2)',
            'I': f'ROUND(E{r}-H{r},2)',
            'J': cum(f'$W{r}'),
            'K': f'ROUND(SUMIFS(业务金额,业务类型码,1,业务月键,{ym}),2)',
            'L': f'ROUND(SUMIFS(业务金额,业务类型码,2,业务月键,{ym}),2)',
            'M': f'ROUND(SUMIFS(业务金额,业务类型码,3,业务月键,{ym}),2)',
            'N': f'ROUND(SUMIFS(业务金额,业务类型码,4,业务月键,{ym}),2)',
            'O': f'ROUND({acc_bal(f"$W{r}")},2)',
            'P': f'ROUND({ar(f"$W{r}")},2)',
            'Q': f'ROUND({ap(f"$W{r}")},2)',
            'R': f'ROUND(O{r}+P{r}-Q{r},2)',
            'S': f'ROUND(R{r}-{avail(f"$Z{r}-1")}-I{r},2)',
        }
        for col, b in body.items():
            S.calc(ws, f'{col}{r}', f'=IF({g},"",{b})', fmt=S.MONEY0 if col in 'BCDFGKLMN' else S.MONEY,
                   color='000000' if col in 'EHIJORS' else S.C_GRAY, bold=col in 'IR')
        S.calc(ws, f'T{r}', f'=IF({g},"",IF(ABS(S{r})>=0.005,"※ 有对不上的天（去【每日账簿】看这个月）",""))',
               align='left')
    t = LB1 + 12
    ws[f'W{t}'] = f'=MIN(DATE({YEAR_CELL},12,31),最后记录日)'
    ws[f'Y{t}'] = f'=IF(COUNTIF(Y{LB1}:Y{t - 1},1)>0,1,0)'
    S.put(ws, f'A{t}', '全年', font=Font(name=S.FONT, size=10, bold=True), fill_=S.C_LABEL)
    g = f'$Y{t}<>1'
    for col in 'BCDEFGHIKLMNS':
        S.calc(ws, f'{col}{t}', f'=IF({g},"",ROUND(SUM({col}{LB1}:{col}{t - 1}),2))', fmt=S.MONEY, bold=True,
               color='000000', fill_=S.C_LABEL)
    ends = {'J': cum(f'$W{t}'), 'O': f'ROUND({acc_bal(f"$W{t}")},2)', 'P': f'ROUND({ar(f"$W{t}")},2)',
            'Q': f'ROUND({ap(f"$W{t}")},2)', 'R': f'ROUND(O{t}+P{t}-Q{t},2)'}
    for col, b in ends.items():
        S.calc(ws, f'{col}{t}', f'=IF({g},"",{b})', fmt=S.MONEY, bold=True, color='000000', fill_=S.C_LABEL)
    S.calc(ws, f'T{t}', (f'=IF({g},"",IF(COUNTIF(T{LB1}:T{t - 1},"※*")=0,"✓ 每个月都平",'
                         f'"※ 有 "&COUNTIF(T{LB1}:T{t - 1},"※*")&" 个月对不上"))'), align='left', bold=True,
           fill_=S.C_LABEL)
    ws.conditional_formatting.add(f'S{LB1}:S{t}', FormulaRule(formula=[f'AND(ISNUMBER(S{LB1}),ABS(S{LB1})>=0.005)'],
                                                             font=Font(color=S.C_RED, bold=True)))
    ws.conditional_formatting.add(f'R{LB1}:R{t}', FormulaRule(formula=[f'ISNUMBER(R{LB1})'], fill=S.fill(S.C_YEL)))
    S.hint_cf(ws, f'T{LB1}:T{t}')
    # ② 按项目
    r0 = LB2_0
    S.section(ws, f'A{r0}:N{r0}', '② 按项目：经营收入、经营支出按【基础资料】七、利润项目分（每个月、全年）', color=S.C_SEC)
    h = r0 + 1
    S.head(ws, f'A{h}', '项目')
    for m in range(1, 13):
        S.head(ws, f'{CL(m + 1)}{h}', f'{m}月')
    S.head(ws, f'N{h}', '全年')
    rows = []
    rr = h + 1

    def link_row(label, src_col, bold=False, total=False):
        nonlocal rr
        rows.append((rr, label, src_col, bold, total))
        rr += 1

    link_row('利息收入', 'B')
    link_row('项目利润', 'C')
    inc_rows = list(range(rr, rr + PI_ROWS))
    rr += PI_ROWS
    inc_rest = rr
    rr += 1
    link_row('收入合计', 'E', bold=True, total=True)
    link_row('利息支出', 'F')
    exp_rows = list(range(rr, rr + PI_ROWS))
    rr += PI_ROWS
    exp_rest = rr
    rr += 1
    link_row('支出合计', 'H', bold=True, total=True)
    link_row('利润', 'I', bold=True, total=True)
    fill_tot = S.C_LABEL
    for r, label, src, bold, total in rows:
        S.put(ws, f'A{r}', label, font=Font(name=S.FONT, size=10, bold=bold), fill_=fill_tot if total else S.C_VAL,
              al=Alignment(horizontal='left', vertical='center'))
        for m in range(1, 13):
            sr = LB1 + m - 1
            S.calc(ws, f'{CL(m + 1)}{r}', f'=IF($Y${sr}<>1,"",{src}{sr})', fmt=S.MONEY0, bold=bold, color='000000',
                   fill_=fill_tot if total else S.C_VAL)
        S.calc(ws, f'N{r}', f'=IF($Y${LB1 + 12}<>1,"",{src}{LB1 + 12})', fmt=S.MONEY, bold=True, color='000000',
               fill_=fill_tot if total else S.C_VAL)
    for kind, rlist, rest, tcode, cumname, src in (('经营收入', inc_rows, inc_rest, 8, '收入项目累计', 'D'),
                                                    ('经营支出', exp_rows, exp_rest, 9, '支出项目累计', 'G')):
        for j, r in enumerate(rlist):
            ws[f'U{r}'] = f'=IFERROR(MATCH({j + 1},{cumname},0),0)'
            S.calc(ws, f'A{r}', f'=IF($U{r}=0,"","{kind} · "&INDEX(利润项目表,$U{r}))', align='left', color='000000')
            for m in range(1, 13):
                sr = LB1 + m - 1
                ym = f'({YEAR_CELL}*100+{m})'
                S.calc(ws, f'{CL(m + 1)}{r}', (f'=IF(OR($U{r}=0,$Y${sr}<>1),"",ROUND(SUMIFS(业务金额,业务类型码,{tcode},'
                                                f'业务项目序,$U{r},业务月键,{ym}),2))'), fmt=S.MONEY0)
            S.calc(ws, f'N{r}', f'=IF(OR($U{r}=0,$Y${LB1 + 12}<>1),"",ROUND(SUM(B{r}:M{r}),2))', fmt=S.MONEY)
        S.put(ws, f'A{rest}', f'{kind} · 未分项（没选项目、项目不对或者没列出来的）', font=Font(name=S.FONT, size=10),
              fill_=S.C_VAL, al=Alignment(horizontal='left', vertical='center', wrap_text=True))
        for m in range(1, 13):
            sr = LB1 + m - 1
            L = CL(m + 1)
            S.calc(ws, f'{L}{rest}', f'=IF($Y${sr}<>1,"",ROUND({src}{sr}-SUM({L}{rlist[0]}:{L}{rlist[-1]}),2))',
                   fmt=S.MONEY0)
        S.calc(ws, f'N{rest}', f'=IF($Y${LB1 + 12}<>1,"",ROUND(SUM(B{rest}:M{rest}),2))', fmt=S.MONEY)
    S.widths(ws, {'A': 30, 'B': 13, 'C': 13, 'D': 13, 'E': 14, 'F': 13, 'G': 13, 'H': 14, 'I': 14, 'J': 15, 'K': 13,
                  'L': 13, 'M': 13, 'N': 13, 'O': 15, 'P': 14, 'Q': 14, 'R': 16, 'S': 14, 'T': 36})
    S.hide_cols(ws, 'U', 'Z')
    ws.freeze_panes = f'B{LB1}'
    return ws


TOC = [
    (SY, '这一页：今天的账户余额、往来、可支配余额、利润和核对'),
    (SJ, '怎么用、核对关系、业务明细的类型怎么选、要确认的'),
    (JC, '资金账户（30 个）、流水的收支类别、参数（公司名称、账簿启用日期、分成比例）、利润项目'),
    (WD, '往来对象清单：投资人、被投资方、借款人；期初应收应付、约定金额、分成比例'),
    (LR, '每天记钱进出哪个账户（流水），账户余额自动结'),
    (YW, '每天记这笔钱是什么业务（借出、收回、借入、归还、利息、项目利润、经营收支），利润从这里算'),
    (RZ, '选一个月，一天一行：账户余额＋往来＝昨天＋利润，看差额是不是 0'),
    (LS, '选一个月，一页：每个账户每天收、支、余额，下面接往来、利润和核对'),
    (WL, '每个往来对象借了多少、还了多少、还欠多少、利息'),
    (MX, '选一个往来对象，看每一笔和余额'),
    (LB, '按月的收入、支出、利润，月末余额，按项目分'),
    (HB, '原来的：资金日报统计表、货币资金日报表、多账户资金汇总表'),
    (YD, '原来的：按月的收入、支出、月末资金'),
    (FL, '原来的：流水按收支类别'),
    (SZ, '原来的：流水按客户、收支类别、供应商，12 个月'),
    (RY, '原来的：任意起止日期的流水收支'),
    (ZM, '原来的账户子表：选一个账户，列出它的每一笔流水'),
]


def home(wb):
    ws = wb.create_sheet(SY)
    S.title(ws, '=IF(公司名称="","资金台帐 · 首页",公司名称&" · 资金台帐 · 首页")', 'H')
    S.note(ws, 'A2:H2', '每天：钱进出哪个账户记【数据录入】，这笔钱是什么业务记【业务明细】，再看这一页的「差额」是不是 0（0＝账平了）。'
                        '黄色是公司可支配余额（各账户余额＋借给别人还没收回的－欠别人还没还的），不是银行余额。', height=36)
    S.label(ws, 'A3', '看哪一天')
    S.inp(ws, 'B3', None, fmt=S.DATE)
    S.calc(ws, 'C3', '="看 "&TEXT($X$3,"yyyy年m月d日")&"（空着＝最后一笔记录那天）"', align='left')
    ws.merge_cells('C3:F3')
    ws['X3'] = f'={sel_day("$B$3")}'
    ws['Y3'] = '=IF(AND(最后记录日>0,$X$3>=IF(ISNUMBER(账簿启用日),账簿启用日,0)),1,0)'
    ws.row_dimensions[3].height = 26
    d = '$X$3'
    g = '$Y$3<>1'
    S.section(ws, 'A5:H5', '① 今天')
    labels1 = ['账户余额合计\n（钱实际在各账户里的）', '应收\n（借给别人还没收回）', '应付\n（欠别人还没还）',
               '今日可支配余额\n＝账户＋应收－应付', '昨日可支配余额', '今日利润\n（【业务明细】）', '差额\n＝今日－昨日－利润',
               '核对']
    vals1 = [f'ROUND({acc_bal(d)},2)', f'ROUND({ar(d)},2)', f'ROUND({ap(d)},2)', 'ROUND(A7+B7-C7,2)',
             avail(f'{d}-1'), day_pl(d), 'ROUND(D7-E7-F7,2)', 'IF(ABS(G7)<0.005,"✓ 平","※ 不平")']
    for i, (lab, v) in enumerate(zip(labels1, vals1)):
        c = CL(i + 1)
        S.head(ws, f'{c}6', lab, color=S.C_SEC2)
        S.big(ws, f'{c}7', f'=IF({g},"",{v})', fmt=S.MONEY if i < 7 else '@',
              fill_=S.C_YEL if i in (3, 4) else S.C_VAL, color='000000' if i != 6 else S.C_RED)
    ws['H7'].value = f'=IF({g},IF(AND(ISNUMBER(账簿启用日),{d}<账簿启用日),"开账以前",""),IF(ABS(G7)<0.005,"✓ 平","※ 不平"))'
    ws.row_dimensions[6].height = 46
    ws.row_dimensions[7].height = 28
    S.section(ws, 'A9:H9', '② 赚了多少')
    ms = f'DATE(YEAR({d}),MONTH({d}),1)'
    ys = f'DATE(YEAR({d}),1,1)'
    rng_pl = lambda a: (f'ROUND(SUMIFS(业务收入,业务日序,">="&{a},业务日序,"<="&{d})-'
                        f'SUMIFS(业务支出,业务日序,">="&{a},业务日序,"<="&{d}),2)')
    labels2 = ['今日利润', '本月利润\n（1 号到这一天）', '本年利润\n（1 月 1 日到这一天）', '开账以来利润\n（总共赚的钱）',
               '开账时的可支配余额', '开账时＋开账以来利润', '今日可支配余额', '累计差额\n＝今日－（开账时＋利润）']
    vals2 = ['F7', rng_pl(ms), rng_pl(ys), cum(d), '期初可支配', 'ROUND(E11+D11,2)', 'D7', 'ROUND(G11-F11,2)']
    for i, (lab, v) in enumerate(zip(labels2, vals2)):
        c = CL(i + 1)
        S.head(ws, f'{c}10', lab, color=S.C_SEC2)
        S.big(ws, f'{c}11', f'=IF({g},"",{v})', fill_=S.C_YEL if i == 6 else S.C_VAL,
              color=S.C_RED if i == 7 else '000000')
    ws.row_dimensions[10].height = 46
    ws.row_dimensions[11].height = 28
    S.section(ws, 'A13:H13', '③ 要处理的（0 就不用管）')
    todo = [
        ('【业务明细】红字（※，这一行不算）', f'COUNTIF(业务核对,"※*")', '这一行没算进往来和利润，每日账簿那天会对不上；照提示改。'),
        ('【业务明细】琥珀字（△，照算，看一下）', f'COUNTIF(业务核对,"△*")', '照算，看一下是不是记对了。'),
        ('【数据录入】红字（※）', f'COUNTIF(流水核对,"※*")', '账户不在档案、没填日期、收支都填……这一笔账户余额可能没算进去。'),
        ('【数据录入】琥珀字（△）', f'COUNTIF(流水核对,"△*")', '内部转账没写对方账户、余额成负数……'),
        ('【往来单位】红字（※）', f'COUNTIF({WD}!$I${WD1}:$I${WD2},"※*")', '名称重复、期初不对……'),
        ('【基础资料】红字（账户档案、利润项目）', f'COUNTIF({JC}!$F${ACC1}:$F${ACC2},"※*")+COUNTIF({JC}!$W${PI1}:$W${PI2},"※*")',
         '账户名称重复、利润项目没选收入还是支出……'),
        ('这一年对不上的月份', 'COUNTIF($B$24:$M$24,"<>0")-COUNTIF($B$24:$M$24,"")', '下面④有每个月的差额；去【每日账簿】选那个月，看哪一天不平。'),
    ]
    for j, (lab, f, tip) in enumerate(todo):
        r = 14 + j
        ws.merge_cells(f'A{r}:B{r}')
        S.put(ws, f'A{r}', lab, font=Font(name=S.FONT, size=10), fill_=S.C_VAL,
              al=Alignment(horizontal='left', vertical='center'))
        S.big(ws, f'C{r}', f'={f}', fmt='0')
        ws.merge_cells(f'D{r}:H{r}')
        S.put(ws, f'D{r}', tip, font=Font(name=S.FONT, size=9, color=S.C_AMBER),
              al=Alignment(horizontal='left', vertical='center', wrap_text=True))
    ws.conditional_formatting.add('C14:C20', FormulaRule(formula=['AND(ISNUMBER(C14),C14>0)'],
                                                         font=Font(color=S.C_RED, bold=True)))
    S.section(ws, 'A22:M22', '④ 这一年每个月的差额（0＝那个月每天都平）和利润')
    S.head(ws, 'A23', '月份')
    S.put(ws, 'A24', '差额', font=Font(name=S.FONT, size=10, bold=True), fill_=S.C_LABEL)
    S.put(ws, 'A25', '利润', font=Font(name=S.FONT, size=10, bold=True), fill_=S.C_LABEL)
    for m in range(1, 13):
        c = CL(m + 1)
        S.head(ws, f'{c}23', f'{m}月')
        ws[f'{c}27'] = f'=DATE(YEAR({d}),{m},1)'
        ws[f'{c}28'] = f'=MIN(EOMONTH({c}27,0),最后记录日)'
        ws[f'{c}29'] = f'=MAX({c}27,IF(ISNUMBER(账簿启用日),账簿启用日,0))'
        ws[f'{c}30'] = f'=IF({month_ok(f"{c}27")},1,0)'
        ym = f'(YEAR({d})*100+{m})'
        pl = f'ROUND(SUMIFS(业务收入,业务月键,{ym})-SUMIFS(业务支出,业务月键,{ym}),2)'
        S.calc(ws, f'{c}25', f'=IF({c}30<>1,"",{pl})', fmt=S.MONEY, color='000000')
        S.calc(ws, f'{c}24', f'=IF({c}30<>1,"",ROUND({avail(f"{c}28")}-{avail(f"{c}29-1")}-{c}25,2))', fmt=S.MONEY,
               color='000000')
    ws.conditional_formatting.add('B24:M24', FormulaRule(formula=['AND(ISNUMBER(B24),ABS(B24)>=0.005)'],
                                                         font=Font(color=S.C_RED, bold=True), fill=S.fill('FFE5E5')))
    for r in range(27, 31):
        ws.row_dimensions[r].hidden = True
    S.section(ws, 'A32:H32', '⑤ 目录（点表名跳过去）')
    for j, (name, tip) in enumerate(TOC):
        r = 33 + j
        S.link(ws, f'A{r}', name, f"'{name}'!A1")
        ws.merge_cells(f'B{r}:H{r}')
        S.put(ws, f'B{r}', tip, font=Font(name=S.FONT, size=10), al=Alignment(horizontal='left', vertical='center'))
    S.widths(ws, {'A': 20, 'B': 18, 'C': 17, 'D': 19, 'E': 17, 'F': 16, 'G': 17, 'H': 18, 'I': 14, 'J': 14, 'K': 14,
                  'L': 14, 'M': 14})
    S.hide_cols(ws, 'X', 'Y')
    return ws
