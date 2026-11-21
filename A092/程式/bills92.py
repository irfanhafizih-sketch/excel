"""bills92.py：银行承兑汇票台帐（一张一行）、票据汇总（按公司、在手明细、按月），基础资料加「八、票据公司」。

（2026-11-21：她的旧日报表还没传上来，先照一般的承兑汇票台帐做；旧表到了以后照她的栏位调整、把票搬进来。）

【基础资料】八、票据公司：10 格（现在用的 5 家＋预留 5 家；创盛𨫎 先放着），台帐选公司、汇总按这里列。
【票据台帐】一张票一行：公司、收到/开出、日期、票号、种类、出票人、出票日、到期日、承兑行、金额、前手/收款人、
  去向（空着＝还在手上 / 还没兑付；收到的票：背书转让、贴现、托收、退回；开出的票：到期兑付、退回）、去向日期、
  背书给/贴现行、贴现息、实收金额（自动）、备注；状态、距到期天数、核对自动。
【票据汇总】选起止日期：① 每家公司 期初在手、本期收到、背书、贴现、托收、退回、期末在手（开出的票：期初未兑付、
  本期开出、本期兑付、期末未兑付）② 截止日还在手上（收到的）和还没兑付（开出的）的票，按到期日排 ③ 管理年度每个月。
贴现、托收收到的钱照样在【数据录入】记一笔收入（类别选「票据贴现」之类），贴现息记一笔支出；台帐只管票。"""
from copy import copy

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation

from layout92 import *

PJ, PH = '票据台帐', '票据汇总'
N_BILL = 2000
B1, B2 = 5, 5 + N_BILL - 1
N_BCO = 10
BC1, BC2 = 11, 10 + N_BCO                         # 基础资料 AC11:AC20
GO = ['背书转让', '贴现', '托收', '到期兑付', '退回']
NEVER = 99999                                     # 还没处理掉（去向日期用的「很晚」）
COLS = [('A', '序号'), ('B', '公司 ★'), ('C', '收到/开出 ★'), ('D', '收票/开票日期 ★'), ('E', '票据号码 ★'), ('F', '票据种类'),
        ('G', '出票人'), ('H', '出票日期'), ('I', '到期日 ★'), ('J', '承兑银行'), ('K', '票面金额 ★'),
        ('L', '前手（从谁收的）/ 收款人（开给谁）'), ('M', '去向（空着＝在手 / 未兑付）'), ('N', '去向日期'),
        ('O', '背书给 / 贴现行 / 入账账户'), ('P', '贴现息 / 费用'), ('Q', '实收金额\n(自动)'), ('R', '备注'),
        ('S', '状态\n(自动)'), ('T', '距到期天数\n(自动)'), ('U', '核对')]
HIDE = [('V', '公司序'), ('W', '方向码'), ('X', '日序'), ('Y', '去向码'), ('Z', '去向日用'), ('AA', '到期日序'), ('AB', '明细键')]


def _cp(src, dst, **kw):
    dst._style = copy(src._style)
    for k, v in kw.items():
        setattr(dst, k, v)


def jichu(wb, companies):
    ws = wb['基础资料']
    assert ws['AC9'].value is None and ws['AC10'].value is None
    ws['AC9'] = '八、票据公司（最多 10 家：【票据台帐】选公司、【票据汇总】按这里一家一行）'
    for c in ('AC9', 'AD9', 'AE9'):
        _cp(ws['AC3'], ws[c])
    ws.merge_cells('AC9:AE9')
    for c, h in (('AC', '票据公司 ★'), ('AD', '说明')):
        ws[f'{c}10'] = h
        _cp(ws['AC4'], ws[f'{c}10'])
    for i, r in enumerate(range(BC1, BC2 + 1)):
        _cp(ws['AC5'], ws[f'AC{r}'])
        _cp(ws['AE5'], ws[f'AD{r}'])
        ws[f'AC{r}'] = companies[i] if i < len(companies) else None
    ws['AD11'] = '名称写简称就行，不能重复'
    from rev92 import setname
    setname(wb, '票据公司表', f'基础资料!$AC${BC1}:$AC${BC2}')
    setname(wb, '票据去向表', f'基础资料!$AF${BC1}:$AF${BC1 + len(GO) - 1}')
    ws['AF10'] = '去向'
    for i, g in enumerate(GO):
        ws[f'AF{BC1 + i}'] = g
    ws.column_dimensions['AF'].hidden = True


def ledger(wb):
    src = wb['数据录入']
    ws = wb.create_sheet(PJ, wb.sheetnames.index('数据录入') + 1)
    ws.sheet_properties.tabColor = '1F4E79'
    ws.sheet_view.showGridLines = False
    ws['A1'] = '票据台帐 · 银行承兑汇票（收到的、开出的都在这一张，一张票一行）'
    ws['A2'] = ('收到的票：去向空着＝还在手上；背书给别人、贴现、到期托收、退回时，选去向、填去向日期（贴现填贴现息，实收金额自动算）。'
                '开出的票：去向空着＝还没兑付；到期兑付了选「到期兑付」。贴现、托收收到的钱照样在【数据录入】记一笔收入，台帐只管票。')
    for c in ('A1', 'A2'):
        _cp(src[c], ws[c])
    ws.merge_cells('A1:U1')
    ws.merge_cells('A2:U2')
    for c in range(1, 22):
        _cp(src['A1'], ws.cell(1, c))
        _cp(src['A2'], ws.cell(2, c))
    ws['A1'] = '票据台帐 · 银行承兑汇票（收到的、开出的都在这一张，一张票一行）'
    ws['A2'].alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 36
    ws.row_dimensions[3].height = 30
    ws.row_dimensions[4].height = 42
    # 第 3 行：在手、未兑付
    for a, t in (('B3', '收到·在手'), ('F3', '开出·未兑付')):
        ws[a] = t
        _cp(src['A3'], ws[a])
    ws['C3'] = f'=COUNTIFS($W${B1}:$W${B2},1,$Y${B1}:$Y${B2},0,$E${B1}:$E${B2},"<>")'
    ws['D3'] = f'=ROUND(SUMIFS($K${B1}:$K${B2},$W${B1}:$W${B2},1,$Y${B1}:$Y${B2},0),2)'
    ws['G3'] = f'=COUNTIFS($W${B1}:$W${B2},2,$Y${B1}:$Y${B2},0,$E${B1}:$E${B2},"<>")'
    ws['H3'] = f'=ROUND(SUMIFS($K${B1}:$K${B2},$W${B1}:$W${B2},2,$Y${B1}:$Y${B2},0),2)'
    for a in ('C3', 'D3', 'G3', 'H3'):
        _cp(src['B3'], ws[a])
    ws['C3'].number_format = ws['G3'].number_format = '#,##0" 张"'
    ws['J3'] = '这一行是全部公司、到今天为止；按日期、按公司看去【票据汇总】。'
    _cp(src['N3'], ws['J3'])
    ws.merge_cells('J3:U3')
    hdr = src['A4']
    for c, h in COLS + HIDE:
        ws[f'{c}4'] = h
        _cp(hdr, ws[f'{c}4'])
    inp, gray, gtxt, money, date = src['D5'], src['A5'], src['Q5'], src['G5'], src['B5']
    widths = dict(A=6, B=12, C=10, D=16, E=22, F=12, G=18, H=16, I=12, J=18, K=14, L=22, M=14, N=12, O=20, P=11, Q=14, R=16,
                  S=27, T=10, U=40)
    for c, w in widths.items():
        ws.column_dimensions[c].width = w
    for c, h in HIDE:
        ws.column_dimensions[c].hidden = True
        ws.column_dimensions[c].width = 9
    st = {}
    for c, h in COLS:
        if c in 'DHIN':
            st[c] = date
        elif c in 'KP':
            st[c] = money
        elif c in 'AQ':
            st[c] = gray
        elif c == 'T':
            st[c] = gray
        elif c in 'SU':
            st[c] = gtxt
        else:
            st[c] = inp
    for r in range(B1, B2 + 1):
        for c, h in COLS:
            _cp(st[c], ws[f'{c}{r}'])
        ws[f'Q{r}'].number_format = '#,##0.00'
        ws[f'T{r}'].number_format = '#,##0'
        ws.row_dimensions[r].height = 16.5
        for c, f in row_formulas(r).items():
            ws[f'{c}{r}'] = f
    ws.freeze_panes = 'C5'
    ws.auto_filter.ref = f'A4:U{B2}'
    for f1, col in (('票据公司表', 'B'), ('"收到,开出"', 'C'), ('"银行承兑汇票,商业承兑汇票"', 'F'), ('票据去向表', 'M')):
        dv = DataValidation(type='list', formula1=f1, allow_blank=True, showErrorMessage=False)
        dv.add(f'{col}{B1}:{col}{B2}')
        ws.add_data_validation(dv)
    red = PatternFill('solid', fgColor='FFFFC7CE')
    ws.conditional_formatting.add(f'U{B1}:U{B2}', FormulaRule(formula=[f'LEFT(U{B1},1)="※"'], font=Font(color='FFC00000', b=True)))
    ws.conditional_formatting.add(f'U{B1}:U{B2}', FormulaRule(formula=[f'LEFT(U{B1},1)="△"'], font=Font(color='FF9C5700')))
    ws.conditional_formatting.add(f'S{B1}:S{B2}', FormulaRule(formula=[f'ISNUMBER(SEARCH("到期",S{B1}))'], fill=red))
    from rev92 import setname
    for nm, c in (('票据公司序', 'V'), ('票据方向', 'W'), ('票据日', 'X'), ('票据去向', 'Y'), ('票据去向日', 'Z'),
                  ('票据到期', 'AA'), ('票据金额', 'K'), ('票据贴息', 'P'), ('票据号', 'E'), ('票据明细键', 'AB'),
                  ('票据核对', 'U')):
        setname(wb, nm, f"{PJ}!${c}${B1}:${c}${B2}")


def row_formulas(r):
    chk = [
        (f'$B{r}=""', '※没选公司'),
        (f'$V{r}=0', '※公司不在【基础资料】八、票据公司'),
        (f'$W{r}=0', '※「收到/开出」要选一个'),
        (f'NOT(ISNUMBER($D{r}))', '※收票/开票日期没填，或者不是日期'),
        (f'$E{r}=""', '※票据号码没填'),
        (f'COUNTIF($E${B1}:$E{r},$E{r})>1', '※票据号码跟上面重复了'),
        (f'N($K{r})<=0', '※票面金额没填'),
        (f'NOT(ISNUMBER($I{r}))', '※到期日没填，或者不是日期'),
        (f'$I{r}<$D{r}', '※到期日早于收票/开票日期'),
        (f'AND($M{r}<>"",$Y{r}=0)', '※去向只能选：背书转让、贴现、托收、到期兑付、退回'),
        (f'AND($W{r}=1,$Y{r}=4)', '※收到的票到期收款请选「托收」'),
        (f'AND($W{r}=2,$Y{r}>=1,$Y{r}<=3)', '※开出的票只能选「到期兑付」或「退回」'),
        (f'AND($Y{r}>0,NOT(ISNUMBER($N{r})))', '△选了去向，去向日期要填（没填就当还在手上）'),
        (f'AND($Y{r}>0,ISNUMBER($N{r}),N($N{r})<N($D{r}))', '※去向日期早于收票/开票日期'),
        (f'AND($Y{r}=2,N($P{r})=0)', '△贴现了，贴现息没填'),
    ]
    q = '""'
    for cond, msg in reversed(chk):
        q = f'IF({cond},"{msg}",{q})'
    sts = (f'=IF($E{r}="","",IF($W{r}=1,IF($Y{r}=0,IF(AND(ISNUMBER($AA{r}),$AA{r}<TODAY()),"在手·已到期（该托收了）","在手"),'
           f'IF($Y{r}=1,"已背书转让",IF($Y{r}=2,"已贴现",IF($Y{r}=3,"已托收",IF($Y{r}=5,"已退回","？"))))),'
           f'IF($W{r}=2,IF($Y{r}=0,IF(AND(ISNUMBER($AA{r}),$AA{r}<TODAY()),"已到期（兑付了就填去向）","未到期"),'
           f'IF($Y{r}=4,"已兑付",IF($Y{r}=5,"已退回","？"))),"")))')
    return {
        'A': f'=IF($E{r}="","",COUNTA($E${B1}:$E{r}))',
        'Q': f'=IF(AND(OR($Y{r}=2,$Y{r}=3),N($K{r})>0),ROUND(N($K{r})-N($P{r}),2),"")',
        'S': sts,
        'T': f'=IF(AND($E{r}<>"",$Y{r}=0,ISNUMBER($AA{r})),$AA{r}-TODAY(),"")',
        'U': f'=IF(AND($B{r}="",$E{r}="",N($K{r})=0),"",{q})',
        'V': f'=IF($B{r}="",0,IFERROR(MATCH($B{r},票据公司表,0),0))',
        'W': f'=IF($C{r}="收到",1,IF($C{r}="开出",2,0))',
        'X': f'=IF(ISNUMBER($D{r}),INT($D{r}),"")',
        'Y': f'=IF($M{r}="",0,IFERROR(MATCH($M{r},票据去向表,0),0))',
        'Z': f'=IF($Y{r}=0,{NEVER},IF(ISNUMBER($N{r}),INT($N{r}),{NEVER}))',
        'AA': f'=IF(ISNUMBER($I{r}),INT($I{r}),"")',
        'AB': (f'=IF(OR($E{r}="",$V{r}=0,$W{r}=0,NOT(ISNUMBER($X{r}))),0,IF(AND($X{r}<=票汇截止,$Z{r}>票汇截止),'
               f'N($AA{r})*10000+ROW(),0))'),
    }


def summary(wb, companies_n=N_BCO):
    src = wb['汇报表']
    ws = wb.create_sheet(PH, wb.sheetnames.index('核对表'))
    ws.sheet_properties.tabColor = '375623'
    ws.sheet_view.showGridLines = False
    title, note, lab, inp, hdr = src['A1'], src['A2'], src['A3'], src['B3'], src['A7']
    num, txt = src['B8'], src['A8']
    ws['A1'] = '票据汇总 · 银行承兑汇票（按公司、在手明细、按月）'
    ws['A2'] = ('改上面两个日期就行（空着＝管理年度全年）。①每家公司一行；②截止日还在手上、还没兑付的票按到期日排，'
                '7 天、30 天内到期的标出来；③管理年度每个月。')
    for c in range(1, 19):
        _cp(title, ws.cell(1, c))
        _cp(note, ws.cell(2, c))
    ws['A1'] = '票据汇总 · 银行承兑汇票（按公司、在手明细、按月）'
    ws.merge_cells('A1:R1')
    ws.merge_cells('A2:R2')
    ws['A2'].alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 36
    ws['B3'], ws['E3'] = '起始日期', '截止日期'
    _cp(lab, ws['B3'])
    _cp(lab, ws['E3'])
    for a in ('C3', 'D3', 'F3', 'G3'):
        _cp(inp, ws[a])
        ws[a].number_format = 'yyyy/mm/dd'
    ws.merge_cells('C3:D3')
    ws.merge_cells('F3:G3')
    ws['H3'] = ('=IF(票汇截止<票汇起始,"※截止日期早于起始日期","期间："&TEXT(票汇起始,"yyyy-mm-dd")&" ～ "&TEXT(票汇截止,"yyyy-mm-dd")'
                '&"（日期空着＝管理年度全年）")')
    _cp(note, ws['H3'])
    ws.merge_cells('H3:P3')
    ws['T3'] = '=IF(ISNUMBER($C$3),INT($C$3),DATE(管理年度,1,1))'
    ws['U3'] = '=IF(ISNUMBER($F$3),INT($F$3),DATE(管理年度,12,31))'
    from rev92 import setname
    setname(wb, '票汇起始', f'{PH}!$T$3')
    setname(wb, '票汇截止', f'{PH}!$U$3')
    # ① 按公司
    ws['A5'] = '① 按公司（收到的票：期初在手＋本期收到−背书−贴现−托收−退回＝期末在手；开出的票：期初未兑付＋开出−兑付＝期末）'
    for c in range(1, 19):
        _cp(lab, ws.cell(5, c), alignment=Alignment(horizontal='left', vertical='center'))
    ws.merge_cells('A5:R5')
    h1 = [('A', '序'), ('B', '公司'), ('C', '期初在手\n张数'), ('D', '期初在手\n金额'), ('E', '本期收到\n张数'), ('F', '本期收到\n金额'),
          ('G', '本期背书'), ('H', '本期贴现'), ('I', '贴现息'), ('J', '本期托收'), ('K', '本期退回'), ('L', '期末在手\n张数'),
          ('M', '期末在手\n金额'), ('N', '核对'), ('O', '开出·期初\n未兑付'), ('P', '本期开出'), ('Q', '本期兑付\n(含退回)'),
          ('R', '开出·期末\n未兑付')]
    for c, h in h1:
        ws[f'{c}6'] = h
        _cp(hdr, ws[f'{c}6'])
    ws.row_dimensions[6].height = 32
    s, e = '票汇起始', '票汇截止'
    base = lambda w: f'票据公司序,$S{{r}},票据方向,{w}'
    r1, r2 = 7, 6 + companies_n
    for i, r in enumerate(range(r1, r2 + 1)):
        ws[f'S{r}'] = i + 1
        ws[f'A{r}'] = f'=IF($B{r}="","",{i + 1})'
        ws[f'B{r}'] = f'=IF(INDEX(票据公司表,{i + 1})="","",INDEX(票据公司表,{i + 1})&"")'
        b1, b2 = base(1).format(r=r), base(2).format(r=r)
        g = f'$B{r}=""'
        f = {
            'C': f'COUNTIFS({b1},票据日,"<"&{s},票据去向日,">="&{s})',
            'D': f'SUMIFS(票据金额,{b1},票据日,"<"&{s},票据去向日,">="&{s})',
            'E': f'COUNTIFS({b1},票据日,">="&{s},票据日,"<="&{e})',
            'F': f'SUMIFS(票据金额,{b1},票据日,">="&{s},票据日,"<="&{e})',
            'G': f'SUMIFS(票据金额,{b1},票据去向,1,票据去向日,">="&{s},票据去向日,"<="&{e})',
            'H': f'SUMIFS(票据金额,{b1},票据去向,2,票据去向日,">="&{s},票据去向日,"<="&{e})',
            'I': f'SUMIFS(票据贴息,{b1},票据去向,2,票据去向日,">="&{s},票据去向日,"<="&{e})',
            'J': f'SUMIFS(票据金额,{b1},票据去向,3,票据去向日,">="&{s},票据去向日,"<="&{e})',
            'K': f'SUMIFS(票据金额,{b1},票据去向,5,票据去向日,">="&{s},票据去向日,"<="&{e})',
            'L': f'COUNTIFS({b1},票据日,"<="&{e},票据去向日,">"&{e})',
            'M': f'SUMIFS(票据金额,{b1},票据日,"<="&{e},票据去向日,">"&{e})',
            'O': f'SUMIFS(票据金额,{b2},票据日,"<"&{s},票据去向日,">="&{s})',
            'P': f'SUMIFS(票据金额,{b2},票据日,">="&{s},票据日,"<="&{e})',
            'Q': f'SUMIFS(票据金额,{b2},票据去向日,">="&{s},票据去向日,"<="&{e})',
            'R': f'SUMIFS(票据金额,{b2},票据日,"<="&{e},票据去向日,">"&{e})',
        }
        for c, x in f.items():
            ws[f'{c}{r}'] = f'=IF({g},"",ROUND({x},2))' if c not in 'CEL' else f'=IF({g},"",{x})'
        ws[f'N{r}'] = (f'=IF({g},"",IF(AND(ROUND(N($D{r})+N($F{r})-N($G{r})-N($H{r})-N($J{r})-N($K{r})-N($M{r}),2)=0,'
                       f'ROUND(N($O{r})+N($P{r})-N($Q{r})-N($R{r}),2)=0),"✓","※期初＋增加−减少≠期末（台帐里有日期不对的票）"))')
    t = r2 + 1
    ws[f'B{t}'] = '合计'
    for c in 'CDEFGHIJKLMOPQR':
        ws[f'{c}{t}'] = f'=ROUND(SUM({c}{r1}:{c}{r2}),2)'
    ws.column_dimensions['S'].hidden = True
    for r in range(r1, t + 1):
        for c, h in h1:
            _cp(num if c not in 'ABN' else txt, ws[f'{c}{r}'])
            if c in 'CEL':
                ws[f'{c}{r}'].number_format = '#,##0'
            elif c not in 'ABN':
                ws[f'{c}{r}'].number_format = '#,##0.00'
        ws.row_dimensions[r].height = 16.5
    for c in 'ABCDEFGHIJKLMNOPQR':
        ws[f'{c}{t}'].font = Font(name='微软雅黑', sz=10, b=True)
    # ② 截止日还在手上、还没兑付的票（按到期日）
    r0 = t + 3
    ws[f'A{r0}'] = '② 截止日还在手上（收到的）、还没兑付（开出的）的票，按到期日排（最多 200 张）'
    for c in range(1, 13):
        _cp(lab, ws.cell(r0, c), alignment=Alignment(horizontal='left', vertical='center'))
    ws.merge_cells(f'A{r0}:L{r0}')
    h2 = [('A', '序'), ('B', '公司'), ('C', '收到/开出'), ('D', '票据号码'), ('E', '出票人'), ('F', '承兑银行'), ('G', '前手/收款人'),
          ('H', '收票/开票日'), ('I', '到期日'), ('J', '票面金额'), ('K', '到截止日\n还有几天'), ('L', '提醒')]
    for c, h in h2:
        ws[f'{c}{r0 + 1}'] = h
        _cp(hdr, ws[f'{c}{r0 + 1}'])
    ws.row_dimensions[r0 + 1].height = 32
    d1 = r0 + 2
    n2 = 200
    for i in range(n2):
        r = d1 + i
        if i == 0:
            ws[f'T{r}'] = '=IFERROR(_xlfn.MINIFS(票据明细键,票据明细键,">0"),0)'
        else:                                    # 上一行已经是 0（排完了）就停，不然会从头再排一次
            ws[f'T{r}'] = f'=IF(N($T{r - 1})=0,0,IFERROR(_xlfn.MINIFS(票据明细键,票据明细键,">"&$T{r - 1}),0))'
        ws[f'U{r}'] = f'=IF(N($T{r})=0,0,MOD($T{r},10000)-{B1 - 1})'
        k = f'$U{r}'
        g = f'{k}=0'
        ix = lambda col: f'INDEX({PJ}!${col}${B1}:${col}${B2},{k})'
        ws[f'A{r}'] = f'=IF({g},"",{i + 1})'
        for c, col in (('B', 'B'), ('C', 'C'), ('D', 'E'), ('E', 'G'), ('F', 'J'), ('G', 'L'), ('H', 'D'), ('I', 'I'), ('J', 'K')):
            ws[f'{c}{r}'] = f'=IF({g},"",{ix(col)}&"")' if c in 'BCDEFG' else f'=IF({g},"",{ix(col)})'
        ws[f'K{r}'] = f'=IF({g},"",IF(ISNUMBER({ix("AA")}),{ix("AA")}-票汇截止,""))'
        ws[f'L{r}'] = f'=IF(OR({g},NOT(ISNUMBER($K{r}))),"",IF($K{r}<0,"已过到期日",IF($K{r}<=7,"7 天内到期",IF($K{r}<=30,"30 天内到期",""))))'
        for c, h in h2:
            _cp(num if c in 'JK' else txt, ws[f'{c}{r}'])
        ws[f'H{r}'].number_format = ws[f'I{r}'].number_format = 'yyyy/mm/dd'
        ws[f'J{r}'].number_format = '#,##0.00'
        ws[f'K{r}'].number_format = '#,##0'
    ws.column_dimensions['T'].hidden = ws.column_dimensions['U'].hidden = True
    red = PatternFill('solid', fgColor='FFFFC7CE')
    ws.conditional_formatting.add(f'L{d1}:L{d1 + n2 - 1}', FormulaRule(formula=[f'OR(L{d1}="已过到期日",L{d1}="7 天内到期")'], fill=red))
    ws.conditional_formatting.add(f'N{r1}:N{r2}', FormulaRule(formula=[f'LEFT(N{r1},1)="※"'], font=Font(color='FFC00000', b=True)))
    # ③ 管理年度每个月（全部公司）
    r3 = d1 + n2 + 2
    ws[f'A{r3}'] = '③ 管理年度每个月（全部公司）'
    for c in range(1, 11):
        _cp(lab, ws.cell(r3, c), alignment=Alignment(horizontal='left', vertical='center'))
    ws.merge_cells(f'A{r3}:J{r3}')
    h3 = [('A', '月份'), ('B', '收到'), ('C', '背书转让'), ('D', '贴现'), ('E', '托收'), ('F', '退回'), ('G', '月末在手'),
          ('H', '开出'), ('I', '兑付(含退回)'), ('J', '月末未兑付')]
    for c, h in h3:
        ws[f'{c}{r3 + 1}'] = h
        _cp(hdr, ws[f'{c}{r3 + 1}'])
    for m in range(1, 13):
        r = r3 + 1 + m
        ms, me = f'DATE(管理年度,{m},1)', f'EOMONTH(DATE(管理年度,{m},1),0)'
        ws[f'A{r}'] = f'=DATE(管理年度,{m},1)'
        b1, b2 = '票据方向,1,票据公司序,">0"', '票据方向,2,票据公司序,">0"'
        ws[f'B{r}'] = f'=ROUND(SUMIFS(票据金额,{b1},票据日,">="&{ms},票据日,"<="&{me}),2)'
        for c, code in (('C', 1), ('D', 2), ('E', 3), ('F', 5)):
            ws[f'{c}{r}'] = f'=ROUND(SUMIFS(票据金额,{b1},票据去向,{code},票据去向日,">="&{ms},票据去向日,"<="&{me}),2)'
        ws[f'G{r}'] = f'=ROUND(SUMIFS(票据金额,{b1},票据日,"<="&{me},票据去向日,">"&{me}),2)'
        ws[f'H{r}'] = f'=ROUND(SUMIFS(票据金额,{b2},票据日,">="&{ms},票据日,"<="&{me}),2)'
        ws[f'I{r}'] = f'=ROUND(SUMIFS(票据金额,{b2},票据去向日,">="&{ms},票据去向日,"<="&{me}),2)'
        ws[f'J{r}'] = f'=ROUND(SUMIFS(票据金额,{b2},票据日,"<="&{me},票据去向日,">"&{me}),2)'
        for c, h in h3:
            _cp(num if c != 'A' else txt, ws[f'{c}{r}'])
            ws[f'{c}{r}'].number_format = 'yyyy"年"m"月"' if c == 'A' else '#,##0.00'
    for c in 'ABCDEFGHIJKLMNOPQR':                 # ①②③ 共用这些列：金额都要放得下 8 位数（粗体合计）
        ws.column_dimensions[c].width = 15
    ws.column_dimensions['A'].width = 11
    ws.column_dimensions['D'].width = 22
    ws.freeze_panes = 'C7'
    return dict(r1=r1, r2=r2, t=t, d1=d1, n2=n2, r3=r3)


def apply(wb, companies):
    jichu(wb, companies)
    ledger(wb)
    return summary(wb)
