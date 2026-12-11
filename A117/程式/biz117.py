"""biz117.py：新加的【往来单位】（往来对象清单）、【业务明细】（每一笔业务一行，利润从这里算）。"""
from openpyxl.styles import Alignment, Font

from layout117 import (WD, YW, WD1, WD2, WD_COLS as W, YW1, YW2, YW_COLS as Y, TYPES, PARTY_TYPES)
import style117 as S

TYPE_ARR = '{' + ','.join(f'"{t}"' for t in TYPES) + '}'
PTYPE_ARR = '{' + ','.join(f'"{t}"' for t in PARTY_TYPES) + '}'


def wanglai(wb):
    ws = wb.create_sheet(WD)
    S.title(ws, '往来单位 · 借给谁、谁借给我们（投资人、被投资方、借款人）', 'I')
    S.note(ws, 'A2:I2', '【业务明细】的往来对象从这里选，名称要唯一，里面不能有 * ? ~（红字的那一行不算）。开账以前就有、还没清的：他欠我们填「期初应收」，'
                        '我们欠他填「期初应付」。被投资方可以填分成比例（我们分他利润的比例，空着＝【基础资料】的默认分成比例）；'
                        '投资人可以填约定金额（约定投进来的总数），【往来款台账】会算还差多少没到位。', height=48)
    S.label(ws, 'A3', '期初应收合计')
    S.big(ws, 'B3', f'=ROUND(SUMIFS(往来期初应收,往来首个,1),2)')
    S.label(ws, 'C3', '期初应付合计')
    S.big(ws, 'D3', f'=ROUND(SUMIFS(往来期初应付,往来首个,1),2)')
    S.label(ws, 'E3', '往来对象')
    S.big(ws, 'F3', f'=COUNTIF(往来首个,1)&" / {WD2 - WD1 + 1}"', fmt='@')
    S.label(ws, 'G3', '红字（※）')
    S.big(ws, 'H3', f'=COUNTIF($I${WD1}:$I${WD2},"※*")', fmt='0')
    ws.row_dimensions[3].height = 30
    heads = [('A', '序号'), ('B', '名称 ★（唯一）'), ('C', '类型'), ('D', '期初应收\n（开账时他欠我们）'),
             ('E', '期初应付\n（开账时我们欠他）'), ('F', '约定金额\n（投资人约定投进来的）'), ('G', '分成比例\n（被投资方，填 80% 或 80）'),
             ('H', '备注'), ('I', '核对'), ('K', '首个'), ('L', '比例(用)')]
    for c, t in heads:
        S.head(ws, f'{c}4', t)
    ws.row_dimensions[4].height = 44
    for r in range(WD1, WD2 + 1):
        S.calc(ws, f'A{r}', f'=IF($B{r}="","",COUNTA($B${WD1}:$B{r}))', align='center')
        S.inp(ws, f'B{r}')
        S.inp(ws, f'C{r}')
        S.inp(ws, f'D{r}', fmt=S.MONEY, align='right')
        S.inp(ws, f'E{r}', fmt=S.MONEY, align='right')
        S.inp(ws, f'F{r}', fmt=S.MONEY, align='right')
        S.inp(ws, f'G{r}', fmt=S.PCT2)
        S.inp(ws, f'H{r}', align='left')
        bad = f'OR(ISNUMBER(FIND("*",$B{r})),ISNUMBER(FIND("?",$B{r})),ISNUMBER(FIND("~",$B{r})))'
        S.calc(ws, f'I{r}', (
            f'=IF($B{r}="",IF(COUNTA($C{r}:$H{r})>0,"※没填名称",""),'
            f'IF({bad},"※名称里不能有 * ? ~（汇总会认错）",'
            f'IF(COUNTIF($B${WD1}:$B{r},$B{r})>1,"※名称重复了（只认上面那一个）",'
            f'IF(AND($D{r}<>"",NOT(ISNUMBER($D{r}))),"※期初应收不是数字",'
            f'IF(AND($E{r}<>"",NOT(ISNUMBER($E{r}))),"※期初应付不是数字",'
            f'IF(OR(N($D{r})<0,N($E{r})<0),"※期初填正数（他欠我们填期初应收，我们欠他填期初应付）",'
            f'IF(AND($G{r}<>"",OR(NOT(ISNUMBER($G{r})),N($G{r})<0,N($G{r})>100)),"※分成比例填 80% 或 80",'
            f'IF(AND($C{r}<>"",ISNA(MATCH($C{r},{PTYPE_ARR},0))),"△类型从下拉选（投资人、被投资方、借款人、其他）",'
            f'IF(AND(N($D{r})>0,N($E{r})>0),"△期初应收、期初应付都填了（一般只填一边）","")))))))))'), align='left')
        ws[f'K{r}'] = f'=IF(OR(TRIM($B{r}&"")="",LEFT($I{r},1)="※"),0,1)'
        ws[f'L{r}'] = f'=IF(ISNUMBER($G{r}),IF($G{r}>1,$G{r}/100,$G{r}),"")'
    S.dv_list(ws, f'C{WD1}:C{WD2}', '"' + ','.join(PARTY_TYPES) + '"')
    S.hint_cf(ws, f'I{WD1}:I{WD2}')
    S.widths(ws, {'A': 6, 'B': 18, 'C': 10, 'D': 15, 'E': 15, 'F': 15, 'G': 13, 'H': 26, 'I': 44, 'J': 2.5, 'K': 6, 'L': 8})
    S.hide_cols(ws, 'J', 'L')
    ws.freeze_panes = f'C{WD1}'
    return ws


def default_amount(r):
    dflt = 'IF(N(默认分成比例)>1,N(默认分成比例)/100,N(默认分成比例))'
    rate = f'IF(N($N{r})>0,IF(INDEX(往来比例,$N{r})="",{dflt},INDEX(往来比例,$N{r})),{dflt})'
    return rate, f'=IF(AND($C{r}="项目利润",ISNUMBER($H{r})),ROUND($H{r}*{rate},2),"")'


def yewu(wb):
    ws = wb.create_sheet(YW)
    S.title(ws, '业务明细 · 每一笔业务记一行（利润从这里算，往来款台账也从这里算）', 'K')
    S.note(ws, 'A2:K2', (
        '类型：借出（借给别人、给被投资方的垫款、每月给被投资人发的工资）／收回（别人还我们）／借入（投资人、别人借给我们）／归还（我们还别人）'
        '——这四种只动往来，不算利润；收回、归还连本带息的，金额填本金，利息填在「利息」栏（利息算利润）。'
        '利息收入／利息支出（单独收付的利息）、经营收入／经营支出（业务收入、手续费、办公费…，选收支项目）算利润。'
        '项目利润＝被投资方分给我们的利润（填对方利润，金额自动×分成比例），挂在对方的应收上，收到钱或者扣垫款时再记「收回」。'
        '金额都填正数。钱进出哪个账户另外记在【数据录入】。'), height=62)
    sums = [('A3', '借出合计', 'B3', '=ROUND(SUMIFS(业务金额,业务类型码,1,业务日序,">0"),2)'),
            ('C3', '收回合计', 'D3', '=ROUND(SUMIFS(业务金额,业务类型码,2,业务日序,">0"),2)'),
            ('E3', '借入合计', 'F3', '=ROUND(SUMIFS(业务金额,业务类型码,3,业务日序,">0"),2)'),
            ('G3', '归还合计', 'H3', '=ROUND(SUMIFS(业务金额,业务类型码,4,业务日序,">0"),2)'),
            ('I3', '利润合计（收入－支出）', 'J3', '=ROUND(SUM(业务收入)-SUM(业务支出),2)')]
    for la, lt, va, vf in sums:
        S.label(ws, la, lt)
        S.big(ws, va, vf)
    S.big(ws, 'K3', f'="已用 "&COUNTIF($B${YW1}:$B${YW2},"<>")&" / {YW2 - YW1 + 1} 行；红字 "&COUNTIF(业务核对,"※*")&" 行（不算）"',
          fmt='@', color='000000')
    ws.row_dimensions[3].height = 30
    heads = [('A', '序号'), ('B', '日期 ★'), ('C', '类型 ★'), ('D', '往来对象\n（借出、收回、借入、归还、项目利润必填）'),
             ('E', '收支项目\n（经营收入、经营支出用）'), ('F', '金额 ★\n（收回、归还填本金）'), ('G', '利息\n（收回、归还时一起收付的）'),
             ('H', '对方利润\n（项目利润用）'), ('I', '摘要'), ('J', '备注'), ('K', '核对')]
    for c, t in heads:
        S.head(ws, f'{c}4', t)
    hid = [('M', '类型码'), ('N', '对象序'), ('O', '项目序'), ('P', '金额(用)'), ('Q', '利息(用)'), ('R', '日序'),
           ('S', '应收变动'), ('T', '应付变动'), ('U', '收入'), ('V', '支出'), ('X', '利息收入'), ('Y', '利息支出'),
           ('Z', '月键'), ('AA', '键')]
    for c, t in hid:
        ws[f'{c}4'] = t
    ws.row_dimensions[4].height = 58
    for r in range(YW1, YW2 + 1):
        S.calc(ws, f'A{r}', f'=IF($B{r}="","",ROW()-{YW1 - 1})', align='center')
        S.inp(ws, f'B{r}', fmt=S.DATE)
        S.inp(ws, f'C{r}')
        S.inp(ws, f'D{r}')
        S.inp(ws, f'E{r}')
        rate, fdef = default_amount(r)
        S.inp(ws, f'F{r}', fdef, fmt=S.MONEY, align='right')
        S.inp(ws, f'G{r}', fmt=S.MONEY, align='right')
        S.inp(ws, f'H{r}', fmt=S.MONEY, align='right')
        S.inp(ws, f'I{r}', align='left')
        S.inp(ws, f'J{r}', align='left')
        blank = (f'AND($B{r}="",$C{r}="",$D{r}="",$E{r}="",$G{r}="",$H{r}="",$I{r}="",$J{r}="",'
                 f'OR($F{r}="",N($F{r})=0))')
        need = f'OR($M{r}<=4,$M{r}=7)'
        S.calc(ws, f'K{r}', (
            f'=IF({blank},"",'
            f'IF($B{r}="","※没填日期",'
            f'IF(NOT(ISNUMBER($B{r})),"※日期是文字不是日期（像 2026.12.3 这种），改成 2026/12/3",'
            f'IF(OR($B{r}<DATE(2000,1,1),$B{r}>DATE(2100,12,31)),"※日期不对",'
            f'IF(AND(ISNUMBER(账簿启用日),$B{r}<账簿启用日),"※早于账簿启用日期，不算（开账以前的放到【往来单位】的期初）",'
            f'IF($C{r}="","※没选类型",'
            f'IF($M{r}=0,"※类型要从下拉里选",'
            f'IF(AND({need},$D{r}=""),"※这个类型要选往来对象",'
            f'IF(AND({need},$N{r}=0),"※往来对象不在【往来单位】表里（先去加上）",'
            f'IF(AND($F{r}<>"",NOT(ISNUMBER($F{r}))),"※金额不是数字",'
            f'IF(N($F{r})<0,"※金额填正数（方向看类型）",'
            f'IF(AND($G{r}<>"",NOT(ISNUMBER($G{r}))),"※利息不是数字",'
            f'IF(N($G{r})<0,"※利息填正数",'
            f'IF(AND(N($G{r})<>0,$M{r}<>2,$M{r}<>4),"※只有「收回」「归还」可以填利息（单独收付利息选「利息收入」「利息支出」）",'
            f'IF(AND(N($F{r})=0,N($G{r})=0),IF($M{r}=7,"※项目利润没填金额（或者填对方利润）","※金额没填"),'
            f'IF(AND($D{r}<>"",$N{r}=0),"△往来对象不在【往来单位】表里（这一笔照算，往来里看不到）",'
            f'IF(AND($M{r}>=8,$E{r}=""),"△没选收支项目，利润表算在「未分项」",'
            f'IF(AND($M{r}>=8,$O{r}=0),IF(ISNA(MATCH($E{r},利润项目表,0)),'
            f'"△收支项目不在【基础资料】利润项目里，利润表算在「未分项」",'
            f'"△收支项目是"&INDEX(利润项目方向,MATCH($E{r},利润项目表,0))&"类的，跟类型对不上，利润表算在「未分项」"),'
            f'IF(AND($M{r}<8,$E{r}<>""),"△这个类型不用选收支项目（只有经营收入、经营支出用）",'
            f'IF(AND($H{r}<>"",$M{r}<>7),"△只有「项目利润」才用填对方利润",'
            f'IF(AND($M{r}=7,ISNUMBER($H{r}),ABS(N($F{r})-ROUND($H{r}*{rate},2))>=0.005),'
            f'"△金额跟对方利润×分成比例对不上（照金额算）",'
            f'"")))))))))))))))))))))'), align='left')
        ws[f'M{r}'] = f'=IF($C{r}="",0,IFERROR(MATCH($C{r},{TYPE_ARR},0),0))'
        ws[f'N{r}'] = (f'=IF(OR($D{r}="",ISNUMBER(FIND("*",$D{r})),ISNUMBER(FIND("?",$D{r})),ISNUMBER(FIND("~",$D{r}))),0,'
                       f'IFERROR(IF(INDEX(往来首个,MATCH($D{r},往来名称,0))=1,MATCH($D{r},往来名称,0),0),0))')
        ws[f'O{r}'] = (f'=IF(OR($M{r}<8,$E{r}=""),0,IFERROR(IF(INDEX(利润项目方向,MATCH($E{r},利润项目表,0))='
                       f'IF($M{r}=8,"收入","支出"),MATCH($E{r},利润项目表,0),0),0))')
        ws[f'P{r}'] = f'=IF(ISNUMBER($F{r}),$F{r},0)'
        ws[f'Q{r}'] = f'=IF(ISNUMBER($G{r}),$G{r},0)'
        ws[f'R{r}'] = f'=IF(AND(ISNUMBER($B{r}),$M{r}>0,LEFT($K{r},1)<>"※"),INT($B{r}),0)'
        ws[f'S{r}'] = f'=IF($R{r}=0,0,CHOOSE($M{r},$P{r},-$P{r},0,0,0,0,$P{r},0,0))'
        ws[f'T{r}'] = f'=IF($R{r}=0,0,CHOOSE($M{r},0,0,$P{r},-$P{r},0,0,0,0,0))'
        ws[f'U{r}'] = f'=IF($R{r}=0,0,CHOOSE($M{r},0,$Q{r},0,0,$P{r},0,$P{r},$P{r},0))'
        ws[f'V{r}'] = f'=IF($R{r}=0,0,CHOOSE($M{r},0,0,0,$Q{r},0,$P{r},0,0,$P{r}))'
        ws[f'X{r}'] = f'=IF($R{r}=0,0,CHOOSE($M{r},0,$Q{r},0,0,$P{r},0,0,0,0))'
        ws[f'Y{r}'] = f'=IF($R{r}=0,0,CHOOSE($M{r},0,0,0,$Q{r},0,$P{r},0,0,0))'
        ws[f'Z{r}'] = f'=IF($R{r}=0,0,YEAR($B{r})*100+MONTH($B{r}))'
        ws[f'AA{r}'] = f'=IF(OR($R{r}=0,$N{r}=0),0,$R{r}*10000+ROW()-{YW1 - 1})'
    S.dv_date(ws, f'B{YW1}:B{YW2}')
    S.dv_list(ws, f'C{YW1}:C{YW2}', '"' + ','.join(TYPES) + '"')
    S.dv_list(ws, f'D{YW1}:D{YW2}', '往来名称')
    S.dv_list(ws, f'E{YW1}:E{YW2}', '利润项目表')
    S.hint_cf(ws, f'K{YW1}:K{YW2}')
    S.widths(ws, {'A': 8, 'B': 12, 'C': 10, 'D': 16, 'E': 14, 'F': 15, 'G': 13, 'H': 14, 'I': 30, 'J': 18, 'K': 46,
                  'L': 2.5})
    S.hide_cols(ws, 'L', 'AA')
    ws.freeze_panes = f'C{YW1}'
    return ws
