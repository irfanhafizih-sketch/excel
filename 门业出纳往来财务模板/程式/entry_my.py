"""录入本：基础资料、数据录入、销售出货、采购入库、使用说明、_联动。公式的范围都从表头那行开始，在第一行上面插行也不会漏。"""
from openpyxl.utils import column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from lay_my import *
from sty import *

E = EDGE


def span(sheet, col, top=4):
    return f'{sheet}!${col}${top}:${col}${E}'


def base(wb):
    ws = sheet(wb, JC, '基础资料 · 账户、收支类别、客户、供应商都在这里维护', '淡黄色格子要填，灰色是公式。名称不能重复，中间可以留空行。客户、供应商没登记也能用：报表会自动接在后面，核对栏会提醒。',
               [6.8, 17, 10, 15, 13, 27, 2.5, 19, 11, 12, 2.5, 26, 10, 14, 15, 2.5, 26, 14, 15, 2.5, 13, 11, 2.5, 11, 11, 17, 2.5, 21, 16, 100], '7030A0', home=False)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 34, 30
    st = Stamp(ws)
    blocks = [('A', 'F', f'一、账户档案（留 {N_ACC} 个位置）', BLUE), ('H', 'J', '二、收支类别', BLUE), ('L', 'O', f'三、客户（留 {N_KH} 个）', PURPLE), ('Q', 'S', f'四、供应商（留 {N_GY} 个）', PURPLE),
              ('U', 'V', '五、入库类型', PURPLE), ('X', 'Z', '六、下拉名单', PURPLE), ('AB', 'AC', '七、参数', BLUE)]
    for a, b, t, bg in blocks:
        for c in range(CI(a), CI(b) + 1):
            head(ws, (3, c), None, bg)
        ws.merge_cells(f'{a}3:{b}3'); head(ws, f'{a}3', t, bg, 11)
    for a, t in dict(A='序号', B='账户名称 ★\n（唯一）', C='账户类型', D='期初余额', E='启用日期', F='核对', H='收/支类别 ★', I='属性 ★', J='归到哪里 ★', L='客户名称', M='业务员', N='期初应收\n（预收填负数）', O='核对',
                     Q='供应商名称', R='期初应付\n（预付填负数）', S='核对', U='类型', V='默认计价', X='经办人', Y='业务员', Z='其他对方单位', AB='参数', AC='值').items():
        head(ws, f'{a}4', t, PURPLE if a in 'LMNOQRSUVXYZ' else BLUE)
    def inp(r, col, v, fmt=None, h='center'):
        st(r, CI(col), v, (col, fmt), fmt=fmt, h=h, bg=IN)
    def aut(r, col, v, fmt=None, h='center'):
        st(r, CI(col), v, (col, fmt), fmt=fmt, h=h, bg=AUTO, color='7F7F7F')
    for r in range(5, 5 + N_ACC):
        aut(r, 'A', f'=IF($B{r}="","",COUNTA($B$4:$B{r})-1)', '0')
        for c in 'BC':
            inp(r, c, None)
        inp(r, 'D', None, '#,##0.00'); inp(r, 'E', None, DAYIN)
        aut(r, 'F', f'=IF($B{r}="",IF(OR(N($D{r})<>0,$C{r}<>""),"※没写账户名称",""),IF(COUNTIF($B$5:$B${4 + N_ACC},$B{r})>1,"※账户名称重复了",IF($D{r}="","※期初余额没填（没有就填 0）",'
                    f'IF(AND(N($E{r})>0,COUNTIFS({span(LS, L["账户"])},$B{r},{span(LS, L["日期"])},"<"&N($E{r}))>0),"※有流水早于启用日期",""))))', h='left')
    for r in range(5, 5 + N_LB):
        inp(r, 'H', None); inp(r, 'I', None); inp(r, 'J', None)
    for r in range(5, 5 + N_KH):
        inp(r, 'L', None, h='left'); inp(r, 'M', None); inp(r, 'N', None, '#,##0.00', 'right')
        aut(r, 'O', f'=IF($L{r}="",IF(N($N{r})<>0,"※没写客户名称",""),IF(COUNTIF($L$5:$L${4 + N_KH},$L{r})>1,"※客户重复了",""))', h='left')
    for r in range(5, 5 + N_GY):
        inp(r, 'Q', None, h='left'); inp(r, 'R', None, '#,##0.00', 'right')
        aut(r, 'S', f'=IF($Q{r}="",IF(N($R{r})<>0,"※没写供应商名称",""),IF(COUNTIF($Q$5:$Q${4 + N_GY},$Q{r})>1,"※供应商重复了",""))', h='left')
    for r in range(5, 5 + N_LX):
        inp(r, 'U', None); inp(r, 'V', None)
    for r in range(5, 5 + N_RY):
        for c in 'XYZ':
            inp(r, c, None)
    for i, (a, b) in enumerate(ACCOUNTS):
        r = 5 + i
        ws[f'B{r}'].value, ws[f'C{r}'].value, ws[f'D{r}'].value = a, b, 0
    for i, (a, b, c) in enumerate(CATS):
        r = 5 + i
        ws[f'H{r}'].value, ws[f'I{r}'].value, ws[f'J{r}'].value = a, b, c
    for i, (a, b) in enumerate(TYPES):
        ws[f'U{5 + i}'].value, ws[f'V{5 + i}'].value = a, b
    for col, xs in (('X', JB), ('Y', YWY), ('Z', DFDW)):
        for i, v in enumerate(xs):
            ws[f'{col}{5 + i}'].value = v
    import datetime as dt
    P = [('往来启用日期', dt.datetime(2026, 12, 1), DAYIN, '期初应收、期初应付是这一天之前的欠款。早于这一天的出货、入库、收付款不再算进往来（资金照算）。'),
         ('销售金额取哪一栏', '出货收款金额', None, '「出货收款金额」＝导出表 CA 栏（按你写的要求）；想改用订单总金额，选「总金额」＝BP 栏。'),
         ('应收超过几天提醒', 60, '0', '【应收明细】【应付明细】超过这个天数标红，首页也会提醒。')]
    for i, (a, v, fm, t) in enumerate(P):
        r = 5 + i
        put(ws, f'AB{r}', a, h='center', bg=AUTO, bold=True); inp(r, 'AC', v, fm); put(ws, f'AD{r}', t, size=9, color='8B5E00', box=False)
    for r, t in ((9, '「归到哪里」怎么选：'), (10, '应收＝收客户货款；订金＝收客户订金（写了单号、货还没出的，先当预收，不拿去冲别的单）'), (11, '应付＝付供应商货款；费用＝房租、工资、水电这些花费；其他收入＝利息、退税这些'),
                 (12, '不算经营＝借款、员工借支、股东投入、账户互转，只影响资金，不进经营粗算')):
        put(ws, f'AB{r}', t, size=9, color='8B5E00', box=False)
    dv(ws, f'I5:I{4 + N_LB}', '"收入,支出,内部转账"', True); dv(ws, f'J5:J{4 + N_LB}', '"' + ','.join(GD) + '"', True); dv(ws, f'V5:V{4 + N_LX}', '"按件,按方"', True)
    dv(ws, 'AC6', '"出货收款金额,总金额"', True); dv(ws, f'M5:M{4 + N_KH}', '录_业务员'); dv(ws, f'C5:C{4 + N_ACC}', '"现金,银行,微信,第三方,备用金"')
    for c in ('F', 'O', 'S'):
        marks(ws, f'{c}5:{c}{4 + dict(F=N_ACC, O=N_KH, S=N_GY)[c]}')
    ws.conditional_formatting.add(f'J5:J{4 + N_LB}', FormulaRule(formula=['AND($H5<>"",$J5="")'], fill=fill_bg('FFFFD7D7')))
    ws.freeze_panes = 'A5'
    nm = lambda n, ref: wb.defined_names.__setitem__(n, DefinedName(n, attr_text=ref))
    for n, col, k in (('录_账户', 'B', N_ACC), ('录_类别', 'H', N_LB), ('录_客户', 'L', N_KH), ('录_供应商', 'Q', N_GY), ('录_类型', 'U', N_LX), ('录_经办人', 'X', N_RY), ('录_业务员', 'Y', N_RY), ('录_对方', 'Z', N_RY)):
        nm(n, f"{JC}!${col}$5:INDEX({JC}!${col}$5:${col}${4 + k},IFERROR(LOOKUP(1,0/({JC}!${col}$5:${col}${4 + k}<>\"\"),ROW({JC}!${col}$5:${col}${4 + k}))-4,1))")


def fill_bg(c):
    from openpyxl.styles import PatternFill
    return PatternFill(bgColor=c)


def _jc(col, n):
    return f'{JC}!${col}$5:${col}${4 + n}'


def f_ls(r):
    """数据录入一行的公式"""
    c = {k: f'${v}{r}' for k, v in L.items()}
    up = lambda k: f'${L[k]}$4:{c[k]}'
    lb = f'MATCH({c["类别"]},{_jc("H", N_LB)},0)'
    ok = [(f'{c["有"]}=0', 'IF(COUNTA($B{0},$E{0}:$F{0},$J{0}:$Q{0})>0,"△只写了一半","")'.replace('{0}', str(r))),
          (f'{c["账户"]}=""', '"※没选账户"'), (f'ISNA(MATCH({c["账户"]},{_jc("B", N_ACC)},0))', '"※这个账户不在【基础资料】里"'),
          (f'{c["日期"]}=""', '"※没填日期，这一笔不会进任何月份"'), (f'NOT(ISNUMBER({c["日期"]}))', '"※日期是文字不是日期（像 2026.6.28 这种）"'),
          (f'OR({c["日期"]}<43831,{c["日期"]}>55153)', '"※日期的年份不对"'),
          (f'AND({c["收入"]}<>"",{c["支出"]}<>"")', '"※收入和支出不能同时填"'), (f'AND(N({c["收入"]})=0,N({c["支出"]})=0)', '"※收入和支出都没填"'),
          (f'OR(N({c["收入"]})<0,N({c["支出"]})<0)', '"※金额不能填负数，方向反了就换一列填"'),
          (f'{c["类别"]}=""', '"※没选收支类别"'), (f'ISNA({lb})', '"※收支类别不在【基础资料】里"'),
          (f'{c["归码"]}=0', '"※这个类别在【基础资料】没选「归到哪里」"'),
          (f'AND({c["属性"]}="内部转账",{c["对方"]}="")', '"△内部转账要在「对方账户」写上另一头"'), (f'AND({c["属性"]}="内部转账",{c["对方"]}={c["账户"]})', '"※对方账户跟本账户是同一个"'),
          (f'AND({c["属性"]}<>"内部转账",{c["对方"]}<>"")', '"△填了对方账户，但类别不是内部转账"'),
          (f'AND(OR({c["归码"]}=1,{c["归码"]}=5),{c["客户"]}="")', '"△没选客户，这笔不冲应收"'), (f'AND({c["归码"]}=2,{c["供应商"]}="")', '"△没选供应商，这笔不冲应付"'),
          (f'AND({c["属性"]}="收入",N({c["支出"]})>0)', '"△收入类别填在支出：当退款算，对不对？"'), (f'AND({c["属性"]}="支出",N({c["收入"]})>0)', '"△支出类别填在收入：当退回算，对不对？"'),
          (f'AND({c["客户"]}<>"",ISNA(MATCH({c["客户"]},{_jc("L", N_KH)},0)),ISNA(MATCH({c["客户"]},{span(XS, X["客"])},0)))', '"△新客户（没登记、也没出过货），名字对不对？"'),
          (f'AND({c["供应商"]}<>"",ISNA(MATCH({c["供应商"]},{_jc("Q", N_GY)},0)),ISNA(MATCH({c["供应商"]},{span(RK, R["供应商"])},0)))', '"△新供应商（没登记、也没入过库），名字对不对？"'),
          (f'AND({c["所属"]}<>"",OR(N({c["所属"]})<202001,N({c["所属"]})>205012,MOD(N({c["所属"]}),100)=0,MOD(N({c["所属"]}),100)>12))', '"△所属期要写成 202612 这样"'),
          (f'N({c["余额"]})<0', '"△这一笔之后账户余额是负数，核一下"')]
    return {'序': f'=IF({c["有"]}=0,"",COUNTIF({up("有")},1))',
            '余额': f'=IF(OR({c["有"]}=0,{c["账户"]}=""),"",IFERROR(ROUND(INDEX({_jc("D", N_ACC)},MATCH({c["账户"]},{_jc("B", N_ACC)},0))+SUMIF({up("账户")},{c["账户"]},{up("收入")})-SUMIF({up("账户")},{c["账户"]},{up("支出")}),2),""))',
            '月份': f'=IF(ISNUMBER({c["日期"]}),YEAR({c["日期"]})*100+MONTH({c["日期"]}),"")',
            '属性': f'=IF({c["类别"]}="","",IFERROR(INDEX({_jc("I", N_LB)},{lb}),""))',
            '核对': '=' + chain(ok),
            '有': f'=IF(AND({c["账户"]}="",{c["类别"]}="",N({c["收入"]})=0,N({c["支出"]})=0),0,1)',
            '归码': f'=IF({c["类别"]}="",0,IFERROR(MATCH(INDEX({_jc("J", N_LB)},{lb}),{LK}!$K$5:$K${4 + len(GD)},0),0))'}


def f_xs(r):
    c = {k: f'${v}{r}' for k, v in X.items()}
    num = lambda x: f'IF(ISNUMBER({x}),{x},IFERROR(--SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},",",""),"元","")," ",""),0))'
    d, a, b = c['出货'], c['下单'], c['订单']
    ok = [(f'{c["有"]}=0', '""'), (f'{c["客"]}=""', '"※没有客户名称"'), (f'{c["日"]}<0', '"※出货日期看不懂，改成 2026/12/5，或在「年份」填是哪一年"'),
          (f'AND({c["日"]}>0,OR({c["日"]}<43831,{c["日"]}>55153))', '"※出货日期的年份不对"'),
          (f'AND({c["日"]}=0,{c["收款"]}<>"",{num(c["收款"])}<>0)', '"△有出货金额、没有出货日期，先不算应收"'), (f'AND({c["日"]}>0,{c["额"]}=0)', '"△出货了，但金额是空的"'),
          (f'AND({c["日"]}>0,{c["日"]}<{JC}!$AC$5)', '"△早于往来启用日期，算在期初里"'),
          (f'AND({c["重"]}<>"",COUNTIF({span(XS, X["重"])},{c["重"]})>1)', '"△跟另一行完全一样，是不是贴了两次？"')]
    return {'有': f'=IF(AND({c["客户"]}="",{b}="",{d}="",{c["收款"]}=""),0,1)', '客': f'=TRIM({c["客户"]}&"")',
            '下年': f'=IF({c["有"]}=0,0,IF(ISNUMBER({a}),YEAR({a}),IF(ISNUMBER(FIND("年",{a})),IFERROR(--LEFT({a},FIND("年",{a})-1),0),IFERROR(IF(AND(LEN({b})>=6,--MID({b},3,2)>=1,--MID({b},3,2)<=12,--LEFT({b},2)>=20,--LEFT({b},2)<=50),2000+LEFT({b},2),0),0))))',
            '下月': f'=IF({c["有"]}=0,0,IF(ISNUMBER({a}),MONTH({a}),IFERROR(--MID({a},IF(ISNUMBER(FIND("年",{a})),FIND("年",{a})+1,1),FIND("月",{a})-IF(ISNUMBER(FIND("年",{a})),FIND("年",{a})+1,1)),IFERROR(--MID({b},3,2),0))))',
            '出月': f'=IF(OR({c["有"]}=0,ISNUMBER({d})),0,IFERROR(--LEFT({d},FIND("月",{d})-1),0))',
            '日': f'=IF(OR({c["有"]}=0,{d}=""),0,IF(ISNUMBER({d}),IF({d}>10^7,DATE(INT({d}/10^4),MOD(INT({d}/100),100),MOD({d},100)),INT({d})),IFERROR(IF(ISNUMBER(FIND("年",{d})),DATEVALUE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({d},"年","-"),"月","-"),"日","")),'
                  f'IF(ISNUMBER(FIND("月",{d})),IF(N({c["年份"]})+{c["下年"]}=0,-1,DATE(IF(N({c["年份"]})>0,{c["年份"]},{c["下年"]}+IF({c["出月"]}<{c["下月"]},1,0)),{c["出月"]},--SUBSTITUTE(MID({d},FIND("月",{d})+1,3),"日",""))),DATEVALUE(SUBSTITUTE(SUBSTITUTE({d},".","-"),"/","-")))),-1)))',
            '额': f'=IF({c["有"]}=0,0,ROUND(IF({JC}!$AC$6="总金额",{num(c["总额"])},{num(c["收款"])}),2))', '总': f'=IF({c["有"]}=0,0,ROUND({num(c["总额"])},2))',
            '重': f'=IF({c["日"]}<=0,"","#"&{b}&"|"&{c["客"]}&"|"&{c["送货"]}&"|"&{c["日"]}&"|"&{c["额"]}&"|"&{c["总"]}&"|"&{c["备注"]})', '核对': '=' + chain(ok)}


def f_rk(r):
    c = {k: f'${v}{r}' for k, v in R.items()}
    up = lambda k: f'${R[k]}$4:{c[k]}'
    ok = [(f'{c["有"]}=0', '""'), (f'{c["供应商"]}=""', '"※没写供应商"'), (f'{c["类型"]}=""', '"※没选类型"'), (f'ISNA(MATCH({c["类型"]},{_jc("U", N_LX)},0))', '"※这个类型不在【基础资料】里"'),
          (f'AND({c["日期"]}<>"",NOT(ISNUMBER({c["日期"]})))', '"※日期是文字不是日期"'), (f'AND({c["日期"]}<>"",OR(N({c["日期"]})<43831,N({c["日期"]})>55153))', '"※日期的年份不对"'),
          (f'{c["日期"]}=""', '"△还没回货（没填回货日期），先不算应付"'), (f'AND({c["价码"]}=2,{c["送额"]}="",OR(N({c["宽"]})=0,N({c["长"]})=0))', '"※按方算要填宽和长；按件算就在计价选「按件」"'),
          (f'AND(N({c["回"]})=0,{c["送额"]}="")', '"※没填回货数量"'), (f'AND(N({c["单价"]})=0,{c["送额"]}="")', '"△没有单价"'),
          (f'{c["日期"]}<{JC}!$AC$5', '"△早于往来启用日期，算在期初里"'), (f'ABS(N({c["差"]}))>MAX(1,ABS({c["金额"]})*0.01)', f'"△送货单金额跟算的差 "&TEXT({c["差"]},"0.00")'),
          (f'AND(N({c["订"]})>0,N({c["回"]})<N({c["订"]}))', f'"△还差 "&(N({c["订"]})-N({c["回"]}))&" 没回"'),
          (f'AND(ISNA(MATCH({c["供应商"]},{_jc("Q", N_GY)},0)),MATCH({c["供应商"]},{span(RK, R["供应商"])},0)=ROW()-3)', '"△新供应商（没登记），名字对不对？"')]
    return {'序': f'=IF({c["有"]}=0,"",COUNTIF({up("有")},1))', '有': f'=IF(AND({c["类型"]}="",{c["供应商"]}="",{c["材质"]}="",N({c["回"]})=0,N({c["单价"]})=0,N({c["送额"]})=0),0,1)',
            '价码': f'=IF({c["有"]}=0,0,IF({c["计价"]}="按方",2,IF({c["计价"]}="按件",1,IFERROR(IF(INDEX({_jc("V", N_LX)},MATCH({c["类型"]},{_jc("U", N_LX)},0))="按方",2,1),1))))',
            '面积': f'=IF({c["价码"]}=2,ROUND(N({c["宽"]})*N({c["长"]})/1000000*N({c["回"]}),6),"")', '金额': f'=IF({c["有"]}=0,"",ROUND(IF({c["价码"]}=2,N({c["面积"]}),N({c["回"]}))*N({c["单价"]}),2))',
            '差': f'=IF(OR({c["有"]}=0,{c["送额"]}=""),"",ROUND({c["送额"]}-{c["金额"]},2))', '应付': f'=IF({c["有"]}=0,"",IF({c["送额"]}="",{c["金额"]},ROUND(N({c["送额"]}),2)))', '核对': '=' + chain(ok)}


def left(sheet, k, what):
    """第 3 行：已用、还剩几行带公式"""
    r = {LS: 5, XS: 6, RK: 7}[sheet]
    return (f'="已用 "&{LK}!$C${r}&" 行，带公式的还剩 "&MAX(0,{LK}!$F${r}-{LK}!$B${r})&" 行。"&IF({LK}!$G${r}>0,"※有 "&{LK}!$G${r}&" 行没有公式：从上面整行复制下来再填。",'
            f'IF({LK}!$F${r}-{LK}!$B${r}<=30,"△快用完了：选最后一整行（空白的）复制，往下多选几百行粘贴。","{what}"))')


def ledger(wb, laid):
    W = [6.5, 12.5, 12.5, 15, 28, 13, 13.5, 13.5, 14.5, 20, 18, 13, 9, 9, 12, 12, 16, 9, 11, 40, 2, 6, 6]
    ws = sheet(wb, LS, '数据录入 · 资金流水（所有账户混在一张录）', '选账户 → 余额自动结。收入、支出只填一个。收客户的钱选客户，付供应商的钱选供应商，写上单号就对到那一单；不写单号就先冲最早欠的。账户互转录两行，类别都选「内部转账」。', W, '1F4E79', home=False)
    H = ['序号', '日期 ★', '公司账户 ★', '收/支类别 ★', '摘要内容', '单号\n(订单/送货单)', '收入', '支出', '账户余额', '客户\n(收货款、订金)', '供应商\n(付货款)', '其他单位/\n个人', '经办人', '业务员', '所属期\n(如202612)', '对方账户\n(内部转账)', '备注', '月份', '类别属性', '核对']
    for i, h in enumerate(H, 1):
        head(ws, (4, i), h)
    head(ws, 'V4', '有'); head(ws, 'W4', '归码')
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 30, 36
    s = lambda k, crit: f'=ROUND(SUMIFS(${L[k]}$4:${L[k]}${E},${L["属性"]}$4:${L["属性"]}${E},"{crit}"),2)'
    for a, t in dict(B='收入总额', D='支出总额', F='内部转账净额', H='资金总额').items():
        put(ws, f'{a}3', t, bold=True, h='center', bg=SUB, size=9)
    put(ws, 'C3', s('收入', '<>内部转账'), '#,##0.00', 'center', True, AUTO, 'C00000'); put(ws, 'E3', s('支出', '<>内部转账'), '#,##0.00', 'center', True, AUTO, 'C00000')
    put(ws, 'G3', s('收入', '内部转账') + s('支出', '内部转账').replace('=', '-', 1), '#,##0.00', 'center', True, AUTO, 'C00000')
    put(ws, 'I3', f'=ROUND(SUM({_jc("D", N_ACC)})+SUM($G$4:$G${E})-SUM($H$4:$H${E}),2)', '#,##0.00', 'center', True, AUTO, 'C00000')
    put(ws, 'J3', left(LS, '账户', '内部转账净额应该是 0，不是 0 就是有一头没录。'), size=9, color='8B5E00', box=False)
    st = Stamp(ws)
    fm = {'日期': DAYIN, '收入': '#,##0.00', '支出': '#,##0.00', '余额': '#,##0.00;[Red]-#,##0.00', '所属': '0', '月份': '0', '序': '0'}
    hz = {'摘要': 'left', '备注': 'left', '核对': 'left', '客户': 'left', '供应商': 'left', '收入': 'right', '支出': 'right', '余额': 'right'}
    for r in range(5, 5 + laid):
        f = f_ls(r)
        for k, col in L.items():
            v = f.get(k)
            st(r, CI(col), v, k, fmt=fm.get(k), h=hz.get(k, 'center'), bg=AUTO if v else IN, color='7F7F7F' if v and k != '核对' else None)
    end = E
    for rng, src, sh in ((f'C5:C{end}', '录_账户', True), (f'D5:D{end}', '录_类别', True), (f'J5:J{end}', '录_客户', False), (f'K5:K{end}', '录_供应商', False), (f'L5:L{end}', '录_对方', False), (f'M5:M{end}', '录_经办人', False),
                         (f'N5:N{end}', '录_业务员', False), (f'P5:P{end}', '录_账户', True)):
        dv(ws, rng, src, sh)
    marks(ws, f'T5:T{end}'); marks(ws, 'J3')
    hide(ws, 'V', 'W'); ws.freeze_panes = 'E5'; ws.print_title_rows = '4:4'


def sales(wb, laid):
    ws = sheet(wb, XS, '销售出货 · 系统导出的表整行贴进来', '系统导出表（88 栏，A～CJ）的数据行整块复制，在这里 A 栏下一空行「只粘贴值」。报表只用橙色三栏：C 客户、BY 出货日期、CA 出货收款金额。没出货的订单也可以贴，填上出货日期才算应收。', [11] * 92, '375623', home=False)
    for i in range(1, 93):
        L_ = CL(i)
        show = XS_SHOW.get(L_) or {'CK': 14, 'CL': 13, 'CM': 14, 'CN': 44}.get(L_)
        ws.column_dimensions[L_].width = show or 9
        if i <= 88 and not show:
            ws.column_dimensions[L_].hidden = True; ws.column_dimensions[L_].outlineLevel = 1
    for i, h in enumerate(XS_HEAD, 1):
        head(ws, (4, i), h, GOLD if CL(i) in ('C', 'BY', 'CA') else BLUE)
    for a, t in dict(CK='年份\n(看不出才填)', CL='认出来的\n出货日期', CM='算应收的\n金额', CN='核对').items():
        head(ws, f'{a}4', t, GREEN)
    for a, t in dict(CP='有', CQ='客户', CR='下单年', CS='下单月', CT='总金额', CU='出货月', CV='重复键').items():
        head(ws, f'{a}4', t)
    ws['CJ4'].value = '附图'
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 30, 36
    put(ws, 'A3', left(XS, '客户', '中间的门规格栏是折起来的（点上面的 + 可以展开），整行贴进来时会一起贴上，不影响。'), size=9, color='8B5E00', box=False)
    st = Stamp(ws)
    fm = {'日': 'yyyy/mm/dd;"看不懂";""', '额': '#,##0.00;[Red]-#,##0.00;""'}
    for r in range(5, 5 + laid):
        f = f_xs(r)
        for col in XS_SHOW:
            st(r, CI(col), None, col, h='left' if col in ('C', 'CF') else ('right' if col in ('BM', 'BP', 'CA') else 'center'), bg=IN, fmt='#,##0.00' if col in ('BP', 'CA') else (DAYIN if col in ('A', 'BY') else None))
        st(r, CI('CK'), None, 'CK', h='center', bg=IN)
        for k, v in f.items():
            st(r, CI(X[k]), v, k, fmt=fm.get(k), h='left' if k == '核对' else ('right' if k == '额' else 'center'), bg=AUTO, color='7F7F7F' if k != '核对' else None)
    marks(ws, f'CN5:CN{E}'); marks(ws, 'A3')
    hide(ws, 'CO', 'CP', 'CQ', 'CR', 'CS', 'CT', 'CU', 'CV')
    ws.sheet_properties.outlinePr.summaryRight = True
    ws.freeze_panes = 'D5'; ws.print_title_rows = '4:4'


def inbound(wb, laid):
    W = [6.5, 12.5, 12, 16, 17, 11, 24, 24, 9, 9, 7, 9.5, 9.5, 9, 11, 11, 13, 13, 9.5, 13, 18, 40, 2, 6, 6]
    ws = sheet(wb, RK, '采购入库 · 8 种类型一张录', '门花、玻璃、烤漆加铝板默认按方（宽×长×数量），其他默认按件；这一行不一样就在「计价」改。填了「送货单金额」就按送货单算应付，没填按算出来的金额。同一张送货单的几行，供应商和送货单号写一样。', W, '833C0B', home=False)
    H = ['序号', '回货日期 ★', '类型 ★', '供应商 ★', '送货单号', '单号\n(生产单)', '材质 / 型号 / 款式', '规格 / 工艺 / 颜色', '宽\n(毫米)', '长\n(毫米)', '单位', '订货数量', '已回数量 ★', '计价\n(空＝默认)', '面积\n(平方)', '单价 ★', '金额\n(算出来)', '送货单金额\n(单上写的)', '差异', '应付金额', '备注', '核对']
    for i, h in enumerate(H, 1):
        head(ws, (4, i), h)
    head(ws, 'X4', '有'); head(ws, 'Y4', '价码')
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 30, 36
    put(ws, 'A3', left(RK, '供应商', '只订了货还没回的也可以先录，回货日期空着，不算应付。'), size=9, color='8B5E00', box=False)
    st = Stamp(ws)
    fm = {'日期': DAYIN, '面积': '0.0000##', '单价': '#,##0.00##', '金额': '#,##0.00', '送额': '#,##0.00', '差': '0.00;[Red]-0.00;0.00', '应付': '#,##0.00', '序': '0'}
    hz = {'材质': 'left', '规格': 'left', '供应商': 'left', '备注': 'left', '核对': 'left', '单价': 'right', '金额': 'right', '送额': 'right', '差': 'right', '应付': 'right', '面积': 'right'}
    for r in range(5, 5 + laid):
        f = f_rk(r)
        for k, col in R.items():
            v = f.get(k)
            st(r, CI(col), v, k, fmt=fm.get(k), h=hz.get(k, 'center'), bg=AUTO if v else IN, color='7F7F7F' if v and k != '核对' else None, bold=k == '应付')
    dv(ws, f'C5:C{E}', '录_类型', True); dv(ws, f'D5:D{E}', '录_供应商'); dv(ws, f'N5:N{E}', '"按件,按方"', True); dv(ws, f'K5:K{E}', '"件,条,米,套,个,桶,张,平方"')
    marks(ws, f'V5:V{E}'); marks(ws, 'A3')
    hide(ws, 'X', 'Y'); ws.freeze_panes = 'E5'; ws.print_title_rows = '4:4'


def links(wb):
    ws = wb.create_sheet(LK); ws.sheet_state = 'hidden'
    ws['A1'].value = '报表本来这里看录入本用到第几行，不要改。'
    for i, t in enumerate(['表', '用到第几行', '有资料的行', '※ 行', '△ 行', '铺了公式的行', '没有公式的行', '报表取数上限'], 1):
        ws.cell(4, i).value = t
    for r, sh, col, has, chk in ((5, LS, L['账户'], L['有'], L['核对']), (6, XS, X['客户'], X['有'], X['核对']), (7, RK, R['供应商'], R['有'], R['核对'])):
        h, k, c = (f'{sh}!${x}$4:${x}${E}' for x in (has, chk, col))              # 从表头起：在第一行上面插行也算得到
        ws[f'A{r}'].value = sh
        ws[f'B{r}'].value = f'=IFERROR(LOOKUP(1,0/({h}=1),ROW({h}))-4,0)'
        ws[f'C{r}'].value = f'=COUNTIF({h},1)'
        ws[f'D{r}'].value = f'=COUNTIF({k},"※*")'; ws[f'E{r}'].value = f'=COUNTIF({k},"△*")'
        ws[f'F{r}'].value = f'=MAX(0,IFERROR(MATCH(9E+15,{h}),1)-1)'
        ws[f'G{r}'].value = f'=MAX(0,COUNTA({c})-1-COUNTIFS({c},"?*",{h},1))'
        ws[f'H{r}'].value = CAP[sh]
    ws['K4'].value = '归到哪里'                              # 归码照这里的先后，不要改次序
    for i, g in enumerate(GD):
        ws.cell(5 + i, 11).value = g
    ws['A9'].value, ws['B9'].value = '基础资料 ※', '=' + '+'.join(f'COUNTIF({JC}!${c}$5:${c}${4 + n},"※*")' for c, n in (('F', N_ACC), ('O', N_KH), ('S', N_GY)))


def guide(wb):
    ws = sheet(wb, SM, '门业出纳往来 · 录入本使用说明', '两本放在同一个文件夹，档名不要改。这一本只管录；报表都在【门业-2_报表本】。', [16, 30, 66, 13, 13, 13, 13], '1F3864', home=False)
    r = [3]
    def sec(t):
        r[0] += 1
        for c in range(1, 8):
            ws.cell(r[0], c).fill = BLUE
        put(ws, f'A{r[0]}', t, bold=True, size=11, color='FFFFFF', bg=BLUE, box=False); ws.row_dimensions[r[0]].height = 22; r[0] += 1
    def row(a, b, c, h=None):
        put(ws, f'A{r[0]}', a, bold=True, wrap=True); put(ws, f'B{r[0]}', b, wrap=True); put(ws, f'C{r[0]}', c, wrap=True)
        for x in 'DEFG':
            ws[f'{x}{r[0]}'].border = BOX
        ws.merge_cells(f'C{r[0]}:G{r[0]}')
        ws.row_dimensions[r[0]].height = h or (18 * max(1, -(-len(c) * 2 // 104), -(-len(b) * 2 // 30)) + 4); r[0] += 1
    ws.row_dimensions[3].height = 6
    sec('一、第一次用')
    row('1 基础资料', '账户、期初', '15 个账户已经放好，填启用那天的期初余额和启用日期。客户、供应商填启用前欠的钱（期初应收、期初应付）；往来启用日期在右边「参数」。')
    row('2 看报表', '打开报表本', '录入本存盘。打开【门业-2_报表本】，提示更新链接时点「更新」（WPS 点「更新」或「启用」）。')
    sec('二、每天录什么')
    row('数据录入', '出纳流水', '所有账户的收付款都录在这一张。收客户货款选「销售收款」，收订金选「订金收入」，都要选客户；付供应商选「应付账款」「原材料采购」或「外协加工费」，要选供应商。')
    row('', '单号', '写订单号或送货单号，就对到那一单。不写单号，自动先冲这个客户（供应商）最早没清的那笔。订金写了单号、货还没出，先挂预收，出货后自动冲那一单。')
    row('', '账户互转', '录两行：转出账户记支出、转入账户记收入，类别都选「内部转账」，「对方账户」写另一头。')
    row('销售出货', '系统导出的表', '系统导出来的数据行（从 A 栏到最后一栏）整块复制，在下一空行的 A 栏「只粘贴值」。报表用的是 C 客户、BY 出货日期、CA 出货收款金额；订单号、送货单号、业务员也会带出来。')
    row('', '日期没有年份', '像「12月05日」这种，年份按下单日期和订单号前两位（261202＝2026年）认；1 月出 12 月的单会自动算下一年。认不出来会标红，在「年份」填 2026。')
    row('', '每次导出会重复', '同一单先贴了没出货的、后来又贴了出货的：没出货的那行不算钱，可以不删。两行都出货而且完全一样，会提醒「是不是贴了两次」，删掉一行。')
    row('采购入库', '8 种类型一张录', '选类型、供应商，填数量和单价，金额自动算。按方的填宽和长（毫米）。送货单上的金额抹了零头，就填「送货单金额」，应付按它算。')
    row('', '不规则的', '像门花「灰色 1000×180」按 1 件算、「10厘拉手」按 2 件算：计价选「按件」。')
    sec('三、颜色和符号')
    row('淡黄色', '要填', '灰色是公式，不要在里面打字。')
    row('※ 红字', '错了，要改', '账户、类别不在名单，日期是文字，收支同时填……不改这一行可能不进报表。')
    row('△ 黄字', '提醒', '没选客户、余额变负数、新名字……看一下，没问题就不用管。')
    sec('四、行数、上限、怎么扩展')
    for i, t in enumerate(['录入界面', '说明', '', '铺了公式', '已经用了', '报表取数上限', '还能录'], 1):
        head(ws, (r[0], i), t)
    ws.merge_cells(f'B{r[0]}:C{r[0]}'); r[0] += 1
    for k, sh, t in ((5, LS, '约两个月的公式；上限按一个月 400 笔算，一年以上'), (6, XS, '约两个月；上限按一个月 300 单算，一年以上'), (7, RK, '约两个月；上限按一个月 400 行算，一年以上')):
        put(ws, f'A{r[0]}', sh, bold=True); put(ws, f'B{r[0]}', t); put(ws, f'C{r[0]}', None); ws.merge_cells(f'B{r[0]}:C{r[0]}')
        for a, f in (('D', f'={LK}!$F${k}'), ('E', f'={LK}!$B${k}'), ('F', f'={LK}!$H${k}'), ('G', f'={LK}!$H${k}-{LK}!$B${k}')):
            put(ws, f'{a}{r[0]}', f, '#,##0;[Red]-#,##0;0', 'right')
        ws.conditional_formatting.add(f'G{r[0]}', FormulaRule(formula=[f'G{r[0]}<500'], font=Font(color='FFC00000', bold=True)))
        r[0] += 1
    row('公式快用完', '复制最后一行', '选最后一整行（空白的那行），复制，往下选几百行，粘贴。公式、格式、下拉、隐藏的辅助栏都会带下去。最后留一行空白，下次再复制。')
    row('中间插行', '插入复制的单元格', '复制旁边一整行 → 右键「插入复制的单元格」→ 改内容。只插空白行会没有公式，第 3 行会提醒。')
    row('删行', '整行删', '右键整行删除就行，余额、序号自动接上。')
    row('※ 插行、删行之前', '先关掉报表本', '报表本开着的时候插行、删行，Excel 会把报表本的取数位置一起挪走，数就错位了。首页「取数对不对得上」会变红；碰到了就关掉报表本不要存，再重新打开。')
    row('快到上限', '在报表本扩', '报表本首页会提醒。右键任意表名 → 取消隐藏「取_流水」（或 取_销售、取_入库）→ 选最后一整行复制，往下粘贴几千行 → 再隐藏。然后把这一本隐藏的「_联动」H 栏的上限改成新的行数。')
    row('换年度', '不用重新建', '接着往下录。报表本首页选年份、月份就能看任何一个月。录了好几年觉得慢，就把两本一起复制一份存档，再把旧年份的行删掉、期初改成新的。')
    sec('五、注意')
    row('档名和位置', '不要改', '两本要在同一个文件夹。整个文件夹可以搬到别的电脑、U 盘。改了档名：在报表本点「数据 → 编辑链接 → 更改源」重新选。')
    row('不要做', '', '不要在表头上面插行、不要插删整列、不要改工作表名称。要排序，只排黄色的栏。')
    row('发票', '没有做', '按你的要求，不跟进发票。')
    return ws


def build_entry(wb, laid=None):
    laid = {**LAID, **(laid or {})}
    guide(wb); base(wb); ledger(wb, laid[LS]); sales(wb, laid[XS]); inbound(wb, laid[RK]); links(wb)
    return wb
