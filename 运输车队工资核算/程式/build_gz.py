"""运输车队工资核算：一本（基础资料、单价表、趟数录入、油卡录入 → 工资表、汇总、核对）。
usage: python3 -I build_gz.py <她上传档的资料夹> <输出资料夹> [--blank]"""
import glob, json, os, re, shutil, subprocess, sys, time, zipfile
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from lay_gz import *

FN = '微软雅黑'
def F(**k): return Font(name=FN, size=k.pop('size', 10), **k)
def fill(c): return PatternFill('solid', fgColor=c)
YEL, GRY, HEAD, SUB, LEND = fill('FFFBE6'), fill('F3F4F6'), fill('DCE6F1'), fill('EAF1E4'), fill('FCE8D5')
thin = Side(style='thin', color='C9CED6'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CEN, LEFT, WRAP = Alignment(horizontal='center', vertical='center', wrap_text=True), Alignment(vertical='center'), Alignment(vertical='center', wrap_text=True)
N2, N0, NQ, NM = '#,##0.00;[Red]-#,##0.00;-', '#,##0;[Red]-#,##0;-', '0.##;-0.##;', '0'


def cell(ws, r, c, v=None, font=None, fl=None, al=None, nf=None, box=True):
    x = ws.cell(r, c)
    if v is not None: x.value = v
    x.font = font or F()
    if fl: x.fill = fl
    x.alignment = al or LEFT
    if nf: x.number_format = nf
    if box: x.border = BOX
    return x


def title(ws, t, note, wide=8):
    ws.sheet_view.showGridLines = False
    cell(ws, 1, 1, t, F(size=16, bold=True, color='1F3864'), box=False); ws.row_dimensions[1].height = 28
    cell(ws, 2, 1, note, F(color='5B6573'), box=False, al=LEFT)


def head(ws, r, c, v, fl=HEAD):
    return cell(ws, r, c, v, F(bold=True), fl, CEN)


def name(wb, n, ref):
    wb.defined_names[n] = DefinedName(n, attr_text=ref)


def dv(ws, ref, **k):
    d = DataValidation(allow_blank=True, **k); d.showErrorMessage = True; ws.add_data_validation(d); d.add(ref); return d


def marks(ws, ref, first):
    ws.conditional_formatting.add(ref, FormulaRule(formula=[f'LEFT({first},1)="※"'], font=Font(color='C00000', bold=True)))
    ws.conditional_formatting.add(ref, FormulaRule(formula=[f'LEFT({first},1)="△"'], font=Font(color='B45F06')))


def T(k): return L(TS[k])
# 范围从表头那一行开始：在第一行资料上面插行，新行才会在范围里
def TR(k): return rng(S_TS, TS[k], T_HEAD, T_HEAD + T_CAP)
def YR(k): return rng(S_YK, YK[k], Y_HEAD, Y_HEAD + Y_CAP)


def names(wb):
    for k in ('月', '组', '名', '键', '键人', '键组', '属性', '排序', '应发数', '油费', '油原', '往返数', '单程数', '运费', '拼货', '高速', '其他加', '焊退', '预支', '其他扣', '缺价', '算式', '备注', '牌', '不结', '首', '键次', '定', '无油'):
        name(wb, '趟_' + k, TR(k))
    for k in ('月', '归', '键', '扣额', '类', '重键', '金额', '没序', '只序'):
        name(wb, '油_' + k, YR(k))
    for k in ('月', '对象', '方', '键'):
        name(wb, '价_' + k, rng(S_DJ, DJ[k], D_BLANK, D_BLANK + D_CAP))
    name(wb, '车组表', f'{S_JC}!$B${J0}:$B${J0 + J_GRP - 1}'); name(wb, '车组属性', f'{S_JC}!$C${J0}:$C${J0 + J_GRP - 1}')
    name(wb, '身份表', f'{S_JC}!$H${J0}:$H${J0 + 2}'); name(wb, '身份扣油', f'{S_JC}!$I${J0}:$I${J0 + 2}')
    name(wb, '油卡姓名', f'{S_JC}!$K${J0}:$K${J0 + J_ALIAS - 1}'); name(wb, '油卡归到', f'{S_JC}!$L${J0}:$L${J0 + J_ALIAS - 1}')
    name(wb, '单程比例', f'{S_JC}!$P$6'); name(wb, '油价方式', f'{S_JC}!$P$7'); name(wb, '最新月份', f'{S_JC}!$P$8')


def base(wb, d):
    ws = wb.create_sheet(S_JC)
    title(ws, '基础资料', '黄色要填，灰色是公式。加车组填在空格里；加项目就把「备用」改成新名字，单价表、趟数录入、汇总的表头会跟着改。')
    for c, t in ((1, '① 车组'), (5, f'="② 项目（共{NP}个，备用"&COUNTIF($F${J0}:$F${J0 + NP - 1},"备用*")&"个）"'), (8, '③ 身份（短驳用）'), (11, '④ 油卡姓名对照'), (15, '⑤ 参数')):
        cell(ws, 4, c, t, F(bold=True, size=11, color='1F3864'), box=False)
    for c, t in ((1, '序号'), (2, '车组（车队）'), (3, '发不发工资'), (5, '序号'), (6, '项目名称'), (8, '身份'), (9, '扣加油费'), (11, '油卡上的姓名'), (12, '归到（承运人）'), (13, '说明'), (15, '参数'), (16, '填这里'), (17, '说明')):
        head(ws, 5, c, t)
    for i in range(J_GRP):
        g = GROUPS[i] if i < len(GROUPS) else (None, None)
        cell(ws, J0 + i, 1, i + 1, fl=GRY, al=CEN); cell(ws, J0 + i, 2, g[0], fl=YEL); cell(ws, J0 + i, 3, g[1], fl=YEL, al=CEN)
    for i in range(NP):
        cell(ws, J0 + i, 5, i + 1, fl=GRY, al=CEN); cell(ws, J0 + i, 6, PROJ[i], fl=YEL)
    for i, x in enumerate(ROLES):
        cell(ws, J0 + i, 8, x, fl=GRY, al=CEN); cell(ws, J0 + i, 9, '是', fl=YEL, al=CEN)
    al = d['alias'] if d else []
    for i in range(J_ALIAS):
        a = al[i] if i < len(al) else (None, None, None)
        for j in range(3):
            cell(ws, J0 + i, 11 + j, a[j], fl=YEL)
    ps = [('单程按往返单价的几成算', None, '例如填 0.5 就是一半。空着＝不自动算，单程要在单价表「单程」那一行填价', '0%'),
          ('加油费按哪个价扣', '结算价', '结算价：油卡第二个「单价」有填就用它（10月的 7 元），没填用第一个。油站价：一律用第一个单价', None),
          ('最新月份（自动）', f"=IF(COUNT(趟_月)=0,\"\",MAX(趟_月))", '工资表的月份空着，就显示这个月', NM)]
    for i, (a, b, c, nf) in enumerate(ps):
        cell(ws, J0 + i, 15, a, al=WRAP); cell(ws, J0 + i, 16, b, fl=GRY if i == 2 else YEL, al=CEN, nf=nf); cell(ws, J0 + i, 17, c, F(color='5B6573'), al=WRAP)
        ws.row_dimensions[J0 + i].height = 34
    dv(ws, f'C{J0}:C{J0 + J_GRP - 1}', type='list', formula1='"发工资,只记油"'); dv(ws, f'I{J0}:I{J0 + 2}', type='list', formula1='"是,否"')
    dv(ws, 'P7', type='list', formula1='"结算价,油站价"'); dv(ws, 'P6', type='decimal', operator='between', formula1='0', formula2='1')
    for c, w in zip('ABCDEFGHIJKLMNOPQ', (6, 22, 11, 3, 6, 26, 3, 10, 10, 3, 16, 16, 34, 3, 24, 12, 58)):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = 'A6'


def price(wb, d):
    ws = wb.create_sheet(S_DJ)
    title(ws, '单价表（每趟多少钱）', '一行＝从这个月起、这个车组的价。价没变不用重录，自动用最近一次的。某个人价不一样：加一行，「适用对象」写他的姓名或车牌号，只填不一样的项目。')
    cell(ws, 3, 1, f'="已用 "&COUNTA(B{D_BLANK}:B{D_BLANK + D_CAP})&" 行，还剩 "&(COUNT(A{D_BLANK}:A{D_BLANK + D_CAP})-COUNTA(B{D_BLANK}:B{D_BLANK + D_CAP}))&" 行带公式。不够就复制最后一整行往下粘贴（最多用到第 {D_BLANK + D_CAP} 行）。橙色斜体＝9月没给价、先借用10月价。"', F(color='5B6573'), box=False)
    for k, t in (('序', '序号'), ('月', '从哪个月起'), ('对象', '适用对象（车组／身份／承运人／车牌号）'), ('方式', '往返／单程'), ('备注', '备注'), ('核对', '核对'), ('方', '方式'), ('键', '键')):
        head(ws, D_HEAD, DJ[k], t, GRY if k in ('方', '键', '核对') else HEAD)
    for i in range(NP):
        head(ws, D_HEAD, DJ_P0 + i, f'={S_JC}!$F${J0 + i}&""')
    ws.row_dimensions[D_HEAD].height = 62; ws.row_dimensions[D_BLANK].hidden = True
    rows = d['prices'] if d else []
    for r in range(D0, D0 + D_LAID):
        i = r - D0
        x = rows[i] if i < len(rows) else None
        b, c, e = f'$B{r}', f'$C{r}', f'$D{r}'
        cell(ws, r, 1, f'=ROW()-{D_BLANK}', fl=GRY, al=CEN)
        cell(ws, r, 2, x and x[0], fl=YEL, al=CEN, nf=NM); cell(ws, r, 3, x and x[1], fl=YEL); cell(ws, r, 4, x and x[2], fl=YEL, al=CEN)
        for j, p in enumerate(PROJ):
            v = x[3].get(p) if x else None
            lend = bool(x and p in x[4])
            cell(ws, r, DJ_P0 + j, v, F(italic=lend), LEND if lend else YEL, nf='#,##0.##')
        cell(ws, r, DJ['备注'], x and (x[5] or None), fl=YEL)
        k = L(DJ['键'])
        p0, p1 = L(DJ_P0), L(DJ_P0 + NP - 1)
        cell(ws, r, DJ['核对'], f'=IF(AND({b}="",{c}=""),"",IF(NOT(ISNUMBER({b})),"※月份没填",IF({c}="","※对象没填",IF(COUNTA({p0}{r}:{p1}{r})>COUNT({p0}{r}:{p1}{r}),"※价格栏有文字",IF(MATCH({k}{r},价_键,0)<ROW()-{D_BLANK - 1},"※重复：上面已有同月同对象","")))))', fl=GRY)
        cell(ws, r, DJ['方'], f'=IF({c}="","",IF({e}="单程","单程","往返"))', fl=GRY)
        cell(ws, r, DJ['键'], f'=IF(OR({b}="",{c}=""),"",{b}&"|"&{c}&"|"&{L(DJ["方"])}{r})', fl=GRY)
    last = D0 + D_LAID - 1
    dv(ws, f'B{D0}:B{last}', type='whole', operator='between', formula1='202001', formula2='209912', error='月份写成 202611 这样的 6 位数字')
    dv(ws, f'D{D0}:D{last}', type='list', formula1='"往返,单程"'); dv(ws, f'{L(DJ_P0)}{D0}:{L(DJ_P0 + NP - 1)}{last}', type='decimal', operator='between', formula1='0', formula2='100000', error='这里只填数字')
    marks(ws, f'{L(DJ["核对"])}{D0}:{L(DJ["核对"])}{last}', f'{L(DJ["核对"])}{D0}')
    for c in range(1, DJ['键'] + 1): ws.column_dimensions[L(c)].width = 9.5
    for k, w in (('序', 6), ('月', 10), ('对象', 22), ('方式', 8), ('备注', 40), ('核对', 26)): ws.column_dimensions[L(DJ[k])].width = w
    for k in ('方', '键'): ws.column_dimensions[L(DJ[k])].hidden = True
    for j, p in enumerate(PROJ):
        if p.startswith('备用'): ws.column_dimensions[L(DJ_P0 + j)].width = 6.5
    ws.freeze_panes = ws.cell(D_BLANK, DJ_P0)


def num_before(x, tag):
    p = f'LEFT({x},FIND("{tag}",{x})-1)'
    return f'IFERROR(--RIGHT({p},3),IFERROR(--RIGHT({p},2),IFERROR(--RIGHT({p},1),0)))'


def trip_formulas(r):
    a = {k: f'${T(k)}{r}' for k in TS}
    i = f'(ROW()-{T_HEAD - 1})'
    f = {}
    f['序'] = f'=ROW()-{T_HEAD}'
    w = lambda j: f'${L(TS_W0 + j)}{r}'; dd = lambda j: f'${L(TS_D0 + j)}{r}'; u = lambda j: f'${L(TS_U0 + j)}{r}'; v = lambda j: f'${L(TS_V0 + j)}{r}'
    x = lambda j: f'${L(TS_P0 + j)}{r}'; h = lambda j: f'${L(TS_P0 + j)}${T_HEAD}'
    money = f'${T("拼货")}{r}:${T("其他扣")}{r}'
    f['键'] = f'=IF(OR({a["月"]}="",{a["名"]}=""),"",{a["月"]}&"|"&{a["名"]}&"|"&SUBSTITUTE({a["牌"]}," ",""))'
    f['键人'] = f'=IF({a["键"]}="","",{a["月"]}&"|"&{a["名"]})'
    f['键组'] = f'=IF({a["键"]}="","",{a["月"]}&"|"&{a["组"]}&"|"&{a["名"]})'
    f['首'] = f'=IF({a["键"]}="","",COUNTIF(${T("键组")}${T_HEAD}:{a["键组"]},{a["键组"]}))'          # 这个人这个月第几行
    f['键次'] = f'=IF({a["键"]}="","",{a["键组"]}&"|"&{a["首"]})'
    f['组序'] = f'=IF({a["键"]}="","",IFERROR(MATCH({a["组"]},车组表,0),0))'
    f['属性'] = f'=IF({a["键"]}="","",IF({a["组序"]}=0,"",INDEX(车组属性,{a["组序"]})))'
    f['油原'] = f'=IF({a["键"]}="",0,IF(MATCH({a["键"]},趟_键,0)={i},ROUND(SUMIFS(油_扣额,油_键,{a["键"]}),2),0))'
    f['油费'] = f'=IF({a["油原"]}=0,0,IF({a["身份"]}="",{a["油原"]},IF(IFERROR(INDEX(身份扣油,MATCH({a["身份"]},身份表,0)),"是")="否",0,{a["油原"]})))'
    def pr(who, way):
        return f'MATCH(_xlfn.MAXIFS(价_月,价_对象,{who},价_方,"{way}",价_月,"<="&{a["月"]})&"|"&{who}&"|{way}",价_键,0)'
    pl = f'SUBSTITUTE({a["牌"]}," ","")'
    for k, way in (('价', '往返'), ('单', '单程')):
        f[k + '1'] = f'=IF({a["键"]}="",1,IFERROR({pr(pl, way)},IFERROR({pr(a["名"], way)},1)))'
        f[k + '2'] = f'=IF(OR({a["键"]}="",{a["组"]}=""),1,IFERROR({pr(a["组"], way)},1))'
        f[k + '3'] = f'=IF(OR({a["键"]}="",{a["身份"]}=""),1,IFERROR({pr(a["身份"], way)},1))'
    f['往返数'] = f'=SUM({w(0)}:{w(NP - 1)})'; f['单程数'] = f'=SUM({dd(0)}:{dd(NP - 1)})'
    f['运费'] = f'=IF({a["键"]}="",0,ROUND(SUMPRODUCT({w(0)}:{w(NP - 1)},{u(0)}:{u(NP - 1)})+SUMPRODUCT({dd(0)}:{dd(NP - 1)},{v(0)}:{v(NP - 1)}),2))'
    f['应发数'] = f'=IF(OR({a["属性"]}<>"发工资",{a["不结"]}="是"),0,ROUND(SUM({a["运费"]},{a["拼货"]},{a["高速"]},{a["其他加"]})-SUM({a["油费"]},{a["焊退"]},{a["预支"]},{a["其他扣"]}),2))'
    f['应发'] = f'=IF({a["属性"]}="发工资",{a["应发数"]},"")'
    for n in range(1, N_CUT + 1):
        j0, j1 = (n - 1) * 20, min(n * 20, NP)
        f[f'缺{n}'] = '=IF(' + a['键'] + '="","",' + '&'.join(f'IF({w(j)}>0,IF({u(j)}="",{h(j)}&{w(j)}&"趟、",""),"")&IF({dd(j)}>0,IF({v(j)}="",{h(j)}&"单程"&{dd(j)}&"趟、",""),"")&IF({w(j)}+{dd(j)}>0,"",IF({x(j)}="","",IF(ISNUMBER({x(j)}),"",{h(j)}&"看不懂、")))' for j in range(j0, j1)) + ')'
        f[f'算{n}'] = '=IF(' + a['键'] + '="","",' + '&'.join(f'IF({w(j)}>0,"＋"&{h(j)}&{w(j)}&"×"&IF({u(j)}="","？",{u(j)}),"")&IF({dd(j)}>0,"＋"&{h(j)}&"单程"&{dd(j)}&"×"&IF({v(j)}="","？",{v(j)}),"")' for j in range(j0, j1)) + ')'
    f['缺价'] = '=' + '&'.join(a[f'缺{n}'] for n in range(1, N_CUT + 1))
    calc = '&'.join(a[f'算{n}'] for n in range(1, N_CUT + 1))
    f['算式'] = (f'=IF({a["键"]}="","",MID({calc}&' + '&'.join(f'IF(N({a[k]})=0,"","{s}{t}"&{a[k]})' for k, s, t in (('拼货', '＋', '拼货'), ('高速', '＋', '高速费'), ('其他加', '＋', '其他'), ('油费', '－', '加油费'), ('焊退', '－', '焊退'), ('预支', '－', '预支/油卡'), ('其他扣', '－', '其他扣'))) + ',IF(LEFT(' + calc + ',1)="＋",2,1),2000))')
    f['排序'] = f'=IF({a["属性"]}<>"发工资","",IF({a["首"]}=1,{a["月"]}*10000000+{a["组序"]}*100000+{i},""))'
    f['定'] = f'=IF({a["属性"]}<>"发工资","",IF(COUNTIFS(趟_键组,{a["键组"]},趟_缺价,"?*")>0,"缺",IF(SUMIFS(趟_往返数,趟_键组,{a["键组"]})+SUMIFS(趟_单程数,趟_键组,{a["键组"]})=0,"无","定")))'
    f['无油'] = f'=IF(OR({a["属性"]}<>"发工资",{a["定"]}="无",{a["不结"]}="是"),0,IF({a["首"]}<>1,0,IF(SUMIFS(趟_油原,趟_键组,{a["键组"]})+SUMIFS(趟_预支,趟_键组,{a["键组"]})=0,1,0)))'
    f['提示'] = (f'=IF(COUNTA({a["月"]},{a["名"]},{a["牌"]})=0,"",IF(NOT(ISNUMBER({a["月"]})),"※月份没填或不是数字",IF({a["名"]}="","※承运人没填",IF({a["组序"]}=0,"※车组不在基础资料",IF(COUNTA({money})>COUNT({money}),"※金额栏有文字，只能填数字",'
                 f'IF(ISNUMBER(FIND("看不懂",{a["缺价"]})),"※"&{a["缺价"]}&"写成 3往返2单程 这样",IF({a["属性"]}="只记油","只记油，不发工资",IF({a["不结"]}="是","暂不结算",IF({a["缺价"]}<>"","△缺单价："&LEFT({a["缺价"]},LEN({a["缺价"]})-1),'
                 f'IF({a["定"]}="无","△没有趟数",IF(IF({a["首"]}=1,SUMIFS(趟_应发数,趟_键组,{a["键组"]}),0)<0,"△算出来是负数",IF({a["无油"]}=1,"△没有加油记录",""))))))))))))')
    for j in range(NP):
        cw, cd, cu = w(j).replace('$', ''), dd(j).replace('$', ''), u(j).replace('$', '')
        xx = f'{L(TS_P0 + j)}{r}'
        pc = f'{S_DJ}!{L(DJ_P0 + j)}${D_BLANK}:{L(DJ_P0 + j)}${D_BLANK + D_CAP}'
        f[TS_W0 + j] = f'=IF(ISNUMBER({xx}),{xx},IF({xx}="",0,IFERROR({num_before(xx, "往返")},0)))'
        f[TS_D0 + j] = f'=IF(ISNUMBER({xx}),0,IF({xx}="",0,IFERROR({num_before(xx, "单程")},0)))'
        f[TS_U0 + j] = f'=IF({cw}+{cd}=0,"",IF(INDEX({pc},{a["价1"]})<>"",INDEX({pc},{a["价1"]}),IF(INDEX({pc},{a["价2"]})<>"",INDEX({pc},{a["价2"]}),IF(INDEX({pc},{a["价3"]})<>"",INDEX({pc},{a["价3"]}),""))))'
        f[TS_V0 + j] = f'=IF({cd}=0,"",IF(INDEX({pc},{a["单1"]})<>"",INDEX({pc},{a["单1"]}),IF(INDEX({pc},{a["单2"]})<>"",INDEX({pc},{a["单2"]}),IF(INDEX({pc},{a["单3"]})<>"",INDEX({pc},{a["单3"]}),IF(AND(ISNUMBER({cu}),N(单程比例)>0),ROUND(N({cu})*单程比例,2),"")))))'
    return f


HEADS = dict(序='序号', 月='月份', 组='车组（车队）', 名='承运人', 牌='车牌号', 应发='应发工资', 提示='提示', 身份='身份', 拼货='拼货', 高速='高速费', 其他加='其他加', 焊退='焊退', 预支='预支／油卡', 其他扣='其他扣', 不结='暂不结算', 备注='备注',
             往返数='往返趟数', 单程数='单程趟数', 运费='运费合计', 油费='加油费', 算式='算式')
AUTO = {'序', '应发', '提示', '往返数', '单程数', '运费', '油费', '算式'}


def trips(wb, d):
    ws = wb.create_sheet(S_TS)
    title(ws, '趟数录入', '统计员每月给的趟数，一辆车一行，接着上个月往下录。项目下面填趟数；有单程就写成「3往返2单程」或「1单程」。应发工资自动算出来。')
    last = T0 + T_LAID - 1
    cell(ws, 3, 1, f'="已用 "&(COUNTA({T("名")}{T_HEAD}:{T("名")}{T_HEAD + T_CAP})-1)&" 行，还剩 "&(COUNT(A{T_HEAD}:A{T_HEAD + T_CAP})-(COUNTA({T("名")}{T_HEAD}:{T("名")}{T_HEAD + T_CAP})-1))&" 行带公式。不够就复制最后一整行往下粘贴（最多用到第 {T_HEAD + T_CAP} 行）。"', F(color='5B6573'), box=False)
    def band(c0, c1, t, fl):
        ws.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c1)
        for c in range(c0, c1 + 1): cell(ws, 4, c, t if c == c0 else None, F(bold=True), fl, CEN)
    band(TS['月'], TS['身份'], '谁、哪辆车', HEAD); band(TS_P0, TS_P0 + 25, '各项目趟数', SUB); band(TS_P0 + 26, TS_P0 + 30, '金美短驳（分地点，按身份的价）', SUB); band(TS_P0 + 31, TS_P0 + 35, '瑞琪（分路线，按身份的价）', SUB)
    band(TS_P0 + 36, TS_P0 + NP - 1, '其他、备用（名称在【基础资料】② 改）', SUB); band(TS['拼货'], TS['其他加'], '加的钱（元）', HEAD); band(TS['焊退'], TS['其他扣'], '扣的钱（元）', HEAD); band(TS['不结'], TS['备注'], '其他', HEAD); band(TS['往返数'], TS['算式'], '自动算（不用填）', GRY)
    for k, t in HEADS.items():
        head(ws, T_HEAD, TS[k], t, GRY if k in AUTO else HEAD)
    for k in ('缺价', '组序', '属性', '键', '键人', '键组', '首', '键次', '油原', '价1', '价2', '价3', '单1', '单2', '单3', '排序', '应发数', '定', '无油', *CUTS):
        head(ws, T_HEAD, TS[k], k, GRY)
    for j in range(NP):
        head(ws, T_HEAD, TS_P0 + j, f'={S_JC}!$F${J0 + j}&""', SUB)
        for c0, t in ((TS_W0, '往返'), (TS_D0, '单程'), (TS_U0, '往返价'), (TS_V0, '单程价')):
            head(ws, T_HEAD, c0 + j, f'{t}{j + 1}', GRY)
    ws.row_dimensions[T_HEAD].height = 62
    rows = d['trips'] if d else []
    prev = None
    for r in range(T0, last + 1):
        x = rows[r - T0] if r - T0 < len(rows) else None
        for k in ('月', '组', '名', '牌', '身份'):
            cell(ws, r, TS[k], (x[k] or None) if x else None, fl=YEL, al=CEN if k in ('月', '身份') else LEFT, nf=NM if k == '月' else ('@' if k == '牌' else None))
        for j, p in enumerate(PROJ):
            cell(ws, r, TS_P0 + j, x['p'].get(p) if x else None, fl=YEL, al=Alignment(horizontal='center', vertical='center', shrink_to_fit=True))
        for k in ('拼货', '高速', '其他加', '焊退', '预支', '其他扣'):
            cell(ws, r, TS[k], x.get(k) if x else None, fl=YEL, nf='#,##0.##')
        cell(ws, r, TS['不结'], x.get('不结') if x else None, fl=YEL, al=CEN); cell(ws, r, TS['备注'], (x['备注'] or None) if x else None, fl=YEL)
        for k, v in trip_formulas(r).items():
            c = k if isinstance(k, int) else TS[k]
            y = cell(ws, r, c, v, F(bold=True) if k == '应发' else None, GRY, box=c < TS['缺价'])
            if k in ('应发', '运费', '油费'): y.number_format = N2
            if k in ('往返数', '单程数'): y.number_format = NQ; y.alignment = CEN
            if k == '序': y.alignment = CEN
    dv(ws, f'{T("月")}{T0}:{T("月")}{last}', type='whole', operator='between', formula1='202001', formula2='209912', error='月份写成 202611 这样的 6 位数字')
    dv(ws, f'{T("组")}{T0}:{T("组")}{last}', type='list', formula1='车组表'); dv(ws, f'{T("身份")}{T0}:{T("身份")}{last}', type='list', formula1='身份表'); dv(ws, f'{T("不结")}{T0}:{T("不结")}{last}', type='list', formula1='"是"')
    marks(ws, f'{T("提示")}{T0}:{T("提示")}{last}', f'{T("提示")}{T0}')
    ws.conditional_formatting.add(f'{T("应发")}{T0}:{T("应发")}{last}', FormulaRule(formula=[f'OR(${T("定")}{T0}="缺",${T("定")}{T0}="无")'], font=Font(color='B45F06', italic=True)))
    ws.conditional_formatting.add(f'A{T0}:{T("备注")}{last}', FormulaRule(formula=[f'AND(${T("月")}{T0}<>"",${T("月")}{T0}<>${T("月")}{T0 - 1})'], border=Border(top=Side(style='medium', color='1F3864'))))
    for c in range(1, TS_END + 1): ws.column_dimensions[L(c)].width = 8.6
    for j, p in enumerate(PROJ):                          # 还没用的备用栏窄一点，少滚动
        if p.startswith('备用'): ws.column_dimensions[L(TS_P0 + j)].width = 5.2
    for k, w in (('序', 6), ('月', 9), ('组', 21), ('名', 10), ('牌', 13), ('应发', 13), ('提示', 44), ('身份', 8), ('备注', 34), ('运费', 12), ('油费', 12), ('预支', 11), ('算式', 60)): ws.column_dimensions[T(k)].width = w
    for c in range(TS_HIDE[0], TS_HIDE[1] + 1): ws.column_dimensions[L(c)].hidden = True
    ws.freeze_panes = ws.cell(T0, TS['身份'])


def fuel(wb, d):
    ws = wb.create_sheet(S_YK)
    title(ws, '油卡录入', '统计员的油卡明细整块贴进来（前 11 栏的顺序跟10月那张一样），接着往下录。加油费按承运人、车牌自动扣到工资里。')
    last = Y0 + Y_LAID - 1
    q = {k: f'${L(c)}' for k, c in YK.items()}
    cell(ws, 3, 1, f'="已用 "&COUNT(F{Y_HEAD}:F{Y_HEAD + Y_CAP})&" 行，还剩 "&(COUNT(A{Y_HEAD}:A{Y_HEAD + Y_CAP})-COUNT(F{Y_HEAD}:F{Y_HEAD + Y_CAP}))&" 行带公式。不够就复制最后一整行往下粘贴（最多用到第 {Y_HEAD + Y_CAP} 行）。"', F(color='5B6573'), box=False)
    hs = dict(序='序号', 日期='日期', 姓名='姓名', 牌='车牌号', 标识='标识', 升='升', 单价='单价（油站价）', 金额='金额', 单价2='单价（结算价，不一样才填）', 金额2='金额（结算价）', 备注='备注', 改归='归到谁（对不上才填）', 核对='核对', 月='月份', 归='归到', 键='键', 扣额='扣款金额', 类='类', 重键='重键', 没序='没序', 只序='只序')
    auto = {'序', '金额', '金额2', '核对', '月', '归', '键', '扣额', '类', '重键', '没序', '只序'}
    for k, t in hs.items(): head(ws, Y_HEAD, YK[k], t, GRY if k in auto else HEAD)
    ws.row_dimensions[Y_HEAD].height = 48
    rows = d['cards'] if d else []
    for r in range(Y0, last + 1):
        x = rows[r - Y0] if r - Y0 < len(rows) else None
        a = {k: f'{c}{r}' for k, c in q.items()}
        for k in ('日期', '姓名', '牌', '标识', '升', '单价', '单价2', '备注', '改归'):
            v = x[k] if x else None
            y = cell(ws, r, YK[k], v if v != '' else None, fl=YEL, al=CEN if k in ('日期', '标识') else LEFT)
            y.number_format = 'yyyy/m/d' if k == '日期' else ('#,##0.00' if k in ('升', '单价', '单价2') else 'General')
        fm = {
            '序': f'=ROW()-{Y_HEAD}', '金额': f'=IF(N({a["升"]})=0,"",{a["升"]}*N({a["单价"]}))', '金额2': f'=IF(OR(N({a["升"]})=0,{a["单价2"]}=""),"",{a["升"]}*N({a["单价2"]}))',
            '月': f'=IF(ISNUMBER({a["日期"]}),YEAR({a["日期"]})*100+MONTH({a["日期"]}),"")',
            '归': f'=IF({a["姓名"]}="","",IF({a["改归"]}<>"",{a["改归"]},IFERROR(INDEX(油卡归到,MATCH({a["姓名"]},油卡姓名,0)),{a["姓名"]})))',
            '键': f'=IF(OR({a["月"]}="",{a["归"]}="",{a["归"]}="只记油"),"",IF(ISNUMBER(MATCH({a["月"]}&"|"&{a["归"]}&"|"&SUBSTITUTE({a["牌"]}," ",""),趟_键,0)),{a["月"]}&"|"&{a["归"]}&"|"&SUBSTITUTE({a["牌"]}," ",""),IFERROR(INDEX(趟_键,MATCH({a["月"]}&"|"&{a["归"]},趟_键人,0)),"")))',
            '扣额': f'=IF(OR({a["月"]}="",N({a["升"]})=0),0,{a["升"]}*IF(AND(油价方式<>"油站价",N({a["单价2"]})>0),{a["单价2"]},N({a["单价"]})))',
            '类': f'=IF(OR({a["月"]}="",N({a["升"]})=0),"",IF({a["归"]}="只记油","只记油",IF({a["键"]}="","没对上","对上")))',
            '重键': f'=IF(OR({a["月"]}="",N({a["升"]})=0),"",{a["日期"]}&"|"&{a["姓名"]}&"|"&{a["牌"]}&"|"&{a["升"]})',
            '没序': f'=IF({a["类"]}="没对上",{a["月"]}*100000+ROW()-{Y_HEAD - 1},"")', '只序': f'=IF({a["类"]}="只记油",{a["月"]}*100000+ROW()-{Y_HEAD - 1},"")',
            '核对': f'=IF(COUNTA({a["日期"]}:{a["升"]})=0,"",IF({a["月"]}="","※日期不对",IF(N({a["升"]})=0,"※升数没填",IF(N({a["单价"]})+N({a["单价2"]})=0,"※单价没填",IF({a["类"]}="没对上","※趟数录入里这个月没有这个人",IF(MATCH({a["重键"]},油_重键,0)<ROW()-{Y_HEAD - 1},"△跟第"&(MATCH({a["重键"]},油_重键,0)+{Y_HEAD - 1})&"行一样，是不是录重了",IF({a["类"]}="只记油","只记油，不扣工资","")))))))'}
        for k, v in fm.items():
            y = cell(ws, r, YK[k], v, fl=GRY, al=CEN if k == '序' else LEFT)
            if k in ('金额', '金额2', '扣额'): y.number_format = '#,##0.00'
    dv(ws, f'B{Y0}:B{last}', type='date', operator='between', formula1='43831', formula2='73050', error='填日期，例如 2026/11/5'); dv(ws, f'F{Y0}:G{last}', type='decimal', operator='between', formula1='-100000', formula2='100000', error='只填数字')
    marks(ws, f'{L(YK["核对"])}{Y0}:{L(YK["核对"])}{last}', f'{L(YK["核对"])}{Y0}')
    for k, w in dict(序=6, 日期=12, 姓名=14, 牌=12, 标识=8, 升=10, 单价=10, 金额=12, 单价2=13, 金额2=12, 备注=26, 改归=13, 核对=34).items(): ws.column_dimensions[L(YK[k])].width = w
    for k in ('月', '归', '键', '扣额', '类', '重键', '没序', '只序'): ws.column_dimensions[L(YK[k])].hidden = True
    ws.freeze_panes = 'E6'


def month_cell(ws, ref, month, base_ref='最新月份'):
    """月份选择格＋后面一格显示正在看哪个月"""
    r, c = ref
    cell(ws, r, c - 1, '看哪个月', F(bold=True), HEAD, CEN); cell(ws, r, c, month, F(bold=True), YEL, CEN, NM)
    return f'IF(${L(c)}${r}="",{base_ref},${L(c)}${r})'


GZ_COLS = [('序号', 6), ('车组', 21), ('承运人', 10), ('车牌号', 20), ('往返趟数', 9), ('单程趟数', 9), ('运费合计', 12), ('拼货', 9), ('高速费', 9), ('其他加', 9), ('加油费', 12), ('焊退', 9), ('预支／油卡', 11), ('其他扣', 9), ('应发工资', 13), ('暂算（没算齐，先别发）', 13), ('状态', 12), ('算式（对数用）', 62), ('还没算进去的（缺单价）', 36), ('备注', 34), ('签字', 11)]


def wages(wb, sheet, month):
    ws = wb.create_sheet(sheet)
    title(ws, None, '')
    m = month_cell(ws, (2, 3), month)
    cell(ws, 2, 1, None, box=False)
    ws['V2'] = f'={m}'; ws['V3'] = '=IF(N($V$2)=0,0,COUNTIF(趟_排序,"<"&$V$2*10000000))'; ws['V4'] = '=IF(N($V$2)=0,0,COUNTIF(趟_排序,"<"&($V$2+1)*10000000)-$V$3)'
    ws['A1'] = '=IF(N($V$2)=0,"承运人工资表",INT($V$2/100)&"年"&MOD($V$2,100)&"月 承运人工资表")'
    cell(ws, 2, 5, '空着＝最新的月份。想每个月留一张：复制这张工作表，改这里的月份。', F(color='5B6573'), box=False)
    a, b = G0, G0 + G_N - 1
    cell(ws, 3, 2, f'=$V$4&" 人：算好了 "&COUNTIF($Q${a}:$Q${b},"算好了")&" 人、"&TEXT(SUMIFS($O${a}:$O${b},$Q${a}:$Q${b},"算好了"),"#,##0.00")&" 元"&IF(COUNTIF($Q${a}:$Q${b},"算好了(负数)")=0,"","；算出来是负数 "&COUNTIF($Q${a}:$Q${b},"算好了(负数)")&" 人、"&TEXT(SUMIFS($O${a}:$O${b},$Q${a}:$Q${b},"算好了(负数)"),"#,##0.00")&" 元（先查趟数、油卡）")&"；还缺单价 "&COUNTIF($Q${a}:$Q${b},"缺单价")&" 人（放在「暂算」栏，先别发）；没有趟数 "&COUNTIF($Q${a}:$Q${b},"没有趟数")&" 人；暂不结算 "&COUNTIF($Q${a}:$Q${b},"暂不结算")&" 人"&IF($V$4>{G_N},"。※这张表只放得下 {G_N} 人，请复制最后一行往下扩展","")', F(bold=True, color='1F3864'), box=False)
    for c, (t, w) in enumerate(GZ_COLS, 1):
        head(ws, 6, c, t); ws.column_dimensions[L(c)].width = w
    ws.row_dimensions[6].height = 30
    cell(ws, 5, 1, None, fl=SUB); cell(ws, 5, 2, '合计', F(bold=True), SUB, CEN)
    for c in range(3, 22):
        k = L(c)
        cell(ws, 5, c, f'=SUM({k}{a}:{k}{b})' if 5 <= c <= 16 else None, F(bold=True), SUB, nf=N2 if c > 6 else N0)
    src = {5: '往返数', 6: '单程数', 7: '运费', 8: '拼货', 9: '高速', 10: '其他加', 11: '油费', 12: '焊退', 13: '预支', 14: '其他扣'}
    for r in range(a, b + 1):
        n = f'ROW()-{G0 - 1}'
        ws[f'V{r}'] = f'=IF({n}>$V$4,"",MOD(SMALL(趟_排序,$V$3+{n}),100000))'
        ws[f'W{r}'] = f'=IF($V{r}="","",INDEX(趟_键组,$V{r}))'
        ws[f'X{r}'] = f'=IF($V{r}="",0,COUNTIF(趟_键组,$W{r}))'
        g = lambda k, o=0: f'INDEX(趟_{k},$V{r}{"+" + str(o) if o else ""})'
        for o in range(2, 7):                               # 同一个人的第 2～6 行在哪里（不用挨着）
            ws[f'{L(24 + o - 1)}{r}'] = f'=IF($X{r}<{o},0,IFERROR(MATCH($W{r}&"|{o}",趟_键次,0),0))'
        def join(k, sep):                                   # 同一个人几行的文字接起来
            t = f'IF({g(k)}="","","{sep}"&{g(k)})'
            for o in range(2, 7):
                p = f'${L(24 + o - 1)}{r}'
                t += f'&IF({p}=0,"",IF(INDEX(趟_{k},{p})="","","{sep}"&INDEX(趟_{k},{p})))'
            return t
        f = {1: f'=IF($V{r}="","",{n})', 2: f'=IF($V{r}="","",{g("组")})', 3: f'=IF($V{r}="","",{g("名")})',
             4: f'=IF($V{r}="","",{g("牌")}&IF($X{r}>1," 等"&$X{r}&"辆",""))',
             17: f'=IF($V{r}="","",IF({g("定")}="缺",IF(ISNUMBER(FIND("看不懂",$S{r})),"※趟数看不懂","缺单价"),IF(COUNTIFS(趟_键组,$W{r},趟_不结,"是")>0,"暂不结算",IF($E{r}+$F{r}=0,"没有趟数",IF($X{r}*0+SUMIFS(趟_应发数,趟_键组,$W{r})<0,"算好了(负数)","算好了")))))',
             18: f'=IF($V{r}="","",MID({join("算式", "；")},2,3000))', 19: f'=IF($V{r}="","",IF({g("定")}="缺",{join("缺价", "")},""))', 20: f'=IF($V{r}="","",MID({join("备注", "；")},2,1000))',
             15: f'=IF($V{r}="","",IF({g("定")}="定",SUMIFS(趟_应发数,趟_键组,$W{r}),0))', 16: f'=IF($V{r}="","",IF({g("定")}="定",0,SUMIFS(趟_应发数,趟_键组,$W{r})))'}
        for c, k in src.items(): f[c] = f'=IF($V{r}="","",SUMIFS(趟_{k},趟_键组,$W{r}))'
        for c in range(1, 22):
            y = cell(ws, r, c, f.get(c), F(bold=True) if c in (3, 15) else F(), al=CEN if c in (1, 5, 6, 17) else LEFT, nf=N2 if 7 <= c <= 16 else (NQ if c in (5, 6) else None))
    rg = f'A{a}:U{b}'
    ws.conditional_formatting.add(f'P{a}:P{b}', FormulaRule(formula=[f'$V{a}<>""'], font=Font(color='B45F06', italic=True)))
    ws.conditional_formatting.add(f'Q{a}:Q{b}', FormulaRule(formula=[f'OR(Q{a}="缺单价",Q{a}="没有趟数",Q{a}="暂不结算",Q{a}="算好了(负数)")'], font=Font(color='B45F06', bold=True)))
    ws.conditional_formatting.add(f'Q{a}:Q{b}', FormulaRule(formula=[f'LEFT(Q{a},1)="※"'], font=Font(color='C00000', bold=True)))
    ws.conditional_formatting.add(rg, FormulaRule(formula=[f'AND($B{a}<>"",$B{a}<>$B{a - 1})'], border=Border(top=Side(style='medium', color='1F3864'))))
    ws.conditional_formatting.add(rg, FormulaRule(formula=[f'$V{a}=""'], border=Border(left=Side(style=None), right=Side(style=None), top=Side(style=None), bottom=Side(style=None))))
    for c in range(22, 30): ws.column_dimensions[L(c)].hidden = True
    ws.freeze_panes = f'E{G0}'
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = '5:6'


def summary(wb):
    ws = wb.create_sheet(S_HZ)
    title(ws, '汇总', '')
    ws['A2'] = None
    m = month_cell(ws, (2, 3), None, f"{S_GZ}!$V$2")
    ws['AD2'] = f'={m}'; ws.column_dimensions['AD'].hidden = True
    cell(ws, 2, 5, '空着＝跟【工资表】同一个月。', F(color='5B6573'), box=False)
    cell(ws, 4, 1, '=IF(N($AD$2)=0,"",$AD$2&"  ")&"① 各车队（一个车组一行，付给老板的看这里）"', F(bold=True, size=11, color='1F3864'), box=False)
    hs = ['序号', '车组（车队）', '人数', '往返趟数', '单程趟数', '运费合计', '加：拼货高速其他', '减：加油费', '减：焊退预支其他', '应发工资（算齐的）', '暂算（没算齐的）', '没算齐的人数']
    for c, t in enumerate(hs, 1): head(ws, 5, c, t)
    ws.row_dimensions[5].height = 32
    g0 = 7; g1 = g0 + J_GRP - 1
    cell(ws, 6, 1, None, fl=SUB); cell(ws, 6, 2, '合计', F(bold=True), SUB, CEN)
    for c in range(3, 13): cell(ws, 6, c, f'=SUM({L(c)}{g0}:{L(c)}{g1})', F(bold=True), SUB, nf=N2 if 6 <= c <= 11 else N0)
    S = lambda k, r: f'SUMIFS(趟_{k},趟_月,$AD$2,趟_组,$B{r},趟_属性,"发工资")'
    for i in range(J_GRP):
        r = g0 + i
        cell(ws, r, 1, i + 1, al=CEN); cell(ws, r, 2, f'=IF({S_JC}!$B${J0 + i}="","",{S_JC}!$B${J0 + i})')
        z = f'OR($B{r}="",{S_JC}!$C${J0 + i}<>"发工资")'
        for c, e in ((3, f'COUNTIFS(趟_排序,">="&$AD$2*10000000+{(i + 1) * 100000},趟_排序,"<"&$AD$2*10000000+{(i + 2) * 100000})'), (4, S('往返数', r)), (5, S('单程数', r)), (6, S('运费', r)), (7, f'{S("拼货", r)}+{S("高速", r)}+{S("其他加", r)}'), (8, S('油费', r)),
                     (9, f'{S("焊退", r)}+{S("预支", r)}+{S("其他扣", r)}'), (10, S('应发数', r).replace('趟_属性,"发工资"', '趟_定,"定"')), (11, f'{S("应发数", r)}-{S("应发数", r)}'.replace('趟_属性,"发工资"', '趟_定,"定"').replace('趟_定,"定"', '趟_属性,"发工资"', 1)), (12, f'COUNTIFS(趟_月,$AD$2,趟_组,$B{r},趟_首,1,趟_定,"缺")+COUNTIFS(趟_月,$AD$2,趟_组,$B{r},趟_首,1,趟_定,"无")')):
            cell(ws, r, c, f'=IF({z},0,{e})', nf=N2 if 6 <= c <= 11 else N0)
    p = g1 + 3
    cell(ws, p - 1, 1, '② 各项目（还缺哪些单价看右边两栏）', F(bold=True, size=11, color='1F3864'), box=False)
    for c, t in enumerate(['序号', '项目', '往返趟数', '单程趟数', '运费', '缺单价的往返趟数', '缺单价的单程趟数'], 1): head(ws, p, c, t)
    ws.row_dimensions[p].height = 32
    cell(ws, p + 1, 1, None, fl=SUB); cell(ws, p + 1, 2, '合计', F(bold=True), SUB, CEN)
    for c in range(3, 8): cell(ws, p + 1, c, f'=SUM({L(c)}{p + 2}:{L(c)}{p + 1 + NP})', F(bold=True), SUB, nf=N2 if c == 5 else N0)
    ok = f'(趟_月=$AD$2)*(趟_属性="发工资")'
    for j in range(NP):
        r = p + 2 + j
        w, dd, u, v = (rng(S_TS, c0 + j, T_HEAD, T_HEAD + T_CAP) for c0 in (TS_W0, TS_D0, TS_U0, TS_V0))
        cell(ws, r, 1, j + 1, al=CEN); cell(ws, r, 2, f'={S_JC}!$F${J0 + j}&""')
        for c, e in ((3, f'SUMPRODUCT({ok},{w})'), (4, f'SUMPRODUCT({ok},{dd})'), (5, f'SUMPRODUCT({ok},{w},{u})+SUMPRODUCT({ok},{dd},{v})'), (6, f'SUMPRODUCT({ok}*({u}=""),{w})'), (7, f'SUMPRODUCT({ok}*({v}=""),{dd})')):
            cell(ws, r, c, '=' + e, nf=N2 if c == 5 else N0)
    ws.conditional_formatting.add(f'F{p + 2}:G{p + 1 + NP}', FormulaRule(formula=[f'F{p + 2}>0'], font=Font(color='C00000', bold=True)))
    q = 14
    cell(ws, 4, q, '=IF(N($AD$2)=0,"",INT($AD$2/100)&"年 ")&"③ 各车队每个月应发工资（只算算齐的）"', F(bold=True, size=11, color='1F3864'), box=False)
    head(ws, 5, q, '车组（车队）')
    for i in range(12): head(ws, 5, q + 1 + i, f'{i + 1}月')
    # 月份放在隐藏的 AD 栏
    head(ws, 5, q + 13, '全年'); cell(ws, 6, q, '合计', F(bold=True), SUB, CEN)
    for i in list(range(12)) + [12]:
        cell(ws, 6, q + 1 + i, f'=SUM({L(q + 1 + i)}{g0}:{L(q + 1 + i)}{g1})', F(bold=True), SUB, nf=N2)
    for i in range(J_GRP):
        r = g0 + i
        cell(ws, r, q, f'=$B{r}')
        for k in range(12): cell(ws, r, q + 1 + k, f'=IF($B{r}="",0,SUMIFS(趟_应发数,趟_定,"定",趟_组,$B{r},趟_月,INT(N($AD$2)/100)*100+{k + 1}))', nf=N2)
        cell(ws, r, q + 13, f'=SUM({L(q + 1)}{r}:{L(q + 12)}{r})', F(bold=True), nf=N2)
    for c, w in enumerate((6, 24, 10, 10, 14, 14, 14, 14, 14, 14, 14, 11, 3, 24), 1): ws.column_dimensions[L(c)].width = w
    for c in list(range(q + 1, q + 13)) + [q + 13]: ws.column_dimensions[L(c)].width = 13
    ws.freeze_panes = 'C6'
    return p


def checks(wb, p):
    ws = wb.create_sheet(S_HD)
    title(ws, '核对', ''); ws['A2'] = None
    m = month_cell(ws, (2, 3), None, f"{S_GZ}!$V$2")
    ws['Z2'] = f'={m}'; ws.column_dimensions['Z'].hidden = True
    cell(ws, 2, 5, '空着＝跟【工资表】同一个月。', F(color='5B6573'), box=False)
    for c, t in enumerate(['序号', '核对什么', '结果', '数', '怎么处理'], 1): head(ws, 4, c, t)
    M = '$Z$2'
    bad = lambda sheet, c, r0, r1: f'SUMPRODUCT(--(LEFT({rng(sheet, c, r0, r1)},1)="※"))'
    items = [
        ('趟数录入里标 ※ 的行（全部月份）', bad(S_TS, TS['提示'], T_HEAD, T_HEAD + T_CAP), 0, '看【趟数录入】提示栏的红字'),
        ('单价表里标 ※ 的行', bad(S_DJ, DJ['核对'], D_BLANK, D_BLANK + D_CAP), 0, '看【单价表】核对栏的红字'),
        ('油卡录入里标 ※ 的行（全部月份）', bad(S_YK, YK['核对'], Y_HEAD, Y_HEAD + Y_CAP), 0, '看【油卡录入】核对栏的红字；对不上人的在下面有清单'),
        ('录了资料、但是没带公式的行', f'SUMPRODUCT(--(趟_名<>""),--(趟_键=""),--(趟_月<>""))+SUMPRODUCT(--({YR("升")}<>""),--({YR("序")}=""))', 0, '从上面带公式的行整行复制下来，再填资料'),
        ('本月缺单价的趟数', f"{S_HZ}!$F${p + 1}+{S_HZ}!$G${p + 1}", 1, '看【汇总】②，把价填进【单价表】，工资自动补上'),
        ('本月有趟数、没有加油记录的人', f'SUMIFS(趟_无油,趟_月,{M})', 1, '确认是不是漏了油卡'),
        ('本月有加油、没有趟数的人', f'SUMPRODUCT(({TR("月")}={M})*({TR("提示")}="△没有趟数")*({TR("油原")}>0))', 1, '确认是不是漏了趟数'),
        ('趟数录入离上限还有几行', f'{T_CAP}-SUMPRODUCT(MAX((趟_名<>"")*(ROW(趟_名)-{T_HEAD})))', 2, f'少于 300 行就要扩展：看【使用说明】第五段'),
        ('油卡录入离上限还有几行', f'{Y_CAP}-SUMPRODUCT(MAX(({YR("升")}<>"")*(ROW({YR("升")})-{Y_HEAD})))', 2, '少于 1,000 行就要扩展：看【使用说明】第五段')]
    for i, (t, e, kind, how) in enumerate(items):
        r = 5 + i
        cell(ws, r, 1, i + 1, al=CEN); cell(ws, r, 2, t); cell(ws, r, 4, '=' + e, nf='#,##0.##'); cell(ws, r, 5, how, F(color='5B6573'))
        lim = 300 if '趟数' in t else 1000
        cell(ws, r, 3, f'=IF(D{r}=0,"通过","※要处理")' if kind == 0 else (f'=IF(D{r}=0,"通过","△看一下")' if kind == 1 else f'=IF(D{r}<{lim},"※快满了","够用")'), F(bold=True), al=CEN)
    marks(ws, f'C5:C{4 + len(items)}', 'C5')
    y = 5 + len(items) + 1
    cell(ws, y, 1, '=IF(N($Z$2)=0,"",$Z$2&"  ")&"加油费对数：油卡合计＝工资里扣的＋不扣的"', F(bold=True, size=11, color='1F3864'), box=False)
    lines = [('油卡录入本月合计（按扣款用的价）', f'SUMIFS(油_扣额,油_月,{M})'), ('其中：工资里扣了', f'SUMIFS(趟_油费,趟_月,{M},趟_属性,"发工资")'), ('　　　身份设成不扣油的', f'SUMIFS(趟_油原,趟_月,{M},趟_属性,"发工资")-D{y + 2}'),
             ('　　　只记油、不发工资的', f'SUMIFS(趟_油原,趟_月,{M},趟_属性,"只记油")+SUMIFS(油_扣额,油_月,{M},油_类,"只记油")'), ('　　　没对上人的', f'SUMIFS(油_扣额,油_月,{M},油_类,"没对上")'), ('差额（四舍五入，差几分钱没关系）', f'ROUND(D{y + 1}-SUM(D{y + 2}:D{y + 5}),2)'),
             ('参考：全部按油站价是', f'SUMIFS(油_金额,油_月,{M})'), ('参考：油站价跟扣款价差多少（公司承担）', f'D{y + 7}-D{y + 1}')]
    for i, (t, e) in enumerate(lines):
        r = y + 1 + i
        cell(ws, r, 1, None); cell(ws, r, 2, t); cell(ws, r, 4, '=' + e, F(bold=i == 0), nf=N2); cell(ws, r, 5, None)
        cell(ws, r, 3, f'=IF(ABS(D{r})>1,"※对不上","通过")' if i == 5 else (f'=IF(D{r}=0,"通过","※要处理")' if i == 4 else None), F(bold=True), al=CEN)
    marks(ws, f'C{y + 1}:C{y + 8}', f'C{y + 1}')
    z = y + 11
    for c0, t, k in ((1, '没对上人的油卡（在【油卡录入】「归到谁」填承运人姓名，或在【基础资料】④ 加一行）', '没序'), (8, '只记油、不发工资的油卡', '只序')):
        cell(ws, z, c0, t, F(bold=True, size=11, color='1F3864'), box=False)
        for i, h in enumerate(('序号', '日期', '姓名', '车牌号', '升', '扣款金额')): head(ws, z + 1, c0 + i, h)
        for n in range(1, H_N + 1):
            r = z + 1 + n
            hc = 26 + (1 if c0 == 1 else 2)
            ws.cell(r, hc, f'=IF({n}>COUNTIFS(油_{k},">="&{M}*100000,油_{k},"<"&({M}+1)*100000),"",MOD(SMALL(油_{k},COUNTIF(油_{k},"<"&{M}*100000)+{n}),100000))')
            ref = f'${L(hc)}{r}'
            for i, (kk, nf) in enumerate(((None, None), ('日期', 'yyyy/m/d'), ('姓名', None), ('牌', None), ('升', '#,##0.00'), ('扣额', '#,##0.00'))):
                cell(ws, r, c0 + i, f'=IF({ref}="","",{n})' if kk is None else f'=IF({ref}="","",INDEX({YR(kk)},{ref}))', al=CEN if kk is None else LEFT, nf=nf)
    for c, w in zip('ABCDEFGHIJKLM', (6, 44, 16, 14, 50, 14, 3, 6, 12, 18, 12, 10, 12)): ws.column_dimensions[c].width = w
    ws.column_dimensions['AA'].hidden = True; ws.column_dimensions['AB'].hidden = True
    ws.freeze_panes = 'A5'


def guide(wb):
    ws = wb.create_sheet(S_SM, 0)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 4; ws.column_dimensions['B'].width = 26; ws.column_dimensions['C'].width = 92
    for c in 'DEFG': ws.column_dimensions[c].width = 14
    r = 1
    cell(ws, r, 1, '运输车队工资核算 · 使用说明', F(size=16, bold=True, color='1F3864'), box=False); ws.row_dimensions[1].height = 30
    cell(ws, 2, 1, '承运人工资＝各项目（趟数×单价）＋拼货＋高速费－加油费－焊退－预支。6月那张表的算法。', F(color='5B6573'), box=False)
    r = 4
    def sec(t):
        nonlocal r
        cell(ws, r, 1, t, F(bold=True, size=12, color='1F3864'), box=False); r += 1
    def line(a, b, h=None):
        nonlocal r
        cell(ws, r, 2, a, F(bold=True), al=Alignment(vertical='top', wrap_text=True)); cell(ws, r, 3, b, al=Alignment(vertical='top', wrap_text=True)); ws.row_dimensions[r].height = h or (17 * max(1, -(-sum(2 if ord(x) > 255 else 1 for x in b) // 100)) + 3); r += 1
    sec('一、每个月做三步')
    line('1 单价表', '这个月价变了才录：把上个月那几行复制到下面空行，改「从哪个月起」和变了的价。没变就不用录，自动用最近一次的价。')
    line('2 趟数录入', '接着上个月往下录，一辆车一行：月份（写 202611）、车组、承运人、车牌号、各项目趟数、拼货、高速费、焊退、预支。可以把上个月的行整段复制下来，改月份和趟数。')
    line('3 油卡录入', '统计员的油卡明细整块贴到下面空行（只贴值），前 11 栏的顺序跟10月那张一样。加油费不用自己算，也不用填到趟数表。')
    line('看结果', '【工资表】一人一行，有算式可以对数。【汇总】看每个车队老板的合计、每个项目。【核对】都是「通过」就可以发。')
    r += 1
    sec('二、趟数怎么填')
    line('单程', '只有往返就填数字。有单程写成「3往返2单程」「1单程」，两种都会自动认。写成别的样子会出红字「看不懂」。')
    line('单程多少钱', '在【单价表】填「单程」那一行；或者在【基础资料】⑤ 填一个比例（例如 0.5＝往返的一半），全部单程就按这个算。')
    line('金美、瑞琪短驳', '价钱按地点不一样，要请统计员分地点给趟数，填在后面「金美-短驳、城南、江北、城东、超三」和「瑞琪-三方库…」那几栏，再选「身份」（车辆／驾驶员／支援）。\n如果只有总趟数，也可以在【单价表】「金美加返器具(没分地点)」填一个平均价，一样会算。', 52)
    line('一个人几辆车', '一辆车一行，挨着录，工资表会合成一个人一行。趟数写在第一行就可以。')
    line('拼货', '价格表写每次补 60。趟数录入的「拼货」直接填金额，例如两次填 120。')
    line('不好套公式的', '零星的活直接填「其他加」「其他扣」（元），备注写明是什么。')
    line('压单暂不结算', '「暂不结算」选「是」，这一行先不发，工资表会写着。')
    r += 1
    sec('三、单价怎么找')
    line('先后顺序', '先看有没有这个车牌号或这个人单独的价，再看车组的价，最后看身份的价。都没有就标「缺单价」，那几趟不会算进工资，也不会乱算。')
    line('加新项目', f'【基础资料】② 一共 {NP} 个项目位置，把「备用」改成新项目的名字就可以。单价表、趟数录入、汇总里同一个位置的表头会自动变，再到【单价表】那一栏填价。旧项目的名称一改，以前的趟数也会变成新名字，所以新项目请用「备用」，不要改旧的。', 54)
    line('某个人价不一样', '在【单价表】加一行，「适用对象」写他的姓名或车牌号，只填不一样的那几个项目，其他项目还是用车组的价。')
    r += 1
    sec('四、加油费怎么扣')
    line('怎么对上人', '先找同月、同名、同车牌的那一行；车牌对不上就算到这个人的第一行。姓名写法不一样的（例如 赵艳辉＝赵彦辉），在【基础资料】④ 加一行对照，以后都会自动对上。只有某一笔要改，就在【油卡录入】「归到谁」填。')
    line('两个油价', '【基础资料】⑤「加油费按哪个价扣」：结算价＝油卡第二个单价有填就用它（10月有几个人是 7 元），油站价＝都用第一个单价。')
    line('只加油、不发工资的', '在【基础资料】④ 把「归到」写成「只记油」；或在趟数录入的车组选「加油车牌」。油钱只记账，不扣工资。')
    r += 1
    sec('五、行数、扩展和注意事项')
    for c, t in enumerate(('录入界面', '说明', '现在铺了公式', '已经用了', '最多用到', '还能录'), 2): head(ws, r, c, t)
    r += 1
    for t, b, sh, cc, h0, cap in (('趟数录入', '一个月约 80～90 行。4,000 行大约可以用 3 年半以上', S_TS, T('名'), T_HEAD, T_CAP), ('油卡录入', '一个月约 370 行。15,000 行大约可以用 3 年', S_YK, 'F', Y_HEAD, Y_CAP), ('单价表', '价没变不用录，1,500 行可以用很多年', S_DJ, 'B', D_BLANK, D_CAP)):
        cell(ws, r, 2, t, F(bold=True)); cell(ws, r, 3, b)
        rg = lambda c: f'{sh}!${c}${h0}:${c}${h0 + cap}'
        cell(ws, r, 4, f'=COUNT({rg("A")})', nf='#,##0'); cell(ws, r, 5, f'=COUNTA({rg(cc)})-{0 if sh == S_DJ else 1}', nf='#,##0'); cell(ws, r, 6, cap, nf='#,##0'); cell(ws, r, 7, f'=F{r}-E{r}', nf='#,##0'); r += 1
    line('带公式的行快用完', '选最后一整行（空白的），复制，往下选很多行粘贴。公式、格式、下拉、隐藏的辅助栏都会一起带下去。最后留一行空白，下次再复制。')
    line('插行、删行', '可以整行删。要在中间插一行：复制旁边一整行，右键「插入复制的单元格」，再改内容。不要只插空白行，空白行没有公式（【核对】会提醒）。')
    line('快到上限', '【核对】会标红「快满了」。处理：在最后一行的上面插入很多行（公式里的范围会自动变大），再把公式复制下去；或者把旧年份的行另存一份再删掉。')
    line('别动的地方', '灰色格是公式。【单价表】隐藏的第 6 行要一直空着。不要改工作表名称。改项目名称请到【基础资料】②，不要改表头。')
    line('换电脑、WPS', '这一本没有连接别的文件，直接拷走就能用。WPS、Excel 2019 以上都可以。')
    return ws


ALIAS = [('秦盼盼', '吕阳', '9、10月工资表都把他的油费记在吕阳'), ('韩飞', '韩鹏飞', '同一个车牌 皖B01881'), ('赵艳辉', '赵彦辉', '同一个车牌 沪GD2098'), ('周东', '周冬', '6月油卡的写法'), ('赵峰', '赵锋', '6月油卡的写法'),
         ('胡总 赣牌车队', '只记油', '9月工资表「加油车牌」里的杭丽车队'), ('杭丽车队', '只记油', ''), ('记账胡总', '只记油', '9月工资表放在「加油车牌」'), ('陶其东', '只记油', '9、10月工资表放在「加油车牌」'), ('胡正龙', '只记油', '9、10月工资表放在「加油车牌」')]


def recalc(path, timeout=900):
    R = sorted(glob.glob('/root/.claude/skills/synced/*/xlsx/scripts/recalc.py'))[0]
    p = subprocess.run([sys.executable, R, path, str(timeout)], capture_output=True, text=True)
    try: return json.loads(p.stdout)
    except ValueError: return {'raw': p.stdout[-1500:], 'err': p.stderr[-1500:]}


def make(d, confirm=None):
    wb = Workbook(); wb.remove(wb.active)
    base(wb, d); price(wb, d); trips(wb, d); fuel(wb, d); wages(wb, S_GZ, None)
    if d and d.get('extra_month'): wages(wb, d['extra_month'][0], d['extra_month'][1])
    p = summary(wb); checks(wb, p); guide(wb); names(wb)
    if confirm: confirm(wb)
    return wb


def save(wb, path, tmp):
    """算一份（全部取消隐藏，LibreOffice 会丢隐藏栏），再把值写回原来那份"""
    from inject import inject
    from shared import share
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    for ws in wb.worksheets: ws.sheet_view.tabSelected = ws.title == wb.worksheets[0].title
    wb.save(path)
    m = os.path.join(tmp, '_calc_' + os.path.basename(path)); shutil.copy(path, m)
    w2 = load_workbook(m)
    for ws in w2.worksheets:
        for cd in list(ws.column_dimensions.values()): cd.hidden = False
        for rd in list(ws.row_dimensions.values()): rd.hidden = False
    w2.save(m)
    t = time.time(); info = recalc(m)
    print('重算', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, round(time.time() - t), '秒', info.get('error_summary') or info.get('raw') or info.get('err') or '', flush=True)
    val = load_workbook(m, data_only=True)
    inject(path, val, val.sheetnames); share(path)
    print(os.path.basename(path), round(os.path.getsize(path) / 1e6, 2), 'MB', flush=True)
    return val


def data(U):
    import data_gz as g
    return dict(trips=g.sept(U) + g.octo(U), cards=g.cards(U, g.F9, 202609) + g.cards(U, g.F10, 202610), prices=g.price_rows(U), alias=ALIAS, extra_month=('9月工资表', 202609))


if __name__ == '__main__':
    U, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True); tmp = os.environ.get('GZ_TMP', out)
    d = data(U)
    try:
        from confirm_gz import confirm
    except ImportError:
        confirm = None
    save(make(d, confirm and (lambda wb: confirm(wb, d))), os.path.join(out, FILE), tmp)
