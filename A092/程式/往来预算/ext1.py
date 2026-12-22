"""把用户整理的 A092-1_资金录入.xlsx 扩充成带往来、预算、融资登记的录入本：原来的 6 张表、公式、格式都保留，只加东西。
改到原表的地方（都是加，不动原来的数）：
  基础资料  S 栏「预算主体」、V 栏「预算项目」（原来是空的间隔栏）；客户、供应商名单从 200 家扩到 1000 家（第 205 行起自动从往来档案带出新名字）
  数据录入  Y、Z 两个「保留」栏改成往来序、预算项目序（隐藏）；备注栏可以选贷款编号；客户、供应商、备注没对上时变橙色
  票据台帐  右边加 4 个隐藏栏（收票往来序、付票往来序、公司清单序、平台码）
  联动行号  加新登记表的最后一行；使用说明  最下面加第七、八节"""
import copy
from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableColumn, TableFormula, TableStyleInfo
from openpyxl.worksheet.filters import AutoFilter
from lay4 import *

FN = '微软雅黑'
THIN = Side(style='thin', color='FFBFBFBF')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
F_IN, F_AUTO, F_HEAD, F_TITLE, F_NOTE = (PatternFill('solid', fgColor=x) for x in ('FFFFFBEA', 'FFF2F2F2', 'FF1F4E79', 'FF1F3864', 'FFFFF7E6'))
RED, AMB, ORG = PatternFill('solid', bgColor='FFFFD7D7'), PatternFill('solid', bgColor='FFFFF2CC'), PatternFill('solid', bgColor='FFFFD8A8')
DATEF, MONEY = 'yyyy/mm/dd', '#,##0.00'
DUEF = '[>=190000]0;yyyy/mm/dd'          # 填日期显示日期，填 202612 这种月份就显示 202612（不会变成 2454 年）


def head(cell, text, fill=F_HEAD, size=10):
    cell.value = text
    cell.font = Font(name=FN, size=size, bold=True, color='FFFFFFFF')
    cell.fill = fill
    cell.border = BOX
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


def body(cell, kind, fmt=None, align='center'):
    cell.font = Font(name=FN, size=10, color=None if kind == 'i' else 'FF7F7F7F')
    if kind != 'h':
        cell.fill = F_IN if kind == 'i' else F_AUTO
        cell.border = BOX
    cell.alignment = Alignment(horizontal=align, vertical='center')
    if fmt:
        cell.number_format = fmt


def title(ws, text, note, width):
    ws['A1'].value = text
    ws['A2'].value = note
    for i in range(1, width + 1):
        ws.cell(1, i).fill = F_TITLE
        ws.cell(2, i).fill = F_NOTE
    ws['A1'].font = Font(name=FN, size=15, bold=True, color='FFFFFFFF')
    ws['A1'].alignment = Alignment(horizontal='left', vertical='center')
    ws['A2'].font = Font(name=FN, size=9, color='FF8B5E00')
    ws['A2'].alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 24


# ---------- 公式片段 ----------
def mon(x):
    """202612 或日期 → 年×12＋月；认不出来＝0"""
    return (f'IFERROR(IF({x}*1>=190001,IF(AND(MOD({x}*1,100)>=1,MOD({x}*1,100)<=12),INT({x}*1/100)*12+MOD({x}*1,100),0),'
            f'IF({x}*1>=36526,YEAR({x}*1)*12+MONTH({x}*1),0)),0)')


def dat(x):
    """日期，或 202612＝那个月月底 → 日期序；认不出来＝0"""
    return f'IFERROR(IF({x}*1>=190001,DATE(INT({x}*1/100),MOD({x}*1,100)+1,0),IF({x}*1>=36526,INT({x}*1),0)),0)'


def eom(mi):
    return f'DATE(INT(({mi}-1)/12),MOD({mi}-1,12)+2,0)'


def nest(pairs, last='""'):
    s = last
    for cond, msg in reversed(pairs):
        s = f'IF({cond},"{msg}",{s})'
    return s


def formulas(sheet, r=5):
    """这张表第 r 行的自动栏公式 {key: 公式}"""
    k = {f[0]: f'${CL(i + 1)}{r}' for i, f in enumerate(FIELDS[sheet])}
    up = {f[0]: f'${CL(i + 1)}$4:${CL(i + 1)}{r}' for i, f in enumerate(FIELDS[sheet])}      # 从表头到本行（插行、删行都会跟着伸缩）
    ins = [f[0] for f in FIELDS[sheet] if f[3] == 'i']
    span = f'{k[ins[0]]}:{k[ins[-1]]}'
    f = {'has': f'--(COUNTA({span})>0)', 'row': f'IF({k["has"]}=0,0,ROW())'}
    if sheet == DA:
        f['no'] = f'IF({k["nm"]}="","",COUNTA({up["nm"]})-1)'
        f['xzc'] = f'IF({k["xz"]}="应收",1,IF({k["xz"]}="应付",2,0))'
        f['coi'] = f'IF({k["co"]}="",0,IFERROR(MATCH({k["co"]},公司表,0),0))'
        f['key'] = f'IF(OR({k["xzc"]}=0,{k["co"]}="",{k["nm"]}=""),"",{k["xzc"]}&"|"&TRIM({k["co"]})&"|"&TRIM({k["nm"]}))'
        f['bui'] = f'IF({k["bu"]}="",0,IFERROR(MATCH({k["bu"]},中心表,0),0))'
        f['nw'] = (f'IF(OR({k["nm"]}="",{k["xzc"]}=0),0,IF(ISNUMBER(MATCH({k["nm"]},IF({k["xzc"]}=1,客户原表,供应商原表),0)),0,'
                   f'IF(COUNTIFS({up["xzc"]},{k["xzc"]},{up["nm"]},{k["nm"]})=1,{k["xzc"]},0)))')
        f['nwk'] = f'IF({k["nw"]}=0,0,{k["nw"]}*10000+COUNTIF({up["nw"]},{k["nw"]}))'
        f['chk'] = f'IF({k["has"]}=0,"",' + nest([
            (f'{k["xzc"]}=0', '※性质要选：应收（客户）或 应付（供应商）'), (f'{k["co"]}=""', '※没选单位主体'),
            (f'{k["coi"]}=0', '※单位主体不在【基础资料】的公司清单里'), (f'{k["nm"]}=""', '※没填单位名称'),
            (f'OR(ISNUMBER(FIND("*",{k["nm"]})),ISNUMBER(FIND("?",{k["nm"]})),ISNUMBER(FIND("~",{k["nm"]})))', '※名称里不能有 * ? ~'),
            (f'COUNTIF({up["key"]},{k["key"]})>1', '※重复了：同主体、同单位只要一行'),
            (f'{k["bui"]}=0', '△没选事业部/中心，或不在【预算设置】清单')]) + ')'
    elif sheet in (AR, AP):
        ar = sheet == AR
        who, code, act = ('客户', 1, '应收') if ar else ('供应商', 2, '应付')
        f['no'] = f'IF({k["nm"]}="","",COUNTA({up["nm"]})-1)'
        f['lxc'] = f'IF(COUNTA({k["co"]}:{k["amt"]})=0,0,IF({k["lx"]}="预估",2,1))'
        f['dai'] = f'IF(OR({k["co"]}="",{k["nm"]}=""),0,IFERROR(MATCH("{code}|"&TRIM({k["co"]})&"|"&TRIM({k["nm"]}),档案键,0)-1,0))'
        f['hmi'] = f'IF({k["hm"]}="",0,{mon(k["hm"])})'
        f['tbi'] = f'IF({k["tb"]}="",0,{mon(k["tb"])})'
        f['bui'] = f'IF({k["bu"]}="",0,IFERROR(MATCH({k["bu"]},中心表,0),0))'
        f['dued'] = (f'IF({k["due"]}<>"",{dat(k["due"])},IF({k["hmi"]}=0,0,{eom(k["hmi"])}+IF({k["dai"]}=0,0,N(INDEX(档案天数,{k["dai"]}+1)))))')
        f['expd'] = f'IF({k["exp"]}="",{k["dued"]},IF(OR({k["exp"]}="不计",{k["exp"]}="暂缓"),0,{dat(k["exp"])}))'
        same = f'{up["dai"]},{k["dai"]},{up["hmi"]},{k["hmi"]},{up["amt"]},{k["amt"]}'
        # 单号要逐字比：COUNTIFS 会把 20 位发票号当数字，只比前 15 位（连着开的两张票会当成同一张）
        dup = 'SUMPRODUCT(' + '*'.join(f'({up[a]}={k[a]})' for a in ('dai', 'hmi', 'amt', 'lxc')) + f'*({up["dh"]}&""={k["dh"]}&""))'
        f['chk'] = f'IF({k["lxc"]}=0,"",' + nest([
            (f'{k["co"]}=""', '※没填单位主体'), (f'ISNA(MATCH({k["co"]},公司表,0))', '※单位主体不在【基础资料】的公司清单里'),
            (f'{k["nm"]}=""', f'※没填{who}名称'), (f'NOT(ISNUMBER({k["amt"]}))', '※金额没填，或者不是数字'),
            (f'{k["dai"]}=0', f'※【往来档案】没有这家{who}（同主体），先加一行'),
            (f'AND({k["lx"]}<>"",{k["lx"]}<>"{act}",{k["lx"]}<>"预估")', f'※数据类型只能是：{act}、预估（空着＝{act}）'),
            (f'AND({k["lxc"]}=1,{k["hmi"]}=0)', '※货款月份要写成 202612 这样的 6 位数'),
            (f'{k["dued"]}=0', '※到期日不对：写日期或 202612（＝月底）'),
            (f'AND({k["exp"]}<>"",{k["exp"]}<>"不计",{k["exp"]}<>"暂缓",{k["expd"]}=0)', '※预计日期不对：写日期，或写「不计」'),
            (f'AND({k["lxc"]}=2,{k["tbi"]}=0)', '※预估要填提报月份（202612 这样）'),
            (f'IF(AND({k["lxc"]}=1,{k["dh"]}<>""),IF(COUNTIFS({same},{up["lxc"]},1)>1,{dup}>1,FALSE),FALSE)', '※重复提报：跟上面一行一样，这一行不算'),
            (f'AND({k["lxc"]}=1,COUNTIFS({same},{up["lxc"]},1)>1)', '△跟上面一行很像，核一下是不是重复提报'),
            (f'AND({k["lxc"]}=2,COUNTIFS({same},{up["lxc"]},2,{up["tbi"]},{k["tbi"]},{up["dued"]},{k["dued"]})>1)', '△这笔预估跟上面一行很像，核一下是不是贴了两次'),
            (f'{k["amt"]}<0', f'△负数＝扣款、退货，会抵减这家的{act}'),
            (f'AND({k["bu"]}<>"",{k["bui"]}=0)', '△事业部不在【预算设置】清单，先按往来档案算')]) + ')'
        f['ok'] = f'IF(OR({k["lxc"]}=0,LEFT({k["chk"]},1)="※"),0,ROUND({k["amt"]},2))'
    elif sheet == FY:
        f['no'] = f'IF({k["xm"]}="","",COUNTA({up["xm"]})-1)'
        f['bui'] = f'IF({k["bu"]}="",0,IFERROR(MATCH({k["bu"]},中心表,0),0))'
        f['coi'] = f'IF({k["co"]}="",0,IFERROR(MATCH({k["co"]},公司表,0),0))'
        f['xmi'] = f'IF({k["xm"]}="",0,IFERROR(MATCH({k["xm"]},预算项目表,0),0))'
        f['qji'] = f'IF({k["qj"]}="",0,{mon(k["qj"])})'
        f['tbi'] = f'IF({k["tb"]}="",{k["qji"]},{mon(k["tb"])})'
        last = eom(k['qji'])
        dflt = f'DATE(INT(({k["qji"]}-1)/12),MOD({k["qji"]}-1,12)+1,MIN(DAY({last}),MAX(1,N(INDEX(项目默认日,MAX(1,{k["xmi"]}))))))'
        f['payd'] = (f'IF({k["qji"]}=0,0,IF(ISNUMBER({k["pay"]}),IF(AND({k["pay"]}>=36526,{k["pay"]}<190001),'
                     f'IF(YEAR({k["pay"]})*12+MONTH({k["pay"]})={k["qji"]},INT({k["pay"]}),{dflt}),{dflt}),{dflt}))')
        same = ','.join(f'{up[a]},{k[a]}' for a in ('qji', 'tbi', 'coi', 'bui', 'xmi', 'amt', 'sk', 'zy')) + f',{up["dz"]},{k["dz"]}&""'      # 对账月份不一样的（11 月、12 月房租同一个月付）不算重复
        f['chk'] = f'IF({k["has"]}=0,"",' + nest([
            (f'{k["qji"]}=0', '※预算期间要写成 202612 这样的 6 位数'), (f'{k["tbi"]}=0', '※提报月份要写成 202612 这样的 6 位数'),
            (f'{k["bui"]}=0', '※事业部/中心没填，或不在【预算设置】清单'), (f'{k["coi"]}=0', '※付款主体没填，或不在公司清单里'),
            (f'{k["xmi"]}=0', '※费用项目没填，或不在【预算设置】清单'), (f'NOT(ISNUMBER({k["amt"]}))', '※金额没填，或者不是数字'),
            (f'INDEX(项目往来码,{k["xmi"]})=3', '※贷款由【贷款台账】自动算，这里不要报'),
            (f'INDEX(项目往来码,{k["xmi"]})>0', '△调整应收/应付预算：正数加、负数减'),
            (f'AND({k["sk"]}<>"",{k["zy"]}<>"",IFERROR(COUNTIFS({same}),0)>1)', '△跟上面一行一样，核一下是不是贴了两次')]) + ')'
        f['ok'] = f'IF(OR({k["has"]}=0,LEFT({k["chk"]},1)="※"),0,ROUND({k["amt"]},2))'
    elif sheet == LN:
        f['no'] = f'IF({k["bh"]}="","",COUNTA({up["bh"]})-1)'
        f['coi'] = f'IF({k["co"]}="",0,IFERROR(MATCH({k["co"]},公司表,0),0))'
        f['dlc'] = f'IF({k["dl"]}="",0,IFERROR(MATCH({k["dl"]},融资大类表,0),0))'
        f['fxc'] = f'IF({k["fx"]}="",0,IFERROR(MATCH({k["fx"]},付息方式表,0),0))'
        f['hbc'] = f'IF({k["hb"]}="",0,IFERROR(MATCH({k["hb"]},还本方式表,0),0))'
        f['d0d'] = f'IF(ISNUMBER({k["d0"]}),INT({k["d0"]}),0)'
        f['d1d'] = f'IF(ISNUMBER({k["d1"]}),INT({k["d1"]}),0)'
        f['ztc'] = f'IF({k["zt"]}="预计",1,0)'
        f['bal0'] = f'IF(OR({k["has"]}=0,LEFT({k["chk"]},1)="※",{k["zt"]}="已结清"),0,ROUND(IF({k["bal"]}="",N({k["amt"]}),N({k["bal"]})),2))'
        f['chk'] = f'IF({k["has"]}=0,"",' + nest([
            (f'{k["bh"]}=""', '※没填贷款编号（自己编，例如 DK001）'), (f'IFERROR(MATCH({k["bh"]},{up["bh"]},0),0)<ROWS({up["bh"]})', '※贷款编号跟上面重复了'),
            (f'{k["coi"]}=0', '※贷款主体没填，或不在公司清单里'), (f'{k["dlc"]}=0', '※融资大类要从下拉选'),
            (f'OR({k["d0d"]}=0,{k["d1d"]}=0)', '※放款日、到期日要填日期'), (f'{k["d1d"]}<={k["d0d"]}', '※到期日要晚于放款日'),
            (f'NOT(ISNUMBER({k["amt"]}))', '※放款金额没填'), (f'N({k["rate"]})>=1', '※年利率写 2.8% 或 0.028，不要写 2.8'),
            (f'{k["fxc"]}=0', '※付息方式要从下拉选'), (f'{k["hbc"]}=0', '※还本方式要从下拉选'),
            (f'AND({k["fxc"]}=5,ISNA(MATCH({k["bh"]},计划编号,0)))', '△付息按计划，但【还款计划】没有这一笔'),
            (f'AND({k["hbc"]}=2,ISNA(MATCH({k["bh"]},计划编号,0)))', '△【还款计划】没有这一笔，先按到期一次还'),
            (f'AND({k["rate"]}="",{k["fxc"]}<5)', '△没填年利率，利息按 0 算')]) + ')'
    elif sheet == JH:
        f['no'] = f'IF({k["bh"]}="","",COUNTA({up["bh"]})-1)'
        f['lni'] = f'IF({k["bh"]}="",0,IFERROR(MATCH({k["bh"]},贷款编号表,0)-1,0))'
        f['rqd'] = f'IF(ISNUMBER({k["rq"]}),INT({k["rq"]}),0)'
        f['chk'] = f'IF({k["has"]}=0,"",' + nest([
            (f'{k["lni"]}=0', '※贷款编号没填，或【贷款台账】里没有'), (f'{k["rqd"]}=0', '※计划日期没填，或不是日期'),
            (f'AND(N({k["bj"]})=0,N({k["lx"]})=0)', '※还本、付息至少填一个'), (f'OR(N({k["bj"]})<0,N({k["lx"]})<0)', '※金额不能是负数'),
            (f'COUNTIFS({up["lni"]},{k["lni"]},{up["rqd"]},{k["rqd"]})>1', '△同一笔贷款同一天有两行，核一下'),
            (f'AND(N({k["lx"]})>0,INDEX(贷款付息码,{k["lni"]}+1)<5)', '△这笔不是「按计划」付息，付息金额不算')]) + ')'
        f['bjk'] = f'IF(OR({k["has"]}=0,LEFT({k["chk"]},1)="※"),0,ROUND(N({k["bj"]}),2))'
        f['lxk'] = f'IF(OR({k["has"]}=0,LEFT({k["chk"]},1)="※"),0,ROUND(N({k["lx"]}),2))'
    return f


NOTES = {
    DA: ('往来档案  ｜  每个主体跟每个客户、供应商一行（应收应付、对账、账期都靠它）',
         '新客户、新供应商先在这里加一行，应收、应付、流水才对得上。账期天数：到期日空着时，用「货款月份月底＋账期天数」当到期日（次月结 90 天填 120）。'),
    AR: ('应收登记  ｜  部门提报的应收整块粘贴到这里（一个客户一个货款月份一行）',
         '只登新增的应收，登过的不用再登；收款在【数据录入】选客户、收票在【票据台帐】填前手，自动先冲最早到期的。没到账要改日子，直接改「预计回款日」；写「不计」＝预算先不算。'),
    AP: ('应付登记  ｜  部门提报的供应商货款整块粘贴到这里（一张付款单一行）',
         '只登新增的应付；付款在【数据录入】选供应商、票据背书在【票据台帐】填背书给，自动先冲最早到期的。计划付款日空着＝付款月份月底；写「暂缓」＝不排进预算。'),
    FY: ('费用预算  ｜  各中心、事业部提报的费用资金预算（工资、社保、税金、水电、物流、报销、基建、设备、其他收入都在这里）',
         '栏位跟原来的「明细附件格式」一样，前面多一栏提报月份。每个月重新提报，报表自动用每个中心最近一次提报的；旧的留着不用删。不含贷款本息（贷款台账自动算）。'),
    LN: ('贷款台账  ｜  一笔贷款一行（银行贷款、固贷、融资租赁、信用证、小米金融…；还没提款的预计提款也登，状态选「预计」）',
         '余额＝启用日余额－【数据录入】里备注写了这个贷款编号的还款。每月利息按余额×年利率×天数÷360 自动算；还本：到期一次，或按【还款计划】。'),
    JH: ('还款计划  ｜  分期还本（每半年还本、等额本息、融资租赁）的每一期', '到期一次还本的不用填。「付息金额」只有付息方式＝按计划的贷款才填（等额本息、融资租赁）。'),
}


def lists_of(sheet):
    m = {DA: {'xz': '"应收,应付"', 'co': '公司表', 'bu': '中心表', 'fs': '收付方式表', 'nb': '"是"'},
         AR: {'lx': '"应收,预估"', 'bu': '中心表', 'co': '公司表', 'nm': '客户表', 'fs': '收付方式表'},
         AP: {'lx': '"应付,预估"', 'bu': '中心表', 'co': '公司表', 'nm': '供应商表', 'fs': '收付方式表'},
         FY: {'bu': '中心表', 'co': '公司表', 'xm': '预算项目表'},
         LN: {'co': '公司表', 'dl': '融资大类表', 'fx': '付息方式表', 'hb': '还本方式表', 'zt': '"在贷,预计,已结清"'}, JH: {'bh': '贷款编号表'}}
    return m[sheet]


FMT = {'amt': MONEY, 'due': DUEF, 'exp': DUEF, 'pay': DUEF, 'd0': DATEF, 'd1': DATEF, 'rq': DATEF, 'bal': MONEY, 'bj': MONEY, 'lx@' + JH: MONEY, 'rate': '0.00%',
       'dh': '@', 'fk': '@'}
LEFT = {'nm', 'bz', 'chk', 'sk', 'zy', 'jg', 'dh', 'pz'}


def register(wb, sheet, laid, pos):
    ws = wb.create_sheet(sheet, pos)
    fs = FIELDS[sheet]
    vis = sum(1 for f in fs if f[3] != 'h')
    title(ws, NOTES[sheet][0], NOTES[sheet][1], vis)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = {DA: 'FF7030A0', AR: 'FF2E7D32', AP: 'FFC55A11', FY: 'FF1F4E79', LN: 'FF806000', JH: 'FF806000'}[sheet]
    for i, (key, name, w, kind) in enumerate(fs, 1):
        head(ws.cell(4, i), name)
        cd = ws.column_dimensions[CL(i)]
        cd.width = w
        if kind == 'h':
            cd.hidden = True
    ws.row_dimensions[4].height = 32
    ws.row_dimensions[3].height = 30
    lk = LK_ROW[sheet]
    # 第 3 行：容量和合计
    def cap(cell, val, strong=False):
        ws[cell].value = val
        ws[cell].font = Font(name=FN, size=9, bold=True, color='FFC00000' if strong else 'FF404040')
        ws[cell].alignment = Alignment(horizontal='left' if strong else 'center', vertical='center')
        ws[cell].fill = F_AUTO if strong else PatternFill('solid', fgColor='FFFFF2CC')
        ws[cell].border = BOX
    left = (f'"报表余 "&MAX(0,联动行号!$F${lk})&" 行"&IF(联动行号!$F${lk}<0,"｜超限，先扩充取数表再看报表（使用说明第八节）",'
            f'IF(联动行号!$F${lk}<=联动行号!$E${lk}*10%,"｜快满了，请扩充（使用说明第八节）","｜末行留空，扩展前先复制整行"))')
    used = f'"已用 "&SUM({col(sheet, "has")})&" / "&联动行号!$E${lk}'
    chkc = COL[sheet]['chk']
    ws[f'{chkc}3'].value = f'={left}'
    ws[f'{chkc}3'].font = Font(name=FN, size=9, bold=True, color='FFC00000')
    ws[f'{chkc}3'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    red = f'"红字 "&COUNTIF({chkc}$4:{chkc}${BOUND[sheet] + 4},"※*")&" 行"'
    if sheet in (AR, AP):
        w = '未收' if sheet == AR else '未付'
        cap('B3', '登记合计')
        ws.merge_cells('C3:D3'); cap('C3', f'=SUMIFS({col(sheet, "ok")},{col(sheet, "lxc")},1)', True); ws['C3'].number_format = MONEY
        cap('E3', '预估合计'); cap('F3', f'=SUMIFS({col(sheet, "ok")},{col(sheet, "lxc")},2)', True); ws['F3'].number_format = MONEY
        cap('G3', '已用行数'); cap('H3', f'={used}', True); cap('I3', f'={red}', True)
    elif sheet == FY:
        cap('B3', '有效合计'); ws.merge_cells('C3:D3'); cap('C3', f'=SUM({col(sheet, "ok")})', True); ws['C3'].number_format = MONEY
        cap('G3', '已用行数'); cap('H3', f'={used}', True); cap('J3', f'={red}', True)
    elif sheet == LN:
        cap('C3', '启用日余额合计'); cap('D3', f'=SUMIFS({col(sheet, "bal0")},{col(sheet, "ztc")},0)', True); ws['D3'].number_format = MONEY
        cap('E3', '预计提款'); cap('F3', f'=SUMIFS({col(sheet, "bal0")},{col(sheet, "ztc")},1)', True); ws['F3'].number_format = MONEY
        cap('I3', '已用行数'); cap('J3', f'={used}', True); cap('K3', f'={red}', True)
    elif sheet == JH:
        cap('C3', '还本合计'); cap('D3', f'=SUM({col(sheet, "bjk")})', True); ws['D3'].number_format = MONEY; cap('E3', f'={used}', True); cap('F3', f'={red}', True)
    else:                                                  # 往来档案：当场查一家的余额
        for a in ('B3', 'C3', 'D3'):
            body(ws[a], 'i')
        cap('A3', '查余额')
        i = 'MATCH(IF($B$3="应付",2,1)&"|"&$C$3&"|"&$D$3,档案键,0)-1'
        ar, ap = (f'SUMIFS({col(s, "ok")},{col(s, "dai")},{i},{col(s, "lxc")},1)' for s in (AR, AP))
        flow = f'SUMIFS(流水往来差额,流水往来序,{i},流水往来日,">="&往来启用日)'
        rb = f'SUMIFS(票据面额,票据收往来序,{i},票据日期,">="&往来启用日)-SUMIFS(票据面额,票据收往来序,{i},票据日期,">="&往来启用日,票据去向,5)'
        pb = f'SUMIFS(票据面额,票据付往来序,{i},票据方向,1,票据去向日,">="&往来启用日)+SUMIFS(票据面额,票据付往来序,{i},票据方向,2,票据日期,">="&往来启用日)-SUMIFS(票据面额,票据付往来序,{i},票据方向,2,票据日期,">="&往来启用日,票据去向,5)'
        ws.merge_cells('E3:G3')
        cap('E3', f'=IF($D$3="","← 选性质、主体、单位，马上看余额",IFERROR(IF($B$3="应付","未付 "&TEXT({ap}+{flow}-({pb}),"#,##0.00"),"未收 "&TEXT({ar}-{flow}-({rb}),"#,##0.00")),"往来档案没有这一家"))', True)
        cap('H3', '已用行数'); ws.merge_cells('I3:K3'); cap('I3', f'={used}&"　"&{red}', True)
        for s, ref in (('"应收,应付"', 'B3'), ('公司表', 'C3')):
            dv = DataValidation(type='list', formula1=s, allow_blank=True, showErrorMessage=False); dv.add(ref); ws.add_data_validation(dv)
        ws['B3'].value, ws['C3'].value = '应收', None
    fml = {k: v for k, v in formulas(sheet).items()}
    kinds = {f[0]: f[3] for f in fs}
    for r in range(R0, R0 + laid):
        fr = formulas(sheet, r)
        for i, (key, name, w, kind) in enumerate(fs, 1):
            cell = ws.cell(r, i)
            if kind != 'i':
                cell.value = '=' + fr[key]
            body(cell, kind, FMT.get(key + '@' + sheet, FMT.get(key)), 'left' if key in LEFT else ('right' if key in ('amt', 'bal', 'bj') or (key == 'lx' and sheet == JH) else 'center'))
    last = CL(len(fs))
    end = R0 + laid - 1
    tb = Table(displayName=TABLE[sheet], name=TABLE[sheet], ref=f'A4:{last}{end}')
    tb.autoFilter = AutoFilter(ref=f'A4:{last}{end}')
    tb.tableColumns = []
    for i, (key, name, w, kind) in enumerate(fs, 1):
        tc = TableColumn(id=i, name=name)
        if kind != 'i':
            tc.calculatedColumnFormula = TableFormula(attr_text=fml[key])
        tb.tableColumns.append(tc)
    tb.tableStyleInfo = TableStyleInfo(name=None, showRowStripes=False)
    ws.add_table(tb)
    b = BOUND[sheet] + 4
    for key, src in lists_of(sheet).items():
        dv = DataValidation(type='list', formula1=src, allow_blank=True, showErrorMessage=False)
        dv.add(f'{COL[sheet][key]}{R0}:{COL[sheet][key]}{b}')
        ws.add_data_validation(dv)
    ws.conditional_formatting.add(f'{chkc}{R0}:{chkc}{end}', FormulaRule(formula=[f'LEFT(${chkc}{R0},1)="※"'], fill=RED, font=Font(color='FFC00000')))
    ws.conditional_formatting.add(f'{chkc}{R0}:{chkc}{end}', FormulaRule(formula=[f'LEFT(${chkc}{R0},1)="△"'], font=Font(color='FF8B5E00')))
    ws.freeze_panes = {DA: 'E5', AR: 'G5', AP: 'G5', FY: 'G5', LN: 'E5', JH: 'C5'}[sheet]
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = '1:4'
    return ws


def settings(wb, pos):
    ws = wb.create_sheet(SZ, pos)
    title(ws, '预算设置  ｜  预算项目、事业部、参数（设好以后很少改）', '淡黄色可以改。预算项目最多 40 个、事业部/中心最多 20 个；在原来的格子里接着写，不要插删行。收支类别对哪个预算项目，在【基础资料】收/支类别旁边的 V 栏选。', 20)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = 'FF7030A0'
    for a, t in (('A3', '一、预算项目（滚动预算、费用预算都按这里）'), ('G3', '二、事业部 / 中心'), ('J3', '三、参数'), ('N3', '四、固定清单（下拉用，不要改）')):
        head(ws[a], t, size=11)
    for rng in ('A3:E3', 'G3:H3', 'J3:L3', 'N3:R3'):
        ws.merge_cells(rng)
    for i, t in enumerate(('序号', '预算项目 ★', '进概况哪一行 ★', '往来核算\n(应收/应付/贷款)', '默认付款日\n(每月几号)'), 1):
        head(ws.cell(4, i), t)
    head(ws['G4'], '事业部 / 中心 ★'); head(ws['H4'], '说明')
    for a, t in (('J4', '参数'), ('K4', '值 ★'), ('L4', '说明'), ('N4', '概况行'), ('O4', '融资大类'), ('P4', '付息方式'), ('Q4', '还本方式'), ('R4', '收付方式')):
        head(ws[a], t)
    for i in range(N_XM):
        r = R0 + i
        v = XM[i] if i < len(XM) else ('', None, None, None)
        body(ws.cell(r, 1, f'=IF($B{r}="","",COUNTA($B$4:$B{r})-1)'), 'a')
        for j in range(4):
            body(ws.cell(r, 2 + j, v[j] if v[j] != '' else None), 'i')
        ws[f'T{r}'].value = f'=IF($C{r}="",0,IFERROR(MATCH($C{r},概况行表,0),0))'
        ws[f'U{r}'].value = f'=IF($D{r}="应收",1,IF($D{r}="应付",2,IF($D{r}="贷款",3,0)))'
    for i in range(N_BU):
        r = R0 + i
        body(ws.cell(r, 7, BU[i] if i < len(BU) else None), 'i')
        body(ws.cell(r, 8), 'i', align='left')
    P = [('往来启用日', None, '这一天起的收付款、票据才冲应收应付、贷款；以前没收没付的登进登记表', DATEF),
         ('默认付息日', 21, '贷款台账没填付息日的，按每月这一天付息', '0'), ('最低备用金', 0, '月末预计余额低于这个数，滚动预算、短期预算标红', MONEY),
         ('到期提醒天数', 30, '贷款、票据到期前几天开始提醒', '0')]
    for i, (a, v, t, fmt) in enumerate(P):
        r = R0 + i
        body(ws[f'J{r}'], 'a', align='left'); ws[f'J{r}'].value = a
        body(ws[f'K{r}'], 'i', fmt); ws[f'K{r}'].value = v
        body(ws[f'L{r}'], 'a', align='left'); ws[f'L{r}'].value = t
    for L, vals in (('N', GK), ('O', DL), ('P', FX), ('Q', HB), ('R', FS)):
        for i, v in enumerate(vals):
            body(ws[f'{L}{R0 + i}'], 'a'); ws[f'{L}{R0 + i}'].value = v
    for L, w in dict(A=6, B=18, C=18, D=15, E=12, F=2.5, G=16, H=26, I=2.5, J=16, K=16, L=64, M=2.5, N=16, O=16, P=11, Q=11, R=12, S=2.5, T=9, U=9).items():
        ws.column_dimensions[L].width = w
    ws.column_dimensions['T'].hidden = ws.column_dimensions['U'].hidden = True
    head(ws['T4'], '概况码'); head(ws['U4'], '往来码')
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 26, 34
    for src, ref in (('概况行表', f'C5:C{R0 + N_XM - 1}'), ('"应收,应付,贷款"', f'D5:D{R0 + N_XM - 1}')):
        dv = DataValidation(type='list', formula1=src, allow_blank=True, showErrorMessage=True); dv.add(ref); ws.add_data_validation(dv)
    ws.freeze_panes = 'A5'
    return ws


def names(wb):
    def add(n, ref):
        if n in wb.defined_names:
            del wb.defined_names[n]
        wb.defined_names[n] = DefinedName(n, attr_text=ref)
    x = R0 + N_XM - 1
    add('客户原表', f'{JC}!$W$5:$W$204'); add('供应商原表', f'{JC}!$Y$5:$Y$204')
    add('客户表', f'{JC}!$W$5:$W$1004'); add('供应商表', f'{JC}!$Y$5:$Y$1004')
    add('类别预算项目', f'{JC}!$V$5:$V$104')
    add('档案键', col(DA, 'key')); add('档案名称', col(DA, 'nm')); add('档案新名号', col(DA, 'nwk')); add('档案天数', col(DA, 'days'))
    add('贷款编号表', col(LN, 'bh')); add('贷款付息码', col(LN, 'fxc')); add('计划编号', col(JH, 'bh'))
    add('预算项目表', f'{SZ}!$B$5:$B${x}'); add('项目往来码', f'{SZ}!$U$5:$U${x}'); add('项目默认日', f'{SZ}!$E$5:$E${x}')
    add('中心表', f'{SZ}!$G$5:$G${R0 + N_BU - 1}')
    for n, L, v in (('概况行表', 'N', GK), ('融资大类表', 'O', DL), ('付息方式表', 'P', FX), ('还本方式表', 'Q', HB), ('收付方式表', 'R', FS)):
        add(n, f'{SZ}!${L}$5:${L}${R0 + len(v) - 1}')
    add('往来启用日', f'{SZ}!$K$5')
    z, p = BOUND_ZJ + 4, BOUND_PJ + 4
    add('流水往来序', f'{ZJ}!$Y$4:$Y${z}'); add('流水往来差额', f'{ZJ}!$AA$4:$AA${z}'); add('流水往来日', f'{ZJ}!$X$4:$X${z}')
    for n, L in (('票据面额', 'K'), ('票据收往来序', 'AD'), ('票据付往来序', 'AE'), ('票据日期', 'X'), ('票据方向', 'W'), ('票据去向', 'Y'), ('票据去向日', 'Z')):
        add(n, f'{PJ}!${L}$4:${L}${p}')


def old_sheets(wb):
    # 基础资料
    ws = wb[JC]
    def like(dst, src):
        dst.font, dst.fill, dst.border, dst.alignment, dst.number_format = (copy.copy(getattr(src, a)) for a in ('font', 'fill', 'border', 'alignment', 'number_format'))
    assert all(ws[f'{L}{r}'].value is None for L in 'SV' for r in range(3, 205)), '基础资料 S、V 栏不是空的'
    for L, t3, t4, n, src in (('S', '预算', '预算主体\n(否＝不进预算)', N_CO, 'J'), ('V', '预算', '预算项目 ★', N_LB, 'T')):
        ws[f'{L}3'].value = t3; like(ws[f'{L}3'], ws['T3'])
        ws[f'{L}4'].value = t4; like(ws[f'{L}4'], ws['T4'])
        for r in range(5, 5 + n):
            like(ws[f'{L}{r}'], ws[f'{src}{r}'] if ws[f'{src}{r}'].has_style else ws[f'{src}5'])
        ws.column_dimensions[L].width = 13
    for r in range(5, 105):
        t = ws[f'T{r}'].value
        if t in LB:
            ws[f'V{r}'].value = LB[t]
    for src, ref in (('"是,否"', 'S5:S24'), ('预算项目表', 'V5:V104')):
        dv = DataValidation(type='list', formula1=src, allow_blank=True, showErrorMessage=True); dv.add(ref); ws.add_data_validation(dv)
    ws.conditional_formatting.add('V5:V104', FormulaRule(formula=['AND($T5<>"",$U5<>"内部转账",$V5="")'], fill=ORG))
    for L, base in (('W', 10000), ('Y', 20000)):
        assert ws[f'{L}205'].value is None
        for r in range(205, 1005):
            c_ = ws[f'{L}{r}']
            c_.value = f'=IFERROR(INDEX(档案名称,MATCH({base}+ROW()-204,档案新名号,0))&"","")'
            like(c_, ws['G5']); c_.alignment = Alignment(horizontal='center', vertical='center')
    ws['W3'].value = '四、客户（200 家以后自动从往来档案带）'
    ws['Y3'].value = '五、供应商（200 家以后自动从往来档案带）'
    # 数据录入
    ws = wb[ZJ]
    tb = ws.tables['CashEntries']
    last = int(tb.ref.split(':')[1].lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ'))
    assert ws['Y4'].value == '保留1' and ws['Z4'].value == '保留2' and ws['Y5'].value is None

    def fy(r):
        g = f'INDEX(项目往来码,$Z{r})'
        def m(code, cell, miss):
            return f'IF({cell}="",{miss},IFERROR(MATCH("{code}|"&$C{r}&"|"&TRIM({cell}),档案键,0)-1,{miss}))'
        return (f'IF(OR($Z{r}=0,$U{r}=0),0,IF({g}=1,{m(1, f"$J{r}", -1)},IF({g}=2,{m(2, f"$K{r}", -2)},'
                f'IF({g}=3,IF($P{r}="",-3,IFERROR(100000+MATCH(TRIM($P{r}),贷款编号表,0)-1,-3)),0))))')
    def fz(r):
        return f'IF($V{r}=0,0,IFERROR(MATCH(INDEX(类别预算项目,$V{r}),预算项目表,0),0))'
    for r in range(5, last + 1):
        ws[f'Y{r}'].value = '=' + fy(r)
        ws[f'Z{r}'].value = '=' + fz(r)
        for L in 'YZ':
            like(ws[f'{L}{r}'], ws[f'X{r}'])
    for L, nm, fn in (('Y', '往来序', fy), ('Z', '预算项目序', fz)):
        ws[f'{L}4'].value = nm
        tc = tb.tableColumns[ord(L) - 65]
        tc.name = nm
        tc.calculatedColumnFormula = TableFormula(attr_text=fn(5))
    for L, code in (('J', -1), ('K', -2), ('P', -3)):
        ws.conditional_formatting.add(f'{L}5:{L}{last}', FormulaRule(formula=[f'$Y5={code}'], fill=ORG))
    dv = DataValidation(type='list', formula1='贷款编号表', allow_blank=True, showErrorMessage=False); dv.add(f'P5:P{BOUND_ZJ + 4}'); ws.add_data_validation(dv)
    ws['A2'].value = ws['A2'].value + ' 收货款选客户、付货款选供应商（要先在【往来档案】有）；借款、还款、付利息，备注写贷款编号；变橙色＝没对上，应收应付不会冲减。'
    # 票据台帐
    ws = wb[PJ]
    tb = ws.tables['BillEntries']
    last = int(tb.ref.split(':')[1].lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ'))
    def pay(r, cell):
        return f'IF({cell}="",-2,IFERROR(MATCH("2|"&$B{r}&"|"&TRIM({cell}),档案键,0)-1,-2))'
    extra = [('AD', '收票往来序', lambda r: f'IF($W{r}<>1,0,IF($L{r}="",-1,IFERROR(MATCH("1|"&$B{r}&"|"&TRIM($L{r}),档案键,0)-1,-1)))'),
             ('AE', '付票往来序', lambda r: f'IF($W{r}=2,{pay(r, f"$L{r}")},IF(AND($W{r}=1,$Y{r}=1),{pay(r, f"$O{r}")},0))'),
             ('AF', '公司清单序', lambda r: f'IF($B{r}="",0,IFERROR(MATCH($B{r},公司表,0),0))'),
             ('AG', '平台码', lambda r: f'IF(ISNUMBER(SEARCH("平台",$F{r})),2,1)')]
    for L, nm, fn in extra:
        assert ws[f'{L}4'].value is None
        ws[f'{L}4'].value = nm; like(ws[f'{L}4'], ws['AC4'])
        ws.column_dimensions[L].width = 10; ws.column_dimensions[L].hidden = True
        for r in range(5, last + 1):
            ws[f'{L}{r}'].value = '=' + fn(r); like(ws[f'{L}{r}'], ws[f'AC{r}'])
        tc = TableColumn(id=len(tb.tableColumns) + 1, name=nm, calculatedColumnFormula=TableFormula(attr_text=fn(5)))
        tb.tableColumns.append(tc)
    tb.ref = f'A4:AG{last}'; tb.autoFilter.ref = tb.ref
    for dv in ws.data_validations.dataValidation:
        if dv.formula1 == '"银行承兑汇票,商业承兑汇票"':
            dv.formula1 = '"银行承兑汇票,商业承兑汇票,平台票据"'
    ws.conditional_formatting.add(f'L5:L{last}', FormulaRule(formula=['OR($AD5=-1,AND($W5=2,$AE5=-2))'], fill=ORG))
    ws.conditional_formatting.add(f'O5:O{last}', FormulaRule(formula=['AND($W5=1,$AE5=-2)'], fill=ORG))


def link_rows(wb):
    ws = wb[LK]
    ws['C11'].value, ws['D11'].value, ws['E11'].value, ws['F11'].value = '新登记表', '最后有效行', '取数上限', '剩余行数'
    ws['G11'].value, ws['H11'].value = '红字行数', '有内容的行数'
    for s, r in LK_ROW.items():
        ws[f'C{r}'].value = s
        ws[f'D{r}'].value = f'=MAX(4,{col(s, "row")})'
        ws[f'E{r}'].value = f'={SM}!$B${SM_CAP[s]}'
        ws[f'F{r}'].value = f'=E{r}+4-D{r}'
        k = COL[s]['chk']
        ws[f'G{r}'].value = f'=COUNTIF({s}!${k}$4:${k}${BOUND[s] + 4},"※*")'
        ws[f'H{r}'].value = f'=SUM({col(s, "has")})'


def guide(wb, laid):
    ws = wb[SM]
    assert ws['A55'].value and ws['A57'].value is None
    def like(dst, src):
        dst.font, dst.fill, dst.border, dst.alignment = (copy.copy(getattr(src, a)) for a in ('font', 'fill', 'border', 'alignment'))
    r = 57
    def sec(t):
        nonlocal r
        for L in 'ABC':
            like(ws[f'{L}{r}'], ws['A40'])
        ws[f'A{r}'].value = t; ws.row_dimensions[r].height = 24; ws.merge_cells(f'A{r}:C{r}'); r += 1
    def line(a, b, t, edit=False):
        nonlocal r
        like(ws[f'A{r}'], ws['A41']); like(ws[f'B{r}'], ws['B43'] if edit else ws['B41']); like(ws[f'C{r}'], ws['C41'])
        ws[f'A{r}'].value, ws[f'B{r}'].value, ws[f'C{r}'].value = a, b, t
        for L in 'ABC':
            ws[f'{L}{r}'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        n = max(1, -(-sum(2 if ord(x) > 127 else 1 for x in t) // 88))
        ws.row_dimensions[r].height = max(20, 15 * n + 5); r += 1
    sec('七、应收应付、资金预算、融资贷款（第 4 本：A092-4_往来预算融资）')
    line('一共几本', '资金录入 ＋ 3 本报表', '平时只开资金录入本。资金汇总、账户明细跟以前一样；要看应收应付、滚动预算、短期预算、贷款利息，打开 A092-4_往来预算融资，提示更新链接时选更新。第 4 本只连资金录入本。')
    line('第一次用', '先设三个地方', '【基础资料】V 栏：每个收/支类别选预算项目（已预填，橙色＝还没选），S 栏：不进预算的公司写「否」；【预算设置】：往来启用日一定要填；【往来档案】：每个主体跟每个客户、供应商一行。')
    line('每个月（部门）', '填《部门提报模板》', '应收提报、应付提报、费用提报三张，部门填自己那几张。栏位跟录入本完全一样，右边会提示哪里填错，改到没有红字再交。')
    line('每个月（财务）', '整块复制、贴成数值', '从模板 B 栏选到备注（应付到付款单编码），复制；在录入本同名的登记表、第一个空白行的 B 栏，用「选择性粘贴－数值」。不要盖到灰色栏。贴完看第 3 行有没有红字。')
    line('应收应付怎么冲', '不用再登一次', '收货款：【数据录入】类别选销售回款、选客户；付货款：类别选供应商、选供应商。收到承兑：【票据台帐】前手写客户；背书付款：背书给写供应商。同一个主体、同一家单位，自动先冲最早到期的，部分收付也可以。')
    line('没收到、要改日子', '改「预计回款日」', '直接在那一行改日期，预算跟着移到那个月；写「不计」＝预算先不算。应付写「暂缓」＝不排付款。逾期又没改日子的，预算当成这个月月底收（付）。')
    line('预估', '数据类型选「预估」', '还没对账、还没开票的预计回款（付款）。报表只用每个事业部最近一次提报的；同一家同一个货款月份有了正式应收，预估自动不算。')
    line('费用预算', '每个月重新报', '每个中心用最近一次提报的月份那一批，旧的留着不会重复算。当月逐笔报，后面几个月可以一个项目报一行合计。设备跟原来的滚动预算一样算在各项费用里，下面单独列一行；要改算进货款，去【预算设置】C 栏改「设备」的概况行。')
    line('减少、暂不排的货款', '也写在费用预算', '费用项目选「供应商货款」，金额写负数（例如 -80000000），备注写原因；滚动预算单独一行「货款调整」。')
    line('贷款', '贷款台账＋还款计划', '一笔一行。借款、还款、付息在【数据录入】照样记，备注写贷款编号，余额自动减。信用证、受托支付没有经过账户的，要在流水记一进一出两行，应付才会冲掉。')
    sec('八、新登记表的预留行数、取数上限、扩充')
    for s in (DA, AR, AP, FY, LN, JH):
        SM_CAP[s] = r
        what = {DA: '一个主体＋一家单位一行', AR: '照 12 月的量一年约 4,200 行（含预估）', AP: '照 12 月的量一年约 10,800 行（每月新增约 490、预估约 410）', FY: '照 12 月的量一次提报约 1,500 行，旧预估删掉的话一年约 6,800 行', LN: '一笔贷款一行', JH: '一期一行'}[s]
        line(f'{s} 取数上限', CAP[s], f'录入本预留第 5–{4 + laid[s]} 行（{laid[s]} 行，已铺好公式），{what}。左边是第 4 本最多取多少行；取数表扩充以后才改这个数。跨年不清零。', edit=True)
    line('行不够了（录入本）', '复制最后一行空白整行', '点左边行号选最后那一行空白整行，复制，往下选要加的行数粘贴；公式、下拉、隐藏栏都会带过去。永远留一行空白给下次复制。要粘贴一大块资料时，先把空白行加够。')
    line('插行、删行', '整行操作', '插行：复制一行空白整行，在目标行号右击「插入复制的单元格」；删行：选整行删除。录入本插删行时，把其他三本关掉。往来档案、贷款台账也可以插删，编号会自动跟着变。')
    line('取数表扩充（第 4 本）', '剩 10% 时会提醒', '先备份。在第 4 本取消隐藏对应的取数表（取_应收、取_应付、取_费用、取_档案、取_贷款、取_计划、取_流水、取_票据），复制最后一行整行往下粘贴要加的行数，重新隐藏，再把上面的上限改成新的行数。流水、票据的上限用第 43、44 行那两格。')
    line('扩充的边界', '上限的 4 倍', f'名称和公式的范围都预留到上限的 4 倍（流水 80,000 行、应付 {BOUND[AP]:,} 行），扩充到这个范围内不用改任何公式。')
    line('旧预估可以删', '省行数', '换过新提报以后，旧的预估报表已经不用了，可以整行删：应收、应付登记里提报月份较早的「预估」行；费用预算里提报月份较早、而且预算期间比提报月份晚的行。正式的应收应付、每个月当月的费用不要删。删了以后回头看旧月份，当时排的预估就没有了，实际数不受影响。')
    line('跨年度', '接着记', '不用清空、不用换新表。第 4 本首页选预算月份，想看哪个月就选哪个月；以前月份的数按当时的截止日期重新算。')


def extend(src, laid=None):
    """src：用户的 A092-1；回传加好的工作簿（没有资料）"""
    laid = {**LAID, **(laid or {})}
    wb = load_workbook(src, rich_text=True)
    assert wb.sheetnames == OLD_ENTRY + [LK], wb.sheetnames
    names(wb)
    old_sheets(wb)
    guide(wb, laid)
    pos = len(OLD_ENTRY)
    for i, s in enumerate((DA, AR, AP, FY, LN, JH)):
        register(wb, s, laid[s], pos + i)
    settings(wb, pos + 6)
    link_rows(wb)
    assert wb.sheetnames == ENTRY_SHEETS, wb.sheetnames
    return wb


if __name__ == '__main__':
    import sys
    w = extend(sys.argv[1])
    w.save(sys.argv[2])
    print('ok')
