"""A092 部门提报模板：应收提报、应付提报、费用提报三张，栏位、顺序跟录入本的登记表一样（B 栏起整块复制过去）。
不连任何档案；右边「核对」当场提示哪里填错。清单（公司、事业部、费用项目）由财务维护，跟录入本一致。
usage: dept4.py <输出.xlsx> [公司名称,逗号分开]"""
import os
import sys
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableColumn, TableFormula, TableStyleInfo
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ext1 import AMB, BOX, DUEF, F_AUTO, F_HEAD, F_IN, F_NOTE, FN, LEFT, MONEY, RED, body, dat, head, mon, nest, title
from lay4 import *

T = {AR: '应收提报', AP: '应付提报', FY: '费用提报'}
ROWS = {AR: 400, AP: 1000, FY: 600}                 # 预先铺好公式的行数
MAXR = 6000                                          # 合计、下拉的外缘
COMPANIES = ['广东力王', '湖南力王', '广东铭磁', '湖北铭磁', '惠州力凯', '创盛鑫']
SHUOMING, QD = '填写说明', '清单'
XM_OUT = {'销售回款', '贷款本金', '贷款利息', '贷款提款', '票据兑付', '票据贴现/托收'}
NOTE = {AR: ('应收提报  ｜  每家客户、每个货款月份一行', '已经对账、开票的，数据类型空着（＝应收）；还没对账的预计回款选「预估」。黄色填写，灰色自动。红字（※）改完再交。'),
        AP: ('应付提报  ｜  每张发票（或每家供应商每个货款月份）一行', '已经到票、对账的，数据类型空着（＝应付）；以后几个月估的选「预估」。黄色填写，灰色自动。红字（※）改完再交。'),
        FY: ('费用提报  ｜  本月逐笔报，后面四个月可以一个项目报一行合计', '每个月整批重报一次，财务只用最近一次。贷款本金、利息由财务的贷款台账算，不用报。黄色填写，灰色自动。红字（※）改完再交。')}


def fields(s):
    return [f for f in FIELDS[s] if f[3] != 'h'] + [('mi', '归到哪个月', 9, 'h'), ('ok', '有效金额', 13, 'h')]


def cols(s):
    return {f[0]: CL(i + 1) for i, f in enumerate(fields(s))}


def fml(s, r):
    C = cols(s)
    k = {a: f'${L}{r}' for a, L in C.items()}
    up = {a: f'${L}$4:${L}{r}' for a, L in C.items()}
    first, last = ('lx', 'bz' if s == AR else 'fk') if s != FY else ('qj', 'bz')
    has = f'COUNTA({k[first]}:{k[last]})=0' if s != FY else f'COUNTA({k["qj"]}:{k["pay"]})=0'
    f = {'no': f'IF({has},"",ROW()-ROW($A$4))', 'tb': f'IF({has},"",IF(提报月份="","",提报月份))'}
    inlist = lambda x, n: f'ISNA(MATCH({x},{n},0))'
    if s != FY:
        who, act = ('客户', '应收') if s == AR else ('供应商', '应付')
        due, exp = dat(k['due']), dat(k['exp'])
        f['chk'] = f'IF({has},"",' + nest([
            ('提报月份=""', '※先在【填写说明】填提报月份'),
            (f'AND({k["lx"]}<>"",{k["lx"]}<>"{act}",{k["lx"]}<>"预估")', f'※数据类型只能是：{act}、预估（空着＝{act}）'),
            (inlist(k['bu'], '清单中心'), '※事业部没填，或不在清单里'), (inlist(k['co'], '清单公司'), '※单位主体没填，或不在清单里'),
            (f'TRIM({k["nm"]})=""', f'※没填{who}名称'), (f'NOT(ISNUMBER({k["amt"]}))', '※金额没填，或者不是数字'),
            (f'AND({k["lx"]}<>"预估",{mon(k["hm"])}=0)', '※货款月份要写成 202612 这样的 6 位数'),
            (f'AND({k["hm"]}<>"",{mon(k["hm"])}=0)', '※货款月份要写成 202612 这样的 6 位数'),
            (f'{due}=0', '※到期日没填或不对：写日期或 202612（＝月底）'),
            (f'AND({k["exp"]}<>"",{k["exp"]}<>"不计",{k["exp"]}<>"暂缓",{exp}=0)', '※预计日期不对：写日期，或写「不计」'),
            (f'IF(COUNTA(清单{who})=0,FALSE,{inlist("TRIM(" + k["nm"] + ")", "清单" + who)})', f'△清单没有这家{who}：写错了或是新{who}'),
            (f'IF(COUNTIFS({up["co"]},{k["co"]},{up["amt"]},{k["amt"]},{up["hm"]},{k["hm"]}&"",{up["due"]},{k["due"]}&"")>1,SUMPRODUCT(({up["nm"]}={k["nm"]})*({up["co"]}={k["co"]})*({up["amt"]}={k["amt"]})*({up["hm"]}&""={k["hm"]}&"")*({up["due"]}&""={k["due"]}&"")*({up["dh"]}&""={k["dh"]}&""))>1,FALSE)',
             '△跟上面一行一样，核一下是不是填了两次'),
            (f'{k["amt"]}<0', f'△负数＝扣款、退货，会抵减这家的{act}')], '"✓"') + ')'
        when = f'IF({k["exp"]}="",{due},{exp})'
        f['mi'] = f'IF(OR({k["chk"]}="",LEFT({k["chk"]},1)="※"),0,IF(OR({k["exp"]}="不计",{k["exp"]}="暂缓"),-1,MAX(提报月序,YEAR({when})*12+MONTH({when}))))'
    else:
        f['chk'] = f'IF({has},"",' + nest([
            ('提报月份=""', '※先在【填写说明】填提报月份'), (f'{mon(k["qj"])}=0', '※预算期间要写成 202612 这样的 6 位数'),
            (f'{mon(k["qj"])}<提报月序', '※预算期间比提报月份早，过去的月份不用报'),
            (inlist(k['bu'], '清单中心'), '※事业部/中心没填，或不在清单里'), (inlist(k['co'], '清单公司'), '※付款主体没填，或不在清单里'),
            (inlist(k['xm'], '清单费用项目'), '※费用项目没填，或不在清单里'), (f'NOT(ISNUMBER({k["amt"]}))', '※金额没填，或者不是数字'),
            (f'IF({k["pay"]}="",FALSE,{dat(k["pay"])}=0)', '※预计付款日不对：写日期，或者空着'),
            (f'IF({k["pay"]}="",FALSE,YEAR({dat(k["pay"])})*12+MONTH({dat(k["pay"])})<>{mon(k["qj"])})', '△付款日不在预算期间那个月，按预算期间算'),
            (f'IF(COUNTIFS({up["co"]},{k["co"]},{up["xm"]},{k["xm"]},{up["amt"]},{k["amt"]},{up["qj"]},{k["qj"]})>1,SUMPRODUCT(({up["co"]}={k["co"]})*({up["bu"]}={k["bu"]})*({up["xm"]}={k["xm"]})*({up["amt"]}={k["amt"]})*({up["qj"]}={k["qj"]})*({up["sk"]}&""={k["sk"]}&"")*({up["zy"]}&""={k["zy"]}&"")*({up["dz"]}&""={k["dz"]}&""))>1,FALSE)',
             '△跟上面一行一样，核一下是不是填了两次'),
            (f'{k["amt"]}<0', '△负数＝减少预算，备注写原因')], '"✓"') + ')'
        f['mi'] = f'IF(OR({k["chk"]}="",LEFT({k["chk"]},1)="※"),0,{mon(k["qj"])})'
        f['tr'], f['bm'] = f'IF({has},"",提报人&"")', f'IF({has},"",提报部门&"")'
    f['ok'] = f'IF({k["mi"]}=0,0,ROUND({k["amt"]},2))'
    return f


FMT = {'amt': MONEY, 'due': DUEF, 'exp': DUEF, 'pay': DUEF, 'dh': '@', 'fk': '@'}


def table(wb, s):
    ws = wb.create_sheet(T[s])
    fs, C = fields(s), cols(s)
    vis = sum(1 for f in fs if f[3] != 'h')
    title(ws, *NOTE[s], vis)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = {AR: 'FF2E7D32', AP: 'FFC55A11', FY: 'FF1F4E79'}[s]
    must = {'nm', 'co', 'bu', 'amt', 'hm', 'due', 'qj', 'xm'}
    for i, (key, name, w, kind) in enumerate(fs, 1):
        name = name.replace(' ★', '')
        head(ws.cell(4, i), name + (' ★' if key in must else ''))
        ws.column_dimensions[CL(i)].width = w
        ws.column_dimensions[CL(i)].hidden = kind == 'h'
    ws.row_dimensions[4].height, ws.row_dimensions[3].height = 32, 32
    auto = {'no', 'tb', 'chk', 'mi', 'ok'}
    pre = {'tr', 'bm'}
    end = R0 + ROWS[s] - 1
    def cap(a, v, fmt=None, strong=True):
        c_ = ws[a]; c_.value = v; c_.border = BOX; c_.fill = F_AUTO if strong else PatternFill('solid', fgColor='FFFFF2CC')
        c_.font = Font(name=FN, size=9, bold=True, color='FFC00000' if strong else 'FF404040'); c_.alignment = Alignment(horizontal='left' if strong else 'center', vertical='center')
        if fmt:
            c_.number_format = fmt
    rng = lambda key: f'${C[key]}$4:${C[key]}${MAXR}'
    amtc, chkc = C['amt'], C['chk']
    cap('B3', '有效合计', strong=False); ws.merge_cells('C3:D3'); cap('C3', f'=SUM({rng("ok")})', MONEY); ws['D3'].border = BOX
    cap('E3', '填了几行', strong=False); cap('F3', f'=COUNT({rng("no")})&" 行"')
    cap(f'{amtc}3', f'=IF(COUNTIF({rng("chk")},"※*")=0,"没有红字","红字 "&COUNTIF({rng("chk")},"※*")&" 行")')
    cap(f'{chkc}3', f'="铺好公式的还剩 "&{end}-MAX(ROW($A$4),IF(COUNT({rng("no")})=0,0,MAX({rng("no")})+ROW($A$4)))&" 行；不够就复制最后一行空白整行往下贴"')
    ws[f'{chkc}3'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    for r in range(R0, end + 1):
        fr = fml(s, r)
        for i, (key, name, w, kind) in enumerate(fs, 1):
            c_ = ws.cell(r, i)
            if key in auto or key in pre:
                c_.value = '=' + fr[key]
            body(c_, 'i' if key in pre or key not in auto else ('h' if kind == 'h' else 'a'), FMT.get(key), 'left' if key in LEFT else ('right' if key == 'amt' else 'center'))
    f0 = fml(s, R0)
    tb = Table(displayName={AR: 'DeptAr', AP: 'DeptAp', FY: 'DeptCost'}[s], name={AR: 'DeptAr', AP: 'DeptAp', FY: 'DeptCost'}[s], ref=f'A4:{CL(len(fs))}{end}')
    tb.autoFilter = AutoFilter(ref=tb.ref); tb.tableColumns = []
    for i, (key, name, w, kind) in enumerate(fs, 1):
        tc = TableColumn(id=i, name=ws.cell(4, i).value)
        if key in auto or key in pre:
            tc.calculatedColumnFormula = TableFormula(attr_text=f0[key])
        tb.tableColumns.append(tc)
    tb.tableStyleInfo = TableStyleInfo(name=None, showRowStripes=False)
    ws.add_table(tb)
    act = '应收' if s == AR else '应付'
    L = {'bu': '清单中心', 'co': '清单公司', 'fs': '清单收付方式'}
    L.update({'xm': '清单费用项目'} if s == FY else {'lx': f'"{act},预估"', 'nm': '清单客户' if s == AR else '清单供应商'})
    for key, src in L.items():
        hard = key in ('bu', 'co', 'xm', 'lx')
        dv = DataValidation(type='list', formula1=src, allow_blank=True, showErrorMessage=hard, errorTitle='不在清单里', error='请从下拉选。清单里没有的，先告诉财务加。')
        dv.add(f'{C[key]}{R0}:{C[key]}{MAXR}'); ws.add_data_validation(dv)
    ref = f'{chkc}{R0}:{chkc}{end}'
    ws.conditional_formatting.add(ref, FormulaRule(formula=[f'LEFT(${chkc}{R0},1)="※"'], fill=RED, font=Font(color='FFC00000')))
    ws.conditional_formatting.add(ref, FormulaRule(formula=[f'LEFT(${chkc}{R0},1)="△"'], fill=AMB, font=Font(color='FF8B5E00')))
    ws.freeze_panes = 'G5'
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.print_title_rows = '1:4'


def lists(wb, companies):
    ws = wb.create_sheet(QD)
    title(ws, '清单（财务维护，部门不要改）', '前五栏要跟录入本【基础资料】【预算设置】一样。客户、供应商可以把录入本【往来档案】的名称贴进来，部门就能从下拉选、写错名字会提示；空着就不查。', 7)
    ws.sheet_view.showGridLines = False; ws.sheet_properties.tabColor = 'FF7F7F7F'
    # (表头, 名称, 栏宽, 最多几行, 内容)
    X = [('单位主体', '清单公司', 16, 20, companies), ('事业部 / 中心', '清单中心', 16, 20, BU), ('费用项目', '清单费用项目', 18, 40, [x[0] for x in XM if x[0] not in XM_OUT]),
         ('收付方式', '清单收付方式', 14, 10, FS), None, ('客户名称', '清单客户', 38, 1000, []), ('供应商名称', '清单供应商', 38, 3000, [])]
    for i, x in enumerate(X, 1):
        L = CL(i)
        if not x:
            ws.column_dimensions[L].width = 3
            continue
        head(ws[f'{L}4'], x[0]); ws.column_dimensions[L].width = x[2]
        for r in range(R0, R0 + min(x[3], 40)):
            v = x[4][r - R0] if r - R0 < len(x[4]) else None
            body(ws[f'{L}{r}'], 'i', None, 'left'); ws[f'{L}{r}'].value = v
        wb.defined_names[x[1]] = DefinedName(x[1], attr_text=f'{QD}!${L}$5:${L}${4 + x[3]}')
    ws.row_dimensions[4].height = 26
    ws.freeze_panes = 'A5'


def cover(wb):
    ws = wb.create_sheet(SHUOMING, 0)
    title(ws, '资金预算提报模板', '每个月交一次：先填下面黄格，再填自己部门要报的那几张表，核对栏没有红字再交给财务。表的格式、栏位不要改。', 8)
    ws.sheet_view.showGridLines = False; ws.sheet_properties.tabColor = 'FF1F3864'
    for L, w in zip('ABCDEFGH', (16, 18, 18, 18, 18, 18, 18, 18)):
        ws.column_dimensions[L].width = w
    def lab(a, t):
        c_ = ws[a]; c_.value = t; c_.font = Font(name=FN, size=10, bold=True); c_.fill = F_AUTO; c_.border = BOX; c_.alignment = Alignment(horizontal='center', vertical='center')
    for r, t, n, note in ((4, '提报月份 ★', '提报月份', '写 202701 这样的 6 位数：这次预算的第一个月'), (5, '提报部门 ★', '提报部门', '例如：新能源事业部'), (6, '提报人 ★', '提报人', '')):
        lab(f'A{r}', t); body(ws[f'B{r}'], 'i', None, 'center'); ws[f'B{r}'].font = Font(name=FN, size=11, bold=True)
        wb.defined_names[n] = DefinedName(n, attr_text=f'{SHUOMING}!$B${r}')
        ws[f'C{r}'].value = note; ws[f'C{r}'].font = Font(name=FN, size=9, color='FF7F7F7F'); ws[f'C{r}'].alignment = Alignment(vertical='center'); ws.row_dimensions[r].height = 24
    ws['H4'].value = f'=IF($B$4="",0,{mon("$B$4")})'; ws['H4'].font = Font(name=FN, size=9, color='FFFFFFFF'); ws['H4'].number_format = ';;;'
    wb.defined_names['提报月序'] = DefinedName('提报月序', attr_text=f'{SHUOMING}!$H$4')
    head(ws['A8'], '填报汇总（自动，交之前跟自己的底稿核一下）', size=11); ws.merge_cells('A8:H8'); ws.row_dimensions[8].height = 24
    for i, t in enumerate(('报表', '有效合计', *[f'm{j}' for j in range(5)], '更后面、不计'), 1):
        c_ = ws.cell(9, i)
        if t[0] == 'm':
            j = int(t[1])
            head(c_, f'=IF(提报月序=0,"第 {j + 1} 个月",INT((提报月序+{j}-1)/12)*100+MOD(提报月序+{j}-1,12)+1)')
        else:
            head(c_, t)
    for i, s in enumerate((AR, AP, FY)):
        r = 10 + i
        C = cols(s); q = lambda key: f'{T[s]}!${C[key]}$4:${C[key]}${MAXR}'
        lab(f'A{r}', T[s])
        for j in range(7):
            c_ = ws.cell(r, 2 + j)
            c_.value = f'=SUM({q("ok")})' if j == 0 else (f'=IF(提报月序=0,0,SUMIFS({q("ok")},{q("mi")},提报月序+{j - 1}))' if j < 6 else f'=ROUND(B{r}-SUM(C{r}:G{r}),2)')
            body(c_, 'a', '#,##0.00;[Red]-#,##0.00;"-"', 'right')
        ws.row_dimensions[r].height = 22
    lab('A13', '能不能交')
    ws.merge_cells('B13:H13')
    n = '+'.join(f'COUNTIF({T[s]}!${cols(s)["chk"]}$4:${cols(s)["chk"]}${MAXR},"※*")' for s in (AR, AP, FY))
    m = '+'.join(f'COUNTIF({T[s]}!${cols(s)["chk"]}$4:${cols(s)["chk"]}${MAXR},"△*")' for s in (AR, AP, FY))
    k = '+'.join(f'COUNT({T[s]}!$A$4:$A${MAXR})' for s in (AR, AP, FY))
    ws['B13'].value = (f'=IF(OR(提报月序=0,提报部门="",提报人=""),"※ 上面三个黄格要填",IF({k}=0,"还没填资料",IF({n}>0,"※ 还有 "&({n})&" 行红字，改好再交",'
                       f'IF({m}>0,"✓ 可以交。有 "&({m})&" 行黄色提示，看一下是不是对的","✓ 可以交"))))')
    ws['B13'].font = Font(name=FN, size=11, bold=True, color='FF2E7D32'); ws['B13'].alignment = Alignment(horizontal='left', vertical='center'); ws.row_dimensions[13].height = 26
    ws.conditional_formatting.add('B13', FormulaRule(formula=['LEFT($B$13,1)="※"'], fill=RED, font=Font(color='FFC00000', bold=True)))
    r = 15
    def sec(t):
        nonlocal r
        head(ws[f'A{r}'], t, size=11); ws.merge_cells(f'A{r}:H{r}'); ws[f'A{r}'].alignment = Alignment(horizontal='left', vertical='center'); ws.row_dimensions[r].height = 24; r += 1
    def line(a, t):
        nonlocal r
        lab(f'A{r}', a); c_ = ws[f'B{r}']; c_.value = t; c_.font = Font(name=FN, size=10); c_.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True); ws.merge_cells(f'B{r}:H{r}')
        ws.row_dimensions[r].height = max(21, 16 * -(-sum(2 if ord(x) > 127 else 1 for x in t) // 122) + 5); r += 1
    sec('哪个部门填哪张')
    line('应收提报', '各事业部（消费类、新能源、LED…）：当月要回的、逾期没回的、后面四个月预计回的，都在这一张，不用分表。')
    line('应付提报', '各事业部采购：到期没付的、本月要付的、后面四个月预计付的，都在这一张。')
    line('费用提报', '各中心、各事业部：工资、社保、税金、房租水电、报销、设备、基建…。本月逐笔报，后面四个月可以一个项目、一个主体报一行合计。')
    sec('怎么填')
    line('月份', '写 202612 这样的 6 位数。到期日、预计日期：知道哪天就写日期，只知道哪个月就写 202701（＝那个月月底）。')
    line('正式 / 预估', '数据类型空着＝正式（已经对账、有发票）；还没对账、估的选「预估」，货款月份可以空着，到期日写预计收付的月份。')
    line('只报新的', '正式的应收、应付报过一次就在财务的登记表里，收付款以后自动减，下个月不用再报；只报新增的。预计日期变了，告诉财务改那一行，或把那一行单独列给财务。预估每个月整批重报。')
    line('费用整批重报', '费用每个月从本月到后面四个月整批重报一次，财务只用最近一次的。')
    line('扣款、退货', '金额写负数，备注写原因。')
    line('暂不收付', '预计日期写「不计」（应付也可以写「暂缓」）：登记，但是先不排进预算。')
    line('名称', '客户、供应商写营业执照上的全称，前后不要空格；不要把两家写在一格，也不要写「其中：」这类说明，说明写在备注。')
    line('行不够', '点左边行号，选最后一行空白整行，复制，往下选要加的行数粘贴。中间可以插行、删行。从别的表贴过来，用「选择性粘贴－数值」。')
    sec('财务怎么收')
    line('贴进录入本', '从 B 栏（提报月份）选到「备注」（应付到「付款单编码」），复制；在 A092-1_资金录入 同名的登记表（应收登记、应付登记、费用预算）第一个空白行的 B 栏，「选择性粘贴－数值」。再核对录入本第 3 行的合计加了多少，跟上面填报汇总一样。')
    line('新单位', '新的客户、供应商先在录入本【往来档案】加一行，不然那几行会是红字、不算进报表。')
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True


def make(companies=None):
    wb = Workbook(); wb.remove(wb.active)
    for s in (AR, AP, FY):
        table(wb, s)
    lists(wb, companies or COMPANIES)
    cover(wb)
    wb.active = 0
    return wb


if __name__ == '__main__':
    from build4 import calc, check, recalc
    from inject import inject
    from openpyxl import load_workbook
    from shared import share
    out = sys.argv[1]
    wb = make(sys.argv[2].split(',') if len(sys.argv) > 2 else None)
    calc(wb, False); wb.save(out)
    from build4 import unhide
    unhide(wb); wb.save(out + '.calc.xlsx')
    print(recalc(out + '.calc.xlsx'))
    v = load_workbook(out + '.calc.xlsx', data_only=True)
    inject(out, v, v.sheetnames); os.remove(out + '.calc.xlsx')
    share(out)
    print(os.path.getsize(out) / 1e6, 'MB', check(out))
