"""第 4 本看得见的报表。所有数都从取数表和底稿来，不直接连录入本。"""
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from ext1 import FN, THIN, BOX, F_IN, F_AUTO, F_HEAD, F_TITLE, F_NOTE, RED, AMB, DATEF, MONEY, head
from lay4 import *

VIEWS = ['首页', '资金概况', '滚动预算', '短期预算', '应收汇总', '应付汇总', '应收明细', '应付明细', '往来对账单', '费用预算表', '融资贷款表', '资金余额表', '预算说明']
N_HZ = {1: 500, 2: 1500}                   # 汇总表列几行
N_MX = {1: 1000, 2: 3500}                  # 明细表列几行
N_DZ = 400                                 # 对账单
N_LN = 200
BLUE = '257DE0'
F_SUB = PatternFill('solid', fgColor='FFDDEBF7')
F_SEC = PatternFill('solid', fgColor='FFEAF1FB')
F_KPI = PatternFill('solid', fgColor='FFF7F9FC')
GRN = PatternFill('solid', bgColor='FFE2F0D9')
MON0 = '#,##0.00;[Red]-#,##0.00;"-"'
FT = {}


def ft(size=10, bold=False, color=None, u=None):
    k = (size, bold, color, u)
    if k not in FT:
        FT[k] = Font(name=FN, size=size, bold=bold, color=color, underline=u)
    return FT[k]


AL = {a: Alignment(horizontal=a, vertical='center', wrap_text=w) for a, w in (('left', False), ('right', False), ('center', False))}
ALW = Alignment(horizontal='left', vertical='center', wrap_text=True)
ALI = Alignment(horizontal='left', vertical='center', indent=2)


def put(ws, a, v, fmt=None, al='left', bold=False, fill=None, color=None, box=True, size=10):
    c_ = ws[a]
    c_.value = v
    c_.font = ft(size, bold, color)
    c_.alignment = al if isinstance(al, Alignment) else AL[al]
    if fmt:
        c_.number_format = fmt
    if fill:
        c_.fill = fill
    if box:
        c_.border = BOX
    return c_


def sheet(bk, name, text, sub, widths, tab='FF1F4E79', land=True):
    ws = bk.wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = tab
    n = len(widths)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[CL(i)].width = w
        ws.cell(1, i).fill = F_TITLE
        ws.cell(2, i).fill = F_NOTE
    ws['A1'].value = text
    ws['A1'].font = ft(15, True, 'FFFFFFFF'); ws['A1'].alignment = AL['left']
    ws['A2'].value = sub
    ws['A2'].font = ft(9, False, 'FF8B5E00'); ws['A2'].alignment = AL['left']
    ws.row_dimensions[1].height, ws.row_dimensions[2].height = 30, 22
    if name != '首页':
        c_ = ws.cell(1, n)
        c_.value = '← 首页'; c_.font = ft(10, True, 'FFFFFFFF', 'single'); c_.alignment = AL['right']
        c_.hyperlink = Hyperlink(ref=c_.coordinate, location="'首页'!A1", display='← 首页')
    ws.page_setup.orientation = 'landscape' if land else 'portrait'
    ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4; ws.page_margins.top = ws.page_margins.bottom = 0.5
    return ws


SUB = '="看 "&看谁&"　预算月份 "&TEXT(月初,"yyyy年m月")&"　实际算到 "&TEXT(截止日,"yyyy/mm/dd")&"'


def pick(ws, ref, src=None, fmt=None):
    c_ = ws[ref]
    c_.fill, c_.border, c_.font, c_.alignment = F_IN, BOX, ft(11, True), AL['center']
    if fmt:
        c_.number_format = fmt
    if src:
        dv = DataValidation(type='list', formula1=src, allow_blank=True, showErrorMessage=False); dv.add(ref); ws.add_data_validation(dv)


def lab(ws, ref, t):
    put(ws, ref, t, al='center', bold=True, fill=F_AUTO)


# ---------- 底稿第二部分：每个概况行的实际和预计 ----------
def calc2(bk):
    ws = bk.wb['_算']
    for k in range(N_CO):
        ws.cell(48, 3 + k).value = f'=INDEX(设_公司范围,{k + 1})'
    ws['A48'].value = '在范围'
    def rng(c0, r):
        return f'${CL(c0)}{r}:${CL(c0 + N_CO - 1)}{r}'
    flag = f'$C$48:${CL(2 + N_CO)}$48'
    ws['A99'].value = '预算项目 → 还要收付（第 0～4 个月）、本月已发生、本月预算'
    for i in range(N_XM):
        r, s = 100 + i, 50 + i
        ws[f'A{r}'].value = i + 1
        ws[f'C{r}'].value = f'=ROUND(SUMPRODUCT(({rng(45, s)}-{rng(24, s)})*{flag}),2)'
        for j in range(1, 5):
            ws.cell(r, 3 + j).value = f'=ROUND(SUMIF(费_qk,$A{r}*10+{j},费_v),2)'
        ws[f'H{r}'].value = f'=SUMPRODUCT({rng(24, s)}*{flag})'
        ws[f'I{r}'].value = f'=SUMPRODUCT({rng(3, s)}*{flag})'
    bk.name('算_项目还要', '_算!$C$100:$G$139'); bk.name('算_项目发生', '_算!$H$100:$H$139'); bk.name('算_项目预算', '_算!$I$100:$I$139')
    ws['A149'].value = '概况行 × 1～12 月：已发生（收入、支出都是正数）'
    for c_ in range(1, 17):
        r = 149 + c_
        ws[f'A{r}'].value = c_
        ws[f'B{r}'].value = (GK + ['跨公司调拨', '没归类'])[c_ - 1]
        sg = '' if c_ in (1, 2, 12, 14, 15, 16) else '-'
        for m in range(1, 13):
            f = f'{sg}SUMIF(流_nk,{c_ * 100 + m},流_ce)'
            q = lambda x: f'SUMIF(票_mq,{x * 100 + m},票_am)'
            f += {1: f'+SUMIF(票_mr,{m},票_am)-{q(5)}', 3: f'+{q(1)}', 14: f'-{q(2)}-{q(3)}-{q(4)}'}.get(c_, '')
            ws.cell(r, 2 + m).value = f'=ROUND({f},2)'
    bk.name('算_发生', '_算!$C$150:$N$165')
    ws['A167'].value = '本年净额（收入－支出）'
    ws['C167'].value = '=ROUND(SUMPRODUCT(算_发生*{1;1;-1;-1;-1;-1;-1;-1;-1;-1;-1;1;-1;1;1;1}),2)'
    bk.name('算_本年净额', '_算!$C$167')
    ws['A169'].value = '概况行 × 第 0～4 个月：还要收付'
    for c_ in range(1, 17):
        r = 169 + c_
        ws[f'A{r}'].value = c_
        for j in range(5):
            f = '0' if c_ > 14 else f'SUMIF(设_概况码,$A{r},INDEX(算_项目还要,0,{j + 1}))'
            f += {1: f'+SUMIFS(档_q{j},档_xz,1,档_fw,1)', 3: f'+SUMIFS(档_q{j},档_xz,2,档_fw,1)', 10: f'+SUM(贷_r{j})', 11: f'+SUM(贷_i{j})', 12: f'+SUM(贷_t{j})',
                  13: f'+SUMIF(票_yq,{j},票_am)'}.get(c_, '')
            ws.cell(r, 3 + j).value = f'=ROUND({f},2)'
    bk.name('算_还要', '_算!$C$170:$G$185')
    # 有应收、应付的事业部排成一串
    for i in range(N_BU):
        r = 25 + i
        ws[f'F{r}'].value = f'=N($F{r - 1})+IF(COUNTIFS(档_xz,1,档_fw,1,档_zx,$A{r},档_nz,1)+COUNTIFS(收_zx,$A{r},收_fw,1,收_rm,"<>0")>0,1,0)'
        ws[f'G{r}'].value = f'=N($G{r - 1})+IF(COUNTIFS(档_xz,2,档_fw,1,档_zx,$A{r},档_nz,1)+COUNTIFS(付_zx,$A{r},付_fw,1,付_rm,"<>0")>0,1,0)'
    ws['F24'].value, ws['G24'].value = '有应收的', '有应付的'
    bk.name('算_收中心', f'_算!$F$25:$F${24 + N_BU}'); bk.name('算_付中心', f'_算!$G$25:$G${24 + N_BU}')


# ---------- 首页 ----------
def home(bk):
    ws = sheet(bk, '首页', '往来款 · 资金预算 · 融资贷款', '只连【A092-1_资金录入】：录入本保存以后，打开这本，提示更新链接选「更新」。只在这里选年月、公司，不在报表里录数。',
               [2, 17, 17, 17, 17, 17, 17, 17, 2.5, 30, 13, 58])
    ws.sheet_properties.tabColor = 'FF1F3864'
    for a, t in (('B4', '先选（黄格）'), ('J4', '要处理的事')):
        head(ws[a], t, size=11)
    ws.merge_cells('B4:H4'); ws.merge_cells('J4:L4')
    for r, t, note in ((5, '预算月份', '写 202612 这样的 6 位数；空着＝最后一笔流水第二天所在的月份'), (6, '截止日期', '实际数算到哪一天；空着＝录到哪天算到哪天。选以前的月份，自动算到那个月月底'),
                       (7, '公司', '空着＝全部预算主体（【基础资料】S 栏写「否」的不算）')):
        lab(ws, f'B{r}', t); pick(ws, f'C{r}')
        put(ws, f'D{r}', note, color='FF7F7F7F', size=9); ws.merge_cells(f'D{r}:H{r}')
    ws['C6'].number_format = DATEF
    dv = DataValidation(type='list', formula1='设_公司名单', allow_blank=True, showErrorMessage=False); dv.add('C7'); ws.add_data_validation(dv)
    lab(ws, 'B8', '现在看的')
    put(ws, 'C8', '=TEXT(月初,"yyyy年m月")&"预算　实际算到 "&TEXT(截止日,"yyyy/mm/dd")&"　"&看谁', bold=True, color='FF1F4E79'); ws.merge_cells('C8:H8')
    R = ROLL
    K = [('现在的资金（现金＋票据）', '=截止现金+截止票据', '="其中票据 "&TEXT(截止票据,"#,##0")'), ('本月还要收', '=INDEX(算_还要,1,1)+INDEX(算_还要,2,1)+INDEX(算_还要,12,1)', '回款＋其他收入＋提款'),
         ('本月还要付', f'=滚动预算!$D${R["支出"]}+滚动预算!$D${R["还本"]}+滚动预算!$D${R["付息"]}+滚动预算!$D${R["兑付"]}', '货款＋费用＋还本付息＋票据兑付'), ('预计本月月末资金', f'=滚动预算!$E${R["期末"]}', f'=IF(滚动预算!$E${R["余缺"]}<0,"比最低备用金少 "&TEXT(-滚动预算!$E${R["余缺"]},"#,##0"),"够用")'),
         ('应收没收', '=SUMIFS(档_qm,档_xz,1,档_fw,1)', '="其中逾期 "&TEXT(SUMIFS(档_a1,档_xz,1,档_fw,1)+SUMIFS(档_a2,档_xz,1,档_fw,1)+SUMIFS(档_a3,档_xz,1,档_fw,1)+SUMIFS(档_a4,档_xz,1,档_fw,1),"#,##0")'),
         ('应付没付', '=SUMIFS(档_qm,档_xz,2,档_fw,1)', '="其中逾期 "&TEXT(SUMIFS(档_a1,档_xz,2,档_fw,1)+SUMIFS(档_a2,档_xz,2,档_fw,1)+SUMIFS(档_a3,档_xz,2,档_fw,1)+SUMIFS(档_a4,档_xz,2,档_fw,1),"#,##0")'),
         ('贷款余额', '=SUMIFS(贷_ye,贷_fw,1)', '="本月还本付息还要 "&TEXT(INDEX(算_还要,10,1)+INDEX(算_还要,11,1),"#,##0")'),
         ('没到期的应付票据', '=SUMIFS(票_am,票_yq,">=0")', '到期要从银行付')]
    for i, (t, f, n) in enumerate(K):
        r = 10 + (i // 3) * 3
        a, b = ('BC', 'DE', 'FG')[i % 3]
        for d, v, sz, bd, col in ((0, t, 9, False, 'FF595959'), (1, f, 14, True, 'FF1F3864'), (2, n, 9, False, 'FF7F7F7F')):
            put(ws, f'{a}{r + d}', v, '#,##0' if d == 1 else None, 'left', bd, F_KPI, col, box=False, size=sz)
            ws[f'{b}{r + d}'].fill = F_KPI
            ws.merge_cells(f'{a}{r + d}:{b}{r + d}')
            ws[f'{a}{r + d}'].border = Border(left=Side(style='medium', color='FF1F4E79'))
        ws.row_dimensions[r + 1].height = 24
    head(ws['B20'], '五个月预计', size=11); ws.merge_cells('B20:H20')
    for i, t in enumerate(('月份', '期初资金', '经营收入', '经营支出', '融资净额', '月末资金', '余（+）缺（-）')):
        head(ws.cell(21, 2 + i), t)
    for j in range(5):
        r, L = 22 + j, 'EFGHI'[j]
        put(ws, f'B{r}', f'=INDEX(算_月份,{j + 1})', '0"月"', 'center', True)
        for i, src in enumerate(R[k] for k in ('期初', '收入', '支出', '融资', '期末', '余缺')):
            put(ws, f'{CL(3 + i)}{r}', f'=滚动预算!${L}${src}', '#,##0;[Red]-#,##0;"-"', 'right', i > 3)
    ch = LineChart(); ch.style = 10                        # 折线：纵轴可以不从 0 起，柱图不行
    ch.title = '每个月月末预计资金（元）'; ch.legend = None
    ch.add_data(Reference(ws, min_col=7, min_row=21, max_row=26), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=22, max_row=26))
    s = ch.series[0]; s.smooth = False; s.graphicalProperties.line.solidFill = BLUE; s.graphicalProperties.line.width = 28000
    s.marker.symbol = 'circle'; s.marker.size = 8; s.marker.graphicalProperties = GraphicalProperties(solidFill=BLUE)
    s.dLbls = DataLabelList(); s.dLbls.position = 't'; s.dLbls.showVal = True; s.dLbls.numFmt = '#,##0'
    for a in ('showSerName', 'showCatName', 'showLegendKey', 'showPercent'):
        setattr(s.dLbls, a, False)
    ch.y_axis.numFmt = '#,##0'; ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=None); ch.y_axis.delete = False; ch.x_axis.delete = False
    from openpyxl.drawing.line import LineProperties
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill='E3E3E3'))
    ch.x_axis.numFmt = '0"月"'; ch.x_axis.tickLblPos = 'low'
    ch.height, ch.width = 7.6, 23.2
    ws.add_chart(ch, 'B28')
    # 右边：检查
    red = lambda s_: f'={bk.src(LK, "$G$" + str(LK_ROW[s_]))}'
    CH = [('往来启用日没填', '=IF(启用日=0,1,0)', '【预算设置】K5 没填，收付款就不会冲应收应付', 1),
          ('公司选错', '=IF(选公司序<0,1,0)', '首页的公司名称要从下拉选', 1),
          ('收款没对上客户（笔）', '=COUNTIFS(流_wl,-1,流_rq,">="&启用日)', '【数据录入】橙色客户格：没选，或【往来档案】没有这家', 1),
          ('付款没对上供应商（笔）', '=COUNTIFS(流_wl,-2,流_rq,">="&启用日)', '【数据录入】橙色供应商格：没选，或【往来档案】没有这家', 1),
          ('借款还款没写贷款编号（笔）', '=COUNTIFS(流_wl,-3,流_rq,">="&启用日)', '【数据录入】备注栏写贷款编号，贷款余额才会减', 1),
          ('流水没归类（笔）', '=COUNTIF(流_gk,16)', '【基础资料】这个收/支类别的 V 栏还没选预算项目', 1),
          ('票据没对上单位（张）', '=COUNTIFS(票_sw,-1,票_rq,">="&启用日)+COUNTIFS(票_fwl,-2,票_fx,1,票_qr,">="&启用日,票_qr,"<99999")+COUNTIFS(票_fwl,-2,票_fx,2,票_rq,">="&启用日)', '【票据台帐】橙色的前手、收款人、背书给：往来档案没有', 1),
          ('票据的公司不在清单（张）', '=COUNTIFS(票_co,0,票_am,">0")', '公司名称要跟【基础资料】公司清单一样，才算进资金', 1)]
    CH += [(f'{s_}红字（行）', red(s_), f'【{s_}】核对栏写 ※ 的行还没算进来，照提示改', 1) for s_ in (DA, AR, AP, FY, LN, JH)]
    CH += [('预计提款日过了还没提（笔）', '=COUNTIFS(贷_zt,1,贷_d0,"<="&截止日,贷_b0,">0")', '【贷款台账】改放款日，或把状态改成在贷，不然不算', 1),
           ('取数漏行（行）', '=' + '+'.join(f'IFERROR(ABS({x}!$E$2-{x}!$E$3),1)' for x in ('取_流水', '取_票据', '取_档案', '取_应收', '取_应付', '取_费用', '取_贷款', '取_计划')), '不要保存，关掉重开；还有就看【预算说明】第四段', 1),
           ('预计会缺钱的月份（个）', '=COUNTIF($H$22:$H$26,"<0")', '月末预计资金低于【预算设置】最低备用金', 2),
           ('=提醒天数&" 天内到期的贷款（笔）"', '=COUNTIFS(贷_d1,">"&截止日,贷_d1,"<="&截止日+提醒天数,贷_ye,">0",贷_fw,1)', '看【融资贷款表】最右边的提醒', 2),
           ('资金勾稽差额', '=ROUND(年初现金+年初票据+算_本年净额-(截止现金+截止票据),2)', '年初资金＋本年每一行收支＝现在账上的资金，要是 0', 3),
           ('应收勾稽差额', '=ROUND(SUMIFS(档_qm,档_xz,1)-SUM(收_wz)+SUMIFS(档_yu,档_xz,1),2)', '每家余额加起来＝逐行没收的－多收的，要是 0', 3),
           ('应付勾稽差额', '=ROUND(SUMIFS(档_qm,档_xz,2)-SUM(付_wz)+SUMIFS(档_yu,档_xz,2),2)', '同上', 3)]
    for i, t in enumerate(('检查', '结果', '怎么改')):
        head(ws.cell(5, 10 + i), t)
    for i, (t, f, n, k) in enumerate(CH):
        r = 6 + i
        put(ws, f'J{r}', t); put(ws, f'K{r}', f, '#,##0.00;-#,##0.00;"✓"' if k == 3 else '#,##0;-#,##0;"✓"', 'center', True); put(ws, f'L{r}', n, color='FF595959', size=9)
    e = 5 + len(CH)
    ws.conditional_formatting.add(f'K6:K{e}', FormulaRule(formula=['AND(ISNUMBER($K6),$K6=0)'], font=Font(color='FF2E7D32')))
    n1 = [6 + i for i, x in enumerate(CH) if x[3] != 2]; n2 = [6 + i for i, x in enumerate(CH) if x[3] == 2]
    for a, b, fill, col in ((n1[0], n2[0] - 1, RED, 'FFC00000'), (n2[0], n2[-1], AMB, 'FF8B5E00'), (n2[-1] + 1, e, RED, 'FFC00000')):
        ws.conditional_formatting.add(f'K{a}:K{b}', FormulaRule(formula=[f'$K{a}<>0'], fill=fill, font=Font(color=col, bold=True)))
    r = e + 2
    head(ws[f'J{r}'], '取数容量（跨年不清零，快满了照说明扩充）', size=11); ws.merge_cells(f'J{r}:L{r}')
    caps = [('数据录入', '取_流水'), ('票据台帐', '取_票据'), (DA, '取_档案'), (AR, '取_应收'), (AP, '取_应付'), (FY, '取_费用'), (LN, '取_贷款'), (JH, '取_计划')]
    for i, (t, sh) in enumerate(caps):
        q = r + 1 + i
        put(ws, f'J{q}', f'="{t}　"&{sh}!$B$2&" / "&{sh}!$B$3&" 行"'); put(ws, f'K{q}', f'={sh}!$B$3-{sh}!$B$2', '"余 "#,##0;[Red]"超 "#,##0;"满了"', 'center', True)
        put(ws, f'L{q}', f'=IF($K{q}<0,"超过上限，后面的行没算进来：先扩充 {sh}",IF(IFERROR({sh}!$E$2<>{sh}!$E$3,TRUE),"漏行了：不要保存，关掉重开；还有就看【预算说明】第四段",IF($K{q}<={sh}!$B$3*10%,"快满了：扩充 {sh}，做法看【预算说明】第四段","够用")))', color='FF595959', size=9)
    ws.conditional_formatting.add(f'J{r + 1}:L{r + 8}', FormulaRule(formula=[f'$L{r + 1}<>"够用"'], fill=RED, font=Font(color='FFC00000', bold=True)))
    q = r + 11
    head(ws[f'J{q}'], '去看', size=11); ws.merge_cells(f'J{q}:L{q}')
    D = {'资金概况': '全年 12 个月一张表：过了的月份是实际，本月实际＋预计，后面是预算', '滚动预算': '本月和后面四个月：回款、货款、费用、融资，差多少钱', '短期预算': '本月每一天收多少、付多少、剩多少',
         '应收汇总': '每个主体、每个客户：月初、新增、已收、没收、逾期、预计哪个月收', '应付汇总': '每个主体、每个供应商：同上', '应收明细': '没收的每一行，可以按事业部、客户、逾期筛', '应付明细': '没付的每一行，排款用',
         '往来对账单': '选一家，按日期列货款和收付款，可以打印', '费用预算表': '每个预算项目：预算、已付、还要付；按事业部/中心', '融资贷款表': '每笔贷款余额、五个月还本付息、到期提醒', '资金余额表': '每家公司现金、银行、票据、贷款', '预算说明': '怎么用、每个数怎么来的'}
    for i, (t, n) in enumerate(D.items()):
        x = q + 1 + i
        c_ = put(ws, f'J{x}', t, color='FF0563C1'); c_.font = ft(10, True, 'FF0563C1', 'single')
        c_.hyperlink = Hyperlink(ref=c_.coordinate, location=f"'{t}'!A1", display=t)
        put(ws, f'K{x}', n, color='FF595959', size=9); ws.merge_cells(f'K{x}:L{x}'); ws[f'L{x}'].border = BOX
    ws.freeze_panes = 'A3'


# ---------- 资金概况 ----------
def summary(bk):
    ws = sheet(bk, '资金概况', '资金概况（全年 12 个月）', SUB + '　（过了的月份＝实际，本月＝实际＋还要收付，后面＝预算；只排到第五个月）"', [6, 26] + [16] * 12 + [17, 26])
    head(ws['A4'], '序号'); head(ws['B4'], '项目'); head(ws['O4'], '全年合计'); head(ws['P4'], '说明')
    for m in range(1, 13):
        L = CL(2 + m)
        ws[f'{L}4'].value = f'=YEAR(月初)*100+{m}'; head(ws[f'{L}4'], ws[f'{L}4'].value); ws[f'{L}4'].number_format = '0"月"'
        put(ws, f'{L}3', f'=IF({L}28<0,"实际",IF({L}28=0,IF(月满=1,"实际","实际＋预计"),IF({L}28<=4,"预算","")))', al='center', color='FF7F7F7F', box=False, size=9)
        ws[f'{L}28'].value = f'=YEAR(月初)*12+{m}-预算月序'
    ws['B28'].value = '第几个月（隐藏）'; ws.row_dimensions[28].hidden = True
    R = [('一、期初资金', 'open', ''), ('　销售回款', 1, '收现＋收到票据－退票'), ('　其他收入', 2, ''), ('二、收入小计', 's1', ''),
         ('　支付供应商货款', 3, '付现＋背书；含货款调整'), ('　工资奖金', 4, ''), ('　保险公积金', 5, ''), ('　税金支出', 6, ''), ('　基建支出', 7, ''), ('　各项费用', 8, ''), ('　其他支出', 9, ''),
         ('三、支出小计', 's2', ''), ('　归还贷款本金（-）', -10, '贷款台账自动算'), ('　支付贷款利息（-）', -11, '贷款台账自动算'), ('　新增提款（+）', 12, '贷款台账状态＝预计的'), ('四、融资小计', 's3', '正数＝净流入'),
         ('　应付票据到期兑付（-）', -13, '自己开出的承兑'), ('　票据贴现、托收净额', 14, '到账－票面，一般是负的贴息'), ('　跨公司调拨净额', 15, '内部转账两边都算时是 0'), ('　没归类的流水', 16, '去基础资料 V 栏归类'),
         ('五、资金差异', 'net', '正数＝剩余，负数＝缺口'), ('六、期末资金', 'end', '现金＋银行＋在手票据')]
    row = {k: 5 + i for i, (_, k, _2) in enumerate(R)}
    for i, (t, k, n) in enumerate(R):
        r = 5 + i
        big = isinstance(k, str)
        fill = F_SUB if big else None
        put(ws, f'A{r}', i + 1, al='center', fill=fill); put(ws, f'B{r}', t, bold=big, fill=fill); put(ws, f'P{r}', n, color='FF7F7F7F', size=9, fill=fill)
        for m in range(1, 13):
            L = CL(2 + m)
            if k == 'open':
                f = '年初现金+年初票据' if m == 1 else f'{CL(1 + m)}{row["end"]}'
            elif k == 's1':
                f = f'SUM({L}{row[1]}:{L}{row[2]})'
            elif k == 's2':
                f = f'SUM({L}{row[3]}:{L}{row[9]})'
            elif k == 's3':
                f = f'SUM({L}{row[-10]}:{L}{row[12]})'
            elif k == 'net':
                f = f'ROUND({L}{row["s1"]}-{L}{row["s2"]}+{L}{row["s3"]}+SUM({L}{row[-13]}:{L}{row[16]}),2)'
            elif k == 'end':
                f = f'ROUND({L}{row["open"]}+{L}{row["net"]},2)'
            else:
                c_ = abs(k)
                f = f'{"-" if k < 0 else ""}IF({L}$28<0,INDEX(算_发生,{c_},{m}),INDEX(算_还要,{c_},{L}$28+1)+IF({L}$28=0,INDEX(算_发生,{c_},{m}),0))'
            put(ws, f'{L}{r}', f'=IF({L}$28>4,"",{f})', MON0, 'right', big, fill)
        put(ws, f'O{r}', '' if k in ('open', 'end') else f'=SUM(C{r}:N{r})', MON0, 'right', True, fill)
    ws.conditional_formatting.add('C3:N3', FormulaRule(formula=['C$28=0'], font=Font(color='FFC55A11', bold=True)))
    ws.freeze_panes = 'C5'
    return row


# ---------- 滚动预算 ----------
N_ZX = 3                                    # 回款、货款各列几个事业部，其余合成一行
_KEYS = ['期初', '期初现金', '期初票据', '回款'] + [f'收{k}' for k in range(1, N_ZX + 1)] + ['收他', '其他收入', '收入', '货款'] + [f'付{k}' for k in range(1, N_ZX + 1)] + \
        ['付他', '调整', 4, 5, 6, 7, 8, 9, '设备', '支出', '提款', '还本', '付息', '本息银行', '本息其他', '融资', '兑付', '变现', '调拨', '没归类', '差异', '期末', '备用金', '余缺']
ROLL = {k: 5 + i for i, k in enumerate(_KEYS)}


def rolling(bk):
    ws = sheet(bk, '滚动预算', '资金滚动预算（本月＋后面四个月）', SUB + '　（逾期没收付又没改日子的，算在本月）"', [5, 30, 17, 17, 18, 17, 17, 17, 17, 18, 40])
    R = ROLL
    for i, t in enumerate(('序', '项目', '本月已发生', '本月还要收付')):
        head(ws.cell(4, 1 + i), t)
    for j in range(5):
        L = CL(5 + j)
        ws[f'{L}4'].value = f'=INDEX(算_月份,{j + 1})'; head(ws[f'{L}4'], ws[f'{L}4'].value); ws[f'{L}4'].number_format = '0"月合计"' if j == 0 else '0"月"'
    head(ws['J4'], '五个月合计'); head(ws['K4'], '说明'); ws.row_dimensions[4].height = 28
    X = lambda j: 'D' if j == 0 else CL(5 + j)
    act = lambda c_: f'INDEX(算_发生,{c_},MONTH(月初))'
    rem = lambda c_: (lambda j: f'INDEX(算_还要,{c_},{j + 1})')

    def line(k, no, t, a, fr, note='', big=False, sub=False):
        r = R[k]
        fill = F_SUB if big else None
        color = 'FF7F7F7F' if sub else None
        put(ws, f'A{r}', no, al='center', fill=fill, bold=big); put(ws, f'B{r}', t, al=ALI if sub else 'left', bold=big, fill=fill, color=color)
        put(ws, f'C{r}', f'={a}' if a else '', MON0, 'right', big, fill, color)
        put(ws, f'D{r}', f'={fr(0)}' if fr else '', MON0, 'right', big, fill, color)
        put(ws, f'E{r}', f'=C{r}+D{r}' if fr else '', MON0, 'right', not sub, fill, color)
        for j in range(1, 5):
            put(ws, f'{CL(5 + j)}{r}', f'={fr(j)}' if fr else '', MON0, 'right', big, fill, color)
        put(ws, f'J{r}', f'=SUM(E{r}:I{r})' if fr else '', MON0, 'right', not sub, fill, color)
        put(ws, f'K{r}', note, color='FF7F7F7F', size=9, fill=fill)

    def code(k, no, t, c_, note=''):
        line(k, no, t, act(c_), rem(c_), note)

    def centre(k, n_, side):                                    # 第 n_ 个有数的事业部
        r = R[k]
        ws[f'M{r}'].value = f'=IFERROR(MATCH({n_},{"算_收中心" if side == 1 else "算_付中心"},0),0)'
        p = '收' if side == 1 else '付'
        g = lambda x: f'IF($M{r}=0,0,SUMIFS({x},档_xz,{side},档_fw,1,档_zx,$M{r}))'      # 已经收付的按往来档案的事业部，还要收付的按每一行的
        line(k, '', f'=IF($M{r}=0,"","其中："&INDEX(设_中心,$M{r}))', f'{g("档_xj")}+{g("档_pj")}', lambda j: f'IF($M{r}=0,0,SUMIF({p}_zk,$M{r}*10+{j},{p}_rm))', sub=True)

    def rest(k, t, main, parts, note):                          # 剩下的
        f = lambda L: f'ROUND({L}{R[main]}-{"-".join(L + str(R[p]) for p in parts)},2)'
        line(k, '', t, f('C'), lambda j: f(X(j)), note, sub=True)
    line('期初', '一', '期初资金合计', None, None, '现金＋银行＋第三方＋理财＋在手票据', True)
    line('期初现金', '', '其中：现金、银行', None, None, '', sub=True); line('期初票据', '', '其中：在手承兑、平台票据', None, None, '', sub=True)
    put(ws, f'E{R["期初"]}', '=月初现金+月初票据', MON0, 'right', True, F_SUB)
    put(ws, f'E{R["期初现金"]}', '=月初现金', MON0, 'right', color='FF7F7F7F'); put(ws, f'E{R["期初票据"]}', '=月初票据', MON0, 'right', color='FF7F7F7F')
    for j in range(1, 5):
        put(ws, f'{CL(5 + j)}{R["期初"]}', f'={CL(4 + j)}{R["期末"]}', MON0, 'right', True, F_SUB)
    code('回款', '二', '销售回款', 1, '现金＋票据，票据算收到那天')
    for n_ in range(1, N_ZX + 1):
        centre(f'收{n_}', n_, 1)
    rest('收他', '其中：其他、没对上客户的', '回款', [f'收{n_}' for n_ in range(1, N_ZX + 1)], '')
    code('其他收入', '', '其他收入', 2, '废品收入等，在费用预算里报')
    line('收入', '', '经营收入小计', f'C{R["回款"]}+C{R["其他收入"]}', lambda j: f'{X(j)}{R["回款"]}+{X(j)}{R["其他收入"]}', '', True)
    code('货款', '三', '支付供应商货款', 3, '付现＋背书；含货款调整')
    for n_ in range(1, N_ZX + 1):
        centre(f'付{n_}', n_, 2)
    adj = lambda wl: (lambda j: f'SUMIFS(INDEX(算_项目还要,0,{j + 1}),设_概况码,3,设_往来码,{wl})')
    line('调整', '', '其中：货款调整', '0', adj(2), '费用预算里「供应商货款」写负数的（暂不排）', sub=True)
    rest('付他', '其中：其他、没对上供应商的', '货款', [f'付{n_}' for n_ in range(1, N_ZX + 1)] + ['调整'], '')
    for c_ in range(4, 10):
        code(c_, '', GK[c_ - 1], c_)
    dev = f'IFERROR(MATCH("设备",设_项目,0),{N_XM + 1})'                         # 设备单独看一行（已经算在上面某一行里，不再加）
    line('设备', '', '　　（上面各项费用里的设备）', f'IF({dev}>{N_XM},0,INDEX(算_项目发生,{dev}))', lambda j: f'IF({dev}>{N_XM},0,INDEX(算_项目还要,{dev},{j + 1}))', '只是列出来看，不再加一次', sub=True)
    line('支出', '', '经营支出小计', f'C{R["货款"]}+SUM(C{R[4]}:C{R[9]})', lambda j: f'{X(j)}{R["货款"]}+SUM({X(j)}{R[4]}:{X(j)}{R[9]})', '', True)
    code('提款', '四', '新增提款（+）', 12, '贷款台账状态＝预计的')
    code('还本', '', '归还贷款本金（-）', 10, '到期一次，或按还款计划')
    code('付息', '', '支付贷款利息（-）', 11, '余额×年利率×天数÷360')
    line('本息银行', '', '其中：银行贷款、固贷 本息', _loan('act', (1, 2)), lambda j: _loan(j, (1, 2)), '', sub=True)
    line('本息其他', '', '其中：融资租赁、其他 本息', _loan('act', (3, 4)), lambda j: _loan(j, (3, 4)), '', sub=True)
    f = lambda L: f'{L}{R["提款"]}-{L}{R["还本"]}-{L}{R["付息"]}'
    line('融资', '', '融资净额', f('C'), lambda j: f(X(j)), '正数＝净借入，负数＝净归还', True)
    code('兑付', '五', '应付票据到期兑付（-）', 13, '自己开出的承兑，票据台帐自动算')
    code('变现', '', '票据贴现、托收净额（+）', 14, '到账－票面，负数＝贴现息')
    code('调拨', '', '跨公司调拨净额（+）', 15, '看全部公司、两边都录时是 0')
    code('没归类', '', '没归类的流水（+）', 16, '去【基础资料】V 栏归类')
    d = lambda L: f'ROUND({L}{R["收入"]}-{L}{R["支出"]}+{L}{R["融资"]}-{L}{R["兑付"]}+SUM({L}{R["变现"]}:{L}{R["没归类"]}),2)'
    line('差异', '六', '资金差异', d('C'), lambda j: d(X(j)), '正数＝剩余，负数＝缺口', True)
    line('期末', '', '月末资金', None, None, '期初＋资金差异', True)
    line('备用金', '', '最低备用金', None, None, '【预算设置】K7'); line('余缺', '', '余（+）缺（-）', None, None, '缺的要提前安排融资、催款或延后付款')
    for j in range(5):
        L = CL(5 + j)
        put(ws, f'{L}{R["期末"]}', f'=ROUND({L}{R["期初"]}+{L}{R["差异"]},2)', MON0, 'right', True, F_SUB)
        put(ws, f'{L}{R["备用金"]}', '=最低备用金', MON0, 'right'); put(ws, f'{L}{R["余缺"]}', f'=ROUND({L}{R["期末"]}-{L}{R["备用金"]},2)', MON0, 'right', True)
    for k in ('余缺', '期末'):
        ws.conditional_formatting.add(f'E{R[k]}:I{R[k]}', FormulaRule(formula=[f'AND(ISNUMBER(E${R["余缺"]}),E${R["余缺"]}<0)'], fill=RED, font=Font(color='FFC00000', bold=True)))
    ws.column_dimensions['L'].hidden = ws.column_dimensions['M'].hidden = True
    ws.freeze_panes = 'C5'


def _loan(j, dl):
    if j == 'act':
        x = '+'.join(f'SUMIFS(贷_y1,贷_fw,1,贷_dl,{d})-SUMIFS(贷_y0,贷_fw,1,贷_dl,{d})+SUMIFS(贷_lx1,贷_fw,1,贷_dl,{d})-SUMIFS(贷_lx0,贷_fw,1,贷_dl,{d})' for d in dl)
    else:
        x = '+'.join(f'SUMIFS(贷_r{j},贷_dl,{d})+SUMIFS(贷_i{j},贷_dl,{d})' for d in dl)
    return f'ROUND({x},2)'


# ---------- 短期预算 ----------
def daily(bk):
    ws = sheet(bk, '短期预算', '短期资金预算（本月每一天）', SUB + '　（白底＝实际，蓝底＝预计；没写日子的、逾期的排在月底那天）"',
               [12, 6, 8, 17, 16, 16, 14, 15, 16, 16, 15, 14, 15, 15, 14, 14, 16, 17, 17, 14])
    H = ['日期', '星期', '状态', '期初资金', '回款\n（现金）', '回款\n（票据）', '其他收入', '贷款提款', '货款\n（现金）', '货款\n（票据背书）', '工资社保', '税金', '费用基建\n其他', '还本付息', '应付票据\n兑付', '其他净额', '当天净额', '当天剩余资金', '其中：现金\n和银行', '提醒']
    head(ws['E4'], '收进来'); ws.merge_cells('E4:H4'); head(ws['I4'], '付出去'); ws.merge_cells('I4:O4')
    for i, t in enumerate(H, 1):
        head(ws.cell(5, i), t)
    ws.row_dimensions[5].height = 34
    F = lambda c_, d: f'SUMIF(流_dk,{c_ * 100}+{d},流_ce)'
    Y = lambda c_, d: f'SUMIF(费_dk,{c_ * 100}+{d},费_ye)'
    Q = lambda c_, d: f'SUMIF(票_dq2,{c_ * 100}+{d},票_am)'
    for i in range(31):
        r = 6 + i
        d = f'$V{r}'
        ws[f'V{r}'].value = i + 1
        ok = lambda f: f'=IF({d}>DAY(月末),"",ROUND({f},2))'
        put(ws, f'A{r}', f'=IF({d}>DAY(月末),"",月初+{d}-1)', 'mm/dd', 'center'); put(ws, f'B{r}', f'=IF($A{r}="","",MID("日一二三四五六",WEEKDAY($A{r}),1))', al='center')
        put(ws, f'C{r}', f'=IF($A{r}="","",IF($A{r}<=截止日,"实际","预计"))', al='center')
        put(ws, f'D{r}', f'=IF({d}>DAY(月末),"",' + ('月初现金+月初票据' if i == 0 else f'R{r - 1}') + ')', MON0, 'right')
        C = dict(E=f'{F(1, d)}+SUMIF(收_dk,100+{d},收_rm)+{Y(1, d)}', F=f'SUMIF(票_dr,{d},票_am)-{Q(5, d)}+SUMIF(收_dk,200+{d},收_rm)', G=f'{F(2, d)}+{Y(2, d)}', H=f'{F(12, d)}+SUMIF(贷_td,{d},贷_t0)',
                 I=f'-{F(3, d)}+SUMIF(付_dk,100+{d},付_rm)+{Y(3, d)}', J=f'{Q(1, d)}+SUMIF(付_dk,200+{d},付_rm)', K=f'-{F(4, d)}-{F(5, d)}+{Y(4, d)}+{Y(5, d)}', L=f'-{F(6, d)}+{Y(6, d)}',
                 M=f'-{F(7, d)}-{F(8, d)}-{F(9, d)}+{Y(7, d)}+{Y(8, d)}+{Y(9, d)}', N=f'-{F(10, d)}-{F(11, d)}+SUMIF(贷_rd,{d},贷_r0)+SUMIF(贷_id,{d},贷_i0)', O=f'-{F(13, d)}+SUMIF(票_yd,{d},票_am)+{Y(13, d)}',
                 P=f'{F(14, d)}+{F(15, d)}+{F(16, d)}+{Y(14, d)}-{Q(2, d)}-{Q(3, d)}-{Q(4, d)}')
        for L, f in C.items():
            put(ws, f'{L}{r}', ok(f), MON0, 'right')
        put(ws, f'Q{r}', ok(f'SUM(E{r}:H{r})-SUM(I{r}:O{r})+P{r}'), MON0, 'right', True)
        put(ws, f'R{r}', ok(f'D{r}+Q{r}'), MON0, 'right', True)
        put(ws, f'S{r}', ok(('月初现金' if i == 0 else f'S{r - 1}') + f'+Q{r}-F{r}+J{r}+{Q(2, d)}+{Q(3, d)}+{Q(4, d)}'), MON0, 'right')
        put(ws, f'T{r}', f'=IF($A{r}="","",IF(R{r}<最低备用金,"资金不够",IF(S{r}<0,"现金不够，要贴现","")))', al='center', color='FFC00000', size=9)
    put(ws, 'A37', '合计', al='center', bold=True, fill=F_SUB)
    for L in 'BCDEFGHIJKLMNOPQRST':
        put(ws, f'{L}37', f'=SUM({L}6:{L}36)' if L in 'EFGHIJKLMNOPQ' else '', MON0, 'right', True, F_SUB)
    put(ws, 'A38', '=IF(ABS(Q37-滚动预算!$E$%d)<0.02,"✓ 跟滚动预算本月一样","※ 跟滚动预算本月差 "&TEXT(Q37-滚动预算!$E$%d,"#,##0.00"))' % (ROLL['差异'], ROLL['差异']), color='FF7F7F7F', size=9, box=False)
    ws.conditional_formatting.add('A6:T36', FormulaRule(formula=['AND($A6<>"",$C6="预计")'], fill=PatternFill('solid', bgColor='FFEAF1FB')))
    ws.conditional_formatting.add('R6:R36', FormulaRule(formula=['AND(ISNUMBER($R6),$R6<最低备用金)'], font=Font(color='FFC00000', bold=True)))
    from openpyxl.drawing.line import LineProperties
    ch = LineChart(); ch.title = '每天剩余资金（元）'; ch.legend = None
    ch.add_data(Reference(ws, min_col=18, min_row=5, max_row=36), titles_from_data=True); ch.set_categories(Reference(ws, min_col=22, min_row=6, max_row=36))
    s = ch.series[0]; s.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill=BLUE, w=25400)); s.smooth = False; s.marker.symbol = 'none'
    ch.y_axis.numFmt = '#,##0'; ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill='E3E3E3')); ch.y_axis.delete = False; ch.x_axis.delete = False; ch.x_axis.tickLblPos = 'low'
    ch.height, ch.width = 7.5, 36
    ws.add_chart(ch, 'A40')
    ws.column_dimensions['U'].hidden = ws.column_dimensions['V'].hidden = True
    ws.freeze_panes = 'D6'


# ---------- 应收 / 应付 汇总 ----------
def party(bk, side):
    t, who, act = ('应收汇总', '客户', '收') if side == 1 else ('应付汇总', '供应商', '付')
    cnt = f'档_n{side}'
    H = [('序', 6, None), ('事业部', 10, 'IF(INDEX(档_zx,{i})=0,"未填",INDEX(设_中心,INDEX(档_zx,{i})))'), ('单位主体', 13, 'INDEX(设_公司,INDEX(档_co,{i}))'), (who + '名称', 34, 'INDEX(档_nm,{i})'),
         ('业务员' if side == 1 else '采购', 10, 'INDEX(档_ywy,{i})'), ('结算周期', 14, 'INDEX(档_zq,{i})'), (f'月初没{act}', 16, 'qc'), ('本月新增', 16, 'xa'), (f'本月已{act}\n（现金）', 16, 'xj'),
         (f'本月已{act}\n（票据）', 16, 'pj+oj'), (f'现在没{act}', 17, 'qm'), ('其中逾期', 16, 'a1+a2+a3+a4'), ('逾期\n1–30 天', 15, 'a1'), ('逾期\n31–60 天', 15, 'a2'), ('逾期\n61–90 天', 15, 'a3'), ('逾期\n90 天以上', 15, 'a4'),
         (f'本月还要{act}', 16, 'q0'), ('m1', 16, 'q1'), ('m2', 16, 'q2'), ('m3', 16, 'q3'), ('m4', 16, 'q4'), ('更后面', 15, 'q5'), ('暂不计', 15, 'q6'),
         (f'本月{"回款" if side == 1 else "付款"}预算\n（月初排的）', 16, 'yj'), (f'{"回款" if side == 1 else "付款"}率', 10, 'rate')]
    ws = sheet(bk, t, f'{"应收账款" if side == 1 else "应付账款"}汇总（每个主体、每个{who}一行）', SUB + f'　（正式登记的才算没{act}；预估只算进后面几个月）"', [h[1] for h in H], tab='FF2E7D32' if side == 1 else 'FFC55A11')
    n = N_HZ[side]
    put(ws, 'A3', f'="共 "&MAX({cnt})&" 家"&IF(MAX({cnt})>{n},"，这里只列前 {n} 家（合计是全部的）","")&"　要只看几家：点表头的筛选箭头"', color='FF595959', size=9, box=False)
    for i, (h, w, f) in enumerate(H, 1):
        L = CL(i)
        if h[0] == 'm' and h[1:].isdigit():
            ws[f'{L}5'].value = f'=INDEX(算_月份,{int(h[1:]) + 1})'; head(ws[f'{L}5'], ws[f'{L}5'].value); ws[f'{L}5'].number_format = f'"{act} "0"月"'
        else:
            head(ws[f'{L}5'], h)
        fm = MON0
        if i <= 6:
            put(ws, f'{L}4', '合计' if i == 1 else '', al='center', bold=True, fill=F_SUB)
        elif f == 'rate':
            put(ws, f'{L}4', f'=IF(X4=0,"",(I4+J4)/X4)', '0.0%', 'right', True, F_SUB)
        else:
            put(ws, f'{L}4', '=' + '+'.join(f'SUMIFS(档_{k},档_xz,{side},档_fw,1)' for k in f.split('+')), fm, 'right', True, F_SUB)
    ws.row_dimensions[5].height = 34
    hid = CL(len(H) + 2)
    for k in range(n):
        r = 6 + k
        ws[f'{hid}{r}'].value = f'=IF({k + 1}>MAX({cnt}),0,MATCH({k + 1},{cnt},0))'
        ix = f'${hid}{r}'
        for i, (h, w, f) in enumerate(H, 1):
            L = CL(i)
            if i == 1:
                v, fm, al = f'{k + 1}', None, 'center'
            elif i <= 6:
                v, fm, al = f.format(i=ix), None, 'left' if i == 4 else 'center'
            elif f == 'rate':
                v, fm, al = f'IF($X{r}=0,"",($I{r}+$J{r})/$X{r})', '0.0%', 'right'
            else:
                v, fm, al = '+'.join(f'INDEX(档_{x},{ix})' for x in f.split('+')), MON0, 'right'
            c_ = ws[f'{L}{r}']
            c_.value = f'=IF({ix}=0,"",{v})'
            c_.font = ft(10, i == 11); c_.alignment = AL[al]
            if fm:
                c_.number_format = fm
    last = CL(len(H))
    ws.conditional_formatting.add(f'L6:P{5 + n}', FormulaRule(formula=['AND(ISNUMBER(L6),L6>0)'], font=Font(color='FFC00000')))
    grid(ws, f'A6:{last}{5 + n}', '$A6')
    ws.column_dimensions[hid].hidden = True
    ws.auto_filter.ref = f'A5:{last}{5 + n}'
    ws.freeze_panes = 'E6'
    ws.print_title_rows = '1:5'


def grid(ws, rng, key):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{key}<>""'], border=BOX))


# ---------- 应收 / 应付 明细 ----------
def detail(bk, side):
    p, t, act, who = ('收', '应收明细', '收', '客户') if side == 1 else ('付', '应付明细', '付', '供应商')
    H = [('序', 6), ('事业部', 10), ('单位主体', 12), (who + '名称', 34), ('类型', 8), ('货款月份', 10), ('到期日', 14), ('逾期天数', 9), ('预计' + ('回款' if side == 1 else '付款') + '日', 14), ('排在', 11),
         ('登记金额', 16), (f'还没{act}', 16), ('方式', 10), ('对账单/发票号' if side == 1 else '发票号', 24), ('业务员' if side == 1 else '采购', 10), ('备注', 34)]
    if side == 2:
        H[-1:] = [('类别', 9), ('付款单', 13), ('备注', 30)]
    ws = sheet(bk, t, f'{t}（没{act}完的每一行）', SUB + '"', [h[1] for h in H], tab='FF2E7D32' if side == 1 else 'FFC55A11')
    n = N_MX[side]
    lab(ws, 'A3', '选'); lab(ws, 'B3', '事业部'); pick(ws, 'C3', '设_中心名单')
    put(ws, 'D3', f'{who}名称里有这几个字（空＝全部）→', al='right', color='FF7F7F7F', size=9, box=False)
    pick(ws, 'E3'); ws.merge_cells('E3:F3'); lab(ws, 'G3', '看哪些'); pick(ws, 'H3', f'"全部没{act}的,已经逾期的,本月要{act}的,后面几个月的,暂不计的"'); ws.merge_cells('H3:I3')
    bk.name(f'{p}单_中心', f'{t}!$W$3'); bk.name(f'{p}单_单位', f'{t}!$X$3'); bk.name(f'{p}单_范围', f'{t}!$Y$3')
    ws['W3'].value = '=IF(C3="",0,IFERROR(MATCH(C3,设_中心,0),-1))'; ws['X3'].value = '=TRIM(E3&"")'
    ws['Y3'].value = '=IF(H3="",1,IFERROR(MATCH(LEFT(H3,2),{"全部","已经","本月","后面","暂不"},0),1))'
    put(ws, 'K3', f'=SUMIF({p}_qf,1,{p}_rm)', MON0, 'right', True, F_SUB); put(ws, 'J3', '合计', al='center', bold=True, fill=F_SUB)
    put(ws, 'L3', f'="共 "&MAX({p}_qn)&" 行"&IF(MAX({p}_qn)>{n},"，只列前 {n} 行","")', color='FF595959', size=9, box=False)
    for i, (h, w) in enumerate(H, 1):
        head(ws.cell(4, i), h)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 28
    I = lambda k, x: f'INDEX({p}_{k},{x})'
    for k in range(n):
        r = 5 + k
        x = f'$V{r}'
        ws[f'V{r}'].value = f'=IF({k + 1}>MAX({p}_qn),0,MATCH({k + 1},{p}_qn,0))'
        d = f'INDEX(档_%s,{I("da", x)})'
        V = [str(k + 1), f'IF({I("zx", x)}=0,"未填",INDEX(设_中心,{I("zx", x)}))', f'INDEX(设_公司,{d % "co"})', d % 'nm', f'IF({I("lx", x)}=2,"预估","{"应收" if side == 1 else "应付"}")',
             f'IF({I("hm", x)}=0,"",INT(({I("hm", x)}-1)/12)*100+MOD({I("hm", x)}-1,12)+1)', I('du', x), f'IF(AND({I("wz", x)}>0,{I("du", x)}<截止日),截止日-{I("du", x)},"")', f'IF({I("ex", x)}=0,"",{I("ex", x)})',
             f'IF({I("qi", x)}=6,"暂不计",IF({I("qi", x)}=5,"更后面",IF({I("qi", x)}<0,"过期预估",INDEX(算_月份,{I("qi", x)}+1)&"月")))', I('am', x), I('rm', x),
             f'IF({I("fm", x)}=2,"票据","现金")', I('dh', x), I('ywy', x)] + ([I('bz', x)] if side == 1 else [I('lb', x), I('fk', x), I('bz', x)])
        for i, f in enumerate(V, 1):
            c_ = ws.cell(r, i)
            c_.value = f'=IF({x}=0,"",{f})'
            c_.font = ft(10, i == 12); c_.alignment = AL['left' if i in (4, 14) or i == len(V) else ('right' if i in (11, 12) else 'center')]
            if i in (7, 9):
                c_.number_format = DATEF
            if i in (11, 12):
                c_.number_format = MON0
    ws.auto_filter.ref = f'A4:{CL(len(H))}{4 + n}'
    grid(ws, f'A5:{CL(len(H))}{4 + n}', '$A5')
    ws.conditional_formatting.add(f'H5:H{4 + n}', FormulaRule(formula=['ISNUMBER(H5)'], font=Font(color='FFC00000', bold=True)))
    for L in 'UVWXY':
        ws.column_dimensions[L].hidden = True
    ws.freeze_panes = 'E5'
    ws.print_title_rows = '1:4'


# ---------- 往来对账单 ----------
def statement(bk):
    ws = sheet(bk, '往来对账单', '往来对账单', '选性质、主体、单位和日期（黄格）。货款按货款月份月底列，收付款、票据按实际日期列；日期空着＝启用日到预算月份月底。', [6, 13, 13, 30, 34, 18, 18, 19], tab='FF7030A0', land=False)
    lab(ws, 'A3', '性质'); pick(ws, 'B3', '"应收,应付"'); lab(ws, 'C3', '单位主体 →'); pick(ws, 'D3', '设_公司名单'); ws['B3'].value = '应收'
    lab(ws, 'A4', '单位'); pick(ws, 'B4'); ws.merge_cells('B4:D4'); put(ws, 'E3', '开始日期 →　', al='right', box=False); pick(ws, 'F3', fmt=DATEF); put(ws, 'E4', '结束日期 →　', al='right', box=False); pick(ws, 'F4', fmt=DATEF)
    ws['O3'].value = '=IF($B$3="应付",2,1)'; ws['O4'].value = '=IF($D$3="",0,IFERROR(MATCH($D$3,设_公司,0),0))'
    ws['O5'].value = '=IF(OR($O$4=0,$B$4=""),0,IFERROR(MATCH($O$3&"|"&$O$4&"|"&TRIM($B$4),档_ky,0),0))'
    bk.name('对_序', '往来对账单!$O$5'); bk.name('对_止', '往来对账单!$O$7'); bk.name('对_起', '往来对账单!$O$6'); bk.name('对_性质', '往来对账单!$O$3'); bk.name('对_主体', '往来对账单!$O$4')
    ws['O6'].value = '=IF(ISNUMBER($F$3),INT($F$3),0)'; ws['O7'].value = '=IF(ISNUMBER($F$4),INT($F$4),月末)'
    dv = DataValidation(type='list', formula1='对_名单', allow_blank=True, showErrorMessage=False); dv.add('B4'); ws.add_data_validation(dv)
    put(ws, 'G3', '本期增加', al='center', bold=True, fill=F_AUTO); put(ws, 'H3', f'=SUM(F7:F{6 + N_DZ})', MON0, 'right', True)
    put(ws, 'G4', '本期收付', al='center', bold=True, fill=F_AUTO); put(ws, 'H4', f'=SUM(G7:G{6 + N_DZ})', MON0, 'right', True)
    for i, t in enumerate(('序', '日期', '类别', '单号 / 票号', '摘要 / 备注', '=IF(对_性质=2,"应付增加","应收增加")', '=IF(对_性质=2,"付款、背书、开票","收款、收票")', '=IF(对_性质=2,"没付余额","没收余额")')):
        head(ws.cell(5, 1 + i), t)
    ws.row_dimensions[5].height = 26
    k0 = '对_起*10^7'
    src = [('收', 'dz', 'am', 1), ('付', 'dz', 'am', 1), ('流', 'dz', 'ce', None), ('票', 'dz', 'am', -1), ('票', 'dt', 'am', 1)]
    op = '+'.join((f'IF(对_性质=2,1,-1)*' if sg is None else ('-' if sg < 0 else '')) + f'SUMIFS({p}_{a},{p}_{k},">0",{p}_{k},"<"&{k0})' for p, k, a, sg in src).replace('+-', '-')
    put(ws, 'A6', '', fill=F_SEC); put(ws, 'B6', '=IF(对_起=0,"",对_起)', DATEF, 'center', fill=F_SEC); put(ws, 'C6', '期初余额', al='center', bold=True, fill=F_SEC)
    put(ws, 'D6', '=IF(对_序=0,"← 先选性质、主体和单位","")', color='FFC00000', fill=F_SEC); put(ws, 'E6', '', fill=F_SEC); put(ws, 'F6', '', fill=F_SEC); put(ws, 'G6', '', fill=F_SEC)
    put(ws, 'H6', f'=IF(对_序=0,"",ROUND({op},2))', MON0, 'right', True, F_SEC)
    for k in range(N_DZ):
        r = 7 + k
        pv = f'MAX(0,{k0}-0.5)' if k == 0 else f'$K{r - 1}'
        nx = ','.join(f'IF(COUNTIF({p}_{q},">"&{pv})=0,9E+15,_xlfn.MINIFS({p}_{q},{p}_{q},">"&{pv}))' for p, q, _, _2 in src)
        ws[f'K{r}'].value = f'=IF(对_序=0,0,MIN({nx}))' if k == 0 else f'=IF(OR($K{r - 1}=0,$K{r - 1}>=9E+15),9E+15,MIN({nx}))'
        ws[f'L{r}'].value = f'=IF(OR($K{r}=0,$K{r}>=9E+15),0,INT(MOD($K{r},10^7)/10^6))'
        ws[f'M{r}'].value = f'=IF($L{r}=0,0,MOD($K{r},10^6)-4)'
        ty, ix = f'$L{r}', f'$M{r}'
        w = lambda a: f'IF(对_性质=1,INDEX(收_{a},{ix}),INDEX(付_{a},{ix}))'
        V = [(f'{k + 1}', None, 'center'), (f'INT($K{r}/10^7)', DATEF, 'center'),
             (f'IF({ty}=1,"货款",IF({ty}=2,IF(对_性质=1,"收款","付款"),IF({ty}=3,"收到票据",IF({ty}=4,IF(INDEX(票_fx,{ix})=1,"背书付款","开票付款"),"退票"))))', None, 'center'),
             (f'IF({ty}=1,{w("dh")},IF({ty}=2,"",INDEX(票_ph,{ix})))', None, 'left'),
             (f'IF({ty}=1,INT(({w("hm")}-1)/12)*100+MOD({w("hm")}-1,12)+1&"月货款"&IF({w("bz")}="",""," "&{w("bz")}),IF({ty}=2,INDEX(流_zy,{ix}),""))', None, 'left'),
             (f'IF({ty}=1,{w("am")},IF({ty}=5,INDEX(票_am,{ix}),0))', MON0, 'right'),
             (f'IF({ty}=2,IF(对_性质=1,1,-1)*INDEX(流_ce,{ix}),IF(OR({ty}=3,{ty}=4),INDEX(票_am,{ix}),0))', MON0, 'right'), (f'ROUND(H{r - 1}+F{r}-G{r},2)', MON0, 'right')]
        for i, (f, fm, al) in enumerate(V, 1):
            c_ = ws.cell(r, i)
            c_.value = f'=IF({ty}=0,"",{f})'; c_.font = ft(10, i == 8); c_.alignment = AL[al]
            if fm:
                c_.number_format = fm
    grid(ws, f'A7:H{6 + N_DZ}', '$A7')
    for L in 'JKLMNOP':
        ws.column_dimensions[L].hidden = True
    ws.freeze_panes = 'A6'
    ws.print_title_rows = '3:5'


# ---------- 费用预算表 ----------
def expense(bk):
    ws = sheet(bk, '费用预算表', '费用预算表（预算、已付、还要付）', SUB + '　（每个中心用最近一次提报的；超过预算的，本月预计按实际）"', [6, 18, 16] + [16] * 9 + [16, 16, 16, 16])
    for i, t in enumerate(('序', '预算项目', '进概况哪一行', '本月预算', '本月已发生', '还要收付', '本月预计', '预算剩余')):
        head(ws.cell(4, 1 + i), t)
    for j in range(1, 5):
        L = CL(8 + j)
        ws[f'{L}4'].value = f'=INDEX(算_月份,{j + 1})'; head(ws[f'{L}4'], ws[f'{L}4'].value); ws[f'{L}4'].number_format = '0"月预算"'
    ws.row_dimensions[4].height = 28
    for i in range(N_XM + 1):
        r = 5 + i
        k = i + 1
        if i == N_XM:
            put(ws, f'A{r}', '', fill=F_SUB); put(ws, f'B{r}', '支出合计', bold=True, fill=F_SUB); put(ws, f'C{r}', '不含收入、贷款', al='center', fill=F_SUB, size=9)
            for L in 'DEFGHIJKL':
                put(ws, f'{L}{r}', f'=SUMIFS({L}5:{L}{r - 1},$R5:$R{r - 1},1)', MON0, 'right', True, F_SUB)
            continue
        nm = f'INDEX(设_项目,{k})'
        ws[f'R{r}'].value = f'=IF(OR({nm}="",INDEX(设_往来码,{k})=3),0,IF(AND(INDEX(设_概况码,{k})>=3,INDEX(设_概况码,{k})<=9),1,2))'
        blank = f'$R{r}=0'
        cell = lambda a, f, fm=None, al='center', b=False: (setattr(ws[a], 'value', f'=IF({blank},"",{f})'), setattr(ws[a], 'font', ft(10, b)), setattr(ws[a], 'alignment', AL[al]), fm and setattr(ws[a], 'number_format', fm))
        cell(f'A{r}', str(k)); cell(f'B{r}', f'{nm}&IF(INDEX(设_往来码,{k})>0,"（调整）","")', al='left'); cell(f'C{r}', f'IFERROR(INDEX({{{";".join(chr(34) + x + chr(34) for x in GK)}}},INDEX(设_概况码,{k})),"")')
        cell(f'D{r}', f'INDEX(算_项目预算,{k})', MON0, 'right'); cell(f'E{r}', f'INDEX(算_项目发生,{k})', MON0, 'right'); cell(f'F{r}', f'INDEX(算_项目还要,{k},1)', MON0, 'right')
        cell(f'G{r}', f'E{r}+F{r}', MON0, 'right', True); cell(f'H{r}', f'D{r}-E{r}', MON0, 'right')
        for j in range(1, 5):
            cell(f'{CL(8 + j)}{r}', f'INDEX(算_项目还要,{k},{j + 1})', MON0, 'right')
    e = 4 + N_XM
    grid(ws, f'A5:L{e}', '$B5')
    ws.conditional_formatting.add(f'H5:H{e}', FormulaRule(formula=['AND(ISNUMBER($H5),$R5=1,$H5<0)'], fill=RED, font=Font(color='FFC00000', bold=True)))
    # 按中心
    r0 = e + 4
    head(ws[f'A{r0}'], '按事业部 / 中心（提报的预算）', size=11); ws.merge_cells(f'A{r0}:P{r0}')
    lab(ws, f'B{r0 + 1}', '看哪个月（黄格）'); pick(ws, f'C{r0 + 1}', '算_月份', '0"月"')
    ws[f'R{r0 + 1}'].value = f'=IF($C${r0 + 1}="",0,IFERROR(MATCH($C${r0 + 1},算_月份,0)-1,0))'
    put(ws, f'D{r0 + 1}', '空着＝首页的预算月份', color='FF7F7F7F', size=9, box=False)
    h = r0 + 2
    head(ws[f'A{h}'], '序'); head(ws[f'B{h}'], '预算项目'); head(ws[f'C{h}'], '合计')
    for z in range(1, 13):
        L = CL(3 + z)
        head(ws[f'{L}{h}'], f'=IF(INDEX(设_中心,{z})="","",INDEX(设_中心,{z}))')
    head(ws[f'P{h}'], '其他中心')
    off = f'$R${r0 + 1}'
    for i in range(N_XM + 1):
        r = h + 1 + i
        k = i + 1
        if i == N_XM:
            put(ws, f'A{r}', '', fill=F_SUB); put(ws, f'B{r}', '支出合计', bold=True, fill=F_SUB)
            for q in range(3, 17):
                L = CL(q)
                put(ws, f'{L}{r}', f'=SUMIFS({L}{h + 1}:{L}{r - 1},$R{h + 1}:$R{r - 1},1)', MON0, 'right', True, F_SUB)
            continue
        ws[f'R{r}'].value = f'=$R{5 + i}'
        def cell2(a, f, fm=None, al='center', b=False):
            ws[a].value = f'=IF($R{r}=0,"",{f})'; ws[a].font = ft(10, b); ws[a].alignment = AL[al]
            if fm:
                ws[a].number_format = fm
        cell2(f'A{r}', str(k)); cell2(f'B{r}', f'$B{5 + i}', al='left'); cell2(f'C{r}', f'SUMIF(费_qk,{k * 10}+{off},费_v)', MON0, 'right', True)
        for z in range(1, 13):
            cell2(f'{CL(3 + z)}{r}', f'SUMIF(费_zk,{k * 1000 + z * 10}+{off},费_v)', MON0, 'right')
        cell2(f'P{r}', f'ROUND(C{r}-SUM(D{r}:O{r}),2)', MON0, 'right')
    grid(ws, f'A{h + 1}:P{h + N_XM}', f'$B{h + 1}')
    for L in 'QR':
        ws.column_dimensions[L].hidden = True
    ws.freeze_panes = 'C5'


# ---------- 融资贷款表 ----------
def loans(bk):
    H = [('序', 5), ('贷款编号', 11), ('主体', 12), ('融资机构', 28), ('大类', 12), ('品种', 13), ('放款日', 14), ('到期日', 14), ('年利率', 9), ('放款金额', 17), ('现在余额', 17), ('本月已还本', 16), ('本月已付息', 14)]
    H += [(f'本{j}', 16) for j in range(5)] + [(f'息{j}', 14) for j in range(5)] + [('还有几天到期', 10), ('提醒', 22)]
    ws = sheet(bk, '融资贷款表', '融资贷款表（余额、还本付息计划）', SUB + '　（利息按余额×年利率×天数，跟银行扣款差几分是正常的）"', [h[1] for h in H], tab='FF806000')
    head(ws['B3'], '按大类', size=11); ws.merge_cells('B3:D3')
    def hd(r, L, t, fmt=None):
        head(ws[f'{L}{r}'], t)
        if fmt:
            ws[f'{L}{r}'].number_format = fmt
    # 上面：大类汇总，栏位跟下面对齐
    for r in (4, 11):
        for i, (t, w) in enumerate(H, 1):
            L = CL(i)
            if t[0] in '本息' and t[1:].isdigit():
                j = int(t[1:])
                hd(r, L, f'=INDEX(算_月份,{j + 1})', f'0"月{"还要" if j == 0 else ""}{"还本" if t[0] == "本" else "付息"}"')
            else:
                hd(r, L, t if r == 11 or i >= 10 and i <= 13 else ('大类' if i == 2 else ('新增提款（本月到第五个月）' if i == 4 else '')))
        ws.row_dimensions[r].height = 30
    num = {10: 'am', 11: 'ye', 12: 'y1-y0', 13: 'lx1-lx0', **{14 + j: f'r{j}' for j in range(5)}, **{19 + j: f'i{j}' for j in range(5)}}
    for d in range(5):
        r = 5 + d
        tot = d == 4
        fl = F_SUB if tot else None
        for i in range(1, len(H) + 1):
            put(ws, f'{CL(i)}{r}', '', fill=fl)
        put(ws, f'B{r}', '合计' if tot else DL[d], bold=True, fill=fl, al='center'); ws.merge_cells(f'B{r}:C{r}')
        cond = '贷_ls,1' + ('' if tot else f',贷_dl,{d + 1}')
        put(ws, f'D{r}', '=' + '+'.join(f'SUMIFS(贷_t{j},{cond})' for j in range(5)), MON0, 'right', tot, fl)
        for i, k in num.items():
            a = k.split('-')
            put(ws, f'{CL(i)}{r}', f'=SUMIFS(贷_{a[0]},{cond})' + (f'-SUMIFS(贷_{a[1]},{cond})' if len(a) > 1 else ''), MON0, 'right', tot, fl)
    put(ws, 'B10', f'="共 "&MAX(贷_nn)&" 笔（已结清、不在范围的不列）"&IF(COUNTIFS(贷_zt,1,贷_d0,"<="&截止日,贷_b0,">0")>0,"　※ 有预计提款过了日子还没提，没有算进来","")', color='FF595959', size=9, box=False)
    for k in range(N_LN):
        r = 12 + k
        x = f'$AB{r}'
        ws[f'AB{r}'].value = f'=IF({k + 1}>MAX(贷_nn),0,MATCH({k + 1},贷_nn,0))'
        I = lambda a: f'INDEX(贷_{a},{x})'
        V = [str(k + 1), I('bh'), f'INDEX(设_公司,{I("co")})', I('jg'), '', I('pz'), I('d0'), I('d1'), I('rt'), I('am'), I('ye'), f'{I("y1")}-{I("y0")}', f'{I("lx1")}-{I("lx0")}']
        V[4] = f'IF({I("dl")}=0,"",INDEX({{{";".join(chr(34) + q + chr(34) for q in DL)}}},{I("dl")}))'
        V += [I(f'r{j}') for j in range(5)] + [I(f'i{j}') for j in range(5)]
        V += [f'IF({I("ye")}=0,"",{I("d1")}-截止日)',
              f'IF(AND({I("ye")}>0,{I("d1")}<=截止日),"※ 到期了还有余额",IF(AND({I("ye")}>0,{I("d1")}-截止日<=提醒天数),"△ 快到期",IF({I("d0")}>截止日,TEXT({I("d0")},"m月d日")&"预计提款","")))']
        for i, f in enumerate(V, 1):
            c_ = ws.cell(r, i)
            c_.value = f'=IF({x}=0,"",{f})'; c_.font = ft(10, i == 11)
            c_.alignment = AL['left' if i in (4, 25) else ('right' if 10 <= i <= 23 else 'center')]
            if i in (7, 8):
                c_.number_format = DATEF
            elif i == 9:
                c_.number_format = '0.00%'
            elif 10 <= i <= 23:
                c_.number_format = MON0
    e = 11 + N_LN
    grid(ws, f'A12:Y{e}', '$A12')
    ws.conditional_formatting.add(f'Y12:Y{e}', FormulaRule(formula=['LEFT($Y12,1)="※"'], fill=RED, font=Font(color='FFC00000', bold=True)))
    ws.conditional_formatting.add(f'Y12:Y{e}', FormulaRule(formula=['LEFT($Y12,1)="△"'], fill=AMB, font=Font(color='FF8B5E00', bold=True)))
    for L in ('Z', 'AA', 'AB'):
        ws.column_dimensions[L].hidden = True
    ws.freeze_panes = 'E5'


# ---------- 资金余额表 ----------
def balances(bk):
    W = [6, 20, 11, 17, 18, 17, 17, 18, 17, 16, 17, 19, 18, 18]
    ws = sheet(bk, '资金余额表', '资金余额表（每家公司）', '="截止 "&TEXT(截止日,"yyyy/mm/dd")&"　（全部公司都列，不看首页选的公司；进预算＝【基础资料】S 栏）"', W, tab='FF2E7D32')
    for i, t in enumerate(('序', '公司', '进预算', '现金', '银行存款', '理财', '第三方支付', '账户小计', '在手承兑', '平台票据', '票据小计', '资金合计', '没到期的\n应付票据', '贷款余额'), 1):
        head(ws.cell(4, i), t)
    ws.row_dimensions[4].height = 32
    for k in range(1, N_CO + 1):
        r = 4 + k
        a = lambda t: f'SUMIFS(设_账户截止,设_账户公司,{k},设_账户类型,{t})'
        V = [str(k), f'INDEX(设_公司,{k})', f'IF(INDEX(设_预算主体,{k})=1,"是","否")', a(1), a(2), a(3), a(4), f'SUM(D{r}:G{r})', f'SUMIFS(票_h1,票_co,{k},票_pt,1)', f'SUMIFS(票_h1,票_co,{k},票_pt,2)', f'I{r}+J{r}', f'H{r}+K{r}',
             f'SUMIFS(票_am,票_co,{k},票_fx,2,票_rq,">0",票_rq,"<="&截止日,票_qr,">"&截止日)', f'SUMIFS(贷_ye,贷_co,{k})']
        for i, f in enumerate(V, 1):
            c_ = ws.cell(r, i)
            c_.value = f'=IF(INDEX(设_公司,{k})="","",{f})'; c_.font = ft(10, i in (8, 11, 12)); c_.alignment = AL['left' if i == 2 else ('center' if i < 4 else 'right')]
            if i > 3:
                c_.number_format = MON0
    e = 4 + N_CO
    grid(ws, f'A5:N{e}', '$B5')
    for r, t, q in ((e + 1, '预算主体合计', '是'), (e + 2, '不进预算的合计', '否'), (e + 3, '全部合计', None)):
        for i in range(1, 15):
            L = CL(i)
            put(ws, f'{L}{r}', t if i == 2 else ('' if i < 4 else (f'=SUMIFS({L}5:{L}{e},$C5:$C{e},"{q}")' if q else f'={L}{e + 1}+{L}{e + 2}')), MON0 if i > 3 else None, 'left' if i == 2 else 'right', True, F_SUB)
    ws.freeze_panes = 'C5'


def build_views(bk):
    calc2(bk)
    home(bk); summary(bk); rolling(bk); daily(bk)
    party(bk, 1); party(bk, 2); detail(bk, 1); detail(bk, 2)
    statement(bk); expense(bk); loans(bk); balances(bk)
    from guide4 import guide
    guide(bk, sheet, put, head)
