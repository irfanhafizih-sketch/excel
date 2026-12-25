"""Build the 报表本 (report book) sheets. `ext=True` writes '[1]Sheet' external references to the entry
book; `ext=False` writes local references so the sheets can be appended to the entry book for testing."""
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout import *

HOME, DZ, JS, KC, WL, FY, LR, FD, BZR, SM = ('首页', '拼多多对账', '技术服务费核对', '库存', '往来', '费用统计',
                                             '利润表', '分店铺利润', '保证金', '使用说明')
REPORT_SHEETS = [HOME, DZ, JS, KC, WL, FY, LR, FD, BZR, SM]
ALL = '（全部）'
PUB = '公共（未分店铺）'
YEAR = "'首页'!$B$4"
MON = "'首页'!$E$4"
YM = f"({YEAR}*100+{MON})"


class R:
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col, r0, r1):
        return f"{self.X(sheet)}${col}${r0}:${col}${r1}"

    def cell(self, sheet, ref):
        return f"{self.X(sheet)}{ref}"

    # data columns of the entry sheets
    def zw(self, k): return self.c(ZW, ZWc[k], 4, ZW1)
    def yx(self, k): return self.c(YX, YXc[k], 4, YX1)
    def fh(self, k): return self.c(FH, FHc[k], 4, FH1)
    def zj(self, k): return self.c(ZJ, ZJc[k], 4, ZJ1)
    def bz(self, k): return self.c(BZ, BZc[k], 4, BZ1)
    def cg(self, k): return self.c(CG, CGc[k], 4, CG1)
    def xs(self, k): return self.c(XS, XSc[k], 4, XS1)
    def db(self, k): return self.c(DB, DBc[k], 4, DB1)
    def st(self, k): return self.c(DP, DPc[k], ST0, ST1)


def crit_formula(sel):
    return f'IF({sel}="{ALL}","<>{ALL}",IF({sel}="{PUB}","",{sel}))'


def selector(ws, row, label_col, sel_col, helper_col):
    plain(ws, row, label_col, '看哪个店铺：')
    inp(ws, row, sel_col, ALL)
    dv_list(ws, '=L_选店铺', f'{sel_col}{row}')
    helper(ws, row, helper_col, f'={crit_formula(f"${sel_col}${row}")}')
    return f'${helper_col}${row}'


def build_report(wb, ext):
    r = R(ext)
    sheets = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    _home(sheets[HOME], r)
    _dz(sheets[DZ], r)
    _js(sheets[JS], r)
    _kc(sheets[KC], r)
    _wl(sheets[WL], r)
    _fy(sheets[FY], r)
    _lr(sheets[LR], r)
    _fd(sheets[FD], r)
    _bzr(sheets[BZR], r)
    _sm(sheets[SM])
    wb.defined_names['L_选店铺'] = DefinedName('L_选店铺', attr_text=f"OFFSET('{HOME}'!$H$6,0,0,MAX(1,COUNTIF('{HOME}'!$H$6:$H$37,\"?*\")),1)")
    wb.calculation.fullCalcOnLoad = True
    return wb


# ===================================================================================== 首页
LR_ROWS = dict(sales=8, cost=9, gross=10, platform=16, subsidy=17, net=20)


def _home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    ws.sheet_view.showGridLines = False
    title(ws, 'A076 拼多多电脑电商财务帐套（多店铺·线下·两仓）· 首页（报表本）', 'F', height=28)
    plain(ws, 2, 'A', '录入本连接：')
    ws.merge_cells('B2:F2')
    plain(ws, 2, 'B', f'=IF(ISERROR(COUNTIF({r.X(JC)}$A$4:$A$5,"?*")),"请先打开 {ENTRY_FILE}，再在这本按 F9／更新","录入本已连上（数取自 {ENTRY_FILE}）")')
    cf_bad(ws, 'B2', 'LEFT($B$2,2)="请先"')
    cf_good(ws, 'B2', 'LEFT($B$2,2)<>"请先"')
    note(ws, '用法：先开录入本（记账、粘管家婆和拼多多导出都在那本），再开这本看报表。两本放同一个文件夹，文件名别改。'
             '下面年份、月份可以改（淡黄格）；拼多多对账、费用统计、利润表下半部分可以选店铺看，分店铺利润一次看全部店铺。', 'F', row=3, height=32)
    widths(ws, {'A': 30, 'B': 16, 'C': 12, 'D': 36, 'E': 16, 'F': 44, 'G': 4, 'H': 18})
    ws.freeze_panes = 'A5'
    plain(ws, 4, 'A', '年份'); inp(ws, 4, 'B', 2026)
    plain(ws, 4, 'D', '月份（本月）'); inp(ws, 4, 'E', 9)
    dv_list(ws, '2025,2026,2027,2028,2029,2030', 'B4')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'E4')
    heads(ws, 6, 'A', ['资金账户', '当前余额', '类型', '本月（见上面月份）', '金额', '说明'])
    for i, row in enumerate(range(7, 31)):
        k = ACC0 + i
        auto(ws, row, 'A', f'=IF({r.X(JC)}$A${k}="","",{r.X(JC)}$A${k})')
        auto(ws, row, 'B', f'=IF(A{row}="","",{r.X(JC)}$D${k})', MONEY, big=True)
        auto(ws, row, 'C', f'=IF(A{row}="","",{r.X(JC)}$B${k})')
    total(ws, 31, 'A', '合计'); total(ws, 31, 'B', '=SUM(B7:B30)', MONEY); total(ws, 31, 'C')
    zj = r.zj
    lr = lambda key: f"INDEX('{LR}'!$C${LR_ROWS[key]}:$N${LR_ROWS[key]},{MON})"
    metrics = [
        ('资金台帐收入（不含内部转账、保证金）', f'=SUMIFS({zj("inc")},{zj("ym")},{YM},{zj("attr")},"<>内部转账",{zj("attr")},"<>保证金")', '收入、往来收款'),
        ('资金台帐支出（不含内部转账、保证金）', f'=SUMIFS({zj("out")},{zj("ym")},{YM},{zj("attr")},"<>内部转账",{zj("attr")},"<>保证金")', '费用、往来付款'),
        ('销售收入（管家婆）', f'={lr("sales")}', '利润表'),
        ('销售成本', f'={lr("cost")}', '数量×加权单价'),
        ('毛利', f'={lr("gross")}', ''),
        ('平台费用合计', f'={lr("platform")}', '技术服务费、体验计划、售后、保证金扣款等'),
        ('平台补贴', f'={lr("subsidy")}', '补贴汇入'),
        ('净利润（简易）', f'={lr("net")}', '全部店铺＋线下＋公共；分店看「分店铺利润」'),
        ('拼多多店铺余额合计（现在）', '=SUMIFS(B7:B30,C7:C30,"平台余额")', '左边类型＝平台余额的账户'),
        ('店铺保证金余额合计（现在）', f"='{BZR}'!$G$36", '看「保证金」'),
        ('活动保证金余额合计（现在）', f"='{BZR}'!$L$36", '看「保证金」'),
        ('库存结存金额（现在，所有仓库）', f"='{KC}'!$K$15", '看「库存」，上面有按仓库分的'),
    ]
    for i, (lab, f, desc) in enumerate(metrics):
        row = 7 + i
        plain(ws, row, 'D', lab)
        auto(ws, row, 'E', f, MONEY, big=True)
        plain(ws, row, 'F', desc, wrap=True)
    # ---- alerts
    heads(ws, 33, 'A', ['对账提示', '笔数／单数', '金额'])
    ws.merge_cells('D33:F33'); head(ws, 33, 'D', '看哪里／怎么处理'); head(ws, 33, 'E', None); head(ws, 33, 'F', None)
    zw, yx, fh, xs = r.zw, r.yx, r.fh, r.xs
    dz_e = f"'{DZ}'!$E$59:$E$89"
    alerts = [
        ('各店铺本月净额跟各自「#总计」对不上', f'=SUMPRODUCT(ISNUMBER({dz_e})*({dz_e}<>0))+COUNTIF({dz_e},"没粘#总计")',
         f'=SUM({dz_e})', '拼多多对账「二」；应为 0；「没粘#总计」就是那家店那个月的账务明细没粘全'),
        ('本月提现没记进资金台帐的差额', None, f"=SUM('{DZ}'!$I$59:$I$89)", '拼多多对账「二」；提现在资金台帐记内部转账'),
        ('本月店铺余额交／退保证金对不上', None, f"=SUM('{DZ}'!$K$59:$K$89)", '拼多多对账「二」；看资金台帐属性＝保证金的行'),
        ('账务明细：没选店铺的行', f'=COUNTIF({zw("tip")},"这批没选店铺*")', None, '录入本「粘贴_账务明细」：那批第一行 H 列选店铺'),
        ('账务明细：新账务类型（其他未归类）', f'=COUNTIF({zw("cat")},"其他未归类")', f'=SUMIFS({zw("net")},{zw("cat")},"其他未归类")', '基础资料「拼多多账务类型对照」加上代码'),
        ('到账批次：对账单里没有明细的', f'=COUNTIF({zw("batch_state")},"对账单里没有*")', f'=SUMIFS({zw("net")},{zw("batch_state")},"对账单里没有*")', '按批次号去后台下载这几批的对账单明细，粘进录入本'),
        ('到账批次：金额对不上的', f'=COUNTIF({zw("batch_state")},"金额对不上")', f'=SUMIFS({zw("net")},{zw("batch_state")},"金额对不上")', '拼多多对账「三 A」'),
        ('对账单批次：账务明细还没到账的', f'=COUNTIF({yx("batch_state")},"账务明细里还没到账*")+COUNTIF({fh("batch_state")},"账务明细里还没到账*")',
         f'=SUMIFS({yx("batch_sum")},{yx("batch_state")},"账务明细里还没到账*")+SUMIFS({fh("batch_sum")},{fh("batch_state")},"账务明细里还没到账*")', '看结算时间，粘那个月的账务明细再看'),
        ('营销活动逐单不一致', f'=COUNTIF({yx("verdict")},"不一致")', None, '拼多多对账「四」'),
        ('百亿补贴技术服务费 扣了还没返', f'=COUNTIF({zw("by_state")},"扣了还没返")', f'=SUMIFS({zw("by_fee")},{zw("by_state")},"扣了还没返")', '技术服务费核对「四」；超过 30 天没返问客服'),
        ('百亿费少返／返了又扣回', f'=COUNTIF({zw("by_state")},"少返*")+COUNTIF({zw("by_state")},"返了*")', None, '技术服务费核对「四」，问客服'),
        ('返还账单里在账务明细找不到这单', f'=COUNTIFS({fh("found")},"没有",{fh("kind")},"返还")', f'=SUMIFS({fh("amt")},{fh("found")},"没有",{fh("kind")},"返还")', '扣费在更早月份，把那个月账务明细也粘上'),
        ('返了又扣回（-t01）', f'=COUNTIF({fh("kind")},"扣回")', f'=SUMIFS({fh("amt")},{fh("kind")},"扣回")', '技术服务费核对「三」，问客服扣回原因'),
        ('营销／返还对账单没分到店铺的行', f'=COUNTIFS({yx("order")},"?*",{yx("store")},"")+COUNTIFS({fh("order")},"?*",{fh("store")},"")', None, '录入本两张粘贴表 M 列手选店铺'),
        ('管家婆拼多多销售没分店铺', f'=COUNTIFS({xs("chan")},"拼多多",{xs("store")},"")', f'=SUMIFS({xs("amt")},{xs("chan")},"拼多多",{xs("store")},"")', '销售出库 N 列选店铺，或往来单位填所属店铺'),
        ('负库存（商品×仓库）', f"=COUNTIF('{KC}'!$M$16:$P$315,\"<0\")", None, '库存表「提示」列'),
        ('录入本问题提示（台帐/保证金/采购/销售/调拨）',
         f'=COUNTIF({zj("tip")},"?*")+COUNTIF({r.bz("tip")},"?*")+COUNTIF({r.cg("tip")},"?*")+COUNTIF({xs("tip")},"?*")-COUNTIF({xs("tip")},"提醒*")+COUNTIF({r.db("tip")},"?*")',
         None, '录入本各表「问题提示」列筛选有字的行'),
    ]
    for i, (lab, fb, fc, desc) in enumerate(alerts):
        row = 34 + i
        plain(ws, row, 'A', lab, wrap=True)
        auto(ws, row, 'B', fb, INT)
        auto(ws, row, 'C', fc, MONEY)
        ws.merge_cells(f'D{row}:F{row}')
        plain(ws, row, 'D', desc, wrap=True)
    last = 34 + len(alerts) - 1
    cap_row = last + 1
    plain(ws, cap_row, 'A', '录入本最满的表用了（行数）', wrap=True)
    cap = (f'MAX(COUNT({zw("time")})/{ZW1 - 3},COUNT({xs("date")})/{XS1 - 3},COUNTA({fh("order")})/{FH1 - 3},'
           f'COUNTA({yx("order")})/{YX1 - 3},COUNT({r.cg("date")})/{CG1 - 3},COUNT({zj("date")})/{ZJ1 - 3})')
    auto(ws, cap_row, 'B', None)
    auto(ws, cap_row, 'C', f'={cap}', '0%')
    ws.merge_cells(f'D{cap_row}:F{cap_row}')
    plain(ws, cap_row, 'D', f'=IF({cap}>0.8,"快满了：要加行或另开一本（一年一本或半年一本）","还够用（账务明细上限 {ZW1 - 3} 行）")', wrap=True)
    cf_bad(ws, f'B34:C{last}', f'AND(ISNUMBER(B34),B34<>0)')
    cf_bad(ws, f'C{cap_row}', f'C{cap_row}>0.8')
    # ---- navigation
    nav0 = cap_row + 2
    section(ws, nav0, '跳转')
    for i, sh in enumerate([DZ, JS, KC, WL, FY, LR, FD, BZR, SM]):
        c = ws.cell(nav0 + 1 + i, 1, f'→ {sh}')
        c.font = F_LINK
        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{sh}'!A1")
    c = ws.cell(nav0 + 1, 4, f'→ 打开录入本 {ENTRY_FILE}（同一文件夹）')
    c.font = F_LINK
    c.hyperlink = ENTRY_FILE
    # ---- hidden store list for the selectors
    helper(ws, 5, 'H', '（下拉用，别删）')
    helper(ws, 6, 'H', ALL)
    n = f'COUNTIF({r.st("name")},"?*")'
    for row in range(7, 38):
        k = row - 6
        helper(ws, row, 'H', f'=IF({k}<={n},INDEX({r.st("name")},{k}),IF({k}={n}+1,"{PUB}",""))')
    ws.column_dimensions['H'].hidden = True


# ===================================================================================== 拼多多对账
def _months(ws, row, c0='C'):
    for m in range(1, 13):
        c = head(ws, row, col(c0) + m - 1, m)
        c.number_format = MONTH_HDR


def _store_rows(ws, r, row0, count=30, with_plat=True):
    for i in range(count):
        row = row0 + i
        k = ST0 + i
        auto(ws, row, 'A', f'=IF({r.X(DP)}$A${k}="","",{r.X(DP)}$A${k})')
        if with_plat:
            auto(ws, row, 'B', f'=IF(A{row}="","",{r.X(DP)}$B${k})')


def _dz(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zw, zj, jc = r.zw, r.zj, r.X(JC)
    title(ws, 'A076 拼多多对账（店铺余额·批次·营销活动，多店铺）', 'O')
    note(ws, '怎么核才准：① 先看「二」各店铺本月净额跟各自账务明细「#总计」对上没有；「一」可以在 B3 选单个店铺按月看；'
             '② 补贴汇入、技术服务费返还在账务明细里只有一笔总数，备注里有批次号——拿批次号去对账单里找同批次的明细，合计要等于到账金额（「三」只列对不上的）；'
             '③ 营销活动逐单：应结＝报名价－活动价＋补贴券（「四」只列不一致的）；④ 技术服务费逐单在「技术服务费核对」表。'
             '对账单是按结算时间出的，账务明细是按到账月份出的，月份不一样就会「对不上」，要按批次号对。', 'O', height=60)
    widths(ws, {'A': 20, 'B': 16, 'C': 12, 'D': 12, 'E': 12, 'F': 12, 'G': 12, 'H': 12, 'I': 12, 'J': 24, 'K': 22,
                'L': 12, 'M': 12, 'N': 12, 'O': 12, 'P': 7, 'Q': 10})
    ws.freeze_panes = 'C6'
    crit = selector(ws, 3, 'A', 'B', 'Q')
    head(ws, 3, 'P', '(条件)', helper=True)
    section(ws, 4, '一、按月店铺余额（单位：元，收入正、支出负；B3 选店铺，「（全部）」＝所有店铺加起来）')
    head(ws, 5, 'A', '账务类型'); head(ws, 5, 'B', '利润表归类'); _months(ws, 5); head(ws, 5, 'O', '全年合计')
    ws.row_dimensions[5].height = 30
    ymc = lambda c: f'{YEAR}*100+{c}$5'
    for i in range(MAP1 - MAP0 + 1):
        row = 6 + i
        k = MAP0 + i
        auto(ws, row, 'A', f'=IF({jc}$B${k}="","",{jc}$B${k})')
        auto(ws, row, 'B', f'=IF(A{row}="","",{jc}$C${k})')
        for m in range(12):          # a name used again further down counts once (two codes can share a name)
            c = get_column_letter(3 + m)
            auto(ws, row, c, f'=IF(OR($A{row}="",COUNTIF($A$5:$A{row - 1},$A{row})>0),0,'
                             f'SUMIFS({zw("net")},{zw("cat")},$A{row},{zw("ym")},{ymc(c)},{zw("store")},{crit}))', MONEY)
        auto(ws, row, 'O', f'=SUM(C{row}:N{row})', MONEY)
    r_other = 6 + (MAP1 - MAP0 + 1)          # 46
    auto(ws, r_other, 'A', '其他未归类'); auto(ws, r_other, 'B', '其他费用')
    for m in range(12):
        c = get_column_letter(3 + m)
        auto(ws, r_other, c, f'=SUMIFS({zw("net")},{zw("cat")},"其他未归类",{zw("ym")},{ymc(c)},{zw("store")},{crit})', MONEY)
    auto(ws, r_other, 'O', f'=SUM(C{r_other}:N{r_other})', MONEY)
    rn, rt, rd, rb, re_, rw, rwd, rbz, rbzd = range(r_other + 1, r_other + 10)   # 47..55
    labels = {rn: '本月净额（上面合计）', rt: '账务明细「#总计」', rd: '差异（应为 0）', rb: '月初店铺余额', re_: '月末店铺余额',
              rw: '资金台帐记的提现', rwd: '提现差异（台帐－账务明细，应为 0）', rbz: '资金台帐记的保证金（店铺余额交／退）',
              rbzd: '保证金差异（台帐－账务明细，应为 0）'}
    for row, lab in labels.items():
        total(ws, row, 'A', lab); total(ws, row, 'B')

    def wd(store_crit, ym_expr, attr):
        """net amount moved out of platform accounts in 资金台帐 for transfers (内部转账) or deposits (保证金)."""
        if attr == '内部转账':
            return (f'SUMIFS({zj("out")},{zj("acct")},{store_crit},{zj("acct_type")},"平台余额",{zj("attr")},"内部转账",{zj("ym")},{ym_expr})'
                    f'-SUMIFS({zj("inc")},{zj("acct")},{store_crit},{zj("acct_type")},"平台余额",{zj("attr")},"内部转账",{zj("ym")},{ym_expr})'
                    f'+SUMIFS({zj("inc")},{zj("peer")},{store_crit},{zj("peer_type")},"平台余额",{zj("attr")},"内部转账",{zj("ym")},{ym_expr})'
                    f'-SUMIFS({zj("out")},{zj("peer")},{store_crit},{zj("peer_type")},"平台余额",{zj("attr")},"内部转账",{zj("ym")},{ym_expr})')
        return (f'SUMIFS({zj("out")},{zj("acct")},{store_crit},{zj("acct_type")},"平台余额",{zj("attr")},"保证金",{zj("ym")},{ym_expr})'
                f'-SUMIFS({zj("inc")},{zj("acct")},{store_crit},{zj("acct_type")},"平台余额",{zj("attr")},"保证金",{zj("ym")},{ym_expr})')

    for m in range(12):
        c = get_column_letter(3 + m)
        ym = ymc(c)
        total(ws, rn, c, f'=SUM({c}6:{c}{r_other})', MONEY)
        total(ws, rt, c, f'=IF(COUNTIFS({zw("total")},">-9E+99",{zw("ym")},{ym},{zw("store")},{crit})=0,"",SUMIFS({zw("total")},{zw("ym")},{ym},{zw("store")},{crit}))', MONEY)
        total(ws, rd, c, f'=IF({c}{rt}="",IF({c}{rn}=0,"","没粘#总计"),ROUND({c}{rn}-{c}{rt},2))', MONEY)
        if m == 0:
            total(ws, rb, c, f'=SUMIFS({jc}$C${ACC0}:$C${ACC1},{jc}$B${ACC0}:$B${ACC1},"平台余额",{jc}$A${ACC0}:$A${ACC1},{crit})'
                             f'+SUMIFS({zw("net")},{zw("store")},{crit},{zw("ym")},"<"&({YEAR}*100+1))', MONEY)
        else:
            total(ws, rb, c, f'={get_column_letter(2 + m)}{re_}', MONEY)
        total(ws, re_, c, f'={c}{rb}+{c}{rn}', MONEY)
        total(ws, rw, c, f'={wd(crit, ym, "内部转账")}', MONEY)
        total(ws, rwd, c, f'=ROUND({c}{rw}+SUMIFS({zw("net")},{zw("pl")},"提现",{zw("ym")},{ym},{zw("store")},{crit}),2)', MONEY)
        total(ws, rbz, c, f'={wd(crit, ym, "保证金")}', MONEY)
        total(ws, rbzd, c, f'=ROUND({c}{rbz}+SUMIFS({zw("net")},{zw("pl")},"保证金",{zw("ym")},{ym},{zw("store")},{crit}),2)', MONEY)
    for row in (rn, rw, rwd, rbz, rbzd):
        total(ws, row, 'O', f'=SUM(C{row}:N{row})', MONEY)
    for row in (rt, rd, rb, re_):
        total(ws, row, 'O')
    cf_bad(ws, f'C{rd}:N{rd}', f'AND(C{rd}<>"",OR(NOT(ISNUMBER(C{rd})),C{rd}<>0))')
    cf_bad(ws, f'C{rwd}:N{rwd}', f'C{rwd}<>0')
    cf_bad(ws, f'C{rbzd}:N{rbzd}', f'C{rbzd}<>0')

    # ---- 二、各店铺本月对账
    s2 = 57
    section(ws, s2, '二、各店铺本月对账（月份见首页；店铺来自录入本「店铺仓库」）')
    heads(ws, s2 + 1, 'A', ['店铺', '平台', '本月净额', '账务明细\n#总计', '差异\n(应为 0)', '月初余额', '月末余额', '台帐记的提现',
                            '提现差异\n(应为 0)', '台帐记的保证金\n(店铺余额交/退)', '保证金差异\n(应为 0)', '未归类金额', '资金账户\n当前余额'])
    row0 = s2 + 2   # 59
    _store_rows(ws, r, row0)
    for i in range(31):
        row = row0 + i
        if i == 30:
            auto(ws, row, 'A', PUB); auto(ws, row, 'B', '')
            sc = '""'
        else:
            sc = f'$A{row}'
        guard = f'$A{row}=""' if i < 30 else 'FALSE'
        auto(ws, row, 'C', f'=IF({guard},0,SUMIFS({zw("net")},{zw("store")},{sc},{zw("ym")},{YM}))', MONEY)
        auto(ws, row, 'D', f'=IF({guard},"",IF(COUNTIFS({zw("total")},">-9E+99",{zw("ym")},{YM},{zw("store")},{sc})=0,"",SUMIFS({zw("total")},{zw("ym")},{YM},{zw("store")},{sc})))', MONEY)
        auto(ws, row, 'E', f'=IF({guard},"",IF(D{row}="",IF(C{row}=0,"","没粘#总计"),ROUND(C{row}-D{row},2)))', MONEY)
        auto(ws, row, 'F', f'=IF({guard},0,SUMIFS({jc}$C${ACC0}:$C${ACC1},{jc}$A${ACC0}:$A${ACC1},{sc},{jc}$B${ACC0}:$B${ACC1},"平台余额")'
                           f'+SUMIFS({zw("net")},{zw("store")},{sc},{zw("ym")},"<"&{YM}))', MONEY)
        auto(ws, row, 'G', f'=F{row}+C{row}', MONEY)
        auto(ws, row, 'H', f'=IF({guard},0,{wd(sc, YM, "内部转账")})', MONEY)
        auto(ws, row, 'I', f'=IF({guard},0,ROUND(H{row}+SUMIFS({zw("net")},{zw("pl")},"提现",{zw("ym")},{YM},{zw("store")},{sc}),2))', MONEY)
        auto(ws, row, 'J', f'=IF({guard},0,{wd(sc, YM, "保证金")})', MONEY)
        auto(ws, row, 'K', f'=IF({guard},0,ROUND(J{row}+SUMIFS({zw("net")},{zw("pl")},"保证金",{zw("ym")},{YM},{zw("store")},{sc}),2))', MONEY)
        auto(ws, row, 'L', f'=IF({guard},0,SUMIFS({zw("net")},{zw("cat")},"其他未归类",{zw("ym")},{YM},{zw("store")},{sc}))', MONEY)
        if i < 30:
            auto(ws, row, 'M', f'=IF(OR($A{row}="",$B{row}="线下"),"",IFERROR(INDEX({jc}$D${ACC0}:$D${ACC1},MATCH($A{row},{jc}$A${ACC0}:$A${ACC1},0)),""))', MONEY)
        else:
            auto(ws, row, 'M')
    tot = row0 + 31   # 90
    total(ws, tot, 'A', '合计'); total(ws, tot, 'B')
    for c in 'CDEFGHIJKLM':
        total(ws, tot, c, f'=SUM({c}{row0}:{c}{tot - 1})', MONEY)
    cf_bad(ws, f'E{row0}:E{tot - 1}', f'AND(E{row0}<>"",OR(NOT(ISNUMBER(E{row0})),E{row0}<>0))')
    cf_bad(ws, f'I{row0}:I{tot - 1}', f'I{row0}<>0')
    cf_bad(ws, f'K{row0}:K{tot - 1}', f'K{row0}<>0')
    cf_bad(ws, f'L{row0}:L{tot - 1}', f'L{row0}<>0')

    # ---- 三、批次核对（只列对不上的）
    s3 = tot + 2   # 92
    section(ws, s3, '三、批次核对（只列对不上的；全部批次的结论在录入本「粘贴_账务明细」V 列、营销／返还 W 列，可以筛选）')
    a0 = s3 + 1    # 93
    section(ws, a0, 'A. 账务明细里到账的批次（补贴汇入／技术服务费返还）→ 对账单里同批次号的合计')
    auto(ws, a0, 'P', f'={r.cell(ZW, f"${ZWc["batch_prob"]}${ZW1}")}', INT)
    plain(ws, a0, 'Q', '← 对不上的批数')
    heads(ws, a0 + 1, 'A', ['序', '店铺', '到账时间', '类型', '批次号', '到账金额', '营销活动对账单', '服务费返还账单', '对账单笔数', '差额', '结论'])
    head(ws, a0 + 1, 'P', '(位置)', helper=True)
    yx, fh = r.yx, r.fh
    for i in range(100):
        row = a0 + 2 + i
        auto(ws, row, 'A', i + 1, INT)
        helper(ws, row, 'P', f'=IF(A{row}>$P${a0},"",MATCH(A{row},{zw("batch_prob")},0))')
        ix = lambda k: f'=IF($P{row}="","",INDEX({zw(k)},$P{row}))'
        auto(ws, row, 'B', ix('store')); auto(ws, row, 'C', ix('time'), DATETIME_M); auto(ws, row, 'D', ix('cat'))
        auto(ws, row, 'E', ix('batch')); auto(ws, row, 'F', ix('net'), MONEY)
        auto(ws, row, 'G', f'=IF($P{row}="","",SUMIFS({yx("settle")},{yx("batch")},$E{row}))', MONEY)
        auto(ws, row, 'H', f'=IF($P{row}="","",SUMIFS({fh("amt")},{fh("batch")},$E{row}))', MONEY)
        auto(ws, row, 'I', f'=IF($P{row}="","",COUNTIFS({yx("batch")},$E{row})+COUNTIFS({fh("batch")},$E{row}))', INT)
        auto(ws, row, 'J', f'=IF($P{row}="","",ROUND(F{row}-G{row}-H{row},2))', MONEY)
        auto(ws, row, 'K', ix('batch_state'))
    cf_bad(ws, f'K{a0 + 2}:K{a0 + 101}', f'K{a0 + 2}<>""')
    b0 = a0 + 103   # 196
    section(ws, b0, 'B. 对账单里的批次 → 账务明细里到账了没有（只列对不上的）')
    auto(ws, b0, 'P', f'={r.cell(YX, f"${YXc["batch_prob"]}${YX1}")}', INT)
    auto(ws, b0, 'Q', f'={r.cell(FH, f"${FHc["batch_prob"]}${FH1}")}', INT)
    plain(ws, b0, 'R', '← 营销活动、服务费返还对不上的批数')
    heads(ws, b0 + 1, 'A', ['序', '来源', '店铺', '批次号', '结算时间', '笔数', '对账单合计', '账务明细到账', '差额', '结论'])
    head(ws, b0 + 1, 'P', '(位置)', helper=True)
    for i in range(100):
        row = b0 + 2 + i
        auto(ws, row, 'A', i + 1, INT)
        auto(ws, row, 'B', f'=IF(A{row}<=$P${b0},"营销活动",IF(A{row}<=$P${b0}+$Q${b0},"服务费返还",""))')
        helper(ws, row, 'P', f'=IF(B{row}="营销活动",MATCH(A{row},{yx("batch_prob")},0),IF(B{row}="服务费返还",MATCH(A{row}-$P${b0},{fh("batch_prob")},0),""))')
        pick = lambda k: f'=IF($P{row}="","",IF($B{row}="营销活动",INDEX({yx(k)},$P{row}),INDEX({fh(k)},$P{row})))'
        auto(ws, row, 'C', pick('store')); auto(ws, row, 'D', pick('batch')); auto(ws, row, 'E', pick('settle_time'))
        auto(ws, row, 'F', f'=IF($P{row}="","",COUNTIFS({yx("batch")},$D{row})+COUNTIFS({fh("batch")},$D{row}))', INT)
        auto(ws, row, 'G', pick('batch_sum'), MONEY)
        auto(ws, row, 'H', f'=IF($P{row}="","",SUMIFS({zw("net")},{zw("batch")},$D{row}))', MONEY)
        auto(ws, row, 'I', f'=IF($P{row}="","",ROUND(H{row}-G{row},2))', MONEY)
        auto(ws, row, 'J', pick('batch_state'))
    cf_bad(ws, f'J{b0 + 2}:J{b0 + 101}', f'J{b0 + 2}<>""')

    # ---- 四、营销活动逐单
    s4 = b0 + 103   # 299
    section(ws, s4, '四、营销活动逐单核对：应结＝成本金额（报名价）－商品售价（活动价）＋备注里的补贴优惠券，跟结算总金额比')
    for c, lab in zip('ACEGI', ['对账单笔数', '应结合计', '结算合计', '补贴券合计', '不一致笔数']):
        plain(ws, s4 + 1, c, lab)
    auto(ws, s4 + 2, 'A', f'=COUNT({yx("settle")})', INT)
    auto(ws, s4 + 2, 'C', f'=SUM({yx("due")})', MONEY)
    auto(ws, s4 + 2, 'E', f'=SUM({yx("settle")})', MONEY)
    auto(ws, s4 + 2, 'G', f'=SUM({yx("coupon")})', MONEY)
    auto(ws, s4 + 2, 'I', f'=COUNTIF({yx("verdict")},"不一致")', INT)
    section(ws, s4 + 3, '不一致的单（最多列 100 笔，全部的去「粘贴_营销活动」按「结论」筛选）')
    heads(ws, s4 + 4, 'A', ['序', '店铺', '订单号', '商品名称', '活动价', '报名价', '补贴券', '应结', '结算总金额', '差额', '批次号'])
    head(ws, s4 + 4, 'P', '(位置)', helper=True)
    for i in range(100):
        row = s4 + 5 + i
        auto(ws, row, 'A', i + 1, INT)
        helper(ws, row, 'P', f'=IFERROR(MATCH(A{row},{yx("bad_seq")},0),"")')
        ix = lambda col_letter: f'=IF($P{row}="","",INDEX({r.c(YX, col_letter, 4, YX1)},$P{row}))'
        auto(ws, row, 'B', ix(YXc['store'])); auto(ws, row, 'C', ix('A')); auto(ws, row, 'D', ix('E'))
        auto(ws, row, 'E', ix('F'), MONEY); auto(ws, row, 'F', ix('G'), MONEY); auto(ws, row, 'G', ix(YXc['coupon']), MONEY)
        auto(ws, row, 'H', ix(YXc['due']), MONEY); auto(ws, row, 'I', ix(YXc['settle']), MONEY)
        auto(ws, row, 'J', ix(YXc['diff']), MONEY); auto(ws, row, 'K', ix('I'))


# ===================================================================================== 技术服务费核对
def _js(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zw, fh = r.zw, r.fh
    title(ws, 'A076 技术服务费核对（百亿补贴技术服务费 1.4% 返还，逐单，多店铺）', 'M')
    note(ws, '百亿补贴的单，确认收货时账务明细扣「基础技术服务费 0.6%」＋「百亿补贴技术服务费 1.4%」；1.4% 这部分平台过后按批次返还（返还账单一单一行，账务明细里只有一笔批次总额）。'
             '返还一般晚一个月左右，所以要把扣费那个月和返还那个月的账务明细都粘进录入本。'
             '「二」按店铺汇总；「四」只列有问题的单（扣了还没返、少返、返了又扣回）；全部单的状态在录入本「粘贴_账务明细」T 列，可以筛选。', 'M', height=60)
    widths(ws, {'A': 6, 'B': 26, 'C': 24, 'D': 16, 'E': 26, 'F': 11, 'G': 12, 'H': 11, 'I': 10, 'J': 16, 'K': 24,
                'L': 12, 'M': 7})
    section(ws, 4, '一、汇总（全部店铺）')
    left = [('返还账单：返还笔数', f'=COUNTIFS({fh("kind")},"返还")', INT), ('返还合计', f'=SUMIFS({fh("amt")},{fh("kind")},"返还")', MONEY),
            ('扣回笔数（-t01）', f'=COUNTIFS({fh("kind")},"扣回")', INT), ('扣回合计', f'=SUMIFS({fh("amt")},{fh("kind")},"扣回")', MONEY),
            ('净返还', '=C6+C8', MONEY), ('账务明细里找不到这单（笔）', f'=COUNTIFS({fh("found")},"没有",{fh("kind")},"返还")', INT),
            ('　金额（扣费在更早月份）', f'=SUMIFS({fh("amt")},{fh("found")},"没有",{fh("kind")},"返还")', MONEY)]
    for i, (lab, f, fmt) in enumerate(left):
        plain(ws, 5 + i, 'B', lab); auto(ws, 5 + i, 'C', f, fmt)
    right = [('账务明细：扣了百亿费的订单数', f'=COUNTIFS({zw("cat")},"百亿补贴技术服务费",{zw("net")},"<0")', INT),
             ('实扣百亿费合计', f'=SUM({zw("by_fee")})', MONEY),
             ('订单已退款、不用返（单）', f'=COUNTIF({zw("by_state")},"订单已退款*")', INT),
             ('已返还（单）', f'=COUNTIF({zw("by_state")},"已返还")', INT),
             ('已返还金额', f'=SUMIFS({zw("by_back")},{zw("by_state")},"已返还")', MONEY),
             ('扣了还没返（单）', f'=COUNTIF({zw("by_state")},"扣了还没返")', INT),
             ('扣了还没返金额', f'=SUMIFS({zw("by_fee")},{zw("by_state")},"扣了还没返")', MONEY),
             ('少返／返了又扣回（单）', f'=COUNTIF({zw("by_state")},"少返*")+COUNTIF({zw("by_state")},"返了*")', INT)]
    for i, (lab, f, fmt) in enumerate(right):
        ws.merge_cells(f'E{5 + i}:G{5 + i}')
        plain(ws, 5 + i, 'E', lab); auto(ws, 5 + i, 'H', f, fmt)
    plain(ws, 5, 'J', '账务明细最后一天')
    auto(ws, 6, 'J', f'=MAX({zw("time")})', DATETIME_M)
    # ---- 二、各店铺
    section(ws, 14, '二、各店铺（扣了还没返超过 30 天的问客服）')
    heads(ws, 15, 'A', ['', '店铺', '扣了还没返(单)', '扣了还没返金额', '少返／扣回(单)', '已返还(单)', '返还账单找不到这单(笔)',
                        '返了又扣回(笔)', '返还合计'])
    for i in range(31):
        row = 16 + i
        if i < 30:
            k = ST0 + i
            auto(ws, row, 'B', f'=IF({r.X(DP)}$A${k}="","",{r.X(DP)}$A${k})')
            sc, guard = f'$B{row}', f'$B{row}=""'
        else:
            auto(ws, row, 'B', PUB)
            sc, guard = '""', 'FALSE'
        auto(ws, row, 'C', f'=IF({guard},"",COUNTIFS({zw("by_state")},"扣了还没返",{zw("store")},{sc}))', INT)
        auto(ws, row, 'D', f'=IF({guard},"",SUMIFS({zw("by_fee")},{zw("by_state")},"扣了还没返",{zw("store")},{sc}))', MONEY)
        auto(ws, row, 'E', f'=IF({guard},"",COUNTIFS({zw("by_state")},"少返*",{zw("store")},{sc})+COUNTIFS({zw("by_state")},"返了*",{zw("store")},{sc}))', INT)
        auto(ws, row, 'F', f'=IF({guard},"",COUNTIFS({zw("by_state")},"已返还",{zw("store")},{sc}))', INT)
        auto(ws, row, 'G', f'=IF({guard},"",COUNTIFS({fh("found")},"没有",{fh("kind")},"返还",{fh("store")},{sc}))', INT)
        auto(ws, row, 'H', f'=IF({guard},"",COUNTIFS({fh("kind")},"扣回",{fh("store")},{sc}))', INT)
        auto(ws, row, 'I', f'=IF({guard},"",SUMIFS({fh("amt")},{fh("kind")},"返还",{fh("store")},{sc}))', MONEY)
    total(ws, 47, 'B', '合计')
    for c in 'CDEFGHI':
        total(ws, 47, c, f'=SUM({c}16:{c}46)', MONEY if c in 'DI' else INT)
    # ---- 三、返了又扣回
    section(ws, 49, '三、返了又扣回（返还账单里订单号带 -t01 的负数行，最多列 50 笔）')
    heads(ws, 50, 'A', ['序', '店铺', '账单订单号', '原订单号', '批次号', '金额', '结算时间'])
    head(ws, 50, 'M', '(位置)', helper=True)
    for i in range(50):
        row = 51 + i
        auto(ws, row, 'A', i + 1, INT)
        helper(ws, row, 'M', f'=IFERROR(MATCH(A{row},{fh("claw_seq")},0),"")')
        ix = lambda k: f'=IF($M{row}="","",INDEX({fh(k)},$M{row}))'
        auto(ws, row, 'B', ix('store')); auto(ws, row, 'C', ix('order')); auto(ws, row, 'D', ix('orig'))
        auto(ws, row, 'E', ix('batch')); auto(ws, row, 'F', ix('amt'), MONEY); auto(ws, row, 'G', ix('settle_time'))
    # ---- 四、有问题的单
    section(ws, 102, '四、有问题的单：扣了还没返／少返／返了又扣回（最多列 500 单；全部单的状态在录入本「粘贴_账务明细」T 列）')
    heads(ws, 103, 'A', ['序', '店铺', '订单号', '扣费时间', '订单价', '应返(1.4%)', '实扣百亿费', '已返还', '扣回', '待返', '状态',
                         '距账务明细\n最后一天(天)'])
    head(ws, 103, 'M', '(位置)', helper=True)
    nprob = r.cell(ZW, f'${ZWc["by_prob"]}${ZW1}')
    for i in range(500):
        row = 104 + i
        auto(ws, row, 'A', i + 1, INT)
        helper(ws, row, 'M', f'=IF(A{row}>{nprob},"",MATCH(A{row},{zw("by_prob")},0))')
        ix = lambda k: f'=IF($M{row}="","",INDEX({zw(k)},$M{row}))'
        auto(ws, row, 'B', ix('store')); auto(ws, row, 'C', ix('order')); auto(ws, row, 'D', ix('time'), DATETIME_M)
        auto(ws, row, 'E', f'=IF($M{row}="","",SUMIFS({zw("net")},{zw("order")},$C{row},{zw("cat")},"订单收入")+SUMIFS({zw("net")},{zw("order")},$C{row},{zw("cat")},"优惠券结算"))', MONEY)
        auto(ws, row, 'F', f'=IF($M{row}="","",ROUND(E{row}*0.014,2))', MONEY)
        auto(ws, row, 'G', ix('by_fee'), MONEY); auto(ws, row, 'H', ix('by_back'), MONEY); auto(ws, row, 'I', ix('by_claw'), MONEY)
        auto(ws, row, 'J', f'=IF($M{row}="","",ROUND(G{row}-H{row}-I{row},2))', MONEY)
        auto(ws, row, 'K', ix('by_state'))
        auto(ws, row, 'L', f'=IF($M{row}="","",INT($J$6)-INT(D{row}))', INT)
    ws.auto_filter.ref = 'A103:L603'
    cf_bad(ws, 'K104:K603', 'K104<>""')
    cf_bad(ws, 'L104:L603', 'AND(ISNUMBER(L104),L104>30)')


# ===================================================================================== 库存
def _kc(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    cg, xs, db, jc, dp = r.cg, r.xs, r.db, r.X(JC), r.X(DP)
    title(ws, 'A076 库存（期初＋采购±调拨－销售＝结存，按仓库）', 'AB')
    note(ws, '成本算法：全期一次加权平均——每个商品 加权单价＝（期初金额＋采购金额）÷（期初数量＋采购数量），所有仓库一起算一个单价；销售成本＝销售数量×加权单价。'
             '期初在录入本「基础资料」按仓库填，盘点后改。分仓结存＝该仓期初＋该仓采购＋调入－调出－该仓销售（仓库按管家婆导出里的仓库列）。'
             '右边 12 列是年份内各月销售数量。采购、销售都是全部明细（不按年份截）；建议一年一套录入本，年底把结存抄成下一年期初。', 'AB', height=60)
    widths(ws, {'A': 44, 'B': 12, 'C': 11, 'D': 13, 'E': 11, 'F': 13, 'G': 11, 'H': 11, 'I': 13, 'J': 11, 'K': 13, 'L': 26,
                'M': 12, 'N': 12, 'O': 12, 'P': 12})
    for m in range(12):
        ws.column_dimensions[get_column_letter(17 + m)].width = 7
    ws.freeze_panes = 'B16'
    section(ws, 4, '一、各仓库汇总')
    heads(ws, 5, 'A', ['仓库', '期初数量', '期初金额', '采购数量', '采购金额', '调入数量', '调出数量', '销售数量', '结存数量',
                       '结存金额', '营业中店铺数'])
    for k in range(N_WH):
        row = 6 + k
        w = f'{dp}$M${WH0 + k}'
        pc = PRD_WH_COLS[k]
        pcol = get_column_letter(13 + k)     # M..P in the product table
        auto(ws, row, 'A', f'=IF({w}="","",{w})')
        auto(ws, row, 'B', f'=IF($A{row}="",0,SUM({jc}${pc}${PRD0}:${pc}${PRD1}))', QTY)
        auto(ws, row, 'C', f'=IF($A{row}="",0,SUMPRODUCT({jc}${pc}${PRD0}:${pc}${PRD1},{jc}$S${PRD0}:$S${PRD1}))', MONEY)
        auto(ws, row, 'D', f'=IF($A{row}="",0,SUMIFS({cg("qty")},{cg("wh")},$A{row}))', QTY)
        auto(ws, row, 'E', f'=IF($A{row}="",0,SUMIFS({cg("amt")},{cg("wh")},$A{row}))', MONEY)
        auto(ws, row, 'F', f'=IF($A{row}="",0,SUMIFS({db("qty")},{db("wh_in")},$A{row}))', QTY)
        auto(ws, row, 'G', f'=IF($A{row}="",0,SUMIFS({db("qty")},{db("wh_out")},$A{row}))', QTY)
        auto(ws, row, 'H', f'=IF($A{row}="",0,SUMIFS({xs("qty")},{xs("wh")},$A{row}))', QTY)
        auto(ws, row, 'I', f'=B{row}+D{row}+F{row}-G{row}-H{row}', QTY)
        auto(ws, row, 'J', f'=ROUND(SUMPRODUCT(${pcol}$16:${pcol}$315,$AC$16:$AC$315),2)', MONEY)
        auto(ws, row, 'K', f'=IF($A{row}="","",COUNTIFS({dp}$C${ST0}:$C${ST1},$A{row},{dp}$D${ST0}:$D${ST1},"<>已关店"))', INT)
    plain(ws, 10, 'A', '尾差（已卖完商品的单价四舍五入等）')
    for c in 'BCDEFGHI':
        auto(ws, 10, c)
    auto(ws, 10, 'J', '=ROUND(K15-SUM(J6:J9),2)', MONEY)
    auto(ws, 10, 'K')
    total(ws, 11, 'A', '合计')
    for c in 'BCDEFGHIJ':
        total(ws, 11, c, f'=SUM({c}6:{c}10)', MONEY if c in 'CEJ' else QTY)
    total(ws, 11, 'K')
    plain(ws, 12, 'A', '单据里仓库名不对的')
    ws.merge_cells('B12:K12')
    c = auto(ws, 12, 'B', f'=IF(ROUND(SUM({xs("qty")})-H11,2)<>0,"销售有 "&ROUND(SUM({xs("qty")})-H11,2)&" 个数量的仓库名不在店铺仓库表；","")'
                          f'&IF(ROUND(SUM({cg("qty")})-D11,2)<>0,"采购有 "&ROUND(SUM({cg("qty")})-D11,2)&" 个数量的仓库名不在店铺仓库表","")')
    c.font = F_WARN
    section(ws, 13, '二、按商品（加权单价＝所有仓库一起算）')
    heads(ws, 14, 'A', ['商品名称', '品牌', '期初数量', '期初金额', '采购数量', '采购金额', '销售数量', '加权单价', '销售成本',
                        '结存数量', '结存金额', '提示'])
    for k in range(N_WH):
        head(ws, 14, 13 + k, f'="结存·"&IF({dp}$M${WH0 + k}="","仓库{k + 1}",{dp}$M${WH0 + k})')
    _months(ws, 14, 'Q')
    head(ws, 14, 'AC', '结存单价\n(分仓金额用)', helper=True)
    ws.column_dimensions['AC'].width = 10
    total(ws, 15, 'A', '合计'); total(ws, 15, 'B')
    for c in 'CDEFGIJK':
        total(ws, 15, c, f'=SUM({c}16:{c}315)', MONEY if c in 'DFIK' else QTY)
    total(ws, 15, 'H')
    c = total(ws, 15, 'L', f'=IF(ROUND(SUM({xs("qty")})-G15,2)<>0,"有 "&ROUND(SUM({xs("qty")})-G15,2)&" 个销售数量的商品不在基础资料","")'
                           f'&IF(ROUND(SUM({cg("qty")})-E15,2)<>0,"；采购有 "&ROUND(SUM({cg("qty")})-E15,2)&" 个不在基础资料","")')
    c.font = F_WARN
    c.alignment = A_WRAP
    for k in range(N_WH):
        cl = get_column_letter(13 + k)
        total(ws, 15, cl, f'=SUM({cl}16:{cl}315)', QTY)
    for m in range(12):
        cl = get_column_letter(17 + m)
        total(ws, 15, cl, f'=SUM({cl}16:{cl}315)', QTY)
    for i in range(PRD1 - PRD0 + 1):
        row = 16 + i
        k = PRD0 + i
        auto(ws, row, 'A', f'=IF({jc}$P${k}="","",{jc}$P${k})')
        auto(ws, row, 'B', f'=IF(A{row}="","",{jc}$Q${k}&"")')
        auto(ws, row, 'C', f'=IF(A{row}="",0,N({jc}$X${k}))', QTY)
        auto(ws, row, 'D', f'=IF(A{row}="",0,N({jc}$Y${k}))', MONEY)
        auto(ws, row, 'E', f'=IF(A{row}="",0,N({jc}$Z${k}))', QTY)
        auto(ws, row, 'F', f'=IF(A{row}="",0,N({jc}$AA${k}))', MONEY)
        auto(ws, row, 'G', f'=IF(A{row}="",0,SUMIFS({xs("qty")},{xs("name")},$A{row}))', QTY)
        auto(ws, row, 'H', f'=IF(A{row}="",0,N({jc}$AB${k}))', MONEY)
        auto(ws, row, 'I', f'=ROUND(G{row}*H{row},2)', MONEY)
        auto(ws, row, 'J', f'=C{row}+E{row}-G{row}', QTY)
        auto(ws, row, 'K', f'=ROUND(D{row}+F{row}-I{row},2)', MONEY)
        auto(ws, row, 'L', f'=IF(A{row}="","",IF(J{row}<0,"负库存：漏记采购或期初不准",IF(AND(G{row}>0,C{row}+E{row}=0),"没进货就卖了",'
                           f'IF(MIN(M{row}:P{row})<0,"有仓库是负数：漏记调拨或仓库选错",IF(ROUND(M{row}+N{row}+O{row}+P{row}-J{row},2)<>0,"分仓合计≠总结存：有单据仓库名不对","")))))')
        for kk in range(N_WH):
            w = f'{dp}$M${WH0 + kk}'
            auto(ws, row, 13 + kk, f'=IF(OR($A{row}="",{w}=""),0,N({jc}${PRD_WH_COLS[kk]}${k})+SUMIFS({cg("qty")},{cg("name")},$A{row},{cg("wh")},{w})'
                                   f'+SUMIFS({db("qty")},{db("name")},$A{row},{db("wh_in")},{w})-SUMIFS({db("qty")},{db("name")},$A{row},{db("wh_out")},{w})'
                                   f'-SUMIFS({xs("qty")},{xs("name")},$A{row},{xs("wh")},{w}))', QTY)
        for m in range(12):
            cl = get_column_letter(17 + m)
            auto(ws, row, cl, f'=IF($A{row}="",0,SUMIFS({xs("qty")},{xs("name")},$A{row},{xs("ym")},{YEAR}*100+{cl}$14))', QTY)
        helper(ws, row, 'AC', f'=IF(OR($A{row}="",J{row}=0),0,K{row}/J{row})', MONEY)
    ws.auto_filter.ref = 'A14:AB315'
    cf_bad(ws, 'L16:L315', 'L16<>""')
    cf_bad(ws, 'M16:P315', 'M16<0')
    cf_bad(ws, 'I6:I9', 'I6<0')


# ===================================================================================== 往来
def _wl(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    cg, xs, zj, jc, dp = r.cg, r.xs, r.zj, r.X(JC), r.X(DP)
    title(ws, 'A076 往来（供应商应付／客户应收）', 'L')
    note(ws, '采购额、销售额来自录入本的采购入库、销售出库（全部明细）；已付款、已收款来自资金台帐里「属性＝往来」且选了这个往来单位的行（付出去记支出、收进来记收入）。'
             '应付＝期初应付＋采购－付款；应收＝期初应收＋销售－收款；既是供应商又是客户的两边轧差。'
             '拼多多店铺对应的客户（所属店铺是拼多多店铺，或名字带「拼多多」）货款走平台，看「拼多多对账」，这里不算应收（L 列＝是）。', 'L')
    widths(ws, {'A': 30, 'B': 20, 'C': 12, 'D': 13, 'E': 12, 'F': 12, 'G': 13, 'H': 12, 'I': 14, 'J': 14, 'K': 22, 'L': 8})
    ws.freeze_panes = 'B6'
    heads(ws, 4, 'A', ['往来单位', '类型·所属店铺', '期初应付', '采购额', '已付款', '期初应收', '销售额', '已收款',
                       '应付余额\n(我们欠对方)', '应收余额\n(对方欠我们)', '说明', '平台客户'])
    total(ws, 5, 'A', '合计'); total(ws, 5, 'B')
    for c in 'CDEFGHIJ':
        total(ws, 5, c, f'=SUM({c}6:{c}405)', MONEY)
    total(ws, 5, 'K'); total(ws, 5, 'L')
    for i in range(PTY1 - PTY0 + 1):
        row = 6 + i
        k = PTY0 + i
        auto(ws, row, 'A', f'=IF({jc}$I${k}="","",{jc}$I${k})')
        auto(ws, row, 'B', f'=IF(A{row}="","",{jc}$J${k}&IF({jc}$K${k}="","","·"&{jc}$K${k}))')
        auto(ws, row, 'L', f'=IF(A{row}="","",IF(OR(ISNUMBER(FIND("拼多多",A{row})),IFERROR(INDEX({dp}$B${ST0}:$B${ST1},MATCH({jc}$K${k},{dp}$A${ST0}:$A${ST1},0)),"线下")<>"线下"),"是",""))')
        auto(ws, row, 'C', f'=IF(A{row}="",0,N({jc}$L${k}))', MONEY)
        auto(ws, row, 'D', f'=IF(A{row}="",0,SUMIFS({cg("amt")},{cg("party")},$A{row}))', MONEY)
        auto(ws, row, 'E', f'=IF(A{row}="",0,SUMIFS({zj("out")},{zj("party")},$A{row},{zj("attr")},"往来"))', MONEY)
        auto(ws, row, 'F', f'=IF(A{row}="",0,N({jc}$M${k}))', MONEY)
        auto(ws, row, 'G', f'=IF(OR(A{row}="",L{row}="是"),0,SUMIFS({xs("amt")},{xs("party")},$A{row}))', MONEY)
        auto(ws, row, 'H', f'=IF(A{row}="",0,SUMIFS({zj("inc")},{zj("party")},$A{row},{zj("attr")},"往来"))', MONEY)
        auto(ws, row, 'I', f'=MAX(0,ROUND((C{row}+D{row}-E{row})-(F{row}+G{row}-H{row}),2))', MONEY)
        auto(ws, row, 'J', f'=MAX(0,ROUND((F{row}+G{row}-H{row})-(C{row}+D{row}-E{row}),2))', MONEY)
        auto(ws, row, 'K', f'=IF(A{row}="","",IF(L{row}="是","平台结算，看拼多多对账",IF(I{row}>0,"我们欠对方",IF(J{row}>0,"对方欠我们",""))))')
    ws.auto_filter.ref = 'A4:L405'


# ===================================================================================== 费用统计
def _fy(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj, jc = r.zj, r.X(JC)
    title(ws, 'A076 费用统计（费用项目 × 月，年份见首页，可选店铺）', 'N')
    note(ws, '来自资金台帐：选了费用项目的行，支出－收入（退回的费用记收入会冲减）。最下面跟「属性＝支出」的合计比，差额＝没选费用项目、或费用项目不在基础资料的支出。'
             '拼多多扣的技术服务费、体验计划、售后补偿、保证金扣款不在这里，在利润表「平台费用」。'
             'B3 可以选店铺：选「公共（未分店铺）」就是资金台帐 F 列没填店铺的费用。', 'N')
    widths(ws, {'A': 20, 'N': 13, 'O': 4, 'P': 10})
    for m in range(12):
        ws.column_dimensions[get_column_letter(2 + m)].width = 11
    ws.freeze_panes = 'B5'
    crit = selector(ws, 3, 'A', 'B', 'P')
    head(ws, 3, 'O', '', helper=True)
    head(ws, 4, 'A', '费用项目'); _months(ws, 4, 'B'); head(ws, 4, 'N', '全年合计')
    ws.row_dimensions[4].height = 30
    ymc = lambda c: f'{YEAR}*100+{c}$4'
    for i in range(EXP1 - EXP0 + 1):
        row = 5 + i
        k = EXP0 + i
        auto(ws, row, 'A', f'=IF({jc}$G${k}="","",{jc}$G${k})')
        for m in range(12):
            c = get_column_letter(2 + m)
            auto(ws, row, c, f'=IF($A{row}="",0,SUMIFS({zj("out")},{zj("exp")},$A{row},{zj("ym")},{ymc(c)},{zj("store")},{crit})'
                             f'-SUMIFS({zj("inc")},{zj("exp")},$A{row},{zj("ym")},{ymc(c)},{zj("store")},{crit}))', MONEY)
        auto(ws, row, 'N', f'=SUM(B{row}:M{row})', MONEY)
    total(ws, 55, 'A', '按项目合计')
    total(ws, 56, 'A', '台帐「属性＝支出」合计')
    total(ws, 57, 'A', '差额（没选项目的支出）')
    for m in range(13):
        c = get_column_letter(2 + m)
        total(ws, 55, c, f'=SUM({c}5:{c}54)', MONEY)
        if m < 12:
            total(ws, 56, c, f'=SUMIFS({zj("out")},{zj("attr")},"支出",{zj("ym")},{ymc(c)},{zj("store")},{crit})'
                             f'-SUMIFS({zj("inc")},{zj("attr")},"支出",{zj("ym")},{ymc(c)},{zj("store")},{crit})', MONEY)
        else:
            total(ws, 56, c, '=SUM(B56:M56)', MONEY)
        total(ws, 57, c, f'=ROUND({c}56-{c}55,2)', MONEY)


# ===================================================================================== 利润表
def _lr_block(ws, r, top, crit):
    """Rows of the simple P&L starting at `top` (header row); crit=None means the whole company."""
    xs, zw, zj, bz = r.xs, r.zw, r.zj, r.bz
    head(ws, top, 'A', '项目'); head(ws, top, 'B', '说明'); _months(ws, top); head(ws, top, 'O', '全年合计')
    ws.row_dimensions[top].height = 30
    ymc = lambda c: f'{YEAR}*100+{c}${top}'
    f_xs = (lambda: f',{xs("store")},{crit}') if crit else (lambda: '')
    f_zw = (lambda: f',{zw("store")},{crit}') if crit else (lambda: '')
    f_zj = (lambda: f',{zj("store")},{crit}') if crit else (lambda: '')
    f_bz = (lambda: f',{bz("store")},{crit}') if crit else (lambda: '')
    o = top - 4   # row offset relative to the company block (header on row 4)
    items = [
        (5, '销售收入－拼多多', '管家婆销售出库，渠道＝拼多多', lambda c: f'=SUMIFS({xs("amt")},{xs("chan")},"拼多多",{xs("ym")},{ymc(c)}{f_xs()})', False),
        (6, '销售收入－线下', '管家婆销售出库，渠道＝线下', lambda c: f'=SUMIFS({xs("amt")},{xs("chan")},"线下",{xs("ym")},{ymc(c)}{f_xs()})', False),
        (7, '销售收入－其他平台', '店铺平台选了「其他平台」的', lambda c: f'=SUMIFS({xs("amt")},{xs("chan")},"其他平台",{xs("ym")},{ymc(c)}{f_xs()})', False),
        (8, '销售收入合计', '', lambda c: f'={c}{5 + o}+{c}{6 + o}+{c}{7 + o}', True),
        (9, '销售成本', '录入本销售出库「销售成本」（数量×加权单价）', lambda c: f'=SUMIFS({xs("cost")},{xs("ym")},{ymc(c)}{f_xs()})', False),
        (10, '毛利', '', lambda c: f'={c}{8 + o}-{c}{9 + o}', True),
        (11, '技术服务费净额', '基础＋百亿补贴－返还（账务明细）', lambda c: f'=-SUMIFS({zw("net")},{zw("pl")},"技术服务费",{zw("ym")},{ymc(c)}{f_zw()})', False),
        (12, '消费者体验提升计划', '账务明细', lambda c: f'=-SUMIFS({zw("net")},{zw("pl")},"体验计划",{zw("ym")},{ymc(c)}{f_zw()})', False),
        (13, '售后补偿（扣申诉补回）', '账务明细', lambda c: f'=-SUMIFS({zw("net")},{zw("pl")},"售后补偿",{zw("ym")},{ymc(c)}{f_zw()})', False),
        (14, '保证金扣款（违规罚款／赔付）', '保证金台账「扣款」', lambda c: f'=SUMIFS({bz("amt")},{bz("biz")},"扣款",{bz("ym")},{ymc(c)}{f_bz()})', False),
        (15, '平台其他收支（未归类等）', '账务明细归到其他费用／其他收入的（支出为正）',
         lambda c: f'=-SUMIFS({zw("net")},{zw("pl")},"其他费用",{zw("ym")},{ymc(c)}{f_zw()})-SUMIFS({zw("net")},{zw("pl")},"其他收入",{zw("ym")},{ymc(c)}{f_zw()})', False),
        (16, '平台费用合计', '', lambda c: f'={c}{11 + o}+{c}{12 + o}+{c}{13 + o}+{c}{14 + o}+{c}{15 + o}', True),
        (17, '平台补贴（补贴汇入）', '营销活动结算到账（账务明细）', lambda c: f'=SUMIFS({zw("net")},{zw("pl")},"平台补贴",{zw("ym")},{ymc(c)}{f_zw()})', False),
        (18, '其他费用', '资金台帐 属性＝支出', lambda c: f'=SUMIFS({zj("out")},{zj("attr")},"支出",{zj("ym")},{ymc(c)}{f_zj()})-SUMIFS({zj("inc")},{zj("attr")},"支出",{zj("ym")},{ymc(c)}{f_zj()})', False),
        (19, '其他收入', '资金台帐 属性＝收入', lambda c: f'=SUMIFS({zj("inc")},{zj("attr")},"收入",{zj("ym")},{ymc(c)}{f_zj()})-SUMIFS({zj("out")},{zj("attr")},"收入",{zj("ym")},{ymc(c)}{f_zj()})', False),
        (20, '净利润（简易）', '毛利－平台费用＋平台补贴－其他费用＋其他收入', lambda c: f'={c}{10 + o}-{c}{16 + o}+{c}{17 + o}-{c}{18 + o}+{c}{19 + o}', True),
        (22, '参考：拼多多店铺回款净额', '订单收入＋优惠券结算－退款（账务明细）', lambda c: f'=SUMIFS({zw("net")},{zw("pl")},"店铺回款",{zw("ym")},{ymc(c)}{f_zw()})', False),
        (23, '参考：差额', '店铺回款－管家婆拼多多销售额', lambda c: f'={c}{22 + o}-{c}{5 + o}', False),
    ]
    for base, lab, desc, fn, is_total in items:
        row = base + o
        put = total if is_total else auto
        if is_total:
            total(ws, row, 'A', lab); total(ws, row, 'B', desc)
        else:
            plain(ws, row, 'A', lab); plain(ws, row, 'B', desc)
        for m in range(12):
            c = get_column_letter(3 + m)
            put(ws, row, c, fn(c), MONEY)
        put(ws, row, 'O', f'=SUM(C{row}:N{row})', MONEY)


def _lr(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, 'A076 简易利润表（按月，年份见首页）', 'O')
    note(ws, '上半部分是全公司（全部店铺＋线下＋公共）：销售收入、销售成本来自管家婆销售出库（成本＝数量×加权单价）；平台费用、平台补贴来自各店铺账务明细（按到账月份）；'
             '保证金扣款来自保证金台账；其他费用、其他收入来自资金台帐。下半部分在 B26 选一个店铺（或线下、公共）单独看。'
             '「参考」两行：拼多多店铺回款 vs 管家婆里拼多多渠道的销售额，差得多说明拼多多卖出的货在管家婆没逐单出库（库存会偏多、成本偏少）。', 'O', height=60)
    widths(ws, {'A': 30, 'B': 34, 'O': 12, 'P': 4, 'Q': 10})
    for m in range(12):
        ws.column_dimensions[get_column_letter(3 + m)].width = 11
    ws.freeze_panes = 'C5'
    _lr_block(ws, r, 4, None)
    section(ws, 25, '按店铺看（B26 选店铺／线下／公共）')
    crit = selector(ws, 26, 'A', 'B', 'Q')
    head(ws, 26, 'P', '', helper=True)
    _lr_block(ws, r, 27, crit)


# ===================================================================================== 分店铺利润
def _fd(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    xs, zw, zj, bz = r.xs, r.zw, r.zj, r.bz
    title(ws, 'A076 分店铺利润（店铺／渠道 × 利润项目）', 'Q')
    note(ws, '每行一个店铺／渠道（来自录入本「店铺仓库」），期间在 B3、D3 选（年份见首页；默认跟首页月份一样）。销售收入、成本按管家婆销售出库分到店铺；'
             '平台费用按各店铺账务明细；保证金扣款按保证金台账；其他费用、其他收入按资金台帐 F 列选的店铺，没选店铺的算「公共」。合计应等于利润表同期合计（最下面核对行）。', 'Q')
    widths(ws, {'A': 18, 'B': 9, 'C': 13, 'D': 13, 'E': 13, 'F': 13, 'G': 8, 'H': 11, 'I': 10, 'J': 10, 'K': 10, 'L': 10,
                'M': 11, 'N': 11, 'O': 11, 'P': 13, 'Q': 13, 'R': 4, 'S': 10, 'T': 10})
    ws.freeze_panes = 'B6'
    plain(ws, 3, 'A', '期间：从')
    inp(ws, 3, 'B', f"={MON}"); plain(ws, 3, 'C', '月 到')
    inp(ws, 3, 'D', f"={MON}"); plain(ws, 3, 'E', '月（年份见首页）')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'B3')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'D3')
    helper(ws, 3, 'S', f'={YEAR}*100+$B$3'); helper(ws, 3, 'T', f'={YEAR}*100+$D$3')
    p0, p1 = '$S$3', '$T$3'
    heads(ws, 5, 'A', ['店铺／渠道', '平台', '发货仓库', '销售收入', '销售成本', '毛利', '毛利率', '技术服务费', '体验计划', '售后补偿',
                       '保证金扣款', '平台其他', '平台补贴', '其他费用', '其他收入', '净利润（简易）', '参考：店铺回款'])
    for i in range(31):
        row = 6 + i
        if i < 30:
            k = ST0 + i
            auto(ws, row, 'A', f'=IF({r.X(DP)}$A${k}="","",{r.X(DP)}$A${k})')
            auto(ws, row, 'B', f'=IF(A{row}="","",{r.X(DP)}$B${k})')
            auto(ws, row, 'C', f'=IF(A{row}="","",{r.X(DP)}$C${k})')
            sc, g = f'$A{row}', f'$A{row}=""'
        else:
            auto(ws, row, 'A', PUB); auto(ws, row, 'B', ''); auto(ws, row, 'C', '')
            sc, g = '""', 'FALSE'
        per = lambda rng_ym: f'{rng_ym},">="&{p0},{rng_ym},"<="&{p1}'
        auto(ws, row, 'D', f'=IF({g},0,SUMIFS({xs("amt")},{xs("store")},{sc},{per(xs("ym"))}))', MONEY)
        auto(ws, row, 'E', f'=IF({g},0,SUMIFS({xs("cost")},{xs("store")},{sc},{per(xs("ym"))}))', MONEY)
        auto(ws, row, 'F', f'=D{row}-E{row}', MONEY)
        auto(ws, row, 'G', f'=IF(D{row}=0,"",F{row}/D{row})', PCT)
        zwp = lambda cat: f'SUMIFS({zw("net")},{zw("pl")},"{cat}",{zw("store")},{sc},{per(zw("ym"))})'
        auto(ws, row, 'H', f'=IF({g},0,-{zwp("技术服务费")})', MONEY)
        auto(ws, row, 'I', f'=IF({g},0,-{zwp("体验计划")})', MONEY)
        auto(ws, row, 'J', f'=IF({g},0,-{zwp("售后补偿")})', MONEY)
        auto(ws, row, 'K', f'=IF({g},0,SUMIFS({bz("amt")},{bz("biz")},"扣款",{bz("store")},{sc},{per(bz("ym"))}))', MONEY)
        auto(ws, row, 'L', f'=IF({g},0,-{zwp("其他费用")}-{zwp("其他收入")})', MONEY)
        auto(ws, row, 'M', f'=IF({g},0,{zwp("平台补贴")})', MONEY)
        zjp = lambda attr, a, b: (f'SUMIFS({zj(a)},{zj("attr")},"{attr}",{zj("store")},{sc},{per(zj("ym"))})'
                                  f'-SUMIFS({zj(b)},{zj("attr")},"{attr}",{zj("store")},{sc},{per(zj("ym"))})')
        auto(ws, row, 'N', f'=IF({g},0,{zjp("支出", "out", "inc")})', MONEY)
        auto(ws, row, 'O', f'=IF({g},0,{zjp("收入", "inc", "out")})', MONEY)
        auto(ws, row, 'P', f'=F{row}-H{row}-I{row}-J{row}-K{row}-L{row}+M{row}-N{row}+O{row}', MONEY)
        auto(ws, row, 'Q', f'=IF({g},0,{zwp("店铺回款")})', MONEY)
    total(ws, 37, 'A', '合计'); total(ws, 37, 'B'); total(ws, 37, 'C')
    for c in 'DEFHIJKLMNOPQ':
        total(ws, 37, c, f'=SUM({c}6:{c}36)', MONEY)
    total(ws, 37, 'G', '=IF(D37=0,"",F37/D37)', PCT)
    plain(ws, 38, 'A', '核对：利润表同期合计')
    plain(ws, 39, 'A', '差（应为 0）')
    sel = f"('{LR}'!$C$4:$N$4>=$B$3)*('{LR}'!$C$4:$N$4<=$D$3)"
    for c, lrrow in (('D', 8), ('E', 9), ('F', 10), ('P', 20)):
        auto(ws, 38, c, f"=SUMPRODUCT({sel}*'{LR}'!$C${lrrow}:$N${lrrow})", MONEY)
        auto(ws, 39, c, f'=ROUND({c}37-{c}38,2)', MONEY)
    cf_bad(ws, 'D39:P39', 'AND(ISNUMBER(D39),D39<>0)')


# ===================================================================================== 保证金
def _bzr(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj, bz = r.zj, r.bz
    title(ws, 'A076 保证金（店铺保证金／活动保证金，按店铺）', 'R')
    note(ws, '缴纳、退还来自资金台帐（收支类别＝店铺保证金／活动保证金，F 列选的店铺）；期初、扣款、其他增减来自保证金台账。余额＝期初＋缴纳－退还－扣款。'
             'N 列可以手填拼多多后台的保证金余额来核对，O 列是差异。右边三列是首页那个月的发生额。下面有入账方法。', 'R')
    widths(ws, {'A': 18, 'B': 9, 'M': 13, 'N': 14, 'O': 11})
    for c in 'CDEFGHIJKL':
        ws.column_dimensions[c].width = 11
    for c in 'PQR':
        ws.column_dimensions[c].width = 11
    ws.freeze_panes = 'C6'
    for c, lab in (('A', '店铺'), ('B', '状态'), ('M', '合计余额'), ('N', '后台余额\n（手填核对）'), ('O', '差异')):
        ws.merge_cells(f'{c}4:{c}5')
        head(ws, 4, c, lab); head(ws, 5, c, None)
    for c0, c1, lab in (('C', 'G', '店铺保证金'), ('H', 'L', '活动保证金'), ('P', 'R', '本月（月份见首页，两种合计）')):
        ws.merge_cells(f'{c0}4:{c1}4')
        for ci in range(col(c0), col(c1) + 1):
            head(ws, 4, ci, lab if ci == col(c0) else None)
    heads(ws, 5, 'C', ['期初', '缴纳', '退还', '扣款', '余额', '期初', '缴纳', '退还', '扣款', '余额'])
    heads(ws, 5, 'P', ['缴纳', '退还', '扣款'])
    ws.row_dimensions[4].height = 22
    ws.row_dimensions[5].height = 30
    for i in range(30):
        row = 6 + i
        k = ST0 + i
        auto(ws, row, 'A', f'=IF({r.X(DP)}$A${k}="","",{r.X(DP)}$A${k})')
        auto(ws, row, 'B', f'=IF(A{row}="","",{r.X(DP)}$D${k})')
        g = f'$A{row}=""'
        for c0, kind in (('C', '店铺保证金'), ('H', '活动保证金')):
            cc = [get_column_letter(col(c0) + j) for j in range(5)]
            bzs = lambda biz: f'SUMIFS({bz("amt")},{bz("store")},$A{row},{bz("kind")},"{kind}",{bz("biz")},"{biz}")'
            auto(ws, row, cc[0], f'=IF({g},0,{bzs("期初")})', MONEY)
            auto(ws, row, cc[1], f'=IF({g},0,SUMIFS({zj("out")},{zj("cat")},"{kind}",{zj("store")},$A{row})+{bzs("其他增加")})', MONEY)
            auto(ws, row, cc[2], f'=IF({g},0,SUMIFS({zj("inc")},{zj("cat")},"{kind}",{zj("store")},$A{row})+{bzs("其他减少")})', MONEY)
            auto(ws, row, cc[3], f'=IF({g},0,{bzs("扣款")})', MONEY)
            auto(ws, row, cc[4], f'={cc[0]}{row}+{cc[1]}{row}-{cc[2]}{row}-{cc[3]}{row}', MONEY)
        auto(ws, row, 'M', f'=G{row}+L{row}', MONEY)
        inp(ws, row, 'N', None, MONEY)
        auto(ws, row, 'O', f'=IF(N{row}="","",ROUND(M{row}-N{row},2))', MONEY)
        bzm = lambda biz: f'SUMIFS({bz("amt")},{bz("store")},$A{row},{bz("biz")},"{biz}",{bz("ym")},{YM})'
        auto(ws, row, 'P', f'=IF({g},0,SUMIFS({zj("out")},{zj("attr")},"保证金",{zj("store")},$A{row},{zj("ym")},{YM})+{bzm("其他增加")})', MONEY)
        auto(ws, row, 'Q', f'=IF({g},0,SUMIFS({zj("inc")},{zj("attr")},"保证金",{zj("store")},$A{row},{zj("ym")},{YM})+{bzm("其他减少")})', MONEY)
        auto(ws, row, 'R', f'=IF({g},0,{bzm("扣款")})', MONEY)
    total(ws, 36, 'A', '合计'); total(ws, 36, 'B')
    for c in 'CDEFGHIJKLMNOPQR':
        total(ws, 36, c, f'=SUM({c}6:{c}35)', MONEY)
    cf_bad(ws, 'O6:O35', 'AND(ISNUMBER(O6),O6<>0)')
    cf_bad(ws, 'G6:G35', 'G6<0')
    cf_bad(ws, 'L6:L35', 'L6<0')
    section(ws, 38, '入账方法（会计分录，XX店＝哪家店就记到哪家店的明细）')
    rows = [('交保证金', '借：其他应收款—店铺保证金（或活动保证金）—XX店　　贷：银行存款（从店铺货款余额交的：其他货币资金—拼多多—XX店）'),
            ('退回保证金', '借：银行存款（或 其他货币资金—拼多多—XX店）　　贷：其他应收款—店铺保证金（或活动保证金）—XX店'),
            ('平台扣款', '借：营业外支出—违约金（违规罚款）；赔给买家的记 销售费用—售后赔付　　贷：其他应收款—店铺保证金（或活动保证金）—XX店'),
            ('余额', '＝期初＋缴纳－退还－扣款＝账上「其他应收款—××保证金—××店」的余额，每月跟拼多多后台保证金余额核对（N 列手填）。保证金以后会退，交的时候不是费用，别记费用。'),
            ('税务', '平台违规扣款属于合同违约金（不是行政罚款），留好后台扣款记录当凭证，一般可以税前扣除。')]
    for i, (a, b) in enumerate(rows):
        row = 39 + i
        plain(ws, row, 'A', a)
        ws.merge_cells(f'B{row}:R{row}')
        plain(ws, row, 'B', b, wrap=True)
        ws.row_dimensions[row].height = 30


# ===================================================================================== 使用说明
def _sm(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    ws.sheet_view.showGridLines = False
    title(ws, 'A076 使用说明（多店铺版）', 'B', height=28)
    widths(ws, {'A': 18, 'B': 110})
    blocks = [
        ('两本怎么用', [
            f'{ENTRY_FILE}：基础资料、店铺仓库（新）、资金台帐、保证金台账（新）、采购入库、销售出库、仓库调拨（新）、拼多多三张粘贴区。平时只开这一本。',
            f'{REPORT_FILE}：首页、拼多多对账、技术服务费核对、库存、往来、费用统计、利润表、分店铺利润（新）、保证金（新）。公式直接取录入本的数。',
            '两本放同一个文件夹，文件名别改。看报表：先开录入本，再开报表本（问「更新链接」点更新），首页 B2 显示「录入本已连上」就对了。',
            '录入本没开的时候，报表本别点「更新」：SUMIFS 取关着的文件会变成 #VALUE!。没开就先看上次存的数，要最新的先开录入本再按 F9。']),
        ('店铺、渠道、仓库（新）', [
            '「店铺仓库」表：拼多多每个店铺一行（店名、平台、发货仓库、状态），线下业务一行（名称「线下」）。店名就是各表下拉菜单的名字，定了别改；要改就用「查找替换」把整本一起换。',
            '新开一家拼多多店：① 店铺仓库表加一行；② 基础资料「资金账户」加一个同名账户，类型选「平台余额」，期初填开始记账那天的店铺余额；③ 管家婆里这家店对应的客户，在基础资料往来单位「所属店铺/渠道」选这家店。',
            '关店：状态改「已关店」，别删行，以前的数还要用。',
            '两个仓库：仓库名称跟管家婆里一模一样。哪家店从哪个仓发货，在店铺表「发货仓库」选（4 家店共用一个仓，其余店和线下共用另一个仓）。商品期初在基础资料按仓库分开填；仓库之间调货记在「仓库调拨」。',
            '原来已经粘进去的拼多多数据（账务明细、营销活动、服务费返还、北京联硕民（拼多多）的销售）都先算在「店铺01」：请把店铺01 改成实际店名（查找替换，整本一起改）。']),
        ('资金台帐', [
            '招商银行、微信、支付宝、各店铺余额混在一张表记，一行一笔，按日期先后往下记；每行自动算这个账户记完这笔后的余额，「问题提示」列有字就是那行没填对。',
            '店铺提现到招行：账户＝那家店（店铺余额账户，名字跟店名一样），收支类别＝内部转账，支出＝提现金额，对方账户＝招商银行。微信、支付宝转招行同理。',
            '店铺里的订单收入、退款、技术服务费这些不用手记，粘账务明细就自动算进那家店的余额。',
            '费用是哪家店的，就在 F 列选店铺（例如某家店的推广费）；房租、工资这些公共的不填，分店铺利润里算「公共」。']),
        ('保证金（新）', [
            '交保证金：资金台帐记一笔，收支类别选「店铺保证金」或「活动保证金」，F 列选店铺，支出填金额（从哪个账户付就选哪个账户；从店铺余额交的，账户选那家店）。退回：同样记，填收入。',
            '平台从保证金里扣的（违规罚款、赔给买家）不动钱，记在「保证金台账」，业务选「扣款」、选扣款原因。9/1 记账以前已经交的，在保证金台账用「期初」记余额。',
            '每家店的店铺保证金、活动保证金分开看：期初、缴纳、退还、扣款、余额，在报表本「保证金」；当前余额在录入本「店铺仓库」也看得到。',
            '入账：交的时候 借 其他应收款—店铺保证金（或活动保证金）—XX店，贷 银行存款；退回反过来；扣款 借 营业外支出（违规罚款）或 销售费用（赔给买家），贷 其他应收款。保证金不是费用，交的时候不要记费用。',
            '如果保证金是从店铺货款余额里交、账务明细里也出现了这一行：在基础资料「拼多多账务类型对照」把它的代码加上，利润表归类选「保证金」，这样店铺余额不会重复扣，拼多多对账里会核对。']),
        ('管家婆导出', [
            '采购：管家婆「商品采购明细查询」导出，从明细第 1 行复制到最后一行，粘到录入本「采购入库」A 列（接着上次往下粘）。销售：「销售明细查询-按商品统计」同样粘到「销售出库」。',
            '新商品、新客户、新供应商要先加到基础资料，不然库存和往来算不到（问题提示列会提醒）。拼多多各店铺的销售：管家婆里最好一家店用一个客户，在往来单位选所属店铺；分不出来的在销售出库 N 列选。',
            '库存期初＝你给的管家婆库存表（你说不太准），现在都放在「数码港1210」这个仓。盘点后改基础资料的期初数量、期初单价。成本按「（期初金额＋采购金额）÷（期初数量＋采购数量）」加权平均，所有仓库一个单价。']),
        ('拼多多对账（核心）', [
            '每月从各店铺拼多多后台导出三张：店铺账务明细、营销活动结算对账单、技术服务费返还账单，分别粘到三张粘贴表，下个月接着往下粘。账务明细每粘一批，在这批第一行 H 列选店铺；营销活动、服务费返还的店铺会自动对出来，对不出来才手选。',
            '营销活动对账单对不上，是因为对账单按「结算时间」出、账务明细按「到账」出，而且账务明细里补贴汇入只有一笔批次总额。要按批次号对：账务明细备注里的批次号 → 对账单里同批次号的合计 → 应等于到账金额。',
            '逐单：结算总金额＝成本金额（报名价）－商品售价（活动价）＋备注里的补贴优惠券。',
            '技术服务费：百亿补贴单扣 0.6% 基础费＋1.4% 百亿费，1.4% 过一段时间按批次返还。「技术服务费核对」列出扣了没返、少返、返了又扣回（-t01）的单，并按店铺汇总。',
            '每家店每月净额（收入合计＋支出合计）要等于那家店账务明细最后一行「#总计」，看「拼多多对账」第二部分。期初店铺余额填在基础资料那家店的资金账户。']),
        ('容量', [
            f'录入本行数上限：账务明细 {ZW1 - 3} 行、销售出库 {XS1 - 3}、服务费返还 {FH1 - 3}、营销活动 {YX1 - 3}、采购入库 {CG1 - 3}、资金台帐 {ZJ1 - 3}、仓库调拨 {DB1 - 3}、保证金台账 {BZ1 - 3}。'
            '首页最后一行显示最满的表用了多少；超过 80% 就要加行或另开一本（一年一本或半年一本）。']),
        ('以后上管家婆财务', [
            '管家婆财务弄好之前先用这套；弄好后资金台帐可以停，拼多多对账这部分照样能用（粘导出就行）。']),
    ]
    row = 3
    n = 0
    for head_text, items in blocks:
        c = ws.cell(row, 1, head_text)
        c.font = F_SECTION
        row += 1
        for t in items:
            n += 1
            a = ws.cell(row, 1, str(n)); a.font = F_PLAIN; a.alignment = A_TOPWRAP
            b = ws.cell(row, 2, t); b.font = F_PLAIN; b.alignment = A_TOPWRAP
            ws.row_dimensions[row].height = 30 if len(t) > 60 else 18
            row += 1
