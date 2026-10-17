"""Build A077-2_报表本.xlsx sheets (ext=True: '[1]Sheet' links to the entry book; ext=False: local refs for testing)."""
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout77 import *

HOME, LR, FY, YS, YF, FP, DZ, CX, ZY, SM = ('首页', '利润表', '费用汇总', '应收账款', '应付账款', '发票管理', '往来对账单',
                                             '收支查询', '资金月报', '使用说明')
REPORT_SHEETS = [HOME, LR, FY, YS, YF, FP, DZ, CX, ZY, SM]
YEAR = "'首页'!$B$4"
MON = "'首页'!$E$4"
YM = f"({YEAR}*100+{MON})"
Y01 = f'">="&({YEAR}*100+1)'
Y12 = f'"<="&({YEAR}*100+12)'
N_CUST, N_SUP = 400, 100


class R:
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col, r0, r1):
        return f"{self.X(sheet)}${col}${r0}:${col}${r1}"

    def zj(self, k): return self.c(ZJ, ZJc[k], 4, ZJ1)
    def xs(self, k): return self.c(XS, XSc[k], 4, XS1)
    def cg(self, k): return self.c(CG, CGc[k], 4, CG1)
    def cb(self, k): return self.c(CB, CBc[k], 4, CB1)
    def fx(self, k): return self.c(FX, FPc[k], 4, FP1)
    def jx(self, k): return self.c(JX, FPc[k], 4, FP1)
    def sub(self, k): return self.c(JC, SUBc[k], SUB0, SUB1)
    def pty(self, k): return self.c(JC, PTYc[k], PTY0, PTY1)
    def acc(self, col): return self.c(JC, col, ACC0, ACC1)


ROWS = {}   # key rows of 利润表 etc., filled while building, used by 首页


def build_report(wb, ext):
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    _lr(s[LR], r)            # build first: 首页 refers to its rows
    _fy(s[FY], r)
    _ys(s[YS], r)
    _yf(s[YF], r)
    _fp(s[FP], r)
    _dz(s[DZ], r)
    _cx(s[CX], r)
    _zy(s[ZY], r)
    _sm(s[SM])
    _home(s[HOME], r)
    for nm, col, n in (('L_选往来', 'H', 500), ('L_选账户', 'I', 24), ('L_选科目', 'J', 80), ('L_选明细', 'K', 80)):
        wb.defined_names[nm] = DefinedName(nm, attr_text=f"OFFSET('{HOME}'!${col}$6,0,0,MAX(1,COUNTIF('{HOME}'!${col}$6:${col}${5 + n},\"?*\")),1)")
    return wb


def _months(ws, row, c0):
    for m in range(1, 13):
        c = head(ws, row, col(c0) + m - 1, m)
        c.number_format = MONTH_HDR


def kth(r, key_expr, field):
    """value of 科目表 column `field` at the row whose 属性键 equals key_expr."""
    return f'IFERROR(INDEX({r.sub(field)},MATCH({key_expr},{r.sub("key")},0)),"")'


# ===================================================================================== 利润表
N_INC, N_COST, N_MFG, N_EXP, N_TAX, N_ASSET, N_MEMO = 5, 8, 8, 35, 6, 3, 8
INC_ROW = 5 + 3 + N_INC          # 收入合计 (row of the 占收入% denominator)


def _flow(zj, crit, sign_out=True):
    """支出－收入 (sign_out) or 收入－支出 of 资金台帐 rows matching crit."""
    a, b = ('out', 'inc') if sign_out else ('inc', 'out')
    return f'SUMIFS({zj(a)}{crit})-SUMIFS({zj(b)}{crit})'


def _lr(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj, xs, cb = r.zj, r.xs, r.cb
    title(ws, f'{CO} 利润分配汇总表（按月，年份见首页）', 'Q')
    note(ws, '收入：主营业务收入来自销售对账（含税＝要开票的、不含税的分开，开票税点单独一行）；营业外收入来自资金台帐。'
             '成本：成本明细（每月导出／整理的成本）＋资金台帐里属性是「制造费用」的（工资、水电、房租等），年度盘点那个月再加「期初库存－期末库存」。'
             '费用来自资金台帐（属性是费用、税费的，按明细科目）。本月利润＝收入－成本－费用；买设备单独扣，得本月净利润（跟原来的利润分配汇总表一样）。'
             '最下面「只记录」的几行不算利润：应收应付收付款、借款、股东往来，还有两行核对用的数。', 'Q', height=60)
    widths(ws, {'A': 6, 'B': 14, 'C': 22, 'P': 13, 'Q': 9})
    for m in range(12):
        ws.column_dimensions[get_column_letter(4 + m)].width = 11
    ws.freeze_panes = 'D5'
    heads(ws, 4, 'A', ['类', '科目', '明细'])
    _months(ws, 4, 'D')
    head(ws, 4, 'P', '本年累计'); head(ws, 4, 'Q', '占收入%')
    ws.row_dimensions[4].height = 30
    ymc = lambda c: f',{zj("ym")},{YEAR}*100+{c}$4'
    row = 5

    def line(label_a, b, c_, fn, kind='auto', pct=True):
        nonlocal row
        put = total if kind == 'total' else auto
        if kind == 'total':
            total(ws, row, 'A', label_a); total(ws, row, 'B', b); total(ws, row, 'C', c_)
        else:
            plain(ws, row, 'A', label_a); auto(ws, row, 'B', b); auto(ws, row, 'C', c_)
        for m in range(12):
            cl = get_column_letter(4 + m)
            put(ws, row, cl, fn(cl), MONEY)
        put(ws, row, 'P', f'=SUM(D{row}:O{row})', MONEY)
        put(ws, row, 'Q', f'=IF(N($P${INC_ROW})=0,"",P{row}/$P${INC_ROW})' if pct else None, PCT)
        row += 1
        return row - 1

    def by_key(label, attr, n, fn):
        for k in range(1, n + 1):
            key = f'"{attr}#{k}"'
            line(label if k == 1 else '', f'={kth(r, key, "gl")}', f'={kth(r, key, "det")}',
                 lambda c, rr=row: f'=IF($C{rr}="",0,{fn(rr, c)})')

    xym = lambda c: f'{xs("ym")},{YEAR}*100+{c}$4'
    r0 = row
    line('收入', '主营业务收入', '不含税（不开票）', lambda c: f'=SUMIFS({xs("amt")},{xym(c)},{xs("inv")},"否")')
    line('', '主营业务收入', '含税（开票）', lambda c: f'=SUMIFS({xs("amt")},{xym(c)},{xs("inv")},"是")')
    line('', '主营业务收入', '开票税点', lambda c: f'=SUMIFS({xs("taxpt")},{xym(c)})')
    by_key('', '收入', N_INC, lambda rr, c: _flow(zj, f',{zj("det")},$C{rr}{ymc(c)}', sign_out=False))
    ROWS['lr_inc'] = line('收入合计', '', '', lambda c: f'=SUM({c}{r0}:{c}{row - 1})', 'total')
    assert ROWS['lr_inc'] == INC_ROW
    r1 = row
    by_key('成本', '成本', N_COST, lambda rr, c: f'SUMIFS({cb("amt")},{cb("cat")},$C{rr},{cb("ym")},{YEAR}*100+{c}$4)')
    by_key('', '制造费用', N_MFG, lambda rr, c: _flow(zj, f',{zj("det")},$C{rr}{ymc(c)}'))
    line('', '（只选了科目）', '没选明细的制造费用', lambda c: '=' + _flow(zj, f',{zj("attr")},"制造费用",{zj("det")},""{ymc(c)}'))
    jc = r.X(JC)
    line('', '库存变动', '年度盘点：期初－期末',
         lambda c: f'=SUMIFS({jc}$C${INV0}:$C${INV1},{jc}$A${INV0}:$A${INV1},{YEAR},{jc}$B${INV0}:$B${INV1},{c}$4)'
                   f'-SUMIFS({jc}$D${INV0}:$D${INV1},{jc}$A${INV0}:$A${INV1},{YEAR},{jc}$B${INV0}:$B${INV1},{c}$4)')
    ROWS['lr_cost'] = line('成本合计', '', '', lambda c: f'=SUM({c}{r1}:{c}{row - 1})', 'total')
    ROWS['lr_gross'] = line('毛利', '', '收入合计－成本合计', lambda c: f'={c}{ROWS["lr_inc"]}-{c}{ROWS["lr_cost"]}', 'total')
    r2 = row
    by_key('费用', '费用', N_EXP, lambda rr, c: _flow(zj, f',{zj("det")},$C{rr}{ymc(c)}'))
    by_key('', '税费', N_TAX, lambda rr, c: _flow(zj, f',{zj("det")},$C{rr}{ymc(c)}'))
    line('', '（只选了科目）', '没选明细的费用、税费',
         lambda c: '=' + _flow(zj, f',{zj("attr")},"费用",{zj("det")},""{ymc(c)}') + '+' + _flow(zj, f',{zj("attr")},"税费",{zj("det")},""{ymc(c)}'))
    ROWS['lr_exp'] = line('费用合计', '', '', lambda c: f'=SUM({c}{r2}:{c}{row - 1})', 'total')
    ROWS['lr_profit'] = line('本月利润', '', '毛利－费用合计', lambda c: f'={c}{ROWS["lr_gross"]}-{c}{ROWS["lr_exp"]}', 'total')
    r3 = row
    by_key('资产', '资产', N_ASSET, lambda rr, c: _flow(zj, f',{zj("det")},$C{rr}{ymc(c)}'))
    ROWS['lr_net'] = line('本月净利润', '', '本月利润－买设备', lambda c: f'={c}{ROWS["lr_profit"]}-SUM({c}{r3}:{c}{row - 1})', 'total')
    row += 1
    section(ws, row, '只记录、不计入利润（收付净额：收为正、付为负）')
    row += 1
    for k in range(1, N_MEMO + 1):
        gl = f'IFERROR(INDEX({r.sub("gl")},MATCH({k},{r.sub("memoglseq")},0)),"")'
        line('只记录' if k == 1 else '', f'={gl}', '',
             lambda c, rr=row: f'=IF($B{rr}="",0,' + _flow(zj, f',{zj("gl")},$B{rr}{ymc(c)}', sign_out=False) + ')', pct=False)
    line('核对', '资金台帐', '直接付的生产成本（应已含在成本明细）', lambda c: '=' + _flow(zj, f',{zj("attr")},"成本"{ymc(c)}'), pct=False)
    line('', '采购入账', '本月采购（应付，含退货调整）', lambda c: f'=SUMIFS({r.cg("amt")},{r.cg("ym")},{YEAR}*100+{c}$4)', pct=False)
    cf_bad(ws, f'D{ROWS["lr_net"]}:P{ROWS["lr_net"]}', f'D{ROWS["lr_net"]}<0')


# ===================================================================================== 费用汇总
def _fy(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj = r.zj
    title(ws, f'{CO} 费用汇总（按明细科目、总帐科目 × 月，年份见首页）', 'Q')
    note(ws, '来自资金台帐：属性是制造费用、费用、税费的支出－收入（退回的费用记收入会冲减），按明细科目和总帐科目自动汇总。'
             '制造费用（工资、水电、房租等）在利润表算进成本，费用、税费在利润表算费用，这里分开小计。只选了科目没选明细的单独一行。'
             '新增科目只要在基础资料科目表加一行、选好属性，这里自动多一行。', 'Q', height=48)
    widths(ws, {'A': 8, 'B': 14, 'C': 22, 'P': 13, 'Q': 9})
    for m in range(12):
        ws.column_dimensions[get_column_letter(4 + m)].width = 11
    ws.freeze_panes = 'D5'
    section(ws, 3, '一、按明细科目')
    heads(ws, 4, 'A', ['属性', '总帐科目', '明细科目'])
    _months(ws, 4, 'D'); head(ws, 4, 'P', '全年'); head(ws, 4, 'Q', '占比')
    MONTHS = [get_column_letter(4 + m) for m in range(12)]
    ym = lambda c, hr: f',{zj("ym")},{YEAR}*100+{c}${hr}'
    blocks = [('制造费用', N_MFG, ['制造费用']), ('费用', N_EXP, None), ('税费', N_TAX, ['费用', '税费'])]
    row, subtotals = 5, []
    for attr, n, nodet in blocks:
        for k in range(1, n + 1):
            key = f'"{attr}#{k}"'
            auto(ws, row, 'A', attr if k == 1 else '')
            auto(ws, row, 'B', f'={kth(r, key, "gl")}')
            auto(ws, row, 'C', f'={kth(r, key, "det")}')
            for c in MONTHS:
                auto(ws, row, c, f'=IF($C{row}="",0,' + _flow(zj, f',{zj("det")},$C{row}{ym(c, 4)}') + ')', MONEY)
            row += 1
        if nodet:
            plain(ws, row, 'A'); plain(ws, row, 'B', '（只选了科目）')
            plain(ws, row, 'C', '没选明细的' + '、'.join(nodet))
            for c in MONTHS:
                auto(ws, row, c, '=' + '+'.join(_flow(zj, f',{zj("attr")},"{a}",{zj("det")},""{ym(c, 4)}') for a in nodet), MONEY)
            row += 1
        if attr == '费用':
            continue            # 费用 and 税费 share one subtotal
        label = '制造费用小计（利润表算进成本）' if attr == '制造费用' else '费用、税费小计（利润表的费用合计）'
        subtotals.append((row, label))
        row += 1
    # fill in rows: P/Q for detail rows, subtotal formulas
    s1, s2 = subtotals[0][0], subtotals[1][0]
    grand = s2 + 1
    for rr in range(5, s2):
        if rr == s1:
            continue
        auto(ws, rr, 'P', f'=SUM(D{rr}:O{rr})', MONEY)
        auto(ws, rr, 'Q', f'=IF(N($P${grand})=0,"",P{rr}/$P${grand})', PCT)
    for (rr, label), lo in ((subtotals[0], 5), (subtotals[1], s1 + 1)):
        total(ws, rr, 'A'); total(ws, rr, 'B', label); total(ws, rr, 'C')
        for c in MONTHS + ['P']:
            total(ws, rr, c, f'=SUM({c}{lo}:{c}{rr - 1})', MONEY)
        total(ws, rr, 'Q', f'=IF(N($P${grand})=0,"",P{rr}/$P${grand})', PCT)
    total(ws, grand, 'A'); total(ws, grand, 'B', '合计'); total(ws, grand, 'C')
    for c in MONTHS + ['P']:
        total(ws, grand, c, f'={c}{s1}+{c}{s2}', MONEY)
    total(ws, grand, 'Q', f'=IF(N($P${grand})=0,"",1)', PCT)
    ROWS['fy_mfg'], ROWS['fy_exp'], ROWS['fy_total'] = s1, s2, grand
    # ---- 二、按总帐科目
    t = grand + 2
    section(ws, t, '二、按总帐科目')
    heads(ws, t + 1, 'A', ['', '总帐科目', ''])
    _months(ws, t + 1, 'D'); head(ws, t + 1, 'P', '全年'); head(ws, t + 1, 'Q', '占比')
    g0, n_gl = t + 2, 20
    g_tot = g0 + n_gl
    for k in range(1, n_gl + 1):
        rr = g0 + k - 1
        auto(ws, rr, 'A', '')
        auto(ws, rr, 'B', f'=IFERROR(INDEX({r.sub("gl")},MATCH({k},{r.sub("expglseq")},0)),"")')
        auto(ws, rr, 'C', '')
        for c in MONTHS:
            auto(ws, rr, c, f'=IF($B{rr}="",0,' + _flow(zj, f',{zj("gl")},$B{rr}{ym(c, t + 1)}') + ')', MONEY)
        auto(ws, rr, 'P', f'=SUM(D{rr}:O{rr})', MONEY)
        auto(ws, rr, 'Q', f'=IF(N($P${g_tot})=0,"",P{rr}/$P${g_tot})', PCT)
    total(ws, g_tot, 'A'); total(ws, g_tot, 'B', '合计'); total(ws, g_tot, 'C')
    for c in MONTHS + ['P']:
        total(ws, g_tot, c, f'=SUM({c}{g0}:{c}{g_tot - 1})', MONEY)
    total(ws, g_tot, 'Q')
    plain(ws, g_tot + 1, 'B', '核对：跟一相差'); plain(ws, g_tot + 1, 'C', '（应为 0）')
    for c in MONTHS + ['P']:
        auto(ws, g_tot + 1, c, f'=ROUND({c}{g_tot}-{c}{grand},2)', MONEY)
    cf_bad(ws, f'D{g_tot + 1}:P{g_tot + 1}', f'D{g_tot + 1}<>0')
    ROWS['fy_check'] = g_tot + 1


# ===================================================================================== 应收 / 应付
def _party_rows(ws, r, row0, n, seq_key):
    """col A 编号, B name for the k-th customer/supplier; returns nothing."""
    for k in range(1, n + 1):
        row = row0 + k - 1
        pos = f'MATCH({k},{r.pty(seq_key)},0)'
        auto(ws, row, 'A', f'=IFERROR(INDEX({r.pty("code")},{pos})&"","")')
        auto(ws, row, 'B', f'=IFERROR(INDEX({r.pty("name")},{pos})&"","")')


def _ys(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    xs, zj = r.xs, r.zj
    zym = zj('ym')
    title(ws, f'{CO} 应收账款（客户：销售、税点、收款、欠款）', 'M')
    note(ws, '每行一个客户（基础资料往来单位里类型是客户、客户+供应商的）。销售来自销售对账（退货、调整单独一列，是负数）；收款来自资金台帐科目＝应收账款、往来单位＝这个客户的行。'
             '期末欠款是累计的（期初＋全部销售＋应收税点－全部收款），本年、本月几列按首页的年份、月份。负数欠款＝多收／预收。', 'M', height=48)
    widths(ws, {'A': 8, 'B': 16, 'C': 6, 'D': 6, 'E': 12, 'F': 13, 'G': 12, 'H': 11, 'I': 13, 'J': 13, 'K': 12, 'L': 12, 'M': 10})
    ws.freeze_panes = 'C6'
    heads(ws, 4, 'A', ['编号', '客户', '开票', '税点', '期初欠款', '本年销售', '本年退货／调整', '本年应收税点', '本年收款',
                       '期末欠款\n（累计）', '本月销售', '本月收款', '状态'])
    total(ws, 5, 'A', ''); total(ws, 5, 'B', '合计'); total(ws, 5, 'C'); total(ws, 5, 'D'); total(ws, 5, 'M')
    for c in 'EFGHIJKL':
        total(ws, 5, c, f'=SUM({c}6:{c}{5 + N_CUST})', MONEY)
    _party_rows(ws, r, 6, N_CUST, 'cseq')
    for k in range(1, N_CUST + 1):
        row = 5 + k
        pos = f'MATCH($B{row},{r.pty("name")},0)'
        auto(ws, row, 'C', f'=IF($B{row}="","",IFERROR(INDEX({r.pty("inv")},{pos})&"",""))')
        auto(ws, row, 'D', f'=IF($B{row}="","",IFERROR(N(INDEX({r.pty("rate")},{pos})),0))', '0%')
        g = f'$B{row}=""'
        rec = lambda extra: (f'SUMIFS({zj("inc")},{zj("party")},$B{row},{zj("gl")},"应收账款"{extra})'
                             f'-SUMIFS({zj("out")},{zj("party")},$B{row},{zj("gl")},"应收账款"{extra})')
        yr = f',{xs("ym")},{Y01},{xs("ym")},{Y12}'
        auto(ws, row, 'E', f'=IF({g},0,N(INDEX({r.pty("ar0")},{pos})))', MONEY)
        auto(ws, row, 'F', f'=IF({g},0,SUMIFS({xs("amt")},{xs("cust")},$B{row}{yr},{xs("kind")},"<>退货",{xs("kind")},"<>调整"))', MONEY)
        auto(ws, row, 'G', f'=IF({g},0,SUMIFS({xs("amt")},{xs("cust")},$B{row}{yr},{xs("kind")},"退货")+SUMIFS({xs("amt")},{xs("cust")},$B{row}{yr},{xs("kind")},"调整"))', MONEY)
        auto(ws, row, 'H', f'=IF({g},0,SUMIFS({xs("taxpt")},{xs("cust")},$B{row}{yr}))', MONEY)
        auto(ws, row, 'I', f'=IF({g},0,{rec(f",{zym},{Y01},{zym},{Y12}")})', MONEY)
        auto(ws, row, 'J', f'=IF({g},0,E{row}+SUMIFS({xs("amt")},{xs("cust")},$B{row})+SUMIFS({xs("taxpt")},{xs("cust")},$B{row})-({rec("")}))', MONEY)
        auto(ws, row, 'K', f'=IF({g},0,SUMIFS({xs("amt")},{xs("cust")},$B{row},{xs("ym")},{YM}))', MONEY)
        auto(ws, row, 'L', f'=IF({g},0,{rec(f",{zym},{YM}")})', MONEY)
        auto(ws, row, 'M', f'=IF({g},"",IF(J{row}>0.005,"欠款",IF(J{row}<-0.005,"多收／预收","")))')
    ws.auto_filter.ref = f'A4:M{5 + N_CUST}'


def _yf(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    cg, zj = r.cg, r.zj
    zym = zj('ym')
    title(ws, f'{CO} 应付账款（供应商：采购、付款、欠款）', 'K')
    note(ws, '每行一个供应商（基础资料往来单位里类型是供应商、客户+供应商的）。采购来自采购入账（退货、调整单独一列，是负数）；付款来自资金台帐科目＝应付账款、往来单位＝这个供应商的行。'
             '期末欠款是累计的（期初＋全部采购－全部付款），本年、本月几列按首页的年份、月份。负数＝多付／预付。', 'K', height=48)
    widths(ws, {'A': 8, 'B': 18, 'C': 9, 'D': 12, 'E': 13, 'F': 12, 'G': 13, 'H': 13, 'I': 12, 'J': 12, 'K': 10})
    ws.freeze_panes = 'C6'
    heads(ws, 4, 'A', ['编号', '供应商', '供应类别', '期初欠款', '本年采购', '本年退货／调整', '本年付款', '期末欠款\n（累计）',
                       '本月采购', '本月付款', '状态'])
    total(ws, 5, 'A', ''); total(ws, 5, 'B', '合计'); total(ws, 5, 'C'); total(ws, 5, 'K')
    for c in 'DEFGHIJ':
        total(ws, 5, c, f'=SUM({c}6:{c}{5 + N_SUP})', MONEY)
    _party_rows(ws, r, 6, N_SUP, 'sseq')
    for k in range(1, N_SUP + 1):
        row = 5 + k
        pos = f'MATCH($B{row},{r.pty("name")},0)'
        g = f'$B{row}=""'
        pay = lambda extra: (f'SUMIFS({zj("out")},{zj("party")},$B{row},{zj("gl")},"应付账款"{extra})'
                             f'-SUMIFS({zj("inc")},{zj("party")},$B{row},{zj("gl")},"应付账款"{extra})')
        yr = f',{cg("ym")},{Y01},{cg("ym")},{Y12}'
        auto(ws, row, 'C', f'=IF({g},"",IFERROR(INDEX({r.pty("cat")},{pos})&"",""))')
        auto(ws, row, 'D', f'=IF({g},0,N(INDEX({r.pty("ap0")},{pos})))', MONEY)
        auto(ws, row, 'E', f'=IF({g},0,SUMIFS({cg("amt")},{cg("sup")},$B{row}{yr},{cg("kind")},"<>退货",{cg("kind")},"<>调整"))', MONEY)
        auto(ws, row, 'F', f'=IF({g},0,SUMIFS({cg("amt")},{cg("sup")},$B{row}{yr},{cg("kind")},"退货")+SUMIFS({cg("amt")},{cg("sup")},$B{row}{yr},{cg("kind")},"调整"))', MONEY)
        auto(ws, row, 'G', f'=IF({g},0,{pay(f",{zym},{Y01},{zym},{Y12}")})', MONEY)
        auto(ws, row, 'H', f'=IF({g},0,D{row}+SUMIFS({cg("amt")},{cg("sup")},$B{row})-({pay("")}))', MONEY)
        auto(ws, row, 'I', f'=IF({g},0,SUMIFS({cg("amt")},{cg("sup")},$B{row},{cg("ym")},{YM}))', MONEY)
        auto(ws, row, 'J', f'=IF({g},0,{pay(f",{zym},{YM}")})', MONEY)
        auto(ws, row, 'K', f'=IF({g},"",IF(H{row}>0.005,"欠款",IF(H{row}<-0.005,"多付／预付","")))')
    ws.auto_filter.ref = f'A4:K{5 + N_SUP}'


# ===================================================================================== 发票管理
def _fp(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    fx, jx, xs, cg = r.fx, r.jx, r.xs, r.cg
    title(ws, f'{CO} 发票管理（开出去的销项、收进来的进项）', 'K')
    note(ws, '发票数来自两张粘贴表（电子税务局导出，作废的不算）。「需开票」＝销售对账里开票＝是的金额；「要开票采购」＝采购入账里要开票＝是的金额。'
             '未开票＝期初未开票＋需开票－已开票（价税合计）；未收票同理。对方名字对不上往来单位的发票不会算进各单位，最下面有合计，去粘贴表问题提示列看。', 'K', height=48)
    widths(ws, {'A': 8, 'B': 16, 'C': 12, 'D': 12, 'E': 13, 'F': 12, 'G': 12, 'H': 12, 'I': 13, 'J': 13, 'K': 13})
    ws.freeze_panes = 'C5'
    section(ws, 3, '一、按月（年份见首页）')
    heads(ws, 4, 'A', ['月份', '销项张数', '销项金额', '销项税额', '销项价税合计', '进项张数', '进项金额', '进项税额',
                       '进项价税合计', '需开票销售', '要开票采购'])
    for m in range(1, 13):
        row = 4 + m
        c = auto(ws, row, 'A', m); c.number_format = MONTH_HDR
        ym = f'{YEAR}*100+$A{row}'
        auto(ws, row, 'B', f'=COUNTIFS({fx("ym")},{ym},{fx("counted")},"是")', INT)
        for cl, k in (('C', 'net'), ('D', 'tax'), ('E', 'gross')):
            auto(ws, row, cl, f'=SUMIFS({fx(k)},{fx("ym")},{ym},{fx("counted")},"是")', MONEY)
        auto(ws, row, 'F', f'=COUNTIFS({jx("ym")},{ym},{jx("counted")},"是")', INT)
        for cl, k in (('G', 'net'), ('H', 'tax'), ('I', 'gross')):
            auto(ws, row, cl, f'=SUMIFS({jx(k)},{jx("ym")},{ym},{jx("counted")},"是")', MONEY)
        auto(ws, row, 'J', f'=SUMIFS({xs("amt")},{xs("ym")},{ym},{xs("inv")},"是")', MONEY)
        auto(ws, row, 'K', f'=SUMIFS({cg("amt")},{cg("ym")},{ym},{cg("inv")},"是")', MONEY)
    total(ws, 17, 'A', '全年')
    for c in 'BCDEFGHIJK':
        total(ws, 17, c, f'=SUM({c}5:{c}16)', INT if c in 'BF' else MONEY)
    # ---- 对不上的发票
    section(ws, 19, '二、对方名字对不上往来单位的发票（不会算进下面各单位）')
    heads(ws, 20, 'A', ['', '类别', '张数', '价税合计', '处理'])
    for i, (lab, rr) in enumerate((('销项', fx), ('进项', jx))):
        row = 21 + i
        auto(ws, row, 'B', lab)
        auto(ws, row, 'C', f'=COUNTIFS({rr("counted")},"是",{rr("party")},"")', INT)
        auto(ws, row, 'D', f'=SUMIFS({rr("gross")},{rr("counted")},"是",{rr("party")},"")', MONEY)
        auto(ws, row, 'E', f'去「粘贴_{lab}发票」问题提示列看，把全称填进基础资料往来单位')
    cf_bad(ws, 'C21:D22', 'C21<>0')
    # ---- 供应商收票
    s3 = 24
    section(ws, s3, '三、供应商收票（进项）')
    heads(ws, s3 + 1, 'A', ['编号', '供应商', '期初未收票', '要开票采购\n（累计）', '已收发票\n（累计）', '未收票', '本年要开票采购', '本年已收票'])
    total(ws, s3 + 2, 'B', '合计'); total(ws, s3 + 2, 'A')
    for c in 'CDEFGH':
        total(ws, s3 + 2, c, f'=SUM({c}{s3 + 3}:{c}{s3 + 2 + N_SUP})', MONEY)
    _party_rows(ws, r, s3 + 3, N_SUP, 'sseq')
    for k in range(1, N_SUP + 1):
        row = s3 + 2 + k
        g = f'$B{row}=""'
        pos = f'MATCH($B{row},{r.pty("name")},0)'
        auto(ws, row, 'C', f'=IF({g},0,N(INDEX({r.pty("uninv_p0")},{pos})))', MONEY)
        auto(ws, row, 'D', f'=IF({g},0,SUMIFS({cg("amt")},{cg("sup")},$B{row},{cg("inv")},"是"))', MONEY)
        auto(ws, row, 'E', f'=IF({g},0,SUMIFS({jx("gross")},{jx("party")},$B{row},{jx("counted")},"是"))', MONEY)
        auto(ws, row, 'F', f'=C{row}+D{row}-E{row}', MONEY)
        auto(ws, row, 'G', f'=IF({g},0,SUMIFS({cg("amt")},{cg("sup")},$B{row},{cg("inv")},"是",{cg("ym")},{Y01},{cg("ym")},{Y12}))', MONEY)
        auto(ws, row, 'H', f'=IF({g},0,SUMIFS({jx("gross")},{jx("party")},$B{row},{jx("counted")},"是",{jx("ym")},{Y01},{jx("ym")},{Y12}))', MONEY)
    # ---- 客户开票
    s4 = s3 + 3 + N_SUP + 1
    section(ws, s4, '四、客户开票（销项）')
    heads(ws, s4 + 1, 'A', ['编号', '客户', '开票设定', '期初未开票', '需开票\n（累计）', '已开票\n（累计）', '未开票', '本年需开票',
                            '本年已开票', '本年应收税点'])
    total(ws, s4 + 2, 'B', '合计'); total(ws, s4 + 2, 'A'); total(ws, s4 + 2, 'C')
    for c in 'DEFGHIJ':
        total(ws, s4 + 2, c, f'=SUM({c}{s4 + 3}:{c}{s4 + 2 + N_CUST})', MONEY)
    _party_rows(ws, r, s4 + 3, N_CUST, 'cseq')
    for k in range(1, N_CUST + 1):
        row = s4 + 2 + k
        g = f'$B{row}=""'
        pos = f'MATCH($B{row},{r.pty("name")},0)'
        auto(ws, row, 'C', f'=IF({g},"",IFERROR(INDEX({r.pty("inv")},{pos})&"",""))')
        auto(ws, row, 'D', f'=IF({g},0,N(INDEX({r.pty("uninv_s0")},{pos})))', MONEY)
        auto(ws, row, 'E', f'=IF({g},0,SUMIFS({xs("amt")},{xs("cust")},$B{row},{xs("inv")},"是"))', MONEY)
        auto(ws, row, 'F', f'=IF({g},0,SUMIFS({fx("gross")},{fx("party")},$B{row},{fx("counted")},"是"))', MONEY)
        auto(ws, row, 'G', f'=D{row}+E{row}-F{row}', MONEY)
        auto(ws, row, 'H', f'=IF({g},0,SUMIFS({xs("amt")},{xs("cust")},$B{row},{xs("inv")},"是",{xs("ym")},{Y01},{xs("ym")},{Y12}))', MONEY)
        auto(ws, row, 'I', f'=IF({g},0,SUMIFS({fx("gross")},{fx("party")},$B{row},{fx("counted")},"是",{fx("ym")},{Y01},{fx("ym")},{Y12}))', MONEY)
        auto(ws, row, 'J', f'=IF({g},0,SUMIFS({xs("taxpt")},{xs("cust")},$B{row},{xs("ym")},{Y01},{xs("ym")},{Y12}))', MONEY)
    ROWS['fp_sup_total'] = s3 + 2
    ROWS['fp_cust_total'] = s4 + 2


# ===================================================================================== 往来对账单
def _dz(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    xs, cg, zj = r.xs, r.cg, r.zj
    title(ws, f'{CO} 往来对账单（选一个客户或供应商，列出期间内的明细和余额）', 'K')
    note(ws, 'B3 选往来单位，B4、D4 是期间（默认首页那一年）。上面是余额汇总，下面分别列出这段时间的销售（应收）、采购（应付）、收付款明细，可以直接截图或打印给对方对账。'
             '销售最多列 400 笔、采购 200 笔、收付款 200 笔（每段标题旁边显示共几笔），超过的缩短期间分几次看；上面的汇总数不受影响。', 'K', height=36)
    widths(ws, {'A': 11, 'B': 22, 'C': 14, 'D': 22, 'E': 14, 'F': 9, 'G': 12, 'H': 8, 'I': 10, 'J': 8, 'K': 16})
    plain(ws, 3, 'A', '往来单位：'); inp(ws, 3, 'B', None)
    dv_list(ws, '=L_选往来', 'B3')
    plain(ws, 3, 'C', '类型：'); auto(ws, 3, 'D', f'=IF($B$3="","",IFERROR(INDEX({r.pty("type")},MATCH($B$3,{r.pty("name")},0)),"不在往来单位"))')
    plain(ws, 4, 'A', '期间：从'); inp(ws, 4, 'B', f'=DATE({YEAR},1,1)', DATE)
    plain(ws, 4, 'C', '到'); inp(ws, 4, 'D', f'=DATE({YEAR},12,31)', DATE)
    sel, d0, d1 = '$B$3', '$B$4', '$D$4'
    pos = f'MATCH({sel},{r.pty("name")},0)'
    rec = lambda crit: (f'SUMIFS({zj("inc")},{zj("party")},{sel},{zj("gl")},"应收账款"{crit})-SUMIFS({zj("out")},{zj("party")},{sel},{zj("gl")},"应收账款"{crit})')
    pay = lambda crit: (f'SUMIFS({zj("out")},{zj("party")},{sel},{zj("gl")},"应付账款"{crit})-SUMIFS({zj("inc")},{zj("party")},{sel},{zj("gl")},"应付账款"{crit})')
    before = lambda rng: f',{rng},"<"&{d0}'
    within = lambda rng: f',{rng},">="&{d0},{rng},"<="&{d1}'
    heads(ws, 6, 'A', ['', '应收（客户）', '金额', '应付（供应商）', '金额'])
    rows = [('期初欠款（开始日前）',
             f'=IF({sel}="",0,IFERROR(N(INDEX({r.pty("ar0")},{pos})),0)+SUMIFS({xs("amt")},{xs("cust")},{sel}{before(xs("date"))})+SUMIFS({xs("taxpt")},{xs("cust")},{sel}{before(xs("date"))})-({rec(before(zj("date")))}))',
             '期初欠款（开始日前）',
             f'=IF({sel}="",0,IFERROR(N(INDEX({r.pty("ap0")},{pos})),0)+SUMIFS({cg("amt")},{cg("sup")},{sel}{before(cg("date"))})-({pay(before(zj("date")))}))'),
            ('本期销售（含退货调整）', f'=IF({sel}="",0,SUMIFS({xs("amt")},{xs("cust")},{sel}{within(xs("date"))}))',
             '本期采购（含退货调整）', f'=IF({sel}="",0,SUMIFS({cg("amt")},{cg("sup")},{sel}{within(cg("date"))}))'),
            ('本期应收税点', f'=IF({sel}="",0,SUMIFS({xs("taxpt")},{xs("cust")},{sel}{within(xs("date"))}))', '', None),
            ('本期收款', f'=IF({sel}="",0,{rec(within(zj("date")))})', '本期付款', f'=IF({sel}="",0,{pay(within(zj("date")))})')]
    for i, (la, fa, lb, fb) in enumerate(rows):
        row = 7 + i
        plain(ws, row, 'B', la); auto(ws, row, 'C', fa, MONEY)
        plain(ws, row, 'D', lb)
        auto(ws, row, 'E', fb, MONEY) if fb else auto(ws, row, 'E')
    total(ws, 11, 'B', '期末欠款'); total(ws, 11, 'C', '=C7+C8+C9-C10', MONEY)
    total(ws, 11, 'D', '期末欠款'); total(ws, 11, 'E', '=E7+E8-E10', MONEY)
    # ---- helpers (hidden): running counts of matching rows in each source
    head(ws, 12, 'X', '销售序', helper=True); head(ws, 12, 'Y', '采购序', helper=True); head(ws, 12, 'Z', '收付序', helper=True)
    n_xs, n_cg, n_zj = XS1 - 3, CG1 - 3, ZJ1 - 3
    for i in range(1, max(n_xs, n_cg, n_zj) + 1):
        hr = 12 + i
        prev = f'N(X{hr - 1})', f'N(Y{hr - 1})', f'N(Z{hr - 1})'
        if i <= n_xs:
            helper(ws, hr, 'X', f'={prev[0]}+AND({sel}<>"",INDEX({xs("cust")},{i})={sel},INDEX({xs("date")},{i})>={d0},INDEX({xs("date")},{i})<={d1})')
        if i <= n_cg:
            helper(ws, hr, 'Y', f'={prev[1]}+AND({sel}<>"",INDEX({cg("sup")},{i})={sel},INDEX({cg("date")},{i})>={d0},INDEX({cg("date")},{i})<={d1})')
        if i <= n_zj:
            helper(ws, hr, 'Z', f'={prev[2]}+AND({sel}<>"",INDEX({zj("party")},{i})={sel},INDEX({zj("date")},{i})>={d0},INDEX({zj("date")},{i})<={d1})')
    for c in 'XYZ':
        ws.column_dimensions[c].hidden = True
    hx = f'$X$13:$X${12 + n_xs}'
    hy = f'$Y$13:$Y${12 + n_cg}'
    hz = f'$Z$13:$Z${12 + n_zj}'

    def listing(r0, title_text, headers, cnt_rng, n, fields):
        section(ws, r0, title_text)
        c = ws.cell(r0, 4, f'=IF({sel}="","","共 "&MAX({cnt_rng})&" 笔"&IF(MAX({cnt_rng})>{n},"，这里只列前 {n} 笔，请缩短期间分几次看",""))')
        c.font = F_WARN
        heads(ws, r0 + 1, 'A', headers)
        for k in range(1, n + 1):
            row = r0 + 1 + k
            p = f'MATCH({k},{cnt_rng},0)'
            for j, (rng, fmt) in enumerate(fields):
                if not rng:
                    f = None
                elif fmt is None:
                    f = f'=IFERROR(INDEX({rng},{p})&"","")'
                else:
                    f = f'=IFERROR(IF(INDEX({rng},{p})="","",INDEX({rng},{p})),"")'
                auto(ws, row, 1 + j, f, fmt)
        return r0 + 1 + n

    end1 = listing(13, '一、销售（应收）明细', ['日期', '送货单号', '商标名称', '备注', '数量', '单价', '金额', '开票', '应收税点', '类型'],
                   hx, 400, [(xs('date'), DATE), (xs('dn'), None), (xs('item'), None), (xs('note'), None), (xs('qty'), QTY),
                             (xs('price'), 'General'), (xs('amt'), MONEY), (xs('inv'), None), (xs('taxpt'), MONEY), (xs('kind'), None)])
    end2 = listing(end1 + 2, '二、采购（应付）明细', ['日期', '对账单号', '品名／摘要', '备注', '数量', '单价', '金额', '要开票', '', '类型'],
                   hy, 200, [(cg('date'), DATE), (cg('doc'), None), (cg('item'), None), (cg('note'), None), (cg('qty'), QTY),
                             (cg('price'), 'General'), (cg('amt'), MONEY), (cg('inv'), None), ('', None), (cg('kind'), None)])
    listing(end2 + 2, '三、收付款明细（资金台帐）', ['日期', '账户', '科目', '摘要', '收入', '支出', '凭证号', '经办人', '', ''],
            hz, 200, [(zj('date'), DATE), (zj('acct'), None), (zj('gl'), None), (zj('memo'), None), (zj('inc'), MONEY),
                      (zj('out'), MONEY), (zj('voucher'), None), (zj('handler'), None)])


# ===================================================================================== 收支查询
def _cx(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj = r.zj
    title(ws, f'{CO} 收支查询（按账户、科目、往来单位、明细科目、关键字、日期筛选资金台帐）', 'K')
    note(ws, '淡黄格是条件，不填＝不限。可以只选一个（例如往来单位选某个供应商，就列出付给他的所有款）。摘要关键字是「包含」就算。'
             '最多列 500 笔，上面有笔数和合计；更细的也可以直接在录入本资金台帐用表头筛选。', 'K', height=36)
    widths(ws, {'A': 11, 'B': 9, 'C': 12, 'D': 11, 'E': 14, 'F': 14, 'G': 30, 'H': 12, 'I': 12, 'J': 8, 'K': 16})
    labels = [('A3', '账户'), ('A4', '科目'), ('A5', '往来单位'), ('D3', '明细科目'), ('D4', '摘要关键字'), ('D5', '收／支'),
              ('G3', '日期从'), ('G4', '日期到')]
    for ref, lab in labels:
        plain(ws, int(ref[1:]), ref[0], lab)
    for ref, dv in (('B3', '=L_选账户'), ('B4', '=L_选科目'), ('B5', '=L_选往来'), ('E3', '=L_选明细')):
        inp(ws, int(ref[1:]), ref[0])
        dv_list(ws, dv, ref)
    ws.merge_cells('B3:C3'); ws.merge_cells('B4:C4'); ws.merge_cells('B5:C5')
    inp(ws, 4, 'E'); inp(ws, 5, 'E', '全部')
    dv_list(ws, '全部,收入,支出', 'E5')
    inp(ws, 3, 'H', None, DATE); inp(ws, 4, 'H', None, DATE)
    plain(ws, 6, 'A', '笔数'); auto(ws, 6, 'B', f'=MAX($X$12:$X${11 + ZJ1 - 3})', INT)
    c = ws.cell(7, 1, '=IF(B6>500,"超过 500 笔，下面只列前 500 笔（上面的笔数、合计是全部的），请加条件缩小范围","")')
    c.font = F_WARN
    plain(ws, 6, 'D', '收入合计'); auto(ws, 6, 'E', f'=SUM($Y$12:$Y${11 + ZJ1 - 3})', MONEY)
    plain(ws, 6, 'F', '支出合计'); auto(ws, 6, 'G', f'=SUM($Z$12:$Z${11 + ZJ1 - 3})', MONEY)
    plain(ws, 6, 'H', '净额'); auto(ws, 6, 'I', '=E6-G6', MONEY)
    head(ws, 11, 'X', '序', helper=True); head(ws, 11, 'Y', '收入', helper=True); head(ws, 11, 'Z', '支出', helper=True)
    n = ZJ1 - 3
    for i in range(1, n + 1):
        hr = 11 + i
        ix = lambda k: f'INDEX({zj(k)},{i})'
        cond = (f'AND({ix("date")}<>"",OR($B$3="",{ix("acct")}=$B$3),OR($B$4="",{ix("gl")}=$B$4),OR($B$5="",{ix("party")}=$B$5),'
                f'OR($E$3="",{ix("det")}=$E$3),OR($E$4="",ISNUMBER(SEARCH($E$4,{ix("memo")}&""))),'
                f'OR($E$5="全部",$E$5="",AND($E$5="收入",N({ix("inc")})<>0),AND($E$5="支出",N({ix("out")})<>0)),'
                f'OR($H$3="",N({ix("date")})>=$H$3),OR($H$4="",N({ix("date")})<=$H$4))')
        helper(ws, hr, 'X', f'=N(X{hr - 1})+{cond}')
        helper(ws, hr, 'Y', f'=IF(X{hr}>N(X{hr - 1}),N({ix("inc")}),0)')
        helper(ws, hr, 'Z', f'=IF(X{hr}>N(X{hr - 1}),N({ix("out")}),0)')
    for c in 'XYZ':
        ws.column_dimensions[c].hidden = True
    heads(ws, 8, 'A', ['日期', '凭证号', '账户', '科目', '往来单位', '明细科目', '摘要', '收入', '支出', '经办人', '备注'])
    fields = [('date', DATE), ('voucher', None), ('acct', None), ('gl', None), ('party', None), ('det', None), ('memo', None),
              ('inc', MONEY), ('out', MONEY), ('handler', None), ('note', None)]
    for k in range(1, 501):
        row = 8 + k
        p = f'MATCH({k},$X$12:$X${11 + n},0)'
        for j, (f, fmt) in enumerate(fields):
            auto(ws, row, 1 + j, f'=IFERROR(INDEX({zj(f)},{p})&"","")' if fmt is None else f'=IFERROR(INDEX({zj(f)},{p}),"")', fmt)


# ===================================================================================== 资金月报
def _zy(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj = r.zj
    zym = zj('ym')
    title(ws, f'{CO} 资金月报（当月交帐单：各账户月初、收入、支出、月末，月份见首页）', 'F')
    note(ws, '跟原来的「当月交帐单」一样：每个账户的月初余额、本月收入、本月支出、月末余额（自己账户之间的转账两边都算）。个人代付账户是负数＝公司还欠他的报销款。'
             '下面是本月按总帐科目汇总的收入、支出（相当于原来的数据透视表）。', 'F', height=36)
    widths(ws, {'A': 16, 'B': 10, 'C': 14, 'D': 14, 'E': 14, 'F': 14})
    heads(ws, 4, 'A', ['账户', '类型', '月初余额', '本月收入', '本月支出', '月末余额'])
    acc0 = r.X(JC)
    for i in range(ACC1 - ACC0 + 1):
        row = 5 + i
        k = ACC0 + i
        auto(ws, row, 'A', f'=IF({acc0}$A${k}="","",{acc0}$A${k})')
        auto(ws, row, 'B', f'=IF(A{row}="","",{acc0}$B${k}&"")')
        g = f'A{row}=""'
        flow = lambda crit: (f'SUMIFS({zj("inc")},{zj("acct")},$A{row}{crit})-SUMIFS({zj("out")},{zj("acct")},$A{row}{crit})'
                             f'+SUMIFS({zj("out")},{zj("peer")},$A{row}{crit})-SUMIFS({zj("inc")},{zj("peer")},$A{row}{crit})')
        auto(ws, row, 'C', f'=IF({g},0,N({acc0}$C${k})+{flow(f",{zym},\"<\"&{YM}")})', MONEY)
        auto(ws, row, 'D', f'=IF({g},0,SUMIFS({zj("inc")},{zj("acct")},$A{row},{zj("ym")},{YM})+SUMIFS({zj("out")},{zj("peer")},$A{row},{zj("ym")},{YM}))', MONEY)
        auto(ws, row, 'E', f'=IF({g},0,SUMIFS({zj("out")},{zj("acct")},$A{row},{zj("ym")},{YM})+SUMIFS({zj("inc")},{zj("peer")},$A{row},{zj("ym")},{YM}))', MONEY)
        auto(ws, row, 'F', f'=C{row}+D{row}-E{row}', MONEY)
    total(ws, 29, 'A', '合计'); total(ws, 29, 'B')
    for c in 'CDEF':
        total(ws, 29, c, f'=SUM({c}5:{c}28)', MONEY)
    plain(ws, 30, 'A', '其中：银行现金微信')
    for c in 'CDEF':
        auto(ws, 30, c, f'=SUMIFS({c}5:{c}28,$B$5:$B$28,"<>个人代付")', MONEY)
    plain(ws, 31, 'A', '其中：个人代付（待报销）')
    for c in 'CDEF':
        auto(ws, 31, c, f'=SUMIFS({c}5:{c}28,$B$5:$B$28,"个人代付")', MONEY)
    section(ws, 33, '本月按总帐科目汇总')
    heads(ws, 34, 'A', ['总帐科目', '属性', '本月收入', '本月支出', '净额（收－支）'])
    for k in range(1, 41):
        row = 34 + k
        auto(ws, row, 'A', f'=IFERROR(INDEX({r.sub("gllist")},{k})&"","")')
        auto(ws, row, 'B', f'=IF(A{row}="","",IFERROR(INDEX({r.sub("attr")},MATCH(A{row},{r.sub("gl")},0)),""))')
        auto(ws, row, 'C', f'=IF(A{row}="",0,SUMIFS({zj("inc")},{zj("gl")},$A{row},{zj("ym")},{YM}))', MONEY)
        auto(ws, row, 'D', f'=IF(A{row}="",0,SUMIFS({zj("out")},{zj("gl")},$A{row},{zj("ym")},{YM}))', MONEY)
        auto(ws, row, 'E', f'=C{row}-D{row}', MONEY)
    total(ws, 75, 'A', '合计'); total(ws, 75, 'B')
    for c in 'CDE':
        total(ws, 75, c, f'=SUM({c}35:{c}74)', MONEY)
    plain(ws, 76, 'A', '没填科目的')
    auto(ws, 76, 'C', f'=SUMIFS({zj("inc")},{zj("gl")},"",{zj("ym")},{YM})', MONEY)
    auto(ws, 76, 'D', f'=SUMIFS({zj("out")},{zj("gl")},"",{zj("ym")},{YM})', MONEY)
    cf_bad(ws, 'C76:D76', 'C76<>0')


# ===================================================================================== 首页
def _home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 商标辅料财务帐套 · 首页（报表本）', 'F', height=28)
    plain(ws, 2, 'A', '录入本连接：')
    ws.merge_cells('B2:F2')
    plain(ws, 2, 'B', f'=IF(ISERROR(COUNTIF({r.X(JC)}$A$4:$A$5,"?*")),"请先打开 {ENTRY_FILE}，再在这本按 F9／更新","录入本已连上（数取自 {ENTRY_FILE}）")')
    cf_bad(ws, 'B2', 'LEFT($B$2,2)="请先"'); cf_good(ws, 'B2', 'LEFT($B$2,2)<>"请先"')
    note(ws, '用法：先开录入本（资金台帐、销售对账、采购入账、成本明细、发票粘贴都在那本），再开这本看报表。两本放同一个文件夹，文件名别改。下面年份、月份可以改（淡黄格）。', 'F', row=3, height=32)
    widths(ws, {'A': 30, 'B': 16, 'C': 12, 'D': 34, 'E': 16, 'F': 40, 'G': 4})
    ws.freeze_panes = 'A5'
    plain(ws, 4, 'A', '年份'); inp(ws, 4, 'B', 2026)
    plain(ws, 4, 'D', '月份（本月）'); inp(ws, 4, 'E', 10)
    dv_list(ws, '2024,2025,2026,2027,2028,2029,2030', 'B4')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'E4')
    heads(ws, 6, 'A', ['资金账户', '当前余额', '类型', '本月（见上面月份）', '金额', '说明'])
    jc = r.X(JC)
    for i in range(24):
        row = 7 + i
        k = ACC0 + i
        auto(ws, row, 'A', f'=IF({jc}$A${k}="","",{jc}$A${k})')
        auto(ws, row, 'B', f'=IF(A{row}="","",{jc}$D${k})', MONEY, big=True)
        auto(ws, row, 'C', f'=IF(A{row}="","",{jc}$B${k}&"")')
    total(ws, 31, 'A', '合计（不含个人代付）'); total(ws, 31, 'B', '=SUMIFS(B7:B30,C7:C30,"<>个人代付")', MONEY); total(ws, 31, 'C')
    lr = lambda key: f"INDEX('{LR}'!$D${ROWS[key]}:$O${ROWS[key]},{MON})"
    metrics = [
        ('本月收入', f'={lr("lr_inc")}', '主营业务收入＋税点＋营业外收入'),
        ('本月成本', f'={lr("lr_cost")}', '成本明细＋制造费用（工资水电房租）＋盘点调整'),
        ('本月费用', f'={lr("lr_exp")}', '资金台帐属性是费用、税费的'),
        ('本月利润', f'={lr("lr_profit")}', '收入－成本－费用'),
        ('本月净利润', f'={lr("lr_net")}', '再扣买设备'),
        ('应收账款余额合计', f"='{YS}'!$J$5", '看「应收账款」'),
        ('应付账款余额合计', f"='{YF}'!$H$5", '看「应付账款」'),
        ('客户还没开的发票', f"='{FP}'!$G${ROWS['fp_cust_total']}", '看「发票管理」四'),
        ('供应商还没给的发票', f"='{FP}'!$F${ROWS['fp_sup_total']}", '看「发票管理」三'),
        ('个人代付还没报销', '=-SUMIFS(B7:B30,C7:C30,"个人代付")', '公司欠垫付人的钱'),
        ('本月开出发票（价税合计）', f"=INDEX('{FP}'!$E$5:$E$16,{MON})", ''),
        ('本月收到发票（价税合计）', f"=INDEX('{FP}'!$I$5:$I$16,{MON})", ''),
    ]
    for i, (lab, f, desc) in enumerate(metrics):
        row = 7 + i
        plain(ws, row, 'D', lab); auto(ws, row, 'E', f, MONEY, big=True); plain(ws, row, 'F', desc, wrap=True)
    heads(ws, 33, 'A', ['提示', '笔数', '金额'])
    ws.merge_cells('D33:F33'); head(ws, 33, 'D', '看哪里／怎么处理'); head(ws, 33, 'E', None); head(ws, 33, 'F', None)
    zj, xs, cg, cb, fx, jx = r.zj, r.xs, r.cg, r.cb, r.fx, r.jx
    alerts = [
        ('资金台帐：问题提示', f'=COUNTIF({zj("tip")},"?*")-COUNTIF({zj("tip")},"最好*")', None, '录入本资金台帐「问题提示」列筛选有字的行'),
        ('资金台帐：没选明细科目的', f'=COUNTIF({zj("tip")},"最好*")', None, '不选也能算，但利润表会归到「没选明细」那行'),
        ('销售对账：问题提示', f'=COUNTIF({xs("tip")},"?*")', None, '录入本销售对账「问题提示」列'),
        ('采购入账：问题提示', f'=COUNTIF({cg("tip")},"?*")', None, '录入本采购入账「问题提示」列'),
        ('成本明细：问题提示', f'=COUNTIF({cb("tip")},"?*")', None, '录入本成本明细「问题提示」列'),
        ('本月成本明细还没录', f'=IF(SUMIFS({cb("amt")},{cb("ym")},{YM})=0,1,0)', None, '没录的话本月利润会偏高'),
        ('销项发票：对方对不上客户', f'=COUNTIFS({fx("counted")},"是",{fx("party")},"")', f'=SUMIFS({fx("gross")},{fx("counted")},"是",{fx("party")},"")', '基础资料往来单位填「开票全称」'),
        ('进项发票：对方对不上供应商', f'=COUNTIFS({jx("counted")},"是",{jx("party")},"")', f'=SUMIFS({jx("gross")},{jx("counted")},"是",{jx("party")},"")', '基础资料往来单位填「开票全称」'),
    ]
    for i, (lab, fb, fc, desc) in enumerate(alerts):
        row = 34 + i
        plain(ws, row, 'A', lab, wrap=True)
        auto(ws, row, 'B', fb, INT)
        auto(ws, row, 'C', fc, MONEY)
        ws.merge_cells(f'D{row}:F{row}')
        plain(ws, row, 'D', desc, wrap=True)
    last = 34 + len(alerts) - 1
    cf_bad(ws, f'B34:C{last}', 'AND(ISNUMBER(B34),B34<>0)')
    cap_row = last + 1
    cap = (f'MAX(COUNT({zj("date")})/{ZJ1 - 3},COUNTA({xs("cust")})/{XS1 - 3},COUNTA({cg("sup")})/{CG1 - 3},'
           f'COUNTA({cb("cat")})/{CB1 - 3},COUNTIF({fx("no")},"?*")/{FP1 - 3},COUNTIF({jx("no")},"?*")/{FP1 - 3})')
    plain(ws, cap_row, 'A', '录入本最满的表用了（行数）', wrap=True)
    auto(ws, cap_row, 'B'); auto(ws, cap_row, 'C', f'={cap}', '0%')
    ws.merge_cells(f'D{cap_row}:F{cap_row}')
    plain(ws, cap_row, 'D', f'=IF({cap}>0.8,"快满了：要加行或另开一本（一年一本）","还够用（资金台帐 {ZJ1 - 3} 行、销售对账 {XS1 - 3} 行）")', wrap=True)
    cf_bad(ws, f'C{cap_row}', f'C{cap_row}>0.8')
    nav = cap_row + 2
    section(ws, nav, '跳转')
    for i, sh in enumerate([LR, FY, YS, YF, FP, DZ, CX, ZY, SM]):
        c = ws.cell(nav + 1 + i, 1, f'→ {sh}')
        c.font = F_LINK
        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{sh}'!A1")
    c = ws.cell(nav + 1, 4, f'→ 打开录入本 {ENTRY_FILE}（同一文件夹）')
    c.font = F_LINK
    c.hyperlink = ENTRY_FILE
    # hidden lists for the selectors on 往来对账单 / 收支查询
    for colname, lab, n, src in (('H', '往来单位', 500, r.pty('name')), ('I', '账户', 24, r.acc('A')),
                                 ('J', '科目', 80, r.sub('gllist')), ('K', '明细', 80, r.sub('det'))):
        helper(ws, 5, colname, f'（{lab}，下拉用）')
        for k in range(1, n + 1):
            helper(ws, 5 + k, colname, f'=IFERROR(INDEX({src},{k})&"","")')
        ws.column_dimensions[colname].hidden = True


# ===================================================================================== 使用说明
def _sm(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 使用说明', 'B', height=28)
    widths(ws, {'A': 18, 'B': 110})
    blocks = [
        ('两本怎么用', [
            f'{ENTRY_FILE}：基础资料、资金台帐、销售对账、采购入账、成本明细、两张发票粘贴表。平时只开这一本记账，快。',
            f'{REPORT_FILE}：首页、利润表、费用汇总、应收账款、应付账款、发票管理、往来对账单、收支查询、资金月报。公式直接取录入本的数。',
            '两本放同一个文件夹，文件名别改。看报表：先开录入本，再开报表本（问「更新链接」点更新），首页 B2 显示「录入本已连上」就对了。',
            '录入本没开的时候，报表本别点「更新」：取关着的文件会变成 #VALUE!。要最新的数先开录入本再按 F9。']),
        ('开始用之前', [
            '基础资料：资金账户填期初余额（开始记账那天）；往来单位补齐客户、供应商（供应商已经按 2024 应付表填好，客户只填了 2024 台帐里出现的几个），期初应收、应付、未开票填上。',
            '要开发票的客户：「开票」选是，「税点」填比例（8% 填 0.08）。所有客户、供应商的「开票全称」都填发票上的公司全名，电子税务局的发票才对得上。',
            '科目表是按原来的科目表整理的：总帐科目＋明细科目＋属性。要加科目就在下面空行加，同一个总帐科目的放在一起，属性一定要选。']),
        ('资金台帐（银行混合登录）', [
            '所有银行、现金、微信都记在一张表，一行一笔，按日期往下记，每行自动算这个账户的余额。',
            '收客户货款：科目＝应收账款，往来单位选客户；付供应商货款：科目＝应付账款，往来单位选供应商；费用：选科目和明细科目。',
            '自己账户之间转账（原来的备用金*、往来款*内部周转）：科目＝内部转账，账户填转出方、对方账户填转入方，一行就够。',
            '有人先垫付的费用（原来的待报销）：给他开一个「个人代付」账户，垫付的费用账户选他、记支出；公司报销给他时记内部转账（银行→他的代付账户）。',
            '查询：录入本直接用表头筛选，或在报表本「收支查询」按账户、科目、往来单位、明细科目、关键字、日期查。']),
        ('应收、应付、发票', [
            '销售对账：按产值登记表的格式（可以直接粘生产系统导出的产值明细），是否含税＝是就要开发票；退货、调整选类型，金额填正数。',
            '采购入账：供应商每笔货或每月对账单记一行；退货、少付、让价选类型。供应商开票要另收税点的，税点记一行（品名写「税点」），应付就对了。',
            '发票：电子税务局「发票查询统计」导出开具（销项）、取得（进项）的发票，连表头粘到两张粘贴表 A3，下次接着往下粘。作废的发票不算。',
            '报表本「应收账款」「应付账款」看每家欠款；「发票管理」看客户还没开的、供应商还没给的发票；「往来对账单」选一家就列出明细，可以给对方对账。']),
        ('成本、费用、利润', [
            '成本明细：每月把生产系统导出或整理的成本按类别（原材料、外发加工、辅助材料等）记进来，利润表的成本就取这里。',
            '工资、水电、房租在资金台帐记（科目表属性是「制造费用」），利润表自动算进成本，跟原来利润分配汇总表「本月成本」那段一样；成本明细里不要重复记。想把哪个算成费用，把它的属性改成「费用」就好。',
            '库存一年盘点一次：在基础资料「库存盘点」填年度、盘点月份、期初、期末，利润表在那个月自动加「期初－期末」。',
            '薪资明细照旧在原来的工资表管，发工资在资金台帐记一笔（科目应付工资、明细员工工资）就好。',
            '利润表格式跟原来的利润分配汇总表一样：收入－成本－费用＝本月利润，再扣买设备＝本月净利润；应收应付收付款、借款、股东往来只记录不算利润。',
            '费用汇总：制造费用、费用、税费按明细科目和总帐科目按月汇总，制造费用和费用分开小计（对应利润表的成本、费用）。']),
        ('容量', [
            f'资金台帐 {ZJ1 - 3} 行、销售对账 {XS1 - 3} 行、采购入账 {CG1 - 3} 行、成本明细 {CB1 - 3} 行、发票各 {FP1 - 3} 行。首页最后一行显示最满的表用了多少，超过 80% 就另开一本（建议一年一本，年底把余额抄成下一年期初）。']),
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
