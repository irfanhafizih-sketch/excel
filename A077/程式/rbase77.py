"""Shared pieces of the A077 report book: sheet names, short names for the entry-book ranges, 首页 selectors."""
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout77 import *

HOME, BS, LR, CF, KM, PZ, FY = '首页', '资产负债表', '利润表', '现金流量表', '科目余额表', '记账凭证', '费用汇总'
YS, YF, KD, GDD, FP, XZ, ZC, JKB = '应收账款汇总表', '应付账款汇总表', '客户对帐单', '供应商对帐单', '发票管理', '薪资汇总表', '固定资产折旧表', '借款汇总'
CX, ZY, SM, YJ, FL = '收支查询', '资金月报', '使用说明', '月结', '转账分录'
REPORT_SHEETS = [HOME, BS, LR, CF, KM, PZ, FY, YS, YF, KD, GDD, FP, XZ, ZC, JKB, CX, ZY, SM, YJ, FL]

NAMES = {}            # short defined names for long ranges (filled while building)


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def arr(items):
    return '{' + ','.join(f'"{x}"' for x in items) + '}'


class R:
    """ranges of the entry book; each one gets a short defined name (zj_inc, xs_amt, …) so the formulas stay small."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def cell(self, sheet, ref):
        return f"{self.X(sheet)}${''.join(ch for ch in ref if ch.isalpha())}${''.join(ch for ch in ref if ch.isdigit())}"

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def xs(self, k): return self.n('xs', XS, XSc, k, R0, XS1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def cb(self, k): return self.n('cb', CB, CBc, k, R0, CB1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def yg(self, k): return self.n('yg', YG, YGc, k, R0, YG1)
    def yc(self, k): return self.n('yc', YG, YCc, k, R0, YC1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, G0, GZ1)
    def gd(self, k): return self.n('gd', GD, GDc, k, R0, GD1)
    def jk(self, k): return self.n('jk', JK, JKc, k, R0, JK1)
    def fx(self, k): return self.n('fx', FX, FPc, k, R0, FP1)
    def jx(self, k): return self.n('jx', JX, FPc, k, R0, FP1)
    def sub(self, k): return self.n('sub', JC, SUBc, k, SUB0, SUB1)
    def pty(self, k): return self.n('pty', JC, PTYc, k, PTY0, PTY1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)

    def inv(self, c): return nm(f'pd_{c}', self.c(JC, c, INV0, INV1))     # 库存盘点 A 年度 B 月份 C 盘点库存

    def mp(self, c): return nm(f'mp_{c}', self.c(JC, c, MAP0, MAP1))      # 采购记账 A 类别 B 总帐 C 明细


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


def months_head(ws, row, c0):
    for m in range(1, 13):
        c = head(ws, row, col(c0) + m - 1, m)
        c.number_format = MONTH_HDR


MONTHS = [get_column_letter(4 + m) for m in range(12)]      # D..O


def home_names(wb, ws, r):
    """selectors on 首页 (B4 年份, E4 月份) and derived helper cells in hidden column Z, all with short names."""
    inp(ws, 4, 'B', 2026, INT); inp(ws, 4, 'E', 9, INT)
    dv_list(ws, '2024,2025,2026,2027,2028,2029,2030', 'B4')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'E4')
    rows = [('本月', '=选年*100+选月', INT), ('年初月', '=选年*100+1', INT), ('月初', '=DATE(选年,选月,1)', DATE),
            ('月末', '=EOMONTH(DATE(选年,选月,1),0)', DATE), ('年初日', '=DATE(选年,1,1)', DATE),
            ('开账日', f'={r.cell(JC, f"B{SET_OPEN}")}', DATE), ('开账月', '=YEAR(开账日)*100+MONTH(开账日)', INT),
            ('开账序', '=YEAR(开账日)*12+MONTH(开账日)-1', INT), ('本月序', '=选年*12+选月-1', INT), ('年初序', '=选年*12', INT),
            ('c_lt', '="<"&本月', None), ('c_le', '="<="&本月', None), ('c_ge', '=">="&年初月', None), ('c_lty', '="<"&年初月', None),
            ('公司名', f'={r.cell(JC, f"B{SET_NAME}")}&""', None), ('制单人', f'={r.cell(JC, f"B{SET_MAKER}")}&""', None),
            ('审核人', f'={r.cell(JC, f"B{SET_CHECK}")}&""', None), ('一年后', '=EDATE(月末,12)', DATE)]
    names = {'选年': f"'{HOME}'!$B$4", '选月': f"'{HOME}'!$E$4"}
    for i, (name, f, fmt) in enumerate(rows):
        row = 2 + i
        helper(ws, row, 'Y', name)
        helper(ws, row, 'Z', f, fmt)
        names[name] = f"'{HOME}'!$Z${row}"
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    for c in 'YZ':
        ws.column_dimensions[c].hidden = True
