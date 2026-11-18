"""Shared pieces of the 泓溢鞋业 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4 / 月 D4)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layouthy import *
from presetshy import SYS

HOME, PL, BS, FYM, BGL, DZB, YS, BGC, YFH, GYM, YFG, FPG, FKJ, GDZ, YZF, DDH, GZH, ZB, FKM, HTQ, KB, MXZ, PZ, SM = (
    '首页', '利润表', '资产负债表', '费用明细', '报关单利润', '单张报关单', '应收账款', '报关差异', '应付汇总', '供应商明细', '应付跟踪',
    '发票跟踪', '付款计划', '供应商对账单', '运杂费分摊', '代垫运费汇总', '工资汇总', '资金报表', '费用付款明细', '合同清单', '科目余额表',
    '明细账', '记账凭证', '报表说明')
YSM, YYM = '应收月表', '应付月表'
HX, YD, BG, PC, NX, WD, PZD, MXD, DZD = ('汇兑底稿', '余额底稿', '报关单底稿', '批次底稿', '内销底稿', '往来底稿', '凭证底稿', '明细底稿',
                                       '对账底稿')
VISIBLE = [HOME, PL, BS, FYM, BGL, DZB, YS, YSM, BGC, YFH, YYM, GYM, YFG, FPG, FKJ, GDZ, YZF, DDH, GZH, ZB, FKM, HTQ, KB, MXZ, PZ, SM]
HIDDEN = [HX, YD, BG, PC, NX, WD, PZD, MXD, DZD]
REPORT_SHEETS = VISIBLE + HIDDEN
N_KMR = KM1 - KM0 + 1
N_ACCR = ACC1 - ACC0 + 1
N_CAT_R = CAT1 - CAT0 + 1
N_BG = 60 if SMALL else 800           # 报关单底稿 rows (valid declarations, all years)
N_PC = 80 if SMALL else 1500          # 批次底稿 rows (supplier × 付款批次)
N_NX = 100 if SMALL else 1500         # 内销底稿 rows (内销合同 groups)
L_BG = 40 if SMALL else 400           # 报关单利润 / 合同清单 / 应收账款 list rows (one year)
L_NX = 60 if SMALL else 800           # 合同清单 内销合同 list rows
L_PC = 60 if SMALL else 600           # 应付跟踪 list rows
L_SUP = 30 if SMALL else 80           # suppliers on 应付汇总 / 代垫运费汇总 / 发票跟踪
L_GYM = 120 if SMALL else 800          # 供应商明细 lines
L_GDZ = 60 if SMALL else 300           # 供应商对账单 goods lines
L_GDA = 20 if SMALL else 60            # 供应商对账单 应扣款项 lines
L_FKJ = 40 if SMALL else 200           # 付款计划 batches
L_FKL = 120 if SMALL else 600          # 付款计划 goods lines
L_FKM = 120 if SMALL else 500          # 费用付款明细 lines
L_FPL = 120 if SMALL else 800          # 发票跟踪 invoice list
L_GZ = 30 if SMALL else 100            # 工资汇总 employees
DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
FXF = '0.0000'
USD = '#,##0.00;[Red]-#,##0.00;"-"'
D0 = 8                                # first data row of the 底稿 sheets (header on row 7)

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    old = NAMES.setdefault(name, ref)
    assert old == ref, (name, old, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each gets a short defined name (zj_v1, ck_dp, …) so the formulas stay small"""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def ck(self, k): return self.n('ck', CK, CKc, k, R0, CK1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def fp(self, k): return self.n('fp', FP, FPc, k, R0, FP1)
    def kk(self, k): return self.n('kk', KK, KKc, k, R0, KK1)
    def fj(self, k): return self.n('fj', FPJ, FJc, k, R0, FJ1)
    def dd(self, k): return self.n('dd', DD, DDc, k, R0, DD1)
    def yg(self, k): return self.n('yg', YG, YGc, k, R0, YG1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, R0, GZ1)
    def sg(self, k): return self.n('sg', SG, SGc, k, R0, SG1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def wl(self, k): return self.n('wl', WL, WLc, k, R0, WL1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, CATc, k, CAT0, CAT1)
    def km(self, k): return self.n('km', KM, KMc, k, KM0, KM1)
    def hl(self, k): return self.n('hl', HL, HLc, k, HL0, HL1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        """the hidden helper cells of 基础资料 (开账日, 截止, 最后年月 …)"""
        return self.cell(JC, HC, HROW[name])


def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


def home_names(ws, r):
    """首页 selectors (B4 年份, D4 月份; empty = the month of the last entry) and derived cells with short names"""
    inp(ws, 4, 'B', None, '0')
    inp(ws, 4, 'D', None, '0')
    items = [
        ('开账日期', f'=N({r.helper("开账日")})', DATE),
        ('开账ym', f'=N({r.helper("开账年月")})', INT),
        ('最后ym', f'=IF(N({r.helper("最后年月")})>0,N({r.helper("最后年月")}),开账ym)', INT),
        ('选年', f"=IF(AND(ISNUMBER('{HOME}'!$B$4),'{HOME}'!$B$4>=2000,'{HOME}'!$B$4<=2100),INT('{HOME}'!$B$4),INT(最后ym/100))", INT),
        ('选月', f"=IF(AND(ISNUMBER('{HOME}'!$D$4),'{HOME}'!$D$4>=1,'{HOME}'!$D$4<=12),INT('{HOME}'!$D$4),MOD(最后ym,100))", INT),
        ('c_y0', '=选年*100+1', INT),
        ('c_ym', '=选年*100+选月', INT),
        ('月末日', '=DATE(选年,选月+1,1)-1', DATE),
        ('月初日', '=DATE(选年,选月,1)', DATE),
        ('年初日', '=DATE(选年,1,1)', DATE),
        ('年前末', '=DATE(选年,1,1)-1', DATE),
        ('期初日', '=MAX(年初日,开账日期)', DATE),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司名', f'=IF(TRIM({r.setting("name")}&"")="","{CO}",TRIM({r.setting("name")}&""))', None),
        ('录入截止', f'=N({r.helper("截止")})', DATE),
        ('最后日', f'=N({r.helper("最后日期")})', DATE),
        ('报_退税估算', f'=N({r.helper("退税估算")})', INT),
        ('退税科目', f'=N({r.helper("退税记入")})', INT),
        ('报_待付天数', f'=N({r.helper("待付天数")})', INT),
        ('报_增值税率', f'=N({r.helper("增值税率")})', '0%'),
        ('付款日', f"=IF(ISNUMBER('{FKJ}'!$B$3),INT('{FKJ}'!$B$3),月末日)", DATE),
        ('付款前日', '=付款日-1', DATE),
    ]
    hidden_names(ws, items, 'Y', 'Z')


def money_text(x):
    return f'TEXT({x},"#,##0.00")'


def batch_txt(code):
    """yyyymm*10+h → "2026-05上" """
    return f'IF({code}<=0,"",INT({code}/1000)&"-"&TEXT(MOD(INT({code}/10),100),"00")&IF(MOD({code},10)=1,"上","下"))'


def batch_due(code):
    y, m = f'INT({code}/1000)', f'MOD(INT({code}/10),100)'
    return f'IF({code}<=0,0,IF(MOD({code},10)=1,DATE({y},{m}+2,0),DATE({y},{m}+2,15)))'


def batch_from(code):
    """装柜起 of a batch"""
    y, m = f'INT({code}/1000)', f'MOD(INT({code}/10),100)'
    return f'IF({code}<=0,0,IF(MOD({code},10)=1,DATE({y},{m},1),DATE({y},{m},16)))'


def batch_to(code):
    y, m = f'INT({code}/1000)', f'MOD(INT({code}/10),100)'
    return f'IF({code}<=0,0,IF(MOD({code},10)=1,DATE({y},{m},15),DATE({y},{m}+1,0)))'
