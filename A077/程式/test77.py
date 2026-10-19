"""Synthetic test of A077 第二版: a full quarter (2026-01..03) of made-up books, every key figure checked against
hand-computed numbers (balance sheet, P&L, cash flow, trial balance, vouchers, AR/AP by month, statements, payroll,
fixed assets, loans, tips).  usage: test77.py <recalc.py> <输出资料夹>"""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci
from build77 import recalc_merged
from layout77 import *
from ledger77 import ROWS
from rbase77 import HOME, BS, LR, CF, KM, PZ, YS, YF, KD, GDD, XZ, ZC, JKB

D = dt.date
T = dt.datetime


def put(ws, row, cols, values):
    for c, v in zip(cols, values):
        if v is not None:
            ws.cell(row, ci(c), v)


def find_row(ws, col_, value, r0=1, r1=None):
    for r in range(r0, (r1 or ws.max_row) + 1):
        if ws.cell(r, ci(col_)).value == value:
            return r
    raise KeyError(value)


ZJ_ROWS = [
    (D(2026, 1, 5), None, '台州行', '应收账款', '新晨织标', None, '新晨货款', 5000, None, None, None),
    (D(2026, 1, 5), None, '现金8424卡', '其他应付款', None, '设备款', 'A06 小设备', None, 1200, None, None),
    (D(2026, 1, 6), None, '泰隆8796', '应收账款', '罗老板', None, '罗老板货款', 1000, None, None, None),
    (D(2026, 1, 8), None, '台州行', '应付账款', '国光', None, '付国光', None, 1500, None, None),
    (D(2026, 1, 10), None, '台州行', '应付账款', '旭鹏（原双龙）', None, '付旭鹏', None, 3000, None, None),
    (D(2026, 1, 12), None, '台州行', '管理费用', None, '办公用品', '办公用品', None, 200, None, None),
    (D(2026, 1, 15), None, '农行', '内部转账', None, None, '取现', None, 2000, '现金8424卡', None),
    (D(2026, 1, 20), None, '贺斌代付', '交通费用', None, '汽油费', '加油', None, 300, None, None),
    (D(2026, 1, 22), None, '台州行', '其他应付款', None, '设备款', '软件', None, 2400, None, None),
    (D(2026, 1, 25), None, '台州行', '内部转账', None, None, '报销贺斌', None, 1000, '贺斌代付', None),
    (D(2026, 1, 31), None, '台州行', '应付职工薪酬', '贺斌', '工资', '1月工资公帐', None, 5000, None, None),
    (D(2026, 1, 31), None, '泰隆8796', '应付职工薪酬', None, '工资', '1月工资私卡', None, 3000, None, None),
    (D(2026, 2, 1), None, '农行', '长期借款', None, None, 'J02 借入', 50000, None, None, 'J02'),
    (D(2026, 2, 3), None, '台州行', '其他应付款', None, '设备款', '装修首付', None, 2000, None, None),
    (D(2026, 2, 12), None, '台州行', '生产成本', None, '辅助材料', '纸箱', None, 600, None, None),
    (D(2026, 2, 15), None, '现金8424卡', '营业外收入', None, '其它收入', '卖旧机', 1500, None, None, None),
    (D(2026, 2, 20), None, '台州行', '应付账款', '华凯机械', None, '付电脑款', None, 6000, None, None),
    (D(2026, 2, 28), None, '台州行', '应付利息', None, None, 'J01 利息', None, 1000, None, 'J01'),
    (D(2026, 3, 1), None, '农行', '财务费用', None, '借款利息', 'J02 利息', None, 200, None, 'J02'),
    (D(2026, 3, 2), 'T1', '台州行', '内部转账', None, None, '转农行', None, 10000, '农行', None),
    (D(2026, 3, 2), 'T1', '台州行', '财务费用', None, '银行各类收费/利息', '手续费', None, 5, None, None),
    (D(2026, 3, 10), None, '台州行', '长期借款', None, None, 'J03 借入', 30000, None, None, 'J03'),
    (D(2026, 3, 12), None, '农行', '其他应收款', '梅平', '员工借支', '梅平还款', 500, None, None, None),
    (D(2026, 3, 15), None, '邮政', '制造费用', None, '厂房房租', '房租', None, 2500, None, None),
    (D(2026, 3, 18), None, '台州行', '管理费用', None, None, '杂费', None, 99, None, None),
    (D(2026, 3, 20), None, '台州行', '短期借款', None, None, '还J01', None, 40000, None, 'J01'),
    (D(2026, 3, 25), None, '台州行', '税金及附加', None, '增值税等附加', '交税', None, 150, None, None),
    (D(2026, 3, 26), None, '台州行', '管理费用', None, '社保个税', '社保', None, 520, None, None),
    (D(2026, 3, 28), None, '农行', '实收资本', None, None, '股东投资', 20000, None, None, None),
    (D(2026, 3, 29), None, '台州行', '利润分配', None, '分红', '分红', None, 5000, None, None),
    (D(2026, 3, 30), None, '微信', None, None, None, '不知道', None, 88, None, None),
    (D(2026, 3, 31), None, '台州行', '应收账款', '刘总', None, '刘总货款', 300, None, None, None),
    (D(2026, 3, 31), None, '现金8424卡', '应付职工薪酬', '孙日广', '工资', '孙日广工资', None, 1000, None, None),
    (D(2027, 1, 5), None, '台州行', '应收账款', '新晨织标', None, '次年收款', 1000, None, None, None),
]


def xs_line(cust, qty, price, amt, when, typ=None, po='SS1', dn='S1', item='品名'):
    row = [' √ ', cust, po, dn, 'P1', item, '1*1', qty, price, amt, when, None, None, '侯紫英', '织唛', '出库'] + [None] * 9
    return row + [typ, None, None, None]


def fill_entry(wb):
    jc = wb[JC]
    put(jc, ACC0 + 6, 'ABC', ['邮政', '银行', '公帐'])
    put(jc, ACC0 + 7, 'ABC', ['农商行', '银行', '公帐'])
    for i, v in enumerate([100000, 50000, 20000, 5000, 0, -3000, 0, 0]):
        jc[f'D{ACC0 + i}'] = v
    P = PTYc
    for name, k, v in (('新晨织标', 'ar0', 10000), ('新晨织标', 'rate', 0.08), ('罗老板', 'ar0', 2000), ('刘总', 'ar0', -500),
                       ('旭鹏（原双龙）', 'ap0', 8000), ('旭鹏（原双龙）', 'inv', '是'), ('国光', 'ap0', 1500),
                       ('新晨织标', 'full', '东阳新晨织标有限公司'), ('旭鹏（原双龙）', 'full', '张家港旭鹏纱线')):
        r = find_row(jc, P['name'], name, PTY0, PTY1)
        jc[f'{P[k]}{r}'] = v
    put(jc, INV0, 'ABC', [2026, 3, 20500])
    qc = wb[QC]
    for i, row in enumerate([('生产成本', '原材料', None, 20000, None), ('实收资本', '投资款', None, None, 100000),
                             ('其他应收款', '员工借支', '梅平', 1000, None)]):
        put(qc, R0 + i, 'ABCDE', row)
    yg = wb[YG]
    for i, row in enumerate([('贺斌', 1, None, '管理', None, None, 6000, 4000), ('孙日广', 2, '厂长/固', None, None, None, None, 1000),
                             ('梅平', 6, '挡车'), ('张三', 20, '剪折', None, D(2026, 2, 1)), ('李四', 21, '挡车', None, None, D(2026, 2, 28))]):
        put(yg, R0 + i, 'ABCDEFGH', row)
    put(yg, R0, 'MNOPQ', [202601, 5000, 0, None, 25600])
    put(yg, R0 + 1, 'MN', [202602, 4800])
    gz = wb[GZ]
    cols = 'ABCDEFGHIJKLMNOPQR'
    rows = [
        dict(A=202601, B=1, D='贺斌', E=8000, M=8000, Q=300, U=300, Z=5000, AB=D(2026, 1, 31), AC=5000, AD=D(2026, 1, 31), AE=3000, AF='1/31 公帐5000 泰隆3000'),
        dict(A=202602, B=1, D='贺斌', E=8000, M=8000, Q=300, U=300, Z=5000),
        dict(A=202603, B=1, D='贺斌', E=8000, M=8000, Q=300, U=300, Z=5000),
        dict(A=202601, B=2, C='厂长/固', D='孙日广', E=9000, F=29, G=29, M=9000, Q=300),
        dict(A=202602, B=2, C='厂长/固', D='孙日广', E=9000, F=29, G=29, M=9000, P=200, Q=300),
        dict(A=202601, D='孙日广', AD=D(2026, 3, 31), AE=1000, AF='26.3.31 现金卡发1000'),
        dict(A=202601, B=6, C='挡车', D='梅平', L=5000, O=300),
        dict(A=202603, B=6, C='挡车', D='梅平', L=5000, X=5100),
        dict(A=202602, B=20, C='剪折', D='张三', E=5000, F=29, G=29, M=5000),
        dict(A=202603, B=20, C='剪折', D='张三', E=5000, F=29, G=20, M=4000),
        dict(A=202602, D='张三', AD=D(2026, 3, 10), AE=3000),
        dict(A=202601, B=21, C='挡车', D='李四', M=3000),
        dict(A=202602, B=21, C='挡车', D='李四', M=3000),
        dict(A=202603, B=30, D='王五', M=1000),
    ]
    for i, d in enumerate(rows):
        for k, v in d.items():
            gz[f'{k}{G0 + i}'] = v
    gd = wb[GD]
    for i, row in enumerate([('A01', '织机', '固定资产', '制造', D(2025, 1, 15), 120000, 120, 0.05, 10450),
                             ('A02', '电脑', '固定资产', '管理', D(2026, 2, 10), 6000, 36, 0),
                             ('A03', '软件', '无形资产', '管理', D(2026, 1, 20), 2400, 24, 0),
                             ('A04', '装修', '长期待摊费用', '制造', D(2026, 2, 1), 3000, 3, 0),
                             ('A05', '旧机', '固定资产', '制造', D(2025, 6, 1), 10000, 10, 0, 6000, D(2026, 2, 15)),
                             ('A06', '小设备', '固定资产', '制造', D(2026, 1, 5), 1000, 3, 0)]):
        put(gd, R0 + i, 'ABCDEFGHIJ', row)
    jk = wb[JK]
    for i, row in enumerate([('J01', '台州银行', '短期借款', D(2025, 10, 1), D(2026, 9, 30), 100000, 0.06, '是', 100000),
                             ('J02', '农商行', '长期借款', D(2026, 2, 1), D(2027, 1, 31), 50000, 0.048, '否'),
                             ('J03', '某某', '长期借款', D(2026, 3, 10), D(2028, 12, 31), 30000, 0.036, '是')]):
        put(jk, R0 + i, 'ABCDEFGHI', row)
    zj = wb[ZJ]
    for i, row in enumerate(ZJ_ROWS):
        put(zj, R0 + i, 'ABCDEFGHIJM', row)
    xs = wb[XS]
    lines = [XS_EXPORT + [None] * 4,
             xs_line('新晨织标', 1000, 1.2, 1200, T(2026, 1, 10, 10, 0, 0)),
             xs_line('罗老板', 500, 1, 500, T(2026, 1, 15, 11, 0, 0), po='SS2'),
             xs_line('刘总', 300, 1, 300, T(2026, 1, 20, 9, 30, 0), po='SS3'),
             xs_line('新晨织标', 2000, 1, 2000, T(2026, 2, 5, 9, 0, 0), po='SS4'),
             xs_line('新晨织标', 200, 1, 200, T(2026, 2, 20, 9, 0, 0), typ='退货', po='SS4'),
             xs_line('罗老板', 1000, 1, 1000, T(2026, 3, 3, 9, 0, 0), po='SS5'),
             xs_line('刘总', 100, 0.078, 50, T(2026, 3, 5, 9, 0, 0), po='SS6'),
             xs_line('刘总', 2, 113, 113, T(2026, 3, 6, 9, 0, 0), po='SS7'),
             xs_line('罗老板', None, None, 100, D(2026, 3, 31), typ='调整', po=None, dn=None, item='让价'),
             [None] * 6 + ['合计：', 5102, None, 5463] + [None] * 19,
             XS_EXPORT + [None] * 4]
    lines += [list(x) for x in lines[6:10]]
    lines += [[None] * 6 + ['合计：', 1102, None, 1263] + [None] * 19,
              xs_line('新晨织标', 400, 1, 400, T(2027, 1, 8, 9, 0, 0), po='SS9')]
    for i, row in enumerate(lines):
        for j, v in enumerate(row):
            if v is not None:
                xs.cell(R0 + i, 1 + j, v)
    cg = wb[CG]
    for i, row in enumerate([(D(2026, 1, 8), '旭鹏（原双龙）', None, 'D1', '纱线', None, None, 5000),
                             (D(2026, 1, 25), '盛鑫', None, 'D2', '外发', None, None, 2000),
                             (D(2026, 2, 10), '华凯机械', None, 'D3', '电脑', None, None, 6000),
                             (D(2026, 2, 28), '国大管业', None, 'D4', '水电', None, None, 800),
                             (D(2026, 3, 5), '旭鹏（原双龙）', '退货', 'D5', '退纱', None, None, 500),
                             (D(2026, 3, 15), '现金其他', None, 'D6', '杂料', None, None, 300)]):
        put(cg, R0 + i, 'ABCDEFGH', row)
    cb = wb[CB]
    put(cb, R0, 'ABD', [D(2026, 1, 1), '原材料', 4000])
    put(cb, R0 + 1, 'ABD', [D(2026, 1, 1), '外发加工', 2000])
    fx, jx = wb[FX], wb[JX]
    put(fx, R0, 'ACHIJKLO', [1, '001', '东阳新晨织标有限公司', '2026-02-10', 1000, 130, 1130, '正常'])
    put(jx, R0, 'ACFIJKLO', [1, '101', '张家港旭鹏纱线', '2026-01-20', 4424.78, 575.22, 5000, '正常'])


def fill_report(wb):
    wb['首页']['B4'] = 2026
    wb['首页']['E4'] = 3
    wb['记账凭证']['C3'] = 3
    wb['记账凭证']['D3'] = '记-T1'
    wb['客户对帐单']['B3'] = '新晨织标'
    wb['供应商对帐单']['B3'] = '旭鹏（原双龙）'


def main(recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, 'test77_merged.xlsx')
    if reuse and os.path.exists(path):          # only re-check the numbers of the last recalculated file
        from openpyxl import Workbook
        from report77 import build_report
        build_report(Workbook(), ext=False)     # fills ROWS (cell positions)
    else:
        info = recalc_merged(path, recalc, fill_entry, fill_report)
        print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'))
    wb = load_workbook(path, data_only=True)
    res = []

    def norm(x):
        if isinstance(x, (list, tuple)):
            return type(x)(norm(y) for y in x)
        return '' if x is None else x

    def chk(label, got, want, tol=0.011):
        got = norm(got)
        if isinstance(want, (int, float)) and not isinstance(want, bool):
            ok = isinstance(got, (int, float)) and abs(got - want) <= tol
        else:
            ok = got == want
        res.append(ok)
        print(('ok  ' if ok else 'FAIL'), label, got, '' if ok else f'(want {want})')

    v = lambda sh, ref: wb[sh][ref].value
    # ---------------- 资产负债表
    L = ROWS['bs_rows']
    bs_end = {1: 206838, 2: 10752, 3: 0, 4: 588, 5: 20500, 6: 238678, 7: 127000, 8: 14133.33, 9: 112866.67, 10: 2100, 11: 1000,
              12: 115966.67, 13: 354644.67, 14: 60000, 15: 12600, 16: 337, 17: 71200, 18: 0, 19: 390, 20: 3100, 21: 50000,
              22: 197627, 23: 30000, 24: 30000, 25: 227627, 26: 120000, 29: 7017.67, 30: 127017.67, 31: 354644.67}
    bs_start = {1: 175000, 2: 12000, 4: 1000, 5: 20000, 7: 130000, 8: 16450, 13: 321550, 14: 100000, 15: 9500, 16: 500,
                17: 11000, 20: 3000, 26: 100000, 29: 97550, 31: 321550}
    for no, want in bs_end.items():
        chk(f'资产负债表 期末 行{no}', v(BS, f'{"C" if no <= 13 else "G"}{L[no]}'), want)
    for no, want in bs_start.items():
        chk(f'资产负债表 年初 行{no}', v(BS, f'{"D" if no <= 13 else "H"}{L[no]}'), want)
    chk('资产负债表 核对 期末', v(BS, f'C{ROWS["bs_check"]}'), 0)
    chk('资产负债表 核对 年初', v(BS, f'D{ROWS["bs_check"]}'), 0)
    chk('资产负债表 待查', v(BS, f'C{ROWS["bs_pending"]}'), 88)
    # ---------------- 利润表
    for key, wants in (('lr_inc', (2136, 3444, 1135)), ('lr_cost', (25550, 22183.33, 15183.33)), ('lr_exp', (9100, 10600, 9630.67)),
                       ('lr_profit', (-32514, -29339.33, -23679)), ('lr_dep', (2050, 3383.33, 2550)), ('lr_asset', (3600, 2000, 0)),
                       ('lr_purchase', (7000, 6800, -200)), ('lr_cb', (6000, 0, 0))):
        for m, want in enumerate(wants):
            chk(f'利润表 {key} {m + 1}月', v(LR, f'{"DEF"[m]}{ROWS[key]}'), want)
    chk('利润表 1～3月利润', sum(v(LR, f'{c}{ROWS["lr_profit"]}') for c in 'DEF'), -85532.33)
    # 4～12 月只有自动的折旧（8550+1500.03+900+1000+333.34）和计提利息（(300+90)×9）
    chk('利润表 全年利润（含 4～12 月折旧、利息）', v(LR, f'P{ROWS["lr_profit"]}'), -85532.33 - 15793.37)
    chk('利润表 核对科目余额表', v(LR, f'D{ROWS["lr_check"]}'), 0)
    lr = wb[LR]
    det = {(lr.cell(r, 2).value, lr.cell(r, 3).value): r for r in range(5, ROWS['lr_profit'])}
    for (gl, d_), wants in ((('主营业务收入', '开票'), (1700, 1800, 900)), (('主营业务收入', '不开票'), (300, 0, 163)),
                            (('主营业务收入', '开票税点'), (136, 144, 72)), (('主营业务成本', '原材料'), (4000, 0, -500)),
                            (('主营业务成本', '辅助材料'), (0, 600, 0)), (('主营业务成本', '盘点差异'), (0, 0, 500)),
                            (('制造费用', '工资（工资表）'), (17600, 17500, 10100)), (('制造费用', '水电费'), (0, 800, 0)),
                            (('管理费用', '工资（工资表）'), (8000, 8000, 8000)), (('财务费用', '借款利息'), (500, 500, 590)),
                            (('营业外支出', '资产处置损失'), (0, 2000, 0)), (('营业外收入', '其它收入'), (0, 1500, 0))):
        r = det.get((gl, d_))
        for m, want in enumerate(wants):
            chk(f'利润表 {gl}/{d_} {m + 1}月', lr.cell(r, 4 + m).value if r else None, want)
    r = find_row(lr, 'C', '没选明细的费用、税费')
    chk('利润表 没选明细的费用 3月', lr.cell(r, 6).value, 99)
    # ---------------- 现金流量表
    CFR = ROWS['cf_rows']
    ytd = {1: 6300, 2: 2000, 3: 11100, 4: 9520, 5: 150, 6: 3892, 7: -16362, 12: 5600, 13: -5600, 14: 80000, 15: 20000, 16: 40000,
           17: 1200, 18: 5000, 19: 53800, 20: 31838, 21: 175000, 22: 206838}
    mon = {1: 300, 2: 500, 3: 0, 4: 1520, 5: 150, 6: 2692, 7: -3562, 14: 30000, 15: 20000, 16: 40000, 17: 200, 18: 5000,
           19: 4800, 20: 1238, 21: 205600, 22: 206838}
    for no, want in ytd.items():
        chk(f'现金流量表 本年 行{no}', v(CF, f'D{CFR[no]}'), want)
    for no, want in mon.items():
        chk(f'现金流量表 本月 行{no}', v(CF, f'C{CFR[no]}'), want)
    chk('现金流量表 1月净增加', v(CF, f'F{CFR[20]}'), -11300)
    chk('现金流量表 2月净增加', v(CF, f'G{CFR[20]}'), 41900)
    chk('现金流量表 2月期初现金', v(CF, f'G{CFR[21]}'), 163700)
    chk('现金流量表 核对', v(CF, f'C{ROWS["cf_check"]}'), 0)
    # ---------------- 科目余额表
    km = wb[KM]
    kc = ROWS['km_check']
    for c_ in 'DFHJ':
        chk(f'科目余额表 合计借贷差 {c_}', km[f'{c_}{kc}'].value, 0)
    kr = {km.cell(r, 2).value: r for r in range(6, kc)}
    for name, col_, want in (('应付职工薪酬', 'K', 71200), ('应付利息', 'K', 390), ('生产成本', 'J', 20500), ('主营业务成本', 'J', 6900),
                             ('主营业务成本', 'H', 6900), ('银行存款', 'J', 56826 + 128300 + 18000 - 2500), ('库存现金', 'J', 6300),
                             ('其他货币资金', 'K', 88), ('累计折旧', 'K', 14133.33), ('利润分配', 'E', 97550),
                             ('利润分配', 'K', 97550 - 5000), ('实收资本', 'K', 120000), ('应收账款', 'J', 10415),
                             ('应付账款', 'K', 12600), ('其他应付款', 'K', 3100), ('长期借款', 'K', 80000), ('短期借款', 'G', 0),
                             ('短期借款', 'F', 40000), ('应收账款', 'F', 1135), ('应收账款', 'G', 300), ('待查（资金台帐科目没选对）', 'J', 88),
                             ('管理费用', 'L', 99), ('固定资产', 'L', 0), ('长期借款', 'L', 0), ('应付利息', 'L', 0)):
        chk(f'科目余额表 {name} {col_}', km[f'{col_}{kr[name]}'].value if name in kr else None, want)
    kd = {km.cell(r, 2).value: r for r in range(kc + 2, km.max_row + 1) if km.cell(r, 2).value}
    for name, col_, want in (('银行存款－台州行', 'J', 56826), ('银行存款－农行', 'J', 128300), ('其他应付款－贺斌代付', 'K', 2300),
                             ('其他应付款－设备款', 'K', 800), ('其他应收款－员工借支', 'J', 500), ('应付职工薪酬－工资', 'K', 71200),
                             ('利润分配－未分配利润', 'E', 97550), ('生产成本－盘点调整', 'I', 500)):
        chk(f'科目余额表 {name} {col_}', km[f'{col_}{kd[name]}'].value if name in kd else None, want)
    # ---------------- 记账凭证
    pz = wb[PZ]
    lines = [(pz[f'B{8 + i}'].value, pz[f'C{8 + i}'].value, pz[f'D{8 + i}'].value, pz[f'E{8 + i}'].value) for i in range(4)]
    chk('记账凭证 记-T1 第1行', lines[0], ('银行存款', '农行', 10000, 0))
    chk('记账凭证 记-T1 第2行', lines[1], ('银行存款', '台州行', 0, 10000))
    chk('记账凭证 记-T1 第3行', lines[2], ('财务费用', '银行各类收费/利息', 5, 0))
    chk('记账凭证 记-T1 第4行', lines[3], ('银行存款', '台州行', 0, 5))
    chk('记账凭证 合计借', pz['D20'].value, 10005)
    chk('记账凭证 合计贷', pz['E20'].value, 10005)
    d0 = ROWS['pz_dir']
    for i, want in enumerate([1135, -200, -200, 500, 18100, 2550, 0, 0, 390]):
        chk(f'凭证目录 转-0{i + 1}', pz[f'D{d0 + i}'].value, want)
    chk('凭证目录 记账凭证第1张', (pz[f'B{d0 + 9}'].value, pz[f'D{d0 + 9}'].value), ('记-001', 200))
    # ---------------- 应收／应付汇总表
    ys = wb[YS]
    t0 = ROWS['ys_tot']
    chk('应收汇总 合计期初', ys[f'C{t0}'].value, 11500)
    chk('应收汇总 合计本年', ys[f'Q{t0}'].value, 17015)
    chk('应收汇总 合计少收', ys[f'R{t0}'].value, 300)
    chk('应收汇总 合计个人已收', ys[f'S{t0}'].value, 1000)
    chk('应收汇总 合计未收', ys[f'T{t0}'].value, 10415)
    chk('应收汇总 合计含次年1月', ys[f'U{t0}'].value, 9847)
    chk('应收汇总 合计未开票', ys[f'V{t0}'].value, 3270)
    r = find_row(ys, 'A', '新晨织标', 10)
    chk('应收汇总 新晨 期初', ys[f'C{r}'].value, 10000)
    chk('应收汇总 新晨 2月应收产值', ys[f'E{r}'].value, 2144)
    chk('应收汇总 新晨 2月已开发票', ys[f'E{r + 1}'].value, 1130)
    chk('应收汇总 新晨 1月已收款', ys[f'D{r + 2}'].value, 5000)
    chk('应收汇总 新晨 次年1月应收', ys[f'P{r}'].value, 432)
    chk('应收汇总 新晨 次年1月已收', ys[f'P{r + 2}'].value, 1000)
    chk('应收汇总 新晨 未收', ys[f'T{r}'].value, 8240)
    chk('应收汇总 新晨 含次年1月', ys[f'U{r}'].value, 7672)
    chk('应收汇总 显示的客户', [ys[f'A{10 + 3 * k}'].value for k in range(4)], ['新晨织标', '罗老板', '刘总', ''])
    r = find_row(ys, 'A', '罗老板', 10)
    chk('应收汇总 罗老板 个人已收', ys[f'S{r}'].value, 1000)
    chk('应收汇总 罗老板 未收', ys[f'T{r}'].value, 2512)
    yf = wb[YF]
    t0 = ROWS['yf_tot']
    chk('应付汇总 合计上年未付', yf[f'C{t0}'].value, 9500)
    chk('应付汇总 合计本年', yf[f'Q{t0}'].value, 23600)
    chk('应付汇总 合计已付', yf[f'Q{t0 + 2}'].value, 10500)
    chk('应付汇总 合计少付', yf[f'R{t0}'].value, 500)
    chk('应付汇总 合计未付', yf[f'S{t0}'].value, 12600)
    r = find_row(yf, 'A', '旭鹏（原双龙）', 10)
    chk('应付汇总 旭鹏 未付', yf[f'S{r}'].value, 9500)
    chk('应付汇总 旭鹏 1月已收发票', yf[f'D{r + 1}'].value, 5000)
    chk('应付汇总 旭鹏 未收票', yf[f'U{r}'].value, -500)
    chk('应付汇总 显示的供应商', [yf[f'A{10 + 3 * k}'].value for k in range(7)], ['旭鹏（原双龙）', '国光', '盛鑫', '国大管业', '华凯机械', '现金其他', ''])
    # ---------------- 对帐单
    kd_ = wb[KD]
    chk('客户对帐单 新晨 期初/销售/税点/收款/期末', tuple(kd_[f'{c}5'].value for c in 'ACEGI'), (10000, 3000, 240, 5000, 8240))
    chk('客户对帐单 新晨 笔数', kd_['D7'].value, '共 3 笔')
    chk('客户对帐单 新晨 金额合计', kd_['H7'].value, 3000)
    chk('客户对帐单 第3笔', (kd_['H11'].value, kd_['J11'].value), (-200, '退货'))
    gd_ = wb[GDD]
    chk('供应商对帐单 旭鹏 期初/采购/付款/期末', tuple(gd_[f'{c}5'].value for c in 'ACGI'), (8000, 4500, 3000, 9500))
    # ---------------- 薪资汇总表
    xz = wb[XZ]
    t0 = ROWS['xz_t']
    chk('薪资汇总 未付款合计', xz[f'R{t0}'].value, 67200)
    chk('薪资汇总 公帐未付合计', xz[f'S{t0}'].value, 16000)
    chk('薪资汇总 私卡未付合计', xz[f'T{t0}'].value, 51200)
    e0 = ROWS['xz_E0']
    for i, (name, rr, u) in enumerate((('贺斌', 26000, '上年'), ('孙日广', 18800, '1月'), ('梅平', 10400, '1月'), ('张三', 6000, '2月'),
                                       ('李四', 6000, '1月'))):
        r = e0 + 5 * i
        chk(f'薪资汇总 {name}', (xz[f'A{r}'].value, xz[f'R{r}'].value, xz[f'U{r}'].value), (name, rr, u))
    chk('薪资汇总 贺斌 期初未付', xz[f'C{e0 + 2}'].value, 10000)
    chk('薪资汇总 贺斌 1月公帐已付', xz[f'D{e0 + 3}'].value, 5000)
    c1, c2 = ROWS['xz_checks']
    ck = {xz.cell(r, 1).value: r for r in range(c1, c2 + 1)}
    for lab, col_, want in (('工资明细：实发合计', 'F', 18100), ('差额（名册外的人，或超过 80 人）', 'F', 1000),
                            ('差额（申报－个税系统）', 'D', 0), ('差额（申报－个税系统）', 'E', 200), ('差额（实发合计－手工合计）', 'D', 0),
                            ('差额（公帐：银行－登记）', 'D', 0), ('差额（私卡：银行－登记）', 'D', 0), ('差额（私卡：银行－登记）', 'F', -3000),
                            ('员工名册：这个月在职人数', 'D', 4), ('员工名册：这个月在职人数', 'E', 5), ('员工名册：这个月在职人数', 'F', 4),
                            ('漏登：在职却没登工资的人数', 'D', 0), ('漏登：在职却没登工资的人数', 'E', 1), ('漏登：在职却没登工资的人数', 'F', 1),
                            ('工资明细：名册外的人（登了工资的行数）', 'F', 1), ('差额（申报－个税系统）', 'F', 0),
                            ('漏登：在职却没登工资的人数', 'G', ''), ('差额（实发合计－手工合计）', 'E', 0)):
        chk(f'薪资核对 {lab} {col_}', xz[f'{col_}{ck[lab]}'].value, want)
    chk('薪资汇总 本月漏登名单', xz['W38'].value, '孙日广')
    chk('薪资汇总 欠薪清单', [xz[f'W{5 + k}'].value for k in range(6)], ['贺斌', '孙日广', '梅平', '张三', '李四', ''])
    # ---------------- 固定资产折旧表、借款汇总
    zc = wb[ZC]
    chk('折旧表 固定资产 原值/本月/本年/累计/净值', tuple(zc[f'{c}4'].value for c in 'FIJKL'), (127000, 1450, 5683.33, 14133.33, 112866.67))
    chk('折旧表 无形资产 本年/累计/净值', tuple(zc[f'{c}5'].value for c in 'JKL'), (300, 300, 2100))
    chk('折旧表 核对', (zc['M4'].value, zc['M5'].value, zc['M6'].value), ('0／0', '0／0', '0'))
    rA06 = find_row(zc, 'A', 'A06', 14)
    chk('折旧表 A06 本月折旧/累计', (zc[f'I{rA06}'].value, zc[f'K{rA06}'].value), (333.33, 666.66))
    rA05 = find_row(zc, 'A', 'A05', 14)
    chk('折旧表 A05 状态', zc[f'M{rA05}'].value, '已处置')
    jb = wb[JKB]
    chk('借款汇总 短期 年初/月末/核对', (jb['H4'].value, jb['K4'].value, jb['O4'].value), (100000, 60000, 0))
    chk('借款汇总 长期 月末/本月利息/核对', (jb['K5'].value, jb['L5'].value, jb['O5'].value), (80000, 90, 0))
    chk('借款汇总 一年内到期', jb['N7'].value, 50000)
    chk('借款汇总 J01 本月利息/已付利息', (jb['L10'].value, jb['M10'].value), (300, 1000))
    # ---------------- 首页
    hm = wb[HOME]
    hv = {hm.cell(r, 4).value: hm.cell(r, 5).value for r in range(7, 25)}
    for lab, want in (('本月利润', -23679), ('资产总计', 354644.67), ('欠员工工资', 67200), ('借款余额', 140000), ('本月现金净增加', 1238)):
        chk(f'首页 {lab}', hv.get(lab), want)
    al = {hm.cell(r, 1).value: hm.cell(r, 2).value for r in range(34, 52)}
    for lab, want in (('资产负债表不平', 0), ('待查：资金台帐科目没选对', 1), ('资金台帐：问题提示', 1), ('资金台帐：注意（橙色）', 2),
                      ('销售对账：重复粘贴（不算）', 4), ('工资明细：问题提示', 2), ('工资：本月在职没登工资（漏登）', 1),
                      ('固定资产：问题提示', 0), ('借款：问题提示', 0), ('期初余额：问题提示', 0), ('销项发票：对方对不上客户', 0)):
        chk(f'首页提示 {lab}', al.get(lab), want)
    # ---------------- 录入本的问题提示
    zj = wb[ZJ]
    tips = {zj[f'G{r}'].value: zj[f'O{r}'].value for r in range(R0, R0 + len(ZJ_ROWS))}
    chk('资金台帐提示 没选科目', tips['不知道'], '缺科目')
    chk('资金台帐提示 没选明细', tips['杂费'], '注意：最好选明细科目')
    chk('资金台帐提示 余额为负', tips['房租'], '注意：余额为负：期初没填或漏记收入')
    chk('资金台帐提示 正常的行', tips['还J01'], '')
    chk('资金台帐 凭证字号', (zj[f'U{R0}'].value, zj[f'U{R0 + 19}'].value), ('记-001', '记-T1'))
    xs = wb[XS]
    xt = [xs[f'AJ{r}'].value for r in range(R0, R0 + 20)]
    chk('销售对账提示 重复', sum(1 for t in xt if t and t.startswith('重复')), 4)
    chk('销售对账提示 金额小于数量×单价', sum(1 for t in xt if t and t.startswith('注意：金额小于')), 1)
    chk('销售对账 表头、合计行不算', (xs[f'AF{R0}'].value, xs[f'AF{R0 + 10}'].value, xs[f'AJ{R0 + 10}'].value), (0, 0, ''))
    gz = wb[GZ]
    gt = {(gz[f'D{r}'].value, gz[f'A{r}'].value, i): gz[f'AP{r}'].value for i, r in enumerate(range(G0, G0 + 14))}
    gtl = list(gt.values())
    chk('工资明细提示', gtl, ['', '', '', '', '注意：月固定工资人员没有加班费（原表备注）', '（只登记发放）', '', '实发≠应发小计－扣款小计', '',
                         '注意：计时工资跟试算的不一样（看 AM 列）', '（只登记发放）', '', '', '员工名册里没有这个人（先加到员工名册）'])
    chk('工资明细 私卡＝实发－申报', (gz[f'AA{G0}'].value, gz[f'AM{G0 + 9}'].value), (3000, 3448.28))
    gd = wb[GD]
    chk('固定资产 A06 要提月数/末月差额', (gd[f'Q{R0 + 5}'].value, gd[f'S{R0 + 5}'].value), (3, 0.01))
    chk('固定资产 A05 处置时累计', gd[f'V{R0 + 4}'].value, 8000)
    n_ok = sum(res)
    print(f'\n{n_ok}/{len(res)} ok')
    return n_ok == len(res)


if __name__ == '__main__':
    if '--pair' in sys.argv:       # build the two linked books with the synthetic data (for linkcheck77.py)
        import build77
        build77.main(sys.argv[2], sys.argv[1], fill=fill_entry, fill_report=fill_report)
        sys.exit(0)
    sys.exit(0 if main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv) else 1)
