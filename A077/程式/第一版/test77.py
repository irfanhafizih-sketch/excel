"""Synthetic-data test: fill a merged copy with hand-made transactions, recalc in LibreOffice,
compare the reports with numbers worked out by hand."""
import datetime as dt
import json
import os
import subprocess
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from entry77 import build_entry
from report77 import build_report, ROWS
from layout77 import *

D = dt.date


def row_of(ws, col, value, r0, r1):
    for r in range(r0, r1 + 1):
        if ws[f'{col}{r}'].value == value:
            return r
    raise KeyError(value)


def fill(wb):
    jc = wb[JC]
    jc['C5'] = 100000; jc['C6'] = 50000; jc['C8'] = 2000          # 台州行 / 农行 / 现金8424卡
    rx = row_of(jc, 'S', '新晨', PTY0, PTY1); jc[f'V{rx}'] = '义乌新晨服饰有限公司'; jc[f'Y{rx}'] = 0.07
    rl = row_of(jc, 'S', '罗老板', PTY0, PTY1); jc[f'V{rl}'] = '罗氏辅料商行'
    jc[f"V{row_of(jc, 'S', '旭鹏（原双龙）', PTY0, PTY1)}"] = '浙江旭鹏纺织有限公司'
    jc[f"Z{row_of(jc, 'S', '刘总', PTY0, PTY1)}"] = 5000
    jc[f"AA{row_of(jc, 'S', '国光', PTY0, PTY1)}"] = 3000
    jc['A33'] = 2026; jc['B33'] = 10; jc['C33'] = 80000; jc['D33'] = 95000
    zj = wb[ZJ]
    rows = [  # date, acct, gl, party, det, memo, inc, out, peer
        (D(2026, 9, 3), '台州行', '应收账款', '新晨', '客户货款', '新晨货款', 20000, None, None),
        (D(2026, 9, 5), '台州行', '应付账款', '旭鹏（原双龙）', '供应商货款', '旭鹏货款', None, 15000, None),
        (D(2026, 9, 10), '农行', '应付工资', None, '员工工资', '9月工资', None, 30000, None),
        (D(2026, 9, 12), '现金8424卡', '管理费用', None, '办公用品', '打印纸', None, 500, None),
        (D(2026, 9, 15), '贺斌代付', '交通费用', None, '快递费用/外叫车', '快递', None, 200, None),
        (D(2026, 9, 20), '台州行', '内部转账', None, '账户互转', '取现', None, 1000, '现金8424卡'),
        (D(2026, 9, 25), '台州行', '内部转账', None, '账户互转', '报销贺斌', None, 200, '贺斌代付'),
        (D(2026, 10, 2), '台州行', '应收账款', '罗老板', '客户货款', '罗老板货款', 10800, None, None),
        (D(2026, 10, 5), '农行', '水电费用', None, '水电费', '9月电费', None, 4000, None),
        (D(2026, 10, 6), '农行', '应付房租', None, '厂房房租', '10月房租', None, 6000, None),
        (D(2026, 10, 8), '台州行', '财务费用', None, '银行各类收费/利息', '手续费', None, 50, None),
        (D(2026, 10, 9), '台州行', '财务费用', None, '银行各类收费/利息', '利息', 20, None, None),
        (D(2026, 10, 10), '台州行', '应交税金', None, '增值税等附加', '9月增值税', None, 1200, None),
        (D(2026, 10, 12), '台州行', '营业外收入', None, '外卖废料', '卖废料', 800, None, None),
        (D(2026, 10, 15), '农行', '固定资产', None, '买新设备', '织机', None, 25000, None),
        (D(2026, 10, 16), '台州行', '借款', None, '借款/还款', '借款', 50000, None, None),
        (D(2026, 10, 18), '台州行', '管理费用', None, None, '杂费', None, 300, None),
        (D(2026, 10, 20), '农行', '应付账款', '国光', '供应商货款', '国光货款', None, 2000, None),
        (D(2026, 10, 21), '现金8424卡', '生产成本', None, '辅助材料', '纸箱', None, 150, None),
        (D(2026, 10, 22), '台州行', '应收账款', '刘总', '客户货款', '刘总货款', 3000, None, None),
    ]
    for i, (d, acct, gl, party, det, memo, inc, out, peer) in enumerate(rows):
        r = R0 + i
        for c, v in zip('ACDEFGHIJ', (d, acct, gl, party, det, memo, inc, out, peer)):
            if v is not None:
                zj[f'{c}{r}'] = v
    xs = wb[XS]
    sales = [  # cust, dn, qty, price, taxed, amt, date, kind
        ('新晨', 'S260905001', 1000, 10, '是', None, None, None),
        ('新晨', 'S260920002', None, None, None, 5000, None, None),
        ('刘总', 'S261003001', 2000, 1.5, '否', 3000, None, None),
        ('罗老板', 'X123', None, None, '是', 10000, D(2026, 10, 8), None),
        ('罗老板', None, None, None, '是', 500, D(2026, 10, 10), '退货'),
        ('开喜', None, None, None, None, 2000, D(2026, 10, 12), None),
        ('未知客户', None, None, None, None, 100, D(2026, 10, 13), None),
    ]
    for i, (cust, dn, qty, price, taxed, amt, d, kind) in enumerate(sales):
        r = R0 + i
        for c, v in zip('ABIJKLMN', (cust, dn, qty, price, taxed, amt, d, kind)):
            if v is not None:
                xs[f'{c}{r}'] = v
    cg = wb[CG]
    buys = [(D(2026, 9, 1), '旭鹏（原双龙）', None, None, None, 18000, '是'),
            (D(2026, 9, 28), '旭鹏（原双龙）', '退货', None, None, 1000, None),
            (D(2026, 10, 3), '国光', None, 100, 25, None, None),
            (D(2026, 10, 10), '开喜', None, None, None, 3000, None)]
    for i, (d, sup, kind, qty, price, amt, inv) in enumerate(buys):
        r = R0 + i
        for c, v in zip('ABCFGHI', (d, sup, kind, qty, price, amt, inv)):
            if v is not None:
                cg[f'{c}{r}'] = v
    cb = wb[CB]
    for i, (d, cat, amt) in enumerate([(D(2026, 9, 1), '原材料', 17000), (D(2026, 9, 1), '外发加工', 5000),
                                       (D(2026, 10, 1), '原材料', 12000), (D(2026, 10, 1), '辅助材料', 800)]):
        cb[f'A{R0 + i}'] = d; cb[f'B{R0 + i}'] = cat; cb[f'D{R0 + i}'] = amt
    # invoices: columns follow INV_HEADERS (D 数电号码, F 销方名称, H 购买方名称, I 开票日期, J 金额, K 税额, L 价税合计, O 状态)
    fx = wb[FX]
    for i, (no, d, buyer, net, tax, gross, st) in enumerate([
            ('26332000000012345678', '2026-09-06 10:00:00', '义乌新晨服饰有限公司', 9433.96, 566.04, 10000, '正常'),
            ('26332000000012345679', '2026-10-09 09:00:00', '罗氏辅料商行', '9,433.96', '566.04', '10,000.00', '正常'),
            ('26332000000012345680', '2026-10-11 09:00:00', '未登记公司', 100, 6, 106, '正常'),
            ('26332000000012345681', '2026-10-12 09:00:00', '义乌新晨服饰有限公司', 1000, 60, 1060, '已作废')]):
        r = R0 + i
        for c, v in zip('ADHIJKLO', (i + 1, no, buyer, d, net, tax, gross, st)):
            fx[f'{c}{r}'] = v
    jx = wb[JX]
    for i, (no, d, seller, net, tax, gross) in enumerate([
            ('26332000000099990001', '2026-09-02 08:00:00', '浙江旭鹏纺织有限公司', 15929.20, 2070.80, 18000),
            ('26332000000099990002', '2026-10-04 08:00:00', '国光', 2212.39, 287.61, 2500)]):
        r = R0 + i
        for c, v in zip('ADFIJKLO', (i + 1, no, seller, d, net, tax, gross, '正常')):
            jx[f'{c}{r}'] = v


def run(path, recalc, criteria):
    wb = build_entry()
    fill(wb)
    build_report(wb, ext=False)
    for sheet, ref, v in criteria:
        wb[sheet][ref] = v
    wb.save(path)
    res = subprocess.run([sys.executable, recalc, path, '1500'], capture_output=True, text=True)
    info = json.loads(res.stdout)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary'))
    return load_workbook(path, data_only=True)


FAIL = []


def eq(label, got, want, tol=0.005):
    ok = (abs((got or 0) - want) <= tol) if isinstance(want, (int, float)) and not isinstance(want, bool) else got == want
    if not ok:
        FAIL.append(label)
    print(('  ok  ' if ok else '  FAIL'), label, 'got', repr(got), 'want', repr(want))


def lr_row(ws, c_label, b_label=None):
    for r in range(5, 100):
        if ws[f'C{r}'].value == c_label and (b_label is None or ws[f'B{r}'].value == b_label):
            return r
    raise KeyError(c_label)


def find(ws, col, value, r0, r1):
    for r in range(r0, r1 + 1):
        if ws[f'{col}{r}'].value == value:
            return r
    raise KeyError(value)


def check_main(w):
    lr = w['利润表']
    S, O = 'L', 'M'     # September, October columns
    print('利润表')
    eq('含税 Sep', lr[f'{S}6'].value, 15000)
    eq('税点 Sep', lr[f'{S}7'].value, 1050)
    eq('收入合计 Sep', lr[f'{S}{ROWS["lr_inc"]}'].value, 16050)
    eq('成本合计 Sep', lr[f'{S}{ROWS["lr_cost"]}'].value, 52000)
    eq('费用合计 Sep', lr[f'{S}{ROWS["lr_exp"]}'].value, 700)
    eq('净利润 Sep', lr[f'{S}{ROWS["lr_net"]}'].value, -36650)
    eq('不含税 Oct', lr[f'{O}5'].value, 5100)
    eq('含税 Oct', lr[f'{O}6'].value, 9500)
    eq('税点 Oct', lr[f'{O}7'].value, 760)
    eq('外卖废料 Oct', lr[f'{O}{lr_row(lr, "外卖废料")}'].value, 800)
    eq('收入合计 Oct', lr[f'{O}{ROWS["lr_inc"]}'].value, 16160)
    eq('水电费 Oct (制造费用)', lr[f'{O}{lr_row(lr, "水电费")}'].value, 4000)
    eq('库存变动 Oct', lr[f'{O}{lr_row(lr, "年度盘点：期初－期末")}'].value, -15000)
    eq('成本合计 Oct', lr[f'{O}{ROWS["lr_cost"]}'].value, 7800)
    eq('毛利 Oct', lr[f'{O}{ROWS["lr_gross"]}'].value, 8360)
    eq('银行收费 Oct', lr[f'{O}{lr_row(lr, "银行各类收费/利息")}'].value, 30)
    eq('没选明细 Oct', lr[f'{O}{lr_row(lr, "没选明细的费用、税费")}'].value, 300)
    eq('费用合计 Oct', lr[f'{O}{ROWS["lr_exp"]}'].value, 1530)
    eq('本月利润 Oct', lr[f'{O}{ROWS["lr_profit"]}'].value, 6830)
    eq('净利润 Oct', lr[f'{O}{ROWS["lr_net"]}'].value, -18170)
    eq('净利润 全年', lr[f'P{ROWS["lr_net"]}'].value, -36650 - 18170)
    eq('占收入% 收入合计', lr[f'Q{ROWS["lr_inc"]}'].value, 1)
    eq('占收入% 不含税', lr['Q5'].value, 5100 / 32210)
    memo = {lr[f'B{r}'].value: lr[f'{O}{r}'].value for r in range(ROWS['lr_net'] + 3, ROWS['lr_net'] + 11)}
    eq('只记录 应收账款 Oct', memo.get('应收账款'), 13800)
    eq('只记录 应付账款 Oct', memo.get('应付账款'), -2000)
    eq('只记录 借款 Oct', memo.get('借款'), 50000)
    eq('核对 直接付成本 Oct', lr[f'{O}{lr_row(lr, "直接付的生产成本（应已含在成本明细）")}'].value, 150)
    eq('核对 采购 Sep', lr[f'{S}{lr_row(lr, "本月采购（应付，含退货调整）")}'].value, 17000)
    print('费用汇总')
    fy = w['费用汇总']
    eq('制造费用小计', fy[f'P{ROWS["fy_mfg"]}'].value, 40000)
    eq('费用税费小计', fy[f'P{ROWS["fy_exp"]}'].value, 2230)
    eq('合计', fy[f'P{ROWS["fy_total"]}'].value, 42230)
    eq('按总帐 核对差额', fy[f'P{ROWS["fy_check"]}'].value, 0)
    eq('员工工资 Sep', fy[f'{S}{find(fy, "C", "员工工资", 5, 60)}'].value, 30000)
    print('应收账款')
    ys = w['应收账款']
    r = find(ys, 'B', '新晨', 6, 405)
    eq('新晨 本年销售', ys[f'F{r}'].value, 15000); eq('新晨 税点', ys[f'H{r}'].value, 1050)
    eq('新晨 收款', ys[f'I{r}'].value, 20000); eq('新晨 期末', ys[f'J{r}'].value, -3950); eq('新晨 状态', ys[f'M{r}'].value, '多收／预收')
    r = find(ys, 'B', '刘总', 6, 405)
    eq('刘总 期末', ys[f'J{r}'].value, 5000); eq('刘总 本月销售', ys[f'K{r}'].value, 3000); eq('刘总 本月收款', ys[f'L{r}'].value, 3000)
    r = find(ys, 'B', '罗老板', 6, 405)
    eq('罗老板 退货', ys[f'G{r}'].value, -500); eq('罗老板 期末', ys[f'J{r}'].value, -540); eq('罗老板 税点', ys[f'D{r}'].value, 0.08)
    r = find(ys, 'B', '开喜', 6, 405)
    eq('开喜 期末(客户+供应商)', ys[f'J{r}'].value, 2000)
    eq('应收 合计', ys['J5'].value, 2510)
    print('应付账款')
    yf = w['应付账款']
    r = find(yf, 'B', '旭鹏（原双龙）', 6, 105)
    eq('旭鹏 本年采购', yf[f'E{r}'].value, 18000); eq('旭鹏 退货', yf[f'F{r}'].value, -1000); eq('旭鹏 期末', yf[f'H{r}'].value, 2000)
    r = find(yf, 'B', '国光', 6, 105)
    eq('国光 期末', yf[f'H{r}'].value, 3500); eq('国光 本月采购', yf[f'I{r}'].value, 2500)
    eq('应付 合计', yf['H5'].value, 8500)
    print('发票管理')
    fp = w['发票管理']
    eq('销项张数 Sep', fp['B13'].value, 1); eq('销项价税 Oct', fp['E14'].value, 10106); eq('销项张数 Oct', fp['B14'].value, 2)
    eq('进项金额 Sep', fp['G13'].value, 15929.20); eq('需开票 Sep', fp['J13'].value, 15000); eq('要开票采购 Sep', fp['K13'].value, 18000)
    eq('对不上 销项', fp['C21'].value, 1); eq('对不上 销项价税', fp['D21'].value, 106); eq('对不上 进项', fp['C22'].value, 0)
    r = find(fp, 'B', '新晨', 131, 530)
    eq('新晨 未开票', fp[f'G{r}'].value, 5000)
    eq('客户未开票合计', fp[f'G{ROWS["fp_cust_total"]}'].value, 4500)
    eq('供应商未收票合计', fp[f'F{ROWS["fp_sup_total"]}'].value, -2500)
    print('资金月报 (Oct)')
    zy = w['资金月报']
    eq('台州行 月初', zy['C5'].value, 103800); eq('台州行 收入', zy['D5'].value, 64620); eq('台州行 月末', zy['F5'].value, 166870)
    eq('农行 月末', zy['F6'].value, -17000); eq('现金 月初', zy['C8'].value, 2500)
    eq('合计 月末', zy['F29'].value, 152220); eq('个人代付 月末', zy['F31'].value, 0)
    print('首页')
    h = w['首页']
    eq('台州行 余额', h['B7'].value, 166870); eq('合计不含代付', h['B31'].value, 152220)
    metrics = {h[f'D{r}'].value: h[f'E{r}'].value for r in range(7, 19)}
    eq('本月收入', metrics['本月收入'], 16160); eq('本月成本', metrics['本月成本'], 7800); eq('本月净利润', metrics['本月净利润'], -18170)
    eq('应收合计', metrics['应收账款余额合计'], 2510); eq('应付合计', metrics['应付账款余额合计'], 8500)
    eq('客户还没开的发票', metrics['客户还没开的发票'], 4500); eq('本月开出发票', metrics['本月开出发票（价税合计）'], 10106)
    alerts = {h[f'A{r}'].value: (h[f'B{r}'].value, h[f'C{r}'].value) for r in range(34, 42)}
    eq('提示 资金台帐', alerts['资金台帐：问题提示'][0], 2); eq('提示 没选明细', alerts['资金台帐：没选明细科目的'][0], 1)
    eq('提示 销售对账', alerts['销售对账：问题提示'][0], 1); eq('提示 采购', alerts['采购入账：问题提示'][0], 0)
    eq('提示 成本明细没录', alerts['本月成本明细还没录'][0], 0); eq('提示 销项对不上', alerts['销项发票：对方对不上客户'][0], 1)
    print('录入本自动列')
    xs = w[XS]
    eq('送货单号算日期', xs['Q4'].value, dt.datetime(2026, 9, 5)); eq('数量×单价', xs['S4'].value, 10000)
    eq('开票取单位设定', xs['T5'].value, '是'); eq('税点取单位设定', xs['V5'].value, 350)
    eq('退货负数', xs['S8'].value, -500); eq('客户不在基础资料', xs['W10'].value, '客户不在基础资料')
    eq('采购 数量×单价', w[CG]['K6'].value, 2500)
    zjw = w[ZJ]
    eq('农行 余额为负提示', zjw['N18'].value, '余额为负：期初没填或漏记收入'); eq('个人代付余额', zjw['M8'].value, -200)
    eq('代付行不提示', zjw['N8'].value, None); eq('属性 制造费用', zjw['O6'].value, '制造费用'); eq('没选明细属性', zjw['O20'].value, '费用')
    fxw = w[FX]
    eq('销项 文字金额', fxw['AF5'].value, 10000); eq('销项 日期', fxw['AB5'].value, dt.datetime(2026, 10, 9)); eq('作废不计', fxw['AH7'].value, '否')
    eq('销项 对方简称', fxw['AI4'].value, '新晨'); eq('进项 按简称对上', w[JX]['AI5'].value, '国光')


def check_query(w, label, want_count, want_inc, want_out):
    cx = w['收支查询']
    print('收支查询', label)
    eq('笔数', cx['B6'].value, want_count); eq('收入合计', cx['E6'].value, want_inc); eq('支出合计', cx['G6'].value, want_out)
    return cx


if __name__ == '__main__':
    recalc, outdir = sys.argv[1], sys.argv[2]
    w = run(os.path.join(outdir, '_test1.xlsx'), recalc,
            [('往来对账单', 'B3', '罗老板'), ('收支查询', 'B3', '农行')])
    check_main(w)
    dz = w['往来对账单']
    print('往来对账单 罗老板')
    eq('本期销售', dz['C8'].value, 9500); eq('税点', dz['C9'].value, 760); eq('收款', dz['C10'].value, 10800); eq('期末', dz['C11'].value, -540)
    eq('明细第1笔金额', dz['G15'].value, 10000); eq('空白文字不显示0', dz['C15'].value or '', ''); eq('空白单价不显示0', dz['F15'].value or '', ''); eq('明细第2笔金额', dz['G16'].value, -500); eq('第3笔空', dz['G17'].value or '', ''); eq('笔数提示', dz['D13'].value, '共 2 笔')
    cx = check_query(w, '账户＝农行', 5, 0, 67000)
    eq('第1笔摘要', cx['G9'].value, '9月工资'); eq('第5笔摘要', cx['G13'].value, '国光货款')
    w = run(os.path.join(outdir, '_test2.xlsx'), recalc,
            [('往来对账单', 'B3', '开喜'), ('收支查询', 'E4', '货款'), ('收支查询', 'H3', D(2026, 9, 1)), ('收支查询', 'H4', D(2026, 10, 31))])
    dz = w['往来对账单']
    print('往来对账单 开喜（客户+供应商）')
    eq('本期销售', dz['C8'].value, 2000); eq('本期采购', dz['E8'].value, 3000); eq('应付期末', dz['E11'].value, 3000)
    check_query(w, '摘要含「货款」', 5, 33800, 17000)
    print('\nFAILED:', FAIL if FAIL else 'none')
