"""Read 陕西绿意达鑫's 2026-12-08 upload (A115/原版/2026-12-08/) into plain lists. Only for that upload: sheet names, headers and totals
are checked with asserts.
  - A115平台充电订单 2026.4-2026.11月份.xlsx: 7 sheets of platform order exports (4-5月, 6月 … 11月); the 4-5月 sheet is split by 结算时间
    into April and May; her total rows under the orders (only a number in a column with no 订单号) are left out.
  - A115模板设置需求及日常一些数据资料.xls: 公户流水 2025-10～12 and 2026-01～11 (建设银行 …0732), the monthly 电费 she paid
    (2026.4-2026.11支付电费情况) and her monthly 系统订单金额 / 公户实收 summary. The May 电费账单 and the 工资名单 are pictures:
    their figures are typed in here (MAY_BILL, PAYROLL) and checked against the sheets.
usage: python3 -I extract115.py <原版资料夹>   (prints a summary)"""
import datetime as dt
import os
import sys
import warnings

warnings.filterwarnings('ignore')

D = dt.date
ORDERS_FILE = 'A115平台充电订单 2026.4-2026.11月份.xlsx'
DATA_FILE = 'A115模板设置需求及日常一些数据资料.xls'
S_B25, S_B26 = '2025.10-2025.12公户流水', '2026.1-2026.11公户流水'
S_PAY, S_SUM, S_ELEC = '工资和实收资本情况', '2026.4-2026.11平台充电订单和公户实收金额情况汇总', '2026.4-2026.11支付电费情况'
ACCOUNT_NO = '61050164835500000732'
COMPANY = '陕西绿意达鑫新能源有限公司'

# 2026 年 5 月电费账单（照片）：国网陕西省电力有限公司，户号 6110002504333，交流 10kV，大工业用电，普通代购客户
MAY_BILL = dict(month=D(2026, 5, 1), d1=D(2026, 5, 1), d2=D(2026, 5, 31), hh='6110002504333', kwh=308733,
                rj=0, rp=1.89, rf=4.13, rv=93.98, rd=0, gk=308733,
                agent=31559.15, loss=3920.91, te=38005.03, tdk=0, td=0, tz=0,
                s1=771.83, s2=-216.11, s3=-4538.38, s4=0, s5=5402.83, s6=27384.62, s7=1111.44,
                fund=8127.40, pf=-521.73, other=0, btotal=111006.99, vat=0, plain=111006.99, maxd=0, pfv=0.98)
# 工资名单（照片）：公户付的工资，合计 69,913
PAYROLL = ['贺志爱', '段玉军', '武轩梅', '冯博', '王娟']
PAYROLL_TOTAL = 69913.0


def _num(v):
    if v is None or v == '':
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    return float(str(v).replace(',', '').strip())


def _bank(sh, cols, sheet):
    """rows of a 公户流水 sheet: cols = header names in the order the sheet has them"""
    head = [str(sh.cell_value(0, c)).strip() for c in range(sh.ncols)]
    ix = {k: head.index(k) for k in cols}
    out = []
    for r in range(1, sh.nrows):
        v = lambda k: sh.cell_value(r, ix[k])
        t = str(v('交易时间')).strip()
        if not t:
            continue
        out.append(dict(sheet=sheet, r=r + 1, time=t, date=D(int(t[:4]), int(t[4:6]), int(t[6:8])), dr=_num(v('借方发生额（支取）')),
                        cr=_num(v('贷方发生额（收入）')), bal=_num(v('余额')), party=str(v('对方户名')).strip(), memo=str(v('摘要')).strip(),
                        note=str(v('备注')).strip(), acct=str(v('账号' if '账号' in ix else '客户账号')).strip()))
    return out


def extract(folder):
    import openpyxl
    import xlrd
    out = {}
    # ---------------------------------------------------------------- 公户流水
    b = xlrd.open_workbook(os.path.join(folder, DATA_FILE))
    assert b.sheet_names() == ['设置需求', S_B25, S_B26, S_PAY, '支付的电费帐单2026年5月（按此格式设置录入界面）', S_SUM, S_ELEC], b.sheet_names()
    cols = ['交易时间', '借方发生额（支取）', '贷方发生额（收入）', '余额', '对方户名', '摘要', '备注']
    b25 = _bank(b.sheet_by_name(S_B25), cols + ['账号'], '2025.10-2025.12')
    b26 = _bank(b.sheet_by_name(S_B26), cols + ['客户账号'], '2026.1-2026.11')
    assert len(b25) == 12 and len(b26) == 701, (len(b25), len(b26))
    assert all(x['acct'] == ACCOUNT_NO for x in b25 + b26)
    bank = b25 + b26
    assert abs(bank[-1]['bal'] - 180705.68) < 0.005 and abs(sum(x['cr'] - x['dr'] for x in bank) - 180705.68) < 0.005
    assert abs(sum(x['cr'] for x in b26 if x['party'] == '财付通支付科技有限公司') - 745025.76) < 0.005
    grid = [x for x in bank if x['party'] == '国网陕西省电力公司西安供电公司']
    assert len(grid) == 36 and abs(sum(x['dr'] for x in grid) - 1606410.24) < 0.005
    assert abs(sum(x['dr'] for x in bank if x['party'] in PAYROLL) - PAYROLL_TOTAL) < 0.005
    out['bank'] = bank
    # ---------------------------------------------------------------- 每月电费（她的表：充电费用、度数）
    sh = b.sheet_by_name(S_ELEC)
    elec = {}
    for r in range(sh.nrows):
        lab = str(sh.cell_value(r, 4)).strip()
        if lab.endswith('月份'):
            m = int(lab[:-2])
            elec[(2026, m)] = (_num(sh.cell_value(r, 5)), _num(sh.cell_value(r, 6)))
    assert sorted(elec) == [(2026, m) for m in range(4, 12)], sorted(elec)
    assert elec[(2026, 5)] == (MAY_BILL['btotal'], MAY_BILL['kwh'])
    assert abs(sum(v[0] for k, v in elec.items() if k[1] <= 10) - 1606410.24) < 0.005
    out['elec'] = elec
    # ---------------------------------------------------------------- 她的汇总：系统订单金额、公户实收（每个月）
    sh = b.sheet_by_name(S_SUM)
    summ = {}
    for r in range(sh.nrows):
        lab = str(sh.cell_value(r, 5)).strip()
        if lab.endswith('月') and lab[:-1].isdigit():
            summ[(2026, int(lab[:-1]))] = (_num(sh.cell_value(r, 6)), _num(sh.cell_value(r, 7)))
    assert sorted(summ) == [(2026, m) for m in range(4, 12)]
    assert abs(sum(v[1] for v in summ.values()) - 745025.76) < 0.005 and abs(sum(v[0] for v in summ.values()) - 756466.13) < 0.005
    out['summ'] = summ
    # ---------------------------------------------------------------- 平台订单
    wb = openpyxl.load_workbook(os.path.join(folder, ORDERS_FILE), read_only=True, data_only=True)
    names = wb.sheetnames
    assert names == ['平台充电订单4-5月', '6月', '7月', '8月', '9月', '10月', '11月'], names
    orders = {}                                   # (y, m) -> (header, rows)
    dropped = []                                  # her total rows
    for name in names:
        ws = wb[name]
        it = ws.iter_rows(values_only=True)
        head = list(next(it))
        while head and head[-1] in (None, ''):
            head.pop()
        assert head[:3] == ['运营商', '订单号', '充电枪编号'] and '结算时间' in head and '充电账单实收' in head, (name, head[:5])
        ix = {k: i for i, k in enumerate(head)}
        for k, row in enumerate(it, 2):
            row = list(row[:len(head)]) + [None] * (len(head) - len(row))
            if all(v in (None, '') for v in row):
                continue
            if row[ix['订单号']] in (None, ''):
                dropped.append((name, k, [v for v in row if v not in (None, '')]))
                continue
            t = str(row[ix['结算时间']])
            ym = (int(t[:4]), int(t[5:7]))
            orders.setdefault(ym, (head, []))
            assert orders[ym][0] == head, ('一个月份的订单来自表头不一样的两张表', name, ym)
            orders[ym][1].append(row)
    assert sorted(orders) == [(2026, m) for m in range(4, 12)], sorted(orders)
    n = {ym: len(v[1]) for ym, v in orders.items()}
    assert n == {(2026, 4): 5, (2026, 5): 1245, (2026, 6): 2607, (2026, 7): 3471, (2026, 8): 3500, (2026, 9): 3366, (2026, 10): 3519,
                 (2026, 11): 4077}, n
    assert len(dropped) == 17, dropped
    out['orders'] = orders
    out['dropped'] = dropped
    # 每个月：微信充电账单实收、授信订单金额－优惠、订单数（只算完成的）
    stats = {}
    for ym, (head, rows) in orders.items():
        ix = {k: i for i, k in enumerate(head)}
        s = dict(n=0, wx=0.0, sx=0.0, kwh=0.0, ncan=0)
        for row in rows:
            if row[ix['订单状态']] != '完成':
                s['ncan'] += 1
                continue
            s['n'] += 1
            s['kwh'] += _num(row[ix['电量']])
            if row[ix['支付方式']] == '微信支付':
                s['wx'] += _num(row[ix['充电账单实收']])
            elif row[ix['支付方式']] == '授信支付':
                s['sx'] += _num(row[ix['订单金额']]) - _num(row[ix['优惠金额']])
        stats[ym] = {k: round(v, 4) for k, v in s.items()}
    for ym, (sys_amt, _) in summ.items():           # 她的「系统订单金额」＝微信充电账单实收（7 月、11 月她的多了 199.91、8.64）
        diff = round(sys_amt - stats[ym]['wx'], 2)
        assert diff == {(2026, 7): 199.91, (2026, 11): 8.64}.get(ym, 0), (ym, sys_amt, stats[ym]['wx'])
    out['ostats'] = stats
    return out


if __name__ == '__main__':
    d = extract(sys.argv[1])
    print('公户流水', len(d['bank']), '行，最后余额', d['bank'][-1]['bal'])
    for ym, (head, rows) in sorted(d['orders'].items()):
        print(ym, len(rows), '笔订单', d['ostats'][ym], len(head), '栏')
    print('她的合计行（不搬）', len(d['dropped']))
    print('电费', d['elec'])
