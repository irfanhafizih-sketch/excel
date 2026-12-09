"""Read 江西蔚嘉's 2026-12-09 upload (A114/原版/2026-12-09/23个站点信息及4轮经营列表_含银行明细及电费账单.xlsx) into plain lists.
Only for that upload: sheet names, headers, row counts and balances are checked with asserts.
  - 23个站点信息: 23 stations (桩编号, 站点名称, 电表表号, 出表月份, 申请容量, 设备类型, 投资成本 (some are =a+b formulas), 竣工日期 (text
    2024.10.15), 合作方式, 租金, 分成比例, 付款周期, 业务员, 场站地址, 租期, 房东, 已付租金).
  - 25.9 … 26.11: the platform's monthly 经营列表 (one pile a row) — pasted as they are into the order book's month sheets.
  - 工商银行明细 (2025-06-23 … 2026-11-30) and 赣州银行明细 (2026-11-26 … 2026-12-09): every bank row.
  - 电费账单明细: one bill a row (the 合计 row is left out).
usage: python3 -I extract114.py <原版资料夹>   (prints a summary)"""
import datetime as dt
import os
import sys
import warnings

warnings.filterwarnings('ignore')

D = dt.date
SRC_FILE = '23个站点信息及4轮经营列表_含银行明细及电费账单.xlsx'
S_ST, S_ICBC, S_GZ, S_BILL = '23个站点信息', '工商银行明细', '赣州银行明细', '电费账单明细'
MONTHS = ['25.9', '25.10', '25.11', '25.12', '26.1', '26.2', '26.3', '26.4', '26.5', '26.6', '26.7', '26.8', '26.9', '26.10', '26.11']
ST_HEAD = ['序号', '桩编号', '站点名称', '电表表号', '出表月份', '申请容量', '设备类型', '投资成本', '竣工日期', '合作方式', '租金', '分成比例',
           '付款周期', '业务员', '场站地址', '租期', '房东', '已付租金']
OB_HEAD = ['充电桩名称', '充电桩编号', '站点名称', '订单数量', '充电次数', '充电时长', '用电量', '总费用', '充电费用', '服务费', '运行状态']
BILL_HEAD = ['站点', '账期开始', '账期结束', '用电户号', '本期电量（千瓦时）', '工商业电费（元）', '功率因数调整电费（元）', '本期电费（元）', '原始账单',
             '电费单价（元/千瓦时）', '备注']
ICBC_HEAD = ['交易时间', '转入金额', '转出金额', '余额', '对方单位', '对方账号', '用途', '核对备注']
GZ_HEAD = ['交易日期', '交易时间', '收入金额', '支出金额', '账户余额', '对方账户全称', '对方账号', '摘要', '附言']
COMPANY = '江西蔚嘉数字科技有限公司'
ICBC_NO = '1510020109000295517'          # 工商银行账号（赣州银行流水 11-26 跨行转入的对方账号）
GZ_NO = '9500004821200208270'


def _num(v):
    if v is None or v == '' or v == '/':
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).replace(',', '').replace('元', '').strip()
    try:
        return float(t)
    except ValueError:
        return None


def _date_txt(v):
    """2024.10.15 / 2026.9.29 / datetime → date (None when blank)"""
    if v is None or v == '':
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    y, m, d = (int(x) for x in str(v).strip().split('.'))
    return D(y, m, d)


def _rate(v):
    """0.35 / '30%%' / '/' → 0.35 / 0.3 / None"""
    if v is None or v == '/' or v == '':
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).replace('%', '').strip()
    return float(t) / 100


def extract(folder):
    import openpyxl
    path = os.path.join(folder, SRC_FILE)
    wf = openpyxl.load_workbook(path, data_only=False)
    wv = openpyxl.load_workbook(path, data_only=True)
    assert wf.sheetnames == [S_ST] + MONTHS + [S_ICBC, S_GZ, S_BILL], wf.sheetnames
    out = {}
    # ---------------------------------------------------------------- 站点信息
    sf, sv = wf[S_ST], wv[S_ST]
    assert [sf.cell(2, c).value for c in range(1, 19)] == ST_HEAD
    st = []
    for r in range(3, 26):
        f = lambda c: sf.cell(r, c).value
        v = lambda c: sv.cell(r, c).value
        assert v(1) == r - 2
        inv_f = f(8)
        st.append(dict(
            no=v(1), pile=(str(v(2)).strip().replace('\n', '、') if v(2) else None), name=v(3).strip(),
            meter=(str(v(4)).strip() if v(4) else None), mon=(v(5).date() if isinstance(v(5), dt.datetime) else None),
            cap=(v(6) if v(6) not in (0, None) else None), dev=v(7), inv=_num(v(8)), inv_f=inv_f, done=_date_txt(v(9)),
            mode=(v(10) if v(10) in ('租金', '分成') else None), rent=_num(v(11)), rate=_rate(v(12)),
            cycle=(v(13) if v(13) not in ('/', None) else None), sales=(v(14) if v(14) not in ('/', None) else None),
            addr=v(15), term=v(16), owner=(v(17).strip() if v(17) else None), paid=_num(v(18))))
    assert len(st) == 23 and st[5]['name'] == '兴国江茂温泉酒店站' and st[22]['name'] == '会昌县气象局站'
    assert abs(sum(x["inv"] or 0 for x in st) - 462995) < 0.5, sum(x["inv"] or 0 for x in st)
    assert abs(sum(x['paid'] or 0 for x in st) - 24800) < 0.005
    out['stations'] = st
    # ---------------------------------------------------------------- 每月经营列表（原样）
    lists = {}
    for m in MONTHS:
        ws = wv[m]
        assert [ws.cell(1, c).value for c in range(1, 12)] == OB_HEAD, m
        rows = [[ws.cell(r, c).value for c in range(1, 12)] for r in range(1, ws.max_row + 1)]
        assert all(row[2] for row in rows[1:]), m
        y, mm = (int(x) for x in m.split('.'))
        lists[(2000 + y, mm)] = rows
    assert len(lists) == 15
    tot = sum(sum(r[7] or 0 for r in rows[1:]) for rows in lists.values())
    assert abs(tot - 185443.05) < 0.005, tot
    out['lists'] = lists
    # ---------------------------------------------------------------- 工商银行
    ws = wv[S_ICBC]
    assert [ws.cell(1, c).value for c in range(1, 9)] == ICBC_HEAD
    icbc = []
    bal = 0.0
    for r in range(2, ws.max_row + 1):
        v = lambda c: ws.cell(r, c).value
        if v(1) is None:
            continue
        inc, outv = _num(v(2)) or 0.0, _num(v(3)) or 0.0
        bal = round(bal + inc - outv, 2)
        assert abs(bal - v(4)) < 0.005, (r, bal, v(4))
        icbc.append(dict(r=r, time=v(1), date=v(1).date(), inc=inc, out=outv, bal=v(4), party=(v(5) or '').strip(), acno=str(v(6) or '').strip(),
                         memo=(v(7) or '').strip(), note=(v(8) or '').strip()))
    assert len(icbc) == 154 and abs(bal - 49794.34) < 0.005
    out['icbc'] = icbc
    # ---------------------------------------------------------------- 赣州银行
    ws = wv[S_GZ]
    assert ws['B2'].value == COMPANY and ws['F2'].value == GZ_NO
    assert [ws.cell(6, c).value for c in range(1, 10)] == GZ_HEAD
    gz = []
    bal = 0.0
    for r in range(7, ws.max_row + 1):
        v = lambda c: ws.cell(r, c).value
        if v(1) is None:
            continue
        inc, outv = _num(v(3)) or 0.0, _num(v(4)) or 0.0
        bal = round(bal + inc - outv, 2)
        assert abs(bal - v(5)) < 0.005, (r, bal, v(5))
        t = v(2)
        gz.append(dict(r=r, time=dt.datetime.combine(v(1).date(), t), date=v(1).date(), inc=inc, out=outv, bal=v(5),
                       party=(v(6) or '').strip(), acno=str(v(7) or '').strip(), abstract=(v(8) or '').strip(), memo=(v(9) or '').strip()))
    assert len(gz) == 18 and abs(bal - 66728.82) < 0.005
    assert gz[0]['acno'] == ICBC_NO and gz[0]['inc'] == 100000
    out['gz'] = gz
    # ---------------------------------------------------------------- 电费账单
    ws = wv[S_BILL]
    assert [ws.cell(1, c).value for c in range(1, 12)] == BILL_HEAD
    bills = []
    for r in range(2, ws.max_row + 1):
        v = lambda c: ws.cell(r, c).value
        if v(1) in (None, '合计'):
            continue
        bills.append(dict(r=r, st=v(1).strip(), d1=(v(2).date() if v(2) else None), d2=(v(3).date() if v(3) else None),
                          hh=(str(v(4)).strip() if v(4) else None), kwh=_num(v(5)), fee=_num(v(6)), pf=_num(v(7)), amt=_num(v(8)),
                          src=v(9), note=v(11)))
    assert len(bills) == 35
    assert abs(sum(b['amt'] for b in bills) - 114022.181) < 0.0005
    out['bills'] = bills
    return out


if __name__ == '__main__':
    d = extract(sys.argv[1])
    print('stations', len(d['stations']))
    for s in d['stations']:
        print('  ', s['no'], s['name'], s['mode'], s['rent'], s['rate'], s['owner'], s['done'], s['inv'], s['paid'])
    print('lists', {k: len(v) - 1 for k, v in d['lists'].items()})
    print('icbc', len(d['icbc']), 'gz', len(d['gz']), 'bills', len(d['bills']))
