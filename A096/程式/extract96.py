"""Read 宁夏鸿途's workbook (A096/原版/2026-12-02/宁夏鸿途_利润表资金台帐等资料(1).xlsx) into plain lists. Only for that upload: the sheet
names, header cells and totals are checked with asserts.
usage: python3 -I extract96.py <宁夏鸿途_利润表资金台帐等资料(1).xlsx>   (prints a summary)"""
import datetime as dt
import re
import sys
import warnings

warnings.filterwarnings('ignore')
from openpyxl import load_workbook

D = dt.date
S_REQ, S_SALE, S_FA, S_PL, S_INV, S_DEP, S_CASH, S_BANK, S_BUY, S_SELL = (
    '设置需求和一些杂项内容', '充电汇总表（提取到财务模板格式）', '固定资产折旧摊销表', '宁夏鸿途-利润表', '投入款明细', '应收款（押金）',
    '备用金登记表（现金帐户）', '公户收支明细表（公户帐户）', '鸿途_采购合同', '鸿途_销售合同')
PL_MONTHS = {3: (2025, 10), 4: (2025, 11), 5: (2025, 12), 7: (2026, 1), 8: (2026, 2), 9: (2026, 3), 10: (2026, 4), 11: (2026, 5), 12: (2026, 6),
             13: (2026, 7), 14: (2026, 8), 15: (2026, 9)}


def _num(v):
    if v is None or v == '':
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    return float(str(v).replace(',', ''))


def _date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    m = re.fullmatch(r'(\d{2,4})[.\-/](\d{1,2})[.\-/](\d{1,2})', s)
    assert m, ('date', v)
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    return D(y + 2000 if y < 100 else y, mo, d)


def extract(path):
    wb = load_workbook(path)
    wv = load_workbook(path, data_only=True)
    out = {}
    # ---------------------------------------------------------------- 公户
    ws = wb[S_BANK]
    assert [ws.cell(2, c).value for c in range(1, 8)] == ['序号', '日期', '摘要', '收入', '支出', '凭证数', '备注']
    bank = []
    for r in range(3, ws.max_row + 1):
        d, memo, inc, outv = ws.cell(r, 2).value, ws.cell(r, 3).value, ws.cell(r, 4).value, ws.cell(r, 5).value
        if d is None and memo is None:
            continue
        bank.append(dict(src='公户', r=r, date=_date(d), memo=str(memo).strip(), inc=_num(inc), out=_num(outv),
                         note=(ws.cell(r, 7).value or '')))
    assert len(bank) == 425 and bank[0]['date'] == D(2025, 9, 30) and bank[-1]['date'] == D(2026, 11, 22), (len(bank), bank[-1])
    # 她右边的「总收入 7,408,912.93、总支出 7,078,707.17、余额 330,205.76」是记到 2026-10-31（第 337 行）的数；记到最后（11-22）是 359,772.28
    upto = [x for x in bank if x['r'] <= 337]
    assert abs(sum(x['inc'] for x in upto) - wv[S_BANK]['J9'].value) < 0.005 and abs(sum(x['out'] for x in upto) - wv[S_BANK]['J10'].value) < 0.005
    assert abs(sum(x['inc'] - x['out'] for x in upto) - 330205.76) < 0.005
    assert abs(sum(x['inc'] - x['out'] for x in bank) - 359772.28) < 0.005
    out['bank'] = bank
    # ---------------------------------------------------------------- 备用金
    ws = wb[S_CASH]
    assert [ws.cell(2, c).value for c in range(1, 8)] == ['日期', '支付事由', '收到金额', '支出金额', '余额', '备注', '有无发票']
    cash = []
    for r in range(3, ws.max_row + 1):
        d = ws.cell(r, 1).value
        if d is None:
            continue
        cash.append(dict(src='备用金', r=r, date=_date(d), memo=str(ws.cell(r, 2).value).strip(), inc=_num(ws.cell(r, 3).value),
                         out=_num(ws.cell(r, 4).value), note=(ws.cell(r, 6).value or ''), inv=(ws.cell(r, 7).value or ''),
                         hint=(ws.cell(r, 8).value or '')))
    assert len(cash) == 59, len(cash)
    assert abs(sum(x['inc'] - x['out'] for x in cash) - 1696.58) < 0.005
    out['cash'] = cash
    # ---------------------------------------------------------------- 她的利润表（每格的值和公式）
    ws, wsv = wb[S_PL], wv[S_PL]
    assert ws['B7'].value == '工资+社保' and ws['B26'].value == '装饰工程费（室内）'
    pl = {}
    for r in range(7, 27):
        lab = ws.cell(r, 2).value
        for c, ym in PL_MONTHS.items():
            v = wsv.cell(r, c).value
            if v not in (None, 0):
                pl[(lab, ym)] = round(float(v), 2)
    out['pl'] = pl
    # ---------------------------------------------------------------- 固定资产折旧摊销表
    ws = wb[S_FA]
    assert ws['C3'].value == '资产名称' and ws['K3'].value == '本期折旧'
    fa = []
    for r in range(4, 21):
        code = ws.cell(r, 2).value
        if not code:
            continue
        fa.append(dict(r=r, kind=ws.cell(r, 1).value, no=code, name=ws.cell(r, 3).value, buy=_date(ws.cell(r, 5).value),
                       book=_date(ws.cell(r, 6).value), cost=_num(ws.cell(r, 7).value), qty=_num(ws.cell(r, 8).value),
                       salv=_num(ws.cell(r, 9).value), months=int(ws.cell(r, 10).value), dep=_num(ws.cell(r, 11).value),
                       ytd=_num(ws.cell(r, 12).value), accum=_num(ws.cell(r, 13).value), net=_num(ws.cell(r, 14).value)))
    assert len(fa) == 14 and abs(sum(x['cost'] for x in fa) - 670285.33) < 0.005
    out['fa'] = fa
    assert '1613' in str(ws['A25'].value)
    # ---------------------------------------------------------------- 充电汇总表
    ws = wb[S_SALE]
    assert [ws.cell(1, c).value for c in range(1, 12)] == ['车队', '对账期间', '充电量（度）', '订单总额（元）', '充电电费（元）', '充电服务费（元）',
                                                           '平台预存（元）', '公户收款金额（元）', '本期平台余额', '上期平台余额（元）', '备注']
    sales = []
    for r in range(2, 10):
        v = [ws.cell(r, c).value for c in range(1, 12)]
        if v[2] is None:
            sales.append(dict(r=r, party=v[0], period=v[1], empty=True))
            continue
        kwh, order, fe, fs = _num(v[2]), _num(v[3]), _num(v[4]), _num(v[5])
        disc = round(fe + fs - order, 2)
        shifted = v[10] == 0 and abs(_num(v[6]) - disc) < 0.005          # 第 3～6、8 行：G＝优惠，后面往右错一格
        if shifted:
            pre, recv, bnow, bprev = _num(v[7]), _num(v[8]), _num(v[9]), _num(v[10])
        else:
            pre, recv, bnow, bprev = _num(v[6]), _num(v[7]), _num(v[8]), (None if v[9] is None else _num(v[9]))
        assert abs((bprev or 0) + pre - order - bnow) < 0.005, (r, v)
        sales.append(dict(r=r, party=v[0], period=v[1], kwh=kwh, order=order, fe=fe, fs=fs, disc=disc, pre=pre, recv=recv, bnow=bnow,
                          bprev=bprev, shifted=shifted, empty=False))
    assert sum(1 for x in sales if not x['empty'] and x['shifted']) == 5
    out['sales'] = sales
    # ---------------------------------------------------------------- 投入款、押金
    ws, wsv = wb[S_INV], wv[S_INV]
    assert ws['B2'].value.startswith('安徽锦润') and ws['G2'].value.startswith('河北贺波')
    inv = []
    for r in range(4, 23):
        for cd, cn, ca, cm in (('B', 'C', 'D', 'E'), ('G', 'H', 'I', 'J')):
            d, a = ws[f'{cd}{r}'].value, ws[f'{ca}{r}'].value
            if d is None or a is None:
                continue
            inv.append(dict(r=r, date=_date(d), who=ws[f'{cn}{r}'].value, amt=_num(a), note=ws[f'{cm}{r}'].value or ''))
    assert abs(sum(x['amt'] for x in inv) - wsv['O3'].value) < 0.005 and abs(wsv['O3'].value - 6185338.78) < 0.005
    out['inv'] = inv
    ws, wsv = wb[S_DEP], wv[S_DEP]
    dep = []
    for r in range(5, 13):
        if ws[f'C{r}'].value:
            dep.append(dict(r=r, who=ws[f'C{r}'].value, paid_d=ws[f'E{r}'].value, paid=_num(ws[f'F{r}'].value), back_d=ws[f'G{r}'].value,
                            back=_num(ws[f'H{r}'].value), note=ws[f'I{r}'].value or ''))
    assert abs(wsv['D13'].value - 200460) < 0.005
    out['dep'] = dep
    # ---------------------------------------------------------------- 合同
    con = []
    for sh, typ, last in ((S_BUY, '采购', 'V'), (S_SELL, '销售', 'T')):
        ws = wb[sh]
        assert ws['C10'].value == '合同编码' and ws['H10'].value == '对方单位'
        hdr = {ws.cell(10, c).value: c for c in range(2, ws.max_column + 1) if ws.cell(10, c).value}
        for r in range(11, 60):
            name, party = ws.cell(r, 5).value, ws.cell(r, 8).value
            if not name and not party:
                continue
            g = lambda h: ws.cell(r, hdr[h]).value if h in hdr else None
            con.append(dict(sheet=sh, r=r, type=typ, no=g('合同编码'), date=g('签订日期'), name=name, amt=g('合同金额'), party=party,
                            copies=g('合同份数'), state=g('履行情况'), term=g('合同期限'), note=g('备注'),
                            paid=[ws.cell(r, c).value for c in range(9, 15) if isinstance(ws.cell(r, c).value, (int, float))]))
    assert sum(1 for x in con if x['type'] == '采购') == 12 and sum(1 for x in con if x['type'] == '销售') == 22, len(con)
    out['con'] = con
    return out


if __name__ == '__main__':
    d = extract(sys.argv[1])
    for k, v in d.items():
        print(k, len(v))
