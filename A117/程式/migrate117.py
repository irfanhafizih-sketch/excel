"""migrate117.py：把她 2026-12-11 传的「整理的原始资料汇总.xlsx」搬进 A117（只适用那次上传：表名、表头、行数都有 assert）。

  · 业务明细 16 行照搬：类型、对方／项目、金额、备注（→摘要）。「经营收入」对方／项目写「利息收入」的，类型记利息收入；
    其他经营收入，对方／项目记成收支项目（加进利润项目）。
  · 往来对象：往来款台账的 10 个（田的「欠款合计＝800000－应付余额」→ 约定金额 800,000），类型按业务推。
  · 流水：「流水」表里只有 12-10 交行支出 200 一笔（其他行只有日期）。资金账户只加交行（流水汇总里另外几个名字像是试打的）。
  · 账簿启用日期：业务明细第一笔 2026-11-30（她的设置写 2026-12-01，但 11-30 已经有业务）。
python3 -I migrate117.py <原版资料夹>：只印整理的结果。"""
import datetime
import os
import sys

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import presets117

SRC = '整理的原始资料汇总.xlsx'
TYPES_OK = {'借出', '收回', '借入', '归还', '经营收入', '经营支出', '项目利润'}
PARTY_TYPE = {'田': '投资人', '李爽': '投资人', '王': '投资人', '段': '投资人', '唐': '投资人',
              '博屹通': '被投资方', '安诺': '被投资方', '鼎岳': '被投资方', '娟': '借款人', '魏总': '其他'}
JUNK_ACCOUNTS = ['指的是+', '的哦', '苏交网', '的啊', '多岁的']


def d(v):
    assert isinstance(v, datetime.datetime), v
    return datetime.datetime(v.year, v.month, v.day)


def load(folder):
    wb = load_workbook(os.path.join(folder, SRC))
    assert wb.sheetnames == ['设置与说明', '业务明细', '每日账簿', '往来款台账', '月度汇总', '流水', '流水汇总'], wb.sheetnames
    st = wb['设置与说明']
    assert str(st['A5'].value) == '账簿启用日期' and str(st['C4'].value) == '（请填写公司名称）'
    for c in ('C6', 'C7', 'C8'):
        assert st[c].value == 0, (c, st[c].value)
    yw = wb['业务明细']
    assert [yw.cell(2, c).value for c in range(1, 6)] == ['日期', '类型', '对方／项目', '金额', '备注']
    rows = []
    for r in range(3, yw.max_row + 1):
        vals = [yw.cell(r, c).value for c in range(1, 6)]
        if all(v in (None, '') for v in vals):
            continue
        rows.append(vals)
    assert len(rows) == 16, len(rows)
    biz, items = [], []
    for date, typ, who, amt, note in rows:
        assert typ in TYPES_OK and isinstance(amt, (int, float)) and amt > 0, (date, typ, who, amt)
        b = dict(date=d(date), amount=amt, memo=note)
        if typ == '经营收入' and who == '利息收入':
            b.update(type='利息收入')
        elif typ in ('经营收入', '经营支出'):
            b.update(type=typ, item=who)
            if who not in [i for i, _ in items]:
                items.append((who, '收入' if typ == '经营收入' else '支出'))
        else:
            b.update(type=typ, party=who)
        biz.append(b)
    wt = wb['往来款台账']
    assert [wt.cell(2, c).value for c in range(1, 9)] == ['对方名称', '借出累计', '收回累计', '应收余额', '借入累计',
                                                         '归还累计', '应付余额', '欠款合计']
    names = []
    for r in range(3, 15):
        v = wt.cell(r, 1).value
        if v not in (None, ''):
            names.append(str(v).strip())
    assert names == ['田', '李爽', '博屹通', '安诺', '鼎岳', '娟', '魏总', '王', '段', '唐'], names
    assert str(wt['H3'].value) == '=800000-G3', wt['H3'].value
    for b in biz:
        if b.get('party'):
            assert b['party'] in names, b
    parties = [dict(name=n, type=PARTY_TYPE[n], agreed=800000 if n == '田' else None) for n in names]
    ls = wb['流水']
    assert [ls.cell(1, c).value for c in range(1, 8)] == ['日期', '名称及账户', '摘要', '收入', '支出', '余额', '备注']
    flows = []
    for r in range(2, 15):
        acc, memo, inc, exp = (ls.cell(r, c).value for c in (2, 3, 4, 5))
        if acc in (None, '') and inc in (None, '') and exp in (None, ''):
            continue
        flows.append(dict(date=d(ls.cell(r, 1).value), account=acc, memo=memo, inc=inc, exp=exp))
    assert flows == [dict(date=datetime.datetime(2026, 12, 10), account='交行', memo=None, inc=None, exp=200)], flows
    lh = wb['流水汇总']
    accs = [str(lh.cell(r, 1).value).strip() for r in range(4, 12) if lh.cell(r, 1).value not in (None, '')]
    assert accs == ['交行'] + JUNK_ACCOUNTS, accs
    start = min(b['date'] for b in biz)
    assert start == datetime.datetime(2026, 11, 30) and d(st['C5'].value) == datetime.datetime(2026, 12, 1)
    last = max([b['date'] for b in biz] + [f['date'] for f in flows])
    ms = datetime.datetime(last.year, last.month, 1)
    me = datetime.datetime(last.year, last.month, 31)
    data = dict(company='', start=start, share=0.8,
                accounts=[('交行', '银行', 0, None)],
                flow_cats=presets117.FLOW_CATS,
                profit_items=presets117.PROFIT_ITEMS + [i for i in items if i[0] not in dict(presets117.PROFIT_ITEMS)],
                parties=parties, flows=flows, biz=biz, views={},
                report_dates=(ms, me, last, last.year))
    confirm = [
        '公司名称（【基础资料】参数，先空着）。',
        '账簿启用日期先填 2026-11-30（【业务明细】第一笔那天；原来的设置写 2026-12-01，但 11-30 已经有业务）。'
        '开账以前就借出、借入还没清的，填在【往来单位】的期初应收、期初应付。',
        '资金账户只加了「交行」（流水里只有它有记录），开账那天的余额先填 0；流水汇总里的「' + '」「'.join(JUNK_ACCOUNTS) +
        '」看起来是试打的，没有加。实际用的账户（预留 30 个）和开账那天的余额请补在【基础资料】账户档案。',
        '12-10 交行支出 200 没写是什么钱（没有摘要、收支类别），【业务明细】也没有对应的一笔，所以【每日账簿】12-10 差 −200'
        '（账户少了 200）。如果是手续费：【数据录入】那一行收支类别选手续费，【业务明细】补一笔经营支出 200（收支项目选手续费）。',
        '12-3「利息收入」记了 2,000，备注写「借款2000，半天给了35，付云海25」：如果利息其实是 35、另外付给云海 25，'
        '这一笔改成利息收入 35，再记一笔经营支出 25（摘要写付云海）。现在照原来的 2,000 算利润。',
        '娟：12-3 借出 2,000（个人卡），12-10 收回 1,930，还欠 70，对不对？个人卡如果是公司用的账户，也要加进资金账户，'
        '借出那天【数据录入】记个人卡支出 2,000。',
        '魏总 1,930（中晟分公司代办费）照原来的记成借出（他欠我们）；如果是公司的费用，改成经营支出（收支项目选代办费）。',
        '往来对象的类型是按业务推的：田、李爽、王、段、唐＝投资人；博屹通、安诺、鼎岳＝被投资方；娟＝借款人；魏总＝其他。'
        '田的约定金额照原来的表填 800,000（【往来款台账】算还差多少没到位）。',
        '被投资方分给我们的利润比例先填 80%（【基础资料】默认分成比例，每个被投资方也可以在【往来单位】单独填）；'
        '垫款、每个月发的工资都记借出，对方有利润时记项目利润，对方打钱过来记收回——这样对不对，对方有利润时是不是先扣垫款再分。',
        '11-30 那些借入、借出没有经过我们的账户（投资人的钱直接到被投资方），只记了【业务明细】，可支配余额不变；'
        '以后钱经过哪个账户，【数据录入】也要记一笔。',
    ]
    return data, confirm


def verify(R):
    """验算后看几个数：每日账簿 12 月每天的差额、往来款台账合计、首页。"""
    from layout117 import RZ, WL, SY, RZ1, WL_T
    rz, wl, sy = R[RZ], R[WL], R[SY]
    print('每日账簿（12 月）：')
    for r in range(RZ1, RZ1 + 31):
        if rz[f'D{r}'].value not in (None, ''):
            print('  ', rz[f'A{r}'].value, '账户', rz[f'D{r}'].value, '应收', rz[f'H{r}'].value, '应付', rz[f'K{r}'].value,
                  '可支配', rz[f'L{r}'].value, '利润', rz[f'P{r}'].value, '差额', rz[f'Q{r}'].value, rz[f'S{r}'].value)
    print('往来款台账合计：应收', wl[f'H{WL_T}'].value, '应付', wl[f'L{WL_T}'].value, '净额', wl[f'M{WL_T}'].value)
    print('首页：', [sy[f'{c}7'].value for c in 'ABCDEFGH'], [sy[f'{c}11'].value for c in 'ABCDEFGH'])
    assert abs(wl[f'H{WL_T}'].value - 1433452.7) < 0.005 and abs(wl[f'L{WL_T}'].value - 1331452.7) < 0.005


if __name__ == '__main__':
    data, confirm = load(sys.argv[1])
    for k in ('start', 'accounts', 'parties', 'flows'):
        print(k, data[k])
    for b in data['biz']:
        print(b)
    print('利润项目', data['profit_items'])
    for i, c in enumerate(confirm, 1):
        print(i, c)
