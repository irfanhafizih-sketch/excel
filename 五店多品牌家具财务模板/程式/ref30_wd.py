"""The 30 example orders of the uploaded reference workbook (原版/2026-12-15/五店多品牌财务核算模板_30笔示例.xlsx) as a book for both
versions, and what its 示例核对、经营首页、资金余额、供应商往来、品牌库存、店铺利润、品牌利润、月度利润 say (the numbers the new template
must give back). Only for checking: python3 -I ref30_wd.py <reference.xlsx> prints the book."""
import datetime as dt
import openpyxl
import presets_wd as PR

REF_FILE = '五店多品牌财务核算模板_30笔示例.xlsx'

ACC_TYPE = {'现金': '现金', '银行一': '银行公户', '银行二': '银行公户', '微信': '微信', '支付宝': '支付宝', '其他账户': '其他'}
CAT_OF = {'房租': '店铺租金', '水电费': '水电物业费', '办公费': '办公费', '安装费': '安装费', '广告推广': '广告推广', '折旧摊销': '折旧摊销'}
KT_OF = {'盘盈': '盘盈', '盘亏': '盘亏', '赠品': '赠品', '报损': '报损', '只改库存': '更正增加'}


def _d(v):
    return v.date() if isinstance(v, dt.datetime) else v


def load(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    j = wb['基础资料']
    shops = [j.cell(r, 2).value for r in range(9, 14)]
    brands = [(j.cell(r, 3).value, j.cell(r, 4).value) for r in range(9, 17)]
    accounts = [(j.cell(r, 5).value, j.cell(r, 6).value) for r in range(9, 15)]
    suppliers = [(j.cell(r, 9).value, j.cell(r, 10).value) for r in range(9, 13)]
    cats = list(PR.CATEGORIES) + [('折旧摊销', '费用', '管理费用', '设备折旧（没有登记固定资产时补记）')]
    units = [(n, '供应商', '', '', v if (v or 0) > 0 else None, -v if (v or 0) < 0 else None, None, None, '', '')
             for n, v in suppliers]
    units += [('设备折旧', '其他', '', '', None, None, None, None, '', '补记的折旧（参考表没有固定资产）')] + list(PR.UNITS)
    book = dict(settings=dict(name='五店多品牌内账（30笔示例）', open=dt.date(2026, 1, 1), other_brand='其他杂牌', d_tail=30, d_gb=60,
                              d_wait=90),
                shops=[(s, '', '', '') for s in shops],
                brands=[(b, '', '', v, None, '') for b, v in brands],
                accounts=[(a, ACC_TYPE[a], '', v, '') for a, v in accounts],
                categories=cats, units=units, opening=[])
    s = wb['销售订单']
    orders = {}
    for r in range(9, 3009):
        d, no = s.cell(r, 2).value, s.cell(r, 3).value
        if not no:
            continue
        o = orders.setdefault(no, dict(no=no, d=_d(d), cust=s.cell(r, 4).value, shop=s.cell(r, 5).value, lines=[]))
        cost = s.cell(r, 8).value
        dd = s.cell(r, 9).value
        o['lines'].append(dict(d=_d(d), brand=s.cell(r, 6).value, amt=s.cell(r, 7).value, cost=cost, dd=_d(dd) if dd else None,
                               note=s.cell(r, 11).value))
        pp = s.cell(r, 10).value
        if pp:
            o['pp'] = (o.get('pp') or 0) + pp
    book['orders'] = list(orders.values())
    p = wb['采购登记']
    book['purchases'] = [dict(d=_d(p.cell(r, 2).value), unit=p.cell(r, 3).value, brand=p.cell(r, 4).value,
                              buy=p.cell(r, 5).value or None, ret=p.cell(r, 6).value or None, no=p.cell(r, 7).value, note=p.cell(r, 8).value)
                         for r in range(9, 1509) if p.cell(r, 2).value]
    z = wb['资金流水']
    cash, fees = [], []
    for r in range(9, 6009):
        d = z.cell(r, 2).value
        if not d:
            continue
        typ, acc, amt, to, no, sup, shop, brand, cat, pm, memo = (z.cell(r, c).value for c in range(3, 14))
        d = _d(d)
        row = dict(d=d, acc=acc, memo=memo)
        if typ in ('补记费用', '调减费用'):
            fees.append(dict(d=d, cat=CAT_OF[cat], amt=amt if typ == '补记费用' else -amt, unit='设备折旧', memo=memo))
            continue
        if typ == '客户收款':
            row.update(cat='客户收款', inc=amt, no=no)
        elif typ == '客户退款':
            row.update(cat='客户收款', exp=amt, no=no)
        elif typ == '供应商付款':
            row.update(cat='付供应商货款', exp=amt, unit=sup)
        elif typ == '供应商退款':
            row.update(cat='付供应商货款', inc=amt, unit=sup)
        elif typ == '经营费用':
            row.update(cat=CAT_OF[cat], exp=amt, shop=shop, brand=brand)
            if pm:
                row['pm'] = dt.date(_d(pm).year, _d(pm).month, 1)
        elif typ == '费用退回':
            row.update(cat=CAT_OF[cat], inc=amt, shop=shop, brand=brand)
        elif typ == '其他收款':
            row.update(cat='借款', inc=amt)
        elif typ == '其他付款':
            row.update(cat='借款', exp=amt)
        elif typ == '账户转账':
            row.update(cat='内部转账', exp=amt, to=to)
        else:
            raise ValueError(typ)
        cash.append(row)
    book['cash'] = cash
    book['fees'] = fees
    k = wb['库存调整']
    book['adjust'] = [dict(d=_d(k.cell(r, 2).value), brand=k.cell(r, 3).value, shop=k.cell(r, 4).value, type=KT_OF[k.cell(r, 5).value],
                           amt=abs(k.cell(r, 6).value), why=k.cell(r, 7).value) for r in range(9, 509) if k.cell(r, 2).value]
    book['assets'] = []
    return book, expected(wb)


def expected(wb):
    """the numbers of the reference workbook (2026 全年, 暂不分摊)"""
    out = {}
    c = wb['示例核对']
    out['orders'] = {c.cell(r, 2).value: dict(rev=c.cell(r, 5).value, gp=c.cell(r, 7).value, ar=c.cell(r, 9).value, av=c.cell(r, 11).value)
                     for r in range(9, 39)}
    h = wb['经营首页']
    out['home'] = dict(zip(['rev', 'cost', 'gp', 'gpr', 'exp', 'oper', 'net', 'opr'], [h.cell(15, i).value for i in range(2, 10)]))
    out['bal'] = dict(zip(['stock', 'cash', 'ar', 'av', 'ap', 'pre', 'undeliv', 'unpaid'], [h.cell(20, i).value for i in range(2, 10)]))
    z = wb['资金余额']
    out['acc'] = {z.cell(r, 2).value: z.cell(r, 8).value for r in range(9, 15)}
    g = wb['供应商往来']
    out['sup'] = {g.cell(r, 2).value: g.cell(r, 8).value for r in range(9, 13)}
    k = wb['品牌库存']
    out['stock'] = {k.cell(r, 2).value: k.cell(r, 9).value for r in range(9, 17)}
    d = wb['店铺利润']
    out['shop'] = {d.cell(r, 2).value: dict(rev=d.cell(r, 3).value, gp=d.cell(r, 5).value, exp=d.cell(r, 7).value) for r in range(9, 14)}
    b = wb['品牌利润']
    out['brand'] = {b.cell(r, 2).value: dict(rev=b.cell(r, 3).value, gp=b.cell(r, 5).value) for r in range(9, 17)}
    x = wb['店牌毛利']
    shops = [x.cell(8, i).value for i in range(3, 8)]
    out['cross_gp'] = {(shops[i - 3], x.cell(r, 2).value): x.cell(r, i).value for r in range(9, 17) for i in range(3, 8)}
    m = wb['月度利润']
    out['month'] = {i: dict(rev=m.cell(8 + i, 3).value, gp=m.cell(8 + i, 5).value, oper=m.cell(8 + i, 9).value) for i in range(1, 13)}
    return out


if __name__ == '__main__':
    import sys, pprint
    bk, ex = load(sys.argv[1])
    print(len(bk['orders']), 'orders', sum(len(o['lines']) for o in bk['orders']), 'lines', len(bk['purchases']), 'purchases',
          len(bk['cash']), 'cash', len(bk['fees']), 'fees', len(bk['adjust']), 'adjust')
    pprint.pprint(ex['home'])
    pprint.pprint(ex['bal'])
