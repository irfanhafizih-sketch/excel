"""Test book for both versions (small capacities, WD_SMALL=1): a year and a half from 开账 2026-01-01 with every kind of row the
template has to deal with — orders signed before 开账, partly delivered, returned, with 国补 (arriving with and without an order number),
paid in advance or late; purchases and returns; every 收支类别 type; fees spread over months; stock adjustments; assets bought, sold and
from before 开账; opening balances — and (clean=False) rows typed wrong in every way the 问题提示 knows."""
import datetime as dt
import presets_wd as PR
from layout_wd import *

D = dt.date


def book(clean=False):
    shops = [('一店', '一号店', 'S01', ''), ('二店', '二号店', '', ''), ('三店', '', '', ''), ('四店', '', '', ''), ('五店', '', '', '')]
    brands = [('头等舱', 'TDC', '头等舱家居', 80000, 0.6, ''), ('品牌2', 'B2', '', 50000, 0.55, ''), ('品牌3', '', '', 40000, None, ''),
              ('品牌4', '', '', 30000, 0.5, ''), ('品牌5', '', '', 20000, 0.62, ''), ('品牌6', '', '', 10000, None, ''),
              ('品牌7', '', '', 0, 0.58, ''), ('其他杂牌', '', '', 5000, 0.65, '')]
    accounts = [('现金', '现金', '', 20000, ''), ('银行', '银行公户', '', 300000, ''), ('微信', '微信', '一店', 1000, ''),
                ('POS', 'POS刷卡', '', 0, ''), ('国补户', '国补结算', '', 0, ''), ('老板卡', '个人卡', '', 0, '')]
    cats = list(PR.CATEGORIES)
    units = [('甲厂', '供应商', '头等舱', '甲家具厂', 12000, None, None, None, '', ''),
             ('乙厂', '供应商', '品牌2', '', None, 3000, None, None, '', ''),
             ('丙厂', '供应商', '品牌3', '', None, None, None, None, '', ''),
             ('丁厂', '供应商', '', '', 5000, None, None, None, '', ''),
             ('员工', '员工', '', '', None, None, None, 20000, '', ''),
             ('房东', '其他', '', '', None, None, 6000, None, '', '押金'),
             ('税务局', '其他', '', '', None, None, None, 3000, '', '')]
    if not clean:
        units += [('乙厂', '供应商', '', '', None, None, None, None, '', ''),            # duplicate name
                  ('戊厂', '客户', '', '', None, None, None, None, '', ''),              # type not in the list
                  ('己厂', '供应商', '没这牌', '', 'x', None, None, None, '', '')]       # brand and number wrong
    orders = []
    # ---- before 开账: deposits, a delivered order still owing, one with 国补 not yet in
    orders.append(dict(no='Q001', d=D(2025, 11, 20), cust='老张', shop='一店', pp=5000, lines=[
        dict(brand='头等舱', amt=20000, cost=12000, dd=D(2026, 1, 10))]))
    orders.append(dict(no='Q002', d=D(2025, 12, 5), cust='老李', shop='二店', pp=8000, lines=[
        dict(brand='品牌2', amt=10000, cost=5500, dd=D(2025, 12, 20))]))
    orders.append(dict(no='Q003', d=D(2025, 12, 10), cust='老王', shop='三店', pp=4250, pg=0, lines=[
        dict(brand='品牌3', amt=5000, gb=750, cost=3000, dd=D(2025, 12, 28))]))
    orders.append(dict(no='Q004', d=D(2025, 12, 15), cust='老赵', shop='四店', pp=2000, pg=300, lines=[
        dict(brand='品牌4', amt=8000, gb=1200, cost=4000, dd=D(2026, 2, 3))]))
    # ---- 2026
    orders.append(dict(no='A001', d=D(2026, 1, 5), cust='张三', shop='一店', lines=[
        dict(brand='头等舱', amt=30000, cost=18000, dd=D(2026, 1, 20)), dict(brand='品牌2', amt=12000, cost=6600, dd=D(2026, 3, 2))]))
    orders.append(dict(no='A002', d=D(2026, 1, 8), cust='李四', shop='二店', lines=[
        dict(brand='品牌5', amt=9000, gb=1350, cost=5580, dd=D(2026, 1, 25))]))
    orders.append(dict(no='A003', d=D(2026, 2, 1), cust='王五', shop='三店', lines=[
        dict(brand='品牌6', amt=6000, cost=3600, dd=D(2026, 2, 10)),
        dict(d=D(2026, 2, 20), brand='品牌6', amt=-1500, cost=-900, dd=D(2026, 2, 20), note='退货')]))
    orders.append(dict(no='A004', d=D(2026, 2, 3), cust='赵六', shop='四店', lines=[
        dict(brand='品牌7', amt=15000, gb=2000, cost=8700, dd=D(2026, 4, 12))]))
    orders.append(dict(no='A005', d=D(2026, 2, 14), cust='张三', shop='五店', lines=[
        dict(brand='其他杂牌', amt=2400, cost=1560, dd=D(2026, 2, 14))]))
    orders.append(dict(no='A006', d=D(2026, 3, 1), cust='孙七', shop='一店', lines=[
        dict(brand='头等舱', amt=18000, cost=None, dd=D(2026, 3, 15)), dict(brand='品牌3', amt=7000, cost=4100, dd=None)]))
    orders.append(dict(no='A007', d=D(2026, 3, 9), cust='周八', shop='二店', lines=[
        dict(brand='品牌2', amt=4000, cost=2200, dd=D(2026, 3, 9)),
        dict(d=D(2026, 3, 30), brand='品牌2', amt=-4000, cost=-2200, dd=D(2026, 3, 30), note='全退')]))
    orders.append(dict(no='A008', d=D(2026, 4, 2), cust='吴九', shop='三店', lines=[
        dict(brand='品牌4', amt=11000, gb=1650, cost=5500, dd=D(2026, 4, 20)),
        dict(brand='品牌5', amt=5000, gb=750, cost=3100, dd=D(2026, 5, 8))]))
    orders.append(dict(no='A009', d=D(2026, 5, 6), cust='郑十', shop='四店', lines=[
        dict(brand='头等舱', amt=26000, cost=15600, dd=None)]))
    orders.append(dict(no='A010', d=D(2026, 6, 18), cust='钱一', shop='五店', lines=[
        dict(brand='品牌6', amt=3200, cost=2000, dd=D(2026, 7, 1))]))
    orders.append(dict(no='A011', d=D(2026, 7, 3), cust='李四', shop='二店', lines=[
        dict(brand='品牌7', amt=9800, cost=5700, dd=D(2026, 7, 30))]))
    orders.append(dict(no='A012', d=D(2026, 8, 8), cust='冯二', shop='一店', lines=[
        dict(brand='品牌2', amt=12600, gb=1890, cost=6930, dd=D(2026, 9, 1)),
        dict(brand='其他杂牌', amt=1400, gb=210, cost=910, dd=D(2026, 9, 1))]))
    orders.append(dict(no='A013', d=D(2026, 10, 10), cust='陈三', shop='三店', lines=[
        dict(brand='品牌3', amt=21000, cost=13000, dd=D(2027, 1, 15))]))
    orders.append(dict(no='A014', d=D(2026, 12, 20), cust='褚四', shop='四店', lines=[
        dict(brand='头等舱', amt=40000, gb=None, cost=24000, dd=None)]))
    orders.append(dict(no='A015', d=D(2027, 2, 1), cust='卫五', shop='五店', lines=[
        dict(brand='品牌5', amt=7700, cost=4774, dd=D(2027, 2, 20))]))
    orders.append(dict(no='A016', d=D(2027, 3, 3), cust='蒋六', shop='一店', lines=[
        dict(brand='品牌4', amt=3000, cost=1500, dd=D(2027, 3, 3))]))
    purchases = [
        dict(d=D(2026, 1, 3), unit='甲厂', brand='头等舱', buy=60000, ret=None, no='P01'),
        dict(d=D(2026, 1, 4), unit='乙厂', brand='品牌2', buy=30000, ret=2000, no='P02'),
        dict(d=D(2026, 2, 6), unit='丙厂', brand='品牌3', buy=25000, ret=None, no='P03'),
        dict(d=D(2026, 3, 7), unit='丁厂', brand='品牌7', buy=20000, ret=None, no='P04'),
        dict(d=D(2026, 4, 8), unit='丁厂', brand='品牌5', buy=15000, ret=None, no='P05'),
        dict(d=D(2026, 6, 9), unit='甲厂', brand='头等舱', buy=None, ret=3000, no='P06'),
        dict(d=D(2026, 9, 10), unit='乙厂', brand='其他杂牌', buy=8000, ret=None, no='P07'),
        dict(d=D(2027, 1, 11), unit='丙厂', brand='品牌6', buy=12000, ret=None, no='P08'),
    ]
    cash = [
        # orders
        dict(d=D(2026, 1, 10), acc='POS', inc=15000, cat='客户收款', no='Q001', memo='尾款'),
        dict(d=D(2026, 1, 6), acc='微信', inc=9000, cat='客户收款', no='A001', memo='订金'),
        dict(d=D(2026, 1, 20), acc='银行', inc=21000, no='A001', memo='第一批货款'),
        dict(d=D(2026, 3, 5), acc='银行', inc=12000, no='A001', memo='尾款'),
        dict(d=D(2026, 1, 8), acc='现金', inc=2000, cat='客户收款', no='A002', memo='订金'),
        dict(d=D(2026, 2, 1), acc='POS', inc=5650, cat='客户收款', no='A002', memo='尾款'),
        dict(d=D(2026, 2, 10), acc='微信', inc=6000, cat='客户收款', no='A003'),
        dict(d=D(2026, 2, 21), acc='微信', exp=1500, cat='客户收款', no='A003', memo='退货退款'),
        dict(d=D(2026, 2, 5), acc='银行', inc=3000, cat='客户收款', no='A004', memo='订金'),
        dict(d=D(2026, 4, 12), acc='银行', inc=10000, cat='客户收款', no='A004'),
        dict(d=D(2026, 2, 14), acc='现金', inc=2400, cat='客户收款', no='A005'),
        dict(d=D(2026, 3, 1), acc='POS', inc=25000, cat='客户收款', no='A006', memo='全款'),
        dict(d=D(2026, 3, 9), acc='现金', inc=4000, cat='客户收款', no='A007'),
        dict(d=D(2026, 3, 31), acc='现金', exp=4000, cat='客户收款', no='A007', memo='全退退款'),
        dict(d=D(2026, 4, 2), acc='POS', inc=5000, cat='客户收款', no='A008', memo='订金'),
        dict(d=D(2026, 5, 10), acc='POS', inc=8600, cat='客户收款', no='A008'),
        dict(d=D(2026, 5, 6), acc='银行', inc=8000, cat='客户收款', no='A009', memo='订金'),
        dict(d=D(2026, 7, 1), acc='微信', inc=3200, cat='客户收款', no='A010'),
        dict(d=D(2026, 8, 20), acc='微信', inc=7000, cat='客户收款', no='A011'),
        dict(d=D(2026, 9, 1), acc='银行', inc=11900, cat='客户收款', no='A012'),
        dict(d=D(2026, 10, 11), acc='银行', inc=6000, cat='客户收款', no='A013', memo='订金'),
        dict(d=D(2026, 12, 21), acc='POS', inc=10000, cat='客户收款', no='A014', memo='订金'),
        dict(d=D(2027, 2, 20), acc='现金', inc=7700, cat='客户收款', no='A015'),
        dict(d=D(2026, 2, 4), acc='银行', inc=3700, cat='客户收款', no='Q004', memo='尾款'),
        dict(d=D(2026, 1, 15), acc='现金', inc=2000, cat='客户收款', no='Q002', memo='尾款'),
        # 国补
        dict(d=D(2026, 1, 18), acc='国补户', inc=750, memo='上月国补'),
        dict(d=D(2026, 3, 10), acc='国补户', inc=1350, cat='国补到账', no='A002'),
        dict(d=D(2026, 5, 20), acc='国补户', inc=3000, cat='国补到账', memo='国补到账（一批）'),
        dict(d=D(2026, 10, 9), acc='国补户', inc=2100, cat='国补到账', no='A012'),
        dict(d=D(2026, 6, 1), acc='国补户', exp=3300, cat='内部转账', to='银行', memo='国补转银行'),
        # suppliers
        dict(d=D(2026, 1, 20), acc='银行', exp=12000, unit='甲厂', memo='付上年货款'),
        dict(d=D(2026, 2, 20), acc='银行', exp=40000, cat='付供应商货款', unit='甲厂'),
        dict(d=D(2026, 2, 21), acc='银行', exp=25000, cat='付供应商货款', unit='乙厂'),
        dict(d=D(2026, 3, 22), acc='银行', exp=10000, cat='付供应商货款', unit='丙厂'),
        dict(d=D(2026, 7, 2), acc='银行', inc=500, cat='付供应商货款', unit='丙厂', memo='供应商退款'),
        dict(d=D(2026, 4, 23), acc='银行', exp=25000, cat='付供应商货款', unit='丁厂'),
        # expenses
        dict(d=D(2026, 1, 25), acc='银行', exp=36000, cat='店铺租金', shop='一店', pm=D(2026, 1, 1), sm=12, memo='全年房租'),
        dict(d=D(2026, 2, 25), acc='银行', exp=3000, cat='店铺租金', shop='二店', memo='二月房租'),
        dict(d=D(2026, 3, 5), acc='现金', exp=800, cat='水电物业费', shop='三店', pm=D(2026, 2, 1), memo='二月水电'),
        dict(d=D(2026, 3, 12), acc='银行', exp=5000, cat='广告推广', brand='头等舱', memo='品牌推广'),
        dict(d=D(2026, 3, 13), acc='银行', exp=1200, cat='广告推广', shop='二店', brand='品牌2', memo='店里品牌活动'),
        dict(d=D(2026, 4, 1), acc='现金', exp=600, cat='送货运费', no='A008', memo='送货'),
        dict(d=D(2026, 4, 2), acc='现金', exp=300, cat='安装费', no='A001', memo='安装'),
        dict(d=D(2026, 4, 5), acc='银行', exp=2000, cat='办公费', memo='办公用品'),
        dict(d=D(2026, 4, 6), acc='银行', inc=200, cat='办公费', memo='退回'),
        dict(d=D(2026, 5, 7), acc='银行', exp=50, cat='银行手续费'),
        dict(d=D(2026, 5, 8), acc='银行', inc=120, cat='利息收入'),
        dict(d=D(2026, 6, 9), acc='现金', inc=800, cat='安装运费收入', shop='四店', memo='另收安装费'),
        dict(d=D(2026, 6, 10), acc='银行', exp=4500, cat='税费', pm=D(2026, 5, 1)),
        dict(d=D(2026, 7, 11), acc='银行', exp=1000, cat='罚款滞纳金'),
        dict(d=D(2026, 7, 12), acc='银行', exp=2000, cat='所得税'),
        dict(d=D(2026, 8, 13), acc='现金', inc=300, cat='其他收入', memo='废品'),
        dict(d=D(2026, 9, 14), acc='老板卡', exp=1500, cat='业务招待', memo='老板卡付的'),
        dict(d=D(2026, 10, 15), acc='银行', exp=6000, cat='员工工资', shop='五店', pm=D(2026, 12, 1), memo='预付十二月工资'),
        # 往来, 借款, 股东, 资产, 转账
        dict(d=D(2026, 2, 26), acc='银行', exp=20000, cat='付欠的费用', unit='员工', memo='发上月工资'),
        dict(d=D(2026, 3, 1), acc='银行', exp=2000, cat='押金借支往来', unit='房东', memo='交押金'),
        dict(d=D(2026, 9, 2), acc='银行', inc=6000, cat='押金借支往来', unit='房东', memo='退押金'),
        dict(d=D(2026, 3, 2), acc='银行', inc=100000, cat='借款', memo='借款'),
        dict(d=D(2026, 12, 2), acc='银行', exp=50000, cat='借款', memo='还一半'),
        dict(d=D(2026, 1, 2), acc='银行', inc=50000, cat='股东投入'),
        dict(d=D(2026, 12, 30), acc='银行', exp=30000, cat='股东取款'),
        dict(d=D(2026, 4, 15), acc='银行', exp=30000, cat='购置资产', memo='买展柜'),
        dict(d=D(2026, 11, 5), acc='现金', inc=1500, cat='购置资产', memo='卖旧电脑'),
        dict(d=D(2026, 5, 1), acc='POS', exp=20000, to='银行', memo='POS 到账'),
        dict(d=D(2026, 5, 2), acc='微信', exp=5000, to='现金', cat='内部转账', memo='提现'),
        dict(d=D(2027, 1, 5), acc='银行', exp=3000, cat='店铺租金', shop='二店'),
        dict(d=D(2027, 4, 5), acc='银行', exp=3000, cat='店铺租金', shop='二店'),
    ]
    fees = [
        dict(d=D(2026, 1, 31), cat='员工工资', amt=18000, unit='员工', shop='一店', memo='一月工资'),
        dict(d=D(2026, 2, 28), cat='销售提成', amt=2500, unit='员工', shop='二店', pm=D(2026, 2, 1), memo='提成'),
        dict(d=D(2026, 3, 31), cat='管理人员工资', amt=9000, unit='员工', sm=3, memo='一季度管理工资'),
        dict(d=D(2026, 4, 30), cat='水电物业费', amt=1600, unit='房东', shop='三店', brand='品牌3', memo='物业'),
        dict(d=D(2026, 5, 31), cat='安装运费收入', amt=500, unit='房东', no='A004', memo='应收安装费'),
        dict(d=D(2026, 6, 30), cat='送货运费', amt=-200, unit='员工', no='A008', memo='冲减'),
    ]
    adjust = [
        dict(d=D(2026, 3, 31), brand='品牌2', shop='一店', type='盘盈', amt=300, why='盘点'),
        dict(d=D(2026, 4, 30), brand='品牌3', shop='三店', type='盘亏', amt=200, why='盘点'),
        dict(d=D(2026, 5, 31), brand='品牌4', shop=None, type='报损', amt=150, why='破损'),
        dict(d=D(2026, 6, 30), brand='头等舱', shop='二店', type='赠品', amt=400, why='送顾客'),
        dict(d=D(2026, 7, 31), brand='品牌5', shop=None, type='更正增加', amt=1000, why='期初少记'),
        dict(d=D(2026, 8, 31), brand='品牌6', shop='五店', type='更正减少', amt=500, why=None),
    ]
    assets = [
        dict(no='Z01', name='一店装修', cat='装修', shop='一店', d=D(2024, 6, 10), orig=72000),
        dict(no='Z02', name='展柜', cat='展具货架', shop='二店', d=D(2026, 4, 15), orig=30000, salv=0.05),
        dict(no='Z03', name='旧电脑', cat='电子设备', d=D(2025, 5, 3), orig=7200, dd=D(2026, 11, 5), price=1500),
        dict(no='Z04', name='车', cat='运输工具', d=D(2025, 9, 9), orig=96000, life=60, pre=8000),
    ]
    opening = [('短期借款', 20000, ''), ('实收资本', 300000, ''), ('应付设备款', 4000, ''), ('其他资产', 1000, ''), ('其他负债', 500, '')]
    bk = dict(settings=dict(name='测试家居', open=D(2026, 1, 1), other_brand='其他杂牌', d_tail=30, d_gb=60, d_wait=90),
              shops=shops, brands=[(n, a1, a2, o, r, note) for n, a1, a2, o, r, note in brands], accounts=accounts, categories=cats,
              units=units, opening=opening, orders=orders, purchases=purchases, cash=cash, fees=fees, adjust=adjust, assets=assets)
    bk['stock'] = [dict(d=D(2026, 6, 30), rows=[('', '头等舱', '总仓', None, 50000), ('', '品牌2', '总仓', None, 70000)]),
                   dict(d=D(2026, 12, 31), rows=[('TDC-1', '', '总仓', 3, 30000), ('', 'B2', '总仓', None, 1000)])]
    if not clean:
        add_bad(bk)
    return bk


def add_bad(bk):
    """rows typed wrong (they must show the right 问题提示 and stay out of the reports, or count the way the notes say)"""
    bk['shops'] = list(bk['shops']) + [('二店', '', '', '')] + ([('', 'S99', '', ''), ('八店', '一店', '', '')] if B else [('六*店', '', '', '')])
    bk['brands'] = list(bk['brands']) + [('头等舱', '', '', 100, None, ''), ('', '', '', 100, 0.5, '')]
    bk['accounts'] = list(bk['accounts']) + [('银行', '银行公户', '', 5, ''), ('卡二', '信用卡', '', 0, ''), ('现金二', '现金', '六店', -10, '')]
    bk['categories'] = list(bk['categories']) + [('办公费', '费用', '管理费用', ''), ('奇怪类', '别的', '', ''), ('费用X', '费用', '', ''),
                                                 ('收入X', '其他收入', '销售费用', ''), ('股东X', '股东投入', '管理费用', '')]
    o = bk['orders']
    o.append(dict(no='X01', d=D(2026, 5, 5), cust='错一', shop='六店', lines=[dict(brand='头等舱', amt=1000, cost=600, dd=D(2026, 5, 6))]))
    o.append(dict(no='X02', d=D(2026, 5, 6), cust='错二', shop='一店', lines=[dict(brand='没这牌', amt=1000, cost=600, dd=None)]))
    o.append(dict(no='X03', d=D(2026, 5, 7), cust='错三', shop='二店', lines=[
        dict(brand='品牌2', amt=1000, gb=1200, cost=500, dd=D(2026, 5, 9)),
        dict(brand='品牌3', amt=1000, cost=500, dd=D(2026, 5, 1))]))
    o.append(dict(no='X04', d=D(2026, 5, 8), cust='错四', shop='三店', pp=500, lines=[dict(brand='品牌4', amt=-800, cost=-400, dd=None)]))
    o.append(dict(no='A005', d=D(2026, 5, 9), cust='别人', shop='五店', lines=[dict(brand='其他杂牌', amt=500, cost=300, dd=D(2026, 5, 9))]))
    o.append(dict(no='X05', d=D(2028, 1, 1), cust='错五', shop='四店', lines=[dict(brand='品牌5', amt=500, cost=300, dd=None)]))
    o.append(dict(no='X06', d=D(2026, 6, 6), cust='错六', shop='四店', lines=[dict(brand='品牌6', amt=900, cost=1200, dd=D(2026, 6, 7)),
                                                                          dict(brand='品牌6', amt=900, cost=None, dd=D(2026, 6, 7))]))
    p = bk['purchases']
    p += [dict(d=D(2026, 5, 1), unit='没这家', brand='品牌2', buy=100, no='PX1'), dict(d=D(2026, 5, 2), unit='丁厂', brand=None, buy=100),
          dict(d=D(2025, 12, 1), unit='甲厂', brand='头等舱', buy=100), dict(d=D(2026, 5, 3), unit='甲厂', brand='头等舱', buy=-5),
          dict(d=D(2026, 5, 4), unit='员工', brand='品牌2', buy=100), dict(d='2026-5-5', unit='甲厂', buy=100)]
    c = bk['cash']
    c += [dict(d=D(2025, 12, 30), acc='银行', inc=100, cat='其他收入'),
          dict(d=D(2026, 5, 11), acc='银行', inc=100, exp=50, cat='其他收入'),
          dict(d=D(2026, 5, 12), acc='没这户', inc=100, cat='其他收入'),
          dict(d=D(2026, 5, 13), acc='银行', inc=-100, cat='其他收入'),
          dict(d=D(2026, 5, 14), acc='银行', inc=100),
          dict(d=D(2026, 5, 15), acc='银行', inc=100, cat='没这类'),
          dict(d=D(2026, 5, 16), acc='银行', inc=100, cat='客户收款'),
          dict(d=D(2026, 5, 17), acc='银行', inc=100, cat='客户收款', no='没这单'),
          dict(d=D(2026, 5, 18), acc='银行', exp=100, cat='付供应商货款'),
          dict(d=D(2026, 5, 19), acc='银行', exp=100, cat='付供应商货款', unit='没这家'),
          dict(d=D(2026, 5, 20), acc='银行', exp=100, cat='内部转账'),
          dict(d=D(2026, 5, 21), acc='银行', exp=100, cat='内部转账', to='没这户'),
          dict(d=D(2026, 5, 22), acc='银行', exp=100, cat='内部转账', to='银行'),
          dict(d=D(2026, 5, 23), acc='银行', exp=100, cat='办公费', shop='六店'),
          dict(d=D(2026, 5, 24), acc='银行', exp=100, cat='办公费', brand='没这牌'),
          dict(d=D(2026, 5, 25), acc='银行', exp=100, cat='办公费', pm='上个月'),
          dict(d=D(2026, 5, 26), acc='银行', exp=100, cat='办公费', pm=D(2025, 11, 1)),
          dict(d=D(2026, 5, 27), acc='银行', exp=100, cat='办公费', sm=0),
          dict(d=D(2026, 5, 28), acc='银行', exp=100, cat='办公费', pm=D(2027, 6, 1), sm=3),
          dict(d=D(2026, 5, 29), acc='银行', exp=100, cat='借款', to='现金'),
          dict(d=D(2026, 5, 30), acc='银行', exp=100, cat='借款', no='A001'),
          dict(d=D(2026, 5, 31), acc='银行', exp=100, cat='借款', shop='一店', pm=D(2026, 5, 1)),
          dict(d='上个月', acc='银行', inc=100),
          dict(d=D(2026, 6, 1), acc='现金', exp=999999, cat='其他费用'),
          dict(d=D(2026, 6, 2), acc='银行', inc=100, cat='国补到账', no='没这单'),
          dict(d=D(2026, 6, 3), acc='银行', inc='一百', cat='其他收入'),
          dict(d=D(2026, 6, 4), acc=None, exp=100, cat='办公费'),
          dict(d=D(2026, 6, 5), acc='银行', cat='办公费')]
    f = bk['fees']
    f += [dict(d=D(2025, 12, 31), cat='员工工资', amt=100, unit='员工'), dict(d=D(2026, 6, 1), cat='借款', amt=100, unit='员工'),
          dict(d=D(2026, 6, 2), cat='员工工资', amt='x', unit='员工'), dict(d=D(2026, 6, 3), cat='员工工资', amt=100),
          dict(d=D(2026, 6, 4), cat='没这类', amt=100, unit='员工'), dict(d=D(2026, 6, 5), cat='员工工资', amt=100, unit='员工', no='没这单'),
          dict(d=D(2026, 6, 6), cat='员工工资', amt=100, unit='员工', pm='x'), dict(cat='员工工资', amt=100, unit='员工')]
    k = bk['adjust']
    k += [dict(d=D(2026, 6, 1), brand='没这牌', type='盘盈', amt=10, why='x'), dict(d=D(2026, 6, 2), brand='品牌2', type='别的', amt=10, why='x'),
          dict(d=D(2026, 6, 3), brand='品牌2', type='盘亏', amt=-10, why='x'), dict(d=D(2026, 6, 4), brand='品牌2', type='盘亏', amt='x', why='x'),
          dict(d=D(2025, 12, 4), brand='品牌2', type='盘亏', amt=10, why='x'), dict(d=D(2026, 6, 5), type='盘亏', amt=10, why='x')]
    a = bk['assets']
    a += [dict(no='Z01', name='重复', cat='装修', d=D(2026, 2, 1), orig=1000), dict(no='Z05', name='没类别', cat='别的', d=D(2026, 2, 1), orig=1000),
          dict(no='Z06', name='原值0', cat='装修', d=D(2026, 2, 1), orig=0), dict(no='Z07', name='处置早', cat='装修', d=D(2026, 2, 1), orig=1000,
                                                                                    dd=D(2026, 1, 1)),
          dict(no='Z08', name='后买填已提', cat='装修', d=D(2026, 2, 1), orig=1000, pre=100), dict(name='没编号', cat='装修', d=D(2026, 2, 1), orig=1)]
    bk['opening'] += [('别的', 100, ''), ('短期借款', 'x', ''), ('其他负债', -50, '')]
    # a: 销售订单 rows typed wrong in ways the book's orders cannot show
    bk['xs_extra'] = [dict(d='2026/5/1', no='X07', cust='错七', shop='一店', brand='头等舱', amt=100),
                      dict(no='X08', cust='错八', shop='一店', brand='头等舱', amt=100),
                      dict(d=D(2026, 5, 2), no='X09', cust='错九', shop='一店', brand='头等舱', amt='一千'),
                      dict(d=D(2026, 5, 3), cust='错十', shop='一店', brand='头等舱', amt=100),
                      dict(d=D(2026, 5, 4), no='X10', shop='一店', brand='头等舱', amt=100),
                      dict(d=D(2026, 5, 5), no='X11', cust='错十一', shop='一店', brand='头等舱', amt=100, dd='明天'),
                      dict(d=D(2026, 5, 6), no='X12', cust='错十二', shop='一店', brand='头等舱', amt=100, cost='x', dd=D(2026, 5, 7)),
                      dict(d=D(2026, 5, 7), no='X13', cust='错十三', shop='一店', brand='头等舱', amt=100, gb='y')]
    # b: an export pasted again, a batch with other headers (text dates, text numbers, a void line, no 门店 column), an unknown brand,
    # orders the export does not have (订单补充), the 导入字段对照 name typed in
    do_head2 = ['订单编号', '下单日期', '客户', '门店名称', '成交金额', '状态']
    bk['exports_extra'] = {
        DO: [(['订单号', '订单日期', '客户名称', '门店', '商品编码', '商品名称', '品牌', '数量', '单价', '成交金额', '国补金额', '状态'],
              [['Q001', D(2025, 11, 20), '老张', '一店', 'P-头等舱', '头等舱家具', '头等舱', 1, 20000, 20000, None, '已审核']], {}),
             (do_head2, [['B001', '2026-06-01', '新客', '一号店', '1,200.50', '已审核'], ['B001', '2026-06-01', '新客', '一号店', '1,200.50', '已审核'],
                         ['B002', 20260602, '新客二', None, 800, '已作废'], ['B003', D(2026, 6, 3), '新客三', '没这店', 500, ''],
                         ['B004', '六月四号', '新客四', '二店', 300, ''], ['B005', D(2026, 6, 5), '新客五', None, '五百', ''],
                         ['B006', D(2026, 6, 6), None, '二店', 400, '']],
              {'in_shop': '二店'}, [['订单明细（6月）']]),
             (do_head2, [['合计', None, None, None, 3000, None]], {})],
        DX: [(['出库日期', '订单号', '品牌', '销售金额', '成本'], [[D(2026, 6, 5), 'B001', '头等舱家居', '1200.5', 700],
                                                         [D(2026, 6, 6), 'B001', '神秘牌', 100, 50],
                                                         [D(2026, 6, 7), '没这单', '头等舱', 100, 50],
                                                         ['2026-06-08', 'B900', '品牌3', 2000, 1200],
                                                         [D(2026, 6, 9), 'B003', '品牌4', 100, None],
                                                         [D(2026, 6, 10), 'B006', '品牌4', 400, 200],
                                                         [None, 'B001', '品牌4', 100, 50]], {'in_shop': '一店'})],
        DR: [(['入库日期', '单号', '商品编码', '金额', '单据类型'], [[D(2026, 6, 8), 'R1', 'P-头等舱', 5000, '采购入库'],
                                                          [D(2026, 6, 9), 'R2', 'P-品牌2', 300, '采购退货'],
                                                          [D(2025, 6, 9), 'R3', 'P-品牌2', 300, '采购入库'],
                                                          [D(2026, 6, 10), 'R4', 'P-没有', 300, '采购入库']], {'in_supp': '甲家具厂'})],
        DS: [(['商品编码', '商品名称', '品牌', '规格', '参考成本'], [['P-头等舱', '重复', '头等舱', '', 1], ['NEW1', '新', '没这牌', '', 10],
                                                          [None, '没编码', '品牌2', '', 5]], {})]}
    bk['exports'] = {DK: [(['统计日期', '品牌', '库存成本金额'], [[D(2026, 6, 30), '头等舱', 50000], [D(2026, 6, 30), '品牌2', 70000],
                                                         [D(2026, 6, 30), '品牌2', 70000]], {}),
                          (['商品编码', '库存成本金额'], [['P-头等舱', 30000], ['P-品牌2', '1,000']], {'in_date': D(2026, 12, 31)}),
                          (['商品编码', '库存成本金额'], [['P-头等舱', 30000]], {}),
                          (['品牌', '库存成本金额'], [['品牌3', 'x']], {'in_date': D(2025, 6, 30)})]}
    bk['dz_actual'] = {(DK, 'amt'): '库存成本金额'}
    bk['bc_extra'] = [dict(no='B900', d=D(2026, 6, 1), cust='补单', shop='三店', adj=2000, gb=300),
                      dict(no='B901', adj=500), dict(no='Q001', pp=1), dict(no='B001', shop='三店', gb=100, d=D(2026, 6, 2)),
                      dict(no='B902', d=D(2026, 6, 3), cust='补单二', shop='四店', adj=None)]
