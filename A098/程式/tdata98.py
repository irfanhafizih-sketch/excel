"""A098 假资料（测试和示范用，不是客户的资料）：开账 2025-10-01，2025-10～2026-03 半年。
六个资金账户（预填的五个＋老板个人卡）、收支类别（预填的，往来款、借款、股东投入有期初）、门店和仓库、14 个型号（期初在门店和仓库、
改期初单价和金额、没有参考进价先卖、一级能效国补 20%、98 寸大彩电碰到国补上限、品类不在清单、停用）、批发和零售客户（期初应收、预收）、
供应商（期初应付、预付）；进货（默认仓库、指定门店、退货、补差价（有库存、没库存）、只记金额的运费和让价、不在表里的供应商、开账以前的）、
销货（零售客户空着、国补（手改补贴、上限）、批发从仓库出、先卖后进、退货（含国补订单退货）、补差价、退款、停用的型号、不在表里的客户）、
库存调整（盘盈有无金额、报损、盘亏、调拨）、往来调整（返利抵货款、价保、销售折让、国补坏账）、资金台帐（零售收款、国补 85% 和 15%、
批发回款、付货款、房租工资手续费、内部转账、员工借支和还回、借款和还款、股东投入和取款、买资产、老板个人卡垫付、厂家返利、利息、
旧机回收、处置资产收入、罚款、所得税、不在表里的供应商）、固定资产（开账前买的自动和手填已提、开账后买的没付、付了的、处置）。
clean=True 不放故意填错的行（示范用）。"""
import datetime as dt
from layout98 import *
from presets98 import CATEGORIES, RETAIL, GB_PARTY

OPEN = dt.datetime(2025, 10, 1)
SHOP = '示范家电（假资料）'


def D(y, m, d):
    return dt.datetime(y, m, d)


def data(clean=False):
    S = dict(shop=SHOP, open=OPEN, gb_party=GB_PARTY, gb_rate=0.15, gb_cap=2000, loc_jh='仓库', loc_xs='门店', pre_xs='XS', pre_jh='JH',
             life=60, salv=0.05, term=30, maker='小李')
    A = [('现金', '现金', 5000, None, None), ('公司微信', '微信', 12000, None, None), ('公司对公账户', '银行', 80000, '6222 0000 0000 0001', None),
         ('国补个人实付85%', '国补', 0, None, None), ('国补政府补贴15%', '国补', None, None, None), ('老板个人卡', '个人卡', None, None, '老板垫付')]
    if not clean:
        A += [('现金', '现金', 1, None, '重复的'), ('支付宝', '花呗', 'abc', None, None)]
    C = [list(c) for c in CATEGORIES]
    opens = {'押金保证金': 10000, '老板往来': -5000, '借款': 50000, '股东投入': 200000}
    for c in C:
        if c[0] in opens:
            c[3] = opens[c[0]]
    if not clean:
        C += [['门店房租', '费用', '销售费用', None, '重复的'], ['乱写的类型', '杂项', None, None, None],
              ['错项目', '费用', '营业外收入', None, None], ['没项目的费用', '费用', None, None, None], ['收货款2', '收货款', None, 100, None]]
    L = [('门店', None), ('仓库', None)]
    P = [dict(code='BCD-566V5', name='对开门冰箱', cat='冰箱', brand='海信', unit='台', cost=3000, price=4299, warn=2, q1=2, q2=3),
         dict(code='BCD-603P60', name='十字门冰箱', cat='冰箱', brand='容声', unit='台', cost=2800, price=3999, q2=4, c0=2750),
         dict(code='75A50Q', name='75寸电视', cat='彩电', brand='海信', unit='台', cost=3500, price=4999, warn=1, q1=1, q2=2, v0=10400),
         dict(code='65D30S', name='65寸电视', cat='彩电', brand='海信', unit='台', cost=2200, price=2999),
         dict(code='WD100I3', name='滚筒洗衣机', cat='洗衣机', brand='海信', unit='台', cost=1800, price=2599, q1=3),
         dict(code='KFRD-120F1W', name='一级能效柜机', cat='空调', brand='海信', unit='套', cost=4500, price=6599, gb=0.2),
         dict(code='XQB100-V359D', name='波轮洗衣机', cat='洗衣机', brand='海信', unit='台', cost=1200, price=1699, stop='是'),
         dict(code='40E2S', name='40寸电视', cat='彩电', brand='海信', unit='台', price=1299),
         dict(code='HR-A02/样壳', name='空调样机', cat='空调', brand='海信', unit='台', cost=300, note='展示用'),
         dict(code='BD/BC-203', name='卧式冷柜', cat='冷柜', brand='海信', unit='台', cost=1300, price=1899, q2=2),
         dict(code='JSQ30-X', name='燃气热水器', cat='热水器', brand='美的', unit='台', cost=900, price=1399),
         dict(code='DSG-120', name='电视柜', cat='电视柜', brand='其他', unit='个', cost=500, price=899, q1=2),
         dict(code='98A5S', name='98寸电视', cat='彩电', brand='海信', unit='台', cost=11000, price=15999),
         None,
         dict(code='KFR-35G', name='挂机', cat='空调', brand='格力', unit='套', cost=2100, price=2999, q4=1, note='位置4没有名称')]
    if not clean:
        P += [dict(code='BCD-566V5', name='重复的型号'), dict(name='没有型号的商品', cost=10), dict(code='GREE*9', name='有星号'),
              dict(code='BAD-WARN', name='预警填错', warn='多'), dict(code='BAD-GB', name='国补比例填错', gb=1.5)]
    K = [dict(name='石化宾馆', kind='批发', phone='0952-1234567', addr='石嘴山市大武口区', open=3000),
         dict(name='新家装饰公司', kind='批发', open=-1000),
         dict(name='张先生', kind='零售', phone='13800000001'),
         dict(name='王女士', phone='13800000002')]
    if not clean:
        K += [dict(name='石化宾馆', kind='批发', note='重复的'), dict(addr='没有名称', open=50), dict(name='乱类型', kind='VIP')]
    G = [dict(name='海信代理商', contact='刘经理', phone='0952-7000001', open=20000),
         dict(name='容声代理', open=-2000),
         dict(name='格力专卖')]
    if not clean:
        G += [dict(name='海信代理商', open=1)]
    J = [dict(date=D(2025, 9, 28), sup='海信代理商', code='BCD-566V5', qty=1, note='开账以前'),
         dict(date=D(2025, 10, 3), sup='海信代理商', code='BCD-566V5', qty=5),
         dict(code='75A50Q', qty=3, price=3500),
         dict(code='WD100I3', qty=4, loc='门店'),
         dict(date=D(2025, 10, 8), sup='容声代理', code='BCD-603P60', qty=6, price=2750),
         dict(date=D(2025, 10, 15), sup='海信代理商', code='KFRD-120F1W', qty=4),
         dict(date=D(2025, 10, 20), sup='海信代理商', type='退货', code='75A50Q', qty=1, price=3600, note='屏幕坏'),
         dict(date=D(2025, 11, 2), sup='海信代理商', code='40E2S', qty=5, price=900),
         dict(date=D(2025, 11, 5), sup='容声代理', type='补差价', code='BCD-603P60', amt=300, note='涨价补差'),
         dict(date=D(2025, 11, 10), sup='海信代理商', type='补差价', code='65D30S', amt=100, note='还没进货'),
         dict(date=D(2025, 11, 12), sup='格力专卖', name='运费', amt=200, note='只记金额'),
         dict(date=D(2025, 12, 1), sup='海信代理商', code='65D30S', qty=6, price=2200),
         dict(code='98A5S', qty=2),
         dict(date=D(2025, 12, 5), sup='格力专卖', code='JSQ30-X', qty=3),
         dict(code='KFR-35G', qty=2, loc='门店'),
         dict(date=D(2025, 12, 10), sup='海信代理商', type='退款', amt=500, note='让价'),
         dict(date=D(2026, 1, 5), sup='容声代理', code='BCD-603P60', qty=4),
         dict(date=D(2026, 1, 20), sup='海信代理商', code='BCD-566V5', qty=4, price=3100),
         dict(date=D(2026, 2, 10), sup='新供应商', code='XQB100-V359D', qty=6, price=1200),
         dict(date=D(2026, 3, 5), sup='海信代理商', code='KFRD-120F1W', qty=2, price=4400)]
    if not clean:
        J += [dict(date='2026/3/32', sup='海信代理商', code='BCD-566V5', qty=1), dict(date=D(2026, 3, 6), sup='海信代理商', type='赠送', code='BCD-566V5', qty=1),
              dict(date=D(2026, 3, 7), sup='海信代理商', code='NOPE', qty=1, price=10), dict(date=D(2026, 3, 8), sup='海信代理商', code='BCD-566V5', qty='两'),
              dict(date=D(2026, 3, 9), sup='海信代理商', code='HR-A02/样壳', qty=1, price=None, note='没有单价'),
              dict(date=D(2026, 3, 10), sup='海信代理商', code='BCD-566V5', qty=1, loc='后仓')]
    X = [dict(date=D(2025, 9, 30), code='WD100I3', qty=1, note='开账以前'),
         dict(date=D(2025, 10, 5), code='BCD-566V5', qty=1, gb='是'),
         dict(code='WD100I3', qty=1),
         dict(date=D(2025, 10, 6), cust='张先生', code='75A50Q', qty=1, price=4899, gb='是'),
         dict(date=D(2025, 10, 10), cust='石化宾馆', code='BCD-603P60', qty=3, price=3600, loc='仓库'),
         dict(date=D(2025, 10, 18), code='KFRD-120F1W', qty=1, gb='是'),
         dict(date=D(2025, 10, 25), code='40E2S', qty=2, note='还没进货先卖'),
         dict(date=D(2025, 10, 28), type='退货', code='WD100I3', qty=1),
         dict(date=D(2025, 11, 3), cust='新家装饰公司', code='BCD-566V5', qty=2, price=4100, loc='仓库'),
         dict(date=D(2025, 11, 8), code='75A50Q', qty=1, gb='是', sub=700, note='补贴手改'),
         dict(date=D(2025, 11, 15), cust='王女士', code='KFRD-120F1W', qty=2, gb='是'),
         dict(date=D(2025, 11, 20), type='补差价', code='BCD-566V5', amt=100),
         dict(date=D(2025, 11, 25), cust='石化宾馆', type='退款', amt=200, note='让价'),
         dict(date=D(2025, 12, 2), code='65D30S', qty=2, note='门店还没调货'),
         dict(date=D(2025, 12, 8), code='98A5S', qty=1, gb='是', note='补贴封顶'),
         dict(date=D(2025, 12, 15), code='BD/BC-203', qty=1, loc='仓库'),
         dict(date=D(2026, 1, 10), code='BCD-566V5', qty=1, gb='是'),
         dict(code='BCD-603P60', qty=1),
         dict(date=D(2026, 1, 12), cust='张先生', code='JSQ30-X', qty=1),
         dict(date=D(2026, 1, 25), cust='石化宾馆', code='65D30S', qty=2, price=2700, loc='仓库'),
         dict(date=D(2026, 2, 14), code='KFRD-120F1W', qty=1, price=6299, gb='是'),
         dict(date=D(2026, 2, 20), code='DSG-120', qty=1),
         dict(date=D(2026, 3, 1), code='XQB100-V359D', qty=1),
         dict(date=D(2026, 3, 8), cust='路人甲', code='WD100I3', qty=1),
         dict(date=D(2026, 3, 15), cust='新家装饰公司', code='BCD-566V5', qty=1, price=4000),
         dict(date=D(2026, 3, 20), type='退货', code='KFRD-120F1W', qty=1, price=6299, gb='是', note='国补订单退货')]
    if not clean:
        X += [dict(date='3月21日', code='BCD-566V5', qty=1), dict(date=D(2026, 3, 22), type='换购', code='BCD-566V5', qty=1),
              dict(date=D(2026, 3, 23), code='NOPE', qty=1, price=1), dict(date=D(2026, 3, 24), code='BCD-566V5', qty=1, gb='否'),
              dict(date=D(2026, 3, 25), code='WD100I3', qty=1, gb='是', sub=9999), dict(date=D(2026, 3, 26), code='WD100I3', qty=1, loc='后仓'),
              dict(date=D(2026, 3, 27), code='WD100I3', qty=1, sub=100, note='没选国补')]
    T = [dict(date=D(2025, 10, 30), type='盘盈', code='WD100I3', qty=1),
         dict(date=D(2025, 11, 30), type='报损', code='BCD-566V5', qty=1, loc='仓库', note='运输压坏'),
         dict(date=D(2025, 12, 3), type='调拨', code='65D30S', qty=2, loc='仓库', loc2='门店'),
         dict(date=D(2025, 12, 31), type='盘亏', code='BD/BC-203', qty=1, loc='仓库'),
         dict(date=D(2026, 1, 31), type='盘盈', code='40E2S', qty=1, amt=850),
         dict(date=D(2026, 2, 28), type='调拨', code='BCD-566V5', qty=2, loc='仓库', loc2='门店')]
    for day, code, q in ((D(2025, 10, 16), 'KFRD-120F1W', 3), (D(2025, 11, 1), '75A50Q', 1), (D(2025, 11, 3), '40E2S', 3),   # 进货进仓库、
                         (D(2025, 12, 2), '98A5S', 1), (D(2025, 12, 6), 'JSQ30-X', 1), (D(2026, 1, 6), 'BCD-603P60', 2),       # 门店卖的先调过去
                         (D(2026, 2, 1), 'KFRD-120F1W', 1), (D(2026, 2, 11), 'XQB100-V359D', 1)):
        T.append(dict(date=day, type='调拨', code=code, qty=q, loc='仓库', loc2='门店'))
    if not clean:
        T += [dict(date=D(2026, 3, 1), code='WD100I3', qty=1), dict(date=D(2026, 3, 2), type='调拨', code='WD100I3', qty=1),
              dict(date=D(2026, 3, 3), type='调拨', code='WD100I3', qty=1, loc='门店', loc2='门店'),
              dict(date=D(2026, 3, 4), type='盘盈', code='WD100I3', qty=0), dict(date=D(2026, 3, 5), type='盘亏', code='NOPE', qty=1),
              dict(date=D(2026, 3, 6), type='盘亏', code='WD100I3', qty=1, amt=100, note='金额不算')]
    W = [dict(date=D(2025, 11, 30), type='返利抵货款', sup='海信代理商', amt=1500),
         dict(date=D(2025, 12, 31), type='价保补差', sup='容声代理', amt=300),
         dict(date=D(2026, 1, 15), type='销售折让', cust='石化宾馆', amt=100),
         dict(date=D(2026, 2, 28), type='坏账核销', cust=GB_PARTY, amt=200, note='国补驳回')]
    if not clean:
        W += [dict(date=D(2026, 3, 1), type='返利抵货款', cust='石化宾馆', amt=10), dict(date=D(2026, 3, 2), type='销售折让', cust='石化宾馆'),
              dict(date=D(2026, 3, 3), amt=5)]
    Z = [dict(date=D(2025, 9, 30), acct='现金', inc=100, memo='开账以前'),
         dict(date=D(2025, 10, 5), acct='国补个人实付85%', inc=3654.15, memo='冰箱国补 85%'),
         dict(date=D(2025, 10, 5), acct='现金', inc=2599, memo='洗衣机'),
         dict(date=D(2025, 10, 6), acct='国补个人实付85%', inc=4164.15, cus='张先生'),
         dict(date=D(2025, 10, 10), acct='公司对公账户', inc=5000, cus='石化宾馆'),
         dict(date=D(2025, 10, 12), acct='国补政府补贴15%', inc=1379.70, cus=GB_PARTY, memo='9 月国补到账'),
         dict(date=D(2025, 10, 15), acct='公司对公账户', out=20000, sup='海信代理商'),
         dict(date=D(2025, 10, 18), acct='国补个人实付85%', inc=5279.2),
         dict(date=D(2025, 10, 25), acct='公司微信', inc=2598),
         dict(date=D(2025, 10, 28), acct='现金', out=2599, cat='退客户款', memo='洗衣机退货'),
         dict(date=D(2025, 10, 31), acct='公司对公账户', out=8000, cat='门店房租'),
         dict(date=D(2025, 10, 31), acct='公司对公账户', out=6000, cat='工资社保'),
         dict(date=D(2025, 10, 31), acct='公司微信', out=35.5, cat='手续费'),
         dict(date=D(2025, 11, 1), acct='国补个人实付85%', out=13097.5, peer='公司对公账户', memo='转公户'),
         dict(date=D(2025, 11, 3), acct='公司对公账户', inc=8200, cus='新家装饰公司'),
         dict(date=D(2025, 11, 5), acct='现金', out=300, cat='送货安装费'),
         dict(date=D(2025, 11, 8), acct='国补个人实付85%', inc=4299),
         dict(date=D(2025, 11, 10), acct='公司对公账户', out=15000, sup='容声代理'),
         dict(date=D(2025, 11, 15), acct='公司微信', inc=10558.4, cus='王女士'),
         dict(date=D(2025, 11, 20), acct='现金', inc=100),
         dict(date=D(2025, 11, 25), acct='公司对公账户', out=200, cus='石化宾馆'),
         dict(date=D(2025, 11, 28), acct='国补政府补贴15%', inc=2000, cus=GB_PARTY),
         dict(date=D(2025, 11, 30), acct='现金', out=3000, peer='公司对公账户', memo='存现'),
         dict(date=D(2025, 12, 1), acct='公司对公账户', out=5000, cat='员工借支', obj='小王'),
         dict(date=D(2025, 12, 2), acct='公司微信', inc=5998),
         dict(date=D(2025, 12, 5), acct='公司对公账户', inc=30000, cat='借款', memo='银行贷款'),
         dict(date=D(2025, 12, 8), acct='国补个人实付85%', inc=13999),
         dict(date=D(2025, 12, 10), acct='公司对公账户', out=3600, cat='购置资产', memo='三轮车'),
         dict(date=D(2025, 12, 15), acct='老板个人卡', out=800, cat='水电物业', memo='老板垫付'),
         dict(date=D(2025, 12, 15), acct='现金', inc=1899),
         dict(date=D(2025, 12, 20), acct='公司对公账户', inc=100000, cat='股东投入'),
         dict(date=D(2025, 12, 31), acct='公司对公账户', out=1200, cat='税费'),
         dict(date=D(2026, 1, 5), acct='公司对公账户', inc=600, cat='厂家返利'),
         dict(date=D(2026, 1, 10), acct='国补个人实付85%', inc=3654.15),
         dict(date=D(2026, 1, 10), acct='公司微信', inc=3999),
         dict(date=D(2026, 1, 12), acct='公司微信', inc=1399, cus='张先生'),
         dict(date=D(2026, 1, 15), acct='公司对公账户', out=2000, cat='股东取款'),
         dict(date=D(2026, 1, 20), acct='公司对公账户', inc=50, cat='利息收入'),
         dict(date=D(2026, 1, 28), acct='公司对公账户', inc=5400, cus='石化宾馆'),
         dict(date=D(2026, 2, 1), acct='公司对公账户', out=10000, cat='借款', memo='还一部分'),
         dict(date=D(2026, 2, 5), acct='现金', inc=120, cat='旧机回收'),
         dict(date=D(2026, 2, 10), acct='公司对公账户', out=8000, cat='门店房租'),
         dict(date=D(2026, 2, 14), acct='国补个人实付85%', inc=5039.2),
         dict(date=D(2026, 2, 20), acct='现金', inc=899),
         dict(date=D(2026, 3, 1), acct='公司微信', inc=2000, cat='员工借支', obj='小王', memo='还借支'),
         dict(date=D(2026, 3, 1), acct='现金', inc=1699),
         dict(date=D(2026, 3, 8), acct='现金', inc=2599, cus='路人甲'),
         dict(date=D(2026, 3, 10), acct='公司对公账户', inc=500, cat='处置资产收入', memo='旧展柜卖掉'),
         dict(date=D(2026, 3, 15), acct='公司对公账户', out=6000, sup='新供应商'),
         dict(date=D(2026, 3, 18), acct='公司对公账户', inc=4000, cus='新家装饰公司'),
         dict(date=D(2026, 3, 20), acct='国补个人实付85%', out=5039.2, cat='退客户款', memo='国补订单退货'),
         dict(date=D(2026, 3, 25), acct='现金', out=100, cat='罚款滞纳金'),
         dict(date=D(2026, 3, 31), acct='公司对公账户', out=50, cat='所得税')]
    if not clean:
        Z += [dict(acct='现金', inc=1, memo='没日期'), dict(date=D(2026, 3, 26), acct='银行卡', inc=1),
              dict(date=D(2026, 3, 26), acct='现金', inc=1, out=1), dict(date=D(2026, 3, 26), acct='现金', memo='没金额'),
              dict(date=D(2026, 3, 26), acct='现金', out=1, peer='银行卡'), dict(date=D(2026, 3, 26), acct='现金', out=1, peer='现金'),
              dict(date=D(2026, 3, 26), acct='现金', out=7, memo='没类别'), dict(date=D(2026, 3, 26), acct='现金', out=8, cat='不存在的类别'),
              dict(date=D(2026, 3, 26), acct='现金', out=9, cat='付货款'), dict(date=D(2026, 3, 26), acct='现金', inc=3, cus='张先生', sup='格力专卖'),
              dict(date=D(2026, 3, 26), acct='现金', out=4, cat='内部转账'), dict(date=D(2026, 3, 26), acct='现金', out=5, peer='公司微信', cat='办公费'),
              dict(date=D(2026, 3, 26), acct='现金', inc=6, cus='不认识的人'), dict(date=D(2026, 3, 26), acct='现金', inc='十', memo='文字金额'),
              dict(date=D(2026, 3, 26), acct='现金', out=11, cus='张先生', cat='办公费')]
    F = [dict(name='送货车', kind='车辆', date=D(2025, 3, 15), cost=60000),
         dict(name='电脑收银机', kind='电子设备', date=D(2025, 11, 20), cost=4800, life=36),
         dict(name='三轮车', kind='车辆', date=D(2025, 12, 10), cost=3600),
         dict(name='旧展柜', kind='门店装修设备', date=D(2024, 1, 1), cost=5000, pre=3000, dd=D(2026, 3, 10))]
    if not clean:
        F += [dict(name='没原值', date=D(2025, 12, 1)), dict(name='残值率错', date=D(2025, 12, 1), cost=100, salv=1.5),
              dict(name='处置太早', date=D(2025, 12, 1), cost=100, dd=D(2025, 11, 1))]
    return dict(S=S, A=A, C=C, L=L, P=P, K=K, G=G, J=J, X=X, T=T, W=W, Z=Z, F=F)


def fill_entry(d):
    def f(wb):
        ws = wb[JC]
        for k, v in d['S'].items():
            ws[f'B{SET[k]}'] = v
        for i in range(N_ACC):
            row = d['A'][i] if i < len(d['A']) else (None,) * 5
            for k, v in zip(('name', 'type', 'open', 'no', 'note'), row):
                ws[f'{ACCc[k]}{ACC0 + i}'] = v
        for i in range(N_CAT):
            row = d['C'][i] if i < len(d['C']) else (None,) * 5
            for k, v in zip(('name', 'type', 'item', 'open', 'note'), row):
                ws[f'{CATc[k]}{CAT0 + i}'] = v
        for i in range(N_LOC):
            row = d['L'][i] if i < len(d['L']) else (None, None)
            ws[f'{LOCc["name"]}{LOC0 + i}'] = row[0]
            ws[f'{LOCc["note"]}{LOC0 + i}'] = row[1]
        ws = wb[SP]
        for i, p in enumerate(d['P']):
            if not p:
                continue
            r = R0 + i
            for k, v in p.items():
                ws[f'{SPc[k]}{r}'] = v
        ws = wb[KH]
        from presets98 import CUSTOMERS
        rows = [dict(zip(['name', 'kind', 'phone', 'addr', 'open', 'note'], c)) for c in CUSTOMERS] + list(d['K'])
        for i, p in enumerate(rows):
            for k, v in p.items():
                if v is not None:
                    ws[f'{KHc[k]}{R0 + i}'] = v
        ws = wb[GY]
        for i, p in enumerate(d['G']):
            for k, v in p.items():
                ws[f'{GYc[k]}{R0 + i}'] = v
        for sheet, C, key in ((JH, JHc, 'J'), (XS, XSc, 'X'), (TZ, TZc, 'T'), (WT, WTc, 'W'), (ZJ, ZJc, 'Z'), (FA, FAc, 'F')):
            ws = wb[sheet]
            for i, row in enumerate(d[key]):
                for k, v in row.items():
                    ws[f'{C[k]}{R0 + i}'] = v
    return f
