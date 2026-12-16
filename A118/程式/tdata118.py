"""A118 test book: the small demo (demo118.make(small=True)) plus rows filled in wrong (each should show its 问题提示 and not count,
or count with a 注意) and a few odd-but-right ones (收款 by plate only, transfers recorded on two rows, a re-pasted export batch).
make(clean=True) leaves the wrong rows out."""
import datetime as dt
import copy
import demo118
from layout118 import XS_HEADERS, CG_HEADERS, LL_HEADERS

D = dt.date


def make(clean=False):
    b = copy.deepcopy(demo118.make(small=True))
    if clean:
        return b
    # 往来单位：名称重复、通配符、期初管理费填给不是保险公司的
    b['parties'] = b['parties'] + [dict(name='鸿运物流', type='客户', note='重复的'), dict(name='A*汽配', type='供应商'),
                                   dict(name='宏达修理厂', type='挂靠修理厂', m0=100, ar0=500, ap0=200)]
    b['accounts'] = b['accounts'] + [dict(name='现金', type='现金', open=10)]
    b['employees'] = b['employees'] + [dict(name='临时工甲', post='搬运', base=3000)]
    b['loans'] = b['loans'] + [dict(id='XX-01', lender='工行设备贷', n=12, rate=0.05)]
    b['cars'] = b['cars'] + [dict(plate='桂A·H6608', unit='鸿运物流'), dict(plate='桂A·Z0001', unit='不存在的单位')]
    cash = b['cash']
    cash += [
        dict(memo='忘了写日期', cat='支-耗材', out=50, acct='现金'),
        dict(date=D(2026, 7, 5), memo='账户写错', cat='支-耗材', out=60, acct='农行卡'),
        dict(date=D(2026, 7, 6), memo='收支都填', cat='收-洗车', inc=80, out=80, acct='现金'),
        dict(date=D(2026, 7, 7), memo='类别乱写', cat='支-乱填', out=120, acct='交行对公'),
        dict(date=D(2026, 7, 8), memo='付货款没写单位', cat='支-应付配件款', out=900, acct='交行对公'),
        dict(date=D(2026, 7, 9), memo='收修车款没写单位', cat='收-维修收入', inc=230, acct='微信收款'),
        dict(date=D(2026, 7, 10), memo='收鸿运车款（只写车牌）', inc=540, acct='交行对公', ref='桂A·H6611', cat='收-维修回款'),
        dict(date=D(2026, 7, 11), memo='转建行（转出）', cat='内部调账', out=1000, acct='交行对公'),
        dict(date=D(2026, 7, 11), memo='转建行（转入）', cat='内部调账', inc=800, acct='建行对公'),
        dict(date=D(2026, 7, 12), memo='对方账户跟自己一样', cat='内部调账', out=100, acct='现金', peer='现金'),
        dict(date=D(2026, 7, 15), memo='还贷款号写错', cat='支-还贷款', out=500, acct='交行对公', ref='GH-9999'),
        dict(date=D(2026, 7, 16), memo='管理费单位不对', cat='收-保险管理费', inc=150, acct='交行对公', party='鸿运物流', ref='桂A·H6608'),
        dict(date=D(2026, 5, 20), memo='开账以前的', cat='支-耗材', out=70, acct='现金'),
        dict(date='2026-07-05', memo='日期是文字', cat='支-耗材', out=40, acct='现金'),
        dict(date=D(2026, 7, 17), memo='发临时工工资', cat='支-工资社保', out=300, acct='现金', party='张三'),
        dict(date=D(2026, 7, 18), memo='耗材带优惠', cat='支-耗材', out=88, acct='现金', disc=2),
        dict(date=D(2026, 7, 19), memo='收宏达点位', inc=300, acct='微信收款', party='宏达修理厂'),
        dict(date=D(2026, 7, 20), memo='往来单位不在表里', cat='支-办公费用', out=35, acct='备用金-前台', party='某文具店'),
        dict(date=D(2026, 7, 21), memo='对方账户写错', cat='内部调账', out=200, acct='交行对公', peer='邮政卡'),
        dict(date=D(2026, 7, 22), memo='收款写了往来单位但不在表', cat='收-维修收入', inc=99, acct='现金', party='某车主'),
        dict(date=D(2026, 7, 23), memo='还款记成收入', cat='支-还贷款', inc=100, acct='交行对公', ref='GH-2025-01'),
        dict(date=D(2026, 8, 2), memo='施救费车牌对不上接车', cat='支-背车费', out=60, acct='现金', ref='桂A·H6608'),
        dict(date=D(2026, 8, 28), memo='客户返点（填维修单号）', cat='支-业务费', out=25, acct='现金', ref='A260826009'),
        dict(date=D(2026, 8, 10), memo='拖车费（接车日期以前很久）', cat='支-背车费', out=30, acct='现金', ref='桂AMR001'),
        dict(date=D(2026, 8, 20), memo='人保赔款（只写单号）', inc=1000, acct='交行对公', cat='收-维修收入', ref='A260811001'),
    ]
    b['ys'] = (b.get('ys') or []) + [
        dict(date=D(2026, 7, 31), kind='应付', party='兴旺外修', cat='支-外修费', amt=620, ref='桂A·H6611', memo='7月外修'),
        dict(date=D(2026, 8, 30), kind='应收', party='鸿运物流', cat='收-代办年检', amt=320, memo='代办年检'),
        dict(date=D(2026, 8, 10), kind='应收', party='鸿运物流', cat='收-维修收入', amt=100, memo='类别不是损益'),
        dict(date=D(2026, 8, 11), kind='应付', party='没有这家', cat='支-外修费', amt=100, memo='单位不在'),
        dict(date=D(2026, 8, 12), kind='应付', party='兴旺外修', cat='支-外修费', amt=-5, memo='负数'),
        dict(date=D(2026, 8, 13), kind='应收', party='宏达修理厂', cat='支-外修费', amt=50, memo='应收选了费用'),
        dict(date=D(2026, 8, 14), kind='应付', party='兴旺外修', cat='收-洗车', amt=20, due='下个月', memo='应付选了收入'),
        dict(date=D(2026, 8, 27), kind='应付', party='安驰拖车', cat='支-背车费', amt=40, ref='桂APY002', memo='拖车费（月底一起付）'),
    ]
    # 汽修导入：整批重贴一次（不算）、一张单金额改过、开账以前的单、对照里没有的修理类别、付款方填错的
    xs = b['xs']
    first_orders = [r for r in xs if isinstance(r, dict) and isinstance(r['v'][3], str) and r['v'][3].startswith('A2606')][:3]
    xs.append(dict(v=list(XS_HEADERS), batch='6月重贴'))
    for r in first_orders:
        xs.append(dict(v=list(r['v']), batch='6月重贴'))
    changed = list(first_orders[0]['v'])
    changed[23] = changed[23] + 10
    xs.append(dict(v=changed, batch='6月重贴'))
    xs.append(dict(v=['合计:', None, None, '4项'] + [None] * 20, batch='6月重贴'))
    xs.append(dict(v=list(XS_HEADERS), batch='补录'))
    xs.append(dict(v=[D(2026, 5, 20), D(2026, 5, 18), D(2026, 5, 20), 'A260520009', '老客户', '桂AOLD01', '大众朗逸', None, '维修', '换刹车片', 120,
                      120, None, None, None, None, None, None, 0, None, 0, 1, 0, 120], batch='补录'))
    xs.append(dict(v=[D(2026, 8, 26), D(2026, 8, 26), D(2026, 8, 26), 'A260826009', '车主甲', '桂AMR001', '本田雅阁', None, '美容装潢', '打蜡',
                      260, 260, None, None, None, None, None, None, 0, None, 0, 1, 0, 260], batch='补录'))
    xs.append(dict(v=[D(2026, 8, 27), D(2026, 8, 25), D(2026, 8, 27), 'A260827009', '车主乙', '桂APY002', '丰田卡罗拉', None, '事故', '前杠喷漆',
                      900, 900, None, None, '前杠', 1, '个', 1200, 1200, None, 0, 1, 0, 2100], batch='补录'))
    xs.append(dict(v=[None, '完工日期没填', None, 'A260828009', '车主丙', '桂ANF003'] + [None] * 18, batch='补录'))
    # 修理类别没写的单：按维修算（有注意）；后来重贴的那批写了也不算（重贴的行不算钱：要改就在原来那一行补上修理类别）
    nocat = [D(2026, 8, 29), D(2026, 8, 29), D(2026, 8, 29), 'A260829009', '车主丁', '桂ANC004', '五菱宏光', None, None, '换机油', 80, 80,
             None, None, '机油', 1, '桶', 150, 150, None, 0, 1, 0, 230]
    xs.append(dict(v=list(nocat), batch='补录'))
    xs.append(dict(v=['合计:', None, None, '6项'] + [None] * 20, batch='补录'))
    again = list(nocat)
    again[8] = '保养'
    xs.append(dict(v=again, batch='补录重贴'))
    # 同一台车同一天接车、两张单（第二张单号填在【维修单补充】）
    xs.append(dict(v=[D(2026, 8, 30), D(2026, 8, 25), D(2026, 8, 30), 'A260830009', '车主乙', '桂APY002', '丰田卡罗拉', None, '维修', '换轮胎',
                      100, 100, None, None, '轮胎', 2, '条', 400, 800, None, 0, 1, 0, 900], batch='补录重贴'))
    cg = b['cg']
    cg.append(dict(v=list(CG_HEADERS), batch='补'))
    cg.append(dict(v=['AJH2608299999', None, D(2026, 8, 29), '路边汽配', None, None, 'X1', '螺丝', '螺丝', None, None, '配件仓库', 10, '个', 2, 20,
                      None, 0, None, 20, None, 0], batch='补'))
    cg.append(dict(v=['AJH2608299998', None, D(2026, 8, 29), '恒通汽配', None, None, 'X2', '赠品', '赠品', None, None, '临时仓', 1, '个', 0, 0, None,
                      0, None, 0, None, 0], batch='补'))
    ll = b['ll']
    ll.append(dict(v=list(LL_HEADERS), batch='补'))
    ll.append(dict(v=['林', D(2026, 8, 27), None, '桂APY002', None, 'BXG-F', '前保险杠', None, None, 1, None, None, None, 0, 0, None, None, None,
                      1200, 1200, None, '钣喷组', None], batch='补'))
    ll.append(dict(v=['林', D(2026, 8, 28), None, None, None, 'JY-4L', '美孚机油4L', None, None, 1, None, None, None, 150, 150, None, None, None,
                      268, 118, None, '机修1组', None], batch='补'))
    dup = [r for r in ll if isinstance(r, dict) and r['v'][0] not in (None, '领料员') and r['v'][1] is not None][:2]
    for r in dup:
        ll.append(dict(v=list(r['v']), batch='补'))
    b['bl'] = b['bl'] + [dict(date=D(2026, 8, 20), kind='盘亏', amt=-30, reason='负数'),
                         dict(date=D(2026, 8, 21), kind='补录入库', item='机油', amt=200),
                         dict(date=D(2026, 8, 22), kind='其他调整', amt=-45)]
    wb = b['wb']
    wb += [dict(rd=D(2026, 8, 25), plate='桂APY002', emp='陈伟', payer='不存在的保险', reb=30),
           dict(rd=D(2026, 8, 25), plate='桂APY002', emp='王强'),
           dict(rd=D(2026, 8, 20), plate='桂ANONE1', emp='王强'),
           dict(rd=D(2026, 8, 24), plate='桂AMR001', emp='刘建华', btype='保养', rate='6%'),
           dict(rd=D(2026, 8, 1), plate='桂A·H6611', emp='某外勤'),
           dict(rd=D(2026, 8, 25), plate='桂APY002', doc='A260830009', emp='陈伟')]
    b['gz'] = b['gz'] + [dict(month=D(2026, 8, 15), name='王强', other=100),
                         dict(month=D(2026, 8, 1), name='不认识的人', other=100),
                         dict(month=D(2026, 8, 1), name='赵小军', post='管理', other=50)]
    return b
