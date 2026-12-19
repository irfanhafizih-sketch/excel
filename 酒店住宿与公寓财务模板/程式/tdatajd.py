"""Test data for the 酒店公寓 books: the small demo book plus, on every sheet, rows typed wrong in every way the 问题提示 checks
(red: the row does not count; 注意: it counts) and rows that are unusual but right (钟点房、团队订单不填房号、手改的房费佣金、提前退租、
年付、开账前的资产和处置、手工凭证…). add_bad(book) -> book; variant(book) -> book with other settings."""
import copy
import datetime as dt
import layoutjd as L

D = dt.date


def add_bad(book):
    b = copy.deepcopy(book)
    # ---------------------------------------------------------------- 主档
    b['accounts'] = b['accounts'] + [('公司银行', '银行', 100, '重复'), ('卡*一', '银行', None, None), (' 备用金', '现金', 50, None),
                                      ('信用卡', '信用卡', None, None), ('零钱', '现金', 'abc', None), (None, '现金', 10, None),
                                      ('员工代收', '其他', 0, None)]
    cats = list(b['categories'])
    cats += [('布草洗涤', '费用', None, '主营业务成本', None, '重复'), ('杂费', None, None, None, None, None),
             ('赔偿', '其他', None, None, None, None), ('广告费', '费用', None, None, None, None),
             ('洗衣收入', '收入', '酒店', '管理费用', None, None), ('外包', '费用', '酒店', '主营业务收入', None, None),
             ('停车费', '收入', '后勤', '其他业务收入', None, None), ('押金2', '押金', None, '管理费用', None, None),
             ('网费', '费用', None, '管理费用', '乱写的项目', None), (None, '费用', None, None, None, '没名字'),
             ('前台*', '收款', None, None, None, None), ('公寓保洁', '费用', '公寓', '主营业务成本', None, '只给公寓')]
    b['categories'] = cats
    b['rooms'] = b['rooms'] + [dict(no='201', seg='酒店', rate=1), dict(no='B01', seg='公共'), dict(no='B02', seg='写字楼'),
                               dict(no='B03', seg='酒店', rate='贵'), dict(no='B04', seg='酒店', start='明年'),
                               dict(no='B05', seg='酒店', type='大床房', rate=200, start=D(2026, 10, 1), stop=D(2026, 9, 1)),
                               dict(seg='酒店', rate=200), dict(no='B06', seg='酒店', type='大床房', start=D(2026, 9, 16)),
                               dict(no='B07', seg='酒店', type='特价房', rate=150, stop=D(2026, 10, 11)),
                               dict(no='A301', seg='公寓', type='一室一厅', rate=160)]
    b['units'] = b['units'] + [dict(name='携程', type='渠道', comm=0.15), dict(name='同程', type='平台'), dict(name='去哪儿', type='渠道'),
                               dict(name='旅行社A', type='客户', comm=0.05), dict(name='会议公司', type='客户', ar0=1000, ap0=200),
                               dict(name='张老板', type='其他', days='三十'), dict(name='途牛', type='渠道', comm='高'),
                               dict(name='租客甲', type='租客', dep0=1000), dict(name='租客乙', type='租客', dep0=5000), dict(name='租客丙', type='租客', dep0=1000), dict(name='旅行社B', type='客户', days=20, ar0=3000),
                               dict(type='客户', note='没名字')]
    b['employees'] = b['employees'] + [dict(name='刘强', seg='酒店', base=1), dict(name='赵六', seg='后勤', base=3000),
                                       dict(name='钱七', seg='公寓', to='财务费用', base=3000), dict(name='孙八', seg='公寓', base='三千'),
                                       dict(name='周九', seg='酒店', base=3200, join='去年'), dict(name='吴十', base=3000, w0=1500)]
    b['opening'] = b['opening'] + [dict(item='应收账款', amt=100), dict(item=L.QC_ITEMS[3][0], amt='五千'),
                                   dict(item='短期借款（没有往来单位的）', amt=-200), dict(amt=50),
                                   dict(item=L.QC_ITEMS[3][0], amt=6000),
                                   dict(item='其他应收（没有往来单位的）', amt=1200), dict(item='短期借款（没有往来单位的）', amt=50000),
                                   dict(item='应交税费（开账时没交的）', amt=3000)]
    # ---------------------------------------------------------------- 资金台账
    z = b['zj']
    d9, d10 = D(2026, 9, 20), D(2026, 10, 18)
    z += [dict(date='2026-13-45', memo='日期写错', cat='收房费', acct='前台现金', inc=100),
          dict(memo='没日期', cat='收房费', acct='前台现金', inc=100),
          dict(date=D(2026, 8, 15), memo='开账前', cat='收房费', acct='前台现金', inc=100),
          dict(date=D(2028, 12, 1), memo='太晚', cat='收房费', acct='前台现金', inc=100),
          dict(date=d9, memo='没账户', cat='收房费', inc=100),
          dict(date=d9, memo='账户不对', cat='收房费', acct='农行', inc=100),
          dict(date=d9, memo='没金额', cat='收房费', acct='前台现金'),
          dict(date=d9, memo='金额文字', cat='收房费', acct='前台现金', inc='一百'),
          dict(date=d9, memo='负数', cat='收房费', acct='前台现金', inc=-100),
          dict(date=d9, memo='两个都填', cat='收房费', acct='前台现金', inc=100, out=50),
          dict(date=d9, memo='零', cat='收房费', acct='前台现金', inc=0),
          dict(date=d9, memo='没类别', acct='前台现金', inc=88),
          dict(date=d9, memo='类别不对', cat='乱写', acct='前台现金', inc=66),
          dict(date=d9, memo='重复的类别', cat='杂费', acct='前台现金', out=20),
          dict(date=d9, memo='付款没单位', cat='付供应商款', acct='公司银行', out=500),
          dict(date=d9, memo='单位不对', cat='付供应商款', party='不存在的公司', acct='公司银行', out=300),
          dict(date=d9, memo='单位那一行有问题', cat='收房费', party='同程', acct='公司银行', inc=300),
          dict(date=d9, memo='发工资没员工', cat='发工资', acct='公司银行', out=1000),
          dict(date=d9, memo='员工不对', cat='发工资', emp='不存在', acct='公司银行', out=1000),
          dict(date=d9, memo='转账没对方', cat='内部转账', acct='微信收款', out=200),
          dict(date=d9, memo='对方不对', cat='内部转账', acct='微信收款', peer='农行', out=200),
          dict(date=d9, memo='对方一样', cat='内部转账', acct='微信收款', peer='微信收款', out=200),
          dict(date=d9, memo='业态不对', cat='其他费用', seg='后勤', acct='前台现金', out=30),
          dict(date=d9, memo='押金单号找不到', cat='押金', party='散客', ref='ZS990101-999', acct='前台现金', inc=200),
          dict(date=d10, memo='收的是别人的单', cat='收房费', party='携程', ref='GY260915-A102', acct='公司银行', inc=150),
          dict(date=d10, memo='费用填了单号', cat='其他费用', ref='GY260915-A102', acct='前台现金', out=20),
          dict(date=d10, memo='收款的单位是供应商', cat='收房费', party='洁丽布草洗涤厂', acct='公司银行', inc=80),
          dict(date=d10, memo='付款给客户', cat='付供应商款', party='华信科技有限公司', acct='公司银行', out=60),
          dict(date=d10, memo='对方账户填在费用', cat='其他费用', peer='公司银行', acct='前台现金', out=15),
          dict(date=d10, memo='员工填在费用', cat='其他费用', emp='刘强', acct='前台现金', out=15),
          dict(date=d10, memo='前台现金花多了', cat='维修保养', acct='前台现金', out=9000),
          dict(date=d10, memo='老板个人卡付的', cat='维修保养', acct='老板个人卡', out=1200, seg='公寓'),
          dict(date=d10, memo='没填单位的押金', cat='押金', acct='前台现金', inc=300),
          dict(date=d10, memo='王磊房租（淡绿单号）', cat='收租金', party='王磊', acct='公司银行', inc=500),
          dict(date=d10, memo='王磊押金指定合同', cat='押金', party='王磊', ref='GY260301-A101', acct='公司银行', inc=100),
          dict(date=d10, memo='股东借给公司', cat='借款', party='农商银行', acct='公司银行', inc=50000),
          dict(date=d10, memo='还借款', cat='借款', party='农商银行', acct='公司银行', out=10000),
          dict(date=d10, memo='股东投入', cat='股东投入', acct='公司银行', inc=20000),
          dict(date=d10, memo='老板取款', cat='股东取款', acct='公司银行', out=5000),
          dict(date=d10, memo='员工借支', cat='员工借支', party='农商银行', acct='前台现金', out=200),
          dict(date=d10, memo='买的设备（没登记供应商）', cat='付装修设备款', acct='公司银行', out=3000),
          dict(date=d10, memo='卖旧家具', cat='处置资产收入', acct='前台现金', inc=500, seg='酒店'),
          dict(date=d10, memo='利息', cat='利息收入', acct='公司银行', inc=12.5),
          dict(date=d10, memo='网费（现金流量项目不对的类别）', cat='网费', acct='公司银行', out=99),
          dict(date=d10, memo='公寓保洁', cat='公寓保洁', acct='公司银行', out=400),
          dict(date=d10, memo='转账', cat='内部转账', acct='公司银行', peer='前台现金', out=2000),
          dict(date=D(2026, 10, 31), memo='类别在名称里有*', cat='前台*', party='散客', acct='前台现金', inc=10),
          None,
          dict(date=D(2026, 10, 30), memo='空行下面一行', cat='收房费', party='旅行社B', acct='公司银行', inc=1000)]
    # ---------------------------------------------------------------- 住宿登记
    s = b['zs']
    s += [dict(din='9月20', dout=D(2026, 9, 21), room='201', guest='甲'),
          dict(dout=D(2026, 9, 21), room='201', guest='没入住日期'),
          dict(din=D(2026, 9, 20), dout='明天', room='201', guest='离店写错'),
          dict(din=D(2026, 9, 20), room='201', guest='没离店'),
          dict(din=D(2026, 9, 22), dout=D(2026, 9, 20), room='201', guest='倒过来'),
          dict(din=D(2026, 8, 10), dout=D(2026, 8, 12), room='201', guest='开账前'),
          dict(din=D(2028, 12, 1), dout=D(2028, 12, 3), room='201', guest='太晚'),
          dict(din=D(2026, 9, 23), dout=D(2026, 9, 24), room='999', guest='房号不对'),
          dict(din=D(2026, 9, 23), dout=D(2026, 9, 24), room='202', seg='公共', guest='业态公共'),
          dict(din=D(2026, 9, 23), dout=D(2026, 9, 24), room='202', rooms=0, guest='间数 0'),
          dict(din=D(2026, 9, 23), dout=D(2026, 9, 24), room='202', party='不存在', guest='单位不对'),
          dict(din=D(2026, 9, 23), dout=D(2026, 9, 24), room='B07', guest='没有门市价', rate=None),
          dict(din=D(2026, 9, 25), dout=D(2026, 9, 26), room='202', fee=-100, guest='负房费'),
          dict(din=D(2026, 9, 25), dout=D(2026, 9, 26), room='203', party='洁丽布草洗涤厂', guest='供应商住'),
          dict(din=D(2026, 9, 25), dout=D(2026, 9, 26), room='210', oth='加床', guest='其他消费文字'),
          dict(din=D(2026, 9, 25), dout=D(2026, 9, 26), room='211', oth=-20, guest='其他消费负数'),
          dict(din=D(2026, 9, 25), dout=D(2026, 9, 26), room='301', party='携程', comm=-5, guest='佣金负数'),
          dict(din=D(2026, 9, 25), dout=D(2026, 9, 26), room='302', state='退房', guest='状态不对'),
          dict(din=D(2026, 9, 27), dout=D(2026, 9, 28), room='305', no='', guest='没订单号'),
          dict(din=D(2026, 9, 27), dout=D(2026, 9, 28), room='202', no='ZS260901-201', guest='订单号重复'),
          dict(din=D(2026, 9, 27), dout=D(2026, 9, 28), room='210', comm=30, guest='散客填了佣金'),
          dict(din=D(2026, 8, 30), dout=D(2026, 9, 3), room='A202', guest='开账前入住', party='美团'),
          dict(din=D(2026, 9, 1), dout=D(2026, 10, 15), room='A107', guest='长住', seg='公寓'),
          dict(din=D(2026, 9, 2), dout=D(2026, 9, 4), room='201', guest='同一个房间重叠'),
          dict(din=D(2026, 10, 2), dout=D(2026, 10, 3), room='201', seg='公寓', guest='业态跟房间不一样'),
          dict(din=D(2026, 10, 3), dout=D(2026, 10, 4), room='202', fee=0, guest='免费房'),
          dict(din=D(2026, 10, 5), dout=D(2026, 10, 7), room='211', state='取消', guest='取消了'),
          dict(din=D(2026, 10, 8), dout=D(2026, 10, 10), rooms=3, party='江城建设集团', rate=220, guest='团队三间'),
          dict(din=D(2026, 10, 8), dout=D(2026, 10, 9), rooms=2, party='华信科技有限公司', rate=230, guest='团队两间'),
          dict(din=D(2026, 10, 11), dout=D(2026, 10, 14), room='302', party='携程', rate=330, fee=950, comm=100, guest='手改房费佣金'),
          dict(din=D(2026, 10, 12), dout=D(2026, 10, 12), room='305', fee=150, guest='钟点房手填'),
          dict(din=D(2026, 10, 15), dout=D(2026, 10, 18), room='A102', party='王磊', guest='租客短住', oth=60),
          dict(din=D(2026, 10, 20), dout=D(2026, 11, 3), room='B06', party='旅行社B', rate=200, guest='跨月'),
          dict(din=D(2026, 10, 28), dout=D(2026, 10, 30), room='A301', party='去哪儿', guest='渠道没佣金率'),
          dict(din=D(2026, 10, 1), dout=D(2026, 10, 2), room='B05', guest='停用的房'),
          dict(din=D(2026, 10, 25), dout=D(2026, 10, 28), room='B07', rate=150, guest='停用当天还住'),
          dict(din=D(2026, 10, 29), dout=D(2026, 11, 1), room=201, guest='房号是数字'),
          dict(din=D(2026, 10, 30), dout=D(2026, 10, 31), room='210', rooms='两间', guest='间数文字')]
    # ---------------------------------------------------------------- 公寓租约
    g = b['gy']
    g += [dict(room='A107', start=D(2026, 9, 1), end=D(2027, 8, 31)),
          dict(tenant='不存在', room='A107', start=D(2026, 9, 1), end=D(2027, 8, 31)),
          dict(tenant='租客甲', start=D(2026, 9, 1), end=D(2027, 8, 31)),
          dict(tenant='租客甲', room='Z9', start=D(2026, 9, 1), end=D(2027, 8, 31)),
          dict(tenant='租客甲', room='A107', start='九月', end=D(2027, 8, 31)),
          dict(tenant='租客甲', room='A107', end=D(2027, 8, 31)),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 1), end='明年'),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 1)),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 1), end=D(2026, 8, 1)),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 1), end=D(2027, 8, 31), out='走了'),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 1), end=D(2027, 8, 31), out=D(2026, 8, 20)),
          dict(tenant='租客甲', room='A107', start=D(2025, 1, 1), end=D(2025, 12, 31)),
          dict(tenant='租客甲', room='A107', start=D(2029, 1, 1), end=D(2029, 12, 31)),
          dict(tenant='租客甲', room='B06', start=D(2026, 9, 1), end=D(2027, 8, 31), rent=3000),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 1), end=D(2027, 8, 31), rent=0),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 1), end=D(2027, 8, 31), cycle='两月付'),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 1), end=D(2027, 8, 31), depo=-100),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 1), end=D(2027, 8, 31), no=''),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 1), end=D(2027, 8, 31), no='GY260915-A102'),
          dict(tenant='洁丽布草洗涤厂', room='A107', start=D(2026, 9, 1), end=D(2027, 8, 31)),
          dict(tenant='旅行社B', room='A301', start=D(2026, 9, 10), end=D(2027, 3, 9), cycle='半年付', depo=1600),
          dict(tenant='租客甲', room='A107', start=D(2026, 9, 5), end=D(2026, 10, 31), out=D(2026, 12, 1), depo=1000),
          dict(tenant='租客甲', room='A101', start=D(2026, 9, 15), end=D(2027, 9, 14), rent=2600, cycle='年付'),
          dict(tenant='租客甲', room='201', start=D(2026, 10, 1), end=D(2027, 9, 30), rent=4000),
          dict(tenant='周婷', room='A102', start=D(2026, 10, 21), end=D(2026, 10, 31), rent=1200, note='短租十天'),
          # 开账时的押金（往来单位期初押金）分到开账以前起租的合同：乙 5000＝2000＋最后一份拿 3000；丙 1000＝没约定押金的 0、1000、最后一份 0
          dict(no='GY-乙1', tenant='租客乙', room='A202', start=D(2026, 6, 1), end=D(2027, 5, 31), depo=2000),
          dict(no='GY-乙2', tenant='租客乙', room='A101', start=D(2026, 7, 1), end=D(2027, 6, 30), depo=2000),
          dict(no='GY-乙3', tenant='租客乙', room='A102', start=D(2026, 10, 1), end=D(2027, 9, 30), depo=1000),
          dict(no='GY-丙1', tenant='租客丙', room='A107', start=D(2026, 5, 1), end=D(2027, 4, 30)),
          dict(no='GY-丙2', tenant='租客丙', room='A202', start=D(2026, 5, 1), end=D(2027, 4, 30), depo=2000),
          dict(no='GY-丙3', tenant='租客丙', room='A101', start=D(2026, 8, 1), end=D(2027, 7, 31), depo=2000)]
    # ---------------------------------------------------------------- 资产登记
    c = b['zc']
    c += [dict(cls='设备', date=D(2026, 9, 10), cost=1000),
          dict(name='没类别', date=D(2026, 9, 10), cost=1000),
          dict(name='类别不对', cls='车辆', date=D(2026, 9, 10), cost=1000),
          dict(name='业态不对', cls='设备', seg='后勤', date=D(2026, 9, 10), cost=1000),
          dict(name='日期不对', cls='设备', date='上个月', cost=1000),
          dict(name='没日期', cls='设备', cost=1000),
          dict(name='太晚', cls='设备', date=D(2028, 12, 1), cost=1000),
          dict(name='原值文字', cls='设备', date=D(2026, 9, 10), cost='一千'),
          dict(name='原值 0', cls='设备', date=D(2026, 9, 10), cost=0),
          dict(name='供应商不对', cls='设备', date=D(2026, 9, 10), cost=1000, sup='不存在'),
          dict(name='数量 0', cls='设备', date=D(2026, 9, 10), cost=1000, qty=0),
          dict(name='月数 0', cls='设备', date=D(2026, 9, 10), cost=1000, n=0),
          dict(name='残值率 100', cls='设备', date=D(2026, 9, 10), cost=1000, res=100),
          dict(name='计入不对', cls='设备', date=D(2026, 9, 10), cost=1000, to='营业外支出'),
          dict(name='开账前已提文字', cls='设备', date=D(2025, 9, 10), cost=1000, pre='很多'),
          dict(name='开账前已提太多', cls='设备', date=D(2025, 9, 10), cost=1000, pre=990),
          dict(name='处置日期不对', cls='设备', date=D(2026, 9, 10), cost=1000, ddate='报废了'),
          dict(name='处置比增加早', cls='设备', date=D(2026, 9, 10), cost=1000, ddate=D(2026, 9, 5)),
          dict(name='数量填多了', cls='设备', date=D(2026, 9, 10), cost=1000, qty=2, ddate=D(2026, 10, 10), dqty=3)]
    # ---------------------------------------------------------------- 费用登记
    f = b['fy']
    f += [dict(date='昨天', party='洁丽布草洗涤厂', cat='布草洗涤', amt=100),
          dict(date=D(2026, 9, 30), cat='布草洗涤', amt=100),
          dict(date=D(2026, 9, 30), party='不存在', cat='布草洗涤', amt=100),
          dict(date=D(2026, 9, 30), party='洁丽布草洗涤厂', amt=100),
          dict(date=D(2026, 9, 30), party='洁丽布草洗涤厂', cat='乱写', amt=100),
          dict(date=D(2026, 9, 30), party='洁丽布草洗涤厂', cat='其他收入', amt=100),
          dict(date=D(2026, 9, 30), party='洁丽布草洗涤厂', cat='布草洗涤', amt='一百'),
          dict(date=D(2026, 9, 30), party='洁丽布草洗涤厂', cat='布草洗涤', amt=0),
          dict(date=D(2026, 9, 30), party='洁丽布草洗涤厂', cat='布草洗涤', amt=100, n=0),
          dict(date=D(2026, 9, 30), party='洁丽布草洗涤厂', cat='布草洗涤', amt=100, seg='后勤'),
          dict(date=D(2028, 7, 1), party='城南物业管理公司', cat='物业管理费', amt=1200, n=6, memo='摊过了账期'),
          dict(date=D(2026, 10, 31), party='洁丽布草洗涤厂', cat='布草洗涤', amt=-50, memo='退回'),
          dict(date=D(2026, 9, 1), party='城南物业管理公司', cat='房屋租金', amt=36000, n=6, seg='公共', memo='半年房租'),
          dict(date=D(2026, 10, 1), party='城南物业管理公司', cat='房屋租金', amt=1000, n=3, seg='公寓', memo='公寓的')]
    # ---------------------------------------------------------------- 往来调整
    w = b['wt']
    w += [dict(date=D(2026, 10, 20), kind='押金抵房费租金', party='租客乙', ref='GY-乙1', amt=500, note='9 月水电从押金扣'),
          dict(date=D(2026, 10, 20), kind='押金没收转收入', party='租客丙', ref='GY-丙3', amt=300, note='损坏门锁'),
          dict(date='上周', kind='房费租金折让', party='华信科技有限公司', amt=10),
          dict(date=D(2026, 10, 26), party='华信科技有限公司', amt=10),
          dict(date=D(2026, 10, 26), kind='打折', party='华信科技有限公司', amt=10),
          dict(date=D(2026, 10, 26), kind='坏账核销', amt=10),
          dict(date=D(2026, 10, 26), kind='坏账核销', party='不存在', amt=10),
          dict(date=D(2026, 10, 26), kind='坏账核销', party='华信科技有限公司', amt='十'),
          dict(date=D(2026, 10, 26), kind='坏账核销', party='华信科技有限公司', amt=-10),
          dict(date=D(2026, 10, 26), kind='坏账核销', party='华信科技有限公司', amt=10, seg='后勤'),
          dict(date=D(2026, 10, 26), kind='供应商折让', party='洁丽布草洗涤厂', ref='GY260915-A102', amt=20),
          dict(date=D(2026, 10, 26), kind='房费租金折让', party='携程', ref='不存在的单', amt=20),
          dict(date=D(2026, 10, 26), kind='房费租金折让', party='携程', ref='GY260915-A102', amt=20),
          dict(date=D(2026, 10, 27), kind='押金没收转收入', party='陈静', ref='GY260915-A102', amt=500),
          dict(date=D(2026, 10, 27), kind='应付核销', party='恒达维修服务部', amt=80),
          dict(date=D(2026, 10, 27), kind='坏账核销', party='旅行社B', amt=300, seg='公共'),
          dict(date=D(2026, 10, 28), kind='押金抵房费租金', party='王磊', amt=50)]
    # ---------------------------------------------------------------- 工资表
    gz = b['gz']
    gz += [dict(month='九月', emp='刘强'), dict(emp='刘强', allow=100), dict(month=D(2026, 8, 1), emp='刘强'),
           dict(month=D(2028, 12, 1), emp='刘强'), dict(month=D(2026, 10, 1)), dict(month=D(2026, 10, 1), emp='不存在'),
           dict(month=D(2026, 10, 1), emp='吴十', allow='两百'), dict(month=D(2026, 9, 15), emp='刘强', bonus=500),
           dict(month=D(2026, 10, 1), emp='吴十', ded=4000), dict(month=D(2026, 10, 1), emp='钱七', base=3500, tax=20)]
    # ---------------------------------------------------------------- 手工凭证
    h = [dict(date=D(2026, 9, 30), vno=1, memo='计提 9 月税费', km='5403 税金及附加', seg='酒店', dr=800),
         dict(date=D(2026, 9, 30), vno=1, memo='计提 9 月税费', km='2221 应交税费', cr=800),
         dict(date=D(2026, 10, 31), vno=1, memo='借支重分类', km='1221 其他应收款', party='农商银行', dr=150),
         dict(date=D(2026, 10, 31), vno=1, memo='借支重分类', km='1122/2202 往来单位往来款', party='华信科技有限公司', cr=150),
         dict(date=D(2026, 10, 31), vno=2, memo='三行的', km='5602 管理费用', dr=100),
         dict(date=D(2026, 10, 31), vno=2, memo='三行的', km='5601 销售费用', seg='公寓', dr=50),
         dict(date=D(2026, 10, 31), vno=2, km='224102 其他应付款—代扣社保个税', cr=150),
         dict(date='昨天', vno=3, memo='日期不对', km='5602 管理费用', dr=1),
         dict(date=D(2026, 10, 31), vno='三', memo='凭证号文字', km='5602 管理费用', dr=1),
         dict(date=D(2026, 10, 31), vno=1.5, memo='凭证号小数', km='5602 管理费用', dr=1),
         dict(date=D(2026, 10, 31), vno=4, memo='没科目', dr=1),
         dict(date=D(2026, 10, 31), vno=4, memo='科目不对', km='1002 银行存款', cr=1),
         dict(date=D(2026, 10, 31), vno=5, memo='往来没单位', km='1122/2202 往来单位往来款', dr=10),
         dict(date=D(2026, 10, 31), vno=5, memo='往来没单位', km='5602 管理费用', cr=10),
         dict(date=D(2026, 10, 31), vno=6, memo='单位不对', km='1221 其他应收款', party='不存在', dr=10),
         dict(date=D(2026, 10, 31), vno=6, memo='单位不对', km='5602 管理费用', cr=10),
         dict(date=D(2026, 10, 31), vno=7, memo='业态不对', km='5602 管理费用', seg='后勤', dr=10),
         dict(date=D(2026, 10, 31), vno=7, memo='业态不对', km='2221 应交税费', cr=10),
         dict(date=D(2026, 10, 31), vno=8, memo='金额文字', km='5602 管理费用', dr='十'),
         dict(date=D(2026, 10, 31), vno=8, memo='金额文字', km='2221 应交税费', cr=10),
         dict(date=D(2026, 10, 31), vno=9, memo='两边都填', km='5602 管理费用', dr=10, cr=10),
         dict(date=D(2026, 10, 31), vno=10, memo='不平', km='5602 管理费用', dr=10),
         dict(date=D(2026, 10, 31), vno=10, memo='不平', km='2221 应交税费', cr=9),
         dict(date=D(2026, 10, 31), vno=11, km='5602 管理费用', party='华信科技有限公司', dr=5),
         dict(date=D(2026, 10, 31), vno=11, memo='业态填在非损益', km='2221 应交税费', seg='酒店', cr=5),
         dict(date=D(2026, 10, 31), vno=12, memo='没单位的借款', km='2001 短期借款', cr=1000),
         dict(date=D(2026, 10, 31), vno=12, memo='没单位的借款', km='1221 其他应收款', dr=1000)]
    b['sg'] = (b.get('sg') or []) + h
    return b


def variant(book):
    b = copy.deepcopy(book)
    b['set'] = dict(b['set'], alloc='按收入分摊', days=20, asof=D(2026, 10, 15), ratio='60%')
    return b


def variant2(book):
    b = copy.deepcopy(book)
    b['set'] = dict(b['set'], alloc='按比例分摊', ratio=0.7, days='三十', asof='下个月')
    return b
