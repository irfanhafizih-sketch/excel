"""A013 门窗业 test data (fake, not the client's): 开账 2025-10-01, half a year (2025-10 … 2026-03) of a small door / window factory —
a money holder (管钱人) who keeps the money and goes negative, a 代垫报销人 who pays daily costs and gets reimbursed, six customers
(旧欠、订金、退订金、赊销、退货、现款销售), five suppliers (旧欠、预付、赊购、退货、现付进货), every expense item, equipment (期初、实物出资、
购置 paid partly, 开账时还欠的, 卖掉的), month-end stock on some months, an investment register (现金、实物、无、开账以后的), a later
股东投入 and 取款, a loan, 押金 and 借支, plus a few wrong rows (bad=True; `--clean` leaves them out, that is the 示范 pair).
Every row carries the 问题提示 it must show (tip); fill(wb, data) writes the typed cells into a freshly built entry book."""
import copy
import datetime as dt
from openpyxl.utils import column_index_from_string as CI
from layoutmc import *

D = dt.date
COMPANY = '示范门窗厂（假资料）'
G, DZ, B, X, W = '管钱人（资金保管）', '代垫报销人', '公司账户', '现金', '微信'


def base_data():
    d = {}
    d['settings'] = {'name': COMPANY, 'open': D(2025, 10, 1), 'asof': D(2026, 3, 31), 'stock0': 10000}
    d['accounts'] = [
        dict(name=G, type='个人保管', holder='李管钱', open=150000, note='管钱人手上的项目资金',
             tip='（个人保管：余额正数算货币资金；负数＝保管人自己垫了钱，算其他应付）'),
        dict(name=DZ, type='个人垫付', holder='张代垫', open=None, note='先垫钱、后找管钱人报销',
             tip='（个人垫付：负数＝待报销，算其他应付；正数＝他手上的备用金，算其他应收）'),
        dict(name=B, type='公司账户', open=20000),
        dict(name=X, type='现金', open=1500),
        dict(name=W, type='微信支付宝', open=None),
        dict(name=B, type='公司账户', open=999, bad=True, tip='账户名称重复（台帐只算在第一个）'),
    ]
    d['cats_extra'] = [
        dict(name='工人借支', type='往来款', db='支出', note='借给工人的钱算进收支对比的支出'),
        dict(name='加油补贴', type='费用', item='差旅交通', db='不计入', note='收支对比不算'),
        dict(name='所得税', type='费用', item='所得税费用'),
        dict(name='乱填的', type='不知道', bad=True, tip='类型不在清单里（从下拉选）'),
    ]
    d['persons'] = [dict(name='王大山', role='出资人'), dict(name='韦小河', role='出资人'), dict(name='徐', role='出资人', note='已退出'),
                    dict(name='李管钱', role='管钱人'), dict(name='张代垫', role='代垫报销人'), dict(name='赵师傅', role='安装工'),
                    dict(name='小刘', role='员工')]
    d['projects'] = [dict(name='麒龙'), dict(name='瀚林'), dict(name='阳光云湖'), dict(name='国宾府'), dict(name='黔河广场', note='黔河广场 3 栋')]
    d['parties'] = [
        dict(name='宗波', type='客户', proj='麒龙13-15-2', contact='宗波 138', o_ar=5000),
        dict(name='胡华峰', type='客户', proj='瀚林9-17-2'),
        dict(name='陈宇', type='客户', proj='阳光云湖', o_dep=2000),
        dict(name='国宾府物业', type='客户', proj='国宾府'),
        dict(name='张宇', type='客户', proj='黔河广场'),
        dict(name='李佑康', type='客户'),
        dict(name='友登铝材', type='供应商', o_ap=30000),
        dict(name='凤铝', type='供应商', o_pre=5000),
        dict(name='兰安玻璃', type='供应商'),
        dict(name='高展五金', type='供应商'),
        dict(name='欧铂菲木门', type='供应商'),
        dict(name='赵师傅', type='员工'),
        dict(name='房东老周', type='其他'),
        dict(name='李四', type='个人', note='借给我们钱'),
        dict(name='宗波', type='客户', bad=True, tip='名称重复（只认第一个）'),
        dict(name='A*B', type='其他', bad=True, tip='名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'),
    ]
    d['investors'] = [dict(name='王大山', w=60, state='在册'), dict(name='韦小河', w=25, state='在册'),
                      dict(name='徐', w=0, state='已退出', note='12 万已全部退出')]
    d['investments'] = [
        dict(no='TZ001', inv='王大山', stage='最初投入', doc=480000, paid=300000, way='现金', to=G, src='S01'),
        dict(no='TZ002', inv='韦小河', stage='最初投入', doc=200000, paid=150000, way='现金', to=G, src='S01'),
        dict(no='TZ003', inv='徐', stage='最初投入', doc=120000, way='无', state='已退出', src='S01',
             tip='（没有实缴：只记资料金额，不算实收资本）'),
        dict(no='TZ004', inv='韦小河', stage='增资', doc=8000, paid=8000, way='实物', to='GD002', note='面包车作价'),
        dict(no='TZ005', inv='王大山', stage='增资', doc=50000, paid=50000, way='现金', date=D(2025, 12, 1), bad=True,
             tip='开账以后的投资不登在这里：记在【资金台帐】，类别选「股东投入」（这一行不算）'),
        dict(no='TZ006', inv='张三', doc=1000, paid=1000, bad=True, tip='出资人不在上面①出资人表（先在①加上）'),
    ]
    d['assets'] = [
        dict(no='GD001', name='原有厂房设备及库存', cat='厂房设备', cost=300000, months=120, note='按要求作固定资产'),
        dict(no='GD002', name='面包车', cat='车辆', date=D(2024, 5, 10), cost=8000, months=48, src='实物出资'),
        dict(no='GD003', name='穿条机', cat='机器设备', date=D(2025, 11, 8), cost=25500),
        dict(no='GD004', name='切割锯', cat='机器设备', date=D(2026, 1, 15), cost=12000, months=36, rate=0),
        dict(no='GD005', name='旧电钻', cat='工具', date=D(2023, 3, 1), cost=3000, months=36, pre=2000, ddate=D(2026, 2, 20), dval=600),
        dict(no='GD006', name='打包机', cat='机器设备', date=D(2025, 6, 1), cost=6000, owe0=1000),
        dict(no='GD007', name='没日期的', cost=1000, src='购置', bad=True, tip='购置的要填购置日期'),
    ]
    d['stock'] = [
        dict(month='2025-10', amt=12000, how='月底盘点'),
        dict(month=D(2025, 12, 31), amt=14000),
        dict(month='2025年12月', amt=1, bad=True, tip='这个月登过了（只算第一行）'),
        dict(month='2026-02', amt=9000),
        dict(month='2025-13', amt=5, bad=True, tip='月份看不懂（填 2026-03 这样，或者那个月的任何一天）'),
    ]
    d['qc'] = [
        dict(item='其他应收款', party='房东老周', amt=2000, note='押金'),
        dict(item='其他应付款', amt=3000, note='9 月的工资'),
        dict(item='借款', party='李四', amt=10000),
        dict(item='借款', party='王五', amt=500, bad=True, tip='往来单位不在【往来单位】（先去加上）'),
    ]
    d['sales'] = [
        dict(date=D(2025, 10, 12), cus='宗波', item='铝合金门窗', amt=25875),
        dict(date=D(2025, 10, 20), cus='胡华峰', item='断桥门窗', amt=34080),
        dict(date=D(2025, 11, 5), cus='陈宇', proj='阳光云湖2-3-401', item='铝合金门窗', amt=9923),
        dict(date=D(2025, 11, 18), cus='国宾府物业', item='防盗门', amt=46500),
        dict(date=D(2025, 12, 3), cus='宗波', proj='麒龙15-9-1', item='铝合金门窗', amt=19444),
        dict(date=D(2025, 12, 15), cus='张宇', item='木门', amt=17707),
        dict(date=D(2025, 12, 20), cus='胡华峰', proj='瀚林', item='纱窗', amt=-800, note='退货', tip='（退货、折让：冲减销售和应收）'),
        dict(date=D(2026, 1, 8), cus='国宾府物业', item='铝合金门窗', amt=63172),
        dict(date=D(2026, 2, 10), cus='李佑康', item='防盗门', amt=3280),
        dict(date=D(2026, 3, 5), cus='宗波', proj='云溪别院', item='安装', amt=1200,
             tip='注意：项目不在【基础资料】的项目表（销售汇总按项目统计不到）'),
        dict(date=D(2026, 3, 28), cus='张宇', item='木门', amt=15000),
        dict(date=D(2025, 9, 20), cus='宗波', amt=999, bad=True, tip='（开账以前的，不算：开账时欠的钱填在【往来单位】的期初）'),
        dict(date=D(2026, 1, 10), cus='王五', amt=100, bad=True, tip='客户不在【往来单位】（先去加上）'),
        dict(date=D(2026, 1, 12), cus='凤铝', amt=1000, item='卖剩料', bad=True, tip='注意：这个往来单位是供应商'),
        dict(date=D(2026, 1, 13), cus='宗波', amt='一千', bad=True, tip='金额要填数字'),
    ]
    d['purchases'] = [
        dict(date=D(2025, 10, 8), sup='友登铝材', item='铝材', amt=80000),
        dict(date=D(2025, 10, 25), sup='兰安玻璃', item='玻璃', amt=8560),
        dict(date=D(2025, 11, 12), sup='凤铝', item='铝材', amt=12000),
        dict(date=D(2025, 12, 10), sup='高展五金', item='五金', amt=3200),
        dict(date=D(2026, 1, 15), sup='友登铝材', item='铝材', amt=40000),
        dict(date=D(2026, 2, 8), sup='兰安玻璃', item='玻璃', amt=-560, note='退货', tip='（退货：冲减进货和应付）'),
        dict(date=D(2026, 3, 12), sup='欧铂菲木门', item='木门', amt=9600),
        dict(date=D(2026, 2, 1), sup='宗波', item='旧窗框', amt=500, bad=True, tip='注意：这个往来单位不是供应商'),
        dict(date=D(2026, 2, 2), item='铝材', amt=300, bad=True, tip='没填供应商'),
    ]
    T_REIM = '（转给代垫报销人：冲掉他垫的钱，多的算他手上的备用金）'
    z = [
        # 2025-10
        dict(date=D(2025, 10, 2), memo='收宗波旧欠', inc=5000, way='转账', party='宗波'),
        dict(date=D(2025, 10, 3), memo='陈宇订金', inc=10000, way='转账', cat='收订金', party='陈宇', proj='阳光云湖'),
        dict(date=D(2025, 10, 5), acct=B, memo='零售铝合金窗', inc=28600, way='转账', cat='现款销售', proj='麒龙'),
        dict(date=D(2025, 10, 6), acct=DZ, memo='买菜', out=186, way='现金', cat='伙食生活', who='张代垫'),
        dict(date=D(2025, 10, 7), acct=DZ, memo='加油', out=300, cat='差旅交通', who='张代垫'),
        dict(date=D(2025, 10, 8), memo='付友登旧欠', out=30000, way='转账', party='友登铝材'),
        dict(date=D(2025, 10, 9), memo='买角码', out=850, cat='现付进货', party='高展五金'),
        dict(date=D(2025, 10, 10), memo='10 月工资', out=12000, cat='工资'),
        dict(date=D(2025, 10, 12), memo='报销张代垫', out=486, cat='报销转款', peer=DZ, tip=T_REIM),
        dict(date=D(2025, 10, 15), acct=B, memo='公司账户转给管钱人', out=10000, cat='内部转账', peer=G),
        dict(date=D(2025, 10, 18), memo='房租', out=5000, cat='房租', party='房东老周'),
        dict(date=D(2025, 10, 20), memo='电费', out=820, cat='水电费'),
        dict(date=D(2025, 10, 22), memo='卖废铝', inc=1350, cat='卖废料'),
        dict(date=D(2025, 10, 25), memo='押金给房东', out=3000, cat='押金', party='房东老周'),
        dict(date=D(2025, 10, 28), memo='收胡华峰', inc=18000, party='胡华峰', proj='瀚林'),
        dict(date=D(2025, 10, 30), acct=X, memo='零售纱窗', inc=450, way='现金', cat='现款销售', party='李佑康'),
        # 2025-11
        dict(date=D(2025, 11, 2), memo='预付凤铝', out=5000, party='凤铝'),
        dict(date=D(2025, 11, 8), memo='退陈宇多收的订金', out=2077, party='陈宇', tip='（退给客户的钱：应收加回去）'),
        dict(date=D(2025, 11, 8), memo='买穿条机', out=20000, asset='GD003'),
        dict(date=D(2025, 11, 10), memo='网费', out=200, cat='通讯网费'),
        dict(date=D(2025, 11, 12), acct=DZ, memo='托运费', out=830, cat='运费物流'),
        dict(date=D(2025, 11, 13), acct=DZ, memo='营业执照、停车', out=129, cat='证照税费'),
        dict(date=D(2025, 11, 15), memo='付兰安', out=8560, party='兰安玻璃'),
        dict(date=D(2025, 11, 18), memo='收国宾府', inc=13000, way='转账', party='国宾府物业'),
        dict(date=D(2025, 11, 6), acct=B, memo='断桥窗（现款）', inc=35800, way='转账', cat='现款销售', proj='瀚林'),
        dict(date=D(2025, 11, 20), acct=B, memo='公司账户转给管钱人', out=20000, peer=G),
        dict(date=D(2025, 11, 20), memo='烟、茶叶', out=496, cat='招待烟酒茶'),
        dict(date=D(2025, 11, 22), memo='安装工钱', out=1500, cat='安装费', party='赵师傅'),
        dict(date=D(2025, 11, 25), memo='报销张代垫', out=959, cat='报销转款', peer=DZ, tip=T_REIM),
        dict(date=D(2025, 11, 26), memo='买胶条', out=4800, cat='现付进货'),
        dict(date=D(2025, 11, 28), memo='赵师傅借支', out=1000, cat='工人借支', party='赵师傅'),
        dict(date=D(2025, 11, 30), memo='11 月工资', out=13500, cat='工资'),
        # 2025-12
        dict(date=D(2025, 12, 1), memo='借李四的钱', inc=20000, cat='借入款', party='李四'),
        dict(date=D(2025, 12, 5), memo='付打包机欠款', out=1000, asset='GD006',
             tip='注意：这项资产不是开账以后买的（付的钱冲开账时还欠的设备款）'),
        dict(date=D(2025, 12, 6), memo='收宗波', inc=25000, party='宗波'),
        dict(date=D(2025, 12, 16), acct=B, memo='铝合金门窗（现款）', inc=42000, way='转账', cat='现款销售', proj='国宾府'),
        dict(date=D(2025, 12, 20), acct=B, memo='公司账户转给管钱人', out=30000, peer=G),
        dict(date=D(2025, 12, 8), memo='广告牌', out=2000, cat='广告'),
        dict(date=D(2025, 12, 10), memo='修机器', out=650, cat='维修防水'),
        dict(date=D(2025, 12, 12), acct=W, memo='零售木门', inc=2800, way='微信', cat='现款销售'),
        dict(date=D(2025, 12, 14), acct=W, memo='微信转给管钱人', out=2800, peer=G),
        dict(date=D(2025, 12, 15), memo='笔记本、拖把', out=51.7, cat='办公用品'),
        dict(date=D(2025, 12, 18), acct=DZ, memo='买米买菜', out=393, cat='伙食生活'),
        dict(date=D(2025, 12, 20), acct=DZ, memo='贵阳出差', out=600, cat='差旅交通'),
        dict(date=D(2025, 12, 22), memo='付高展', out=3200, party='高展五金'),
        dict(date=D(2025, 12, 24), memo='返利给工长', out=800, cat='销售返利'),
        dict(date=D(2025, 12, 28), memo='银行手续费', out=15, cat='银行手续费'),
        dict(date=D(2025, 12, 30), memo='12 月工资', out=14000, cat='工资'),
        dict(date=D(2025, 12, 31), memo='零售客户退款', out=300, cat='销售退款', tip='（现款销售退款：冲减销售）'),
        # 2026-01
        dict(date=D(2026, 1, 5), memo='付友登', out=90000, way='转账', party='友登铝材'),
        dict(date=D(2026, 1, 10), memo='付穿条机尾款', out=5500, asset='GD003'),
        dict(date=D(2026, 1, 15), memo='买切割锯（先付一部分）', out=8000, asset='GD004'),
        dict(date=D(2026, 1, 18), acct=DZ, memo='加油', out=280, cat='差旅交通'),
        dict(date=D(2026, 1, 20), memo='报销张代垫', out=1273, cat='报销转款', peer=DZ, tip=T_REIM),
        dict(date=D(2026, 1, 22), memo='混泥土6吨加工费', out=1770, cat='外加工费'),
        dict(date=D(2026, 1, 25), memo='1 月工资', out=15000, cat='工资'),
        dict(date=D(2026, 1, 26), memo='赵师傅还借支', inc=500, cat='工人借支', party='赵师傅'),
        dict(date=D(2026, 1, 28), acct=B, memo='国宾府转到公司账户', inc=50000, way='转账', party='国宾府物业'),
        dict(date=D(2026, 1, 9), acct=B, memo='现款销售', inc=38500, way='转账', cat='现款销售'),
        dict(date=D(2026, 1, 14), memo='玻璃（现付）', out=18600, cat='现付进货', party='兰安玻璃'),
        dict(date=D(2026, 1, 28), memo='付李四利息', out=200, cat='利息支出', party='李四'),
        # 2026-02
        dict(date=D(2026, 2, 2), memo='付凤铝', out=7000, party='凤铝'),
        dict(date=D(2026, 2, 5), memo='韦小河拿回去', out=5000, party='韦小河'),
        dict(date=D(2026, 2, 8), memo='罚款', out=200, cat='罚款'),
        dict(date=D(2026, 2, 10), memo='收李佑康', inc=1000, way='现金', party='李佑康'),
        dict(date=D(2026, 2, 12), memo='付友登', out=20000, party='友登铝材'),
        dict(date=D(2026, 2, 15), acct=DZ, memo='买菜', out=150, cat='伙食生活'),
        dict(date=D(2026, 2, 16), memo='给张代垫备用金', out=1000, cat='内部转账', peer=DZ, tip=T_REIM),
        dict(date=D(2026, 2, 20), memo='供应商返利', inc=300, cat='其他收入'),
        dict(date=D(2026, 2, 18), acct=B, memo='现款销售', inc=26000, way='转账', cat='现款销售'),
        dict(date=D(2026, 2, 22), memo='利息', inc=12.5, cat='利息收入'),
        dict(date=D(2026, 2, 25), memo='卖旧电钻', inc=600, asset='GD005'),
        dict(date=D(2026, 2, 27), memo='2 月工资', out=15500, cat='工资'),
        # 2026-03
        dict(date=D(2026, 3, 2), memo='收宗波', inc=19000, party='宗波'),
        dict(date=D(2026, 3, 16), acct=B, memo='门窗（现款）', inc=45200, way='转账', cat='现款销售', proj='阳光云湖'),
        dict(date=D(2026, 3, 17), acct=B, memo='公司账户转给管钱人', out=40000, peer=G),
        dict(date=D(2026, 3, 22), acct=X, memo='零售纱窗', inc=3600, way='现金', cat='现款销售'),
        dict(date=D(2026, 3, 14), memo='五金（现付）', out=6800, cat='现付进货'),
        dict(date=D(2026, 3, 3), memo='王大山投入', inc=50000, way='转账', party='王大山'),
        dict(date=D(2026, 3, 5), memo='收国宾府', inc=46672, party='国宾府物业'),
        dict(date=D(2026, 3, 8), memo='还李四', out=5000, cat='归还借款', party='李四'),
        dict(date=D(2026, 3, 10), acct=DZ, memo='买菜', out=120, cat='伙食生活'),
        dict(date=D(2026, 3, 12), memo='欧铂菲订金', out=3000, party='欧铂菲木门'),
        dict(date=D(2026, 3, 15), memo='加油补贴', out=400, cat='加油补贴'),
        dict(date=D(2026, 3, 18), memo='角码退货退回', inc=300, cat='现付进货', party='高展五金', tip='（进货退回来的钱：冲减进货）'),
        dict(date=D(2026, 3, 20), memo='杂费', out=88, cat='其他费用'),
        dict(date=D(2026, 3, 25), memo='3 月工资', out=16000, cat='工资'),
        dict(date=D(2026, 3, 28), memo='收张宇', inc=17707, party='张宇'),
        dict(date=D(2026, 3, 29), acct=B, memo='国宾府转公司账户', inc=2000, way='转账', party='国宾府物业'),
        dict(date=D(2026, 3, 30), memo='电费', out=900, cat='水电费'),
        dict(date=D(2026, 3, 31), memo='所得税', out=500, cat='所得税'),
        # wrong rows
        dict(date=D(2025, 9, 30), memo='开账以前的', inc=100, cat='现款销售', bad=True,
             tip='（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）'),
        dict(date=D(2026, 1, 30), memo='没选类别', out=250, bad=True, tip='收支类别没选（工资、伙食、现付进货、现款销售……从下拉选）'),
        dict(date=D(2026, 2, 14), memo='收王五', inc=1500, cat='收客户款', party='王五', bad=True, tip='往来单位不在【往来单位】表（先去加上）'),
        dict(date=D(2026, 3, 1), memo='买设备没编号', out=700, cat='购置设备', bad=True, tip='购置设备要填固定资产编号（先在【固定资产】登记）'),
        dict(date=D(2026, 3, 3), memo='徐二投入', inc=2000, cat='股东投入', party='徐二', bad=True,
             tip='股东投入、取款的往来单位要填出资人（【投资登记】上面的出资人）'),
        dict(date=D(2026, 3, 6), memo='转给自己', out=100, cat='内部转账', peer=G, bad=True, tip='对方账户不对（不在账户表，或者跟本账户一样）'),
        dict(date=D(2026, 3, 7), memo='两边都填', inc=50, out=50, cat='其他费用', bad=True, tip='一行只填收入或支出一边'),
        dict(memo='没日期', inc=80, cat='现款销售', bad=True, tip='没填日期'),
        dict(date=D(2026, 3, 11), memo='乱类别', out=60, cat='不存在的类别', bad=True, tip='收支类别不在【基础资料】的收支类别表'),
        dict(date=D(2026, 3, 13), memo='文字金额', inc='abc', cat='现款销售', bad=True, tip='金额要填数字'),
    ]
    d['cash'] = z
    # 2026-11-19 (项目 300、收支类别 100、往来单位 500): the three lists filled up to their last row and the last one of each used in
    # 资金台帐, so every formula has to reach the last row; bad=True keeps the filler out of 示范 (--clean)
    from presetsmc import CATS as _PRE_CATS
    d['projects'] += [dict(name=f'补位项目{i:03d}', bad=True) for i in range(1, N_XM - len(d['projects']) + 1)]
    d['cats_extra'] += [dict(name=f'补位类别{i:03d}', type='费用', item='其他管理费用', bad=True)
                        for i in range(1, N_CAT - len(_PRE_CATS) - len(d['cats_extra']) + 1)]
    d['parties'] += [dict(name=f'补位单位{i:03d}', type='客户', bad=True) for i in range(1, N_WL - len(d['parties']) + 1)]
    lp, lc, lw = d['projects'][-1]['name'], d['cats_extra'][-1]['name'], d['parties'][-1]['name']
    z += [dict(date=D(2026, 3, 20), acct=G, memo='收最后一个往来单位', inc=321, cat='收客户款', party=lw, proj=lp, bad=True),
          dict(date=D(2026, 3, 21), acct=G, memo='最后一个收支类别', out=12, cat=lc, proj=lp, bad=True)]
    return d


def data(clean=False):
    d = base_data()
    if clean:
        for k, v in list(d.items()):
            if isinstance(v, list):
                d[k] = [x for x in v if not x.get('bad')]
    return d


VIEWS = [
    dict(name='首页空着（2026年3月）', year=None, month=None),
    dict(name='2025年12月', year=2025, month=12, kdz=('宗波', D(2025, 10, 1), D(2025, 12, 31)), gdz=('凤铝', None, None)),
    dict(name='2026年2月，设备按原值、其他收入算进', year=2026, month=2, kdz=('国宾府物业', D(2026, 1, 1), D(2026, 3, 31)),
         gdz=('友登铝材', D(2025, 11, 1), None), settings={'cmp_fa': '原值', 'cmp_oi': '算进收入'}),
]


def with_settings(d, view):
    d = copy.deepcopy(d)
    d['settings'].update(view.get('settings', {}))
    return d


# ===================================================================================== fill the entry book
def _put(ws, col, row, v):
    if v is None:
        return
    ws[f'{col}{row}'] = v


def fill(wb, d):
    from presetsmc import CATS
    ws = wb[JC]
    for k, v in d['settings'].items():
        ws[f'B{SET[k]}'] = v
    for i, a in enumerate(d['accounts']):
        r = ACC0 + i
        for k in ('name', 'type', 'holder', 'open', 'note'):
            ws[f'{ACCc[k]}{r}'] = a.get(k)
    for i, c in enumerate(d.get('cats_extra', [])):
        r = CAT0 + len(CATS) + i
        for k in ('name', 'type', 'item', 'db', 'note'):
            ws[f'{CATc[k]}{r}'] = c.get(k)
    for i, p in enumerate(d.get('persons', [])):
        r = RY0 + i
        for k in ('name', 'role', 'phone', 'note'):
            ws[f'{RYc[k]}{r}'] = p.get(k)
    for i, p in enumerate(d.get('projects', [])):
        r = XM0 + i
        for k in ('name', 'note'):
            ws[f'{XMc[k]}{r}'] = p.get(k)
    ws = wb[WL]
    for i, p in enumerate(d['parties']):
        for k in WL_INPUT:
            _put(ws, WLc[k], R0 + i, p.get(k))
    ws = wb[TZ]
    for i, p in enumerate(d['investors']):
        for k in ('name', 'w', 'state', 'note'):
            _put(ws, INVc[k], INV0 + i, p.get(k))
    for i, p in enumerate(d['investments']):
        for k in TZ_INPUT:
            _put(ws, TZc[k], TZ0 + i, p.get(k))
    ws = wb[GZ]
    for i, p in enumerate(d['assets']):
        for k in GD_INPUT + GD_CALC:
            _put(ws, GDc[k], R0 + i, p.get(k))
    ws = wb[KC]
    for i, p in enumerate(d['stock']):
        for k in KC_INPUT:
            _put(ws, KCc[k], R0 + i, p.get(k))
    ws = wb[QC]
    for i, p in enumerate(d['qc']):
        for k in QC_INPUT:
            _put(ws, QCc[k], R0 + i, p.get(k))
    ws = wb[XS]
    for i, p in enumerate(d['sales']):
        for k in XS_INPUT + XS_CALC:
            _put(ws, XSc[k], R0 + i, p.get(k))
    ws = wb[JH]
    for i, p in enumerate(d['purchases']):
        for k in JH_INPUT:
            _put(ws, JHc[k], R0 + i, p.get(k))
    ws = wb[ZJ]
    for i, p in enumerate(d['cash']):
        for k in ZJ_INPUT + ZJ_CALC:
            _put(ws, ZJc[k], R0 + i, p.get(k))


def fill_report_view(wb, view):
    from rbasemc import HOME, KDZ, GDZ
    ws = wb[HOME]
    ws['B4'] = view.get('year')
    ws['D4'] = view.get('month')
    for sh, key in ((KDZ, 'kdz'), (GDZ, 'gdz')):
        sel = view.get(key)
        if sel:
            wb[sh]['B3'], wb[sh]['E3'], wb[sh]['G3'] = sel


def fill_report_demo(wb):
    fill_report_view(wb, VIEWS[0])
