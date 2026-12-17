"""A118 test book (第二版): the small demo (demo118.make(small=True)) plus rows filled in wrong (each should show its 问题提示 and not count,
or count with a 注意) and odd-but-right ones: a re-pasted export batch (one order's amount changed), the same order twice in one batch,
two people on one order (周/蒋), employees found by their 系统里的名字, payers found by 客户来源 / 客户 / 挂账车辆, text dates written four ways,
AB / AC overrides, loans of every method, transfers recorded on two rows, invoices pasted as 基础信息 and 明细 (void, re-pasted, red-letter,
picked by hand) and a receipt tied to an invoice number. make(clean=True) leaves all of that out (it is the small demo).
VIEW_SETTINGS: the 基础资料① a test view writes over the book's (收入日期、管理费基数、提成比例、账期)."""
import copy
import datetime as dt
import demo118
import presets118 as P
from layout118 import JS_HEADERS

D = dt.date
NAME = demo118.NAME
FP_HEAD = demo118.FP_HEAD
FP_DETAIL = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购方名称', '开票日期', '税收分类编码',
             '特定业务类型', '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种',
             '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']

VIEW_SETTINGS = {
    2: dict(rdate='结算日期（没结算的先不算）', mbase='产值', rate=0.06, days=45),
    3: dict(rdate='结算日期（没结算的按开单日期）', rate='五', days='三十天'),
}


def _inv(k, no, seller, buyer, when, total, note='', status='正常', amt=None, tax=None):
    """one 发票基础信息 row (A..S, the way the 电子税务局 export writes it: numbers as text)"""
    if amt is None:
        amt = round(total / 1.13, 2)
        tax = round(total - amt, 2)
    return [str(k), '', '', no, '', seller, '', buyer, when, f'{amt:.2f}', f'{tax:.2f}', f'{total:.2f}', '电子发票服务平台',
            '数电发票（增值税专用发票）', status, '是' if total >= 0 else '否', '正常', '郑丽', note]


def _det(k, no, seller, buyer, when, goods, amt, tax):
    """one 发票明细 row (A..AA)"""
    return [str(k), '', '', no, '', seller, '', buyer, when, '1090', '', goods, '', '项', '1', f'{amt:.2f}', f'{amt:.2f}', '13%',
            f'{tax:.2f}', f'{amt + tax:.2f}', '电子发票服务平台', '数电发票（增值税专用发票）', '正常', '是', '正常', '郑丽', '']


def _js(od, it, cust, plate, src, cat, er, amt, cost, sd=None, dst=None, model='大众朗逸'):
    """one 结算单 export row (A..Z; dates and amounts as text, like her sample)"""
    dst = dst or ('已结算' if sd else '待修')
    return [od, it, cust, plate, model, src, cat, er, dst, '已结算' if sd else '未结算', amt, '0', '0', amt, amt, '0', '0', '0',
            sd or '', sd or '', sd or '', '', '1', '1', cost, '']


def make(clean=False):
    b = copy.deepcopy(demo118.make(small=True))
    orders = b.pop('_orders', [])
    if clean:
        return b
    # ------------------------------------------------------------ 基础资料
    b['accounts'] = b['accounts'] + [
        dict(name='现金', type='现金', open=10),                    # 账户名称重复
        dict(name='银行卡账户', type='银行卡', open=0),              # 类型只选…
        dict(name='邮政卡', open=500, note='邮储'),                   # 注意：没选类型（当对公）
        dict(name='农商行', type='对公', open='一千'),               # 期初余额要填数字
        dict(type='现金', open=50),                                   # 没填账户名称
        dict(name='备用金*2', type='备用金'),                         # 通配符
        dict(name='零钱 ', type='现金')]                              # 前后空格
    keep = [r for r in P.REPAIR_MAP[:20] if r[0] not in ('业务单', '钣喷', '钣金喷漆', '保险理赔', '理赔', '自费事故')]
    b['repair_map'] = [dict(sys=a, base=c_, note=n or None) for a, c_, n in keep] + [
        dict(sys='保养', base='维修'),                 # 修理类别重复
        dict(sys='大修', base='大修理'),               # 业务类型只选…
        dict(base='保养'),                             # 没填修理类别
        dict(sys='美*容', base='其他'),                # 通配符
        dict(sys='返工')]                              # 业务类型没选
    b['cars'] = b['cars'] + [
        dict(plate='桂A·H6608', unit='鸿运物流'),     # 车牌重复
        dict(plate='桂A·Z0001', unit='不存在的单位'),  # 付款单位不在
        dict(plate='桂A·Z0002'),                       # 没填付款单位
        dict(unit='鸿运物流'),                         # 没填车牌
        dict(plate='桂A·Z0003', unit='某车主乙')]      # 往来单位那一行有问题
    b['sources'] = b['sources'] + [
        dict(src='人保', unit='平安财险'),             # 客户来源重复
        dict(src='众*安', unit='平安财险'),            # 通配符
        dict(src='众安', unit='众安保险', note='众安在线'),
        dict(src='安盛', unit='安盛天平'),             # 付款方不在
        dict(src='阳光'),                              # 没填付款方
        dict(unit='人保财险'),                         # 没填客户来源
        dict(src='大地', unit='阳光保险')]             # 往来单位那一行有问题
    b['posts'] = [dict(name=a, to=t, ext=e, note=n or None) for a, t, e, n in P.POSTS] + [
        dict(name='机修', to='营业成本', ext='否'),    # 岗位重复
        dict(name='司*机', to='管理费用', ext='否'),   # 通配符
        dict(name='销售', to='销售费用', ext='否'),    # 工资计入只选…
        dict(name='司机', to='营业成本', ext='可能'),  # 拿提成只填 是／否
        dict(name='保安', ext='否')]                   # 注意：工资计入没选
    cat_extra = [
        dict(name='支-耗材', type='损益', line='支-耗材', pl='营业成本'),          # 类别名称重复
        dict(name='支-杂*费', type='损益', pl='管理费用'),                          # 通配符
        dict(name=' 支-杂费', type='损益', pl='管理费用'),                           # 空格
        dict(name='支-无类型', line='支-耗材'),                                      # 类型没选
        dict(name='支-乱类', type='费用', pl='管理费用'),                            # 类型只选…
        dict(name='支-无项目', type='损益'),                                         # 损益类要选利润表项目
        dict(name='支-坏项目', type='损益', pl='销售费用'),                          # 利润表项目只选…
        dict(name='支-坏行', type='损益', line='不存在的行', pl='管理费用'),          # 收支明细表的行不在右边
        dict(name='支-坏扣减', type='损益', pl='管理费用', ded='奖金'),              # 外勤扣减只选…
        dict(name='收支-押金', type='往来款', pl='管理费用'),                        # 注意：只有损益类才用利润表项目
        dict(name='收支-代收', type='往来款', ded='施救费'),                         # 注意：只有损益类才用外勤扣减
        dict(name='支-杂项', type='损益', pl='管理费用'),                            # 注意：没选收支明细表的行
        dict(type='损益', pl='管理费用'),                                            # 没填类别名称
        dict(name='支-零星杂费', type='损益', line='支-其他杂项', pl='管理费用'),     # 行的大类没选（算其他）
        dict(name='支-零星2', type='损益', line='支-零星', pl='管理费用')]            # 那一行（行）有问题
    b['categories'] = [(len(P.CATEGORIES) + k, r) for k, r in enumerate(cat_extra)]
    line_extra = [dict(name='支-耗材', block='支出'),      # 行名称重复
                  dict(name='支-杂*', block='支出'),        # 通配符
                  dict(name='支-零星', block='支出类'),     # 大类只选…
                  dict(name='支-其他杂项'),                 # 注意：没选大类
                  dict(block='支出')]                       # 没填行名称
    b['lines'] = [(len(P.LINES) + k, r) for k, r in enumerate(line_extra)]
    b['parties'] = b['parties'] + [
        dict(name='鸿运物流', type='客户', note='重复'),                          # 名称重复
        dict(name='A*汽配', type='供应商'),                                       # 通配符
        dict(name='XX快修 ', type='客户'),                                        # 空格
        dict(name='宏达修理厂', type='挂靠修理厂', m0=100, ar0=500, ap0=200),     # 注意：管理费…一般只有保险公司
        dict(name='某车主乙'),                                                    # 类型没选
        dict(name='路边店', type='个体户'),                                       # 类型只选…
        dict(name='东方汽配', type='供应商', days='三十'),                        # 账期、期初要填数字
        dict(name='南方汽配', type='供应商', inv='要'),                           # 要开票只填 是／否
        dict(name='阳光保险', type='保险公司', mrate='八'),                       # 管理费比例要填数字
        dict(name='大地保险', type='保险公司', kw='大', mrate=0.1),               # 注意：关键词至少两个字
        dict(name='老客户甲', type='客户', ar0=300, ap0=100),                     # 注意：期初应收、应付都填了
        dict(type='客户', contact='某人'),                                        # 没填名称
        dict(name='众安保险', type='保险公司', days=60, full='众安在线财产保险股份有限公司', kw='众安在线', mrate='5%',
             m0=300, ar0=2000, iv0=1500),
        dict(name='路边汽配', type='供应商', inv='否', note='不开票的配件店')]
    b['employees'] = b['employees'] + [
        dict(name='周林', alias='周', post='接车', base=3600, allow=300, ssp=420, ssc=980, join=D(2025, 3, 1)),
        dict(name='蒋辉', alias='蒋', post='接车', rate='6%', base=3600, allow=300, ssp=420, ssc=980, join=D(2025, 5, 1), w0=3900),
        dict(name='王强', post='机修', base=1),               # 姓名重复
        dict(name='李*', post='机修'),                        # 通配符
        dict(name='钱多 ', post='机修'),                      # 空格
        dict(name='孙师傅', post='保洁', base=4000),          # 岗位不在⑥
        dict(name='吴工', post='机修', to='销售费用'),        # 工资计入只选…
        dict(name='郑工', post='机修', rate='五'),            # 提成比例要填数字
        dict(name='冯工', alias='王', post='机修'),           # 系统里的名字跟上面的人重复
        dict(name='褚工', alias='陈伟', post='机修'),         # 系统里的名字跟别人的姓名一样
        dict(name='卫工', post='机修', base='四千'),          # 工资、社保、欠薪要填数字
        dict(name='蒋工', post='机修', base=5000, join='去年'),   # 注意：入职日期不是日期
        dict(name='沈工', post='机修', base=5000, leave='下月'),  # 注意：离职日期不是日期
        dict(name='韩工', base=3000)]                         # 注意：没选岗位
    b['opening'] = b['opening'] + [
        dict(item='应收账款', amt=100),                       # 项目从下拉选
        dict(item='实收资本', amt='五百'),                    # 金额要填数字
        dict(item='其他应收（没有往来单位的）', amt=-200),    # 注意：金额是负数
        dict(amt=300, note='没选项目')]                       # 没选项目
    b['loans'] = b['loans'] + [
        dict(id='DK-02', lender='工行设备贷', use='周转', principal=60000, rate=0.06, n=12, first=D(2026, 7, 20), method='等额本金',
             lent=D(2026, 6, 20)),
        dict(id='DK-03', lender='老板', use='借老板的钱', principal=30000, rate=0.05, n=6, first=D(2026, 7, 25), method='先息后本',
             mode='期初已有'),                                # 注意：期初已有的贷款要填开账前已还期数
        dict(id='DK-04', lender='工行设备贷', principal=12000, n=12, first=D(2026, 8, 1), lent=D(2026, 7, 1)),   # 注意：年利率没填
        dict(id='GH-2025-01', lender='工行设备贷', principal=1000, n=1),     # 贷款号重复
        dict(id='DK-X1', lender='工行设备贷', n=12),                         # 缺本金
        dict(id='DK-X2', principal=5000, n=5, method='按月'),                # 还款方式只选…
        dict(id='DK-X3', principal=5000, n=5, mode='分期'),                  # 放款方式只选…
        dict(id='DK-X4', lender='不在的银行', principal=5000, n=5),          # 出借方不在
        dict(lender='工行设备贷', principal=8000)]                           # 没填贷款号
    # ------------------------------------------------------------ 销项、进项发票
    nos = [f'2645{k:016d}' for k in range(7001, 7040)]
    zno = nos[0]
    b['xf'] = b['xf'] + [
        dict(v=['发票基础信息']),
        dict(v=list(FP_HEAD)),
        dict(v=_inv(1, zno, NAME, '众安在线财产保险股份有限公司广西分公司', '2026-07-30 10:00:00', 2000, '众安理赔')),
        dict(v=_inv(2, nos[1], NAME, '老客户甲', '2026-08-05 10:00:00', 300)),              # 注意：这家设的是不要开票
        dict(v=_inv(3, nos[2], NAME, '不认识的公司', '2026-08-06 10:00:00', 500)),          # 购方名称对不上
        dict(v=_inv(4, nos[3], NAME, '不认识的公司二', '2026-08-06 11:00:00', 600), pick='鸿运物流'),   # 手选
        dict(v=_inv(5, nos[4], NAME, '不认识的公司三', '2026-08-06 12:00:00', 700), pick='不在表的单位'),   # 手选的单位不在
        dict(v=_inv(6, nos[5], NAME, '某车主乙', '2026-08-07 09:00:00', 100)),              # 往来单位那一行有问题
        dict(v=_inv(7, nos[6], NAME, '南宁鸿运物流有限公司', '2026年8月7日', 100)),         # 开票日期认不出来
        dict(v=_inv(8, nos[7], NAME, '南宁鸿运物流有限公司', '2026-05-20 10:00:00', 100)),  # 开账以前
        dict(v=_inv(9, nos[8], NAME, '南宁鸿运物流有限公司', '2026-08-08 10:00:00', 1000, amt=880, tax=110)),   # 注意：金额＋税额≠价税合计
        dict(v=_inv(10, nos[9], NAME, '南宁鸿运物流有限公司', '2026-08-09 10:00:00', -100, '红字冲销')),   # 红字发票（照算）
        dict(v=_inv(11, nos[10], NAME, '南宁鸿运物流有限公司', '2026-08-09 11:00:00', 450, status='作废')),  # 作废
        dict(v=_inv(12, nos[3], NAME, '不认识的公司二', '2026-08-06 11:00:00', 600), pick='鸿运物流'),   # 又贴了一次
        dict(v=_inv(13, nos[11], NAME, '中国人民财产保险股份有限公司柳州市分公司', '2026-08-26 10:00:00', 3200, '人保7月理赔')),
        dict(v=['发票明细']),
        dict(v=list(FP_DETAIL)),
        dict(v=_det(1, zno, NAME, '众安在线财产保险股份有限公司广西分公司', '2026-07-30 10:00:00', '维修费', 1769.91, 230.09)),   # 基础信息贴过了
        dict(v=_det(2, nos[12], NAME, '南宁鸿运物流有限公司', '2026-08-28 10:00:00', '维修费', 800, 104)),
        dict(v=_det(3, nos[12], NAME, '南宁鸿运物流有限公司', '2026-08-28 10:00:00', '配件', 400, 52)),
        dict(v=_det(4, nos[12], NAME, '南宁鸿运物流有限公司', '2026-08-28 10:00:00', '配件', 400, 52))]   # 明细重复贴
    b['jf'] = b['jf'] + [
        dict(v=list(FP_HEAD)),
        dict(v=_inv(1, nos[20], '众安在线财产保险股份有限公司', NAME, '2026-08-10 10:00:00', 300, '服务费')),   # 注意：对到的是保险公司
        dict(v=_inv(2, nos[21], '某某五金店', NAME, '2026-08-11 10:00:00', 230)),                               # 销方名称对不上
        dict(v=_inv(3, nos[22], '某某五金店', NAME, '2026-08-11 11:00:00', 120), pick='路边汽配'),             # 手选
        dict(v=_inv(4, nos[23], '南宁市恒通汽车配件有限公司', NAME, '2026-08-12 10:00:00', 999, status='作废')),
        dict(v=_inv(5, nos[24], '南宁市恒通汽车配件有限公司', NAME, '2026-08-20 10:00:00', -150, '退货红字'))]
    # ------------------------------------------------------------ 资金流水
    ins_plate = next(o['plate'] for o in orders if o['payer'] in ('人保财险', '平安财险') and o['d'] < D(2026, 7, 10))
    b['cash'] = b['cash'] + [
        dict(memo='忘了写日期', cat='支-耗材', out=50, acct='现金'),
        dict(date=D(2026, 5, 20), memo='开账以前的', cat='支-耗材', out=70, acct='现金'),
        dict(date=D(2027, 7, 1), memo='超过12个月', cat='支-耗材', out=10, acct='现金'),
        dict(date='2026-07-05', memo='日期是文字', cat='支-耗材', out=40, acct='现金'),
        dict(date=D(2026, 7, 5), memo='账户写错', cat='支-耗材', out=60, acct='农行卡'),
        dict(date=D(2026, 7, 5), memo='没选账户', cat='支-耗材', out=60),
        dict(date=D(2026, 7, 5), memo='账户那一行有问题', cat='支-耗材', out=60, acct='银行卡账户'),
        dict(date=D(2026, 7, 6), memo='收支都填', cat='收-洗车', inc=80, out=80, acct='现金'),
        dict(date=D(2026, 7, 6), memo='金额是文字', cat='收-洗车', inc='一百', acct='现金'),
        dict(date=D(2026, 7, 6), memo='没填金额', cat='收-洗车', acct='现金'),
        dict(date=D(2026, 7, 7), memo='对方账户不在', cat='内部调账', out=200, acct='交行对公', peer='邮政储蓄'),
        dict(date=D(2026, 7, 7), memo='对方账户跟自己一样', cat='内部调账', out=100, acct='现金', peer='现金'),
        dict(date=D(2026, 7, 7), memo='对方账户那一行有问题', cat='内部调账', out=100, acct='现金', peer='银行卡账户'),
        dict(date=D(2026, 7, 7), memo='转对公（没选类别）', out=100, acct='现金', peer='交行对公'),
        dict(date=D(2026, 7, 7), memo='类别没选', out=30, acct='现金'),
        dict(date=D(2026, 7, 7), memo='类别乱写', cat='支-乱填', out=120, acct='交行对公'),
        dict(date=D(2026, 7, 7), memo='类别那一行有问题', cat='支-坏项目', out=20, acct='现金'),
        dict(date=D(2026, 7, 8), memo='填了对方账户却不是内部调账', cat='支-耗材', out=50, acct='交行对公', peer='建行对公'),
        dict(date=D(2026, 7, 8), memo='付货款没写单位', cat='支-应付配件款', out=900, acct='交行对公'),
        dict(date=D(2026, 7, 8), memo='付款单位不在表里', cat='支-应付配件款', out=300, acct='交行对公', party='某配件店'),
        dict(date=D(2026, 7, 8), memo='付款单位那一行有问题', cat='支-应付配件款', out=100, acct='交行对公', party='路边店'),
        dict(date=D(2026, 7, 9), memo='收款单位不在表里', cat='收-维修收入', inc=99, acct='现金', party='某车主'),
        dict(date=D(2026, 7, 9), memo='收修车款没写单位', cat='收-维修收入', inc=230, acct='微信收款'),
        dict(date=D(2026, 7, 10), memo='收鸿运车款（只写车牌）', cat='收-维修回款', inc=540, acct='交行对公', ref='桂A·H6611'),
        dict(date=D(2026, 7, 10), memo='收保险理赔（只写车牌）', cat='收-维修收入', inc=500, acct='交行对公', ref=ins_plate),
        dict(date=D(2026, 7, 11), memo='转建行（转出）', cat='内部调账', out=1000, acct='交行对公'),
        dict(date=D(2026, 7, 11), memo='转建行（转入）', cat='内部调账', inc=800, acct='建行对公'),
        dict(date=D(2026, 7, 12), memo='转现金（转出）', cat='内部调账', out=500, acct='交行对公'),
        dict(date=D(2026, 7, 12), memo='转现金（转入）', cat='内部调账', inc=500, acct='现金'),
        dict(date=D(2026, 7, 15), memo='还贷款没写贷款号', cat='支-还贷款', out=500, acct='交行对公'),
        dict(date=D(2026, 7, 15), memo='还贷款号写错', cat='支-还贷款', out=500, acct='交行对公', ref='GH-9999'),
        dict(date=D(2026, 7, 15), memo='还款记成收入', cat='支-还贷款', inc=100, acct='交行对公', ref='GH-2025-01'),
        dict(date=D(2026, 7, 15), memo='还没录好的贷款', cat='支-还贷款', out=100, acct='交行对公', ref='DK-X1'),
        dict(date=D(2026, 7, 16), memo='借款号写错', cat='收支-借款', inc=3000, acct='交行对公', ref='DK-99'),
        dict(date=D(2026, 7, 16), memo='优惠是文字', cat='收-维修收入', inc=300, acct='现金', party='散客', disc='五块'),
        dict(date=D(2026, 7, 17), memo='发临时工工资', cat='支-工资社保', out=300, acct='现金', emp='张三'),
        dict(date=D(2026, 7, 18), memo='耗材带优惠', cat='支-耗材', out=88, acct='现金', disc=2),
        dict(date=D(2026, 7, 19), memo='现买配件', cat='支-采购配件', out=150, acct='备用金-前台', party='路边小店'),
        dict(date=D(2026, 7, 20), memo='客户返点（没填员工）', cat='支-业务费', out=60, acct='老板个人卡', ref='桂A·H6608'),
        dict(date=D(2026, 7, 20), memo='施救费', cat='支-背车费', out=80, acct='备用金-前台', emp='郑工'),
        dict(date=D(2026, 7, 21), memo='耗材', cat='支-耗材', out=35, acct='备用金-前台', emp='王强'),
        dict(date=D(2026, 7, 21), memo='付恒通货款', cat='支-应付配件款', out=100, acct='交行对公', party='恒通汽配', ino='26451234567890123456'),
        dict(date=D(2026, 7, 22), memo='洗车', cat='收-洗车', inc=60, acct='现金', party='某洗车客'),
        dict(date=D(2026, 7, 23), memo='鸿运转来管理费', cat='收-保险管理费', inc=150, acct='交行对公', party='鸿运物流'),
        dict(date=D(2026, 7, 24), memo='客户招待（现金不够）', cat='支-招待费', out=9000, acct='现金'),
        dict(date=D(2026, 7, 24), memo='老板卡转现金', cat='内部调账', out=9000, acct='老板个人卡', peer='现金'),
        dict(date=D(2026, 7, 25), memo='交社保', cat='支-工资社保', out=200, acct='交行对公'),
        dict(date=D(2026, 7, 26), memo='收宏达点位', cat='收-挂靠点位', inc=300, acct='微信收款', party='宏达修理厂'),
        dict(date=D(2026, 7, 27), memo='桂B12345拖车费', cat='支-背车费', out=120, acct='备用金-前台', emp='周林', ref='桂B12345',
             party='安驰拖车'),
        dict(date=D(2026, 7, 28), memo='客户返点', cat='支-业务费', out=88.5, acct='老板个人卡', emp='蒋辉'),
        dict(date=D(2026, 8, 2), memo='收众安理赔', cat='收-维修收入', inc=2000, acct='交行对公', party='众安保险', ino=zno),
        dict(date=D(2026, 8, 3), memo='众安转来管理费', cat='收-保险管理费', inc=200, acct='交行对公', party='众安保险', ref='桂A·Z0001'),
        dict(date=D(2026, 8, 10), memo='付众安7月管理费', cat='支-退保险管理费', out=50, acct='交行对公', party='众安保险'),
        dict(date=D(2026, 8, 12), memo='付宏达押金', cat='收支-往来款', out=1000, acct='交行对公', party='宏达修理厂'),
        dict(date=D(2026, 8, 13), memo='往来款没写单位', cat='收支-往来款', out=100, acct='交行对公'),
        dict(date=D(2026, 8, 14), memo='老板取款', cat='收支-股东往来', out=2000, acct='交行对公', party='老板'),
        dict(date=D(2026, 8, 15), memo='买工具', cat='支-设备资产', out=1500, acct='交行对公'),
        dict(date=D(2026, 8, 16), memo='零星杂项', cat='支-杂项', out=45, acct='备用金-前台'),
        dict(date=D(2026, 8, 16), memo='零星杂费', cat='支-零星杂费', out=55, acct='备用金-前台'),
        dict(date=D(2026, 8, 17), memo='押金收回', cat='收支-押金', inc=500, acct='交行对公', party='金辉物业'),
        dict(date=D(2026, 8, 18), memo='存邮政卡', cat='内部调账', out=500, acct='交行对公', peer='邮政卡'),
        dict(date=D(2026, 8, 19), memo='邮政卡付电费', cat='支-电费', out=120, acct='邮政卡'),
        dict(date=D(2026, 6, 20), memo='工行周转贷款到账', cat='收支-借款', inc=60000, acct='交行对公', ref='DK-02', party='工行设备贷'),
        dict(date=D(2026, 7, 20), memo='还DK-02第1期', cat='支-还贷款', out=5300, acct='交行对公', ref='DK-02'),
        dict(date=D(2026, 8, 20), memo='还DK-02第2期', cat='支-还贷款', out=5275, acct='交行对公', ref='DK-02'),
        dict(date=D(2026, 7, 25), memo='付老板借款利息', cat='支-还贷款', out=125, acct='交行对公', ref='DK-03'),
        dict(date=D(2026, 8, 25), memo='付老板借款利息', cat='支-还贷款', out=125, acct='交行对公', ref='DK-03'),
        dict(date=D(2026, 7, 1), memo='DK-04到账', cat='收支-借款', inc=12000, acct='交行对公', ref='DK-04'),
        dict(date=D(2026, 8, 1), memo='还DK-04第1期', cat='支-还贷款', out=1000, acct='交行对公', ref='DK-04')]
    # ------------------------------------------------------------ 应收应付登记
    b['ys'] = b['ys'] + [
        dict(date=D(2026, 7, 31), kind='应付', party='兴旺外修', cat='支-外修费', amt=620, ref='桂A·H6611', memo='7月外修'),
        dict(date=D(2026, 8, 30), kind='应收', party='鸿运物流', cat='收-代办年检', amt=320, memo='代办年检'),
        dict(date=D(2026, 8, 27), kind='应付', party='安驰拖车', cat='支-背车费', amt=40, ref='桂APY002', emp='陈伟', memo='拖车费'),
        dict(date=D(2026, 8, 28), kind='应收', party='恒通汽配', cat='配件月结（登记应付）', amt=150, memo='退货'),
        dict(date=D(2026, 8, 29), kind='应付', party='众安保险', cat='维修收入差额', amt=12.5, memo='对账少收'),
        dict(date=D(2026, 8, 29), kind='应收', party='众安保险', cat='维修收入差额', amt=3, memo='对账多收'),
        dict(date=D(2026, 8, 20), kind='应付', party='兴旺外修', cat='支-外修费', amt=200, due=D(2026, 9, 20), memo='发动机外修'),
        dict(kind='应付', party='兴旺外修', cat='支-外修费', amt=10, memo='没日期'),
        dict(date=D(2026, 5, 31), kind='应付', party='兴旺外修', cat='支-外修费', amt=10, memo='开账以前'),
        dict(date=D(2027, 7, 1), kind='应付', party='兴旺外修', cat='支-外修费', amt=10, memo='超过12个月'),
        dict(date=D(2026, 8, 1), party='兴旺外修', cat='支-外修费', amt=10, memo='没选应收应付'),
        dict(date=D(2026, 8, 1), kind='应收付', party='兴旺外修', cat='支-外修费', amt=10, memo='应收应付乱写'),
        dict(date=D(2026, 8, 1), kind='应付', cat='支-外修费', amt=10, memo='没填单位'),
        dict(date=D(2026, 8, 11), kind='应付', party='没有这家', cat='支-外修费', amt=100, memo='单位不在'),
        dict(date=D(2026, 8, 11), kind='应付', party='某车主乙', cat='支-外修费', amt=100, memo='单位那一行有问题'),
        dict(date=D(2026, 8, 11), kind='应付', party='兴旺外修', amt=100, memo='没选类别'),
        dict(date=D(2026, 8, 11), kind='应付', party='兴旺外修', cat='支-乱填', amt=100, memo='类别不在'),
        dict(date=D(2026, 8, 11), kind='应付', party='兴旺外修', cat='支-坏项目', amt=100, memo='类别那一行有问题'),
        dict(date=D(2026, 8, 10), kind='应收', party='鸿运物流', cat='收-维修收入', amt=100, memo='类别不是损益'),
        dict(date=D(2026, 8, 12), kind='应付', party='兴旺外修', cat='支-外修费', amt='一百', memo='金额文字'),
        dict(date=D(2026, 8, 12), kind='应付', party='兴旺外修', cat='支-外修费', amt=-5, memo='负数'),
        dict(date=D(2026, 8, 12), kind='应付', party='安驰拖车', cat='支-背车费', amt=40, emp='某某', memo='员工不在'),
        dict(date=D(2026, 8, 13), kind='应收', party='宏达修理厂', cat='支-外修费', amt=50, memo='应收选了费用'),
        dict(date=D(2026, 8, 14), kind='应付', party='兴旺外修', cat='收-洗车', amt=20, memo='应付选了收入'),
        dict(date=D(2026, 8, 14), kind='应付', party='安驰拖车', cat='支-背车费', amt=30, ref='桂A·H6608', memo='施救费没填员工'),
        dict(date=D(2026, 8, 14), kind='应付', party='兴旺外修', cat='支-外修费', amt=30, emp='王强', memo='填了员工'),
        dict(date=D(2026, 8, 14), kind='应付', party='兴旺外修', cat='支-外修费', amt=30, due='下个月', memo='到期日不是日期')]
    # ------------------------------------------------------------ 汽修_结算单导入
    js = b['js']
    june = [r for r in js if str(r['v'][0]).startswith('2026/6/')][:3]
    js.append(dict(v=list(JS_HEADERS)))                 # 后来又导出 6 月：前三张单又贴了一次（不计），一张金额改过（红字）
    for r in june:
        js.append(dict(v=list(r['v'])))
    ch = list(june[0]['v'])
    ch[10] = demo118.ntxt(float(ch[10]) + 10)
    js.append(dict(v=ch))
    js.append(dict(v=['合计:'] + [''] * 9 + ['999'] + [''] * 15))
    js.append(dict(v=list(JS_HEADERS)))
    t = lambda d, h=9: f'2026/8/{d} {h}:00:00'
    sd = lambda d: f'2026/8/{d} 0:00:00'
    rows = [
        _js(sd(3), t(3), '覃先生', '桂AZJ001', '', '临修', '周/蒋', '1200', '600', sd(3)),                 # 两个人各一半（简称）
        _js(sd(3), t(3, 10), '黄先生', '桂AZJ002', '', '保养', '王/某某', '400', '150', sd(3)),            # 一个人对不上
        _js(sd(4), t(4), '韦女士', '桂AZJ003', '', '维修', '小李', '300', '120', sd(4)),                   # 接车人不在
        _js(sd(4), t(4, 11), '陆先生', '桂AZJ004', '', '维修', '刘建华', '520', '200', sd(4)),             # 不拿提成的岗位
        _js(sd(5), t(5), '蒙女士', '桂AZJ005', '', '维修', '', '260', '100', sd(5)),                       # 没有接车人
        _js(sd(5), t(5, 14), '梁先生', '桂AZJ006', '众安', '事故', '陈伟', '5600', '2600', sd(12)),         # 来源对照 → 众安保险
        _js(sd(6), t(6), '李女士', '桂AZJ007', '众安保险', '保险+自费', '王强', '3100', '1500', sd(9)),     # 来源＝往来单位名称
        _js(sd(6), t(6, 15), '罗先生', '桂AZJ008', '安盛', '事故', '陈伟', '2300', '1000', sd(10)),        # 来源对照的单位不在
        _js(sd(7), t(7), '潘先生', '桂AZJ009', 'ABC', '维修', '王强', '880', '300', sd(7)),                # 来源哪里都没有
        _js(sd(7), t(7, 10), '鸿运物流', '桂AZJ010', '', '维修', '陈伟', '1,234.50', '500', sd(7)),       # 客户是往来单位；带逗号
        _js(sd(8), t(8), '某司机', '桂A·H7726', '', '维修', '王强', '760', '300', sd(8), model='解放J6'),  # 挂账车辆
        _js(sd(8), t(8, 10), '某司机', '桂A·Z0001', '', '维修', '王强', '330', '100', sd(8)),             # 挂账车辆那一行有问题 → 散客
        _js(sd(9), t(9), '卢先生', '桂AZJ013', '', '', '王强', '150', '50', sd(9)),                       # 没有修理类别
        _js(sd(9), t(9, 11), '谢女士', '桂AZJ014', '', '改装', '王强', '1500', '900', sd(9)),             # 修理类别没有对照
        _js(sd(10), t(10), '黄先生', '桂AZJ015', '', '大修', '陈伟', '2600', '1300', sd(10)),             # 对照那一行有问题
        _js(sd(10), t(10, 9), '覃先生', '桂AZJ016', '', '事故', '陈伟', '1800', '900', sd(14)),           # 事故＋散客 → 自费
        _js(sd(11), t(11), '韦女士', '桂AZJ017', '', '保养', '王强', '300', '120', sd(11)),
        _js(sd(11), t(11), '韦女士', '桂AZJ017', '', '保养', '王强', '300', '120', sd(11)),               # 同一批同一辆车同一进厂时间
        _js(sd(11), t(11, 16), '韦女士', '桂AZJ017', '', '维修', '王强', '200', '80', sd(11)),           # 同一天另一张单
        _js(sd(12), t(12), '陆先生', '桂AZJ019', '', '维修', '陈伟', '640', '260', dst='待修'),            # 还没结算
        _js(sd(12), t(12, 10), '蒙女士', '桂AZJ020', '', '事故', '王强', '3600', '1600', '2026/9/2 0:00:00'),   # 9 月才结算
        _js('2026/5/20 0:00:00', '2026/5/20 9:00:00', '梁先生', '桂AZJ021', '', '维修', '王强', '500', '200', '2026/5/20 0:00:00'),
        _js('2027/7/1 0:00:00', '2027/7/1 9:00:00', '李女士', '桂AZJ022', '', '维修', '王强', '500', '200', '2027/7/1 0:00:00'),
        _js('26年8月', '', '罗先生', '桂AZJ023', '', '维修', '王强', '500', '200'),                         # 开单日期认不出来
        _js(sd(13), t(13), '潘先生', '', '', '维修', '王强', '500', '200', sd(13)),                         # 没有车牌
        _js('2026-08-26', '2026-08-26 10:30', '卢先生', '桂AZJ025', '', '维修', '陈伟', '¥880', '300', '2026-08-26'),
        _js('2026.8.27', '2026.8.27 11:00:00', '谢女士', '桂AZJ026', '', '维修', '陈伟', '420', '180', '2026.8.27'),
        _js(dt.datetime(2026, 8, 28), dt.datetime(2026, 8, 28, 9, 30), '黄先生', '桂AZJ027', '', '维修', '王强', 650, 260,
            dt.datetime(2026, 8, 28)),
        _js('2026/08/29 00:00:00', '2026/08/29 08:05:00', '覃先生', '桂AZJ028', '', '维修', '陈伟', '560', '220', '2026/08/29 00:00:00'),
        _js(sd(14), t(14), '韦女士', '桂AZJ029', '', '维修', '王强', '0', '50', sd(14)),                   # 应收 0、成本不是 0
        _js(sd(14), t(14, 10), '陆先生', '桂AZJ030', '', '维修', '王强', '0', '0', sd(14)),                # 应收 0
        _js(sd(15), t(15), '蒙女士', '桂AZJ031', '', '维修', '王强', '-200', '0', sd(15))]                 # 负数（退款单）
    for v in rows:
        js.append(dict(v=v))
    js.append(dict(v=_js(sd(16), t(16), '梁先生', '桂AZJ032', '', '维修', '王强', '900', '300', sd(16)), base=800))      # 计提成产值改了
    js.append(dict(v=_js(sd(16), t(16, 11), '李女士', '桂AZJ033', '', '维修', '陈伟', '700', '300', sd(16)), base='八千'))  # 产值不是数字
    js.append(dict(v=_js(sd(17), t(17), '罗先生', '桂AZJ034', '', '维修', '王强', '600', '250', sd(17)), pm=D(2026, 9, 15)))  # 绩效算 9 月
    js.append(dict(v=_js(sd(17), t(17, 10), '潘先生', '桂AZJ035', '', '维修', '陈伟', '500', '200', sd(17)), pm='7月'))       # 绩效月份不是日期
    js.append(dict(v=['合计'] + [''] * 9 + ['36,000', '0', '0', '36,000'] + [''] * 12))
    # 没有表头、按 AA 批次分的两批：后一批又贴了前一批的一张单（不计）和一张新单
    js.append(dict(v=_js(sd(18), t(18), '卢先生', '桂AZJ036', '', '维修', '王强', '380', '150', sd(18)), batch='补1'))
    js.append(dict(v=_js(sd(18), t(18, 14), '谢女士', '桂AZJ037', '', '保养', '陈伟', '268', '120', sd(18))))
    js.append(dict(v=_js(sd(18), t(18), '卢先生', '桂AZJ036', '', '维修', '王强', '380', '150', sd(18)), batch='补2'))
    js.append(dict(v=_js(sd(19), t(19), '黄先生', '桂AZJ038', '', '维修', '王强', '410', '160', sd(19)), batch='补2'))
    # ------------------------------------------------------------ 汽修_补录调整
    b['bl'] = b['bl'] + [
        dict(date=D(2026, 8, 10), kind='补录入库', sup='恒通汽配', item='火花塞', qty=8, amt=1200, reason='漏记的进货', doc='HT-0810'),
        dict(date=D(2026, 8, 11), kind='补录直接领用', item='机油', qty=2, amt=480, reason='自用车'),
        dict(date=D(2026, 8, 12), kind='盘盈', amt=60, reason='盘点多出'),
        dict(date=D(2026, 8, 13), kind='其他调整', amt=-45, reason='调整'),
        dict(date=D(2026, 8, 14), kind='盘亏', amt=30),
        dict(kind='盘亏', amt=30, reason='没日期'),
        dict(date=D(2026, 5, 20), kind='盘亏', amt=30, reason='开账以前'),
        dict(date=D(2027, 7, 1), kind='盘亏', amt=30, reason='超过'),
        dict(date=D(2026, 8, 20), amt=30, reason='没选类型'),
        dict(date=D(2026, 8, 20), kind='报损', amt=30, reason='类型乱写'),
        dict(date=D(2026, 8, 20), kind='盘亏', amt='三十', reason='金额文字'),
        dict(date=D(2026, 8, 20), kind='盘亏', amt=0, reason='缺金额'),
        dict(date=D(2026, 8, 20), kind='盘亏', amt=-30, reason='负数'),
        dict(date=D(2026, 8, 20), kind='补录入库', item='螺丝', amt=20),
        dict(date=D(2026, 8, 20), kind='补录入库', sup='某配件店', amt=20, reason='漏记'),
        dict(date=D(2026, 8, 20), kind='补录入库', sup='路边店', amt=20, reason='漏记')]
    # ------------------------------------------------------------ 管理费计提
    b['gf'] = b['gf'] + [
        dict(month=D(2026, 8, 20), party='人保财险', amt=1500, note='8月按实际'),
        dict(month=D(2026, 7, 5), party='众安保险', amt=0, note='7月不提'),
        dict(month='七月', party='人保财险', amt=100),
        dict(party='人保财险', amt=100),
        dict(month=D(2026, 5, 1), party='人保财险', amt=100),
        dict(month=D(2027, 7, 1), party='人保财险', amt=100),
        dict(month=D(2026, 8, 1), amt=100),
        dict(month=D(2026, 8, 1), party='某保险', amt=100),
        dict(month=D(2026, 8, 1), party='阳光保险', amt=100),
        dict(month=D(2026, 8, 1), party='平安财险', amt='一百'),
        dict(month=D(2026, 7, 31), party='平安财险', amt=999),
        dict(month=D(2026, 8, 1), party='鸿运物流', amt=100),
        dict(month=D(2026, 8, 1), party='平安财险', amt=-50)]
    # ------------------------------------------------------------ 工资表
    b['gz'] = b['gz'] + [
        dict(month=D(2026, 8, 15), name='王强', other=100),
        dict(month='八月', name='王强'),
        dict(name='王强', other=50),
        dict(month=D(2026, 5, 1), name='王强'),
        dict(month=D(2027, 7, 1), name='王强'),
        dict(month=D(2026, 8, 1), other=10),
        dict(month=D(2026, 8, 1), name='不认识的人', other=100),
        dict(month=D(2026, 8, 1), name='郑工'),
        dict(month=D(2026, 8, 1), name='周林', other='一百'),
        dict(month=D(2026, 8, 1), name='蒋辉', post='XX岗'),
        dict(month=D(2026, 7, 1), name='周林', deduct=20000),
        dict(month=D(2026, 9, 1), name='周林', perf=888, post='管理'),
        dict(month=D(2026, 7, 1), name='蒋辉', tax=12.5),
        dict(month=D(2026, 8, 1), name='韩工', other=200)]
    return b
