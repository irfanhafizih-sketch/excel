"""Test data: the 示范 book plus rows typed wrong on every light sheet (each kind of red message and 注意), a few master-list mistakes,
and the valid edge cases the demo does not have (sales returns, a voucher of three lines, typed-over defaults).
add_bad(book) returns a new book; variant(book) switches the settings (按比例分摊, 全额阶梯 on 销售毛利)."""
import copy
import datetime as dt

D = dt.datetime


def add_bad(book):
    b = copy.deepcopy(book)
    # ---------------------------------------------------------------- master lists
    b['products'] += [{'name': '纪念徽章', 'unit': '枚', 'rcost': 3.5},                       # 没有参考售价
                      {'name': '灯牌', 'unit': '块', 'price': 99},                              # 名称重复（只认上面那个）
                      {'name': '应援*头带', 'unit': '条', 'price': 15}]                         # 名称有 *
    b['units'] += [{'name': '星*会', 'type': '客户'}, {'name': '临时客户', 'type': '路人'}]       # 名称有 *、类型不对
    b['employees'] += [{'name': '实习生', 'seg': '研发', 'base': 2000}]                          # 板块不对
    d = D(2027, 2, 14)
    zj = b['zj']
    zj += [
        {'memo': '没填日期', 'cat': '房租', 'acct': '公司银行', 'out': 100},
        {'date': '2027年2月30日', 'cat': '房租', 'acct': '公司银行', 'out': 100},
        {'date': D(2026, 6, 30), 'cat': '房租', 'acct': '公司银行', 'out': 100},
        {'date': D(2031, 7, 1), 'cat': '房租', 'acct': '公司银行', 'out': 100},
        {'date': d, 'cat': '房租', 'out': 100},
        {'date': d, 'cat': '房租', 'acct': '农业银行', 'out': 100},
        {'date': d, 'cat': '房租', 'acct': '公司银行'},
        {'date': d, 'cat': '房租', 'acct': '公司银行', 'out': '一百'},
        {'date': d, 'cat': '房租', 'acct': '公司银行', 'out': -100},
        {'date': d, 'cat': '房租', 'acct': '公司银行', 'inc': 50, 'out': 100},
        {'date': d, 'cat': '房租', 'acct': '公司银行', 'out': 0},
        {'date': d, 'memo': '不知道是什么钱', 'acct': '公司银行', 'inc': 88},
        {'date': d, 'cat': '奖金', 'acct': '公司银行', 'out': 66},
        {'date': d, 'cat': '收销售货款', 'acct': '微信收款', 'inc': 120},
        {'date': d, 'cat': '收销售货款', 'party': '不认识的客户', 'acct': '微信收款', 'inc': 130},
        {'date': d, 'cat': '收销售货款', 'party': '星*会', 'acct': '微信收款', 'inc': 140},
        {'date': d, 'cat': '发工资', 'acct': '公司银行', 'out': 150},
        {'date': d, 'cat': '发工资', 'emp': '张三', 'acct': '公司银行', 'out': 160},
        {'date': d, 'cat': '内部转账', 'acct': '现金', 'out': 170},
        {'date': d, 'cat': '内部转账', 'acct': '现金', 'out': 180, 'peer': '农业银行'},
        {'date': d, 'cat': '内部转账', 'acct': '现金', 'out': 190, 'peer': '现金'},
        {'date': d, 'cat': '水电费', 'acct': '公司银行', 'out': 200, 'seg': '研发'},
        {'date': d, 'cat': '收销售货款', 'party': '义乌光彩电子厂', 'acct': '公司银行', 'inc': 210},
        {'date': d, 'cat': '收租赁押金', 'party': '东莞灯牌厂', 'acct': '公司银行', 'inc': 220},
        {'date': d, 'cat': '付供应商货款', 'party': '星光应援会', 'acct': '公司银行', 'out': 230},
        {'date': d, 'cat': '房租', 'acct': '公司银行', 'out': 240, 'peer': '现金'},
        {'date': d, 'cat': '房租', 'acct': '公司银行', 'out': 250, 'emp': '李娜'},
        {'date': d, 'cat': '其他费用', 'acct': '支付宝收款', 'out': 260, 'memo': '支付宝没钱还付'},
        {'date': D(2027, 2, 20), 'cat': '其他往来款', 'party': '临时客户', 'acct': '公司银行', 'out': 270},
    ]
    xs = b['xs']
    xs += [
        {'date': d, 'cust': '不认识的客户', 'emp': '李娜', 'prod': '手幅', 'qty': 2},
        {'date': d, 'emp': '张三', 'prod': '手幅', 'qty': 2},
        {'date': d, 'emp': '李娜', 'qty': 2},
        {'date': d, 'emp': '李娜', 'prod': '不认识的商品', 'qty': 2},
        {'date': d, 'emp': '李娜', 'prod': '手幅', 'qty': '两条'},
        {'date': d, 'emp': '李娜', 'prod': '手幅', 'qty': 0},
        {'date': d, 'emp': '李娜', 'prod': '纪念徽章', 'qty': 5},
        {'date': d, 'emp': '李娜', 'prod': '应援*头带', 'qty': 1},
        {'date': d, 'prod': '手幅', 'qty': 3, 'note': '没填业务员'},
        {'date': d, 'cust': '广州服饰厂', 'emp': '王浩', 'prod': '手幅', 'qty': 4},
        {'date': d, 'emp': '王浩', 'prod': '手幅', 'qty': -2, 'amt': 50},
        {'date': d, 'emp': '王浩', 'prod': '手幅', 'qty': 1, 'price': 0, 'note': '送的'},
        {'date': d, 'emp': '王浩', 'prod': '应援T恤', 'qty': -1, 'event': '退货'},
        {'date': d, 'emp': '李娜', 'prod': '纪念徽章', 'qty': 10, 'price': 12, 'note': '没有参考售价，填了单价'},
        {'date': D(2026, 6, 30), 'emp': '李娜', 'prod': '手幅', 'qty': 1},
    ]
    zl = b['zl']
    zl += [
        {'date': d, 'cust': '月影粉丝团', 'emp': '陈雪', 'prod': '应援棒（标准款）', 'qty': 10, 'rdate': D(2027, 2, 10)},
        {'date': d, 'cust': '月影粉丝团', 'emp': '陈雪', 'prod': '应援棒（标准款）', 'qty': 10, 'rdate': D(2027, 2, 16), 'rqty': 12},
        {'date': d, 'cust': '月影粉丝团', 'emp': '陈雪', 'prod': '应援棒（标准款）', 'qty': 10, 'rdate': D(2027, 2, 16), 'lost': -1},
        {'date': d, 'cust': '月影粉丝团', 'emp': '陈雪', 'prod': '应援棒（标准款）', 'qty': 10, 'rdate': D(2027, 2, 16), 'rqty': 8,
         'lost': 3},
        {'date': d, 'cust': '月影粉丝团', 'emp': '陈雪', 'prod': '应援棒（标准款）', 'qty': 10, 'rdate': D(2027, 2, 16), 'comp': -5},
        {'date': d, 'cust': '月影粉丝团', 'emp': '陈雪', 'prod': '应援棒（标准款）', 'qty': 10, 'dep': 30},
        {'date': d, 'cust': '月影粉丝团', 'emp': '陈雪', 'prod': '应援棒（标准款）', 'qty': 0},
        {'date': d, 'cust': '月影粉丝团', 'emp': '陈雪', 'prod': '手幅', 'qty': 5},
        {'date': d, 'cust': '月影粉丝团', 'prod': '应援棒（标准款）', 'qty': 6, 'rdate': D(2027, 2, 16), 'rqty': 4},
        {'date': d, 'cust': '月影粉丝团', 'emp': '陈雪', 'prod': '应援棒（定制款）', 'qty': 6, 'rdate': D(2027, 2, 16), 'rqty': 5,
         'comp': 0},
        {'date': d, 'cust': '月影粉丝团', 'emp': '陈雪', 'prod': '灯牌', 'qty': 4, 'rdate': '二月十六'},
        {'date': D(2027, 2, 27), 'cust': '北辰应援站', 'emp': '陈雪', 'prod': '灯牌', 'qty': 5, 'note': '还没还'},
    ]
    b['cg'] += [
        {'date': d, 'prod': '手幅', 'qty': 10, 'price': 9},
        {'date': d, 'sup': '新供应商', 'prod': '手幅', 'qty': 10, 'price': 9},
        {'date': d, 'sup': '广州服饰厂', 'qty': 10, 'price': 9},
        {'date': d, 'sup': '广州服饰厂', 'prod': '手幅', 'qty': 0, 'price': 9},
        {'date': d, 'sup': '广州服饰厂', 'prod': '手幅', 'qty': 10},
        {'date': d, 'sup': '星光应援会', 'prod': '手幅', 'qty': 10, 'price': 9},
        {'date': d, 'sup': '广州服饰厂', 'prod': '手幅', 'qty': -5, 'amt': 45, 'note': '退货金额填成正数'},
        {'date': d, 'sup': '广州服饰厂', 'prod': '纪念徽章', 'qty': 100, 'price': 3.2},
    ]
    b['tz'] += [
        {'date': d, 'prod': '手幅', 'qty': 2},
        {'date': d, 'prod': '手幅', 'kind': '丢了', 'qty': 2},
        {'date': d, 'prod': '手幅', 'kind': '盘亏', 'qty': 0},
        {'date': d, 'prod': '手幅', 'kind': '盘盈', 'qty': 2, 'amt': -9},
        {'date': d, 'prod': '手幅', 'kind': '盘亏', 'qty': 2, 'seg': '研发'},
        {'date': d, 'prod': '手幅', 'kind': '报损', 'qty': 1, 'amt': 9},
        {'date': d, 'prod': '手幅', 'kind': '盘盈', 'qty': 3, 'amt': 27},
    ]
    b['zc'] += [
        {'cls': '设备', 'date': d, 'cost': 500},
        {'name': '没类别', 'date': d, 'cost': 500},
        {'name': '类别不对', 'cls': '房子', 'date': d, 'cost': 500},
        {'name': '没日期', 'cls': '设备', 'cost': 500},
        {'name': '来源不对', 'cls': '设备', 'date': d, 'cost': 500, 'src': '捐赠'},
        {'name': '开账前库存转入', 'cls': '租赁用品', 'prod': '灯牌', 'date': D(2026, 5, 1), 'src': '库存转入', 'qty': 5},
        {'name': '库存转入没品种', 'cls': '租赁用品', 'date': d, 'src': '库存转入', 'qty': 5},
        {'name': '没原值', 'cls': '设备', 'date': d},
        {'name': '原值0', 'cls': '设备', 'date': d, 'cost': 0},
        {'name': '供应商不对', 'cls': '设备', 'date': d, 'cost': 500, 'sup': '新供应商'},
        {'name': '数量0', 'cls': '设备', 'date': d, 'cost': 500, 'qty': 0},
        {'name': '月数0', 'cls': '设备', 'date': d, 'cost': 500, 'n': 0},
        {'name': '残值负', 'cls': '设备', 'date': d, 'cost': 500, 'res': -0.1},
        {'name': '计入不对', 'cls': '设备', 'date': d, 'cost': 500, 'to': '研发费用'},
        {'name': '已提太多', 'cls': '设备', 'date': D(2026, 1, 10), 'cost': 500, 'pre': 600},
        {'name': '处置早', 'cls': '设备', 'date': d, 'cost': 500, 'ddate': D(2027, 2, 1)},
        {'name': '处置太多', 'cls': '设备', 'date': D(2026, 8, 1), 'cost': 500, 'ddate': d, 'dqty': 2},
        {'name': '只填处置数量', 'cls': '设备', 'date': D(2026, 8, 1), 'cost': 360, 'dqty': 1},
        {'name': '新买填已提', 'cls': '设备', 'date': D(2026, 8, 1), 'cost': 360, 'pre': 10},
        {'name': '库存转入填原值', 'cls': '租赁用品', 'prod': '灯牌', 'date': D(2026, 12, 1), 'src': '库存转入', 'qty': 4, 'cost': 999},
        {'name': '租赁用品没品种', 'cls': '租赁用品', 'date': D(2026, 12, 1), 'cost': 300},
        {'name': '卖掉一半的旧架子', 'cls': '设备', 'date': D(2026, 3, 1), 'qty': 2, 'cost': 1200, 'ddate': D(2026, 11, 15), 'dqty': 1},
    ]
    b['fy'] += [
        {'date': d, 'cat': '房租', 'amt': 100},
        {'date': d, 'party': '新供应商', 'cat': '房租', 'amt': 100},
        {'date': d, 'party': '顺通物流', 'amt': 100},
        {'date': d, 'party': '顺通物流', 'cat': '奖金', 'amt': 100},
        {'date': d, 'party': '顺通物流', 'cat': '其他收入', 'amt': 100},
        {'date': d, 'party': '顺通物流', 'cat': '房租', 'amt': '一百'},
        {'date': d, 'party': '顺通物流', 'cat': '房租', 'amt': 0},
        {'date': d, 'party': '顺通物流', 'cat': '房租', 'amt': 100, 'n': 0},
        {'date': d, 'party': '顺通物流', 'cat': '房租', 'amt': 100, 'seg': '研发'},
        {'date': d, 'party': '顺通物流', 'cat': '租赁物流运费', 'amt': -50, 'memo': '物流退回多收的'},
        {'date': D(2027, 1, 1), 'party': '仓库房东', 'cat': '房租', 'amt': 3600, 'n': 70, 'memo': '摊得太久'},
    ]
    b['wt'] += [
        {'date': d, 'party': '星光应援会', 'amt': 10},
        {'date': d, 'kind': '打折', 'party': '星光应援会', 'amt': 10},
        {'date': d, 'kind': '销售折让', 'amt': 10},
        {'date': d, 'kind': '销售折让', 'party': '不认识的客户', 'amt': 10},
        {'date': d, 'kind': '销售折让', 'party': '星光应援会', 'amt': '十'},
        {'date': d, 'kind': '销售折让', 'party': '星光应援会', 'amt': -10},
        {'date': d, 'kind': '坏账核销', 'party': '星光应援会', 'amt': 10, 'seg': '研发'},
        {'date': d, 'kind': '应付核销', 'party': '顺通物流', 'amt': 15, 'note': '物流尾款不用付了'},
        {'date': d, 'kind': '押金没收转收入', 'party': '北辰应援站', 'amt': 20, 'seg': '租赁'},
        {'date': d, 'kind': '押金抵应收', 'party': '北辰应援站', 'amt': 30},
    ]
    b['gz'] += [
        {'emp': '李娜', 'allow': 10},
        {'month': D(2026, 5, 1), 'emp': '李娜'},
        {'month': D(2027, 2, 1)},
        {'month': D(2027, 2, 1), 'emp': '张三'},
        {'month': D(2027, 2, 1), 'emp': '实习生'},
        {'month': D(2027, 2, 1), 'emp': '李娜', 'allow': '十块'},
        {'month': D(2027, 2, 1), 'emp': '李娜', 'allow': 300, 'note': '重复的一行'},
    ]
    b['employees'] += [{'name': '临时工', 'seg': '租赁', 'base': 800, 'ssp': 0, 'ssc': 0}]
    b['gz'] += [{'month': D(2027, 2, 1), 'emp': '临时工', 'ded': 1000, 'note': '扣款比工资多'}]
    b['sg'] += [
        {'date': d, 'vno': '二', 'memo': 'x', 'km': '1124 待摊费用', 'dr': 1},
        {'date': d, 'vno': 0, 'memo': 'x', 'km': '1124 待摊费用', 'dr': 1},
        {'date': d, 'vno': 3, 'memo': 'x', 'dr': 1},
        {'date': d, 'vno': 4, 'memo': 'x', 'km': '9999 不存在', 'dr': 1},
        {'date': d, 'vno': 5, 'memo': 'x', 'km': '1122/2202 往来单位货款', 'dr': 1},
        {'date': d, 'vno': 6, 'memo': 'x', 'km': '1221 其他应收款', 'party': '不认识的客户', 'dr': 1},
        {'date': d, 'vno': 7, 'memo': 'x', 'km': '5602 管理费用', 'seg': '研发', 'dr': 1},
        {'date': d, 'vno': 8, 'memo': 'x', 'km': '1124 待摊费用', 'dr': 'x'},
        {'date': d, 'vno': 9, 'memo': 'x', 'km': '1124 待摊费用', 'dr': 1, 'cr': 1},
        {'date': d, 'vno': 10, 'memo': '不平', 'km': '1124 待摊费用', 'dr': 100},
        {'date': d, 'vno': 10, 'memo': '不平', 'km': '5602 管理费用', 'cr': 90},
        {'date': d, 'vno': 11, 'memo': '有一行红字', 'km': '5602 管理费用', 'dr': 50},
        {'date': d, 'vno': 11, 'memo': '有一行红字', 'km': '9999', 'cr': 50},
        {'date': d, 'vno': 12, 'km': '5601 销售费用', 'seg': '租赁', 'dr': 80},
        {'date': d, 'vno': 12, 'memo': '三行的凭证', 'km': '2221 应交税费', 'party': '星光应援会', 'cr': 30},
        {'date': d, 'vno': 12, 'memo': '三行的凭证', 'km': '1221 其他应收款', 'seg': '销售', 'cr': 50},
    ]
    return b


def variant(book):
    """另一组设置：公共按比例分摊（销售 60%），销售提成按销售毛利、全额阶梯；租赁提成超额累进"""
    b = copy.deepcopy(book)
    b['set']['alloc'] = '按比例分摊'
    b['set']['ratio'] = 0.6
    b['commission'] = {'base': ('销售毛利', '租金'), 'mode': ('全额阶梯', '超额累进'), 'rate': (None, None),
                       'tiers': ([(0, 0.06), (10000, 0.08), (25000, 0.1)], [(0, 0.03), (5000, 0.05)])}
    return b
