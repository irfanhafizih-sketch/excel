"""A091 test data (假资料): 开账 2025-11-20, 2025-11-15 … 2026-02-10 (crosses a year), seven 煤源, two platforms, every kind of
出库 (销售／调出／损耗, take-all, no stock left, negative stock), every 销售管理 status, every 资金台帐 class, 往来调整, 期初往来,
pasted invoices, and rows filled in wrong on purpose (bad=True; --clean leaves them out).

make(clean) -> D (plain python data); fill(wb, D) writes it into a workbook built by books91 (the merged check copy or the
books); fill_view(wb, view) sets the selections of one view (report and 进销存 look-ups)."""
import datetime as dt

from layout91 import *

OPEN = dt.date(2025, 11, 20)
VAT = 0.13
STFEE = 18
RATE = 0.06
COMPANY = '示范煤业（假资料）'


def d(s):
    return dt.date.fromisoformat(s)


def dtm(s):
    return dt.datetime.fromisoformat(s)


SETTINGS = dict(name=COMPANY, station='杨虎台', open=OPEN, vat=VAT, stfee=STFEE, rate=RATE, railto='铁路运费', stto='杨虎台站台',
                lossw=0.015)

# 运输平台 rows after the preset 卡一车 (0.073, 卡一车): name, rate, party
PLATS = [('快运宝', None, '快运宝'), ('老平台', 0.05, None)]

# 供应商: name, kind, party, place, ct, rule, heat, s, ash, bad
SUPS = [
    ('甲矿华恒', '面煤', '华恒公司', '甲矿', None, None, 5200, 0.8, 10, False),
    ('乙矿华恒', '混煤', '华恒公司', '乙矿', '不含税', '站收', 4800, 1.0, None, False),
    ('丙煤场', '块煤', None, '丙场', '含税到场', '较小', None, None, None, False),
    ('丁煤矿', '面煤', '丁煤矿', None, '不含税到场', None, 5000, 0.6, 12, False),
    ('戊煤厂', '煤泥', None, None, None, None, None, None, None, False),
    ('己矿', '原煤', None, None, '含税价', None, None, None, None, 'ct'),        # 结算单价类别 不认得 (clean: blank)
    ('庚矿', '面煤', '庚公司', None, None, None, None, None, None, 'party'),     # 结算单位 不在往来单位 (clean: 丁煤矿)
    ('甲矿华恒', '面煤', None, None, None, None, None, None, None, True),         # 名字重复
]

# 往来单位 after the presets (卡一车 运输平台, 铁路运费 铁路, 杨虎台站台 站台): name, type, 开票名称, 账期, bad
PARTIES = [
    ('华电', '客户', '国家电力华电公司', 30, False),
    ('华电长沙', '客户', None, None, False),
    ('杨总公司', '客户', None, 15, False),
    ('华恒公司', '供应商', '陕西华恒煤业有限公司', None, False),
    ('丙煤场', '供应商', None, None, False),
    ('丁煤矿', '供应商', None, None, False),
    ('戊煤厂', '供应商', None, None, False),
    ('己矿', '供应商', None, None, False),
    ('快运宝', '运输平台', None, None, False),
    ('张三', '其他', None, None, False),
    ('李四', '其他', None, None, False),
    ('王五', None, None, None, 'type'),               # 没填类型 (clean: 其他)
    ('华电', '客户', None, None, True),               # 名字重复
]

# 期初库存: name, qty, price, amt, fprice, famt, heat, bad
OPENING = [
    ('甲矿华恒', 300, 600, None, 30, None, 5100, False),
    ('乙矿华恒', 200, None, 130000, None, 5000, None, False),
    ('戊煤厂', 100, 300, None, None, None, None, False),
    ('无名矿', 50, 500, None, None, None, None, True),
]


def trucks(clean=False):
    """入库明细 rows (dicts with RK keys) in the order they are typed (clean: the platforms of the special rows are good ones)"""
    out = []
    seq = [0]

    def no_(day, extra=''):
        seq[0] += 1
        return f'YD{day}-{seq[0]:04d}{extra}'

    def batch(day, sup, n, fw0, price=None, fprice=None, plat=None, frt='calc', step=0.2, gwd=0.1, hour=8, exact=None, **kw):
        for j in range(n):
            if exact is not None:
                fw, gw = exact + 0.2, exact
            else:
                fw = round(fw0 + step * (j % 3), 2)
                gw = round(fw - gwd * (j % 2), 2)
            t = dtm(f'{day} {hour + j // 4:02d}:{(j * 7) % 60:02d}:00')
            r = dict(no=no_(day), sup=sup, recv='凯瑞', plate=f'陕K{1000 + seq[0]}', fw=fw, gw=gw,
                     diff=round(gw - fw, 2), time=t, price=price, fprice=fprice, plat=plat)
            if frt == 'calc' and fprice:
                r['frt'] = round(fprice * min(fw, gw) * 1.073 + 0.37, 2)     # what the platform charged (a bit off the rate)
            elif frt not in ('calc', None):
                r['frt'] = frt
            r.update(kw)
            out.append(r)
        return out[-n:]
    # 甲矿华恒 (含税, 矿发)
    batch('2025-11-15', '甲矿华恒', 3, 33.4, 590, 40, '卡一车')                      # 开账以前
    batch('2025-11-20', '甲矿华恒', 6, 33.3, 610, 40, '卡一车')
    b21 = batch('2025-11-21', '甲矿华恒', 6, 33.3, 610, 40, '卡一车')
    batch('2025-11-27', '甲矿华恒', 8, 33.1, 620, 40, '卡一车', frt=None)             # 没填含税总运费：估算 (52)
    b03 = batch('2025-12-03', '甲矿华恒', 10, 33.0, 615, 42, '卡一车')
    batch('2025-12-12', '甲矿华恒', 10, 33.0, 600, 41, '快运宝')
    batch('2026-01-05', '甲矿华恒', 12, 33.3, 630, 42, '卡一车')
    b18 = batch('2026-01-18', '甲矿华恒', 12, 33.3, 640, 42, '卡一车')
    batch('2026-02-02', '甲矿华恒', 6, 33.4, 650, 43, '卡一车')
    # 乙矿华恒 (不含税, 站收)
    batch('2025-11-20', '乙矿华恒', 5, 34.0, 500, 35, '卡一车', hour=10)
    b01 = batch('2025-12-01', '乙矿华恒', 8, 33.8, 510, 35, '卡一车')
    b08 = batch('2026-01-08', '乙矿华恒', 8, 33.8, 520, 35, '卡一车')
    # 丙煤场 (含税到场, 较小): exact tons so 出库 takes all
    b20c = batch('2025-11-20', '丙煤场', 4, 0, 700, exact=30.0, hour=12)
    batch('2025-11-21', '丙煤场', 6, 0, 700, exact=30.0, hour=12)
    batch('2025-12-20', '丙煤场', 5, 0, 710, exact=30.0, hour=9)
    # 丁煤矿 (不含税到场)
    batch('2025-11-24', '丁煤矿', 10, 33.0, 650, hour=9)
    b10 = batch('2025-12-10', '丁煤矿', 10, 33.0, 660, hour=9)
    batch('2026-01-15', '丁煤矿', 10, 33.0, 670, hour=9)
    # 戊煤厂 (含税; opening 100 t)
    batch('2026-01-22', '戊煤厂', 2, 0, 320, exact=30.0, hour=9)
    batch('2026-02-03', '戊煤厂', 4, 0, 330, exact=30.0, hour=9)
    # 庚矿 (结算单位 庚公司 不在往来单位)
    batch('2025-12-08', '庚矿', 3, 0, 580, exact=33.0, hour=9)
    # 己矿 (供应商的结算单价类别不认得): blank ct -> red 6; one row with its own ct counts
    g = batch('2025-12-15', '己矿', 3, 0, 560, exact=32.0, hour=9)
    g[2]['ct'] = '含税'
    # ---- special rows
    b21[1]['date'] = dt.date(2025, 11, 22)                                   # 到场日期 typed (过毛时间 11-21)
    b03[3]['price'] = None                                                   # 没有结算单价 (51)
    b03[4]['time'] = '2025-12-03 23:50:00'                                   # 过毛时间 as text
    b03[5]['frt'] = '1,234.50'                                               # 运费 as text with a comma
    b01[2]['sq'] = 30                                                        # 结算数量 typed
    b08[3]['amt'] = 17000                                                    # 结算金额 typed (不含税 -> ×1.13)
    b08[4]['frt'] = None
    b08[4]['rate'] = 0.05                                                    # 估算 with the row's 服务费率
    b10[2].update(fprice=35, frt=1200, plat='卡一车' if clean else None)     # 有运费没填平台 (53)
    b10[3].update(fprice=35, frt=1180, plat='卡一车' if clean else '神秘平台')  # 平台不在基础资料 (54)
    b20c[1].update(frt=500, plat='卡一车')                                    # 到场价还填了运费 (55)
    b18[2]['fdate'] = dt.date(2026, 1, 16)                                   # 发货日期 typed
    b18[3]['no'] = 'X-20260118-01'                                           # not a YD number: 发货日期＝到场日期
    b18[4]['plat'] = '快运宝' if clean else '老平台'                          # platform without a 结算单位 (freight to «单位不在表里»)
    b18[4]['frt'] = 1400
    bad = [
        dict(no=b21[0]['no'], sup='甲矿华恒', fw=33.1, gw=33.0, time=dtm('2025-11-21 15:00:00'), price=610, bad=True),   # 重复 5
        dict(no='YD2025-12-01-9001', sup=None, fw=33.0, gw=32.9, time=dtm('2025-12-01 10:00:00'), price=500, bad=True),  # 1
        dict(no='YD2025-12-01-9002', sup='辛矿', fw=33.0, gw=32.9, time=dtm('2025-12-01 10:10:00'), price=500, bad=True),  # 2
        dict(no='YD2025-12-01-9003', sup='甲矿华恒', fw=33.0, gw=32.9, time='昨天下午', price=500, bad=True),               # 3
        dict(no='YD2025-12-01-9004', sup='甲矿华恒', fw=33.0, gw=None, time=dtm('2025-12-01 10:20:00'), price=500, bad=True),  # 4
        dict(no='YD2025-12-01-9005', sup='甲矿华恒', fw=33.0, gw=0, time=dtm('2025-12-01 10:30:00'), price=500, bad=True),  # 4
        dict(no='YD2025-12-01-9006', sup='甲矿华恒', fw=None, gw=32.9, time=dtm('2025-12-01 10:40:00'), price=500, bad=True),  # 7
        dict(no='YD2025-12-01-9007', sup='甲矿华恒', fw=33.0, gw=32.9, time=dtm('2025-12-01 10:50:00'), price=500, ct='含',
             bad=True),                                                                                                  # 6
    ]
    # put the bad rows in the middle of the sheet (after the 2025-12-01 trucks)
    k = out.index(b01[-1]) + 1
    return out[:k] + bad + out[k:]


# 出库 blocks: (出库日期 or None or text, 发运日期, 收货单位, 列次, 合同单价, 类型, [(供应商, 数量, {extra})], bad)
BLOCKS = [
    (None, None, None, None, None, None, [('甲矿华恒', 10, {})], True),                    # 第一行没有出库日期 (1)
    ('2025-11-18', None, '华电', '旧列次', None, None, [('甲矿华恒', 50, {})], True),       # 开账以前 (5)
    ('2025-11-22', '2025-11-23', '华电', '闸河第一列', 955, None,
     [('甲矿华恒', 600, {}), ('乙矿华恒', 300, {}), ('丙煤场', 300, {})], False),
    ('2025-11-28', None, '华电长沙', '长沙北第一列', None, None, [('甲矿华恒', 350, {}), ('丁煤矿', 300, {})], False),
    ('2025-12-05', '2025-12-06 ', '华电', '闸河第二列', 950, None,
     [('甲矿华恒', 300, {}), ('乙矿华恒', 300, {}), ('辛矿', 20, {'bad': True}), ('甲矿华恒', 0, {'bad': True})], False),
    ('2025-12-15', '2026-01-02', '华电', '闸河第三列', 940, None,
     [('甲矿华恒', 300, {}), ('丁煤矿', 300, {'cus': '华电长沙', 'bad': True})], False),
    ('2025-12-20', None, '杨总公司', '杨总公司拉走', None, '调出', [('庚矿', 99, {})], False),
    ('2025-12-25', None, None, '前期已用', None, '损耗', [('戊煤厂', 50, {}), ('庚矿', 20, {})], False),
    ('2026-01-10', None, '华电长沙', '长沙北第二列', None, None, [('甲矿华恒', 300, {})], False),
    ('2026-01-20', None, None, '闸河第四列', None, None, [('甲矿华恒', 400, {}), ('丙煤场', 150, {})], False),
    ('2026-01-25', None, '华电', '闸河第五列', 950, None,
     [('甲矿华恒', 150, {}), ('乙矿华恒', 250, {'date': '2026-01-25'}), ('戊煤厂', 200, {})], False),
    ('2026-01-28', None, None, '闸河第六列', None, None, [('丁煤矿', 30, {})], False),
    ('2026-02-05', None, '华电北京', '长沙北第三列', None, None, [('丁煤矿', 300, {}), ('戊煤厂', 30, {})], True),
    (None, None, '华电长沙', '长沙北第四列', None, None, [('甲矿华恒', 20, {})], False),      # 列次 without a date: 上一列的日期
    ('2026-02-06', None, '华电', '测试列', None, '赠送', [('甲矿华恒', 10, {})], True),        # 出库类型不认得 (6)
    ('二月七号', None, '华电', '坏日期列', None, None, [('甲矿华恒', 5, {})], True),           # 出库日期不是日期 (4)
]

# 销售管理: batch label, {fields}, bad
SALES = [
    ('2025-11-22 闸河第一列', dict(cars=20, rail_w=1180, ticket=1195, price=960, rail=50000), False),
    ('2025-11-28 长沙北第一列', dict(samt=600000, sqty=640, rail=30000, stn=12000), False),
    ('2025-12-05 闸河第二列', dict(rail_w=590, ctr=945), False),
    ('2026-01-20 闸河第四列', dict(cus='华电', price=970, ticket=545, rail_w=540, sdate=d('2026-02-01')), False),
    ('2026-01-25 闸河第五列', dict(cars=10, note='还没结算'), False),
    ('2026-02-05 长沙北第三列', dict(price=960, rail_w=320), True),               # 收货单位不在往来单位 (3)
    ('2025-11-22 闸河第一列', dict(price=999), True),                              # 重复 (2)
    ('2026-03-01 没有这一列', dict(price=900), True),                              # 批次不在出库 (1)
    ('2026-01-10 长沙北第二列', dict(cars=5), False),                              # 未定价 (51)
]

SUPPLIER_SENT = [('2025-11-20', '甲矿华恒', 6, 201.0), ('2025-11-21', '甲矿华恒', 7, 230.0), ('2025-12-03', '甲矿华恒', 10, 335.0),
                 ('2025-11-20', '乙矿华恒', 5, 170.0)]

ACCOUNTS = [('公户', '银行公户', 500000), ('私户', '银行私户', 20000), ('微信', '微信', None), ('现金', '现金', 1000),
            ('公户', '银行公户', 99999)]                                    # the last one: 名字重复
CATS_EXTRA = [('退税返还', '其他收入', '管理费用'), ('杂收', '其他收入', None), ('乱类', None, None)]

# 资金台帐: date, acct, memo, inc, out, cat, party, peer, bad
CASH = [
    ('2025-11-10', '公户', '开账以前收的', 10000, None, '收煤款', '华电', None, False),
    ('2025-11-21', '公户', '华电预付', 500000, None, '收煤款', '华电', None, False),
    ('2025-11-25', '公户', '付华恒', None, 800000, '付煤款', '华恒公司', None, False),
    ('2025-11-26', '公户', '卡一车充值', None, 20000, '付汽运运费', '卡一车', None, False),
    ('2025-11-30', '公户', '11月工资', None, 30000, '工资', None, None, False),
    ('2025-12-02', '公户', '手续费', None, 1200, '银行手续费', None, None, False),
    ('2025-12-05', '私户', '卖废料', 5000, None, '杂收', None, None, False),
    ('2025-12-08', '公户', '退税', 2000, None, '退税返还', None, None, False),
    ('2025-12-10', '公户', '借给张三', None, 10000, '借出／押金／备用金', '张三', None, False),
    ('2025-12-15', '公户', '向李四借', 100000, None, '借入款', '李四', None, False),
    ('2025-12-18', '公户', '股东投入', 200000, None, '股东投入', None, None, False),
    ('2025-12-20', '私户', '老板取用', None, 50000, '股东取款', None, None, False),
    ('2025-12-22', '公户', '转微信', None, 10000, '内部转账', None, '微信', False),
    ('2025-12-23', '公户', '转给自己', None, 5000, '内部转账', None, '公户', True),
    ('2025-12-24', '公户', '转支付宝', None, 3000, '内部转账', None, '支付宝', True),
    ('2025-12-26', '公户', '不知道谁付的', 8000, None, '收煤款', None, None, True),
    ('2025-12-27', '现金', '没选类别', None, 300, None, None, None, True),
    ('2025-12-28', '现金', '类别打错', None, 200, '乱写', None, None, True),
    ('2025-12-29', '现金', '类别没有类型', None, 100, '乱类', None, None, True),
    (None, '公户', '没写日期', None, 999, '工资', None, None, True),
    ('2025-12-30', None, '没写账户', None, 888, '工资', None, None, True),
    ('2025-12-31', '旧卡', '账户不在表里', None, 777, '工资', None, None, True),
    ('2026-01-05', '公户', '华电货款', 1000000, None, '收煤款', '华电', None, False),
    ('2026-01-06', '公户', '付华恒', None, 600000, '付煤款', '华恒公司', None, False),
    ('2026-01-08', '公户', '付丁煤矿', None, 200000, '付煤款', '丁煤矿', None, False),
    ('2026-01-10', '公户', '火车运费', None, 15000, '付火车运费', '铁路运费', None, False),
    ('2026-01-12', '公户', '站台服务费', None, 9000, '付站台服务费', '杨虎台站台', None, False),
    ('2026-01-15', '微信', '张三还', 4000, None, '借出／押金／备用金', '张三', None, False),
    ('2026-01-16', '公户', '还李四', None, 20000, '借入款', '李四', None, False),
    ('2026-01-20', '公户', '利息', '1,500.50', None, '利息收入', None, None, False),
    ('2026-01-25', '公户', '印花税', None, 800, '税费', None, None, False),
    ('2026-01-28', '公户', '付了不认识的', None, 6000, '付煤款', '陌生公司', None, True),
    ('2026-02-02', '公户', '华电长沙货款', 300000, None, '收煤款', '华电长沙', None, False),
    ('2026-02-03', '公户', '付丙煤场', None, 50000, '付煤款', '丙煤场', None, False),
    ('2026-02-04', '公户', '卡一车退回', 2000, None, '退款', '卡一车', None, False),
    ('2026-02-05', '公户', '罚款', None, 1000, '罚款滞纳金', None, None, False),
    ('2026-02-06', '私户', '所得税', None, 5000, '所得税', None, None, False),
    ('2026-02-07', '微信', '从公户转来', 3000, None, '内部转账', None, '公户', False),
]
CASH_TEXT_DATE = {'2026-01-20'}           # typed as text

# 往来调整: date, party, type, amt, bad
ADJ = [
    ('2026-01-05', '华电', '收入调整（客户）', 2000, False),
    ('2025-12-10', '华恒公司', '成本调整（供应商、平台）', 3000, False),
    ('2026-02-01', '华电长沙', '坏账核销', 1000, False),
    ('2026-01-20', '张三', '其他往来核销', 500, False),
    ('2026-01-21', '华电', '折让', 100, True),
    ('2026-01-22', '陌生', '成本调整（供应商、平台）', 100, True),
    ('2025-11-10', '华电', '收入调整（客户）', 100, True),
    (None, '华电', '收入调整（客户）', 100, True),
]

# 期初往来: party, item, amt, bad
QWROWS = [
    ('华电', '应收账款', 50000, False), ('华恒公司', '应付账款', 120000, False), ('卡一车', '预付账款', 5000, False),
    ('杨总公司', '预收账款', 10000, False), ('张三', '其他应收', 2000, False), ('王五', '其他应付', 3000, False),
    ('李四', '借款', 50000, False), ('华恒公司', '未收票（进项）', 120000, False), ('华电', '未开票（销项）', 50000, False),
    (None, '实收资本', 1000000, False), ('华电', '应收款', 100, True), ('陌生', '应收账款', 100, True),
]

FP_HEAD = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额',
           '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
# 进项: no, 销方名称, date, amt, tax, status, bad
JX_ROWS = [
    ('26612000000000000001', '陕西华恒煤业有限公司', '2025-12-15 10:00:00', 500000, 65000, '正常', False),
    ('26612000000000000002', '卡一车', '2026-01-10 11:00:00', 18000, 1620, '正常', False),
    ('26612000000000000003', '榆林丁煤矿有限公司', '2026-01-20 09:00:00', 200000, 26000, '正常', False),
    ('26612000000000000001', '陕西华恒煤业有限公司', '2025-12-15 10:00:00', 500000, 65000, '正常', True),     # 重复贴
    ('26612000000000000004', '陕西华恒煤业有限公司', '2026-01-21 09:00:00', 100000, 13000, '已作废', True),
    ('26612000000000000005', '外地公司', '2026-01-22 09:00:00', 1000, 130, '正常', True),                       # 对不上
    ('26612000000000000006', '陕西华恒煤业有限公司', '2025-11-01 09:00:00', 1000, 130, '正常', True),           # 开账以前
]
XX_ROWS = [
    ('26612000000000000101', '国家电力华电公司', '2025-12-20 10:00:00', 900000, 117000, '正常', False),
    ('26612000000000000102', '华电长沙', '2026-02-10 10:00:00', 500000, 65000, '正常', False),
    ('26612000000000000103', '国家电力华电公司', '2026-01-25 10:00:00', -10000, -1300, '正常', False),         # 红字
]


def make(clean=False):
    keep = (lambda x: not x) if clean else (lambda x: True)
    sups = []
    for s_ in SUPS:
        if clean and s_[-1] is True:
            continue
        if clean and s_[-1] == 'ct':
            s_ = s_[:4] + (None,) + s_[5:]
        if clean and s_[-1] == 'party':
            s_ = s_[:2] + ('丁煤矿',) + s_[3:]
        sups.append(s_)
    D = dict(settings=SETTINGS, plats=PLATS[:1] if clean else PLATS,
             sups=sups, parties=[(p[0], '其他') + p[2:] if (clean and p[-1] == 'type') else p for p in PARTIES
                                 if not (clean and p[-1] is True)],
             opening=[o for o in OPENING if keep(o[-1])],
             trucks=[t for t in trucks(clean) if keep(t.get('bad', False))],
             blocks=[], sales=[s for s in SALES if keep(s[-1])], sent=SUPPLIER_SENT,
             accounts=ACCOUNTS[:-1] if clean else ACCOUNTS, cats=CATS_EXTRA[:-1] if clean else CATS_EXTRA,
             cash=[c for c in CASH if keep(c[-1])], adj=[a for a in ADJ if keep(a[-1])], qw=[q for q in QWROWS if keep(q[-1])],
             jx=[x for x in JX_ROWS if keep(x[-1])], xx=[x for x in XX_ROWS if keep(x[-1])], clean=clean)
    for b in BLOCKS:
        if clean and b[-1]:
            continue
        rows = [x for x in b[6] if keep(x[2].get('bad', False))]
        D['blocks'].append(b[:6] + (rows,) + b[7:])
    return D


def _date(v):
    if isinstance(v, dt.date) and not isinstance(v, dt.datetime):
        return dt.datetime(v.year, v.month, v.day)
    return v


def fill(wb, D):
    """writes the sheets of D that this workbook has (book 1, book 2 or the merged copy)"""
    if JC in wb.sheetnames:
        fill_jxc(wb, D)
    if ZJ in wb.sheetnames:
        fill_zjb(wb, D)


def fill_jxc(wb, D):
    S = D['settings']
    ws = wb[JC]
    for k, v in S.items():
        ws[f'B{SET[k]}'] = _date(v)
    for i, (n, rate, party) in enumerate(D['plats']):
        r = JR0 + 1 + i
        ws[f'{PTc["name"]}{r}'] = n
        ws[f'{PTc["rate"]}{r}'] = rate
        ws[f'{PTc["party"]}{r}'] = party
    g = wb[GY]
    for i, s in enumerate(D['sups']):
        r = R0 + i
        for k, v in zip(('name', 'kind', 'party', 'place', 'ct', 'rule', 'heat', 's', 'ash'), s[:9]):
            g[f'{GYc[k]}{r}'] = v
    w = wb[WL]
    r = R0
    while w.cell(r, 1).value:
        r += 1
    for n, t, inv, days, _b in D['parties']:
        w[f'{WLc["name"]}{r}'] = n
        w[f'{WLc["wtype"]}{r}'] = t
        w[f'{WLc["inv"]}{r}'] = inv
        w[f'{WLc["days"]}{r}'] = days
        r += 1
    q_ = wb[QK]
    for i, o in enumerate(D['opening']):
        r = R0 + i
        for k, v in zip(('name', 'qty', 'price', 'amt', 'fprice', 'famt', 'heat'), o[:7]):
            q_[f'{QKc[k]}{r}'] = v
    rk = wb[RK]
    for i, t in enumerate(D['trucks']):
        r = R0 + i
        for k, v in t.items():
            if k in RKc and v is not None:
                c = rk[f'{RKc[k]}{r}']
                c.value = _date(v)
                if k in ('date', 'fdate') and isinstance(v, dt.date):
                    c.number_format = 'yyyy-mm-dd'
    fh = wb[FH]
    for i, (day, sup, cars, tons) in enumerate(D['sent']):
        r = R0 + i
        fh[f'{FHc["date"]}{r}'] = _date(d(day))
        fh[f'{FHc["sup"]}{r}'] = sup
        fh[f'{FHc["cars"]}{r}'] = cars
        fh[f'{FHc["tons"]}{r}'] = tons
    ck = wb[CK]
    r = R0
    for day, ship, cus, lie, ctr, typ, rows, _b in D['blocks']:
        for j, (sup, qty, extra) in enumerate(rows):
            if j == 0:
                if day:
                    ck[f'{CKc["date"]}{r}'] = _date(d(day)) if day[:2] == '20' else day
                if ship:
                    ck[f'{CKc["ship"]}{r}'] = ship if ship.endswith(' ') else _date(d(ship))
                ck[f'{CKc["cus"]}{r}'] = cus
                ck[f'{CKc["lie"]}{r}'] = lie
                ck[f'{CKc["ctr"]}{r}'] = ctr
                ck[f'{CKc["typ"]}{r}'] = typ
            ck[f'{CKc["sup"]}{r}'] = sup
            ck[f'{CKc["qty"]}{r}'] = qty
            if 'cus' in extra:
                ck[f'{CKc["cus"]}{r}'] = extra['cus']
            if 'date' in extra:
                ck[f'{CKc["date"]}{r}'] = _date(d(extra['date']))
            r += 1
    xg = wb[XG]
    for j, (lab, f, _b) in enumerate(D['sales']):
        r = R0 + j
        xg[f'{XGc["batch"]}{r}'] = lab
        for k, v in f.items():
            xg[f'{XGc[k]}{r}'] = _date(v)


def fill_zjb(wb, D):
    z = wb[ZZH]
    for i, (n, t, o) in enumerate(D['accounts']):
        r = JR0 + i
        z[f'{ACCc["name"]}{r}'] = n
        z[f'{ACCc["type"]}{r}'] = t
        z[f'{ACCc["open"]}{r}'] = o
        z[f'{ACCc["note"]}{r}'] = None
    r = JR0
    while z[f'{CATc["name"]}{r}'].value:
        r += 1
    for n, t, it in D['cats']:
        z[f'{CATc["name"]}{r}'] = n
        z[f'{CATc["type"]}{r}'] = t
        z[f'{CATc["item"]}{r}'] = it
        r += 1
    zj = wb[ZJ]
    for i, (day, acct, memo, inc, out, cat, party, peer, _b) in enumerate(D['cash']):
        r = R0 + i
        if day:
            zj[f'{ZJc["date"]}{r}'] = day if day in CASH_TEXT_DATE else _date(d(day))
        for k, v in (('acct', acct), ('memo', memo), ('inc', inc), ('out', out), ('cat', cat), ('party', party), ('peer', peer)):
            zj[f'{ZJc[k]}{r}'] = v
    tz = wb[TZ]
    for i, (day, party, tt, amt, _b) in enumerate(D['adj']):
        r = R0 + i
        tz[f'{TZc["date"]}{r}'] = _date(d(day)) if day else None
        tz[f'{TZc["party"]}{r}'] = party
        tz[f'{TZc["ttype"]}{r}'] = tt
        tz[f'{TZc["amt"]}{r}'] = amt
    qw = wb[QW]
    for i, (party, it, amt, _b) in enumerate(D['qw']):
        r = R0 + i
        qw[f'{QWc["party"]}{r}'] = party
        qw[f'{QWc["item"]}{r}'] = it
        qw[f'{QWc["amt"]}{r}'] = amt
    for sheet, rows, xx in ((JX, D['jx'], False), (XX, D['xx'], True)):
        ws = wb[sheet]
        for j, h in enumerate(FP_HEAD):
            ws.cell(R0, 1 + j, h)
        for i, (no, other, when, amt, tax, status, _b) in enumerate(rows):
            r = R0 + 1 + i
            vals = {'序号': i + 1, '数电发票号码': no, '开票日期': when, '金额': amt, '税额': tax, '价税合计': round(amt + tax, 2),
                    '发票票种': '数电发票（增值税专用发票）', '发票状态': status, '发票来源': '电子发票服务平台',
                    '销方名称': COMPANY if xx else other, '购买方名称': other if xx else COMPANY}
            for j, h in enumerate(FP_HEAD):
                if h in vals:
                    ws.cell(r, 1 + j, vals[h])


# selections of the views: 首页 年/月, 进销存汇总表 起/止, 供应商对账 (供应商, 起, 止, 日), the two 对账单 (单位, 起, 止)
VIEWS = [
    dict(name='2025年12月', year=2025, month=12, hz=(None, None), dz=('甲矿华恒', None, None, None),
         kdz=('华电', None, None), gdz=('华恒公司', None, None)),
    dict(name='2026年1月，汇总 12-01～01-31', year=2026, month=1, hz=(d('2025-12-01'), d('2026-01-31')),
         dz=('丙煤场', d('2025-11-15'), d('2025-12-31'), d('2025-11-21')),
         kdz=('华电长沙', d('2025-11-20'), d('2026-02-28')), gdz=('卡一车', None, None)),
    dict(name='首页空着（最后一个月）', year=None, month=None, hz=(None, None), dz=(None, None, None, None),
         kdz=('杨总公司', d('2025-12-01'), None), gdz=('杨虎台站台', d('2025-11-01'), None)),
]


def fill_view(wb, view):
    if HOME in wb.sheetnames:
        fill_view_report(wb, view)
    if HZ in wb.sheetnames:
        fill_view_jxc(wb, view)


def fill_view_report(wb, view):
    h = wb[HOME]
    h['B4'] = view['year']
    h['D4'] = view['month']
    for sh, key in ((KDZ, 'kdz'), (GDZ, 'gdz')):
        who, a, b = view[key]
        wb[sh]['B3'], wb[sh]['D3'], wb[sh]['F3'] = who, _date(a), _date(b)


def fill_view_jxc(wb, view):
    z = wb[HZ]
    z['B2'], z['D2'] = (_date(x) for x in view['hz'])
    t = wb[DZ]
    sup, a, b, day = view['dz']
    t['B3'], t['D3'], t['F3'], t['H3'] = sup, _date(a), _date(b), _date(day)
