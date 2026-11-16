"""Made-up books for test110.py / 示范 (假资料, not the client's): a pig farm, 开账 2025-10-01, data 2025-10 .. 2026-03.
A sow herd (期初 50 基础母猪 and 3 种公猪, 10 后备母猪 bought, 8 kept back from a batch, 5 bought without a purchase row; culls sold,
slaughtered at home and dead), one batch already in the pens at 开账, five 自繁 batches (weaned monthly) and two bought ones, feed /
vaccines / medicine bought (two system exports pasted in different column orders, one pasted twice, rows typed under our header, a
return, 吨 and 袋 units), 领用 to the sow herd, batches and both pools, month-end counts, sales pasted (live pigs by 头 and by 公斤,
pork and offal without a batch, piglets, a culled sow, 猪粪), pig movements of every kind, wages, money in four accounts, bills
registered and spread over months, fixed assets (one sold), 长期待摊, openings; rows typed wrong are added unless CLEAN."""
import datetime as dt
from layout110 import *

D = dt.date
OPEN = D(2025, 10, 1)
TITLE = '示范养猪场（假资料）'
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
CLEAN = [False]


def mend(y, m):
    return D(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)


SETTINGS = {'name': TITLE, 'open': OPEN}
ACCS = [('公户（基本户）', '公户', 300000, '农商行基本户'), ('现金', '现金', 5000, None), ('微信', '微信', 0, None),
        ('老板个人卡', '个人卡', 0, '老板替场里付的')]
PARTIES = [  # name, type, ar0, ap0, o0
    ('零售客户', '客户', None, None, None), ('肉联厂甲', '客户', 20000, None, None), ('猪贩子乙', '客户', None, None, None),
    ('饭店丙', '客户', -3000, None, None), ('饲料公司A', '供应商', None, 30000, None), ('兽药店B', '供应商', None, None, None),
    ('种猪场C', '供应商', None, None, None), ('电力公司', '供应商', None, None, None), ('修理厂', '供应商', None, -500, None),
    ('屠宰场丁', '供应商', None, None, None), ('保险公司', '供应商', None, None, None), ('村委会', '其他', None, None, None),
    ('畜牧局', '其他', None, None, None), ('张饲养员', '员工', None, None, None), ('李场长', '员工', None, None, 1000)]
# 物料 changes to the preset rows (name → code, unit, purchase unit, conv, kg per unit, q0, a0)
ML_SET = {'育肥料': ('SL003', None, None, None, None, 5000, 16000), '母猪料（妊娠）': (None, None, None, None, None, 2000, 6000),
          '猪瘟疫苗': (None, None, None, None, None, 500, 1000), '预混料': (None, '袋', None, None, 20, None, None),
          '兽药': (None, '瓶', '箱', 20, None, None, None)}
EMPS = [  # name, 归属, post, base, allow, soc_p, soc_c
    ('张饲养员', '商品猪（共同）', '育肥饲养员', 4000, 300, 200, 400), ('王饲养员', '种猪群', '产房饲养员', 4200, 300, 200, 400),
    ('李场长', '制造费用', '场长', 6000, 500, 300, 600), ('赵会计', '管理费用', '会计', 3500, None, 150, 300),
    ('钱销售', '销售费用', '销售', 3000, 200, None, None)]
BATCHES = [  # no, barn, h0, c0, w0
    ('2025-09保育', '育肥1栋', 200, 160000, 12000), ('2025-10自繁', '保育1栋', None, None, None), ('2025-11自繁', '保育2栋', None, None, None),
    ('2025-12自繁', '保育1栋', None, None, None), ('2026-01自繁', '保育2栋', None, None, None), ('2026-02自繁', '保育1栋', None, None, None),
    ('2025-11外购', '育肥2栋', None, None, None), ('2026-01外购', '育肥3栋', None, None, None), ('2026-04自繁', '保育2栋', None, None, None)]
SOWS = [  # no, type, src, heads, din, dprod, cost, pre, salv, months
    ('S01', '基础母猪', '期初', 50, D(2024, 6, 1), D(2024, 9, 1), 150000, None, None, None),
    ('S02', '种公猪', '期初', 3, D(2024, 1, 10), None, 15000, 5000, None, None),
    ('S03', '后备母猪', '外购', None, None, D(2026, 1, 15), None, None, None, None),
    ('S04', '后备母猪', '自留', None, None, D(2026, 2, 10), None, None, None, None),
    ('S05', '基础母猪', '外购', 5, D(2026, 1, 5), None, 20000, None, 0.25, 30)]
FAS = [  # no, name, kind, use, buy, cost, pre, disp, damt, months
    ('FA01', '育肥猪舍', '猪舍', '制造费用', D(2020, 5, 10), 500000, None, None, None, None),
    ('FA02', '自动喂料线', '设备', '商品猪（共同）', D(2025, 11, 15), 60000, None, None, None, None),
    ('FA03', '皮卡车', '车辆', '管理费用', D(2023, 3, 1), 80000, 30000, D(2026, 2, 20), 35000, None),
    ('FA04', '产房保温箱', '设备', '种猪群', D(2025, 12, 10), 12000, None, None, None, 36)]
TXS = [  # no, name, use, cost, start, months, pre
    ('TX01', '猪舍改造', '制造费用', 36000, D(2025, 1, 1), 36, None), ('TX02', '土地租金预付', '制造费用', 24000, D(2026, 1, 1), 12, None)]

CG_ROWS = [  # rows of the 采购入库 paste area (A..), starting at row 5 (row 4 = our own header); None = empty row
    [D(2025, 12, 5), None, '饲料公司A', None, '育肥料', '公斤', 12000, 3.2, 38400],
    [D(2025, 12, 8), None, '兽药店B', None, '消毒药', '公斤', 100, 15, 1500],
    [D(2026, 1, 8), None, '种猪场C', None, '仔猪', '头', 80, None, 36000, None, 1600, '2026-01外购'],
    [D(2026, 1, 10), None, '饲料公司A', None, '预混料', '袋', 50, 120, 6000],
    [D(2026, 2, 5), None, '饲料公司A', 'SL003', None, '公斤', 15000, 3.1, 46500],
    [D(2026, 2, 10), None, '饲料公司A', None, '育肥料', '公斤', -500, 3.1, -1550, None, None, None, '退货'],
    [D(2026, 3, 5), None, '饲料公司A', None, '母猪料（哺乳）', '公斤', 3000, 3.5, 10500],
    [D(2026, 3, 6), None, '饲料公司A', None, '兽药', '箱', 2, 400, 800],
    None,
    ['示范猪场采购入库明细表（2025年10月）'],
    ['单据日期', '单据编号', '供应商', '物料编码', '物料名称', '规格', '计量单位', '入库数量', '含税单价', '含税金额', '备注'],
    ['2025-10-05', 'CG001', '饲料公司A', 'SL003', '育肥料', None, '公斤', '10,000', 3.3, '33,000.00'],
    ['2025-10-05', 'CG001', '饲料公司A', None, '母猪料（妊娠）', None, '吨', 3, 3100, 9300],
    ['2025-10-08', 'CG002', '兽药店B', None, '猪瘟疫苗', None, '头份', 1000, 2.2, 2200],
    ['2025-10-10', 'CG003', '兽药店B', None, '兽药', None, '瓶', 50, 30, 1500],
    ['合计', None, None, None, None, None, None, 11053, None, 46000],
    None,
    ['日期', '供应商名称', '存货名称', '数量', '单价', '金额', '头数', '重量', '批次号'],
    [D(2025, 11, 5), '种猪场C', '仔猪', 100, 500, 50000, 100, 2500, '2025-11外购'],
    [D(2025, 11, 10), '种猪场C', '种猪', 10, 3000, 30000, 10],
    [D(2025, 11, 12), '饲料公司A', '保育料', 8000, 3.8, 30400],
    [D(2025, 11, 20), '饲料公司A', '乳猪料', 2000, 6, 12000],
    None,
    ['单据日期', '单据编号', '供应商', '物料编码', '物料名称', '规格', '计量单位', '入库数量', '含税单价', '含税金额', '备注'],
    ['2025-10-05', 'CG001', '饲料公司A', 'SL003', '育肥料', None, '公斤', '10,000', 3.3, '33,000.00'],
    ['2025-10-05', 'CG001', '饲料公司A', None, '母猪料（妊娠）', None, '吨', 3, 3100, 9300],
]
CG_RIGHT = {  # paste row offset (0 = row 5) → (sup_in, use_in, sow_in, h_in)
    1: (None, '制造费用', None, None), 14: (None, '制造费用', None, None), 19: (None, None, 'S03', None), 21: (None, '2025-10自繁', None, None)}
CG_BAD = [  # typed wrong (added after the clean rows, below the last paste)
    [D(2026, 3, 6), None, '不存在的供应商', None, '育肥料', '公斤', 100, 3, 300],
    [D(2025, 9, 25), None, '饲料公司A', None, '育肥料', '公斤', 100, 3, 300],
    [D(2026, 3, 8), None, '饲料公司A', None, '仔猪', '头', 10, 500, 5000],
    [D(2026, 3, 9), None, '饲料公司A', None, '狗粮', '公斤', 10, 5, 50],
]

XS_ROWS = [
    ['示范猪场销售明细'],
    ['销售日期', '销售单号', '客户名称', '产品名称', '计量单位', '数量', '重量(kg)', '头数', '单价', '金额', '批次号', '备注'],
    ['2025-10-25', 'XS001', '猪贩子乙', '肥猪', '公斤', 11500, None, 100, 15, '172,500.00', '2025-09保育'],
    ['2025-11-28', 'XS002', '肉联厂甲', '肥猪', '头', 90, 10350, None, None, 155250, '2025-09保育'],
    ['2025-12-15', 'XS003', '零售客户', '猪肉', '公斤', 300, None, None, 30, 9000],
    ['2025-12-15', 'XS004', '零售客户', '猪头', '个', 10, None, None, 50, 500],
    ['2026-01-12', 'XS005', '肉联厂甲', '淘汰母猪', '头', 3, 600, None, None, 6000],
    ['2026-01-25', 'XS006', '猪贩子乙', '仔猪', '头', 20, 500, None, 400, 8000, '2025-12自繁'],
    ['2026-02-20', 'XS007', '肉联厂甲', '肥猪', '头', 105, 12100, None, None, 181500, '2025-10自繁'],
    ['2026-03-10', 'XS008', '饭店丙', '白条', '公斤', 200, None, None, 28, 5600],
    ['2026-03-28', 'XS009', '猪贩子乙', '肥猪', '头', 95, 10900, None, None, 160000, '2025-11外购'],
    ['2026-03-29', 'XS010', '猪贩子乙', '猪粪', '车', 2, None, None, 300, 600],
    ['合计', None, None, None, None, None, None, None, None, 698950],
    None,
    ['销售日期', '销售单号', '客户名称', '产品名称', '计量单位', '数量', '重量(kg)', '头数', '单价', '金额', '批次号', '备注'],
    ['2025-10-25', 'XS001', '猪贩子乙', '肥猪', '公斤', 11500, None, 100, 15, '172,500.00', '2025-09保育'],
    None,
    [D(2026, 3, 30), None, '零售客户', '排骨', '公斤', 20, 20, None, 40, 800],
]
XS_RIGHT = {6: (None, None, None, 'S01', None), 17: (None, '副产品', None, None, None)}   # row offset → (cust_in, type_in, batch_in, sow_in, h_in)
XS_BAD = [
    [D(2026, 3, 30), None, '猪贩子乙', '肥猪', '头', 5, 500, None, None, 7000],
    [D(2026, 3, 30), None, '猪贩子乙', '肥猪', '头', 5, 500, None, None, 7000, '没有这一批'],
    [D(2026, 3, 30), None, '不认识的客户', '猪肉', '公斤', 10, None, None, 30, 300],
]

BD_ROWS = [  # date, type, batch, sow, heads, wt, val, note
    (D(2025, 10, 20), '断奶转入', '2025-10自繁', None, 120, 720, None, None),
    (D(2025, 11, 18), '断奶转入', '2025-11自繁', None, 110, 660, None, None),
    (D(2025, 12, 15), '断奶转入', '2025-12自繁', None, 100, 600, None, None),
    (D(2026, 1, 20), '断奶转入', '2026-01自繁', None, 115, 690, None, None),
    (D(2026, 2, 25), '断奶转入', '2026-02自繁', None, 90, 540, None, None),
    (D(2025, 10, 15), '死亡', '2025-09保育', None, 2, 120, None, '腹泻'),
    (D(2025, 11, 10), '死亡', '2025-10自繁', None, 3, 30, None, None),
    (D(2025, 12, 20), '转种猪', '2025-09保育', 'S04', 8, 900, 9500, '留作后备母猪'),
    (D(2025, 12, 5), '屠宰', '2025-10自繁', None, 5, 500, None, '杀了卖肉'),
    (D(2026, 1, 5), '自用', '2025-11自繁', None, 1, 80, None, '员工食堂'),
    (D(2026, 2, 10), '盘亏', '2025-11外购', None, 2, None, None, None),
    (D(2026, 3, 15), '盘盈', '2025-11外购', None, 1, None, None, None),
    (D(2025, 12, 3), '种猪死亡', None, 'S01', 1, None, None, None),
    (D(2026, 2, 5), '种猪淘汰', None, 'S01', 2, None, None, '自宰'),
    (D(2026, 3, 20), '死亡', '2026-01外购', None, 1, 60, None, None),
    (D(2026, 3, 8), '屠宰', '2025-10自繁', None, 3, 330, None, '杀了卖白条（饭店丙）'),
]
BD_BAD = [(D(2026, 3, 21), '断奶转入', None, None, 10, None, None, None), (D(2026, 3, 21), '转种猪', '2025-12自繁', 'S04', 2, None, None, None),
          (D(2026, 3, 22), '死亡', '2026-04自繁', None, 1, None, None, None)]

LY_ROWS = [  # date, item, qty, use
    (D(2025, 10, 31), '育肥料', 4000, '2025-09保育'), (D(2025, 10, 31), '母猪料（妊娠）', 2500, '种猪群'),
    (D(2025, 10, 31), '猪瘟疫苗', 300, '制造费用'), (D(2025, 11, 30), '保育料', 3000, '2025-10自繁'),
    (D(2025, 11, 30), '保育料', 2500, '商品猪（共同）'), (D(2025, 11, 30), 'SL003', 3500, '2025-09保育'),
    (D(2025, 12, 31), '育肥料', 5000, '2025-10自繁'), (D(2025, 12, 31), '母猪料（妊娠）', 2000, '种猪群'),
    (D(2026, 1, 31), '育肥料', 6000, '商品猪（共同）'), (D(2026, 1, 31), '预混料', 10, '2025-11外购'),
    (D(2026, 2, 28), '育肥料', 8000, '2025-11外购'), (D(2026, 2, 28), '猪瘟疫苗', 200, '管理费用'),
    (D(2026, 3, 31), '母猪料（哺乳）', 1000, '种猪群'), (D(2026, 3, 31), '育肥料', -200, '2025-11外购'),
    (D(2026, 3, 31), '兽药', 30, '商品猪')]
LY_BAD = [(D(2026, 3, 31), '狗粮', 10, '种猪群'), (D(2026, 3, 31), '育肥料', 10, '隔壁猪场'), (D(2026, 3, 31), '仔猪', 1, '种猪群')]

PD_ROWS = [  # date, item, count, use (None = default 制造费用)
    (D(2025, 12, 31), '育肥料', 14200, None), (D(2026, 2, 28), '保育料', 2300, '商品猪（共同）'), (D(2026, 3, 31), '育肥料', 14750, None),
    (D(2026, 3, 31), '母猪料（妊娠）', 520, '种猪群')]
PD_BAD = [(D(2026, 3, 31), '育肥料', 100, None)]

GZ_ROWS = []  # month, emp, piece, bonus, ded
for (y, m) in MONTHS:
    for e in EMPS:
        piece = 300 if (e[0] == '张饲养员' and m in (11, 2)) else None
        bonus = 1000 if (e[0] == '李场长' and m == 12) else None
        ded = 100 if (e[0] == '钱销售' and m == 1) else None
        GZ_ROWS.append((D(y, m, 28), e[0], piece, bonus, ded))
GZ_BAD = [(D(2026, 3, 28), '张饲养员', None, None, None), (D(2026, 3, 28), '不认识的人', None, None, None)]

ZJ_ROWS = [  # date, acct, memo, inc, out, cat, party, use_in, peer, asset
    (D(2025, 10, 2), None, '收期初货款', 20000, None, None, '肉联厂甲', None, None, None),
    (D(2025, 10, 5), None, '发九月工资', None, 18000, '发工资', None, None, None, None),
    (D(2025, 10, 6), None, '付期初饲料款', None, 30000, None, '饲料公司A', None, None, None),
    (D(2025, 10, 26), None, '收猪款', 172500, None, None, '猪贩子乙', None, None, None),
    (D(2025, 10, 30), None, '十月电费', None, 3500, '电费', None, None, None, None),
    (D(2025, 10, 31), '现金', '买精液', None, 800, '精液、配种费', None, None, None, None),
    (D(2025, 11, 8), None, '付仔猪款', None, 50000, None, '种猪场C', None, None, None),
    (D(2025, 11, 15), None, '付饲料款', None, 42300, None, '饲料公司A', None, None, None),
    (D(2025, 11, 20), None, '喂料线首付', None, 30000, None, None, None, None, 'FA02'),
    (D(2025, 11, 30), None, '借款', 100000, None, '借款、还款', None, None, None, None),
    (D(2025, 12, 1), None, '收猪款', 155250, None, None, '肉联厂甲', None, None, None),
    (D(2025, 12, 5), None, '代宰费', None, 500, '屠宰加工费', '屠宰场丁', None, None, None),
    (D(2025, 12, 10), None, '拉猪运费', None, 1200, '运输费（拉猪、拉料）', None, '2025-11外购', None, None),
    (D(2025, 12, 15), '现金', '零售猪肉', 9500, None, None, '零售客户', None, None, None),
    (D(2025, 12, 20), None, '喂料线尾款', None, 30000, None, None, None, None, 'FA02'),
    (D(2025, 12, 22), None, '保温箱', None, 12000, None, None, None, None, 'FA04'),
    (D(2025, 12, 25), None, '付兽药款', None, 3700, None, '兽药店B', None, None, None),
    (D(2025, 12, 28), '老板个人卡', '招待', None, 600, '招待费', None, None, None, None),
    (D(2025, 12, 31), None, '能繁母猪补贴', 5000, None, '政府补贴（养殖补贴）', '畜牧局', None, None, None),
    (D(2026, 1, 3), None, '付一年地租', None, 24000, None, None, None, None, 'TX02'),
    (D(2026, 1, 6), None, '买种猪 S05', None, 20000, None, None, None, None, 'S05'),
    (D(2026, 1, 10), None, '付饲料款', None, 60000, None, '饲料公司A', None, None, None),
    (D(2026, 1, 12), '现金', '淘汰母猪款', 6000, None, None, '肉联厂甲', None, None, None),
    (D(2026, 1, 15), None, '提现', None, 5000, None, None, None, '现金', None),
    (D(2026, 1, 20), None, '借款利息', None, 600, '借款利息', None, None, None, None),
    (D(2026, 1, 25), '微信', '仔猪款', 8000, None, None, '猪贩子乙', None, None, None),
    (D(2026, 1, 31), None, '养殖保险', None, 2400, '养殖保险费', None, None, None, None),
    (D(2026, 2, 10), None, '股东投入', 50000, None, '股东投入', None, None, None, None),
    (D(2026, 2, 15), '现金', '场长借支', None, 2000, None, '李场长', None, None, None),
    (D(2026, 2, 18), '现金', '押金', None, 800, '押金、借支、往来', None, None, None, None),
    (D(2026, 2, 22), None, '收猪款', 181500, None, None, '肉联厂甲', None, None, None),
    (D(2026, 2, 28), None, '修产床', None, 800, '维修费', None, '种猪群', None, None),
    (D(2026, 3, 1), None, '卖皮卡', 35000, None, None, None, None, None, 'FA03'),
    (D(2026, 3, 5), None, '还借款', None, 50000, '借款、还款', None, None, None, None),
    (D(2026, 3, 10), '微信', '饭店丙结账', 2600, None, None, '饭店丙', None, None, None),
    (D(2026, 3, 15), None, '股东取款', None, 10000, '股东取款、分红', None, None, None, None),
    (D(2026, 3, 20), None, '环保罚款', None, 200, '罚款、赔偿', None, None, None, None),
    (D(2026, 3, 30), None, '印花税', None, 300, '税费', None, None, None, None),
    (D(2026, 3, 30), None, '付电费', None, 4000, None, '电力公司', None, None, None),
    (D(2026, 3, 31), None, '利息收入', 35, None, '利息收入', None, None, None, None),
]
for (y, m) in MONTHS[:-1]:            # 每个月发上个月的工资、缴社保个税（3 月的到 4 月才发）
    pay = D(y + (m == 12), m % 12 + 1, 10)
    ZJ_ROWS.append((pay, None, f'发{m}月工资', None, ('WAGE', y, m), '发工资', None, None, None, None))
    ZJ_ROWS.append((pay, None, f'缴{m}月社保个税', None, ('WH', y, m), '缴社保、个税', None, None, None, None))
ZJ_BAD = [(D(2026, 3, 31), None, '不知道是什么', None, 1000, None, None, None, None, None),
          (D(2026, 3, 31), None, '付了没选单位', None, 500, '付货款', None, None, None, None),
          (D(2026, 3, 31), None, '两边都填', 100, 100, '电费', None, None, None, None),
          (D(2026, 3, 31), None, '用在不对', None, 300, '电费', None, '隔壁猪场', None, None)]

FY_ROWS = [  # date, cat, amt, party, use_in, months, start
    (D(2025, 10, 31), '电费', 4000, '电力公司', None, None, None),
    (D(2025, 11, 30), '维修费', 1500, '修理厂', None, None, None),
    (D(2025, 12, 1), '土地租金、场地费', 12000, '村委会', None, 12, None),
    (D(2026, 1, 31), '养殖保险费', 3600, '保险公司', None, 6, D(2026, 2, 1)),
    (D(2026, 2, 28), '兽药疫苗（现付直接用掉的）', 800, '兽药店B', '2026-01外购', None, None),
    (D(2026, 3, 31), '政府补贴（养殖补贴）', 3000, '畜牧局', None, None, None),
    (D(2026, 3, 31), '办公费', 450, None, None, None, None),
]
FY_BAD = [(D(2026, 3, 31), '电费', 900, '电力公司', '2026-01外购', 3, None), (D(2026, 3, 31), '发工资', 100, None, None, None, None)]
QC_ROWS = [('应付职工薪酬', 18000), ('代扣社保个税', 2000), ('实收资本', 500000), ('种猪群待转成本（开账时的哺乳仔猪等）', 8000)]


def put_row(ws, r, cmap, keys, vals):
    for k, v in zip(keys, vals):
        if v is not None:
            ws[f'{cmap[k]}{r}'] = v


def wage_net(name, y, m, piece, bonus, ded):
    e = [x for x in EMPS if x[0] == name][0]
    base, allow, sp, sc = e[3], e[4] or 0, e[5] or 0, e[6] or 0
    gross = base + allow + (piece or 0) + (bonus or 0) - (ded or 0)
    x = gross - sp - TAX_FREE
    tax = round(max([0] + [x * rt - qd for _, rt, qd in TAX_BRACKETS]) + 1e-9, 2)
    return gross - sp - tax, sp + tax + sc


def fill_entry(wb, alloc_b=None, alloc_a=None, sowf=None, death=None):
    clean = CLEAN[0]
    j = wb[JC]
    j[f'B{SET["name"]}'] = TITLE
    j[f'B{SET["open"]}'] = OPEN
    if alloc_b:
        j[f'B{SET["alloc_b"]}'] = alloc_b
    if alloc_a:
        j[f'B{SET["alloc_a"]}'] = alloc_a
    if sowf is not None:
        j[f'B{SET["sowf"]}'] = sowf
    if death:
        j[f'B{SET["death"]}'] = death
    for rr in range(ACC0, ACC1 + 1):
        for k in ('name', 'type', 'open', 'note'):
            j[f'{ACCc[k]}{rr}'] = None
    for i, (n_, t, o, note_) in enumerate(ACCS):
        rr = ACC0 + i
        j[f'{ACCc["name"]}{rr}'], j[f'{ACCc["type"]}{rr}'], j[f'{ACCc["open"]}{rr}'], j[f'{ACCc["note"]}{rr}'] = n_, t, o, note_
    ws = wb[DW]
    for i, p in enumerate(PARTIES):
        put_row(ws, R0 + i, DWc, ['name', 'type', 'ar0', 'ap0', 'o0'], p)
        ws[f'{DWc["note"]}{R0 + i}'] = None
    if not clean:
        put_row(ws, R0 + len(PARTIES), DWc, ['name', 'type'], ('饲料公司A', '供应商'))
        put_row(ws, R0 + len(PARTIES) + 1, DWc, ['name', 'type'], ('没类型的单位', None))
    ws = wb[ML]
    for r in range(R0, ML1 + 1):
        n_ = ws[f'{MLc["name"]}{r}'].value
        if n_ in ML_SET:
            put_row(ws, r, MLc, ['code', 'unit', 'punit', 'conv', 'kgu', 'q0', 'a0'], ML_SET[n_])
    if not clean:
        last = max(r for r in range(R0, ML1 + 1) if ws[f'{MLc["name"]}{r}'].value)
        put_row(ws, last + 1, MLc, ['name', 'cat', 'unit', 'q0'], ('仔猪', '仔猪', '头', 5))
    ws = wb[YG]
    for i, e in enumerate(EMPS):
        put_row(ws, R0 + i, YGc, ['name', 'use', 'post', 'base', 'allow', 'soc_p', 'soc_c'], e)
    ws = wb[PC]
    for i, b in enumerate(BATCHES):
        put_row(ws, R0 + i, PCc, ['no', 'barn', 'h0', 'c0', 'w0'], b)
    if not clean:
        put_row(ws, R0 + len(BATCHES), PCc, ['no'], ('种猪群',))
    ws = wb[ZZ]
    for i, z in enumerate(SOWS):
        put_row(ws, R0 + i, ZZc, ['no', 'type', 'src', 'heads', 'din', 'dprod', 'cost', 'pre', 'salv', 'months'], z)
    if not clean:
        put_row(ws, R0 + len(SOWS), ZZc, ['no', 'type', 'src'], ('S99', '母猪', '外购'))
    ws = wb[GZC]
    for i, a in enumerate(FAS):
        put_row(ws, R0 + i, GDc, ['no', 'name', 'kind', 'use', 'buy', 'cost', 'pre', 'disp', 'damt', 'months'], a)
    ws = wb[TX]
    for i, t in enumerate(TXS):
        put_row(ws, R0 + i, TXc, ['no', 'name', 'use', 'cost', 'start', 'months', 'pre'], t)
    # 采购入库 (paste area A.., our header on row 4)
    ws = wb[CG]
    rows = CG_ROWS + ([None, CG_PREFILL] + CG_BAD if not clean else [])
    for i, row in enumerate(rows):
        if row:
            for c, v in enumerate(row):
                if v is not None:
                    ws.cell(R0 + 1 + i, 1 + c, v)
    for off, vals in CG_RIGHT.items():
        put_row(ws, R0 + 1 + off, CGc, ['sup_in', 'use_in', 'sow_in', 'h_in'], vals)
    ws = wb[XS]
    rows = XS_ROWS + ([None, XS_PREFILL] + XS_BAD if not clean else [])
    for i, row in enumerate(rows):
        if row:
            for c, v in enumerate(row):
                if v is not None:
                    ws.cell(R0 + 1 + i, 1 + c, v)
    for off, vals in XS_RIGHT.items():
        put_row(ws, R0 + 1 + off, XSc, ['cust_in', 'type_in', 'batch_in', 'sow_in', 'h_in'], vals)
    lists = [(BD, BDc, ['date', 'type', 'batch', 'sow', 'heads', 'wt', 'val', 'note'], BD_ROWS, BD_BAD),
             (LY, LYc, ['date', 'item', 'qty', 'use'], LY_ROWS, LY_BAD),
             (PD, PDc, ['date', 'item', 'count', 'use'], PD_ROWS, PD_BAD),
             (GZ, GZc, ['month', 'emp', 'piece', 'bonus', 'ded'], GZ_ROWS, GZ_BAD),
             (FY, FYc, ['date', 'cat', 'amt', 'party', 'use_in', 'months', 'start'], FY_ROWS, FY_BAD)]
    for sh, cm, ks, good, bad in lists:
        ws = wb[sh]
        for i, row in enumerate(good + ([] if clean else bad)):
            put_row(ws, R0 + i, cm, ks, row)
    ws = wb[ZJ]
    for i, row in enumerate(zj_rows(clean)):
        put_row(ws, R0 + i, ZJc, ['date', 'acct', 'memo', 'inc', 'out', 'cat', 'party', 'use_in', 'peer', 'asset'], row)
    ws = wb[QC]
    for r in range(R0, QC1 + 1):
        ws[f'{QCc["item"]}{r}'] = None
    for i, (it, amt) in enumerate(QC_ROWS):
        put_row(ws, R0 + i, QCc, ['item', 'amt'], (it, amt))


def zj_rows(clean):
    out = []
    for row in sorted(ZJ_ROWS, key=lambda x: x[0]) + ([] if clean else ZJ_BAD):
        row = list(row)
        if isinstance(row[4], tuple):
            kind, y, m = row[4]
            tot = 0
            for (d, n_, pc, bn, de) in GZ_ROWS:
                if (d.year, d.month) == (y, m):
                    net, wh = wage_net(n_, y, m, pc, bn, de)
                    tot += net if kind == 'WAGE' else wh
            row[4] = round(tot + 1e-9, 2)
        out.append(tuple(row))
    return out
