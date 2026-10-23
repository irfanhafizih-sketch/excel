"""Move her 2026 tables (A080/原版/A080_加油站日常表格.xls) into the A080 entry book.
  每日销售记录（1.1-8.23）: one row per nozzle per day → 加油日报 (readings as she wrote them; 起码 typed only where it is not the last 止码;
                          on days where she wrote 3号机's two nozzles the other way round, the row goes to the nozzle whose last reading
                          it continues; returns to the tank from her notes; the last day's reading was taken on 8-24 22:04, so it is dated 8-24)
  每日销售记录（8.1-9.30）: 8-25～9-30 only has the system's daily totals → summary rows (汽油→1号罐; 柴油 split 2号罐/3号罐 by 2号机's
                          meter share after it was repaired, 8-15～8-24; 计量 litres back to the tank), discounts, the daily 挂账 by person
  客户加油记账记录: 米老板's credit list → 挂账登记; other credit from her notes and the daily sheets
  采购入库台账（实际）: the six deliveries (tons, price, freight, density, levels) → 油品进货; levels before deliveries → 油罐盘点
  采购入库台账（旧表）: opening stock (结转25年) → 油罐、商品资料; non-oil purchases → 商品进出
  现金流水总表: every row → 资金流水 (accounts, categories mapped, 营业日期 from the memo, parties)
  员工报销核销: staff advances → 费用登记 (goods bought by staff → 商品进出)
NOTES lists what was assumed or left out; verify() compares the result with her own totals."""
import datetime as dt
import re
import xlrd
from layout80 import *

D = dt.date
NOTES = []
ASSUME = []
OPEN = D(2026, 1, 1)
TANK_OF = {1: '1号罐', 2: '2号罐', 3: '3号罐'}
DIESEL_SPLIT = 0.439          # 2号机's share of diesel in 8-15～8-24, after it was repaired (2,001.61 of 4,557.76 litres)
# fee taken off the scan / POS money paid into the 公户 (her cash book has what arrived): from her 「公户已入（未扣手续费）」,
# July 工行 62,713.34 → 62,470.79 arrived, August 农信 101,892.06 → 101,657.43; POS 392 → 389.65
SCAN_FEE = {'工行（对公）': 0.00387, '农信（公户）': 0.0023}
POS_FEE = 0.006


def xdate(book, v):
    if isinstance(v, float) and v > 0:
        return xlrd.xldate.xldate_as_datetime(v, book.datemode).date()
    return None


def num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return float(v) if num(v) else 0.0


def r2(x):
    return round(x + (1e-9 if x >= 0 else -1e-9), 2)


# ============================================================================= master data
ACCOUNTS = [('工行（对公）', '公户', '加油站', 14304, '科目表里叫「工行（公户）」'), ('农信（公户）', '公户', '加油站', 0, '8 月起扫码入农信'),
            ('出纳（建行）', '私户', '杨安娜', 5080.46, ''), ('出纳（个人）', '个人代收', '杨安娜', 33538.29, '出纳个人微信代收'),
            ('捎吉玛', '个人代收', '捎吉玛', 0, '加油员个人微信代收'), ('乌尼尔婶婶', '私户', '乌尼尔婶婶', 0, '投资人'),
            ('法人（工行）', '私户', '法人', 0, ''), ('郝日娃（法人）', '私户', '郝日娃', 0, ''), ('现金', '现金', '加油站', 0, ''),
            ('农家乐', '其他', '', 1378.87, '科目表的期初，2026 年没有流水')]
TANKS = [('1号罐', '汽油', 50000, 41070, 200832.3, 5000, '92号（1号机两把枪：92号、95号）'),
         ('2号罐', '柴油', 50000, 11024, 59860.32, 5000, '开账是 -20号'), ('3号罐', '柴油', 50000, 32074, 161652.96, 5000, '开账是 -35号')]
NOZZLES = [('1号机1枪', '1号机', '1号罐', '92号', 217664.88), ('1号机2枪', '1号机', '1号罐', '95号', 21831.37),
           ('2号机1枪', '2号机', '2号罐', '-20号', 87602.06), ('2号机2枪', '2号机', '2号罐', '-20号', 119905.8),
           ('3号机1枪', '3号机', '3号罐', '-35号', 6420.22), ('3号机2枪', '3号机', '3号罐', '-35号', 31632.6)]
FUELS = [('92号', '汽油', 8.18), ('95号', '汽油', 8.7), ('0号', '柴油', 8.05), ('-10号', '柴油', 7.2), ('-20号', '柴油', 7.3), ('-35号', '柴油', 7.66)]
GOODS = [('尿素20L', 'NS20', '20L', '桶', 60, 1, 40), ('尿素10L', 'NS10', '10L', '桶', 35, 0, 0), ('防冻液红', 'FDYH', '红', '桶', 35, 3, 59.64),
         ('防冻液绿', 'FDYL', '绿', '桶', 35, 2, 39.76), ('玻璃水', 'BLS', '', '个', 10, 7, 35), ('油桶10L', 'YT10', '10L', '个', 35, 2, 72.86),
         ('油桶20L', 'YT20', '20L', '个', 45, 2, 61.34), ('油桶30L', 'YT30', '30L', '个', 55, 2, 37.6), ('矿泉水', 'KQS', '箱', '箱', 24, 0, 0)]
STAFF = [('杨安娜', '出纳、安全员', 5000, D(2026, 2, 1), None, 0, '流水里没有 1 月工资，先从 2 月起算（待确认）'),
         ('捎吉玛', '加油员', 5000, None, None, 5000, '开账欠 2025 年 12 月工资（1-28 发的「2025.12-2026.1 工资」）'),
         ('刘旺霞', '报税会计', 800, None, None, 4800, '开账欠 2025 年下半年（1-6 发的）；半年付一次')]
PARTIES = [  # name, kind, ar0, ap0, oar0, oap0, note
    ('米老板', '挂账客户', 25911, 0, 0, 0, '2025 年欠 25,911（2-12、4-2 还清）；中威公司、米建飞替他付'),
    ('米老板弟弟（缘分）', '挂账客户', 0, 0, 0, 0, '每日销售记录写「米老板及弟弟」的，米老板记账本以外的部分'),
    ('额尔和图嘎查', '挂账客户', 9956.88, 0, 0, 0, '2025 年欠 9,956.88（1-19 还清）'),
    ('榆林王老板', '挂账客户', 5000, 0, 0, 0, '2025 年油款，2-9 还了 5,000（还欠多少待确认）'),
    ('湖北长风石油（潘老板）', '挂账客户', 0, 0, 0, 0, '预付 5 万＋补打 1,613.42；加油明细待补'),
    ('滑雪场（文旅公司）', '挂账客户', 0, 0, 0, 0, ''),
    ('鄂尔多斯市银盛建筑有限公司', '挂账客户', 0, 0, 0, 0, '小杨；预付 1.3 万'),
    ('内蒙古长盛建设工程有限公司', '挂账客户', 0, 0, 0, 0, '开票走账'),
    ('三卡车司机', '挂账客户', 0, 0, 0, 0, '4-28 加油 4,645，当天姑姑说已还（转婶婶）'),
    ('塔米拉', '挂账客户', 0, 0, 0, 0, '5-8 加油 5,606.42（付没付待确认）'),
    ('德力格尔', '挂账客户', 0, 0, 0, 0, '9 月修路油款（9-30 付 27,268.3）；6-4 加油 6,000'),
    ('苏勒德', '挂账客户', 0, 0, 0, 0, '每日销售记录写「呼庆图（苏勒德）」'),
    ('杨巴雅尔', '挂账客户', 0, 0, 0, 0, '每日销售记录写「呼庆图（杨巴雅尔）」「米、巴」'),
    ('申喜平', '挂账客户', 0, 0, 0, 0, '9-13 欠 200'),
    ('刘海军', '挂账客户', 0, 0, 0, 0, '9-23 加油 9,221.02（私户已付，对公支付后退回）'),
    ('养护站', '挂账客户', 0, 0, 0, 0, '开票走账'),
    ('零散挂账', '挂账客户', 0, 0, 0, 0, ''),
    ('呼庆图', '投资人', 0, 0, 0, 0, '法人／负责人：加油记账不付款。之后要付钱的话类型改成挂账客户'),
    ('乌尼尔婶婶', '投资人', 0, 0, 0, 0, '投资人（姑姑？）；叔叔加油也记她'),
    ('本站自用', '自用', 0, 0, 0, 0, '本站业务用油'),
    ('科瑞达石油', '供应商', 0, 0, 0, 0, '0号柴油（对接人窦玉坤）'),
    ('延长石油', '供应商', 0, 0, 0, 0, '陕西榆林、靖边（对接人刘怀权）'),
    ('宁鲁石化（汉能）', '供应商', 0, 0, 0, 0, '对接人窦玉坤；先打款，多退少补'),
    ('恒有化工', '供应商', 0, 0, 0, 0, ''),
    ('润广石化', '供应商', 0, 0, 0, 0, ''),
    ('高飞润滑油', '供应商', 0, 0, 0, 0, '尿素、玻璃水'),
    ('拼多多', '供应商', 0, 0, 0, 0, '防冻液、油桶'),
    ('银军运输', '运输', 0, 0, 0, 0, ''),
    ('油车司机', '运输', 0, 0, 0, 0, '直接付给司机的运费'),
    ('过磅站', '运输', 0, 0, 0, 0, '过磅费（薛双全）'),
    ('亿安消防', '供应商', 0, 0, 0, 0, ''),
    ('杨安娜', '员工', 0, 3699.5, 0, 0, '出纳；开账欠她 2025 年垫付的 3,699.50（1-25 报销）'),
    ('捎吉玛', '员工', 0, 0, 0, 0, '加油员；1-30 借用现金 1,000（流水里没看到还）'),
    ('刘旺霞', '员工', 0, 0, 0, 0, '报税会计'),
    ('郝日娃', '员工', 0, 0, 0, 0, '法人账户「郝日娃（法人）」'),
    ('韩少杰', '个人', 0, 0, 0, 0, '国能e购平台使用费：出纳垫付商贸、新力各 300，1-25 退回 600'),
]


# ============================================================================= credit, goods and returns from her notes
NOTE_CREDIT = [  # date, customer, item, qty, amount, note (from 每日销售记录 备注)
    (D(2026, 1, 2), '乌尼尔婶婶', '-35号', 1043.29, 6990, '乌尼尔婶婶打油1043.29升，6990元'),
    (D(2026, 1, 12), '乌尼尔婶婶', '-35号', 991.2, 6641, '叔叔加油6641元，991.2升（记在婶婶）'),
    (D(2026, 1, 31), '滑雪场（文旅公司）', '92号', 224.12, 1385, '滑雪场加油92号，未付款，待开票'),
    (D(2026, 1, 31), '滑雪场（文旅公司）', '-35号', 216.52, 1429, '滑雪场加油-35号，未付款，待开票'),
    (D(2026, 2, 13), '米老板弟弟（缘分）', '', None, 354, '米老板弟弟（缘分）赊账399，包括一个油桶（油桶 45 记商品）'),
    (D(2026, 2, 13), '米老板弟弟（缘分）', '油桶20L', 1, 45, '赊账的油桶（规格待确认）'),
    (D(2026, 3, 16), '额尔和图嘎查', '92号', None, 429, '嘎查加油429元'),
    (D(2026, 3, 16), '额尔和图嘎查', '0号', 1054.02, None, '嘎查加油583.45升+470.57升（7-21 还 6,732）'),
    (D(2026, 3, 26), '湖北长风石油（潘老板）', '', None, 51613.42, '预付 3 万＋2 万＋补打 1,613.42 加的油；哪天加的待补'),
    (D(2026, 4, 10), '乌尼尔婶婶', '0号', 994.47, 6643, '乌尼尔婶婶打油994.47升，6643元'),
    (D(2026, 4, 11), '鄂尔多斯市银盛建筑有限公司', '0号', None, 9990, '预付1.3万加油（按+0.5开专票）'),
    (D(2026, 4, 11), '鄂尔多斯市银盛建筑有限公司', '0号', None, 2644, '预付1.3万加油'),
    (D(2026, 4, 11), '鄂尔多斯市银盛建筑有限公司', '92号', None, 75, '预付1.3万加油'),
    (D(2026, 4, 28), '三卡车司机', '0号', 776.82, 4645, '三卡车加油1627、2294、802，按5.98，合计4645，姑姑说已支付'),
    (D(2026, 5, 8), '塔米拉', '0号', 937.53, 5606.42, '塔米拉加油5606.42（937.53升，5.98）'),
    (D(2026, 5, 24), '乌尼尔婶婶', '0号', 1020.41, 6000, '乌尼尔婶婶打油1020.41升，6000元'),
    (D(2026, 5, 27), '本站自用', '92号', 67.66, 525, '呼庆图加油，报去东胜培训油费'),
    (D(2026, 6, 4), '德力格尔', '0号', 1020.41, 6000, '德力格尔加油6000（1020.41升）'),
    (D(2026, 7, 25), '本站自用', '92号', None, 224.12, '修加油机的赵凯峰加油，未收钱'),
]
GOODS_SALES = [  # date, item, qty, amount
    (D(2026, 1, 9), '防冻液绿', 1, 35), (D(2026, 1, 24), '防冻液绿', 1, 35), (D(2026, 1, 27), '尿素20L', 1, 65), (D(2026, 1, 28), '尿素20L', 1, 65),
    (D(2026, 2, 5), '尿素20L', 1, 60), (D(2026, 2, 6), '防冻液红', 1, 30), (D(2026, 2, 10), '玻璃水', 1, 15), (D(2026, 2, 12), '尿素20L', 2, 120),
    (D(2026, 2, 21), '尿素20L', 1, 60), (D(2026, 2, 27), '尿素20L', 1, 60), (D(2026, 2, 28), '尿素20L', 1, 60), (D(2026, 3, 6), '尿素10L', 1, 30),
    (D(2026, 3, 13), '尿素10L', 1, 35), (D(2026, 3, 16), '尿素20L', 1, 60), (D(2026, 3, 22), '油桶30L', 1, 55), (D(2026, 3, 24), '尿素20L', 1, 40),
    (D(2026, 4, 2), '玻璃水', 2, 20), (D(2026, 4, 18), '尿素20L', 1, 60), (D(2026, 5, 1), '尿素20L', 1, 60), (D(2026, 5, 3), '尿素20L', 1, 60),
    (D(2026, 5, 3), '尿素10L', 1, 35), (D(2026, 5, 23), '尿素20L', 1, 60), (D(2026, 5, 31), '油桶30L', 1, 55), (D(2026, 6, 1), '尿素10L', 1, 32),
    (D(2026, 6, 6), '油桶10L', 1, 35), (D(2026, 6, 9), '矿泉水', 1, 24), (D(2026, 6, 16), '尿素10L', 1, 35), (D(2026, 6, 18), '油桶20L', 2, 90),
    (D(2026, 6, 18), '尿素10L', 1, 35), (D(2026, 6, 26), '玻璃水', 1, 8), (D(2026, 6, 30), '尿素20L', 1, 60), (D(2026, 7, 6), '尿素10L', 1, 35),
    (D(2026, 7, 9), '尿素20L', 1, 60), (D(2026, 7, 31), '防冻液红', 1, 35),
    (D(2026, 8, 5), '尿素20L', 1, 65), (D(2026, 8, 11), '油桶10L', 1, 35), (D(2026, 8, 15), '油桶20L', 1, 45), (D(2026, 8, 16), '尿素10L', 1, 35),
    (D(2026, 8, 17), '防冻液红', 1, 30), (D(2026, 8, 23), '尿素10L', 1, 35), (D(2026, 8, 24), '尿素20L', 1, 65), (D(2026, 9, 14), '尿素20L', 1, 60),
    (D(2026, 9, 14), '玻璃水', 1, 20)]
GOODS_BUY = [  # date, item, qty, amount, supplier, note
    (D(2026, 1, 28), '防冻液绿', 2, 31.38, '拼多多', '旧表 FL2'), (D(2026, 1, 29), '尿素20L', 5, 200, '高飞润滑油', '旧表 N2'),
    (D(2026, 3, 1), '尿素10L', 4, 80, '高飞润滑油', '旧表 N3'), (D(2026, 3, 1), '尿素20L', 4, 160, '高飞润滑油', '旧表 N4'),
    (D(2026, 3, 1), '玻璃水', 12, 34.8, '高飞润滑油', '旧表 BLS2'), (D(2026, 3, 28), '尿素10L', 3, 60, '高飞润滑油', '旧表 N5'),
    (D(2026, 3, 28), '尿素20L', 3, 120, '高飞润滑油', '旧表 N6'), (D(2026, 5, 7), '尿素20L', 4, 160, '高飞润滑油', '流水：采购4桶20kg尿素'),
    (D(2026, 5, 22), '防冻液绿', 2, 39.8, '杨安娜', '报销：防冻液2瓶'), (D(2026, 5, 25), '尿素10L', 6, 132, '高飞润滑油', '流水：尿素6桶（10kg），收据'),
    (D(2026, 6, 9), '油桶20L', 4, 107.18, '杨安娜', '报销：4个油桶（规格待确认）'),
    (D(2026, 8, 6), '尿素20L', 6, 248, '杨安娜', '流水：报销出纳采购尿素费用 248（桶数是估的）'),
    (D(2026, 9, 3), '防冻液红', 2, 49.11, '杨安娜', '报销：防冻液2瓶'), (D(2026, 10, 8), '尿素20L', 4, 160, '杨安娜', '报销：大桶尿素4桶'),
    (D(2026, 10, 8), '尿素10L', 2, 40, '杨安娜', '报销：小桶尿素2桶')]
RETURNS = {  # (date, nozzle) -> litres back to the tank, note
    (D(2026, 4, 18), '2号机1枪'): (17.4, '111元柴油加错了，已回罐（111÷6.38）'),
    (D(2026, 4, 27), '1号机1枪'): (22.86, '油气回收检测，已回罐'), (D(2026, 4, 27), '1号机2枪'): (15.32, '油气回收检测，已回罐'),
    (D(2026, 6, 1), '1号机1枪'): (270, '计量鉴定，已回罐'), (D(2026, 6, 1), '1号机2枪'): (300, '计量鉴定，已回罐'),
    (D(2026, 6, 1), '3号机1枪'): (300, '计量鉴定，已回罐'), (D(2026, 6, 1), '3号机2枪'): (200, '计量鉴定，已回罐'),
    (D(2026, 7, 1), '1号机1枪'): (5, '测试液位仪，已回罐'), (D(2026, 7, 1), '1号机2枪'): (10, '测试液位仪，已回罐'),
    (D(2026, 7, 1), '3号机1枪'): (5, '测试液位仪，已回罐'), (D(2026, 7, 1), '3号机2枪'): (5, '测试液位仪，已回罐'),
    (D(2026, 7, 25), '2号机1枪'): (8.2, '二号机修好重新启用的测试油，已回罐（油管系统表：二号机共 14.73＝8.2＋6.53）'),
    (D(2026, 7, 25), '2号机2枪'): (6.53, '二号机修好重新启用的测试油，已回罐（油管系统表：二号机共 14.73＝8.2＋6.53）'),
    (D(2026, 7, 25), '1号机2枪'): (0.22, '调试产生虚值'),
    (D(2026, 8, 14), '2号机1枪'): (200, '计量 400 升（油管系统表），二号机两把枪各 200 升（待确认）'),
    (D(2026, 8, 14), '2号机2枪'): (200, '计量 400 升（油管系统表），二号机两把枪各 200 升（待确认）'),
}
# 2号机 换主板 on 8-13: the counter restarted from 0; what it shows that day is test oil (her sheet has 100.45→9.75, -90.70 litres)
RESET = {(D(2026, 8, 13), '2号机1枪'), (D(2026, 8, 13), '2号机2枪')}


# ============================================================================= helpers for the cash book
PARTY_KEYS = [('科瑞达', '科瑞达石油'), ('汉能', '宁鲁石化（汉能）'), ('宁鲁', '宁鲁石化（汉能）'), ('延长', '延长石油'), ('银军', '银军运输'),
              ('米老板', '米老板'), ('米建飞', '米老板'), ('中威', '米老板'), ('额尔和图', '额尔和图嘎查'), ('嘎查', '额尔和图嘎查'),
              ('榆林', '榆林王老板'), ('长风', '湖北长风石油（潘老板）'), ('滑雪场', '滑雪场（文旅公司）'), ('银盛', '鄂尔多斯市银盛建筑有限公司'),
              ('长盛', '内蒙古长盛建设工程有限公司'), ('三司机', '三卡车司机'), ('德力格尔', '德力格尔'), ('刘海军', '刘海军'),
              ('养护站', '养护站'), ('韩少杰', '韩少杰')]


def party_of(memo, default=None):
    for k, v in PARTY_KEYS:
        if k in memo:
            return v
    return default


def belong_of(memo):
    m = re.search(r'(\d{2,4})[年/](\d{1,2})[月/](\d{1,2})', memo)
    if not m:
        return None
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    y = 2000 + y if y < 100 else y
    if y == 2025 and mo != 12:
        y = 2026                    # her typo: 「2025年1月2日收入」 on 2026-01-02
    try:
        return D(y, mo, d)
    except ValueError:
        return None


def month_of(memo, date):
    """所属月份 of a wage row"""
    if '2025年下半年' in memo:
        return D(2025, 12, 1)
    if '上半年' in memo:
        return D(2026, 6, 1)
    if '2025.12-2026.1' in memo:
        return D(2026, 1, 1)
    m = re.search(r'(\d{1,2})月', memo)
    if m:
        return D(2026, int(m.group(1)), 1)
    return None


def staff_of(memo, emp):
    for n in ('杨安娜', '捎吉玛', '郝日娃'):
        if n in memo:
            return n
    if '会计' in memo:
        return '刘旺霞'
    return emp if emp in ('杨安娜', '捎吉玛', '刘旺霞', '郝日娃') else None


def tax_of(memo, date):
    """(category, 所属月份) of a 缴税 row"""
    prev = D(date.year, date.month, 1) - dt.timedelta(days=1)
    prev = D(prev.year, prev.month, 1)
    m9 = re.match(r'(\d{1,2})月', memo)
    if '补缴2025年' in memo:
        return '增值税', D(2025, 12, 1)
    if '城镇建设' in memo:
        return '城建税及附加', D(2025, 12, 1)
    if '印花税' in memo:
        if '一季度' in memo:
            return '印花税', D(2026, 3, 1)
        if '二季度' in memo:
            return '印花税', D(2026, 6, 1)
        return '印花税', D(2026, int(m9.group(1)), 1) if m9 else None
    if '土地使用税' in memo or '房产税' in memo:
        return '房产税土地使用税', None
    if '增值税' in memo:
        return '增值税', D(2026, int(m9.group(1)), 1) if m9 else None
    if any(k in memo for k in ('教育费附加', '城市维护', '地方教育', '水利')):
        return '城建税及附加', D(2026, int(m9.group(1)), 1) if m9 else None
    # 工会经费 (and the one with no memo): the month before
    return '工会经费', D(2026, int(m9.group(1)), 1) if m9 else prev


def expense_cat(cat, memo):
    """her 安全经费 / 管理费 / 电、网及办公用品 / 赠品采购 → our category (报销 rows handled before)"""
    if '应急预案' in memo:
        return '应急预案', None
    if any(k in memo for k in ('检测报告', '油气回收报告', '防雷检测', '电气检测')):
        return '检测报告费', None
    if '安责险' in memo:
        return '安全责任险', None
    if '主板更换' in memo or '油管系统安装' in memo:
        return '设备购置', None
    if '宽带' in memo or '网费' in memo:
        return '宽带网费', (6 if '7-12月' in memo else None)
    if any(k in memo for k in ('电费', '采暖', '商电', '0262', '2635')):
        return '电费', None
    if '过路费' in memo or '住宿' in memo:
        return '差旅交通', None
    if '烟' in memo:
        return '业务招待', None
    if '维修' in memo and cat == '安全经费':
        return '设备维修费', None
    if cat == '安全经费':
        return '安全经费', None
    if cat == '赠品采购':
        return '赠品采购', None
    if any(k in memo for k in ('打印', '打印机', '办公', '交换机', '灯泡', '插板', '主板', '清灰', '硅脂', '音响', '小票机', '支付提示', '二维码',
                               '证件照')):
        return '办公费', None
    return '管理杂费', None


# ============================================================================= read her workbook
class Her:
    def __init__(self, path):
        self.book = xlrd.open_workbook(path)
        self.nozzle_rows()
        self.system_rows()
        self.credit_rows()
        self.cash_rows()
        self.advance_rows()

    def sheet(self, name):
        return self.book.sheet_by_name(name)

    def nozzle_rows(self):
        sh = self.sheet('每日销售记录（1.1-8.23）')
        self.noz = []
        for r in range(2, sh.nrows):
            v = [sh.cell_value(r, c) for c in range(17)]
            d = xdate(self.book, v[0])
            if not d:
                continue
            self.noz.append(dict(row=r + 1, date=d, noz=f'{int(v[2])}号机{int(v[3])}枪', prod=str(v[4]).strip(), staff=str(v[5]).strip(),
                                 t_end=str(v[8]).strip(), start=v[7] if num(v[7]) else None, end=v[9] if num(v[9]) else None,
                                 price=v[10] if num(v[10]) else None, qty=N(v[11]), amt=N(v[12]), stock=v[13], note=str(v[16]).strip()))

    def system_rows(self):
        sh = self.sheet('每日销售记录（8.1-9.30）')
        self.sysd = {}
        for r in range(sh.nrows):
            if sh.cell_type(r, 0) != xlrd.XL_CELL_DATE:
                continue
            d = xdate(self.book, sh.cell_value(r, 0))
            v = [sh.cell_value(r, c) if c < sh.ncols else '' for c in range(21)]
            block_aug = d >= D(2026, 8, 1)
            self.sysd[d] = dict(gq=N(v[1]), ga=N(v[3]), dq=N(v[4]), da=N(v[6]), credit=N(v[12]), who=str(v[13]).strip(), disc=N(v[14]),
                                loss=N(v[15]), calq=v[16], cala=N(v[17]), goods=N(v[19]) if block_aug else 0,
                                note=str(v[20] if block_aug else v[19]).strip())

    def credit_rows(self):
        sh = self.sheet('客户加油记账记录（非全部）')
        self.mi = []
        for r in range(2, sh.nrows):
            d = xdate(self.book, sh.cell_value(r, 1))
            qty = sh.cell_value(r, 3)
            if not d or not num(qty):
                continue
            prod = sh.cell_value(r, 2)
            prod = {-35: '-35号', -20: '-20号', 0: '0号', 92: '92号', 95: '95号'}[int(prod)]
            self.mi.append(dict(date=d, prod=prod, qty=float(qty), price=float(sh.cell_value(r, 4)), dprice=float(sh.cell_value(r, 5)),
                                amt=float(sh.cell_value(r, 6)), due=float(sh.cell_value(r, 7)), note=str(sh.cell_value(r, 8)).strip()))

    def cash_rows(self):
        sh = self.sheet('现金流水总表')
        self.cash = []
        for r in range(4, sh.nrows):
            v = [sh.cell_value(r, c) for c in range(15)]
            if not num(v[0]) or not num(v[1]):
                continue
            d = D(2026, int(v[0]), int(v[1]))
            self.cash.append(dict(row=r + 1, date=d, vno=str(v[2]).replace('.0', ''), acct=str(v[3]).strip(), cat=str(v[4]).strip(),
                                  memo=str(v[5]).strip(), inc=v[6] if num(v[6]) else None, out=v[7] if num(v[7]) else None,
                                  dept=str(v[8]).strip(), emp=str(v[9]).strip(), cus=str(v[10]).strip(), sup=str(v[11]).strip(),
                                  note=str(v[14]).strip()))

    def advance_rows(self):
        sh = self.sheet('员工报销核销')
        self.adv = []
        cols = {7: '安全经费', 8: '水电网', 9: '赠品采购', 10: '办公费', 11: '差旅费', 12: '其他', 13: '车用品采购'}
        for r in range(3, sh.nrows):
            d = xdate(self.book, sh.cell_value(r, 0))
            if not d:
                continue
            amt = sh.cell_value(r, 3)
            kind = None
            for c, k in cols.items():
                if num(sh.cell_value(r, c)) and sh.cell_value(r, c) != 0:
                    kind = k
            self.adv.append(dict(row=r + 1, date=d, who=str(sh.cell_value(r, 1)).strip(), memo=str(sh.cell_value(r, 2)).strip(), amt=float(amt),
                                 paid=xdate(self.book, sh.cell_value(r, 5)), kind=kind,
                                 belong=xdate(self.book, sh.cell_value(r, 22)) if sh.ncols > 22 else None))


# ============================================================================= build the rows
def advance_cat(a):
    m, k = a['memo'], a['kind']
    if k == '车用品采购' or any(x in m for x in ('防冻液', '油桶', '尿素')):
        return None                                         # goods → 商品进出
    if m == '过磅费':
        return None                                         # the 10-9 delivery's weighing fee
    if k == '水电网' or any(x in m for x in ('电费', '采暖', '商电')):
        return '电费'
    if k == '赠品采购' or any(x in m for x in ('手套', '抽纸', '湿巾', '香薰')):
        return '赠品采购'
    if k == '差旅费' or '住宿' in m:
        return '差旅交通'
    if '培训费' in m:
        return '安全经费'
    if k == '安全经费' or any(x in m for x in ('鞋', '探测', '漏斗', '采样桶', '防爆', '消防', '密度', '温度计', '绝缘', '铜锁', '标志牌', '线槽',
                                                '切断阀', '网线', '管线', '螺母', '密封圈', '监控', '线路图')):
        return '安全经费'
    if k == '其他' or '回扣' in m:
        return '管理杂费'
    return '办公费'


def build(path):
    NOTES.clear()
    ASSUME.clear()
    her = Her(path)
    out = dict(rb=[], ga=[], jh=[], pd=[], spj=[], zj=[], fy=[], tz=[], her=her)
    _rb(her, out)
    _ga(her, out)
    _jh_pd(her, out)
    _spj(her, out)
    _zj(her, out)
    _fy(her, out)
    return out


def _rb(her, out):
    rb = out['rb']
    last = {n[0]: dict(end=n[4], prod=n[3], price=None) for n in NOZZLES}
    disc_day = {}
    for d, s in her.sysd.items():                      # July and 8-1～8-24 discounts from the daily sheets
        if s['disc'] and d <= D(2026, 8, 24):
            disc_day[d] = disc_day.get(d, 0) + s['disc']
    skipped = 0
    swapped = []
    for x in her.noz:
        d = x['date']
        if x['row'] >= 1497:                              # last block: read on 8-24 22:04
            d = D(2026, 8, 24)
        key = (x['date'], x['noz'])                       # her label (RETURNS / RESET use it)
        n = x['noz']
        if x['end'] is None and x['start'] is None and x['qty'] == 0:
            skipped += 1
            continue
        notes = [x['note']] if x['note'] else []
        if x['start'] is not None and key not in RESET and abs(x['start'] - last[n]['end']) > 0.005:
            for m in last:                                # 1枪 / 2枪 written the other way round: follow the readings
                if m != n and m[:3] == n[:3] and abs(x['start'] - last[m]['end']) <= 0.005:
                    notes.append(f'原表写的是{n}，读数接的是{m}（这几天两把枪写反了）')
                    swapped.append(d)
                    n = m
                    break
        r = dict(date=d, noz=n, staff=x['staff'] or None)
        lv = last[n]
        start = 0.0 if key in RESET else x['start']
        if start is not None and abs(start - lv['end']) > 0.005:
            r['start'] = start
        if x['end'] is not None:
            r['end'] = x['end']
        else:
            r['qty_in'] = x['qty']
        if x['prod'] != lv['prod']:
            r['prod'] = x['prod']
        if x['price'] is not None and (x['price'] != lv['price'] or 'prod' in r):
            r['price'] = x['price']
        if key in RETURNS:
            q, why = RETURNS[key]
            r['ret'] = q
            notes.append(why if not x['note'] else f'回罐 {q} 升' + (why[why.index('（'):] if '（' in why else ''))
        if key in RESET:
            r['ret'] = x['end']
            notes.append(f'二号机换主板，计数器从 0 开始；当天的 {x["end"]} 升是换主板的测试油，已回罐（油管系统：计量 24.49 升；'
                         f'原表起码 {x["start"]}、售油量 {x["qty"]:.2f}）')
        if re.search(r'优惠(\d+)', x['note']):
            r['disc'] = float(re.search(r'优惠(\d+)', x['note']).group(1))
        if x['row'] >= 1497:
            notes.append('下班读数是 8月24日22:04，算到 8-24（油管系统汇总从 8-25 起）')
        if d == D(2026, 7, 11) and '调油前' in x['note']:
            r['time'] = dt.time(19, 4)
        if notes:
            r['note'] = '；'.join(notes)
        rb.append(r)
        if x['end'] is not None:
            lv['end'] = x['end']
        elif start is not None:
            lv['end'] = start + x['qty']
        lv['prod'] = x['prod']
        if x['price'] is not None:
            lv['price'] = x['price']
    # discounts recorded in the daily sheets (抹零、少收): on the first 1号机1枪 row of the day (7-28 on 2号机1枪, her note)
    for d, v in sorted(disc_day.items()):
        target = '2号机1枪' if d == D(2026, 7, 28) else '1号机1枪'
        rows = [r for r in rb if r['date'] == d and r['noz'] == target]
        if rows:
            rows[0]['disc'] = round(N(rows[0].get('disc')) + v, 2)
        else:
            NOTES.append(f'{d} 的优惠 {v} 没有对应的读数行，没搬')
    NOTES.append(f'每日销售记录（1.1-8.23）没有读数、售油量 0 的 {skipped} 行（停用的油枪）没搬')
    if swapped:
        NOTES.append(f'3号机两把枪的读数有 {len(swapped)} 行写反了（{min(swapped):%m-%d}～{max(swapped):%m-%d}），按读数接到对的枪（备注有写）')
    # 8-25～9-30: system totals (her 计量 and 损耗 are taken off the sales: 计量 litres went back to the tank; 损耗 is money)
    for d in sorted(her.sysd):
        if d < D(2026, 8, 25):
            continue
        s = her.sysd[d]
        notes = ['油管系统每日汇总（92号、95号合计）']
        gq, ga, ret, disc = s['gq'], s['ga'], 0.0, s['disc']
        avg = rp = s['ga'] / s['gq']                     # rp: price of the litres back to the tank (回罐金额)
        if num(s['calq']) and s['calq']:
            ret, ga, rp = s['calq'], ga - s['cala'], s['cala'] / s['calq']
            notes.append(f'计量 {s["calq"]} 升（{s["cala"]} 元）已回罐')
        elif s['cala']:
            ret, ga = r2(s['cala'] / avg), ga - s['cala']
            notes.append(f'计量金额 {s["cala"]} 元没写升数（{s["note"]}），按当天汽油均价算 {ret} 升回罐')
        if s['loss'] and '抬枪' in s['note']:
            q = r2(s['loss'] / avg)
            ret, ga = ret + q, ga - s['loss']
            notes.append(f'{s["note"]}：损耗 {s["loss"]} 元没出油，按当天汽油均价算 {q} 升回罐')
        elif s['loss'] and '逃单' not in s['note']:
            disc += s['loss']
            notes.append(f'损耗 {s["loss"]} 元记优惠（原表：{s["note"]}）')
        g = dict(date=d, tank='1号罐', prod='92号', qty_in=r2(gq - ret), amt_in=r2(ga), note='；'.join(notes))
        if ret:
            g['ret'] = ret
            g['price'] = round(rp, 4)
        if disc:
            g['disc'] = round(disc, 2)
        rb.append(g)
        dq2, da2 = r2(s['dq'] * DIESEL_SPLIT), r2(s['da'] * DIESEL_SPLIT)
        for tank, q, a in (('2号罐', dq2, da2), ('3号罐', round(s['dq'] - dq2, 2), round(s['da'] - da2, 2))):
            if q or a:
                rb.append(dict(date=d, tank=tank, prod='0号', qty_in=q, amt_in=a,
                               note=f'油管系统每日汇总，柴油按二号机修好后（8-15～8-24）的读数 2号机占 {DIESEL_SPLIT:.1%} 分两个罐（待按逐枪数补）'))
    ASSUME.append(f'8-25～9-30 只有油管系统每日汇总：汽油记 1号罐 92号（含 95号），柴油按二号机修好后（8-15～8-24）的逐枪读数 2号机占 '
                  f'{DIESEL_SPLIT:.1%} 分到 2号罐、3号罐')


def mi_amount(m):
    return m['qty'] * m['price']


def _ga(her, out):
    ga = out['ga']
    for m in her.mi:
        r = dict(date=m['date'], cus='米老板', item=m['prod'], qty=m['qty'], price=m['price'], car='米老板')
        if m['dprice'] < m['price'] - 1e-9:
            r['dprice'] = m['dprice']
        if m['note']:
            r['note'] = m['note']
        ga.append(r)
    for d, cus, item, qty, amt, note in NOTE_CREDIT:
        r = dict(date=d, cus=cus, note=note)
        if item:
            r['item'] = item
        if qty is not None:
            r['qty'] = qty
        if amt is not None:
            r['amt_in'] = amt
        if item == '0号' and qty and amt is None and d == D(2026, 3, 16):
            r['price'] = 5.98
        ga.append(r)
    # daily sheets: 挂账 not in 米老板's list
    mi_day = {}
    for m in her.mi:
        mi_day[m['date']] = mi_day.get(m['date'], 0) + m['due']
    for d in sorted(her.sysd):
        s = her.sysd[d]
        if not s['credit']:
            continue
        rest = round(s['credit'] - mi_day.get(d, 0), 2)
        if rest <= 1:
            continue
        who = s['who']
        parts = []
        if '刘海军' in who:
            parts = [('刘海军', rest)]
        elif who == '德力格尔' or '（德力格尔）' in who:
            parts = [('德力格尔', rest)]
        elif '（苏勒德）' in who:
            parts = [('苏勒德', rest)]
        elif '（杨巴雅尔）' in who or who == '米、巴':
            parts = [('杨巴雅尔', rest)]
        elif '苏、德，申喜平' in who:
            parts = [('申喜平', 200), ('德力格尔', 1977.3), ('苏勒德', round(rest - 200 - 1977.3, 2))]
            ASSUME.append(f'9-13 挂账「{who}」{rest:,.2f}：申喜平 200（她的备注）、德力格尔 1,977.30（9-30 付的 27,268.30 减掉 9-20、9-26 的）、其余苏勒德')
        elif who.startswith('呼庆图'):
            parts = [('呼庆图', rest)]
        elif '弟弟' in who or '米建飞' in who:
            parts = [('米老板弟弟（缘分）', rest)]
        else:
            NOTES.append(f'{d} 挂账 {rest}（{who}）认不出是谁，记零散挂账')
            parts = [('零散挂账', rest)]
        for cus, a in parts:
            ga.append(dict(date=d, cus=cus, amt_in=a, note=f'每日销售记录：挂账 {s["credit"]:,.2f}（{who}），扣掉米老板记账本的'))


def _jh_pd(her, out):
    jh, pd = out['jh'], out['pd']
    T = dt.time
    jh.append(dict(date=D(2026, 2, 28), time=T(23, 59), tank='2号罐', prod='0号', sup='科瑞达石油', contact='窦玉坤', t_out=30.5, t_wb=30.56,
                   tprice=5750, frt_in=2480, frt_to='油车司机', wb=30, wb_to='过磅站', inv='专票', dens_lab=0.8338, dens=0.849, v0=8591, v1=44483,
                   truck='陕KH9142（宝丰运输）袁庆', note='中石油出库油，密度过大；3月开票'))
    jh.append(dict(date=D(2026, 4, 5), tank='1号罐', prod='92号', sup='延长石油', contact='刘怀权', t_out=30.06, t_wb=30.06, tprice=7360,
                   fprice=150, wb=30, wb_to='过磅站', inv='无票', dens_lab=0.739, dens=0.754, v0=7723, v1=47573, truck='陕J77999 冯学鹏',
                   note='油厂：延长，陕西榆林；运费含在油款里一起付（单价7510含运费）'))
    jh.append(dict(date=D(2026, 4, 29), tank='3号罐', prod='0号', sup='延长石油', contact='刘怀权', t_out=30.46, t_wb=30.46, tprice=6420,
                   fprice=150, wb=30, wb_to='过磅站', inv='无票', dens_lab=0.8207, dens=0.7519, v0=7808, v1=48320, truck='陕K17777 刘宏斌',
                   note='延长石油靖边；密度比化验报告小太多，不耐烧'))
    jh.append(dict(date=D(2026, 7, 11), time=T(19, 5), tank='1号罐', prod='92号', sup='宁鲁石化（汉能）', contact='窦玉坤', t_out=30.42,
                   t_wb=30.42, tprice=7700, fprice=100, frt_to='银军运输', wb=30, wb_to='过磅站', inv='专票', dens_lab=0.744, dens=0.745, v0=6933.58,
                   v1=47757.54, truck='刘师傅', note='每次先打款'))
    jh.append(dict(date=D(2026, 8, 28), no='0828', tank='2号罐', prod='0号', sup='科瑞达石油', contact='窦玉坤', t_out=30.97, t_wb=30.98,
                   tprice=7670, fprice=100, wb=30, wb_to='过磅站', inv='专票', dens_lab=0.837, dens=0.852, v0=2800.12, v1=23368.35, lit_in=20553.04,
                   truck='陕KH9124', note='共 30.97 吨分两罐装；运费含在油款里（7670+100）'))
    jh.append(dict(date=D(2026, 8, 28), no='0828', tank='3号罐', prod='0号', v0=9664.14, v1=25492.45, lit_in=15787.33, note='同一车，分到 3号罐'))
    jh.append(dict(date=D(2026, 10, 9), tank='1号罐', prod='92号', sup='宁鲁石化（汉能）', contact='窦玉坤', t_out=29.98, t_wb=30.02, tprice=9900,
                   frt_in=2800, frt_to='油车司机', wb=30, wb_to='杨安娜', inv='专票', dens_lab=0.742, dens=0.7519561631098622, v0=6101.02, v1=45975.72,
                   lit_in=39922.54, truck='刘师傅', note='运费：出纳转司机 2,800；过磅费出纳垫付（10-9 报销）'))
    # dips: month ends from 每日销售记录 库存记录, levels before deliveries from 调油台账
    dips = [(D(2026, 1, 31), (30907, 9411, 24904)), (D(2026, 2, 13), (26395, 8853, 21963)), (D(2026, 2, 28), (22372, None, 19569)),
            (D(2026, 3, 31), (9816, 31298, 12500)), (D(2026, 4, 30), (35772, 12884, 48119)), (D(2026, 5, 31), (22728, 4849, 38199)),
            (D(2026, 7, 31), (38689.89, 5466.21, 18228.51))]
    for d, qs in dips:
        for t, q in zip(('1号罐', '2号罐', '3号罐'), qs):
            if q is not None:
                pd.append(dict(date=d, tank=t, qty=q, who='', note='每日销售记录「库存记录」'))
    pd.append(dict(date=D(2026, 2, 28), time=dt.time(23, 58), tank='2号罐', qty=8591, note='调油前（库存记录 8591/44480）'))
    pd.append(dict(date=D(2026, 2, 28), time=dt.time(23, 59), tank='2号罐', qty=44480, note='调油后（库存记录 8591/44480）'))
    for d, t, q, tm in ((D(2026, 4, 5), '1号罐', 7723, dt.time(0, 0)), (D(2026, 4, 29), '3号罐', 7808, dt.time(0, 0)),
                        (D(2026, 7, 11), '1号罐', 6933.58, dt.time(19, 4)), (D(2026, 8, 28), '2号罐', 2800.12, dt.time(0, 0)),
                        (D(2026, 8, 28), '3号罐', 9664.14, dt.time(0, 0))):
        pd.append(dict(date=d, time=tm, tank=t, qty=q, note='调油前容积（调油台账）'))
    NOTES.append('10-9 调油前的液位 6,101.02 没搬成盘点：10 月的销售还没记，记了会算出一大笔损溢；10 月的加油日报补上后再加')


def _spj(her, out):
    spj = out['spj']
    for d, item, q, amt, sup, note in GOODS_BUY:
        spj.append(dict(date=d, type='进货', item=item, qty=q, amt_in=amt, price=round(amt / q, 4), sup=sup, note=note))
    for d, item, q, amt in GOODS_SALES:
        spj.append(dict(date=d, type='销售', item=item, qty=q, amt_in=amt, price=round(amt / q, 2), note='每日销售记录的备注'))
    spj.sort(key=lambda r: (r['date'], r['type'] != '进货'))
    NOTES.append('8-28 「20为非加油收入」不知道卖了什么，没记成商品销售（营收表那天会差 20）')


def _zj(her, out):
    zj, tz = out['zj'], out['tz']
    internal_pairs = ('调油款', '往来，用于支付工资', '出纳报销', '现金收入，出纳存入公户', '8.1-8.25现金收入', '出纳存入9.1-9.30',
                      '出纳使用建行补足', '建行先垫付差额', '出纳转调油款', '还回出纳使用建行垫付款', '米建飞转出纳，支付8月油款，取出存入公户',
                      '养护站开票走账，已使用pos机扫入公户', '出纳将德力格尔油款取出后现金存入公户')
    skipped = []
    empty = 0
    for x in her.cash:
        cat, memo, acct = x['cat'], x['memo'], x['acct']
        inc, outv = x['inc'], x['out']
        if not N(inc) and not N(outv):
            empty += 1
            continue
        r = dict(date=x['date'], acct=acct, memo=memo or None, inc=inc or None, out=outv or None, vno=x['vno'] or None, note=x['note'] or None)
        if inc and outv and abs(inc - outv) < 0.005 and cat == '电、网及办公用品':
            skipped.append(f'{x["date"]} {acct} {memo}（同一行收入、支出都是 {inc}）')
            continue
        if cat in ('扫码销售收入', '加油现金收入'):
            if '德力格尔支付9月修路油款' in memo:
                zj.append(dict(r, cat='收回挂账款', party='德力格尔', inc=27268.3, out=None))
                zj.append(dict(r, cat='银行手续费', inc=None, out=26.35, memo='德力格尔油款微信扣的手续费'))
                zj.append(dict(r, cat='内部转款', inc=None, out=27268.3, memo='油款取出后现金存入公户'))
                continue
            if '出纳将德力格尔油款' in memo or '出纳存入（神木益运通物流）' in memo:
                zj.append(dict(r, cat='内部转款'))
                continue
            if '米建飞转出纳' in memo:
                zj.append(dict(r, cat='收回挂账款', party='米老板'))
                continue
            if '长风石油' in memo:
                zj.append(dict(r, cat='客户预付油款' if '预付' in memo else '收回挂账款', party='湖北长风石油（潘老板）'))
                continue
            if '滑雪场' in memo:
                zj.append(dict(r, cat='收回挂账款', party='滑雪场（文旅公司）'))
                continue
            if '三司机欠账' in memo:
                zj.append(dict(r, cat='收回挂账款', party='三卡车司机'))
                continue
            if '养护站开票走账' in memo:                  # the money was already at 出纳 (8-31 转出 382): POS into the 公户 to invoice
                zj.append(dict(r, cat='内部转款', note='养护站的油款在出纳，出纳用 POS 刷进公户开票（扣 POS 手续费）'))
                continue
            b = belong_of(memo)
            if b and b != x['date']:
                r['belong'] = b
            zj.append(dict(r, cat='扫码收款' if cat == '扫码销售收入' else '现金收款'))
            continue
        if cat == '内部转款':
            if '国能e购' in memo:
                zj.append(dict(r, cat='往来款', party='韩少杰'))
            elif '借用' in memo:
                zj.append(dict(r, cat='往来款', party=staff_of(memo, x['emp']), note='员工借的现金（还了在资金流水记往来款收入）'))
            elif '换微信红包' in memo:
                zj.append(dict(r, cat='现金收款', note='顾客给现金换微信红包：出纳的微信少提现 1,050，这 1,050 现金就是那天的营业款'))
            elif '已补回' in x['note'] and not memo:
                zj.append(dict(r, cat='个人存入', party='杨安娜', memo='出纳补回个人使用的钱', note='原表摘要空着，备注「1月6日已补回」'))
            elif '刘海军支付' in memo:
                zj.append(dict(r, cat='收回挂账款', party='刘海军'))
            elif acct == '现金' and '扫入微信' in memo and outv:
                zj.append(dict(r, cat='现金收款', note='现金扫进微信，收入已经算在当天的扫码收款里：记成负的营业款，免得算两次'))
            else:
                zj.append(dict(r, cat='内部转款'))
            continue
        if cat == '往来款':
            if any(k in memo for k in internal_pairs):
                zj.append(dict(r, cat='内部转款'))
            elif '长盛' in memo:
                zj.append(dict(r, cat='收回挂账款', party='内蒙古长盛建设工程有限公司'))
            elif '农信测试账户' in memo:
                zj.append(dict(r, cat='个人存入', party='杨安娜'))
            else:
                zj.append(dict(r, cat='往来款', party='杨安娜'))
                NOTES.append(f'{x["date"]} 往来款「{memo}」认不出来，先记杨安娜的往来')
            continue
        if cat == '历史应收款回款':
            if '已转婶婶' in memo and outv:
                zj.append(dict(r, cat='内部转款'))
            else:
                zj.append(dict(r, cat='收回挂账款', party=party_of(memo, '米老板')))
            continue
        if cat == '预付油款':
            zj.append(dict(r, cat='客户预付油款', party=party_of(memo, '米老板')))
            continue
        if cat == '其他收入':
            if '截止2025年12月31日现金收入' in memo:
                zj.append(dict(r, cat='现金收款', belong=D(2025, 12, 31)))
            elif '退回相关费用' in memo or '报销相关费用退回' in memo:
                zj.append(dict(r, cat='报销垫付款', party='杨安娜'))
            elif '退回运费' in memo:
                zj.append(dict(r, cat='运费', party='宁鲁石化（汉能）'))
            elif party_of(memo):
                zj.append(dict(r, cat='收回挂账款', party=party_of(memo)))
            else:
                zj.append(dict(r, cat='其他收入'))
            continue
        if cat == '调油费':
            p = party_of(memo) or ('延长石油' if x['date'] == D(2026, 4, 5) else None)
            zj.append(dict(r, cat='调油费', party=p))
            continue
        if cat == '运费':
            p = '宁鲁石化（汉能）' if '汉能' in memo else ('银军运输' if '银军' in memo else '油车司机')
            zj.append(dict(r, cat='运费', party=p))
            continue
        if cat == '过磅费':
            zj.append(dict(r, cat='过磅费', party='过磅站'))
            continue
        if cat == '工资':
            who = staff_of(memo, x['emp'])
            zj.append(dict(r, cat='发工资', party=who, belong=month_of(memo, x['date'])))
            continue
        if cat == '缴税':
            c, b = tax_of(memo, x['date'])
            zj.append(dict(r, cat=c, belong=b))
            continue
        if cat == '车用品采购':
            if '报销' in memo:
                zj.append(dict(r, cat='报销垫付款', party='杨安娜'))
            else:
                zj.append(dict(r, cat='商品货款', party='拼多多' if '防冻液' in memo else '高飞润滑油'))
            continue
        if cat in ('安全经费', '管理费', '电、网及办公用品', '赠品采购'):
            if '报销' in memo:
                who = '郝日娃' if '郝日娃' in memo else ('捎吉玛' if '捎吉玛' in memo else '杨安娜')
                zj.append(dict(r, cat='报销垫付款', party=who))
                continue
            if '公众号' in memo:
                zj.append(dict(r, cat='管理杂费'))
                continue
            c, months = expense_cat(cat, memo)
            rr = dict(r, cat=c)
            if months:
                rr['months'] = months
            zj.append(rr)
            continue
        if cat == '银行手续费':
            zj.append(dict(r, cat='银行手续费'))
            continue
        if cat == '银行利息':
            zj.append(dict(r, cat='银行利息'))
            continue
        if cat == '新站项目投入':
            zj.append(dict(r, cat='新站项目投入'))
            continue
        if cat == '个人使用':
            if '韩少杰' in memo or '国能e购' in memo:
                zj.append(dict(r, cat='往来款', party='韩少杰'))
            else:
                zj.append(dict(r, cat='个人使用', party='杨安娜'))
            continue
        if cat == '个人收入':
            zj.append(dict(r, cat='个人存入', party='杨安娜'))
            continue
        zj.append(dict(r, cat=None))
        NOTES.append(f'{x["date"]} {acct}「{cat}」{memo} 没对上收支类别（先算待查）')
    for s in skipped:
        NOTES.append('没搬：' + s)
    NOTES.append(f'现金流水总表金额空着（或 0）的 {empty} 行没搬（每天的「收入」占位行）')
    # a row with both 收入 and 支出 (money passed through the account the same day) → two rows
    two = [z for z in zj if N(z.get('inc')) and N(z.get('out'))]
    zj[:] = [y for z in zj for y in ((dict(z, out=None), dict(z, inc=None)) if z in two else (z,))]
    if two:
        NOTES.append(f'同一行收入、支出都填的 {len(two)} 行拆成两行（' + '、'.join(f'{z["date"]:%m-%d} {z["acct"]}' for z in two) + '）')
    # 扫码、POS 到公户的钱是扣完手续费的：按费率补上手续费（营业款＝到账＋手续费，手续费进财务费用）
    n_fee = 0
    for z in zj:
        if z['cat'] in ('扫码收款', '现金收款') and z['acct'] in SCAN_FEE and N(z.get('inc')) > 0:
            pos = z['acct'] == '工行（对公）' and (z.get('belong') or z['date']) >= D(2026, 8, 1)
            rate = POS_FEE if pos else SCAN_FEE[z['acct']]
            if pos:
                z['cat'] = '刷卡收款'
            z['fee'] = r2(z['inc'] * rate / (1 - rate))
            n_fee += 1
    ASSUME.append(f'公户的扫码、POS 到账是扣完手续费的（她的流水记到账数）：{n_fee} 行按费率补手续费（工行扫码 {SCAN_FEE["工行（对公）"]:.3%}、'
                  f'农信扫码 {SCAN_FEE["农信（公户）"]:.2%}，8 月起工行只有 POS {POS_FEE:.1%}；7～9 月跟每日销售记录的「公户已入（未扣手续费）」对过）')
    # transfers that arrived short (微信提现、POS): the difference is the transfer fee
    order = sorted(range(len(zj)), key=lambda i: zj[i]['date'])
    ins = [i for i in order if zj[i]['cat'] == '内部转款' and N(zj[i].get('inc'))]
    used, fees = set(), {}
    for i in sorted((i for i in order if zj[i]['cat'] == '内部转款' and N(zj[i].get('out'))), key=lambda i: (zj[i]['date'], -zj[i]['out'])):
        o, d0 = zj[i]['out'], zj[i]['date']
        near = [j for j in ins if j not in used and 0 <= (zj[j]['date'] - d0).days <= 1]
        exact = [j for j in near if abs(zj[j]['inc'] - o) < 0.005]
        short = [j for j in near if 0.005 <= o - zj[j]['inc'] <= min(20, o * 0.01)]
        if exact or short:
            j = (exact or short)[0]
            used.add(j)
            if not exact:
                got = zj[j]['inc']
                zj[i] = dict(zj[i], out=got)
                fees[i] = dict(zj[i], cat='银行手续费', out=r2(o - got), memo=f'转账手续费（转出 {o:,.2f}，{zj[j]["acct"]}到账 {got:,.2f}）')
    zj[:] = [y for i, z in enumerate(zj) for y in ((z, fees[i]) if i in fees else (z,))]
    if fees:
        NOTES.append(f'内部转款到账比转出少的 {len(fees)} 笔，差额记银行手续费（' +
                     '、'.join(f'{f["date"]:%m-%d} {f["out"]:,.2f}' for f in fees.values()) + '）')
    # 长盛：开票走账多收的 218.9 是票钱
    tz.append(dict(date=D(2026, 8, 28), type='应付核销（不用付了）', party='内蒙古长盛建设工程有限公司', amt=218.9,
                   memo='开票走账：公户收 26,817.29，私户退 26,598.39，多出的 218.9 是票钱'))
    tz.append(dict(date=D(2026, 9, 14), type='营业款短款', amt=100, memo='逃单 100（每日销售记录 9-14）'))


def _fy(her, out):
    fy = out['fy']
    for a in her.adv:
        if a['row'] in (4, 5):
            continue                                       # 2025-12 bills, reimbursed 1-25 with the 2025 advances (开账欠杨安娜)
        c = advance_cat(a)
        if c is None:
            continue
        r = dict(date=a['date'], party=a['who'], cat=c, memo=a['memo'], amt=a['amt'], paid=a['paid'])
        if a['belong']:
            r['belong'] = a['belong']
        fy.append(r)


# ============================================================================= write into the entry book
def put(ws, cmap, r, rec, keys):
    for k in keys:
        v = rec.get(k)
        if v is not None and v != '':
            ws[f'{cmap[k]}{r}'] = v


def fill(wb, path):
    out = build(path)
    jc = wb[JC]
    S = dict(name='鄂托克旗德日素加油加气站', open=OPEN, maker='', taxmode='实缴', unrep='是', credit0=0, pre_cash=4257.7, tax_open=11438.42,
             capital=0)
    for k, v in S.items():
        jc[f'B{SET[k]}'] = v if v != '' else None
    for i in range(ACC0, ACC1 + 1):
        for k in ('name', 'type', 'owner', 'open', 'no', 'note'):
            jc[f'{ACCc[k]}{i}'] = None
    for i, (n, t, o, v, note) in enumerate(ACCOUNTS):
        put(jc, ACCc, ACC0 + i, dict(name=n, type=t, owner=o, open=v or None, note=note), ('name', 'type', 'owner', 'open', 'note'))
    for i in range(EMP0, EMP1 + 1):
        for k in ('name', 'post', 'wage', 'start', 'end', 'owe', 'note'):
            jc[f'{EMPc[k]}{i}'] = None
    for i, (n, p, w, st, en, owe, note) in enumerate(STAFF):
        put(jc, EMPc, EMP0 + i, dict(name=n, post=p, wage=w, start=st, end=en, owe=owe or None, note=note),
            ('name', 'post', 'wage', 'start', 'end', 'owe', 'note'))
    yg = wb[YG]
    for i in range(TK0, TK1 + 1):
        for k in ('name', 'kind', 'cap', 'q0', 'v0', 'safe', 'note'):
            yg[f'{TKc[k]}{i}'] = None
    for i, (n, k, cap, q0, v0, safe, note) in enumerate(TANKS):
        put(yg, TKc, TK0 + i, dict(name=n, kind=k, cap=cap, q0=q0, v0=v0, safe=safe, note=note), ('name', 'kind', 'cap', 'q0', 'v0', 'safe', 'note'))
    for i in range(NZ0, NZ1 + 1):
        for k in ('name', 'machine', 'tank', 'prod', 'read0', 'note'):
            yg[f'{NZc[k]}{i}'] = None
    for i, (n, m, t, p, rd) in enumerate(NOZZLES):
        put(yg, NZc, NZ0 + i, dict(name=n, machine=m, tank=t, prod=p, read0=rd), ('name', 'machine', 'tank', 'prod', 'read0'))
    for i in range(PR0, PR1 + 1):
        for k in ('name', 'kind', 'price', 'note'):
            yg[f'{PRc[k]}{i}'] = None
    for i, (n, k, p) in enumerate(FUELS):
        put(yg, PRc, PR0 + i, dict(name=n, kind=k, price=p), ('name', 'kind', 'price'))
    sp = wb[SPZ]
    for i in range(R0, SPZ1 + 1):
        for k in ('name', 'code', 'spec', 'unit', 'price', 'q0', 'v0', 'safe', 'note'):
            sp[f'{SPZc[k]}{i}'] = None
    for i, (n, code, spec, unit, price, q0, v0) in enumerate(GOODS):
        put(sp, SPZc, R0 + i, dict(name=n, code=code, spec=spec, unit=unit, price=price, q0=q0 or None, v0=v0 or None, safe=2),
            ('name', 'code', 'spec', 'unit', 'price', 'q0', 'v0', 'safe'))
    wl = wb[WL]
    for i in range(R0, WL1 + 1):
        for k in ('name', 'kind', 'ar0', 'ap0', 'oar0', 'oap0', 'note'):
            wl[f'{WLc[k]}{i}'] = None
    for i, (n, k, a, b, c, d, note) in enumerate(PARTIES):
        put(wl, WLc, R0 + i, dict(name=n, kind=k, ar0=a or None, ap0=b or None, oar0=c or None, oap0=d or None, note=note),
            ('name', 'kind', 'ar0', 'ap0', 'oar0', 'oap0', 'note'))
    for sheet, cmap, key, keys, cap in ((RB, RBc, 'rb', RB_INPUT, RB1), (GA, GAc, 'ga', GA_INPUT, GA1), (JH, JHc, 'jh', JH_INPUT, JH1),
                                        (PD, PDc, 'pd', PD_INPUT, PD1), (SPJ, SPJc, 'spj', SPJ_INPUT, SPJ1), (ZJ, ZJc, 'zj', ZJ_INPUT, ZJ1),
                                        (FY, FYc, 'fy', FY_INPUT, FY1), (TZ, TZc, 'tz', TZ_INPUT, TZ1)):
        ws = wb[sheet]
        rows = out[key]
        assert R0 + len(rows) - 1 <= cap, (sheet, len(rows))
        for i, rec in enumerate(rows):
            put(ws, cmap, R0 + i, rec, keys)
    return out


def fill_report(wb):
    wb['首页']['B4'] = 2026
    wb['首页']['D4'] = 9
    wb['挂账对账']['B3'] = '米老板'


# ============================================================================= compare with her totals
def verify(src, moved):
    """monthly litres and amounts vs her daily sheets; cash totals per account vs her cash book; tank stock vs her dips"""
    her = moved['her']
    ok = True
    ws = src[RB]
    ours = {}               # ym -> [汽油升数, 汽油金额, 柴油升数, 柴油金额] with the litres back to the tank added (her figures include them)
    rets = {}
    for i in range(len(moved['rb'])):
        r = R0 + i
        ym, kind = ws[f'{RBc["ym"]}{r}'].value, ws[f'{RBc["kind"]}{r}'].value
        t = ours.setdefault(ym, [0.0] * 4)
        ret = N(ws[f'{RBc["ret"]}{r}'].value)
        j = 0 if kind == 1 else 2
        t[j] += N(ws[f'{RBc["qty"]}{r}'].value) + ret
        t[j + 1] += N(ws[f'{RBc["amt"]}{r}'].value) + N(ws[f'{RBc["ret_amt"]}{r}'].value)
        rets[ym] = rets.get(ym, 0) + ret
    hers = {}
    for x in her.noz:
        d = x['date'] if x['row'] < 1497 else D(2026, 8, 24)
        t = hers.setdefault(d.year * 100 + d.month, [0.0] * 4)
        j = 0 if x['noz'].startswith('1号机') else 2
        q, a = x['qty'], x['amt']
        if (x['date'], x['noz']) in RESET:                   # her sheet: 止码－旧起码 (negative); the new counter started from 0
            q, a = x['end'], x['end'] * x['price']
        t[j] += q
        t[j + 1] += a
    for d, s in her.sysd.items():
        if d >= D(2026, 8, 25):
            t = hers.setdefault(d.year * 100 + d.month, [0.0] * 4)
            for j, k in enumerate(('gq', 'ga', 'dq', 'da')):
                t[j] += s[k]
    print('油品（她的＝售油量、销售额；我们的＝销售＋回罐）  8-13 二号机换主板那天她的表是负数，这里按新计数器从 0 算')
    print('月份    汽油升数 她的 / 我们的        汽油金额 她的 / 我们的          柴油升数 她的 / 我们的        柴油金额 她的 / 我们的       回罐升数')
    for ym in sorted(hers):
        h, o = hers[ym], ours.get(ym, [0.0] * 4)
        bad = any(abs(h[j] - o[j]) > 0.01 for j in (0, 2)) or any(abs(h[j] - o[j]) > 0.5 for j in (1, 3))
        ok = ok and not bad
        print(f'{ym}  {h[0]:11,.2f} {o[0]:11,.2f}  {h[1]:12,.2f} {o[1]:12,.2f}  {h[2]:11,.2f} {o[2]:11,.2f}  {h[3]:12,.2f} {o[3]:12,.2f}'
              f'  {rets.get(ym, 0):9,.2f}  {"差" if bad else ""}')
    zw = src[ZJ]
    acc = {}
    for i in range(len(moved['zj'])):
        r = R0 + i
        t = acc.setdefault(zw[f'{ZJc["acct"]}{r}'].value, [0.0, 0.0])
        t[0] += N(zw[f'{ZJc["inc"]}{r}'].value)
        t[1] += N(zw[f'{ZJc["out"]}{r}'].value)
    hacc = {}
    for x in her.cash:
        t = hacc.setdefault(x['acct'], [0.0, 0.0])
        t[0] += N(x['inc'])
        t[1] += N(x['out'])
    print('资金流水（每个账户收入－支出要一样；收入、支出分别不一样的是拆开或没搬的行）')
    print('账户                 她的收入        我们的收入        她的支出        我们的支出         净额差')
    for a in sorted(set(hacc) | set(acc)):
        h, o = hacc.get(a, [0, 0]), acc.get(a, [0, 0])
        net = (o[0] - o[1]) - (h[0] - h[1])
        ok = ok and abs(net) <= 0.005
        print(f'{a:<12} {h[0]:14,.2f}  {o[0]:14,.2f}  {h[1]:14,.2f}  {o[1]:14,.2f}  {net:12,.2f}{"  差" if abs(net) > 0.005 else ""}')
    pw, pe = src['盘点底稿'], src[PD]
    print('量油：实测－账面＝损溢（账面＝上次实测＋中间进油－中间销售）')
    tank_of = lambda i: pe[f'{PDc["tank"]}{R0 + i}'].value
    for i in sorted(range(len(moved['pd'])), key=lambda i: (tank_of(i), pw.cell(6 + i, 2).value or 0)):
        v = [pw.cell(6 + i, c).value for c in range(1, 15)]
        day, sold, adj = pe[f'{PDc["date"]}{R0 + i}'].value, N(v[9]), N(v[11])
        print(f'  {tank_of(i)} {day:%m-%d}  实测 {N(v[5]):10,.2f}  账面 {N(v[10]):10,.2f}  损溢 {adj:9,.2f}  中间销售 {sold:10,.2f}'
              f'  {adj / sold if sold else 0:7.2%}')
    for sheet, cmap, key in ((RB, RBc, 'rb'), (GA, GAc, 'ga'), (JH, JHc, 'jh'), (PD, PDc, 'pd'), (SPJ, SPJc, 'spj'), (ZJ, ZJc, 'zj'),
                             (FY, FYc, 'fy'), (TZ, TZc, 'tz')):
        tips = [src[sheet][f'{cmap["tip"]}{R0 + i}'].value for i in range(len(moved[key]))]
        red = [t for t in tips if t and not str(t).startswith('注意') and not str(t).startswith('（')]
        orange = [t for t in tips if t and str(t).startswith('注意')]
        print(f'{sheet}: {len(moved[key])} 行，红字 {len(red)}，注意 {len(orange)}', sorted(set(red))[:6], sorted(set(orange))[:6])
        if red:
            ok = False
    for n in ASSUME:
        print('  假设：', n)
    for n in NOTES:
        print('  没搬／注意：', n)
    return ok
