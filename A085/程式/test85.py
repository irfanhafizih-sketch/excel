"""Synthetic test of A085: 开账 2025-10-01, half a year of a decoration business: projects signed before 开账 (in progress, and one
already finished with money still owed), projects finished in different months, one still in progress, one not started, a name
with *; 增减项 (before 开账, after completion); 材料采购 (default and typed 类别 / 下浮率 / 下浮 / 要票, returns, 公共, rebates); 项目工费
(质保金扣留, 开工物料扣款, 公共); 供应商扣款 (冲减成本 with and without a project, 其他收入, 质保金); 资金台帐 (stage receipts with
手续费, refunds, payments, 退质保金, 项目费用 with and without a project, expenses by department, income, 发工资, 缴社保个税, loans
(按月计提 and 付息时记), 股东, 往来, transfers, 私户, 备用金, rows left 待查); 工资表 (defaults, typed over, a duplicate, a department
counted in 营业成本), 提成登记 (with / without a project, one with no payroll row), 短期借款, 销项发票, 进项发票, plus rows typed wrong.
Every figure on the report book and the entry book's own columns is compared with an independent Python model. Three looks:
首页 2025-12, 2026-03 and left empty.
usage: test85.py <recalc.py> <输出资料夹> [--reuse]
       test85.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import datetime as dt
import os
import random
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout85 import *
import presets85 as P
import report85
from rbase85 import ROWS, HOME, XH, YS, JS, CB, WS, LR, ZC, YF, DZ, FP, GZH, JKH, ZB, FY, LINE, HOW
from report85 import LIST0, LR_LINES
import stmt85

D = dt.date
OPEN = D(2025, 10, 1)
EPOCH = D(1899, 12, 30)
CLEAN = False
K = KIND


def xr(x, n=2):
    """Excel ROUND (half away from zero)"""
    q = Decimal(1).scaleb(-n)
    return float(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP)) if x >= 0 else -xr(-x, n)


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return v if isnum(v) else 0


def tx(v):
    return '' if v is None else str(v).strip()


def ser(d):
    return (d - EPOCH).days


def eom(y, m):
    return D(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)


def eomd(d):
    return eom(d.year, d.month)


def mseq(d):
    return (d.year - OPEN.year) * 12 + d.month - OPEN.month + 1


# ============================================================================= the made-up books
SETTINGS = dict(name='测试装饰', open=OPEN, cap0=100000, wage0=30000, wh0=5000, contact='李会计', phone='13800000000',
                bank='测试装饰 工商银行 6222 0000 1111 2222', overdue=30, xrate=0.09, jrate=0.13, warn=30)
ACCOUNTS = [('公户', '公户', 200000), ('老板卡', '私户', 50000), ('现金', '现金', 3000), ('微信', '微信', None),
            ('备用金张三', '备用金', 2000)]
CATS = P.CATS + [('坏类别', None, None, None), ('错项目费用', '费用', '其他业务收入', None)]
DEPTS = P.DEPTS + [('工程队', '营业成本')]
UNITS = [  # name, type, cat, contact, rate, inv, ap0, pre0, ret0, o0
    ('材料A', '材料商', '水电', '王', 0.05, '是', 10000, None, None, None),
    ('材料B', '材料商', '瓷砖', None, None, '否', None, 2000, None, None),
    ('材料C', '材料商', '全屋定制', None, 0.06, '是', None, None, None, None),
    ('经理甲', '项目经理', None, None, None, None, 5000, None, 3000, None),
    ('经理乙', '项目经理', None, None, None, None, None, None, None, None),
    ('工人丙', '项目经理', None, None, None, None, None, None, None, None),
    ('关联丁', '关联公司', None, None, None, None, None, None, None, -2000),
    ('股东戊', '股东', None, None, None, None, None, None, None, None),
    ('出借方己', '出借方', None, None, None, None, None, None, None, None),
    ('借支庚', '个人', None, None, None, None, None, None, None, 1000),
    ('无类型单位', None, None, None, None, None, None, None, None, None),
]
EMPS = [  # name, dept, state, base, perf, allow, soc_p, soc_c
    ('张设计', '设计部', '在职', 5000, 1000, 200, 300, 600),
    ('李客户经理', '市场部', '在职', 4000, None, None, 300, 600),
    ('王监理', '工程队', '在职', 6000, 500, None, 400, 800),
    ('赵会计', '财务部', '在职', 4500, None, 300, None, None),
    ('孙离职', '店面', '离职', 3000, None, None, None, None),
]
LOANS = [  # no, lender, bdate, amt, bal0, rate, due, mode, repay
    ('L1', '出借方己', D(2025, 6, 1), 100000, 100000, 0.06, D(2026, 2, 15), '按月计提', '到期还本'),
    ('L2', '出借方己', D(2025, 12, 1), 50000, None, 0.08, D(2026, 4, 10), '付息时记', '到期还本'),
    ('L3', '股东戊', D(2026, 1, 10), 30000, None, 0.12, D(2026, 12, 31), '按月计提', None),
]
# 项目: no, sign, cus, estate, unit, mode, designer, manager, pm, price, d_cash, d_gift, dfee, std, start, done, settle, inv, rec0, cost0
PROJECTS = [
    ('001', D(2025, 8, 5), '客户一', '桃李轩', '11-803', '整装', '张设计', '李客户经理', '经理甲', 120000, 2000, 3000, 3000, 100000,
     D(2025, 9, 1), D(2025, 11, 20), None, '是', 50000, 30000),
    ('002', D(2025, 7, 1), '客户二', '金湖花园', '4-1504', '半包', '张设计', None, '经理乙', 80000, None, None, None, 70000,
     D(2025, 7, 10), D(2025, 9, 15), None, None, 70000, 5000),           # finished before 开账, still owes 10000; cost0 ignored
    ('003', D(2025, 10, 5), '客户三', '晨兴花园', '5-2003', '整装', '张设计', '李客户经理', '经理甲', 150000, None, 5000, None, 130000,
     D(2025, 10, 10), D(2025, 12, 20), D(2025, 12, 28), '是', None, None),
    ('004', D(2025, 10, 20), '客户四', '中奥花园', '2-713', '全包', None, '李客户经理', '经理乙', 98000, 1500, None, 2000, 90000,
     D(2025, 11, 1), D(2026, 2, 10), None, None, None, None),
    ('005', D(2025, 11, 15), '客户五', '雅徽苑', '8-1601', '整装', '张设计', None, '经理甲', 200000, None, None, None, 180000,
     D(2025, 12, 1), None, None, '是', None, None),                    # still in progress
    ('006', D(2025, 12, 10), '客户六', '北麓雅苑', '11-901', '半包', None, None, None, 60000, None, None, None, None,
     None, None, None, None, None, None),                              # not started
    ('007', D(2026, 1, 5), '客户七', '紫桐苑', '9-1504', '全屋定制', '张设计', '李客户经理', '工人丙', 88000, None, None, 1000, 80000,
     D(2026, 1, 15), D(2026, 3, 20), None, '是', None, None),
    ('008', D(2026, 2, 1), '客户八', '都荟上城', '19-1001', '整装', None, None, '经理乙', 92800, None, None, None, 85000,
     D(2026, 2, 10), None, None, None, None, None),
    ('009', D(2025, 11, 1), '客户九', '泽徽苑', '2*2201', '局装', None, None, '经理甲', 45000, None, None, None, 40000,
     D(2025, 11, 5), D(2026, 1, 25), None, None, None, None),            # * in the name
    ('010', D(2026, 3, 1), '客户十', '天宝雅苑', '8-501', '软装', None, None, None, 30000, None, None, None, None,
     None, None, None, None, None, None),
]
BAD_PROJECTS = [  # rows typed wrong (not in the clean demo)
    dict(no='099', cus='没地址客户', price=10000, want='缺小区、楼栋房号（项目名称）'),
    dict(no='098', estate='桃李轩', unit='11-803', price=5000, want='项目重复（各表只认第一个；同一个地址两份合同，楼栋房号后面加字区分）'),
]
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]


def pname(i):
    p = PROJECTS[i]
    return p[3] + p[4]


def gen():
    rnd = random.Random(85)
    d = dict(zx=[], cg=[], gf=[], kk=[], zj=[], gz=[], tc=[], xp=[], jp=[])
    P1, P2, P3, P4, P5, P6, P7, P8, P9, P10 = (pname(i) for i in range(10))
    # 增减项
    d['zx'] += [dict(date=D(2025, 9, 20), proj=P1, amt=4500, item='加电位'),
                dict(date=D(2025, 10, 25), proj=P1, amt=-1200, item='减吊顶'),
                dict(date=D(2025, 11, 10), proj=P3, amt=8000, item='加阳台柜'),
                dict(date=D(2026, 1, 10), proj=P3, amt=1500, item='完工后加装灯具'),
                dict(date=D(2025, 12, 5), proj=P4, amt=-2000, item='减项：现浇区域瓷砖'),
                dict(date=D(2026, 1, 20), proj=P5, amt=12000, item='加卫生间改造'),
                dict(date=D(2026, 2, 15), proj=P7, amt=3000, item='加衣柜'),
                dict(date=D(2025, 12, 1), proj=P9, amt=600, item='加打孔'),
                dict(date=D(2025, 12, 2), proj='不存在的项目', amt=500, item='错的', bad=True, want='项目不在【项目台账】'),
                dict(date=D(2025, 12, 3), proj=P5, amt='一千', item='金额写字', bad=True, want='金额要填数字（减项填负数）')]
    # 材料采购: every project in progress gets materials each month
    sups = [('材料A', '水电'), ('材料B', '瓷砖'), ('材料C', '全屋定制')]
    active = {P1: (OPEN, D(2025, 11, 20)), P3: (D(2025, 10, 10), D(2025, 12, 28)), P4: (D(2025, 11, 1), D(2026, 2, 10)),
              P5: (D(2025, 12, 1), D(2026, 3, 31)), P7: (D(2026, 1, 15), D(2026, 3, 20)), P8: (D(2026, 2, 10), D(2026, 3, 31)),
              P9: (D(2025, 11, 5), D(2026, 1, 25))}
    for y, m in MONTHS:
        for pj, (a, b) in active.items():
            lo, hi = max(a, D(y, m, 1)), min(b, eom(y, m))
            if lo > hi:
                continue
            for _ in range(rnd.randint(1, 3)):
                sup, cat = rnd.choice(sups)
                day = lo + dt.timedelta(days=rnd.randint(0, (hi - lo).days))
                row = dict(date=day, sup=sup, proj=pj, item=rnd.choice(['送货', '主材', '辅材', '补货']),
                           amt=xr(rnd.uniform(500, 9000), 2))
                u = rnd.random()
                if u < 0.15:
                    row['rebate'] = xr(row['amt'] * 0.03, 2)
                elif u < 0.25:
                    row['rate'] = 0.08                                  # typed over the supplier's 下浮率
                elif u < 0.3:
                    row['down'] = 100                                    # typed 下浮金额
                if rnd.random() < 0.1:
                    row['inv'] = '否' if sup != '材料B' else '是'        # typed over the default
                if rnd.random() < 0.1:
                    row['cat'] = '其他'
                d['cg'].append(row)
    d['cg'] += [dict(date=D(2025, 12, 15), sup='材料A', proj=P5, item='退货', amt=-860.5),
                dict(date=D(2026, 1, 8), sup='材料B', proj=None, item='公共辅材（仓库）', amt=1200),
                dict(date=D(2026, 3, 25), sup='材料C', proj=P3, item='完工后补的柜门', amt=950),       # after P3 was finished
                dict(date=D(2025, 9, 28), sup='材料A', proj=P1, item='开账前的', amt=999, bad=True,
                     want='（开账以前的不算：开账时欠材料商的填在【往来单位】的期初应付）'),
                dict(date=D(2025, 12, 16), sup='材料A', proj='不存在的项目', item='错项目', amt=300, bad=True,
                     want='项目不在【项目台账】（这一行没算）'),
                dict(date=D(2025, 12, 17), sup='不存在的材料商', proj=P5, item='错单位', amt=300, bad=True,
                     want='材料商不在【往来单位】（这一行没算）'),
                dict(date=D(2025, 12, 18), sup='材料A', proj=P5, item='金额写字', amt='八百', bad=True,
                     want='采购金额要填数字（退货填负数）'),
                dict(date=D(2025, 12, 19), sup='经理甲', proj=P5, item='项目经理代买', amt=420, want='注意：这个往来单位的类型不是材料商')]
    # 项目工费
    labor = [('水电', 0.3), ('木工', 0.3), ('瓦工（泥工）', 0.3), ('油工', 0.3)]
    pms = {P1: '经理甲', P3: '经理甲', P4: '经理乙', P5: '经理甲', P7: '工人丙', P8: '经理乙', P9: '经理甲'}
    for pj, (a, b) in active.items():
        for it, pct in labor:
            day = a + dt.timedelta(days=rnd.randint(5, 20))
            if day > b or day > D(2026, 3, 31):
                continue
            base = xr(rnd.uniform(4000, 15000), 1)
            d['gf'].append(dict(date=day, pm=pms[pj], proj=pj, item=it, calc=f'{base}×{int(pct * 100)}%', amt=xr(base * pct, 0)))
        d['gf'].append(dict(date=a + dt.timedelta(days=3), pm=pms[pj], proj=pj, item='开工物料扣款', amt=-rnd.randint(80, 200)))
    for pj in (P1, P3, P9):
        d['gf'].append(dict(date=active[pj][1], pm=pms[pj], proj=pj, item='质保金扣留', amt=-1000))
    d['gf'] += [dict(date=D(2026, 2, 20), pm='经理乙', proj=P4, item='主材对接费', amt=1000),
                dict(date=D(2026, 1, 12), pm='工人丙', proj=None, item='售后维修', amt=350),
                dict(date=D(2026, 3, 1), pm='经理乙', proj=P8, item='质保金扣留', amt=800, want='注意：质保金扣留按扣下来算（应该填负数）'),
                dict(date=D(2025, 12, 22), pm='不认识的人', proj=P5, item='木工', amt=500, bad=True,
                     want='项目经理不在【往来单位】（这一行没算）'),
                dict(date=D(2025, 12, 23), pm='经理甲', proj=P5, item='自己写的项目', amt=200,
                     want='注意：工费项目不在【基础资料】')]
    # 供应商扣款
    d['kk'] += [dict(date=D(2025, 11, 30), unit='材料A', proj=None, type='水电费', amt=300, note='11月'),
                dict(date=D(2025, 12, 31), unit='材料C', proj=None, type='进场费', amt=5000),
                dict(date=D(2025, 12, 31), unit='材料A', proj=None, type='刷卡手续费', amt=45.6),
                dict(date=D(2026, 1, 31), unit='材料C', proj=P5, type='返点', amt=800, note='按项目的返点'),
                dict(date=D(2026, 2, 28), unit='材料B', proj=None, type='年中让利', amt=600),
                dict(date=D(2026, 3, 15), unit='材料B', proj=None, type='质保金', amt=500),
                dict(date=D(2026, 3, 16), unit='材料A', proj=P3, type='返点', amt=120, note='完工以后的返点'),
                dict(date=D(2026, 1, 5), unit='材料A', proj=None, type='不认识的扣款', amt=100, bad=True,
                     want='扣款类型不在【基础资料】（这一行没算）')]
    # 资金台帐
    z = d['zj']
    stages = {P1: [(D(2025, 10, 15), '二期款', 40000, 20), (D(2025, 12, 5), '尾款', 30000, 15)],
              P2: [(D(2025, 11, 3), '尾款', 6000, 0)],
              P3: [(D(2025, 10, 5), '定金', 5000, 2.5), (D(2025, 10, 12), '首期款', 45000, 22.5), (D(2025, 11, 20), '二期款', 60000, 30),
                   (D(2026, 1, 15), '尾款', 40000, 0), (D(2026, 2, 1), '增项款', 1500, 0)],
              P4: [(D(2025, 10, 20), '定金', 3000, 0), (D(2025, 11, 2), '首期款', 30000, 15), (D(2025, 12, 20), '二期款', 39000, 19.5),
                   (D(2026, 2, 12), '设计费', 2000, 0)],
              P5: [(D(2025, 11, 15), '定金', 10000, 5), (D(2025, 12, 2), '首期款', 60000, 30), (D(2026, 2, 5), '二期款', 70000, 35)],
              P6: [(D(2025, 12, 10), '定金', 5000, 2.5)],
              P7: [(D(2026, 1, 5), '首期款', 26400, 13.2), (D(2026, 2, 10), '二期款', 35200, 0), (D(2026, 3, 22), '尾款', 20000, 10)],
              P8: [(D(2026, 2, 1), '首期款', 27840, 0)],
              P9: [(D(2025, 11, 1), '首期款', 13500, 6.75), (D(2025, 12, 15), '二期款', 18000, 0), (D(2026, 2, 20), '尾款', 14100, 0)]}
    for pj, lst in stages.items():
        for day, cat, amt, fee in lst:
            row = dict(date=day, acct='老板卡' if rnd.random() < 0.7 else '公户', cat=cat, proj=pj, memo=f'{pj} {cat}', inc=amt)
            if fee:
                row['fee'] = fee
            z.append(row)
    z.append(dict(date=D(2026, 1, 18), acct='老板卡', cat='退客户款', proj=P6, memo='退一部分定金', out=2000))
    # payments to suppliers / PMs (roughly last month's purchases)
    for y, m in MONTHS:
        for sup in ('材料A', '材料B', '材料C'):
            z.append(dict(date=D(y, m, 10), acct='公户' if sup != '材料B' else '老板卡', cat='付材料款', unit=sup, memo='货款',
                          out=xr(rnd.uniform(3000, 12000), -1)))
        for pm in ('经理甲', '经理乙', '工人丙'):
            if (y, m) >= (2025, 11):
                z.append(dict(date=D(y, m, 12), acct='老板卡', cat='付项目经理工费', unit=pm, memo='工程款', out=xr(rnd.uniform(3000, 9000), 0)))
    z += [dict(date=D(2026, 3, 5), acct='老板卡', cat='退质保金', unit='经理甲', memo='退潜山路质保金', out=1400),
          dict(date=D(2026, 1, 10), acct='公户', cat='付材料款', unit='材料C', proj=P5, memo='雅徽苑主材款（选了项目）', out=8000),
          dict(date=D(2026, 2, 12), acct='老板卡', cat='付项目经理工费', unit='经理乙', proj=P4, memo='中奥花园工费（选了项目）', out=5000),
          dict(date=D(2026, 1, 20), acct='公户', cat='付材料款', unit='材料C', memo='材料商退款', inc=500),
          # 项目费用
          dict(date=D(2025, 12, 8), acct='老板卡', cat='家具家电', proj=P3, memo='送的家电', out=9600, unit='材料C'),
          dict(date=D(2026, 2, 3), acct='老板卡', cat='垃圾外运', proj=P5, memo='垃圾外运', out=400),
          dict(date=D(2026, 3, 2), acct='现金', cat='售后维修', proj=P1, memo='完工后维修', out=260),
          dict(date=D(2025, 11, 25), acct='现金', cat='其他工程费用', memo='公共工程物料', out=780),
          # expenses / income
          dict(date=D(2025, 10, 31), acct='公户', cat='房租', memo='10月房租', out=8000, dept='总经办'),
          dict(date=D(2025, 11, 30), acct='公户', cat='房租', memo='11月房租', out=8000, dept='总经办'),
          dict(date=D(2025, 12, 31), acct='公户', cat='房租', memo='12月房租', out=8000, dept='总经办'),
          dict(date=D(2026, 1, 31), acct='公户', cat='房租', memo='1月房租', out=8000, dept='总经办'),
          dict(date=D(2026, 2, 28), acct='公户', cat='房租', memo='2月房租', out=8000, dept='总经办'),
          dict(date=D(2026, 3, 31), acct='公户', cat='房租', memo='3月房租', out=8000, dept='总经办'),
          dict(date=D(2025, 10, 8), acct='公户', cat='投流广告', memo='抖音投流', out=13600, dept='新媒体'),
          dict(date=D(2025, 10, 9), acct='公户', cat='投流广告', memo='小红书退回', inc=1589.21, dept='新媒体'),
          dict(date=D(2026, 1, 9), acct='公户', cat='投流广告', memo='抖音投流', out=10000, dept='新媒体'),
          dict(date=D(2025, 11, 15), acct='老板卡', cat='业务招待', memo='招待', out=770, dept='设计部'),
          dict(date=D(2026, 2, 14), acct='老板卡', cat='员工奖励', memo='正激励', out=300, dept='市场部'),
          dict(date=D(2025, 12, 15), acct='公户', cat='税费', memo='增值税附加', out=9241.77),
          dict(date=D(2026, 3, 18), acct='公户', cat='银行手续费', memo='年费', out=120),
          dict(date=D(2026, 1, 25), acct='公户', cat='利息收入', memo='利息', inc=35.5),
          dict(date=D(2026, 2, 26), acct='公户', cat='其他业务收入', memo='设计咨询', inc=1800),
          dict(date=D(2026, 3, 26), acct='公户', cat='罚款赔偿', memo='罚款', out=200),
          dict(date=D(2025, 12, 20), acct='公户', cat='错项目费用', memo='类别的利润表项目不配', out=150, bad=True),
          # 内部转账
          dict(date=D(2025, 10, 10), acct='老板卡', cat='内部转账', peer='现金', memo='柜面取现', out=5000),
          dict(date=D(2025, 12, 31), acct='老板卡', cat='内部转账', peer='公户', memo='转公户', out=60000),
          dict(date=D(2026, 2, 2), acct='现金', cat='内部转账', peer='公户', memo='现金存公户（记在收的一边）', inc=1500),
          # 股东、往来
          dict(date=D(2025, 11, 1), acct='公户', cat='股东投入', unit='股东戊', memo='投资', inc=100000),
          dict(date=D(2026, 1, 30), acct='老板卡', cat='退股（股东取款）', memo='退股', out=20000),
          dict(date=D(2025, 10, 20), acct='老板卡', cat='代收代付（关联公司）', unit='关联丁', memo='代收亮点定金', inc=2000),
          dict(date=D(2025, 11, 18), acct='老板卡', cat='代收代付（关联公司）', unit='关联丁', memo='代付亮点开支', out=5000),
          dict(date=D(2026, 1, 3), acct='现金', cat='借支还款', unit='借支庚', memo='借支', out=800),
          dict(date=D(2026, 2, 3), acct='备用金张三', cat='办公费', memo='备用金买办公用品', out=300, dept='行政部'),
          # 工资、社保
          dict(date=D(2025, 10, 15), acct='公户', cat='发工资', memo='发9月工资', out=30000),
          dict(date=D(2025, 10, 16), acct='公户', cat='缴社保公积金个税', memo='社保', out=5000),
          # 借款
          dict(date=D(2025, 12, 1), acct='公户', cat='借款', loan='L2', unit='出借方己', memo='借款', inc=50000),
          dict(date=D(2026, 1, 10), acct='公户', cat='借款', loan='L3', memo='股东借款', inc=30000),
          dict(date=D(2026, 2, 15), acct='公户', cat='还借款', loan='L1', memo='还本', out=60000),
          dict(date=D(2026, 3, 1), acct='公户', cat='付借款利息', loan='L1', memo='付利息', out=2000),
          dict(date=D(2026, 3, 1), acct='公户', cat='付借款利息', loan='L2', memo='付利息', out=1000),
          dict(date=D(2026, 3, 10), acct='公户', cat='借款', memo='没选借款编号的借款', inc=10000,
               want='注意：借款编号没选（本金算在短期借款里、利息算财务费用，借款汇总没有它）'),
          # 待查
          dict(date=D(2025, 12, 9), acct='老板卡', cat=None, memo='不知道是什么的支出', out=1234, bad=True,
               want='缺收支类别（这笔先算「待查」）'),
          dict(date=D(2025, 12, 11), acct='老板卡', cat='尾款', memo='没选项目的收款', inc=8888, bad=True,
               want='收客户款要选项目（不然算「待查」）'),
          dict(date=D(2026, 1, 21), acct='公户', cat='付材料款', memo='没选材料商的付款', out=999, bad=True,
               want='付材料款、工费、质保金、往来要选往来单位（不然算「待查」）'),
          dict(date=D(2026, 2, 22), acct='现金', cat='内部转账', memo='没选对方账户', out=100, bad=True,
               want='内部转账要选对方账户（不然算「待查」）'),
          dict(date=D(2026, 3, 3), acct='老板卡', cat='家具家电', proj='不存在的项目', memo='项目打错', out=700, bad=True,
               want='项目不在【项目台账】（先算「待查」）'),
          dict(date=D(2026, 3, 4), acct='老板卡', cat='坏类别', memo='类别没类型', out=50, bad=True,
               want='这个收支类别在【基础资料】没选类型（先算「待查」）'),
          dict(date=D(2025, 9, 30), acct='公户', cat='房租', memo='开账以前', out=8000, bad=True,
               want='（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）'),
          dict(date=D(2025, 12, 12), acct='不存在的账户', cat='房租', memo='账户打错', out=100, bad=True,
               want='账户不在【基础资料】的账户表'),
          dict(date=D(2025, 12, 13), acct='公户', cat='房租', memo='收支都填', inc=5, out=5, bad=True, want='一行只填收入或支出一边'),
          dict(date=D(2026, 1, 6), acct='老板卡', cat='房租', proj=P5, memo='费用选了项目', out=10, dept='总经办',
               want='注意：费用、收入类不算项目成本（要算这个工地的，类别选项目费用类）')]
    # 工资、提成
    for y, m in MONTHS:
        for e in EMPS:
            if e[0] == '孙离职' and (y, m) > (2025, 11):
                continue
            row = dict(month=D(y, m, 1), emp=e[0], days=26, act=26)
            if e[0] == '张设计' and (y, m) == (2026, 1):
                row['perf'] = 1500                                     # typed over the default
                row['absent'] = 100
            if e[0] == '王监理':
                row['fund_p'], row['fund_c'], row['tax'] = 200, 200, 35
            if e[0] == '李客户经理' and (y, m) == (2026, 2):
                row['dept'] = '设计部'                                 # typed over
            d['gz'].append(row)
    d['gz'] += [dict(month=D(2025, 12, 1), emp='张设计', note='重复的', bad=True, want='这个人这个月上面已经有一行（只算上面那行）'),
                dict(month=D(2025, 9, 1), emp='赵会计', note='开账以前', bad=True,
                     want='（开账以前月份的不算：开账时还欠的工资填在【基础资料】期初应付职工薪酬）'),
                dict(month=D(2026, 1, 1), emp='不在名册的人', bad=True, want='姓名不在【员工】表')]
    d['tc'] += [dict(month=D(2025, 12, 1), emp='张设计', proj=P3, type='签单提成', rate=0.02),
                dict(month=D(2025, 12, 1), emp='李客户经理', proj=P3, type='交款提成', rate=0.01),
                dict(month=D(2026, 1, 1), emp='张设计', proj=P4, type='设计费提成', rate=0.5),
                dict(month=D(2026, 2, 1), emp='李客户经理', proj=P5, type='交款提成', base=60000, rate=0.015),
                dict(month=D(2026, 3, 1), emp='张设计', proj=P7, type='完工提成', amt=1234.56),
                dict(month=D(2026, 3, 1), emp='李客户经理', proj=None, type='其他提成', amt=500),
                dict(month=D(2026, 2, 1), emp='孙离职', proj=P8, type='签单提成', rate=0.01,
                     want='（这个月【工资表】没有他：提成单独记欠他的钱）'),
                dict(month=D(2026, 1, 1), emp='张设计', proj=P9, type='增项提成', rate=0.1),
                dict(month=D(2026, 1, 1), emp='张设计', proj='不存在的项目', type='签单提成', amt=300, bad=True,
                     want='项目不在【项目台账】（这一行没算）')]
    # 发工资、交社保：每个月 15、16 号发上个月工资表的实发（不含提成）、交上个月的社保个税
    first = {}
    for row in d['gz']:
        if row.get('bad'):
            continue
        e = next(x for x in EMPS if x[0] == row['emp'])
        dflt = dict(base=e[3], perf=e[4], allow=e[5], soc_p=e[6], soc_c=e[7])
        v = lambda k: N(row[k]) if k in row else N(dflt.get(k))
        net = v('base') + v('perf') + v('allow') - N(row.get('absent')) - N(row.get('other')) - v('soc_p') - N(row.get('fund_p')) - N(row.get('tax'))
        wh = v('soc_p') + N(row.get('fund_p')) + N(row.get('tax')) + v('soc_c') + N(row.get('fund_c'))
        k_ = (row['month'].year, row['month'].month)
        a, b = first.get(k_, (0, 0))
        first[k_] = (a + net, b + wh)
    for (y, m), (net, wh) in sorted(first.items()):
        if (y, m) >= (2026, 3):
            continue
        ny, nm = y + (m == 12), m % 12 + 1
        z.append(dict(date=D(ny, nm, 15), acct='公户', cat='发工资', memo=f'发{m}月工资', out=xr(net, 2)))
        z.append(dict(date=D(ny, nm, 16), acct='公户', cat='缴社保公积金个税', memo=f'{m}月社保个税', out=xr(wh, 2)))
    # 发票
    d['xp'] += [dict(date=D(2025, 10, 20), no='XP001', proj=P1, kind='普通发票', total=40000),
                dict(date=D(2025, 12, 30), no='XP002', proj=P3, kind='增值税专用发票', total=100000, rate=0.03),
                dict(date=D(2026, 1, 20), no='XP003', proj=P3, kind='增值税专用发票', total=-5000, note='红字'),
                dict(date=D(2026, 3, 25), no='XP004', proj=P7, kind='电子普票', total=50000),
                dict(date=D(2026, 2, 12), no='XP005', proj=P4, kind='电子普票', total=2000, want='注意：这个项目在【项目台账】没标「需要发票」'),
                dict(date=D(2025, 9, 10), no='XP000', proj=P1, kind='普通发票', total=10000, note='开账以前开的')]
    d['jp'] += [dict(date=D(2025, 11, 30), no='JP001', unit='材料A', kind='增值税专用发票', total=15000),
                dict(date=D(2026, 1, 31), no='JP002', unit='材料C', kind='增值税专用发票', total=20000, proj=P5),
                dict(date=D(2026, 3, 31), no='JP003', unit='材料A', kind='电子专票', total=8000, rate=0.03),
                dict(date=D(2025, 9, 1), no='JP000', unit='材料A', kind='增值税专用发票', total=999, bad=True,
                     want='（开账以前的不算）'),
                dict(date=D(2026, 2, 1), no='JP009', unit='不认识的', kind='普通发票', total=500, bad=True, want='开票单位不在【往来单位】')]
    return d


_DATA = {}


def data():
    if 'd' not in _DATA:
        _DATA['d'] = gen()
    d = _DATA['d']
    if CLEAN:
        return {k: [r for r in v if not r.get('bad')] for k, v in d.items()}
    return d


def bad_projects():
    return [] if CLEAN else BAD_PROJECTS


def put(ws, r, cmap, vals):
    for k, v in vals.items():
        if v is not None and k in cmap:
            ws[f'{cmap[k]}{r}'] = v


def clear(ws, cmap, keys, r0, r1):
    for r in range(r0, r1 + 1):
        for k in keys:
            ws[f'{cmap[k]}{r}'] = None


def fill_entry(wb, clean=None):
    global CLEAN
    if clean is not None:
        CLEAN = clean
    d = data()
    j = wb[JC]
    for k, row in SET.items():
        if k in SETTINGS:
            j[f'B{row}'] = SETTINGS[k]
    clear(j, ACCc, ['name', 'type', 'open', 'no', 'note'], ACC0, ACC1)
    for i, a in enumerate(ACCOUNTS):
        put(j, ACC0 + i, ACCc, dict(name=a[0], type=a[1], open=a[2]))
    clear(j, LBc, ['name', 'type', 'pl', 'note'], LB0, LB1)
    cats = [c for c in CATS if not (CLEAN and c[0] in ('坏类别', '错项目费用'))]
    for i, c in enumerate(cats):
        put(j, LB0 + i, LBc, dict(name=c[0], type=c[1], pl=c[2], note=c[3]))
    clear(j, BMc, ['name', 'line'], BM0, BM1)
    for i, c in enumerate(DEPTS):
        put(j, BM0 + i, BMc, dict(name=c[0], line=c[1]))
    w = wb[DW]
    clear(w, DWc, DW_INPUT, R0, DW1)
    for i, u in enumerate(UNITS):
        put(w, R0 + i, DWc, dict(zip(['name', 'type', 'cat', 'contact', 'rate', 'inv', 'ap0', 'pre0', 'ret0', 'o0'], u)))
    x = wb[XM]
    clear(x, XMc, [k for k in XM_INPUT if k != 'name'], R0, XM1)
    keys = ['no', 'sign', 'cus', 'estate', 'unit', 'mode', 'designer', 'manager', 'pm', 'price', 'd_cash', 'd_gift', 'dfee', 'std',
            'start', 'done', 'settle', 'inv', 'rec0', 'cost0']
    for i, p in enumerate(PROJECTS):
        put(x, R0 + i, XMc, dict(zip(keys, p)))
    for n_, b in enumerate(bad_projects()):
        put(x, R0 + len(PROJECTS) + n_, XMc, {k: v for k, v in b.items() if k != 'want'})
    e = wb[YG]
    clear(e, YGc, YG_INPUT, R0, YG1)
    for i, em in enumerate(EMPS):
        put(e, R0 + i, YGc, dict(zip(['name', 'dept', 'state', 'base', 'perf', 'allow', 'soc_p', 'soc_c'], em)))
    jk = wb[JK]
    clear(jk, JKc, JK_INPUT, R0, JK1)
    for i, l in enumerate(LOANS):
        put(jk, R0 + i, JKc, dict(zip(['no', 'lender', 'bdate', 'amt', 'bal0', 'rate', 'due', 'mode', 'repay'], l)))
    for sh, cmap, rows in ((ZX, ZXc, d['zx']), (CG, CGc, d['cg']), (GF, GFc, d['gf']), (KK, KKc, d['kk']), (ZJ, ZJc, d['zj']),
                           (GZ, GZc, d['gz']), (TC, TCc, d['tc']), (XP, XPc, d['xp']), (JP, JPc, d['jp'])):
        ws = wb[sh]
        for i, row in enumerate(rows):
            put(ws, R0 + i, cmap, {k: v for k, v in row.items() if k not in ('bad', 'want')})


VIEWS = {
    'v1': dict(b4=2025, d4=12, js=(pname(2),), cb=(None,), dz=('材料A', None, None), ws=(None, None)),
    'v2': dict(b4=2026, d4=3, js=(pname(8),), cb=(pname(4),), dz=('经理甲', D(2025, 10, 1), D(2026, 3, 31)),
               ws=(D(2025, 10, 1), D(2026, 3, 31))),
    'v3': dict(b4=None, d4=None, js=(None,), cb=(pname(0),), dz=(None, None, None), ws=(None, None)),
}
VIEW = dict(VIEWS['v1'])


def fill_report(wb):
    h = wb[HOME]
    h['B4'], h['D4'] = VIEW['b4'], VIEW['d4']
    wb[JS]['B3'] = VIEW['js'][0]
    wb[CB]['B3'] = VIEW['cb'][0]
    z = wb[DZ]
    z['B3'], z['E3'], z['H3'] = VIEW['dz']
    w = wb[WS]
    w['B3'], w['E3'] = VIEW['ws']


# ============================================================================= the model
def idx_of(names, x):
    """1-based position of TRIM(x) among names (first match), 0 when blank or not there"""
    t = tx(x)
    if not t:
        return 0
    for i, n in enumerate(names):
        if tx(n) == t:
            return i + 1
    return 0


class Obj(dict):
    __getattr__ = dict.__getitem__

    def __setattr__(self, k, v):
        self[k] = v


class Model:
    pass


def model():
    d = data()
    M = Model()
    M.acc = [a[0] for a in ACCOUNTS]
    M.acc_type = {i + 1: a[1] for i, a in enumerate(ACCOUNTS)}
    M.acc_open = {i + 1: N(a[2]) for i, a in enumerate(ACCOUNTS)}
    cats = [c for c in CATS if not (CLEAN and c[0] in ('坏类别', '错项目费用'))]
    M.cats = cats
    M.cat_names = [c[0] for c in cats]
    allowed = {K[k]: [PL[x] for x in v] for k, v in PL_OF_KIND.items()}

    def cat_kind(c):
        return LB_TYPES.index(c[1]) + 1 if c[1] in LB_TYPES else 0

    def cat_pl(c):
        kd = cat_kind(c)
        if kd not in (K['费用'], K['收入']):
            return 0
        z = PL_ITEMS.index(c[2]) + 1 if c[2] in PL_ITEMS else 0
        return z if z in allowed[kd] else PL[PL_DEFAULT['费用' if kd == K['费用'] else '收入']]
    M.cat_kind = {i + 1: cat_kind(c) for i, c in enumerate(cats)}
    M.cat_pl = {i + 1: cat_pl(c) for i, c in enumerate(cats)}
    M.depts = [x[0] for x in DEPTS]
    M.dept_line = {i + 1: (WAGE_LINES.index(x[1]) + 1 if x[1] in WAGE_LINES else 2) for i, x in enumerate(DEPTS)}
    M.matcats = [x[0] for x in P.MAT_CATS]
    M.labor = [x[0] for x in P.LABOR_ITEMS]
    M.ktypes = [x[0] for x in P.DEDUCT_TYPES]
    M.khow = {i + 1: KK_HOW.index(x[1]) + 1 for i, x in enumerate(P.DEDUCT_TYPES)}
    M.units = [u[0] for u in UNITS]
    M.utype = {i + 1: (DW_TYPES.index(u[1]) + 1 if u[1] in DW_TYPES else DWT['其他']) for i, u in enumerate(UNITS)}
    M.U = {i + 1: Obj(name=u[0], cat=u[2] or '', rate=u[4], inv=u[5], apo=N(u[6]) - N(u[7]), ret0=N(u[8]), o0=N(u[9]))
           for i, u in enumerate(UNITS)}
    # projects
    keys = ['no', 'sign', 'cus', 'estate', 'unit', 'mode', 'designer', 'manager', 'pm', 'price', 'd_cash', 'd_gift', 'dfee', 'std',
            'start', 'done', 'settle', 'inv', 'rec0', 'cost0']
    rows = [dict(zip(keys, p)) for p in PROJECTS] + [dict(b) for b in bad_projects()]
    M.X = []
    for i, p in enumerate(rows):
        name = tx(p.get('estate')) + tx(p.get('unit'))
        sd = p.get('settle') or p.get('done') or None
        sdv = ser(sd) if sd else 0
        X = Obj(i=i + 1, name=name, cus=tx(p.get('cus')), no=tx(p.get('no')), sign=p.get('sign'), mode=tx(p.get('mode')),
                designer=tx(p.get('designer')), manager=tx(p.get('manager')), pm=tx(p.get('pm')), price=N(p.get('price')),
                dfee=N(p.get('dfee')), std=N(p.get('std')), disc=N(p.get('d_cash')) + N(p.get('d_gift')), start=p.get('start'),
                sd=sd, inv=1 if p.get('inv') == '是' else 0, rec0=N(p.get('rec0')) if name else 0, want=p.get('want'))
        X.base = X.price + X.dfee if name else 0
        X.c0 = 0 if (not name or (sd and sd < OPEN)) else N(p.get('cost0'))
        X.cost0_raw = N(p.get('cost0'))
        M.X.append(X)
    M.xnames = [x.name for x in M.X]
    M.pidx = lambda nm_: idx_of(M.xnames, nm_)
    for X in M.X:                                  # a repeated name: only the first row counts (项目底稿 leaves the others out)
        if X.name and M.xnames.index(X.name) != X.i - 1:
            X.name, X.base, X.c0, X.rec0, X.sd = '', 0, 0, 0, None
    M.psd = lambda pi: (M.X[pi - 1].sd if pi and M.X[pi - 1].name else None)

    def rd(ok, pi, day):
        if not ok:
            return None
        if pi == 0:
            return day
        sd = M.psd(pi)
        return max(day, sd) if sd else None
    # 增减项
    M.ZX = []
    for n_, r in enumerate(d['zx']):
        pi = M.pidx(r.get('proj'))
        ok = isinstance(r.get('date'), D) and pi > 0 and isnum(r.get('amt'))
        M.ZX.append(Obj(j=n_ + 1, date=r['date'], pi=pi, ok=ok, amt=xr(r['amt'], 2) if ok else 0, rd=rd(ok, pi, r['date']) if ok else None,
                        item=tx(r.get('item')), note=tx(r.get('note')), r=r))
    # 材料采购
    M.CG = []
    for n_, r in enumerate(d['cg']):
        si = idx_of(M.units, r.get('sup'))
        pi = M.pidx(r.get('proj'))
        U = M.U.get(si)
        cat = r['cat'] if 'cat' in r else (U.cat if U else '')
        rate = r['rate'] if 'rate' in r else ((U.rate if U and N(U.rate) else None) if si else None)
        amt = r.get('amt')
        down = r['down'] if 'down' in r else (xr(amt * rate, 2) if isnum(amt) and isnum(rate) else None)
        inv = r['inv'] if 'inv' in r else (('是' if (U and U.inv == '是') else '否') if si else '')
        ok = (r['date'] >= OPEN and si > 0 and isnum(amt) and (r.get('rebate') is None or isnum(r.get('rebate')))
              and (down is None or isnum(down)) and (not tx(r.get('proj')) or pi > 0))
        net = xr(amt - N(r.get('rebate')) - N(down), 2) if isnum(amt) else None
        M.CG.append(Obj(j=n_ + 1, date=r['date'], si=si, pi=pi, cat=cat, rate=rate, down=down, inv=inv, ok=ok, amt=amt,
                        rebate=r.get('rebate'), net=net, net_u=net if ok else 0, inv_u=1 if ok and inv == '是' else 0,
                        rd=rd(ok, pi, r['date']), item=tx(r.get('item')), note=tx(r.get('note')), r=r))
    # 项目工费
    M.GF = []
    for n_, r in enumerate(d['gf']):
        ui = idx_of(M.units, r.get('pm'))
        pi = M.pidx(r.get('proj'))
        ret = tx(r.get('item')) == RET_ITEM
        ok = r['date'] >= OPEN and ui > 0 and isnum(r.get('amt')) and (not tx(r.get('proj')) or pi > 0)
        a = xr(r['amt'], 2) if isnum(r.get('amt')) else 0
        M.GF.append(Obj(j=n_ + 1, date=r['date'], ui=ui, pi=pi, ret=ret, ok=ok, cost_u=a if ok and not ret else 0,
                        pay_u=(-abs(a) if ret else a) if ok else 0, ret_u=abs(a) if ok and ret else 0, rd=rd(ok, pi, r['date']),
                        item=tx(r.get('item')), calc=tx(r.get('calc')), note=tx(r.get('note')), r=r))
    # 供应商扣款
    M.KK = []
    for n_, r in enumerate(d['kk']):
        ui = idx_of(M.units, r.get('unit'))
        pi = M.pidx(r.get('proj'))
        ti = idx_of(M.ktypes, r.get('type'))
        hw = M.khow.get(ti, 0)
        ok = r['date'] >= OPEN and ui > 0 and hw > 0 and isnum(r.get('amt')) and (not tx(r.get('proj')) or pi > 0)
        a = xr(r['amt'], 2) if ok else 0
        rdv = None
        if ok:
            rdv = r['date'] if (hw != HOW['冲减成本'] or pi == 0) else (max(r['date'], M.psd(pi)) if M.psd(pi) else None)
        M.KK.append(Obj(j=n_ + 1, date=r['date'], ui=ui, pi=pi, ti=ti, hw=hw, ok=ok, amt_u=a,
                        cost_u=-a if hw == HOW['冲减成本'] else 0, inc_u=a if hw == HOW['其他收入'] else 0,
                        ret_u=a if hw == HOW['质保金'] else 0, rd=rdv, type=tx(r.get('type')), note=tx(r.get('note')), r=r))
    # 短期借款
    M.loans = [l[0] for l in LOANS]
    M.L = {i + 1: Obj(no=l[0], lender=l[1], bdate=l[2], amt=N(l[3]), bal0=N(l[4]), rate=N(l[5]), due=l[6],
                      mode=1 if l[7] == '按月计提' else 0) for i, l in enumerate(LOANS)}
    # 资金台帐
    M.Z = []
    need_unit = (K['材料款'], K['工费'], K['质保金'], K['往来'])
    for n_, r in enumerate(d['zj']):
        ai = idx_of(M.acc, r.get('acct'))
        ci_ = idx_of(M.cat_names, r.get('cat'))
        k0 = M.cat_kind.get(ci_, 0)
        pi = M.pidx(r.get('proj'))
        ui = idx_of(M.units, r.get('unit'))
        li = idx_of(M.loans, r.get('loan'))
        pp = idx_of(M.acc, r.get('peer'))
        peer = (0 if pp == ai else pp) if k0 == K['内部转账'] else 0
        di = idx_of(M.depts, r.get('dept'))
        inc, out, fee = r.get('inc'), r.get('out'), r.get('fee')
        ok = (isinstance(r.get('date'), D) and r['date'] >= OPEN and ai > 0 and (N(inc) != 0 or N(out) != 0 or N(fee) != 0))
        kind = 0
        if ok:
            bad = ((k0 == K['客户款'] and pi == 0) or (k0 == K['项目费用'] and tx(r.get('proj')) and pi == 0)
                   or (k0 in need_unit and ui == 0) or (k0 == K['内部转账'] and peer == 0))
            kind = 0 if bad else k0
        pl = 0
        if kind in (K['费用'], K['收入']):
            pl = M.cat_pl[ci_]
        elif kind == K['借款利息'] and (li == 0 or M.L[li].mode == 0):
            pl = PL['财务费用']
        gross = N(inc) - N(out) if ok else 0
        fee_u = N(fee) if ok else 0
        rdv = None
        if kind == K['项目费用']:
            rdv = r['date'] if pi == 0 else (max(r['date'], M.psd(pi)) if M.psd(pi) else None)
        M.Z.append(Obj(j=n_ + 1, date=r.get('date'), ai=ai, ci=ci_, k0=k0, pi=pi, ui=ui, li=li, peer=peer, di=di, ok=ok, kind=kind,
                       pl=pl, gross=gross, fee=fee_u, net=gross - fee_u, xfer=-gross if kind == K['内部转账'] else 0,
                       tbd=-gross if ok and kind == 0 else 0, rd=rdv, mi=mseq(r['date']) if ok else 0, memo=tx(r.get('memo')),
                       note=tx(r.get('note')), r=r))
    # 员工、工资表、提成
    M.emps = [e[0] for e in EMPS]
    M.E = {i + 1: Obj(name=e[0], dept=e[1], di=idx_of(M.depts, e[1]), base=e[3], perf=e[4], allow=e[5], soc_p=e[6], soc_c=e[7])
           for i, e in enumerate(EMPS)}
    for e in M.E.values():
        e.line = M.dept_line.get(e.di, 2) if e.di else 2
    M.TC = []
    for n_, r in enumerate(d['tc']):
        ei = idx_of(M.emps, r.get('emp'))
        pi = M.pidx(r.get('proj'))
        mu = eomd(r['month'])
        X = M.X[pi - 1] if pi else None
        t = tx(r.get('type'))
        if 'base' in r:
            base = r['base']
        elif not pi:
            base = None
        elif t == '设计费提成':
            base = X.dfee
        elif t == '增项提成':
            base = sum(z.amt for z in M.ZX if z.pi == pi)
        else:
            base = X.std if X.std else X.price
        amt = r['amt'] if 'amt' in r else (xr(base * r['rate'], 2) if isnum(base) and isnum(r.get('rate')) else None)
        ok = mu >= OPEN and ei > 0 and isnum(amt) and (not tx(r.get('proj')) or pi > 0)
        M.TC.append(Obj(j=n_ + 1, mu=mu, ei=ei, pi=pi, base=base, amt=amt, ok=ok, amt_u=xr(amt, 2) if ok else 0,
                        line=M.E[ei].line if ei else 2, rd=rd(ok, pi, mu), type=t, rate=r.get('rate'), note=tx(r.get('note')), r=r))
    M.GZ = []
    seen = set()
    for n_, r in enumerate(d['gz']):
        ei = idx_of(M.emps, r.get('emp'))
        mu = eomd(r['month'])
        E = M.E.get(ei)
        dept = r['dept'] if 'dept' in r else (E.dept if E else '')
        di = idx_of(M.depts, dept)
        dflt = lambda k: (r[k] if k in r else ((E[k] if E and N(E[k]) else None) if E else None))
        vals = {k: dflt(k) for k in ('base', 'perf', 'allow', 'soc_p', 'soc_c')}
        for k in ('absent', 'other', 'fund_p', 'tax', 'fund_c'):
            vals[k] = r.get(k)
        comm = sum(t.amt_u for t in M.TC if t.ei == ei and t.mu == mu) if ei else None
        gross = xr(N(vals['base']) + N(vals['perf']) + N(comm) + N(vals['allow']) - N(vals['absent']) - N(vals['other']), 2) if ei else None
        net = xr(N(gross) - N(vals['soc_p']) - N(vals['fund_p']) - N(vals['tax']), 2) if ei else None
        first = (ei, mu) not in seen
        if ei:
            seen.add((ei, mu))
        ok = mu >= OPEN and ei > 0 and first
        G = Obj(j=n_ + 1, mu=mu, ei=ei, dept=dept, di=di, line=M.dept_line.get(di, 2) if di else 2, comm=comm, gross=gross, net=net,
                ok=ok, first=first, r=r, **vals)
        G.cost = xr(N(gross) - N(comm) + N(vals['soc_c']) + N(vals['fund_c']), 2) if ok else 0
        G.wh = xr(N(vals['soc_p']) + N(vals['fund_p']) + N(vals['tax']) + N(vals['soc_c']) + N(vals['fund_c']), 2) if ok else 0
        M.GZ.append(G)
    for t in M.TC:
        t.inpay = 1 if t.ok and any(g.ok and g.ei == t.ei and g.mu == t.mu for g in M.GZ) else 0
    # 发票
    M.XP = []
    for n_, r in enumerate(d['xp']):
        pi = M.pidx(r.get('proj'))
        ok = isinstance(r.get('date'), D) and pi > 0 and isnum(r.get('total'))
        rate = r['rate'] if 'rate' in r else SETTINGS['xrate']
        tax = xr(r['total'] / (1 + rate) * rate, 2)
        M.XP.append(Obj(j=n_ + 1, date=r['date'], pi=pi, ok=ok, amt_u=xr(r['total'], 2) if ok else 0, rate=rate, tax=tax,
                        net=xr(r['total'] - tax, 2), r=r))
    M.JP = []
    for n_, r in enumerate(d['jp']):
        ui = idx_of(M.units, r.get('unit'))
        pi = M.pidx(r.get('proj'))
        ok = r['date'] >= OPEN and ui > 0 and isnum(r.get('total')) and (not tx(r.get('proj')) or pi > 0)
        rate = r['rate'] if 'rate' in r else SETTINGS['jrate']
        tax = xr(r['total'] / (1 + rate) * rate, 2)
        M.JP.append(Obj(j=n_ + 1, date=r['date'], ui=ui, pi=pi, ok=ok, amt_u=xr(r['total'], 2) if ok else 0, rate=rate, tax=tax,
                        net=xr(r['total'] - tax, 2), r=r))
    dates = ([z.date for z in M.Z if z.ok] + [c.date for c in M.CG if c.ok] + [g.date for g in M.GF if g.ok]
             + [k.date for k in M.KK if k.ok] + [g.mu for g in M.GZ if g.ok or g.ei] + [t.mu for t in M.TC if t.ok])
    # entry 最后日: MAX(开账, ZJ / CG / GF date_u) (all rows with a date); report 最后记录日 adds KK, GZ mu, TC mu
    M.last_entry = max([OPEN] + [z.date for z in M.Z if isinstance(z.date, D)] + [c.date for c in M.CG] + [g.date for g in M.GF])
    M.last = max([z.date for z in M.Z if isinstance(z.date, D)] + [c.date for c in M.CG] + [g.date for g in M.GF] + [k.date for k in M.KK]
                 + [g.mu for g in M.GZ] + [t.mu for t in M.TC])
    return M


# ----------------------------------------------------------------------------- figures per date
def proj_costs(M, pi, upto_):
    """the cost pieces of project pi with dates on or before upto_"""
    c = Obj(mat=0.0, lab=0.0, ded=0.0, exp=0.0, com=0.0)
    for r in M.CG:
        if r.pi == pi and r.ok and r.date <= upto_:
            c.mat += r.net_u
    for r in M.GF:
        if r.pi == pi and r.ok and r.date <= upto_:
            c.lab += r.cost_u
    for r in M.KK:
        if r.pi == pi and r.ok and r.date <= upto_:
            c.ded += r.cost_u
    for z in M.Z:
        if z.pi == pi and z.kind == K['项目费用'] and z.date <= upto_:
            c.exp -= z.gross
    for t in M.TC:
        if t.pi == pi and t.ok and t.mu <= upto_:
            c.com += t.amt_u
    return c


def proj_at(M, X, day):
    """a project at the end of day: 增减项, 已收, cost pieces, recognised, 应收 (负＝预收), 未完工成本"""
    pi = X.i
    f = Obj()
    f.chg = sum(z.amt for z in M.ZX if z.pi == pi and z.ok and z.date <= day) if X.name else 0
    f.rcv = (X.rec0 + sum(z.gross for z in M.Z if z.pi == pi and z.kind == K['客户款'] and z.date <= day)) if X.name else 0
    c = proj_costs(M, pi, day) if X.name else Obj(mat=0, lab=0, ded=0, exp=0, com=0)
    f.update(c)
    f.cost = xr(X.c0 + c.mat + c.lab + c.ded + c.exp + c.com, 2)
    f.total = X.base + f.chg
    done = X.sd is not None and X.sd <= day and X.name
    f.recog = f.total if done else 0
    f.ar = xr(f.recog - f.rcv, 2)
    f.wip = 0 if done else f.cost
    f.st = 0 if not X.name else (3 if done else (2 if X.start and X.start <= day else 1))
    return f


def proj_open(M, X):
    """at 开账"""
    if not X.name:
        return 0.0, 0.0
    rec = X.base + sum(z.amt for z in M.ZX if z.pi == X.i and z.ok and z.date < OPEN) if (X.sd and X.sd < OPEN) else 0
    return xr(rec - X.rec0, 2), X.c0


def unit_moves(M, i, test):
    """moves of unit i whose date passes test(date)"""
    m = Obj(pur=0.0, lab=0.0, ded=0.0, pay=0.0, ret=0.0, o=0.0)
    for r in M.CG:
        if r.si == i and r.ok and test(r.date):
            m.pur += r.net_u
    for r in M.GF:
        if r.ui == i and r.ok and test(r.date):
            m.lab += r.pay_u
            m.ret += r.ret_u
    for r in M.KK:
        if r.ui == i and r.ok and test(r.date):
            m.ded += r.amt_u
            m.ret += r.ret_u
    for z in M.Z:
        if z.ui == i and z.kind and test(z.date):
            if z.kind in (K['材料款'], K['工费']):
                m.pay -= z.gross
            elif z.kind == K['质保金']:
                m.ret += z.gross
            elif z.kind == K['往来']:
                m.o -= z.gross
    return m


def apd(m):
    return m.pur + m.lab - m.ded - m.pay


def acc_bal(M, i, day):
    b = M.acc_open[i]
    for z in M.Z:
        if z.ok and z.date <= day:
            if z.ai == i:
                b += z.net
            if z.peer == i:
                b += z.xfer
    return xr(b, 2)


def acc_flow(M, i, lo, hi):
    inn = out = fee = 0.0
    for z in M.Z:
        if z.ok and lo <= z.date <= hi:
            if z.ai == i:
                inn += max(z.gross, 0)
                out += max(-z.gross, 0)
                fee += z.fee
            if z.peer == i:
                inn += max(z.xfer, 0)
                out += max(-z.xfer, 0)
    return inn, out, fee


def loan_figs(M, i, y, m):
    """借款底稿 for loan i, 首页 year y month m"""
    L = M.L[i]
    f = Obj()
    flows = [z for z in M.Z if z.li == i and z.kind == K['借款本金']]
    Kp = mseq(D(y, 1, 1) - dt.timedelta(days=1))
    f.acc_pre = 0.0 if (L.mode == 0 or Kp < 1) else L.rate / 12 * (L.bal0 * Kp + sum(z.gross * (Kp + 1 - z.mi) for z in flows if z.mi <= Kp))
    f.b, f.a = {}, {}
    upto_ = max(eom(y, m), eomd(max(M.last, OPEN)))         # interest is accrued up to the later of 月末 and the last record's month
    for mm in range(1, 13):
        me = eom(y, mm)
        f.b[mm] = 0 if (me < OPEN or me > upto_) else L.bal0 + sum(z.gross for z in flows if z.date <= me)
        f.a[mm] = L.rate / 12 * f.b[mm] if L.mode == 1 else 0
    y0, m0, m1 = D(y, 1, 1), D(y, m, 1), eom(y, m)
    f.bal_y0 = L.bal0 + sum(z.gross for z in flows if z.date < y0)
    f.bal_m0 = L.bal0 + sum(z.gross for z in flows if z.date < m0)
    f.lent_m = sum(z.gross for z in flows if m0 <= z.date <= m1 and z.gross > 0)
    f.rep_m = -sum(z.gross for z in flows if m0 <= z.date <= m1 and z.gross < 0)
    f.bal_m1 = xr(f.bal_m0 + f.lent_m - f.rep_m, 2)
    f.lent_y = sum(z.gross for z in flows if y0 <= z.date <= m1 and z.gross > 0)
    f.rep_y = -sum(z.gross for z in flows if y0 <= z.date <= m1 and z.gross < 0)
    f.lent_all = sum(z.gross for z in flows if z.date <= m1 and z.gross > 0)
    ints = [z for z in M.Z if z.li == i and z.kind == K['借款利息']]
    f.paid_y0 = -sum(z.gross for z in ints if z.date < y0)
    f.paid_y = -sum(z.gross for z in ints if y0 <= z.date <= m1)
    f.paid_m1 = f.paid_y0 + f.paid_y
    f.acc_y = sum(f.a[mm] for mm in range(1, m + 1))
    f.int_y = f.acc_y if L.mode == 1 else f.paid_y
    f.due_y0 = f.acc_pre - f.paid_y0 if L.mode == 1 else 0
    f.due_m1 = f.acc_pre + f.acc_y - f.paid_m1 if L.mode == 1 else 0
    if f.bal_m1 <= 0.005 and (L.bal0 > 0 or f.lent_all > 0):
        f.status = '已还清'
    elif not L.due:
        f.status = '未到期'
    elif L.due <= m1:
        f.status = '已到期'
    elif (L.due - m1).days <= SETTINGS['warn']:
        f.status = '快到期'
    else:
        f.status = '未到期'
    f.act = 1 if (abs(f.bal_y0) > 0.005 or abs(f.bal_m1) > 0.005 or f.lent_y or f.rep_y or f.paid_y or abs(f.due_m1) > 0.005) else 0
    return f


def month_figs(M, lo, hi, loans_a):
    """利润表 for lo..hi (月度底稿 row); loans_a = accrued interest of the row"""
    P_ = lambda day: day is not None and lo <= day <= hi
    f = Obj()
    f.rv_base = sum(X.base for X in M.X if X.name and X.sd and P_(X.sd))
    f.rv_chg = sum(z.amt for z in M.ZX if z.ok and P_(z.rd))
    f.rv = f.rv_base + f.rv_chg
    f.ko = sum(k.inc_u for k in M.KK if k.ok and P_(k.rd))
    pl = lambda item: sum(z.gross for z in M.Z if z.pl == PL[item] and P_(z.date))
    f.oi = pl('其他业务收入')
    f.sales = f.rv + f.ko + f.oi
    f.c_mat = sum(c.net_u for c in M.CG if c.ok and P_(c.rd))
    f.c_lab = sum(g.cost_u for g in M.GF if g.ok and P_(g.rd))
    f.c_exp = -sum(z.gross for z in M.Z if z.kind == K['项目费用'] and P_(z.rd))
    f.c_com = sum(t.amt_u for t in M.TC if t.ok and t.pi > 0 and P_(t.rd))
    f.c_ded = sum(k.cost_u for k in M.KK if k.ok and P_(k.rd))
    f.c_c0 = sum(X.c0 for X in M.X if X.name and X.sd and P_(X.sd))
    wage = lambda ln: (sum(g.cost for g in M.GZ if g.ok and g.line == ln and P_(g.mu))
                       + sum(t.amt_u for t in M.TC if t.ok and t.pi == 0 and t.line == ln and P_(t.rd)))
    f.c_wage = wage(LINE['营业成本'])
    f.cogs = f.c_mat + f.c_lab + f.c_exp + f.c_com + f.c_ded + f.c_c0 + f.c_wage
    f.gross = f.sales - f.cogs
    f.w1, f.w2 = wage(LINE['销售费用']), wage(LINE['管理费用'])
    f.e_sell = -pl('销售费用') + f.w1
    f.e_admin = -pl('管理费用') + f.w2
    f.e_int = loans_a
    f.e_fee = sum(z.fee for z in M.Z if z.ok and P_(z.date))
    f.e_fin = -pl('财务费用') + f.e_fee + f.e_int
    f.e_tax = -pl('税金及附加')
    f.op = f.gross - f.e_sell - f.e_admin - f.e_fin - f.e_tax
    f.nin = pl('营业外收入')
    f.nout = -pl('营业外支出')
    f.pbt = f.op + f.nin - f.nout
    f.e_it = -pl('所得税')
    f.net = f.pbt - f.e_it
    f.n_done = sum(1 for X in M.X if X.name and X.sd and P_(X.sd))
    f.n_sign = sum(1 for X in M.X if X.sign and P_(X.sign))
    f.sign_amt = sum(X.price for X in M.X if X.sign and P_(X.sign))
    f.rcv = sum(z.gross for z in M.Z if z.kind == K['客户款'] and P_(z.date))
    f.pay = -sum(z.gross for z in M.Z if z.kind in (K['材料款'], K['工费'], K['质保金']) and P_(z.date))
    f.cash_in = sum(z.gross for z in M.Z if z.ok and z.gross > 0 and z.kind != K['内部转账'] and P_(z.date))
    f.cash_out = -sum(z.gross for z in M.Z if z.ok and z.gross < 0 and z.kind != K['内部转账'] and P_(z.date))
    return f


def view_period(M, v):
    base = max(M.last, OPEN)
    y = v['b4'] if v['b4'] is not None else base.year
    if v['d4'] is not None:
        m = v['d4']
    else:
        m = base.month if y == base.year else 12
    return y, m, D(y, 1, 1), D(y, m, 1), eom(y, m)


# ============================================================================= checking
def checker(res):
    def norm(x):
        if isinstance(x, dt.datetime):
            return x.date()
        if x is None:
            return ''
        return x

    def close(got, want, tol):
        got, want = norm(got), norm(want)
        if isnum(want) and isnum(got):
            return abs(got - want) <= tol
        if isinstance(want, D) and isnum(got):
            return ser(want) == got
        if isinstance(want, D) and isinstance(got, D):
            return want == got
        if want == 0 and got in ('', None):
            return False
        return (got if got != '' else '') == want

    def chk(label, got, want, tol=0.006, quiet=True):
        ok = close(got, want, tol)
        res.append(ok)
        if not ok:
            print(f'  XX  {label}: got {norm(got)!r} want {norm(want)!r}')
        elif not quiet:
            print(f'  ok  {label}')
        return ok
    return chk


def load_view(recalc, outdir, name, reuse):
    import build85
    path = os.path.join(outdir, f'_test_{name}.xlsx')
    VIEW.clear()
    VIEW.update(VIEWS[name])
    if not (reuse and os.path.exists(path)):
        info = build85.recalc_merged(path, recalc, fill_entry, fill_report)
        print(name, 'recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '')
    else:
        wb = build85.build_entry()
        report85.build_report(wb, ext=False)              # fills ROWS
    return load_workbook(path, data_only=True)


def V(ws, c, r):
    return ws[f'{c}{r}'].value


def tipclass(t):
    t = tx(t)
    if not t:
        return ''
    if t.startswith('注意'):
        return 'orange'
    if t.startswith('（'):
        return 'gray'
    return 'red'


def check_tips(ws, cmap, rows, label, chk):
    """rows that say what tip they want get exactly it; the others have no red tip"""
    for n_, r in enumerate(rows):
        got = tx(V(ws, cmap['tip'], R0 + n_))
        if r.get('want'):
            chk(f'{label} 第{R0 + n_}行 提示', got, r['want'])
        else:
            chk(f'{label} 第{R0 + n_}行 没红字', tipclass(got) != 'red', True)
            if tipclass(got) == 'red':
                print('     ', got)


def check_entry(wb, M, chk):
    print('== entry book')
    d = data()
    ws = wb[XM]
    for X in M.X:
        r = R0 + X.i - 1
        c = lambda k: V(ws, XMc[k], r)
        if X.want:
            chk(f'项目台账 {r} 提示', tx(c('tip')), X.want)
        if not X.name:
            continue
        chg = sum(z.amt for z in M.ZX if z.pi == X.i)
        recv = xr(X.rec0 + sum(z.gross for z in M.Z if z.pi == X.i and z.kind == K['客户款']), 2)
        pc = proj_costs(M, X.i, D(2099, 1, 1))
        cost = xr(X.c0 + pc.mat + pc.lab + pc.ded + pc.exp + pc.com, 2)
        chk(f'项目台账 {X.name} 名称', c('name'), X.name)
        chk(f'项目台账 {X.name} 增减项', c('chg'), chg)
        chk(f'项目台账 {X.name} 应收总额', c('total'), X.base + chg)
        chk(f'项目台账 {X.name} 已收', c('recv'), recv)
        chk(f'项目台账 {X.name} 未收', c('unpaid'), xr(X.base + chg - recv, 2))
        chk(f'项目台账 {X.name} 成本', c('cost'), cost)
        chk(f'项目台账 {X.name} 毛利', c('gp'), xr(X.base + chg - cost, 2))
        st = 3 if X.sd else (2 if X.start else 1)
        chk(f'项目台账 {X.name} 状态', c('status'), STATUS[st - 1])
    for X in M.X:
        if X.name and X.sd and X.sd < OPEN and X.cost0_raw:
            chk(f'项目台账 {X.name} 开账前完工的开账前成本提示', tx(V(ws, XMc['tip'], R0 + X.i - 1)), '注意：开账以前就完工的，开账前成本不用填（不算）')
    # 往来单位 balances
    ws = wb[DW]
    for i, U in M.U.items():
        m = unit_moves(M, i, lambda day: True)
        chk(f'往来单位 {U.name} 应付', V(ws, DWc['ap'], R0 + i - 1), xr(U.apo + apd(m), 2))
        chk(f'往来单位 {U.name} 质保金', V(ws, DWc['ret'], R0 + i - 1), xr(U.ret0 + m.ret, 2))
        chk(f'往来单位 {U.name} 其他往来', V(ws, DWc['o'], R0 + i - 1), xr(U.o0 + m.o, 2))
    # accounts
    ws = wb[JC]
    for i in range(1, len(ACCOUNTS) + 1):
        chk(f'账户 {ACCOUNTS[i - 1][0]} 当前余额', V(ws, ACCc['bal'], ACC0 + i - 1), acc_bal(M, i, D(2099, 1, 1)))
    # 资金台帐 running balance and kinds
    ws = wb[ZJ]
    for z in M.Z:
        r = R0 + z.j - 1
        if z.ok:
            b = M.acc_open[z.ai]
            for y_ in M.Z[:z.j]:
                if y_.ok and y_.ai == z.ai:
                    b += y_.net
                if y_.ok and y_.peer == z.ai:
                    b += y_.xfer
            chk(f'资金台帐 {r} 余额', V(ws, ZJc['bal'], r), xr(b, 2))
        chk(f'资金台帐 {r} 类型码', V(ws, ZJc['kind'], r), z.kind)
    check_tips(ws, ZJc, d['zj'], '资金台帐', chk)
    # 材料采购 defaults
    ws = wb[CG]
    for c_ in M.CG:
        r = R0 + c_.j - 1
        chk(f'材料采购 {r} 类别', tx(V(ws, CGc['cat'], r)), tx(c_.cat))
        chk(f'材料采购 {r} 下浮率', V(ws, CGc['rate'], r), c_.rate if c_.rate is not None else '')
        chk(f'材料采购 {r} 下浮金额', V(ws, CGc['down'], r), c_.down if c_.down is not None else '')
        chk(f'材料采购 {r} 要票', tx(V(ws, CGc['inv'], r)), c_.inv)
        chk(f'材料采购 {r} 净额', V(ws, CGc['net'], r), c_.net if c_.net is not None else '')
    check_tips(ws, CGc, d['cg'], '材料采购', chk)
    for sh, cmap, key in ((ZX, ZXc, 'zx'), (GF, GFc, 'gf'), (KK, KKc, 'kk'), (TC, TCc, 'tc'), (XP, XPc, 'xp'), (JP, JPc, 'jp'),
                          (GZ, GZc, 'gz')):
        check_tips(wb[sh], cmap, d[key], sh, chk)
    # 工资表
    ws = wb[GZ]
    for g in M.GZ:
        r = R0 + g.j - 1
        if not g.ei:
            continue
        chk(f'工资表 {r} 部门', tx(V(ws, GZc['dept'], r)), tx(g.dept))
        for k in ('base', 'perf', 'allow', 'soc_p', 'soc_c'):
            chk(f'工资表 {r} {k}', V(ws, GZc[k], r), g[k] if g[k] is not None else '')
        chk(f'工资表 {r} 提成', V(ws, GZc['comm'], r), g.comm)
        chk(f'工资表 {r} 应发', V(ws, GZc['gross'], r), g.gross)
        chk(f'工资表 {r} 实发', V(ws, GZc['net'], r), g.net)
    ws = wb[TC]
    for t in M.TC:
        r = R0 + t.j - 1
        chk(f'提成登记 {r} 基数', V(ws, TCc['base'], r), t.base if t.base is not None else '')
        chk(f'提成登记 {r} 金额', V(ws, TCc['amt'], r), t.amt if t.amt is not None else '')
    # 发票
    for sh, cmap, rows in ((XP, XPc, M.XP), (JP, JPc, M.JP)):
        ws = wb[sh]
        for x in rows:
            r = R0 + x.j - 1
            chk(f'{sh} {r} 税额', V(ws, cmap['tax'], r), x.tax)
            chk(f'{sh} {r} 不含税', V(ws, cmap['net'], r), x.net)
    # 短期借款 (entry: through the month of 最后日)
    ws = wb[JK]
    Kl = mseq(M.last_entry)
    for i, L in M.L.items():
        r = R0 + i - 1
        flows = [z for z in M.Z if z.li == i and z.kind == K['借款本金']]
        lent = sum(z.gross for z in flows if z.gross > 0)
        rep = -sum(z.gross for z in flows if z.gross < 0)
        paid = -sum(z.gross for z in M.Z if z.li == i and z.kind == K['借款利息'])
        bal = xr(L.bal0 + lent - rep, 2)
        chk(f'短期借款 {L.no} 借入', V(ws, JKc['lent'], r), lent)
        chk(f'短期借款 {L.no} 已还', V(ws, JKc['repaid'], r), rep)
        chk(f'短期借款 {L.no} 余额', V(ws, JKc['bal'], r), bal)
        chk(f'短期借款 {L.no} 已付利息', V(ws, JKc['int_paid'], r), paid)
        if L.mode == 1:
            acc = xr(L.rate / 12 * (L.bal0 * Kl + sum(z.gross * (Kl + 1 - z.mi) for z in flows)), 2)
            chk(f'短期借款 {L.no} 应付利息', V(ws, JKc['int_due'], r), xr(acc - paid, 2))
        if bal <= 0.005 and (L.bal0 > 0 or lent > 0):
            st = '已还清'
        elif L.due < M.last_entry:
            st = '已到期'
        elif (L.due - M.last_entry).days <= SETTINGS['warn']:
            st = '快到期'
        else:
            st = '未到期'
        chk(f'短期借款 {L.no} 状态', V(ws, JKc['status'], r), st)


def listed(rows, flag):
    return [x for x in rows if flag(x)]


def check_view(wb, M, name, chk):
    v = VIEWS[name]
    y, m, y0, m0, m1 = view_period(M, v)
    print(f'== {name}: {y}-{m}')
    yb = y0 - dt.timedelta(days=1)
    L = {i: loan_figs(M, i, y, m) for i in M.L}
    # 月度底稿
    rows_ = [month_figs(M, OPEN, yb, sum(f.acc_pre for f in L.values()))]
    for mm in range(1, 13):
        rows_.append(month_figs(M, max(OPEN, D(y, mm, 1)), eom(y, mm), sum(f.a[mm] for f in L.values())))
    # 利润表
    ws = wb[LR]
    pos = ROWS['lr']
    for label, key, bold, _ in LR_LINES:
        if label is None or key == 'RATE':
            continue
        for mm in range(1, 13):
            want = sum(rows_[mm][k] for k in key.split('+'))
            chk(f'利润表 {label} {mm}月', V(ws, CL(1 + mm), pos[label]), want, tol=0.011)
        chk(f'利润表 {label} 本年', V(ws, 'N', pos[label]), sum(sum(rows_[mm][k] for k in key.split('+')) for mm in range(1, m + 1)), tol=0.02)
    # 项目底稿 figures
    PF = {X.i: proj_at(M, X, m1) for X in M.X}
    PY = {X.i: proj_at(M, X, max(yb, OPEN - dt.timedelta(days=1))) for X in M.X}
    PO = {X.i: proj_open(M, X) for X in M.X}
    # units
    UF = {}
    for i, U in M.U.items():
        f = Obj()
        f.ap_y0 = xr(U.apo + apd(unit_moves(M, i, lambda dd: dd < y0)), 2)
        f.ap_m0 = xr(U.apo + apd(unit_moves(M, i, lambda dd: dd < m0)), 2)
        mo = unit_moves(M, i, lambda dd: m0 <= dd <= m1)
        yr = unit_moves(M, i, lambda dd: y0 <= dd <= m1)
        f.mo, f.yr = mo, yr
        f.ap_m1 = xr(f.ap_m0 + apd(mo), 2)
        f.ret_y0 = xr(U.ret0 + unit_moves(M, i, lambda dd: dd < y0).ret, 2)
        f.ret_m1 = xr(U.ret0 + unit_moves(M, i, lambda dd: dd <= m1).ret, 2)
        f.o_y0 = xr(U.o0 + unit_moves(M, i, lambda dd: dd < y0).o, 2)
        f.o_m1 = xr(U.o0 + unit_moves(M, i, lambda dd: dd <= m1).o, 2)
        f.apx_m1, f.retp_m1 = f.ap_m1 + min(0, f.ret_m1), max(0, f.ret_m1)
        f.apx_y0, f.retp_y0 = f.ap_y0 + min(0, f.ret_y0), max(0, f.ret_y0)
        f.inv_need = sum(c.net_u for c in M.CG if c.si == i and c.inv_u == 1 and c.date <= m1)
        f.inv_got = sum(x.amt_u for x in M.JP if x.ui == i and x.ok and x.date <= m1)
        f.inv_m = sum(x.amt_u for x in M.JP if x.ui == i and x.ok and m0 <= x.date <= m1)
        pays = [z.date for z in M.Z if z.ui == i and z.kind in (K['材料款'], K['工费'], K['质保金']) and z.date <= m1]
        f.last_pay = max(pays) if pays else 0
        f.act_yf = 1 if (abs(f.ap_y0) + abs(f.ap_m1) + abs(f.ret_y0) + abs(f.ret_m1) + abs(f.o_y0) + abs(f.o_m1) > 0.005
                         or yr.pur or yr.lab or yr.ded or yr.pay) else 0
        f.act_fp = 1 if (abs(f.inv_need) > 0.005 or abs(f.inv_got) > 0.005) else 0
        UF[i] = f
    # 资金汇总 accounts
    ws = wb[ZB]
    r0 = ROWS['zb']['row0']
    ACB = {}
    for i in range(1, len(ACCOUNTS) + 1):
        x = r0 + i - 1
        ACB[i] = (acc_bal(M, i, yb), acc_bal(M, i, m1))
        chk(f'资金汇总 {ACCOUNTS[i - 1][0]} 年初', V(ws, 'D', x), ACB[i][0])
        yi, yo, yf = acc_flow(M, i, y0, m1)
        chk(f'资金汇总 {ACCOUNTS[i - 1][0]} 本年收入', V(ws, 'E', x), yi)
        chk(f'资金汇总 {ACCOUNTS[i - 1][0]} 本年支出', V(ws, 'F', x), yo)
        chk(f'资金汇总 {ACCOUNTS[i - 1][0]} 本年手续费', V(ws, 'G', x), yf)
        chk(f'资金汇总 {ACCOUNTS[i - 1][0]} 月初', V(ws, 'H', x), acc_bal(M, i, m0 - dt.timedelta(days=1)))
        mi_, mo_, mf = acc_flow(M, i, m0, m1)
        chk(f'资金汇总 {ACCOUNTS[i - 1][0]} 本月收入', V(ws, 'I', x), mi_)
        chk(f'资金汇总 {ACCOUNTS[i - 1][0]} 本月支出', V(ws, 'J', x), mo_)
        chk(f'资金汇总 {ACCOUNTS[i - 1][0]} 月末', V(ws, 'L', x), ACB[i][1])
        chk(f'资金汇总 {ACCOUNTS[i - 1][0]} 现在', V(ws, 'M', x), acc_bal(M, i, D(2099, 1, 1)))
    # categories
    c0 = ROWS['zb']['c0']
    cat_rows = []
    for j in list(range(1, len(M.cats) + 1)) + [0]:
        zs = [z for z in M.Z if z.ok and z.ci == j]
        yi = sum(z.gross for z in zs if z.gross > 0 and y0 <= z.date <= m1)
        yo = -sum(z.gross for z in zs if z.gross < 0 and y0 <= z.date <= m1)
        if yi or yo:
            cat_rows.append((j, sum(z.gross for z in zs if z.gross > 0 and m0 <= z.date <= m1),
                             -sum(z.gross for z in zs if z.gross < 0 and m0 <= z.date <= m1), yi, yo))
    for k_, (j, a, b, c_, d_) in enumerate(cat_rows):
        x = c0 + 1 + k_
        chk(f'资金汇总 类别 {k_ + 1} 名称', V(ws, 'B', x), M.cat_names[j - 1] if j else '（没选类别或类别不对）')
        for col_, want in zip('DEFG', (a, b, c_, d_)):
            chk(f'资金汇总 类别 {k_ + 1} {col_}', V(ws, col_, x), want)
    chk('资金汇总 类别 行数', V(ws, 'A', c0 + 1 + len(cat_rows)), '')
    # 资产负债表
    ws = wb[ZC]
    zc = ROWS['zc']

    def bs(acb, P_, Uf, dday, ytd, which):
        cash = sum(b for i, b in acb.items() if M.acc_type[i] not in ('私户', '备用金')) + sum(
            b for i, b in acb.items() if M.acc_type[i] == '私户' and b > 0)
        ar = sum(f.ar for f in P_.values() if f.ar > 0)
        adv = -sum(f.ar for f in P_.values() if f.ar < 0)
        apx = [f[f'apx_{which}'] for f in Uf.values()]
        o = [f[f'o_{which}'] for f in Uf.values()]
        tbd = sum(z.tbd for z in M.Z if z.ok and z.date <= dday)
        loan = sum(Lr.bal0 for Lr in M.L.values()) + sum(z.gross for z in M.Z if z.kind == K['借款本金'] and z.date <= dday)
        wage = (SETTINGS['wage0'] + sum(g.net for g in M.GZ if g.ok and g.mu <= dday)
                + sum(t.amt_u for t in M.TC if t.ok and t.inpay == 0 and t.mu <= dday)
                + sum(z.gross for z in M.Z if z.kind == K['发工资'] and z.date <= dday))
        wh = (SETTINGS['wh0'] + sum(g.wh for g in M.GZ if g.ok and g.mu <= dday)
              + sum(z.gross for z in M.Z if z.kind == K['缴社保个税'] and z.date <= dday))
        intr = sum(f[f'due_{which}'] for f in L.values())
        out = Obj()
        out['货币资金'] = cash
        out['应收账款'] = ar
        out['预付账款'] = -sum(a for a in apx if a < 0)
        out['其他应收款'] = sum(a for a in o if a > 0) + sum(b for i, b in acb.items() if M.acc_type[i] == '备用金' and b > 0)
        out['其他应收款（待查）'] = max(0, tbd)
        out['存货（未完工项目成本）'] = sum(f.wip for f in P_.values())
        out['资产合计'] = sum(out[k] for k in list(out))
        out['短期借款'] = loan
        out['应付账款'] = sum(a for a in apx if a > 0)
        out['应付质保金'] = sum(f[f'retp_{which}'] for f in Uf.values())
        out['预收账款'] = adv
        out['应付职工薪酬'] = wage
        out['应交税费（代扣代缴社保、公积金、个税）'] = wh
        out['应付利息'] = intr
        out['其他应付款'] = -sum(a for a in o if a < 0)
        out['其他应付款（私户垫付、备用金）'] = -sum(b for i, b in acb.items() if M.acc_type[i] in ('私户', '备用金') and b < 0)
        out['其他应付款（待查）'] = max(0, -tbd)
        out['负债合计'] = sum(out[k] for k in ('短期借款', '应付账款', '应付质保金', '预收账款', '应付职工薪酬',
                                              '应交税费（代扣代缴社保、公积金、个税）', '应付利息', '其他应付款',
                                              '其他应付款（私户垫付、备用金）', '其他应付款（待查）'))
        out['实收资本'] = SETTINGS['cap0'] + sum(z.gross for z in M.Z if z.kind == K['股东'] and z.date <= dday)
        open_re = (sum(M.acc_open.values()) + sum(a for a, _ in PO.values()) + sum(w for _, w in PO.values())
                   - sum(U.apo for U in M.U.values()) - sum(U.ret0 for U in M.U.values()) + sum(U.o0 for U in M.U.values())
                   - sum(Lr.bal0 for Lr in M.L.values()) - SETTINGS['wage0'] - SETTINGS['wh0'] - SETTINGS['cap0'])
        out['未分配利润'] = open_re + rows_[0].net + ytd
        out['所有者权益合计'] = out['实收资本'] + out['未分配利润']
        out['负债和所有者权益合计'] = out['负债合计'] + out['所有者权益合计']
        out['核对（资产－负债－权益，应为 0）'] = 0
        return out
    BM = bs({i: b[1] for i, b in ACB.items()}, PF, UF, m1, sum(rows_[mm].net for mm in range(1, m + 1)), 'm1')
    BY = bs({i: b[0] for i, b in ACB.items()}, PY, UF, yb, 0, 'y0')
    for k_, want in BM.items():
        chk(f'资产负债表 {k_} 月末', V(ws, 'B', zc[k_]), want, tol=0.02)
    for k_, want in BY.items():
        chk(f'资产负债表 {k_} 年初', V(ws, 'C', zc[k_]), want, tol=0.02)
    # 项目汇总
    ws = wb[XH]
    xh = [X for X in M.X if X.name and (not X.sign or X.sign <= m1) and (not X.sd or X.sd >= y0 or abs(PF[X.i].ar) > 0.005 or
                                                                          any(z.pi == X.i and z.kind == K['客户款'] and y0 <= z.date <= m1 for z in M.Z))]
    cols = ROWS['xh']['cols']
    for k_, X in enumerate(xh):
        x = LIST0 + k_
        f = PF[X.i]
        chk(f'项目汇总 {k_ + 1} 项目', V(ws, cols['项目'], x), X.name)
        chk(f'项目汇总 {X.name} 状态', V(ws, cols['状态（月末）'], x), STATUS[f.st - 1])
        chk(f'项目汇总 {X.name} 应收总额', V(ws, cols['应收总额'], x), f.total)
        chk(f'项目汇总 {X.name} 已收', V(ws, cols['已收'], x), f.rcv)
        chk(f'项目汇总 {X.name} 材料', V(ws, cols['材料'], x), f.mat)
        chk(f'项目汇总 {X.name} 工费', V(ws, cols['工费'], x), f.lab)
        chk(f'项目汇总 {X.name} 其他', V(ws, cols['项目费用、扣款、开账前成本'], x), f.exp + f.ded + X.c0)
        chk(f'项目汇总 {X.name} 提成', V(ws, cols['提成'], x), f.com)
        chk(f'项目汇总 {X.name} 成本合计', V(ws, cols['成本合计'], x), f.cost)
        chk(f'项目汇总 {X.name} 毛利', V(ws, cols['毛利（到月末）'], x), f.total - f.cost)
        pm_mat = f.mat + sum(z.gross for z in M.Z if z.pi == X.i and z.kind == K['材料款'] and z.date <= m1)
        pm_lab = (sum(g.pay_u for g in M.GF if g.pi == X.i and g.ok and g.date <= m1)
                  + sum(z.gross for z in M.Z if z.pi == X.i and z.kind == K['工费'] and z.date <= m1))
        chk(f'项目汇总 {X.name} 主辅材未付', V(ws, cols['主辅材未付（参考）'], x), pm_mat)
        chk(f'项目汇总 {X.name} 施工费未付', V(ws, cols['施工费未付（参考）'], x), pm_lab)
    chk('项目汇总 行数', V(ws, cols['项目'], LIST0 + len(xh)), '')
    # 应收汇总
    ws = wb[YS]
    ys = [X for X in M.X if X.name and PF[X.i].ar > 0.005]
    cols = ROWS['ys']['cols']
    for k_, X in enumerate(ys):
        x = LIST0 + k_
        f = PF[X.i]
        chk(f'应收汇总 {k_ + 1} 项目', V(ws, cols['项目'], x), X.name)
        chk(f'应收汇总 {X.name} 应收余额', V(ws, cols['应收余额'], x), f.ar)
        chk(f'应收汇总 {X.name} 完工天数', V(ws, cols['完工天数'], x), (m1 - X.sd).days)
        chk(f'应收汇总 {X.name} 逾期', V(ws, cols['逾期'], x), '逾期' if (m1 - X.sd).days > SETTINGS['overdue'] else '')
        rcv_m = sum(z.gross for z in M.Z if z.pi == X.i and z.kind == K['客户款'] and m0 <= z.date <= m1)
        chk(f'应收汇总 {X.name} 本月收款', V(ws, cols['本月收款'], x), rcv_m)
    chk('应收汇总 行数', V(ws, cols['项目'], LIST0 + len(ys)), '')
    # 完工结算损益表
    ws = wb[WS]
    wlo = v['ws'][0] or m0
    whi = v['ws'][1] or m1
    wsl = [X for X in M.X if X.name and X.sd and max(OPEN, wlo) <= X.sd <= whi]
    cols = ROWS['ws']['cols']
    tot = Obj(rev=0, cost=0)
    for k_, X in enumerate(wsl):
        x = LIST0 + k_
        f = proj_at(M, X, whi)
        rev = X.base + f.chg
        cost = X.c0 + f.mat + f.lab + f.ded + f.exp + f.com
        tot.rev += rev
        tot.cost += cost
        chk(f'完工结算损益表 {k_ + 1} 项目', V(ws, cols['项目'], x), X.name)
        chk(f'完工结算损益表 {X.name} 结算收入', V(ws, cols['结算收入（实际工程造价）'], x), rev)
        chk(f'完工结算损益表 {X.name} 材料', V(ws, cols['材料'], x), f.mat)
        chk(f'完工结算损益表 {X.name} 工费', V(ws, cols['项目经理工费'], x), f.lab)
        chk(f'完工结算损益表 {X.name} 提成', V(ws, cols['提成'], x), f.com)
        chk(f'完工结算损益表 {X.name} 成本合计', V(ws, cols['成本合计'], x), cost)
        chk(f'完工结算损益表 {X.name} 毛利', V(ws, cols['毛利'], x), rev - cost)
        chk(f'完工结算损益表 {X.name} 完工标准产值', V(ws, cols['完工标准产值'], x), X.std + f.chg)
        if rev:
            chk(f'完工结算损益表 {X.name} 毛利率', V(ws, cols['毛利率'], x), (rev - cost) / rev, tol=0.0001)
    chk('完工结算损益表 行数', V(ws, cols['项目'], LIST0 + len(wsl)), '')
    chk('完工结算损益表 合计收入', V(ws, cols['结算收入（实际工程造价）'], 6), tot.rev)
    chk('完工结算损益表 合计成本', V(ws, cols['成本合计'], 6), tot.cost)
    # 应付汇总
    ws = wb[YF]
    cols = ROWS['yf']['cols']
    yf = [i for i in M.U if UF[i].act_yf]
    for k_, i in enumerate(yf):
        x = LIST0 + k_
        f = UF[i]
        nm_ = M.U[i].name
        chk(f'应付汇总 {k_ + 1} 单位', V(ws, cols['单位'], x), nm_)
        chk(f'应付汇总 {nm_} 月初', V(ws, cols['月初应付'], x), f.ap_m0)
        chk(f'应付汇总 {nm_} 本月采购', V(ws, cols['本月采购（净额）'], x), f.mo.pur)
        chk(f'应付汇总 {nm_} 本月工费', V(ws, cols['本月工费'], x), f.mo.lab)
        chk(f'应付汇总 {nm_} 本月扣款', V(ws, cols['本月扣款'], x), f.mo.ded)
        chk(f'应付汇总 {nm_} 本月付款', V(ws, cols['本月付款'], x), f.mo.pay)
        chk(f'应付汇总 {nm_} 月末', V(ws, cols['月末应付（负数＝预付）'], x), f.ap_m1)
        chk(f'应付汇总 {nm_} 质保金', V(ws, cols['质保金余额'], x), f.ret_m1)
        chk(f'应付汇总 {nm_} 其他往来', V(ws, cols['其他往来（正数＝他欠我们）'], x), f.o_m1)
        chk(f'应付汇总 {nm_} 本年付款', V(ws, cols['本年付款'], x), f.yr.pay)
        chk(f'应付汇总 {nm_} 最近付款', V(ws, cols['最近付款'], x), f.last_pay if f.last_pay else '')
    chk('应付汇总 行数', V(ws, cols['单位'], LIST0 + len(yf)), '')
    # 发票跟踪
    ws = wb[FP]
    left, right = ROWS['fp']['left'], ROWS['fp']['right']
    inv_m1 = {X.i: sum(x.amt_u for x in M.XP if x.pi == X.i and x.ok and x.date <= m1) for X in M.X}
    fpl = [X for X in M.X if X.name and (X.inv == 1 or abs(inv_m1[X.i]) > 0.005) and (not X.sign or X.sign <= m1)
           and not (X.sd and X.sd < y0 and abs(PF[X.i].total - inv_m1[X.i]) <= 0.005 and abs(PF[X.i].rcv - inv_m1[X.i]) <= 0.005)]
    for k_, X in enumerate(fpl):
        x = LIST0 + k_
        chk(f'发票跟踪 销项 {k_ + 1} 项目', V(ws, left['项目'], x), X.name)
        chk(f'发票跟踪 {X.name} 已开票', V(ws, left['已开票'], x), inv_m1[X.i])
        chk(f'发票跟踪 {X.name} 本月开票', V(ws, left['本月开票'], x),
            sum(xx.amt_u for xx in M.XP if xx.pi == X.i and xx.ok and m0 <= xx.date <= m1))
        chk(f'发票跟踪 {X.name} 未开（按收款）', V(ws, left['未开票（按收款）'], x), PF[X.i].rcv - inv_m1[X.i])
        chk(f'发票跟踪 {X.name} 未开（按合同）', V(ws, left['未开票（按合同）'], x), PF[X.i].total - inv_m1[X.i])
    chk('发票跟踪 销项行数', V(ws, left['项目'], LIST0 + len(fpl)), '')
    fpr = [i for i in M.U if UF[i].act_fp]
    for k_, i in enumerate(fpr):
        x = LIST0 + k_
        chk(f'发票跟踪 进项 {k_ + 1} 单位', V(ws, right['材料商／单位'], x), M.U[i].name)
        chk(f'发票跟踪 {M.U[i].name} 要票', V(ws, right['要票的采购（净额）'], x), UF[i].inv_need)
        chk(f'发票跟踪 {M.U[i].name} 已收票', V(ws, right['已收票'], x), UF[i].inv_got)
        chk(f'发票跟踪 {M.U[i].name} 未收票', V(ws, right['未收票'], x), UF[i].inv_need - UF[i].inv_got)
    chk('发票跟踪 进项行数', V(ws, right['材料商／单位'], LIST0 + len(fpr)), '')
    # 借款汇总
    ws = wb[JKH]
    cols = ROWS['jkh']['cols']
    jl = [i for i in M.L if L[i].act]
    for k_, i in enumerate(jl):
        x = LIST0 + k_
        f = L[i]
        chk(f'借款汇总 {k_ + 1} 编号', V(ws, cols['借款编号'], x), M.L[i].no)
        for lab_, key in (('月初余额', 'bal_m0'), ('本月借入', 'lent_m'), ('本月还本', 'rep_m'), ('月末余额', 'bal_m1'),
                          ('本年利息（计提或支付）', 'int_y'), ('本年已付利息', 'paid_y'), ('应付利息（月末）', 'due_m1'), ('状态（月末）', 'status')):
            chk(f'借款汇总 {M.L[i].no} {lab_}', V(ws, cols[lab_], x), f[key])
    chk('借款汇总 行数', V(ws, cols['借款编号'], LIST0 + len(jl)), '')
    # 薪资汇总
    ws = wb[GZH]
    emp_rows = []
    for i, E in M.E.items():
        gs = [g for g in M.GZ if g.ok and g.ei == i and y0 <= g.mu <= m1]
        if gs:
            emp_rows.append((i, [g for g in gs if g.mu == m1], gs))
    for k_, (i, mon, yr) in enumerate(emp_rows):
        x = LIST0 + k_
        chk(f'薪资汇总 {k_ + 1} 姓名', V(ws, 'B', x), M.E[i].name)
        s_ = lambda key, rows: sum(N(g[key]) for g in rows)
        chk(f'薪资汇总 {M.E[i].name} 应发', V(ws, CL(4 + 5), x), s_('gross', mon))
        chk(f'薪资汇总 {M.E[i].name} 提成', V(ws, CL(4 + 2), x), s_('comm', mon))
        chk(f'薪资汇总 {M.E[i].name} 实发', V(ws, CL(4 + 8), x), s_('net', mon))
        chk(f'薪资汇总 {M.E[i].name} 本年应发', V(ws, CL(4 + 10), x), s_('gross', yr))
        chk(f'薪资汇总 {M.E[i].name} 本年人工成本', V(ws, CL(4 + 12), x), s_('gross', yr) + s_('soc_c', yr) + s_('fund_c', yr))
    chk('薪资汇总 行数', V(ws, 'B', LIST0 + len(emp_rows)), '')
    m0r = ROWS['gzh']['m0']
    for mm in range(1, 13):
        x = m0r + mm
        me = eom(y, mm)
        gs = [g for g in M.GZ if g.ok and g.mu == me]
        chk(f'薪资汇总 {mm}月 应发', V(ws, 'D', x), sum(g.gross for g in gs))
        chk(f'薪资汇总 {mm}月 工资费用', V(ws, 'I', x), sum(g.cost for g in gs))
        chk(f'薪资汇总 {mm}月 单独提成', V(ws, 'J', x), sum(t.amt_u for t in M.TC if t.ok and t.inpay == 0 and t.mu == me))
        chk(f'薪资汇总 {mm}月 发工资', V(ws, 'K', x), -sum(z.gross for z in M.Z if z.kind == K['发工资'] and D(y, mm, 1) <= z.date <= me))
        if me >= OPEN:
            wage = (SETTINGS['wage0'] + sum(g.net for g in M.GZ if g.ok and g.mu <= me)
                    + sum(t.amt_u for t in M.TC if t.ok and t.inpay == 0 and t.mu <= me)
                    + sum(z.gross for z in M.Z if z.kind == K['发工资'] and z.date <= me))
            chk(f'薪资汇总 {mm}月 月末应付', V(ws, 'M', x), wage)
    # 费用汇总
    ws = wb[FY]
    r0 = ROWS['fy']['row0']
    fcats = [j for j in range(1, len(M.cats) + 1) if M.cat_kind[j] in (K['费用'], K['收入'], K['项目费用'])]
    for k_, j in enumerate(fcats):
        x = r0 + k_
        sign = 1 if M.cat_kind[j] == K['收入'] else -1
        chk(f'费用汇总 {k_ + 1} 类别', V(ws, 'A', x), M.cat_names[j - 1])
        for mm in range(1, 13):
            want = sign * sum(z.gross for z in M.Z if z.ci == j and z.kind == M.cat_kind[j] and D(y, mm, 1) <= z.date <= eom(y, mm))
            chk(f'费用汇总 {M.cat_names[j - 1]} {mm}月', V(ws, CL(2 + mm), x), want)
    x0 = ROWS['fy']['x0']
    for dd in list(range(1, len(DEPTS) + 1)) + [0]:
        x = x0 + (dd if dd else N_BM_ + 1)
        exp = -sum(z.gross for z in M.Z if z.kind == K['费用'] and z.di == dd and m0 <= z.date <= m1)
        wag = sum(g.cost for g in M.GZ if g.ok and g.di == dd and m0 <= g.mu <= m1)
        lab_ = DEPTS[dd - 1][0] if dd else '（没填部门）'
        chk(f'费用汇总 部门 {lab_} 本月费用', V(ws, 'C', x), exp)
        chk(f'费用汇总 部门 {lab_} 本月工资', V(ws, 'D', x), wag)
        expy = -sum(z.gross for z in M.Z if z.kind == K['费用'] and z.di == dd and y0 <= z.date <= m1)
        wagy = sum(g.cost for g in M.GZ if g.ok and g.di == dd and y0 <= g.mu <= m1)
        chk(f'费用汇总 部门 {lab_} 本年合计', V(ws, 'H', x), expy + wagy)
    # 首页
    ws = wb[HOME]
    hl = ROWS['home']['left']
    for key, x in hl.items():
        if key == 'RATE':
            continue
        chk(f'首页 本月 {key}', V(ws, 'B', x), sum(rows_[m][k] for k in key.split('+')), tol=0.011)
        chk(f'首页 本年 {key}', V(ws, 'C', x), sum(sum(rows_[mm][k] for k in key.split('+')) for mm in range(1, m + 1)), tol=0.02)
    a0 = ROWS['home']['alert0']
    n_tbd = sum(1 for z in M.Z if z.ok and z.kind == 0)
    chk('首页 待查笔数', V(ws, 'B', a0 + 2), n_tbd)
    chk('首页 待查金额', V(ws, 'C', a0 + 2), sum(abs(z.tbd) for z in M.Z))
    od = [X for X in M.X if PF[X.i].ar > 0.005 and X.sd and (m1 - X.sd).days > SETTINGS['overdue']]
    chk('首页 逾期笔数', V(ws, 'B', a0 + 5), len(od))
    chk('首页 逾期金额', V(ws, 'C', a0 + 5), sum(PF[X.i].ar for X in od))
    chk('首页 资产负债表核对', V(ws, 'B', a0 + 10), 0)
    check_js(wb, M, v, chk)
    check_cb(wb, M, v, chk)
    check_dz(wb, M, v, m0, m1, chk)


N_BM_ = BM1 - BM0 + 1


def seg_layout(segs):
    """(segment name, number of rows) -> list of (segment, k) for the statement rows"""
    out = []
    for name, n_ in segs:
        out += [(name, k + 1) for k in range(n_)]
    return out


def check_js(wb, M, v, chk):
    ws = wb[JS]
    sel = M.pidx(v['js'][0]) if v['js'][0] else 0
    if not v['js'][0]:
        sds = [(X.sd, X.i) for X in M.X if X.name and X.sd]
        best = max(s for s, _ in sds)
        sel = min(i for s, i in sds if s == best)
    X = M.X[sel - 1]
    zx = sorted([z for z in M.ZX if z.ok and z.pi == sel], key=lambda z: (ser(z.date), z.j))
    rc = sorted([z for z in M.Z if z.kind == K['客户款'] and z.pi == sel], key=lambda z: (ser(z.date), z.j))
    total = X.base + sum(z.amt for z in zx)
    paid = X.rec0 + sum(z.gross for z in rc)
    segs = [('合同', 1), ('设计费', 1 if X.dfee else 0), ('增减项', min(len(zx), stmt85.NZX)), ('结算总额', 1), ('空1', 1),
            ('开账前已收', 1 if X.rec0 else 0), ('收款', min(len(rc), stmt85.NRC)), ('已收合计', 1), ('尾款', 1), ('空2', 1), ('签章', 1),
            ('日期', 1)]
    lines = seg_layout(segs)
    x0 = stmt85.JS_LINE0
    for n_, (sg, k) in enumerate(lines):
        x = x0 + n_
        if sg == '合同':
            chk(f'完工结算单 {X.name} 合同造价', V(ws, 'E', x), X.price)
        elif sg == '设计费':
            chk(f'完工结算单 设计费', V(ws, 'E', x), X.dfee)
        elif sg == '增减项':
            z = zx[k - 1]
            chk(f'完工结算单 增减项 {k} 日期', V(ws, 'B', x), z.date)
            chk(f'完工结算单 增减项 {k} 内容', V(ws, 'D', x), z.item)
            chk(f'完工结算单 增减项 {k} 金额', V(ws, 'E', x), z.amt)
        elif sg == '结算总额':
            chk('完工结算单 结算总额', V(ws, 'E', x), total)
        elif sg == '开账前已收':
            chk('完工结算单 开账前已收', V(ws, 'E', x), X.rec0)
        elif sg == '收款':
            z = rc[k - 1]
            chk(f'完工结算单 收款 {k} 日期', V(ws, 'B', x), z.date)
            chk(f'完工结算单 收款 {k} 类别', V(ws, 'C', x), M.cat_names[z.ci - 1])
            chk(f'完工结算单 收款 {k} 金额', V(ws, 'E', x), z.gross)
        elif sg == '已收合计':
            chk('完工结算单 已收合计', V(ws, 'E', x), paid)
        elif sg == '尾款':
            chk('完工结算单 尾款', V(ws, 'E', x), xr(total - paid, 2))
        elif sg == '签章':
            chk('完工结算单 签章行', V(ws, 'B', x), '客户签字：')
    chk('完工结算单 签章以后没有了', V(ws, 'B', x0 + len(lines)), '')
    chk('完工结算单 大写', V(ws, 'A', 10), '尾款（大写）：' + ('（多收，应退）' if total - paid < 0 else '') + cn_upper(total - paid))


def check_cb(wb, M, v, chk):
    ws = wb[CB]
    sel = M.pidx(v['cb'][0]) if v['cb'][0] else 0
    if not sel:                                  # = 完工结算单's project
        sel = M.pidx(v['js'][0]) if v['js'][0] else 0
        if not sel:
            sds = [(X.sd, X.i) for X in M.X if X.name and X.sd]
            best = max(s for s, _ in sds)
            sel = min(i for s, i in sds if s == best)
    X = M.X[sel - 1]
    key = lambda d_, j: (ser(d_), j)
    mat = sorted([c for c in M.CG if c.ok and c.pi == sel], key=lambda c: key(c.date, c.j))
    lab = sorted([g for g in M.GF if g.ok and not g.ret and g.pi == sel], key=lambda g: key(g.date, g.j))
    ded = sorted([k_ for k_ in M.KK if k_.pi == sel and k_.cost_u != 0], key=lambda k_: key(k_.date, k_.j))
    exp = sorted([z for z in M.Z if z.kind == K['项目费用'] and z.pi == sel], key=lambda z: key(z.date, z.j))
    com = sorted([t for t in M.TC if t.ok and t.pi == sel], key=lambda t: key(t.mu, t.j))
    tot = Obj(mat=sum(c.net_u for c in mat), lab=sum(g.cost_u for g in lab), ded=sum(k_.cost_u for k_ in ded),
              exp=-sum(z.gross for z in exp), com=sum(t.amt_u for t in com))
    cost = xr(tot.mat + tot.lab + tot.ded + tot.exp + tot.com + X.c0, 2)
    rev = xr(X.base + sum(z.amt for z in M.ZX if z.ok and z.pi == sel), 2)
    segs = [('材料', len(mat)), ('材料小计', 1 if mat else 0), ('工费', len(lab)), ('工费小计', 1 if lab else 0), ('扣款', len(ded)),
            ('扣款小计', 1 if ded else 0), ('项目费用', len(exp)), ('费用小计', 1 if exp else 0), ('提成', len(com)),
            ('提成小计', 1 if com else 0), ('开账前成本', 1 if X.c0 else 0), ('成本合计', 1), ('空', 1), ('收入', 1), ('毛利', 1), ('毛利率', 1)]
    lines = seg_layout(segs)
    x0 = stmt85.CB_LINE0
    src = {'材料': (mat, lambda c: c.net_u), '工费': (lab, lambda g: g.cost_u), '扣款': (ded, lambda k_: k_.cost_u),
           '项目费用': (exp, lambda z: -z.gross), '提成': (com, lambda t: t.amt_u)}
    subs = {'材料小计': tot.mat, '工费小计': tot.lab, '扣款小计': tot.ded, '费用小计': tot.exp, '提成小计': tot.com, '开账前成本': X.c0,
            '成本合计': cost, '收入': rev, '毛利': xr(rev - cost, 2)}
    for n_, (sg, k) in enumerate(lines):
        x = x0 + n_
        if sg in src:
            rows, amt = src[sg]
            chk(f'项目成本明细 {X.name} {sg} {k} 金额', V(ws, 'E', x), amt(rows[k - 1]))
        elif sg in subs:
            chk(f'项目成本明细 {X.name} {sg}', V(ws, 'E', x), subs[sg])
    chk('项目成本明细 毛利率以后没有了', V(ws, 'D', x0 + len(lines)), '')


def check_dz(wb, M, v, m0, m1, chk):
    ws = wb[DZ]
    unit, lo, hi = v['dz']
    lo, hi = lo or m0, hi or m1
    if unit:
        sel = idx_of(M.units, unit)
    else:                                         # first unit on 应付汇总 (this view)
        y0 = D(m1.year, 1, 1)
        sel = 0
        for i, U in M.U.items():
            yr = unit_moves(M, i, lambda dd: y0 <= dd <= m1)
            ap_y0 = U.apo + apd(unit_moves(M, i, lambda dd: dd < y0))
            ap_m1 = U.apo + apd(unit_moves(M, i, lambda dd: dd <= m1))
            r0_ = U.ret0 + unit_moves(M, i, lambda dd: dd < y0).ret
            r1_ = U.ret0 + unit_moves(M, i, lambda dd: dd <= m1).ret
            o0_ = U.o0 + unit_moves(M, i, lambda dd: dd < y0).o
            o1_ = U.o0 + unit_moves(M, i, lambda dd: dd <= m1).o
            if abs(ap_y0) + abs(ap_m1) + abs(r0_) + abs(r1_) + abs(o0_) + abs(o1_) > 0.005 or yr.pur or yr.lab or yr.ded or yr.pay:
                sel = i
                break
    U = M.U[sel]
    pre = unit_moves(M, sel, lambda dd: dd < lo)
    ap0 = xr(U.apo + apd(pre), 2)
    rows = []
    for c in M.CG:
        if c.si == sel and c.ok and lo <= c.date <= hi:
            rows.append((ser(c.date) * 100000 + c.j, 'cg', c))
    for g in M.GF:
        if g.ui == sel and g.ok and lo <= g.date <= hi:
            rows.append((ser(g.date) * 100000 + 5000 + g.j, 'gf', g))
    for k_ in M.KK:
        if k_.ui == sel and k_.ok and lo <= k_.date <= hi:
            rows.append((ser(k_.date) * 100000 + 8000 + k_.j, 'kk', k_))
    for z in M.Z:
        if z.ui == sel and z.kind in (K['材料款'], K['工费'], K['质保金'], K['往来']) and lo <= z.date <= hi:
            rows.append((ser(z.date) * 100000 + 9000 + z.j, 'zj', z))
    rows.sort(key=lambda t: t[0])
    x0 = stmt85.DZ_LINE0
    chk(f'往来对账单 {U.name} 上期结转', V(ws, 'H', x0 - 1), ap0)
    bal = ap0
    for n_, (_, src, r) in enumerate(rows[:stmt85.LMAX]):
        x = x0 + n_
        e = r.net_u if src == 'cg' else r.pay_u if src == 'gf' else 0
        f = r.amt_u if src == 'kk' else 0
        g = -r.gross if src == 'zj' and r.kind in (K['材料款'], K['工费']) else 0
        bal = xr(bal + e - f - g, 2)
        chk(f'往来对账单 {U.name} {n_ + 1} 日期', V(ws, 'B', x), r.date)
        chk(f'往来对账单 {U.name} {n_ + 1} 余额', V(ws, 'H', x), bal)
        if src == 'zj' and r.kind == K['往来']:
            chk(f'往来对账单 {U.name} {n_ + 1} 其他往来', V(ws, 'J', x), -r.gross)
    x = x0 + len(rows)
    chk(f'往来对账单 {U.name} 本期合计行', V(ws, 'B', x), '本期合计')
    chk(f'往来对账单 {U.name} 期末', V(ws, 'H', x), bal)


def cn_upper(x):
    """人民币大写, the way LibreOffice / Excel write TEXT(n,"[DBNum2][$-804]0")"""
    digits = '零壹贰叁肆伍陆柒捌玖'
    c = int(xr(abs(x) * 100, 0))
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10

    def num(n):
        groups = []
        while n:
            groups.append(n % 10000)
            n //= 10000
        out = ''
        for gi in range(len(groups) - 1, -1, -1):
            v = groups[gi]
            if v == 0:
                continue
            ds = str(v) if gi == len(groups) - 1 else str(v).rjust(4, '0')
            pending, seen = False, False
            for p_, ch in enumerate(ds):
                if ch == '0':
                    if seen or gi != len(groups) - 1:
                        pending = True
                    continue
                if pending and (seen or out):
                    out += '零'
                pending = False
                seen = True
                out += digits[int(ch)] + ['', '拾', '佰', '仟'][len(ds) - 1 - p_]
            out += ['', '万', '亿'][gi]
        return out
    if c == 0:
        return '零元整'
    s = (num(yuan) + '元') if yuan > 0 else ''
    if c % 100 == 0:
        return s + '整'
    s += (digits[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    s += (digits[fen] + '分') if fen > 0 else '整'
    return s


def main(recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    res = []
    chk = checker(res)
    M = model()
    for n_ in ('v1', 'v2', 'v3'):
        wb = load_view(recalc, outdir, n_, reuse)
        if n_ == 'v1':
            check_entry(wb, M, chk)
        check_view(wb, M, n_, chk)
    n_ok = sum(res)
    print(f'\n{n_ok}/{len(res)} ok')
    return n_ok == len(res)


if __name__ == '__main__':
    if '--pair' in sys.argv:       # the two linked books with the synthetic data (示范 with --clean, and for linkcheck85.py)
        import build85
        CLEAN = '--clean' in sys.argv
        VIEW.update(VIEWS['v2'] if not CLEAN else dict(b4=2026, d4=3, js=(pname(3),), cb=(None,), dz=('材料A', None, None),
                                                       ws=(D(2026, 1, 1), D(2026, 3, 31))))
        build85.main(sys.argv[2], sys.argv[1], fill=lambda wb: fill_entry(wb, CLEAN), fill_report=fill_report)
        sys.exit(0)
    sys.exit(0 if main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv) else 1)
