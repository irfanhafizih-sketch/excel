"""Synthetic test of A081 (煤炭贸易＋加工：新疆金兆＝母公司、内蒙古鑫坤＝子公司、两个合作项目): 开账 2025-11-01, five months of books —
purchases (含税、不含税, platform and private freight, short weight, 抹零), sales from stock, 直发, internal sales and 直发 to the
subsidiary, 调拨 at cost, 内倒, price adjustments, 加工单 by recipe / by hand / 筛分 with two outputs, month-end counts and losses,
a negative-stock sale, 进货费用 and 加工费用 pools, cash book (all category types, transfers inside one company and between the two,
a 个人代付 account), accruals, payroll with cumulative IIT across a year end, invoices, contracts, fixed assets (bought before and after
开账, disposed, fully depreciated), partner projects — plus a few rows filled in wrong on purpose. Every report figure is compared with an
independent Python model of the same rules.
usage: test81.py <recalc.py> <输出资料夹> [--reuse]        three recalculated views: 2025-12 合计, 2026-03 新疆金兆, 2026-02 内蒙古鑫坤
       test81.py <recalc.py> <输出资料夹> --pair [--clean]  the two linked books with this data (示范 with --clean)"""
import datetime as dt
import math
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout81 import *
from presets81 import CATEGORIES as PRE_CAT, ACCOUNTS as PRE_ACC, PARTIES as PRE_PARTIES, COALS as PRE_COALS, PARTY_PT

D = dt.date
OPEN = D(2025, 11, 1)
MONTHS = [(2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
X = 'X'                                   # marks a row that is filled in wrong on purpose (left out with --clean)
JZ, XK = '新疆金兆', '内蒙古鑫坤'
JZP, XKP = '新疆金兆能源有限公司', '内蒙古鑫坤能源有限公司'
CO_ROWS = [(JZ, JZP, '母公司', JZP, '一般纳税人', 0.07, '否', 20, 60000000, '测试：资产超过小微'),
           (XK, XKP, '子公司', XKP, '一般纳税人', 0.05, '是', 15, 8000000, '测试：六税两费减半')]
CO = [c[0] for c in CO_ROWS]
SETTINGS = {'name': '测试煤业集团', 'open': OPEN, 'maker': '测试', 'stamp_buy': 0.8}
ACC_OPEN = {'金兆-工商银行': 2000000, '金兆-现金': 20000, '鑫坤-银行': 800000, '鑫坤-现金': 5000}
ACC_EXTRA = [('王会计代付', JZ, '个人代付', None, '', '王会计先垫的钱（负数＝公司欠他）')]
EMPS = [('张三', JZ, '管理', 0), ('李四', JZ, '销售', 1000), ('王五', JZ, '管理', 3000), ('赵六', XK, '加工', 0), ('钱七', XK, '加工', 0),
        ('孙八', XK, '管理', 2000), ('周九', None, '加工', 0)]
WAGE = {'张三': (8000, 0, 0, 800, 400, 1600), '李四': (6000, 2000, 0, 600, 300, 1200), '王五': (15000, 0, 1000, 1500, 750, 3000),
        '赵六': (7000, 0, 0, 700, 350, 1400), '钱七': (6500, 0, 0, 650, 325, 1300), '孙八': (12000, 0, 0, 1200, 600, 2400),
        '周九': (5000, 0, 0, 500, 250, 1000)}        # 基本, 绩效, 补贴, 社保, 公积金, 公司社保
REF_PRICE = {'兰炭': 500}
RECIPES = [('1#5（原煤×沫煤）', '低卡原煤', 1, '沫煤3500大卡', 5, None, None, 0.02, 30, ''),
           ('1#6（原煤×沫煤）', '高卡原煤', 1, '沫煤3500大卡', 6, None, None, None, 30, '')]
TC, HYC, QF, ZH, DB = '新疆天池能源有限责任公司', '新疆华远诚能源科技有限公司', '安徽前方煤炭销售有限公司', '内蒙古尊恒实业有限公司', '内蒙古德本能源有限责任公司'
SLG = '十里沟（不含税）'
TJG, LJC, TKY, HD, LXS, KD = ('民勤县唐家沟洗煤有限公司', '山西龙锦成商贸有限公司', '鄂尔多斯市腾凯渊商贸有限公司', '乌海市瀚德能源有限责任公司',
                              '宁夏龙鑫盛供应链有限公司', '乌海市坤鼎供应链管理有限公司')
GEB, SJ = '山西贵恩博信息科技有限公司', '个人司机'
HF = '邯郸市肥乡区宏峰矿山机械制造有限公司'
P1, P2 = '张总合作-2025', '李总配煤项目'
PARTY_EXTRA = [('张总', '合作人', '', ''), ('李总', '合作人', '', ''),
               ('乌海市检测中心', '其他', '', '化验'), ('煤棚房东', '其他', '', ''), ('铲车老板', '其他', '', ''), ('工商银行', '其他', '', '借款')]
CREDIT = {TJG: 200000}
CAT_EXTRA = [('杂项', '费用', None, None, '测试：没选利润表归属（算管理费用）')]
QK_ROWS = [(JZ, '沫煤4000大卡', 800, 240000), (JZ, '低卡原煤', 400, 88000), (JZ, '高卡原煤', 200, 70000), (XK, '沫煤3500大卡', 300, 81000),
           (XK, '低卡原煤', 100, 21000), (None, '三八块', 50, 22500)]
QW_ROWS = [(JZ, TJG, 150000, None, None, None), (JZ, TC, None, 80000, None, None),
           (JZ, '内蒙古百宏盛达煤炭运销有限公司', 1500000, None, None, None), (JZ, GEB, None, 30000, None, None),
           (JZ, XKP, 200000, None, None, None), (XK, JZP, None, 200000, None, None), (XK, HD, 60000, None, None, None),
           (JZ, '甘肃梓钦律师事务所', None, None, 10000, None), (XK, '铲车老板', None, None, None, 3000)]
QO_VALS = {'应付职工薪酬': (50000, 20000), '应交税费': (30000, 5000), '其他应付-社保公积金': (8000, 0), '短期借款': (500000, 0),
           '实收资本': (3000000, 1000000)}
GD_ROWS = [('G01', JZ, '粉碎机', '加工设备', '加工', D(2024, 6, 15), 120000, None, 0.05, 60, 30400, None, None, None, '开账前买的'),
           ('G02', JZ, '办公电脑', '办公设备', '管理', D(2025, 12, 10), 9000, 1170, None, 36, None, None, None, None, '付现金，没有供应商'),
           ('G03', XK, '破碎机', '加工设备', '加工', D(2025, 11, 20), 300000, 39000, 0.05, 120, None, HF, None, None, '欠宏峰一部分'),
           ('G04', XK, '装载机', '装载机械', '加工', D(2023, 3, 1), 180000, None, 0.05, 48, 110437.5, None, D(2026, 2, 15), 60000, '卖掉'),
           ('G05', JZ, '业务车', '运输设备', '销售', D(2025, 8, 1), 100000, None, None, 36, 5555.56, None, None, None, ''),
           ('G06', JZ, '旧电脑', '办公设备', None, D(2023, 1, 1), 6000, None, None, 24, 6000, None, None, None, '早就提完了')]
HZ_ROWS = [(P1, '张总', JZ, 0.5, 0.4, '母公司段', D(2025, 11, 1), None, '进行中', '利润四六分', ''),
           (P2, '李总', JZ, 0.3, 0.3, '全链条', D(2025, 12, 1), None, '进行中', '母公司买、子公司加工后卖', '')]
HT_ROWS = [('XS-2025-01', JZ, '销售', TJG, '沫煤4000大卡', D(2025, 10, 20), D(2025, 11, 1), D(2026, 2, 28), 1000, 380, None, '含税',
            '4000大卡±100', '到厂结算，月结', 'D:/合同/XS-2025-01.pdf', ''),
           ('CG-2025-01', JZ, '采购', TC, '沫煤4000大卡', D(2025, 10, 25), D(2025, 11, 1), D(2026, 6, 30), 3000, 260, None, '含税', '', '',
            None, ''),
           ('YS-2025-01', JZ, '运输', GEB, None, D(2025, 10, 28), D(2025, 11, 1), D(2026, 12, 31), None, None, 500000, '含税', '', '', None, '')]


def xr(x, n=2):
    """Excel ROUND (half away from zero)"""
    q = Decimal(1).scaleb(-n)
    return float(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP)) if x >= 0 else -xr(-x, n)


def serial(d):
    return (d - D(1899, 12, 30)).days if isinstance(d, D) else 0


def ymi(d):
    return d.year * 100 + d.month if isinstance(d, D) else 0


def mseq(d):
    return d.year * 12 + d.month - 1


def put(ws, row, cols, values):
    for c, v in zip(cols, values):
        if v is not None:
            ws.cell(row, ci(c), v)


def num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return float(v) if num(v) else 0.0


# ============================================================================= the synthetic books
def R(date, typ, co, coal, **kw):
    d = dict.fromkeys(RB_INPUT)
    d.update(date=date, type=typ, co=co, coal=coal)
    d.update(kw)
    return d


class Gen:
    def __init__(self):
        self.rb, self.jg, self.pd, self.zj, self.fy, self.gz, self.jx, self.xx = [], [], [], [], [], [], [], []
        self._rb()
        self._jg()
        self._zj()
        self._fy()
        self._gz()
        self._fp()
        self._pd()

    def _rb(self):
        rb = self.rb
        for mi, (y, m) in enumerate(MONTHS):
            ym = y * 100 + m
            d = lambda day: D(y, m, day)
            for j in range(3):
                n1 = xr(32.5 + 0.1 * j + 0.01 * mi, 3)
                n2 = xr(n1 - (0.1, 0.25, 0.35)[j], 3)
                r = R(d(3), '采购', JZ, '沫煤4000大卡', sup=TC, ht='CG-2025-01', bd=f'BD{ym}{j}', truck=f'新A1234{j}', bp=260 + 2 * mi,
                      car=GEB, fp=80, no=f'JZ{ym}C{j}')
                if j == 0:
                    r.update(g1=xr(n1 + 15.37, 3), t1=15.37, g2=xr(n2 + 15.37, 3), t2=15.37)
                else:
                    r.update(n1=n1, n2=n2)
                if j == 1:
                    r.update(fbonus=50, finfo=20, fload=10, fother=-30, fround='元' if mi >= 3 else None)
                if j == 2:
                    r.update(fround='是')
                rb.append(r)
            rb.append(R(d(3), '采购', None, '低卡原煤', sup=SLG, bp=180, btax='不含税', n1=30, n2=30, car=SJ, fp=60, fq=30, no=f'JZ{ym}C3',
                        truck='蒙B5555'))
            for j in range(2):
                rb.append(R(d(3), '采购', JZ, '高卡原煤', sup=ZH, bp=330, n1=33, n2=32.8, no=f'JZ{ym}C{4 + j}'))
            rb.append(R(d(8), '采购', JZ, '沫煤4000大卡', sup=TC, bp=265, n1=33, n2=32.9, no=f'JZ{ym}C6', ht='CG-2025-01'))
            for j in range(5):
                n1 = xr(33 + 0.2 * j, 3)
                r = R(d(8), '销售', JZ, '沫煤4000大卡', cus=TJG, ht='XS-2025-01', n1=n1, n2=xr(n1 - 0.15, 3), sp=600 + 3 * mi, car=GEB,
                      fp=70, no=f'JZ{ym}S{j}', bd=f'XS{ym}{j}', truck=f'新B888{j}', att=f'D:/磅单/XS{ym}{j}.jpg' if j == 0 else None)
                if j == 2:
                    r['sq'] = 32.5
                rb.append(r)
            for j in range(2):
                rb.append(R(d(8), '销售', JZ, '低卡原煤', cus=XKP, n1=31, n2=30.8, sp=320, car=SJ, fp=40, no=f'JZ{ym}N{j}',
                            proj=P2 if mi >= 1 else None))
            for j in range(3):
                rb.append(R(d(12), '直发', JZ, '沫煤5000卡', sup=HYC, cus=LJC, n1=34, n2=33.8, bp=300, sp=700, car=GEB, fp=150,
                            proj=P1, no=f'JZ{ym}Z{j}'))
            for j in range(8):
                rb.append(R(d(12), '直发', JZ, '沫煤3500大卡', sup=QF, cus=XKP, n1=35, n2=34.9, bp=250, sp=330, car=SJ, fp=50,
                            no=f'JZ{ym}Z{3 + j}', proj=P2 if mi >= 1 and j < 4 else None))
            if mi in (1, 3):
                rb.append(R(d(15), '调拨', JZ, '高卡原煤', cus=XK, n1=30, n2=29.9, car=SJ, fp=45, no=f'JZ{ym}D1'))
            rb.append(R(d(18), '内倒', JZ, '沫煤4000大卡', n1=30, fp=15, car=SJ, no=f'JZ{ym}T1'))
            if mi == 2:
                rb.append(R(d(20), '采购调价', JZ, None, sup=TC, adj=-1200, no=f'JZ{ym}J1', note='化验热值低，扣款'))
            if mi == 1:
                rb.append(R(d(20), '销售调价', JZ, None, cus=TJG, adj=800, no=f'JZ{ym}J2'))
                rb.append(R(d(21), '销售调价', JZ, None, cus=XKP, adj=500, no=f'JZ{ym}J3'))
            for j in range(2):
                rb.append(R(d(25), '销售', JZ, '高卡原煤', cus=TKY, n1=32, n2=31.9, sp=700, stax='不含税' if j == 1 else None,
                            no=f'JZ{ym}S{5 + j}'))
            # 内蒙古鑫坤
            for j in range(8):
                n1 = xr(33 + 0.25 * j, 3)
                rb.append(R(d(25), '销售', XK, '1#5（原煤×沫煤）', cus=HD, n1=n1, n2=xr(n1 - 0.1, 3), sp=620, car=SJ, fp=35,
                            proj=P2 if mi >= 1 else None, no=f'XK{ym}S{j}'))
            if mi in (1, 3):
                rb.append(R(d(26), '销售', XK, '1#6（原煤×沫煤）', cus=LXS, n1=34, n2=33.9, sp=560, no=f'XK{ym}S8'))
            if mi == 1:
                rb.append(R(d(27), '销售', XK, '兰炭', cus=LXS, n1=20, n2=20, sp=600, no=f'XK{ym}S9', note='先卖后进（负库存）'))
            if mi == 2:
                rb.append(R(d(5), '采购', XK, '兰炭', sup=DB, bp=520, n1=35, n2=35, no=f'XK{ym}C1'))
                rb.append(R(d(6), '销售', XK, '兰炭', cus=LXS, n1=10, n2=10, sp=620, no=f'XK{ym}S10'))
                rb.append(R(d(28), '销售', XK, '沫煤', cus=KD, n1=20, n2=20, sp=300, no=f'XK{ym}S11'))
                rb.append(R(d(28), '销售', XK, '三八块', cus=KD, n1=15, n2=15, sp=500, no=f'XK{ym}S12'))
        # filled in wrong on purpose
        rb.append(R(D(2026, 2, 9), '销售', JZ, '无此煤', cus=TJG, n1=30, n2=30, sp=380, no='JZ202602X1', _x=X))
        rb.append(R(D(2026, 2, 9), '采购', JZ, '低卡原煤', sup=SLG, n1=30, n2=30, no='JZ202602C3', btax='不含税', _x=X))
        rb.sort(key=lambda r: r['date'])

    def _jg(self):
        for mi, (y, m) in enumerate(MONTHS):
            ym = y * 100 + m
            self.jg.append(dict(date=D(y, m, 10), no=f'JG{ym}1', co=XK, kind='配煤', o1='1#5（原煤×沫煤）', q1=300, proj=P2 if mi >= 1 else None))
            if mi in (1, 3):
                self.jg.append(dict(date=D(y, m, 20), no=f'JG{ym}2', co=XK, kind='配煤', o1='1#6（原煤×沫煤）', q1=70, i1='高卡原煤', iq1=10.5,
                                    i2='沫煤3500大卡', iq2=60.2))
            if mi == 2:
                self.jg.append(dict(date=D(y, m, 22), no=f'JG{ym}3', co=XK, kind='筛分', o1='三八块', q1=18, o2='沫煤', q2=27, w2=0.5,
                                    i1='低卡原煤', iq1=46))
        self.jg.append(dict(date=D(2026, 2, 11), no='JG202602X', co=XK, kind='配煤', o1='优混沫煤', q1=50, _x=X))

    def z(self, date, acct, cat, inc=None, out=None, party=None, peer=None, ref=None, proj=None, memo=None, att=None, _x=None):
        self.zj.append(dict(date=date, acct=acct, cat=cat, party=party, memo=memo, inc=inc, out=out, peer=peer, ref=ref, proj=proj, att=att,
                            note=None, _x=_x))

    def _zj(self):
        z = self.z
        B, C, XB, XC = '金兆-工商银行', '金兆-现金', '鑫坤-银行', '鑫坤-现金'
        for mi, (y, m) in enumerate(MONTHS):
            d = lambda day: D(y, m, day)
            z(d(5), B, '收客户货款', inc=80000, party=TJG, ref='XS-2025-01', memo='唐家沟回款', att=f'D:/凭证/{y}{m:02d}/01.pdf')
            z(d(6), B, '付供应商煤款', out=30000, party=TC, ref='CG-2025-01')
            z(d(6), B, '付供应商煤款', out=5000, party=SLG)
            z(d(6), B, '付供应商煤款', out=20000, party=ZH)
            z(d(7), B, '付运费', out=40000, party=GEB, ref='YS-2025-01')
            z(d(7), B, '付运费', out=15000, party=SJ)
            z(d(7), C, '付运费', out=5000, party=SJ)
            z(d(9), C, '装车卸车费', out=3000, memo='铲车司机装卸车')
            z(d(10), B, '办公室租金', out=8000)
            z(d(11), '王会计代付', '招待费', out=1500, memo='王会计垫付')
            z(d(12), B, '收客户货款', inc=60000, party=LJC)
            z(d(12), B, '收客户货款', inc=60000, party=TKY)
            z(d(13), B, '付供应商煤款', out=30000, party=HYC)
            z(d(13), B, '付供应商煤款', out=60000, party=QF)
            z(d(14), B, '内部转账', out=10000, peer=C, memo='提现')
            z(d(15), B, '收客户货款', inc=100000, party=XKP, memo='鑫坤付煤款')
            z(d(16), B, '手续费', out=50)
            z(d(16), B, '利息收入', inc=120)
            z(d(17), B, '装车收入', inc=2000)
            z(d(20), B, '发工资', out=30000)
            z(d(20), B, '缴社保公积金', out=6000)
            if mi >= 1:
                z(d(15), B, '缴增值税', out=10000)
                z(d(15), B, '缴附加税', out=1200)
                z(d(15), B, '缴印花税', out=300)
                z(d(15), B, '缴个税', out=500)
            if mi == 2:
                z(d(15), B, '缴企业所得税', out=5000)
            # 内蒙古鑫坤
            z(d(5), XB, '收客户货款', inc=150000, party=HD)
            z(d(6), XB, '收客户货款', inc=40000, party=LXS)
            z(d(9), XC, '过磅费', out=500)
            z(d(11), XB, '加工电费', out=4000)
            z(d(15), XB, '付供应商煤款', out=100000, party=JZP, memo='付金兆煤款')
            z(d(20), XB, '发工资', out=15000)
            z(d(21), XB, '内部转账', out=3000, peer=XC)
        z(D(2025, 11, 15), B, '内部转账', out=100000, peer='鑫坤-银行', memo='借给鑫坤周转')
        z(D(2025, 11, 21), B, '往来款', inc=10000, party='甘肃梓钦律师事务所', memo='退押金')
        z(D(2025, 11, 25), B, '合作人投入', inc=100000, party='张总', proj=P1)
        z(D(2025, 11, 28), B, '杂项', out=300)
        z(D(2025, 12, 5), B, '借款', inc=200000, party='工商银行')
        z(D(2025, 12, 10), B, '设备购置', out=10170, memo='办公电脑（含税）')
        z(D(2025, 12, 15), B, '合作人投入', inc=80000, party='李总', proj=P2)
        z(D(2025, 12, 18), B, '内部转账', out=1000, peer='王会计代付', memo='还王会计一部分')
        z(D(2026, 1, 10), B, '股东投入', inc=500000)
        z(D(2026, 1, 18), B, '业务费', out=1000, proj=P1)
        z(D(2026, 2, 5), B, '还借款', out=100000, party='工商银行')
        z(D(2026, 2, 5), B, '借款利息', out=3000)
        z(D(2026, 2, 10), B, '罚款滞纳金', out=200)
        z(D(2026, 3, 10), B, '合作人退回', out=30000, party='张总', proj=P1)
        z(D(2026, 3, 12), B, '其他收入', inc=500)
        z(D(2026, 3, 25), B, '分红', out=100000)
        z(D(2026, 3, 26), B, '押金保证金', out=5000, party='煤棚房东', memo='煤棚押金')
        z(D(2025, 11, 25), XB, '设备购置', out=200000, party=HF, memo='破碎机首付')
        z(D(2026, 1, 6), XB, '付供应商煤款', out=18000, party=DB)
        z(D(2026, 1, 20), XB, '缴增值税', out=3000)
        z(D(2026, 2, 20), XB, '设备处置', inc=60000, memo='卖装载机')
        z(D(2025, 12, 30), B, None, out=1234, memo='不知道是什么', _x=X)
        z(D(2026, 2, 14), B, '收客户货款', inc=5000, party='不存在公司', _x=X)
        self.zj.sort(key=lambda r: r['date'])

    def _fy(self):
        f = lambda date, co, cat, party, amt, tax=None, proj=None, _x=None: self.fy.append(
            dict(date=date, co=co, cat=cat, party=party, memo=None, amt=amt, tax=tax, ref=None, proj=proj, note=None, _x=_x))
        for mi, (y, m) in enumerate(MONTHS):
            f(D(y, m, 28), JZ, '化验费', '乌海市检测中心', 800, 48)
            f(D(y, m, 28), XK, '铲车费用', '铲车老板', 3000)
        f(D(2025, 12, 31), JZ, '煤棚租金', '煤棚房东', 5000, 450)
        f(D(2026, 2, 28), JZ, '铲车收入', KD, 2000, 260)
        f(D(2026, 3, 31), JZ, '业务费', '煤棚房东', 1200, None, P1)
        f(D(2026, 1, 31), None, '加工耗材', '铲车老板', 700, 91)
        f(D(2026, 2, 15), JZ, '缴增值税', '乌海市检测中心', 999, _x=X)
        self.fy.sort(key=lambda r: r['date'])

    def _gz(self):
        for mi, (y, m) in enumerate(MONTHS):
            for name, co, post, sad in EMPS:
                base, perf, allow, si, hf, co_si = WAGE[name]
                if name == '李四':
                    perf = 2000 + 500 * mi
                ym = D(y, m, 1) if name == '孙八' else y * 100 + m
                self.gz.append(dict(ym=ym, name=name, base=base, perf=perf or None, allow=allow or None, other=None, si=si, hf=hf, sad=None,
                                    ded=None, free=None, co_si=co_si, note=None))

    def _fp(self):
        for mi, (y, m) in enumerate(MONTHS):
            ym = y * 100 + m
            self.jx.append(dict(no=f'JX{ym}01', date=D(y, m, 25), seller=TC, buyer=JZP, goods='煤炭', unit='吨', amt=100000, rate=0.13, tax=13000,
                                total=113000, kind='数电票（增值税专用发票）', ym_in=202602 if mi == 2 else None, ht='CG-2025-01'))
            self.jx.append(dict(no=f'JX{ym}02', date=D(y, m, 26), seller=GEB, buyer=JZP, goods='运输服务', amt=30000, rate=0.09, tax=2700,
                                total=32700, ht='YS-2025-01'))
            self.jx.append(dict(no=f'JX{ym}03', date=D(y, m, 27), seller=JZP, buyer=XKP, goods='煤炭', amt=50000, rate=0.13, tax=6500,
                                total=56500))
            self.xx.append(dict(no=f'XX{ym}01', date=D(y, m, 25), seller=JZP, buyer=TJG, goods='煤炭', amt=90000, rate=0.13, tax=11700,
                                total=101700, ht='XS-2025-01', att=f'D:/发票/XX{ym}01.pdf'))
            self.xx.append(dict(no=f'XX{ym}02', date=D(y, m, 27), seller=JZP, buyer=XKP, goods='煤炭', amt=50000, rate=0.13, tax=6500, total=56500))
            self.xx.append(dict(no=f'XX{ym}03', date=D(y, m, 26), seller=XKP, buyer=HD, goods='煤炭', amt=80000, rate=0.13, tax=10400, total=90400))
        self.xx.append(dict(no='XX20260109', date='2026-01-28 10:15:00', seller=JZ, buyer=LJC, goods='煤炭', amt=400000, rate=0.13, tax=52000,
                            total=452000))
        self.jx.append(dict(no='JX202603X', date=D(2026, 3, 5), seller=QF, buyer=JZP, goods='煤炭', amt='1,000.00', rate=0.13, tax=130,
                            total=1130, _x=X))

    def _pd(self):
        """month-end counts: the counted tons are the book tons (worked out with the model's quantity rules) ± a difference"""
        plan = []
        for mi, (y, m) in enumerate(MONTHS):
            last = D(y, m + 1, 1) - dt.timedelta(days=1) if m < 12 else D(y, 12, 31)
            plan.append((last, JZ, '沫煤4000大卡', '盘点', -2.345))
            plan.append((last, XK, '沫煤3500大卡', '盘点', 0.5))
            plan.append((last, XK, '1#5（原煤×沫煤）', '盘点', -1.2))
            if mi == 3:
                plan.append((last, JZ, '高卡原煤', '盘点', 0.0))
        plan.append((D(2025, 12, 28), JZ, '沫煤4000大卡', '损耗', 1.5))
        plan.append((D(2026, 2, 27), XK, '低卡原煤', '损耗', 0.8))
        plan.sort(key=lambda p: (p[0], 0 if p[3] == '盘点' else 1))
        for date, co, coal, kind, x in plan:
            if kind == '损耗':
                self.pd.append(dict(date=date, co=co, coal=coal, kind=kind, qty=x, way='风耗', note=None))
            else:
                book = book_qty(self, co, coal, date)
                self.pd.append(dict(date=date, co=co, coal=coal, kind=kind, qty=xr(book + x, 3), way='过磅', note=None))
        self.pd.append(dict(date=D(2026, 3, 31), co=XK, coal='不存在的煤', kind='盘点', qty=10, way=None, note=None, _x=X))


G = None


def gen():
    global G
    if G is None:
        G = Gen()
    return G


def keep(rows, clean):
    return [r for r in rows if not (clean and r.get('_x'))]


# ============================================================================= independent model: master data
COALS = [c[0] for c in PRE_COALS]
COAL_KIND = {c[0]: c[1] for c in PRE_COALS}
COAL_KCAL = {c[0]: c[2] for c in PRE_COALS}
RENAME = {'新疆金兆': JZP}                  # the preset 母公司 往来单位 gets its full name (as the guide tells her to do)
PARTIES = [(RENAME.get(p[0], p[0]), p[1]) for p in PRE_PARTIES] + [(p[0], p[1]) for p in PARTY_EXTRA]
PARTY_NAMES = [p[0] for p in PARTIES]
PARTY_KIND = dict(PARTIES)
CATS = [(c[0], c[1], c[2], c[3]) for c in PRE_CAT + CAT_EXTRA]
CAT_NAMES = [c[0] for c in CATS]
ACCS = [(a[0], a[1], a[2]) for a in PRE_ACC] + [(a[0], a[1], a[2]) for a in ACC_EXTRA]
ACC_NAMES = [a[0] for a in ACCS]
ACC_CO = {a[0]: (a[1] or CO[0]) for a in ACCS}
ACC_TYPE = {a[0]: a[2] for a in ACCS}
EMP_NAMES = [e[0] for e in EMPS]
EMP = {e[0]: dict(co=e[1] or CO[0], post=e[2], sad=e[3]) for e in EMPS}
PROJ = [h[0] for h in HZ_ROWS]
OPEN_MI = mseq(OPEN)
FAR = 99999
VAT = 0.13
LOSS = 0.2


def pos(lst, x):
    """MATCH(x, list, 0) (1-based) or 0"""
    if x is None or x == '':
        return 0
    try:
        return lst.index(x) + 1
    except ValueError:
        return 0


def co_i(name):
    return pos(CO, name)


def cat_type(name):
    c = next((c for c in CATS if c[0] == name), None)
    return c[1] if c and c[1] in LB_TYPES else ''


def cat_grp(name):
    c = next((c for c in CATS if c[0] == name), None)
    if not c:
        return ''
    if c[1] == '费用':
        return c[2] if c[2] in EXP_GROUPS else '管理费用'
    if c[1] == '收入':
        return c[2] if c[2] in INC_GROUPS else '营业外收入'
    return ''


def cat_tax(name):
    c = next((c for c in CATS if c[0] == name), None)
    return (c[3] or '') if c else ''


def party_pt(name):
    """(税点, 票率) used for a 承运商"""
    if PARTY_KIND.get(name) != '承运商':
        return 0.0, 0.0
    pt, fv = PARTY_PT.get(name, (None, None))
    return (pt if num(pt) else 0.061), (fv if num(fv) else 0.09)


# ============================================================================= row formulas of the entry book
def rb_calc(i, s):
    """日报明细 row i (1-based) → every automatic column"""
    r = dict(s)
    r['i'] = i
    t = s['type'] or ''
    is_b, is_s = t in ('采购', '直发'), t in ('销售', '直发')
    r['ok'] = 1 if isinstance(s['date'], D) and t in RB_TYPES else 0
    r['co_u'] = '' if not t else (s['co'] or CO[0])
    r['co_i'] = co_i(r['co_u']) if t else 0
    r['ym'] = ymi(s['date'])
    r['coal_i'] = pos(COALS, s['coal'])
    r['sup_i'], r['cus_i'], r['car_i'] = pos(PARTY_NAMES, s['sup']), pos(PARTY_NAMES, s['cus']), pos(PARTY_NAMES, s['car'])
    r['proj_i'] = pos(PROJ, s['proj'])
    g = lambda a, b: xr(s[a] - s[b], 3) if num(s[a]) and num(s[b]) else 0.0
    n1 = float(s['n1']) if num(s['n1']) else g('g1', 't1')
    n2 = float(s['n2']) if num(s['n2']) else g('g2', 't2')
    r['n1_u'], r['n2_u'] = n1, n2
    if t == '调拨':
        r['to_i'] = co_i(s['cus'])
    elif is_s or t == '销售调价':
        r['to_i'] = pos([c[3] for c in CO_ROWS], s['cus'])
    else:
        r['to_i'] = 0
    r['to_co'] = CO[r['to_i'] - 1] if r['to_i'] else ''
    r['bq_u'] = (float(s['bq']) if num(s['bq']) else n1) if is_b else 0.0
    r['b_gross'] = xr(r['bq_u'] * N(s['bp'])) if is_b else (N(s['adj']) if t == '采购调价' else 0.0)
    r['b_net'] = r['b_gross'] if s['btax'] == '不含税' else xr(r['b_gross'] / (1 + VAT))
    r['b_tax'] = r['b_gross'] - r['b_net']
    r['sq_u'] = (float(s['sq']) if num(s['sq']) else (n2 if n2 > 0 else n1)) if is_s else 0.0
    r['s_gross'] = xr(r['sq_u'] * N(s['sp'])) if is_s else (N(s['adj']) if t == '销售调价' else 0.0)
    r['s_net'] = r['s_gross'] if s['stax'] == '不含税' else xr(r['s_gross'] / (1 + VAT))
    r['s_tax'] = r['s_gross'] - r['s_net']
    fp = N(s['fp'])
    if fp == 0:
        r['fq_u'] = 0.0
    else:
        r['fq_u'] = float(s['fq']) if num(s['fq']) else (min(n1, n2) if n1 > 0 and n2 > 0 else max(n1, n2))
    r['short'] = xr(n1 - n2, 3) if n1 > 0 and n2 > 0 else 0.0
    if num(s['fdin']):
        r['fded'] = float(s['fdin'])
    else:
        r['fded'] = xr((r['short'] - LOSS) * (N(s['bp']) if N(s['bp']) > 0 else N(s['sp']))) if fp > 0 and r['short'] > LOSS else 0.0
    base = xr(fp * r['fq_u']) + N(s['fbonus']) - N(s['finfo']) - N(s['fload']) + N(s['fother']) - r['fded']
    if fp == 0:
        r['f_drv'] = 0.0
    elif s['fround'] == '是':
        r['f_drv'] = float(math.trunc(xr(base) / 10) * 10)
    elif s['fround'] == '元':
        r['f_drv'] = float(math.trunc(xr(base)))
    else:
        r['f_drv'] = xr(base)
    pt, fv = party_pt(s['car']) if r['car_i'] else (0.0, 0.0)
    r['f_gross'] = 0.0 if r['f_drv'] == 0 else xr(r['f_drv'] / (1 - pt))
    r['f_vat'] = 0.0 if r['f_gross'] == 0 else xr(r['f_gross'] / (1 + fv) * fv)
    r['f_cost'] = r['f_gross'] - r['f_vat']
    r['in_q'] = (n2 if n2 > 0 else r['bq_u']) if t == '采购' else 0.0
    r['out_q'] = (n1 if n1 > 0 else r['sq_u']) if t == '销售' else ((n1 if n1 > 0 else n2) if t == '调拨' else 0.0)
    if r['to_i'] == 0:
        r['in2_q'] = 0.0
    elif t == '调拨':
        r['in2_q'] = n2 if n2 > 0 else n1
    elif is_s:
        r['in2_q'] = n2 if n2 > 0 else r['sq_u']
    else:
        r['in2_q'] = 0.0
    return r


def jg_calc(j, s):
    r = dict(s)
    for k in JG_KEYS:
        r.setdefault(k, None)
    r['j'] = j
    r['co_u'] = '' if not s.get('o1') else (s.get('co') or CO[0])
    r['co_i'] = co_i(r['co_u']) if s.get('o1') else 0
    r['ym'] = ymi(s.get('date'))
    r['o1_i'], r['o2_i'] = pos(COALS, s.get('o1')), pos(COALS, s.get('o2'))
    recipes = [x[0] for x in RECIPES]
    pf = pos(recipes, s.get('o1'))
    manual = any(N(s.get(f'iq{k}')) > 0 for k in (1, 2, 3))
    r['out_q'] = N(s.get('q1')) + N(s.get('q2'))
    r['src'] = '' if not s.get('o1') else ('手填' if manual else ('按配方' if pf else '没有'))
    for k in (1, 2, 3):
        if manual:
            r[f'i{k}_u'] = s.get(f'i{k}') or ''
            r[f'iq{k}_u'] = N(s.get(f'iq{k}'))
        elif pf:
            rec = RECIPES[pf - 1]
            parts = [N(rec[2]), N(rec[4]), N(rec[6])]
            tot = sum(parts)
            r[f'i{k}_u'] = rec[2 * k - 1] or ''
            r[f'iq{k}_u'] = xr(r['out_q'] * parts[k - 1] / tot / (1 - N(rec[7])), 3) if tot > 0 else 0.0
        else:
            r[f'i{k}_u'], r[f'iq{k}_u'] = '', 0.0
        r[f'i{k}_i'] = pos(COALS, r[f'i{k}_u'])
    r['in_q'] = r['iq1_u'] + r['iq2_u'] + r['iq3_u']
    r['loss_q'] = xr(r['in_q'] - r['out_q'], 3)
    r['w2_u'] = float(s['w2']) if num(s.get('w2')) else 1.0
    r['ok'] = 1 if isinstance(s.get('date'), D) and r['co_i'] > 0 and r['o1_i'] > 0 and N(s.get('q1')) > 0 and r['in_q'] > 0 else 0
    return r


def pd_calc(k, s):
    r = dict(s)
    r['k'] = k
    r['co_u'] = '' if not s.get('coal') else (s.get('co') or CO[0])
    r['co_i'] = co_i(r['co_u']) if s.get('coal') else 0
    r['coal_i'] = pos(COALS, s.get('coal'))
    r['ym'] = ymi(s.get('date'))
    r['ok'] = 1 if (isinstance(s.get('date'), D) and r['co_i'] > 0 and r['coal_i'] > 0 and s.get('kind') in ('盘点', '损耗')
                    and num(s.get('qty'))) else 0
    return r


def movements(rbs, jgs, pds, rate_buy=None, rate_proc=None):
    """the 动账源 slots that are active, as dicts with the sort key; rates: functions (co, ym) → 进货费用/加工费用 per ton"""
    rate_buy = rate_buy or (lambda co, ym: 0.0)
    rate_proc = rate_proc or (lambda co, ym: 0.0)
    out = []
    for r in rbs:
        t, i = r['type'], r['i']
        ds = serial(r['date'])
        if (r['ok'] and r['co_i'] > 0 and r['coal_i'] > 0 and (t == '内倒' or r['in_q'] > 0 or r['out_q'] > 0)
                and t in ('采购', '销售', '调拨', '内倒')):
            prio = 1 if t == '采购' else (3 if t == '销售' else 2)
            inv = (r['b_net'] + r['f_cost'] + xr(rate_buy(r['co_i'], r['ym']) * r['bq_u'])) if t == '采购' else (
                r['f_cost'] if t == '内倒' else 0.0)
            out.append(dict(key=(ds, prio, 1, i * 10 + 1), src=1, srow=i, slot=1, co=r['co_i'], coal=r['coal_i'], ym=r['ym'], date=r['date'],
                            typ={'采购': '采购入库', '销售': '销售出库', '调拨': '调拨出', '内倒': '内倒运费'}[t],
                            dq0=r['in_q'] if t == '采购' else -r['out_q'], inv=inv, w=None))
        if r['ok'] and r['to_i'] > 0 and r['coal_i'] > 0 and r['in2_q'] > 0 and t in ('销售', '直发', '调拨'):
            out.append(dict(key=(ds, 2 if t == '调拨' else 1, 1, i * 10 + 2), src=1, srow=i, slot=2, co=r['to_i'], coal=r['coal_i'], ym=r['ym'],
                            date=r['date'], typ='调拨入' if t == '调拨' else '内部入库', dq0=r['in2_q'], inv=0.0 if t == '调拨' else r['s_net'],
                            w=None))
    for r in jgs:
        if not r['ok']:
            continue
        ds, j = serial(r['date']), r['j']
        q1, q2 = N(r['q1']), (N(r['q2']) if r['o2_i'] > 0 else 0.0)
        den = q1 + q2 * r['w2_u']
        for k in (1, 2, 3):
            if r[f'iq{k}_u'] > 0 and r[f'i{k}_i'] > 0:
                out.append(dict(key=(ds, 2, 2, j * 10 + k), src=2, srow=j, slot=k, co=r['co_i'], coal=r[f'i{k}_i'], ym=r['ym'], date=r['date'],
                                typ='加工投料', dq0=-r[f'iq{k}_u'], inv=0.0, w=None))
        for slot in (4, 5):
            if slot == 5 and not (r['o2_i'] > 0 and N(r['q2']) > 0):
                continue
            w = (q1 if slot == 4 else q2 * r['w2_u']) / den
            out.append(dict(key=(ds, 2, 2, j * 10 + slot), src=2, srow=j, slot=slot, co=r['co_i'], coal=r['o1_i'] if slot == 4 else r['o2_i'],
                            ym=r['ym'], date=r['date'], typ='加工产出', dq0=q1 if slot == 4 else N(r['q2']), w=w,
                            inv=xr(rate_proc(r['co_i'], r['ym']) * r['out_q'] * w)))
    for r in pds:
        if not r['ok']:
            continue
        out.append(dict(key=(serial(r['date']), 4 if r['kind'] == '盘点' else 5, 3, r['k'] * 10 + 1), src=3, srow=r['k'], slot=1,
                        co=r['co_i'], coal=r['coal_i'], ym=r['ym'], date=r['date'], typ=r['kind'],
                        dq0=float(r['qty']) if r['kind'] == '盘点' else -float(r['qty']), inv=0.0, w=None))
    out.sort(key=lambda x: x['key'])
    return out


def opening(co, coal):
    q = sum(x[2] for x in QK_ROWS if co_i(x[0] or CO[0]) == co and pos(COALS, x[1]) == coal)
    v = sum(x[3] for x in QK_ROWS if co_i(x[0] or CO[0]) == co and pos(COALS, x[1]) == coal)
    return float(q), float(v)


def ledger(mv):
    """库存流水: moving weighted average per company × 煤种, in the sorted order"""
    done = []
    by_kk = {}
    rows_of = {}
    for p, x in enumerate(mv, 1):
        x = dict(x)
        x['p'] = p
        kk = (x['co'], x['coal'])
        above = by_kk.setdefault(kk, [])
        q0, v0 = opening(*kk)
        x['q0'], x['v0'] = q0, v0
        qb = q0 + sum(a['dq'] for a in above)
        vb = v0 + sum(a['dv'] for a in above)
        x['qb'], x['vb'] = qb, vb
        need = x['dq0'] < 0 or x['typ'] == '盘点'
        ok_avg = qb > 0.0005 and vb >= 0
        last = [a for a in above if a['dq'] > 0 and a['dv'] > 0]
        if last:
            last_in = last[-1]['dv'] / last[-1]['dq']
        else:
            last_in = v0 / q0 if q0 > 0 else float(REF_PRICE.get(COALS[x['coal'] - 1], 0))
        x['uc'] = (vb / qb if ok_avg else last_in) if need else None
        x['fb'] = 1 if need and not ok_avg else 0
        x['dq'] = xr(x['dq0'] - qb, 3) if x['typ'] == '盘点' else x['dq0']
        if x['typ'] in ('采购入库', '内部入库', '内倒运费'):
            x['dv'] = x['inv']
        elif x['typ'] == '加工产出':
            inputs = -sum(a['dv'] for a in done if a['src'] == 2 and a['srow'] == x['srow'] and a['slot'] <= 3)
            if x['slot'] == 4:
                x['dv'] = x['inv'] + xr(inputs * x['w'])
            else:
                prev = done[-1]
                x['dv'] = x['inv'] + inputs - (prev['dv'] - prev['inv'])
        elif x['typ'] == '调拨入':
            x['dv'] = -rows_of[(1, x['srow'], 1)]['dv']
        else:
            x['dv'] = xr(x['dq'] * x['uc'])
        x['qa'], x['va'] = qb + x['dq'], vb + x['dv']
        above.append(x)
        done.append(x)
        rows_of[(x['src'], x['srow'], x['slot'])] = x
    return done


def book_qty(g, co, coal, date):
    """tons on the books of (co, coal) at the end of `date` before that day's counts (for the generator's 盘点 rows)"""
    rbs = [rb_calc(i, s) for i, s in enumerate(g.rb, 1)]
    jgs = [jg_calc(j, s) for j, s in enumerate(g.jg, 1)]
    pds = [pd_calc(k, s) for k, s in enumerate(g.pd, 1)]
    ci_, coal_i = co_i(co), pos(COALS, coal)
    q = opening(ci_, coal_i)[0]
    for x in movements(rbs, jgs, pds):
        if (x['co'], x['coal']) != (ci_, coal_i) or x['key'][0] > serial(date):
            continue
        q = xr(x['dq0'], 3) if x['typ'] == '盘点' else q + x['dq0']
    return q


TAX_R = (0.03, 0.1, 0.2, 0.25, 0.3, 0.35, 0.45)
TAX_Q = (0, 2520, 16920, 31920, 52920, 85920, 181920)
NEED_PARTY = ('收款', '付款', '往来', '合作人投入', '合作人退回')


def zj_calc(rows):
    out, bal = [], {}
    for i, s in enumerate(rows, 1):
        r = dict(s)
        r['i'] = i
        r['acct_i'] = pos(ACC_NAMES, s['acct'])
        r['cat_i'] = pos(CAT_NAMES, s['cat'])
        r['party_i'] = pos(PARTY_NAMES, s['party'])
        r['peer_i'] = pos(ACC_NAMES, s['peer'])
        r['proj_i'] = pos(PROJ, s['proj'])
        r['co'] = ACC_CO[s['acct']] if r['acct_i'] else ''
        r['co_i'] = co_i(r['co'])
        r['peer_co'] = co_i(ACC_CO[s['peer']]) if r['peer_i'] else 0
        r['type'] = cat_type(s['cat']) if r['cat_i'] else ''
        r['grp'] = cat_grp(s['cat']) if r['cat_i'] else ''
        r['tax'] = cat_tax(s['cat']) if r['cat_i'] else ''
        r['ym'] = ymi(s['date'])
        r['net'] = N(s['inc']) - N(s['out'])
        r['ok'] = 1 if isinstance(s['date'], D) and r['acct_i'] > 0 and (N(s['inc']) != 0 or N(s['out']) != 0) else 0
        t = r['type']
        r['chk'] = 0 if not r['ok'] else (1 if (t == '' or (t in NEED_PARTY and r['party_i'] == 0) or (s['party'] and r['party_i'] == 0)
                                                 or (t == '内部转账' and (r['peer_i'] == 0 or r['peer_i'] == r['acct_i']))) else 0)
        if s['acct'] and (s['inc'] is not None or s['out'] is not None) and r['acct_i']:
            a = s['acct']
            bal[a] = bal.get(a, ACC_OPEN.get(a, 0.0)) + r['net']
            if t == '内部转账' and r['peer_i']:
                p = s['peer']
                bal[p] = bal.get(p, ACC_OPEN.get(p, 0.0)) - r['net']
            r['bal'] = bal[a]
        else:
            r['bal'] = ''
        out.append(r)
    return out, bal


def fy_calc(rows):
    out = []
    for i, s in enumerate(rows, 1):
        r = dict(s)
        r['i'] = i
        r['co_u'] = '' if not s['cat'] else (s['co'] or CO[0])
        r['co_i'] = co_i(r['co_u']) if s['cat'] else 0
        r['cat_i'] = pos(CAT_NAMES, s['cat'])
        r['type'] = cat_type(s['cat']) if r['cat_i'] else ''
        r['grp'] = cat_grp(s['cat']) if r['cat_i'] else ''
        r['party_i'] = pos(PARTY_NAMES, s['party'])
        r['proj_i'] = pos(PROJ, s['proj'])
        r['ym'] = ymi(s['date'])
        r['ok'] = 1 if (isinstance(s['date'], D) and r['co_i'] > 0 and r['type'] in ACCR_TYPES and r['party_i'] > 0 and N(s['amt']) != 0) else 0
        r['total'] = N(s['amt']) + N(s.get('tax'))
        out.append(r)
    return out


def gz_calc(rows):
    out = []
    for i, s in enumerate(rows, 1):
        r = dict(s)
        r['i'] = i
        ym = s['ym']
        r['ym_u'] = ymi(ym) if isinstance(ym, D) else (ym if num(ym) and 190000 < ym < 300000 else 0)
        r['year'] = r['ym_u'] // 100
        e = EMP.get(s['name'])
        r['co'] = e['co'] if e else ''
        r['co_i'] = co_i(r['co'])
        r['post'] = e['post'] if e else ''
        r['gross'] = N(s['base']) + N(s['perf']) + N(s['allow']) + N(s['other'])
        r['sad_u'] = float(s['sad']) if num(s['sad']) else (float(e['sad']) if e else 0.0)
        r['ok'] = 1 if r['ym_u'] > 0 and r['co_i'] > 0 else 0
        out.append(r)
    for r in out:
        if not r['ok']:
            for k in ('months', 'c_tax', 'tax', 'net', 'c_taxable', 'prev_max'):
                r[k] = 0.0
            continue
        same = [x for x in out if x['name'] == r['name'] and x['co_i'] == r['co_i'] and x['year'] == r['year'] and x['ym_u'] <= r['ym_u']]
        r['months'] = len(same)
        c_inc = sum(x['gross'] for x in same)
        c_si = sum(N(x['si']) + N(x['hf']) for x in same)
        c_sad = sum(x['sad_u'] for x in same)
        c_ded = sum(N(x['ded']) for x in same)
        c_free = sum(N(x['free']) for x in same)
        r['c_taxable'] = max(0.0, xr(c_inc - r['months'] * 5000 - c_si - c_sad - c_ded - c_free))
        r['c_tax'] = xr(max(r['c_taxable'] * a - b for a, b in zip(TAX_R, TAX_Q)))
    for r in out:
        if not r['ok']:
            continue
        prev = [x['c_tax'] for x in out if x['ok'] and x['name'] == r['name'] and x['co_i'] == r['co_i'] and x['year'] == r['year']
                and x['ym_u'] < r['ym_u']]
        r['prev_max'] = max(0.0, max(prev)) if prev else 0.0
        r['tax'] = max(0.0, xr(r['c_tax'] - r['prev_max']))
        r['net'] = r['gross'] - N(r['si']) - N(r['hf']) - r['tax']
    return out


def gd_calc():
    out = []
    for i, s in enumerate(GD_ROWS, 1):
        no, co, name, kind, use, buy, cost, vat, salv, months, pre, vendor, disp, disp_amt, note = s
        a = dict(i=i, no=no, name=name, use=use or '', cost=float(cost), vat=N(vat), pay=float(cost) + N(vat), disp_amt=N(disp_amt), vendor=vendor,
                 buy=buy, disp=disp)
        a['co_i'] = co_i(co or CO[0])
        a['vendor_i'] = pos(PARTY_NAMES, vendor)
        a['acq'] = mseq(buy) if isinstance(buy, D) else 0
        tot = xr(cost * (1 - N(salv)))
        a['mdep'] = 0.0 if N(months) <= 0 else xr(tot / months)
        a['base'] = min(N(pre), tot) if 0 < a['acq'] < OPEN_MI else 0.0
        a['s0'] = max(a['acq'] + 1, OPEN_MI)
        a['n'] = 0 if a['mdep'] <= 0 else math.ceil(xr((tot - a['base']) / a['mdep'], 6))
        a['last'] = a['s0'] + a['n'] - 1
        a['last_adj'] = xr(tot - a['base'] - a['mdep'] * a['n'])
        a['di'] = mseq(disp) if isinstance(disp, D) else FAR
        a['end'] = min(a['last'], a['di'])
        a['cum_disp'] = 0.0 if a['di'] >= FAR else (a['base'] + a['mdep'] * max(0, a['end'] - a['s0'] + 1) * (a['n'] > 0)
                                                    + (a['last_adj'] if a['n'] > 0 and a['last'] <= a['di'] else 0.0))
        a['ok'] = 1 if a['co_i'] > 0 and cost > 0 and a['acq'] > 0 else 0
        out.append(a)
    return out


def dep_month(a, mi):
    if not a['ok'] or a['n'] <= 0:
        return 0.0
    v = a['mdep'] if a['s0'] <= mi <= a['end'] else 0.0
    if a['last'] == mi and a['last'] <= a['di']:
        v += a['last_adj']
    return v


def acc_dep(a, mi):
    """月底累计折旧 (资产负债表 helper)"""
    if not a['ok']:
        return 0.0
    v = a['base'] + a['mdep'] * max(0, min(mi, a['end']) - a['s0'] + 1) * (a['n'] > 0)
    if a['n'] > 0 and a['last'] <= mi and a['last'] <= a['di']:
        v += a['last_adj']
    return v


def use_of(a):
    return '加工' if a['use'] == '加工' else ('销售' if a['use'] == '销售' else '管理')


def ym_add(ym, k):
    s = (ym // 100) * 12 + ym % 100 - 1 + k
    return (s // 12) * 100 + s % 12 + 1


GRID = [ym_add(ymi(OPEN), j) for j in range(60)]


def fp_calc(rows, kind):
    out = []
    names_full = [c[1] for c in CO_ROWS]
    names_party = [c[3] for c in CO_ROWS]
    for i, s in enumerate(rows, 1):
        r = dict(s)
        for k in ('ym_in', 'ht', 'ref', 'att', 'note', 'qty', 'price', 'unit', 'spec', 'kind'):
            r.setdefault(k, None)
        r['i'] = i
        ours, other = (s['buyer'], s['seller']) if kind == '进项' else (s['seller'], s['buyer'])
        d = s['date']
        r['date_u'] = serial(d) if isinstance(d, D) else serial(D(*map(int, d[:10].split('-'))))
        du = D(1899, 12, 30) + dt.timedelta(days=r['date_u'])
        r['co_i'] = pos(names_full, ours) or pos(names_party, ours) or co_i(ours)
        r['co'] = CO[r['co_i'] - 1] if r['co_i'] else ''
        r['party_i'] = pos(PARTY_NAMES, other)
        r['party'] = other or ''
        if kind == '进项' and num(r['ym_in']):
            r['ym'] = r['ym_in']
        else:
            r['ym'] = ymi(du)
        r['ok'] = 1 if r['co_i'] > 0 and r['ym'] > 0 and (N(s['amt']) != 0 or N(s['tax']) != 0) else 0
        out.append(r)
    return out


class Model:
    def __init__(self, clean, y, m, sel):
        g = gen()
        self.clean, self.y, self.m, self.sel = clean, y, m, sel
        self.ym, self.mi, self.y0 = y * 100 + m, y * 12 + m - 1, y * 100 + 1
        self.sel_k = co_i(sel)
        self.rb = [rb_calc(i, s) for i, s in enumerate(keep(g.rb, clean), 1)]
        self.jg = [jg_calc(j, s) for j, s in enumerate(keep(g.jg, clean), 1)]
        self.pd = [pd_calc(k, s) for k, s in enumerate(keep(g.pd, clean), 1)]
        self.zj, self.acc_end = zj_calc(keep(g.zj, clean))
        self.fy = fy_calc(keep(g.fy, clean))
        self.gz = gz_calc(keep(g.gz, clean))
        self.gd = gd_calc()
        self.jx = fp_calc(keep(g.jx, clean), '进项')
        self.xx = fp_calc(keep(g.xx, clean), '销项')
        self.hz = []
        for p, h in enumerate(HZ_ROWS, 1):
            ci_ = co_i(h[2] or CO[0])
            self.hz.append(dict(p=p, name=h[0], partner=h[1], partner_i=pos(PARTY_NAMES, h[1]), co_i=ci_, invest=h[3], share=N(h[4]),
                                scope=2 if h[5] == '全链条' else 1, ok=1 if ci_ > 0 and pos(PARTY_NAMES, h[1]) > 0 else 0))
        self.md_cache = {}
        self.mv = movements(self.rb, self.jg, self.pd, self.rate_buy, self.rate_proc)
        self.ls = ledger(self.mv)
        self.slot1 = {x['srow']: x for x in self.ls if x['src'] == 1 and x['slot'] == 1}
        self._cc()
        self._pj()

    # ------------------------------------------------------------------ pools
    def zsum(self, k, ym, typ, grp=None, tax=None, field='net', proj=None):
        return sum(z[field] for z in self.zj if z['ok'] and not z['chk'] and z['co_i'] == k and z['ym'] == ym and z['type'] == typ
                   and (grp is None or z['grp'] == grp) and (tax is None or z['tax'] == tax) and (proj is None or z['proj_i'] == proj))

    def fsum(self, k, ym, typ, grp=None):
        return sum(N(f['amt']) for f in self.fy if f['ok'] and f['co_i'] == k and f['ym'] == ym and f['type'] == typ
                   and (grp is None or f['grp'] == grp))

    def wages(self, k, ym, post):
        return sum(w['gross'] + N(w['co_si']) for w in self.gz if w['ok'] and w['co_i'] == k and w['ym_u'] == ym and w['post'] == post)

    def dep(self, k, ym, use):
        mi = (ym // 100) * 12 + ym % 100 - 1
        return sum(dep_month(a, mi) for a in self.gd if a['co_i'] == k and use_of(a) == use)

    def pb(self, k, ym):
        return -self.zsum(k, ym, '进货费用') + self.fsum(k, ym, '进货费用')

    def pb_base(self, k, ym):
        return sum(r['bq_u'] for r in self.rb if r['ok'] and r['co_i'] == k and r['ym'] == ym and r['type'] in ('采购', '直发'))

    def rate_buy(self, k, ym):
        if k <= 0 or ym not in GRID:
            return 0.0
        b = self.pb_base(k, ym)
        return self.pb(k, ym) / b if b > 0 else 0.0

    def pj_parts(self, k, ym):
        return (-self.zsum(k, ym, '加工费用'), self.fsum(k, ym, '加工费用'), self.wages(k, ym, '加工'), self.dep(k, ym, '加工'))

    def pj_base(self, k, ym):
        return sum(j['out_q'] for j in self.jg if j['ok'] and j['co_i'] == k and j['ym'] == ym)

    def rate_proc(self, k, ym):
        if k <= 0 or ym not in GRID:
            return 0.0
        b = self.pj_base(k, ym)
        return sum(self.pj_parts(k, ym)) / b if b > 0 else 0.0

    # ------------------------------------------------------------------ 车次利润
    def _cc(self):
        for r in self.rb:
            ok, t = r['ok'], r['type']
            r['int'] = 1 if ok and r['to_i'] > 0 and t in ('销售', '直发', '销售调价') else 0
            rate = self.rate_buy(r['co_i'], r['ym']) if ok else 0.0
            r['pool_v'] = xr(rate * r['bq_u']) if ok and t in ('采购', '直发') else 0.0
            s1 = self.slot1.get(r['i']) if ok and t in ('销售', '调拨') else None
            r['pos'] = s1['p'] if s1 else None
            out_cost = -s1['dv'] if s1 else 0.0
            r['out_cost'] = out_cost
            r['xfer'] = out_cost if t == '调拨' else 0.0
            r['rev_v'] = r['s_net'] if ok and t in ('销售', '直发', '销售调价') else 0.0
            if not ok:
                r['cost_v'] = 0.0
            elif t == '直发':
                r['cost_v'] = r['b_net'] + r['f_cost'] + r['pool_v']
            elif t == '销售':
                r['cost_v'] = out_cost + r['f_cost']
            elif t == '采购调价':
                r['cost_v'] = r['b_net']
            elif t == '调拨':
                r['cost_v'] = r['f_cost']
            else:
                r['cost_v'] = 0.0
            r['gp_v'] = r['rev_v'] - r['cost_v'] if ok and t in ('销售', '直发', '销售调价', '采购调价') else 0.0
            r['sq_v'] = r['sq_u'] if ok else 0.0

    # ------------------------------------------------------------------ 月度底稿
    def md(self, k, ym):
        key = (k, ym)
        if key in self.md_cache:
            return self.md_cache[key]
        f = {}
        j = GRID.index(ym)
        mi = OPEN_MI + j
        rbs = lambda col, typ: sum(r[col] for r in self.rb if r['ok'] and r['co_i'] == k and r['ym'] == ym and r['type'] == typ)
        ccs = lambda col, cond: sum(r[col] for r in self.rb if r['co_i'] == k and r['ym'] == ym and cond(r))
        lss = lambda typ: sum(x['dv'] for x in self.ls if x['co'] == k and x['ym'] == ym and x['typ'] == typ)
        f['pb'] = self.pb(k, ym)
        f['pb_base'] = self.pb_base(k, ym)
        f['pb_alloc'] = ccs('pool_v', lambda r: True)
        f['pb_left'] = f['pb'] - f['pb_alloc']
        f['pj_cash'], f['pj_acc'], f['pj_wage'], f['pj_dep'] = self.pj_parts(k, ym)
        f['pj'] = f['pj_cash'] + f['pj_acc'] + f['pj_wage'] + f['pj_dep']
        f['pj_base'] = self.pj_base(k, ym)
        f['pj_alloc'] = sum(x['inv'] for x in self.mv if x['co'] == k and x['ym'] == ym and x['typ'] == '加工产出')
        f['pj_left'] = f['pj'] - f['pj_alloc']
        f['rev_ext'] = ccs('rev_v', lambda r: r['int'] == 0)
        f['rev_int'] = ccs('rev_v', lambda r: r['int'] == 1)
        f['rev_oth'] = self.zsum(k, ym, '收入', '其他业务收入') + self.fsum(k, ym, '收入', '其他业务收入')
        f['c_direct'] = ccs('cost_v', lambda r: r['type'] == '直发')
        f['c_stock'] = ccs('cost_v', lambda r: r['type'] == '销售')
        f['c_adj'] = (ccs('cost_v', lambda r: r['type'] == '采购调价')
                      + sum(r['s_net'] for r in self.rb if r['to_i'] == k and r['ym'] == ym and r['ok'] and r['type'] == '销售调价'))
        f['c_xfer'] = ccs('cost_v', lambda r: r['type'] == '调拨')
        f['c_diff'] = -lss('盘点')
        f['c_loss'] = -lss('损耗')
        f['c_pool'] = f['pb_left'] + f['pj_left']
        f['c_oth'] = -self.zsum(k, ym, '费用', '其他业务成本') + self.fsum(k, ym, '费用', '其他业务成本')
        f['cogs'] = sum(f[x] for x in ('c_direct', 'c_stock', 'c_adj', 'c_xfer', 'c_diff', 'c_loss', 'c_pool', 'c_oth'))
        f['gross'] = f['rev_ext'] + f['rev_int'] + f['rev_oth'] - f['cogs']
        f['vat_out_inv'] = sum(x['tax'] for x in self.xx if x['ok'] and x['co_i'] == k and x['ym'] == ym)
        f['vat_out_trip'] = (sum(r['s_tax'] for r in self.rb if r['ok'] and r['co_i'] == k and r['ym'] == ym)
                             + xr(sum(r['s_net'] for r in self.rb if r['ok'] and r['co_i'] == k and r['ym'] == ym and r['stax'] == '不含税') * VAT))
        f['vat_out'] = f['vat_out_inv']
        f['vat_in'] = sum(N(x['tax']) for x in self.jx if x['ok'] and x['co_i'] == k and x['ym'] == ym)
        f['cr_prev'] = 0.0 if j == 0 else self.md(k, GRID[j - 1])['cr_end']
        f['vat_pay'] = max(0.0, xr(f['vat_out'] - f['vat_in'] - f['cr_prev']))
        f['cr_end'] = max(0.0, xr(f['cr_prev'] + f['vat_in'] - f['vat_out']))
        hb = 0.5 if CO_ROWS[k - 1][6] == '是' else 1.0
        f['city'] = xr(f['vat_pay'] * CO_ROWS[k - 1][5] * hb)
        f['edu'] = xr(f['vat_pay'] * 0.03 * hb)
        f['edu2'] = xr(f['vat_pay'] * 0.02 * hb)
        f['sb_buy'] = (rbs('b_net', '采购') + rbs('b_net', '直发') + rbs('b_net', '采购调价')
                       + sum(r['s_net'] for r in self.rb if r['to_i'] == k and r['ym'] == ym and r['ok']))
        f['sb_sale'] = rbs('s_net', '销售') + rbs('s_net', '直发') + rbs('s_net', '销售调价')
        f['stamp'] = xr((f['sb_buy'] * SETTINGS['stamp_buy'] + f['sb_sale'] * 1) * 0.0003 * hb)
        f['tax_sur'] = f['city'] + f['edu'] + f['edu2'] + f['stamp']
        grp = lambda typ, g_: -self.zsum(k, ym, typ, g_) + self.fsum(k, ym, typ, g_)
        f['w_sell'] = self.wages(k, ym, '销售')
        f['w_admin'] = self.wages(k, ym, '管理')
        f['dep_sell'] = self.dep(k, ym, '销售')
        f['dep_admin'] = self.dep(k, ym, '管理')
        f['e_sell'] = grp('费用', '销售费用') + f['w_sell'] + f['dep_sell']
        f['e_admin'] = grp('费用', '管理费用') + f['w_admin'] + f['dep_admin']
        f['fin_exp'] = grp('费用', '财务费用')
        f['int_inc'] = self.zsum(k, ym, '收入', '利息收入') + self.fsum(k, ym, '收入', '利息收入')
        f['e_fin'] = f['fin_exp'] - f['int_inc']
        f['coop'] = sum(self.pj[(p['p'], ym)]['share'] for p in self.hz if p['ok'] and p['co_i'] == k)
        f['nonop_in'] = self.zsum(k, ym, '收入', '营业外收入') + self.fsum(k, ym, '收入', '营业外收入')
        f['nonop_out'] = grp('费用', '营业外支出')
        f['disp_pl'] = sum(a['disp_amt'] - a['cost'] + a['cum_disp'] for a in self.gd if a['co_i'] == k and a['ok'] and a['di'] == mi)
        f['pbt'] = (f['gross'] - f['tax_sur'] - f['e_sell'] - f['e_admin'] - f['e_fin'] - f['coop'] + f['nonop_in'] - f['nonop_out']
                    + f['disp_pl'])
        self.md_cache[key] = f
        yr, mo = ym // 100, ym % 100
        f['ytd_pbt'] = sum(self.md(k, x)['pbt'] for x in GRID[:j + 1] if x // 100 == yr)
        emp, ast = CO_ROWS[k - 1][7], CO_ROWS[k - 1][8]
        f['micro'] = 1 if f['ytd_pbt'] <= 3000000 and emp <= 300 and ast <= 50000000 else 0
        f['ytd_tax'] = xr(max(0.0, f['ytd_pbt']) * (0.05 if f['micro'] else 0.25))
        prev = self.md(k, GRID[j - 1]) if j > 0 else None
        f['cit'] = f['ytd_tax'] - (prev['ytd_tax'] if prev and GRID[j - 1] // 100 == yr else 0.0)
        if mo % 3 != 0:
            f['cit_q'] = 0.0
        elif j == 0:
            f['cit_q'] = f['ytd_tax']
        else:
            f['cit_q'] = max(0.0, f['ytd_tax'] - sum(self.md(k, x)['cit_q'] for x in GRID[:j] if x // 100 == yr))
        f['net'] = f['pbt'] - f['cit']
        f['iit'] = sum(w['tax'] for w in self.gz if w['ok'] and w['co_i'] == k and w['ym_u'] == ym)
        for i, tx in enumerate(['增值税', '附加税', '印花税', '企业所得税', '个人所得税', '其他税费']):
            f[f'paid_{i}'] = -self.zsum(k, ym, '税费', tax=tx)
        f['wage_net'] = sum(w['net'] for w in self.gz if w['ok'] and w['co_i'] == k and w['ym_u'] == ym)
        f['wage_si'] = sum(N(w['si']) + N(w['hf']) + N(w['co_si']) for w in self.gz if w['ok'] and w['co_i'] == k and w['ym_u'] == ym)
        f['vat_book'] = (sum(r['s_tax'] - r['b_tax'] - r['f_vat'] for r in self.rb if r['ok'] and r['co_i'] == k and r['ym'] == ym)
                         - sum(r['s_tax'] for r in self.rb if r['ok'] and r['to_i'] == k and r['ym'] == ym)
                         + sum((1 if x['type'] == '收入' else -1) * N(x.get('tax')) for x in self.fy if x['ok'] and x['co_i'] == k and x['ym'] == ym)
                         - sum(a['vat'] for a in self.gd if a['ok'] and a['co_i'] == k and a['acq'] == mi))
        f['qty_sale'] = rbs('sq_u', '销售') + rbs('sq_u', '直发')
        f['qty_buy'] = rbs('bq_u', '采购') + rbs('bq_u', '直发')
        f['sale_gross'] = rbs('s_gross', '销售') + rbs('s_gross', '直发') + rbs('s_gross', '销售调价')
        return f

    def mds(self, key, k, lo, hi):
        """sum of a 月度底稿 column; k = 1..N_CO, 0 = all companies"""
        ks = range(1, len(CO) + 1) if k == 0 else [k]
        return sum(self.md(kk, ym)[key] for kk in ks for ym in GRID if lo <= ym <= hi)

    # ------------------------------------------------------------------ 合作项目
    def _pj(self):
        self.pj = {}
        for p in self.hz:
            for ym in GRID:
                v = dict(gp_own=0.0, gp_all=0.0, exp_own=0.0, exp_all=0.0, profit=0.0, share=0.0)
                if p['ok']:
                    v['gp_own'] = sum(r['gp_v'] for r in self.rb if r['proj_i'] == p['p'] and r['co_i'] == p['co_i'] and r['ym'] == ym)
                    v['gp_all'] = sum(r['gp_v'] for r in self.rb if r['proj_i'] == p['p'] and r['ym'] == ym)

                    def exp(own):
                        e = 0.0
                        for z in self.zj:
                            if z['ok'] and not z['chk'] and z['proj_i'] == p['p'] and z['ym'] == ym and z['type'] in ('费用', '收入') and (
                                    not own or z['co_i'] == p['co_i']):
                                e -= z['net']
                        for f in self.fy:
                            if f['ok'] and f['proj_i'] == p['p'] and f['ym'] == ym and f['type'] in ('费用', '收入') and (
                                    not own or f['co_i'] == p['co_i']):
                                e += N(f['amt']) if f['type'] == '费用' else -N(f['amt'])
                        return e
                    v['exp_own'], v['exp_all'] = exp(True), exp(False)
                    v['profit'] = v['gp_all'] - v['exp_all'] if p['scope'] == 2 else v['gp_own'] - v['exp_own']
                    v['share'] = xr(v['profit'] * p['share'])
                self.pj[(p['p'], ym)] = v


# ============================================================================= write the synthetic books into the entry sheets
def fill_entry(wb, clean=False):
    g = gen()
    jc = wb[JC]
    for k, v in SETTINGS.items():
        jc[f'B{SET[k]}'] = v
    for i, row in enumerate(CO_ROWS):
        put(jc, CO0 + i, [COc[k] for k in ('name', 'full', 'kind', 'party', 'vat_kind', 'city', 'half', 'emp', 'asset', 'note')], list(row))
    for r in range(ACC0, ACC1 + 1):
        n = jc[f'{ACCc["name"]}{r}'].value
        if n in ACC_OPEN:
            jc[f'{ACCc["open"]}{r}'] = ACC_OPEN[n]
    for i, a in enumerate(ACC_EXTRA):
        put(jc, ACC0 + len(PRE_ACC) + i, [ACCc[k] for k in ('name', 'co', 'type', 'open', 'no', 'note')], list(a))
    for i, (name, co, post, sad) in enumerate(EMPS):
        put(jc, EMP0 + i, [EMPc[k] for k in ('name', 'co', 'post', 'sad')], [name, co, post, sad])
    mz = wb[MZ]
    for r in range(R0, MZ1 + 1):
        if mz[f'A{r}'].value in REF_PRICE:
            mz[f'{MZc["price"]}{r}'] = REF_PRICE[mz[f'A{r}'].value]
    for i, rec in enumerate(RECIPES):
        put(mz, PF0 + i, [PFc[k] for k in ('prod', 'm1', 'p1', 'm2', 'p2', 'm3', 'p3', 'loss', 'fee', 'note')], list(rec))
    wl = wb[WL]
    for r in range(R0, WL1 + 1):
        if wl[f'A{r}'].value in RENAME:
            wl[f'A{r}'] = RENAME[wl[f'A{r}'].value]
    for i, p in enumerate(PARTY_EXTRA):
        put(wl, R0 + len(PRE_PARTIES) + i, 'ABCK', list(p))
    for r in range(R0, WL1 + 1):
        if wl[f'A{r}'].value in CREDIT:
            wl[f'H{r}'] = CREDIT[wl[f'A{r}'].value]
    lb = wb[LB]
    for i, c in enumerate(CAT_EXTRA):
        put(lb, R0 + len(PRE_CAT) + i, 'ABCDE', list(c))
    qc = wb[QC]
    for i, q in enumerate(QK_ROWS):
        put(qc, R0 + i, 'ABCD', list(q))
    for i, q in enumerate(QW_ROWS):
        put(qc, R0 + i, 'LMNOPQ', list(q))
    for i, (item, side) in enumerate(QC_ITEMS):
        if item in QO_VALS:
            put(qc, QO0 + i, ['Z', 'AA'], list(QO_VALS[item]))
    for i, s in enumerate(keep(g.rb, clean)):
        put(wb[RB], R0 + i, [RBc[k] for k in RB_INPUT], [s[k] for k in RB_INPUT])
    jk = ['date', 'no', 'co', 'kind', 'o1', 'q1', 'o2', 'q2', 'i1', 'iq1', 'i2', 'iq2', 'i3', 'iq3', 'w2', 'proj', 'note']
    for i, s in enumerate(keep(g.jg, clean)):
        put(wb[JG], R0 + i, [JGc[k] for k in jk], [s.get(k) for k in jk])
    for i, s in enumerate(keep(g.pd, clean)):
        put(wb[PD], R0 + i, 'ABCDEFG', [s.get(k) for k in ('date', 'co', 'coal', 'kind', 'qty', 'way', 'note')])
    zk = ['date', 'acct', 'cat', 'party', 'memo', 'inc', 'out', 'peer', 'ref', 'proj', 'att', 'note']
    for i, s in enumerate(keep(g.zj, clean)):
        put(wb[ZJ], R0 + i, [ZJc[k] for k in zk], [s[k] for k in zk])
    for i, s in enumerate(keep(g.fy, clean)):
        put(wb[FY], R0 + i, [FYc[k] for k in FY_INPUT], [s.get(k) for k in FY_INPUT])
    gk = ['ym', 'name', 'base', 'perf', 'allow', 'other', 'si', 'hf', 'sad', 'ded', 'free', 'co_si', 'note']
    for i, s in enumerate(keep(g.gz, clean)):
        put(wb[GZ], R0 + i, [GZc[k] for k in gk], [s[k] for k in gk])
    for i, row in enumerate(HT_ROWS):
        put(wb[HT], R0 + i, 'ABCDEFGHIJKLMNOP', list(row))
    pk = ['no', 'date', 'seller', 'buyer', 'goods', 'spec', 'unit', 'qty', 'price', 'amt', 'rate', 'tax', 'total', 'kind', 'ym_in', 'ht', 'ref',
          'att', 'note']
    for sheet, rows in ((JX, g.jx), (XX, g.xx)):
        for i, s in enumerate(keep(rows, clean)):
            put(wb[sheet], R0 + i, [FPc[k] for k in pk], [s.get(k) for k in pk])
    for i, row in enumerate(GD_ROWS):
        put(wb[GD], R0 + i, [GDc[k] for k in GD_INPUT], list(row))
    for i, row in enumerate(HZ_ROWS):
        put(wb[HZ], R0 + i, 'ABCDEFGHIJK', list(row))


VIEW = {'y': 2026, 'm': 3, 'co': '合计', 'dz': (TJG, None, None, None), 'cx': 'XS-2025-01'}


def fill_report(wb):
    from rbase81 import HOME, DZ, CXQ
    wb[HOME]['B4'] = VIEW['y']
    wb[HOME]['D4'] = VIEW['m']
    wb[HOME]['F4'] = VIEW['co']
    p, c, a, b = VIEW['dz']
    for ref_, v in (('B3', p), ('F3', c), ('H3', a), ('J3', b)):
        if v is not None:
            wb[DZ][ref_] = v
    if VIEW.get('cx'):
        wb[CXQ]['B3'] = VIEW['cx']


# ============================================================================= checks
def checker(res):
    def norm(x):
        if isinstance(x, (list, tuple)):
            return type(x)(norm(y) for y in x)
        if isinstance(x, dt.datetime):
            return x.date()
        return '' if x is None else x

    def close(got, want, tol):
        if isinstance(want, (int, float)) and not isinstance(want, bool):
            return isinstance(got, (int, float)) and not isinstance(got, bool) and abs(got - want) <= tol
        if isinstance(want, (list, tuple)):
            return isinstance(got, (list, tuple)) and len(got) == len(want) and all(close(g, w, tol) for g, w in zip(got, want))
        if isinstance(want, dict):
            return isinstance(got, dict) and list(got) == list(want) and all(close(norm(got[x]), w, tol) for x, w in want.items())
        return got == want

    def chk(label, got, want, tol=0.011):
        got, want = norm(got), norm(want)
        ok = close(got, want, tol)
        res.append(ok)
        if not ok or VERBOSE:
            print(('ok  ' if ok else 'FAIL'), label, got, '' if ok else f'(want {want})')
    return chk


VERBOSE = False
VIEWS = [dict(y=2025, m=12, co='合计', dz=(TJG, None, None, None), cx='XS-2025-01'),
         dict(y=2026, m=3, co=JZ, dz=(XKP, None, D(2026, 2, 1), D(2026, 3, 31)), cx='新B8880'),
         dict(y=2026, m=2, co=XK, dz=(JZP, XK, None, None), cx='XX20260203')]


def load_view(recalc, outdir, view, reuse):
    VIEW.update(view)
    path = os.path.join(outdir, f'test81_{view["y"]}_{view["m"]:02d}_{view["co"]}.xlsx')
    if reuse and os.path.exists(path):
        from entry81 import build_entry
        import report81
        report81.build_report(build_entry(), ext=False)        # fills ROWS (cell positions)
    else:
        from build81 import recalc_merged
        info = recalc_merged(path, recalc, lambda wb: fill_entry(wb, False), fill_report)
        print(f'recalc {view["y"]}-{view["m"]} {view["co"]}:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
              info.get('error_summary') or info.get('raw'))
    return load_workbook(path, data_only=True), Model(False, view['y'], view['m'], view['co'])


def blank0(x):
    return '' if abs(x) < 1e-9 else x


def text2(x):
    """TEXT(x,"0.00")"""
    return f'{xr(x, 2):.2f}'


def check_ledger(wb, M, chk, tag):
    from rbase81 import LS, CC, D0
    v = lambda sh, ref_: wb[sh][ref_].value
    rbi = {r['i']: r for r in M.rb}
    jgi = {r['j']: r for r in M.jg}
    pdi = {r['k']: r for r in M.pd}
    got, want = [], []
    for x in M.ls + [None]:
        rr = D0 + (x['p'] if x else len(M.ls) + 1) - 1
        got.append([v(LS, f'{CL(c)}{rr}') for c in range(1, 18)])
        if x is None:
            want.append([''] * 17)
            continue
        if x['src'] == 1:
            r = rbi[x['srow']]
            no = r['no'] or ''
            party = {'采购入库': r['sup'], '销售出库': r['cus'], '内部入库': r['co_u'], '调拨出': r['to_co'], '调拨入': r['co_u'],
                     '内倒运费': r['car']}[x['typ']] or ''
            truck = r['truck'] or ''
        elif x['src'] == 2:
            no, party, truck = jgi[x['srow']]['no'] or '', jgi[x['srow']]['kind'] or '', ''
        else:
            no, party, truck = '', pdi[x['srow']]['way'] or '', ''
        src = {1: '日报第', 2: '加工单第', 3: '盘点损耗第'}[x['src']] + f'{x["srow"] + R0 - 1}行'
        if x['dq'] < 0 and x['qb'] + x['dq'] < -0.0005:
            tip = f'负库存：出库前只有 {text2(x["qb"])} 吨'
        elif x['fb']:
            tip = '注意：库存是 0，按最近的进价（或参考单价）算'
        else:
            tip = ''
        want.append([x['p'], x['date'], CO[x['co'] - 1], COALS[x['coal'] - 1], x['typ'], no, party, truck,
                     x['dq'] if x['dq'] > 0 else '', -x['dq'] if x['dq'] < 0 else '', x['dv'], '' if x['dq'] == 0 else abs(x['dv'] / x['dq']),
                     x['qa'], x['va'], x['va'] / x['qa'] if x['qa'] > 0.0005 else '', src, tip])
    chk(f'{tag} 库存流水 每一行', got, want)
    got, want = [], []
    for r in M.rb:
        rr = D0 + r['i'] - 1
        got.append([v(CC, f'{CL(c)}{rr}') for c in range(1, 23)])
        if not r['ok']:
            want.append([''] * 22)
            continue
        t = r['type']
        s1 = M.slot1.get(r['i']) if t in ('销售', '调拨') else None
        lt = ''
        if s1:
            if s1['dq'] < 0 and s1['qb'] + s1['dq'] < -0.0005:
                lt = f'负库存：出库前只有 {text2(s1["qb"])} 吨'
            elif s1['fb']:
                lt = '注意：库存是 0，按最近的进价（或参考单价）算'
        want.append([R0 + r['i'] - 1, r['date'], r['no'] or '', t, r['co_u'], r['coal'] or '', r['sup'] or '', r['cus'] or '', r['truck'] or '',
                     blank0(r['bq_u']), blank0(r['b_net']), blank0(r['f_cost']), blank0(r['pool_v']),
                     r['b_net'] + r['f_cost'] + r['pool_v'] if t == '采购' else '', r['out_cost'] if s1 else '', blank0(r['sq_v']),
                     blank0(r['rev_v']), blank0(r['cost_v']), r['gp_v'] if t in ('销售', '直发', '销售调价', '采购调价') else '',
                     r['gp_v'] / r['sq_v'] if t in ('销售', '直发') and r['sq_v'] > 0 else '', r['proj'] or '',
                     lt + ('（内部销售）' if r['int'] else '')])
    chk(f'{tag} 车次利润 每一行', got, want)


def pl_lines():
    from report81a import PL
    return PL


def pl_value(M, spec, k, lo, hi):
    if isinstance(spec, str):
        return M.mds(spec, k, lo, hi)
    if isinstance(spec, list):
        return sum(sg * M.mds(key, k, lo, hi) for sg, key in spec)
    _, num_, den = spec
    a, b = pl_value(M, num_, k, lo, hi), pl_value(M, den, k, lo, hi)
    return a / b if b else 0.0


def unreal(M, cut_le):
    """未实现内部利润 at a cut (ym ≤ cut_le)"""
    parts = 0.0
    for k in range(1, len(CO) + 1):
        base = sum(x[3] for x in QK_ROWS if co_i(x[0] or CO[0]) == k)
        inv = base + sum(x['dv'] for x in M.ls if x['co'] == k and x['ym'] <= cut_le)
        ii = sum(x['dv'] for x in M.ls if x['co'] == k and x['typ'] == '内部入库' and x['ym'] <= cut_le)
        ib = base + sum(x['dv'] for x in M.ls if x['co'] == k and x['typ'] == '采购入库' and x['ym'] <= cut_le)
        parts += max(0.0, inv) * (ii / (ii + ib) if ii + ib else 0.0)
    rev = sum(r['rev_v'] for r in M.rb if r['int'] == 1 and r['ym'] <= cut_le)
    gp = sum(r['gp_v'] for r in M.rb if r['int'] == 1 and r['ym'] <= cut_le)
    margin = max(0.0, gp / rev if rev else 0.0)
    return xr(parts * margin)


def check_pl(wb, M, chk, tag):
    from rbase81 import LR, MR, ROWS
    v = lambda sh, ref_: wb[sh][ref_].value
    lr = ROWS['lr']
    sk = M.sel_k
    nco = len(CO)
    elim_rev = M.mds('rev_int', 0, M.y0, M.ym)
    prev_ym = M.y0 - 100 + 12 - 1 + 1     # December of the year before
    elim_un = unreal(M, M.ym) - unreal(M, (M.y - 1) * 100 + 12)
    vals = {}
    for label, spec, kind in pl_lines():
        rr = lr[label]
        want = [pl_value(M, spec, sk, M.ym, M.ym), pl_value(M, spec, sk, M.y0, M.ym)]
        want += [pl_value(M, spec, k, M.y0, M.ym) if k <= nco else '' for k in range(1, 5)]
        want.append(pl_value(M, spec, 0, M.y0, M.ym))
        vals[label] = want
        chk(f'{tag} 利润表 {label.strip()}', [v(LR, f'{c}{rr}') for c in 'BCEFGHI'], want)
    elim = {'一、营业收入': -elim_rev, '　　煤炭销售收入（卖给集团内公司）': -elim_rev, '二、营业成本': -elim_rev + elim_un, '三、毛利': -elim_un,
            '八、利润总额': -elim_un, '十、净利润': -elim_un}
    kcol = {}
    for label, spec, kind in pl_lines():
        rr = lr[label]
        j = elim.get(label, '')
        kcol[label] = vals[label][6] + (j if j != '' else 0.0)
    for label, spec, kind in pl_lines():
        rr = lr[label]
        if kind == '%':
            num_ = kcol['三、毛利'] if '毛利率' in label else kcol['十、净利润']
            kv = num_ / kcol['一、营业收入'] if kcol['一、营业收入'] else 0.0
        elif kind == 'm':
            kv = kcol['三、毛利'] / kcol['补充：销售数量（吨）'] if kcol['补充：销售数量（吨）'] else 0.0
        else:
            kv = kcol[label]
        chk(f'{tag} 利润表 抵销与合并 {label.strip()}', [v(LR, f'J{rr}'), v(LR, f'K{rr}')], [elim.get(label, ''), kv])
    chk(f'{tag} 利润表 核对', v(LR, f'C{ROWS["lr_check"]}'), 0.0)
    mr = ROWS['mr']
    for label, spec, kind in pl_lines():
        rr = mr[label]
        want = [pl_value(M, spec, sk, M.y * 100 + mm, M.y * 100 + mm) if mm <= M.m else '' for mm in range(1, 13)]
        want.append(pl_value(M, spec, sk, M.y0, M.ym))
        chk(f'{tag} 月度利润 {label.strip()}', [v(MR, f'{CL(1 + mm)}{rr}') for mm in range(1, 14)], want)


# ---------------------------------------------------------------------------- 往来、资产负债表
def party_pco(name):
    return pos([c[3] for c in CO_ROWS], name)


def party_bal(M, P, k, cut, cut_mi=None):
    """(货款 h, 其他往来 o) of party P (1-based) with company k at ym ≤ cut; positive = the party owes us"""
    cut_mi = M.mi if cut_mi is None else cut_mi
    name = PARTY_NAMES[P - 1]
    pco = party_pco(name)
    qw = [q for q in QW_ROWS if co_i(q[0] or CO[0]) == k and q[1] == name]
    h = sum(N(q[2]) - N(q[3]) for q in qw)
    o = sum(N(q[4]) - N(q[5]) for q in qw)
    for r in M.rb:
        if not r['ok'] or r['ym'] > cut:
            continue
        if r['co_i'] == k:
            h += (r['s_gross'] if r['cus_i'] == P else 0) - (r['b_gross'] if r['sup_i'] == P else 0) - (r['f_gross'] if r['car_i'] == P else 0)
        if pco and r['co_i'] == pco and r['to_i'] == k:
            h -= r['s_gross']
        if pco and r['type'] == '调拨':
            if r['co_i'] == k and r['to_i'] == pco:
                o += r['xfer']
            if r['co_i'] == pco and r['to_i'] == k:
                o -= r['xfer']
    for z in M.zj:
        if not z['ok'] or z['chk'] or z['ym'] > cut:
            continue
        if z['co_i'] == k and z['party_i'] == P:
            if z['type'] in ('收款', '付款', '资产购置'):
                h -= z['net']
            if z['type'] in ('往来', '合作人投入', '合作人退回'):
                o -= z['net']
        if pco and z['type'] == '内部转账':
            if z['co_i'] == k and z['peer_co'] == pco:
                o -= z['net']
            if z['co_i'] == pco and z['peer_co'] == k:
                o += z['net']
    for f in M.fy:
        if f['ok'] and f['co_i'] == k and f['party_i'] == P and f['ym'] <= cut:
            h += f['total'] if f['type'] == '收入' else -f['total']
    for a in M.gd:
        if a['ok'] and a['co_i'] == k and a['vendor_i'] == P and OPEN_MI <= a['acq'] <= cut_mi:
            h -= a['pay']
    for p in M.hz:
        if p['ok'] and p['partner_i'] == P and p['co_i'] == k:
            o -= sum(M.pj[(p['p'], ym)]['share'] for ym in GRID if ym <= cut)
    return xr(h), xr(o)


def acc_balance(M, a, k_cut, chk0_peer=True):
    """balance of account a at ym ≤ k_cut (资产负债表 helper: peer side only for rows that are not 待查)"""
    i = pos(ACC_NAMES, a)
    v = ACC_OPEN.get(a, 0.0)
    for z in M.zj:
        if not z['ok'] or z['ym'] > k_cut:
            continue
        if z['acct_i'] == i:
            v += z['net']
        if z['peer_i'] == i and z['type'] == '内部转账' and (not chk0_peer or not z['chk']):
            v -= z['net']
    return v


def open_re(k):
    """开账未分配利润 of company k (期初数据 倒算)"""
    v = sum(ACC_OPEN.get(a[0], 0.0) for a in ACCS if co_i(a[1] or CO[0]) == k)
    v += sum(x[3] for x in QK_ROWS if co_i(x[0] or CO[0]) == k)
    v += sum(N(q[2]) - N(q[3]) + N(q[4]) - N(q[5]) for q in QW_ROWS if co_i(q[0] or CO[0]) == k)
    for a in gd_calc():
        if a['ok'] and a['co_i'] == k and a['acq'] < OPEN_MI:
            v += a['cost'] - a['base']
    v -= sum(vals[k - 1] for vals in QO_VALS.values())
    return v


def bs(M, k):
    cut, mi = M.ym, M.mi
    ph = {P: party_bal(M, P, k, cut) for P in range(1, len(PARTY_NAMES) + 1)}
    zt = lambda typ, cond=lambda z: True: sum(z['net'] for z in M.zj if z['ok'] and not z['chk'] and z['co_i'] == k and z['type'] == typ
                                              and z['ym'] <= cut and cond(z))
    mds = lambda key: M.mds(key, k, 0, cut)
    qo = lambda item: QO_VALS.get(item, (0, 0))[k - 1]
    kind = lambda P: PARTY_KIND[PARTY_NAMES[P - 1]]
    cash = (sum(ACC_OPEN.get(a[0], 0.0) for a in ACCS if co_i(a[1] or CO[0]) == k)
            + sum(z['net'] for z in M.zj if z['ok'] and z['co_i'] == k and z['ym'] <= cut)
            - sum(z['net'] for z in M.zj if z['ok'] and not z['chk'] and z['peer_co'] == k and z['type'] == '内部转账' and z['ym'] <= cut))
    pers = [acc_balance(M, a[0], cut) for a in ACCS if a[2] == '个人代付' and co_i(a[1] or CO[0]) == k]
    pp, pn = sum(x for x in pers if x > 0), sum(x for x in pers if x < 0)
    eq_dev = (sum(a['pay'] for a in M.gd if a['co_i'] == k and a['ok'] and a['vendor_i'] == 0 and OPEN_MI <= a['acq'] <= mi)
              + zt('资产购置', lambda z: z['party_i'] == 0)
              - sum(a['disp_amt'] for a in M.gd if a['co_i'] == k and a['ok'] and OPEN_MI <= a['di'] <= mi) + zt('资产处置'))
    dc = sum(z['net'] for z in M.zj if z['ok'] and z['chk'] and z['co_i'] == k and z['ym'] <= cut)
    si = qo('其他应付-社保公积金') + mds('wage_si') + zt('社保公积金')
    tax = qo('应交税费') + sum(mds(x) for x in ('vat_book', 'city', 'edu', 'edu2', 'stamp', 'cit', 'iit')) + zt('税费')
    o_pos = sum(o for h, o in ph.values() if o > 0)
    o_neg = sum(o for h, o in ph.values() if o < 0)
    f = {
        '货币资金': cash - pp - pn,
        '应收账款': sum(h for P, (h, o) in ph.items() if h > 0 and kind(P) in ('客户', '内部公司')),
        '预付账款': sum(h for P, (h, o) in ph.items() if h > 0 and kind(P) not in ('客户', '内部公司')),
        '其他应收款': o_pos + max(0.0, -eq_dev) + max(0.0, -dc) + pp,
        '存货': sum(x[3] for x in QK_ROWS if co_i(x[0] or CO[0]) == k) + sum(x['dv'] for x in M.ls if x['co'] == k and x['ym'] <= cut),
        '应交税费借方余额（留抵、多交）': max(0.0, -tax),
        '固定资产净值': sum(a['cost'] - acc_dep(a, mi) for a in M.gd if a['ok'] and a['co_i'] == k and a['acq'] <= mi < a['di']),
        '短期借款': qo('短期借款') + zt('借入') + zt('还款'),
        '应付账款': -sum(h for P, (h, o) in ph.items() if h < 0 and kind(P) != '客户'),
        '预收账款': -sum(h for P, (h, o) in ph.items() if h < 0 and kind(P) == '客户'),
        '应付职工薪酬': qo('应付职工薪酬') + mds('wage_net') + zt('发工资'),
        '应交税费': max(0.0, tax),
        '其他应付款': -o_neg + si + max(0.0, eq_dev) + max(0.0, dc) - pn,
        '实收资本': qo('实收资本') + zt('股东投入'),
        '　　其中：开账时（倒算）': open_re(k),
        '　　　　　开账以来累计利润': mds('net'),
        '　　　　　分红': zt('分红'),
    }
    f = {x: xr(y) for x, y in f.items()}
    f['资产合计'] = sum(f[x] for x in ('货币资金', '应收账款', '预付账款', '其他应收款', '存货', '应交税费借方余额（留抵、多交）', '固定资产净值'))
    f['负债合计'] = sum(f[x] for x in ('短期借款', '应付账款', '预收账款', '应付职工薪酬', '应交税费', '其他应付款'))
    f['未分配利润'] = f['　　其中：开账时（倒算）'] + f['　　　　　开账以来累计利润'] + f['　　　　　分红']
    f['所有者权益合计'] = f['实收资本'] + f['未分配利润']
    f['负债和所有者权益合计'] = f['负债合计'] + f['所有者权益合计']
    f['核对：资产－负债－权益（应为 0）'] = xr(f['资产合计'] - f['负债和所有者权益合计'])
    f['_ph'] = ph
    return f


def check_bs(wb, M, chk, tag):
    from rbase81 import BSH, ROWS
    v = lambda sh, ref_: wb[sh][ref_].value
    rows = ROWS['bs']
    B = {k: bs(M, k) for k in range(1, len(CO) + 1)}
    for line, rr in rows.items():
        want = [B[k][line] if k <= len(CO) else '' for k in range(1, 5)]
        want.append(sum(B[k][line] for k in B))
        chk(f'{tag} 资产负债表 {line.strip()}', [v(BSH, f'{c}{rr}') for c in 'BCDEF'], want)
    r0, r1 = ROWS['bs_pairs']
    side = lambda x, y: sum(h + o for P, (h, o) in B[x]['_ph'].items() if party_pco(PARTY_NAMES[P - 1]) == y)
    chk(f'{tag} 资产负债表 集团内部往来', [v(BSH, f'{c}{r0}') for c in 'ABCDG'],
        [f'{CO[0]} ↔ {CO[1]}', side(1, 2), side(2, 1), xr(side(1, 2) + side(2, 1)), ''])
    chk(f'{tag} 资产负债表 内部往来空行', [v(BSH, f'{c}{r0 + 1}') for c in 'ABCD'], ['', '', '', ''])
    return B


# ---------------------------------------------------------------------------- 库存表、盘点表、加工成本
def sel_co(M, k):
    return M.sel_k == 0 or k == M.sel_k


def kc_rows(M):
    out = []
    for ci_, name in enumerate(COALS, 1):
        base_q = sum(x[2] for x in QK_ROWS if pos(COALS, x[1]) == ci_ and sel_co(M, co_i(x[0] or CO[0])))
        base_v = sum(x[3] for x in QK_ROWS if pos(COALS, x[1]) == ci_ and sel_co(M, co_i(x[0] or CO[0])))
        L = [x for x in M.ls if x['coal'] == ci_ and sel_co(M, x['co'])]
        s = lambda key, cond: sum(x[key] for x in L if cond(x))
        cur = lambda types: (lambda x: x['ym'] == M.ym and x['typ'] in types)
        r = dict(name=name, kind=COAL_KIND[name], kcal=COAL_KCAL[name] or '')
        r['q_open'] = base_q + s('dq', lambda x: x['ym'] < M.ym)
        r['v_open'] = base_v + s('dv', lambda x: x['ym'] < M.ym)
        r['q_in'] = s('dq', cur(('采购入库', '内部入库', '调拨入')))
        r['v_in'] = s('dv', cur(('采购入库', '内部入库', '调拨入', '内倒运费')))
        r['q_pin'], r['v_pin'] = s('dq', cur(('加工产出',))), s('dv', cur(('加工产出',)))
        r['q_out'], r['v_out'] = -s('dq', cur(('销售出库', '调拨出'))), -s('dv', cur(('销售出库', '调拨出')))
        r['q_pout'], r['v_pout'] = -s('dq', cur(('加工投料',))), -s('dv', cur(('加工投料',)))
        r['q_diff'], r['v_diff'] = s('dq', cur(('盘点',))), s('dv', cur(('盘点',)))
        r['q_loss'], r['v_loss'] = -s('dq', cur(('损耗',))), -s('dv', cur(('损耗',)))
        r['q_end'], r['v_end'] = base_q + s('dq', lambda x: x['ym'] <= M.ym), base_v + s('dv', lambda x: x['ym'] <= M.ym)
        r['q_now'], r['v_now'] = base_q + s('dq', lambda x: True), base_v + s('dv', lambda x: True)
        r['act'] = (abs(r['q_open']) > 0.0005 or abs(r['v_open']) > 0.005 or abs(r['q_end']) > 0.0005 or abs(r['v_end']) > 0.005
                    or abs(r['q_now']) > 0.0005 or any(r[k] != 0 for k in ('q_in', 'q_out', 'q_pin', 'q_pout', 'q_diff', 'q_loss')))
        r['ci'] = ci_
        out.append(r)
    return out


def check_stock(wb, M, chk, tag):
    from rbase81 import KC, PDB, JGB, ROWS, D0
    v = lambda sh, ref_: wb[sh][ref_].value
    rows = [r for r in kc_rows(M) if r['act']]
    keys = ['name', 'kind', 'kcal', 'q_open', 'v_open', 'q_in', 'v_in', 'q_pin', 'v_pin', 'q_out', 'v_out', 'q_pout', 'v_pout', 'q_diff',
            'v_diff', 'q_loss', 'v_loss', 'q_end', 'v_end', None, 'q_now', 'v_now', None]
    got, want = [], []
    for i, r in enumerate(rows + [None]):
        rr = D0 + i
        got.append([v(KC, f'{CL(c)}{rr}') for c in range(1, 24)])
        if r is None:
            want.append([''] * 23)
            continue
        w = [r[k] if k else None for k in keys]
        w[19] = r['v_end'] / r['q_end'] if r['q_end'] > 0.0005 else ''
        w[22] = r['v_now'] / r['q_now'] if r['q_now'] > 0.0005 else ''
        want.append(w)
    chk(f'{tag} 库存表 每个煤种', got, want)
    tr = ROWS['kc_total']
    tot = [sum(r[k] for r in rows) for k in keys[3:19] + ['q_now', 'v_now']]
    chk(f'{tag} 库存表 合计', [v(KC, f'{c}{tr}') for c in 'DEFGHIJKLMNOPQRSUV'], tot)
    chk(f'{tag} 库存表 核对', [v(KC, f'R{tr + 1}'), v(KC, f'S{tr + 1}')], [0.0, 0.0])
    # 盘点表
    got, want = [], []
    if M.sel_k:
        for ci_, name in enumerate(COALS, 1):
            cnt = [x for x in M.ls if x['co'] == M.sel_k and x['coal'] == ci_ and x['ym'] == M.ym and x['typ'] == '盘点']
            last = cnt[-1] if cnt else None
            loss = -sum(x['dq'] for x in M.ls if x['co'] == M.sel_k and x['coal'] == ci_ and x['ym'] == M.ym and x['typ'] == '损耗')
            q_end = (opening(M.sel_k, ci_)[0] + sum(x['dq'] for x in M.ls if x['co'] == M.sel_k and x['coal'] == ci_ and x['ym'] <= M.ym))
            if not (last or abs(q_end) > 0.0005 or loss != 0):
                continue
            if last:
                st = '相符' if abs(last['dq']) < 0.0005 else ('盘盈' if last['dq'] > 0 else '盘亏')
                want.append([name, COAL_KIND[name], last['date'], last['qb'], last['dq0'], last['dq'], last['uc'], last['dv'], loss, q_end, st])
            else:
                want.append([name, COAL_KIND[name], '', '', '', '', '', '', loss, q_end, '没盘点'])
    want.append([''] * 11)
    for i in range(len(want)):
        got.append([v(PDB, f'{CL(c)}{D0 + i}') for c in range(1, 12)])
    chk(f'{tag} 盘点表', got, want)
    tr = ROWS['pd_total']
    nz = lambda x: x if num(x) else 0.0
    chk(f'{tag} 盘点表 合计', [v(PDB, f'{c}{tr}') for c in 'FHI'], [sum(nz(w[5]) for w in want), sum(nz(w[7]) for w in want),
                                                                  sum(nz(w[8]) for w in want)])
    # 加工成本 ①
    keys = ['pj_cash', 'pj_acc', 'pj_wage', 'pj_dep', 'pj', 'pj_base', 'pj_alloc', 'pj_left']
    vals = [M.mds(k, M.sel_k, M.ym, M.ym) for k in keys]
    chk(f'{tag} 加工成本 本月加工费用', [v(JGB, f'B{6 + i}') for i in range(8)] + [v(JGB, 'B14')],
        vals + [vals[4] / vals[5] if vals[5] else 0.0])
    # ② 加工单
    r0, tr = ROWS['jg_list']
    lst = [j for j in M.jg if j['ok'] and j['ym'] == M.ym and sel_co(M, j['co_i'])]
    got, want = [], []
    for i, j in enumerate(lst + [None]):
        got.append([v(JGB, f'{CL(c)}{r0 + i}') for c in range(1, 17)])
        if j is None:
            want.append([''] * 16)
            continue
        L = [x for x in M.ls if x['src'] == 2 and x['srow'] == j['j']]
        in_cost = -sum(x['dv'] for x in L if x['typ'] == '加工投料')
        pool = sum(x['inv'] for x in M.mv if x['src'] == 2 and x['srow'] == j['j'])
        v1 = sum(x['dv'] for x in L if x['slot'] == 4)
        v2 = sum(x['dv'] for x in L if x['slot'] == 5)
        q1, q2 = N(j['q1']), (N(j['q2']) if j['o2_i'] > 0 else 0.0)
        txt = ''.join(f'{j[f"i{k}_u"]} {fmt_hash(j[f"iq{k}_u"])}吨 ' for k in (1, 2, 3) if j[f'iq{k}_u'] > 0)
        want.append([j['date'], j['no'] or '', j['kind'] or '', j['o1'] or '', q1, v1 / q1 if q1 else '', j.get('o2') or '',
                     q2 if q2 else '', v2 / q2 if q2 else '', txt, j['in_q'], in_cost, pool, v1 + v2, j['loss_q'], j.get('proj') or ''])
    chk(f'{tag} 加工成本 加工单', got, want)
    nz = lambda x: x if num(x) else 0.0
    chk(f'{tag} 加工成本 加工单合计', [v(JGB, f'{c}{tr}') for c in 'EHKLMNO'],
        [sum(nz(w[k]) for w in want) for k in (4, 7, 10, 11, 12, 13, 14)])
    # ③ 实际配比
    r3 = ROWS['jg_ratio']
    rows3 = []
    for ci_, name in enumerate(COALS, 1):
        L = [x for x in M.ls if x['coal'] == ci_ and sel_co(M, x['co']) and x['ym'] == M.ym]
        used = -sum(x['dq'] for x in L if x['typ'] == '加工投料')
        diff = sum(x['dq'] for x in L if x['typ'] == '盘点')
        if used > 0:
            rows3.append([name, used, diff, max(0.0, used - min(0.0, diff))])
    su, se = sum(r[1] for r in rows3), sum(r[3] for r in rows3)
    want = [r + [r[1] / su, r[3] / se, f'盘亏 {fmt_hash(-r[2])} 吨，可能是加工多用了（也可能是损耗）' if r[2] < 0 else ''] for r in rows3]
    want.append([''] * 7)
    got = [[v(JGB, f'{CL(c)}{r3 + i}') for c in range(1, 8)] for i in range(len(want))]
    chk(f'{tag} 加工成本 实际配比', got, want)


def fmt_hash(x):
    """TEXT(x,"0.##")"""
    s = f'{xr(x, 2):.2f}'.rstrip('0')
    return s


# ---------------------------------------------------------------------------- 销售汇总、采购汇总、运费汇总
def credit_u(name):
    if PARTY_KIND.get(name) != '客户':
        return 0.0
    return float(CREDIT.get(name, 3500000))


def date_or_blank(dates):
    return max(dates) if dates else ''


def summaries(M, B):
    """rows of 销售汇总 / 采购汇总 / 运费汇总 (each a list of dicts in 往来单位 order)"""
    yr = lambda ym: M.y0 <= ym <= M.ym
    h_sel = lambda P: (B[M.sel_k]['_ph'][P][0] if M.sel_k else sum(B[k]['_ph'][P][0] for k in B))
    rbs = [r for r in M.rb if r['ok'] and sel_co(M, r['co_i'])]
    zjs = [z for z in M.zj if z['ok'] and sel_co(M, z['co_i'])]
    xs, cg, yf = [], [], []
    for P, name in enumerate(PARTY_NAMES, 1):
        kind = PARTY_KIND[name]
        pco = party_pco(name)
        qw = [q for q in QW_ROWS if q[1] == name and sel_co(M, co_i(q[0] or CO[0]))]
        # 销售
        R_ = [r for r in rbs if r['cus_i'] == P]
        d = dict(name=name)
        d['trips'] = sum(1 for r in R_ if r['type'] in ('销售', '直发') and yr(r['ym']))
        d['qty'] = sum(r['sq_u'] for r in R_ if r['type'] in ('销售', '直发') and yr(r['ym']))
        d['gross'] = sum(r['s_gross'] for r in R_ if r['type'] in ('销售', '直发', '销售调价') and yr(r['ym']))
        d['net'] = sum(r['s_net'] for r in R_ if r['type'] in ('销售', '直发', '销售调价') and yr(r['ym']))
        d['gp'] = sum(r['gp_v'] for r in M.rb if r['cus_i'] == P and sel_co(M, r['co_i']) and r['co_i'] > 0 and yr(r['ym']))
        d['recv'] = -sum(z['net'] for z in zjs if z['party_i'] == P and z['type'] == '收款' and not z['chk'] and yr(z['ym']))
        d['bal'] = h_sel(P)
        d['credit'] = credit_u(name)
        xx = [x for x in M.xx if x['ok'] and x['party_i'] == P and sel_co(M, x['co_i'])]
        d['inv_y'] = sum(x['total'] for x in xx if yr(x['ym']))
        alli = sum(x['total'] for x in xx if x['ym'] <= M.ym)
        d['unbilled'] = sum(r['s_gross'] for r in R_ if r['ym'] <= M.ym) - alli
        allr = sum(z['net'] for z in zjs if z['party_i'] == P and z['type'] == '收款' and not z['chk'] and z['ym'] <= M.ym)
        d['book'] = sum(N(q[2]) - N(q[3]) for q in qw) + alli - allr
        d['last1'] = date_or_blank([r['date'] for r in R_ if r['ym'] <= M.ym])
        d['last2'] = date_or_blank([z['date'] for z in zjs if z['party_i'] == P and z['type'] == '收款' and z['ym'] <= M.ym])
        if (kind in ('客户', '内部公司') or d['trips'] > 0) and (d['trips'] > 0 or abs(d['bal']) > 0.005 or d['recv'] != 0 or d['inv_y'] != 0):
            xs.append(d)
        # 采购
        S_ = [r for r in rbs if r['sup_i'] == P]
        IC = [r for r in M.rb if pco and r['ok'] and r['co_i'] == pco and r['to_i'] > 0 and sel_co(M, r['to_i'])]
        d = dict(name=name)
        d['trips'] = (sum(1 for r in S_ if r['type'] in ('采购', '直发') and yr(r['ym'])) + sum(1 for r in IC if r['in2_q'] > 0 and yr(r['ym'])))
        d['qty'] = sum(r['bq_u'] for r in S_ if r['type'] in ('采购', '直发') and yr(r['ym'])) + sum(r['in2_q'] for r in IC if yr(r['ym']))
        d['gross'] = (sum(r['b_gross'] for r in S_ if r['type'] in ('采购', '直发', '采购调价') and yr(r['ym']))
                      + sum(r['s_gross'] for r in IC if yr(r['ym'])))
        d['net'] = (sum(r['b_net'] for r in S_ if r['type'] in ('采购', '直发', '采购调价') and yr(r['ym']))
                    + sum(r['s_net'] for r in IC if yr(r['ym'])))
        d['paid'] = -sum(z['net'] for z in zjs if z['party_i'] == P and z['type'] == '付款' and not z['chk'] and yr(z['ym']))
        d['bal'] = -h_sel(P)
        jx = [x for x in M.jx if x['ok'] and x['party_i'] == P and sel_co(M, x['co_i'])]
        d['inv_y'] = sum(x['total'] for x in jx if yr(x['ym']))
        alli = sum(x['total'] for x in jx if x['ym'] <= M.ym)
        allg = sum(r['b_gross'] for r in S_ if r['ym'] <= M.ym) + sum(r['s_gross'] for r in IC if r['ym'] <= M.ym)
        allp = -sum(z['net'] for z in zjs if z['party_i'] == P and z['type'] == '付款' and not z['chk'] and z['ym'] <= M.ym)
        d['unbilled'] = allg - alli
        d['book'] = sum(N(q[3]) - N(q[2]) for q in qw) + alli - allp
        d['last1'] = date_or_blank([r['date'] for r in S_ if r['ym'] <= M.ym])
        d['last2'] = date_or_blank([z['date'] for z in zjs if z['party_i'] == P and z['type'] == '付款' and z['ym'] <= M.ym])
        if kind not in ('客户', '承运商') and (d['trips'] > 0 or abs(d['bal']) > 0.005 or d['paid'] != 0 or d['inv_y'] != 0):
            cg.append(d)
        # 运费
        C_ = [r for r in rbs if r['car_i'] == P]
        d = dict(name=name)
        d['trips'] = sum(1 for r in C_ if r['f_drv'] != 0 and yr(r['ym']))
        for k_, col in (('fq', 'fq_u'), ('drv', 'f_drv'), ('gross', 'f_gross'), ('vat', 'f_vat')):
            d[k_] = sum(r[col] for r in C_ if yr(r['ym']))
        d['paid'] = -sum(z['net'] for z in zjs if z['party_i'] == P and z['type'] == '付款' and not z['chk'] and yr(z['ym']))
        d['bal'] = -h_sel(P)
        d['inv_y'] = sum(x['total'] for x in jx if yr(x['ym']))
        d['unbilled'] = sum(r['f_gross'] for r in C_ if r['ym'] <= M.ym) - sum(x['total'] for x in jx if x['ym'] <= M.ym)
        d['last1'] = date_or_blank([r['date'] for r in C_ if r['ym'] <= M.ym])
        if (kind == '承运商' or d['trips'] > 0) and (d['trips'] > 0 or abs(d['bal']) > 0.005 or d['paid'] != 0):
            yf.append(d)
    return xs, cg, yf


def check_summaries(wb, M, chk, tag, B):
    from rbase81 import XSH, CGH, YFH, ROWS, D0
    v = lambda sh, ref_: wb[sh][ref_].value
    xs, cg, yf = summaries(M, B)
    for sheet, rows, cols, mode in (
            (XSH, xs, ['name', 'trips', 'qty', 'gross', 'net', 'gp', 'gpt', 'recv', 'bal', 'credit', 'alert', 'inv_y', 'unbilled', 'book', 'last1',
                       'last2'], 'xs'),
            (CGH, cg, ['name', 'trips', 'qty', 'gross', 'net', 'paid', 'bal', 'inv_y', 'unbilled', 'book', 'last1', 'last2'], 'cg'),
            (YFH, yf, ['name', 'trips', 'fq', 'drv', 'gross', 'vat', 'paid', 'bal', 'inv_y', 'unbilled', 'last1'], 'yf')):
        want = []
        for d in rows:
            d = dict(d)
            if mode == 'xs':
                d['gpt'] = d['gp'] / d['qty'] if d['qty'] else ''
                c_, b_ = d['credit'], d['bal']
                d['alert'] = '超额度' if c_ > 0 and b_ > c_ else ('快到额度' if c_ > 0 and b_ > 0.8 * c_ else '')
            want.append([d[k] for k in cols])
        want.append([''] * len(cols))
        got = [[v(sheet, f'{CL(c)}{D0 + i}') for c in range(1, len(cols) + 1)] for i in range(len(want))]
        chk(f'{tag} {sheet} 每个单位', got, want)
        tr = ROWS[f'{mode}_total']
        tot_cols = [i for i, k in enumerate(cols) if k not in ('name', 'credit', 'alert', 'gpt', 'last1', 'last2')]
        chk(f'{tag} {sheet} 合计', [v(sheet, f'{CL(i + 1)}{tr}') for i in tot_cols], [sum(d[cols[i]] for d in rows) for i in tot_cols])
    return xs


# ---------------------------------------------------------------------------- 往来对账
UNITS = '零壹贰叁肆伍陆柒捌玖'


def cn_int(n):
    """TEXT(n,"[DBNum2][$-804]0")"""
    if n == 0:
        return '零'
    digits = str(n)
    L = len(digits)
    out, zero = '', False
    for i, ch in enumerate(digits):
        d, p = int(ch), L - 1 - i
        unit = ['', '拾', '佰', '仟'][p % 4]
        big = ['', '万', '亿', '万'][p // 4] if p % 4 == 0 else ''
        if d == 0:
            zero = True
            if big and int(digits[max(0, i - 3):i + 1]) > 0:
                out += big
        else:
            if zero and out:
                out += '零'
            zero = False
            out += UNITS[d] + unit + big
    return out


def rmb(x):
    x = xr(x)
    if x == 0:
        return '零元整'
    a = abs(x)
    c = int(round(a * 100))
    yuan, jiao, fen = int(a), c % 100 // 10, c % 10
    s = ('负' if x < 0 else '') + (cn_int(yuan) + '元' if yuan > 0 else '')
    if jiao == 0 and fen == 0:
        return s + '整'
    s += ('零' if yuan > 0 else '') if jiao == 0 else UNITS[jiao] + '角'
    return s + ('整' if fen == 0 else UNITS[fen] + '分')


def check_dz(wb, M, chk, tag, view):
    from rbase81 import DZ, ROWS
    v = lambda sh, ref_: wb[sh][ref_].value
    pname, cname, a, b = view['dz']
    P = pos(PARTY_NAMES, pname)
    K = co_i(cname) if cname else (M.sel_k or 1)
    PC = party_pco(pname)
    a = a or D(M.y, 1, 1)
    b = b or (D(M.y + (M.m == 12), M.m % 12 + 1, 1) - dt.timedelta(days=1))

    def bal(test):
        h = sum(N(q[2]) - N(q[3]) for q in QW_ROWS if q[1] == pname and co_i(q[0] or CO[0]) == K)
        for r in M.rb:
            if r['ok'] and test(r['date']):
                if r['co_i'] == K:
                    h += (r['s_gross'] if r['cus_i'] == P else 0) - (r['b_gross'] if r['sup_i'] == P else 0) - (r['f_gross'] if r['car_i'] == P else 0)
                if PC and r['co_i'] == PC and r['to_i'] == K:
                    h -= r['s_gross']
        h -= sum(z['net'] for z in M.zj if z['ok'] and not z['chk'] and z['co_i'] == K and z['party_i'] == P and z['type'] in ('收款', '付款', '资产购置')
                 and test(z['date']))
        h += sum((f['total'] if f['type'] == '收入' else -f['total']) for f in M.fy if f['ok'] and f['co_i'] == K and f['party_i'] == P
                 and test(f['date']))
        h -= sum(x['pay'] for x in M.gd if x['ok'] and x['co_i'] == K and x['vendor_i'] == P and x['acq'] >= OPEN_MI and test(x['buy']))
        return xr(h)
    rows = ROWS['dz']
    chk(f'{tag} 往来对账 期初', v(DZ, 'J6'), bal(lambda d: isinstance(d, D) and d < a))
    trips = []
    for r in M.rb:
        if not (r['ok'] and isinstance(r['date'], D) and a <= r['date'] <= b):
            continue
        own = r['co_i'] == K
        kd = ((1 if own and r['cus_i'] == P else 0) + (2 if own and r['sup_i'] == P else 0) + (4 if own and r['car_i'] == P and r['f_gross'] != 0 else 0)
              + (8 if PC and r['co_i'] == PC and r['to_i'] == K else 0))
        if not kd:
            continue
        eff = (r['s_gross'] if kd % 2 else 0) - (r['b_gross'] if kd // 2 % 2 else 0) - (r['f_gross'] if kd // 4 % 2 else 0) - (r['s_gross'] if kd >= 8 else 0)
        if kd >= 8:
            what, qty, price = '卖给我们', r['sq_u'], N(r['sp'])
        elif kd % 2:
            what, qty, price = r['type'] + '（卖给对方）', r['sq_u'], N(r['sp'])
        elif kd // 2 % 2:
            what, qty, price = r['type'] + '（向对方买）', r['bq_u'], N(r['bp'])
        else:
            what, qty, price = '运费', r['fq_u'], N(r['fp'])
        if kd % 2 or kd >= 8:
            qty, price = r['sq_u'], N(r['sp'])
        trips.append([r['date'], r['no'] or '', r['truck'] or '', r['coal'] or '', what, qty, price, eff, r['bd'] or '', r['ht'] or ''])
    t2 = rows['trips']
    want = trips[:200] + ([[''] * 10] if len(trips) < 200 else [])
    got = [[v(DZ, f'{CL(c)}{10 + i}') for c in range(1, 11)] for i in range(len(want))]
    chk(f'{tag} 往来对账 车次 {pname}', got, want)
    chk(f'{tag} 往来对账 车次合计', [v(DZ, f'F{t2}'), v(DZ, f'H{t2}')], [sum(x[5] for x in trips[:200]), sum(x[7] for x in trips)])
    cash = [z for z in M.zj if z['ok'] and not z['chk'] and z['co_i'] == K and z['party_i'] == P and z['type'] in ('收款', '付款', '资产购置')
            and a <= z['date'] <= b]
    r3 = t2 + 2
    want = [[z['date'], z['acct'], z['cat'] or '', z['memo'] or '', '', z['inc'] if N(z['inc']) else '', z['out'] if N(z['out']) else '', -z['net'],
             z['att'] or ''] for z in cash[:60]] + ([[''] * 9] if len(cash) < 60 else [])
    got = [[v(DZ, f'{CL(c)}{r3 + 2 + i}') for c in range(1, 10)] for i in range(len(want))]
    chk(f'{tag} 往来对账 收付款', got, want)
    chk(f'{tag} 往来对账 收付款合计', v(DZ, f'H{rows["cash"]}'), -sum(z['net'] for z in cash))
    fys = [f for f in M.fy if f['ok'] and f['co_i'] == K and f['party_i'] == P and a <= f['date'] <= b]
    dev = -sum(x['pay'] for x in M.gd if x['ok'] and x['co_i'] == K and x['vendor_i'] == P and x['acq'] >= OPEN_MI and a <= x['buy'] <= b)
    chk(f'{tag} 往来对账 费用设备款', [v(DZ, f'H{rows["other"] - 1}'), v(DZ, f'H{rows["other"]}')],
        [dev, sum((f['total'] if f['type'] == '收入' else -f['total']) for f in fys) + dev])
    end = bal(lambda d: isinstance(d, D) and d < a) + sum(x[7] for x in trips) - sum(z['net'] for z in cash) + \
        sum((f['total'] if f['type'] == '收入' else -f['total']) for f in fys) + dev
    e = rows['end']
    chk(f'{tag} 往来对账 期末', [v(DZ, f'J{e}'), v(DZ, f'J{e + 1}'), v(DZ, f'J{e + 2}')],
        [end, bal(lambda d: isinstance(d, D) and d <= b), 0.0])
    chk(f'{tag} 往来对账 大写', [v(DZ, f'A{e + 3}'), v(DZ, f'A{e + 4}')],
        ['期末余额大写：人民币' + rmb(end), '以上余额为贵方尚欠我方款项，请核对后盖章确认。' if xr(end) >= 0 else '以上余额为我方尚欠贵方款项，请核对后盖章确认。'])
    co_full = CO_ROWS[K - 1][1]
    chk(f'{tag} 往来对账 抬头', v(DZ, 'A4'), f'{pname}　与　{co_full}（{CO[K - 1]}）　对账期间：{a.isoformat()} ～ {b.isoformat()}')


# ---------------------------------------------------------------------------- 资金报表、费用分析
def check_cash(wb, M, chk, tag):
    from rbase81 import ZJB, FYF, ROWS, D0
    v = lambda sh, ref_: wb[sh][ref_].value
    want = []
    for a, co, typ in ACCS:
        co = co or CO[0]
        if M.sel_k and co_i(co) != M.sel_k:
            continue
        i = pos(ACC_NAMES, a)
        Z = [z for z in M.zj if z['acct_i'] == i]
        P_ = [z for z in M.zj if z['peer_i'] == i and z['type'] == '内部转账']
        m0 = ACC_OPEN.get(a, 0.0) + sum(z['net'] for z in Z if z['ym'] < M.ym) + sum(N(z['out']) - N(z['inc']) for z in P_ if z['ym'] < M.ym)
        cur = lambda L, tr: [z for z in L if z['ym'] == M.ym and ((z['type'] == '内部转账') == tr)]
        inc = sum(N(z['inc']) for z in cur(Z, False))
        out = sum(N(z['out']) for z in cur(Z, False))
        tin = sum(N(z['inc']) for z in cur(Z, True)) + sum(N(z['out']) for z in cur(P_, True))
        tout = sum(N(z['out']) for z in cur(Z, True)) + sum(N(z['inc']) for z in cur(P_, True))
        yr = [z for z in Z if M.y0 <= z['ym'] <= M.ym and z['type'] != '内部转账']
        want.append([a, co, typ, m0, inc, out, tin, tout, m0 + inc - out + tin - tout, sum(N(z['inc']) for z in yr), sum(N(z['out']) for z in yr)])
    n_acc = ACC1 - ACC0 + 1
    full = want + [[''] * 11] * (n_acc - len(want))
    got = [[v(ZJB, f'{CL(c)}{D0 + i}') for c in range(1, 12)] for i in range(n_acc)]
    chk(f'{tag} 资金报表 账户', got, full)
    chk(f'{tag} 资金报表 合计', [v(ZJB, f'{c}{ROWS["zjb_total"]}') for c in 'DEFGHIJK'], [sum(w[i] for w in want) for i in range(3, 11)])
    for w in want:
        if M.ym == max(GRID[:5]):
            chk(f'{tag} 资金报表 月底＝资金台帐最后余额 {w[0]}', w[8], M.acc_end.get(w[0], ACC_OPEN.get(w[0], 0.0)))
    rows = []
    for c in CATS:
        ci_ = pos(CAT_NAMES, c[0])
        Z = [z for z in M.zj if z['ok'] and z['cat_i'] == ci_ and sel_co(M, z['co_i']) and z['co_i'] > 0]
        vals = [sum(N(z['inc']) for z in Z if z['ym'] == M.ym), sum(N(z['out']) for z in Z if z['ym'] == M.ym),
                sum(N(z['inc']) for z in Z if M.y0 <= z['ym'] <= M.ym), sum(N(z['out']) for z in Z if M.y0 <= z['ym'] <= M.ym)]
        if any(x != 0 for x in vals):
            rows.append([c[0], cat_type(c[0]), ''] + vals)
    rows.append([''] * 7)
    r0 = ROWS['zjb_cat']
    got = [[v(ZJB, f'{CL(c)}{r0 + i}') for c in range(1, 8)] for i in range(len(rows))]
    chk(f'{tag} 资金报表 按类别', got, rows)
    # 费用分析
    rows = []
    for c in CATS:
        t = cat_type(c[0])
        if t not in ('费用', '进货费用', '加工费用'):
            continue
        ci_ = pos(CAT_NAMES, c[0])

        def amt(ym, ci_=ci_):
            return (-sum(z['net'] for z in M.zj if z['ok'] and not z['chk'] and z['cat_i'] == ci_ and sel_co(M, z['co_i']) and z['co_i'] > 0
                         and z['ym'] == ym)
                    + sum(N(f['amt']) for f in M.fy if f['ok'] and f['cat_i'] == ci_ and sel_co(M, f['co_i']) and f['ym'] == ym))
        ms = [amt(M.y * 100 + mm) if mm <= M.m else 0.0 for mm in range(1, 13)]
        if any(x != 0 for x in ms):
            rows.append([c[0], t, cat_grp(c[0])] + ms)
    for post, grp in (('加工', '加工费用'), ('管理', '管理费用'), ('销售', '销售费用')):
        ms = [sum(w['gross'] + N(w['co_si']) for w in M.gz if w['ok'] and sel_co(M, w['co_i']) and w['ym_u'] == M.y * 100 + mm and w['post'] == post)
              if mm <= M.m else 0.0 for mm in range(1, 13)]
        if any(x != 0 for x in ms):
            rows.append([f'工资（{post}）', '工资', grp] + ms)
    for post, grp in (('加工', '加工费用'), ('管理', '管理费用'), ('销售', '销售费用')):
        ms = [sum(M.dep(k, M.y * 100 + mm, post) for k in range(1, len(CO) + 1) if sel_co(M, k)) if mm <= M.m and M.y * 100 + mm in GRID else 0.0
              for mm in range(1, 13)]
        if any(x != 0 for x in ms):
            rows.append([f'设备折旧（{post}）', '折旧', grp] + ms)
    want = [r[:3] + [r[3 + mm] if mm < M.m else '' for mm in range(12)] + [sum(r[3:]), r[2 + M.m]] for r in rows]
    want.append([''] * 17)
    got = [[v(FYF, f'{CL(c)}{D0 + i}') for c in range(1, 18)] for i in range(len(want))]
    chk(f'{tag} 费用分析', got, want)
    n_cat = LB1 - R0 + 1
    extra = [f'工资（{p}）' for p in ('加工', '管理', '销售')] + [f'设备折旧（{p}）' for p in ('加工', '管理', '销售')]
    idx_of = lambda name: pos(CAT_NAMES, name) if name in CAT_NAMES else n_cat + extra.index(name) + 1
    M.fy_month = sorted([(r[2 + M.m], r[0], sum(r[3:])) for r in rows if r[2 + M.m] > 0.005], key=lambda x: -(x[0] + idx_of(x[1]) * 1e-9))


# ---------------------------------------------------------------------------- 税费
def tax_val(M, key, lo, hi):
    if key == 'micro' and not M.sel_k:
        return ''
    if key == 'cr_prev':
        return M.mds('cr_prev', M.sel_k, lo, lo)
    if key in ('cr_end', 'ytd_pbt', 'micro', 'ytd_tax'):
        return M.mds(key, M.sel_k, hi, hi)
    return M.mds(key, M.sel_k, lo, hi)


def check_tax(wb, M, chk, tag):
    from rbase81 import SF, SFH, ROWS
    from report81c import SF_LINES, SFH_LINES
    v = lambda sh, ref_: wb[sh][ref_].value
    rows = ROWS['sf']
    for label, key, kind in SF_LINES:
        if not key:
            continue
        want = [tax_val(M, key, M.ym, M.ym)]
        got = [v(SF, f'B{rows[label]}')]
        if key not in ('cr_prev', 'cr_end', 'ytd_pbt', 'micro', 'ytd_tax'):
            want.append(tax_val(M, key, M.y0, M.ym))
            got.append(v(SF, f'C{rows[label]}'))
        chk(f'{tag} 税费试算 {label.strip()}', got, want)
    due = ['vat_pay', 'city', 'edu', 'edu2', 'stamp', 'cit_q', 'iit']
    chk(f'{tag} 税费试算 应交合计', [v(SF, f'B{rows["due"]}'), v(SF, f'C{rows["due"]}')],
        [sum(tax_val(M, k, M.ym, M.ym) for k in due), sum(tax_val(M, k, M.y0, M.ym) for k in due)])
    p0, p1 = rows['paid']
    for i in range(6):
        chk(f'{tag} 税费试算 已交 {i}', [v(SF, f'B{p0 + i}'), v(SF, f'C{p0 + i}')],
            [M.mds(f'paid_{i}', M.sel_k, M.ym, M.ym), M.mds(f'paid_{i}', M.sel_k, M.y0, M.ym)])
    rbs = [r for r in M.rb if r['ok'] and r['ym'] == M.ym]
    cmp_ = [sum(r['s_tax'] for r in rbs if sel_co(M, r['co_i']) and r['co_i'] > 0), M.mds('vat_out_inv', M.sel_k, M.ym, M.ym),
            sum(r['b_tax'] + r['f_vat'] for r in rbs if sel_co(M, r['co_i']) and r['co_i'] > 0)
            + sum(r['s_tax'] for r in rbs if r['to_i'] > 0 and sel_co(M, r['to_i'])), M.mds('vat_in', M.sel_k, M.ym, M.ym)]
    chk(f'{tag} 税费试算 车次和发票', [v(SF, f'B{p1 + 3 + i}') for i in range(4)], cmp_)
    rows = ROWS['sfh']
    for label, key in SFH_LINES:
        ms = [tax_val(M, key, M.y * 100 + mm, M.y * 100 + mm) if mm <= M.m else '' for mm in range(1, 13)]
        want = ms + ([sum(x for x in ms if x != '')] if key != 'cr_end' else [''])
        chk(f'{tag} 税费汇总 {label}', [v(SFH, f'{CL(1 + mm)}{rows[label]}') for mm in range(1, 14)], want)
    dl = ['应交增值税', '城市维护建设税', '教育费附加', '地方教育附加', '印花税', '企业所得税（季度预缴）', '代扣个人所得税']
    keyof = dict(SFH_LINES)
    due_m = [sum(tax_val(M, keyof[x], M.y * 100 + mm, M.y * 100 + mm) for x in dl) if mm <= M.m else 0.0 for mm in range(1, 13)]
    paid_m = [sum(M.mds(f'paid_{i}', M.sel_k, M.y * 100 + mm, M.y * 100 + mm) for i in range(6)) if mm <= M.m else '' for mm in range(1, 13)]
    chk(f'{tag} 税费汇总 应交已交差额',
        [[v(SFH, f'{CL(1 + mm)}{rows[x]}') for mm in range(1, 14)] for x in ('due', 'paid', 'diff')],
        [due_m + [sum(due_m)], paid_m + [sum(x for x in paid_m if x != '')],
         [due_m[i] - (paid_m[i] if paid_m[i] != '' else 0.0) for i in range(12)] + [sum(due_m) - sum(x for x in paid_m if x != '')]])


# ---------------------------------------------------------------------------- 合同执行、业务查询、合作项目
def check_misc(wb, M, chk, tag, view):
    from rbase81 import HTZ, CXQ, HZB, ROWS, D0
    v = lambda sh, ref_: wb[sh][ref_].value
    mend = D(M.y + (M.m == 12), M.m % 12 + 1, 1) - dt.timedelta(days=1)
    want = []
    for h in HT_ROWS:
        no, co, kind, party, coal, sign, start, end, qty, price, amt, tax, quality, settle, att, note = h
        R_ = [r for r in M.rb if r['ok'] and r['ht'] == no]
        col = {'采购': ('bq_u', 'b_gross'), '销售': ('sq_u', 's_gross'), '运输': ('fq_u', 'f_gross')}.get(kind)
        q_ = sum(r[col[0]] for r in R_) if col else 0.0
        a_ = sum(r[col[1]] for r in R_) if col else 0.0
        amt_u = amt if num(amt) else xr(N(qty) * N(price))
        inv = sum(x['total'] for x in M.jx + M.xx if x['ok'] and x['ht'] == no)
        paid = abs(sum(z['net'] for z in M.zj if z['ok'] and z['ref'] == no))
        H = N(qty)
        rate = q_ / H if H > 0 else (a_ / amt_u if amt_u > 0 else '')
        left = H - q_ if H > 0 else ''
        st = '超过合同数量' if H > 0 and q_ > H * 1.0001 else ('到期还没执行完' if end < mend and left != '' and left > 0.0005 else '')
        want.append([no, co, kind, party, coal or '', sign, end, H, amt_u, len(R_), q_, a_, rate, left, inv, paid, st, '打开' if att else ''])
    want.append([''] * 18)
    got = [[v(HTZ, f'{CL(c)}{D0 + i}') for c in range(1, 19)] for i in range(len(want))]
    chk(f'{tag} 合同执行', got, want)
    # 业务查询
    q = view['cx']
    trips = [r for r in M.rb if q in (r['no'], r['ht'], r['bd'], r['truck'])]
    first_ht = (trips[0]['ht'] or '') if trips else ''
    sec = ROWS['cxq']
    want = [[r['date'], r['no'] or '', r['type'], r['co_u'], r['coal'] or '', r['sup'] or '', r['cus'] or '', r['truck'] or '', r['ht'] or '',
             r['bd'] or '', r['b_gross'], r['s_gross'], r['gp_v'], '打开' if r['att'] else ''] for r in trips[:40]]
    want.append([''] * 14)
    got = [[v(CXQ, f'{CL(c)}{sec["cxa"] + i}') for c in range(1, 15)] for i in range(len(want))]
    chk(f'{tag} 业务查询 车次 {q}', got, want)
    chk(f'{tag} 业务查询 车次条数', v(CXQ, f'A{sec["cxa"] - 2}'), f' ① 车次（日报明细）（{len(trips)} 条）')
    hts = [h for h in HT_ROWS if h[0] == q or (first_ht and h[0] == first_ht)]
    want = [[h[0], h[1], h[2], h[3], h[4] or '', N(h[8]), h[10] if num(h[10]) else xr(N(h[8]) * N(h[9])), h[7], h[12] or '', '打开' if h[14] else '']
            for h in hts] + [[''] * 10]
    got = [[v(CXQ, f'{CL(c)}{sec["cxb"] + i}') for c in range(1, 11)] for i in range(len(want))]
    chk(f'{tag} 业务查询 合同', got, want)
    for pre, rows in (('cxc', M.jx), ('cxd', M.xx)):
        L = [x for x in rows if q in (x['no'], x['ht'], x['ref']) or (first_ht and x['ht'] == first_ht)]
        want = [[x['no'], D(1899, 12, 30) + dt.timedelta(days=x['date_u']), x['party'], x['co'], x['goods'] or '', N(x['qty']), x['amt'], x['tax'],
                 x['total'], '打开' if x['att'] else ''] for x in L[:10]] + ([[''] * 10] if len(L) < 10 else [])
        got = [[v(CXQ, f'{CL(c)}{sec[pre] + i}') for c in range(1, 11)] for i in range(len(want))]
        chk(f'{tag} 业务查询 发票 {pre}', got, want)
    L = [z for z in M.zj if q == z['ref'] or (first_ht and z['ref'] == first_ht)]
    want = [[z['date'], z['acct'], z['cat'] or '', z['party'] or '', z['memo'] or '', N(z['inc']), N(z['out']), '打开' if z['att'] else '']
            for z in L[:15]] + ([[''] * 8] if len(L) < 15 else [])
    got = [[v(CXQ, f'{CL(c)}{sec["cxe"] + i}') for c in range(1, 9)] for i in range(len(want))]
    chk(f'{tag} 业务查询 收付款', got, want)
    # 合作项目
    yr = lambda ym: M.y0 <= ym <= M.ym
    want = []
    for p in M.hz:
        pj = lambda key, cond: sum(M.pj[(p['p'], ym)][key] for ym in GRID if cond(ym))
        h = pj('gp_all' if p['scope'] == 2 else 'gp_own', yr)
        e = pj('exp_all' if p['scope'] == 2 else 'exp_own', yr)
        inv_ = sum(z['net'] for z in M.zj if z['ok'] and not z['chk'] and z['proj_i'] == p['p'] and z['type'] == '合作人投入' and z['ym'] <= M.ym)
        back = -sum(z['net'] for z in M.zj if z['ok'] and not z['chk'] and z['proj_i'] == p['p'] and z['type'] == '合作人退回' and z['ym'] <= M.ym)
        cum_share = pj('share', lambda ym: ym <= M.ym)
        want.append([p['name'], p['partner'], CO[p['co_i'] - 1], '全链条' if p['scope'] == 2 else '母公司段', p['share'],
                     sum(r['bq_u'] for r in M.rb if r['ok'] and r['proj_i'] == p['p'] and yr(r['ym'])),
                     sum(r['sq_u'] for r in M.rb if r['ok'] and r['proj_i'] == p['p'] and yr(r['ym']) and r['to_i'] == 0),
                     h, e, pj('profit', yr), pj('share', yr), pj('profit', lambda ym: ym <= M.ym), cum_share, inv_, back, inv_ + cum_share - back])
    want.append([''] * 16)
    got = [[v(HZB, f'{CL(c)}{D0 + i}') for c in range(1, 17)] for i in range(len(want))]
    chk(f'{tag} 合作项目', got, want)
    tr = ROWS['hz_total']
    chk(f'{tag} 合作项目 合计', [v(HZB, f'{c}{tr}') for c in 'FGHIJKLMNOP'], [sum(w[i] for w in want[:-1]) for i in range(5, 16)])


# ---------------------------------------------------------------------------- 首页
def check_home(wb, M, chk, tag, B, xs):
    from rbase81 import HOME, LR, BSH, MR, ROWS
    v = lambda sh, ref_: wb[sh][ref_].value
    lr, bsr = ROWS['lr'], ROWS['bs']
    chk(f'{tag} 首页 连上', v(HOME, 'A3'), '✔ 录入本已连上')
    sk = M.sel_k
    P = lambda spec, lo, hi: pl_value(M, spec, sk, lo, hi)
    PLd = {x[0]: x[1] for x in pl_lines()}
    keys = [('补充：销售数量（吨）',), (None,), ('三、毛利',), ('　　毛利率',), ('　　　吨煤毛利（元/吨）',), ('十、净利润',), ('　　　采购数量（吨）',)]
    want = []
    for (line,) in keys:
        if line is None:
            want.append([P('rev_ext', M.ym, M.ym) + P('rev_int', M.ym, M.ym), P('rev_ext', M.y0, M.ym) + P('rev_int', M.y0, M.ym)])
        else:
            want.append([P(PLd[line], M.ym, M.ym), P(PLd[line], M.y0, M.ym)])
    got = [[v(HOME, f'B{8 + i}'), v(HOME, f'C{8 + i}')] for i in range(len(keys))]
    chk(f'{tag} 首页 关键数', got, want)
    pick = lambda line: (B[sk][line] if sk else sum(B[k][line] for k in B))
    qty = sum(x[2] for x in QK_ROWS if sel_co(M, co_i(x[0] or CO[0]))) + sum(x['dq'] for x in M.ls if sel_co(M, x['co']) and x['ym'] <= M.ym)
    want = [pick('应收账款'), pick('应付账款'), pick('货币资金'), pick('存货'), qty, pick('应交税费'), pick('核对：资产－负债－权益（应为 0）')]
    chk(f'{tag} 首页 月底余额', [v(HOME, f'F{8 + i}') for i in range(7)], want)
    # ② ③
    h_sel = {Pi: (B[sk]['_ph'][Pi][0] if sk else sum(B[k]['_ph'][Pi][0] for k in B)) for Pi in range(1, len(PARTY_NAMES) + 1)}
    ar = sorted([(h + Pi * 1e-9, Pi) for Pi, h in h_sel.items() if PARTY_KIND[PARTY_NAMES[Pi - 1]] in ('客户', '内部公司') and h > 0.005], reverse=True)
    ap = sorted([(-h + Pi * 1e-9, Pi) for Pi, h in h_sel.items() if PARTY_KIND[PARTY_NAMES[Pi - 1]] != '客户' and h < -0.005], reverse=True)
    r0 = ROWS['home_ar']
    want = []
    for i in range(8):
        row = ['', '', '', '', '', '', '']
        if i < len(ar):
            amt, Pi = ar[i]
            name = PARTY_NAMES[Pi - 1]
            c_ = credit_u(name)
            row[:4] = [name, xr(amt), c_, '超额度' if c_ > 0 and xr(amt) > c_ else '']
        if i < len(ap):
            amt, Pi = ap[i]
            row[4:] = [PARTY_NAMES[Pi - 1], xr(amt), PARTY_KIND[PARTY_NAMES[Pi - 1]]]
        want.append(row)
    got = [[v(HOME, f'{c}{r0 + i}') for c in 'ABCDEFG'] for i in range(8)]
    chk(f'{tag} 首页 欠款前 8', got, want)
    # ④ ⑤
    r0 = ROWS['home_kc']
    kr = sorted([(r['v_end'] + r['ci'] * 1e-9, r) for r in kc_rows(M) if r['v_end'] > 0.005], key=lambda x: -x[0])
    fm = getattr(M, 'fy_month', [])
    want = []
    for i in range(8):
        row = ['', '', '', '', '', '', '']
        if i < len(kr):
            amt, r = kr[i]
            row[:4] = [r['name'], r['q_end'], xr(amt), xr(amt) / r['q_end']]
        if i < len(fm):
            row[4:] = [fm[i][1], xr(fm[i][0]), fm[i][2]]
        want.append(row)
    got = [[v(HOME, f'{c}{r0 + i}') for c in 'ABCDFGH'] for i in range(8)]
    chk(f'{tag} 首页 库存费用前 8', got, want)
    # ⑥ 各公司
    r0 = ROWS['home_co']
    for i, line in enumerate(['补充：销售数量（吨）', '一、营业收入', '三、毛利', '十、净利润']):
        chk(f'{tag} 首页 各公司 {line}', [v(HOME, f'{c}{r0 + i}') for c in 'BCDEFG'],
            [v(LR, f'{c}{lr[line]}') for c in 'EFGHIK'])
    for i, line in enumerate(['应收账款', '存货', '货币资金']):
        chk(f'{tag} 首页 各公司 {line}', [v(HOME, f'{c}{r0 + 4 + i}') for c in 'BCDEF'], [v(BSH, f'{c}{bsr[line]}') for c in 'BCDEF'])
    t0, t1 = ROWS['home_trend']
    mr = ROWS['mr']
    for i, line in enumerate(['补充：销售数量（吨）', '一、营业收入', '三、毛利', '十、净利润']):
        chk(f'{tag} 首页 每个月 {line}', [v(HOME, f'{CL(1 + mm)}{t0 + i}') for mm in range(1, 13)],
            [v(MR, f'{CL(1 + mm)}{mr[line]}') for mm in range(1, 13)])
    # ⑧ 问题
    p0, p1 = ROWS['home_probs']
    pairs_bad = 1 if abs(xr(sum(h + o for Pi, (h, o) in B[1]['_ph'].items() if party_pco(PARTY_NAMES[Pi - 1]) == 2)
                         + sum(h + o for Pi, (h, o) in B[2]['_ph'].items() if party_pco(PARTY_NAMES[Pi - 1]) == 1))) > 0.005 else 0
    over = sum(1 for d in xs if d['credit'] > 0 and d['bal'] > d['credit'])
    want = [RED['rb'], RED['zj'], RED['jg'] + RED['pd'] + RED['fy'],
            sum(1 for x in M.ls if x['dq'] < 0 and x['qb'] + x['dq'] < -0.0005),
            sum(z['net'] for z in M.zj if z['ok'] and z['chk']),
            over, pairs_bad, M.mds('c_pool', sk, M.ym, M.ym),
            sum(1 for k in B if abs(B[k]['核对：资产－负债－权益（应为 0）']) > 0.005)]
    chk(f'{tag} 首页 要处理的问题', [v(HOME, f'B{p0 + i}') for i in range(p1 - p0 + 1)], want)


RED = dict(rb=2, zj=2, jg=1, pd=1, fy=1, jx=1)          # rows filled in wrong on purpose (red 提示)


def red_count(ws, col_, n):
    vals = [ws[f'{col_}{R0 + i}'].value for i in range(n)]
    return sum(1 for t in vals if t and not str(t).startswith('注意') and not str(t).startswith('（'))


def entry_checks(wb, chk):
    """entry-book figures with all rows: 资金台帐 running balances, account balances, 期初 倒算, payroll tax, 加工单 inputs, 日报 autos"""
    M = Model(False, 2026, 3, '合计')
    zj = wb[ZJ]
    chk('资金台帐 每一行的本账户余额', [zj[f'M{R0 + i}'].value for i in range(len(M.zj))], [z['bal'] for z in M.zj])
    jc = wb[JC]
    accs = {jc[f'{ACCc["name"]}{r}'].value: jc[f'{ACCc["bal"]}{r}'].value for r in range(ACC0, ACC1 + 1) if jc[f'{ACCc["name"]}{r}'].value}
    chk('基础资料 账户现在余额', accs, {a: M.acc_end.get(a, ACC_OPEN.get(a, 0.0)) for a in ACC_NAMES})
    qc = wb[QC]
    chk('期初数据 开账未分配利润', [qc[f'Z{QO_RE}'].value, qc[f'AA{QO_RE}'].value], [open_re(1), open_re(2)])
    gz = wb[GZ]
    chk('工资表 个税和实发', [[gz[f'{GZc[k]}{R0 + i}'].value for k in ('months', 'c_taxable', 'c_tax', 'tax', 'net')] for i in range(len(M.gz))],
        [[w['months'], w['c_taxable'], w['c_tax'], w['tax'], w['net']] for w in M.gz])
    jg = wb[JG]
    chk('加工单 投料', [[jg[f'{JGc[k]}{R0 + i}'].value for k in ('src', 'i1_u', 'iq1_u', 'i2_u', 'iq2_u', 'i3_u', 'iq3_u', 'in_q', 'loss_q')]
                       for i in range(len(M.jg))],
        [[j['src'], j['i1_u'], j['iq1_u'], j['i2_u'], j['iq2_u'], j['i3_u'], j['iq3_u'], j['in_q'], j['loss_q']] for j in M.jg])
    rb = wb[RB]
    keys = ['co_u', 'ym', 'bq_u', 'b_net', 'b_tax', 'b_gross', 'sq_u', 's_net', 's_tax', 's_gross', 'fq_u', 'short', 'fded', 'f_drv', 'f_gross',
            'f_vat', 'f_cost', 'to_co', 'in_q', 'out_q']
    chk('日报明细 自动算的列', [[rb[f'{RBc[k]}{R0 + i}'].value for k in keys] for i in range(len(M.rb))], [[r[k] for k in keys] for r in M.rb])
    gd = wb[GD]
    chk('固定资产', [[gd[f'{GDc[k]}{R0 + i}'].value for k in ('pay', 'mdep', 's0', 'n', 'last', 'last_adj', 'base', 'cum_disp')]
                     for i in range(len(GD_ROWS))],
        [[a['pay'], a['mdep'], a['s0'], a['n'], a['last'], a['last_adj'], a['base'], a['cum_disp']] for a in M.gd])
    for sheet, col_, n, key in ((RB, RBc['tip'], len(M.rb), 'rb'), (ZJ, 'R', len(M.zj), 'zj'), (JG, JGc['tip'], len(M.jg), 'jg'),
                                (PD, 'J', len(M.pd), 'pd'), (FY, FYc['tip'], len(M.fy), 'fy'), (JX, 'W', len(M.jx), 'jx'), (XX, 'W', len(M.xx), 'xx'),
                                (GZ, 'AC', len(M.gz), 'gz'), (GD, GDc['tip'], len(GD_ROWS), 'gd'), (HZ, 'M', len(HZ_ROWS), 'hz'), (HT, 'S', len(HT_ROWS), 'ht'),
                                (QC, 'H', len(QK_ROWS), 'qk'), (QC, 'T', len(QW_ROWS), 'qw')):
        chk(f'{sheet} 红色问题提示', red_count(wb[sheet], col_, n), RED.get(key, 0))


def check_view(wb, M, chk, view):
    tag = f'[{M.y}-{M.m} {M.sel}]'
    check_ledger(wb, M, chk, tag)
    check_pl(wb, M, chk, tag)
    B = check_bs(wb, M, chk, tag)
    check_stock(wb, M, chk, tag)
    xs = check_summaries(wb, M, chk, tag, B)
    check_dz(wb, M, chk, tag, view)
    check_cash(wb, M, chk, tag)
    check_tax(wb, M, chk, tag)
    check_misc(wb, M, chk, tag, view)
    check_home(wb, M, chk, tag, B, xs)


def main(recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    res = []
    chk = checker(res)
    for i, view in enumerate(VIEWS):
        wb, M = load_view(recalc, outdir, view, reuse)
        n0 = len(res)
        check_view(wb, M, chk, view)
        if i == 1:
            entry_checks(wb, chk)
        print(f'---- view {view["y"]}-{view["m"]} {view["co"]}: {sum(res[n0:])}/{len(res) - n0} ok')
    print(f'==== {sum(res)}/{len(res)} ok')
    return all(res)


if __name__ == '__main__':
    VERBOSE = '--verbose' in sys.argv
    if '--pair' in sys.argv:       # the two linked books with the synthetic data (示范 with --clean, and for linkcheck81.py)
        import build81
        clean = '--clean' in sys.argv
        VIEW.update(dict(y=2026, m=3, co='合计', dz=(TJG, None, None, None), cx='XS-2025-01'))
        build81.main(sys.argv[2], sys.argv[1], fill=lambda wb: fill_entry(wb, clean), fill_report=fill_report)
        sys.exit(0)
    sys.exit(0 if main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv) else 1)
