"""Synthetic test of A103 (物流运输：焦煤、钢材；燃油车、电动车): 开账 2025-10-01, 录入本截止日期 2026-02-28, data 2025-10 .. 2026-03.
Seven routes (one 停用, one with a route-level 旺季 written with a full-width comma, rate changes, a typed 旺季趟数), a duplicate
route and one without cargo; vehicles: fuel and electric, 自有 / 融资租赁 / 挂靠, bought before 开账 (one with 开账前已提 typed, one
fully depreciated before 开账), bought after 开账 (with a unit, with the default unit, with its own 残值率 and 折旧月数), one sold,
one stopped; weekly 运输统计 rows for ten route × 运力 combinations with typed rates, fuel costs, tolls, a customer typed over,
a price-difference row, 外协 rows to the default and to another unit, a 停用 route, a row before 开账; 资金台帐 with receipts,
supplier payments (油卡、充换电、ETC、司机工资、外协、保险、融资租赁、购车), expenses by plate / 运力 / neither, other income, a
loan, equity, a dividend, internal transfers, deposits, a car sale; 费用登记 bills by plate and by 运力, accrued 挂靠管理费; plus rows
typed wrong. Every auto column of the entry book and every report sheet are compared with an independent Python model, for three
looks of the 首页: 2025-12, 2026-03 and empty (= 2026-02, the entry 截止日期).
usage: test103.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test103.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import calendar
import datetime as dt
import math
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci
from layout103 import *
import presets103 as P
import report103
import ledger103
from rbase103 import (ROWS, HOME, SY, ZC, TJ, LY, BB, DB, CB, YSK, DZD, YFK, ZB, N_XL, N_CL, N_KH, N_GY, N_ACC, N_CAT, N_HW, D0)
import build103

D = dt.date
OPEN = D(2025, 10, 1)
ASOF = D(2026, 2, 28)
TITLE = '示范物流（假资料）'
CLEAN = False


# ============================================================================= helpers
def xr(x, n=2):
    """ROUND like LibreOffice / Excel: first 15 significant digits, then half away from zero"""
    if x < 0:
        return -xr(-x, n)
    return float(Decimal('%.15g' % x).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return v if isnum(v) else 0


def tx(v):
    return '' if v is None else str(v).strip()


def ymo(d):
    return d.year * 12 + d.month


def month_end(y, m):
    return D(y, m, calendar.monthrange(y, m)[1])


def first_pos(lst, v):
    """MATCH(v, lst, 0): 1-based position of the first equal item, 0 when not there"""
    if v == '':
        return 0
    for i, x in enumerate(lst, 1):
        if tx(x) == v:
            return i
    return 0


def isdate(v):
    return isinstance(v, D)


def norm_months(s):
    s = tx(s)
    if s == '':
        return ''
    for a, b in (('，', ','), ('、', ','), (' ', ''), ('　', '')):
        s = s.replace(a, b)
    return ',' + s + ','


# ============================================================================= the made-up books
SETTINGS = dict(name=TITLE, open=OPEN, asof=ASOF, term=30, alloc='公里', ohal='收入', kmf=10000, kme=8000, consf=32, conse=140,
                res=0.05, lifef=48, lifee=60, ohv=2000)
OPEN_OTHER = dict(o_ar=20000, o_ap=5000, o_loan=300000, o_cap=1000000)
ACCS = [('公司基本户', '公户', 800000, '6222 0000 1111', None), ('公司一般户', '公户', 200000, None, None),
        ('老板私户', '私户', 50000, None, None), ('现金', '现金', 10000, None, None), ('微信', '微信', None, None, None)]
ENERGY = [(D(2025, 1, 1), 7.2, 0.85, None), (D(2025, 12, 1), 7.5, None, '柴油涨价'), (D(2026, 2, 1), None, 0.80, '电价下调'),
          (D(2025, 12, 1), 7.6, None, '同一天又填了一个（只认上面那个）')]
ENERGY_BAD = [(None, 7.0, None, '没填日期')]
ENERGY_HINT = {4: '注意：同一天已经有这个价格了', 5: '没填起用日期'}
CAT_BAD = [('测试类别', '费用', None, '没选损益表项目')]
CARGO_BAD = [('矿粉', '1,13', None)]
SUP_OPEN = {'中石化油卡': -80000, '充换电站': -20000, 'ETC通行费': 30000, '司机工资': 150000, '外协车队': 40000, '保险公司': -120000,
            '融资租赁公司': 900000}
SUP_MORE = [('维修厂A', '维修配件', 20000), ('轮胎店', '维修配件', None), ('外协车队B', '外协车队', None), ('东风融资', '融资租赁', None),
            ('重汽4S店', '购车', None), ('挂靠车主', '其他', None)]
SUP_BAD = [('XX修理厂', '修理', None, '类型从下拉选'), ('ZZ物流', None, None, '注意：没选类型')]
CUS = [dict(name='甲钢厂', full='甲钢铁集团有限公司', term=30, open=500000, contact='张经理'),
       dict(name='乙焦化', full='乙焦化股份有限公司', term=45, open=200000),
       dict(name='丙贸易', full='丙钢材贸易有限公司', term=60, open=-50000),
       dict(name='丁钢铁', open=None),
       dict(name='戊物流', term=15, open=8000)]
CUS_BAD = [dict(name='己*公司', open=1000, hint='名称里不能有'), dict(name='乙焦化', open=3000, hint='名称重复')]

ROUTES = [
    dict(name='柳林-唐钢', src='柳林', dst='唐钢', cargo='焦煤', cus='甲钢厂', km1=650, cap=32, rate=245, tollf=2000, tolle=1800, pay=900,
         load=150, info=60),
    dict(name='古交-太钢', src='古交', dst='太钢', cargo='焦煤', cus='乙焦化', km1=120, km2=120, cap=33, rate=52, tollf=200, pay=150, load=80,
         info=20, conse=120),
    dict(name='太钢-石家庄', src='太钢', dst='石家庄', cargo='钢材', cus='丙贸易', km1=220, km2=180, cap=30, rate=100, tollf=600, tolle=520,
         pay=300, load=120, info=40, peak='9,10，11'),
    dict(name='唐钢-天津港', src='唐钢', dst='天津港', cargo='钢材', cus='丁钢铁', km1=150, cap=31, rate=66, tollf=450, pay=250, load=100,
         consf=30, tf=30),
    dict(name='柳林-邯钢', src='柳林', dst='邯钢', cargo='焦煤', cus='甲钢厂', km1=480, cap=32, rate=185, tollf=1500, tolle=1350, pay=700,
         load=150, info=50),
    dict(name='吕梁-日照港', src='吕梁', dst='日照港', cargo='焦煤', km1=900, cap=32, rate=280, tollf=2800, pay=1200, load=150, info=80,
         state='停用', hint='注意：没填默认客户'),
    dict(name='备用线路', cargo='其他', cus='戊物流', km1=100, rate=50, hint='注意：没填标准载重'),
]
ROUTES_BAD = [dict(name='柳林-唐钢', cargo='焦煤', km1=600, rate=170, hint='线路名称重复'),
              dict(name='测试线路', km1=50, rate=40, hint='没选货物')]
YJ_ROWS = [dict(date=D(2025, 12, 15), route='柳林-唐钢', rate=255),
           dict(date=D(2025, 12, 15), route='柳林-唐钢', rate=260, hint='注意：这条线路这一天已经有运价了'),
           dict(date=D(2026, 1, 1), route='柳林-邯钢', rate=190), dict(date=D(2026, 3, 1), route='柳林-邯钢', rate=188)]
YJ_BAD = [dict(date=D(2026, 1, 5), route='不存在线路', rate=170, hint='线路不在【线路】表')]


def veh(plate, et, own, buy=None, cost=None, **kw):
    r = dict(plate=plate, et=et, own=own, buy=buy, cost=cost)
    r.update(kw)
    return r


FIXF = dict(ins=1500, gps=200, base=5000, oth=300)
FIXE = dict(ins=2000, gps=200, base=5000, oth=200)
VEHS = [
    veh('示A·F001', '燃油', '自有', D(2024, 3, 15), 450000, model='牵引车', team='一队', **FIXF),
    veh('示A·F002', '燃油', '自有', D(2024, 3, 15), 450000, team='一队', pre=60000, **FIXF),
    veh('示A·F003', '燃油', '自有', D(2024, 5, 8), 460000, team='一队', **FIXF),
    veh('示A·F004', '燃油', '自有', D(2024, 8, 20), 455000, team='二队', **FIXF),
    veh('示A·F005', '燃油', '自有', D(2025, 1, 6), 470000, team='二队', **FIXF),
    veh('示A·F006', '燃油', '自有', D(2025, 6, 18), 480000, team='二队', **FIXF),
    veh('示A·F007', '燃油', '融资租赁', D(2025, 12, 10), 520000, unit='东风融资', int=2500, team='三队', **FIXF),
    veh('示A·F008', '燃油', '自有', D(2021, 3, 20), 300000, team='一队', ins=1200, base=4500, note='开账前就提满了'),
    veh('示A·F009', '燃油', '自有', D(2023, 6, 1), 400000, team='二队', disp=D(2026, 2, 15), dprice=180000, **FIXF),
    veh('示A·F010', '燃油', '自有', D(2024, 11, 1), 430000, team='三队', stop=D(2026, 1, 20), **FIXF),
    veh('示A·E001', '电动', '自有', D(2025, 8, 10), 800000, team='电车队', **FIXE),
    veh('示A·E002', '电动', '自有', D(2025, 8, 10), 800000, team='电车队', **FIXE),
    veh('示A·E003', '电动', '自有', D(2025, 8, 10), 800000, team='电车队', **FIXE),
    veh('示A·E004', '电动', '自有', D(2025, 8, 10), 800000, team='电车队', **FIXE),
    veh('示A·E005', '电动', '自有', D(2025, 9, 2), 810000, team='电车队', **FIXE),
    veh('示A·E006', '电动', '融资租赁', D(2025, 11, 5), 850000, int=3000, team='电车队', **FIXE),
    veh('示A·E007', '电动', '自有', D(2026, 1, 20), 780000, start=D(2026, 2, 1), unit='重汽4S店', res=0.03, life=72, team='电车队', **FIXE),
    veh('示A·G001', '燃油', '挂靠', gps=300, note='挂靠：车主自己出费用'),
    veh('示A·G002', '电动', '挂靠', start=D(2025, 11, 1), gps=300),
]
VEHS_BAD = [veh('示A·F001', '燃油', '自有', D(2024, 1, 1), 100000, hint='车牌号重复'),
            veh('示A·X001', None, '自有', D(2024, 1, 1), 100000, hint='没选能源类型'),
            veh('示A·X002', '燃油', '自有', None, 300000, hint='有原值要填购置日期'),
            veh('示A·X003', '燃油', '自有', D(2020, 1, 1), 200000, disp=D(2025, 6, 30), dprice=20000, hint='注意：开账以前就处置了'),
            veh('示A·G003', '燃油', '挂靠', D(2024, 1, 1), 100000, gps=300, hint='注意：挂靠车一般不算公司的资产')]

# 运输统计: weekly rows for route × 运力 combinations
COMBOS = [  # route index (1-based), 运力, base trips, every (weeks), extra
    (1, '燃油车', 6, 1, {}), (1, '电动车', 2, 2, {}), (1, '外协车', 4, 2, {'outs_t': 200}),
    (2, '电动车', 30, 1, {}), (2, '燃油车', 15, 1, {}), (3, '燃油车', 10, 1, {}), (4, '燃油车', 8, 2, {}),
    (4, '外协车', 6, 4, {'outs_t': 45, 'ou': '外协车队B'}), (5, '燃油车', 5, 1, {}), (5, '电动车', 4, 2, {}),
]


def ys_rows():
    out = []
    d0 = D(2025, 10, 4)
    for w in range(26):
        d = d0 + dt.timedelta(days=7 * w)
        for idx, (ri, vt, base, every, extra) in enumerate(COMBOS):
            if w % every:
                continue
            trips = max(1, base + ((w * 7 + idx * 3) % 5) - 2)
            cap = ROUTES[ri - 1]['cap']
            tons = round(trips * cap * (0.96 + ((w + idx) % 5) * 0.01), 2)
            r = dict(date=d, route=ROUTES[ri - 1]['name'], vt=vt, trips=trips, tons=tons)
            if 'outs_t' in extra:
                r['outs'] = round(tons * extra['outs_t'], 2)
                if extra.get('ou'):
                    r['ou'] = extra['ou']
                if ri == 4 and w == 8:
                    del r['outs']
                    r['hint'] = '注意：外协车没填外协运费'
            if (w, idx) == (3, 0):
                r['rate'] = 247
            if (w, idx) == (5, 3):
                r['ecost'] = 7021.5
            if (w, idx) == (8, 5):
                r['cus'] = '丁钢铁'
                r['note'] = '这一趟是丁钢铁的货'
            if (w, idx) == (10, 0):
                r['toll'] = 13450
            if (w, idx) == (12, 3):
                r['tons'] = round(trips * cap * 1.5, 2)
                r['hint'] = '注意：每趟吨数比标准载重多三成以上'
            if (w, idx) == (6, 1):
                r['qty'] = 3500
                r['ep'] = 0.9
            out.append(r)
    out.append(dict(date=D(2026, 1, 10), route='吕梁-日照港', vt='燃油车', cus='甲钢厂', trips=4, tons=128, hint='注意：这条线路已经停用了'))
    out.append(dict(date=D(2026, 2, 27), route='柳林-唐钢', vt='燃油车', trips=0, tons=0, rev=5000, note='甲钢厂补运费差价'))
    out.append(dict(date=D(2025, 9, 27), route='柳林-唐钢', vt='燃油车', trips=30, tons=960, hint='（开账以前的'))
    out.append(dict(date=D(2025, 12, 20), route='古交-太钢', vt='外协车', trips=12, tons=396, outs=15840, ou='外协车队B'))
    return sorted(out, key=lambda r: r['date'])


YS_BAD = [dict(date='2026年1月5日', route='柳林-唐钢', vt='燃油车', trips=5, tons=160, hint='日期不对'),
          dict(date=D(2026, 1, 6), vt='燃油车', trips=5, tons=160, hint='没填线路'),
          dict(date=D(2026, 1, 7), route='柳林-唐山', vt='燃油车', trips=5, tons=160, hint='线路不在【线路】表'),
          dict(date=D(2026, 1, 8), route='柳林-唐钢', trips=5, tons=160, hint='没选运力'),
          dict(date=D(2026, 1, 9), route='柳林-唐钢', vt='货车', trips=5, tons=160, hint='运力只选'),
          dict(date=D(2026, 1, 10), route='柳林-唐钢', vt='燃油车', tons=160, hint='没填趟数'),
          dict(date=D(2026, 1, 11), route='柳林-唐钢', vt='燃油车', trips='abc', tons=160, hint='金额、数量要填数字'),
          dict(date=D(2026, 1, 12), route='唐钢-天津港', vt='燃油车', cus='甲钢', trips=3, tons=93, hint='客户不在【客户】表'),
          dict(date=D(2026, 1, 13), route='唐钢-天津港', vt='外协车', trips=2, tons=62, outs=2480, ou='外协C', hint='外协单位不在【供应商】表')]


def z(date, memo, inc=None, out=None, acct=None, cus=None, sup=None, peer=None, hint=None, **kw):
    r = dict(date=date, memo=memo, inc=inc, out=out, acct=acct, cus=cus, sup=sup, peer=peer, hint=hint)
    r.update(kw)
    return r


def zj_rows():
    out = [z(D(2025, 9, 30), '开账前的', 1000, cus='甲钢厂', hint='（开账以前的'),
           z(D(2025, 10, 8), '交保险（燃油车）', out=100000, sup='保险公司', cat='付供应商款'),
           z(D(2025, 10, 12), '交投标保证金', out=30000, cat='押金保证金'),
           z(D(2025, 10, 15), '取现', out=40000, peer='现金'),
           z(D(2025, 10, 20), '收甲钢厂旧欠', 500000, cus='甲钢厂'),
           z(D(2025, 11, 10), '收乙焦化旧欠', 200000, cus='乙焦化', acct='公司一般户'),
           z(D(2025, 11, 15), '银行借款', 200000, cat='借入款'),
           z(D(2025, 11, 20), '员工借支', out=5000, acct='现金', cat='员工借支'),
           z(D(2025, 11, 25), '修 F003', out=6000, cat='维修保养费', plate='示A·F003'),
           z(D(2025, 12, 1), '股东投入', 300000, acct='公司一般户', cat='股东投入'),
           z(D(2025, 12, 12), '年检 E001', out=1500, cat='年检审车', plate='示A·E001'),
           z(D(2025, 12, 18), '广告', out=2000, cat='广告宣传'),
           z(D(2025, 12, 20), '私户转公户', out=30000, acct='老板私户', peer='公司基本户'),
           z(D(2025, 12, 21), '存款利息', 300, cat='利息收入'),
           z(D(2026, 1, 8), '交保险（电动车）', out=150000, sup='保险公司'),
           z(D(2026, 1, 8), '收到别人的押金', 8000, cat='其他往来'),
           z(D(2026, 1, 15), '电动车罚款', out=200, cat='车辆罚款', vt='电动车'),
           z(D(2026, 1, 16), '所得税', out=20000, cat='所得税'),
           z(D(2026, 1, 25), '付重汽 E007 车款', out=500000, sup='重汽4S店'),
           z(D(2026, 2, 5), '现金存微信', 5000, acct='微信', peer='现金'),
           z(D(2026, 2, 10), '分红', out=100000, cat='分红'),
           z(D(2026, 2, 12), '退回保证金', 10000, cat='押金保证金'),
           z(D(2026, 2, 18), '停车费', out=800, cat='停车住宿', hint='注意：车辆费用没填车牌或运力'),
           z(D(2026, 2, 20), '货损赔偿', out=15000, cat='货损赔偿'),
           z(D(2026, 3, 10), '收卖 F009 的钱', 150000, cat='卖车收款'),
           z(D(2026, 3, 12), '招待', out=5000, cat='业务招待'),
           z(D(2026, 3, 15), '还银行借款', out=50000, cat='归还借款'),
           z(D(2026, 3, 21), '存款利息', 280, cat='利息收入')]
    pays = [('中石化油卡', 220000), ('充换电站', 45000), ('ETC通行费', 160000), ('装卸队', 30000), ('信息平台', 8000),
            ('外协车队', 50000), ('维修厂A', 8000), ('融资租赁公司', 25000)]
    rec = {'甲钢厂': 440000, '乙焦化': 320000, '丙贸易': 120000, '丁钢铁': 45000}
    for y, m in ((2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)):
        e = month_end(y, m)
        for k, (who, amt) in enumerate(pays):
            out.append(z(D(y, m, 5), f'{m}月付{who}', out=amt + 1000 * k * (m % 3), sup=who, acct='公司一般户' if k == 4 else None))
        out.append(z(D(y, m, 6), f'{m}月发司机工资', out=170000 + 2000 * (m % 4), sup='司机工资', cat='发司机工资'))
        if (y, m) >= (2025, 12):
            out.append(z(D(y, m, 7), f'{m}月付外协车队B', out=8000, sup='外协车队B'))
        if (y, m) >= (2026, 1):
            out.append(z(D(y, m, 8), f'{m}月付东风融资租金', out=12000, sup='东风融资'))
        for k, (who, amt) in enumerate(rec.items()):
            if (y, m) > (2025, 10) or who in ('丙贸易', '丁钢铁'):
                out.append(z(D(y, m, 25 - k), f'收{who}{m}月运费', amt - 10000 * ((m + k) % 3), cus=who))
        out.append(z(D(y, m, 10), f'{m}月管理人员工资', out=40000, cat='管理人员工资'))
        out.append(z(D(y, m, 3), f'{m}月房租', out=8000, cat='房租水电'))
        out.append(z(D(y, m, 12), f'{m}月办公', out=2000 + 100 * m, cat='办公费', acct='现金'))
        out.append(z(D(y, m, 21), f'{m}月借款利息', out=2500, cat='借款利息'))
        out.append(z(e, f'{m}月手续费', out=120, cat='银行手续费'))
        out.append(z(D(y, m, 26), f'{m}月挂靠管理费', 1000, acct='微信', cat='挂靠管理费'))
        if m in (10, 1):
            out.append(z(D(y, m, 15), '交税', out=30000 + 500 * m, cat='税费'))
    return sorted(out, key=lambda r: r['date'])


ZJ_BAD = [z(D(2026, 1, 10), '收付都填了', 100, 100, cus='甲钢厂', hint='一行只填收入或支出一边'),
          z(D(2026, 1, 11), '没分类', out=50, hint='收支类别没选'),
          z(D(2026, 1, 12), '供应商写错', out=3000, sup='中石油', hint='供应商不在【供应商】表'),
          z(D(2026, 1, 13), '车牌写错', out=500, cat='维修保养费', plate='示A·Z999', hint='车牌不在【车辆】表'),
          z(D(2026, 1, 14), '转给自己', out=100, acct='现金', peer='现金', hint='对方账户不对'),
          z(D(2026, 1, 15), '收运费没填客户', 700, cat='收运费', hint='收运费要填客户'),
          z('2026年1月16日', '日期写成字', 100, cus='甲钢厂', hint='日期不对'),
          z(D(2026, 1, 17), '客户写错', 2000, cus='丁钢', hint='客户不在【客户】表')]


def fy_rows():
    out = []
    plates = ['示A·F001', '示A·E002', '示A·F005', '示A·E004', '示A·F007', '示A·E001']
    for k, (y, m) in enumerate(((2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3))):
        out.append(dict(date=D(y, m, 28), sup='维修厂A', cat='维修保养费', memo=f'{m}月修车', amt=8000 + 500 * k, plate=plates[k]))
        out.append(dict(date=D(y, m, 27), sup='挂靠车主', cat='挂靠管理费', memo=f'{m}月挂靠管理费（还没交）', amt=600))
    out += [dict(date=D(2025, 12, 20), sup='轮胎店', cat='维修保养费', memo='换轮胎', amt=24000, vt='燃油车'),
            dict(date=D(2026, 1, 15), sup='车辆杂费', cat='年检审车', memo='E003 年检', amt=3000, plate='示A·E003'),
            dict(date=D(2026, 3, 5), sup='维修厂A', cat='维修保养费', memo='修理厂零星', amt=3000, hint='注意：车辆费用没填车牌或运力'),
            dict(date=D(2025, 9, 20), sup='维修厂A', cat='维修保养费', memo='开账前的', amt=1000, hint='（开账以前的')]
    return sorted(out, key=lambda r: r['date'])


FY_BAD = [dict(date=D(2026, 1, 20), sup='维修厂A', cat='付供应商款', amt=500, hint='费用登记只用费用、其他收入类'),
          dict(date=D(2026, 1, 21), cat='维修保养费', amt=500, hint='没填单位'),
          dict(date=D(2026, 1, 22), sup='维修厂A', cat='维修保养费', amt=500, plate='示A·Z999', hint='车牌不在【车辆】表')]

VIEWS = [('2025年12月', 2025, 12, dict(cus=None, d0=None, d1=None)),
         ('2026年3月', 2026, 3, dict(cus='乙焦化', d0=D(2026, 1, 15), d1=D(2026, 3, 20))),
         ('首页空着（＝2026年2月）', None, None, dict(cus='丙贸易', d0=None, d1=None))]


def data():
    bad = lambda lst: [] if CLEAN else lst
    return dict(routes=ROUTES + bad(ROUTES_BAD), yj=YJ_ROWS + bad(YJ_BAD), veh=VEHS + bad(VEHS_BAD), ys=ys_rows() + bad(YS_BAD),
                zj=zj_rows() + bad(ZJ_BAD), fy=fy_rows() + bad(FY_BAD), cus=CUS + bad(CUS_BAD),
                sup=[(n, t, SUP_OPEN.get(n), None) for n, t, _ in P.SUPPLIERS] + [(n, t, o, None) for n, t, o in SUP_MORE] +
                [(n, t, o, h) for n, t, o, h in bad(SUP_BAD)],
                energy=ENERGY + bad(ENERGY_BAD), cats=[(a, b, c, d) for a, b, c, d in P.CATS] + bad(CAT_BAD),
                cargos=list(P.CARGOS) + bad(CARGO_BAD))


# ============================================================================= write the data into the entry book
def fill(wb):
    d = data()
    j = wb[JC]
    for k, v in SETTINGS.items():
        j[f'B{SET[k]}'] = v
    for k, v in OPEN_OTHER.items():
        j[f'B{OPEN0[k]}'] = v
    for i, a in enumerate(ACCS):
        for k, v in zip(['name', 'type', 'open', 'no', 'note'], a):
            j[f'{ACCc[k]}{ACC0 + i}'] = v
    for i, e in enumerate(d['energy']):
        for k, v in zip(['date', 'diesel', 'power', 'note'], e):
            j[f'{EPc[k]}{EP0 + i}'] = v
    for i, c in enumerate(d['cats']):
        for k, v in zip(['name', 'type', 'pl', 'note'], c):
            j[f'{CATc[k]}{CAT0 + i}'] = v
    for i, c in enumerate(d['cargos']):
        for k, v in zip(['name', 'peak', 'note'], c):
            j[f'{HWc[k]}{HW0 + i}'] = v

    def put(sh, C, rows, keys):
        ws = wb[sh]
        for i, row in enumerate(rows):
            for k in keys:
                if row.get(k) is not None:
                    ws[f'{C[k]}{R0 + i}'] = row[k]

    put(KH, KHc, d['cus'], KH_INPUT)
    ws = wb[GY]
    for i, (n, t, o, _) in enumerate(d['sup']):
        ws[f'{GYc["name"]}{R0 + i}'] = n
        ws[f'{GYc["type"]}{R0 + i}'] = t
        ws[f'{GYc["open"]}{R0 + i}'] = o
    put(XL, XLc, d['routes'], XL_INPUT)
    put(YJ, YJc, d['yj'], YJ_INPUT)
    put(CL, CLc, d['veh'], CL_INPUT)
    put(YS, YSc, d['ys'], YS_INPUT)
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ZJ_CALC)
    put(FY, FYc, d['fy'], FY_INPUT + FY_CALC)


def fill_report_for(view):
    _, y, m, st = view

    def f(wb):
        h = wb[HOME]
        h['B4'] = y
        h['D4'] = m
        s = wb[DZD]
        s['B3'] = st['cus']
        s['E3'] = st['d0']
        s['H3'] = st['d1']
    return f


# ============================================================================= the model
def pos_in(lst, v):
    return first_pos(lst, tx(v)) if tx(v) else 0


class Model:
    def __init__(self):
        self.d = d = data()
        s = SETTINGS
        self.open_d, self.asof = s['open'], s['asof']
        self.om, self.am = ymo(self.open_d), ymo(self.asof)
        self.term0 = s['term']
        self.alloc = ALLOC.index(s['alloc']) + 1
        self.ohal = ALLOC.index(s['ohal']) + 1
        self.kmf, self.kme, self.consf, self.conse = s['kmf'], s['kme'], s['consf'], s['conse']
        self.res0, self.lifef, self.lifee, self.ohv = s['res'], s['lifef'], s['lifee'], s['ohv']
        self.acc = [a[0] for a in ACCS] + [''] * (N_ACC - len(ACCS))
        self.acc_open = [N(a[2]) for a in ACCS] + [0] * (N_ACC - len(ACCS))
        self.acc_type = [a[1] for a in ACCS] + [''] * (N_ACC - len(ACCS))
        self.cat = [c[0] for c in d['cats']]
        self.cat_t = [CAT_TYPES.index(c[1]) + 1 if c[1] in CAT_TYPES else 0 for c in d['cats']]
        self.cat_p = [PL_ITEMS.index(c[2]) + 1 if c[2] in PL_ITEMS else 0 for c in d['cats']]
        self.cargo = [c[0] for c in d['cargos']] + [''] * (N_HW - len(d['cargos']))
        self.cargo_pk = [norm_months(c[1]) for c in d['cargos']] + [''] * (N_HW - len(d['cargos']))
        self.kh = d['cus']
        self.kh_names = [c['name'] for c in self.kh]
        self.gy = d['sup']
        self.gy_names = [g[0] for g in self.gy]
        self.gy_type = [GY_TYPES.index(g[1]) + 1 if g[1] in GY_TYPES else 0 for g in self.gy]
        self.unit = {k: pos_in(self.gy_names, P.UNITS.get(k)) for k, _, _ in UNIT_ITEMS}
        self.energy()
        self.routes()
        self.rates()
        self.vehicles()
        self.trans()
        self.cash()
        self.bills()

    # ---------------------------------------------------------------- 基础资料
    def energy(self):
        self.ep = []
        seen = {1: set(), 2: set()}
        for e in self.d['energy']:
            du = e[0] if isdate(e[0]) else None
            row = dict(du=du, diesel=e[1], power=e[2], hf=0, he=0)
            for t, k, hk in ((1, 'diesel', 'hf'), (2, 'power', 'he')):
                if du and isnum(row[k]) and du not in seen[t]:
                    row[hk] = 1
                    seen[t].add(du)
            self.ep.append(row)

    def price(self, t, d):
        hk, vk = ('hf', 'diesel') if t == 1 else ('he', 'power')
        c = [e for e in self.ep if e[hk] and e['du'] <= d]
        if not c:
            return ''
        k = max(e['du'] for e in c)
        return sum(e[vk] for e in c if e['du'] == k)

    def routes(self):
        self.xl = []
        names = [r['name'] for r in self.d['routes']]
        for i, r in enumerate(self.d['routes'], 1):
            x = dict(r)
            x['i'] = i
            x['first'] = 1 if first_pos(names, r['name']) == i else 0
            x['ok'] = x['first']
            x['cargo_i'] = pos_in(self.cargo, r.get('cargo'))
            x['cus_i'] = pos_in(self.kh_names, r.get('cus'))
            x['kmt'] = N(r.get('km1')) + (r['km2'] if isnum(r.get('km2')) else N(r.get('km1')))
            x['cf_u'] = r['consf'] if N(r.get('consf')) > 0 else self.consf
            x['ce_u'] = r['conse'] if N(r.get('conse')) > 0 else self.conse
            x['te_u'] = r['tolle'] if isnum(r.get('tolle')) else N(r.get('tollf'))
            pk = norm_months(r.get('peak'))
            x['pk'] = pk if pk else (self.cargo_pk[x['cargo_i'] - 1] if x['cargo_i'] else '')
            x['tf_v'] = r['tf'] if 'tf' in r else (xr(self.kmf / x['kmt'], 1) if x['kmt'] > 0 else '')
            x['te_v'] = r['te'] if 'te' in r else (xr(self.kme / x['kmt'], 1) if x['kmt'] > 0 else '')
            self.xl.append(x)
        self.xl_names = names

    def rates(self):
        self.yj = []
        seen = set()
        for r in self.d['yj']:
            x = dict(r)
            x['du'] = r['date'] if isdate(r.get('date')) else None
            x['route_i'] = pos_in(self.xl_names, r.get('route'))
            x['ok'] = 1 if x['du'] and x['route_i'] and isnum(r.get('rate')) else 0
            key = (x['route_i'], x['du'])
            x['first'] = 1 if x['ok'] and key not in seen else 0
            if x['ok']:
                seen.add(key)
            self.yj.append(x)

    def rate_at(self, ri, d):
        c = [a for a in self.yj if a['ok'] and a['route_i'] == ri and a['du'] <= d]
        rt = self.xl[ri - 1]
        if not c:
            return rt['rate'] if isnum(rt.get('rate')) else ''
        k = max(a['du'] for a in c)
        return sum(a['rate'] for a in c if a['du'] == k and a['first'])

    # ---------------------------------------------------------------- 车辆
    def vehicles(self):
        self.cl = []
        keys = [tx(v['plate']) for v in self.d['veh']]
        for i, v in enumerate(self.d['veh'], 1):
            x = dict(v)
            x['i'] = i
            key = tx(v['plate'])
            x['key'] = key
            x['first'] = 1 if key and first_pos(keys, key) == i else 0
            x['t'] = ETYPES.index(tx(v.get('et'))) + 1 if tx(v.get('et')) in ETYPES else 0
            x['o'] = OWNS.index(tx(v.get('own'))) + 1 if tx(v.get('own')) in OWNS else 0
            x['dm'] = ymo(v['disp']) if isdate(v.get('disp')) else BIG
            x['pm'] = ymo(v['buy']) if isdate(v.get('buy')) else 0
            x['ok'] = 1 if key and x['first'] and x['t'] and x['o'] and x['dm'] >= self.om else 0
            x['pool'] = 0 if not x['ok'] else (3 if x['o'] == 3 else x['t'])
            un = tx(v.get('unit'))
            x['vu'] = self.unit['int'] if un == '' else pos_in(self.gy_names, un)
            x['vb'] = self.unit['veh'] if un == '' else pos_in(self.gy_names, un)
            x['sm'] = ymo(v['start']) if isdate(v.get('start')) else (x['pm'] if x['pm'] else self.om)
            x['em'] = min(ymo(v['stop']) if isdate(v.get('stop')) else BIG, x['dm'])
            x['aok'] = 1 if x['ok'] and N(v.get('cost')) > 0 and x['pm'] else 0
            x['newv'] = 1 if x['aok'] and x['pm'] >= self.om else 0
            res = v['res'] if isnum(v.get('res')) else self.res0
            res = res / 100 if res > 1 else res
            x['bs'] = xr(N(v.get('cost')) * (1 - res)) if x['aok'] else 0
            x['L'] = v['life'] if N(v.get('life')) > 0 else (self.lifee if x['t'] == 2 else self.lifef)
            x['D'] = xr(x['bs'] / x['L']) if x['aok'] else 0
            x['pa'] = 0 if (not x['aok'] or x['newv']) else min(x['bs'], x['D'] * max(0, self.om - 1 - x['pm']))
            x['pre_v'] = '' if (not x['aok'] or x['newv']) else (v['pre'] if 'pre' in v else x['pa'])
            x['pu'] = 0 if (not x['aok'] or x['newv']) else N(x['pre_v'])
            x['s0'] = BIG if not x['aok'] else max(x['pm'] + 1, self.om)
            rem = x['bs'] - x['pu']
            x['R'] = 0 if (not x['aok'] or x['D'] <= 0 or rem <= 0.005) else math.ceil(rem / x['D'] - 0.000001)
            x['last'] = 0 if x['R'] == 0 else x['s0'] + x['R'] - 1
            x['adj'] = 0 if x['R'] == 0 else xr(rem - x['D'] * x['R'])
            x['cdisp'] = 0 if (not x['aok'] or x['dm'] == BIG) else self.cum(x, x['dm'])
            x['fm'] = 0 if not x['ok'] else max(0, min(x['em'], self.am) - max(x['sm'], self.om) + 1)
            x['sx'] = max(x['sm'], self.om)
            for k in FIX_ITEMS:
                x[k + '_v'] = N(v.get(k)) if x['ok'] else 0
            self.cl.append(x)
        self.cl_keys = keys

    @staticmethod
    def cum(x, m):
        if x['R'] <= 0:
            return x['pu']
        c = x['pu'] + x['D'] * max(0, min(m, x['last'], x['dm']) - x['s0'] + 1)
        if x['last'] <= m and x['last'] <= x['dm']:
            c += x['adj']
        return c

    @staticmethod
    def dep_in(x, m):
        if x['R'] <= 0:
            return 0
        v = x['D'] if x['s0'] <= m <= min(x['last'], x['dm']) else 0
        if m == x['last'] and x['last'] <= x['dm']:
            v += x['adj']
        return v

    def entry_vehicle(self, x):
        """visible auto columns of 【车辆】 (as of 截止日期)"""
        if not x['ok']:
            return dict(dep='', fix='', cum='', nbv='', status='')
        am = self.am
        out = {'dep': x['D'] if x['aok'] else ''}
        dep = self.dep_in(x, am) if x['aok'] else 0
        fixed = sum(x[k + '_v'] for k in FIX_ITEMS) if (max(x['sm'], self.om) <= am <= x['em']) else 0
        out['fix'] = xr(dep + fixed)
        if x['aok']:
            out['cum'] = 0 if x['pm'] > am else (x['cdisp'] if x['dm'] <= am else xr(self.cum(x, am)))
            out['nbv'] = 0 if x['dm'] <= am else xr(N(x.get('cost')) - out['cum'])
        else:
            out['cum'] = out['nbv'] = ''
        stop = ymo(x['stop']) if isdate(x.get('stop')) else None
        out['status'] = ('已处置' if x['dm'] <= am else '停用' if (stop is not None and stop <= am) else
                         '未启用' if x['sm'] > am else '在用')
        return out

    # ---------------------------------------------------------------- 运输统计
    def trans(self):
        self.ys = []
        for n, r in enumerate(self.d['ys'], 1):
            x = dict(r)
            x['n'] = n
            du = r['date'] if isdate(r.get('date')) else None
            ri = pos_in(self.xl_names, r.get('route'))
            t = VTS.index(tx(r.get('vt'))) + 1 if tx(r.get('vt')) in VTS else 0
            rt = self.xl[ri - 1] if ri else None
            x.update(du=du, ri=ri, t=t)
            v = {}
            v['cus'] = r['cus'] if 'cus' in r else (tx(rt.get('cus')) if ri else '')
            v['rate'] = r['rate'] if 'rate' in r else ('' if (not ri or not du) else self.rate_at(ri, du))
            v['rev'] = r['rev'] if 'rev' in r else (xr(r['tons'] * v['rate']) if isnum(r.get('tons')) and isnum(v['rate']) else '')
            trips = r.get('trips')
            v['km'] = r['km'] if 'km' in r else ('' if (not ri or not isnum(trips)) else xr(trips * rt['kmt']))
            v['qty'] = r['qty'] if 'qty' in r else ('' if (t in (0, 3) or not isnum(v['km'])) else
                                                     xr(v['km'] * (rt['cf_u'] if t == 1 else rt['ce_u']) / 100))
            v['ep'] = r['ep'] if 'ep' in r else ('' if (t in (0, 3) or not du) else self.price(t, du))
            v['ecost'] = r['ecost'] if 'ecost' in r else (xr(v['qty'] * v['ep']) if isnum(v['qty']) and isnum(v['ep']) else '')
            per = lambda val: '' if (not ri or not isnum(trips)) else xr(trips * N(val))
            v['toll'] = r['toll'] if 'toll' in r else ('' if t == 3 else per(rt['te_u'] if t == 2 else rt.get('tollf')) if ri else '')
            v['pay'] = r['pay'] if 'pay' in r else ('' if t == 3 else per(rt.get('pay')) if ri else '')
            v['load'] = r['load'] if 'load' in r else (per(rt.get('load')) if ri else '')
            v['info'] = r['info'] if 'info' in r else (per(rt.get('info')) if ri else '')
            v['outs'] = r.get('outs')
            x['v'] = v
            has = N(trips) != 0 or N(r.get('tons')) != 0 or N(v['rev']) != 0 or N(v['outs']) != 0
            x['ok'] = 1 if (du and du >= self.open_d and ri and t and has) else 0
            x['ym'] = ymo(du) if x['ok'] else 0
            x['cus_i'] = pos_in(self.kh_names, v['cus'])
            x['sup_i'] = self.unit['outs'] if tx(r.get('ou')) == '' else pos_in(self.gy_names, r.get('ou'))
            x['pk'] = 1 if x['ok'] and f',{du.month},' in rt['pk'] else 0
            basis = [N(v['km']), N(trips), N(r.get('tons')), N(v['rev'])]
            x['ab'] = basis[self.alloc - 1] if x['ok'] else 0
            x['ob'] = basis[self.ohal - 1] if x['ok'] else 0
            if x['ok']:
                x['var'] = xr(sum(N(v[k]) for k in YS_COSTS))
                x['cm'] = xr(N(v['rev']) - x['var'])
            else:
                x['var'] = x['cm'] = ''
            self.ys.append(x)

    # ---------------------------------------------------------------- 资金台帐
    def cash(self):
        self.zj = []
        bal = {}
        for n, r in enumerate(self.d['zj'], 1):
            x = dict(r)
            x['n'] = n
            du = r['date'] if isdate(r.get('date')) else None
            acct_i = (1 if self.acc[0] else 0) if tx(r.get('acct')) == '' else pos_in(self.acc, r.get('acct'))
            cat = r['cat'] if 'cat' in r else ('内部转账' if tx(r.get('peer')) else '收运费' if tx(r.get('cus')) else
                                               '付供应商款' if tx(r.get('sup')) else '')
            cat_i = pos_in(self.cat, cat)
            ct = self.cat_t[cat_i - 1] if cat_i else 0
            pl = self.cat_p[cat_i - 1] if cat_i else 0
            pi = pos_in(self.acc, r.get('peer'))
            peer_i = 0 if pi == acct_i else pi
            veh_i = pos_in(self.cl_keys, r.get('plate'))
            vt = r['vt'] if 'vt' in r else ('' if not veh_i or not self.cl[veh_i - 1]['pool'] else VTS[self.cl[veh_i - 1]['pool'] - 1])
            pool = VTS.index(tx(vt)) + 1 if tx(vt) in VTS else 0
            ok = 1 if (du and du >= self.open_d and acct_i and (N(r.get('inc')) != 0 or N(r.get('out')) != 0)) else 0
            net = N(r.get('inc')) - N(r.get('out')) if ok else 0
            if not ok:
                cls = 0
            elif ct == 0 or (ct == 1 and tx(r.get('cus')) == '') or (ct == 2 and tx(r.get('sup')) == '') or \
                    (ct in (3, 4) and pl == 0) or (ct == 8 and peer_i == 0):
                cls = 99
            else:
                cls = ct
            x.update(du=du, acct_i=acct_i, cat_v=cat, cat_i=cat_i, ct=ct, pl=pl, peer_i=peer_i, veh_i=veh_i, vt_v=vt, pool=pool,
                     ok=ok, net=net, cls=cls, ym=ymo(du) if ok else 0, cus_i=pos_in(self.kh_names, r.get('cus')),
                     sup_i=pos_in(self.gy_names, r.get('sup')), pe=-net if cls in (3, 4) else 0)
            if ok:
                bal[acct_i] = bal.get(acct_i, 0) + net
                if peer_i:
                    bal[peer_i] = bal.get(peer_i, 0) - net
                x['bal'] = xr(self.acc_open[acct_i - 1] + bal[acct_i])
            else:
                x['bal'] = ''
            self.zj.append(x)

    # ---------------------------------------------------------------- 费用登记
    def bills(self):
        self.fy = []
        for n, r in enumerate(self.d['fy'], 1):
            x = dict(r)
            du = r['date'] if isdate(r.get('date')) else None
            cat_i = pos_in(self.cat, r.get('cat'))
            ct = self.cat_t[cat_i - 1] if cat_i else 0
            pl = self.cat_p[cat_i - 1] if cat_i else 0
            veh_i = pos_in(self.cl_keys, r.get('plate'))
            vt = r['vt'] if 'vt' in r else ('' if not veh_i or not self.cl[veh_i - 1]['pool'] else VTS[self.cl[veh_i - 1]['pool'] - 1])
            pool = VTS.index(tx(vt)) + 1 if tx(vt) in VTS else 0
            ok = 1 if (du and du >= self.open_d and tx(r.get('sup')) and N(r.get('amt')) != 0 and ct in (3, 4) and pl > 0) else 0
            x.update(du=du, cat_i=cat_i, ct=ct, pl=pl, veh_i=veh_i, vt_v=vt, pool=pool, ok=ok, ym=ymo(du) if ok else 0,
                     sup_i=pos_in(self.gy_names, r.get('sup')),
                     pe=(N(r['amt']) if ct == 3 else -N(r['amt'])) if ok else 0)
            self.fy.append(x)

    # ---------------------------------------------------------------- entry book: balances as of 截止日期
    def entry_accounts(self):
        out = []
        for j in range(1, N_ACC + 1):
            if not self.acc[j - 1]:
                out.append('')
                continue
            s = sum(z_['net'] for z_ in self.zj if z_['acct_i'] == j and z_['du'] and z_['du'] <= self.asof)
            s -= sum(z_['net'] for z_ in self.zj if z_['peer_i'] == j and z_['du'] and z_['du'] <= self.asof)
            out.append(xr(self.acc_open[j - 1] + s))
        return out

    def re0(self):
        nbv0 = sum(N(x.get('cost')) - x['pu'] for x in self.cl if x['aok'] and not x['newv'])
        return xr(sum(self.acc_open) + sum(N(c.get('open')) for c in self.kh) - sum(N(g[2]) for g in self.gy) + nbv0 +
                  OPEN_OTHER['o_ar'] - OPEN_OTHER['o_ap'] - OPEN_OTHER['o_loan'] - OPEN_OTHER['o_cap'])

    def cus_term(self, j):
        if j == 0:
            return self.term0
        c = self.kh[j - 1]
        return c['term'] if N(c.get('term')) > 0 else self.term0

    def entry_customer(self, j):
        c = self.kh[j - 1]
        rev = sum(N(y['v']['rev']) for y in self.ys if y['ok'] and y['cus_i'] == j and y['du'] <= self.asof)
        rec = sum(z_['net'] for z_ in self.zj if z_['cls'] == 1 and z_['cus_i'] == j and z_['du'] <= self.asof)
        cut = self.asof - dt.timedelta(days=self.cus_term(j) + 1)
        due = (N(c.get('open')) if self.open_d - dt.timedelta(days=1) <= cut else 0) + \
            sum(N(y['v']['rev']) for y in self.ys if y['ok'] and y['cus_i'] == j and y['du'] <= cut)
        return dict(bal=xr(N(c.get('open')) + rev - rec), od=xr(max(0, due - rec)))

    def totals_to_asof(self):
        ys = [y for y in self.ys if y['ok'] and y['du'] <= self.asof]
        T = {'fuel': sum(N(y['v']['ecost']) for y in ys if y['t'] != 2), 'elec': sum(N(y['v']['ecost']) for y in ys if y['t'] == 2)}
        for k in ('toll', 'pay', 'load', 'info'):
            T[k] = sum(N(y['v'][k]) for y in ys)
        for k in ('base', 'ins', 'gps', 'oth'):
            T[k] = sum(N(x.get(k)) * x['fm'] for x in self.cl)
        return T

    def entry_supplier(self, j):
        g = self.gy[j - 1]
        T = self.totals_to_asof()
        acc = sum(T[k] for k in T if self.unit[k] == j)
        acc += sum(N(y['v']['outs']) for y in self.ys if y['ok'] and y['sup_i'] == j and y['du'] <= self.asof)
        acc += sum(N(x.get('int')) * x['fm'] for x in self.cl if x['vu'] == j)
        acc += sum(N(x.get('cost')) for x in self.cl if x['vb'] == j and x['newv'] and x['pm'] <= self.am)
        acc += sum(f['pe'] for f in self.fy if f['sup_i'] == j and f['du'] and f['du'] <= self.asof)
        acc += sum(z_['net'] for z_ in self.zj if z_['cls'] == 2 and z_['sup_i'] == j and z_['du'] <= self.asof)
        return xr(N(g[2]) + acc)

    # ---------------------------------------------------------------- report: one look of the 首页
    def view(self, Y, M):
        if Y is None:
            Y, M = self.asof.year, self.asof.month
        V = dict(Y=Y, M=M)
        y0, x = Y * 12 + 1, Y * 12 + M
        A = max(y0 - 1, self.om - 1)
        me = month_end(Y, M)
        V.update(y0=y0, x=x, A=A, me=me, ms=D(Y, M, 1))
        months = [y0 + k for k in range(12)]
        # ------------------------------------------------ 车辆底稿
        vd = []
        for c in self.cl:
            v = dict(c)
            ok = c['ok']
            v['nA'] = 0 if not ok else max(0, min(c['em'], y0 - 1) - c['sx'] + 1)
            v['nM'] = 0 if not ok else max(0, min(c['em'], x) - c['sx'] + 1)
            v['nM1'] = 0 if not ok else max(0, min(c['em'], x - 1) - c['sx'] + 1)
            v['inM'] = 1 if ok and c['sx'] <= x <= c['em'] else 0
            v['fixs'] = sum(c[k + '_v'] for k in FIX_ITEMS)
            v['fixM'] = v['inM'] * v['fixs']
            v['fixY'] = v['fixs'] * (v['nM'] - v['nA'])
            aok = c['aok']
            v['depA'] = self.cum(c, y0 - 1) - c['pu'] if aok else 0
            v['depM'] = self.dep_in(c, x) if aok else 0
            v['depY'] = self.cum(c, x) - self.cum(c, y0 - 1) if aok else 0
            held = lambda m: 1 if aok and c['pm'] <= m and c['dm'] > m else 0
            v['heldA'], v['heldM'] = held(A), held(x)
            v['cumA'] = self.cum(c, A) if v['heldA'] else 0
            v['cumM'] = self.cum(c, x) if v['heldM'] else 0
            cost = N(c.get('cost')) if aok else 0
            v['cost_v'] = cost
            v['costA'], v['costM'] = v['heldA'] * cost, v['heldM'] * cost
            dpr = N(c.get('dprice')) if ok and c['dm'] < BIG else 0
            v['dpr'] = dpr
            v['dg'] = dpr - (cost - c['cdisp'] if aok else 0) if ok and c['dm'] < BIG else 0
            vi = c['i']
            rep = lambda cond: (sum(z_['pe'] for z_ in self.zj if z_['veh_i'] == vi and z_['pl'] in (3, 4) and cond(z_['ym'])) +
                                sum(f['pe'] for f in self.fy if f['veh_i'] == vi and f['pl'] in (3, 4) and cond(f['ym'])))
            v['repM'] = rep(lambda m: m == x) if ok else 0
            v['repY'] = rep(lambda m: y0 <= m <= x) if ok else 0
            v['status'] = '' if not ok else ('已处置' if c['dm'] <= x else '停用' if c['em'] <= x else '未启用' if c['sm'] > x else '在用')
            v['show'] = 1 if ok and (v['nM'] - v['nA'] > 0 or v['heldM'] or v['repY'] != 0 or y0 <= c['dm'] <= x) else 0
            vd.append(v)
        V['vd'] = vd
        # ------------------------------------------------ 月度底稿
        okys = [y for y in self.ys if y['ok']]

        def ysum(k, t, cond):
            if k in ('trips', 'tons'):
                return sum(N(y.get(k)) for y in okys if y['t'] == t and cond(y['ym']))
            if k in ('ab', 'ob'):
                return sum(y[k] for y in okys if y['t'] == t and cond(y['ym']))
            return sum(N(y['v'][k]) for y in okys if y['t'] == t and cond(y['ym']))

        def plsum(k, p, cond):
            return (sum(z_['pe'] for z_ in self.zj if z_['pl'] == k and (p is None or z_['pool'] == p) and z_['ym'] and cond(z_['ym'])) +
                    sum(f['pe'] for f in self.fy if f['pl'] == k and (p is None or f['pool'] == p) and f['ym'] and cond(f['ym'])))

        cols = ['A'] + months          # 'A' = 年前
        md = {}

        def cond_of(col_):
            if col_ == 'A':
                return lambda m: self.om <= m < y0
            return lambda m, mm=col_: m == mm

        for t in (1, 2, 3):
            for k in ('trips', 'tons', 'km', 'qty', 'rev', 'ecost', 'toll', 'pay', 'load', 'info', 'outs', 'ab', 'ob'):
                md[f'{k}{t}'] = [ysum(k, t, cond_of(c_)) for c_ in cols]
        for p in (1, 2, 3):
            vp = [v for v in vd if v['pool'] == p]
            md[f'veh{p}'] = [sum(v['nA'] for v in vp)] + [0 if m < self.om else sum(1 for v in vp if v['sx'] <= m <= v['em'])
                                                         for m in months]
            md[f'dep{p}'] = [sum(v['depA'] for v in vp)] + [sum(self.dep_in(v, m) for v in vp if v['aok']) for m in months]
            for k in FIX_ITEMS:
                md[f'{k}{p}'] = [sum(v[k + '_v'] * v['nA'] for v in vp)] + \
                    [0 if m < self.om else sum(v[k + '_v'] for v in vp if v['sx'] <= m <= v['em']) for m in months]
        for k in (1, 2, 5, 6, 7, 8, 9, 10):
            md[f'pl{k}'] = [plsum(k, None, cond_of(c_)) for c_ in cols]
        for k in (3, 4):
            for p in (0, 1, 2, 3):
                md[f'pl{k}_{p}'] = [plsum(k, p, cond_of(c_)) for c_ in cols]
        md['dg'] = [sum(v['dg'] for v in vd if self.om <= v['dm'] < y0)] + [sum(v['dg'] for v in vd if v['dm'] == m) for m in months]
        L13 = range(13)
        S = lambda *ks: [sum(md[k][i] for k in ks) for i in L13]
        md['rev'] = S('rev1', 'rev2', 'rev3')
        md['oinc'] = [-v for v in md['pl1']]
        md['inc'] = S('rev', 'oinc')
        md['fuel'] = S('ecost1', 'ecost3')
        md['elec'] = md['ecost2']
        for k in ('toll', 'pay', 'load', 'info', 'outs', 'trips', 'tons', 'km'):
            md[k] = S(f'{k}1', f'{k}2', f'{k}3')
        md['var'] = S('fuel', 'elec', 'toll', 'pay', 'load', 'info', 'outs')
        md['cm'] = [md['inc'][i] - md['var'][i] for i in L13]
        md['dep'] = S('dep1', 'dep2', 'dep3')
        for k in FIX_ITEMS:
            md[k] = S(f'{k}1', f'{k}2', f'{k}3')
        md['rep'] = S(*[f'pl3_{p}' for p in range(4)])
        md['vo'] = S(*[f'pl4_{p}' for p in range(4)])
        md['fix'] = S('dep', *FIX_ITEMS, 'rep', 'vo')
        md['vp'] = [md['cm'][i] - md['fix'][i] for i in L13]
        md['adm'], md['sell'], md['fin'], md['tax'] = md['pl5'], md['pl6'], md['pl7'], md['pl8']
        md['per'] = S('adm', 'sell', 'fin', 'tax')
        md['op'] = [md['vp'][i] - md['per'][i] for i in L13]
        md['nin'] = [-v for v in md['pl2']]
        md['nout'] = md['pl9']
        md['pbt'] = [md['op'][i] + md['nin'][i] - md['nout'][i] + md['dg'][i] for i in L13]
        md['itax'] = md['pl10']
        md['np'] = [md['pbt'][i] - md['itax'][i] for i in L13]
        for t in (1, 2, 3):
            md[f'var{t}'] = S(f'ecost{t}', f'toll{t}', f'pay{t}', f'load{t}', f'info{t}', f'outs{t}')
            md[f'cm{t}'] = [md[f'rev{t}'][i] - md[f'var{t}'][i] for i in L13]
            md[f'pool{t}'] = S(f'dep{t}', *[f'{k}{t}' for k in FIX_ITEMS], f'pl3_{t}', f'pl4_{t}')
            md[f'ratio{t}'] = [0 if md[f'ab{t}'][i] == 0 else md[f'pool{t}'][i] / md[f'ab{t}'][i] for i in L13]
            md[f'idle{t}'] = [md[f'pool{t}'][i] if md[f'ab{t}'][i] == 0 else 0 for i in L13]
        md['oh'] = S('adm', 'sell', 'fin', 'tax', 'pl3_0', 'pl4_0')
        md['obt'] = S('ob1', 'ob2', 'ob3')
        md['ohr'] = [0 if md['obt'][i] == 0 else md['oh'][i] / md['obt'][i] for i in L13]
        md['idleoh'] = [md['oh'][i] if md['obt'][i] == 0 else 0 for i in L13]
        V['md'] = md
        mval = lambda k: md[k][M]                                     # 本月
        yval = lambda k: sum(md[k][1:M + 1])                          # 本年
        aval = lambda k: md[k][0]                                     # 年前
        pval = lambda k: sum(md[k][1:M])                              # 到上月
        V.update(mval=mval, yval=yval, aval=aval, pval=pval)
        stdfix = {t: (md[f'pool{t}'][M] / md[f'veh{t}'][M] if md[f'veh{t}'][M] else 0) + self.ohv for t in (1, 2)}
        V['stdfix'] = stdfix
        oilp = self.price(1, me)
        elep = self.price(2, me)
        V['oilp'], V['elep'] = N(oilp), N(elep)
        # ------------------------------------------------ 线路底稿
        ld = []
        for rt in self.xl:
            i = rt['i']
            for t in (1, 2, 3):
                rows = [y for y in okys if y['ri'] == i and y['t'] == t]
                act = 1 if any(y0 <= y['ym'] <= y0 + 11 for y in rows) else 0
                q = dict(i=i, t=t, act=act, pk=rt['pk'] if rt['ok'] else '')
                q['a'] = [sum(y['ab'] for y in rows if y['ym'] == m) if act else 0 for m in months]
                q['o'] = [sum(y['ob'] for y in rows if y['ym'] == m) if act else 0 for m in months]
                q['p'] = [(sum(N(y['cm']) for y in rows if y['ym'] == m) - md[f'ratio{t}'][k + 1] * q['a'][k] - md['ohr'][k + 1] * q['o'][k])
                          if act else 0 for k, m in enumerate(months)]

                def agg(cond):
                    sel = [y for y in rows if cond(y)]
                    return dict(tr=sum(N(y.get('trips')) for y in sel), tn=sum(N(y.get('tons')) for y in sel),
                                km=sum(N(y['v']['km']) for y in sel), rv=sum(N(y['v']['rev']) for y in sel),
                                vr=sum(N(y['var']) for y in sel))
                for tag, cond in (('M', lambda y: y['ym'] == x), ('Y', lambda y: y0 <= y['ym'] <= x),
                                  ('P', lambda y: y0 <= y['ym'] <= x and y['pk'])):
                    a_ = agg(cond) if act else dict(tr=0, tn=0, km=0, rv=0, vr=0)
                    for k_, v_ in a_.items():
                        q[k_ + tag] = v_
                q['faM'] = md[f'ratio{t}'][M] * q['a'][M - 1] if act else 0
                q['oaM'] = md['ohr'][M] * q['o'][M - 1] if act else 0
                q['faY'] = sum(q['a'][k] * md[f'ratio{t}'][k + 1] for k in range(M)) if act else 0
                q['oaY'] = sum(q['o'][k] * md['ohr'][k + 1] for k in range(M)) if act else 0
                pkm = [k for k in range(M) if q['pk'] and f',{k + 1},' in q['pk']]
                if act and q['pk']:
                    q['faP'] = sum(q['a'][k] * md[f'ratio{t}'][k + 1] for k in pkm)
                    q['oaP'] = sum(q['o'][k] * md['ohr'][k + 1] for k in pkm)
                    q['vmP'] = sum(md[f'veh{t}'][k + 1] for k in pkm)
                    q['poolP'] = sum(md[f'pool{t}'][k + 1] for k in pkm)
                    q['trtP'] = sum(md[f'trips{t}'][k + 1] for k in pkm)
                else:
                    q['faP'] = q['oaP'] = q['vmP'] = q['poolP'] = q['trtP'] = 0
                q['nP'] = len(pkm) if q['pk'] else 0
                q['listP'] = 1 if t < 3 and q['trP'] > 0 else 0
                # standard break-even
                if t < 3:
                    use = 1 if rt['ok'] and tx(rt.get('state')) != '停用' else 0
                    q['use'] = use
                    if use:
                        q['kmt'] = rt['kmt']
                        q['cap'] = N(rt.get('cap'))
                        rate = self.rate_at(i, me)
                        q['rate'] = N(rate)
                        q['etrip'] = q['kmt'] * N(rt['cf_u'] if t == 1 else rt['ce_u']) / 100 * (V['oilp'] if t == 1 else V['elep'])
                        q['toll'] = N(rt.get('tollf')) if t == 1 else N(rt['te_u'])
                        q['pay'], q['load'], q['info'] = N(rt.get('pay')), N(rt.get('load')), N(rt.get('info'))
                        q['F'] = stdfix[t]
                        q['n'] = N(rt['tf_v'] if t == 1 else rt['te_v'])
                    else:
                        for k_ in ('kmt', 'cap', 'rate', 'etrip', 'toll', 'pay', 'load', 'info', 'F', 'n'):
                            q[k_] = 0
                    q['vtrip'] = q['etrip'] + q['toll'] + q['pay'] + q['load'] + q['info']
                    q['rtrip'] = q['cap'] * q['rate']
                    q['ctrip'] = q['rtrip'] - q['vtrip']
                    q['ftrip'] = q['F'] / q['n'] if q['n'] > 0 else 0
                    q['ptrip'] = q['ctrip'] - q['ftrip']
                    q['ben'] = q['F'] / q['ctrip'] if q['ctrip'] > 0 else -1
                    q['ber'] = (q['vtrip'] + q['ftrip']) / q['cap'] if q['cap'] > 0 else 0
                    q['bel'] = (q['vtrip'] + q['ftrip']) / q['rate'] if q['rate'] > 0 else 0
                    q['mar'] = (q['rate'] - q['ber']) / q['rate'] if q['rate'] > 0 and q['cap'] > 0 else 0
                    q['listS'] = use
                else:
                    q['listS'] = 0
                ld.append(q)
        V['ld'] = ld
        lr = []
        for rt in self.xl:
            i = rt['i']
            qs = [q for q in ld if q['i'] == i]
            r_ = dict(i=i, name=rt['name'] if rt['ok'] else '', cargo_i=rt['cargo_i'] if rt['ok'] else 0)
            r_['cargo'] = self.cargo[r_['cargo_i'] - 1] if r_['cargo_i'] else ''
            for k in ('trM', 'tnM', 'kmM', 'rvM', 'vrM', 'faM', 'oaM', 'trY', 'tnY', 'kmY', 'rvY', 'vrY', 'faY', 'oaY'):
                r_[k] = sum(q[k] for q in qs)
            r_['p'] = [sum(q['p'][k] for q in qs) for k in range(12)]
            r_['actY'] = 1 if any(q['act'] for q in qs) else 0
            r_['actM'] = 1 if r_['actY'] and (r_['trM'] != 0 or r_['rvM'] != 0 or r_['vrM'] != 0) else 0
            lr.append(r_)
        V['lr'] = lr
        # ------------------------------------------------ 往来底稿
        kd = []
        for j in range(0, len(self.kh) + 1):
            c = self.kh[j - 1] if j else {}
            q = dict(j=j, name='（客户没对上）' if j == 0 else tx(c.get('name')), open=N(c.get('open')) if j else 0, term=self.cus_term(j))
            yr = [y for y in okys if y['cus_i'] == j]
            zr = [z_ for z_ in self.zj if z_['cls'] == 1 and z_['cus_i'] == j]
            for tag, d_ in (('A', A), ('M', x), ('P', x - 1)):
                q['rev' + tag] = sum(N(y['v']['rev']) for y in yr if y['ym'] <= d_)
                q['rec' + tag] = sum(z_['net'] for z_ in zr if z_['ym'] <= d_)
            q['balA'] = xr(q['open'] + q['revA'] - q['recA'])
            q['balM'] = xr(q['open'] + q['revM'] - q['recM'])
            q['yrRev'], q['yrRec'] = xr(q['revM'] - q['revA']), xr(q['recM'] - q['recA'])
            q['mRev'], q['mRec'] = xr(q['revM'] - q['revP']), xr(q['recM'] - q['recP'])
            for k in (0, 30, 90, 180):
                cut = me - dt.timedelta(days=q['term'] + k + 1)
                due = (q['open'] if self.open_d - dt.timedelta(days=1) <= cut else 0) + sum(N(y['v']['rev']) for y in yr if y['du'] <= cut)
                q[f'u{k}'] = xr(max(0, due - q['recM']))
            q['nd'] = xr(max(0, q['balM'] - q['u0']))
            ds = [z_['du'] for z_ in zr if z_['ym'] <= x]
            q['last'] = max(ds) if ds else ''
            q['trM'] = sum(N(y.get('trips')) for y in yr if y['ym'] == x)
            q['tnM'] = sum(N(y.get('tons')) for y in yr if y['ym'] == x)
            q['trY'] = sum(N(y.get('trips')) for y in yr if y0 <= y['ym'] <= x)
            q['tnY'] = sum(N(y.get('tons')) for y in yr if y0 <= y['ym'] <= x)
            q['act'] = 1 if q['name'] and any(abs(q[k]) > 0.005 for k in ('balA', 'yrRev', 'yrRec', 'balM')) else 0
            q['act2'] = 1 if q['name'] and (q['trY'] != 0 or q['tnY'] != 0 or abs(q['yrRev']) > 0.005) else 0
            kd.append(q)
        V['kd'] = kd
        cumk = {'A': aval, 'M': lambda k: aval(k) + yval(k), 'P': lambda k: aval(k) + pval(k)}
        gd = []
        for j in range(0, len(self.gy) + 1):
            g = self.gy[j - 1] if j else None
            q = dict(j=j, name='（单位没对上）' if j == 0 else tx(g[0]), type_i=self.gy_type[j - 1] if j else 0, open=N(g[2]) if j else 0)
            q['kind'] = 2 if q['type_i'] == GY_WAGE else (3 if q['type_i'] == GY_LEASE else 1)
            for tag, d_ in (('A', A), ('M', x), ('P', x - 1)):
                nk = {'A': 'nA', 'M': 'nM', 'P': 'nM1'}[tag]
                acc = sum(cumk[tag](k) for k in ('fuel', 'elec', 'toll', 'pay', 'load', 'info', 'base', 'ins', 'gps', 'oth')
                          if self.unit[k] == j)
                acc += sum(N(y.get('outs')) for y in okys if y['sup_i'] == j and 0 < y['ym'] <= d_)
                acc += sum(v['int_v'] * v[nk] for v in vd if v['vu'] == j)
                acc += sum(v['cost_v'] for v in vd if v['vb'] == j and v['newv'] and v['pm'] <= d_)
                acc += sum(f['pe'] for f in self.fy if f['sup_i'] == j and 0 < f['ym'] <= d_)
                q['acc' + tag] = acc
                q['pay' + tag] = sum(z_['net'] for z_ in self.zj if z_['cls'] == 2 and z_['sup_i'] == j and z_['ym'] <= d_)
            q['balA'] = xr(q['open'] + q['accA'] + q['payA'])
            q['balM'] = xr(q['open'] + q['accM'] + q['payM'])
            q['yrAcc'], q['yrPay'] = xr(q['accM'] - q['accA']), xr(q['payA'] - q['payM'])
            q['mAcc'], q['mPay'] = xr(q['accM'] - q['accP']), xr(q['payP'] - q['payM'])
            ds = [z_['du'] for z_ in self.zj if z_['cls'] == 2 and z_['sup_i'] == j and z_['ym'] <= x]
            q['last'] = max(ds) if ds else ''
            q['act'] = 1 if q['name'] and any(abs(q[k]) > 0.005 for k in ('balA', 'yrAcc', 'yrPay', 'balM')) else 0
            gd.append(q)
        V['gd'] = gd
        cg = {}
        for c_ in range(1, len(self.cat) + 1):
            cg[c_] = {tag: -sum(z_['net'] for z_ in self.zj if z_['cls'] == 9 and z_['cat_i'] == c_ and z_['ym'] <= d_)
                      for tag, d_ in (('A', A), ('M', x))}
        V['cg'] = cg
        # ------------------------------------------------ 资产负债表
        zc = {}
        for tag, d_ in (('M', x), ('A', A)):
            zs = lambda cls_: sum(z_['net'] for z_ in self.zj if z_['cls'] == cls_ and z_['ym'] <= d_)
            cash = sum(self.acc_open) + sum(z_['net'] for z_ in self.zj if z_['ym'] <= d_) - zs(8)
            disp = sum(v['dpr'] for v in vd if v['dm'] <= d_) - zs(10)
            ors = [cg[c_][tag] for c_ in cg]
            b = {}
            b['货币资金'] = cash
            b['应收账款'] = sum(q['bal' + tag] for q in kd if q['bal' + tag] > 0)
            b['预付账款（油卡、预交保费…）'] = -sum(q['bal' + tag] for q in gd if q['bal' + tag] < 0)
            b['其他应收款'] = OPEN_OTHER['o_ar'] + sum(v for v in ors if v > 0) + max(0, disp)
            b['待查款项（支出没分类）'] = max(0, -zs(99))
            b['流动资产合计'] = sum(b[k] for k in list(b))
            b['固定资产原值（车辆）'] = sum(v['cost' + tag] for v in vd)
            b['减：累计折旧'] = sum(v['cum' + tag] for v in vd)
            b['固定资产净值'] = b['固定资产原值（车辆）'] - b['减：累计折旧']
            b['资产总计'] = b['流动资产合计'] + b['固定资产净值']
            b['借款'] = OPEN_OTHER['o_loan'] + zs(5)
            b['应付账款'] = sum(q['bal' + tag] for q in gd if q['kind'] == 1 and q['bal' + tag] > 0)
            b['预收账款'] = -sum(q['bal' + tag] for q in kd if q['bal' + tag] < 0)
            b['应付职工薪酬（司机工资等）'] = sum(q['bal' + tag] for q in gd if q['kind'] == 2 and q['bal' + tag] > 0)
            b['其他应付款'] = OPEN_OTHER['o_ap'] - sum(v for v in ors if v < 0) + max(0, -disp)
            b['待查款项（收入没分类）'] = max(0, zs(99))
            b['长期应付款（融资租赁）'] = sum(q['bal' + tag] for q in gd if q['kind'] == 3 and q['bal' + tag] > 0)
            b['负债合计'] = sum(b[k] for k in ('借款', '应付账款', '预收账款', '应付职工薪酬（司机工资等）', '其他应付款', '待查款项（收入没分类）',
                                             '长期应付款（融资租赁）'))
            b['实收资本'] = OPEN_OTHER['o_cap'] + zs(6)
            b['未分配利润'] = self.re0() + aval('np') + (yval('np') if tag == 'M' else 0) + zs(7)
            b['所有者权益合计'] = b['实收资本'] + b['未分配利润']
            b['负债和所有者权益总计'] = b['负债合计'] + b['所有者权益合计']
            b['核对'] = xr(b['资产总计'] - b['负债和所有者权益总计'])
            zc[tag] = b
        V['zc'] = zc
        return V


# ============================================================================= read the recalculated book
def grab(path, sheets):
    wb = load_workbook(path, data_only=True, read_only=True)
    out = {}
    for n in sheets:
        ws = wb[n]
        out[n] = {}
        for r, row in enumerate(ws.iter_rows(values_only=True), 1):
            out[n][r] = row
    wb.close()
    return out


class Book:
    def __init__(self, data_):
        self.data = data_

    def v(self, sheet, ref, row=None):
        """v(sheet, 'B7') or v(sheet, 'B', 7)"""
        if row is None:
            col = ''.join(ch for ch in ref if ch.isalpha())
            row = int(ref[len(col):])
        else:
            col = ref
        r = self.data[sheet].get(row) or ()
        c = ci(col) - 1
        x = r[c] if c < len(r) else None
        if isinstance(x, dt.datetime):
            x = x.date()
        return x


class Check:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.006):
        self.n += 1
        if isinstance(want, D) and isinstance(got, (int, float)) and not isinstance(got, bool):
            got = D(1899, 12, 30) + dt.timedelta(days=int(got))
        if want in (None, '') and got in (None, ''):
            return True
        if isnum(want) and want == 0 and got in (None, ''):
            got = 0
        if isnum(want) and isnum(got):
            if abs(got - want) <= tol:
                return True
        elif tx(got) == tx(want):
            return True
        self.bad.append(f'{what}: got {got!r}, want {want!r}')
        return False

    def true(self, what, cond):
        self.n += 1
        if not cond:
            self.bad.append(what)

    def report(self, label):
        print(f'{label}: {self.n - len(self.bad)}/{self.n} ok')
        for b in self.bad[:80]:
            print('  ✘', b)
        if len(self.bad) > 80:
            print(f'  … {len(self.bad) - 80} more')


def red(t):
    t = tx(t)
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


def hint_check(ck, what, tip, hint):
    if hint:
        ck.true(f'{what} 提示应有「{hint}」，是「{tip}」', hint in tx(tip))
    else:
        ck.true(f'{what} 提示不该有红字或注意：「{tip}」', not red(tip) and not tx(tip).startswith('注意'))


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    d = M.d
    # 基础资料
    for j, want in enumerate(M.entry_accounts()):
        ck.eq(f'账户余额 {M.acc[j]}', B.v(JC, ACCc['bal'], ACC0 + j), want)
    ck.eq('开账未分配利润', B.v(JC, 'B', OPEN0['o_re']), M.re0())
    for i, e in enumerate(d['energy']):
        hint_check(ck, f'能源价格 第{EP0 + i}行', B.v(JC, EPc['tip'], EP0 + i), ENERGY_HINT.get(i + 1))
    for i, c in enumerate(d['cats']):
        hint_check(ck, f'收支类别 {c[0]}', B.v(JC, CATc['tip'], CAT0 + i), '费用、其他收入类要选损益表项目' if c[0] == '测试类别' else None)
    for i, c in enumerate(d['cargos']):
        hint_check(ck, f'货物 {c[0]}', B.v(JC, HWc['tip'], HW0 + i),
                   '旺季月份写成' if c[0] == '矿粉' else ('注意：没填旺季月份' if not c[1] else None))
    for k, _, _ in UNIT_ITEMS:
        hint_check(ck, f'结算单位 {k}', B.v(JC, UNc['tip'], UNR[k]), None)
    # 线路
    for x in M.xl:
        r = R0 + x['i'] - 1
        hint_check(ck, f'线路 {x["name"]} 第{r}行', B.v(XL, XLc['tip'], r), x.get('hint'))
        ck.eq(f'线路 {x["name"]} 每趟公里', B.v(XL, XLc['kmt'], r), x['kmt'])
        ck.eq(f'线路 {x["name"]} 当前运价', B.v(XL, XLc['now'], r), M.rate_at(x['i'], M.asof) if x['ok'] else '')
        ck.eq(f'线路 {x["name"]} 旺季趟数燃油', B.v(XL, XLc['tf'], r), x['tf_v'])
        ck.eq(f'线路 {x["name"]} 旺季趟数电动', B.v(XL, XLc['te'], r), x['te_v'])
    for i, a in enumerate(M.yj):
        hint_check(ck, f'运价调整 第{R0 + i}行', B.v(YJ, YJc['tip'], R0 + i), a.get('hint'))
    # 车辆
    for x in M.cl:
        r = R0 + x['i'] - 1
        hint_check(ck, f'车辆 {x["plate"]} 第{r}行', B.v(CL, CLc['tip'], r), x.get('hint'))
        ck.eq(f'车辆 {x["plate"]} 开账前已提', B.v(CL, CLc['pre'], r), x['pre_v'])
        for k, v in M.entry_vehicle(x).items():
            ck.eq(f'车辆 {x["plate"]} {k}', B.v(CL, CLc[k], r), v)
    # 运输统计
    for y in M.ys:
        r = R0 + y['n'] - 1
        w = f'运输统计 第{r}行 {y.get("route")} {y.get("vt")}'
        hint_check(ck, w, B.v(YS, YSc['tip'], r), y.get('hint'))
        for k in ('cus', 'rate', 'rev', 'km', 'qty', 'ep', 'ecost', 'toll', 'pay', 'load', 'info'):
            ck.eq(f'{w} {k}', B.v(YS, YSc[k], r), y['v'][k])
        ck.eq(f'{w} 变动成本', B.v(YS, YSc['var'], r), y['var'])
        ck.eq(f'{w} 边际贡献', B.v(YS, YSc['cm'], r), y['cm'])
    # 资金台帐
    for z_ in M.zj:
        r = R0 + z_['n'] - 1
        w = f'资金台帐 第{r}行 {z_["memo"]}'
        hint_check(ck, w, B.v(ZJ, ZJc['tip'], r), z_.get('hint'))
        ck.eq(f'{w} 余额', B.v(ZJ, ZJc['bal'], r), z_['bal'])
        ck.eq(f'{w} 收支类别', B.v(ZJ, ZJc['cat'], r), z_['cat_v'])
        ck.eq(f'{w} 运力', B.v(ZJ, ZJc['vt'], r), z_['vt_v'])
    for i, f in enumerate(M.fy):
        r = R0 + i
        w = f'费用登记 第{r}行 {f.get("memo")}'
        hint_check(ck, w, B.v(FY, FYc['tip'], r), f.get('hint'))
        ck.eq(f'{w} 运力', B.v(FY, FYc['vt'], r), f['vt_v'])
    # 客户、供应商
    for j, c in enumerate(M.kh, 1):
        r = R0 + j - 1
        hint_check(ck, f'客户 {c["name"]}', B.v(KH, KHc['tip'], r), c.get('hint'))
        e = M.entry_customer(j)
        ck.eq(f'客户 {c["name"]} 当前应收', B.v(KH, KHc['bal'], r), e['bal'])
        ck.eq(f'客户 {c["name"]} 其中逾期', B.v(KH, KHc['od'], r), e['od'])
    for j, g in enumerate(M.gy, 1):
        r = R0 + j - 1
        hint_check(ck, f'供应商 {g[0]}', B.v(GY, GYc['tip'], r), g[3])
        ck.eq(f'供应商 {g[0]} 当前应付', B.v(GY, GYc['bal'], r), M.entry_supplier(j))
    # red rows per sheet = the rows typed wrong
    want_red = {XL: sum(1 for x in M.xl if red(x.get('hint'))), YJ: sum(1 for a in M.yj if red(a.get('hint'))),
                CL: sum(1 for x in M.cl if red(x.get('hint'))), YS: sum(1 for y in M.ys if red(y.get('hint'))),
                ZJ: sum(1 for z_ in M.zj if red(z_.get('hint'))), FY: sum(1 for f in M.fy if red(f.get('hint'))),
                KH: sum(1 for c in M.kh if red(c.get('hint'))), GY: sum(1 for g in M.gy if red(g[3]))}
    Cmap = {XL: XLc, YJ: YJc, CL: CLc, YS: YSc, ZJ: ZJc, FY: FYc, KH: KHc, GY: GYc}
    for sh, n in want_red.items():
        got = sum(1 for r in B.data[sh] if r >= R0 and red(B.v(sh, Cmap[sh]['tip'], r)))
        ck.eq(f'{sh} 红字行数', got, n)


# ============================================================================= compare: report book
def check_view(M, V, B, ck, label):
    Y, Mo = V['Y'], V['M']
    md = V['md']
    mval, yval = V['mval'], V['yval']
    ck.eq(f'{label} 首页期间', B.v(HOME, 'E4'), f'看：{Y}年{Mo}月（本年＝1～{Mo}月）')
    # ---- 损益表
    rows = ROWS['sy']
    for label_, key, bold in report103.SY_LINES:
        rr = rows[label_]
        for m in range(1, 13):
            if m > Mo:
                ck.eq(f'{label} 损益表 {label_} {m}月空着', B.v(SY, report103.MCOL[m - 1], rr), '')
                continue
            if isinstance(key, tuple):
                a, b = md[key[1]][m], md[key[2]][m]
                want = a / b if b else ''
            else:
                want = md[key][m]
            ck.eq(f'{label} 损益表 {label_} {m}月', B.v(SY, report103.MCOL[m - 1], rr), want)
        if isinstance(key, tuple):
            a, b = yval(key[1]), yval(key[2])
            want = a / b if b else ''
        else:
            want = yval(key)
        ck.eq(f'{label} 损益表 {label_} 本年', B.v(SY, 'N', rr), want)
        if not isinstance(key, tuple) and key not in ('trips', 'tons', 'km'):
            inc = yval('inc')
            ck.eq(f'{label} 损益表 {label_} 占营业收入', B.v(SY, 'O', rr), yval(key) / inc if inc else '')
    # ---- 资产负债表
    zr = ROWS['zc']
    for tag, (ca, cl_) in (('M', ('B', 'F')), ('A', ('C', 'G'))):
        b = V['zc'][tag]
        for k, v in b.items():
            if k == '核对':
                ck.eq(f'{label} 资产负债表 核对 {tag}', B.v(ZC, cl_, zr['核对']), v)
                ck.eq(f'{label} 资产负债表 核对 {tag} 是 0', v, 0)
                continue
            col_ = ca if k in ('货币资金', '应收账款', '预付账款（油卡、预交保费…）', '其他应收款', '待查款项（支出没分类）', '流动资产合计',
                               '固定资产原值（车辆）', '减：累计折旧', '固定资产净值', '资产总计') else cl_
            ck.eq(f'{label} 资产负债表 {k} {tag}', B.v(ZC, col_, zr[k]), v)
    # ---- 运输统计表
    m0 = ROWS['tj_m0']
    for m in range(1, 14):
        rr = m0 + m - 1
        if m <= 12 and m > Mo:
            ck.eq(f'{label} 运输统计表 {m}月空着', B.v(TJ, 'B', rr), '')
            continue
        g = (lambda k: md[k][m]) if m <= 12 else yval
        dv_ = lambda a, b: a / b if b else ''
        want = [g('trips'), g('tons'), g('km'), g('rev'), dv_(g('rev'), g('tons')), dv_(g('tons'), g('trips')), g('trips1'), g('trips2'),
                g('trips3'), g('qty1') + g('qty3'), g('qty2'), dv_(g('ecost1'), g('km1')), dv_(g('ecost2'), g('km2'))]
        for k, v in enumerate(want):
            ck.eq(f'{label} 运输统计表① {m} 第{k + 2}列', B.v(TJ, 'BCDEFGHIJKLMN'[k], rr), v)
    v0 = ROWS['tj_v0']
    for t in (1, 2, 3, 0):
        rr = v0 + (t - 1 if t else 3)
        key = lambda k: f'{k}{t}' if t else k
        vals = []
        for fn in (mval, yval):
            vals += [fn(key('trips')), fn(key('tons')), fn(key('km')), fn(key('rev')),
                     fn(key('rev')) / fn(key('tons')) if fn(key('tons')) else '']
        for k, v in enumerate(vals):
            ck.eq(f'{label} 运输统计表② 运力{t} 第{k + 2}列', B.v(TJ, 'BCDEFGHIJK'[k], rr), v)
    g0 = ROWS['tj_g0']
    for k in range(1, N_HW + 1):
        rr = g0 + k - 1
        name = M.cargo[k - 1]
        ck.eq(f'{label} 运输统计表③ 货物{k} 名称', B.v(TJ, 'A', rr), name)
        if not name:
            continue
        sel = [r_ for r_ in V['lr'] if r_['cargo_i'] == k]
        s = lambda key: sum(r_[key] for r_ in sel)
        want = [s('trM'), s('tnM'), s('rvM'), s('trY'), s('tnY'), s('kmY'), s('rvY'), s('rvY') / s('tnY') if s('tnY') else '']
        for j, v in enumerate(want):
            ck.eq(f'{label} 运输统计表③ {name} 第{j + 2}列', B.v(TJ, 'BCDEFGHI'[j], rr), v)
    rows_ = [r_ for r_ in V['lr'] if r_['actY']]
    r0 = ROWS['tj_r0']
    for n, r_ in enumerate(rows_):
        rr = r0 + n
        want = dict(A=r_['name'], B=r_['cargo'], C=r_['trM'], D=r_['tnM'], E=r_['rvM'], F=r_['trY'], G=r_['tnY'], H=r_['kmY'], I=r_['rvY'],
                    J=r_['rvY'] / r_['tnY'] if r_['tnY'] else '', K=r_['tnY'] / r_['trY'] if r_['trY'] else '')
        for col_, v in want.items():
            ck.eq(f'{label} 运输统计表④ {r_["name"]} {col_}', B.v(TJ, col_, rr), v)
    ck.eq(f'{label} 运输统计表④ 列完了', B.v(TJ, 'A', r0 + len(rows_)), '')
    rows_ = [q for q in V['kd'] if q['act2']]
    c0 = ROWS['tj_c0']
    for n, q in enumerate(rows_):
        rr = c0 + n
        want = dict(A=q['name'], B=q['trM'], C=q['tnM'], D=q['mRev'], E=q['trY'], F=q['tnY'], G=q['yrRev'],
                    H=q['yrRev'] / q['tnY'] if q['tnY'] else '')
        for col_, v in want.items():
            ck.eq(f'{label} 运输统计表⑤ {q["name"]} {col_}', B.v(TJ, col_, rr), v)
    ck.eq(f'{label} 运输统计表⑤ 列完了', B.v(TJ, 'A', c0 + len(rows_)), '')
    # ---- 路线盈亏
    secs = ROWS['ly']
    for which, tag in (('M', 'M'), ('Y', 'Y')):
        s = secs[which]
        rows_ = [r_ for r_ in V['lr'] if r_['act' + tag]]
        tot = dict(tr=0, tn=0, rv=0, vr=0, fa=0, oa=0)
        for n, r_ in enumerate(rows_):
            rr = s['list0'] + n
            g = lambda k: r_[k + tag]
            cm = g('rv') - g('vr')
            prof = cm - g('fa') - g('oa')
            want = dict(A=n + 1, B=r_['name'], C=r_['cargo'], D=g('tr'), E=g('tn'), F=g('rv'), G=g('vr'), H=cm,
                        I=cm / g('rv') if g('rv') else '', J=g('fa'), K=cm - g('fa'), L=g('oa'), M=prof,
                        N=prof / g('rv') if g('rv') else '', O=prof / g('tr') if g('tr') else '')
            for col_, v in want.items():
                ck.eq(f'{label} 路线盈亏{which} {r_["name"]} {col_}', B.v(LY, col_, rr), v)
            for k in tot:
                tot[k] += g(k)
        ck.eq(f'{label} 路线盈亏{which} 列完了', B.v(LY, 'B', s['list0'] + len(rows_)), '')
        tr_ = s['tot']
        cmt = tot['rv'] - tot['vr']
        for col_, v in (('D', tot['tr']), ('E', tot['tn']), ('F', tot['rv']), ('G', tot['vr']), ('H', cmt), ('J', tot['fa']),
                        ('L', tot['oa']), ('M', cmt - tot['fa'] - tot['oa'])):
            ck.eq(f'{label} 路线盈亏{which} 合计 {col_}', B.v(LY, col_, tr_), v)
        fn = mval if tag == 'M' else yval
        idle = sum(fn(f'idle{t}') for t in (1, 2, 3))
        ck.eq(f'{label} 路线盈亏{which} 没分出去的车辆固定成本', B.v(LY, 'M', s['recon']), idle)
        ck.eq(f'{label} 路线盈亏{which} 没分出去的管理费用', B.v(LY, 'M', s['recon'] + 1), fn('idleoh'))
        ck.eq(f'{label} 路线盈亏{which} 其他业务收入', B.v(LY, 'M', s['recon'] + 2), fn('oinc'))
        ck.eq(f'{label} 路线盈亏{which} 营业利润', B.v(LY, 'M', s['op']), fn('op'))
        ck.eq(f'{label} 路线盈亏{which} 营业利润对得上', cmt - tot['fa'] - tot['oa'] + fn('oinc') - idle - fn('idleoh'), fn('op'))
    s = secs['P']
    rows_ = [r_ for r_ in V['lr'] if r_['actY']]
    for n, r_ in enumerate(rows_):
        rr = s['list0'] + n
        for m in range(1, 13):
            ck.eq(f'{label} 路线盈亏③ {r_["name"]} {m}月', B.v(LY, 'CDEFGHIJKLMN'[m - 1], rr), r_['p'][m - 1] if m <= Mo else '')
        ck.eq(f'{label} 路线盈亏③ {r_["name"]} 本年', B.v(LY, 'O', rr), r_['rvY'] - r_['vrY'] - r_['faY'] - r_['oaY'])
        ck.eq(f'{label} 路线盈亏③ {r_["name"]} 本年＝每月加起来', sum(r_['p'][:Mo]), r_['rvY'] - r_['vrY'] - r_['faY'] - r_['oaY'])
    # ---- 损益两平分析
    for t in (1, 2):
        rr = ROWS['bb_fleet'] + t - 1
        veh, trips, cm, pool = mval(f'veh{t}'), mval(f'trips{t}'), mval(f'cm{t}'), mval(f'pool{t}')
        want = dict(C=veh, D=trips, E=trips / veh if veh else '', F=cm / trips if trips else '', G=V['stdfix'][t] if veh else '',
                    H=('' if not veh or not trips else ('亏（边际贡献≤0）' if cm / trips <= 0 else V['stdfix'][t] / (cm / trips))),
                    I=(cm - pool) / veh - M.ohv if veh else '')
        for col_, v in want.items():
            ck.eq(f'{label} 保本① {VTS[t - 1]} {col_}', B.v(BB, col_, rr), v)
    rows_ = [q for q in V['ld'] if q['listS']]
    s = ROWS['bb']['std']
    for n, q in enumerate(rows_):
        rr = s['list0'] + n
        lr_ = V['lr'][q['i'] - 1]
        want = dict(A=n + 1, B=lr_['name'], C=lr_['cargo'], D=VTS[q['t'] - 1], E=q['kmt'], F=q['cap'], G=q['rate'], H=q['rtrip'],
                    I=q['vtrip'], J=q['ctrip'], K=q['F'], L=q['n'], M=q['ftrip'], N=q['ptrip'], O='亏' if q['ben'] < 0 else q['ben'],
                    P=q['ber'], Q=q['bel'], R=q['mar'])
        for col_, v in want.items():
            ck.eq(f'{label} 保本② {lr_["name"]} {VTS[q["t"] - 1]} {col_}', B.v(BB, col_, rr), v)
    ck.eq(f'{label} 保本② 列完了', B.v(BB, 'B', s['list0'] + len(rows_)), '')
    rows_ = [q for q in V['ld'] if q['listP']]
    s = ROWS['bb']['act']
    for n, q in enumerate(rows_):
        rr = s['list0'] + n
        lr_ = V['lr'][q['i'] - 1]
        tr_ = q['trP']
        ctrip = (q['rvP'] - q['vrP']) / tr_
        F = q['poolP'] / q['vmP'] + M.ohv if q['vmP'] > 0 else 0
        want = dict(A=n + 1, B=lr_['name'], C=VTS[q['t'] - 1], D=q['nP'], E=tr_, F=q['tnP'] / tr_ if tr_ else '',
                    G=q['rvP'] / q['tnP'] if q['tnP'] else '', H=q['rvP'] / tr_, I=q['vrP'] / tr_, J=ctrip, K=q['faP'] / tr_,
                    L=q['oaP'] / tr_, M=(q['rvP'] - q['vrP'] - q['faP'] - q['oaP']) / tr_,
                    N=(q['vrP'] + q['faP'] + q['oaP']) / q['tnP'] if q['tnP'] else '',
                    O=((q['vrP'] + q['faP'] + q['oaP']) / tr_ / (q['rvP'] / q['tnP'])) if q['rvP'] else '',
                    P=F, Q='亏' if ctrip <= 0 else F / ctrip, R=q['trtP'] / q['vmP'] if q['vmP'] else '')
        for col_, v in want.items():
            ck.eq(f'{label} 保本③ {lr_["name"]} {VTS[q["t"] - 1]} {col_}', B.v(BB, col_, rr), v)
    ck.eq(f'{label} 保本③ 列完了', B.v(BB, 'B', s['list0'] + len(rows_)), '')
    # ---- 燃油电动对比
    for n_, (lab, kind, spec, fm) in enumerate(report103.DB_ROWS):
        rr = ROWS['db0'] + n_
        for j, (t, w) in enumerate([(1, 'M'), (2, 'M'), (3, 'M'), (1, 'Y'), (2, 'Y'), (3, 'Y')]):
            fn = mval if w == 'M' else yval
            g = lambda k: fn(k.format(t=t))
            if kind == 'v':
                v = g(spec)
            elif kind == 'd':
                v = g(spec[0]) - g(spec[1])
            elif kind == 'r':
                v = g(spec[0]) / g(spec[1]) * spec[2] if g(spec[1]) else ''
            elif kind == 'rd':
                v = (g(spec[0]) - g(spec[1])) / g(spec[2]) if g(spec[2]) else ''
            else:
                v = g(spec[0]) / (g(spec[1]) * g(spec[2]) / g(spec[3])) if g(spec[1]) and g(spec[2]) else ''
            ck.eq(f'{label} 燃油电动对比 {lab} {t}{w}', B.v(DB, 'BCDEFG'[j], rr), v)
    for m in range(1, 13):
        rr = ROWS['db_m0'] + m - 1
        g = lambda k: md[k][m]
        dv_ = lambda a, b: a / b if b else ''
        want = [dv_(g('ecost1'), g('km1')), dv_(g('ecost2'), g('km2')), dv_(g('cm1'), g('trips1')), dv_(g('cm2'), g('trips2')),
                dv_(g('cm1') - g('pool1'), g('veh1')), dv_(g('cm2') - g('pool2'), g('veh2'))]
        for j, v in enumerate(want):
            ck.eq(f'{label} 燃油电动对比② {m}月 {j}', B.v(DB, 'BCDEFG'[j], rr), v if m <= Mo else '')
    # ---- 车辆成本
    vd = V['vd']
    groups = [lambda v: v['t'] == 1 and v['o'] == 1, lambda v: v['t'] == 1 and v['o'] == 2, lambda v: v['t'] == 2 and v['o'] == 1,
              lambda v: v['t'] == 2 and v['o'] == 2, lambda v: v['o'] == 3 and v['ok'], lambda v: v['ok']]
    for n_, gf in enumerate(groups):
        rr = ROWS['cb0'] + n_
        sel = [v for v in vd if gf(v)]
        want = dict(B=sum(v['inM'] for v in sel), C=sum(v['costM'] for v in sel), D=sum(v['cumM'] for v in sel))
        want['E'] = want['C'] - want['D']
        want['F'] = sum(v['depM'] for v in sel)
        for j, k in enumerate(FIX_ITEMS):
            want['GHIJK'[j]] = sum(v[k + '_v'] for v in sel if v['inM'])
        want['L'] = sum(v['repM'] for v in sel)
        want['M'] = want['F'] + sum(want[c] for c in 'GHIJK') + want['L']
        for col_, v in want.items():
            ck.eq(f'{label} 车辆成本① 第{n_ + 1}组 {col_}', B.v(CB, col_, rr), v)
    rows_ = [v for v in vd if v['show']]
    for n, v in enumerate(rows_):
        rr = ROWS['cb_list0'] + n
        want = dict(A=v['key'], B='电动' if v['t'] == 2 else '燃油', C=OWNS[max(1, v['o']) - 1], D=tx(v.get('team')),
                    E=v.get('buy') if isdate(v.get('buy')) else '', F=v['cost_v'], G=v['depM'], H=v['cumM'], I=v['costM'] - v['cumM'],
                    J=v['fixM'], K=v['fixY'] + v['depY'], L=v['repY'], M=v['status'], N=v['fixY'] + v['depY'] + v['repY'])
        for col_, val in want.items():
            ck.eq(f'{label} 车辆成本② {v["key"]} {col_}', B.v(CB, col_, rr), val)
    ck.eq(f'{label} 车辆成本② 列完了', B.v(CB, 'A', ROWS['cb_list0'] + len(rows_)), '')
    # ---- 应收账款
    rows_ = [q for q in V['kd'] if q['act']]
    s = ROWS['ysk']
    for n, q in enumerate(rows_):
        rr = s['list0'] + n
        want = dict(A=n + 1, B=q['name'], C=q['balA'], D=q['yrRev'], E=q['yrRec'], F=q['balM'], G=q['mRev'], H=q['mRec'], I=q['nd'],
                    J=q['u0'] - q['u30'], K=q['u30'] - q['u90'], L=q['u90'] - q['u180'], M=q['u180'], N=q['last'])
        for col_, v in want.items():
            ck.eq(f'{label} 应收账款 {q["name"]} {col_}', B.v(YSK, col_, rr), v)
    ck.eq(f'{label} 应收账款 列完了', B.v(YSK, 'B', s['list0'] + len(rows_)), '')
    for col_, k in (('C', 'balA'), ('D', 'yrRev'), ('E', 'yrRec'), ('F', 'balM'), ('G', 'mRev'), ('H', 'mRec'), ('I', 'nd'), ('M', 'u180')):
        ck.eq(f'{label} 应收账款 合计 {col_}', B.v(YSK, col_, s['tot']), sum(q[k] for q in V['kd']))
    # ---- 应付账款
    rows_ = [q for q in V['gd'] if q['act']]
    s = ROWS['yfk']
    for n, q in enumerate(rows_):
        rr = s['list0'] + n
        want = dict(A=n + 1, B=q['name'], C=GY_TYPES[q['type_i'] - 1] if q['type_i'] else '', D=q['balA'], E=q['yrAcc'], F=q['yrPay'],
                    G=q['balM'], H=q['mAcc'], I=q['mPay'], J=q['last'])
        for col_, v in want.items():
            ck.eq(f'{label} 应付账款 {q["name"]} {col_}', B.v(YFK, col_, rr), v)
    ck.eq(f'{label} 应付账款 列完了', B.v(YFK, 'B', s['list0'] + len(rows_)), '')
    for col_, k in (('D', 'balA'), ('E', 'yrAcc'), ('F', 'yrPay'), ('G', 'balM'), ('H', 'mAcc'), ('I', 'mPay')):
        ck.eq(f'{label} 应付账款 合计 {col_}', B.v(YFK, col_, s['tot']), sum(q[k] for q in V['gd']))
    # ---- 客户对账单
    check_statement(M, V, B, ck, label)
    # ---- 资金汇总
    Z = ROWS['zb']
    x, y0, A = V['x'], V['y0'], V['A']
    tot = [0] * 8
    for j in range(1, N_ACC + 1):
        rr = Z['a0'] + j - 1
        name = M.acc[j - 1]
        ck.eq(f'{label} 资金汇总 账户{j} 名称', B.v(ZB, 'A', rr), name)
        if not name:
            continue
        zs = lambda cond: [z_ for z_ in M.zj if cond(z_)]
        bal = lambda d_: (M.acc_open[j - 1] + sum(z_['net'] for z_ in M.zj if z_['acct_i'] == j and z_['ym'] <= d_)
                          - sum(z_['net'] for z_ in M.zj if z_['peer_i'] == j and z_['ym'] <= d_))
        inper = lambda z_: y0 <= z_['ym'] <= x
        inc_y = sum(z_['net'] for z_ in M.zj if z_['acct_i'] == j and z_['cls'] != 8 and z_['net'] > 0 and inper(z_))
        out_y = -sum(z_['net'] for z_ in M.zj if z_['acct_i'] == j and z_['cls'] != 8 and z_['net'] < 0 and inper(z_))
        tin = (sum(z_['net'] for z_ in M.zj if z_['acct_i'] == j and z_['cls'] == 8 and z_['net'] > 0 and inper(z_))
               - sum(z_['net'] for z_ in M.zj if z_['peer_i'] == j and z_['cls'] == 8 and z_['net'] < 0 and inper(z_)))
        tout = (-sum(z_['net'] for z_ in M.zj if z_['acct_i'] == j and z_['cls'] == 8 and z_['net'] < 0 and inper(z_))
                + sum(z_['net'] for z_ in M.zj if z_['peer_i'] == j and z_['cls'] == 8 and z_['net'] > 0 and inper(z_)))
        inc_m = sum(z_['net'] for z_ in M.zj if z_['acct_i'] == j and z_['cls'] != 8 and z_['net'] > 0 and z_['ym'] == x)
        out_m = -sum(z_['net'] for z_ in M.zj if z_['acct_i'] == j and z_['cls'] != 8 and z_['net'] < 0 and z_['ym'] == x)
        want = [xr(bal(A)), xr(inc_y), xr(out_y), xr(tin), xr(tout), xr(bal(x)), xr(inc_m), xr(out_m)]
        for k, v in enumerate(want):
            ck.eq(f'{label} 资金汇总 {name} {"CDEFGHIJ"[k]}', B.v(ZB, 'CDEFGHIJ'[k], rr), v)
            tot[k] += v
    for k, v in enumerate(tot):
        ck.eq(f'{label} 资金汇总 合计 {"CDEFGHIJ"[k]}', B.v(ZB, 'CDEFGHIJ'[k], Z['at']), v)
    ck.eq(f'{label} 资金汇总 月末＝资产负债表货币资金', tot[5], V['zc']['M']['货币资金'])
    for k in range(0, N_CAT + 1):
        rr = Z['c0'] + k
        name = '（没选类别／类别不对）' if k == 0 else (M.cat[k - 1] if k <= len(M.cat) else '')
        ck.eq(f'{label} 资金汇总② 类别{k} 名称', B.v(ZB, 'A', rr), name)
        if not name:
            continue
        sel = [z_ for z_ in M.zj if z_['cat_i'] == k]
        inp_ = lambda z_: y0 <= z_['ym'] <= x
        want = dict(C=sum(z_['net'] for z_ in sel if z_['net'] > 0 and z_['ym'] == x), D=-sum(z_['net'] for z_ in sel if z_['net'] < 0 and z_['ym'] == x),
                    E=sum(z_['net'] for z_ in sel if z_['net'] > 0 and inp_(z_)), F=-sum(z_['net'] for z_ in sel if z_['net'] < 0 and inp_(z_)),
                    G=sum(z_['net'] for z_ in sel if inp_(z_)), H=sum(1 for z_ in sel if z_['ok'] and inp_(z_)))
        for col_, v in want.items():
            ck.eq(f'{label} 资金汇总② {name} {col_}', B.v(ZB, col_, rr), v)
    for m in range(1, 13):
        rr = Z['m0'] + m - 1
        mm = y0 + m - 1
        if m > Mo:
            ck.eq(f'{label} 资金汇总③ {m}月空着', B.v(ZB, 'C', rr), '')
            continue
        inc = sum(z_['net'] for z_ in M.zj if z_['cls'] != 8 and z_['net'] > 0 and z_['ym'] == mm)
        out = -sum(z_['net'] for z_ in M.zj if z_['cls'] != 8 and z_['net'] < 0 and z_['ym'] == mm)
        bal = sum(M.acc_open) + sum(z_['net'] for z_ in M.zj if z_['ym'] <= mm and z_['cls'] != 8)
        for col_, v in (('C', inc), ('D', out), ('E', inc - out), ('F', bal)):
            ck.eq(f'{label} 资金汇总③ {m}月 {col_}', B.v(ZB, col_, rr), v)
    # ---- 首页
    xl_ = ROWS['home_left']
    keys = ['trips', 'tons', 'km', 'inc', 'var', 'cm', 'fix', 'per', 'np', ('cm', 'trips'), ('np', 'trips'), ('ecost1', 'km1'),
            ('ecost2', 'km2')]
    for k, key in enumerate(keys):
        for colx, fn in (('B', mval), ('C', yval)):
            v = fn(key) if isinstance(key, str) else (fn(key[0]) / fn(key[1]) if fn(key[1]) else '')
            ck.eq(f'{label} 首页① {key} {colx}', B.v(HOME, colx, xl_ + k), v)
    b = V['zc']['M']
    right = [b['货币资金'], b['应收账款'], sum(q['u0'] for q in V['kd']), b['预付账款（油卡、预交保费…）'], b['应付账款'],
             b['应付职工薪酬（司机工资等）'], b['借款'], b['长期应付款（融资租赁）'], b['固定资产净值'], b['核对']]
    for k, v in enumerate(right):
        ck.eq(f'{label} 首页② 第{k + 1}项', B.v(HOME, 'G', ROWS['home_right'] + k), v)
    lr = V['lr']
    pm = lambda r_, t: r_['rv' + t] - r_['vr' + t] - r_['fa' + t] - r_['oa' + t]
    want = [(sum(r_['actM'] for r_ in lr), sum(r_['actY'] for r_ in lr)),
            (sum(1 for r_ in lr if r_['actM'] and pm(r_, 'M') < -0.005), sum(1 for r_ in lr if r_['actY'] and pm(r_, 'Y') < -0.005)),
            (sum(pm(r_, 'M') for r_ in lr if r_['actM'] and pm(r_, 'M') < -0.005),
             sum(pm(r_, 'Y') for r_ in lr if r_['actY'] and pm(r_, 'Y') < -0.005)),
            (sum(1 for q in V['ld'] if q['listS'] and q['ptrip'] < -0.005), '')]
    for k, (a, b_) in enumerate(want):
        ck.eq(f'{label} 首页③ 第{k + 1}项 本月', B.v(HOME, 'B', ROWS['home_route'] + k), a)
        ck.eq(f'{label} 首页③ 第{k + 1}项 本年', B.v(HOME, 'C', ROWS['home_route'] + k), b_)
    for i, (lab, sh, cl_, r0, r1) in enumerate(report103.ENTRY_TIPS):
        tips = [B.v(sh, cl_, r) for r in range(r0, r1 + 1)]
        ck.eq(f'{label} 首页④ {lab} 红字', B.v(HOME, 'G', ROWS['home_tips'] + i), sum(1 for t in tips if red(t)))
        ck.eq(f'{label} 首页④ {lab} 注意', B.v(HOME, 'H', ROWS['home_tips'] + i), sum(1 for t in tips if tx(t).startswith('注意')))
    for j in range(N_ACC):
        rr = ROWS['home_acc'] + j
        name = M.acc[j]
        ck.eq(f'{label} 首页⑤ 账户{j + 1}', B.v(HOME, 'A', rr), name)
        if name:
            bal = (M.acc_open[j] + sum(z_['net'] for z_ in M.zj if z_['acct_i'] == j + 1 and z_['ym'] <= x)
                   - sum(z_['net'] for z_ in M.zj if z_['peer_i'] == j + 1 and z_['ym'] <= x))
            ck.eq(f'{label} 首页⑤ {name} 余额', B.v(HOME, 'B', rr), xr(bal))


def check_statement(M, V, B, ck, label):
    view = V['view']
    sel_name = view[3]['cus']
    if sel_name:
        j = first_pos(M.kh_names, sel_name)
    else:
        acts = [q for q in V['kd'] if q['act']]
        j = acts[0]['j'] if acts else -1
    d0 = view[3]['d0'] or V['ms']
    d1 = view[3]['d1'] or V['me']
    s = ROWS['dzd']
    lines = []
    if j >= 0:
        for y in M.ys:
            if y['ok'] and y['cus_i'] == j and d0 <= y['du'] <= d1:
                lines.append((ymo_key(y['du']) * 100000 + y['n'], 'y', y))
        for z_ in M.zj:
            if z_['cls'] == 1 and z_['cus_i'] == j and d0 <= z_['du'] <= d1:
                lines.append((ymo_key(z_['du']) * 100000 + 50000 + z_['n'], 'z', z_))
    lines.sort(key=lambda t: t[0])
    if j > 0:
        c = M.kh[j - 1]
        opn = N(c.get('open'))
        name = c['name']
    else:
        opn = 0
        name = '（客户没对上）' if j == 0 else '（没有客户）'
    before = opn + sum(N(y['v']['rev']) for y in M.ys if y['ok'] and y['cus_i'] == j and y['du'] < d0) - \
        sum(z_['net'] for z_ in M.zj if z_['cls'] == 1 and z_['cus_i'] == j and z_['du'] < d0) if j >= 0 else 0
    rev = sum(l_[2]['v']['rev'] for l_ in lines if l_[1] == 'y' and isnum(l_[2]['v']['rev']))
    rec = sum(l_[2]['net'] for l_ in lines if l_[1] == 'z')
    info = [name, f'{d0.year}年{d0.month}月{d0.day}日 至 {d1.year}年{d1.month}月{d1.day}日', xr(before), xr(rev), xr(rec),
            xr(xr(before) + xr(rev) - xr(rec))]
    for k, v in enumerate(info):
        ck.eq(f'{label} 对账单 表头{k}', B.v(DZD, 'B', s['info'] + k), v)
    bal = xr(before)
    for n, (key, kind, row) in enumerate(lines[:300]):
        rr = s['list0'] + n
        if kind == 'y':
            hv = N(row['v']['rev'])
            want = dict(B=row['du'], C=tx(row.get('route')), D=tx(row.get('vt')), E=N(row.get('trips')), F=N(row.get('tons')),
                        G=N(row['v']['rate']), H=hv, I='', K=tx(row.get('note')))
            bal = xr(bal + hv)
        else:
            want = dict(B=row['du'], C=tx(row.get('memo')), D='收款', E='', F='', G='', H='', I=row['net'], K=tx(row.get('note')))
            bal = xr(bal - row['net'])
        want['J'] = bal
        for col_, v in want.items():
            ck.eq(f'{label} 对账单 第{n + 1}行 {col_}', B.v(DZD, col_, rr), v)
    ck.eq(f'{label} 对账单 列完了', B.v(DZD, 'B', s['list0'] + min(len(lines), 300)), '')
    ck.true(f'{label} 对账单 有行', len(lines) > 0)


def ymo_key(d):
    return (d - D(1899, 12, 30)).days


# ============================================================================= run
def main():
    global CLEAN
    recalc, outdir = sys.argv[1], sys.argv[2]
    CLEAN = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        info = build103.main(outdir, recalc, fill=fill, fill_report=fill_report_for(VIEWS[1]))
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        return
    M = Model()
    ck = Check()
    if '--reuse' not in sys.argv:
        for k, view in enumerate(VIEWS):
            path = os.path.join(outdir, f'test103_v{k + 1}.xlsx')
            info = build103.recalc_merged(path, recalc, fill, fill_report_for(view))
            print(view[0], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '')
            ck.eq(f'{view[0]} 公式错误', info.get('total_errors'), 0)
    else:
        wb = Workbook()
        report103.build_report(wb, ext=False)              # ROWS
    sheets = ENTRY_SHEETS[1:-1] + [HOME, SY, ZC, TJ, LY, BB, DB, CB, YSK, DZD, YFK, ZB]
    for k, view in enumerate(VIEWS):
        B = Book(grab(os.path.join(outdir, f'test103_v{k + 1}.xlsx'), sheets))
        if k == 0:
            check_entry(M, B, ck)
        V = M.view(view[1], view[2])
        V['view'] = view
        check_view(M, V, B, ck, view[0])
    ck.report('A103 test')
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
