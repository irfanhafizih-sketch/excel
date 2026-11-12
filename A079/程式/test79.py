"""Synthetic test of A079 (三家超市): 开账 2025-10-01, six months of books (daily 收银 for the three stores pasted in the system
export format, monthly 进货 / 联营结算 exports, 资金流水, 供应商对账, 调拨, 报损, 库存调整, 月末库存, 挂账, 固定资产, 长期待摊), with a
few rows filled in wrong on purpose. Every report figure is compared with an independent Python model of the same rules.
usage: test79.py <recalc.py> <输出资料夹> [--reuse]        three recalculated views: 2025-12 合计, 2026-03 天一店, 2026-03 合计 (净额法)
       test79.py <recalc.py> <输出资料夹> --pair [--clean]  the two linked books with this data (示范 with --clean)"""
import datetime as dt
import math
import os
import random
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout79 import *
from presets79 import CATEGORIES, ACCOUNTS as PRE_ACC, SUPPLIER_ROWS, EXTRA_PARTIES, DED_MODE, KT_PRESET
import report79
from report79 import ROWS
from rbase79 import HOME, LR, MR, BSH, ZY, QD_V, YSF, GYD, FYF, LYM, JXC, DBS, ZJT, CX

D = dt.date
OPEN = D(2025, 10, 1)
ST = ['玫瑰园店', '天一店', '嘉陵店']
SYSNO = ['00', '01', '02']
INV0 = [900000, 600000, 380000]
MARGIN = [None, None, 0.25]
RATIO = [3, 2, 1]
W = [x / sum(RATIO) for x in RATIO]
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
X = 'X'                                   # marks a row that is filled in wrong on purpose (left out with --clean)


def xr(x, n=2):
    """Excel ROUND (half away from zero)"""
    q = Decimal(1).scaleb(-n)
    return float(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP)) if x >= 0 else -xr(-x, n)


def eom(d):
    return D(d.year + d.month // 12, d.month % 12 + 1, 1) - dt.timedelta(days=1)


def ymi(d):
    return d.year * 100 + d.month


def mi(d):
    return d.year * 12 + d.month - 1


def money(x):
    return f'{x:,.2f}'


def put(ws, row, cols, values):
    for c, v in zip(cols, values):
        if v is not None:
            ws.cell(row, ci(c), v)


# ----------------------------------------------------------------------------- 基础资料
ACC_EXTRA = [('张三代付', '个人代付', '张三先垫的钱（余额为负＝公司欠他）')]
ACC_OPEN = {'银行卡1': (500000, 300000, 200000), '银行卡2': (800000, 0, 0), '微信': (1000, 1000, 1000),
            '现金-玫瑰园店': (5000, 0, 0), '现金-天一店': (0, 3000, 0), '现金-嘉陵店': (0, 0, 2000), '张三代付': (0, -2000, 0)}
ACC_NAMES = [a[0] for a in PRE_ACC] + [a[0] for a in ACC_EXTRA]
ACC_TYPE = {a[0]: a[1] for a in PRE_ACC + [(n, t, x) for n, t, x in ACC_EXTRA]}
CH_RATE = {'银行卡': 0.005, '泰格pay': 0.003, '微信': 0.006, '支付宝': 0.006}
CAT_W = {'广告宣传费': (1, 1, 0)}
G1 = ('010003', '养乐多(中国)投资有限公司成都分公司')
G2 = ('010004', '昆明热朝食品有限公司')
G3 = ('010005', '青岛宏瑞特食品有限公司')
L1 = ('010012', '成都北大荒豆制品')
L2 = ('010013', '成都尚鼎佳商贸有限公司')
SUP_DAYS = {G1[1]: 30, G2[1]: 45}
PARTY_EXTRA = [(None, '团购客户甲', '客户', None), (None, '房东王', '其他', None), (None, '借款人赵', '个人', None)]
QW_ROWS = [  # 门店, 往来单位, 期初应收, 期初应付, 期初其他
    ('玫瑰园店', G1[1], None, 300000, None), ('天一店', G1[1], None, 100000, None), ('嘉陵店', G2[1], None, 50000, None),
    ('玫瑰园店', L1[1], None, 8000, None), ('天一店', '团购客户甲', 6000, None, None), ('玫瑰园店', '房东王', None, None, 20000),
    ('嘉陵店', L2[1], None, None, -3000), ('公共', G3[1], None, 1000, None, X)]
QC_VALS = {'待到账营业款': (12000, 6000, 3000), '其他应收款': (0, 0, 1000), '预付账款': (0, 2000, 0), '短期借款': (0, 50000, 0),
           '应付职工薪酬': (8000, 5000, 3000), '应交税费': (2000, 1000, 500), '预收账款-储值卡': (15000, 5000, 0),
           '预收账款-零钱包': (500, 200, 100), '预收账款-购物券': (60000, 40000, 25000), '实收资本': (1500000, 1000000, 600000)}

# ----------------------------------------------------------------------------- 收银汇总 (system export format, B..BC)
SK_HDR = ['行号', '店号', '店名', '销售日期', '农历日期', '周几', '现金销售', '现金退货', '应交现金', '储值卡', '外卡', '银行卡刷卡', '银行卡扫码',
          '购物券', '支付宝', '微信', '其它付款方式', '实际销售金额', '抹零', '收银合计', '收银笔数', '收银员签名', '支票', '赠送', '非现金退货',
          '合计退货', '收支现金', '非销售交易', '储值卡充值(充入)', '储值卡充值(现金)', '储值卡充值(银行卡)', '储值卡充值(支付宝)', '储值卡充值(微信)',
          '储值卡充值(其他方式)', '计次卡金额', '预定收取现金', '预定转销售现金', '预定取消退回现金', '信用卡金额', '零钱包存入', '零钱包付款', '积分付款',
          '翼支付', '和支付', '云闪付', '电子券', '泰格pay微信', '泰格pay支付宝', '泰格pay云闪付', '泰格pay其他', '手工抹零金额', '赊账', '平台券', '美元']
assert len(SK_HDR) == 54
WEEK = '一二三四五六日'
POS_BASE = (60000, 36000, 22000)
POS_MIX = {'应交现金': 0.22, '外卡': 0.01, '银行卡刷卡': 0.28, '银行卡扫码': 0.03, '信用卡金额': 0.01, '储值卡': 0.02, '购物券': 0.004,
           '支付宝': 0.02, '微信': 0.03, '其它付款方式': 0.002, '零钱包付款': 0.002, '积分付款': 0.003, '云闪付': 0.008,
           '泰格pay微信': 0.25, '泰格pay支付宝': 0.08, '泰格pay云闪付': 0.01}
TOPUPS = ['储值卡充值(现金)', '储值卡充值(银行卡)', '储值卡充值(支付宝)', '储值卡充值(微信)', '储值卡充值(其他方式)']


def pos_day(k, d):
    rnd = random.Random(f'pos|{k}|{d.isoformat()}')
    base = POS_BASE[k] * (0.85 + 0.3 * rnd.random()) * (1.25 if d.weekday() >= 5 else 1)
    v = {c: xr(base * s * (0.8 + 0.4 * rnd.random())) for c, s in POS_MIX.items()}
    v['赊账'] = 300.0 if (k == 2 and d.day == 15) else 0.0
    v['储值卡充值(现金)'] = xr(base * 0.012 * (0.8 + 0.4 * rnd.random()))
    v['储值卡充值(微信)'] = xr(base * 0.010 * (0.8 + 0.4 * rnd.random()))
    v['零钱包存入'] = xr(base * 0.0022 * (0.8 + 0.4 * rnd.random()))
    v['抹零'] = xr(5 + 5 * rnd.random())
    v['赠送'] = 50.0 if (k == 0 and d == D(2026, 1, 15)) else 0.0
    return v


def ch_amount(v, ch):
    cols = next(c[2] for c in CHANNELS if c[0] == ch)
    return sum(v.get(c, 0.0) for c in cols)


def pos_total(v):
    """收银合计 = every payment column except 储值卡充值"""
    return xr(sum(ch_amount(v, c[0]) for c in CHANNELS) - sum(v.get(c, 0.0) for c in TOPUPS))


def days_of(y, m):
    d = D(y, m, 1)
    while d.month == m:
        yield d
        d += dt.timedelta(days=1)


def sk_paste(clean):
    """rows of the pasted 收银汇总 (list of {col: value}); one export per store per month, plus: 天一店 2025-11 pasted twice,
    one day before 开账, numbers as real numbers / dates as real dates in 嘉陵店's exports, a row with an unknown 店号"""
    out = []
    blocks = [(k, y, m) for y, m in MONTHS for k in range(3)]
    blocks.insert(4, (1, 2025, 10))                       # 天一店 2025-10 again (between other exports)
    blocks.insert(0, ('pre', 2025, 9))
    for b in blocks:
        if b[0] == 'pre':
            k, days = 0, [D(2025, 9, 30)]
        else:
            k, days = b[0], list(days_of(b[1], b[2]))
        text = k != 2
        out.append({'B': '收银汇总报表(按日期)'})
        out.append({'B': f'统计时间:从 {days[0]} 到 {days[-1]}  共 {len(days)} 天', 'AC': f'备注:店别:{SYSNO[k]}:{ST[k]};  '})
        out.append({CL(2 + i): h for i, h in enumerate(SK_HDR)})
        tot = {}
        for i, d in enumerate(days, 1):
            v = pos_day(k, d)
            row = dict(v)
            row['应交现金'] = v['应交现金']
            row['现金销售'] = v['应交现金']
            row['现金退货'] = 0.0
            row['收银合计'] = pos_total(v)
            row['实际销售金额'] = xr(row['收银合计'] - v['零钱包存入'] + v['抹零'])
            row['收银笔数'] = 1000 + i
            r = {'B': str(i), 'C': SYSNO[k], 'D': ST[k], 'E': d.isoformat() if text else d, 'G': '周' + WEEK[d.weekday()]}
            for j, h in enumerate(SK_HDR[6:], 6):
                if h in row:
                    r[CL(2 + j)] = money(row[h]) if text else row[h]
                elif h not in ('收银员签名', '农历日期'):
                    r[CL(2 + j)] = '0.00' if text else 0
            out.append(r)
            for h in ('收银合计', '实际销售金额'):
                tot[h] = tot.get(h, 0) + row[h]
        if b[0] == 2 and (b[1], b[2]) == (2026, 3) and not clean:
            out.append({'B': '99', 'C': '09', 'D': '新店', 'E': D(2026, 3, 15), 'J': 100, 'T': 100, 'U': 100, '_x': X})
        out.append({'B': '!', 'C': '小计', 'D': f'{SYSNO[k]}:{ST[k]}', 'T': money(tot['实际销售金额']), 'U': money(tot['收银合计'])})
        out.append({'B': '!', 'C': '合计', 'T': money(tot['实际销售金额']), 'U': money(tot['收银合计'])})
    return out


# ----------------------------------------------------------------------------- 购销进货 (《供应商应付款明细报表》, B..L; N 门店 on the 统计时间 row, O 入账日期)
def month_rev(k, y, m):
    return sum(pos_total(v) - v['零钱包存入'] - sum(v.get(c, 0.0) for c in TOPUPS) for v in (pos_day(k, d) for d in days_of(y, m)))


SUP_MIX = [((G1, 0.5), (G2, 0.3), (G3, 0.2)), ((G1, 0.5), (G2, 0.3), (G3, 0.2)), ((G2, 0.6), (G3, 0.4))]


def purchases(k, y, m):
    tot = round(0.72 * month_rev(k, y, m) / 100) * 100
    return [(s, round(tot * f / 100) * 100) for s, f in SUP_MIX[k]]


def jh_batches(clean):
    """(门店 on the 统计时间 row, 统计起, 统计止, rows); row = ('sub', supplier, amount, paid[, 入账日期]) or
    ('det', supplier, 单号, amount, paid, 应付款日期)"""
    out = []
    for y, m in MONTHS:
        for k in range(3):
            d0, d1 = D(y, m, 1), eom(D(y, m, 1))
            rows = [('sub', s, a, a if s == G2 else 0) for s, a in purchases(k, y, m)]
            if (k, y, m) == (1, 2025, 11):          # 天一店 2025-11 exported with the 明细 (单号) lines
                rows = []
                for s, a in purchases(k, y, m):
                    if s == G3:
                        rows += [('det', s, 'JH2511031', a - 3000, 0, D(2025, 11, 20)), ('det', s, 'JH2511032', 3000, 0, D(2025, 12, 2))]
                    else:
                        rows += [('det', s, f'JH25110{len(rows) + 1}', a + 300, 0, D(2025, 11, 12)),
                                 ('det', s, f'JH25110{len(rows) + 2}', -300, 0, D(2025, 11, 25))]
                    rows.append(('sub', s, a, 0))
            out.append((ST[k], d0, d1, rows))
    out.insert(3, ('玫瑰园店', D(2025, 10, 1), D(2025, 10, 31), out[0][3]))          # 玫瑰园店 2025-10 pasted again
    out.append(('公共', D(2026, 1, 1), D(2026, 1, 31), [('sub', G3, 6000, 0)]))     # 不能按店导出的：公共，按比例分
    extra = [('sub', G1, 4500, 0), ('sub', L1, 1000, 0)]
    if not clean:
        extra.insert(1, ('sub', ('099999', '不存在供应商'), 700, 0, None, X))
    out.append(('嘉陵店', D(2026, 2, 1), D(2026, 2, 28), extra))
    out.append(('玫瑰园店', D(2025, 9, 1), D(2025, 9, 30), [('sub', G1, 9999, 0)]))   # 开账以前
    out.append(('天一店', D(2026, 3, 1), D(2026, 3, 31), [('sub', ('020002', '南充市高坪区普鑫食品有限公司'), 2000, 0, D(2026, 3, 5))]))
    return out


def jh_paste(clean):
    out = []
    for store, d0, d1, rows in jh_batches(clean):
        out.append({'B': '供应商应付款明细报表'})
        out.append({'B': f'统计时间:从 {d0} 到 {d1}  共 {(d1 - d0).days + 1} 天', 'G': '备注:供应商类型:供货商;  ', 'N': store})
        out.append({c: h for c, h in zip('BCDEFGHIJKL', ['行号', '供应商', '供应商名称', '单号', '单据金额', '已付金额', '未付金额', '币种', '折扣率', '应付款日期', '备注'])})
        n, tot = 0, 0.0
        for row in rows:
            if row[0] == 'det':
                _, s, doc, a, paid, due = row
                n += 1
                out.append({'B': str(n), 'C': s[0], 'D': s[1], 'E': doc, 'F': money(a), 'G': money(paid), 'H': money(a - paid), 'I': 'RMB', 'J': '100%',
                            'K': due.isoformat()})
            else:
                s, a, paid = row[1], row[2], row[3]
                r = {'C': '供应商小计:', 'D': f'[{s[0]}]{s[1]}', 'F': money(a), 'G': money(paid), 'H': money(a - paid)}
                if len(row) > 4 and row[4]:
                    r['O'] = row[4]
                if len(row) > 5:
                    r['_x'] = row[5]
                out.append(r)
                tot += a
        out.append({'C': '合计(RMB):', 'F': money(tot)})
    return out


# ----------------------------------------------------------------------------- 联营结算 (《供应商结算》, B..AR)
LY_HDR = ['行号', '扣点金额', '开始日期', '帐款状态', '结束日期', '专柜编码', '专柜名称', '分店编号', '分店名称', '专柜商', '正常销售金额', '特价销售金额',
          '销售数量', '保底金额', '固定租金', '结算金额', '返还金额', '应付款号', '现金付款金额', '银行卡付款金额', '储值卡付款金额', '购物券付款金额',
          '其它付款方式金额', '银行卡费率', '储值卡费率', '购物券费率', '其它付款方式费率', '银行卡手续费', '储值卡手续费', '购物券手续费', '其它付款方式手续费',
          '泰格pay付款金额', '泰格pay费率', '泰格pay手续费', '微信付款金额', '微信费率', '微信手续费', '支付宝付款金额', '支付宝费率', '支付宝手续费',
          '信用卡金额', '信用卡费率', '信用卡手续费']
assert len(LY_HDR) == 43


def ly_rows(clean):
    """(分店编号, 分店名称, 专柜, 开始, 结束, 正常销售, 特价销售, 固定租金, 结算金额(扣点), 银行卡手续费, 返还金额, 应付款号[, X])"""
    out, n = [], 0
    for y, m in MONTHS:
        d0, d1 = D(y, m, 1), eom(D(y, m, 1))
        for k in range(3):
            n += 1
            sales = round(0.04 * month_rev(k, y, m))
            comm = round(sales * 0.1, 2)
            out.append((SYSNO[k] if k != 2 else '', ST[k], L1, d0, d1, sales - 800, 800, 0, comm, 0, xr(sales - comm), f'CT{n:04d}'))
        if m in (11, 2):
            n += 1
            out.append(('00', '玫瑰园店', L2, d0, d1, 12000, 0, 500, 1200, 20, 10280, f'CT{n:04d}'))
    out.insert(5, out[0])                                                       # 应付款号一样的又贴了一次
    out.append(('01', '天一店', L2, D(2026, 3, 1), D(2026, 3, 31), 6000, 0, 0, 600, 0, 5300, 'CT0901'))   # 返还对不上（差 100）
    if not clean:
        out.append(('09', '新店', L2, D(2026, 3, 1), D(2026, 3, 31), 1000, 0, 0, 100, 0, 900, 'CT0902', X))
    return out


def ly_paste(clean):
    out = [{'B': '供应商结算'}, {'B': '查询时间:2026-04-02 10:00:00'}, {CL(2 + i): h for i, h in enumerate(LY_HDR)}]
    tot = [0.0, 0.0]
    for i, r in enumerate(ly_rows(clean), 1):
        no, nm_, s, d0, d1, normal, special, rent, comm, fee, ret, doc = r[:12]
        row = {'B': str(i), 'C': f'{comm:,.4f}', 'D': d0.isoformat(), 'E': '已结转未付款', 'F': d1.isoformat(), 'G': s[0], 'H': s[1][:6],
               'I': no, 'J': nm_, 'K': f'{s[0]}:{s[1]}', 'L': money(normal), 'M': money(special), 'N': '100.00', 'O': '0.00', 'P': money(rent),
               'Q': money(comm), 'R': money(ret), 'S': doc, 'AC': money(fee)}
        if len(r) > 12:
            row['_x'] = r[12]
        out.append(row)
        tot[0] += comm
        tot[1] += ret
    out.append({'C': money(tot[0]), 'D': '合计:', 'Q': money(tot[0]), 'R': f'{tot[1]:.2f}'})
    return out


# ----------------------------------------------------------------------------- 资金流水
# (日期, 门店, 账户, 类别, 往来单位, 收银渠道, 营业日期起, 营业日期止, 报销人员, 摘要, 收入, 支出, 手续费, 对方账户, 对方门店[, X])
def month_pos(k, y, m, ch, d0=None, d1=None):
    tot = 0.0
    for d in days_of(y, m):
        if (d0 is None or d >= d0) and (d1 is None or d <= d1):
            tot += ch_amount(pos_day(k, d), ch)
    return tot


def zj_rows(clean):
    z = []
    add = lambda *a: z.append(a)
    for i, (y, m) in enumerate(MONTHS):
        last = eom(D(y, m, 1)).day
        for a_, b_ in ((1, 7), (8, 14), (15, 21), (22, 28), (29, last)):
            if a_ > last:
                continue
            d0, d1 = D(y, m, a_), D(y, m, min(b_, last))
            nd = d1 + dt.timedelta(days=1)                 # a week's money arrives the next day
            for k in range(3):
                cash = xr(month_pos(k, y, m, '现金', d0, d1))
                add(nd, ST[k], f'现金-{ST[k]}', '收银到账', None, '现金', d0, d1, None, f'{d0.month}/{d0.day}-{d1.day} 收银现金', cash, None, None, None, None)
                add(nd, ST[k], f'现金-{ST[k]}', '内部转账', None, None, None, None, None, '现金存银行', None, cash, None, '银行卡1', None)
            for ch, acct in (('银行卡', '银行卡1'), ('泰格pay', '银行卡2'), ('微信', '微信'), ('支付宝', '支付宝'), ('外卡', '银行卡1'), ('云闪付等', '银行卡2'),
                             ('其他付款', '银行卡1')):
                tot = sum(month_pos(k, y, m, ch, d0, d1) for k in range(3))
                fee = xr(tot * CH_RATE.get(ch, 0))
                add(nd, None, acct, '收银到账', None, ch, d0, d1, None, f'{d0.month}/{d0.day}-{d1.day} {ch}结算（三家店）', xr(tot - fee), None, fee or None, None, None)
        for k, (rent, wage) in enumerate(((60000, 150000), (40000, 100000), (25000, 60000))):
            add(D(y, m, 5), ST[k], '银行卡1', '房租', '房东王' if k == 0 else None, None, None, None, None, f'{m}月房租', None, rent, None, None, None)
            add(D(y, m, 15), ST[k], '银行卡1', '人工工资', None, None, None, None, None, f'{m}月工资', None, wage, None, None, None)
        add(D(y, m, 25), '公共', '银行卡1', '水电费', None, None, None, None, None, f'{m}月水电（三家店）', None, 45000, None, None, None)
        for k, amt in enumerate((7000, 4000, 2500)):
            add(D(y, m, 20), ST[k], '银行卡1', '售卡售券', None, None, None, None, None, f'{m}月团购卖购物券', amt, None, None, None, None)
        if i > 0:                                          # 付上个月的货款、联营结算款
            py, pm = MONTHS[i - 1]
            for k in range(3):
                for s, a in purchases(k, py, pm):
                    add(D(y, m, 10), ST[k], '银行卡2' if k == 0 else '银行卡1', '付供应商货款', s[1], None, None, None, None, f'付{pm}月货款', None, a, None, None, None)
            paid = set()
            for r in ly_rows(True):
                if r[4].year == py and r[4].month == pm and r[11] not in paid and r[11] != 'CT0901':
                    paid.add(r[11])
                    k = ST.index(r[1])
                    add(D(y, m, 12), ST[k], '银行卡1', '付供应商货款', r[2][1], None, None, None, None, f'付{pm}月联营结算 {r[11]}',
                        None, r[10], None, None, None)
    # 其他（每一种类型、几种分摊）
    z += [
        (D(2025, 10, 10), '玫瑰园店', '银行卡1', '付供应商货款', G1[1], None, None, None, None, '付开账时欠的货款', None, 300000, None, None, None),
        (D(2025, 10, 10), '天一店', '银行卡1', '付供应商货款', G1[1], None, None, None, None, '付开账时欠的货款', None, 100000, None, None, None),
        (D(2025, 10, 10), '嘉陵店', '银行卡1', '付供应商货款', G2[1], None, None, None, None, '付开账时欠的货款', None, 50000, None, None, None),
        (D(2025, 10, 8), '玫瑰园店', '银行卡2', '其他往来', '房东王', None, None, None, None, '交押金', None, 5000, None, None, None),
        (D(2025, 10, 10), '玫瑰园店', '银行卡1', '内部转账', None, None, None, None, None, '转到银行卡2', None, 20000, None, '银行卡2', None),
        (D(2025, 11, 10), '公共', '银行卡1', '广告宣传费', None, None, None, None, None, 'DM 海报（按类别比例）', None, 6000, None, None, None),
        (D(2025, 11, 12), '玫瑰园店', '银行卡2', '购置设备装修', None, None, None, None, None, '冷柜（还欠 5000）', None, 40000, None, None, None),
        (D(2025, 11, 15), '嘉陵店', '现金-嘉陵店', '办公费', None, None, None, None, '赵鸿林', '办公用品', None, 800, None, None, None),
        (D(2025, 11, 30), None, '银行卡2', '收银到账', None, '泰格pay', None, None, None, '泰格pay 补结算（没填营业日期＝到账那个月）', 5000, None, 15, None, None),
        (D(2025, 12, 1), '天一店', '银行卡1', '借入款', '借款人赵', None, None, None, None, '借款', 20000, None, None, None, None),
        (D(2025, 12, 5), '天一店', '银行卡1', '收客户欠款', '团购客户甲', None, None, None, None, '收团购款', 4000, None, None, None, None),
        (D(2025, 12, 12), '公共', '银行卡1', '购置设备装修', None, None, None, None, None, '装修款（还欠 6000）', None, 30000, None, None, None),
        (D(2025, 12, 20), '天一店', '现金-天一店', '废品收入', None, None, None, None, None, '卖纸箱', 600, None, None, None, None),
        (D(2025, 12, 28), '嘉陵店', '银行卡1', '股东投入', None, None, None, None, None, '股东投钱', 50000, None, None, None, None),
        (D(2025, 12, 31), '天一店', '微信', '收银到账', None, '微信', None, None, None, '微信提现（只有天一店的）', 3000, None, None, None, None),
        (D(2026, 1, 8), '嘉陵店', '现金-嘉陵店', '其他往来', L2[1], None, None, None, None, '退质保金', None, 1000, None, None, None),
        (D(2026, 1, 10), None, '银行卡1', '水电费', None, None, None, None, None, '门店没选（按公共比例）', None, 3000, None, None, None),
        (D(2026, 1, 16), None, '银行卡1', '收银到账', None, '微信', D(2026, 1, 15), None, None, '微信 1/15 一天的', 2500, None, 7.5, None, None),
        (D(2026, 1, 20), '天一店', '银行卡1', '水电费', None, None, None, None, None, '水电退款', 200, None, None, None, None),
        (D(2026, 1, 25), '天一店', '现金-天一店', '付挂账款', '赵鸿林', None, None, None, '赵鸿林', '付报销款', None, 1200, None, None, None),
        (D(2026, 2, 5), '天一店', '张三代付', '维修费', None, None, None, None, None, '张三先垫的维修费', None, 500, None, None, None),
        (D(2026, 2, 10), None, '银行卡1', '收银到账', None, '云闪付等', D(2025, 9, 1), D(2025, 9, 5), None, '云闪付（营业日期填错了，那几天没有收银）', 800, None, None, None, None),
        (D(2026, 2, 20), '天一店', '银行卡1', '售卡售券', None, None, None, None, None, '团购卖储值卡', 5000, None, None, None, None),
        (D(2026, 2, 25), '嘉陵店', '现金-嘉陵店', '资产处置收款', None, None, None, None, None, '卖旧货架（还差 1000）', 2000, None, None, None, None),
        (D(2026, 2, 28), '天一店', '银行卡1', '归还借款', '借款人赵', None, None, None, None, '还一半', None, 10000, None, None, None),
        (D(2026, 3, 5), '公共', '银行卡1', '收银到账', None, '支付宝', None, None, None, '支付宝补结算（公共）', 1000, None, None, None, None),
        (D(2026, 3, 10), '公共', '银行卡1', '专柜场地租金', None, None, None, None, None, '外租摊位', 3600, None, None, None, None),
        (D(2026, 3, 12), '嘉陵店', '现金-嘉陵店', '收客户欠款', '收银赊账', None, None, None, None, '收赊账', 300, None, None, None, None),
        (D(2026, 3, 15), '天一店', '银行卡1', '内部转账', None, None, None, None, None, '天一店还玫瑰园店调货款', None, 3000, None, '银行卡2', '玫瑰园店'),
        (D(2026, 3, 25), '玫瑰园店', '银行卡2', '分红/股东取款', None, None, None, None, None, '股东取款', None, 10000, None, None, None),
        (D(2026, 3, 28), '玫瑰园店', '现金-玫瑰园店', '办公费', None, None, None, None, '赵鸿林', '报销打印纸', None, 300, None, None, None),
        (D(2026, 4, 3), '玫瑰园店', '银行卡1', '房租', None, None, None, None, None, '4月（选3月时不算）', None, 1000, None, None, None),
    ]
    if not clean:
        z += [(D(2026, 3, 18), '天一店', '银行卡1', '内部转账', None, None, None, None, None, '对方账户打错', None, 1000, None, '不存在的卡', None, X),
              (D(2026, 1, 30), '玫瑰园店', '银行卡1', None, None, None, None, None, None, '类别没选', None, 700, None, None, None, X),
              (D(2026, 2, 12), '嘉陵店', '银行卡1', '不存在类别', None, None, None, None, None, '类别打错', None, 400, None, None, None, X),
              (D(2026, 3, 8), '玫瑰园店', '银行卡1', '付供应商货款', None, None, None, None, None, '付款没选往来单位', None, 1500, None, None, None, X),
              (D(2026, 3, 20), None, '银行卡1', '收银到账', None, None, None, None, None, '收银到账没选渠道', 1234, None, None, None, None, X)]
    return z


# ----------------------------------------------------------------------------- 手填的其他表
DZ_ROWS = [  # 对账日期, 门店, 账期, 供应商编码, 销售金额, 应付金额, {扣款项目: 金额}, 状态[, X]
    (D(2025, 11, 30), '玫瑰园店', '2025-10', G1[0], None, 12000, {'后台返点': 600, '新品费': 1000}, '已对账待付款'),
    (D(2025, 12, 31), '天一店', '2025-11', G3[0], None, 3000, {'堆头及端架': 300, '质保金': 200}, '已付款'),
    (D(2026, 2, 28), '玫瑰园店', '2026-01', L1[0], 32000, 28800, {'水电费': 500, '付款抹零': 0.5, 'DM宣传费': 400}, '部分付款'),
    (D(2026, 3, 31), '嘉陵店', '2026-02', G2[0], None, 4500, {'负毛利冲平': 150}, None),
    (D(2026, 3, 15), '公共', '2026-02', G2[0], None, 100, {'新品费': 100}, None, X)]
class Party(str):
    """库存调整 漏录进货: the 供应商 typed on the right of the pasted row"""


def py_row(no, store, sku, name, batch, date, book, real, cost, price, amt=None):
    q_ = real - book
    return [None, no, store, sku, '69' + sku, name, batch, date, book, real, q_, cost, price,
            q_ * cost if amt is None else amt, q_ * price, real * cost, real * price]


PY_HDR = [None, '行号', '仓库名称', '货号', '商品条码', '商品名称', '盘点批号', '盘点日期', '电脑库存', '实盘库存', '盈亏数量', '成本价', '零售价',
          '成本价盈亏金额', '售价盈亏金额', '成本价盘点金额', '售价盘点金额']
PY_1 = [py_row(1, '玫瑰园店', '10001', '矿泉水', 'PD2512001', '2025-12-31', 120, 118, 1.5, 2),
        py_row(2, '玫瑰园店', '10002', '方便面', 'PD2512001', '2025-12-31', 50, 53, 2.35, 3.5),
        py_row(3, '玫瑰园店', '10003', '洗衣液', 'PD2512001', '2025-12-31', 10, 10, 18.6, 25),
        py_row(4, '玫瑰园店', '10004', '牛肉干', 'PD2512001', '2025-12-31', 40, 27, 12.3456, 20, amt='-160.4928')]
BS_HDR = ['操作日期', '仓库名称', '单号', '数量', '金额', '零售价', '零售金额', '报损原因', '主供应商名称', '申请人']
LQ_HDR = ['仓库名称', '领用日期', '单据编号', '数量', '零售价', '售价金额', '实际价', '实际金额']
# 系统导出原样贴在 A4（每一块＝贴一次；X＝故意填错的，--clean 不放）
DB_PASTE = [
    ['调拨日期', '单号', '调出门店', '调入门店', '数量', '成本金额', '备注'],
    [D(2025, 11, 18), 'DB001', '玫瑰园店', '天一店', 10, 5000, None],
    [D(2025, 11, 18), 'DB001', '玫瑰园店', '天一店', 2, '600.00', '同一张单的第二个商品'],
    [D(2026, 2, 8), 'DB002', '02', '玫瑰园店', 4, 2000, '调出写的是店号'],
    [D(2025, 9, 20), 'DB000', '天一店', '嘉陵店', 1, 100, '开账以前'],
    [None, '合计', None, None, 17, 7700, None],
    [],
    ['单号', '调拨日期', '调入门店', '调出门店', '成本金额', '数量', '备注'],          # 第二次贴：栏位顺序不一样
    ['DB001', '2025-11-18', '天一店', '玫瑰园店', '5,000.00', 10, '上面贴过了'],
    ['DB004', '2026-01-15', '天一店', '嘉陵店', '1,234.50', 3, '文字日期、文字金额'],
    ['DB007', '2026-03-12', '玫瑰园店', '嘉陵店', 0, 2, '赠品，成本 0'],
    ['DB005', '2026-03-09', '天一店', '天一店', 100, 1, None, X],
    ['DB006', '2026-03-10', '天一店', '甲店', 50, 1, None, X],
    [None, None, None, None, '6,334.50', 16, None]]
PY_PASTE = [
    ['盘盈盘亏明细报表'], ['打印日期：2026-01-05'],
    PY_HDR, *PY_1,
    [None, None, '仓库小计:', None, None, None, None, None, None, None, -12, None, None, -156.4428],
    [None, None, '合计:', None, None, None, None, None, None, None, -12, None, None, -156.4428],
    [],
    PY_HDR,                                                                              # 一次导出两家店
    py_row(1, '天一店', '10001', '矿泉水', 'PD2601001', '2026-01-31', 300, 305, 1.5, 2),
    py_row(2, '天一店', '10005', '酱油', 'PD2601001', '2026-01-31', 60, 52, 12.1, 16),
    [None, None, '仓库小计:', None, None, None, None, None, None, None, -3, None, None, -89.3],
    py_row(3, '02', '10001', '矿泉水', 'PD2603001', '2026-03-31 18:20:00', 200, 196, 312.6, 400, amt='-1,250.40'),
    py_row(4, '嘉陵店', '10006', '大米', 'PD2603001', '2026-03-31', 30, 31, 33.3, 45),
    py_row(5, '嘉陵店', '10007', '食用油', 'PD2509001', '2025-09-30', 9, 8, 50, 60),
    py_row(6, '总仓', '10008', '白糖', 'PD2603001', '2026-03-31', 5, 4, 20, 25) + [X],
    [None, None, '仓库小计:', None, None, None, None, None, None, None, -4, None, None, -1287.1],
    [None, None, '合计:', None, None, None, None, None, None, None, -7, None, None, -1376.4],
    [],
    PY_HDR, *PY_1]                                                                       # 2025-12 那次又贴了一次
BS_PASTE = [
    BS_HDR,
    ['2025-12-10 09:12:30', '玫瑰园店', 'BS001', 20, 800, 5, 100, '过期', '养乐多', '张三'],
    ['2025-12-10 09:12:30', '玫瑰园店', 'BS001', 5, 150, 4, 20, '过期', '养乐多', '张三'],
    ['2026-03-11 14:05:00', '01', 'BS002', 3, 300, 150, 450, '破损', None, '李四'],
    [None, None, None, 28, 1250, None, 570, None, None, None],
    [],
    BS_HDR,                                                                              # 导出的日期跟上一次重叠
    ['2025-12-10 09:12:30', '玫瑰园店', 'BS001', 20, 800, 5, 100, '过期', '养乐多', '张三'],
    ['2026-02-20 15:30:12', '嘉陵店', 'BS003', 12, '1,050.00', 120, 1440, '变质', None, '王五'],
    ['2026-02-21 10:00:00', '嘉陵店', 'BS004', 1, 0, 6, 6, '破损', None, '王五'],
    ['abc', '天一店', 'BS005', 1, 20, 30, 30, '过期', None, '李四', X],
    ['合计', None, None, 34, 1870, None, 1576, None, None, None]]
KC_PASTE = [
    ['日期', '单号', '门店', '类型', '数量', '成本金额', '说明', '经办人'],
    [D(2025, 12, 31), 'KC001', '玫瑰园店', '盘亏', 10, 1200, '年底盘点', '王五'],
    [D(2026, 1, 31), 'KC002', '天一店', '盘盈', 4, 400, '盘点', None],
    [D(2026, 2, 20), 'KC003', '嘉陵店', '漏录进货', 50, 2500, '系统漏录', None, Party(G2[1])],
    [D(2026, 3, 31), 'KC004', '玫瑰园店', '其他调整', None, -300, '调整', None],
    [D(2026, 3, 15), 'KC005', '天一店', '负库存补平', 2, 56.8, '退供商已退货再出售', None],
    ['2026-03-20', None, '嘉陵店', '报损', 1, -80, '没有单号、类型不在表里', None],
    [D(2026, 2, 25), 'KC006', '嘉陵店', '漏录进货', 10, 1000, '没填供应商', None, X],
    [],
    ['日期', '单号', '门店', '类型', '数量', '成本金额', '说明', '经办人'],
    [D(2025, 12, 31), 'KC001', '玫瑰园店', '盘亏', 10, 1200, '年底盘点', '王五'],
    [D(2026, 1, 31), 'KC002', '天一店', '盘盈', 4, '400', '盘点', None],
    [D(2026, 3, 25), 'KC007', '天一店', None, 1, -45, '没有类型', None]]
LQ_PASTE = [
    LQ_HDR,
    ['玫瑰园店', D(2025, 12, 5), 'LY001', 10, 12, 120, 8.55, 85.5],
    ['玫瑰园店', D(2026, 1, 8), 'LY002', 2, 80, 160, 60, 120],
    ['玫瑰园店', D(2026, 1, 8), 'LY002', 4, 15, 60, 11.4, 45.6],
    ['天一店', dt.datetime(2026, 2, 14, 10, 30), 'LY003', 20, 20, 400, 15, 300],
    ['嘉陵店', D(2026, 3, 3), 'LY004', 100, 16, 1600, 12, '1,200.00'],
    [None, None, '合计', 136, None, 2340, None, 1751.1],
    [],
    LQ_HDR,
    ['玫瑰园店', D(2026, 1, 8), 'LY002', 2, 80, 160, 60, 120],
    ['天一店', D(2026, 2, 20), 'LY003', 5, 20, 100, 15, 75],                 # 同一张单号、另一天：照算
    ['天一店', D(2026, 3, 20), 'LY005', 3, 30, 90, 22, 66],
    ['嘉陵店', D(2026, 3, 21), 'LY006', 1, 5, 5, 0, 0],
    ['公共', D(2026, 3, 22), 'LY007', 1, 50, 50, 40, 40, X]]
PASTES = {DB: DB_PASTE, PY: PY_PASTE, BS: BS_PASTE, KC: KC_PASTE, LQ: LQ_PASTE}


def sheet_rows(block, clean):
    """the rows as they end up on the sheet from A4: (values A.., 供应商) — X rows left out with --clean"""
    out = []
    for r in block:
        r = list(r)
        if r and r[-1] == X:
            if clean:
                continue
            r = r[:-1]
        party = None
        if r and isinstance(r[-1], Party):
            party = str(r[-1])
            r = r[:-1]
        out.append((r, party))
    return out


def paste_block(ws, rows, party_col=None):
    for i, (vals, party) in enumerate(rows):
        for c, v in enumerate(vals, 1):
            if v is not None:
                ws.cell(R0 + i, c, v)
        if party is not None and party_col:
            ws[f'{party_col}{R0 + i}'] = party


YK_ROWS = [  # 门店, 月份, 库存金额, 来源[, X]
    ('玫瑰园店', D(2025, 12, 31), 960000, '系统库存'), ('玫瑰园店', D(2026, 2, 28), 940000, '盘点'), ('天一店', D(2025, 12, 31), 610000, '盘点'),
    ('天一店', D(2025, 12, 15), 999999, '盘点', X), ('玫瑰园店', D(2025, 9, 30), 1, '系统库存', X)]
GZ_ROWS = [  # 日期, 门店, 类别, 往来单位, 报销人员, 摘要, 金额[, X]
    (D(2025, 12, 20), '天一店', '办公费', '赵鸿林', '赵鸿林', '报销办公用品', 1200),
    (D(2026, 1, 31), '公共', '物业费', '房东王', None, '1月物业费', 3000),
    (D(2026, 2, 28), '嘉陵店', '专柜场地租金', '团购客户甲', None, '外租摊位（还没收）', 1000),
    (D(2026, 3, 1), '玫瑰园店', '付供应商货款', G1[1], None, '付款不该记这里', 500, X)]
GD_ROWS = [  # 编号, 门店, 名称, 类别, 购置日期, 原值, 净残值率, 年限, 开账前已提, 处置日期, 处置价款
    ('GD01', '玫瑰园店', '收银机', '收银设备', D(2024, 6, 15), 12000, 0.05, 3, None, None, None),
    ('GD02', '玫瑰园店', '冷柜', '冷柜冷库', D(2025, 11, 10), 45000, 0.05, 5, None, None, None),
    ('GD03', '嘉陵店', '货架', '货架', D(2023, 3, 1), 20000, 0, 5, None, D(2026, 2, 20), 3000),
    ('GD04', '公共', '配送车', '车辆', D(2025, 8, 1), 60000, 0.05, 4, None, None, None)]
TX_ROWS = [  # 编号, 门店, 名称, 原值, 开始摊销月份, 月数, 开账前已摊
    ('TX01', '公共', '三店装修', 36000, D(2025, 12, 1), 36, None), ('TX02', '天一店', '天一店装修', 24000, D(2024, 10, 1), 24, None)]


def keep(rows, clean):
    return [r for r in rows if not (clean and r[-1] == X)]


def strip(r):
    return r[:-1] if r and r[-1] == X else r


def paste_rows(ws, rows, row0=R0):
    for i, r in enumerate(rows):
        for c, v in r.items():
            if not c.startswith('_'):
                ws[f'{c}{row0 + i}'] = v


def fill_entry(wb, clean=False, ly_mode=None):
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = '测试超市'
    jc[f'B{SET["open"]}'] = OPEN
    jc[f'B{SET["maker"]}'] = '测试'
    if ly_mode:
        jc[f'B{SET["ly"]}'] = ly_mode
    for k in range(3):
        r = ST0 + k
        put(jc, r, [STc['sysno'], STc['sysname'], STc['inv0'], STc['ratio']], [SYSNO[k], ST[k], INV0[k], RATIO[k]])
        if MARGIN[k] is not None:
            jc[f'{STc["margin"]}{r}'] = MARGIN[k]
    for i, (n, t, note) in enumerate(ACC_EXTRA):
        r = ACC0 + len(PRE_ACC) + i
        put(jc, r, [ACCc['name'], ACCc['type'], ACCc['note']], [n, t, note])
    for r in range(ACC0, ACC1 + 1):
        n = jc[f'{ACCc["name"]}{r}'].value
        if n in ACC_OPEN:
            put(jc, r, [ACCc['o1'], ACCc['o2'], ACCc['o3']], list(ACC_OPEN[n]))
    hs = wb[HS]
    for i, c in enumerate(CHANNELS):
        if c[0] in CH_RATE:
            hs[f'D{CH0 + i}'] = CH_RATE[c[0]]
    lb = wb[LB]
    for r in range(R0, LB1 + 1):
        if lb[f'A{r}'].value in CAT_W:
            put(lb, r, 'CDE', list(CAT_W[lb[f'A{r}'].value]))
    wl = wb[WL]
    n0 = R0 + len(SUPPLIER_ROWS) + len(EXTRA_PARTIES)
    for i, p in enumerate(PARTY_EXTRA):
        put(wl, n0 + i, 'ABCD', list(p))
    for r in range(R0, n0):
        if wl[f'B{r}'].value in SUP_DAYS:
            wl[f'E{r}'] = SUP_DAYS[wl[f'B{r}'].value]
    qw = wb[QW]
    for i, q in enumerate(keep(QW_ROWS, clean)):
        put(qw, R0 + i, 'ABCDE', list(strip(q)))
    qc = wb[QC]
    for i, (item, side) in enumerate(QC_ITEMS):
        if item in QC_VALS:
            put(qc, QC0 + i, 'CDE', list(QC_VALS[item]))
    paste_rows(wb[SK], sk_paste(clean))
    paste_rows(wb[JH], jh_paste(clean))
    paste_rows(wb[LY], ly_paste(clean))
    zj = wb[ZJ]
    for i, z in enumerate(keep(zj_rows(clean), clean)):
        put(zj, R0 + i, 'ABCDEFGHIKLMNOP', list(strip(z)))
    dz = wb[DZ]
    i0 = ci(DZc['d0'])
    for i, d in enumerate(keep(DZ_ROWS, clean)):
        d = strip(d)
        put(dz, DZ0 + i, 'ABCDEF', list(d[:6]))
        for item, amt in d[6].items():
            dz.cell(DZ0 + i, i0 + DED_ITEMS.index(item), amt)
        if d[7]:
            dz[f'{DZ_AFTER["status"]}{DZ0 + i}'] = d[7]
    for sheet, block in PASTES.items():
        paste_block(wb[sheet], sheet_rows(block, clean), KCc['party_in'] if sheet == KC else None)
    for sheet, rows, cols in ((YK, YK_ROWS, 'ABCD'), (GZ, GZ_ROWS, 'ABCDEFG'), (GD, GD_ROWS, 'ABCDEFGHIJK'), (TX, TX_ROWS, 'ABCDEFG')):
        ws = wb[sheet]
        for i, row in enumerate(keep(rows, clean)):
            put(ws, R0 + i, cols, list(strip(row)))


VIEW = {'y': 2026, 'm': 3, 'store': '合计', 'ly': '总额法'}
GYD_SUP = G1[1]
CX_FILTER = {'B3': None, 'B4': '水电费'}


def fill_report(wb):
    wb[HOME]['B4'] = VIEW['y']
    wb[HOME]['D4'] = VIEW['m']
    wb[HOME]['F4'] = VIEW['store']
    wb[GYD]['B3'] = GYD_SUP
    for ref, v in CX_FILTER.items():
        if v is not None:
            wb[CX][ref] = v


# ----------------------------------------------------------------------------- independent model
CAT_TYPE = {c[0]: c[1] for c in CATEGORIES}
CH_NAMES = [c[0] for c in CHANNELS]
CH_MODE = {c[0]: c[1] for c in CHANNELS}
OPEN_MI = mi(OPEN)
OPEN_YM = ymi(OPEN)
PARTIES = [(s[0], s[1], '供应商', s[2]) for s in SUPPLIER_ROWS] + [(p[0], p[1], p[2], p[3]) for p in EXTRA_PARTIES] + list(PARTY_EXTRA)
PARTY_NAMES = [p[1] for p in PARTIES]
PARTY_KIND = {p[1]: p[2] for p in PARTIES}
PARTY_MODE = {p[1]: p[3] for p in PARTIES}
CODE2NAME = {p[0]: p[1] for p in PARTIES if p[0]}
FAR = 99999


def num(v):
    if v is None or v == '':
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(',', ''))
    except ValueError:
        return 0.0


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, D):
        return v
    s = str(v or '')
    try:
        return D(int(s[0:4]), int(s[5:7]), int(s[8:10]))
    except ValueError:
        return None


def store_of(no, nm_):
    no, nm_ = str(no or '').strip(), str(nm_ or '').strip()
    if no in SYSNO:
        return SYSNO.index(no)
    return ST.index(nm_) if nm_ in ST else None


def cat_w(cat):
    w = CAT_W.get(cat)
    return [x / sum(w) for x in w] if w and sum(w) > 0 else list(W)


def onehot(k):
    return [1.0 if j == k else 0.0 for j in range(3)]


def share(store, w=None):
    return onehot(ST.index(store)) if store in ST else list(w or W)


def first_header(rows, need):
    for i, r in enumerate(rows):
        vals = set(str(v) for v in r.values())
        if all(n in vals for n in need):
            return i, {str(v): c for c, v in r.items() if not c.startswith('_')}
    return None, {}


KT_DIR = {n: d for n, d, _ in KT_PRESET}
FIELDS = {DB: DB_FIELDS, PY: PY_FIELDS, BS: BS_FIELDS, KC: KC_FIELDS, LQ: LQ_FIELDS}
ANCHORS = {DB: DB_ANCHORS, PY: PY_ANCHORS, BS: BS_ANCHORS, KC: KC_ANCHORS, LQ: LQ_ANCHORS}
STORE_TIPS = {PY: ('盘点日期', '成本价盈亏金额', '（这一批盘点上面贴过了', None),
              BS: ('操作日期', '金额', '（同一天同一张单号上面贴过了', '注意：金额是 0'),
              LQ: ('领用日期', '实际金额', '（同一天同一张单据编号上面贴过了', '注意：实际金额是 0')}


def tx(v):
    return '' if v is None else str(v).strip()


def store_x(v):
    s_ = tx(v)
    if s_ in ST:
        return ST.index(s_)
    return SYSNO.index(s_) if s_ in SYSNO else None


def dval_x(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, D):
        return v
    s_ = tx(v)
    try:
        return D(int(s_[0:4]), int(s_[5:7]), int(s_[8:10]))
    except ValueError:
        return None


def paste_model(sheet, rows):
    """what every pasted row should show: 表头 / 合计 / data, the store, date, amount, whether it counts and the 问题提示 (a key part of it)"""
    fields, (a1, a2) = FIELDS[sheet], ANCHORS[sheet]
    out, hk, pos = [], 0, {}
    for vals, party in rows:
        cells = (list(vals) + [None] * 20)[:20]
        texts = [v for v in cells if isinstance(v, str)]
        is_hdr = any(w in texts for w in a1) and any(w in texts for w in a2)
        if is_hdr:
            hk += 1
            pos = {f: next((cells.index(n) for n in names if n in cells), None) for f, names in fields.items()}
        tot = not is_hdr and hk > 0 and any(w in texts for w in TOT_WORDS)
        data = not is_hdr and 0 < hk <= N_HDR and not tot
        x = dict(is_hdr=is_hdr, hk=hk, tot=tot, data=data, blank=all(v is None for v in cells), party_in=party,
                 has=lambda f, p_=dict(pos): p_.get(f) is not None)
        x['get'] = (lambda f, c_=cells, p_=dict(pos): c_[p_[f]] if p_.get(f) is not None else None) if data else (lambda f: None)
        g = x['get']
        x['d'] = dval_x(g('date')) if data else None
        x['raw_date'] = tx(g('date'))
        no = tx(g('no')) if 'no' in fields else ''
        if sheet == DB:
            x['nm_out'], x['nm_in'] = tx(g('out')), tx(g('inn'))
            x['o'], x['i'] = store_x(x['nm_out']), store_x(x['nm_in'])
            x['key'] = f'{x["d"]:%Y%m%d}|#{no}' if (x['o'] is not None and x['i'] is not None and x['d'] and no) else ''
        else:
            x['nm'] = tx(g('store'))
            x['k'] = store_x(x['nm'])
            if sheet == PY:
                x['key'] = (f'{ST[x["k"]]}|{x["d"]:%Y%m%d}|{tx(g("batch"))}' if x['k'] is not None and x['d'] else '')
            else:
                x['key'] = f'{ST[x["k"]]}|{x["d"]:%Y%m%d}|#{no}' if x['k'] is not None and x['d'] and no else ''
        if sheet == KC:
            x['kind'] = tx(g('kind'))
            x['party'] = tx(party) if x['kind'] == KT_MISSED and tx(party) in PARTY_NAMES else ''
        out.append(x)
    first = {}
    for x in out:
        if x['key']:
            first.setdefault(x['key'].lower(), x['hk'])
    for x in out:
        d = x['d']
        once = not x['key'] or first[x['key'].lower()] == x['hk']
        if sheet == DB:
            ok = x['data'] and x['o'] is not None and x['i'] is not None and x['o'] != x['i'] and d is not None and x['has']('amt')
        else:
            ok = x['data'] and x['k'] is not None and d is not None and x['has']('amt')
            if sheet == KC:
                ok = ok and (x['kind'] != KT_MISSED or x['party'] != '')
        x['use'] = bool(ok and d >= OPEN and once)
        a = num(x['get']('amt'))
        x['amt'] = a
        if sheet == KC:
            dr = KT_DIR.get(x['kind'], '按正负') if x['kind'] else '按正负'
            x['val'] = (abs(a) if dr == '增加' else -abs(a) if dr == '减少' else a) if x['use'] else 0.0
        else:
            x['val'] = a if x['use'] else 0.0
        x['tip'] = paste_tip(sheet, x)
    return out


def paste_tip(sheet, x):
    if x['blank'] and not (sheet == KC and x['party_in']):
        return ''
    if x['is_hdr']:
        return '（表头）'
    if x['hk'] == 0:
        return '（表头以前的行'
    if x['hk'] > N_HDR:
        return '贴了超过'
    if x['tot']:
        return '（合计、小计行'
    d = x['d']
    if sheet == DB:
        chain = [(x['nm_out'] == '' and x['nm_in'] == '' and x['raw_date'] == '', '（没有门店、日期的行'), (d is None, '调拨日期认不出来'),
                 (x['o'] is None, '调出门店认不出来'), (x['i'] is None, '调入门店认不出来'), (x['o'] == x['i'], '调出、调入是同一家店'),
                 (not x['has']('amt'), '没有「成本金额」'), (d is not None and d < OPEN, '（开账以前的'), (not x['use'], '（同一天同一张单号上面贴过了'),
                 (x['val'] == 0, '注意：成本金额是 0')]
    elif sheet == KC:
        chain = [(x['nm'] == '' and x['raw_date'] == '', '（没有门店、日期的行'), (x['k'] is None, '门店认不出来'), (d is None, '日期认不出来'),
                 (not x['has']('amt'), '没有「成本金额」'), (x['kind'] == KT_MISSED and x['party'] == '', '漏录进货要在右边'),
                 (d is not None and d < OPEN, '（开账以前的'), (not x['use'], '（同一天同一张单号上面贴过了'), (x['amt'] == 0, '注意：成本金额是 0'),
                 (x['kind'] == '', '注意：没有类型'), (x['kind'] not in KT_DIR, '注意：类型不在')]
    else:
        date_name, amt_name, dup, zero = STORE_TIPS[sheet]
        chain = [(x['nm'] == '' and x['raw_date'] == '', '（没有门店、日期的行'), (x['k'] is None, '仓库名称认不出来'),
                 (d is None, f'{date_name}认不出来'), (not x['has']('amt'), f'没有「{amt_name}」'), (d is not None and d < OPEN, '（开账以前的'),
                 (not x['use'], dup), (zero is not None and x['val'] == 0, zero or '')]
    return next((msg for cond, msg in chain if cond), '')


class Model:
    def __init__(self, clean, y, m, sel, ly_mode='总额法'):
        self.clean, self.y, self.m, self.sel, self.ly_net = clean, y, m, sel, ly_mode == '净额法'
        self.ym = y * 100 + m
        self.mi = y * 12 + m - 1
        self.sel_k = ST.index(sel) if sel in ST else None
        self._sk()
        self._jh()
        self._ly()
        self._zj()
        self._others()
        self._assets()
        self._inventory()

    # ---------------- imports
    def _sk(self):
        rows = sk_paste(self.clean)
        _, H = first_header(rows, ['收银合计', '销售日期'])
        self.pos = []                         # dicts: k, d, ym, ch{}, wallet, topup, rev
        seen = set()
        for r in rows:
            if '收银合计' in r.values() and '销售日期' in r.values():
                continue
            k = store_of(r.get(H['店号']), r.get(H['店名']))
            d = to_date(r.get(H['销售日期']))
            if k is None or d is None:
                continue
            key = (k, d)
            first = key not in seen
            seen.add(key)
            if not first or d < OPEN:
                continue
            ch = {c[0]: sum(num(r.get(H[x])) for x in c[2] if x in H) for c in CHANNELS}
            wallet = num(r.get(H['零钱包存入']))
            topup = sum(num(r.get(H[x])) for x in TOPUPS if x in H)
            self.pos.append(dict(k=k, d=d, ym=ymi(d), ch=ch, wallet=wallet, topup=topup, rev=sum(ch.values()) - wallet - topup))

    def _jh(self):
        rows = jh_paste(self.clean)
        _, H = first_header(rows, ['单据金额'])
        F = lambda r, f: r.get(H.get(f, '_'))
        # 明细 per batch first (a 小计 counts only when its batch has no 明细)
        batch, store, pend, info = 0, '', None, []
        for r in rows:
            vals = [str(v) for c, v in r.items() if not c.startswith('_') and c <= 'L' and len(c) == 1]
            stat = any(v.startswith('统计时间') for v in vals)
            if stat:
                batch += 1
            store = r['N'] if r.get('N') else ('' if stat else store)
            if stat:
                t = next(v for v in vals if v.startswith('统计时间'))
                pend = to_date(t[t.index('到') + 1:].strip()[:10])
            if '单据金额' in vals:
                kind = '表头'
            elif stat:
                kind = '统计'
            elif any(v.startswith('供应商小计') for v in vals):
                kind = '小计'
            elif any(v.startswith('合计') for v in vals):
                kind = '合计'
            elif str(F(r, '行号') or '').strip().isdigit() and str(F(r, '单号') or '') != '':
                kind = '明细'
            else:
                kind = '其他'
            info.append((r, batch, store, pend, kind))
        has_det = {b for r, b, s, p, kd in info if kd == '明细'}
        self.jh, keys = [], []
        for r, b, store, pend, kind in info:
            if kind not in ('明细', '小计'):
                continue
            if kind == '明细':
                code = str(F(r, '供应商')).strip()
            else:
                t = str(F(r, '供应商名称'))
                code = t[t.index('[') + 1:t.index(']')]
            sup = CODE2NAME.get(code, '')
            due = to_date(F(r, '应付款日期')) if kind == '明细' else None
            d = to_date(r['O']) if r.get('O') else (due or pend)
            key = f'{store}|{F(r, "单号")}' if kind == '明细' else f'{store}|{ymi(d) if d else 0}|{code}'
            first = key not in keys
            keys.append(key)
            level = kind == '明细' or b not in has_det
            ok = level and (store in ST or store == '公共') and sup and d and d >= OPEN and first
            if ok:
                amt = num(F(r, '单据金额'))
                self.jh.append(dict(store=store, sup=sup, code=code, amt=amt, a=[amt * x for x in share(store)], d=d, ym=ymi(d),
                                    paid=num(F(r, '已付金额')), kind=kind))

    def _ly(self):
        rows = ly_paste(self.clean)
        _, H = first_header(rows, ['返还金额', '专柜编码'])
        F = lambda r, f: r.get(H.get(f, '_'))
        fees = ['银行卡手续费', '储值卡手续费', '购物券手续费', '其它付款方式手续费', '泰格pay手续费', '微信手续费', '支付宝手续费', '信用卡手续费']
        self.ly, keys = [], []
        for r in rows:
            if '返还金额' in r.values() and '专柜编码' in r.values():
                continue
            k = store_of(F(r, '分店编号'), F(r, '分店名称'))
            d0, d1 = to_date(F(r, '开始日期')), to_date(F(r, '结束日期'))
            code = str(F(r, '专柜编码') or '').strip()
            sup = CODE2NAME.get(code, '')
            if k is None or d1 is None:
                continue
            doc = str(F(r, '应付款号') or '').strip()
            key = doc or f'{ST[k]}|{code}|{d0}|{d1}'
            first = key not in keys
            keys.append(key)
            if not (sup and d1 >= OPEN and first):
                continue
            self.ly.append(dict(k=k, sup=sup, d0=d0, d1=d1, ym=ymi(d1), sales=num(F(r, '正常销售金额')) + num(F(r, '特价销售金额')),
                                comm=num(F(r, '结算金额')), rent=num(F(r, '固定租金')), fees=sum(num(F(r, f)) for f in fees), ret=num(F(r, '返还金额'))))

    # ---------------- 资金流水
    def pos_ch(self, k, ch, d0, d1):
        return sum(p['ch'][ch] for p in self.pos if p['k'] == k and d0 <= p['d'] <= d1)

    def _zj(self):
        self.zj = []
        for z in keep(zj_rows(self.clean), self.clean):
            z = strip(z)
            date, store, acct, cat, party, ch, bd0, bd1, person, memo, inc, out, fee, peer, pst = z
            raw = CAT_TYPE.get(cat)
            if acct not in ACC_NAMES:
                t = ''
            elif not cat or raw is None:
                t = '待查'
            elif raw == '收银到账' and ch not in CH_NAMES:
                t = '待查'
            else:
                t = raw
            net = (inc or 0) - (out or 0) if t else 0.0
            w = cat_w(cat) if raw is not None else list(W)
            if not t:
                s = [0.0] * 3
            elif store in ST:
                s = onehot(ST.index(store))
            elif t == '收银到账' and store != '公共' and ch in CH_NAMES and date:
                d0 = bd0 or D(date.year, date.month, 1)
                d1 = bd1 or bd0 or eom(date)
                pk = [self.pos_ch(k, ch, d0, d1) for k in range(3)]
                s = [x / sum(pk) for x in pk] if sum(pk) else w
            else:
                s = w
            self.zj.append(dict(date=date, store=store, acct=acct, cat=cat, party=party, ch=ch, person=person, memo=memo, inc=inc or 0, out=out or 0,
                                fee=(fee or 0) if t else 0, peer=peer, pst=(ST.index(pst) + 1) if pst in ST else 0, peer_ok=peer in ACC_NAMES,
                                t=t, ym=ymi(date), net=net, s=s, a=[net * x for x in s]))

    # ---------------- 手填
    def _others(self):
        cl = self.clean
        self.qw = [strip(q) for q in keep(QW_ROWS, cl)]
        self.dz = []
        for d in keep(DZ_ROWS, cl):
            d = strip(d)
            date, store, period, code, sales, due, items, status = d
            sup = CODE2NAME.get(code, '')
            ok = sup and store in ST and date
            mode = lambda x: DED_MODE[x]
            g = lambda md: sum(v for it, v in items.items() if mode(it) == md) if ok else 0.0
            self.dz.append(dict(date=date, k=ST.index(store) if store in ST else None, period=period, sup=sup, due=due, ym=ymi(date), status=status,
                                cost=g('冲减成本'), other=g('其他业务收入'), exp=g('冲减费用'), oinc=g('其他收入'), dep=g('质保金'),
                                total=sum(items.values()), pay=(due or 0) - sum(items.values())))
            self.dz[-1]['okt'] = sum(self.dz[-1][x] for x in ('cost', 'other', 'exp', 'oinc', 'dep'))
        self.paste = {sh: paste_model(sh, sheet_rows(b, cl)) for sh, b in PASTES.items()}
        self.db = [dict(o=x['o'], i=x['i'], amt=x['val'], ym=ymi(x['d']), date=x['d']) for x in self.paste[DB] if x['use']]
        self.bs_ = [dict(k=x['k'], amt=x['val'], ym=ymi(x['d'])) for x in self.paste[BS] if x['use']]
        self.py = [dict(k=x['k'], amt=x['val'], ym=ymi(x['d'])) for x in self.paste[PY] if x['use']]
        self.lq = [dict(k=x['k'], amt=x['val'], ym=ymi(x['d'])) for x in self.paste[LQ] if x['use']]
        self.kc = [dict(k=x['k'], kind=x['kind'], party=x['party'], delta=x['val'], ym=ymi(x['d']), date=x['d']) for x in self.paste[KC] if x['use']]
        self.yk, seen = {}, set()
        for r in keep(YK_ROWS, cl):
            store, mon, amt, src = strip(r)[:4]
            key = (store, ymi(mon))
            if key not in seen and ymi(mon) >= OPEN_YM:
                self.yk[(ST.index(store), ymi(mon))] = amt
            seen.add(key)
        self.gz = []
        for r in keep(GZ_ROWS, cl):
            date, store, cat, party, person, memo, amt = strip(r)
            t = CAT_TYPE.get(cat, '?')
            ok = t in ('费用', '收入') and party in PARTY_NAMES
            s = share(store, cat_w(cat))
            self.gz.append(dict(store=store, cat=cat, party=party, person=person, t=t, ym=ymi(date), date=date, a=[amt * x if ok else 0.0 for x in s]))

    # ---------------- 固定资产、长期待摊
    def _assets(self):
        self.assets = []
        for no, store, name, kind, buy, cost, salv_r, years, pre, disp, disp_amt in keep(GD_ROWS, self.clean):
            salv = xr(cost * salv_r)
            cap = cost - salv
            mdep = xr(cap / (years * 12))
            O = buy.year * 12 + buy.month
            acq = mi(buy)
            base = 0 if acq >= OPEN_MI else min(cap, pre if pre is not None else (min(OPEN_MI - O, years * 12) * mdep if O < OPEN_MI else 0))
            s0 = max(O, OPEN_MI)
            n = max(0, math.ceil(round((cap - base) / mdep, 6) - 0.01)) if mdep > 0 else 0
            last = s0 + n - 1 if n else 0
            adj = xr(cap - base - mdep * n) if n else 0
            di = mi(disp) if disp else FAR
            end = min(last, di) if n else 0
            cum_disp = 0 if di == FAR else base + mdep * max(0, end - s0 + 1) * (n > 0) + (adj if n > 0 and last <= di else 0)
            self.assets.append(dict(kind=1, no=no, store=store, name=name, cat=kind, buy=buy, cost=cost, mdep=mdep, s0=s0, n=n, last=last, adj=adj,
                                    end=end, di=di, base=base, acq=acq, disp_amt=disp_amt or 0, cum_disp=cum_disp, p=share(store),
                                    act=di >= OPEN_MI, open=acq < OPEN_MI <= di))
        for no, store, name, cost, start, months, pre in keep(TX_ROWS, self.clean):
            mamt = xr(cost / months)
            J = mi(start)
            base = 0 if J >= OPEN_MI else min(cost, pre if pre is not None else (min(OPEN_MI - J, months) * mamt if J < OPEN_MI else 0))
            s0 = max(J, OPEN_MI)
            n = max(0, math.ceil(round((cost - base) / mamt, 6) - 0.01))
            last = s0 + n - 1 if n else 0
            adj = xr(cost - base - mamt * n) if n else 0
            self.assets.append(dict(kind=2, no=no, store=store, name=name, cat='长期待摊', buy=start, cost=cost, mdep=mamt, s0=s0, n=n, last=last, adj=adj,
                                    end=last, di=FAR, base=base, acq=J, disp_amt=0, cum_disp=0, p=share(store), act=True, open=J < OPEN_MI))

    @staticmethod
    def cum(a, X):
        return a['base'] + a['mdep'] * max(0, min(X, a['end']) - a['s0'] + 1) * (a['n'] > 0) + (a['adj'] if a['n'] > 0 and a['last'] <= X and a['last'] <= a['di'] else 0)

    @staticmethod
    def dep(a, X):
        return ((a['mdep'] if a['n'] > 0 and a['s0'] <= X <= a['end'] else 0) + (a['adj'] if a['n'] > 0 and a['last'] == X and a['last'] <= a['di'] else 0))

    @staticmethod
    def held(a, X):
        return a['act'] and a['acq'] <= X < a['di']

    # ---------------- 进销存
    def flows(self, k, ym):
        E = sum(j['a'][k] for j in self.jh if j['ym'] == ym)
        Fi = sum(d['amt'] for d in self.db if d['i'] == k and d['ym'] == ym)
        G = sum(d['amt'] for d in self.db if d['o'] == k and d['ym'] == ym)
        Hh = sum(b['amt'] for b in self.bs_ if b['k'] == k and b['ym'] == ym)
        PYv = sum(b['amt'] for b in self.py if b['k'] == k and b['ym'] == ym)
        I = sum(c['delta'] for c in self.kc if c['k'] == k and c['ym'] == ym)
        J = sum(c['delta'] for c in self.kc if c['k'] == k and c['ym'] == ym and c['kind'] == '漏录进货')
        LQv = sum(b['amt'] for b in self.lq if b['k'] == k and b['ym'] == ym)
        L = sum(p['rev'] for p in self.pos if p['k'] == k and p['ym'] == ym) - sum(l['sales'] for l in self.ly if l['k'] == k and l['ym'] == ym)
        return dict(E=E, F=Fi, G=G, H=Hh, PY=PYv, I=I, J=J, LQ=LQv, K=E + Fi - G - Hh + PYv + I - LQv, L=L)

    def _inventory(self):
        self.inv = {}                     # (k, ym) -> dict(P, Q, flows, reg)
        for k in range(3):
            P = INV0[k]
            y, m = OPEN.year, OPEN.month
            while y * 100 + m <= self.ym:
                ym = y * 100 + m
                f = self.flows(k, ym)
                reg = (k, ym) in self.yk
                O = f['L'] * (1 - MARGIN[k]) if MARGIN[k] is not None else f['K']
                Pn = self.yk[(k, ym)] if reg else P + f['K'] - O
                self.inv[(k, ym)] = dict(f, Pprev=P, P=Pn, Q=P + f['K'] - Pn, reg=reg)
                P = Pn
                y, m = (y + 1, 1) if m == 12 else (y, m + 1)

    def inv_end(self, k, ym):
        """月末库存 at ym (or the opening stock before 开账)"""
        keys = [x for x in self.inv if x[0] == k and x[1] <= ym]
        return self.inv[max(keys)]['P'] if keys else INV0[k]

    # ---------------- 利润表
    def pl(self, k, ym):
        L = {}
        L['pos'] = sum(p['rev'] for p in self.pos if p['k'] == k and p['ym'] == ym)
        L['ly_sales'] = sum(l['sales'] for l in self.ly if l['k'] == k and l['ym'] == ym)
        L['ly_ret'] = sum(l['ret'] for l in self.ly if l['k'] == k and l['ym'] == ym)
        L['ly_net'] = L['ly_ret'] if self.ly_net else 0.0
        dz = [d for d in self.dz if d['k'] == k and d['ym'] == ym]
        L['oth_biz'] = sum(d['other'] for d in dz)
        L['rev'] = L['pos'] - L['ly_net'] + L['oth_biz']
        L['cogs'] = self.inv[(k, ym)]['Q'] if (k, ym) in self.inv else 0.0
        L['ly_cost'] = 0.0 if self.ly_net else L['ly_ret']
        L['rebate'] = sum(d['cost'] for d in dz)
        L['cost'] = L['cogs'] + L['ly_cost'] - L['rebate']
        L['gross'] = L['rev'] - L['cost']
        L['loss'] = sum(b['amt'] for b in self.bs_ if b['k'] == k and b['ym'] == ym)
        L['count'] = -(sum(b['amt'] for b in self.py if b['k'] == k and b['ym'] == ym)
                       + sum(c['delta'] for c in self.kc if c['k'] == k and c['ym'] == ym and c['kind'] != '漏录进货'))
        L['use'] = sum(b['amt'] for b in self.lq if b['k'] == k and b['ym'] == ym)
        L['disc'] = sum(p['ch']['积分'] for p in self.pos if p['k'] == k and p['ym'] == ym)
        cats = {}
        for z in self.zj:
            if z['t'] in ('费用', '收入') and z['ym'] == ym:
                cats[z['cat']] = cats.get(z['cat'], 0.0) + (z['a'][k] * (-1 if z['t'] == '费用' else 1))
        for g in self.gz:
            if g['t'] in ('费用', '收入') and g['ym'] == ym:
                cats[g['cat']] = cats.get(g['cat'], 0.0) + g['a'][k]
        L['cats'] = cats
        L['fee'] = sum(z['fee'] * z['s'][k] for z in self.zj if z['t'] == '收银到账' and z['ym'] == ym)
        L['cut'] = sum(d['exp'] for d in dz)
        X = (ym // 100) * 12 + ym % 100 - 1
        L['dep'] = sum(a['p'][k] * self.dep(a, X) for a in self.assets if a['kind'] == 1 and a['act'])
        L['amort'] = sum(a['p'][k] * self.dep(a, X) for a in self.assets if a['kind'] == 2 and a['act'])
        exp_sum = sum(v for c, v in cats.items() if CAT_TYPE.get(c) == '费用')
        inc_sum = sum(v for c, v in cats.items() if CAT_TYPE.get(c) == '收入')
        L['opex'] = L['loss'] + L['count'] + L['use'] + L['disc'] + exp_sum + L['fee'] - L['cut'] + L['dep'] + L['amort']
        L['op'] = L['gross'] - L['opex']
        L['oinc'] = sum(d['oinc'] for d in dz)
        L['disp'] = sum(a['p'][k] * (a['disp_amt'] - (a['cost'] - a['cum_disp'])) for a in self.assets
                        if a['kind'] == 1 and a['act'] and a['di'] < FAR and (a['di'] // 12) * 100 + a['di'] % 12 + 1 == ym)
        L['other'] = inc_sum + L['oinc'] + L['disp']
        L['profit'] = L['op'] + L['other']
        L['self_sales'] = L['pos'] - L['ly_sales']
        return L

    def months_before(self, ym):
        out, y, m = [], OPEN.year, OPEN.month
        while y * 100 + m < ym:
            out.append(y * 100 + m)
            y, m = (y + 1, 1) if m == 12 else (y, m + 1)
        return out

    def profit_upto(self, k, ym_lt):
        return sum(self.pl(k, x)['profit'] for x in self.months_before(ym_lt))

    # ---------------- 往来
    def party_bal(self, k, cut):
        """{name: [ar, ap, ot]} for store k up to ym cut (inclusive); also the totals incl. rows without a valid party"""
        res, tot = {}, [0.0, 0.0, 0.0]

        def add(p, i, v):
            tot[i] += v
            if p in PARTY_NAMES:
                res.setdefault(p, [0.0, 0.0, 0.0])[i] += v
        for q in self.qw:
            store, p, ar, ap, ot = q
            if store == ST[k]:
                add(p, 0, ar or 0); add(p, 1, ap or 0); add(p, 2, ot or 0)
        for j in self.jh:
            if j['ym'] <= cut:
                add(j['sup'], 1, j['a'][k])
        for l in self.ly:
            if l['k'] == k and l['ym'] <= cut:
                add(l['sup'], 1, l['ret'])
        for c in self.kc:
            if c['k'] == k and c['kind'] == '漏录进货' and c['ym'] <= cut:
                add(c['party'], 1, c['delta'])
        for g in self.gz:
            if g['ym'] <= cut:
                if g['t'] == '费用':
                    add(g['party'], 1, g['a'][k])
                elif g['t'] == '收入':
                    add(g['party'], 0, g['a'][k])
        for d in self.dz:
            if d['k'] == k and d['ym'] <= cut:
                add(d['sup'], 1, -d['okt'])
                add(d['sup'], 2, -d['dep'])
        for z in self.zj:
            if z['ym'] <= cut:
                if z['t'] == '付款':
                    add(z['party'], 1, z['a'][k])
                elif z['t'] == '收款':
                    add(z['party'], 0, -z['a'][k])
                elif z['t'] == '往来':
                    add(z['party'], 2, -z['a'][k])
        sz = sum(p['ch']['赊账'] for p in self.pos if p['k'] == k and p['ym'] <= cut)
        add('收银赊账', 0, sz)
        return res, tot

    # ---------------- 资金账户
    def acc_bal(self, k, acct, cut):
        o = ACC_OPEN.get(acct, (0, 0, 0))[k]
        v = o + sum(z['a'][k] for z in self.zj if z['acct'] == acct and z['ym'] <= cut)
        v -= sum(z['a'][k] for z in self.zj if z['peer'] == acct and z['t'] == '内部转账' and z['pst'] == 0 and z['ym'] <= cut)
        v -= sum(z['net'] for z in self.zj if z['peer'] == acct and z['t'] == '内部转账' and z['pst'] == k + 1 and z['ym'] <= cut)
        return v

    # ---------------- 资产负债表
    def arrivals(self, k, cut_lo, cut_hi, ch=None):
        """收银到账 of store k (实收＋手续费) with cut_lo <= ym <= cut_hi"""
        return sum(z['a'][k] + z['fee'] * z['s'][k] for z in self.zj
                   if z['t'] == '收银到账' and cut_lo <= z['ym'] <= cut_hi and (ch is None or z['ch'] == ch))

    def pos_sum(self, k, cut_lo, cut_hi, ch=None, mode=None):
        return sum(v for p in self.pos if p['k'] == k and cut_lo <= p['ym'] <= cut_hi
                   for c, v in p['ch'].items() if (ch is None or c == ch) and (mode is None or CH_MODE[c] == mode))

    def qc(self, item, k):
        return QC_VALS.get(item, (0, 0, 0))[k]

    def re_open(self, k):
        accs = sum(v[k] for v in ACC_OPEN.values())
        qw = sum((ar or 0) - (ap or 0) + (ot or 0) for store, p, ar, ap, ot in self.qw if store == ST[k])
        fa = sum(a['p'][k] * (a['cost'] - a['base']) for a in self.assets if a['open'])
        dr = sum(self.qc(i, k) for i, s in QC_ITEMS if s == '借') - sum(self.qc(i, k) for i, s in QC_ITEMS if s == '贷')
        return accs + qw + INV0[k] + fa + dr

    def bs(self, k, which):
        """which = 'M' (首页月份月末) or 'A' (年初)"""
        if which == 'M':
            cut, X = self.ym, self.mi
        else:
            cut, X = (self.y - 1) * 100 + 12, max(self.y * 12 - 1, OPEN_MI - 1)
        Z = lambda t: sum(z['a'][k] for z in self.zj if z['t'] == t and z['ym'] <= cut)
        B = {}
        bals = {a: self.acc_bal(k, a, cut) for a in ACC_NAMES}
        B['cash'] = sum(v for a, v in bals.items() if ACC_TYPE[a] != '个人代付')
        B['df_pos'] = sum(v for a, v in bals.items() if ACC_TYPE[a] == '个人代付' and v > 0)
        B['df_neg'] = -sum(v for a, v in bals.items() if ACC_TYPE[a] == '个人代付' and v < 0)
        B['pend'] = self.qc('待到账营业款', k) + self.pos_sum(k, 0, cut, mode='到账') - self.arrivals(k, 0, cut)
        pb, tot = self.party_bal(k, cut)
        B['ar_pos'] = sum(max(0, v[0]) for v in pb.values())
        B['ar_neg'] = sum(max(0, -v[0]) for v in pb.values())
        B['ap_pos'] = sum(max(0, v[1]) for v in pb.values())
        B['ap_neg'] = sum(max(0, -v[1]) for v in pb.values())
        B['ot_pos'] = sum(max(0, v[2]) for v in pb.values())
        B['ot_neg'] = sum(max(0, -v[2]) for v in pb.values())
        u = [tot[i] - sum(v[i] for v in pb.values()) for i in range(3)]
        B['inv'] = self.inv_end(k, cut)
        B['fa_cost'] = sum(a['p'][k] * a['cost'] for a in self.assets if a['kind'] == 1 and self.held(a, X))
        B['fa_acc'] = sum(a['p'][k] * self.cum(a, X) for a in self.assets if a['kind'] == 1 and self.held(a, X))
        B['tx_net'] = sum(a['p'][k] * (a['cost'] - self.cum(a, X)) for a in self.assets if a['kind'] == 2 and self.held(a, X))
        B['clear'] = sum(a['p'][k] * a['cost'] for a in self.assets if a['act'] and OPEN_MI <= a['acq'] <= X) + Z('资产购置')
        B['disp'] = sum(a['p'][k] * a['disp_amt'] for a in self.assets if a['act'] and a['di'] <= X) - Z('资产处置')
        B['loan'] = self.qc('短期借款', k) + Z('借入') + Z('还款')
        B['prep'] = (sum(self.qc(i, k) for i in ('预收账款-储值卡', '预收账款-零钱包', '预收账款-购物券'))
                     + sum(p['wallet'] + p['topup'] for p in self.pos if p['k'] == k and p['ym'] <= cut) + Z('预收款')
                     - self.pos_sum(k, 0, cut, mode='冲预收'))
        B['cap'] = self.qc('实收资本', k) + Z('股东投入')
        B['div'] = -Z('分红')
        B['ic'] = (sum(d['amt'] for d in self.db if d['o'] == k and d['ym'] <= cut) - sum(d['amt'] for d in self.db if d['i'] == k and d['ym'] <= cut)
                   - sum(z['a'][k] for z in self.zj if z['t'] == '内部转账' and z['pst'] > 0 and z['peer_ok'] and z['ym'] <= cut)
                   + sum(z['net'] for z in self.zj if z['t'] == '内部转账' and z['pst'] == k + 1 and z['peer_ok'] and z['ym'] <= cut))
        B['dc'] = -Z('待查') - sum(z['a'][k] for z in self.zj if z['t'] == '内部转账' and not z['peer_ok'] and z['ym'] <= cut) + u[0] - u[1] + u[2]
        B['re_open'] = self.re_open(k)
        B['re_prev'] = self.profit_upto(k, self.y * 100 + 1)
        B['re_year'] = sum(self.pl(k, self.y * 100 + mm)['profit'] for mm in range(1, self.m + 1)) if which == 'M' else 0.0
        B['re'] = B['re_open'] + B['re_prev'] + B['re_year'] - B['div']
        S = {}
        S['cash'], S['pend'], S['ar'] = B['cash'], B['pend'], B['ar_pos']
        S['pre'] = B['ap_neg'] + self.qc('预付账款', k)
        S['or'] = B['ot_pos'] + B['df_pos'] + max(0, B['disp']) + max(0, B['dc']) + self.qc('其他应收款', k)
        S['or_dc'] = max(0, B['dc'])
        S['ic_a'] = max(0, B['ic'])
        S['inv'] = B['inv']
        S['ca'] = S['cash'] + S['pend'] + S['ar'] + S['pre'] + S['or'] + S['ic_a'] + S['inv']
        S['fa_cost'], S['fa_acc'] = B['fa_cost'], B['fa_acc']
        S['fa_net'] = S['fa_cost'] - S['fa_acc']
        S['tx'] = B['tx_net']
        S['fa_pre'] = max(0, -B['clear'])
        S['nca'] = S['fa_net'] + S['tx'] + S['fa_pre']
        S['assets'] = S['ca'] + S['nca']
        S['loan'], S['ap'] = B['loan'], B['ap_pos']
        S['adv'] = B['ar_neg'] + B['prep']
        S['wage'], S['tax'] = self.qc('应付职工薪酬', k), self.qc('应交税费', k)
        S['op'] = B['ot_neg'] + B['df_neg'] + max(0, -B['disp']) + max(0, -B['dc']) + self.qc('其他应付款', k)
        S['op_dc'] = max(0, -B['dc'])
        S['fa_ap'] = max(0, B['clear'])
        S['ic_l'] = max(0, -B['ic'])
        S['liab'] = sum(S[x] for x in ('loan', 'ap', 'adv', 'wage', 'tax', 'op', 'fa_ap', 'ic_l'))
        S['cap'], S['re'] = B['cap'], B['re']
        S['eq'] = S['cap'] + S['re']
        S['le'] = S['liab'] + S['eq']
        return S, B


# ----------------------------------------------------------------------------- run + compare
def checker(res):
    def norm(x):
        if isinstance(x, (list, tuple)):
            return type(x)(norm(y) for y in x)
        if isinstance(x, dt.datetime):
            return x.date()
        return '' if x is None else x

    def close(got, want, tol):
        if isinstance(want, (int, float)) and not isinstance(want, bool):
            return isinstance(got, (int, float)) and abs(got - want) <= tol
        if isinstance(want, (list, tuple)):
            return isinstance(got, (list, tuple)) and len(got) == len(want) and all(close(g, w, tol) for g, w in zip(got, want))
        if isinstance(want, dict):
            return isinstance(got, dict) and list(got) == list(want) and all(close(norm(got[x]), w, tol) for x, w in want.items())
        return got == want

    def chk(label, got, want, tol=0.011):
        got = norm(got)
        ok = close(got, want, tol)
        res.append(ok)
        if not ok or VERBOSE:
            print(('ok  ' if ok else 'FAIL'), label, got, '' if ok else f'(want {want})')
    return chk


VERBOSE = False
VIEWS = [dict(y=2025, m=12, store='合计', ly='总额法', cx={'B4': '水电费'}),
         dict(y=2026, m=3, store='天一店', ly='总额法', cx={'B3': '天一店', 'B4': '水电费'}),
         dict(y=2026, m=3, store='合计', ly='净额法', cx={'D4': '收银赊账'})]
RED_WANT = {'收支类别': 0, '往来单位': 0, '期初往来': 1, '资金流水': 5, '收银汇总': 1, '购销进货': 1, '联营结算': 1, '供应商对账': 1, '店间调拨': 2,
            '盘盈盘亏': 1, '商品损耗': 1, '库存调整': 1, '商品领用': 1, '月末库存': 2, '挂账登记': 1, '固定资产': 0, '长期待摊': 0}


def load_view(recalc, outdir, view, reuse):
    VIEW.update(view)
    CX_FILTER.clear()
    CX_FILTER.update(view['cx'])
    path = os.path.join(outdir, f'test79_{view["y"]}_{view["m"]:02d}_{view["store"]}_{view["ly"]}.xlsx')
    if reuse and os.path.exists(path):
        from entry79 import build_entry
        report79.build_report(build_entry(), ext=False)        # fills ROWS (cell positions)
    else:
        from build79 import recalc_merged
        info = recalc_merged(path, recalc, lambda wb: fill_entry(wb, False, view['ly']), fill_report)
        print(f'recalc {view["y"]}-{view["m"]} {view["store"]} {view["ly"]}:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
              info.get('error_summary') or info.get('raw'))
    return load_workbook(path, data_only=True), Model(False, view['y'], view['m'], view['store'], view['ly'])


def sel_sum(M, fn):
    """value for the 首页 store (合计 = the three stores): fn(k)"""
    return fn(M.sel_k) if M.sel_k is not None else sum(fn(k) for k in range(3))


def check_view(wb, M, chk, view):
    v = lambda sh, ref: wb[sh][ref].value
    tag = f'[{M.y}-{M.m} {M.sel} {"净额法" if M.ly_net else "总额法"}]'
    yms = [M.y * 100 + mm for mm in range(1, M.m + 1)]
    PL = {(k, ym): M.pl(k, ym) for k in range(3) for ym in yms}
    # ---------------- 利润表
    lr = ROWS['lr']
    plain_keys = [k_ for k_ in lr if not k_.startswith(('exp_', 'inc_')) or k_ in ('exp_x', 'inc_x')]
    for key in plain_keys:
        if key in ('exp_x', 'inc_x'):
            want_m, want_y = [0.0] * 3, [0.0] * 3
        else:
            want_m = [PL[(k, M.ym)][key] for k in range(3)]
            want_y = [sum(PL[(k, ym)][key] for ym in yms) for k in range(3)]
        got = [v(LR, f'{c}{lr[key]}') for c in 'CDEFGHIJ']
        chk(f'{tag} 利润表 {key}', got, want_m + [sum(want_m)] + want_y + [sum(want_y)])
    for key in [k_ for k_ in lr if k_.startswith(('exp_', 'inc_')) and k_ not in ('exp_x', 'inc_x')]:
        label = v(LR, f'A{lr[key]}') or ''
        want_m = [PL[(k, M.ym)]['cats'].get(label, 0.0) if label else 0.0 for k in range(3)]
        want_y = [sum(PL[(k, ym)]['cats'].get(label, 0.0) for ym in yms) if label else 0.0 for k in range(3)]
        got = [v(LR, f'{c}{lr[key]}') for c in 'CDEFGHIJ']
        if label or any(abs(x or 0) > 0.005 for x in got):
            chk(f'{tag} 利润表 类别 {label or key}', got, want_m + [sum(want_m)] + want_y + [sum(want_y)])
    used = {c for (k, ym), L in PL.items() for c in L['cats']}
    labels = {v(LR, f'A{lr[k_]}') for k_ in lr if k_.startswith(('exp_', 'inc_'))}
    chk(f'{tag} 利润表 用到的类别都有一行', sorted(used - labels), [])
    # ---------------- 月度利润（首页门店）
    mr = ROWS['mr']
    for key in ('pos', 'rev', 'cogs', 'gross', 'opex', 'profit', 'fee', 'dep', 'disc'):
        got = [v(MR, f'{CL(2 + mm)}{mr[key]}') for mm in range(1, 13)] + [v(MR, f'O{mr[key]}')]
        want = [sel_sum(M, lambda k: PL[(k, M.y * 100 + mm)][key]) if mm <= M.m else '' for mm in range(1, 13)]
        chk(f'{tag} 月度利润 {key}', got, want + [sum(x for x in want if x != '')])
    # ---------------- 资产负债表
    bsr, H = ROWS['bs'], ROWS['bs_h']
    SM, BM = zip(*[M.bs(k, 'M') for k in range(3)])
    SA, BA = zip(*[M.bs(k, 'A') for k in range(3)])
    for key, rr in bsr.items():
        for S_, cols in ((SM, 'CDEF'), (SA, 'GHIJ')):
            if key == 'ic_a':
                tot = max(0, sum(S_[k]['ic_a'] - S_[k]['ic_l'] for k in range(3)))
            elif key == 'ic_l':
                tot = max(0, -sum(S_[k]['ic_a'] - S_[k]['ic_l'] for k in range(3)))
            elif key in ('ca', 'liab', 'assets', 'le'):
                ic = sum(S_[k]['ic_a'] - S_[k]['ic_l'] for k in range(3))
                tot = sum(S_[k][key] for k in range(3)) - sum(S_[k]['ic_a' if key in ('ca', 'assets') else 'ic_l'] for k in range(3)) \
                    + (max(0, ic) if key in ('ca', 'assets') else max(0, -ic))
            else:
                tot = sum(S_[k][key] for k in range(3))
            chk(f'{tag} 资产负债表 {key} {"期末" if cols == "CDEF" else "年初"}', [v(BSH, f'{c}{rr}') for c in cols], [S_[k][key] for k in range(3)] + [tot])
    ck = ROWS['bs_check']
    chk(f'{tag} 资产负债表 核对（期末、年初）', [v(BSH, f'{c}{ck}') for c in 'CDEFGHIJ'], [0.0] * 8)
    chk(f'{tag} 模型自己平', [round(S_[k]['assets'] - S_[k]['le'], 2) for S_ in (SM, SA) for k in range(3)], [0.0] * 6)
    for key in ('re_open', 're_prev', 're_year', 'dc', 'ic', 'clear', 'disp', 'pend', 'prep', 'loan'):
        chk(f'{tag} 资产负债表 计算明细 {key}', [v(BSH, f'{c}{H[key]}') for c in 'MNOPQR'], [BM[k][key] for k in range(3)] + [BA[k][key] for k in range(3)])
    # ---------------- 资金余额表
    zy = wb[ZY]
    prev = (M.y * 100 + M.m - 1) if M.m > 1 else (M.y - 1) * 100 + 12
    tr = '内部转账'
    for i, a in enumerate(ACC_NAMES):
        rr = 6 + i
        got = [v(ZY, f'{c}{rr}') for c in 'ACDEFGHIJKL']
        cur = [z for z in M.zj if z['ym'] == M.ym]
        want = [a] + [M.acc_bal(k, a, M.ym) for k in range(3)] + [sum(M.acc_bal(k, a, M.ym) for k in range(3)), sum(M.acc_bal(k, a, prev) for k in range(3)),
                                                                  sum(z['inc'] for z in cur if z['acct'] == a and z['t'] != tr),
                                                                  sum(z['out'] for z in cur if z['acct'] == a and z['t'] != tr),
                                                                  sum(z['inc'] for z in cur if z['acct'] == a and z['t'] == tr) + sum(z['out'] for z in cur if z['peer'] == a and z['t'] == tr),
                                                                  sum(z['out'] for z in cur if z['acct'] == a and z['t'] == tr) + sum(z['inc'] for z in cur if z['peer'] == a and z['t'] == tr),
                                                                  sum(M.acc_bal(k, a, (M.y - 1) * 100 + 12) for k in range(3))]
        chk(f'{tag} 资金余额表 {a}', got, want)
    chk(f'{tag} 资金流向核对', [v(ZY, f'{c}{ROWS["zy_flow_check"]}') for c in 'CDEF'], [0.0] * 4)
    f0 = ROWS['zy_flow0']
    for i, t_ in enumerate(['收银到账', '收入', '费用', '付款', '收款', '预收款', '资产购置', '资产处置', '借入', '还款', '往来', '股东投入', '分红', '待查']):
        want = [sum(z['a'][k] for z in M.zj if z['t'] == t_ and z['ym'] == M.ym) for k in range(3)]
        chk(f'{tag} 资金流向 {t_}', [v(ZY, f'{c}{f0 + i}') for c in 'ACDEF'], [t_] + want + [sum(want)])
    # ---------------- 收银到账核对（首页门店）
    q0, k_ = 5, M.sel_k
    prevym = prev
    for i, (ch, mode, _) in enumerate(CHANNELS):
        rr = q0 + i
        to = 1 if mode == '到账' else 0
        Dv = sel_sum(M, lambda k: to * M.pos_sum(k, 0, prevym, ch=ch) - M.arrivals(k, 0, prevym, ch))
        Ev = sel_sum(M, lambda k: M.pos_sum(k, M.ym, M.ym, ch=ch))
        Fv = sel_sum(M, lambda k: M.arrivals(k, M.ym, M.ym, ch))
        Gv = sel_sum(M, lambda k: sum(z['fee'] * z['s'][k] for z in M.zj if z['t'] == '收银到账' and z['ym'] == M.ym and z['ch'] == ch))
        Iv = Ev * CH_RATE.get(ch, 0) if to else 0.0
        chk(f'{tag} 收银到账核对 {ch}', [v(QD_V, f'{c}{rr}') for c in 'ADEFGHI'], [ch, Dv, Ev, Fv, Gv, Dv + to * Ev - Fv, Iv])
    t = ROWS['qdv_total']
    chk(f'{tag} 收银到账核对 合计月末未到账＝资产负债表待到账', v(QD_V, f'H{t}'), sel_sum(M, lambda k: SM[k]['pend']))
    st_t = ROWS['qdv_store_total']
    chk(f'{tag} 收银到账核对 各店未到账', [v(QD_V, f'{c}{st_t}') for c in 'BCDE'], [SM[k]['pend'] for k in range(3)] + [sum(SM[k]['pend'] for k in range(3))])
    d0_ = ROWS['qdv_daily0']
    for day in (1, 2, 8, 15, 29):
        dd = D(M.y, M.m, day) if day <= eom(D(M.y, M.m, 1)).day else None
        if dd is None:
            continue
        rr = d0_ + day - 1
        got = [v(QD_V, f'{CL(2 + j)}{rr}') for j in range(16)]
        want = []
        for ch in CH_NAMES[:8]:
            want.append(sel_sum(M, lambda k: sum(p_['ch'][ch] for p_ in M.pos if p_['k'] == k and p_['d'] == dd)))
            want.append(sel_sum(M, lambda k: sum(z['a'][k] + z['fee'] * z['s'][k] for z in M.zj if z['t'] == '收银到账' and z['ch'] == ch and z['date'] == dd)))
        chk(f'{tag} 收银到账核对 每天 {dd}', [v(QD_V, f'A{rr}')] + got, [dd] + want)
    # ---------------- 应收应付汇总（首页门店）
    ysf = wb[YSF]
    listed = {}
    for rr in range(8, 8 + 200):
        n_ = ysf[f'B{rr}'].value
        if n_:
            listed[n_] = rr
    bal = lambda cut: [M.party_bal(k, cut) for k in range(3)]
    BM_, BA_ = bal(M.ym), bal((M.y - 1) * 100 + 12)
    pv = lambda B_, p, i: sel_sum(M, lambda k: B_[k][0].get(p, [0, 0, 0])[i])
    yr = lambda z: M.y * 100 + 1 <= z['ym'] <= M.ym
    want_list = []
    for p in PARTY_NAMES:
        apA, apM, arA, arM, otM = pv(BA_, p, 1), pv(BM_, p, 1), pv(BA_, p, 0), pv(BM_, p, 0), pv(BM_, p, 2)
        add_y = sel_sum(M, lambda k: sum(j['a'][k] for j in M.jh if j['sup'] == p and yr(j)) + sum(l['ret'] for l in M.ly if l['k'] == k and l['sup'] == p and yr(l))
                        + sum(c['delta'] for c in M.kc if c['k'] == k and c['party'] == p and c['kind'] == '漏录进货' and yr(c))
                        + sum(g['a'][k] for g in M.gz if g['party'] == p and g['t'] == '费用' and yr(g)))
        ded_y = sel_sum(M, lambda k: sum(d['okt'] for d in M.dz if d['k'] == k and d['sup'] == p and yr(d)))
        pay_y = sel_sum(M, lambda k: -sum(z['a'][k] for z in M.zj if z['t'] == '付款' and z['party'] == p and yr(z)))
        rec_y = sel_sum(M, lambda k: -sum(z['a'][k] for z in M.zj if z['t'] == '收款' and z['party'] == p and yr(z)))
        if any(abs(x) > 0.005 for x in (arA, arM, apA, apM, otM, add_y, pay_y, rec_y)):
            want_list.append(p)
            if p in listed:
                rr = listed[p]
                chk(f'{tag} 应收应付汇总 {p}', [v(YSF, f'{c}{rr}') for c in 'EFGHIKLMNO'], [apA, add_y, ded_y, pay_y, apM, arA, arM - arA + rec_y, rec_y, arM, otM])
    chk(f'{tag} 应收应付汇总 列出的单位', list(listed), want_list)
    for p, days in SUP_DAYS.items():
        if p in listed:
            mend = eom(D(M.y, M.m, 1))
            rec = lambda dd: mend - dt.timedelta(days=days) < dd <= mend
            inc = sel_sum(M, lambda k: sum(j['a'][k] for j in M.jh if j['sup'] == p and rec(j['d'])) + sum(l['ret'] for l in M.ly if l['k'] == k and l['sup'] == p and rec(l['d1']))
                          + sum(c['delta'] for c in M.kc if c['k'] == k and c['party'] == p and c['kind'] == '漏录进货' and rec(c['date']))
                          + sum(g['a'][k] for g in M.gz if g['party'] == p and g['t'] == '费用' and rec(g['date'])))
            apM = pv(BM_, p, 1)
            chk(f'{tag} 应收应付汇总 逾期 {p}', v(YSF, f'J{listed[p]}'), max(0.0, apM - inc) if apM > 0.005 else 0.0)
    u = lambda B_, i: sel_sum(M, lambda k: B_[k][1][i] - sum(x[i] for x in B_[k][0].values()))
    chk(f'{tag} 应收应付汇总 待查（应付年初、期末，应收年初、期末，其他期末）', [v(YSF, f'{c}6') for c in 'EIKNO'], [u(BA_, 1), u(BM_, 1), u(BA_, 0), u(BM_, 0), u(BM_, 2)])
    # ---------------- 供应商对账表（首页门店，供应商 GYD_SUP，1 月到首页月份）
    p = GYD_SUP
    lo, hi = M.y * 100 + 1, M.ym
    win = lambda x: lo <= x['ym'] <= hi
    bef = lambda x: x['ym'] < lo
    part = lambda f_: sel_sum(M, f_)
    jh_ = lambda w_: part(lambda k: sum(j['a'][k] for j in M.jh if j['sup'] == p and w_(j)))
    ly_ = lambda w_: part(lambda k: sum(l['ret'] for l in M.ly if l['k'] == k and l['sup'] == p and w_(l)))
    kc_ = lambda w_: part(lambda k: sum(c['delta'] for c in M.kc if c['k'] == k and c['party'] == p and c['kind'] == '漏录进货' and w_(c)))
    gz_ = lambda w_: part(lambda k: sum(g['a'][k] for g in M.gz if g['party'] == p and g['t'] == '费用' and w_(g)))
    dz_ = lambda w_: part(lambda k: sum(d['okt'] for d in M.dz if d['k'] == k and d['sup'] == p and w_(d)))
    pay_ = lambda w_: part(lambda k: -sum(z['a'][k] for z in M.zj if z['t'] == '付款' and z['party'] == p and w_(z)))
    qw_ = part(lambda k: sum(q[3] or 0 for q in M.qw if q[0] == ST[k] and q[1] == p))
    opening = qw_ + jh_(bef) + ly_(bef) + kc_(bef) + gz_(bef) - dz_(bef) - pay_(bef)
    row = [opening, jh_(win), ly_(win), kc_(win), gz_(win), dz_(win), pay_(win)]
    chk(f'{tag} 供应商对账表 {p}', [v(GYD, f'{c}7') for c in 'BCDEFGHI'], row + [row[0] + sum(row[1:5]) - row[5] - row[6]])
    j0 = ROWS['gyd_jh0']
    want = [(j['d'], j['store'], sel_sum(M, lambda k: j['a'][k])) for j in M.jh if j['sup'] == p and win(j) and abs(sel_sum(M, lambda k: j['a'][k])) > 0.005]
    got = [(v(GYD, f'B{r_}'), v(GYD, f'C{r_}'), v(GYD, f'D{r_}')) for r_ in range(j0, j0 + 30) if v(GYD, f'A{r_}') not in (None, '')]
    chk(f'{tag} 供应商对账表 进货明细', got, want)
    z0 = ROWS['gyd_zj0']
    want = [(z['date'], z['acct'], -sel_sum(M, lambda k: z['a'][k])) for z in M.zj if z['t'] == '付款' and z['party'] == p and win(z)
            and abs(sel_sum(M, lambda k: z['a'][k])) > 0.005]
    got = [(v(GYD, f'B{r_}'), v(GYD, f'C{r_}'), v(GYD, f'F{r_}')) for r_ in range(z0, z0 + 30) if v(GYD, f'A{r_}') not in (None, '')]
    chk(f'{tag} 供应商对账表 付款明细', got, want)
    # ---------------- 联营毛利（首页门店）
    lym = wb[LYM]
    got = {}
    for rr in range(6, 86):
        if lym[f'B{rr}'].value:
            got[lym[f'B{rr}'].value] = [lym[f'{c}{rr}'].value for c in 'DEFGHKLM']
    want = {}
    for p_ in PARTY_NAMES:
        rows_y = [l for l in M.ly if l['sup'] == p_ and yr(l) and (M.sel_k is None or l['k'] == M.sel_k)]
        rows_m = [l for l in rows_y if l['ym'] == M.ym]
        vals = [sum(l[x] for l in rows_y) for x in ('sales', 'comm', 'rent', 'fees', 'ret')] + [len(rows_y)] + [sum(l[x] for l in rows_m) for x in ('sales', 'ret')]
        if abs(vals[0]) > 0.005 or abs(vals[4]) > 0.005:
            want[p_] = vals
    chk(f'{tag} 联营毛利', got, want)
    # ---------------- 进销存（首页门店）
    for mm in range(1, 13):
        rr = 4 + mm
        ym = M.y * 100 + mm
        if mm > M.m:
            chk(f'{tag} 进销存 {mm}月 不显示', v(JXC, f'C{rr}'), '')
            continue
        iv = lambda k: M.inv.get((k, ym))
        f_ = lambda key: sel_sum(M, lambda k: iv(k)[key] if iv(k) else (M.inv_end(k, ym) if key in ('P', 'Pprev') else 0.0))
        chk(f'{tag} 进销存 {mm}月', [v(JXC, f'{c}{rr}') for c in 'BCDEFGHIJKM'],
            [f_(x) for x in ('Pprev', 'E', 'F', 'G', 'H', 'PY', 'I', 'LQ', 'Q', 'P', 'L')])
    chk(f'{tag} 进销存 核对', v(JXC, f'{ROWS["jxc_check_col"]}{ROWS["jxc_check"]}'), 0.0)
    # ---------------- 调拨报损
    for mm in range(1, M.m + 1):
        ym = M.y * 100 + mm
        want = []
        for k in range(3):
            want += [sum(d['amt'] for d in M.db if d['o'] == k and d['ym'] == ym), sum(d['amt'] for d in M.db if d['i'] == k and d['ym'] == ym)]
        chk(f'{tag} 调拨 {mm}月', [v(DBS, f'{c}{4 + mm}') for c in 'BCDEFG'], want)
        for key, lab in report79.DBS_SECTIONS:
            src = {'loss': (M.bs_, 'amt'), 'py': (M.py, 'amt'), 'kc': (M.kc, 'delta'), 'lq': (M.lq, 'amt')}[key]
            want = [sum(b[src[1]] for b in src[0] if b['k'] == k and b['ym'] == ym) for k in range(3)]
            chk(f'{tag} {lab[:4]} {mm}月', [v(DBS, f'{c}{ROWS["dbs_sections"][key] + 1 + mm}') for c in 'BCDE'], want + [sum(want)])
    for key, lab in report79.DBS_SECTIONS:
        src = {'loss': (M.bs_, 'amt'), 'py': (M.py, 'amt'), 'kc': (M.kc, 'delta'), 'lq': (M.lq, 'amt')}[key]
        want = [sum(b[src[1]] for b in src[0] if b['k'] == k and M.y * 100 + 1 <= b['ym'] <= M.ym) for k in range(3)]
        chk(f'{tag} {lab[:4]} 本年', [v(DBS, f'{c}{ROWS["dbs_sections"][key] + 14}') for c in 'BCDE'], want + [sum(want)])
    for i in range(3):
        want = [('' if i == j else sum(d['amt'] for d in M.db if d['o'] == i and d['i'] == j and d['ym'] == M.ym)) for j in range(3)]
        chk(f'{tag} 本月调拨 {ST[i]} 调出到', [v(DBS, f'{c}{21 + i}') for c in 'ABCD'], [ST[i]] + want)
    # ---------------- 折旧摊销
    zjt = wb[ZJT]
    got = [(zjt[f'B{rr}'].value, zjt[f'I{rr}'].value, zjt[f'J{rr}'].value, zjt[f'K{rr}'].value, zjt[f'L{rr}'].value, zjt[f'M{rr}'].value)
           for rr in range(6, 126) if zjt[f'B{rr}'].value]
    want = []
    for a in M.assets:
        if a['act'] and a['di'] >= M.y * 12 and a['acq'] <= M.mi:
            dm = M.dep(a, M.mi)
            dy = M.cum(a, M.mi) - M.cum(a, max(M.y * 12 - 1, OPEN_MI - 1))
            h = M.held(a, M.mi)
            cm = M.cum(a, M.mi)
            status = '已处置' if not h else ('已提完' if a['n'] > 0 and a['last'] < M.mi else ('未开始' if dm == 0 else '在用'))
            want.append((a['no'], dm, dy, cm if h else 0.0, (a['cost'] - cm) if h else 0.0, status))
    chk(f'{tag} 折旧摊销 列表', got, want)
    # ---------------- 流水查询
    cx = view['cx']
    st_ = ST.index(cx['B3']) if cx.get('B3') in ST else None
    rows_ = [z for z in M.zj if z['t'] and M.y * 100 + 1 <= z['ym'] <= M.ym and (not cx.get('B4') or z['cat'] == cx['B4'])
             and (not cx.get('D4') or z['party'] == cx['D4']) and (st_ is None or abs(z['a'][st_]) > 0.005)]
    chk(f'{tag} 流水查询 笔数', v(CX, 'A5'), f'共 {len(rows_)} 笔')
    got = [(v(CX, f'B{rr}'), v(CX, f'D{rr}'), v(CX, f'E{rr}'), v(CX, f'K{rr}')) for rr in range(7, 7 + len(rows_) + 1) if v(CX, f'A{rr}') not in (None, '')]
    want = [(z['date'], z['acct'], z['cat'], z['net'] if st_ is None else z['a'][st_]) for z in rows_]
    chk(f'{tag} 流水查询 列出的', got, want)
    # ---------------- 费用分析：报销人员
    e0 = ROWS['fyf_emp0']
    got = [(v(FYF, f'A{rr}'), v(FYF, f'C{rr}'), v(FYF, f'D{rr}')) for rr in range(e0, e0 + 40) if v(FYF, f'A{rr}') not in (None, '')]
    want = []
    for p_ in PARTY_NAMES:
        em = sel_sum(M, lambda k: -sum(z['a'][k] for z in M.zj if z['person'] == p_ and z['t'] == '费用' and z['ym'] == M.ym)
                     + sum(g['a'][k] for g in M.gz if g['person'] == p_ and g['t'] == '费用' and g['ym'] == M.ym))
        ey = sel_sum(M, lambda k: -sum(z['a'][k] for z in M.zj if z['person'] == p_ and z['t'] == '费用' and yr(z))
                     + sum(g['a'][k] for g in M.gz if g['person'] == p_ and g['t'] == '费用' and yr(g)))
        if abs(em) > 0.005 or abs(ey) > 0.005:
            want.append((p_, em, ey))
    chk(f'{tag} 费用分析 报销人员', got, want)
    # ---------------- 首页
    kp = [('rev', 'M'), ('gross', 'M'), (None, None), ('opex', 'M'), ('profit', 'M'), ('profit', 'Y')]
    for i, (key, w_) in enumerate(kp):
        if key is None:
            continue
        vals = [PL[(k, M.ym)][key] if w_ == 'M' else sum(PL[(k, ym)][key] for ym in yms) for k in range(3)]
        chk(f'{tag} 首页 {key} {w_}', [v(HOME, f'{c}{7 + i}') for c in 'BCDE'], vals + [sum(vals)])
    for i, key in enumerate(('cash', 'pend', 'inv', 'ap', 'ar', 'assets')):
        vals = [SM[k][key] for k in range(3)]
        chk(f'{tag} 首页 {key}', [v(HOME, f'{c}{13 + i}') for c in 'BCDE'], vals + [v(BSH, f'F{bsr[key]}')])
    h0, h1 = ROWS['home_checks']
    checks = {v(HOME, f'H{rr}'): v(HOME, f'I{rr}') for rr in range(h0, h1 + 1)}
    for lab, want in RED_WANT.items():
        chk(f'{tag} 首页 {lab} 红色问题提示', checks.get(f'{lab}：要改的（红色问题提示）'), want)
    chk(f'{tag} 首页 资产负债表核对', [checks.get('资产负债表核对（期末，三家店）应为 0'), checks.get('资产负债表核对（年初，三家店）应为 0')], [0.0, 0.0])
    chk(f'{tag} 首页 待查', checks.get('待查金额（期末，三家店）'), sum(SM[k]['or_dc'] + SM[k]['op_dc'] for k in range(3)))
    chk(f'{tag} 首页 进销存、资金流向核对', [checks.get('进销存核对（应为 0）'), checks.get('资金流向核对（应为 0）')], [0.0, 0.0])
    return SM, SA


def entry_checks(wb, chk):
    """a few entry-book figures: import totals, account balances in 基础资料"""
    M = Model(False, 2026, 3, '合计')
    sk = wb[SK]
    got = sum(sk[f'{SK_AFTER["rev"]}{r}'].value or 0 for r in range(R0, SK1 + 1))
    chk('收银汇总 营业收入合计（计入的行）', got, sum(p['rev'] for p in M.pos))
    chk('收银汇总 计入的行数', sum(1 for r in range(R0, SK1 + 1) if sk[f'{SKc["use"]}{r}'].value == 1), len(M.pos))
    jh = wb[JH]
    chk('购销进货 计入的金额', sum(jh[f'{JHc["amt"]}{r}'].value or 0 for r in range(R0, JH1 + 1) if jh[f'{JHc["use"]}{r}'].value == 1), sum(j['amt'] for j in M.jh))
    chk('购销进货 计入的行数', sum(1 for r in range(R0, JH1 + 1) if jh[f'{JHc["use"]}{r}'].value == 1), len(M.jh))
    ly = wb[LY]
    chk('联营结算 计入的返还', sum(ly[f'{LYc["ret"]}{r}'].value or 0 for r in range(R0, LY1 + 1)), sum(l['ret'] for l in M.ly))
    show = {DB: (DBc, ['out_u', 'in_u', 'd', 'val']), PY: (PYc, ['st_u', 'd', 'val']), BS: (BSc, ['st_u', 'd', 'val']),
            KC: (KCc, ['store', 'date', 'delta']), LQ: (LQc, ['st_u', 'd', 'val'])}
    for sh, (C, keys) in show.items():
        ws = wb[sh]
        rows = M.paste[sh]
        bad = []
        for i, x in enumerate(rows + [None, None]):          # two empty rows after the paste
            r = R0 + i
            got = [ws[f'{C[k_]}{r}'].value for k_ in keys]
            got = [g_.date() if isinstance(g_, dt.datetime) else ('' if g_ is None else g_) for g_ in got]
            tip = ws[f'{C["tip"]}{r}'].value or ''
            if x is None:
                want, want_tip = ['', '', 0] if sh != DB else ['', '', '', 0], ''
            elif sh == DB:
                want = [ST[x['o']] if x['data'] and x['o'] is not None else '', ST[x['i']] if x['data'] and x['i'] is not None else '', x['d'] or '', x['val']]
                want_tip = x['tip']
            else:
                want = [ST[x['k']] if x['data'] and x['k'] is not None else '', x['d'] or '', x['val']]
                want_tip = x['tip']
            same = all((abs(g_ - w_) < 0.005 if isinstance(w_, float) and isinstance(g_, (int, float)) else g_ == w_) for g_, w_ in zip(got, want))
            if not same or (want_tip == '' and tip != '') or (want_tip and want_tip not in tip):
                bad.append((r, got, tip, want, want_tip))
        chk(f'{sh} 每一行（门店、日期、金额、问题提示）', bad[:3], [])
        chk(f'{sh} 计入的行数', sum(1 for r in range(R0, R0 + len(rows) + 1) if ws[f'{C["use"]}{r}'].value == 1), sum(1 for x in rows if x['use']))
    jc = wb[JC]
    accs = {jc[f'{ACCc["name"]}{r}'].value: jc[f'{ACCc["bal"]}{r}'].value for r in range(ACC0, ACC1 + 1) if jc[f'{ACCc["name"]}{r}'].value}
    want = {a: sum(ACC_OPEN.get(a, (0, 0, 0))) + sum(z['inc'] - z['out'] for z in M.zj if z['acct'] == a)
            + sum(z['out'] - z['inc'] for z in M.zj if z['peer'] == a and z['t'] == '内部转账') for a in ACC_NAMES}
    chk('基础资料 账户当前余额（含 4 月）', accs, want)


def main(recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    res = []
    chk = checker(res)
    for i, view in enumerate(VIEWS):
        wb, M = load_view(recalc, outdir, view, reuse)
        n0 = len(res)
        check_view(wb, M, chk, view)
        if i == 0:
            entry_checks(wb, chk)
        print(f'---- view {view}: {sum(res[n0:])}/{len(res) - n0} ok')
    print(f'==== {sum(res)}/{len(res)} ok')
    return all(res)


if __name__ == '__main__':
    VERBOSE = '--verbose' in sys.argv
    if '--pair' in sys.argv:       # the two linked books with the synthetic data (示范 with --clean, and for linkcheck79.py)
        import build79
        clean = '--clean' in sys.argv
        VIEW.update(dict(y=2026, m=3, store='合计', ly='总额法'))
        CX_FILTER.clear()
        build79.main(sys.argv[2], sys.argv[1], fill=lambda wb: fill_entry(wb, clean), fill_report=fill_report)
        sys.exit(0)
    sys.exit(0 if main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv) else 1)
