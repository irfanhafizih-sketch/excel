"""Synthetic test of the A054 books: three companies, gold, a copper batch settled with refund/top-up and FX, deferred batch costs,
wages registered and paid, depreciation and a disposal, borrowed and returned materials, personal reimbursement and a personal account,
intercompany money and material sales. Every report number checked below was worked out by hand.

python test54.py <recalc.py> <输出资料夹>"""
import datetime
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout54 import *
from build54 import recalc_merged

D = datetime.date
OZ_ = OZ


def put_rows(ws, c, r0, rows, keys):
    for i, vals in enumerate(rows):
        for k, v in zip(keys, vals):
            if v is not None:
                ws[f'{c[k]}{r0 + i}'] = v


def fill(wb):
    jc = wb[JC]
    # rates: USD / CNY for 2026-09..12 (rows H0.. are 2026-09, 2026-10, …)
    hl = wb[HL]
    for i, (usd, cny) in enumerate([(2400, 340), (2450, 345), (2500, 350), (2500, 350)]):
        hl[f'B{H0 + i}'] = usd
        hl[f'C{H0 + i}'] = cny
    # account openings (rows: 三矿现金, 六矿现金, 嘉禾先令现金, 嘉禾美元现金, …) + a personal card of 武总
    for name, v in (('三矿现金', 5000000), ('六矿现金', 3000000), ('嘉禾先令现金', 20000000), ('嘉禾美元现金', 10000)):
        for r in range(B0, ACC1 + 1):
            if jc[f'{ACCc["name"]}{r}'].value == name:
                jc[f'{ACCc["open"]}{r}'] = v
    r = B0 + 7
    jc[f'{ACCc["name"]}{r}'], jc[f'{ACCc["cur"]}{r}'], jc[f'{ACCc["owner"]}{r}'] = '武总个人卡', 'TZS', '武总'
    wl = wb[WL]
    wl[f'A{R0 + 7}'], wl[f'B{R0 + 7}'] = '张三', '员工'
    qc = wb[QC]
    put_rows(qc, QCc, Q0, [('嘉禾', '物资库存', None, 50000000), ('嘉禾', '应付货款', 'Tansino', 10000000),
                           ('嘉禾', '股东投入', '武全胜', 100000000), ('嘉禾', '其他应收', '张三', 2000000),
                           ('嘉禾', '在建工程', None, 5000000), ('嘉禾', '应付工资-中国员工', None, 3000000),
                           ('三矿', '借入款', '武总', 1000000)], ['co', 'item', 'party', 'amt'])
    gd = wb[GD]
    put_rows(gd, GDc, R0, [('挖掘机', '嘉禾', '一矿区', '井下设备折旧', '矿井设备', D(2025, 9, 15), 60000000),
                           ('旧车', '嘉禾', None, '管理资产折旧', '车辆', D(2024, 1, 1), 30000000, None, None, None, None, D(2026, 11, 20)),
                           ('空压机', '三矿', None, '井下设备折旧', '矿井设备', D(2026, 10, 10), 12000000)],
             ['name', 'co', 'mine', 'cat', 'kind', 'buy', 'cost', 'months', 'resid', 'acc0', 'src', 'disposed'])
    gz = wb[GZ]
    put_rows(gz, GZc, R0, [(D(2026, 9, 1), '嘉禾', '一矿区', '中国员工工资', 10, 2000000),
                           (D(2026, 10, 1), '嘉禾', '一矿区', '中国员工工资', 10, 2000000),
                           (D(2026, 11, 1), '嘉禾', None, '中方管理人员工资', 3, 10000, 'CNY'),
                           (D(2026, 10, 1), '六矿', '六矿区', '外籍员工工资', 20, 2500000)],
             ['month', 'co', 'mine', 'cat', 'heads', 'amt', 'cur'])
    zj = wb[ZJ]
    rows = [
        (D(2026, 9, 5), '嘉禾先令现金', None, 1000000, '油料', None, '一矿区'),
        (D(2026, 9, 6), '嘉禾先令现金', None, 500000, '办公费'),
        (D(2026, 9, 10), '嘉禾美元现金', None, 1000, '内部转账'),
        (D(2026, 9, 10), '嘉禾先令现金', 2450000, None, '内部转账'),
        (D(2026, 9, 15), '嘉禾先令现金', None, 3000000, '员工借支', None, None, '张三'),
        (D(2026, 9, 20), '嘉禾先令现金', None, 2000000, '付货款', None, None, 'Tansino'),
        (D(2026, 9, 25), '嘉禾先令现金', None, 4000000, '物资采购入库', None, None, 'Tansino'),
        (D(2026, 9, 28), '嘉禾先令现金', None, 1500000, '出口税费', None, None, None, '第1批'),
        (D(2026, 10, 2), 'CRDB银行美元户', 200000, None, '收货款', None, None, '王润泽', '第1批'),
        (D(2026, 10, 4), '嘉禾美元现金', 50000, None, '收货款', None, None, '海龙', 'G001'),
        (D(2026, 10, 5), '嘉禾先令现金', None, 800000, '发工资-中国员工'),
        (D(2026, 10, 8), '嘉禾先令现金', None, 600000, '油料', '三矿'),
        (D(2026, 10, 10), '三矿现金', None, 10000000, '设备车辆'),
        (D(2026, 10, 12), '三矿现金', None, 20000000, '付货款', None, None, '嘉禾'),
        (D(2026, 10, 12), '嘉禾先令现金', 20000000, None, '收货款', None, None, '三矿'),
        (D(2026, 10, 15), '六矿现金', 30000000, None, '股东投入', None, None, '武全胜'),
        (D(2026, 10, 16), '六矿现金', None, 5000000, '中方伙食费'),
        (D(2026, 10, 18), '三矿现金', None, 400000, '小费（待核查）', None, None, None, None, '警察', '审批：武总'),
        (D(2026, 10, 20), '三矿现金', 2000000, None, '借入款', None, None, '武总'),
        (D(2026, 10, 25), '嘉禾先令现金', None, 1000000, '公司间往来', None, None, '六矿'),
        (D(2026, 10, 25), '六矿现金', 1000000, None, '公司间往来', None, None, '嘉禾'),
        (D(2026, 11, 3), '嘉禾先令现金', 1000000, None, '借支还款', None, None, '张三'),
        (D(2026, 11, 5), '嘉禾先令现金', None, 3000000, '发工资-中国员工'),
        (D(2026, 11, 10), 'CRDB银行美元户', 30000, None, '收货款', None, None, '王润泽', '第1批'),
        (D(2026, 11, 12), '嘉禾先令现金', None, 700000, '利息支出'),
        (D(2026, 11, 15), '三矿现金', None, 1000000, '归还借款', None, None, '武总'),
        (D(2026, 11, 20), '嘉禾先令现金', 5000000, None, '其他收入', None, '一矿区'),
        (D(2026, 11, 22), '嘉禾先令现金', None, 2000000, '利润分配', None, None, '武全胜'),
        (D(2026, 11, 25), '嘉禾先令现金', None, 300000, '在建工程'),
        (D(2026, 11, 26), '嘉禾先令现金', None, 250000, '出口化验费', None, None, None, '第2批'),
        (D(2026, 11, 27), '嘉禾先令现金', None, 100000, None, None, None, None, None, '不知道是什么'),
        (D(2026, 11, 28), '武总个人卡', None, 500000, '车辆费用', '三矿'),
        (D(2026, 12, 2), '嘉禾美元现金', 21000, None, '收货款', None, None, '海龙', 'G002'),
    ]
    put_rows(zj, ZJc, R0, rows, ['date', 'acct', 'inc', 'out', 'cat', 'co', 'mine', 'party', 'ref', 'memo', 'note'])
    hj = wb[HJ]
    put_rows(hj, HJc, R0, [(D(2026, 10, 3), '嘉禾', '一矿区', '海龙', 500, 90, 100, 'USD', None, None, 'G001', D(2026, 10, 4)),
                           (D(2026, 11, 8), '嘉禾', '二矿区', '海龙', 200, 90, 105, None, None, None, 'G002')],
             ['date', 'co', 'mine', 'cust', 'weight', 'purity', 'price', 'cur', 'amount', 'rate', 'ref', 'cleared'])
    tp = wb[TP]
    put_rows(tp, TPc, R0, [('第1批', '嘉禾', None, '王润泽', D(2026, 9, 20), D(2026, 9, 25), 5, 100, None, 250000, None,
                            D(2026, 10, 25), D(2026, 10, 28), 230000, D(2026, 11, 5), None, None, D(2026, 11, 10)),
                           ('第2批', '嘉禾', None, '王润泽', D(2026, 11, 15), D(2026, 11, 20), 10, 200, None, None, None,
                            None, None, None, None, None, None, None, 10000, 3000, 30, 0.7, 0.8, 0.6)],
             ['id', 'co', 'mine', 'cust', 'load', 'export', 'trucks', 'wet', 'taxval', 'est', 'adv_pct', 'arrive', 'test', 'final',
              'settle', 'srate', 'fee_cny', 'done', 'p_cu', 'p_au', 'p_ag', 'k_cu', 'k_au', 'k_ag'])
    th = wb[TH]
    put_rows(th, THc, R0, [('第2批', '当地1', None, D(2026, 11, 18), 'S1', None, 100, 10, 15, 5, 50),
                           ('第2批', '当地1', None, D(2026, 11, 18), 'S2', None, 100, 10, 15, 5, 50),
                           ('第2批', '当地2', None, D(2026, 11, 18), 'S3', None, 200, 10, 14.5, 4.8, 48)],
             ['batch', 'place', 'lab', 'date', 'sample', 'truck', 'wet', 'water', 'cu', 'au', 'ag'])
    wz = wb[WZ]
    block1 = [['库房明细（测试）'], WZ_HEADERS,
              [D(2026, 9, 10), '三矿', 1001, '炸药', '箱', 10, 200000, 2000000, '王'],
              [D(2026, 9, 10), '三矿', 1001, '导爆管', '发', 100, 5000, 500000, '王'],
              [D(2026, 9, 12), '一矿区', 1002, '柴油', '升', 200, 4000, 800000, '李'],
              [D(2026, 9, 12), '二矿区', 1003, '水泥', '袋', 50, 20000, 1000000, '李'],
              [D(2026, 10, 1), '六矿', 1004, '钢丝绳', '米', 100, 3000, 300000, '赵'],
              [D(2026, 10, 20), '六矿', 1005, '钢丝绳', '米', 100, 3000, 300000, '赵'],
              [D(2026, 11, 2), '三矿', 1006, '机油SAE 15W-40', '200升', 1, 1700000, 1700000, '王'],
              ['合计：', None, None, None, None, None, None, 6600000]]
    block2 = [[D(2026, 9, 10), '三矿', 1001, '炸药', '箱', 10, 200000, 2000000, '王'],
              [D(2026, 9, 10), '三矿', 1001, '导爆管', '发', 100, 5000, 500000, '王']]
    r = R0
    wz[f'{WZc["batch"]}{r}'] = '第一次'
    for row in block1:
        for j, v in enumerate(row):
            if v is not None:
                wz.cell(r, 1 + j, v)
        r += 1
    extra = {R0 + 3: ('cost_price', 4000), R0 + 6: ('nature', '暂借'), R0 + 7: ('nature', '归还')}
    for rr, (k, v) in extra.items():
        wz[f'{WZc[k]}{rr}'] = v
    wz[f'{WZc["batch"]}{r}'] = '重复粘贴'
    for row in block2:
        for j, v in enumerate(row):
            wz.cell(r, 1 + j, v)
        r += 1
    pd = wb[PD]
    put_rows(pd, PDc, R0, [(D(2026, 10, 1), '嘉禾', '物资库存', None, None, 50000000), (D(2026, 10, 1), '嘉禾', '未售铜精矿', 30, '吨', 30000000),
                           (D(2026, 11, 1), '嘉禾', '未售铜精矿', 10, '吨', 10000000), (D(2026, 11, 1), '嘉禾', '未售黄金', 50, '克', 5000000)],
             ['month', 'co', 'item', 'qty', 'unit', 'amt'])
    tz = wb[TZ]
    put_rows(tz, TZc, R0, [(D(2026, 10, 30), '个人报销/代付', '嘉禾', None, '差旅费', '张三', 1200000),
                           (D(2026, 11, 15), '供应商挂账', '三矿', None, '物料消耗', 'Tansino', 900000),
                           (D(2026, 11, 18), '客户挂账', '嘉禾', None, '其他收入', '海龙', 300000),
                           (D(2026, 10, 28), '个人报销/代付', '六矿', None, '发工资-外籍员工', '武全胜', 2000000),
                           (D(2026, 11, 19), '供应商挂账', '嘉禾', None, '收货款', 'Tansino', 777)],
             ['date', 'kind', 'co', 'mine', 'cat', 'party', 'amt'])


def batch2_est():
    dry = 90.0
    v = dry * 15 / 100 * 10000 * 0.7 + dry * 5 / OZ_ * 3000 * 0.8 + dry * 50 / OZ_ * 30 * 0.6
    return 2 * v


class Book:
    def __init__(self, path):
        self.wb = load_workbook(path, data_only=True)

    def row(self, sheet, label, col='A', start=1):
        ws = self.wb[sheet]
        for r in range(start, ws.max_row + 1):
            if ws[f'{col}{r}'].value == label:
                return r
        raise KeyError((sheet, label))

    def v(self, sheet, ref):
        return self.wb[sheet][ref].value

    def at(self, sheet, label, c, col='A', start=1):
        return self.v(sheet, f'{c}{self.row(sheet, label, col, start)}')


RESULTS = []


def chk(name, got, exp, tol=0.01):
    ok = (got == exp) if isinstance(exp, str) or exp is None else (isinstance(got, (int, float)) and abs(got - exp) <= tol)
    RESULTS.append((ok, name, got, exp))


def run(recalc, outdir, tag, home):
    path = os.path.join(outdir, f'_test54_{tag}.xlsx')
    info = recalc_merged(path, recalc, fill, home=home)
    print(tag, {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'))
    chk(f'{tag}: 公式没有错误', info.get('total_errors'), 0)
    return Book(path)


def checks_main(b):
    BSs = '资产负债表'
    col = {'嘉禾': 'B', '三矿': 'C', '六矿': 'D'}
    bs = lambda label, co: b.at(BSs, label, col[co])
    for co in col:
        chk(f'BS 核对 {co}', bs('核对：资产－负债－净资产（应该是 0）', co), 0)
    exp = {'嘉禾': {'现在有多少钱（现金、银行）': 736800000, '别人欠我们的货款（应收）': 52800000, '其他应收（借支、押金、别的公司欠我们）': 4400000,
                   '预付给供应商的货款': 0, '物资库存': 48300000, '没卖掉的铜精矿、黄金（按成本）': 15000000, '铜精矿批次待结算的费用': 250000,
                   '在建工程': 6300000, '设备还值多少钱（固定资产净值）': 46700000, '待查（流水没选对收支类别的）': 100000, '资产合计': 910650000,
                   '欠供应商的货款（应付）': 8000000, '客户预付的货款（预收，含铜精矿 85% 预付款）': 15800000, '还没发的工资': 6700000,
                   '其他应付（欠员工、个人、别的公司）': 0, '负债合计': 30500000, '股东投入': 100000000, '开账时的累计利润': 52825000,
                   '开账以来的利润': 729325000, '已分配的利润': -2000000, '净资产合计（公司实际有多少）': 880150000},
           '三矿': {'现在有多少钱（现金、银行）': -24400000, '预付给供应商的货款': 15800000, '设备还值多少钱（固定资产净值）': 11810000,
                   '欠供应商的货款（应付）': 900000, '其他应付（欠员工、个人、别的公司）': 1100000, '借款（股东、银行、个人借给公司的）': 2000000,
                   '应付设备款': 2000000, '开账时的累计利润': 4000000, '开账以来的利润': -6790000, '资产合计': 3210000, '负债合计': 6000000},
           '六矿': {'现在有多少钱（现金、银行）': 29000000, '其他应付（欠员工、个人、别的公司）': 3000000, '还没发的工资': 500000,
                   '物资库存': 0, '股东投入': 30000000, '开账时的累计利润': 3000000, '开账以来的利润': -7500000, '净资产合计（公司实际有多少）': 25500000}}
    for co, items in exp.items():
        for label, v in items.items():
            chk(f'BS {co} {label}', bs(label, co), v)
    # 利润表 (嘉禾, 全部, 2026-11)
    P = '利润表'
    pl = lambda label, c='B': b.at(P, label, c)
    chk('利润表 收入合计 本月', pl('收入合计'), 634500000)
    chk('利润表 成本费用合计 本月', pl('成本费用合计'), 47675000)
    chk('利润表 利润 本月', pl('三、利润（收入－成本费用）'), 586825000)
    chk('利润表 利润 本年', pl('三、利润（收入－成本费用）', 'D'), 729325000)
    for label, v in (('黄金销售收入', 52500000), ('铜精矿销售收入', 575000000), ('物资销售收入', 1700000), ('其他收入', 5300000),
                     ('井下设备折旧', 950000), ('中方管理人员工资', 3500000), ('管理资产折旧', 475000), ('出口税费', 1500000),
                     ('国内检测费', 21000000), ('出口化验费', 0), ('物资销售成本', 1700000), ('利息支出', 700000), ('汇兑损益', -11000000),
                     ('资产处置损失', 13850000), ('物资盘点差异', 0), ('未售产品变动', 15000000)):
        chk(f'利润表 本月 {label}', pl(label), v)
    for label, v in (('黄金销售收入', 175000000), ('物资销售收入', 4200000), ('中国员工工资', 4000000), ('油料', 1800000),
                     ('差旅费', 1200000), ('办公费', 500000), ('汇兑损益', -11050000), ('物资盘点差异', -200000), ('未售产品变动', -15000000),
                     ('井下设备折旧', 2850000), ('管理资产折旧', 1425000)):
        chk(f'利润表 本年 {label}', pl(label, 'D'), v)
    chk('利润表 核对', b.at(P, '核对（矿区选全部时，跟底稿差额应为 0）', 'B'), 0)
    # 三家对比
    C = '三家对比'
    r_m = b.row(C, '利润')
    r_y = b.row(C, '利润', start=r_m + 1)
    chk('三家对比 本月利润 嘉禾', b.v(C, f'B{r_m}'), 586825000)
    chk('三家对比 本月利润 三矿', b.v(C, f'C{r_m}'), -3290000)
    chk('三家对比 本月利润 六矿', b.v(C, f'D{r_m}'), 0)
    chk('三家对比 本月合计利润', b.v(C, f'F{r_m}'), 583535000)
    chk('三家对比 本月抵销后利润不变', b.v(C, f'H{r_m}'), 583535000)
    chk('三家对比 本年利润 三矿', b.v(C, f'C{r_y}'), -6790000)
    chk('三家对比 本年利润 六矿', b.v(C, f'D{r_y}'), -7500000)
    chk('三家对比 本年合并利润', b.v(C, f'H{r_y}'), 729325000 - 6790000 - 7500000)
    ri = b.row(C, '物资销售收入', start=r_m + 1)
    chk('三家对比 本年抵销 物资销售收入', b.v(C, f'G{ri}'), -4200000)
    rj = b.row(C, '井下采矿', start=r_m + 1)
    chk('三家对比 本年抵销 井下采矿（换成进价）', b.v(C, f'G{rj}'), -100000)
    rc = b.row(C, '物资销售成本', start=r_m + 1)
    chk('三家对比 本年抵销 物资销售成本', b.v(C, f'G{rc}'), -4100000)
    # 矿区对比 (嘉禾, 2026-11)
    M = '矿区对比'
    rp = b.row(M, '利润')
    for c, v in (('B', 4050000), ('C', 52500000), ('D', 0), ('G', 530275000), ('H', 586825000)):
        chk(f'矿区对比 本月利润 {b.v(M, c + "5")}', b.v(M, f'{c}{rp}'), v)
    # 往来
    W = '往来'
    names = {b.v(W, f'A{r}'): r for r in range(6, 40) if b.v(W, f'A{r}')}
    chk('往来 海龙 应收', b.v(W, f'C{names["海龙"]}'), 52800000)
    chk('往来 三矿 预收(负)', b.v(W, f'C{names["三矿"]}'), -15800000)
    chk('往来 三矿 其他往来', b.v(W, f'E{names["三矿"]}'), 600000)
    chk('往来 六矿 其他往来', b.v(W, f'E{names["六矿"]}'), 1000000)
    chk('往来 张三 其他往来', b.v(W, f'E{names["张三"]}'), 2800000)
    chk('往来 Tansino 应付', b.v(W, f'D{names["Tansino"]}'), 8000000)
    chk('往来 武全胜 股东投入', b.v(W, f'G{names["武全胜"]}'), 100000000)
    chk('往来 王润泽 结清', b.v(W, f'C{names["王润泽"]}') if '王润泽' in names else 0, 0)
    ric = b.row(W, '公司', start=b.row(W, '公司之间对账（每两家公司：各自账上记的对方欠多少，两边应该一正一负、加起来是 0）'))
    for i in range(1, 7):
        a_, b_ = b.v(W, f'A{ric + i}'), b.v(W, f'B{ric + i}')
        if a_ and b_:
            chk(f'往来 公司间对账 {a_}-{b_} 差额', b.v(W, f'E{ric + i}'), 0)
    chk('往来 嘉禾-三矿 嘉禾账上', b.v(W, f'C{ric + 1}'), -15200000)
    chk('往来 嘉禾-六矿 嘉禾账上', b.v(W, f'C{ric + 2}'), 1000000)
    # 物资
    Z = '物资'
    rz = b.row(Z, '三矿')
    for c, v in (('B', 1700000), ('C', 4200000), ('D', 4200000), ('E', 4100000), ('F', 100000), ('G', 20000000), ('H', -15800000),
                 ('I', -15800000), ('J', 0)):
        chk(f'物资 卖给三矿 {b.v(Z, c + str(rz - 1))}', b.v(Z, f'{c}{rz}'), v)
    rk = b.row(Z, '本年（数量）')
    stats = {b.v(Z, f'A{r}'): r for r in range(rk + 1, rk + 9) if b.v(Z, f'A{r}')}
    hdr = b.row(Z, '物资')
    mines = {b.v(Z, f'{c}{hdr}'): c for c in 'CDEFGHIJ' if b.v(Z, f'{c}{hdr}')}
    chk('物资 本年 炸药 三矿区', b.v(Z, f'{mines["三矿区"]}{stats["炸药"]}'), 10)
    chk('物资 本年 导爆管 三矿区', b.v(Z, f'{mines["三矿区"]}{stats["导爆管"]}'), 100)
    chk('物资 本年 柴油 一矿区', b.v(Z, f'{mines["一矿区"]}{stats["柴油"]}'), 200)
    chk('物资 本年 机油 三矿区（200升×1）', b.v(Z, f'{mines["三矿区"]}{stats["机油"]}'), 200)
    ra = b.row(Z, '本年（金额，先令）')
    stats_a = {b.v(Z, f'A{r}'): r for r in range(ra + 1, ra + 9) if b.v(Z, f'A{r}')}
    chk('物资 本年金额 炸药 三矿区', b.v(Z, f'{mines["三矿区"]}{stats_a["炸药"]}'), 2000000)
    chk('物资 本年金额 柴油 一矿区（嘉禾自用按成本）', b.v(Z, f'{mines["一矿区"]}{stats_a["柴油"]}'), 800000)
    rf = b.row('资产负债表', '原值（还在用的）')
    chk('资产负债表 固定资产原值 嘉禾', b.v('资产负债表', f'B{rf}'), 60000000)
    chk('资产负债表 累计折旧 嘉禾', b.v('资产负债表', f'B{rf + 1}'), 10450000 + 3 * 950000)
    chk('资产负债表 本月折旧 嘉禾', b.v('资产负债表', f'B{rf + 3}'), 950000 + 475000)
    rs = b.row(Z, '嘉禾', start=b.row(Z, '④ 物资库存（到首页月份月底，先令）'))
    for c, v in (('B', 50000000), ('C', -1900000), ('D', -200000), ('E', 48300000), ('F', 202610), ('G', 50000000)):
        chk(f'物资 库存 嘉禾 {c}', b.v(Z, f'{c}{rs}'), v)
    # 物资出库 duplicates
    st = b.v(WZ, f'{WZc["date"]}1')
    chk('物资出库 统计（重复不计 2 行）', st, '明细 9 行，计入 7 行，金额 6,600,000.00；重复不计 2 行')
    # 铜精矿
    T = '铜精矿'
    r1 = b.row(T, '第1批')
    for c, v in (('B', '已完成'), ('L', 575000000), ('M', 22500000), ('K', -8400), ('Q', 5), ('R', 30), ('S', 33), ('T', 41)):
        chk(f'铜精矿 第1批 {b.v(T, c + "4")}', b.v(T, f'{c}{r1}'), v)
    r2 = b.row(T, '第2批')
    est = batch2_est()
    chk('铜精矿 第2批 预计货款', b.v(T, f'G{r2}'), round(est, 2), tol=0.02)
    chk('铜精矿 第2批 应收预付款', b.v(T, f'H{r2}'), round(est * 0.85, 2), tol=0.02)
    chk('铜精矿 第2批 距上批', b.v(T, f'P{r2}'), 56)
    rm = b.row(T, '11月')
    chk('铜精矿 11月 出口批次', b.v(T, f'B{rm}'), 1)
    chk('铜精矿 11月 车数', b.v(T, f'C{rm}'), 10)
    chk('铜精矿 11月 确认收入', b.v(T, f'G{rm}'), 575000000)
    # 黄金
    G = '黄金'
    chk('黄金 10月 金额', b.at(G, '10月', 'D'), 122500000)
    chk('黄金 11月 重量', b.at(G, '11月', 'C'), 200)
    rh = b.row(G, '海龙')
    chk('黄金 海龙 本年金额', b.v(G, f'D{rh}'), 175000000)
    chk('黄金 海龙 应收余额', b.v(G, f'F{rh}'), 52800000)
    # 人员成本
    Y = '人员成本'
    ry = b.row(Y, '中国员工', start=b.row(Y, '工资：应发、已发、还欠（先令）'))
    for c, v in (('B', 3500000), ('C', 7500000), ('D', 3800000), ('E', 6700000)):
        chk(f'人员成本 中国员工 {c}', b.v(Y, f'{c}{ry}'), v)
    chk('人员成本 中方管理人员工资 本月', b.at(Y, '中方管理人员工资', 'B'), 3500000)
    # 成本计算
    K = '成本计算'
    chk('成本计算 付费用 本月', b.at(K, '　付费用', 'B'), 950000)
    chk('成本计算 发工资 本月', b.at(K, '　发工资', 'B'), 3000000)
    chk('成本计算 买设备、在建工程 本月', b.at(K, '　买设备、在建工程', 'B'), 300000)
    chk('成本计算 生产成本 本月', b.at(K, '　生产成本小计', 'B'), 950000)
    chk('成本计算 已销售产品的生产成本 本月', b.at(K, '　已销售产品的生产成本', 'B'), 15950000)
    chk('成本计算 铜精矿结算吨数 本年', b.at(K, '　铜精矿结算吨数（出口湿重）', 'C'), 100)
    # 首页
    H = '首页'
    for label, c, v in (('赚了多少钱：收入', 'B', 634500000), ('　　利润', 'B', 586825000), ('收了多少钱（现金、银行）', 'B', 81000000),
                        ('花了多少钱（现金、银行）', 'B', 6350000), ('黄金卖了多少克', 'B', 200), ('铜精矿出口：车数', 'B', 10),
                        ('现在有多少钱', 'B', 736800000), ('别人欠我们多少', 'B', 57200000), ('我们欠别人多少', 'B', 14700000),
                        ('客户提前付的钱（预收）', 'B', 15800000), ('铜精矿待结算（预计货款，美元）', 'B', round(est, 2)),
                        ('公司实际有多少（净资产）', 'B', 880150000)):
        chk(f'首页 {label.strip()}', b.at(H, label, c), v, tol=0.02)
    for label, v in (('资金流水：要改的问题提示', 1), ('工资、固定资产、调整、盘点：要改的问题提示', 1), ('资产负债表核对不是 0 的公司', 0),
                     ('公司之间对账不平的', 0), ('物资库存是负数的公司', 0), ('外币流水缺汇率（笔）', 0), ('已出口还没结算的铜精矿批次', 1),
                     ('物资出库：要改的问题提示', 0), ('黄金、铜精矿：要改的问题提示', 0)):
        chk(f'首页 检查 {label}', b.at(H, label, 'B'), v)
    rt = b.row(H, '本月花钱最多的（成本费用）')
    chk('首页 花钱最多第 1 名', b.v(H, f'A{rt + 1}'), '国内检测费')
    # entry book details
    chk('录入本 第1批 完成时汇率差', b.v(TP, f'{TPc["resid"]}{R0}'), -11000000)
    chk('录入本 黄金 G001 已收', b.v(HJ, f'{HJc["recv"]}{R0}'), 122500000)
    chk('录入本 调整登记 不合规的行不起作用', b.v(TZ, f'{TZc["eff"]}{R0 + 4}'), 0)
    chk('录入本 调整登记 不合规的行有红色提示', b.v(TZ, f'{TZc["tip"]}{R0 + 4}'), '供应商挂账要选费用类、资产或物资采购入库')
    chk('录入本 出口税费 计入利润月＝结算月', b.v(ZJ, f'{ZJc["rym"]}{R0 + 7}'), 202611)
    chk('录入本 出口化验费(第2批) 计入利润月＝未结', b.v(ZJ, f'{ZJc["rym"]}{R0 + 29}'), UNSETTLED)
    chk('录入本 个人卡替三矿付 欠钱方', b.v(ZJ, f'{ZJc["debtor"]}{R0 + 31}'), '三矿')
    chk('录入本 嘉禾账户替三矿付 被欠方', b.v(ZJ, f'{ZJc["creditor"]}{R0 + 11}'), '嘉禾')
    chk('录入本 内部转账汇率差', b.v(ZJ, f'{ZJc["tzs"]}{R0 + 2}') + b.v(ZJ, f'{ZJc["tzs"]}{R0 + 3}'), 50000)


def checks_mine(b):
    P = '利润表'
    chk('一矿区 利润表 本月利润', b.at(P, '三、利润（收入－成本费用）', 'B'), 4050000)
    chk('一矿区 利润表 其他收入', b.at(P, '其他收入', 'B'), 5000000)
    chk('一矿区 利润表 物资销售收入（公司层面不算矿区）', b.at(P, '物资销售收入', 'B'), 0)
    chk('一矿区 首页 收入', b.at('首页', '赚了多少钱：收入', 'B'), 5000000)


def checks_total(b):
    H = '首页'
    chk('合计 首页 利润', b.at(H, '　　利润', 'B'), 583535000)
    chk('合计 首页 收入（抵销公司之间的物资买卖）', b.at(H, '赚了多少钱：收入', 'B'), 634500000 - 1700000)
    chk('合计 首页 成本费用（抵销后）', b.at(H, '　　成本费用', 'B'), 47675000 + 3290000 - 1700000)
    chk('合计 首页 现在有多少钱', b.at(H, '现在有多少钱', 'B'), 736800000 - 24400000 + 29000000)
    chk('合计 首页 别人欠我们（不含公司之间）', b.at(H, '别人欠我们多少', 'B'), 57200000 - 1600000)
    chk('合计 首页 我们欠别人（不含公司之间）', b.at(H, '我们欠别人多少', 'B'), 14700000 + 6000000 + 3500000 - 1600000)
    chk('合计 首页 预收（不含公司之间）', b.at(H, '客户提前付的钱（预收）', 'B'), 0)
    chk('合计 利润表 物资销售收入', b.at('利润表', '物资销售收入', 'B'), 1700000)
    chk('合计 人员成本 外籍员工 本年应发', b.v('人员成本', 'C' + str(b.row('人员成本', '外籍员工', start=b.row('人员成本', '工资：应发、已发、还欠（先令）')))), 2500000)


def main(recalc, outdir):
    os.makedirs(outdir, exist_ok=True)
    b = run(recalc, outdir, 'main', {'B4': '嘉禾', 'D4': '全部', 'F4': 2026, 'H4': 11})
    checks_main(b)
    b = run(recalc, outdir, 'mine', {'B4': '嘉禾', 'D4': '一矿区', 'F4': 2026, 'H4': 11})
    checks_mine(b)
    b = run(recalc, outdir, 'total', {'B4': '合计', 'D4': '全部', 'F4': 2026, 'H4': 11})
    checks_total(b)
    bad = [x for x in RESULTS if not x[0]]
    for ok, name, got, exp in RESULTS:
        if not ok:
            print('FAIL', name, 'got', got, 'expected', exp)
    print(f'{len(RESULTS) - len(bad)}/{len(RESULTS)} ok')


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
