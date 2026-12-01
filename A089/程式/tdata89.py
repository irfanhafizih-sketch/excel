"""Made-up books for test89 / 示范 (第三版, her layout): 开账 2025-10-01, 2025-09 … 2026-03. Not her data.
fill(wb, clean) writes them into the entry book (clean=False also writes rows with mistakes, each one a red or orange problem);
fill_view(wb, v) sets the 首页 and the report selectors for look v (1..4)."""
import datetime as dt
from layout89 import *

D = lambda y, m, d: dt.datetime(y, m, d)
OPEN = D(2025, 10, 1)
CO_NAME = '示范医药代理（假资料）'

ACCOUNTS = [('农行公户', 50000), ('招商银行卡', 20000), ('微信', 5000), ('现金', None)]
CATS = [  # (name, type, 利润表项目, note)
    ('客户回款', '收货款', '', ''), ('商业回款', '收货款', '', ''), ('业务员交款', '收货款', '', ''), ('付计划款', '付货款', '', ''),
    ('付商业费用', '付商业费用', '', ''), ('发高开返点', '发高开提成', '', ''), ('发工资', '发工资', '', ''), ('发红包', '付返利红包', '', ''),
    ('快递物流费', '费用', '配送成本', ''), ('返点支出', '费用', '返点成本', ''), ('房租', '费用', '房租', ''), ('办公用品', '费用', '办公用品', ''),
    ('手续费', '费用', '交易手续费', ''), ('杂费', '费用', '', '没选项目：按其他费用（注意）'), ('营业返利', '其他收入', '营业返利', ''),
    ('利息收入', '其他收入', '其他收入', ''), ('上游保证金', '上游保证金', '', ''), ('下游保证金', '下游保证金', '', ''),
    ('借款还款', '借款', '', ''), ('备用金借支', '往来款', '', ''), ('股东投入', '股东往来', '', ''), ('内部转账', '内部转账', '', ''),
    ('薪酬类', '费用', '薪酬', ''), ('坏账', '费用', '坏账损失', '')]
BIZ = [
    dict(code='01', name='沧县药材', full='沧县药材股份公司', type='过票商业', region='沧县', r1=0.02, b1='出库金额（票面金额）', r2=0.01,
         r3a=0.09, t3=20000, r3b=0.13, paper='资质2元一本', s_noinv=0.035, s_inv=0.165, e_hi=450, e_mid='≥225元<450元', e_lo='<225元',
         e_half=0.5),
    dict(code='02', name='冀德医药', full='冀德医药物流公司', type='过票商业', region='沧州', r1=2, b1='出库金额（票面金额）', r3b=0.13,
         s_noinv=0.035, s_inv=0.165, e_hi=450, e_mid=225, e_half=0.5),
    dict(code='03', name='承德润华', full='承德润华医药公司', type='过票商业', region='承德', r1=0.03, b1='进货金额', r3b=0.13,
         paper='资质4元一本', s_inv=0.13, b3='开票减底价'),
    dict(code='04', name='芜湖直发', full='芜湖示范医药有限公司', type='厂家直发', region='安徽', r1=0.02, b1='提款金额', r3b=0.13),
    dict(code='05', name='裕景康', full='裕景康供应链', type='自营', region='天津', s_inv=0.13)]
SETTLES = [  # (name, who, gkr, days, note)
    ('代收货款', '商业', '当月发', 30, ''), ('业务结算', '业务员', '不发', 30, ''), ('预付款', '客户', '按回款', 0, ''),
    ('货到付款', '客户', '按回款', 0, ''), ('业务帐期', '客户', '按回款', 45, ''), ('直营帐期', '客户', '按回款', 60, ''),
    ('业务员代收当月发', '业务员', '当月发', 30, '测试：业务员收款、高开当月发'), ('公司留高开', '客户', '不发', 20, '测试：高开不发、应收记客户')]
PERSONS = [
    dict(code='01', name='后勤甲', dept='公司', rtype='后勤', rule='基本工资+工龄'), dict(code='02', name='后勤乙', dept='公司', rtype='后勤'),
    dict(code='03', name='直营', dept='公司', rtype='公司', rule='直营：没有高开'), dict(code='04', name='代理A', dept='代理', rtype='公司'),
    dict(code='11', name='马一', dept='天津', rtype='业务员', rule='开票 16.5%、不开票 3.5%'), dict(code='12', name='刘二', dept='天津', rtype='业务员'),
    dict(code='13', name='赵三', dept='承德', rtype='业务员', rule='底价收款'), dict(code='14', name='王四', dept='唐山', rtype='业务员'),
    dict(code='15', name='孙五', dept='唐山', rtype='业务员')]
PRODUCTS = [  # name, sup, cost, dj, gh
    ('六味丸', '张恒春', 12.5, 14.5, 19), ('逍遥丸', '张恒春', 12.5, 14.5, 19.5), ('补心丸', '张恒春', 11, 13, 18),
    ('钙片', '今增药业', 20, 26, 35), ('维C', '今增药业', 8, 10, 15), ('早早孕', '芜湖示范医药有限公司', 3, 4.5, 8),
    ('燕窝', '燕窝厂', 100, 130, 168), ('样品药', '今增药业', 5, 6, None)]
CUSTOMERS = [  # name, region, sp, biz, settle, days
    ('甲药房', '天津', '马一', '沧县药材', '代收货款', None), ('乙药房', '天津', '马一', '冀德医药', '业务帐期', None),
    ('丙诊所', '天津', '刘二', '沧县药材', '预付款', 10), ('丁连锁', '天津', '直营', '冀德医药', '直营帐期', None),
    ('戊药店', '承德', '赵三', '承德润华', '业务结算', None), ('己药店', '唐山', '王四', '冀德医药', '业务员代收当月发', None),
    ('庚药店', '唐山', '孙五', '沧县药材', '公司留高开', None), ('辛医药', '安徽', '刘二', '芜湖直发', '直营帐期', None),
    ('壬连锁', '天津', '直营', '裕景康', '直营帐期', None), ('癸药房', '天津', None, '冀德医药', '货到付款', None),
    ('子代理', '邢台', '代理A', '沧县药材', '预付款', None)]


def _put(ws, col_, row, v):
    ws[f'{col_}{row}'] = v


def fill(wb, clean=False):
    jc = wb[JC]
    jc.cell(SET['name'], 2, CO_NAME)
    jc.cell(SET['open'], 2, OPEN)
    for i, (n, a) in enumerate(ACCOUNTS):
        jc.cell(JR0 + i, 4, n)
        if a is not None:
            jc.cell(JR0 + i, 5, a)
    for i, row in enumerate(CATS):
        for j, v in enumerate(row):
            if v:
                jc.cell(JR0 + i, 7 + j, v)
    s = wb[SY]
    for i, row in enumerate(BIZ):
        for k, v in row.items():
            _put(s, SYc[k], SY_R0 + i, v)
    k_ = wb[KH]
    for i, row in enumerate(SETTLES):
        for kk, v in zip(('name', 'who', 'gkr', 'days', 'note'), row):
            if v not in (None, ''):
                _put(k_, JSc[kk], JS_R0 + i, v)
    for i, (n, reg, sp, biz, st, days) in enumerate(CUSTOMERS):
        r = KH_R0 + i
        for kk, v in (('code', f'{i + 1:02d}'), ('name', n), ('region', reg), ('sp', sp), ('biz', biz), ('settle', st), ('days', days)):
            if v is not None:
                _put(k_, KHc[kk], r, v)
    ry = wb[RY]
    for i, row in enumerate(PERSONS):
        for kk, v in row.items():
            _put(ry, RYc[kk], RY_R0 + i, v)
    sp = wb[SP]
    for i, (n, sup, cost, dj, gh) in enumerate(PRODUCTS):
        r = SP_R0 + i
        for kk, v in (('code', f'{i + 1:03d}'), ('name', n), ('sup', sup), ('unit', '盒'), ('cost', cost), ('dj', dj), ('gh', gh)):
            if v is not None:
                _put(sp, SPc[kk], r, v)
    jg = wb[JG]
    for i, (d, p, cost, dj, gh) in enumerate([(D(2026, 1, 1), '钙片', 21, None, 36), (D(2026, 2, 1), '六味丸', None, 15, None),
                                              (D(2026, 2, 1), '六味丸', None, 15.5, None)]):
        r = JG_R0 + i
        for kk, v in (('date', d), ('prod', p), ('cost', cost), ('dj', dj), ('gh', gh)):
            if v is not None:
                _put(jg, JGc[kk], r, v)
    # ---------------------------------------------------------------- 期初余额
    qy = wb[QY]
    QYR = [('应收账款', '甲药房', 5000), ('应收账款', '冀德医药', 2000), ('应收账款', '赵三', 1500), ('应收账款', '庚药店', 800),
           ('预付货款', '张恒春', 3000), ('应付货款', '今增药业', 8000), ('应收保证金', '张恒春', 10000), ('应付保证金', '代理A', 5000),
           ('其他应收', '后勤甲', 2000), ('其他应付', '某老板', 1500), ('借款', '示范银行', 50000), ('应付商业费用', '沧县药材', 1200),
           ('应付高开提成', '马一', 800), ('应付高开提成', '唐山', 300), ('应付工资', '后勤甲', 3000), ('应返红包', '丁连锁', 500),
           ('应返红包', '', 200), ('库存商品（无数量）', '冀德医药', 1000), ('其他应收', '', 600)]
    if not clean:
        QYR += [('应收账款', '不存在的人', 100), ('应付工资', '甲药房', 50), ('不认得的项目', '张恒春', 10), ('借款', '示范银行', '一万')]
    for i, (it, ob, amt) in enumerate(QYR):
        r = QY_R0 + i
        _put(qy, QYc['item'], r, it)
        if ob:
            _put(qy, QYc['obj'], r, ob)
        _put(qy, QYc['amt'], r, amt)
    # ---------------------------------------------------------------- 实时自动库存 (期初数量、安全库存)
    kc = wb[KC]
    blocks = [('沧县药材', [('六味丸', 300, 50), ('逍遥丸', 200, 50), ('补心丸', 100, 30), ('维C', 0, 20)]),
              ('冀德医药', [('钙片', 120, 20), ('维C', 500, 100), ('六味丸', 50, 20)]),
              ('承德润华', [('钙片', 60, 10), ('逍遥丸', 40, 10)]),
              ('裕景康', [('燕窝', 10, 5)])]
    for b, (biz, rows) in enumerate(blocks, 1):
        Ck = kc_cols(b)
        kc[f'{Ck["biz"]}{KC_HR}'] = biz
        for i, (p, q0, safe) in enumerate(rows):
            r = KC_R0 + i
            kc[f'{Ck["no"]}{r}'] = i + 1
            kc[f'{Ck["prod"]}{r}'] = p
            kc[f'{Ck["q0"]}{r}'] = q0
            kc[f'{Ck["safe"]}{r}'] = safe
    if not clean:
        Ck = kc_cols(1)
        kc[f'{Ck["prod"]}{KC_R0 + 10}'] = '不认得的药'
        kc[f'{Ck["q0"]}{KC_R0 + 10}'] = 5
    # ---------------------------------------------------------------- 采购录入 (发货日期, 入库日期, 入库商业, 供应商, 商品, 数量, 进货价, 折算, 结算方式, 发票号)
    gj = wb[GJ]
    GR = [
        (D(2025, 9, 25), D(2025, 9, 28), '沧县药材', '张恒春', '六味丸', 100, None, None, '帐期', 'P0925'),      # 开账以前：只算统计
        (D(2025, 9, 28), D(2025, 10, 3), '沧县药材', '张恒春', '逍遥丸', 100, None, None, '帐期', 'P0928'),      # 开账时在途
        (D(2025, 10, 5), D(2025, 10, 8), '沧县药材', '张恒春', '六味丸', 400, None, 300, '帐期', 'P1005'),
        (D(2025, 10, 5), D(2025, 10, 8), '沧县药材', '张恒春', '补心丸', 200, None, None, None, None),
        (D(2025, 10, 12), D(2025, 10, 15), '冀德医药', '今增药业', '钙片', 300, None, None, '预付款', 'P1012'),
        (D(2025, 10, 12), D(2025, 10, 15), '冀德医药', '今增药业', '维C', 1000, 7.8, None, None, None),
        (D(2025, 11, 3), D(2025, 11, 6), '承德润华', '今增药业', '钙片', 200, None, 120, '帐期', 'P1103'),
        (D(2025, 11, 20), None, '沧县药材', '张恒春', '逍遥丸', 300, None, None, '帐期', 'P1120'),             # 在途（还没入库）
        (D(2025, 12, 2), D(2025, 12, 1), '冀德医药', '今增药业', '维C', 500, None, None, '现款', 'P1202'),     # 入库早于发货：注意
        (D(2025, 12, 10), D(2025, 12, 12), '裕景康', '燕窝厂', '燕窝', 30, None, None, '预付款', 'P1210'),
        (D(2026, 1, 8), D(2026, 1, 10), '冀德医药', '今增药业', '钙片', 200, None, None, '帐期', 'P0108'),
        (D(2026, 2, 5), D(2026, 2, 7), '沧县药材', '张恒春', '六味丸', 300, 12, None, '帐期', 'P0205'),
        (D(2026, 3, 3), D(2026, 3, 5), '承德润华', '今增药业', '逍遥丸', 100, None, None, '帐期', 'P0303')]
    if not clean:
        GR += [(D(2026, 3, 10), D(2026, 3, 11), '芜湖直发', '芜湖示范医药有限公司', '早早孕', 10, None, None, None, None),   # 直发不进库存：红字
               (D(2026, 3, 10), D(2026, 3, 11), '沧县药材', '甲药房', '六味丸', 10, None, None, None, None),               # 供应商是客户：红字
               (D(2026, 3, 12), D(2026, 3, 12), '沧县药材', '张恒春', '不认得的药', 10, None, None, None, None)]
    for i, (d, idd, biz, sup, p, q, price, disc, terms, invno) in enumerate(GR):
        r = GJ_R0 + i
        for kk, v in (('date', d), ('idate', idd), ('biz', biz), ('sup', sup), ('prod', p), ('qty', q), ('price', price), ('disc', disc),
                      ('terms', terms), ('invno', invno)):
            if v is not None:
                _put(gj, GJc[kk], r, v)
    # ---------------------------------------------------------------- 销售录入 (日期, 出库商业, 客户, 业务员, 商品, 数量, 单价, 结款方式, 帐期, 是否开票, 运费, 底价)
    xs = wb[XS]
    SR = [
        # 2025-10
        (D(2025, 10, 9), None, '甲药房', None, '六味丸', 20, 25, None, None, '是', 12, None),
        (D(2025, 10, 9), None, '甲药房', None, '补心丸', 10, 22, None, None, '是', None, None),
        (D(2025, 10, 10), None, '乙药房', None, '钙片', 30, 40, None, None, '否', 15, None),
        (D(2025, 10, 11), None, '丙诊所', None, '六味丸', 15, 24, None, None, '是', 10, None),
        (D(2025, 10, 16), None, '丁连锁', None, '维C', 100, None, None, None, '是', None, None),
        (D(2025, 10, 18), None, '戊药店', None, '钙片', 20, 38, None, None, '是', 8, None),
        (D(2025, 10, 20), None, '己药店', None, '维C', 50, 16, None, None, '否', None, None),
        (D(2025, 10, 22), None, '庚药店', None, '逍遥丸', 30, 24, None, None, '是', None, None),
        (D(2025, 10, 25), None, '辛医药', None, '早早孕', 200, 10, None, None, '是', None, None),
        # 2025-11
        (D(2025, 11, 2), None, '甲药房', None, '六味丸', -5, 25, None, None, '是', None, None),           # 退货
        (D(2025, 11, 5), None, '乙药房', None, '钙片', 40, 42, None, None, '是', 20, None),
        (D(2025, 11, 8), None, '戊药店', None, '逍遥丸', 25, 26, None, None, '是', None, None),
        (D(2025, 11, 12), None, '癸药房', None, '维C', 30, None, None, None, '否', None, None),          # 没有业务员：注意
        (D(2025, 11, 15), None, '甲药房', '刘二', '补心丸', 15, 21, None, None, '是', 6, None),           # 改了业务员
        (D(2025, 11, 20), None, '子代理', None, '六味丸', 60, None, None, None, '是', None, None),
        (D(2025, 11, 25), None, '辛医药', None, '早早孕', 300, 9.5, None, None, '是', None, None),
        # 2025-12
        (D(2025, 12, 3), None, '乙药房', None, '维C', 80, 14, None, None, '否', 9, None),
        (D(2025, 12, 6), None, '壬连锁', None, '燕窝', 5, 200, None, None, '是', None, None),
        (D(2025, 12, 9), None, '甲药房', None, '六味丸', 30, 26, None, 20, '是', None, None),          # 改了帐期
        (D(2025, 12, 15), None, '己药店', None, '钙片', 10, 45, None, None, '是', 5, None),
        (D(2025, 12, 18), None, '戊药店', None, '钙片', 15, 39, None, None, '否', None, 27),            # 改了底价
        (D(2025, 12, 20), None, '庚药店', None, '补心丸', 20, 23, None, None, '否', None, None),
        (D(2025, 12, 22), None, '丙诊所', None, '逍遥丸', 10, 13, None, None, '是', None, None),        # 卖得比底价低：注意
        # 2026-01
        (D(2026, 1, 5), None, '甲药房', None, '六味丸', 40, 26, None, None, '是', 15, None),
        (D(2026, 1, 5), None, '甲药房', None, '逍遥丸', 10, 26, None, None, '是', None, None),
        (D(2026, 1, 12), None, '乙药房', None, '钙片', 25, None, None, None, '是', None, None),
        (D(2026, 1, 15), None, '戊药店', None, '逍遥丸', 20, 27, None, None, '是', 6, None),
        (D(2026, 1, 20), None, '丁连锁', None, '钙片', 30, 36, None, None, '是', None, None),
        (D(2026, 1, 28), None, '辛医药', None, '早早孕', 100, 10, None, None, '是', None, None),
        # 2026-02
        (D(2026, 2, 3), None, '甲药房', None, '六味丸', 25, None, None, None, '是', None, None),
        (D(2026, 2, 10), None, '己药店', None, '维C', 60, 16, None, None, '否', 4, None),
        (D(2026, 2, 14), None, '庚药店', None, '六味丸', 15, 25, '代收货款', None, '是', None, None),  # 改了结款方式
        (D(2026, 2, 20), None, '戊药店', None, '钙片', -3, 39, None, None, '是', None, None),           # 退货（业务结算）
        (D(2026, 2, 25), None, '乙药房', None, '维C', 50, 15, None, None, None, None, None),            # 是否开票空着：注意
        # 2026-03
        (D(2026, 3, 2), None, '甲药房', None, '补心丸', 30, 22, None, None, '是', 10, None),
        (D(2026, 3, 5), '冀德医药', '甲药房', None, '钙片', 10, 40, None, None, '是', None, None),     # 别的商业出库
        (D(2026, 3, 9), None, '壬连锁', None, '燕窝', 3, 210, None, None, '否', None, None),
        (D(2026, 3, 15), None, '丙诊所', None, '六味丸', 10, 24, None, None, '是', None, None),
        (D(2026, 3, 18), None, '子代理', None, '逍遥丸', 20, None, None, None, '否', None, None),
        (D(2026, 3, 22), None, '戊药店', None, '逍遥丸', 30, 28, None, None, '是', 4, None)]
    if not clean:
        SR += [(D(2025, 9, 20), None, '甲药房', None, '六味丸', 10, 25, None, None, '是', None, None),   # 开账以前：红字
               (D(2026, 3, 20), None, '不认得的客户', None, '六味丸', 5, 25, None, None, '是', None, None),
               (D(2026, 3, 21), None, '甲药房', None, '不认得的药', 5, 25, None, None, '是', None, None),
               (D(2026, 3, 22), None, '甲药房', '不认得的人', '六味丸', 5, 25, None, None, '是', None, None),
               (D(2026, 3, 23), None, '甲药房', None, '六味丸', '五', 25, None, None, '是', None, None),
               (D(2026, 3, 24), None, '甲药房', None, '样品药', 2, None, None, None, '是', None, None),       # 没有供货价：注意
               (D(2026, 3, 25), None, '甲药房', None, '六味丸', 2, 25, '不认得的方式', None, '是', None, None),
               (D(2026, 3, 26), None, '辛医药', None, '早早孕', 10, 9, '业务结算', None, '是', None, None),   # 直发＋业务结算：注意
               (D(2026, 3, 27), None, '甲药房', None, '六味丸', 2, 25, None, None, '是', None, 0)]        # 底价 0：注意
    for i, (d, biz, cus, spn, p, q, price, settle, days, inv, exp, dj) in enumerate(SR):
        r = XS_R0 + i
        for kk, v in (('date', d), ('biz', biz), ('cus', cus), ('sp', spn), ('prod', p), ('qty', q), ('price', price),
                      ('settle', settle), ('days', days), ('inv', inv), ('exp', exp), ('dj', dj)):
            if v is not None:
                _put(xs, XSc[kk], r, v)
    # ---------------------------------------------------------------- 资金录入 (日期, 账户, 摘要, 收入, 支出, 收支类别, 对方账户, 对象)
    zj = wb[ZJ]
    ZR = [
        (D(2025, 9, 30), '微信', '开账以前的', 100, None, '杂费', None, None),
        (D(2025, 10, 6), '农行公户', '甲药房期初欠款', 3000, None, '客户回款', None, '甲药房'),
        (D(2025, 10, 15), '招商银行卡', '冀德代收', 1500, None, '商业回款', None, '冀德医药'),
        (D(2025, 10, 20), '农行公户', '付张恒春货款', None, 5000, '付计划款', None, '张恒春'),
        (D(2025, 10, 25), '微信', '快递费', None, 200, '快递物流费', None, None),
        (D(2025, 10, 28), '农行公户', '房租', None, 3000, '房租', None, None),
        (D(2025, 10, 30), '招商银行卡', '赵三交底价款', 1200, None, '业务员交款', None, '赵三'),
        (D(2025, 11, 4), '农行公户', '沧县代收甲药房', 600, None, '商业回款', None, '沧县药材'),
        (D(2025, 11, 6), '招商银行卡', '丙诊所回款', 360, None, '客户回款', None, '丙诊所'),
        (D(2025, 11, 10), '农行公户', '付沧县费用', None, 1500, '付商业费用', None, '沧县药材'),
        (D(2025, 11, 15), '微信', '发马一高开', None, 400, '发高开返点', None, '马一'),
        (D(2025, 11, 20), '农行公户', '发工资', None, 3000, '发工资', None, '后勤甲'),
        (D(2025, 11, 22), '微信', '发红包', None, 300, '发红包', None, '丁连锁'),
        (D(2025, 11, 23), '微信', '发红包（没写客户）', None, 100, '发红包', None, None),
        (D(2025, 11, 25), '农行公户', '交保证金', None, 5000, '上游保证金', None, '张恒春'),
        (D(2025, 11, 28), '招商银行卡', '代理交保证金', 3000, None, '下游保证金', None, '代理A'),
        (D(2025, 12, 1), '农行公户', '借款', 20000, None, '借款还款', None, '示范银行'),
        (D(2025, 12, 5), '现金', '后勤乙借支', None, 500, '备用金借支', None, '后勤乙'),
        (D(2025, 12, 8), '农行公户', '股东投入', 30000, None, '股东投入', None, '老板'),
        (D(2025, 12, 10), '农行公户', '转到微信', None, 2000, '内部转账', '微信', None),
        (D(2025, 12, 12), '农行公户', '营业返利', 800, None, '营业返利', None, None),
        (D(2025, 12, 15), '招商银行卡', '乙药房回款', 1000, None, '客户回款', None, '乙药房'),
        (D(2025, 12, 18), '招商银行卡', '辛医药直发提款', 1500, None, '商业回款', None, '芜湖直发'),
        (D(2025, 12, 20), '微信', '办公用品', None, 150, '办公用品', None, None),
        (D(2025, 12, 28), '农行公户', '手续费', None, 15, '手续费', None, None),
        (D(2026, 1, 6), '农行公户', '甲药房回款', 2000, None, '客户回款', None, '甲药房'),
        (D(2026, 1, 8), '招商银行卡', '己药店的钱（己的业务员代收）', 800, None, '业务员交款', None, '王四'),
        (D(2026, 1, 10), '农行公户', '付今增货款', None, 8000, '付计划款', None, '今增药业'),
        (D(2026, 1, 15), '微信', '杂费', None, 80, '杂费', None, None),
        (D(2026, 1, 20), '招商银行卡', '利息', 12, None, '利息收入', None, None),
        (D(2026, 1, 25), '农行公户', '还借款', None, 10000, '借款还款', None, '示范银行'),
        (D(2026, 1, 28), '微信', '发高开（唐山）', None, 200, '发高开返点', None, '孙五'),
        (D(2026, 2, 4), '农行公户', '甲药房回款', 1500, None, '客户回款', None, '甲药房'),
        (D(2026, 2, 8), '招商银行卡', '庚药店回款', 1000, None, '客户回款', None, '庚药店'),
        (D(2026, 2, 12), '现金', '后勤乙还借支', 300, None, '备用金借支', None, '后勤乙'),
        (D(2026, 2, 18), '农行公户', '燕窝厂货款', None, 3000, '付计划款', None, '燕窝厂'),
        (D(2026, 2, 26), '农行公户', '发工资', None, 3200, '发工资', None, '后勤甲'),
        (D(2026, 3, 3), '农行公户', '丁连锁回款', 2500, None, '客户回款', None, '丁连锁'),
        (D(2026, 3, 8), '招商银行卡', '冀德代收', 2000, None, '商业回款', None, '冀德医药'),
        (D(2026, 3, 12), '微信', '返点支出', None, 120, '返点支出', None, None),
        (D(2026, 3, 16), '农行公户', '退代理保证金', None, 1000, '下游保证金', None, '代理A'),
        (D(2026, 3, 20), '招商银行卡', '薪酬（补贴）', None, 500, '薪酬类', None, None),
        (D(2026, 3, 25), '农行公户', '张恒春退保证金', 2000, None, '上游保证金', None, '张恒春')]
    if not clean:
        ZR += [(D(2026, 3, 26), '农行公户', '没写类别', None, 77, None, None, None),
               (D(2026, 3, 26), '农行公户', '付货款没写对象', None, 66, '付计划款', None, None),
               (D(2026, 3, 27), '农行公户', '对象不认得', 55, None, '客户回款', None, '不认得的人'),
               (D(2026, 3, 27), '农行公户', '对象类型不对', 44, None, '客户回款', None, '张恒春'),
               (D(2026, 3, 28), '农行公户', '转给自己', None, 33, '内部转账', '农行公户', None),
               (D(2026, 3, 28), '不认得的账户', '账户不对', 22, None, '客户回款', None, '甲药房'),
               (D(2026, 3, 29), '农行公户', '收入支出都填', 10, 10, '客户回款', None, '甲药房')]
    for i, (d, acct, memo, inc, out, cat, peer, obj) in enumerate(ZR):
        r = ZJ_R0 + i
        for kk, v in (('date', d), ('acct', acct), ('memo', memo), ('inc', inc), ('out', out), ('cat', cat), ('peer', peer), ('obj', obj)):
            if v is not None:
                _put(zj, ZJc[kk], r, v)
    # ---------------------------------------------------------------- 往来调整
    tz = wb[TZ]
    TR = [(D(2025, 12, 31), '乙药房', '客户折让', 100, '对账折让'), (D(2026, 1, 31), '庚药店', '坏账核销', 50, '收不回'),
          (D(2026, 1, 31), '马一', '业务员扣款', 30, '扣款'), (D(2026, 2, 28), '孙五', '业务员补发', 60, '补发'),
          (D(2026, 2, 28), '沧县药材', '商业费用调整', 40, '少算的'), (D(2026, 3, 31), '张恒春', '厂家返利', 500, '返利抵货款')]
    if not clean:
        TR += [(D(2026, 3, 31), '甲药房', '业务员扣款', 10, '对象类型不对'), (D(2025, 9, 30), '乙药房', '客户折让', 10, '开账以前')]
    for i, (d, ob, at, amt, memo) in enumerate(TR):
        r = TZ_R0 + i
        for kk, v in (('date', d), ('obj', ob), ('atype', at), ('amt', amt), ('memo', memo)):
            _put(tz, TZc[kk], r, v)
    # ---------------------------------------------------------------- 直营红包费用、后勤工资费用、商业费用
    hb = wb[HB]
    HR = [('2025-11', '丁连锁', '维C', 100, 1, None), ('2025-12', '丁连锁', '维C', None, None, 80), ('2026-01', '壬连锁', '燕窝', 5, 10, None),
          ('2026-03', '丁连锁', '钙片', 30, 2, None)]
    if not clean:
        HR += [('2026-03', '不认得的连锁', None, None, None, 10)]
    for i, (m, cus, p, q, unit, amt) in enumerate(HR):
        r = HB_R0 + i
        for kk, v in (('month', m), ('cus', cus), ('prod', p), ('qty', q), ('unit', unit), ('amt', amt)):
            if v is not None:
                _put(hb, HBc[kk], r, v)
    gz = wb[GZ]
    GZR = []
    for y, mth in ((2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)):
        GZR.append((f'{y}-{mth:02d}', '后勤甲', '会计', 3000, 200, 500 if mth == 12 else 0, 0, 220, 60, 10, 5, 0))
        GZR.append((f'{y}-{mth:02d}', '后勤乙', '库管', 2500, 100, 0, 150 if mth == 1 else 0, 200, 50, 8, 4, 30 if mth == 2 else 0))
    if not clean:
        GZR.append(('2026-03', '后勤甲', '会计', 1, 0, 0, 0, 0, 0, 0, 0, 0))      # 同一个人同一个月：红字
    for i, row in enumerate(GZR):
        r = GZ_R0 + i
        for kk, v in zip(('month', 'name', 'post', 'base', 'sen', 'bonus', 'travel', 'ins1', 'ins2', 'ins3', 'ins4', 'oded'), row):
            if v not in (None, 0) or kk in ('base',):
                _put(gz, GZc[kk], r, v)
    fy = wb[FY]
    FR = [('2025-12', '沧县药材', dict(f1=60, f2=20, f3a=30, f5=12, f6=4)), ('2026-01', '冀德医药', {})]
    for i, (m, biz, fees) in enumerate(FR):
        r = FY_R0 + i
        _put(fy, FYc['month'], r, m)
        _put(fy, FYc['biz'], r, biz)
        for kk, v in fees.items():
            _put(fy, FYc[kk], r, v)
    # ---------------------------------------------------------------- 保证金登记 (register only)
    bz = wb[BZ]
    for kk, v in (('no', 1), ('fac', '张恒春'), ('amt', 5000), ('rcpt', '有'), ('note', '2025-11-25 交')):
        _put(bz, BZLc[kk], BZ_R0, v)
    for kk, v in (('no', 1), ('agent', '代理A'), ('amt', 3000), ('prod', '六味丸'), ('rcpt', '有')):
        _put(bz, BZRc[kk], BZ_R0, v)


VIEWS = {  # 首页 (年, 月, 起始, 截止), 客户利润 (期间, 业务员), 产品利润 期间, 人员利润 (业务员, 期间)
    1: dict(home=(2025, 12, None, None), kl=('本年', None), cb='本月', rp=(None, '本年')),
    2: dict(home=(2026, 2, D(2025, 11, 1), D(2026, 1, 31)), kl=('区间', '马一'), cb='本年', rp=('赵三', '区间')),
    3: dict(home=(None, None, None, None), kl=(None, None), cb=None, rp=(None, None)),
    4: dict(home=(2025, 9, None, None), kl=('本月', None), cb='本月', rp=(None, '本月')),
}


def fill_view(wb, v):
    from rbase89 import HOME, KLR, CB, YWC
    V = VIEWS[v]
    y, m, lo, hi = V['home']
    h = wb[HOME]
    for cell, val in (('B4', y), ('D4', m), ('F4', lo), ('H4', hi)):
        h[cell] = val
    wb[KLR]['B3'], wb[KLR]['E3'] = V['kl']
    wb[CB]['B3'] = V['cb']
    wb[YWC]['B3'], wb[YWC]['E3'] = V['rp']


def view_tuple(v):
    return VIEWS[v]['home']
