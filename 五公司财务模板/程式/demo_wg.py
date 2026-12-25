"""示范（测试）资料：五家公司，跨年。make() 回传纯资料（跟表格无关，check_wg 用同一份独立算）；write() 填进录入本。hard=True 会混进各种难搞的情况。"""
import datetime as dt, random
from lay_wg import *

D = dt.date
CO5 = ['回收站', '广东厂', '社区食堂', '综合利用', '备用公司']
FULL = ['示范甲再生资源回收有限公司', '示范乙再生资源（广东）有限公司', '示范丙社区食堂', '示范丁资源综合利用有限公司', '示范戊公司（备用）']
NS = ['一般', '一般', '小规模', '一般', '一般']; SL = [.13, .13, .01, .13, .13]
SUP = {0: ['废品散户张三', '废品散户李四', '东城家电回收点', '机械厂处理部'], 1: ['佛山废品站', '机械厂处理部'], 2: ['粮油批发部', '菜市场老王', '肉联厂'], 3: ['塑料回收大户', '造粒厂', '东城家电回收点'], 4: []}
CUS = {0: ['钢铁厂', '铜业公司', '铝材厂'], 1: ['香港贸易行', '铜业公司', '越南采购商'], 2: ['社区居民（散客）', '街道办食堂订餐'], 3: ['管材厂', '鞋材厂', '建材公司'], 4: []}
OTH = ['运输队', '设备供应商', '老板（个人）']


def make(seed=7, hard=False, start=D(2026, 11, 1), last=D(2027, 2, 20), per=1.0, open_=True, nice=False):
    R = random.Random(seed); d = dict(启用=start, 无票='是' if not hard else '否', 专率=.13, 公司=list(zip(CO5, FULL, NS, SL)))
    m2 = lambda x: round(x + 1e-9, 2)
    accs = [(c, f'{CO5[c]}-{n}') for c in range(5) for n in ('现金', '基本户', '微信')] + [(0, '回收站-农商行'), (1, '广东厂-外币户')]
    d['账户'] = [(CO5[c], n, m2(R.uniform(2e3, 8e4)) if open_ and c < 4 else (0 if c < 4 else None)) for c, n in accs]
    if nice:                                                   # 示范档：钱够付、货够出，首页检查全部是 ✔
        big_ = {'回收站-现金': 36500, '广东厂-现金': 28800, '社区食堂-现金': 39600, '综合利用-现金': 24100, '回收站-基本户': 862400.35, '广东厂-基本户': 415300, '社区食堂-基本户': 68200.8, '综合利用-基本户': 536900, '社区食堂-微信': 21050}; d['账户'] = [(a, n, big_.get(n, v)) for a, n, v in d['账户']]
    d['单位'] = sorted({x for k in (SUP, CUS) for v in k.values() for x in v}) + OTH
    票 = {'香港贸易行': None, '粮油批发部': '示范粮油批发部（个体工商户）', '铜业公司': '示范铜业有限公司'}
    d['票名'] = {k: v for k, v in 票.items() if v}
    d['货品'] = [g for g in GOODS]
    d['科目期初'] = {'其他应收款': [5000, 0, 0, 3000, 0], '长期待摊费用': [0, 24000, 0, 0, 0], '短期借款': [200000, 0, 0, 300000, 0], '应付职工薪酬': [21000, 18000, 9000, 15000, 0], '应交税费': [3200.5, -8000, 0, 1500, 0], '其他应付款': [0, 50000, 0, 0, 0], '长期借款': [0, 0, 0, 0, 0], '实收资本': [500000, 300000, 50000, 400000, 0]} if open_ else {}
    d['往来期初'] = [(0, '钢铁厂', 56000, None, 20000, None), (0, '东城家电回收点', None, 23000, None, 23000), (0, '铜业公司', -12000, None, None, None), (1, '佛山废品站', None, 18000, None, None), (3, '管材厂', 34500.5, None, None, None), (3, '塑料回收大户', None, -6000, None, None), (0, '广东厂', 30000, None, 30000, None), (1, '回收站', None, 30000, None, 30000)] if open_ else []
    d['存货期初'] = [(0, '废旧家电', 20, 36000), (0, '拆解铜', 1.5, 78000), (1, '拆解铜', 2, 106000), (3, '废塑料', 30, 66000), (3, '再生粉', 5, 24000), (2, '大米', 500, 1400)] if open_ else []
    if nice:
        d['存货期初'] += [(3, '拆解塑料', 6, 24600), (2, '食用油', 120, 780), (3, '破碎料', 8, 24800)]
    K = {}
    for c, g, q, v in d['存货期初']:
        K[c, g] = q
    F = {k: [] for k in (ZJ, CG, XS, JG, GZ, GD, FL, JX, XX)}
    days = [start + dt.timedelta(i) for i in range((last - start).days + 1)]
    price = {'废旧家电': 1900, '废旧机械': 2300, '混合废料': 1200, '拆解铁': 2600, '拆解铜': 58000, '拆解铝': 15500, '拆解塑料': 3900, '废塑料': 2300, '再生粉': 6800, '热熔胶': 12500, '大米': 2.9, '食用油': 6.5, '肉类': 14, '蔬菜': 3.2}
    owe, due = {}, {}
    no = [0]
    def inv(sheet, me, he, date, amt, rate, kind, k):
        no[0] += 1
        se = m2(amt / (1 + rate) * rate) if rate else 0.0
        nm = d['票名'].get(he, FULL[CO5.index(he)] if he in CO5 else he)
        row = {'序号': len(F[sheet]) + 1, '数电发票号码': f'2644{no[0]:016d}', '销方名称': nm if sheet == JX else FULL[me], '购买方名称': FULL[me] if sheet == JX else nm, '开票日期': f'{date:%Y-%m-%d} 10:{no[0] % 60:02d}:00', '金额': m2(amt - se), '税额': se, '价税合计': amt, '发票来源': '电子发票服务平台',
               '发票票种': '数电发票（增值税专用发票）' if kind == '专票' else '数电发票（普通发票）', '发票状态': '正常', '是否正数发票': '是', '发票风险等级': '正常', '开票人': '示范'}
        F[sheet].append(row)
    def buy(c, day, g, q, who, kind, r=.13):
        p = m2(price.get(g, 100) * R.uniform(.94, 1.06)); amt = m2(q * p); K[c, g] = K.get((c, g), 0) + q
        F[CG].append(dict(日期=day, 公司=CO5[c], 供应商=who, 单号=f'CG{day:%m%d}{len(F[CG]) % 100:02d}', 货品=g, 数量=q, 单价=p, 发票=kind, 税率=r if kind == '专票' and r != .13 else None)); due[c, who] = due.get((c, who), 0) + amt
        if kind != '无票' and R.random() < .75:
            inv(JX, c, who, min(day + dt.timedelta(R.randint(0, 12)), last), amt, r if kind == '专票' else 0, kind, '进')
    def sell(c, day, g, q, who, kind, nx=None, k=1.0):
        if nice and g not in ('餐费收入', '加工服务'):
            q = min(q, round(K.get((c, g), 0) * .8, 3))
            if q <= .01:
                return
            K[c, g] -= q
            if who in CO5:
                K[CO5.index(who), g] = K.get((CO5.index(who), g), 0) + q
        p = m2(price.get(g, 100) * 1.32 * R.uniform(.96, 1.05) * k); amt = m2(q * p)
        F[XS].append(dict(日期=day, 公司=CO5[c], 客户=who, 单号=f'XS{day:%m%d}{len(F[XS]) % 100:02d}', 货品=g, 数量=q, 单价=p, 内外=nx, 发票=kind, 外币=m2(amt / 7.1) if nx == '出口' else None)); owe[c, who] = owe.get((c, who), 0) + amt
        if kind != '无票' and R.random() < .8:
            rt = 0 if nx == '出口' else SL[c]; dd = min(day + dt.timedelta(R.randint(0, 6)), last); inv(XX, c, who, dd, amt, rt, kind, '销')
            if who in CO5:
                inv(JX, CO5.index(who), CO5[c], dd, amt, rt, kind, '进')
    def cash(day, a, cat, amt, who=None, out=True, zy=None, to=None):
        if amt:
            F[ZJ].append(dict(日期=day, 账户=a, 类别=cat, 摘要=zy or cat, 单位=who, 对方=to, **({'支出': m2(amt)} if out else {'收入': m2(amt)})))
    seq = [0]
    def order(c, day, kind, ins, outs, fee=None):
        if nice:
            f = min([1] + [K.get((c, g), 0) * .95 / q for g, q in ins])
            if f < .05:
                return
            ins, outs = [(g, round(q * f, 3)) for g, q in ins], [(g, round(q * f, 3), w) for g, q, w in outs]
            for g, q in ins:
                K[c, g] -= q
            for g, q, w in outs:
                K[c, g] = K.get((c, g), 0) + q
        seq[0] += 1; n = f'{"CJ" if kind == "拆解" else "JG"}{day:%y%m%d}-{seq[0]:03d}'
        for i in range(max(len(ins), len(outs))):
            a = ins[i] if i < len(ins) else (None, None); b = outs[i] if i < len(outs) else (None, None, None)
            F[JG].append(dict(日期=day, 公司=CO5[c], 单号=n, 类型=kind, 领货=a[0], 领数=a[1], 产货=b[0], 产数=b[1], 系数=b[2], 加工费=fee if i == 0 else None))
    ye = ['专票', '普票', '无票', '无票']
    for n, day in enumerate(days):
        wk = day.weekday()
        nxt = day + dt.timedelta(1)
        if nxt.day in (1, 2) and not any(x['月份'] == day.year * 100 + day.month for x in F[GZ]) and nxt.month != day.month or day == last:
            for c, k in ((0, 5), (1, 4), (2, 3), (3, 4)):
                for i in range(k):
                    F[GZ].append(dict(月份=day.year * 100 + day.month, 公司=CO5[c], 姓名=f'{"甲乙丙丁"[c]}{i + 1}', 用途=['生产', '生产', '管理', '销售', '生产'][i], 基本=4200 + 150 * i, 加班=R.choice([None, 300, 450.5]), 补贴=R.choice([None, 200]), 扣款=R.choice([None, None, 50]), 个社=380, 个税=R.choice([None, 12.6]), 公社=860))
            F[FL].append(dict(日期=day, 公司='综合利用', 摘要='计提附加税', 借方='税金及附加', 贷方='应交税费', 金额=210 + n)); F[FL].append(dict(日期=day, 公司='广东厂', 摘要='摊装修费', 借方='管理费用', 贷方='长期待摊费用', 金额=1000))
        if wk == 6:
            continue
        for _ in range(max(1, round(per)) if R.random() < min(1, per) else 0):
            g = R.choice(['废旧家电', '废旧机械', '混合废料']); buy(0, day, g, round(R.uniform(3, 9), 2), R.choice(SUP[0]), R.choice(ye))
            if n % 2 == 0:
                q = round(R.uniform(2, 6), 2); order(0, day, '拆解', [('废旧家电', q)], [('拆解铁', round(q * .55, 3), 1), ('拆解铜', round(q * .04, 3), 20), ('拆解铝', round(q * .08, 3), 6), ('拆解塑料', round(q * .25, 3), 1.5)], 200 if n % 4 == 0 else None)
            if n % 3 == 0:
                sell(0, day, R.choice(['拆解铁', '拆解铝']), round(R.uniform(.2, 2), 2), R.choice(CUS[0]), R.choice(ye[:3]))
            if n % 5 == 0:
                sell(0, day, '拆解铜', round(R.uniform(.05, .2), 3), '广东厂', '专票', k=.8)
            if n % 7 == 0:
                sell(0, day, '拆解塑料', round(R.uniform(.5, 2), 2), '综合利用', R.choice(['专票', '普票']), k=.8)
            if n % 4 == 1:
                buy(1, day, '废旧机械', round(R.uniform(4, 8), 2), R.choice(SUP[1]), R.choice(ye)); q = round(R.uniform(2, 4), 2)
                order(1, day, '拆解', [('废旧机械', q)], [('拆解铁', round(q * .7, 3), None), ('拆解铜', round(q * .05, 3), 18)])
            if n % 6 == 2:
                sell(1, day, '拆解铜', round(R.uniform(.05, .25), 3), R.choice(['香港贸易行', '越南采购商']), '普票', '出口')
            if n % 6 == 4:
                sell(1, day, R.choice(['拆解铜', '拆解铁']), round(R.uniform(.05, .3), 3), '铜业公司', '专票', '内销')
            for g, q in (('大米', 100), ('食用油', 20), ('肉类', 35), ('蔬菜', 60)):
                if R.random() < .35:
                    buy(2, day, g, q + R.randint(0, 20), R.choice(SUP[2]), R.choice(['普票', '无票']))
            if n % 3 == 0:
                order(2, day, '领用耗用', [('大米', 60), ('食用油', 9), ('肉类', 20), ('蔬菜', 40)], [])
            sell(2, day, '餐费收入', R.randint(60, 120), CUS[2][n % 5 == 0], '无票' if n % 5 else '普票', k=.09)
            if n % 3 == 1:
                buy(3, day, '废塑料', round(R.uniform(4, 10), 2), R.choice(SUP[3]), R.choice(ye)); q = round(R.uniform(3, 7), 2)
                order(3, day, '加工', [('废塑料', q)], [('清洗料', round(q * .9, 3), None)]); order(3, day, '加工', [('清洗料', round(q * .9, 3))], [('破碎料', round(q * .88, 3), None)]); order(3, day, '加工', [('破碎料', round(q * .8, 3)), ('拆解塑料', .1)], [('再生粉', round(q * .6, 3), 1), ('热熔胶', round(q * .15, 3), 1.8)], 350)
            if n % 3 == 2:
                sell(3, day, R.choice(['再生粉', '热熔胶']), round(R.uniform(.3, 2), 2), R.choice(CUS[3]), R.choice(ye[:3]))
        if wk == 4:                                              # 每周五收付款
            for (c, who), v in list(owe.items()):
                if v > 0 and who not in CO5 and R.random() < .6:
                    a = m2(v * R.choice([1, .5, .7])); cash(day, f'{CO5[c]}-{"微信" if c == 2 else "基本户"}', '餐费收款' if c == 2 else '销售收款', a, who, False); owe[c, who] = v - a
                elif v > 5000 and who in CO5 and R.random() < .5:
                    a = m2(v * .8); b = CO5.index(who); cash(day, f'{CO5[c]}-基本户', '销售收款', a, who, False); cash(day, f'{who}-基本户', '付供应商货款', a, CO5[c]); owe[c, who] = v - a
            for (c, who), v in list(due.items()):
                if v > 0 and R.random() < .6:
                    a = m2(v * R.choice([1, .5])); cash(day, f'{CO5[c]}-{"现金" if v < 3000 else "基本户"}', '付供应商货款', a, who); due[c, who] = v - a
        if day.day in (5, 15, 25):
            for c, cat, a, zy in ((0, '水电费（车间）', 1800, None), (1, '报关、港杂费', 960, None), (2, '燃气费（厨房）', 640, None), (3, '加工辅料、维修', 1250, None), (R.randint(0, 3), '办公费', 230, None), (R.randint(0, 3), '业务招待费', 480, None), (0, '运费', 700, None)):
                cash(day, f'{CO5[c]}-{"现金" if a < 700 else "基本户"}', cat, a + R.randint(0, 99), None, True, zy)
        if day.day == 10:
            k = [x for x in F[GZ] if x['月份'] == (day.replace(day=1) - dt.timedelta(1)).year * 100 + (day.replace(day=1) - dt.timedelta(1)).month]
            for c in range(4):
                a = sum(x['基本'] + (x['加班'] or 0) + (x['补贴'] or 0) - (x['扣款'] or 0) - (x['个社'] or 0) - (x['个税'] or 0) for x in k if x['公司'] == CO5[c]); b = sum((x['个社'] or 0) + (x['公社'] or 0) for x in k if x['公司'] == CO5[c])
                cash(day, f'{CO5[c]}-基本户', '发放工资', a or [15000, 13000, 7000, 11000][c]); cash(day, f'{CO5[c]}-基本户', '缴社保公积金', b or 3000)
        if day.day == 12:
            cash(day, '社区食堂-基本户', '政府补贴', 26000, None, False, '街道补贴'); cash(day, '回收站-基本户', '内部转账', 20000 + n, None, True, '借给广东厂', '广东厂-基本户'); cash(day, '广东厂-基本户', '内部转账', 20000 + n, None, False, '回收站借来', '回收站-基本户')
        if day.day == 18:
            cash(day, '回收站-现金', '内部转账', 0, None); cash(day, '回收站-基本户', '内部转账', 5000, None, True, '提现', '回收站-现金'); cash(day, '回收站-现金', '内部转账', 5000, None, False, '提现', '回收站-基本户'); cash(day, '综合利用-基本户', '借款利息', 1300); cash(day, '广东厂-基本户', '出口退税收到', 2600, None, False); cash(day, '回收站-基本户', '缴增值税、个税', 1900)
    s1 = start + dt.timedelta(20)
    F[GD] = [dict(公司='回收站', 名称='打包机', 日期=D(2024, 3, 5), 原值=120000, 残值=.05, 月数=120, 已提=30400, 用途='生产'), dict(公司='综合利用', 名称='研磨机', 日期=D(2025, 6, 1), 原值=260000, 残值=.05, 月数=60, 已提=70000, 用途='生产'), dict(公司='社区食堂', 名称='冰柜', 日期=D(2025, 1, 1), 原值=9600, 残值=0, 月数=24, 已提=8400, 用途='生产'),
             dict(公司='广东厂', 名称='叉车', 日期=s1, 原值=70796.46, 进项=9203.54, 供应商='设备供应商', 残值=.05, 月数=60, 用途='生产'), dict(公司='回收站', 名称='旧地磅', 日期=D(2023, 1, 1), 原值=20000, 残值=.05, 月数=60, 已提=15000, 用途='管理', 处置=D(2027, 1, 15))]
    cash(s1 + dt.timedelta(3), '广东厂-基本户', '买设备付款', 40000, '设备供应商'); cash(D(2027, 1, 15), '回收站-基本户', '卖设备收款', 3000, None, False)
    F[FL].append(dict(日期=s1, 公司='社区食堂', 摘要='补贴批下来还没到', 借方='其他应收款', 贷方='其他收益（政府补贴）', 金额=5000))
    F[XS].append(dict(日期=s1, 公司='综合利用', 客户='广东厂', 单号='FW01', 货品='加工服务', 数量=1, 单价=3390, 发票='专票'))        # 公司之间的服务
    cash(s1, '备用公司-基本户', '股东投入', 100000, '老板（个人）', False); cash(s1 + dt.timedelta(9), '备用公司-基本户', '房租', 6000)
    if hard:
        x = F[XS]; b = F[CG]
        x.append(dict(日期=D(2027, 1, 9), 公司='回收站', 客户='钢铁厂', 单号='退1', 货品='拆解铁', 数量=-.5, 单价=3400, 发票='专票'))                       # 退货
        b.append(dict(日期=D(2027, 1, 8), 公司='回收站', 供应商='东城家电回收点', 货品='废旧家电', 数量=-1, 实额=-1880.8, 发票='无票'))                          # 退货给供应商
        x.append(dict(日期=D(2026, 11, 3), 公司='综合利用', 客户='鞋材厂', 货品='热熔胶', 数量=9, 单价=16000, 发票='无票'))                                   # 先卖后买
        x.append(dict(日期=D(2026, 11, 2), 公司='广东厂', 客户='综合利用', 货品='拆解塑料', 数量=2, 单价=5000, 发票='普票'))                                  # 内部卖，卖方没库存
        b.append(dict(日期=D(2027, 1, 20), 公司='广东厂', 供应商='佛山废品站', 货品='拆解塑料', 数量=1.5, 单价=3800, 发票='专票', 税率=.03))
        b.append(dict(日期=D(2027, 2, 1), 公司='广东厂', 供应商='佛山废品站', 货品='拆解塑料', 数量=3, 单价=3900, 发票='专票'))
        b.append(dict(日期=D(2026, 12, 9), 公司='回收站', 供应商='运输队', 货品='运输服务', 数量=1, 实额=1090, 发票='专票', 税率=.09))                              # 不管库存的采购
        b.append(dict(日期=D(2026, 10, 9), 公司='回收站', 供应商='运输队', 货品='废旧家电', 数量=1, 实额=1000, 发票='无票'))                                     # 早于启用日
        b.append(dict(日期=D(2027, 3, 9), 公司='回收站', 供应商='废品散户张三', 货品='废旧家电', 数量=1, 实额=1000, 发票='无票'))                                  # 选的月份以后
        b.append(dict(日期=D(2027, 1, 9), 公司='回收站', 供应商='没登记的人', 货品='没登记的货', 数量=1, 实额=777, 发票='普票'))
        b.append(dict(日期=D(2027, 1, 9), 公司='写错的公司', 供应商='运输队', 货品='废旧家电', 数量=1, 实额=888, 发票='普票'))
        x.append(dict(日期=D(2027, 1, 28), 公司='广东厂', 客户='回收站', 货品='拆解铁', 数量=.4, 单价=3300, 内外='内销', 发票='无票'))                               # 反方向、无票
        x.append(dict(日期=D(2027, 1, 29), 公司='回收站', 客户='广东厂', 货品='拆解铜', 数量=-.05, 单价=50000, 发票='专票'))                                     # 内部退货
        x.append(dict(日期=D(2027, 1, 5), 公司='社区食堂', 客户='综合利用', 货品='餐费收入', 数量=30, 单价=18, 发票='专票'))
        F[JG] += [dict(日期=D(2027, 1, 11), 公司='回收站', 单号='盘盈1', 类型='盘点', 产货='拆解铝', 产数=.2), dict(日期=D(2027, 1, 11), 公司='回收站', 单号='盘亏1', 类型='盘点', 领货='拆解铁', 领数=.3), dict(日期=D(2027, 1, 12), 公司='回收站', 单号='混合1', 类型='拆解', 领货='混合废料', 领数=500, 产货='拆解铁', 产数=1.25, 系数=2, 加工费=88.88),
                  dict(日期=D(2027, 1, 12), 公司='回收站', 单号='混合1', 类型='拆解', 领货='废旧机械', 领数=1, 产货='拆解铜', 产数=.013), dict(日期=D(2027, 1, 12), 公司='回收站', 单号='只有费用', 类型='加工', 加工费=50)]
        z = F[ZJ]
        z += [dict(日期=D(2027, 1, 6), 账户='综合利用-基本户', 类别='借款利息', 单位='回收站', 支出=600), dict(日期=D(2027, 1, 6), 账户='回收站-基本户', 类别='利息收入', 单位='综合利用', 收入=600),                 # 内部利息
              dict(日期=D(2027, 1, 7), 账户='回收站-微信', 类别='没有的类别', 摘要='?', 支出=33.3), dict(日期=D(2027, 1, 7), 账户='没有的账户', 类别='办公费', 支出=44), dict(日期=D(2027, 1, 8), 账户='回收站-微信', 类别='内部转账', 对方='综合利用-微信', 支出=1234.5),   # 只录一头
              dict(日期=D(2027, 1, 8), 账户='广东厂-现金', 类别='销售收款', 单位='铜业公司', 收入=900000), dict(日期=D(2027, 1, 8), 账户='广东厂-现金', 类别='付供应商货款', 支出=55.5), dict(日期=D(2027, 1, 31), 账户='回收站-农商行', 类别='分红', 支出=2000), dict(日期=D(2027, 1, 31), 账户='综合利用-微信', 类别='内部转账', 对方='综合利用-现金', 支出=77),
              dict(日期=D(2027, 1, 31), 账户='社区食堂-微信', 类别='餐费收款', 单位='社区居民（散客）', 支出=20)]
        F[FL] += [dict(日期=D(2027, 1, 31), 公司='回收站', 摘要='抵账', 借方='应付账款', 贷方='应收账款', 金额=500, 单位='机械厂处理部'), dict(日期=D(2027, 1, 31), 公司='广东厂', 摘要='坏账', 借方='营业外支出', 贷方='应收账款', 金额=300, 单位='铜业公司'), dict(日期=D(2027, 1, 31), 公司='回收站', 摘要='计提所得税', 借方='所得税费用', 贷方='应交税费', 金额=1500),
                  dict(日期=D(2027, 1, 31), 公司='回收站', 摘要='没选科目', 借方='所得税费用', 金额=99), dict(日期=D(2027, 1, 30), 公司='广东厂', 摘要='管理费', 借方='管理费用', 贷方='其他应付款', 金额=800, 单位='回收站'), dict(日期=D(2027, 1, 30), 公司='回收站', 摘要='管理费', 借方='其他应收款', 贷方='其他业务收入', 金额=800, 单位='广东厂')]
        F[GD] += [dict(公司='综合利用', 名称='快提完的', 日期=D(2022, 1, 1), 原值=6000, 残值=.05, 月数=60, 已提=5600, 用途='销售'), dict(公司='综合利用', 名称='买了又卖', 日期=D(2026, 11, 9), 原值=8000, 进项=240, 供应商='设备供应商', 残值=0, 月数=36, 用途=None, 处置=D(2027, 2, 3))]
        v = dict(F[JX][3]); v['发票状态'] = '已作废'; v['数电发票号码'] = '9' * 20; F[JX] += [dict(F[JX][2]), v, dict(F[JX][5], 销方名称='不认识的公司', 数电发票号码='8' * 20), dict(F[JX][5], 购买方名称='别人的公司', 数电发票号码='7' * 20), dict(F[JX][6], 价税合计='-1,130.00', 税额='-130.00', 金额=-1000, 数电发票号码='6' * 20)]
        F[XX] += [dict(序号='序号', 开票日期='开票日期', 价税合计='价税合计', 销方名称='销方名称', 购买方名称='购买方名称', 数电发票号码='数电发票号码'), dict(F[XX][2], 价税合计=99999, 数电发票号码='5' * 20)]
    if hard != 'raw':
        for k in (ZJ, CG, XS):
            F[k].sort(key=lambda x: x['日期'])
        if hard:
            R.shuffle(F[XS]); R.shuffle(F[CG]); R.shuffle(F[ZJ])
    d['表'] = F
    return d


def write(wb, dat, only=None):
    S = lambda s: wb[s] if s in wb.sheetnames else None
    if S(JC) is not None:
        j = wb[JC]
        for i, (a, b, c, t) in enumerate(dat['公司']):
            j[f'B{T0 + i}'].value, j[f'C{T0 + i}'].value, j[f'E{T0 + i}'].value, j[f'F{T0 + i}'].value = a, b, c, t
        for k in ('启用', '无票', '专率'):
            j[f'C{P_[k]}'].value = dt.datetime.combine(dat[k], dt.time()) if k == '启用' else dat[k]
        for i, (c, n, v) in enumerate(dat['账户']):
            r = T0 + i; j[f'{B["账公司"]}{r}'].value, j[f'{B["账户"]}{r}'].value, j[f'{B["账期初"]}{r}'].value = c, n, v; j[f'{B["账型"]}{r}'].value = '现金' if '现金' in n else ('微信' if '微信' in n else '银行')
        for i, n in enumerate(dat['单位']):
            j[f'{B["单位"]}{T0 + NC + i}'].value, j[f'{B["票名"]}{T0 + NC + i}'].value = n, dat['票名'].get(n)
        q = wb[QC]
        for k, vs in dat['科目期初'].items():
            for i, v in enumerate(vs):
                q[f'{CL(2 + i)}{QR[k]}'].value = v or None
        for i, (c, w, *m) in enumerate(dat['往来期初']):
            r = T0 + i; q[f'I{r}'].value, q[f'J{r}'].value = CO5[c], w
            for a, v in zip('KLMN', m):
                q[f'{a}{r}'].value = v
        for i, (c, g, n, v) in enumerate(dat['存货期初']):
            r = T0 + i; q[f'Q{r}'].value, q[f'R{r}'].value, q[f'S{r}'].value, q[f'T{r}'].value = CO5[c], g, n, v
    for sh in LEDGERS:
        ws = wb[sh]
        for i, x in enumerate(dat['表'][sh]):
            r = T0 + i
            for k, v in x.items():
                if v is None:
                    continue
                a = f'{CL(PASTE + BASIC.index(k))}{r}' if sh in (JX, XX) else f'{C[sh][k]}{r}'
                ws[a].value = dt.datetime.combine(v, dt.time()) if isinstance(v, dt.date) else v


LAID_DEMO = {k: max(LAID[k], len(v) + 60) for k, v in make(nice=True)['表'].items()}          # 示范资料有四个月，比平常预留的多


def fill(wb):
    write(wb, make(nice=True))


def pick(wb):
    ws = wb['对账单']; ws['E3'].value = '铜业公司'
