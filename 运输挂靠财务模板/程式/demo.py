"""运输公司的假资料：make(哪一种, 随机数) → dat。nice 示范（半年、每月约 250 趟）、hard 故意有错的、few 只有几笔、none 全空、big 接近上限。
公司、人名、车牌、线路全部是编的。hard、big 的随机数是单数时用「全额」口径。"""
import math
from dk import *

ME = '示例运输有限公司（假资料）'
OWNERS = ['张师傅（示例）', '李师傅（示例）', '王师傅（示例）', '赵师傅（示例）', '周师傅（示例）', '吴师傅（示例）', '郑师傅（示例）', '陈师傅（示例）']
CUST = [('东城钢材（示例）', '客户', '东城钢材贸易有限公司（示例）', '月结 45 天'), ('南港物流（示例）', '客户', '南港物流有限公司（示例）', '月结 30 天'), ('西山水泥（示例）', '客户', None, '月结 60 天'), ('北仓商贸（示例）', '客户', None, None), ('云海食品（示例）', '客户', None, None), ('鼎新建材（示例）', '客户', None, None)]
SUPP = [('顺达加油站（示例）', '供应商', None, '月结'), ('老刘修理厂（示例）', '供应商', None, None), ('平安路轮胎店（示例）', '供应商', None, None), ('安心保险公司（示例）', '供应商', None, None), ('城东车辆销售（示例）', '供应商', None, None), ('城中物业（示例）', '供应商', None, None)]
ACCS = [('基本户', '银行', 486000), ('微信', '微信', 6200), ('现金', '现金', 3500), ('油卡（主卡）', '油卡', 18600), ('ETC 卡', 'ETC卡', 9200), ('充电卡', '充电卡', 3000), ('司机代收', '其他', 0)]
LINES = [('示例港－城北仓', '吨', 92, 460, 260), ('示例港－东郊工业园', '吨', 76, 360, 210), ('南山矿－城西水泥厂', '吨', 51, 230, 140), ('城北仓－邻省物流园', '趟', 5100, 780, 430), ('城西水泥厂－东郊工地', '吨', 39, 160, None), ('示例港－邻省钢厂', '吨', 128, 660, 380), ('城北仓－市区配送', '公里', 5.6, 130, 90), ('南山矿－示例港', '吨', 62, 300, 170)]
GOODS = {0: '集装箱货', 1: '钢卷', 2: '石灰石', 3: '日用百货', 4: '水泥', 5: '钢材', 6: '食品', 7: '矿石'}
DRV = [('小林', '示A00001'), ('小何', '示A00002'), ('小高', '示A00003'), ('小罗', '示A00005'), ('小梁', '示A00006'), ('小宋', '示A00007'), ('小唐', '示AD00001'), ('小韩', '示AD00002')]
KS_CAR = ('对象', '性质', '动力', '车型', '挂车', '车司机', '车主', '管费', '服率', '税率', '挂起', '停用', '险到', '检到', '营到', '靠到', '象备')


def cars():
    d = D; own = [('示A00001', '柴油', '牵引车', '示A0001挂', 45), ('示A00002', '柴油', '牵引车', '示A0002挂', 200), ('示A00003', '柴油', '牵引车', '示A0003挂', 260), ('示A00005', '柴油', '高栏车', None, 12), ('示A00006', '柴油', '自卸车', None, 150), ('示A00007', '天然气', '牵引车', '示A0007挂', 310), ('示AD00001', '纯电', '牵引车', '示A0011挂', 280), ('示AD00002', '纯电', '轻卡、面包', None, 260)]; L = []; t = d(2027, 6, 22)
    for i, (n, p, ty, g, k) in enumerate(own):
        L.append(dict(zip(KS_CAR, (n, '自有', p, ty, g, DRV[i][0], None, None, None, None, None, None, t + dt.timedelta(k), t + dt.timedelta([-9, 90, 25, 140, 200, 260, 300, 320][i]), t + dt.timedelta([400, 380, 420, 150, 500, 610, 700, 640][i]), None, None))))
    gk = [('示B10001', '柴油', '牵引车', '示B1001挂', 0, 600, .02, .06), ('示B10002', '柴油', '牵引车', '示B1002挂', 0, 600, .02, .06), ('示B10003', '柴油', '自卸车', None, 0, 500, .02, .06), ('示B10005', '柴油', '牵引车', '示B1005挂', 1, 600, .02, .06), ('示B10006', '柴油', '高栏车', None, 2, 500, .03, .06), ('示B10007', '天然气', '牵引车', '示B1007挂', 3, 600, .02, .05), ('示B10008', '柴油', '牵引车', '示B1008挂', 4, 600, .02, .06), ('示B10009', '柴油', '罐车', None, 5, 800, .015, .06), ('示BD10001', '纯电', '牵引车', '示B1011挂', 6, 500, .02, .06), ('示B10010', '柴油', '高栏车', None, 7, 500, .03, .06), ('示B2001挂', '无（挂车）', '半挂车', None, 4, 200, None, None)]
    for i, (n, p, ty, g, o, fee, s, x) in enumerate(gk):
        L.append(dict(zip(KS_CAR, (n, '挂靠', p, ty, g, None, OWNERS[o], fee, s, x, d(2027, 3, 1) if i == 8 else d(2025, 5, 1) + dt.timedelta(40 * i), d(2027, 4, 30) if i == 9 else None, t + dt.timedelta([18, 75, 130, -4, 210, 160, 240, 95, 250, 60, 170][i]), t + dt.timedelta([110, 28, 190, 170, 80, 220, 140, 260, 330, 50, 23][i]), t + dt.timedelta(300 + 17 * i), d(2027, 7, 10) if i == 4 else d(2029, 12, 31), '四月底退出' if i == 9 else None))))
    return [{k: v for k, v in x.items() if v is not None} for x in L]


def base(d):
    d['基础'] = {'账户': ACCS, '单位': [(o, '车主') for o in OWNERS] + CUST + SUPP, '对象': cars(), '员工': [dict(员工=n, 岗位='司机', 员用途='司机', 员对象=c, 底薪=3200 if i < 6 else 3000, 员个社=420, 员公社=980, 提率=.08) for i, (n, c) in enumerate(DRV)] + [dict(员工='小吕', 岗位='调度', 员用途='调度、业务', 底薪=5500, 员个社=420, 员公社=980), dict(员工='小袁', 岗位='会计', 员用途='管理', 底薪=6000, 员个社=420, 员公社=980)], '线路': LINES,
        '变动': [('运价', '示例港－城北仓', D(2027, 4, 1), 95), ('管理费', '示B10003', D(2027, 5, 1), 600), ('服务费率', '示B10009', D(2027, 4, 1), .02), ('底薪', '小林', D(2027, 5, 1), 3500), ('每趟提成', '南山矿－城西水泥厂', D(2027, 3, 1), 150)]}
    d['科目期初'] = {'其他应收款': 20000, '应付职工薪酬': 85800, '应交税费': 6300, '短期借款': 0, '长期借款': 620000, '实收资本': 1000000, '车主押金': 50000, '应付司机提成': 0}
    d['往来期初'] = [(CUST[0][0], {'应收': 186400, '没开票': 42000}), (CUST[1][0], {'应收': 97300}), (CUST[2][0], {'应收': 68200}), (CUST[5][0], {'应收': -5000}), (SUPP[0][0], {'应付': 32500, '没收票': 32500}), (SUPP[1][0], {'应付': 8600}), (OWNERS[0], {'车主': 41200}), (OWNERS[1], {'车主': 18650.5}), (OWNERS[2], {'车主': -2300}), (OWNERS[4], {'车主': 9400}), (OWNERS[7], {'车主': 6100})]


def nice(R, d, last):
    """示范：照日子跑车，月底加油结账、发工资、付车主"""
    start = d['启用']; T = d['表']; base(d); C_ = {x['对象']: x for x in d['基础']['对象']}; Y, F, Z, G = [], [], [], []; clean = lambda x: {k: v for k, v in x.items() if v is not None}; W = {'牵引车': [0, 0, 1, 5, 5, 3, 7], '高栏车': [3, 1, 1, 4, 1], '自卸车': [2, 2, 4, 4, 7], '罐车': [4, 1], '轻卡、面包': [6]}; ton = {'牵引车': 32, '高栏车': 17, '自卸车': 30, '罐车': 31, '轻卡、面包': 1.8}; who = {0: 1, 1: 0, 2: 2, 3: 3, 4: 5, 5: 0, 6: 4, 7: 1}; L_ = [x[0] for x in LINES]; no = 0; spare = Co_.defaultdict(float)
    price = lambda k, day: 95 if k == 0 and day >= D(2027, 4, 1) else LINES[k][2]; gross = Co_.Counter(); cash = []; bill = Co_.Counter()
    for n, c in C_.items():
        if c['车型'] == '半挂车':                                        # 只挂靠一个挂车：每月收管理费，不跑运单
            continue
        own = c['性质'] == '自有'; day = max(start, c.get('挂起', start)) + dt.timedelta(R.randint(0, 2)); stop = c.get('停用') or last; km = 0; busy = .88 if own else .55
        while day <= min(last, stop):
            if R.random() > busy or (own and day.day == 28 and R.random() < .5):
                day += DAY1; continue
            k = R.choice(W[c['车型']]); nm, how, p, gl, _ = LINES[k]; a = round(ton[c['车型']] * R.uniform(.96, 1.02), 2); lose = round(R.choice([0, .02, .04, .05, .06, .08, .2 if R.random() < .3 else .03]), 2); b = round(a - lose, 2); x = dict(日期=day, 对象=n, 线路=nm, 货物=GOODS[k], 装吨=a, 卸吨=b)
            if lose > .005 * a:
                x['磅扣'] = float(round(lose * 400)) if own and lose > .15 else 0        # 不扣也填 0，核对才不会一直提醒
            q = CUST[who[k]][0]; x['单位'] = q
            if R.random() < .05:
                x['另加'] = R.choice([100, 150, 200, 300])
            if R.random() < .03:
                x['单价'] = p + (3 if how == '吨' else 200 if how == '趟' else .5)
            if k == 6 and R.random() < .35:
                x['账户'] = R.choice(['微信', '微信', '司机代收']); R.random() < .4 and x.pop('单位')
            if own and R.random() < .03:
                x['改提'] = R.choice([300, 350, 500])
            if own and R.random() < .02:
                x['司机'] = '小林' if c.get('车司机') != '小林' else '小何'
            if how != '趟' and R.random() < .02:
                x['公里'] = gl + 20
            v = {'吨': b, '趟': 1, '公里': x.get('公里', gl)}[how] * x.get('单价', price(k, day)) + x.get('另加', 0) - x.get('磅扣', 0); ym = day.year * 100 + day.month; '账户' in x or bill.update({(q, ym): v}); own or gross.update({(n, ym): v}); Y.append(x); '账户' in x and cash.append((m2(v), x))
            g = x.get('公里', gl); km += g
            if own:                                                 # 加油、充电、过路费
                P = c['动力']; use = {'柴油': 36 if ton[c['车型']] > 25 else 24, '天然气': 33, '纯电': 155 if ton[c['车型']] > 25 else 38}[P] / 100; full = {'柴油': 900, '天然气': 900, '纯电': 520 if ton[c['车型']] > 25 else 260}[P]
                if km >= full:
                    q_ = round(km * use * R.uniform(.96, 1.05), 1); pr = {'柴油': 7.05, '天然气': 5.1, '纯电': .93}[P] * R.uniform(.98, 1.03); card = {'柴油': '油卡（主卡）', '天然气': None, '纯电': '充电卡'}[P]; card = None if P == '柴油' and R.random() < .25 else card
                    F.append(clean(dict(日期=day, 类别={'柴油': '加油费', '天然气': '加气费', '纯电': '充电费'}[P], 摘要={'柴油': '加柴油', '天然气': '加气', '纯电': '充电'}[P], 金额=m2(q_ * pr), 量=q_, 对象=n, 账户=card, 单位=None if card else SUPP[0][0]))); km = 0
                spare[n] += g * (1.38 if ton[c['车型']] > 25 else .85) * (.9 if P == '纯电' else 1) * (0 if k == 6 else 1)
                if spare[n] > 1100:
                    F.append(dict(日期=day, 类别='过路费', 摘要='ETC 扣款', 金额=m2(spare[n]), 对象=n, 账户='ETC 卡')); spare[n] = 0
            day += dt.timedelta(max(1, math.ceil(gl / 520)))
    Y.sort(key=lambda x: x['日期'])
    for i, x in enumerate(Y, 1):
        x['单号'] = f'YD27{i:05d}'
    T[YD] = Y; M = [(2027, m) for m in range(1, 7)]; e_ = lambda y, m: min(last, eom(y, m)); on = lambda q: q <= last
    for i, (y, m) in enumerate(M):
        dd = lambda k: D(y, m, k); f = lambda day, lb, zy, am, **k: on(day) and F.append(clean(dict(日期=day, 类别=lb, 摘要=zy, 金额=am, **k)))
        f(dd(5), '办公室房租、水电', '办公室、停车场租金', 6500, 单位=SUPP[5][0]); f(dd(8), '办公费', '纸、墨盒', m2(R.uniform(180, 420)), 账户='微信'); f(dd(18), '业务费、调度费', '货运平台信息费', 600, 账户='微信'); f(dd(20), '尿素', '车用尿素', m2(R.uniform(600, 900)), 账户='油卡（主卡）'); f(dd(12), '停车、装卸等', '服务区停车', m2(R.uniform(120, 260)), 对象=DRV[i][1], 账户='现金')
        for n, c in C_.items():
            if c['性质'] == '自有' and R.random() < .62:
                f(dd(R.randint(2, 27)), '维修保养', R.choice(['保养换机油', '修刹车', '换灯、线路', '修空调', '四轮保养']), m2(R.uniform(500, 3200) * (.6 if c['动力'] == '纯电' else 1)), 对象=n, 单位=SUPP[1][0], **({'账户': '基本户'} if R.random() < .3 else {}))
        n = DRV[(i * 3) % 5][1]; f(dd(16), '轮胎', '换 4 条轮胎', 5200, 对象=n, 单位=SUPP[2][0]); i % 2 and f(dd(19), '违章罚款', '超速罚款', 200, 对象=DRV[i][1], 账户='微信'); f(dd(14), '加油费', '挂靠车刷公司油卡', m2(R.uniform(1500, 2600)), 对象='示B10005', 账户='油卡（主卡）', 量=None); i in (2, 4) and f(dd(22), '过路费', '挂靠车用公司 ETC', m2(R.uniform(400, 900)), 对象='示B10008', 账户='ETC 卡')
        s = lambda day, n, xm, je, **k: on(day) and G.append(clean(dict(日期=day, 对象=n, 项目=xm, 金额=je, **k)))
        [s(dd(9), n, 'GPS 服务费', 50, 摘要=f'{m} 月') for n, c in C_.items() if c['性质'] == '挂靠' and c['车型'] != '半挂车' and c.get('停用', last) >= dd(9) and c.get('挂起', start) <= dd(9)]
        s(dd(13), ['示B10002', '示B10006', '示B10001', '示B10008', '示BD10001', '示B10005'][i], '代缴违章罚款', R.choice([200, 300, 500]), 摘要='代缴罚款', 账户='微信'); s(dd(17), ['示B10003', '示B10007', '示BD10001', '示B10002', '示B10009', '示B10006'][i], '代缴保险费', [18600, 21500, 26800, 22400, 24600, 16900][i], 摘要='交强险、商业险、承运人险', 单位=SUPP[3][0]); i % 2 or s(dd(21), ['示B10001', '示B10001', '示B10008', '示B10001', '示B10003'][i], '代缴年检费', 680, 摘要='年检、尾气检测', 账户='基本户')
    s(D(2027, 6, 15), '示B10009', '减免管理费（填负数）', -300, 摘要='五月停驶半个月')
    # ---- 资金：照每个月算出来的数收付
    z = lambda day, a, lb, zy, 收=None, 支=None, **k: on(day) and Z.append(clean(dict(日期=day, 账户=a, 类别=lb, 摘要=zy, 收入=收, 支出=支, **k)))
    for i, (y, m) in enumerate(M):
        dd = lambda k: D(y, m, k); p1 = 202700 + m - 1; p2 = 202700 + m - 2
        for j, (q, *_) in enumerate(CUST):
            v = bill[q, p1 if j in (1, 3, 4) else p2]; old = {0: 186400, 1: 97300, 2: 68200}.get(j, 0) if i == 0 else 0
            if i == 0 and j in (0, 2):
                old = old // 2
            if i == 1 and j in (0, 2):
                old = {0: 186400, 2: 68200}[j] - {0: 186400, 2: 68200}[j] // 2
            v = m2(v * (.985 if j == 2 else 1) + old); v > 0 and z(dd(10 + 2 * j), '基本户', '收客户运费', f'{m - (1 if j in (1, 3, 4) else 2) or 12} 月运费' if i else '去年的运费', 收=v if j != 0 else m2(round(v, -3)), 单位=q)
        for a, zy in (('油卡（主卡）', '油卡充值'), ('ETC 卡', 'ETC 充值'), ('充电卡', '充电卡充值')):      # 照当月刷掉的充
            use = sum(x['金额'] for x in F if x.get('账户') == a and x['日期'].month == m); [z(dd(k), '基本户', '油卡、ETC、充电卡充值', zy, 支=float(math.ceil(use * f / 1000) * 1000), 对方=a) for k, f in ((3, .56), (15, .46))]
        got = lambda a: sum(1.0 * v for v, x in cash if x['账户'] == a and x['日期'] < dd(26) and x['日期'].month == m or x['账户'] == a and x['日期'].month == m - 1 and x['日期'].day > 25); z(dd(26), '司机代收', '内部转账', '司机把代收的运费转给公司', 支=m2(got('司机代收')), 对方='基本户') if got('司机代收') else None; z(dd(12), '微信', '内部转账', '微信提现', 支=float(got('微信') // 1000 * 1000), 对方='基本户') if m > 1 else None
        z(dd(25), '基本户', '银行手续费', '转账手续费、回单费', 支=m2(R.uniform(60, 160))); z(dd(21), '基本户', '归还长期借款', '车贷本金', 支=15500); z(dd(21), '基本户', '借款利息', '车贷利息', 支=m2((620000 - 15500 * i) * .0042)); z(dd(20), '基本户', '缴增值税、附加税', '上个月增值税、附加税', 支=[8200, 9650.3, 11420.8, 10380.55, 12210.4, 11875.2][i]); z(dd(15), '基本户', '缴个税、以前欠的税', '代扣的个税', 支=6300 if i == 0 else 85 * 1)
        z(dd(9), '基本户', '付供应商欠款', '加油站上个月结账', 支=32500 if i == 0 else m2(sum(x['金额'] for x in F if x.get('单位') == SUPP[0][0] and x['日期'].month == m - 1)), 单位=SUPP[0][0]); z(dd(9), '基本户', '付供应商欠款', '修理费', 支=8600 if i == 0 else m2(sum(x['金额'] for x in F if x.get('单位') == SUPP[1][0] and '账户' not in x and x['日期'].month == m - 1)), 单位=SUPP[1][0]); z(dd(28), '基本户', '付供应商欠款', '代缴的保险费', 支=[18600, 21500, 26800, 22400, 24600, 16900][i], 单位=SUPP[3][0]); i and z(dd(9), '基本户', '付供应商欠款', '轮胎款', 支=5200, 单位=SUPP[2][0]); z(dd(9), '基本户', '付供应商欠款', '租金', 支=6500, 单位=SUPP[5][0])
    z(D(2027, 2, 24), '基本户', '年检、证件费', '示A00001 年检', 支=720, 对象='示A00001'); z(D(2027, 2, 26), '基本户', '维修保养', '替挂靠车付的修理费', 支=1850, 对象='示B10007'); z(D(2027, 3, 1), '基本户', '收车主押金', '新挂靠车押金', 收=10000, 对象='示BD10001'); z(D(2027, 3, 18), '微信', '保险理赔', '追尾理赔', 收=3600, 对象='示A00003'); z(D(2027, 3, 19), '基本户', '货损赔偿', '纸箱破损赔客户', 支=1200, 对象='示A00005'); z(D(2027, 4, 8), '基本户', '装卸、仓储收入', '临时仓储费', 收=4800); z(D(2027, 4, 26), '微信', '外请车运费', '临时外请车一趟', 支=1500); z(D(2027, 5, 6), '基本户', '退车主押金', '示B10010 退出退押金', 支=5000, 对象='示B10010'); z(D(2027, 5, 12), '现金', '挂靠车主交钱', '王师傅交来的保险钱', 收=8000, 单位=OWNERS[2]); z(D(2027, 5, 27), '基本户', '司机借支、备用金', '小高借支', 支=2000); z(D(2027, 4, 1), '基本户', '借入长期借款', '新车贷款', 收=300000); z(D(2027, 4, 2), '基本户', '付供应商欠款', '新车款', 支=360000, 单位=SUPP[4][0]); z(D(2027, 6, 10), '基本户', '缴所得税', '汇算清缴', 支=3200)
    T[FY] = sorted(F, key=lambda x: x['日期']); T[GS] = sorted(G, key=lambda x: x['日期'])
    # ---- 固定资产、工资
    T[GD] = [clean(dict(zip(('名称', '类别', '数量', '对象', '日期', '原值', '供应商', '残值', '月数', '已提', '用途'), x))) for x in [('牵引车 示A00001', '车辆、设备', 1, '示A00001', D(2024, 3, 10), 412000, None, .05, 72, 179376, '车辆折旧'), ('牵引车 示A00002', '车辆、设备', 1, '示A00002', D(2024, 9, 5), 405000, None, .05, 72, 144281, '车辆折旧'), ('牵引车 示A00003', '车辆、设备', 1, '示A00003', D(2025, 4, 18), 418000, None, .05, 72, 110306, '车辆折旧'), ('高栏车 示A00005', '车辆、设备', 1, '示A00005', D(2025, 6, 2), 176000, None, .05, 72, 41800, '车辆折旧'), ('自卸车 示A00006', '车辆、设备', 1, '示A00006', D(2023, 8, 8), 298000, None, .05, 72, 157278, '车辆折旧'), ('LNG 牵引车 示A00007', '车辆、设备', 1, '示A00007', D(2026, 2, 6), 446000, None, .05, 72, 58847, '车辆折旧'),
        ('轻卡 示AD00002', '车辆、设备', 1, '示AD00002', D(2026, 7, 12), 128000, None, .05, 60, 10133, '车辆折旧'), ('电脑、办公桌', '车辆、设备', 1, None, D(2025, 12, 1), 14500, None, None, 36, 4833, '管理'), ('电牵引车 示AD00001', '车辆、设备', 1, '示AD00001', D(2027, 1, 6), 560000, SUPP[4][0], .05, 72, None, '车辆折旧')]
        + [(f'{n} 一年保险', '保险、装修等（按月摊）', 1, n, D(2027, 1, 8), v, SUPP[3][0], None, 12, None, '车辆保险') for n, v in zip([x[1] for x in DRV], (23800, 23500, 24100, 15600, 19800, 24600, 29800, 9800))]]
    z(D(2027, 1, 7), '基本户', '借入长期借款', '示AD00001 车贷', 收=420000); z(D(2027, 1, 8), '基本户', '付供应商欠款', '示AD00001 车款', 支=200000, 单位=SUPP[4][0]); z(D(2027, 1, 29), '基本户', '付供应商欠款', '自有车一年保险', 支=171000, 单位=SUPP[3][0])
    for y, m in M[:5]:
        for i, p in enumerate(d['基础']['员工']):
            T[GZ].append(clean(dict(月份=y * 100 + m, 姓名=p['员工'], 补贴=200 if i < 8 else None, 扣款=50 if (i + m) % 13 == 5 else None, 个税=85 if i == 9 else None)))
    T[FL] = [dict(日期=D(2027, 3, 31), 摘要='小高借支从工资扣', 借方='应付职工薪酬', 贷方='其他应收款', 金额=1000), dict(日期=D(2027, 6, 5), 摘要='客户抹零', 借方='销售费用', 贷方='应收账款', 金额=86.5, 单位=CUST[2][0]), dict(日期=D(2027, 5, 20), 摘要='张师傅介绍客户，抵一次管理费', 借方='销售费用', 贷方='车主往来', 金额=600, 单位=OWNERS[0], 对象='示B10001')]
    # ---- 发工资、付车主：先用模型算出该付多少
    T[ZJ] = sorted(Z, key=lambda x: x['日期']); import model; mo = model.Model(d); car = Co_.Counter()
    for q in mo.W:
        car['薪', q['ym']] += q['实发']; car['社', q['ym']] += q['个'] + q['公']
    pay = []; z2 = lambda day, lb, zy, v, **k: on(day) and v > 0 and pay.append(clean(dict(日期=day, 账户='基本户', 类别=lb, 摘要=zy, 支出=v, **k)))
    for i, (y, m) in enumerate(M):
        v = m2(car['薪', 202700 + m - 1]); z2(D(y, m, 15), '发放工资', f'{m - 1 or 12} 月工资', 71800 if i == 0 else v - 1000 if m == 4 else v); z2(D(y, m, 16), '缴社保公积金', f'{m - 1 or 12} 月社保', 14000)
        for j, o in enumerate(OWNERS):
            owe = m2(sum(x.get('车主', 0) for u, x in d['往来期初'] if u == o) + sum(q[4] for q in mo.L5 if q[3] == o and q[0] < D(y, m, 1)) - sum(x['支出'] for x in pay if x.get('单位') == o)); mine = [n for n, c in C_.items() if c.get('车主') == o]
            if owe > 1000:
                v = owe if j != 1 else float(round(owe * .8, -2)); z2(D(y, m, 11 + j % 3), '付挂靠车主运费', f'{m - 1 or 12} 月运费', v, 单位=o, **({'对象': mine[0]} if len(mine) == 1 and i % 2 else {}))
    T[ZJ] = sorted(T[ZJ] + pay, key=lambda x: x['日期'])
    # ---- 发票
    P1 = [(D(y, m, min(26, 10 + 3 * j)), CUST[j][0], m2(round(bill[CUST[j][0], 202700 + m - 1] * f, 0))) for y, m in M for j, f in ((0, 1), (1, 1), (2, .9), (3, 1), (5, .8)) if D(y, m, min(26, 10 + 3 * j)) <= last and bill[CUST[j][0], 202700 + m - 1] > 0]; P2 = [(D(y, m, 12), SUPP[0][0], m2(sum(x['金额'] for x in F if x.get('单位') == SUPP[0][0] and x['日期'].month == m - 1))) for y, m in M[1:]] + [(D(2027, 1, 8), SUPP[4][0], 560000), (D(2027, 1, 20), SUPP[3][0], 171000), (D(2027, 2, 16), SUPP[1][0], 8600), (D(2027, 5, 18), SUPP[2][0], 15600)]; P2.sort()
    T[XP] = invoices(R, XP, ME, P1, 1001, .09); T[JP] = invoices(R, JP, ME, P2, 5001); d['参数'] = {'口径': '净额'}; return d


import collections as Co_


def messy(R, d, last, n, bad):
    """hard、big：名称没登记、日期乱、负数、没填、重复单号都有"""
    start = d['启用']; T = d['表']; B_ = d['基础']; oops = lambda: R.random() < bad; cs = [x['对象'] for x in B_['对象']]; clean = lambda x: {k: v for k, v in x.items() if v is not None}; ds = lambda: start - dt.timedelta(R.randint(1, 30)) if oops() else start + dt.timedelta(R.randint(0, (last - start).days)); some = lambda L, p=.5, x='没登记的': (x if oops() else R.choice(L)) if R.random() < p else None; us = [x[0] if isinstance(x, tuple) else x['单位'] for x in B_['单位']]; ls = [x[0] for x in B_['线路'] if x[0]]; yg = [x['员工'] for x in B_['员工']]; ac = [x[0] for x in B_['账户']]; Y = []
    for i in range(n[YD]):
        a = round(R.uniform(1, 34), 2); u = some(us[8:14], .9); Y.append(clean(dict(日期=None if oops() and oops() else ds(), 对象=some(cs, .97), 单位=u, 线路=some(ls, .85), 货物=R.choice(['煤', '钢材', None]), 装吨=a if R.random() < .85 else None, 卸吨=round(a - R.choice([0, 0, .05, .3, -.6 if oops() else .1]), 2) if R.random() < .85 else None, 单价=m2(R.uniform(20, 140)) if R.random() < .2 else 0 if oops() else None, 计价=R.choice(['吨', '趟', '公里']) if R.random() < .1 else None, 另加=m2(R.uniform(10, 400)) if R.random() < .1 else None, 磅扣=m2(R.uniform(0, 90)) if R.random() < .15 else -5000 if oops() else None, 公里=R.randint(50, 900) if R.random() < .1 else None, 司机=some(yg, .12), 改提=R.choice([0, 100, 333.33]) if R.random() < .06 else None, 账户=some(ac, 1 if u is None else .12), 单号=f'YD{i if not oops() else max(0, i - 3)}' if R.random() < .7 else None)))
    T[YD] = sorted(Y, key=lambda x: (x.get('日期') or start) + dt.timedelta(R.randint(-4, 4))); H_ = []; fm = ['代缴保险费', '代缴违章罚款', '代开票税费', '减免管理费（填负数）', 'GPS 服务费']; gk = [x['对象'] for x in B_['对象'] if x.get('性质') == '挂靠']
    for i in range(n[GS]):
        x = some(fm, .96); a = some(ac, .5); H_.append(clean(dict(日期=ds(), 对象=R.choice(cs) if oops() else some(gk, .98), 项目=x, 金额=-m2(R.uniform(10, 300)) if x and x[0] == '减' or oops() else m2(R.uniform(20, 9000)), 摘要=R.choice(['一笔', None]), 账户=a, 单位=some(us, .9 if not a else .3))))
    T[GS] = sorted(H_, key=lambda x: x['日期'])
    for x in T[FY]:
        if R.random() < .5:
            x['量'] = round(R.uniform(20, 400), 1)
    return d


def make(kind='nice', seed=0):
    R = random.Random({'nice': 7, 'hard': 21, 'few': 3, 'none': 1, 'big': 8}[kind] + 100 * seed); start = D(2027, 1, 1); d = blank(start, ME); last = {'nice': D(2027, 6, 22), 'hard': D(2028, 4, 18), 'few': D(2027, 1, 9), 'none': start, 'big': D(2029, 11, 28)}[kind]
    if kind == 'none':
        return d
    if kind == 'nice':
        return nice(R, d, last)
    base(d); B_ = d['基础']; d['参数'] = {'口径': '全额' if seed % 2 else '净额', '计吨': '装货吨数' if seed == 2 else '卸货吨数', '提醒天': 45 if seed == 3 else 30}; C1 = B_['对象']; C1[2]['动力'] = None; C1[3]['停用'] = D(2027, 9, 9); C1[10]['车主'] = '没登记的车主'; C1[11].pop('车主', None); C1[12]['挂起'] = D(2027, 5, 20); C1[13]['停用'] = D(2027, 12, 15); C1[14]['管费'] = 0; C1[15].pop('管费'); C1[1]['车司机'] = '没登记的人'; C1 += [dict(对象='示C0000' + str(i), 性质='挂靠' if i % 2 else None, 动力=POWER[i % 4], 车主=OWNERS[i % 8] if i % 2 else None, 管费=333.33 if i % 2 else None, 服率=.0175 if i % 2 else None, 靠到=D(2028, 4, 1)) for i in range(4)]; B_['对象'] = [{k: v for k, v in x.items() if v is not None} for x in C1]
    B_['变动'] = B_['变动'] + [('管理费', '示B10005', D(2027, 6, 1), 650), ('管理费', '示B10005', D(2027, 9, 15), 700), ('管理费', '示B10007', D(2027, 8, 1), 420.5), ('税点', '示B10001', D(2027, 7, 1), .03), ('提成比例', '小罗', D(2027, 7, 1), .1), ('个人社保', '小何', D(2027, 7, 1), 455.5), ('公司社保', '小何', D(2027, 7, 1), 1020), ('底薪', '没登记的人', D(2027, 7, 1), 1), ('运价', '没登记的线', D(2027, 7, 1), 1), ('管理费', '示B10006', D(2026, 7, 1), 510), ('运价', '南山矿－示例港', D(2027, 1, 1), 60)]
    n = {'hard': {YD: 420, GS: 70, FY: 150, ZJ: 200, GZ: 90, GD: 14, FL: 30, XP: 70, JP: 60}, 'few': {YD: 3, GS: 1, FY: 2, ZJ: 3, GZ: 1, GD: 1, FL: 1, XP: 0, JP: 0}, 'big': {k: CAP[k] - 25 for k in LEDGERS}}[kind]; b = 0 if kind == 'few' else .05; hard(R, d, last, n, bad=b); messy(R, d, last, n, b); return d


def fill(wb):
    write(wb, dat)


def pick(wb):
    """报表本的选择"""
    for s, a, v in (('对账单', 'B3', CUST[0][0]), ('单车利润', 'B3', '本年累计'), ('车主对账单', 'B3', OWNERS[0]), ('挂靠车台账', 'B3', '本年累计')):
        if s in wb.sheetnames:
            wb[s][a].value = v


def __getattr__(k):                                                 # 示范资料要用时才算
    if k in ('dat', 'LAID_DEMO'):
        global dat, LAID_DEMO
        dat = make('nice'); LAID_DEMO = laid_of(dat); return globals()[k]
    raise AttributeError(k)
