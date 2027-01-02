"""资料：make() 示范用的一家注塑厂（三个月）；make(months=14, …) 大批量；hard() 故意录错、录乱的。"""
import datetime as dt, random
from lay import *
D = dt.date
CO = '示范注塑制品有限公司'
#      简称、开票名称、联系人、账期、默票、期初应收、期初未开票
KHS = [('永顺电器', '永顺电器有限公司', '陈经理', 30, '开票', 86500, 32000), ('恒盛玩具', '恒盛玩具有限公司', '李小姐', 60, '开票', 124800, 0), ('佳禾日用', '佳禾日用品有限公司', '王经理', 30, None, 38600, 12000), ('明辉灯饰', '明辉灯饰有限公司', '周先生', 45, '开票', 52300, 52300),
       ('优美家居', None, '吴小姐', 30, '不开票', 18900, 0), ('顺达五金', '顺达五金制品厂', '郑先生', 30, '开票', 0, 0), ('新锐电子', '新锐电子科技有限公司', '孙经理', 60, '开票', 67200, 0), ('康宁器材', '康宁器材有限公司', '冯小姐', 90, '开票', 41500, 15500),
       ('启航文具', None, '何先生', 0, '不开票', 0, 0), ('美居塑品', None, '许先生', 30, '不开票', 9600, 0), ('宏图车品', '宏图车品有限公司', '曹经理', 60, '开票', 73400, 20000), ('小唐散客', None, None, 0, '不开票', 0, 0)]
GYS = [('华源塑料', '华源塑料原料有限公司', '黄经理', 30, '收票', 96400, 40000), ('鑫达工程塑料', '鑫达工程塑料有限公司', '林小姐', 30, '收票', 45200, 0), ('彩虹色母', '彩虹色母粒有限公司', '谢先生', 30, '收票', 12600, 12600), ('精诚模具', '精诚模具厂', '罗师傅', 60, '收票', 38000, 38000),
       ('宏达纸箱', '宏达纸箱包装有限公司', '梁小姐', 30, '收票', 8700, 0), ('永利五金', None, '宋先生', 30, '不收票', 6300, 0), ('大成外协', None, '唐师傅', 15, '不收票', 14200, 0), ('顺风物流', None, '韩先生', 0, '不收票', 0, 0), ('利民机电', '利民机电设备有限公司', '邓先生', 30, '收票', 0, 0)]
#      品名、规格、单位、单价、常买的客户
CPS = [('电器外壳', 'YS-101 ABS 黑', '个', 3.85, 0), ('电器底座', 'YS-102 ABS 黑', '个', 2.6, 0), ('玩具车身', 'HS-08 PP 红', '套', 1.92, 1), ('玩具轮子', 'HS-12 PP 黑', '个', .165, 1), ('收纳盒', '大号 PP 透明', '个', 6.4, 2), ('收纳盒', '中号 PP 透明', '个', 4.1, 2), ('灯罩', 'MH-20 PC 乳白', '个', 5.35, 3),
       ('灯座', 'MH-21 PA66 白', '个', 2.18, 3), ('衣架', '42cm PP 灰', '个', .88, 4), ('五金手柄', 'SD-6 PA66 黑', '付', 3.3, 5), ('接插件壳体', 'XR-3P PBT 白', '个', .285, 6), ('接插件壳体', 'XR-5P PBT 白', '个', .342, 6), ('器材外壳', 'KN-02 PC 白', '套', 18.6, 7), ('笔筒', '方形 ABS 彩', '个', 1.75, 8),
       ('水瓢', '20cm PP 蓝', '个', 2.05, 9), ('车用杯架', 'HT-7 ABS 黑', '个', 7.9, 10), ('车用卡扣', 'HT-9 POM 黑', '包', 12.5, 10), ('收纳盒', '大号 PP 透明', '个', 7.2, 11)]
YLS = [('ABS 原料', '757 本色', 'kg', 11.8, 0), ('PP 原料', '5090T', 'kg', 8.65, 0), ('PC 原料', '2805', 'kg', 15.4, 1), ('PA66 原料', '101L', 'kg', 21.5, 1), ('PBT 原料', '4130', 'kg', 14.2, 1), ('色母', '黑色 2014', 'kg', 24, 2), ('色母', '乳白 6010', 'kg', 32.5, 2), ('纸箱', '60×40×40', '个', 4.6, 4),
       ('胶袋', '30×40', '包', 18, 4), ('五金嵌件', 'M4 铜', '个', .12, 5), ('外协加工', 'HS-08 喷油', '套', .45, 6), ('运输费', '4.2 米车', '次', 650, 7), ('液压油', '46# 200L', '桶', 1850, 8), ('发热圈', '45×40', '个', 38, 8)]


def invoice_rows(items, kind, detail=False):
    """电子税务局导出的样子。items：(日期, 号码, 对方名称, 金额, 税额, 状态, 备注)；detail＝发票明细（一张票几行）"""
    H = FP_HEAD if not detail else ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '税收分类编码', '特定业务类型', '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
    out = [H]; n = 0
    for d, no, who, je, se, st, bz in items:
        a, b = (CO, who) if kind == 1 else (who, CO); parts = [(je, se)] if not detail else [(round(je * .6, 2), round(se * .6, 2)), (round(je - round(je * .6, 2), 2), round(se - round(se * .6, 2), 2))]
        for x, y in parts:
            n += 1; v = {'序号': n, '数电发票号码': no, '销方识别号': '91000000000000000A', '销方名称': a, '购方识别号': '91000000000000000B', '购买方名称': b, '开票日期': f'{d:%Y-%m-%d} 10:{n % 60:02d}:00', '金额': x, '税额': y, '价税合计': round(x + y, 2), '发票来源': '电子发票服务平台', '发票票种': '数电发票（增值税专用发票）', '发票状态': st, '是否正数发票': '是' if je >= 0 else '否', '发票风险等级': '正常', '开票人': '开票员', '备注': bz,
                            '货物或应税劳务名称': '*塑料制品*注塑件', '单位': '个', '数量': 100, '单价': round(x / 100, 6), '税率': '13%'}
            out.append([v.get(h) for h in H])
    return out


paste = lambda rows, **first: [dict(first if i == 0 else {}, **{f'p{k}': v for k, v in enumerate(r, 1) if v is not None}) for i, r in enumerate(rows)]


def make(start=D(2027, 1, 1), months=3, per=(4, 2, 1), seed=147, taxed=True):
    """per：平均每天 (销售行, 采购行, 费用行)"""
    R = random.Random(seed); end = start
    for _ in range(months):
        end = (end.replace(day=1) + dt.timedelta(32)).replace(day=1)
    days = [start + dt.timedelta(i) for i in range((end - start).days)]; work = [d for d in days if d.weekday() < 6]; XS_, CG_, Z = [], [], []; no = 0
    for i, d in enumerate(work):
        for c in R.sample(range(len(KHS)), max(1, min(len(KHS), round(per[0] / 2 + R.uniform(-.6, .6))))):
            no += 1; mine = [p for p in CPS if p[4] == c]; k = max(1, round(R.uniform(1, 3)))
            for p in (R.sample(mine, min(k, len(mine))) if len(mine) > 1 else mine):
                q = R.choice((500, 800, 1000, 1200, 2000, 3000, 5000)) if p[3] < 1 else R.choice((200, 300, 500, 600, 800, 1000, 1200, 1500)); q = max(20, q // 10) if p[3] > 10 else q; big = 4 if p[3] < .5 else 1
                x = dict(日期=d, 单号=f'SH{d:%y%m}{no:03d}', 单位名=KHS[c][0], 品名=p[0], 规格=p[1], 单位=p[2], 数量=q * big, 单价=p[3]); XS_.append(x)
                if KHS[c][4] == '开票' and R.random() < .06:
                    x['票'] = '不开票'; x['备'] = '客户说这批不开票'
                if KHS[c][4] is None and R.random() < .5:
                    x['票'] = '不开票'
        if i % 29 == 17 and XS_:
            y = R.choice(XS_[-40:]); XS_.append(dict(日期=d, 单号=f'TH{d:%y%m}{no:03d}', 单位名=y['单位名'], 品名=y['品名'], 规格=y['规格'], 单位=y['单位'], 数量=-max(5, y['数量'] // 20), 单价=y['单价'], 备='退货', **({'票': y['票']} if y.get('票') else {})))
        if i % 41 == 9:
            XS_.append(dict(日期=d, 单号=f'MJ{d:%y%m}01', 单位名=R.choice(('新锐电子', '宏图车品')), 品名='模具费', 规格=f'第 {i // 41 + 1} 套', 单位='付', 数量=1, 单价=R.choice((12800, 18600, 26500))))
        for s in range(max(1, round(per[1] + R.uniform(-.9, .9)))):
            p = R.choice(YLS); base = 375 if p[2] == 'kg' and p[3] < 20 else 25 if p[2] == 'kg' else 8000 if p[3] < 1 else 1 if p[3] > 500 else 300 if p[3] < 10 else 20
            x = dict(日期=d, 单号=f'JH{d:%y%m%d}{s + 1:02d}', 单位名=GYS[p[4]][0], 品名=p[0], 规格=p[1], 单位=p[2], 数量=base * R.choice((1, 1, 2)) if p[3] > 500 or p[0] in ('ABS 原料', 'PP 原料') else base, 单价=round(p[3] * R.uniform(.97, 1.03), 3 if p[3] < 1 else 2)); CG_.append(x)
    def z(d, a, t, zy, s=0, o=0, **k):
        Z.append(dict(日期=d, 账户=a, 类别=t, 摘要=zy, **({'收入': round(s, 2)} if s else {}), **({'支出': round(o, 2)} if o else {}), **k))
    def move(d, a, b, v, zy):
        z(d, a, '内部转账', zy, o=v, 对方=b, 部门='内部调拨'); z(d, b, '内部转账', zy, s=v, 对方=a, 部门='内部调拨')
    bal = {k[0]: float(k[5]) for k in KHS}; owe = {g[0]: float(g[5]) for g in GYS}; L = {}; qi, qj = 0, 0; M = []
    d = start
    while d < end:
        M.append(d); d = (d + dt.timedelta(32)).replace(day=1)
    dd = lambda m, k: next((x for x in (m + dt.timedelta(k - 1 + e) for e in range(4)) if x.weekday() < 6), m)
    for i, m in enumerate(M):
        nx = (m + dt.timedelta(32)).replace(day=1); was = m - dt.timedelta(1)
        for j, k in enumerate(KHS):                                          # 收上个月以前的货款
            sold = sum(round(x['数量'] * x['单价'], 2) for x in XS_ if x['单位名'] == k[0] and x['日期'] < (m if k[3] else nx)); got = L.get(k[0], 0); due = k[5] + sold - got
            if due > 300:
                v = due if k[3] <= 30 else due * R.choice((.5, .6, .7)); v = round(v, 2) if R.random() < .5 else float(int(v // 100 * 100)); a = R.choice(('工行', '建行', '微信') if v > 20000 else ('微信', '支付宝', '建行')); a = '工行' if v > 50000 else a
                if v:
                    z(dd(m, 5 + (j * 2) % 21), a, '销售回款', f'收{k[0]}货款', s=v, 客户=k[0], 部门='主营业务'); L[k[0]] = got + v
        for j, g in enumerate(GYS):
            buy = sum(round(x['数量'] * x['单价'], 2) for x in CG_ if x['单位名'] == g[0] and x['日期'] < (m if g[3] else nx)); paid = L.get('供' + g[0], 0); due = g[5] + buy - paid
            if due > 200:
                v = round(due, 2) if g[3] <= 30 else float(int(due * .6 // 100 * 100)); z(dd(m, 8 + (j * 2) % 19), R.choice(('工行', '建行')) if v > 5000 else '微信', '供应商货款', f'付{g[0]}货款', o=v, 供应商=g[0], 部门='主营业务'); L['供' + g[0]] = paid + v
        z(dd(m, 10), '工行', '工资', f'{was.month}月工资', o=R.randint(880, 960) * 100 + .5, 部门='注塑车间'); z(dd(m, 15), '工行', '社保公积金', f'{was.month}月社保', o=21560.8, 部门='行政'); z(dd(m, 12), '建行', '电费', f'{was.month}月电费', o=R.randint(3600, 4700) * 10 + .36, 部门='注塑车间'); z(dd(m, 12), '微信', '水费', f'{was.month}月水费', o=R.randint(60, 110) * 10 + .5, 部门='注塑车间')
        z(dd(m, 3), '建行', '租赁费', f'{m.month}月厂房租金', o=28000, 部门='行政'); z(dd(m, 18), '建行', '税费', f'{was.month}月税费', o=R.randint(900, 1900) * 10 + .27, 部门='行政'); z(dd(m, 21), '工行', '银行手续费', '网银手续费', o=R.randint(30, 90) + .5, 部门='行政'); z(dd(m, 22), '微信', '废料收入', '卖水口料、废胶头', s=R.randint(180, 420) * 10, 部门='其他业务')
        move(dd(m, 2), '工行', '现金', 5000, '提备用金'); move(dd(m, 9), '工行', '建行', 60000, '调拨付货款'); move(dd(m, 25), '微信', '工行', 8000, '微信提现')
        if i % 3 == 0:
            z(dd(m, 6), '建行', '押金、员工借支', '模具车间小周借支', o=3000, 他='小周（员工）', 部门='模具车间'); z(dd(m, 20), '现金', '押金、借支收回', '小周还借支', s=1000, 他='小周（员工）', 部门='模具车间')
        if i == 1:
            z(dd(m, 16), '工行', '借款', '股东老林借给公司周转', s=50000, 他='股东老林', 部门='融资')
        if i == 2:
            z(dd(m, 16), '工行', '还款', '还股东老林', o=20000, 他='股东老林', 部门='融资'); z(dd(m, 19), '工行', '资产购买', '机械手一台', o=26800, 部门='注塑车间')
    small = [('伙食费', '食堂买菜', 180, 620, '行政'), ('办公费', '打印纸、办公用品', 60, 380, '行政'), ('车辆费用', '加油、过路费', 200, 560, '行政'), ('设备维修费', '注塑机维修', 150, 1800, '注塑车间'), ('业务招待费', '请客户吃饭', 200, 900, '主营业务'), ('差旅费', '业务出差', 120, 860, '主营业务'), ('运输费', '叫车送货', 80, 420, '主营业务')]
    for k in range(round(len(work) * per[2])):
        t, zy, a, b, bm = R.choice(small); z(R.choice(work), R.choice(('现金', '微信', '支付宝', '微信')), t, zy, o=R.randint(a, b) + R.choice((0, 0, .5, .8)), 部门=bm)
    Z.sort(key=lambda x: x['日期']); YE = lambda sh, w: [x for x in sh if x['单位名'] == w]
    # 发票：每个月底按要开票的开；前面导得出明细（贴税局发票），其余手工录
    XP_, JP_, T1, T2, T3 = [], [], [], [], []
    num = lambda p, n: f'27{p}20000000{n:09d}'[:20]
    for side, who, rows, out in ((1, KHS, XS_, XP_), (2, GYS, CG_, JP_)):
        for i, m in enumerate(M):
            nx = (m + dt.timedelta(32)).replace(day=1)
            for j, k in enumerate(who):
                t = '开票' if side == 1 else '收票'
                v = round(sum(round(x['数量'] * x['单价'], 2) for x in rows if x['单位名'] == k[0] and m <= x['日期'] < nx and (x.get('票') or k[4] or t) == t), 2) + (k[6] if i == 0 else 0); n = i * 100 + j + 1
                if v <= 0 or (side == 2 and R.random() < .18) or (i == len(M) - 1 and R.random() < .35):
                    continue
                d = min(nx - dt.timedelta(1), dd(m, 26 + j % 4)); nt = round(v / 1.13, 2); tax = round(v - nt, 2); name = k[1] or k[0]
                if taxed and j % 2 == 0:
                    (T1 if side == 1 else T2).append((d, num(side, n), name, nt, tax, '正常', None))
                else:
                    out.append(dict(日期=d, 号=num(side, n), 单位名=k[0], 合计=round(v, 2), 税额=tax, 备=None))
            if side == 2:
                out.append(dict(日期=dd(m, 13), 号=num(2, i * 100 + 91), 合计=round(36000 + i * 350.36, 2), 税额=round((36000 + i * 350.36) / 1.13 * .13, 2), 备='电费发票'))
    SJ_ = []
    if taxed:
        cut = len(M) - 1; a = [x for x in T1 if x[0] < M[cut]]; b = [x for x in T1 if x[0] >= M[cut]]
        SJ_ = paste(invoice_rows(a, 1)) + paste(invoice_rows(T2 + [(dd(M[0], 20), num(2, 95), '某某商务酒店', 758.49, 45.51, '正常', '住宿费')], 2, True)) + paste(invoice_rows(b + ([(b[0][0], num(1, 990), b[0][2], 1000.0, 130.0, '已作废', None)] if b else []), 1))
    p = lambda *v: v
    dat = dict(公司=CO, 票名=None, 启用=start, 联系='林会计', 电话='0000-0000000', 收款='户名：示范注塑制品有限公司　开户行：某某银行某某支行　账号：0000 0000 0000 0000', 账户=[(a, b, {'现金': 6800, '微信': 23500.6, '支付宝': 8200, '工行': 386000, '建行': 268400.25, '承兑汇票': 50000}.get(a), None) for a, b in ACCS[:5] + [('承兑汇票', '承兑汇票')]], 类别=CATS, 部门=[(x,) for x in DEPT],
               其他=[p('股东老林', '股东', -100000, '周转用，不计息'), p('小周（员工）', '员工', None, '模具车间'), p('厂房押金（房东）', '押金', 56000, '租约到 2028 年'), p('电力押金', '押金', 20000, None)])
    f = lambda k: dict(zip(('名', '票名', '人', '账期', '默票', '期初', '期票'), (v if v != 0 or i == 3 else None for i, v in enumerate(k))))
    dat['表'] = {KH: [dict(f(k), 话='00000000000' if k[2] else None) for k in KHS], GY: [dict(f(k), 话='00000000000' if k[2] else None) for k in GYS], XS: XS_, CG: CG_, ZJ: Z, XP: XP_, JP: JP_, SJ: SJ_}
    return dat


def fill(wb):
    from dat import write
    write(wb, make())


def pick(wb):
    pass


laid = None


def hard(seed=7):
    """故意录错、录乱：没日期、文字日期、太早、没登记、重复、两边都填、负数、空白行、转账缺一边、发票重号、作废、明细、次序不同的表头……"""
    R = random.Random(seed); base = make(D(2027, 1, 1), 2, (3, 2, 1), seed); T = base['表']; S = D(2026, 11, 15)
    base.update(公司='  硬测(东莞)塑胶 厂 ', 票名='硬测(东莞) 塑胶厂', 启用=S); ours = ['硬测（东莞）塑胶厂', '硬测(东莞)塑胶厂']
    base['账户'] = base['账户'] + [('新开户', '银行', 1234.56, D(2027, 1, 20)), (None, None, None, None), ('  农行 ', '银行', -500, D(2026, 11, 1))]
    base['类别'] = CATS[:12] + [('没属性的', None, None), ('抵账', '内部转账', None)] + CATS[12:]; base['其他'] = base['其他'] + [(None, None, None, None), ('前后 空格', '其他', 12.34, None), ('股东老林', '股东', 5, '重复的')]
    k, g = T[KH], T[GY]
    k[2].update(默票=None); k.insert(3, {}); k += [dict(名=' 空格客户 ', 期初=10, 账期=15, 票名='空格(客户)公司'), dict(名='永顺电器', 期初=99), dict(名='只有期初的', 期初=-250.5), dict(票名='没简称', 期初=77), dict(名='文字期初', 期初='一百', 账期='月结'), dict(名='顺达', 票名=None, 默票='开票')]
    g += [dict(名='费用票公司', 票名='费用票公司', 默票='收票'), dict(名='从没来往')]
    for sh, w in ((XS, '客户'), (CG, '供应商')):
        x = T[sh]; names = [q['名'] for q in T[KH if sh == XS else GY] if q.get('名')]; t = ('开票', '不开票') if sh == XS else ('收票', '不收票')
        for i, q in enumerate(x):
            r = R.random()
            if r < .15: q['日期'] = S + dt.timedelta(R.randint(0, 130))
            elif r < .17: q['日期'] = None
            elif r < .19: q['日期'] = '2027.1.5'
            elif r < .21: q['日期'] = S - dt.timedelta(R.randint(1, 30))
            elif r < .23: q['单位名'] = None
            elif r < .25: q['单位名'] = '没登记的单位'
            elif r < .27: q['数量'] = '三百'
            elif r < .29: q['单价'] = None
            elif r < .32: q['金额'] = round(R.uniform(-900, 900), 3)
            elif r < .34: q['单位名'] = f' {q["单位名"]} '
            elif r < .37: q['票'] = '乱填'
            elif r < .45: q['票'] = R.choice(t)
            elif r < .47: q['品名'] = R.choice((None, '带*号?的', '收纳盒~', ' 收纳盒 '))
            elif r < .50: q['规格'] = None; q['单位'] = None
            elif r < .53: q['单位名'] = R.choice(names)
        for i in sorted(R.sample(range(len(x)), 5), reverse=True):
            x.insert(i, {})
        x.insert(7, dict(x[6])); x.append(dict(备='只有备注'))
    z = T[ZJ]; kn, gn = [q['名'] for q in k if q.get('名')], [q['名'] for q in g if q.get('名')]
    for i, q in enumerate(z):
        r = R.random()
        if r < .12: q['日期'] = S + dt.timedelta(R.randint(0, 130))
        elif r < .14: q['日期'] = None
        elif r < .16: q['日期'] = S - dt.timedelta(3)
        elif r < .18: q['账户'] = None
        elif r < .20: q['账户'] = '不存在的户'
        elif r < .22: q['类别'] = None
        elif r < .24: q['类别'] = '没属性的'
        elif r < .26: q['类别'] = '乱写的类别'
        elif r < .29: q['收入'], q['支出'] = 11.5, 22.25
        elif r < .32: q.update(收入=-R.randint(1, 500) - .5)
        elif r < .35: q['客户'], q['供应商'] = R.choice(kn), R.choice(gn)
        elif r < .37: q['客户'] = '没登记'
        elif r < .40: q.pop('客户', None); q.pop('供应商', None)
        elif r < .43: q['他'] = R.choice(('股东老林', '前后 空格', '没有的人'))
        elif r < .45: q['账户'] = ' 农行'
        elif r < .48: q['账户'] = '新开户'
        elif r < .50: q['收入'] = '文字'
        elif r < .52: q['对方'] = '工行'
    z.append(dict(日期=D(2027, 2, 2), 账户='工行', 类别='抵账', 摘要='只录了一边', 支出=100, 对方='建行')); z.append(dict(日期=D(2026, 11, 15), 账户='建行', 类别='退款收回', 客户=kn[0], 支出=321.09)); z.append(dict(摘要='只有摘要'))
    for i in sorted(R.sample(range(len(z)), 4), reverse=True):
        z.insert(i, {})
    a, b = T[XP], T[JP]
    a += [dict(a[0], 合计=9999), dict(日期=D(2027, 1, 9), 号=12345678, 单位名=kn[1], 合计=500, 税额=57.52), dict(日期=D(2027, 1, 9), 号='12345678', 单位名=kn[1], 合计=600), dict(日期=D(2026, 10, 1), 号='90000001', 单位名=kn[1], 合计=700), dict(日期=None, 号='90000002', 单位名=kn[1], 合计=800), dict(日期=D(2026, 12, 9), 号=None, 单位名=kn[0], 合计=-45.67, 税额=-5),
          dict(日期=D(2026, 12, 9), 号='90000003', 单位名='没登记的', 合计=333.33), {}, dict(日期=D(2026, 12, 9), 号='90000004', 单位名=None, 合计='文字')]
    b += [dict(日期=D(2026, 12, 20), 号='26300000000000000001', 单位名='费用票公司', 合计=88.8, 税额=99), dict(b[0]), dict(日期='文字', 号='26300000000000000002', 合计=5)]
    T[SJ] = tax_mess(R, k, g, ours); base['表'] = T
    return base


def tax_mess(R, k, g, ours):
    O = ours[0]; n = lambda i: f'26990000000000{i:06d}'; d = lambda i: f'2026-12-{1 + i % 28:02d} 08:00:00'; rows = []; H = FP_HEAD
    def row(i, sell, buy, je=100.0, se=13.0, hj='auto', day=None, st='正常', no=None, code=None, old=None, H=H):
        v = {'序号': i, '发票代码': code, '发票号码': old, '数电发票号码': n(i) if no is None else no, '销方名称': sell, '购买方名称': buy, '开票日期': day or d(i), '金额': je, '税额': se, '价税合计': round(je + se, 2) if hj == 'auto' else hj, '发票状态': st}; return [v.get(h) for h in H]
    kn = [q.get('票名') or q.get('名') for q in k if q.get('名')]; gn = [q.get('票名') or q.get('名') for q in g if q.get('名')]
    rows += [row(1, O, kn[0]), row(2, ours[1], kn[1], 200.5, 26.07), row(3, O, '空格（客户）公司'), row(4, O, kn[3] + ' '), row(5, gn[0], O, 300), row(6, '完全不相干公司', '另一家公司'), row(7, O, '某某顺达五金制品厂分厂'), row(8, O, '不认识的客户公司', 50, 6.5), row(9, '不认识的酒店', O, 70, 4.2)]      # 没有表头也认默认次序
    rows += [H] + [row(1, O, kn[0]), row(10, O, kn[0], -100.0, -13.0), row(11, O, kn[2], st='已作废'), row(12, O, kn[2], hj='1,234.50'), row(13, O, kn[2], je='1,000.00', se='130.00', hj=None), row(14, O, kn[2], day='不是日期'), row(15, O, kn[2], day='2026-01-05'), row(16, O, kn[2], day=D(2027, 1, 7)), row(17, O, kn[2], no='', code='4400191130', old='00012345'), row(18, O, kn[2], no='90000004')]
    H2 = ['序号', '数电票号码', '开票日期', '购方名称', '销售方名称', '税率', '合计金额', '合计税额', '发票状态', '备注']
    def r2_(i, sell, buy, je, se, st='正常'):
        v = {'序号': i, '数电票号码': n(i), '开票日期': d(i), '购方名称': buy, '销售方名称': sell, '税率': '13%', '合计金额': je, '合计税额': se, '发票状态': st}; return [v.get(h) for h in H2]
    rows += [[None] * 10, H2] + [r2_(20, O, kn[1], 10, 1.3), r2_(20, O, kn[1], 20, 2.6), r2_(20, O, kn[1], 30, 3.9), r2_(21, gn[1], O, 40, 5.2), r2_(20, O, kn[1], 10, 1.3), r2_(22, gn[1], O, 55, 7.15), r2_(22, gn[1], O, 45, 5.85), ['合计', None, None, None, None, None, 999, 99, None, None]]
    out = paste(rows); out[7]['手选'] = k[1]['名']; out[6]['手选'] = None; out[8]['手选'] = '没有这个供应商'
    return out
