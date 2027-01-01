"""版面底子：共用的科目码、标准的基础资料块、标准录入表，layout(…) 把行业的设定拼成一整套版面常量。
每套的 lay.py：from kl import *；globals().update(layout(name=…, …))。金额一律含税。参数说明看 说明.md。"""
import datetime as dt
from openpyxl.utils import get_column_letter as CL
FN = '微软雅黑'
D = dt.date
SM, JC, QC, FY, ZJ, JH, GZ, GD, FL, XP, JP, KU, LK = '使用说明', '基础资料', '期初数据', '费用登记', '资金流水', '进货领用', '工资表', '固定资产', '其他分录', '销项发票', '进项发票', '_库存', '_联动'
T0, EDGE, BOUND = 5, 50000, 60000                                   # 第一行资料、录入本公式看到第几行、报表本取数最多到第几行
OPEN = 190001                                                       # 期初的「年月」
M_, Q_F, D_, I_, PCT, R_F = '#,##0.00', '#,##0.####', 'yyyy/mm/dd', '0', '0.##%', '#,##0.00####'
WZ = 21                                                             # 金额栏宽：放得下 -999,999,999,999.99（粗体也要）
BC = JC + '!$B$7'                                                   # 本位币叫什么（基础资料第三个参数）
NOCY = 7                                                            # 填了没登记的币种：当第 7 种，没有汇率 → 折出来是 0、红字


def bt(t):
    """表头里要写本位币名称的：{B} 换成【基础资料】那一格"""
    return '="' + t.replace('\n', '"&CHAR(10)&"').replace('{B}', f'"&{BC}&"') + '"'

# ---------- 科目码：1～30 资产负债（24～30 给行业自己用），31～98 损益（38～45 固定，其他给行业自己用） ----------
CASH, PLAT, AR, AP, OR_, OP_, IA, STK, FA, AD, LT, WG, TX, SB, LB_, CAP_, DIV, XJ, QT, BNL, WIP = 1, 2, 3, 4, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 22, 23
C_TAX, C_SELL, C_ADM, C_FIN, C_SUB, C_IN, C_LOSS, C_INC = 38, 39, 40, 41, 42, 43, 44, 45
XFER = 99
SXS = ['经营', '投融资', '内部转账']
JTN = {'期初库存': 1, '采购入库': 2, '采购退货': 3, '领用': 4, '盘点': 5, '调拨': 6, '成本调整': 7, '加工领料': 8, '加工入库': 9, '直接用掉': 10}      # 进货领用的类型：码固定，行业挑要用的
ASSET = {'设备、车辆等': FA, '装修、场地（待摊）': LT}
NETS = (LT, IA)                                                     # 折旧直接减在资产上的（长期待摊、无形资产）
STD_ACCT = [('现金', XJ), ('银行', CASH), ('微信', QT), ('支付宝', QT), ('其他', QT)]
FEN = ['按收入分摊', '不分摊']

CATS_A = [('收客户的钱', '经营', '应收账款'), ('付供应商货款、欠款', '经营', '应付账款')]
CATS_B = [('发放工资', '经营', '应付职工薪酬'), ('缴社保公积金', '经营', '应付职工薪酬'), ('广告、推广费', '经营', '销售费用'), ('办公室房租、水电', '经营', '管理费用'), ('办公费', '经营', '管理费用'), ('差旅、交通费', '经营', '管理费用'), ('业务招待费', '经营', '管理费用'), ('其他费用', '经营', '管理费用'), ('银行手续费', '经营', '财务费用'), ('利息收入', '经营', '财务费用'),
          ('缴增值税、附加税', '经营', '税金及附加'), ('缴个税、以前欠的税', '经营', '应交税费'), ('缴所得税', '经营', '所得税费用'), ('政府补贴', '经营', '其他收益'), ('其他收入', '经营', '营业外收入'), ('其他支出', '经营', '营业外支出'), ('付出去的押金、保证金', '经营', '其他应收款'), ('员工借支、还款', '经营', '其他应收款'), ('代收代付', '经营', '其他应付款'),
          ('股东投入', '投融资', '实收资本'), ('分红', '投融资', '利润分配'), ('借入短期借款', '投融资', '短期借款'), ('归还短期借款', '投融资', '短期借款'), ('借入长期借款', '投融资', '长期借款'), ('归还长期借款', '投融资', '长期借款'), ('借款利息', '投融资', '财务费用'), ('股东、个人借款往来', '投融资', '其他应付款'), ('买设备付款', '投融资', '应付账款'), ('卖设备收款', '投融资', '营业外收入'), ('内部转账', '内部转账', '内部转账')]
KU_COLS = 'kk j sl d t g dq am pr so sc wc q0 pp v0 pc aa ws v1 uc q1 dv pj wo gk gs'.split()                # _库存 的栏

# ---------- 发票：电子税务局「全量发票查询」导出来的表头 ----------
N_FP = 30                                                           # 粘贴区几栏
FP_HEAD = {XP: ('购买方名称', '购方名称', '购买方'), JP: ('销方名称', '销售方名称', '销售方')}
FP_KEYS = [('日', ('开票日期',)), ('数', ('数电发票号码', '数电票号码', '全电发票号码')), ('代', ('发票代码',)), ('号', ('发票号码',)), ('方', None), ('额', ('金额', '合计金额')), ('税', ('税额', '合计税额')), ('计', ('价税合计', '含税金额')), ('态', ('发票状态',)), ('明', ('货物或应税劳务名称', '货物或应税劳务、服务名称', '税收分类编码', '项目名称'))]


def hook(biz, name):
    """行业的 biz 自己有没有写这个函数（from kit_v import * 带进来的不算）"""
    f = getattr(biz, name, None); return f if f and f.__module__ not in ('kl', 'sty', 'kit_e', 'kit_r', 'kit_v', 'pz') else None


def h_(s):
    """隐藏的辅助栏：h_('有 dx ym') → [空一栏, 各栏]"""
    return [('-', None, 1.5, '-')] + [(k, k, 9, 'h') for k in s.split()]


def splice(cols, adds):
    """adds：{在哪个键后面: [栏, …]}；键前面加 '-' ＝拿掉那一栏；键前面加 '=' ＝换掉那一栏"""
    out = []
    for x in cols:
        if '-' + x[0] in (adds or {}) and x[0] != '-':
            continue
        out += (adds or {}).get('=' + x[0], [x]) + ((adds or {}).get(x[0], []) if x[0] != '-' else [])
    return out


# ---------- 写自己那几张录入表时用的栏（标准表也用这些）：(键, 表头, 宽, 种类, 格式, 对齐, 下拉) 种类 i 要填、a 公式、h 隐藏 ----------
MZ = '#,##0.00;[Red]-#,##0.00;'                                     # 0 不显示
c_no, c_day, c_bz = ('序', '序号', 6.5, 'a', I_), ('日期', '日期 ★', 12, 'i', D_), ('备注', '备注', 18, 'i', None, 'left')
c_hd = lambda w=42: ('核对', '核对', w, 'a', None, 'left')
c_dw = lambda t, k='单位', w=22: (k, t, w, 'i', None, 'left', '~录_单位')      # ~ ＝可以打字找，名单以外的不挡（核对栏提醒）
c_zh = lambda t, k='账户', w=16: (k, t, w, 'i', None, 'center', '录_账户')
c_ob = lambda t, k='对象', w=14, n='\n(公共的空着)': (k, t + n, w, 'i', None, 'center', '录_对象')
c_wh = lambda t='仓库 ★', k='仓库', w=13: (k, t, w, 'i', None, 'center', '录_仓库')
c_hp = lambda t='货品 ★', k='货品', w=20: (k, t, w, 'i', None, 'left', '~录_货品')


NUMC = '一二三四五六七八九十'
def cn(n):
    return NUMC[n - 1] if n <= 10 else '十' + (NUMC[n - 11] if n > 10 else '')


def layout(name, title, rev, cost, start=D(2027, 1, 1), company='（填营业执照上的全称）', obj=None, xbs=(), sides=(), cats=None, acct=None, accounts=None, units=(), unit_types=('客户', '供应商', '其他'), unit_cols=(), stock=None, wage=None, assets=None, fx=None, inv=True,
           params=None, sections=(), sec_order=None, sec_add=None, ledgers=None, order=None, add=None, titles=None, laid=None, caps=None, sizes=None, views=(), notes=(), cash=(), kmb_names=None, lists=None, costk=None, fens=None, hj=()):
    """回传 lay.py 要的全部名字（dict）"""
    G = {}; N = dict(N_ACC=40, N_LB=70, N_DW=300, N_YG=100, N_WQ=200, N_HL=400, N_BZ=6, N_ZM=600, N_DZ=500, NV=800, NP=30); N.update(sizes or {}); G.update(N)
    G.update(NAME=name, TITLE_=title, ENTRY_FILE=name + '-1_录入本.xlsx', REPORT_FILE=name + '-2_报表本.xlsx', OBJ=obj['t'] if obj else None, N_OB=obj.get('n', 20) if obj else 0, INV=inv, FX=fx)
    st = dict(types=['期初库存', '采购入库', '采购退货', '领用', '盘点'], wh=0, n=200, cols=(), data=(), whs=(), wh_cols=(), extra=False, out=(), code=None, price=True); st.update(stock or {}); G['STOCK'] = st if stock else None
    WH = st['wh'] if stock else 0; EX = bool(stock and st['extra']); WI = bool(stock and '加工入库' in st['types']); DB = bool(stock and '调拨' in st['types'])
    G.update(N_WH=WH, N_HP=st['n'] if stock else 1, EXTRA=EX, WIPS=WI, JTS=st['types'] if stock else [], OUTS=list(st['out']) if stock else [])
    wg = dict(yt=[('生产', cost[0][0]), ('销售', C_SELL), ('管理', C_ADM)], cols=(), auto=None, data=(), obj=bool(obj)); wg.update(wage or {}); G['WAGE'] = wg; G['YT_YG'] = dict(wg['yt'])
    gd = dict(yt=[('生产', cost[0][0]), ('销售', C_SELL), ('管理', C_ADM)], kinds=ASSET, obj=bool(obj)); gd.update(assets or {}); G['YT_GD'], G['ASSET'] = dict(gd['yt']), gd['kinds']
    # ---- 录入表清单
    ledgers = dict(ledgers or {}); LEDGERS = order or (list(ledgers) + [FY, ZJ] + ([JH] if stock else []) + [GZ, GD, FL] + ([XP, JP] if inv else [])); G['LEDGERS'] = LEDGERS
    G['ENTRY_SHEETS'] = [SM, JC, QC] + LEDGERS + ([KU] if stock else []) + [LK]
    LAID = {FY: 150, ZJ: 300, JH: 150, GZ: 60, GD: 60, FL: 30, XP: 150, JP: 150}; CAP = {FY: 3000, ZJ: 5000, JH: 3000, GZ: 1000, GD: 500, FL: 600, XP: 4000, JP: 3000}
    for sh, x in ledgers.items():
        LAID[sh], CAP[sh] = x['laid'], x['cap']
    LAID.update(laid or {}); CAP.update(caps or {}); G['CASHIN'] = [(FY, '金额', -1, '日期')] + list(cash); G['LAID'], G['CAP'] = {k: LAID[k] for k in LEDGERS}, {k: CAP[k] for k in LEDGERS}; G['N_KU'] = N.get('N_KU', CAP[JH] + (CAP[JH] // 4 if DB else 50))
    # ---- 科目
    S = {1: dict(k=AR, t='应收', s=1, pos='应收账款', neg='预收账款', no='1122', nm='应收账款', km='应收账款'), 2: dict(k=AP, t='应付', s=-1, pos='应付账款', neg='预付账款', no='2202', nm='应付账款', km='应付账款')}
    for i, x in enumerate(sides, 3):
        S[i] = dict(x)
    G['SIDES'] = S; ACCTS = acct or STD_ACCT; G['ACCT'] = [a for a, _ in ACCTS]; G['ACCODE'] = dict(ACCTS); G['CASHES'] = tuple(dict.fromkeys(k for _, k in ACCTS)); X = [dict(zip(('k', 't', 'no', 'nm', 's', 'open'), x)) if not isinstance(x, dict) else x for x in xbs]; G['XBS'] = X
    own = (SB, LB_, OR_)
    BSC = {XJ: '库存现金', CASH: '银行存款', QT: '微信、支付宝等', PLAT: '平台钱包', AR: '应收账款', AP: '应付账款', OR_: '其他应收款', OP_: '其他应付款', STK: '存货', WIP: '在产品（加工中）', FA: '固定资产原价', AD: '累计折旧', IA: '无形资产', LT: '长期待摊费用', WG: '应付职工薪酬', TX: '应交税费', SB: '短期借款', LB_: '长期借款', CAP_: '实收资本', DIV: '利润分配'}
    for k in (PLAT, QT, XJ, CASH):
        k in G['CASHES'] or BSC.pop(k)
    WI or BSC.pop(WIP); stock or BSC.pop(STK)
    BSC.update({S[i]['k']: S[i]['pos'] for i in S if i > 2}); BSC.update({x['k']: x['t'] for x in X}); G['BSC'] = BSC
    fxc = [(50, '汇兑损益', '660301', '财务费用-汇兑损益')] if fx else []
    MID = [(C_TAX, '税金及附加', '6403', '税金及附加（含增值税）'), (C_SELL, '销售费用', '6601', '销售费用'), (C_ADM, '管理费用', '6602', '管理费用'), (C_FIN, '财务费用', '6603', '财务费用')] + fxc; TAIL = [(C_SUB, '其他收益', '6117', '其他收益'), (C_IN, '营业外收入', '6301', '营业外收入'), (C_LOSS, '营业外支出', '6711', '营业外支出'), (C_INC, '所得税费用', '6801', '所得税费用')]
    G['REV'], G['COST'], G['EXP'] = [x[0] for x in rev], [x[0] for x in cost], [x[0] for x in MID]; G['PLC'] = PLC = {x[0]: x[1] for x in list(rev) + list(cost) + MID + TAIL}; G['INC'] = {x[0] for x in rev} | {C_SUB, C_IN}; G['CODES'] = {**BSC, **PLC}
    assert len(set(PLC) | set(BSC)) == len(rev) + len(cost) + len(MID) + len(TAIL) + len(BSC), '科目码重复了'
    sk = {x['k'] for x in S.values()}; G['KM'] = KM = [(S[i]['km'], S[i]['k']) for i in S] + [z for z in [('其他应收款', OR_), ('其他应付款', OP_)] if z[1] not in sk] + [(x.get('km') or x['t'], x['k']) for x in X if x.get('km', 1)] + [('应付职工薪酬', WG), ('应交税费', TX)] + [z for z in [('短期借款', SB), ('长期借款', LB_)] if z[1] not in sk] + [ ('实收资本', CAP_), ('利润分配', DIV)] + [(x[1], x[0]) for x in list(rev) + list(cost) + MID + TAIL] + [('内部转账', XFER)]
    G['HJ'] = dict(hj); G['COSTK'] = costk or [(x[1], x[0]) for x in list(cost) + [m for m in MID if m[0] != 50]]                       # 领用算到哪里的下拉
    sg = lambda L: ['+' + str(x[0]) for x in L]; ng = lambda L: ['-' + str(x[0]) for x in L]; rv, cs, md = sg(rev), ng(cost), ng(MID) + [f'+{C_SUB}']
    G['PL'] = [('一、营业收入', rv, 1)] + [('　' + x[1], x[0], 0) for x in rev] + [('减：营业成本', sg(cost), 1)] + [('　' + x[1], x[0], 0) for x in cost] + [('　　毛利', rv + cs, 2)] + [(('减：' if i == 0 else '　　') + (x[3] if x[0] == C_TAX else x[1]), x[0], 0) for i, x in enumerate(MID)] + [('加：其他收益（补贴）', C_SUB, 0), ('二、营业利润', rv + cs + md, 1), ('加：营业外收入', C_IN, 0), ('减：营业外支出', C_LOSS, 0),
               ('三、利润总额', rv + cs + md + ['+43', '-44'], 1), ('减：所得税费用', C_INC, 0), ('四、净利润', rv + cs + md + ['+43', '-44', '-45'], 1)]
    kb = {XJ: ('1001', '库存现金'), CASH: ('1002', '银行存款'), QT: ('101201', '其他货币资金-微信、支付宝'), PLAT: ('101202', '其他货币资金-平台钱包'), AR: ('1122', '应收账款'), OR_: ('1221', '其他应收款'), STK: ('1403', '原材料、库存商品'), WIP: ('1408', '委托加工物资'), FA: ('1601', '固定资产'), AD: ('1602', '累计折旧'), IA: ('1701', '无形资产'), LT: ('1801', '长期待摊费用')}
    kl = {SB: ('2001', '短期借款'), AP: ('2202', '应付账款'), WG: ('2211', '应付职工薪酬'), TX: ('2221', '应交税费'), OP_: ('2241', '其他应付款'), LB_: ('2501', '长期借款')}; ke = {CAP_: ('4001', '实收资本'), BNL: ('4103', '本年利润'), DIV: ('4104', '利润分配-未分配利润')}
    for i in S:
        if i > 2:
            (kb if S[i]['s'] > 0 else kl)[S[i]['k']] = (S[i]['no'], S[i]['nm'])
    kc = {}
    for x in X:
        (kc if x.get('grp') == 'cost' else ke if x.get('grp') == 'eq' else kb if x['s'] > 0 else kl)[x['k']] = (x['no'], x['nm'])
    for d in (kb, kl):
        d.update({k: v for k, v in (kmb_names or {}).items() if k in d})
    srt = lambda d: [(k, *d[k]) for k in sorted((k for k in d if k in BSC or k == BNL), key=lambda k: d[k][0].ljust(6, '0'))]
    G['KMB'] = srt(kb) + srt(kl) + srt({**ke, BNL: ke[BNL]}) + srt(kc) + [(x[0], x[2], x[3]) for x in rev] + [(x[0], x[2], x[3]) for x in TAIL[:2]] + [(x[0], x[2], x[3]) for x in list(cost) + MID + TAIL[2:]]
    # ---- 资产负债表的项目
    gr = lambda g, s: [x['t'] for x in X if x.get('grp', 'cur') == g and x['s'] == s]; pos = lambda s: [S[i]['pos'] for i in S if i > 2 and S[i]['s'] == s and S[i]['k'] not in own]; NC, NL, EQ = gr('nc', 1), gr('nc', -1), gr('eq', -1)
    A = ['货币资金', '应收账款'] + pos(1) + ['预付账款', '其他应收款'] + (['存货'] if stock else []) + gr('cur', 1) + (['在产品（加工中）'] if WI else []) + ['其他流动资产（预缴税费）']; LI = ['短期借款', '应付账款'] + pos(-1) + ['预收账款'] + gr('cur', -1) + ['应付职工薪酬', '应交税费', '其他应付款']
    G['ASSETS_'] = A + ['流动资产合计', '固定资产原价', '减：累计折旧', '固定资产净值'] + NC + ['无形资产', '长期待摊费用', '非流动资产合计', '资产总计']; G['LIABS'] = LI + ['流动负债合计', '长期借款'] + NL + ['负债合计', '实收资本'] + EQ + ['未分配利润', '所有者权益合计', '负债和所有者权益总计']
    G['SUMS_'] = {'流动资产合计': lambda x: '+'.join(x(t) for t in A), '固定资产净值': lambda x: f'{x("固定资产原价")}-{x("减：累计折旧")}', '非流动资产合计': lambda x: '+'.join(x(t) for t in ['固定资产净值'] + NC + ['无形资产', '长期待摊费用']), '资产总计': lambda x: f'{x("流动资产合计")}+{x("非流动资产合计")}', '流动负债合计': lambda x: '+'.join(x(t) for t in LI), '负债合计': lambda x: '+'.join(x(t) for t in ['流动负债合计', '长期借款'] + NL), '所有者权益合计': lambda x: '+'.join(x(t) for t in ['实收资本'] + EQ + ['未分配利润']), '负债和所有者权益总计': lambda x: f'{x("负债合计")}+{x("所有者权益合计")}'}
    # ---- 期初数据：(名称, 种类 in 要填/auto/sum, 说明, 码, auto 怎么来)
    side_ = lambda i: (S[i]['pos'], 'auto', f'右边往来期初的「{S[i]["t"]}」', S[i]['k'], (i, 0)); xo = lambda g, s: [(x['t'], x.get('how') and 'auto' or 'in', x.get('open') or None, x['k'], x.get('how')) for x in X if x.get('grp', 'cur') == g and x['s'] == s]; has = lambda k: next((i for i in S if S[i]['k'] == k), None); one = lambda k, t, d: side_(has(k)) if has(k) else (t, 'in', d, k, None)
    q = [('货币资金', 'auto', '【基础资料】资金账户的期初自动加起来', None, 'cash'), ('应收账款', 'auto', '右边往来期初，应收填正数的', AR, (1, 1))] + [side_(i) for i in S if i > 2 and S[i]['s'] > 0 and S[i]['k'] not in own] + [('预付账款', 'auto', '右边往来期初，应付填负数的', None, (2, -1)), one(OR_, '其他应收款', '付出去的押金、员工借支等')]
    q += ([('存货', 'auto', f'【{JH}】类型选「期初库存」的', STK, 'stk')] if stock else []) + ([('在产品（加工中）', 'in', '已经领料、还没做完的', WIP, None)] if WI else []) + xo('cur', 1) + [('固定资产原价', 'auto', '【固定资产】里启用前买的', FA, 'fa'), ('减：累计折旧', 'auto', '【固定资产】里「启用前已提」', AD, 'ad')] + xo('nc', 1) + [('无形资产', 'auto', '【固定资产】类别是采矿权的，没摊完的', IA, 'lt'), ('长期待摊费用', 'auto', '【固定资产】类别是待摊的，没摊完的', LT, 'lt'), ('资产总计', 'sum', None, None, None)]
    q += [one(SB, '短期借款', None), ('应付账款', 'auto', '右边往来期初，应付填正数的', AP, (2, 1))] + [side_(i) for i in S if i > 2 and S[i]['s'] < 0 and S[i]['k'] not in own] + [('预收账款', 'auto', '右边往来期初，应收填负数的', None, (1, -1))] + xo('cur', -1)
    q += [('应付职工薪酬', 'in', bt('启用前没发的工资、没缴的社保（{B}）'), WG, None), ('没发的外币工资', 'auto', '【基础资料】币种那一块填的，照启用日汇率折', None, 'wgx'), ('应交税费', 'in', '启用前没缴的税', TX, None), ('其他应付款', 'in', '欠股东、个人的钱等', OP_, None), one(LB_, '长期借款', '融资租赁也填这里')] + xo('nc', -1) + [('负债合计', 'sum', None, None, None), ('实收资本', 'in', None, CAP_, None)] + xo('eq', -1) + [('未分配利润', 'sum', '自动倒算＝资产－负债－其他权益，跟旧账核对一下', None, None)]
    G['QKM'] = q; G['QR'] = {x[0]: T0 + i for i, x in enumerate(q)}; G['EQ'] = EQ; G['QW'] = [S[i]['t'] for i in S]; G['QF'] = ['没开票', '没收票'] if inv else []
    # ---- 基础资料：并排几块。栏：(键, 表头, 宽, 种类, 格式, 对齐, 下拉) 种类 i 要填、a 公式、n 序号
    ob = lambda t='': [c_ob(obj['t'], t + '对象')] if obj else []
    note = lambda k, n: {XJ: '类型是「现金」的账户', CASH: '类型是「银行」的账户', QT: '微信、支付宝、其他账户', OR_: '其他应收款（押金、借支）', OP_: '其他应付款（借款往来）', STK: '存货（进货领用）', WIP: '在产品（领了料还没做完）'}.get(k, n.split('-')[-1])
    SEC = {'账户': dict(t='资金账户', n=N['N_ACC'], c='B', data=accounts or [('基本户', '银行'), ('微信', '微信'), ('支付宝', '支付宝'), ('现金', '现金')], cols=[('账户', '账户名称 ★\n(不能重复)', 20, 'i'), ('账型', '类型 ★', 10, 'i', None, 'center', G['ACCT'])] + ([('账币', bt('币种\n({B}空着)'), 10, 'i', None, 'center', '录_币种'), ('账原', '启用日余额\n(账户的币种)', WZ, 'i', M_, 'right')] if fx else []) + [('账期初', bt('启用日余额\n折{B}(自动)'), WZ, 'a', M_, 'right'), ('账核', '核对', 26, 'a', None, 'left'), ('账币键', '(自动)', 9, 'a', I_)]),
           '类别': dict(t='收支类别、费用项目', n=N['N_LB'], c='P', data=(cats or CATS_A + CATS_B), cols=[('类别', '收/支类别 ★', 25, 'i', None, 'left'), ('属性', '属性 ★', 11, 'i', None, 'center', SXS), ('归到', '归到哪里 ★', 20, 'i', None, 'center', '科目'), ('类核', '核对', 22, 'a', None, 'left'), ('类键', '(自动)', 9, 'a', I_)]),
           '单位': dict(t='、'.join(unit_types[:3]) + ('等' if len(unit_types) > 3 else ''), n=N['N_DW'], c='P', data=list(units), cols=[('单位', '单位名称 ★\n(不能重复)', 26, 'i', None, 'left'), ('单类', '类型 ★', 14, 'i', None, 'center', list(unit_types)), ('单币', bt('结算币种\n({B}空着)'), 10, 'i', None, 'center', '录_币种')] + list(unit_cols) + ([('单票', '发票上的名称\n(跟左边一样就空着)', 26, 'i', None, 'left')] if inv else []) + [('单备', '联系人、备注', 18, 'i', None, 'left'), ('单核', '核对', 22, 'a', None, 'left'), ('单币键', '(自动)', 9, 'a', I_)])}
    if obj:
        SEC['对象'] = dict(t=obj['t'], n=G['N_OB'], c='G', data=obj.get('data', ()), cols=[('对象', f'{obj["t"]}名称 ★\n(不能重复)', 20, 'i', None, 'left')] + list(obj.get('cols', ())) + [('象备', '备注', 18, 'i', None, 'left'), ('象核', '核对', 22, 'a', None, 'left')])
    SEC['员工'] = dict(t='员工', n=N['N_YG'], c='G', data=wg['data'], cols=[('员工', '姓名 ★\n(不能重复)', 13, 'i'), ('岗位', '岗位', 11, 'i'), ('员用途', '工资算哪里 ★', 13, 'i', None, 'center', list(G['YT_YG']))] + (ob('员') if wg['obj'] else []) + [('员币', bt('工资币种\n({B}空着)'), 10, 'i', None, 'center', '录_币种'), ('底薪', '底薪\n(工资的币种)', 17, 'i', M_, 'right'), ('员个社', '个人社保\n(每月)', 16, 'i', M_, 'right'), ('员公社', '公司社保\n(每月)', 16, 'i', M_, 'right')] + list(wg['cols']) + [('员核', '核对', 22, 'a', None, 'left'), ('员币键', '(自动)', 9, 'a', I_)])
    if stock:
        if WH:
            SEC['仓库'] = dict(t='仓库', n=WH, c='G', data=st['whs'], cols=[('仓库', '仓库名称 ★\n(不能重复)', 16, 'i')] + list(st['wh_cols']) + [('仓备', '备注', 16, 'i', None, 'left'), ('仓核', '核对', 20, 'a', None, 'left')])
        SEC['货品'] = dict(t=st.get('t', '货品、材料'), n=st['n'], c='G', data=st['data'], cols=[('货品', '名称 ★\n(不能重复)', 22, 'i', None, 'left'), ('货单', '单位', 7, 'i'), ('货类', '分类', 11, 'i')] + list(st['cols']) + [('货归', '领用算到哪个\n环节 ★', 17, 'i', None, 'center', '~录_成本'), ('货参', bt('参考成本({B})\n没进货先用\n才看这里'), 17, 'i', '#,##0.00##', 'right'), ('货低', '最低库存\n(低了提醒)', 10, 'i', Q_F, 'right'), ('货核', '核对', 22, 'a', None, 'left'), ('货归键', '(自动)', 9, 'a', I_)])
    if fx:
        SEC['币种'] = dict(t='外币', n=N['N_BZ'], c='B', data=[(x,) for x in fx['ccy']], cols=[('币种', '外币名称 ★\n(可以加，不要换行序)', 16, 'i', None, 'center'), ('币工', '启用前没发的工资\n(这种币的，没有就空着)', WZ, 'i', M_, 'right'), ('币核', '核对', 22, 'a', None, 'left'), ('币折键', '(自动)', 9, 'a', M_)])
        SEC['汇率'] = dict(t='汇率', n=N['N_HL'], c='B', data=fx.get('data', ()), cols=[('汇币', '币种 ★', 9, 'i', None, 'center', '录_币种'), ('汇日', '从哪天起 ★', 12, 'i', D_), ('汇率', bt('1 外币＝\n多少{B} ★'), 15, 'i', R_F, 'right'), ('汇备', '备注', 24, 'i', None, 'left'), ('汇核', '核对', 22, 'a', None, 'left'), ('汇键', '(自动)', 9, 'a', I_), ('汇序键', '(自动)', 9, 'a', I_), ('汇值键', '(自动)', 9, 'a', R_F)])
    for s in sections:
        SEC[s['id']] = s
    SEC['科目'] = dict(t='会计科目（凭证、科目余额表用；编码和名称可以改）', n=len(G['KMB']), c='B', data=[(note(k, n), c, n) for k, c, n in G['KMB']], cols=[('科注', '系统里叫什么\n(不要改、不要换行序)', 26, 'i', None, 'left'), ('科编', '科目编码', 12, 'i', '@'), ('科名', '科目名称', 34, 'i', None, 'left')])
    for k, x in (sec_add or {}).items():
        SEC[k]['cols'] = splice(SEC[k]['cols'], x)
    ids = sec_order or (['币种', '汇率'] if fx else []) + [k for k in SEC if k not in ('科目', '币种', '汇率')] + ['科目']; assert set(ids) == set(SEC), ('sec_order 漏了', set(SEC) ^ set(ids))
    B, BN, c, SECTIONS = {}, {}, 5, []
    for i, k in enumerate(ids, 2):
        s = dict(SEC[k], id=k); s['name_'] = s['t']; s['t'] = f'{cn(i)}、{s["t"]}' + (f'（{s["n"]} 行）' if k != '科目' else ''); s['a'] = c
        for x in s['cols']:
            assert x[0] not in B, ('基础资料的键重复', x[0]); B[x[0]], BN[x[0]] = CL(c), s['n']; c += 1
        s['z'] = c - 1; c += 1; SECTIONS.append(s)
    G.update(SECTIONS=SECTIONS, B=B, BN=BN, SECNO={s['id']: s['t'].split('、')[0] for s in SECTIONS})
    P = [('公司', '公司名称', company, None, '报表、凭证、对账单的抬头都用这个'), ('启用', '启用日期', dt.datetime(start.year, start.month, start.day), D_, '期初余额就是这一天开始时的数；早于这一天的行不算'), ('本位币', '本位币（记账用的币种）', '苏姆', None, '所有表头、凭证、对账单都跟着这格写。改名称不会重新换算金额')] + ([('分摊', f'公共费用怎么分摊到{obj["t"]}', obj.get('fen', FEN[0]), None, f'只影响【{obj.get("view") or obj["t"] + "损益"}】；公司的利润表不变')] if obj and obj.get('fen', 1) else [])
    PL_ = {'分摊': fens or FEN}; G['FEN'] = fens or FEN
    for k, x in (params or {}).items():
        P.append((k, *x[:4])); len(x) > 4 and PL_.update({k: x[4]})
    G['P_'] = {x[0]: (T0 + i, *x[1:]) for i, x in enumerate(P)}; G['P_LIST'] = {k: v for k, v in PL_.items() if k in G['P_']}; assert G['P_']['本位币'][0] == 7; G['P_NOTES'] = ['应收账款＝收客户的钱（要选单位）；应付账款＝付供应商的欠款（要选单位）。类别可以自己加，右边选好归到哪里就行。'] + list(notes)
    G['OBJV'] = (obj.get('view') or obj['t'] + '损益') if obj else None
    # ---- 流水表：(键, 表头, 宽, 种类, 格式, 对齐, 下拉) 种类 i 要填、a 看得见的公式、h 隐藏、- 空一栏
    _no, _day, _bz, _hd, dw, zh = c_no, c_day, c_bz, c_hd, c_dw, c_zh
    ox = ' ox' if obj else ''; LED = {}
    hj_ = [('环节', '环节\n(空＝费用项目的)', 11, 'i', None, 'center', list(dict(hj)))] if hj else []; rt_ = ('汇率', '汇率\n(空＝汇率表)', 13, 'i', R_F, 'right'); bi = ('币', '币种', 8, 'a'); A_ = '#,##0.00;[Red]-#,##0.00'
    LED[FY] = [_no, _day, ('类别', '费用项目 ★', 24, 'i', None, 'center', '录_类别'), *hj_, ('摘要', '摘要', 26, 'i', None, 'left'), ('金额', '金额 ★\n(付款账户的币种；\n先欠着的，单位的币种)', WZ, 'i', M_), ('数量', '数量\n(几度、几升，\n有就填)', 13, 'i', Q_F)] + ob() + [dw('付给谁 / 欠谁'), zh('付款账户\n(空＝先欠着)', w=18), rt_, _bz, bi, ('折', bt('折{B}'), WZ, 'a', A_), _hd()] + h_('有 lb k0 gm dx zx ym cy rt' + ox)
    LED[ZJ] = [_no, _day, zh('账户 ★', w=18), ('类别', '收/支类别 ★', 24, 'i', None, 'center', '录_类别'), ('摘要', '摘要', 28, 'i', None, 'left'), ('收入', '收入\n(账户的币种)', WZ, 'i', M_), ('支出', '支出\n(账户的币种)', WZ, 'i', M_), dw('客户 / 供应商\n/ 借款方 / 个人')] + ob() + [zh('转到哪个账户\n(内部转账才填)', '对方', 18), ('转入', '转进去多少\n(换成别的币才填，\n填对方账户的币种)', WZ, 'i', M_), ('抵原', '抵了单位（工资）多少\n(币种跟账户不一样才填，\n空＝照当天汇率折)', WZ, 'i', M_), ('薪币', '发哪种币的工资\n(跟账户一样就空着)', 15, 'i', None, 'center', '录_币种'), rt_, _bz] + \
        [('本收', bt('收入折{B}'), WZ, 'a', A_), ('本支', bt('支出折{B}'), WZ, 'a', A_), ('汇差', '换汇、抵账的差额\n(正＝赚)', 18, 'a', '#,##0.00;[Red]-#,##0.00;'), ('余额', '账户余额\n(账户的币种)', WZ, 'a', A_), _hd()] + h_('有 zx lb k0 gm sx dx dz ym' + ox + ' cy rt pc rp dc rd wy cz zz wc')
    if stock:
        wh = lambda k, t: [c_wh(t, k)] if WH else []
        LED[JH] = [_no, _day, ('类型', '类型 ★', 11, 'i', None, 'center', st['types']), dw('供应商\n(采购要选)', '单位', 20), ('单号', '单号', 12, 'i', '@'), ('货品', '货品 ★', 20, 'i', None, 'left', '~录_货品')] + wh('仓库', '仓库 ★') + [('数量', '数量 ★', 11, 'i', Q_F), ('单价', '进货单价\n(供应商的币种)', 17, 'i', '#,##0.00####'), ('实额', '实际金额\n(只有总价才填，\n供应商的币种)', WZ, 'i', M_)] + \
            ([('附加', '运费、关税等\n(收钱那一家的币种)', WZ, 'i', M_), dw('左边的费用\n付给谁', '附单位', 18)] if EX else []) + (wh('调到', '调到仓库\n(调拨才填)') if DB else []) + ob() + ([('环节', '用在哪个环节\n(领用；空＝货品的)', 13, 'i', None, 'center', list(dict(hj)))] if hj else []) + [rt_, _bz, ('计量', '单位', 7, 'a'), bi, ('金额', bt('进货金额\n折{B}'), WZ, 'a', MZ), ('成本', bt('领用成本\n({B})'), WZ, 'a', MZ), ('结数', '结存数量\n(这一笔以后)', 14, 'a', '#,##0.####;[Red]-#,##0.####'), ('结价', bt('加权单价\n({B})'), 18, 'a', '#,##0.00##'), ('结额', bt('结存金额\n({B})'), WZ, 'a', A_), _hd(46)] + h_('有 k0 k1 tp hx dx d2 w1 w2 g g2 dq am ph uj wo ym gp cx lz cy rt yj fc fz c0 cg' + ox)
    LED[GZ] = [_no, ('月份', '工资月份 ★\n(如 202701)', 12, 'i', I_), ('姓名', '姓名 ★', 12, 'i', None, 'center', '~录_员工'), ('改底', '底薪改成\n(空＝档案的)', 17, 'i', M_), ('计件', '计件、提成\n加班费', 17, 'i', M_), ('补贴', '补贴、奖金', 16, 'i', M_), ('扣款', '扣款', 16, 'i', M_), ('个社', '个人社保\n(空＝档案的)', 16, 'i', M_), ('个税', '个税', 16, 'i', M_), ('公社', '公司社保\n(空＝档案的)', 16, 'i', M_)] + ([('对象', f'{obj["t"]}\n(空＝档案的)', 14, 'i', None, 'center', '录_对象')] if wg['obj'] and obj else []) + [rt_, _bz, bi, ('底', '底薪', 17, 'a', M_)] + ([('自提', wg['auto'], 12, 'a', M_)] if wg['auto'] else []) + [('应发', '应发工资', 18, 'a', M_), ('实发', '实发工资', 18, 'a', M_), ('总额', '公司总成本', 18, 'a', M_), ('折', bt('公司总成本\n折{B}'), WZ, 'a', A_), _hd(40)] + h_('有 wx yt 日期 ym 个 公 cy rt su tu bu' + (ox if wg['obj'] else ''))
    LED[GD] = [_no, ('名称', '资产名称 ★', 22, 'i', None, 'left'), ('类别', '类别 ★', 20, 'i', None, 'center', list(G['ASSET'])), ('数量', '数量', 8, 'i', Q_F)] + (ob() if gd['obj'] else []) + [('日期', '购入日期 ★', 12.5, 'i', D_), ('原值', '原值 ★\n(总价，供应商的币种；\n启用前买的填本位币)', WZ, 'i', M_), dw('供应商\n(启用后买的要选)', '供应商', 20), ('来源', '来源\n(空＝购入)', 14, 'i', None, 'center', ['购入', '在建工程转入']), rt_, ('残值', '残值率', 9, 'i', PCT), ('方法', '怎么提\n(空＝按年限)', 11, 'i', None, 'center', ['按年限', '按产量']), ('月数', '折旧、摊销\n月数\n(按年限 ★)', 11, 'i', I_), ('储量', '一共能采几吨\n(按产量才看，\n空＝矿山的储量)', 15, 'i', Q_F), ('已提', bt('启用前\n已提({B})'), WZ, 'i', M_), ('用途', '算哪里 ★', 12, 'i', None, 'center', list(G['YT_GD'])), ('处置', '停用/处置\n日期', 12.5, 'i', D_), _bz, bi, ('折', bt('原值折{B}'), WZ, 'a', A_), ('月折', bt('每月({B})'), 19, 'a', M_), _hd()] + h_('有 dx y0 yt lx ym cy rt ly fa cl' + (ox if gd['obj'] else ''))
    LED[FL] = [_no, _day, ('摘要', '摘要', 34, 'i', None, 'left'), ('借方', '借方科目 ★', 20, 'i', None, 'center', '录_科目'), ('贷方', '贷方科目 ★', 20, 'i', None, 'center', '录_科目'), ('金额', bt('金额 ★\n({B})'), WZ, 'i', M_), dw('客户 / 供应商\n(应收、应付、借款必选)')] + ob() + [('原币', '外币单位：原币多少\n(空＝照当天汇率折)', WZ, 'i', M_), _bz, _hd()] + h_('有 j0 d0 jm dm dx ym cy wy' + ox)
    for sh, who in ((XP, '客户'), (JP, '供应商')):
        LED[sh] = [_no, _hd(46), ('日期', '开票日期', 12, 'a', D_), ('对方', who, 24, 'a', None, 'left'), ('额', bt('金额({B})\n(不含税)'), WZ, 'a', M_), ('税', '税额', 18, 'a', M_), ('计', '价税合计', WZ, 'a', M_)] + [(f'p{i}', '从这一格开始贴 ▶\n(连表头一起贴)' if i == 1 else f'粘贴 {i}', 19, 'i', None, 'left') for i in range(1, N_FP + 1)] + h_('有 ih hr k1 k2 k3 k4 k5 k6 k7 k8 k9 k10 no fk zf hs dt dx ym')
    for sh, x in ledgers.items():
        LED[sh] = x['cols']
    G['LED'] = LED = {sh: splice(LED[sh], (add or {}).get(sh)) + h_(' '.join([f'{k}{i}' for i, o in enumerate(G['OUTS']) if o[0] == sh for k in ('批', '货', '下同', '剩', '列', '列批', '下张', '卖量', '卖额')] + [f'{k}{i}' for i in [f'钱{j}' for j, o in enumerate(G['CASHIN']) if o[0] == sh] + ['收付', '转入'] * (sh == ZJ) for k in ('排键', '排序', '排额')] + ['累'] + ['最晚'] * (sh == JH or sh in [o[0] for o in G['OUTS']]) + ['格'] * (sh in [o[0] for o in G['OUTS']]) + ('格 月 下同 剩 笔 列 列键 列键2' + ' 同单 整大 入总' * WI).split() * (sh == JH))) for sh in LEDGERS}; G['C'] = {sh: {x[0]: CL(i) for i, x in enumerate(v, 1) if x[0] != '-'} for sh, v in LED.items()}
    for sh, v in LED.items():
        ks = [x[0] for x in v if x[0] != '-']; assert len(ks) == len(set(ks)), (sh, '栏位键重复')
    o = obj['t'] if obj else ''; ch = lambda t: t if obj else ''
    T = {FY: ('费用登记 · 房租、水电、运费、维修等费用', '已经付了的选付款账户；还没付的账户空着、选欠谁，以后在【资金流水】付款。' + ch(f'跟哪个{o}有关就选哪个，公共的空着。'), '类别'),
         ZJ: ('资金流水 · 收客户的钱、付欠款、发工资、日常开支', '别的表里选了账户的，钱已经自动进出，这里不要再录。账户之间转钱只录一行：账户选转出的，填支出，再选转到哪个账户。', '类别'),
         JH: ('进货领用 · 一行一个动作，成本自动算', '进货选「采购入库」，自动欠供应商；用掉的选「领用」，成本按移动加权平均自动算出来。盘点少了填负数、多了填正数。补录旧日期的没关系，成本按日期重新算。', '单位'),
         GZ: ('工资表 · 一人一个月一行', '只要填月份、姓名，底薪、社保自动带。有计件、补贴、请假才填左边的黄色格子。发工资时在【资金流水】录付款。下个月整块复制上个月的，改月份。', '改底'),
         GD: ('固定资产 · 设备、车辆每月自动折旧', '同一批买的可以录一行，数量填几个、原值填总价。启用日期以前就有的，填原值和「启用前已提」。以后新买的要选供应商，自动挂应付。下个月开始提。', '类别'),
         FL: ('其他分录 · 前面几张表录不到的才用', '例：坏账 → 借 营业外支出、贷 应收账款，选客户。计提所得税 → 借 所得税费用、贷 应交税费。资金、库存、折旧都是自动的，不在这里录。', '摘要'),
         XP: ('销项发票 · 我们开出去的发票', '电子税务局「全量发票查询」导出来，整张复制（连表头），从 H 列往下贴；下个月接着往下贴，重复贴的只算一次。也可以照第一行的表头手填。只用来跟进开票，不进总账。', '日期'),
         JP: ('进项发票 · 供应商开给我们的发票', '电子税务局「全量发票查询」（取得的发票）导出来，整张复制（连表头），从 H 列往下贴；重复贴的只算一次。也可以照第一行的表头手填。只用来跟进收票，不进总账。', '日期')}
    for sh, x in ledgers.items():
        T[sh] = x['title']
    T.update(titles or {}); G['TITLE'] = T
    G['KEYCOL'] = {**{FY: '类别', ZJ: '账户', JH: '货品', GZ: '姓名', GD: '名称', FL: '金额', XP: 'p1', JP: 'p1'}, **{sh: x['key'] for sh, x in ledgers.items()}}
    G['PRE'] = {FY: '费', ZJ: '资', JH: '进', GZ: '薪', GD: '固', FL: '分', XP: '销', JP: '票', **{sh: x['pre'] for sh, x in ledgers.items()}}
    std_v = ['利润表', '资产负债表', '科目余额表', '记账凭证', '凭证打印', '应收应付', '对账单', '资金汇总', '账户明细'] + (['进销存'] if stock else []) + ['工资汇总', '资产折旧'] + (['发票跟进'] if inv else []) + ['报表说明']; mine = list(views) + ([G['OBJV']] if obj and G['OBJV'] not in views else [])
    G['VIEWS'] = ['首页'] + mine + std_v
    G['LISTS'] = {'录_账户': '账户', '录_类别': '类别', '录_单位': '单位', '录_员工': '员工', **({'录_币种': '币种'} if fx else {}), **({'录_对象': '对象'} if obj else {}), **({'录_货品': '货品'} if stock else {}), **({'录_仓库': '仓库'} if WH else {}), **(lists or {})}
    return G
