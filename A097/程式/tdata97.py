"""A097 test data (假资料): 开账 2025-10-01, 2025-09 … 2026-03, three companies (+ one with only a short name), accounts of every
type, projects with several contracts (two companies on one project, every 收入口径), 产值, 成本登记, every 往来调整, 期初往来,
期初余额, every 资金台帐 class (票据, 保理, 个人卡, 公司间往来, 自己账户之间转账, 一边的转账), pasted 电子税务局 invoices (标题行,
基础信息 and 明细, duplicates, 作废, 红字, 开账以前), and rows filled in wrong on purpose (bad=True; clean=True leaves them out).

make(clean) -> D (plain python data); fill(wb, D) writes it into a workbook built by entry97f / entry97c (the merged check copy or the
books); fill_view(wb, view) sets the selections of one view (首页, 项目明细, and the 税金口径 in 公司设置 when the book has it)."""
import datetime as dt

from layout97 import *

OPEN = dt.date(2025, 10, 1)
TITLE = '示范建筑（假资料）'


def d(s):
    return dt.date.fromisoformat(s)


# 公司: short, full, payer, rate, fj, yh, yhh, sd, bad
COMPANIES = [
    ('甲建设', '示范甲建设工程有限公司', '一般纳税人', 0.09, 0.12, 0.0003, 1, 0.25, False),
    ('乙装饰', '示范乙装饰工程有限公司', '小规模纳税人', 0.03, 0.06, 0.0003, 0.5, 0.05, False),
    ('丙幕墙', '示范丙幕墙科技有限公司', '一般纳税人', None, None, None, None, None, False),
    ('丁设计', None, None, None, None, None, None, None, 'nofull'),          # 注意：没填全称
]

# 往来单位: name, full, type, own, dpj, note, bad
UNITS = [
    ('客户A', 'A集团有限公司', '客户', None, None, None, False),
    ('客户B', 'B置业有限公司', '客户', None, None, None, False),
    ('C城投', None, '客户', None, None, None, False),
    ('客户D', 'D地产开发有限公司', '客户', None, None, None, False),
    ('甲材料', '甲材料有限公司', '供应商', None, '前滩项目', None, False),
    ('乙劳务', '乙劳务分包有限公司', '劳务分包', None, None, None, False),
    ('设计院', '示范建筑设计研究院', '供应商', None, '燕子矶项目', None, False),
    ('丙五金', None, '供应商', None, None, '发票上叫佛山丙五金制品有限公司（按名称包含认）', False),
    ('张三', None, '个人', None, None, None, False),
    ('李四', None, '个人', None, None, '员工备用金', False),
    ('甲建设公司', '示范甲建设工程有限公司', '关联公司', '甲建设', None, '我们自己的公司', False),
    ('乙装饰公司', '示范乙装饰工程有限公司', '关联公司', '乙装饰', None, '我们自己的公司', False),
    ('保理银行', None, '银行', None, None, None, False),
    ('客户A', None, '客户', None, None, None, True),                       # 名称重复
    ('坏*公司', None, '供应商', None, None, None, True),                   # 名称有 *
    ('戊公司', None, '其他', '没这家', None, None, True),                   # 对应公司不在公司设置
]

# 项目: name, co, mgr, addr, start, done, state, note, bad
PROJECTS = [
    ('前滩项目', '甲建设', '王经理', '上海浦东', d('2025-06-01'), None, '在建', None, False),
    ('燕子矶项目', '甲建设', '赵经理', '南京', d('2025-09-01'), None, '在建', None, False),
    ('桐乡项目', '乙装饰', '钱经理', '桐乡', d('2025-08-01'), d('2026-02-28'), '已竣工', None, False),
    ('南通项目', '丙幕墙', '孙经理', '南通', d('2025-10-15'), None, '在建', None, False),
    ('综合', '甲建设', None, None, None, None, None, '公司共同的', False),
    ('坏项目', None, None, None, None, None, None, None, True),                # 没选公司
]

# 合同: no, pj, party, co, kind, sign, amt, rate, basis, settle, sdate, qr, qamt, qdue, terms, ov, oi, orc, oc, state, note, bad
def H(no, pj, party, co=None, kind='材料加安装', sign=None, amt=None, rate=None, basis=None, settle=None, sdate=None, qr=None,
      qamt=None, qdue=None, terms=None, ov=None, oi=None, orc=None, oc=None, state='执行中', note=None, bad=False):
    return dict(no=no, pj=pj, party=party, co=co, kind=kind, sign=sign, amt=amt, rate=rate, basis=basis, settle=settle,
                sdate=sdate, qr=qr, qamt=qamt, qdue=qdue, terms=terms, ov=ov, oi=oi, orc=orc, oc=oc, state=state, note=note,
                bad=bad)


CONTRACTS = [
    H('HT-01', '前滩项目', '客户A', sign=d('2025-05-20'), amt=1200000, qr=0.03, qdue=d('2027-06-30'), terms='按月产值 80% 付款',
      ov=300000, oi=250000, orc=180000, oc=210000),
    H('HT-02', '前滩项目', '客户B', co='乙装饰', kind='深化设计', sign=d('2025-09-10'), amt=160000, basis='开票', oi=40000, orc=30000),
    H('HT-03', '燕子矶项目', '客户A', sign=d('2025-09-01'), amt=500000, basis='收款', orc=20000),
    H('HT-04', '桐乡项目', 'C城投', sign=d('2025-07-15'), amt=420000, settle=405000, sdate=d('2026-03-10'), qr=0.05,
      qdue=d('2027-03-10'), ov=100000, oi=100000, orc=80000, oc=70000, state='已结算'),
    H('HT-05', '南通项目', '客户D', sign=d('2025-10-10'), amt=800000, rate=0.06, basis='开票'),
    H('HT-06', '前滩项目', '客户A', amt=100, bad=True),                                        # 同一家公司、项目、合同方重复
    H('HT-07', '燕子矶项目', '没登记的客户', amt=100, bad=True),                               # 合同方不在往来单位
    H('HT-08', '燕子矶项目', '客户B', sign=d('2025-11-01'), amt=260000),                       # 甲在燕子矶有两个合同
    H('HT-09', '南通项目', '客户A', amt=90000, basis='按月', note='口径写错了（按默认算）'),
]

# 产值确认: date, pj, party, no, amt, note, bad
CZ_ROWS = []
for m, (y, mo) in enumerate([(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]):
    last = dt.date(y, mo, 28)
    CZ_ROWS.append((last, '前滩项目', '客户A', None, 80000 + 10000 * m, None, False))
    CZ_ROWS.append((last, '燕子矶项目', '客户B', None, 30000 + 5000 * m, None, False))
    if m < 5:
        CZ_ROWS.append((last, '桐乡项目', None, None, 60000, '只有一个合同，合同方空着', False))
    CZ_ROWS.append((last, '南通项目', '客户D', None, 50000 + 1000 * m, '开票口径的合同也登产值', False))
CZ_ROWS += [
    (d('2025-12-31'), '前滩项目', None, 'HT-02', 12000, '填了合同编号', False),
    (d('2026-02-28'), '桐乡项目', None, None, -5000, '调减', False),
    (d('2025-09-30'), '前滩项目', '客户A', None, 99999, '开账以前的', True),
    (d('2026-01-31'), '前滩项目', None, None, 777, '前滩有两个合同，合同方没填', True),
    (d('2026-01-31'), '没有的项目', None, None, 888, None, True),
    (d('2026-01-31'), '燕子矶项目', '客户A', 'HT-99', 999, '合同编号找不到', True),
]

# 成本登记: date, pj, party, co, cc, amt, inv, memo, bad
CB_ROWS = [
    (d('2025-10-12'), '前滩项目', '甲材料', None, '原材料', 150000, '有', '铝板月结', False),
    (d('2025-11-12'), '前滩项目', '甲材料', None, '原材料', 90000, '有', '铝板月结', False),
    (d('2025-12-15'), '燕子矶项目', '设计院', None, '设计费', 30000, '有', '深化设计', False),
    (d('2026-01-20'), '桐乡项目', '乙劳务', None, '劳务分包', 120000, '有', '劳务结算', False),
    (d('2026-02-10'), '南通项目', '丙五金', None, '辅料', 18000, '无', None, False),
    (d('2026-02-25'), None, '甲材料', '甲建设', '其他杂费', 6000, '有', '公司共同的', False),
    (d('2026-03-05'), '前滩项目', '甲材料', None, '原材料', -8000, '有', '退货', False),
    (d('2026-03-08'), '没有的项目', '丙五金', '丙幕墙', '辅料', 2500, '无', '项目不在档案（算共同）', True),
    (d('2026-03-09'), '前滩项目', '甲材料', None, None, 1111, None, '没选成本分类', True),
    (d('2026-03-09'), '前滩项目', '不在的供应商', None, '辅料', 1212, None, None, True),
    (d('2025-09-20'), '前滩项目', '甲材料', None, '原材料', 1313, None, '开账以前', True),
]

# 往来调整: date, kind, pj, party, no, unit, co, to, amt, memo, bad
TZ_ROWS = [
    (d('2026-01-25'), '代付劳务', '桐乡项目', None, None, '乙劳务', None, None, 30000, '城投直接付的劳务费', False),
    (d('2025-12-20'), '其他方式收款', '前滩项目', '客户A', None, None, None, None, 10000, '收到但没进账户', False),
    (d('2026-02-15'), '往来转费用', None, None, None, '保理银行', '甲建设', '财务费用', 2000, '保理扣的费用', False),
    (d('2026-03-15'), '往来转收入', None, None, None, '张三', '甲建设', None, 500, '张三的余额转收入', False),
    (d('2026-03-20'), '抵账', '燕子矶项目', '客户A', None, '甲材料', None, None, 20000, '客户A的应收抵甲材料的货款', False),
    (d('2026-02-20'), '往来转费用', '南通项目', None, None, '丙五金', None, '辅料', 900, '丙五金余额转项目辅料', False),
    (d('2026-03-26'), '其他方式收款', '前滩项目', None, 'HT-02', None, None, None, 3000, '前滩有两个合同，填了合同编号', False),
    (d('2026-03-25'), '代付劳务', '桐乡项目', None, None, '乙劳务', None, '财务费用', 400, '代付劳务计入选错', True),
    (d('2026-03-26'), '其他方式收款', '前滩项目', None, 'HT-98', None, None, None, 700, '合同编号找不到', True),
    (d('2026-03-26'), '其他方式收款', '前滩项目', '客户A', None, None, '乙装饰', None, 800, '公司跟合同的不一样', True),
    (d('2026-03-25'), '抵账', '燕子矶项目', None, None, '甲材料', None, None, 500, '燕子矶有两个合同，没填合同方', True),
    (d('2026-03-25'), '换账', '前滩项目', None, None, None, None, None, 600, '类型不对', True),
]

# 期初往来: co, unit, ap, ow, note, bad
QW_ROWS = [
    ('甲建设', '甲材料', 80000, None, None, False),
    ('甲建设', '张三', None, 5000, '借给张三', False),
    ('乙装饰', '乙劳务', -2000, None, '预付', False),
    ('甲建设', '乙装饰公司', None, 30000, '借给乙装饰', False),
    ('乙装饰', '甲建设公司', None, -30000, '欠甲建设', False),
    ('丙幕墙', '丙五金', 4000, None, None, False),
    ('没这家', '甲材料', 1, None, None, True),
]

# 期初余额: co, item, amt, note, bad
QY_ROWS = [
    ('甲建设', '固定资产', 100000, None, False),
    ('甲建设', '短期借款', 50000, None, False),
    ('甲建设', '实收资本', 1000000, None, False),
    ('乙装饰', '实收资本', 200000, None, False),
    ('乙装饰', '应交税费', 3000, None, False),
    ('丙幕墙', '其他资产', 1500, '押金', False),
    ('丙幕墙', '其他负债', 800, None, False),
    ('甲建设', '存货', 9, '项目不对', True),
]

# 资金账户: name, co, type, open, bank, state, note, bad
ACCOUNTS = [
    ('甲基本户', '甲建设', '银行存款', 500000, '工行 1001', '在用', None, False),
    ('甲一般户', '甲建设', '银行存款', 20000, '建行 2002', '在用', None, False),
    ('甲现金', '甲建设', '现金', 3000, None, '在用', None, False),
    ('老板卡', '甲建设', '个人卡', -10000, '招行 8888', '在用', '老板私卡（替公司收付）', False),
    ('甲承兑', '甲建设', '票据', 0, None, '在用', '承兑汇票', False),
    ('乙基本户', '乙装饰', '银行存款', 200000, '农行 3003', '在用', None, False),
    ('乙支付宝', '乙装饰', '其他货币资金', 1000, None, '在用', None, False),
    ('乙保理', '乙装饰', '保理', 0, None, '在用', '保理融资', False),
    ('丙基本户', '丙幕墙', '银行存款', 0, '中行 4004', '在用', None, False),
    ('丙备用户', '丙幕墙', None, 5000, None, '在用', '没选类型（按银行存款）', False),
    ('无主户', None, '银行存款', 700, None, None, '没选公司', True),
    ('甲基本户', '甲建设', '银行存款', 1, None, None, '名称重复', True),
]

# extra 收支类别 rows after the presets: name, type, line, cf, note, bad
EXTRA_CATS = [
    ('奖金', '利润表', '管理费用-职工薪酬', '', '加在预设后面的', False),
    ('没类型的类别', '', '', '', '', True),
    ('项目差旅费', '成本', '', '', '没选成本分类', True),
]


def R(date, party, acc, pj, cat, memo, inc=None, exp=None, inv=None, note=None, app=None, bad=False):
    return dict(date=date, party=party, acc=acc, pj=pj, cat=cat, memo=memo, inc=inc, exp=exp, inv=inv, note=note, app=app,
                bad=bad)


FJ_ROWS = [
    R(d('2025-09-28'), '客户A', '甲基本户', '前滩项目', '销售商品收入', '开账以前收的', inc=12345, bad=True),
    R(d('2025-10-08'), '客户A', '甲基本户', '前滩项目', '销售商品收入', '前滩进度款', inc=150000),
    R(d('2025-10-09'), '甲材料', '甲基本户', None, '付供应商款', '付期初欠款', exp=60000),
    R(d('2025-10-10'), None, '甲基本户', '前滩项目', '项目劳务费', '现场劳务', exp=45000),
    R(d('2025-10-12'), None, '甲基本户', None, '员工工资', '10月工资', exp=38000, inv='无'),
    R(d('2025-10-15'), None, '甲基本户', '甲一般户', '内部转账', '转一般户', exp=50000),
    R(d('2025-10-15'), None, '甲一般户', None, '内部转账', '从基本户转来', inc=50000),
    R(d('2025-10-18'), '客户B', '乙基本户', '前滩项目', '销售商品收入', '设计费', inc=20000),
    R(d('2025-10-20'), None, '乙基本户', '桐乡项目', '项目用原材料', '桐乡材料', exp=33000),
    R(d('2025-10-22'), '某代付人', '乙基本户', '桐乡项目', '销售商品收入', '城投让别人代付（只有一个合同就算它）', inc=40000),
    R(d('2025-10-25'), '张三', '甲现金', None, '个人往来-支出', '借给张三', exp=2000),
    R(d('2025-10-28'), None, '老板卡', '前滩项目', '项目杂费', '老板卡付现场杂费', exp=6500),
    R(d('2025-10-30'), '工商银行', '甲基本户', None, '财务费用', '手续费', exp=120),
    R(d('2025-11-03'), '银行', '甲一般户', None, '短期借款-银行', '借款', inc=100000),
    R(d('2025-11-05'), '客户A', '甲承兑', '前滩项目', '销售商品收入', '收承兑汇票', inc=80000),
    R(d('2025-11-06'), '甲材料', '甲承兑', None, '付供应商款', '承兑背书给甲材料', exp=50000),
    R(d('2025-11-10'), None, '甲承兑', None, '内部转账', '承兑贴现', exp=29500),
    R(d('2025-11-10'), None, '甲承兑', None, '财务费用', '贴现息', exp=500),
    R(d('2025-11-10'), None, '甲基本户', None, '内部转账', '贴现到账', inc=29500),
    R(d('2025-11-12'), '乙装饰公司', '甲基本户', None, '公司往来-支出', '借给乙装饰', exp=40000),
    R(d('2025-11-12'), '甲建设公司', '乙基本户', None, '公司往来-收入', '甲建设借来', inc=40000),
    R(d('2025-11-15'), '甲建设公司', '甲现金', None, '公司往来-收入', '自己公司账外转回（自己账户之间）', inc=1000),
    R(d('2025-11-18'), '设计院', '甲基本户', '燕子矶项目', '项目设计费', '设计费（当场付）', exp=12000),
    R(d('2025-11-20'), None, '甲基本户', None, '固定资产', '买设备', exp=36000),
    R(d('2025-11-25'), '客户A', '甲基本户', '燕子矶项目', '销售商品收入', '燕子矶收款（收款口径）', inc=60000),
    R(d('2025-12-03'), '客户X', '甲基本户', '燕子矶项目', '销售商品收入', '燕子矶有两个合同，对方名称对不上（待查）', inc=7000),
    R(d('2025-12-05'), '股东', '丙基本户', None, '投资款', '股东投资', inc=300000),
    R(d('2025-12-08'), None, '丙基本户', '南通项目', '项目用原材料', '南通材料', exp=90000),
    R(d('2025-12-10'), '客户D', '丙基本户', '南通项目', '销售商品收入', '南通预收款', inc=100000),
    R(d('2025-12-12'), None, '甲基本户', None, '增值税及附加', '交11月增值税', exp=8000),
    R(d('2025-12-15'), None, '乙基本户', None, '应交税费', '乙交税', exp=1500),
    R(d('2025-12-18'), '李四', '甲现金', None, '备用金借款', '李四备用金', exp=1500),
    R(d('2025-12-20'), None, '乙支付宝', None, '管理费用', '办公用品', exp=300),
    R(d('2025-12-22'), None, '甲一般户', None, '内部转账', '只转出、没记转入（一边）', exp=5000),
    R(d('2025-12-28'), None, '乙保理', '前滩项目', '销售商品收入', '保理融资款（收客户B的款）', inc=15000, bad=False),
    R(d('2026-01-05'), '客户A', '甲基本户', '前滩项目', '销售商品收入', '前滩进度款', inc=120000),
    R(d('2026-01-08'), None, '甲基本户', '前滩项目', '项目经理人工费', '项目经理', exp=15000),
    R(d('2026-01-10'), None, '甲基本户', None, '奖金', '年终奖', exp=20000),
    R(d('2026-01-12'), '乙劳务', '乙基本户', None, '付供应商款', '付劳务', exp=50000),
    R(d('2026-01-15'), None, '丙基本户', '南通项目', '项目运输费', '运费', exp=4000),
    R(d('2026-01-18'), None, '丙备用户', '南通项目', '项目杂费', '杂费', exp=800),
    R(d('2026-01-20'), '张三', '甲现金', None, '个人往来-收入', '张三还钱', inc=1500),
    R(d('2026-01-22'), None, '甲基本户', None, '企业所得税', '预缴所得税', exp=6000),
    R(d('2026-01-25'), None, '甲基本户', None, '其他税费', '印花税', exp=350),
    R(d('2026-01-28'), None, '甲基本户', '没有的项目', '项目杂费', '项目不在档案（算共同）', exp=700),
    R(d('2026-02-02'), None, '甲一般户', None, '短期借款-银行', '还借款', exp=40000),
    R(d('2026-02-05'), '客户B', '甲基本户', '燕子矶项目', '销售商品收入', '燕子矶客户B', inc=50000),
    R(d('2026-02-08'), None, '丙基本户', None, '营业外收入', '罚没收入', inc=1200),
    R(d('2026-02-10'), None, '乙基本户', None, '营业外支出', '罚款', exp=600),
    R(d('2026-02-12'), '乙装饰公司', '甲基本户', None, '公司往来-收入', '乙装饰还款', inc=25000),
    R(d('2026-02-12'), '甲建设公司', '乙基本户', None, '公司往来-支出', '还甲建设', exp=25000),
    R(d('2026-02-15'), None, '老板卡', None, '销售费用', '老板卡付招待', exp=3000),
    R(d('2026-02-18'), '客户D', '丙基本户', '南通项目', '销售商品收入', '南通进度款', inc=150000),
    R(d('2026-02-20'), None, '甲基本户', None, '财务费用', '收到利息', inc=88),
    R(d('2026-02-22'), None, '丙基本户', None, '固定资产', '卖旧设备', inc=2000),
    R(d('2026-02-25'), 'C城投', '乙基本户', '桐乡项目', '销售商品收入', '桐乡结算款', inc=150000),
    R(d('2026-03-02'), None, '甲基本户', None, '投资款退还', '退股东', exp=10000),
    R(d('2026-03-05'), '丙五金', '丙基本户', None, '付供应商款', '付丙五金', exp=10000),
    R(d('2026-03-08'), None, '甲基本户', '前滩项目', '项目用原材料', '收入、支出都填了', inc=100, exp=1100),
    R(d('2026-03-10'), None, '乙支付宝', None, '社保', '社保', exp=900),
    R(d('2026-03-12'), None, '甲基本户', None, '长期借款-银行', '长期借款', inc=200000),
    R(d('2026-03-15'), '客户A', '甲基本户', '前滩项目', '销售商品收入', '前滩进度款', inc=90000),
    R(d('2026-03-18'), None, '甲现金', None, '低值易耗品', '工具', exp=450),
    R(d('2026-03-20'), None, '甲基本户', None, '个税', '代扣个税', exp=1200),
    # 填错的
    R(None, None, '甲基本户', None, '管理费用', '没填日期', exp=100, bad=True),
    R('2026-13-01', None, '甲基本户', None, '管理费用', '日期不对', exp=100, bad=True),
    R(d('2026-03-21'), None, None, None, '管理费用', '没填账户', exp=100, bad=True),
    R(d('2026-03-21'), None, '没有的账户', None, '管理费用', '账户不在设置', exp=100, bad=True),
    R(d('2026-03-21'), None, '无主户', None, '管理费用', '账户没选公司', exp=100, bad=True),
    R(d('2026-03-21'), None, '甲基本户', None, '管理费用', '金额是文字', exp='一百', bad=True),
    R(d('2026-03-21'), None, '甲基本户', None, '管理费用', '没填金额', bad=True),
    R(d('2026-03-22'), None, '甲基本户', None, None, '没填明细科目（待查）', exp=333, bad=True),
    R(d('2026-03-22'), None, '甲基本户', None, '乱写的科目', '科目不在清单（待查）', exp=444, bad=True),
    R(d('2026-03-22'), None, '甲基本户', None, '没类型的类别', '类别没类型（待查）', exp=555, bad=True),
    R(d('2026-03-22'), None, '甲基本户', None, '销售商品收入', '收工程款没项目（待查）', inc=666, bad=True),
    R(d('2026-03-22'), None, '甲基本户', '不在的项目', '销售商品收入', '项目不在（待查）', inc=777, bad=True),
    R(d('2026-03-22'), None, '甲基本户', None, '付供应商款', '没填对方（待查）', exp=888, bad=True),
    R(d('2026-03-22'), '没登记的人', '甲基本户', None, '个人往来-支出', '对方不在往来单位（待查）', exp=999, bad=True),
    R(d('2026-03-23'), None, '乙支付宝', None, '管理费用', '余额变负数', exp=5000, bad=True),
]

# ----------------------------------------------------------------------- pasted invoices
BASIC_HDR = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购方名称', '开票日期', '金额', '税额',
             '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
DETAIL_HDR = ['序号', '数电发票号码', '发票代码', '发票号码', '销方识别号', '销方名称', '购方识别号', '购方名称', '开票日期', '税收分类编码',
              '特定业务类型', '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源',
              '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']


def basic(no, sell, buy, date, amt, tax, kind='数电发票（增值税专用发票）', status='正常', total=None, code=None, no2=None):
    total = round(amt + tax, 2) if total is None else total
    return [None, code, no2, no, '91', sell, '92', buy, date, amt, tax, total, '电子发票服务平台', kind, status, '是', '正常', '王', None]


def detail(no, sell, buy, date, goods, amt, rate, tax, kind='数电发票（增值税专用发票）', status='正常', total=None):
    if total is None:
        total = round(float(str(amt).replace(',', '')) + float(str(tax).replace(',', '')), 2)
    return [None, no, None, None, '91', sell, '92', buy, date, '304', None, goods, None, '项', 1, amt, amt, rate, tax,
            total, '电子发票服务平台', kind, status, '是', '正常', '王', None]


JIA, YI, BING = COMPANIES[0][1], COMPANIES[1][1], COMPANIES[2][1]


def xx_rows(clean):
    """销项: (row cells, pick, copick, pjpick, bad)"""
    rows = [(['全量发票查询导出结果（开具发票）'], None, None, None, False), ([], None, None, None, False),
            (BASIC_HDR, None, None, None, False)]
    b = lambda *a, **k: basic(*a, **k)
    rows += [
        (b('26310000000000000001', JIA, 'A集团有限公司', '2025-10-30', 91743.12, 8256.88), None, None, '前滩项目', False),
        (b('26310000000000000002', JIA, 'A集团有限公司', '2025-11-28 14:20:01', 82568.81, 7431.19), None, None, '前滩项目', False),
        (b('26310000000000000003', YI, 'B置业有限公司', '2025-11-15', 29126.21, 873.79), None, None, None, False),
        (b('26310000000000000004', YI, 'C城投', '2025/12/20', 97087.38, 2912.62, kind='数电发票（普通发票）'), None, None, None,
         False),
        (b('26310000000000000005', BING, 'D地产开发有限公司', '2025-12-25', 94339.62, 5660.38), None, None, None, False),
        (b('26310000000000000006', JIA, 'A集团有限公司', '2026-01-26', 110091.74, 9908.26), None, None, '前滩项目', False),
        (b('26310000000000000007', JIA, 'B置业有限公司', '2026-02-26', 45871.56, 4128.44), None, None, None, False),
        (b('26310000000000000008', BING, 'D地产开发有限公司', '2026-02-27', 141509.43, 8490.57), None, None, None, False),
        (b('26310000000000000009', YI, 'B置业有限公司', '2026-03-05', -9708.74, -291.26, kind='数电发票（增值税专用发票）'), None,
         None, None, False),
        (b('26310000000000000010', YI, 'C城投', '2026-03-12', 145631.07, 4368.93, status='作废'), None, None, None, False),
        (b('26310000000000000011', JIA, 'A集团有限公司', '2025-09-25', 9174.31, 825.69), None, None, '前滩项目', False),
        (b('26310000000000000012', JIA, '某个体户', '2026-03-18', 1886.79, 113.21), None, None, None, False),
        (b('26310000000000000013', '别人的公司', 'A集团有限公司', '2026-03-18', 943.40, 56.60), None, None, None, False),
        (b('26310000000000000014', JIA, 'A集团有限公司', '2026-03-28', 9174.31, 825.69), None, None, None, False),
        ([], None, None, None, False),
        (['（再贴一次同一块：重复的不算）'], None, None, None, False),
        (BASIC_HDR, None, None, None, False),
        (b('26310000000000000006', JIA, 'A集团有限公司', '2026-01-26', 110091.74, 9908.26), None, None, '前滩项目', False),
        ([], None, None, None, False),
        (DETAIL_HDR, None, None, None, False),
        (detail('26310000000000000007', JIA, 'B置业有限公司', '2026-02-26', '装饰工程', 45871.56, '9%', 4128.44), None, None, None,
         False),
        (detail('26310000000000000015', BING, 'D地产开发有限公司', '2026-03-20', '幕墙材料', 18867.92, '6%', 1132.08), None, None, None,
         False),
        (detail('26310000000000000015', BING, 'D地产开发有限公司', '2026-03-20', '幕墙安装', 9433.96, '6%', 566.04), None, None, None,
         False),
        (detail('26310000000000000016', YI, '桐乡C城投', '2026-03-22', '装饰工程', '1,941.75', '3%', '58.25'), None, None, None,
         False),
        (detail('26310000000000000017', YI, 'B置业有限公司', '2026-03-25', '设计费', 2912.62, '3%', 87.38), None, '甲建设', None,
         True),
    ]
    if clean:
        rows = [r for r in rows if not r[4]]
    return rows


def jx_rows(clean):
    rows = [(BASIC_HDR, None, None, None, False)]
    b = lambda *a, **k: basic(*a, **k)
    rows += [
        (b('26320000000000000001', '甲材料有限公司', JIA, '2025-10-20', 132743.36, 17256.64), None, None, None, False),
        (b('26320000000000000002', '甲材料有限公司', JIA, '2025-11-20', 79646.02, 10353.98), None, None, None, False),
        (b('26320000000000000003', '示范建筑设计研究院', JIA, '2025-12-18', 28301.89, 1698.11, kind='数电发票（普通发票）'), None, None,
         None, False),
        (b('26320000000000000004', '乙劳务分包有限公司', YI, '2026-01-22', 116504.85, 3495.15), None, None, '桐乡项目', False),
        (b('26320000000000000005', '佛山丙五金制品有限公司', BING, '2026-02-12', 15929.20, 2070.80), None, None, None, False),
        (b('26320000000000000006', '没登记的供应商', JIA, '2026-02-26', 5309.73, 690.27), None, None, None, False),
        (b('26320000000000000007', '甲材料有限公司', JIA, '2026-03-06', -7079.65, -920.35), None, None, None, False),
        (b('26320000000000000008', '甲材料有限公司', '不是我们的公司', '2026-03-07', 884.96, 115.04), None, '甲建设', None, False),
        (b('26320000000000000009', '甲材料有限公司', JIA, '2026-03-08', 1000, 130, status='已作废'), None, None, None, False),
        (b('26320000000000000002', '甲材料有限公司', JIA, '2025-11-20', 79646.02, 10353.98), None, None, None, False),
        (b('26320000000000000010', '没登记的供应商', JIA, '2026-03-09', 884.96, 115.04), '甲材料', None, '燕子矶项目', False),
    ]
    if clean:
        rows = [r for r in rows if not r[4]]
    return rows


VIEWS = [
    dict(name='2025年12月 合计、项目明细看前滩', year=2025, month=12, co=None, pj='前滩项目', taxmode='实缴'),
    dict(name='2026年2月 乙装饰、估算口径、项目明细看桐乡', year=2026, month=2, co='乙装饰', pj='桐乡项目', taxmode='估算'),
    dict(name='首页空着（＝2026年3月）、合计', year=None, month=None, co=None, pj=None, taxmode='实缴'),
]


def make(clean=False):
    keep = (lambda x: not x[-1]) if clean else (lambda x: True)
    keepd = (lambda x: not x['bad']) if clean else (lambda x: True)
    return dict(
        settings=dict(open=OPEN, basis='产值', taxmode='实缴', title=TITLE),
        companies=[x for x in COMPANIES if not (clean and x[-1])],
        units=[x for x in UNITS if keep(x)],
        projects=[x for x in PROJECTS if keep(x)],
        contracts=[x for x in CONTRACTS if keepd(x)],
        cz=[x for x in CZ_ROWS if keep(x)],
        cb=[x for x in CB_ROWS if keep(x)],
        tz=[x for x in TZ_ROWS if keep(x)],
        qw=[x for x in QW_ROWS if keep(x)],
        qy=[x for x in QY_ROWS if keep(x)],
        accounts=[x for x in ACCOUNTS if keep(x)],
        cats=[x for x in EXTRA_CATS if keep(x)],
        fj=[x for x in FJ_ROWS if keepd(x)],
        xx=xx_rows(clean),
        jx=jx_rows(clean),
    )


def _v(x):
    return dt.datetime(x.year, x.month, x.day) if isinstance(x, dt.date) and not isinstance(x, dt.datetime) else x


def fill(wb, D):
    """writes the sheets of D that this workbook has (book 1, book 2 or the merged copy)"""
    if CS in wb.sheetnames:
        fill_con(wb, D)
    if FJ in wb.sheetnames:
        fill_fund(wb, D)


def fill_con(wb, D):
    S = D['settings']
    ws = wb[CS]
    ws[f'{SET_V}{SETr["open"]}'] = _v(S['open'])
    ws[f'{SET_V}{SETr["basis"]}'] = S['basis']
    ws[f'{SET_V}{SETr["taxmode"]}'] = S['taxmode']
    ws[f'{SET_V}{SETr["title"]}'] = S['title']
    for i, c in enumerate(D['companies']):
        r = CO0 + i
        for k, v in zip(('short', 'full', 'payer', 'rate', 'fj', 'yh', 'yhh', 'sd'), c[:8]):
            ws[f'{COc[k]}{r}'] = v
    ws = wb[UN]
    for i, u in enumerate(D['units']):
        r = UN0 + i
        for k, v in zip(('name', 'full', 'type', 'own', 'dpj', 'note'), u[:6]):
            ws[f'{UNc[k]}{r}'] = v
    ws = wb[PJ]
    for i, p in enumerate(D['projects']):
        r = PJ0 + i
        for k, v in zip(('name', 'co', 'mgr', 'addr', 'start', 'done', 'state', 'note'), p[:8]):
            ws[f'{PJc[k]}{r}'] = _v(v)
    ws = wb[HT]
    for i, h in enumerate(D['contracts']):
        r = HT0 + i
        for k in HT_INPUT:
            v = h.get(k)
            if v is None and k in ('co', 'rate', 'basis', 'qamt'):
                continue                      # leave the light-green default formula
            ws[f'{HTc[k]}{r}'] = _v(v)
    ws = wb[CZ]
    for i, x in enumerate(D['cz']):
        r = CZ0 + i
        for k, v in zip(('date', 'pj', 'party', 'no', 'amt', 'note'), x[:6]):
            ws[f'{CZc[k]}{r}'] = _v(v)
    ws = wb[CB]
    for i, x in enumerate(D['cb']):
        r = CB0 + i
        for k, v in zip(('date', 'pj', 'party', 'co', 'cc', 'amt', 'inv', 'memo'), x[:8]):
            if k == 'co' and v is None:
                continue
            ws[f'{CBc[k]}{r}'] = _v(v)
    ws = wb[TZ]
    for i, x in enumerate(D['tz']):
        r = TZ0 + i
        for k, v in zip(('date', 'kind', 'pj', 'party', 'no', 'unit', 'co', 'to', 'amt', 'memo'), x[:10]):
            if k == 'co' and v is None:
                continue
            ws[f'{TZc[k]}{r}'] = _v(v)
    ws = wb[QW]
    for i, x in enumerate(D['qw']):
        r = QW0 + i
        for k, v in zip(('co', 'unit', 'ap', 'ow', 'note'), x[:5]):
            ws[f'{QWc[k]}{r}'] = v
    ws = wb[QY]
    for i, x in enumerate(D['qy']):
        r = QY0 + i
        for k, v in zip(('co', 'item', 'amt', 'note'), x[:4]):
            ws[f'{QYc[k]}{r}'] = v
    for sheet, rows, r0 in ((XX, D['xx'], XX0), (JX, D['jx'], JX0)):
        ws = wb[sheet]
        for i, (cells, pick, copick, pjpick, _b) in enumerate(rows):
            r = r0 + i
            for j, v in enumerate(cells):
                if v is not None:
                    ws.cell(r, j + 1, v)
            if pick:
                ws[f'{FPc["pick"]}{r}'] = pick
            if copick:
                ws[f'{FPc["copick"]}{r}'] = copick
            if pjpick:
                ws[f'{FPc["pjpick"]}{r}'] = pjpick


def fill_fund(wb, D):
    ws = wb[FS]
    for i, a in enumerate(D['accounts']):
        r = ACC0 + i
        for k, v in zip(('name', 'co', 'type', 'open', 'bank', 'state', 'note'), a[:7]):
            ws[f'{ACCc[k]}{r}'] = v
    from presets97 import CATEGORIES
    for i, c in enumerate(D['cats']):
        r = CAT0 + len(CATEGORIES) + i
        for k, v in zip(('name', 'type', 'line', 'cf', 'note'), c[:5]):
            ws[f'{CATc[k]}{r}'] = v if v != '' else None
    ws = wb[FJ]
    for i, x in enumerate(D['fj']):
        r = FJ0 + i
        for k in FJ_INPUT:
            v = x.get(k)
            if v is not None:
                ws[f'{FJc[k]}{r}'] = _v(v)


def fill_view(wb, view):
    if HOME in wb.sheetnames:
        ws = wb[HOME]
        ws['B4'] = view['year']
        ws['D4'] = view['month']
        ws['F4'] = view['co']
        wb[XMM]['B3'] = view['pj']
    if CS in wb.sheetnames:
        wb[CS][f'{SET_V}{SETr["taxmode"]}'] = view['taxmode']
