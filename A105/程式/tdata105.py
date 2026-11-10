"""Made-up books for test105.py (and the 示范 pair): a CSO (一般纳税人) that opened its books on 2025-10-01, entry 截止日期
2026-03-31. Five 委托方 (药企), five 供应商, five 员工, six 产品, six 服务合同 (one started before 开账 with 开账时未收, two for the same
委托方, a 固定月费 contract whose fee changes, one 按活动 + 按金额比例, one that has not started), 费率表 rows by product / region /
effective date, 流向 for six months (default and typed 合同号, a typed 服务费, a product without a rate, one before 开账), 服务费结算
(待确认 / 已确认 / 有异议 / 作废 and redone, 调整, typed 确认金额 and 结算单号), 推广活动 with and without their papers, 成本登记,
资金台帐 (收款 by 合同号 / 结算单号 / none, refunds, payments, direct costs with 合同号 / 活动编号 / 供应商, wages, social security,
VAT, income tax, interest, subsidy, shareholders, loans, deposits, staff advances, internal transfers, the owner's own card),
佣金提成, 工资表 and the 电子税务局 exports pasted as they are; plus rows typed wrong (hint = the tip they must show)."""
import datetime as dt
from layout105 import *
from presets105 import ACCOUNTS as PRE_ACC, CATS as PRE_CATS, ACTIVITY_TYPES as PRE_AT

D = dt.date
OPEN = D(2025, 10, 1)
ASOF = D(2026, 3, 31)
TITLE = '示范医药咨询（假资料）'
CLEAN = False

SETTINGS = dict(name=TITLE, open=OPEN, asof=ASOF, ttype='一般纳税人', rate=None, sur=None, term=3, warn=30, cap0=500000, wage0=20000,
                wh0=5000, tax0=8000, or0=10000, op0=0, loan0=0, contact='李会计 138-0000-0000',
                bank='示范医药咨询有限公司 某银行某支行 6222 0000 0000 0001')
ACC_OPEN = {'基本户': 300000, '一般户': 50000, '老板私户': -20000, '现金': 5000, '微信': 8000}
ACC_NO = {'基本户': '6222 0000 0000 0001', '一般户': '6222 0000 0000 0002'}
EXTRA_CATS = [('其他往来', '往来', None, '没选报表项目（测试用）')]          # only when not CLEAN
REGIONS = [('华东区', None), ('华南区', None), ('西南区', None)]

CUS = [  # name, 开票名称, 要发票, 账期, 期初应收, 期初未开票, 联系人
    ('甲药业', '甲药业股份有限公司', None, 2, 120000, 50000, '甲经理'),          # HT-2401 开账时欠 80,000、票还差 30,000
    ('乙制药', '乙制药有限公司', None, None, None, None, None),
    ('丙生物', '丙生物科技有限公司', '否', None, None, None, None),              # 不要发票
    ('丁医药', None, None, 1, 15000, None, '丁总'),                               # 发票购方「丁医药集团有限公司」靠全称里有简称对上
    ('戊药厂', '戊药厂有限公司', None, None, None, None, None),                   # 没有往来
]
SUP = [  # name, 开票名称, 类型, 要发票, 账期, 期初应付, 期初未收票, 联系人
    ('推广商A', '某市推广商A医药咨询服务部', '个体户', None, 1, 30000, 10000, None),
    ('平台B', 'B灵活用工科技有限公司', '灵活用工平台', None, None, None, None, None),
    ('会务酒店C', '某某会务酒店有限公司', '会务酒店', None, None, None, None, '前台'),
    ('调研公司D', '某某市场调研有限公司', '推广服务商', None, 2, None, None, None),
    ('航空E', None, '差旅', '否', None, None, None, None),
]
EMP = [  # 姓名, 部门, 工资计入, 状态, 入职, 离职, 基本工资
    ('张代表', '华东区医药代表', '营业成本', None, D(2024, 3, 1), None, 6000),
    ('李代表', '华南区医药代表', '营业成本', None, D(2025, 2, 1), None, 5500),
    ('王经理', '销售部', '销售费用', None, D(2023, 6, 1), None, 9000),
    ('赵会计', '财务', '管理费用', None, D(2023, 6, 1), None, 7000),
    ('钱助理', '办公室', None, None, D(2026, 1, 5), None, 4000),                # 工资计入没选：按管理费用（注意）
]
PROD = [  # 产品名称, 规格, 单位, 委托方
    ('甲药片A', '10mg×24片', '盒', '甲药业'), ('甲胶囊B', '0.25g×36粒', '盒', '甲药业'), ('乙注射液C', '2ml', '支', '乙制药'),
    ('乙片F', '5mg×14片', '盒', '乙制药'), ('丙颗粒D', '10g×9袋', '盒', '丙生物'), ('丁口服液E', '10ml×10支', '盒', '丁医药'),
]

HT_ROWS = [
    dict(no='HT-2401', cus='甲药业', date=D(2024, 6, 20), start=D(2024, 7, 1), end=D(2026, 6, 30), region='华东区、华南区', prods='甲药片A、甲胶囊B',
         owner='张代表', oc=80000, oi=30000, note='开账时欠 9 月服务费 80,000'),
    dict(no='HT-2501', cus='乙制药', date=D(2025, 9, 25), start=D(2025, 10, 1), end=D(2026, 9, 30), region='华南区', prods='乙注射液C、乙片F',
         owner='李代表'),
    dict(no='HT-2502', cus='丙生物', date=D(2025, 10, 20), start=D(2025, 11, 1), end=D(2026, 10, 31), prods='丙颗粒D', owner='王经理',
         note='固定月费'),
    dict(no='HT-2503', cus='丁医药', date=D(2025, 11, 15), start=D(2025, 12, 1), end=D(2026, 4, 20), region='华南区', prods='丁口服液E',
         owner='李代表', rate=0.03, term=2, note='按活动＋按金额比例，税率 3%'),
    dict(no='HT-2601', cus='甲药业', date=D(2025, 12, 20), start=D(2026, 1, 1), end=D(2026, 12, 31), region='华东区', prods='甲药片A、甲胶囊B',
         owner='张代表', need='是'),
    dict(no='HT-2602', cus='乙制药', date=D(2026, 3, 1), start=D(2026, 5, 1), end=D(2027, 4, 30), prods='乙片F', note='还没开始'),
]
HT_BAD = [
    dict(no='HT-2501', cus='乙制药', start=D(2026, 1, 1), end=D(2026, 12, 31), hint='合同号重复'),
    dict(no='HT-2599', cus='不存在的药企', start=D(2026, 1, 1), end=D(2026, 12, 31), hint='委托方不在【委托方】表'),
    dict(no='HT-2598', cus='乙制药', start=D(2026, 3, 1), end=D(2026, 2, 1), hint='终止日早于起始日'),
]
FL_ROWS = [
    dict(con='HT-2401', prod='甲药片A', mode='按数量', price=10, note='全国'),
    dict(con='HT-2401', prod='甲药片A', region='华东区', mode='按数量', price=11.5, eff=D(2025, 12, 1), note='华东区 12 月起涨价'),
    dict(con='HT-2401', prod='甲胶囊B', mode='按金额比例', price=0.25),
    dict(con='HT-2401', prod='甲胶囊B', mode='按金额比例', price='28%', eff=D(2026, 2, 1)),
    dict(con='HT-2501', prod='乙注射液C', mode='按数量', price=15),
    dict(con='HT-2501', mode='按金额比例', price=20, note='别的产品按销售金额 20%'),
    dict(con='HT-2502', mode='固定月费', price=45000),
    dict(con='HT-2502', mode='固定月费', price=48000, eff=D(2026, 2, 1), note='2 月起调价'),
    dict(con='HT-2503', prod='丁口服液E', mode='按金额比例', price=0.3),
    dict(con='HT-2503', mode='按活动', atype='科室会', price=3000),
    dict(con='HT-2503', region='华南区', mode='按活动', atype='学术会议', price=12000),
    dict(con='HT-2601', prod='甲药片A', mode='按数量', price=11),
    dict(con='HT-2601', prod='甲胶囊B', mode='按金额比例', price=0.26),
    dict(con='HT-2602', prod='乙片F', mode='按数量', price=6),
]
FL_BAD = [
    dict(con='HT-2999', prod='甲药片A', mode='按数量', price=1, hint='合同号在【服务合同】里找不到'),
    dict(con='HT-2501', prod='乙注射液C', mode=None, price=1, hint='没选计费方式'),
    dict(con='HT-2501', prod='乙注射液C', mode='按数量', price=9, hint='上面已经有一行'),
    dict(con='HT-2503', mode='按活动', price=800, hint='按活动计费要选活动类型'),
]

MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]


def _flows():
    out = []
    for k, (y, m) in enumerate(MONTHS):
        d = D(y, m, 28)
        if (y, m) < (2026, 1):
            # 甲药业 has one contract on these days: 合同号 comes by itself
            out.append(dict(date=d, cus='甲药业', prod='甲药片A', region='华东区', tname='某市人民医院', ttype='医院', qty=2200 + 150 * k,
                            amt=77000 + 3000 * k, rep='张代表'))
            out.append(dict(date=d, cus='甲药业', prod='甲药片A', region='华南区', tname='某某大药房', ttype='药店', qty=900 + 20 * k,
                            amt=31500, rep='李代表'))
            out.append(dict(date=d, cus='甲药业', prod='甲胶囊B', region='华东区', tname='某市中医院', ttype='医院', qty=650, amt=39000 + 800 * k,
                            rep='张代表'))
        else:
            out.append(dict(date=d, cus='甲药业', con='HT-2601', prod='甲药片A', region='华东区', tname='某市人民医院', ttype='医院',
                            qty=2600 + 80 * k, amt=91000, rep='张代表'))
            out.append(dict(date=d, cus='甲药业', con='HT-2401', prod='甲胶囊B', region='华南区', tname='某某大药房', ttype='药店', qty=450,
                            amt=27000 + 300 * k, rep='李代表'))
            out.append(dict(date=d, cus='甲药业', con='HT-2601', prod='甲胶囊B', region='华东区', tname='某市中医院', ttype='医院', qty=520,
                            amt=31200, rep='张代表'))
        out.append(dict(date=D(y, m, 25), cus='乙制药', prod='乙注射液C', region='华南区', tname='某县人民医院', ttype='基层医疗', qty=1300 + 40 * k,
                        amt=65000, rep='李代表'))
        out.append(dict(date=D(y, m, 25), cus='乙制药', prod='乙片F', region='华南区', tname='某某连锁药店', ttype='药店', qty=500,
                        amt=8000 + 1000 * k, rep='李代表'))
        if (y, m) >= (2025, 12):
            out.append(dict(date=D(y, m, 20), cus='丁医药', prod='丁口服液E', region='华南区', tname='某某诊所', ttype='诊所', qty=300,
                            amt=21000 + 1500 * k, rep='李代表'))
        if (y, m) >= (2025, 11):
            out.append(dict(date=D(y, m, 15), cus='丙生物', prod='丙颗粒D', region='西南区', tname='某市妇幼保健院', ttype='医院', qty=800, amt=24000,
                            rep='王经理', note='固定月费的合同：流向只是记录'))
    out += [
        dict(date=D(2025, 9, 28), cus='乙制药', prod='乙注射液C', qty=100, amt=5000, hint='（开账以前的'),
        dict(date=D(2026, 2, 26), cus='乙制药', prod='乙注射液C', region='西南区', tname='某某医院', ttype='医院', qty=50, amt=2500, fee=380,
             note='药企说这批按 380 算', hint='注意：服务费手改过'),
        dict(date=D(2026, 3, 27), cus='丙生物', con='HT-2502', prod='甲药片A', qty=10, amt=350, hint='（固定月费的合同'),
        dict(date=D(2026, 3, 27), cus='丁医药', prod='甲药片A', qty=10, amt=350, hint='注意：【费率表】找不到'),
        dict(date=D(2026, 4, 25), cus='乙制药', prod='乙注射液C', region='华南区', tname='某县人民医院', ttype='基层医疗', qty=700, amt=35000,
             rep='李代表'),
        dict(date=D(2026, 4, 28), cus='甲药业', con='HT-2601', prod='甲药片A', region='华东区', tname='某市人民医院', ttype='医院', qty=1500,
             amt=52000, rep='张代表'),
    ]
    return out


LX_ROWS = _flows()
LX_BAD = [
    dict(date=D(2026, 1, 28), cus='甲药业', prod='甲药片A', qty=10, amt=100, hint='这家委托方这一天有几个合同'),
    dict(date=D(2026, 1, 28), cus='乙制药', con='HT-2401', prod='甲药片A', qty=10, amt=100, hint='合同是别的委托方的'),
    dict(date=D(2026, 1, 28), cus='乙制药', prod='不存在的药', qty=10, amt=100, hint='产品不在【产品】表'),
    dict(date='2026年1月28日', cus='乙制药', prod='乙片F', qty=10, amt=100, hint='日期不对'),
]


def _settle():
    out = [dict(con='HT-2401', month=D(2025, 9, 1), hint='（开账以前月份的')]
    for (y, m) in MONTHS:
        st = '已确认' if (y, m) <= (2026, 1) else None
        cd = D(y, m, 28) + dt.timedelta(days=10) if st else None
        row = dict(con='HT-2401', month=D(y, m, 1), status=st, cdate=cd)
        if (y, m) == (2026, 1):
            row.update(adj=-500, note='药企扣了 500（终端数量对不上）')
        if (y, m) == (2026, 2):
            row.update(amt=16000, status='已确认', cdate=D(2026, 3, 12), note='药企按 16,000 确认', hint='注意：确认金额≠计算金额＋调整')
        out.append(row)
        out.append(dict(con='HT-2501', month=D(y, m, 10), status='有异议' if (y, m) == (2026, 2) else ('已确认' if (y, m) <= (2026, 1) else None),
                        cdate=D(y, m, 28) + dt.timedelta(days=12) if (y, m) <= (2026, 1) else None,
                        hint='注意：有异议' if (y, m) == (2026, 2) else None))
        if (y, m) >= (2025, 11):
            row = dict(con='HT-2502', month=D(y, m, 1), status='已确认' if (y, m) <= (2026, 2) else None,
                       cdate=D(y, m, 28) + dt.timedelta(days=5) if (y, m) <= (2026, 2) else None)
            if (y, m) == (2026, 1):
                row['hint'] = '注意：这个合同这个月没有推广活动记录'
            out.append(row)
        if (y, m) >= (2025, 12):
            out.append(dict(con='HT-2503', month=D(y, m, 1), status='已确认' if (y, m) <= (2026, 2) else None,
                            cdate=D(y, m, 28) + dt.timedelta(days=6) if (y, m) <= (2026, 2) else None))
        if (y, m) in ((2026, 1), (2026, 2)):
            row = dict(con='HT-2601', month=D(y, m, 5), status='已确认', cdate=D(y, m + 1, 10))
            if m == 2:
                row['no'] = 'JS-甲-02'
            out.append(row)
    # a voided settlement and the one that replaces it
    out.append(dict(con='HT-2503', month=D(2026, 4, 1), status='作废', note='算错了，作废', hint='（作废的'))
    out.append(dict(con='HT-2503', month=D(2026, 4, 1), no='HT-2503-202604B', note='重新结算'))
    out.append(dict(con='HT-2501', month=D(2026, 4, 1)))
    return out


JS_ROWS = _settle()
JS_BAD = [
    dict(con='HT-2501', month=D(2026, 3, 15), hint='这个合同这个月上面已经有一行'),
    dict(con='HT-2999', month=D(2026, 3, 1), hint='合同号在【服务合同】里找不到'),
    dict(con='HT-2502', month=D(2026, 3, 1), no='HT-2502-202603X', status='已开票', hint='状态只选'),
]


def _acts():
    out = []
    n = 0
    full = dict(e1='有', e2='有', e3='有', e4='有')
    for k, (y, m) in enumerate(MONTHS):
        n += 1
        out.append(dict(no=f'HD{y % 100}{m:02d}-01', date=D(y, m, 12), con='HT-2401', prod='甲药片A', region='华东区', atype='学术会议',
                        topic='甲药片A 城市学术会', place='某市大酒店', people=60 + k, owner='张代表',
                        **(full if k % 2 == 0 else dict(e1='有', e2='有', e3=None, e4='有'))))
        out.append(dict(no=f'HD{y % 100}{m:02d}-02', date=D(y, m, 18), con='HT-2401' if (y, m) < (2026, 1) else 'HT-2601', prod='甲胶囊B',
                        region='华东区', atype='科室会', topic='心内科科室会', place='某市人民医院心内科', people=15, owner='张代表', **full))
        out.append(dict(no=None, date=D(y, m, 8), con='HT-2501', prod='乙注射液C', region='华南区', atype='拜访', topic='拜访药剂科',
                        place='某县人民医院', people=2, owner='李代表', e2='有', e3='有'))
        if (y, m) >= (2025, 11) and (y, m) != (2026, 1):
            out.append(dict(no=f'HD{y % 100}{m:02d}-03', date=D(y, m, 22), con='HT-2502', prod='丙颗粒D', region='西南区', atype='市场调研',
                            topic='丙颗粒D 处方调研', place='某市妇幼保健院', people=30, owner='王经理',
                            **(dict(e3='有', e4='有') if m != 3 else dict(e3='有'))))
        if (y, m) >= (2025, 12):
            out.append(dict(no=f'HD{y % 100}{m:02d}-04', date=D(y, m, 10), con='HT-2503', prod='丁口服液E', region='华南区', atype='科室会',
                            topic='儿科科室会', place='某某诊所', people=12, owner='李代表', **full))
            out.append(dict(no=f'HD{y % 100}{m:02d}-05', date=D(y, m, 16), con='HT-2503', prod='丁口服液E', region='西南区', atype='科室会',
                            topic='儿科科室会（西南）', place='某县医院', people=10, owner='李代表', e1='有', e2='有', e3='有'))
        if (y, m) in ((2026, 1), (2026, 3)):
            out.append(dict(no=f'HD{y % 100}{m:02d}-06', date=D(y, m, 26), con='HT-2503', prod='丁口服液E', region='华南区', atype='学术会议',
                            topic='丁口服液E 学术年会', place='某某会议中心', people=120, owner='李代表', **full))
    out += [
        dict(no='HD2512-07', date=D(2025, 12, 5), con='HT-2501', atype='培训', topic='药店店员培训', place='某某连锁药店', people=25, owner='李代表',
             e1='有', e2='有'),
        dict(no='HD2509-01', date=D(2025, 9, 20), con='HT-2401', atype='拜访', topic='开账前的拜访', hint='（开账以前的'),
        dict(no='HD2604-01', date=D(2026, 4, 9), con='HT-2503', prod='丁口服液E', region='华南区', atype='科室会', topic='四月科室会',
             place='某某诊所', people=10, owner='李代表', **full),
    ]
    return out


HD_ROWS = _acts()
HD_BAD = [
    dict(no='HD2601-01', date=D(2026, 1, 13), con='HT-2401', atype='拜访', topic='编号重复', hint='活动编号重复'),
    dict(no='HD2601-99', date=D(2026, 1, 14), con='HT-2401', atype='路演', topic='类型不对', hint='活动类型不在'),
    dict(no='HD2601-98', date=D(2026, 1, 15), con='HT-2999', atype='拜访', topic='合同写错', hint='合同号在【服务合同】里找不到'),
]


def _costs():
    out = []
    for k, (y, m) in enumerate(MONTHS):
        e = D(y, m, 28)
        out.append(dict(date=e, sup='推广商A', cat='推广服务费', con='HT-2401' if (y, m) < (2026, 1) else 'HT-2601',
                        memo=f'{m}月甲药业推广费', amt=9000 + 300 * k))
        out.append(dict(date=e, sup='平台B', cat='推广服务费', con='HT-2501', memo=f'{m}月乙制药推广（平台）', amt=7000 + 200 * k))
        out.append(dict(date=D(y, m, 12), sup='会务酒店C', cat='学术会议费', act=f'HD{y % 100}{m:02d}-01', memo='学术会场地餐费', amt=6000 + 100 * k))
        if (y, m) >= (2025, 11) and (y, m) != (2026, 1):
            out.append(dict(date=D(y, m, 23), sup='调研公司D', cat='市场调研费', act=f'HD{y % 100}{m:02d}-03', memo='调研费', amt=4000))
    out += [
        dict(date=D(2025, 12, 16), sup='会务酒店C', cat='学术会议费', act='HD2512-04', memo='科室会餐费', amt=1200),
        dict(date=D(2026, 1, 26), sup='会务酒店C', cat='学术会议费', act='HD2601-06', memo='学术年会会场', amt=18000),
        dict(date=D(2026, 3, 26), sup='会务酒店C', cat='学术会议费', act='HD2603-06', memo='学术年会会场', amt=20000, need='否',
             note='酒店说不开票'),
        dict(date=D(2026, 2, 10), sup='调研公司D', cat='专业服务费', memo='公司年报审计', amt=6000),
        dict(date=D(2026, 3, 5), sup='推广商A', cat='推广差旅费', memo='公共推广差旅', amt=1500, hint='注意：没填合同号'),
        dict(date=D(2026, 4, 20), sup='推广商A', cat='推广服务费', con='HT-2601', memo='4月甲药业推广费', amt=11000),
    ]
    return sorted(out, key=lambda r: r['date'])


CB_ROWS = _costs()
CB_BAD = [
    dict(date=D(2026, 2, 1), sup='不存在的推广商', cat='推广服务费', amt=100, hint='供应商不在【供应商】表'),
    dict(date=D(2026, 2, 2), sup='推广商A', cat='收委托方款', amt=100, hint='成本类别要选「成本」或「费用」类型的'),
    dict(date=D(2026, 2, 3), sup='会务酒店C', cat='学术会议费', act='HD9999', amt=100, hint='活动编号在【推广活动】里找不到'),
]


def z(date, memo, inc=None, out=None, acct=None, cus=None, sup=None, peer=None, act=None, hint=None, **kw):
    r = dict(date=date, memo=memo, inc=inc, out=out, acct=acct, cus=cus, sup=sup, peer=peer, act=act, hint=hint)
    r.update(kw)                       # cat / con typed over the light-green default
    return r


def _cash():
    out = [
        z(D(2025, 9, 30), '开账前收的', 1000, cus='乙制药', hint='（开账以前的'),
        z(D(2025, 10, 10), '收甲药业 9 月服务费', 80000, cus='甲药业', con='HT-2401'),
        z(D(2025, 10, 15), '付推广商A 期初欠款', out=30000, sup='推广商A'),
        z(D(2025, 10, 20), '收丁医药期初欠款', 15000, cus='丁医药', con=None),
        z(D(2025, 11, 20), '收乙制药 10 月', 6150, cus='乙制药', con='HT-2501-202510'),
        z(D(2025, 12, 15), '收甲药业', 40000, cus='甲药业', hint='注意：这家委托方有几个合同'),
        z(D(2025, 12, 18), '收丙生物 11 月固定费', 45000, cus='丙生物'),
        z(D(2026, 1, 12), '收甲药业 HT-2401 10～11 月', 90000, cus='甲药业', con='HT-2401'),
        z(D(2026, 1, 20), '收乙制药 11～12 月', 52000, cus='乙制药', con='HT-2501'),
        z(D(2026, 2, 5), '收丁医药 12 月', 13000, acct='一般户', cus='丁医药'),
        z(D(2026, 2, 25), '收丙生物 12～1 月', 90000, cus='丙生物', con='HT-2502'),
        z(D(2026, 3, 26), '收丙生物 2 月', 48000, acct='一般户', cus='丙生物'),
        z(D(2026, 3, 10), '收甲药业 HT-2601', 60000, cus='甲药业', con='JS-甲-02'),
        z(D(2026, 3, 20), '退乙制药多收的', out=500, cus='乙制药', con='HT-2501'),
        z(D(2026, 3, 25), '收乙制药', 30000, cus='乙制药', con='HT-2501'),
        z(D(2026, 4, 10), '收甲药业（4 月）', 25000, cus='甲药业', con='HT-2401'),
        z(D(2025, 11, 5), '付推广商A 10 月推广费', out=9000, sup='推广商A'),
        z(D(2025, 12, 5), '付平台B', out=14000, sup='平台B'),
        z(D(2026, 1, 8), '付会务酒店C', out=12000, sup='会务酒店C'),
        z(D(2026, 2, 8), '付推广商A', out=19000, sup='推广商A'),
        z(D(2026, 3, 8), '付调研公司D', out=8000, sup='调研公司D'),
        z(D(2026, 3, 18), '平台B退回多收的', 300, sup='平台B'),
        z(D(2025, 11, 25), '科室会场地（直接付）', out=800, acct='现金', cat='学术会议费', act='HD2511-02'),
        z(D(2026, 1, 19), '乙制药推广差旅', out=1200, acct='微信', cat='推广差旅费', con='HT-2501'),
        z(D(2026, 2, 19), '甲药业推广物料', out=2600, cat='推广物料费', sup='调研公司D', con='HT-2601'),
        z(D(2026, 3, 3), '调研问卷印刷（直接付，公共）', out=900, cat='市场调研费', hint='注意：没填合同号'),
        z(D(2026, 1, 22), '机票（直接付，要不到票）', out=1500, cat='差旅交通', sup='航空E'),
        z(D(2026, 3, 13), '会务酒店C 茶歇（直接付）', out=600, cat='学术会议费', sup='会务酒店C', act='HD2603-01'),
        z(D(2025, 12, 31), '利息', 85, cat='利息收入'),
        z(D(2026, 3, 21), '利息', 92, cat='利息收入'),
        z(D(2026, 2, 28), '稳岗补贴', 3000, cat='政府补助'),
        z(D(2026, 1, 15), '交 12 月增值税及附加', out=12000, cat='增值税及附加'),
        z(D(2026, 1, 15), '交开账时欠的税', out=8000, cat='增值税及附加'),
        z(D(2026, 1, 16), '印花税', out=320, cat='印花税等'),
        z(D(2026, 1, 20), '预缴企业所得税', out=5000, cat='企业所得税'),
        z(D(2026, 3, 31), '罚款', out=200, cat='罚款滞纳金'),
        z(D(2025, 10, 31), '股东追加投资', 100000, cat='股东投入'),
        z(D(2025, 11, 30), '向股东借款', 50000, cat='借入款'),
        z(D(2026, 3, 30), '还股东借款', out=20000, cat='借入款'),
        z(D(2026, 1, 3), '银行贷款到账', 200000, acct='一般户', cat='银行贷款'),
        z(D(2026, 3, 3), '还贷款', out=50000, acct='一般户', cat='银行贷款'),
        z(D(2026, 3, 3), '贷款利息', out=900, acct='一般户', cat='银行手续费'),
        z(D(2025, 12, 1), '交投标保证金', out=10000, cat='押金保证金'),
        z(D(2026, 2, 3), '保证金退回', 10000, cat='押金保证金'),
        z(D(2026, 1, 9), '张代表借备用金', out=3000, acct='现金', cat='员工借支'),
        z(D(2026, 3, 9), '张代表还备用金', 1000, acct='现金', cat='员工借支'),
        z(D(2025, 12, 2), '提现', out=5000, peer='现金'),
        z(D(2026, 2, 2), '老板私户转公户', out=20000, acct='老板私户', peer='基本户'),
        z(D(2026, 1, 25), '老板私户付办公费', out=1800, acct='老板私户', cat='办公费'),
        z(D(2026, 2, 6), '老板私户收的服务费（后来转公户）', 6000, acct='老板私户', cus='乙制药', con='HT-2501'),
    ]
    for y, m in MONTHS:
        e = D(y, m, 28)
        pm = (y, m - 1) if m > 1 else (y - 1, 12)
        out.append(z(D(y, m, 10), f'发 {pm[1]} 月工资', out=20000 if m == 10 else (32600 if (y, m) < (2026, 2) else 36400), cat='发工资'))
        out.append(z(D(y, m, 15), f'交 {pm[1]} 月社保个税', out=5000 if m == 10 else (8930 if (y, m) < (2026, 2) else 10150),
                     cat='缴社保公积金个税'))
        out.append(z(D(y, m, 5), f'{m}月房租', out=6000, cat='房租水电'))
        out.append(z(e, f'{m}月手续费', out=35, cat='银行手续费'))
        if m % 2 == 0:
            out.append(z(D(y, m, 18), '业务招待', out=1500 + 10 * m, acct='微信', cat='业务招待费'))
    return sorted(out, key=lambda r: r['date'])      # a cash book is kept in date order (the running balance reads naturally)


ZJ_ROWS = _cash()
ZJ_BAD = [
    z(D(2026, 1, 10), '收付都填了', 100, 100, cus='乙制药', hint='一行只填收入或支出一边'),
    z(D(2026, 1, 11), '没分类', out=50, hint='收支类别没选'),
    z(D(2026, 1, 12), '委托方写错', 100, cus='乙制药公司', hint='委托方不在【委托方】表'),
    z(D(2026, 1, 13), '转给自己', out=100, acct='现金', peer='现金', hint='对方账户不对'),
    z(D(2026, 1, 14), '合同是别家的', 100, cus='乙制药', con='HT-2401', hint='合同号是别的委托方的'),
    z(D(2026, 1, 15), '往来没选项目', out=300, cat='其他往来', hint='往来类别没选报表项目'),
]

TC_ROWS = []
for _y, _m in MONTHS:
    TC_ROWS.append(dict(month=D(_y, _m, 1), emp='张代表', con='HT-2401' if (_y, _m) < (2026, 1) else 'HT-2601', rate=0.02))
    TC_ROWS.append(dict(month=D(_y, _m, 1), emp='李代表', con='HT-2501', rate=2.5))
TC_ROWS += [
    dict(month=D(2026, 2, 1), emp='王经理', amt=1200, note='季度奖励提成', hint='注意：没填合同号'),
    dict(month=D(2025, 12, 1), emp='钱助理', con='HT-2503', rate=0.01, hint='（这个月【工资表】没有他'),
    dict(month=D(2026, 3, 1), emp='李代表', con='HT-2503', base=30000, rate=0.02),
    dict(month=D(2026, 4, 1), emp='张代表', con='HT-2601', amt=600),
]
TC_BAD = [dict(month=D(2026, 1, 1), emp='孙代表', con='HT-2401', rate=0.01, hint='员工不在【员工】表')]

GZ_ROWS = []
for _k, (_y, _m) in enumerate(MONTHS):
    for _e, (_perf, _soc, _tax) in (('张代表', (1500, 650, 45)), ('李代表', (1200, 600, 30)), ('王经理', (2000, 950, 210)),
                                     ('赵会计', (500, 750, 90))):
        GZ_ROWS.append(dict(month=D(_y, _m, 28), emp=_e, perf=_perf + 50 * _k, allow=300, soc_p=_soc, tax=_tax, soc_c=round(_soc * 1.9, 2)))
    if (_y, _m) >= (2026, 1):
        GZ_ROWS.append(dict(month=D(_y, _m, 28), emp='钱助理', allow=200, soc_p=420, tax=0, soc_c=800, **({'base': 3600} if _m == 1 else {})))
GZ_ROWS.append(dict(month=D(2026, 4, 28), emp='张代表', perf=1600, allow=300, soc_p=650, tax=45, soc_c=1235))
GZ_BAD = [dict(month=D(2026, 2, 1), emp='张代表', perf=100, hint='这个人这个月上面已经有一行')]

# ---- invoices: (cells A.., pick, ref / ded, hint); ref=None → the light-green default stays
BASIC = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额', '税额', '价税合计',
         '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
DETAIL = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '税收分类编码', '特定业务类型',
          '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票',
          '发票风险等级', '开票人', '备注']
ZP, PP = '数电发票（增值税专用发票）', '数电发票（普通发票）'
OURS = '示范医药咨询有限公司'


def b_row(n, no, sell, buy, date, amt, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, amt, tax, round(amt + tax, 2), '电子发票服务平台',
            kind, status, '是' if amt >= 0 else '否', '正常', '张会计', None]


def d_row(n, no, sell, buy, date, goods, amt, rate, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, '304', None, goods, None, '项', 1, amt, amt, rate,
            tax, round(amt + tax, 2), '电子发票服务平台', kind, status, '是', '正常', '张会计', None]


def inv(cells, pick=None, ref=None, ded=None, hint=None):
    return dict(cells=cells, pick=pick, ref=ref, ded=ded, hint=hint)


XX_ROWS = [
    inv(['全量发票查询（开具发票）导出']),
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '26310000000000000101', OURS, '甲药业股份有限公司', '2025-11-05 10:00:00', 30188.68, 1811.32), ref='HT-2401'),
    inv(b_row(2, '26310000000000000102', OURS, '甲药业股份有限公司', '2026-01-10 10:00:00', 33962.26, 2037.74), ref='HT-2401'),
    inv(b_row(3, '26310000000000000103', OURS, '乙制药有限公司', '2025-11-30 09:00:00', 5801.89, 348.11), ref='HT-2501-202510'),
    inv(b_row(4, '26310000000000000104', OURS, '乙制药有限公司', '2026-02-05 09:00:00', 11320.75, 679.25), ref='HT-2501'),
    inv(b_row(5, '26310000000000000105', OURS, '丁医药集团有限公司', '2026-01-08 15:00:00', 7766.99, 233.01, PP)),
    inv(b_row(6, '26310000000000000106', OURS, '乙制药有限公司', '2026-02-06 09:00:00', 1000, 60, PP, '已作废'), ref='HT-2501', hint='（作废的票'),
    inv(b_row(7, '26310000000000000107', OURS, '乙制药有限公司', '2026-03-01 09:00:00', -943.4, -56.6), ref='HT-2501'),
    inv(b_row(8, '26310000000000000108', OURS, '甲药业股份有限公司', '2025-09-20 09:00:00', 18867.92, 1132.08), ref=None, hint='（开账以前开的票'),
    inv(b_row(9, '26310000000000000109', OURS, '甲药业（集团）', '2026-03-15 11:00:00', 8490.57, 509.43), pick='甲药业', ref='JS-甲-02'),
    inv(b_row(10, '26310000000000000102', OURS, '甲药业股份有限公司', '2026-01-10 10:00:00', 33962.26, 2037.74), ref='HT-2401', hint='（重复贴的'),
    inv(b_row(11, '26310000000000000110', OURS, '丙生物科技有限公司', '2026-02-20 10:00:00', 18867.92, 1132.08, PP), hint='注意：这家在【委托方】表设的是不要发票'),
]
XX_DETAIL = [
    inv([None]),
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '26310000000000000101', OURS, '甲药业股份有限公司', '2025-11-05 10:00:00', '*现代服务*推广服务费', 30188.68, '6%', 1811.32),
        ref='HT-2401', hint='（这张票的基础信息已经贴了'),
    inv(d_row(2, '26310000000000000111', OURS, '丁医药集团有限公司', '2026-03-05 09:00:00', '*现代服务*推广服务费', 9708.74, '3%', 291.26)),
    inv(d_row(3, '26310000000000000111', OURS, '丁医药集团有限公司', '2026-03-05 09:00:00', '*现代服务*会议服务', 1941.75, '3%', 58.25)),
    inv(d_row(4, '26310000000000000112', OURS, '乙制药有限公司', '2026-04-08 09:00:00', '*现代服务*推广服务费', 5000, '6%', 300), ref='HT-2501'),
]
XX_BAD = [
    inv(b_row(12, '26310000000000000113', OURS, '某某不认识的药企', '2026-02-20 10:00:00', 943.4, 56.6, PP), hint='购方名称对不上委托方'),
    inv(b_row(13, '26310000000000000114', OURS, '乙制药有限公司', '2026-02-21 10:00:00', 943.4, 56.6, PP), ref='HT-2401',
        hint='对应合同是别的委托方的'),
]
JX_ROWS = [
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '26440000000000000201', '某市推广商A医药咨询服务部', OURS, '2025-11-06 10:00:00', 8490.57, 509.43)),
    inv(b_row(2, '26440000000000000202', '某市推广商A医药咨询服务部', OURS, '2026-02-09 10:00:00', 17924.53, 1075.47)),
    inv(b_row(3, '26440000000000000203', 'B灵活用工科技有限公司', OURS, '2025-12-06 10:00:00', 13592.23, 407.77, PP)),
    inv(b_row(4, '26440000000000000204', '某某会务酒店有限公司', OURS, '2026-01-09 10:00:00', 11320.75, 679.25)),
    inv(b_row(5, '26440000000000000205', '某某市场调研有限公司', OURS, '2026-03-09 10:00:00', 7547.17, 452.83), ded='否',
        hint=None),
    inv(b_row(6, '26440000000000000206', '某某会务酒店有限公司', OURS, '2025-09-26 10:00:00', 1000, 60), hint='（开账以前开的票'),
    inv(b_row(8, '26440000000000000210', 'B灵活用工科技有限公司', OURS, '2026-03-02 10:00:00', 4854.37, 145.63, PP), ded='是',
        hint='SMALL_DED'),
]
JX_DETAIL = [
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '26440000000000000207', '航空E', OURS, '2026-01-22 10:00:00', '*运输服务*客运服务', 1376.15, '9%', 123.85, PP),
        hint='注意：这家在【供应商】表设的是不要发票'),
    inv(d_row(2, '26440000000000000208', '某某会务酒店有限公司', OURS, '2026-03-14 10:00:00', '*餐饮服务*茶歇', 566.04, '6%', 33.96)),
]
JX_BAD = [
    inv(b_row(7, '26440000000000000209', '不认识的公司', OURS, '2026-02-01 10:00:00', 100, 13), hint='销方名称对不上供应商'),
]


def data():
    bad = lambda lst: [] if CLEAN else lst
    small = SETTINGS['ttype'] != '一般纳税人'
    for r in JX_ROWS:              # typed 是 on a 普票: deductible for a 一般纳税人, not for a 小规模纳税人 (注意)
        if r['hint'] in ('SMALL_DED', '注意：小规模纳税人的进项税不能抵扣') or r.get('small_ded'):
            r['small_ded'] = True
            r['hint'] = '注意：小规模纳税人的进项税不能抵扣' if small else None
    # 李代表's rate typed as 2.5 (read as 2.5%): the clean demo stores 0.025, which shows as 2.5% in the percent cell
    tc = [dict(t, rate=0.025) if CLEAN and t.get('rate') == 2.5 else t for t in TC_ROWS]
    return dict(ht=HT_ROWS + bad(HT_BAD), fl=FL_ROWS + bad(FL_BAD), lx=LX_ROWS + bad(LX_BAD), js=JS_ROWS + bad(JS_BAD),
                hd=HD_ROWS + bad(HD_BAD), cb=CB_ROWS + bad(CB_BAD), zj=ZJ_ROWS + bad(ZJ_BAD), tc=tc + bad(TC_BAD),
                gz=GZ_ROWS + bad(GZ_BAD), xx=XX_ROWS + bad(XX_BAD) + XX_DETAIL, jx=JX_ROWS + bad(JX_BAD) + JX_DETAIL,
                cats=PRE_CATS + bad(EXTRA_CATS))


# ============================================================================= write them into the entry book
def fill(wb):
    d = data()
    jc = wb[JC]
    for k, row in SET.items():
        if k in SETTINGS:
            jc[f'B{row}'] = SETTINGS[k]
    for i, a in enumerate(PRE_ACC):
        jc[f'{ACCc["open"]}{ACC0 + i}'] = ACC_OPEN.get(a[0])
        jc[f'{ACCc["no"]}{ACC0 + i}'] = ACC_NO.get(a[0])
    for i, c in enumerate(d['cats']):
        for k, v in zip(['name', 'type', 'item', 'note'], c):
            jc[f'{CATc[k]}{CAT0 + i}'] = v
    for i, (nm_, note_) in enumerate(REGIONS):
        jc[f'{RGc["name"]}{RG0 + i}'] = nm_
        jc[f'{RGc["note"]}{RG0 + i}'] = note_

    def rows(sh, C, lst, keys):
        ws = wb[sh]
        for i, r in enumerate(lst):
            for k, v in zip(keys, r):
                ws[f'{C[k]}{R0 + i}'] = v
    rows(KH, KHc, CUS, ['name', 'inv_name', 'need', 'term', 'open', 'inv0', 'contact'])
    rows(GY, GYc, SUP, ['name', 'inv_name', 'type', 'need', 'term', 'open', 'inv0', 'contact'])
    rows(YG, YGc, EMP, ['name', 'dept', 'line', 'state', 'start', 'end', 'base'])
    rows(CP, CPc, PROD, ['name', 'spec', 'unit', 'cus'])

    def put(sh, C, lst, keys):
        ws = wb[sh]
        for i, r in enumerate(lst):
            for k in keys:
                if k in r:
                    ws[f'{C[k]}{R0 + i}'] = r[k]
    put(HT, HTc, d['ht'], HT_INPUT + HT_CALC)
    put(FL, FLc, d['fl'], FL_INPUT)
    put(LX, LXc, d['lx'], LX_INPUT + LX_CALC)
    put(JS, JSc, d['js'], JS_INPUT + JS_CALC)
    put(HD, HDc, d['hd'], HD_INPUT)
    put(CB, CBc, d['cb'], CB_INPUT + CB_CALC)
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ZJ_CALC)
    put(TC, TCc, d['tc'], TC_INPUT + TC_CALC)
    put(GZ, GZc, d['gz'], GZ_INPUT + GZ_CALC)
    for sh, C, lst in ((XX, XXc, d['xx']), (JX, JXc, d['jx'])):
        ws = wb[sh]
        for i, r in enumerate(lst):
            x = R0 + i
            for j, v in enumerate(r['cells']):
                ws.cell(x, 1 + j, v)
            if r['pick']:
                ws[f'{C["pick"]}{x}'] = r['pick']
            if sh == XX and r['ref'] is not None:
                ws[f'{C["ref"]}{x}'] = r['ref'] or None
            if sh == JX and r['ded'] is not None:
                ws[f'{C["ded"]}{x}'] = r['ded']


# ---- the 首页 looks the test checks (and the selections on the two statements)
VIEWS = [
    dict(label='首页空着（2026年3月）', year=None, month=None, kh=None, kh0=None, kh1=None, gy=None, gy0=None, gy1=None),
    dict(label='2025年12月', year=2025, month=12, kh='乙制药', kh0=None, kh1=None, gy='会务酒店C', gy0=D(2025, 11, 1), gy1=D(2025, 12, 31)),
    dict(label='2026年4月', year=2026, month=4, kh='甲药业', kh0=D(2025, 10, 1), kh1=D(2026, 4, 30), gy='推广商A', gy0=None, gy1=None),
]
