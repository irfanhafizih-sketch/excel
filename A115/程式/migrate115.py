"""Put 陕西绿意达鑫's 2025-10～2026-11 history (extract115) into the three books. Only for the 2026-12-08 upload.
  录入本: 基础资料（公司、开账 2025-10-01）、往来单位、资金台帐（建行公户流水每一行，按对方户名和备注分类；当天冲回的四行一组不记）、
  购电登记（2026-04～11：5 月照账单逐项、其他月份只有她「支付电费情况」的合计和电量）、资产登记（设备、工程、设计安评、装修）、
  搬资料说明（第二张表）。
  订单本: 每个月的平台订单（4-5 月那张按结算时间拆开）、客户绑定（平台集团名称 → 银行收款单位）、24 把充电枪。
verify(src, d) compares the recalculated merged book with her figures."""
import datetime as dt
from openpyxl.comments import Comment
from layout115 import *
from common import *
from extract115 import MAY_BILL, PAYROLL, COMPANY, ACCOUNT_NO

D = dt.date
OPEN = D(2025, 10, 1)
WX = '微信小程序（财付通）'
GRID = '国网陕西省电力公司西安供电公司'
P_XYT = '靖边县鑫远特五金水暖经营部'
P_FY = '西安国际港务区富元电力金具经销处（个体工商户）'
P_DD = '陕西大地水利工程项目管理有限责任公司'
P_MZ = '富平县庄里试验区觅子村集体经济组织'
ALIAS = {'靖边县鑫远特五金经营部': P_XYT, '靖边县鑫远特五金水暧经营部': P_XYT, '西安国际港务区富元电力金具经销处': P_FY,
         '富平县庄里试验区觅子村股份经济合作社': P_MZ, '财付通支付科技有限公司': WX}

# ---------------------------------------------------------------- 往来单位：(名称, 类型, 备注)
CUSTOMERS = ['铜川中港智慧物流有限公司', '陕西迅捷帮众运输有限公司', '陕西鸿福畅安运输有限公司', '咸阳盛瑧源运输有限公司', '陕西嘉武祥恒工贸有限公司',
             '陕西中江凯盛建材有限公司', '陕西文琛蓉商贸有限公司', '铜川博芮祥宇商贸有限公司', '富平县晨宇顺畅建材销售有限公司',
             '陕西鸿茂晟德新能源有限公司', '铜川恒运盛达工贸有限公司', '韩城利隆工贸有限公司', '铜川鸿德恒通工贸有限公司', '富平县皓萃建材有限公司',
             '富平昌炽建材有限公司', '陕西渌沣运输有限公司', '陕西骏驰鼎运供应链管理有限公司', '陕西景恒筑邦建筑材料销售有限公司', '礼泉鹏辉商贸有限公司',
             '铜川市新区友皇运输经营部（个体工商户）', '铜川市新区泰汇运输经营部（个体工商户）', '铜川市耀州区固远驰骋建材经销部', '铜川远大商贸有限公司',
             '陕西德源筑通建筑材料销售有限公司', '陕西大利雄运输有限公司', '陕西德成广贸运输有限公司', '韩婷']
EQUIP = {'深圳市润诚达电力科技有限公司': '充电桩', '庆云锦祥电气设备有限公司': '变压器、箱变', P_XYT: '电缆（300#、150#）', P_FY: '电缆', '王志伟': '电缆（转账户名有误，都退回了）'}
BUILD = {'陕西姜山鑫晟建筑工程有限公司': '电力工程', '富平县凯泽恩建筑劳务工程有限公司': '场地土建（机械、钢筋、工程）', '富平县泰奥建材经销部（个体工商户）': '场地材料、沙石',
         '上海子韵新材料有限公司': '雨棚', '靖边县靖安杰室内住宅装修有限公司': '装修', '李永智': '钢材', P_DD: '桥梁施工监管（代付款）、施工保证金',
         '陕西西北国际技术有限公司': '安评报告、桥梁图纸设计', '陕西省桃曲坡水库灌溉管理局设计室': '设计'}
OTHER_SUPP = {P_MZ: '土地管理费（每年 5,115）', '富平安诚正代理记账有限公司': '代理记账'}
HOLDERS = {'王小青': '实收资本 100,000（股份款）；其他的钱照需求记其他应收款（记账科目 1221；她转进来的多，余额在贷方，资产负债表列在其他应付款）', '祁攀军': '实收资本 110,000（入股投资）；其他的钱记其他应收付往来款',
           '张治军': '投资款 31,631 第二天退回（实收资本 0）；180,000、67,269.70 记往来款（67,269.70 也退回了）'}
PERSONS = {'党振军': '2025-11-06 汇入 100,000 备注「变压器」，其他的没备注', '韩兴善': '2026-03-15 汇入 2,000（没备注）', '饶宗圆': '2026-04-08 汇入 12,077（没备注）'}
COMPANIES = {'陕西鑫能运达新能源有限公司': '公司借给它的（借款 640,000）'}
# 记账科目不按类型的（需求：王小青的往来款记其他应收款；借给鑫能运达的钱是其他应收款）
KM_OVERRIDE = {'王小青': '1221 其他应收款', '陕西鑫能运达新能源有限公司': '1221 其他应收款'}


def units():
    out = [(WX, '散客渠道', '平台微信支付：财付通次日转到公户（对方户名 财付通支付科技有限公司）'),
           (GRID, '供电局', '户号 6110002504333，交流 10kV（5 月电费账单）')]
    out += [(n, '车队客户', '收充电款' + ('（备注写「充电卡」）' if n == '韩婷' else '')) for n in CUSTOMERS]
    out += [(n, '设备商', t) for n, t in EQUIP.items()]
    out += [(n, '施工方', t) for n, t in BUILD.items()]
    out += [(n, '其他供应商', t) for n, t in OTHER_SUPP.items()]
    out += [(n, '股东', t) for n, t in HOLDERS.items()]
    out += [(n, '员工', '工资（工资名单）') for n in PAYROLL]
    out += [(n, '其他', t) for n, t in PERSONS.items()]
    out += [(n, '其他', t) for n, t in COMPANIES.items()]
    return out


# ---------------------------------------------------------------- 客户绑定：(平台集团名称, 银行收款单位, 备注)
SURE = '名称一样'
BINDS = [
    ('铜川中港智慧物流有限公司', '铜川中港智慧物流有限公司', SURE),
    ('陕西嘉武', '陕西嘉武祥恒工贸有限公司', '名称相近；7 月就有订单，公户 9-17 才有第一笔付款（前面的钱是谁付的要确认）'),
    ('陕西迅捷帮众运输有限公司', '陕西迅捷帮众运输有限公司', SURE),
    ('陕西鸿福畅安运输公司', '陕西鸿福畅安运输有限公司', '名称相近'),
    ('咸阳盛瑧源', '咸阳盛瑧源运输有限公司', '名称相近'),
    ('礼泉鹏辉商贸有限公司', '礼泉鹏辉商贸有限公司', SURE + '（它的订单大多是微信支付，钱算微信）'),
    ('渌沣3', '陕西渌沣运输有限公司', '名称相近；公户只收到渌沣 22,000（11 月），三个渌沣的集团消费 17.7 万，要确认是谁付的'),
    ('陕西渌沣运输2', '陕西渌沣运输有限公司', '名称相近'),
    ('陕西渌沣运输公司', '富平县皓萃建材有限公司', '请确认：按付款时间推的（皓萃 2026-05-06～08-12 每次 5,000 共 35,000，这个集团 05-07～08-21 消费 37,000）'),
    ('陕西中江凯盛建材有限公司', '陕西中江凯盛建材有限公司', SURE),
    ('陕西大利雄运输有限公司', '陕西大利雄运输有限公司', SURE + '；公户只收到 2,000，消费 10.4 万，要确认是谁付的'),
    ('富平县晨宇运输公司', '富平县晨宇顺畅建材销售有限公司', '名称相近（晨宇），第一笔付款 05-04＝第一笔订单'),
    ('上海鑫汽车运输有限公司', '铜川博芮祥宇商贸有限公司', '请确认：按付款时间推的（09-04 第一笔付款＝第一笔订单，累计付 80,700、消费 80,179）'),
    ('韩城利隆', '韩城利隆工贸有限公司', '名称相近'),
    ('韩城利隆2', '韩城利隆工贸有限公司', '名称相近'),
    ('富平昌炽建材有限公司', '富平昌炽建材有限公司', SURE),
    ('大同云联有限公司1', '陕西文琛蓉商贸有限公司', '请确认：按付款时间推的（08-02 第一笔付款＝第一笔订单，三个大同云联消费 77,923、付 86,000）'),
    ('大同云联有限公司2', '陕西文琛蓉商贸有限公司', '请确认：同上'),
    ('大同云联有限公司3', '陕西文琛蓉商贸有限公司', '请确认：同上'),
    ('铜川恒运盛达工贸有限公司', '铜川恒运盛达工贸有限公司', SURE),
    ('陕西骏驰鼎运供应管理有限公司', '陕西骏驰鼎运供应链管理有限公司', '名称相近'),
    ('陕西德成广贸运输有限公司', '陕西德成广贸运输有限公司', SURE),
    ('铜川市耀州区固运赵俊荣', '铜川市耀州区固远驰骋建材经销部', '名称相近（固运／固远），11-23 付款、11-24 起有订单'),
]
# 没绑定的集团（授信订单记待查）和可能的付款单位
UNBOUND = [('铜川鑫盛铭远', '6 月起，95,190', '可能是 陕西鸿茂晟德新能源（06-10 第一笔付款、共 60,000）'),
           ('上海严晟实业有限公司', '6 月起，86,226', ''), ('军信公贸', '10 月起，34,863', ''), ('上海山晓运输', '6 月起，17,188', '可能是 铜川鸿德恒通（06-15 第一笔付款、共 38,000）'),
           ('铜川永顺通', '6 月，10,000', ''), ('铜川宇泰泽通工贸有限公司', '11 月，8,000', '可能是 陕西德源筑通（11-10 付 3,000）或 铜川市新区友皇（共 8,000）'),
           ('陕西盛途恒运汽车销售有限公司', '10 月起，6,581', ''), ('上海淞旭有限公司', '11 月，4,283', ''), ('宋文强', '9 月起，3,955', '可能是 韩婷（09-17 充电卡 1,000）'),
           ('陕西鑫骏新能源科技有限公司', '11 月，3,822', ''), ('上海广续包装材料有限公司', '11 月，3,167', '可能是 铜川市新区泰汇（11-20 付 5,000）'),
           ('宋大鹏', '10 月起，3,143', ''), ('渭南鸿泰有限公司', '7 月起，1,910', ''), ('上海亿灿国际货运代理有限公司', '9 月起，1,297', ''),
           ('铜川市王益区鼎航货运', '10 月起，1,277', '可能是 铜川远大商贸（10-28 电卡 3,000）')]

# ---------------------------------------------------------------- 资产登记
ASSETS = [  # 编码, 名称, 类别, 数量, 供应商, 原值, 购入, 入账, 开始月份, 月数, 备注
    ('CD0001', '充电桩（12 台 24 枪，润诚达）', '充电设备', 12, '深圳市润诚达电力科技有限公司', 336000, D(2026, 3, 24), D(2026, 4, 30), None, None,
     '公户 2026-03-24 付 144,000、04-01 付 192,000；4 月底开始运营（第一笔订单 04-27），入账 04-30、5 月起折旧'),
    ('CD0002', '变压器、箱变（庆云锦祥）', '充电设备', 1, '庆云锦祥电气设备有限公司', 560000, D(2026, 3, 12), D(2026, 4, 30), None, None,
     '定金 50,000（03-12）、变压器款 500,000（03-26，王小青当天转进 600,000）、设备款 10,000（04-20）'),
    ('CD0003', '电缆 300#、150#（靖边县鑫远特）', '充电设备', 1, P_XYT, 123000, D(2026, 3, 12), D(2026, 4, 30), None, None,
     '20,000（03-12）＋90,000（03-21）＋13,000（03-22）；03-12 另有两笔户名错误退回、两笔当天冲回'),
    ('CD0004', '电力工程（姜山鑫晟）', '充电设备', 1, '陕西姜山鑫晟建筑工程有限公司', 170000, D(2025, 10, 20), D(2026, 4, 30), None, None,
     '工程款 102,000（2025-10-20）、68,000（2026-04-29「电力工程款以付清」）'),
    ('CD0005', '电缆（富元电力金具）', '充电设备', 1, P_FY, 3768, D(2026, 5, 12), D(2026, 5, 12), None, None,
     '05-12 付 3,768（同一天先转王志伟、富元电力金具经销处两次户名有误退回）'),
    ('CQ0001', '场地土建（凯泽恩：机械、钢筋、工程款）', '长期待摊费用', 1, '富平县凯泽恩建筑劳务工程有限公司', 193466, D(2025, 12, 3), D(2026, 4, 30),
     D(2026, 5, 1), 120, '40,000（2025-12-03）、38,285（02-06）、20,000（04-26）、5,181（05-09）、20,000（05-15）、30,000（05-28）、20,000（08-30）、'
     '20,000（09-30）；开业以后付的当作开业前的工程款（先记欠款）'),
    ('CQ0002', '钢材（李永智）', '长期待摊费用', 1, '李永智', 40000, D(2026, 3, 22), D(2026, 4, 30), D(2026, 5, 1), 120, '03-22 付「刚材款」40,000'),
    ('CQ0003', '雨棚（上海子韵）', '长期待摊费用', 1, '上海子韵新材料有限公司', 54000, D(2026, 4, 29), D(2026, 4, 30), D(2026, 5, 1), 120,
     '24,000（04-29 雨棚费用）＋10,000（05-12 雨崩款）＋10,000（05-26）＋10,000（07-09），后两笔摘要写「工资」'),
    ('CQ0004', '安评报告、桥梁图纸设计（陕西西北国际）', '长期待摊费用', 1, '陕西西北国际技术有限公司', 24000, D(2025, 12, 17), D(2026, 4, 30), D(2026, 5, 1), 120,
     '12,000（2025-12-17 代付款）＋12,000（2026-01-19 安评费用已结清）'),
    ('CQ0005', '设计费（桃曲坡水库灌溉管理局设计室）', '长期待摊费用', 1, '陕西省桃曲坡水库灌溉管理局设计室', 27000, D(2026, 3, 12), D(2026, 4, 30), D(2026, 5, 1),
     120, '03-12 付 27,000（前一笔转到「桃区坡」当天冲回）'),
    ('CQ0006', '桥梁施工监管等（大地水利，代付款）', '长期待摊费用', 1, P_DD, 150000, D(2026, 4, 13), D(2026, 4, 30), D(2026, 5, 1), 120,
     '04-13 付 150,000；同一天的施工保证金 50,000 记押金（11-06 退回）'),
    ('CQ0007', '场地材料、沙石（泰奥建材）', '长期待摊费用', 1, '富平县泰奥建材经销部（个体工商户）', 159965, D(2026, 7, 13), D(2026, 8, 5), None, 120,
     '材料款 40,000＋19,965（07-13）、沙石料款 100,000（08-05）；开业以后才付，按最后一笔付款入账'),
    ('CQ0008', '装修（靖安杰）', '长期待摊费用', 1, '靖边县靖安杰室内住宅装修有限公司', 21320, D(2026, 6, 20), D(2026, 7, 16), None, 60,
     '20,200（06-20）＋1,120（07-16），摘要都写「工资」'),
]


# ---------------------------------------------------------------- 公户流水分类
def skipped(bank):
    """indices of the rows that the bank booked and reversed the same second (fee + payment, then −fee − payment): not booked"""
    out = set()
    for i, x in enumerate(bank):
        if x['dr'] < 0:
            for j in range(i - 1, -1, -1):
                y = bank[j]
                if j not in out and y['party'] == x['party'] and abs(y['dr'] + x['dr']) < 0.005 and y['cr'] == 0:
                    out.update((i, j))
                    break
            else:
                raise AssertionError(('冲回的那一笔找不到原来那一笔', x))
    return out


def classify(x):
    """[(category, party, amount (+ in, − out), memo, note)] for one bank row"""
    p, memo, note = x['party'], x['memo'], x['note']
    amt = round(x['cr'] - x['dr'], 2)
    party = ALIAS.get(p, p)
    text = memo + ('：' + note if note else '')
    if not p:
        if memo in ('手续费', '收费'):
            return [('银行手续费', None, amt, text, '')]
        assert memo == '结息', x
        return [('利息收入', None, amt, '结息', '')]
    if p == '待报解预算收入（财库联网集中户）':
        if memo == '社保代扣':
            return [('社保公积金', None, amt, note, '')]
        assert memo == '缴税', x
        if '增值税' in note:
            parts = {}
            for s_ in note.split('|'):
                name = s_.rstrip('0123456789.')
                parts[name] = float(s_[len(name):])
            vat = parts.pop('增值税')
            assert abs(vat + sum(parts.values()) + amt) < 0.005, (parts, amt)
            return [('增值税', None, -vat, '缴税：增值税', note), ('税金', None, round(amt + vat, 2), '缴税：' + '、'.join(parts), note)]
        return [('税金', None, amt, '缴税：' + note, '')]
    if party == WX:
        return [('收微信到账', WX, amt, f'财付通转入（{note}）', '')]
    if party == GRID:
        return [('付电费', GRID, amt, '电费（' + memo + '）', '')]
    if party in CUSTOMERS:
        return [('收充电款', party, amt, text, '')]
    if party == '王小青':
        if note == '股份款':
            return [('股东投资款', party, amt, text, '备注「股份款」当投资款记实收资本')]
        return [('股东往来', party, amt, text, '')]
    if party == '祁攀军':
        if '投资' in note:
            return [('股东投资款', party, amt, text, '')]
        return [('个人往来', party, amt, text, '')]
    if party == '张治军':
        if '投资' in note or (note == '退款' and abs(amt + 31631) < 0.005):
            return [('股东投资款', party, amt, text, '投资款第二天退回' if amt < 0 else '')]
        return [('个人往来', party, amt, text, '')]
    if party in PERSONS:
        return [('个人往来', party, amt, text, '')]
    if party in COMPANIES:
        return [('单位往来', party, amt, text, '')]
    if party == P_DD:
        if '保证金' in note or amt > 0:
            return [('押金', party, amt, text, '施工保证金' + ('（退回）' if amt > 0 else ''))]
        return [('付工程款', party, amt, text, '')]
    if party in EQUIP:
        return [('付设备款', party, amt, text, '户名有误退回' if '户名有误' in note or '不存在' in note else '')]
    if party in BUILD:
        return [('付工程款', party, amt, text, '')]
    if party == P_MZ:
        return [('土地管理费', party, amt, text, '')]
    if party == '富平安诚正代理记账有限公司':
        return [('报告咨询费', party, amt, text, '')]
    if party in PAYROLL:
        return [('工资', party, amt, text, '')]
    raise AssertionError(('没分类', x))


def zj_rows(d):
    """[(bank row, category, party, amount, memo, note)] in bank order (the reversed rows left out)"""
    bank = d['bank']
    skip = skipped(bank)
    out = []
    for i, x in enumerate(bank):
        if i in skip:
            continue
        for cat, party, amt, memo, note in classify(x):
            out.append((x, cat, party, amt, memo, note))
    return out


def _comment(cell, text):
    c = Comment(text, '搬资料')
    c.width, c.height = 320, 110
    cell.comment = c


# ---------------------------------------------------------------- 录入本
def fill(wb, d):
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = COMPANY
    jc[f'B{SET["open"]}'] = OPEN
    jc[f'{ACCc["note"]}{ACC0}'] = f'建设银行 {ACCOUNT_NO}（原表公户流水）'
    # 往来单位
    ws = wb[DW]
    for i, (n, t, note) in enumerate(units()):
        r = R0 + i
        ws[f'{DWc["name"]}{r}'] = n
        ws[f'{DWc["type"]}{r}'] = t
        ws[f'{DWc["note"]}{r}'] = note or None
        if n in KM_OVERRIDE:
            ws[f'{DWc["km"]}{r}'] = KM_OVERRIDE[n]
    # 资金台帐
    ws = wb[ZJ]
    C = ZJc
    for i, (x, cat, party, amt, memo, note) in enumerate(zj_rows(d)):
        rr = R0 + i
        ws[f'{C["date"]}{rr}'] = x['date']
        ws[f'{C["acct"]}{rr}'] = '建行公户'
        ws[f'{C["memo"]}{rr}'] = memo
        if amt >= 0:
            ws[f'{C["inc"]}{rr}'] = amt
        else:
            ws[f'{C["out"]}{rr}'] = -amt
        if party:
            ws[f'{C["party"]}{rr}'] = party
        ws[f'{C["cat"]}{rr}'] = cat
        if note:
            ws[f'{C["note"]}{rr}'] = note
        src = (f'公户流水 {x["sheet"]} 第 {x["r"]} 行：{x["time"]}，借方 {x["dr"]:,.2f}，贷方 {x["cr"]:,.2f}，余额 {x["bal"]:,.2f}，'
               f'对方户名「{x["party"]}」，摘要「{x["memo"]}」，备注「{x["note"]}」')
        _comment(ws[f'{C["note"]}{rr}'], src)
    # 购电登记：2026-04～11 一个月一行
    ws = wb[GJ]
    C = GJc
    for i, ((y, m), (total_, kwh)) in enumerate(sorted(d['elec'].items())):
        rr = R0 + i
        d1 = D(y, m, 1)
        d2 = D(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)
        if (y, m) == (2026, 5):
            vals = {k: v for k, v in MAY_BILL.items()}
            for k in TOU_K:
                vals[f'r{k}'] = round(vals[f'r{k}'] / 100, 6)
            note = '5 月电费账单（照片）逐项照抄'
            src = ('国网陕西省电力有限公司电费账单：2026-05-01～05-31，户号 6110002504333，本期电量 308,733 千瓦时，本期电费 111,006.99；'
                   '峰谷比例：尖峰 0%、峰 1.89%、平 4.13%、谷 93.98%、深谷 0%；最大需量 0，功率因数 0.98')
        else:
            vals = dict(month=d1, d1=d1, d2=d2, hh=MAY_BILL['hh'], kwh=kwh, other=total_, btotal=total_)
            note = '只有合计和电量（她的「支付电费情况」），明细和峰谷比例照电费账单补'
            src = f'她的「2026.4-2026.11支付电费情况」：{m} 月份 充电费用 {total_:,.2f}、度数 {kwh:,.0f}' + ('（流水在 12 月份）' if m == 11 else '')
        vals['party'] = GRID
        for k, v in vals.items():
            ws[f'{C[k]}{rr}'] = v
        ws[f'{C["note"]}{rr}'] = note
        _comment(ws[f'{C["note"]}{rr}'], src)
    # 资产登记
    ws = wb[ZC]
    C = ZCc
    for i, (no, name, kind, qty, party, cost, buy, book, start, months, note) in enumerate(ASSETS):
        rr = R0 + i
        for k, v in (('no', no), ('name', name), ('kind', kind), ('qty', qty), ('party', party), ('cost', cost), ('buy', buy), ('book', book),
                     ('start', start), ('months', months), ('note', note)):
            if v is not None:
                ws[f'{C[k]}{rr}'] = v
    note_sheet(wb, d)


# ---------------------------------------------------------------- 订单本
def fill_order(wb, d):
    from order115 import OB0 as OB_0
    ws = wb[OJ]
    C = OBc
    for i, (g, u, note) in enumerate(BINDS):
        r = OB_0 + i
        ws[f'{C["bname"]}{r}'] = g
        ws[f'{C["bunit"]}{r}'] = u
        ws[f'{C["bnote"]}{r}'] = note
    guns = sorted({row[2] for _ym, (_h, rows) in d['orders'].items() for row in rows if row[2]})
    assert len(guns) == 24, len(guns)
    for i, g in enumerate(guns):
        r = OB_0 + i
        ws[f'{C["gno"]}{r}'] = str(g)
        ws[f'{C["gname"]}{r}'] = f'{int(str(g)[-4:-2])}号桩{str(g)[-2:]}'
        ws[f'{C["gnote"]}{r}'] = '桩号按编号末四位推的'
    for (y, m), (head, rows) in sorted(d['orders'].items()):
        sh = wb[ob_sheet(y, m)]
        for c, h in enumerate(head, 1):
            sh.cell(2, c, h)
        for k, row in enumerate(rows):
            for c, v in enumerate(row, 1):
                if v not in (None, ''):
                    sh.cell(3 + k, c, v)


def fill_report(wb):
    from rbase115 import HOME
    wb[HOME]['B4'] = None
    wb[HOME]['D4'] = None


# ---------------------------------------------------------------- 搬资料说明
def _money(v):
    return f'{v:,.2f}'


def wx_days(d, rate=0.0054):
    """daily WeChat (completed orders, by 结算时间 date): paid, fee (rounded per day), and the 财付通 arrivals by bank date"""
    paid, arr = {}, {}
    for head, rows in d['orders'].values():
        ix = {k: i for i, k in enumerate(head)}
        for row in rows:
            if row[ix['订单状态']] == '完成' and row[ix['支付方式']] == '微信支付':
                t = str(row[ix['结算时间']])
                day = D(int(t[:4]), int(t[5:7]), int(t[8:10]))
                paid[day] = paid.get(day, 0) + float(str(row[ix['充电账单实收']]).replace(',', ''))
    for x in d['bank']:
        if x['party'] == ALIAS.get('财付通支付科技有限公司') or x['party'] == '财付通支付科技有限公司':
            arr[x['date']] = arr.get(x['date'], 0) + x['cr'] - x['dr']
    fee = {k: round(v * rate, 2) for k, v in paid.items()}
    return paid, fee, arr


def wx_gap(d):
    """totals and the days whose WeChat never reached 公户 (no 财付通 arrival the next day), the last day apart"""
    paid, fee, arr = wx_days(d)
    last = max(paid)
    miss = [(k, round(paid[k], 2), round(paid[k] - fee[k], 2)) for k in sorted(paid)
            if k < last and paid[k] - fee[k] > 0 and arr.get(k + dt.timedelta(days=1), 0) == 0]
    tp, tf, ta = round(sum(paid.values()), 2), round(sum(fee.values()), 2), round(sum(arr.values()), 2)
    return dict(paid=tp, fee=tf, arr=ta, end=round(tp - tf - ta, 2), last=last, last_net=round(paid[last] - fee[last], 2), miss=miss)


def _wx_line(d):
    g = wx_gap(d)
    miss = g['miss']
    other = round(g['end'] - g['last_net'] - sum(n for _k, _p, n in miss), 2)
    days_ = '；'.join(f'{k.month}-{k.day:02d} 的微信（实收 {_money(p)}，扣手续费应到 {_money(n)}）公户 {(k + dt.timedelta(days=1)).month}-'
                     f'{(k + dt.timedelta(days=1)).day:02d} 没有财付通的到账' for k, p, n in miss)
    return (f'微信对账（报表本【微信对账】）：平台微信实收 {_money(g["paid"])}，手续费 {_money(g["fee"])}（0.54%），应到公户 '
            f'{_money(g["paid"] - g["fee"])}，公户实收 {_money(g["arr"])}，{g["last"].month} 月底还有 {_money(g["end"])} 没到：'
            f'{_money(g["last_net"])} 是 {g["last"].month}-{g["last"].day:02d} 的（下个月 1 号才到）；{days_}'
            f'（流水里每天都有一笔「支付机构提现」，就是少了这一天的），要查财付通是没提现还是转到别的账户了；另外 {_money(other)} 是零星的差额'
            '（看【微信对账】② 每天）。')


def notes(d):
    st = d['ostats']
    nrow = len(zj_rows(d))
    bind_lines = []
    for g, u, note in BINDS:
        if note != SURE:
            bind_lines.append(f'{g} → {u}：{note}')
    unb = [f'{g}（{amt}）' + (f'：{hint}' if hint else '') for g, amt, hint in UNBOUND]
    tot_sx = sum(v['sx'] for v in st.values())
    tot_wx = sum(v['wx'] for v in st.values())
    return [
        ('一、搬了什么', [
            f'开账日期 2025-10-01（公户第一笔是 2025-10-15 祁攀军入股投资 110,000），开账那天的余额都是 0。公司 {COMPANY}，站点 绿意达鑫重卡充电站。',
            f'资金台帐：建设银行公户（{ACCOUNT_NO}）2025-10-15～2026-11-30 的流水，一笔一行，共 {nrow} 行（8 月 17 日缴税那一笔拆成增值税、附加两行）；'
            '每一行的备注格批注写了原表是哪一张表第几行、对方户名、摘要、备注。银行当天冲回的（先扣钱、1 秒后负数冲回，连手续费一共四行一组）没有记：'
            '3-12 靖边县鑫运特两次、3-12 桃区坡设计室、4-27 原镇团结村两次、9-20 和 10-30 觅子村各一次。户名有误退回的（钱出去又回来）照记两行，加起来是 0。',
            f'订单本：平台订单 2026-04～11 共 {sum(len(v[1]) for v in d["orders"].values()):,} 笔原样贴进每个月的表（4-5 月那张按结算时间拆成 4 月、5 月；'
            f'表下面她自己加的合计 {len(d["dropped"])} 行没搬）。只算订单状态＝完成的：授信订单金额－优惠 {_money(tot_sx)}，微信充电账单实收 {_money(tot_wx)}。',
            '购电登记：5 月照电费账单（照片）逐项照抄（各项费用、峰谷比例 峰 1.89%、平 4.13%、谷 93.98%）；4、6～11 月只有她「支付电费情况」的合计和度数，'
            '先整笔记在「其他费用」，明细和峰谷比例照电费账单补（没填比例的月份，报表本按那个月平台订单的峰平谷比例估购电的峰平谷电量）。',
            '资产登记：充电桩、变压器箱变、电缆、电力工程记固定资产（充电设备，10 年、残值 5%），4 月底开始运营（第一笔订单 04-27）入账 2026-04-30、5 月起折旧；'
            '场地土建、钢材、雨棚、设计安评、施工监管记长期待摊费用，5 月起摊 10 年；泰奥建材的材料沙石（7、8 月才付）按最后一笔付款入账；装修 5 年。',
        ]),
        ('二、怎么分类的（需求里的规则）', [
            '授信支付＝客户在公户预存：客户打到公户的钱记「收充电款」（往来单位＝银行的对方户名）；平台订单按「集团名称」绑定到这个单位（订单本【平台基础资料】②），'
            '每个月订单金额－优惠记收入、冲他的预存。对账以银行收款单位为准。',
            '微信支付＝散客现收：财付通每天转到公户的记「收微信到账」（往来单位 微信小程序（财付通））；手续费按 0.54%（她写 0.6% 不确定，按公户每天到账倒算是 0.54%，'
            '每一笔四舍五入到分），报表本【微信对账】一天一天对。11-30 的微信 3,450.58 12 月 1 日才到，11 月底在应收。',
            '王小青：股份款 100,000 记实收资本；其他的钱照需求记其他应收款（往来单位的记账科目 1221 其他应收款，收支类别「股东往来」），'
            '算下来是公司欠她 793,498（转进来的比拿走的多），余额在贷方，资产负债表照规定列在其他应付款（科目余额表、明细账看 1221）。祁攀军：入股投资 110,000 记实收资本，'
            '其他的记其他应收付往来款（公司欠他 151,022.10）；张治军：投资款 31,631 第二天退回，180,000 记往来款；党振军 285,000、韩兴善 2,000、饶宗圆 12,077 记往来款。'
            '陕西鑫能运达新能源（借款 640,000）记单位往来，记账科目 1221 其他应收款。大地水利的施工保证金 50,000 记押金（11-06 退回）。',
            '工资：工资名单 5 个人（贺志爱、段玉军、武轩梅、冯博、王娟）共 69,913 记工资；王小青、祁攀军摘要写「工资」的照规则记往来款；上海子韵、靖安杰摘要写「工资」的是雨棚、装修款。'
            '缴税：增值税、附加、印花税记税金及附加；社保代扣（失业、工伤）记社保公积金。手续费、年费记银行手续费，结息记利息收入。',
        ]),
        ('三、客户绑定（要确认）', [
            '名称一样或相近的直接绑定了；名称不一样、按付款时间和金额推的（下面写「请确认」的）也先绑定了，不对就在订单本【平台基础资料】② 改往来单位：',
            *bind_lines,
            '下面这些集团没找到付款单位，先没绑定（它们的授信订单记待查，平台统计、首页有提示），到【平台基础资料】② 加一行绑定就好：' + '；'.join(unb) + '。',
            '公户有付款、平台没有对应集团的：陕西鸿茂晟德新能源 60,000、铜川鸿德恒通 38,000、陕西景恒筑邦 10,000、铜川市新区友皇 8,000、铜川市新区泰汇 5,000、'
            '陕西德源筑通 3,000、铜川远大商贸 3,000、韩婷 1,000（车队对账看得到预存余额）。',
            '消费比公户收到的钱多的（11 月底车队对账的月末预存是负数，资产负债表算应收账款）：陕西渌沣运输 118,279.07、陕西嘉武祥恒 102,516.37、'
            '陕西大利雄运输 101,679.89、富平县晨宇顺畅 7,631.35、富平县皓萃 1,999.93。多半是别的单位或个人替他们付的钱（上面没绑定的付款单位、'
            '股东和个人转进公户的钱），确认是谁付的以后，在资金台帐改那几笔的往来单位，或者在订单本改绑定。',
        ]),
        ('四、跟她的表对数', [
            '公户余额：每一笔记完的余额跟流水的余额一样（2025-10-17～12-03 的余额差几块钱：流水把那几个月的手续费合在 10-17 一笔 58.5，最后一样），'
            '2026-11-30 余额 180,705.68。',
            '微信：她的「系统订单金额」就是平台微信订单的充电账单实收，4～6、8～10 月一样；7 月她写 120,397.06、订单是 120,197.15（多 199.91），'
            '11 月她写 83,458.74、订单是 83,450.10（多 8.64），差的是她表下面合计行的差额。公户实收 745,025.76 一样。',
            _wx_line(d),
            '电费：4～10 月电费 1,606,410.24 跟公户付国网的一样（每个月的账单下个月付）；11 月 418,500.98 12 月才付，11 月底记应付。',
            '电量：5 月购电 308,733 度、平台订单 285,221 度（电损 7.6%）；6、7 月电损 6.9%、6.8%；11 月平台 895,115 度比购电 894,539 度还多 576 度'
            '（电费账单的周期跟订单的结算时间不一样），要对一下账单周期。',
        ]),
        ('五、要确认的', [
            '上面「请确认」的客户绑定，和没绑定的 15 个集团是谁付的钱（王小青、祁攀军、党振军、张治军转进公户的钱有没有替客户付的）。',
            '微信手续费率 0.54%（她写 0.6%）；' + '、'.join(f'{k.month}-{k.day:02d}' for k, _p, _n in wx_gap(d)['miss'])
            + ' 的微信公户没收到（见上面第四段），财付通那天有没有提现、转到哪里了。超充、快充桩数和功率（基础资料、订单本充电枪表，利用率用）。',
            '资产：入账日期（现在 2026-04-30）、折旧摊销月数（充电设备 10 年、场地工程 10 年、装修 5 年）、场地是不是租的（长期待摊还是固定资产）；'
            '开业以后才付的土建、雨棚、装修是开业前的工程还是后来加的。',
            '王小青 03-26 转进 600,000 当天付了变压器 500,000：是借给公司的还是投资（现在都记往来款）；祁攀军 2025-11-02 转进 90,000 没写备注（现在记往来款）。',
            '韩婷「充电卡」1,000 记了收充电款（客户），不是往来款；韩兴善、饶宗圆的钱没写备注，记往来款。',
            '每个月的电费账单（明细、峰谷比例）照 5 月的格式补；觅子村土地管理费 5,115 是一年的，现在付的那个月全部算费用。',
        ]),
    ]


def note_sheet(wb, d):
    ws = wb.create_sheet('搬资料说明', 1)
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 绿意达鑫充电站 · 搬资料说明（2026-12-08 上传的资料）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in notes(d):
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units_ = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units_ // 100)) + 4
            x += 1
        x += 1


# ---------------------------------------------------------------- 对数
def _mi(y, m):
    return (y - OPEN.year) * 12 + m - OPEN.month + 1


def verify(src, d):
    """src: the recalculated merged book (values). Returns [(label, got, want)]."""
    import rbase115 as RB
    from ledger115 import YC
    res = []
    ws = src[ZJ]
    rows = zj_rows(d)
    for i, (x, cat, party, amt, memo, note) in enumerate(rows):
        rr = R0 + i
        nxt = rows[i + 1][0] if i + 1 < len(rows) else None
        if nxt is x:                                   # 拆成两行的：看第二行
            continue
        got = ws[f'{ZJc["bal"]}{rr}'].value
        if x['date'] >= D(2025, 12, 17):
            res.append((f'公户余额 {x["time"]} 第 {x["r"]} 行', got, x['bal']))
        tip = ws[f'{ZJc["tip"]}{rr}'].value
        if tip and not str(tip).startswith('注意'):
            res.append((f'资金台帐第 {rr} 行红字：{tip}', 1, 0))
    yd = src[RB.YDD]
    ycell = lambda k, y, m: yd[f'{YC[k]}{RB.D0 + _mi(y, m) - 1}'].value or 0
    for (y, m), s in sorted(d['ostats'].items()):
        res.append((f'{y}-{m:02d} 售电收入（授信＋微信）', round(ycell('re', y, m) + ycell('rs', y, m), 2), round(s['sx'] + s['wx'], 2)))
        res.append((f'{y}-{m:02d} 平台充电量', round(ycell('kpt', y, m), 4), round(s['kwh'], 4)))
    for (y, m), (total_, kwh) in sorted(d['elec'].items()):
        res.append((f'{y}-{m:02d} 购电成本', round(ycell('ce', y, m) + ycell('cb', y, m), 2), total_))
        res.append((f'{y}-{m:02d} 购电量', ycell('kbuy', y, m), kwh))
    for y, m in [(2025, mm) for mm in (10, 11, 12)] + [(2026, mm) for mm in range(1, 12)]:
        res.append((f'{y}-{m:02d} 结转损益核对', round(ycell('plchk', y, m), 2), 0))
    zb = src[RB.ZCB]
    res.append(('资产负债表核对（首页的月份）', zb[f'B{RB.ROWS["zc_chk"]}'].value, 0))
    res.append(('资产负债表核对（年初）', zb[f'C{RB.ROWS["zc_chk"]}'].value, 0))
    return res
