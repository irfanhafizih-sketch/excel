"""Put 江西蔚嘉's 2026-12-09 upload into the three books (only for that upload: the names, banks rows and amounts it decides on are
checked with asserts). extract114.extract() reads her workbook; here:
  fill(wb, d)        录入本：站点信息 23 个站点、往来单位、资金台帐（工商银行 154 行＋赣州银行 18 行，工行调拨到赣州银行只记一行内部转账）、
                     电费账单 35 张（梅林两个站、江茂两个站各共用一个电表：合并电费账单名，按每个月平台电量分）、
                     资产登记（站点投资成本、平台软件、阿里云服务器）。
  fill_order(wb, d)  订单本：站点对照（23 个站点，兴国江茂温泉酒店站在平台上叫「江茂温泉度假酒店快充站」）、2025-09～2026-11 每个月的经营列表原样贴上。
  verify(src, d)     合并验算以后跟她的表比：每个月、每个站点的平台总费用，两家银行每一笔之后的余额，电费账单，投资成本，资产负债表核对，红字。
The cells get her data only (no comments); the points to confirm go to the last section of 填写说明 (CONFIRM_EXTRA).
usage: python3 -I migrate114.py <原版资料夹>   (prints what goes where)"""
import datetime as dt
import os
import re
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl.utils import column_index_from_string as CI
from layout114 import *
from presets114 import CATEGORIES, PARTIES as PRE_PARTIES
import guide114

D = dt.date
GW = '国网江西省电力有限公司'
JM = '赣州市江茂云珠酒店管理有限公司'
DX = '赣州东宣物业管理有限公司'
ZK = '中科慧知（苏州）智能科技有限公司'
YLT = '南京易来特科技有限公司'
LBR = '李斌荣'
PLAT = '平台待结算款'
MEILIN_GROUP = '梅林古镇地下停车场充电桩'
JM_METER = '3650003873151'                                         # 站点信息里江茂两个站的电表表号都是这个
JM_GROUP = f'江茂温泉酒店（电表{JM_METER}）'
JM_STATIONS = ('江茂温泉度假酒店慢充站', '兴国江茂温泉酒店站')
ALIAS = {'兴国江茂温泉酒店站': '江茂温泉度假酒店快充站'}          # 平台上的名字
PAYEE = {'梅林古镇慢充站': DX, '梅林古镇快充站': DX, '江茂温泉度假酒店慢充站': JM, '兴国江茂温泉酒店站': JM}
SPLIT_MONTH = D(2026, 8, 1)                                        # 江茂慢充站电费分割单没有所属期
# 总功率（kW）：平台经营列表的充电桩名称（子母机两个终端共用一台 160kW）
KW = {'香港工业园11栋慢充站': 42, '香港工业园5栋快充站': 60, '梅林古镇慢充站': 21, '梅林古镇快充站': 240, '江茂温泉度假酒店慢充站': 70,
      '兴国江茂温泉酒店站': 160, '上犹阳明温泉伏垇站': 160, '上犹东高速路口站': 160, '南康龙华双江土菜馆站': 160, '于都银坑高速路口站': 160,
      '于都东高速路口站': 160, '于都黄鳞公馆站': 160, '南康镜坝老屋柴院站': 160, '南康花香美林郡站': 160, '于都东投金麟府站': 160,
      '会昌县气象局站': 160}
# 付房东的钱：银行的户名 → (房东, 站点)
RENT_PAYEE = {'张传东': ('张传东', '南康龙华双江土菜馆站'), '钟晓青': ('钟恢珍', '南康镜坝老屋柴院站'),
              '丁有䘵': ('丁有禄', '于都东高速路口站'), '丁有禄': ('丁有禄', '于都东高速路口站'),
              '张根发': ('张根发', '于都银坑高速路口站'), '杨官发': ('杨宫发/胡元华', '上犹东高速路口站'),
              '叶磊': ('叶磊', '上犹阳明温泉伏垇站'), '于都县贡江镇永红村集体经济组织': ('永红村集体经济组织', '于都东投金麟府站')}
BUILD_SUPPLIERS = ('刘承财', '章贡区传盛建材批发部', '赣州市章贡区中用电线电缆批发部', '章贡区缔硕安防设备销售部', '曾艳')
CERT_WORDS = ('认证', '年审', '商标')
ASSETS = [  # (编码, 名称, 类别, 站点, 供应商, 原值, 入账日期, 月数(空=默认), 计入(空=默认))
    ('RJ01', '蔚嘉云充电平台软件（中科慧知）', '无形资产（软件）', None, ZK, 140000, D(2025, 6, 25), None, '营业成本'),
    ('RJ02', '委托开发软件（南京易来特）', '无形资产（软件）', None, YLT, 38000, D(2025, 11, 14), None, '营业成本'),
    ('DT01', '阿里云服务器（2025-06 付）', '待摊费用', None, None, 20449, D(2025, 6, 25), None, '营业成本'),
    ('DT02', '阿里云小程序服务器MYSQL（2026-05 付）', '待摊费用', None, None, 27966.42, D(2026, 5, 19), None, '营业成本'),
]
ALIYUN = {20449.0: 'DT01', 27966.42: 'DT02'}


def norm(s):
    return (s or '').replace('(', '（').replace(')', '）').strip()


# ===================================================================== 资金台帐
def _gm(memo, d):
    """X月份工资 / X月工资 paid on date d → the first of that month (same year, or last year when X is later than d's month)"""
    m = re.search(r'(\d{1,2})月份?工资', memo)
    if not m:
        return None
    mo = int(m.group(1))
    y = d.year if mo <= d.month else d.year - 1
    return D(y, mo, 1)


def classify(src, x):
    """(收支类别, 往来单位, 站点, 归属月份, 对方账户, 资产编号) of one bank row"""
    p = norm(x['party'])
    memo = (x.get('memo') or '') + (x.get('abstract') or '')
    inc, out = x['inc'], x['out']
    if src == 'icbc' and p == CO_NAME:
        return '内部转账', None, None, None, '赣州银行', None
    if p == LBR or (p == '随行付支付有限公司' and inc == 100000):
        return '股东借款', LBR, None, None, None, None
    if p == '随行付支付有限公司' or p.startswith('青岛智电智行'):
        return '平台结算到账', PLAT, None, None, None, None
    if p.startswith('阿里云'):
        return '购置资产', None, None, None, None, ALIYUN[round(out, 2)]
    if p.startswith('中科慧知'):
        return '付其他供应商款', ZK, None, None, None, None
    if p == YLT:
        return '付其他供应商款', YLT, None, None, None, None
    if p in RENT_PAYEE:
        owner, st = RENT_PAYEE[p]
        if '押金' in memo:
            return '押金', owner, None, None, None, None
        return '付场地租金', owner, st, None, None, None
    if p == DX:
        return '付电费', DX, None, None, None, None
    if p == GW or p.startswith('国网汇通金财'):
        return '付电费', GW, None, None, None, None
    if p == JM:
        return '付电费', JM, None, None, None, None
    if p.startswith(BUILD_SUPPLIERS) and (p != '曾艳' or '挡车器' in memo):
        return '购置资产', None, None, None, None, None
    if '工资' in memo:
        return '工资', None, None, _gm(memo, x['date']), None, None
    if '备用金' in memo:
        return '备用金', '董宝琳', None, None, None, None
    if p.startswith('待报解预算收入'):
        return '税费', None, None, None, None, None
    if p == '赣州市住房公积金管理中心':
        return '社保公积金', None, None, None, None, None
    if p in ('新电途科技有限公司', '抖音支付科技有限公司'):
        return '其他收入', None, None, None, None, None
    if p in ('杨威伟', '安徽杰达信息科技有限公司', '曾金浩', '佰讯互联科技(上海)有限公司', '佰讯互联科技（上海）有限公司', '深圳尚标企业服务有限公司'):
        if any(w in memo for w in CERT_WORDS) and '注册费' not in memo or '商标' in memo:
            return '商标认证费', None, None, None, None, None
        return '平台软件服务费', None, None, None, None, None
    if '日常支出' in memo or '报销' in memo:
        return '其他费用', None, None, None, None, None
    if p in ('', '对公客户证书工本费收入'):
        if inc and not out:
            return '利息收入', None, None, None, None, None
        return '银行手续费', None, None, None, None, None
    raise AssertionError(('没分类的银行流水', src, x))


def cash_rows(d):
    """资金台帐的行（按时间排）：(datetime, 账户, 摘要, 收入, 支出, 类别, 往来单位, 站点, 归属月份, 对方账户, 资产编号, 备注, 银行余额)"""
    out = []
    for x in d['icbc']:
        cat, party, st, gm, peer, asset = classify('icbc', x)
        memo = ' '.join(t for t in (norm(x['party']), x['memo']) if t) or ('银行结息' if x['inc'] and not x['out'] else '银行手续费')
        out.append((x['time'], '工商银行', memo, x['inc'] or None, x['out'] or None, cat, party, st, gm, peer, asset, x['note'] or None,
                    x['bal']))
    for x in d['gz']:
        if x['acno'] == '1510020109000295517' and x['inc'] == 100000:      # 工行调拨过来的（工行那一行记了内部转账）
            continue
        cat, party, st, gm, peer, asset = classify('gz', x)
        words = []
        for t in (norm(x['party']), x['abstract'], x['memo']):
            if t and t not in words:
                words.append(t)
        out.append((x['time'], '赣州银行', ' '.join(words), x['inc'] or None, x['out'] or None, cat, party, st, gm, peer, asset, None,
                    x['bal']))
    out.sort(key=lambda t: t[0])
    assert len(out) == 154 + 18 - 1, len(out)
    return out


# ===================================================================== 往来单位
def parties(d):
    """(名称, 类型, 账号) in order: 平台、电费单位（国网第一个：电费账单默认付给它）、房东、股东、员工、供应商"""
    acno = {}
    for x in d['icbc'] + d['gz']:
        if x.get('acno') and norm(x['party']):
            acno.setdefault(norm(x['party']), x['acno'])
    out = [(n, t, None) for n, t, _ in PRE_PARTIES]
    out += [(GW, '电费单位', None), (JM, '电费单位', acno.get(JM)), (DX, '房东', acno.get(DX))]
    bank_name = {v[0]: k for k, v in RENT_PAYEE.items()}
    for s in d['stations']:
        o = s['owner']
        if o and o not in [p[0] for p in out]:
            out.append((o, '房东', acno.get(bank_name.get(o, o))))
    out += [(LBR, '股东', acno.get(LBR)), ('董宝琳', '员工', acno.get('董宝琳')), (ZK, '其他供应商', acno.get(ZK)),
            (YLT, '其他供应商', acno.get(YLT))]
    names = [p[0] for p in out]
    assert len(names) == len(set(names)), names
    return out


# ===================================================================== 写进录入本
def _set(ws, r, col_, v, fmt=None):
    c = ws.cell(r, CI(col_))
    c.value = v
    if fmt:
        c.number_format = fmt
    return c


def default_cat(party_type, peer, asset):
    """the light-green 收支类别 the entry book puts there by itself (entry114b): write a category only when it is different"""
    if peer:
        return '内部转账'
    if asset:
        return '购置资产'
    return {'平台结算': '平台结算到账', '其他客户': '收其他客户款', '电费单位': '付电费', '房东': '付场地租金', '设备商': '付设备款',
            '施工方': '付工程款', '其他供应商': '付其他供应商款', '股东': '', '员工': '工资', '其他': '备用金'}.get(party_type, '')


def fill(wb, d):
    """录入本 (her data only)"""
    st = d['stations']
    # ---------------------------------------------------------------- 站点信息
    ws = wb[ZD]
    C = ZDc
    for s in st:
        r = R0 + s['no'] - 1
        _set(ws, r, C['name'], s['name'])
        if s['pile']:
            _set(ws, r, C['pile'], s['pile'], '@')
        if s['meter']:
            _set(ws, r, C['meter'], s['meter'], '@')
        if s['mon']:
            _set(ws, r, C['mon'], s['mon'])
        for k in ('cap', 'dev', 'cycle', 'sales', 'addr', 'owner'):
            if s[k] is not None:
                _set(ws, r, C[k], s[k])
        if s['inv_f'] is not None:
            pass                                   # 投资成本＝资产登记加起来（下面每个站点一项资产，原值照她的公式）
        if s['done']:
            _set(ws, r, C['done'], s['done'])
        if s['mode']:
            _set(ws, r, C['mode'], s['mode'])
        if s['rent'] is not None:
            _set(ws, r, C['rent'], s['rent'])
        if s['rate'] is not None:
            _set(ws, r, C['rate'], s['rate'])
        if s['term'] is not None:
            _set(ws, r, C['term'], s['term'])
        _set(ws, r, C['kind'], '小站')
        if s['name'] in KW:
            _set(ws, r, C['kw'], KW[s['name']])
        if s['name'] in PAYEE:
            _set(ws, r, C['payee'], PAYEE[s['name']])
        if s['name'] in ('梅林古镇慢充站', '梅林古镇快充站'):
            _set(ws, r, C['group'], MEILIN_GROUP)
        if s['name'] in JM_STATIONS:
            assert s['meter'] == JM_METER
            _set(ws, r, C['group'], JM_GROUP)
    # 桩数＝平台经营列表里这个站点的充电桩编号数
    piles = {}
    for rows in d['lists'].values():
        for row in rows[1:]:
            piles.setdefault(row[2].strip(), set()).add(str(row[1]).strip())
    for s in st:
        n = len(piles.get(ALIAS.get(s['name'], s['name']), ()))
        if n:
            _set(ws, R0 + s['no'] - 1, C['piles'], n)
    # ---------------------------------------------------------------- 往来单位
    ws = wb[DW]
    C = DWc
    plist = parties(d)
    for i, (n, t, ac) in enumerate(plist):
        r = R0 + i
        _set(ws, r, C['name'], n)
        _set(ws, r, C['type'], t)
        if ac:
            _set(ws, r, C['acno'], ac, '@')
    ptype = {n: t for n, t, _ in plist}
    owner_st = {}
    for s in st:
        if s['owner']:
            owner_st.setdefault(s['owner'], []).append(s['name'])
    # ---------------------------------------------------------------- 资金台帐
    ws = wb[ZJ]
    C = ZJc
    rows = cash_rows(d)
    for i, (t, acct, memo, inc, out, cat, party, st_, gm, peer, asset, note, _bal) in enumerate(rows):
        r = R0 + i
        _set(ws, r, C['date'], t.date())
        _set(ws, r, C['acct'], acct)
        _set(ws, r, C['memo'], memo)
        if inc:
            _set(ws, r, C['inc'], inc)
        if out:
            _set(ws, r, C['out'], out)
        if party:
            _set(ws, r, C['party'], party)
        if gm:
            _set(ws, r, C['gm'], gm)
        if peer:
            _set(ws, r, C['peer'], peer)
        if asset:
            _set(ws, r, C['asset'], asset, '@')
        if note:
            _set(ws, r, C['note'], note)
        if cat != default_cat(ptype.get(party), peer, asset):
            _set(ws, r, C['cat'], cat)
        dst = owner_st[party][0] if party and len(owner_st.get(party, [])) == 1 else None
        if st_ != dst:
            _set(ws, r, C['st'], st_)
    # ---------------------------------------------------------------- 电费账单
    ws = wb[GJ]
    C = GJc
    assert len(d['bills']) <= N_GJ
    for i, b in enumerate(d['bills']):
        r = R0 + i
        if b['hh'] == JM_METER:                    # 江茂两个站共用的电表：按每个月平台电量分
            assert b['st'] == '兴国江茂温泉酒店站'
            _set(ws, r, C['st'], JM_GROUP)
        else:
            _set(ws, r, C['st'], b['st'])
        for k in ('d1', 'd2', 'hh', 'kwh', 'fee', 'pf', 'src', 'note'):
            if b[k] is not None:
                _set(ws, r, C[k], b[k], '@' if k == 'hh' else None)
        if b['fee'] is None or abs((b['fee'] or 0) + (b['pf'] or 0) - b['amt']) > 0.005:
            _set(ws, r, C['amt'], b['amt'])
        if b['d1'] is None:
            assert b['st'] == '江茂温泉度假酒店慢充站' and abs(b['amt'] - 32741.13) < 0.005
            _set(ws, r, C['mon'], SPLIT_MONTH)
    # ---------------------------------------------------------------- 资产登记
    ws = wb[ZC]
    C = ZCc
    items = []
    for s in st:
        if s['inv']:
            items.append((f'ZD{s["no"]:02d}', f'{s["name"]}建站投资', '充电设备', s['name'], None, s['inv_f'], s['done'], None, None))
    items += ASSETS
    for i, (no, name, kind, st_, party, cost, book, months, pl) in enumerate(items):
        r = R0 + i
        _set(ws, r, C['no'], no, '@')
        _set(ws, r, C['name'], name)
        _set(ws, r, C['kind'], kind)
        if st_:
            _set(ws, r, C['st'], st_)
        if party:
            _set(ws, r, C['party'], party)
        _set(ws, r, C['cost'], cost)
        _set(ws, r, C['book'], book)
        if months:
            _set(ws, r, C['months'], months)
        if pl and pl != ('营业成本' if kind in ZC_PL_DEFAULT else '管理费用'):
            _set(ws, r, C['pl'], pl)
    guide114.CONFIRM_EXTRA[:] = confirm_lines(d)


def confirm_lines(d):
    st = {s['name']: s for s in d['stations']}
    new_inv = sum(s['inv'] or 0 for s in d['stations'] if s['inv'] and s['done'] and s['done'] >= D(2025, 6, 1))
    build_paid = round(sum(x['out'] - x['inc'] for x in d['icbc'] + d['gz'] if norm(x['party']).startswith(BUILD_SUPPLIERS)
                           and (norm(x['party']) != '曾艳' or '挡车器' in x.get('memo', ''))), 2)
    lbr = sum(x['inc'] for x in d['icbc'] if norm(x['party']) == LBR) + 100000

    def pk(name, y, m):                        # 平台电量
        pn = ALIAS.get(name, name)
        return sum(float(x[6] or 0) for x in d['lists'].get((y, m), [])[1:] if str(x[2]).strip() == pn)

    def kwh_upto(m):
        return sum(pk('江茂温泉度假酒店慢充站', 2026, k) for k in range(1, m + 1))

    jm_bills = sorted((b['d1'].month, b['kwh']) for b in d['bills'] if b['hh'] == JM_METER)
    assert [m for m, _ in jm_bills] == [8, 9, 10, 11]
    both = lambda m: pk('江茂温泉度假酒店慢充站', 2026, m) + pk('兴国江茂温泉酒店站', 2026, m)
    jm_txt = (f'9 月 {jm_bills[1][1]:,.0f} 度跟慢充站平台的 {pk("江茂温泉度假酒店慢充站", 2026, 9):,.0f} 度差不多，'
              f'10、11 月（{jm_bills[2][1]:,.0f}、{jm_bills[3][1]:,.0f} 度）跟两个站平台电量加起来（{both(10):,.0f}、{both(11):,.0f} 度）差不多')
    return [
        f'李斌荣转进工商银行的 {lbr:,.0f} 元（含 2026-10-16 随行付的 100,000：核对备注写 7～10 月合并明细的对方是李斌荣）先记股东借款；是投资款的，类别改「股东投资款」。',
        '2026-11-26 随行付 149,100 和青岛智电智行的小额收款记「平台结算到账」（冲平台待结算款）；平台还没结算的余额看报表本【平台对账】，请跟平台对账。',
        f'站点投资成本（站点信息的投资成本，开账以后竣工的 {new_inv:,.0f}）两家银行只付了线材、安装、挡车器、安防共 {build_paid:,.2f}（资金台帐记「购置资产」、'
        f'资产编号空着），其余 {new_inv - build_paid:,.2f} 先记「应付资产款」；是老板个人付的，改记股东借款或投资款。',
        '中科慧知平台软件款 4 笔共 140,000 当成一套软件（2025-06-25 入账，60 个月摊，记营业成本），南京易来特委托开发 38,000 也一样；阿里云两笔服务器费'
        '（20,449、27,966.42）按一年待摊。不对的在【资产登记】改。',
        '王龙生（于都黄鳞公馆站）、申鹍（南康花香美林郡站）站点信息写已付租金 3,000，两家银行流水都没有，请补记是哪个账户付的；赣州银行 11-27 付钟晓青的 3,000 '
        '当成钟恢珍（南康镜坝老屋柴院站）的租金，付杨官发的 3,000 当成杨宫发/胡元华（上犹东高速路口站）的。',
        f'江茂温泉度假酒店慢充站的电费分割单（38,518.98 度、32,741.13 元）没有所属期，先记 {SPLIT_MONTH.year} 年 {SPLIT_MONTH.month} 月'
        f'（平台上这个站 1～7 月充电 {kwh_upto(7):,.0f} 度、1～8 月 {kwh_upto(8):,.0f} 度）。',
        f'站点信息里江茂两个站的电表表号都是 {JM_METER}：这个表 8、9 月的账单在兴国江茂温泉酒店站竣工（2026-10-07）以前，'
        f'{jm_txt}，所以当成两个站共用一张账单：两个站的「合并电费账单名」填「{JM_GROUP}」，这 {len(jm_bills)} 张账单按每个月平台电量分到两个站。'
        '这个表只是兴国站的，就把两个站的合并电费账单名清掉、电费账单的站点改回兴国江茂温泉酒店站。两个站的电费都记欠江茂云珠酒店（10-30 付了 43,174.24），'
        '是付国网的要改「电费付给」。',
        '梅林古镇慢充站有房东（东宣物业）、没写合作方式，先当没有场地费；梅林古镇快充站按服务费的 30% 分成，江茂两个站 35%，信丰大塘埠万星村站 30%（还没竣工、没有收入）。',
        '桩数按平台经营列表的充电桩编号数，总功率按桩的名称（子母机两个终端共用一台 160kW 算 160kW，7kW 慢充每个 7kW），算利用率用，请按实际改。',
        '工资按摘要的「X 月份工资」记归属月份（没写的记发工资那个月）；交的税 5 笔都记税金及附加（有代扣员工个税的要分出来）；杨威伟付的认证费记商标认证费，'
        '服务器、验证组件、域名记平台软件服务费。',
    ]


# ===================================================================== 订单本
def fill_order(wb, d):
    from order114 import OBc as _OBc
    ws = wb[OJ]
    for s in d['stations']:
        r = OB0 + s['no'] - 1
        ws.cell(r, CI(_OBc['sname'])).value = s['name']
        if s['name'] in ALIAS:
            ws.cell(r, CI(_OBc['sa1'])).value = ALIAS[s['name']]
    for (y, m), rows in d['lists'].items():
        sh = wb[ob_sheet(y, m)]
        assert len(rows) + 1 <= OB_ROWS
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                if v is not None:
                    sh.cell(2 + i, 1 + j).value = v


def fill_report(wb):
    pass


# ===================================================================== 验算
def verify(src, d):
    """[(what, got, want)]: platform per month and per station-month, every bank row's balance, bills, investment, balance sheet"""
    from rbase114 import ROWS, YDD, ZDM, ZDD, ZCB, D0 as RD0
    from ledger114 import YC, MXC, DC_, mrow
    out = []
    y = src[YDD]
    months = ob_months()
    for i, (yy, mm) in enumerate(months, 1):
        want = sum((r[7] or 0) for r in d['lists'].get((yy, mm), [[]])[1:]) if (yy, mm) in d['lists'] else 0
        got = y[f'{YC["ptot"]}{RD0 + i - 1}'].value or 0
        out.append((f'平台总费用 {yy}-{mm:02d}', got, round(want, 2)))
    zm = src[ZDM]
    for s in d['stations']:
        name = ALIAS.get(s['name'], s['name'])
        for i, (yy, mm) in enumerate(months, 1):
            rows = d['lists'].get((yy, mm))
            if not rows:
                continue
            want = round(sum((r[7] or 0) for r in rows[1:] if r[2].strip() == name), 2)
            got = zm[f'{MXC["tot"]}{mrow(s["no"], i)}'].value or 0
            if want or got:
                out.append((f'{s["name"]} {yy}-{mm:02d} 总费用', got, want))
    zj = src[ZJ]
    for i, row in enumerate(cash_rows(d)):
        r = R0 + i
        got = zj[f'{ZJc["bal"]}{r}'].value
        out.append((f'资金台帐第 {r} 行余额（{row[1]}）', got, row[12]))
    gj = src[GJ]
    tot = sum((gj[f'{GJc["amt"]}{R0 + i}'].value or 0) for i in range(len(d['bills'])))
    out.append(('电费账单合计', round(tot, 4), round(sum(b['amt'] for b in d['bills']), 4)))
    out.append(('月度底稿电费合计', round(sum((y[f'{YC["ce"]}{RD0 + i}'].value or 0) for i in range(N_MON)), 4),
                round(sum(b['amt'] for b in d['bills']), 4)))
    zd = src[ZDD]
    for s in d['stations']:
        out.append((f'{s["name"]} 投资成本', zd[f'{DC_["inv"]}{RD0 + s["no"] - 1}'].value or 0, s['inv'] or 0))
    zb = src[ZCB]
    out.append(('资产负债表核对（期末）', zb[f'B{ROWS["zc_chk"]}'].value or 0, 0))
    out.append(('资产负债表核对（年初）', zb[f'C{ROWS["zc_chk"]}'].value or 0, 0))
    for sh, colk, r1 in ((ZJ, ZJc['tip'], ZJ1), (GJ, GJc['tip'], GJ1), (ZC, ZCc['tip'], ZC1), (ZD, ZDc['tip'], ZD1), (DW, DWc['tip'], DW1)):
        ws = src[sh]
        red = [ws[f'{colk}{r}'].value for r in range(R0, r1 + 1)]
        red = [t for t in red if t and not str(t).startswith('注意') and not str(t).startswith('（')]
        out.append((f'{sh} 红字行数', len(red), 0))
    return out


if __name__ == '__main__':
    import extract114
    d = extract114.extract(sys.argv[1])
    for row in cash_rows(d):
        t, acct, memo, inc, outv, cat, party, st_, gm, peer, asset, note, bal = row
        print(t.date(), acct, (inc or 0) - (outv or 0), cat, party or '', st_ or '', gm or '', peer or '', asset or '', '|', memo[:30])
    print(parties(d))
    for line in confirm_lines(d):
        print('-', line)
