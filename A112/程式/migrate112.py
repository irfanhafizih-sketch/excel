"""A112 最新版：把她 2026-12-07 传的车队工作簿（车辆信息表、拉运／加气／修车／费用的样表、设置需求）和煤炭记账表里的基础资料搬进录入本：
12 台自有车（车辆信息表 6 台的证照、保险、挂车，另外 6 台只有车号）、2026 年 1 月拉运表出现过的外部车、驾驶员、往来单位（客户、供应商、加气站、
修理厂）、线路运价（道创、四标）。交易（1 月的拉运、加气、修车样表，煤炭的进销、收付款）不搬：车队那几张是 1 月的旧样表（3～4 月统计的），
煤炭账的欠款（截至 2026-11-03）写在「搬资料说明」，开账时填期初。只适用 2026-12-07 那次上传（表头有 assert）。
usage: python3 -I migrate112.py <原版资料夹>（只读，印出整理的结果）"""
import collections
import datetime as dt
import os
import re
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.comments import Comment
from layout112 import *

FLEET = '运输车队全套模板设置需求及原使用表格资料-2026.12.4(1).xlsx'
COAL = '2026年煤炭记账表-原使用表格.xlsx'
D = dt.date
OWN = ['新N' + x for x in '57886 55980 49152 49876 53823 43386 42082 43036 57198 53435 56897 58521'.split()]


def as_date(v):
    """her date cells: datetime, a serial number, or text like 2026年 7月 (a month = the 1st)"""
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 40000 < v < 60000:
        return D(1899, 12, 30) + dt.timedelta(days=int(v))
    m = re.match(r'\s*(\d{4})\s*年\s*(\d{1,2})\s*月', str(v))
    if m:
        return D(int(m.group(1)), int(m.group(2)), 1)
    return None


def txt(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return s or None


def plate(v):
    s = txt(v)
    if s is None:
        return None
    return s if not s.isdigit() else '新N' + s


def short(name):
    """艾尼瓦尔.牙生 → 艾尼瓦尔 (her daily sheets use the given name)"""
    s = txt(name)
    return s.split('.')[0] if s else s


def load(src):
    fleet = load_workbook(os.path.join(src, FLEET), data_only=True)
    coal = load_workbook(os.path.join(src, COAL), data_only=True)
    out = {'notes': [], 'questions': []}
    # ------------------------------------------------------------ 车辆信息表：主车一行、挂车在下面一行
    ws = fleet['车辆信息表']
    assert ws['C2'].value == '车号' and ws['L3'].value == '保险公司' and ws['AA2'].value == '驾驶员', 'vehicle sheet layout changed'
    vehicles, persons = [], collections.OrderedDict()
    main = None
    for r in range(4, ws.max_row + 1):
        no = plate(ws[f'C{r}'].value)
        if not no:
            continue
        seq = ws[f'A{r}'].value
        keep = '；'.join(f'{lab}：{txt(ws[c + str(r)].value)}' for lab, c in (('行驶证', 'G'), ('营运证', 'I'), ('加气本', 'K'))
                        if txt(ws[c + str(r)].value))
        row = dict(no=no, own='自有', owner=txt(ws[f'B{r}'].value), corp=txt(ws[f'D{r}'].value), keep=keep or None,
                   d_xs=as_date(ws[f'E{r}'].value), d_yy=as_date(ws[f'H{r}'].value), d_jq=as_date(ws[f'J{r}'].value),
                   _src=f'车辆信息表第 {r} 行')
        if seq is not None:                                 # 主车
            main = no
            full = txt(ws[f'AA{r}'].value)
            drv = short(full)
            phone = txt(ws[f'AB{r}'].value)
            row.update(drv=drv, phone=phone, ins=txt(ws[f'L{r}'].value),
                       jq_s=as_date(ws[f'M{r}'].value), jq_e=as_date(ws[f'N{r}'].value), jq_a=ws[f'O{r}'].value, tax=ws[f'P{r}'].value,
                       sy_s=as_date(ws[f'Q{r}'].value), sy_e=as_date(ws[f'R{r}'].value), sy_a=ws[f'S{r}'].value,
                       yw_s=as_date(ws[f'T{r}'].value), yw_e=as_date(ws[f'U{r}'].value), yw_a=ws[f'V{r}'].value,
                       sz=ws[f'X{r}'].value, sj=ws[f'Y{r}'].value, cs=ws[f'Z{r}'].value)
            if drv:
                persons[drv] = dict(name=drv, veh=no, phone=phone, note=(f'车辆信息表写「{full}」' if full != drv else None))
        else:                                               # 挂车（新NF793 没写「挂」，在新N42082 下面那一行，当挂车）
            row.update(kind='挂车', main=main)
        vehicles.append(row)
    assert len([v for v in vehicles if v.get('kind') != '挂车']) == 6, 'expected 6 main vehicles'
    have = {v['no'] for v in vehicles}
    # 设置需求那一页的 12 台自有车：车辆信息表没有的只有车号
    req = fleet['设置需求及一些表格内容']['A12'].value
    nums = re.findall(r'\d+\.(\d{5})', req or '')
    assert ['新N' + n for n in nums] == OWN, nums
    # 日常样表里自有车的驾驶员（加气、修车、费用、拉运）
    daily_drv = collections.defaultdict(collections.Counter)
    for sh, pc, dc, r0 in (('加气支出', 'C', 'B', 3), ('费用支出', 'C', 'B', 4), ('修车费', 'A', 'D', 3)):
        w = fleet[sh]
        for r in range(r0, w.max_row + 1):
            p_, d_ = plate(w[f'{pc}{r}'].value), txt(w[f'{dc}{r}'].value)
            if p_ and d_ and p_.startswith('新N'):
                daily_drv[p_][d_] += 1
    w = fleet['五团到阿拉尔-道创']
    assert w['D2'].value == '车号' and w['M2'].value == '单价', 'Daochuang sheet layout changed'
    ext = collections.OrderedDict()
    trips = collections.Counter()
    for r in range(3, w.max_row + 1):
        if not isinstance(w[f'A{r}'].value, (int, float)):
            continue
        p_, d_ = plate(w[f'D{r}'].value), txt(w[f'C{r}'].value)
        if not p_:
            continue
        trips[p_] += 1
        if d_:
            daily_drv[p_][d_.rstrip('.')] += 1
    w4 = fleet['四标-']
    assert w4['D2'].value == '车号' and w4['P2'].value == '料单价含票', 'Sibiao sheet layout changed'
    for r in range(3, w4.max_row + 1):
        if not isinstance(w4[f'A{r}'].value, (int, float)):
            continue
        p_, d_ = plate(w4[f'D{r}'].value), txt(w4[f'C{r}'].value)
        if not p_:
            continue
        trips[p_] += 1
        if d_:
            daily_drv[p_][d_] += 1
    for no in OWN:
        if no in have:
            continue
        drv = daily_drv[no].most_common(1)[0][0] if daily_drv[no] else None
        vehicles.append(dict(no=no, own='自有', drv=drv, _src='设置需求的自有车清单（车辆信息表没有这台）'))
        if drv and drv not in persons:
            persons[drv] = dict(name=drv, veh=no)
    # 外部车：1 月道创、四标样表出现过、不在 12 台自有车里的
    for p_, n in trips.most_common():
        if p_ in OWN or p_ in have:
            continue
        drv = daily_drv[p_].most_common(1)[0][0] if daily_drv[p_] else None
        ext[p_] = dict(no=p_, own='外部', drv=drv, note=f'2026年1月道创、四标的样表拉过 {n} 车（车主、结算单位、结算方式要补）',
                       _src='五团到阿拉尔-道创、四标- 两张样表')
    vehicles += list(ext.values())
    out['vehicles'] = vehicles
    out['persons'] = list(persons.values())
    # ------------------------------------------------------------ 往来单位
    units = [
        dict(name='道创公司', type='客户', contact='刘荣', note='五团到阿拉尔连砂石运费（样表备注：票刘荣收）'),
        dict(name='四标项目部', type='客户', contact='孙姐', note='别跌里中四标：碎石、沙子运费＋料款（样表「四标-」）'),
        dict(name='乌什县宏顺建材', type='客户', contact='辛总', note='煤款（煤炭记账表「辛总宏顺」）'),
        dict(name='阿瓦提华腾水泥', type='客户', contact='刘总', rate=0.13, note='煤款（煤炭记账表「阿瓦提刘总」，税点 13%）'),
        dict(name='别迭里项目部', type='客户', contact='程亚祥', note='煤款（煤炭记账表「别迭里」；跟四标项目部是不是同一家要确认）'),
        dict(name='图木舒克', type='客户', note='散户（煤炭记账表「散户」）'),
        dict(name='广播文旅局', type='客户', note='散户（煤炭记账表「散户」2026.11.3）'),
        dict(name='天池张旭萍', type='供应商', note='煤（煤炭进货表「天池-张旭萍」）'),
        dict(name='佘总', type='供应商', note='煤（煤炭进货表）'),
        dict(name='阿拉尔捷威能源', type='加气站', note='加气签字挂账（加气支出样表）'),
        dict(name='阿克苏利莱依稀来其', type='加气站', note='加气（加气支出样表，现金）'),
        dict(name='五团', type='修理厂', note='修车签字挂账（修车费样表，2026.1.29 对账 4030 元）'),
        dict(name='阿克苏老杨', type='修理厂', note='修车签字挂账（修车费样表）'),
        dict(name='阿克苏小松电器', type='修理厂', note='修车签字挂账（修车费样表）'),
    ]
    out['units'] = units
    # ------------------------------------------------------------ 线路运价（1 月样表的价，要确认现在的）
    out['routes'] = [
        dict(name='道创 鸿盛达-K1', cust='道创公司', **{'from': '鸿盛达'}, to='K1备料场', goods='连砂石', dist=130, way='按方', coef=2.1, price=44.2,
             note='1 月初系数 2.14，后来 2.1'),
        dict(name='道创 金坤-K1', cust='道创公司', **{'from': '金坤'}, to='K1备料场', goods='连砂石', dist=130, way='按方', coef=2.1, price=44.2),
        dict(name='道创 金坤-K7', cust='道创公司', **{'from': '金坤'}, to='K7备料场', goods='连砂石', dist=135, way='按方', coef=2.1, price=45.9),
        dict(name='四标 千泉-碎石', cust='四标项目部', **{'from': '乌什县千泉料场'}, to='别跌里中四标', goods='碎石', dist=150, way='按方', coef=1.6,
             perkm=0.7, mway='按吨', mprice=30, note='运价＝150 公里×0.7＝105 元／方；料款按净重×30（料单价含票）'),
        dict(name='四标 黄羊滩-沙子', cust='四标项目部', **{'from': '温宿黄羊滩'}, to='别跌里中四标', goods='沙子', dist=250, way='按方', coef=1.6,
             perkm=0.55, mway='按吨', mprice=20, note='运价＝250 公里×0.55＝137.5 元／方；料款按净重×20'),
    ]
    # ------------------------------------------------------------ 煤炭账截至 2026-11-03 的欠款（只写说明，开账时填期初）
    c1 = coal['辛总宏顺']
    assert c1['B23'].value == '未付合计', 'coal sheet layout changed'
    owe = [('乌什县宏顺建材', '他欠我们（应收）', c1['G23'].value, '辛总宏顺：2026.10.14、10.15 两车 未付合计（2026.11.3 统计）'),
           ('广播文旅局', '他欠我们（应收）', coal['散户']['L5'].value, '散户：2026.11.3 一车，发票已开'),
           ('图木舒克', '他欠我们（应收）', coal['散户']['L3'].value, '散户：2026.1.2 两车还差的（2026.4.10 统计）'),
           ('天池张旭萍', '我们欠他（应付）', 45250, '煤炭进货表：2056年11月3日已对账张旭萍合计45250元未付（「2056」应该是 2026）'),
           ('佘总', '我们欠他（应付）', coal['煤炭进货表']['K36'].value, '煤炭进货表佘总那一块「煤款未付」合计（已对账）')]
    out['owe'] = owe
    return out


# ===================================================================== write into the entry book
def note(cell, text):
    if text:
        c = Comment(text, 'A112')
        c.width, c.height = 300, 90
        cell.comment = c


def apply(wb, data):
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = '宝航公司'
    sheets = [('vehicles', CLV, CLc), ('persons', RY, RYc), ('units', DW, DWc), ('routes', XL, XLc)]
    for key, sh, cmap in sheets:
        ws = wb[sh]
        for i, row in enumerate(data[key]):
            r = R0 + i
            for k, v in row.items():
                if k.startswith('_') or v is None:
                    continue
                ws[f'{cmap[k]}{r}'] = v
            if row.get('_src'):
                note(ws[f'{cmap["note"]}{r}'], '来源：' + row['_src'])
    note_sheet(wb, data)


def note_sheet(wb, data):
    ws = wb.create_sheet('搬资料说明', 1)
    ws.sheet_properties.tabColor = 'FF7F7F7F'
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 120
    from openpyxl.styles import Font, Alignment
    ws['A1'] = 'A112 · 搬资料说明（2026-12-07 她传的车队工作簿、煤炭记账表）'
    ws['A1'].font = Font(bold=True, size=14)
    own = [v for v in data['vehicles'] if v['own'] == '自有' and v.get('kind') != '挂车']
    trailers = [v for v in data['vehicles'] if v.get('kind') == '挂车']
    ext = [v for v in data['vehicles'] if v['own'] == '外部']
    detail = [v['no'] for v in own if v.get('jq_e') or v.get('d_xs')]
    bare = [v['no'] for v in own if not (v.get('jq_e') or v.get('d_xs'))]
    secs = [
        ('一、搬了什么', [
            f'【车辆信息】：自有车 {len(own)} 台（设置需求页的 12 个车牌）。车辆信息表有资料的 {len(detail)} 台（{"、".join(detail)}）照抄车主、挂靠公司、'
            f'行驶证／营运证／加气本审验日期（只写年月的＝那个月月底到期）、证件存放、保险公司、交强险／商业险／意外险起止和金额、车船税、三者／司机／车损保额、驾驶员和电话；'
            f'它们的挂车 {len(trailers)} 台另起一行（车型＝挂车、所属主车），新NF793 没写「挂」，在新N42082 下面那一行，当它的挂车。'
            f'另外 {len(bare)} 台（{"、".join(bare)}）车辆信息表没有，只有车号（驾驶员按 1 月的加气、修车样表）。',
            f'外部车 {len(ext)} 台：2026 年 1 月道创、四标两张样表拉过的、不在 12 台自有车里的车牌，驾驶员写拉得最多的那一个；车主、结算单位（运费付给谁）、'
            f'结算方式（扣费用／只结运费）、运价扣减都要补（现在每一行有橙色「注意」）。',
            f'【人员】：自有车的驾驶员 {len(data["persons"])} 人，用日常样表的写法（艾尼瓦尔、艾尔肯，车辆信息表写的全名在备注），常开车号、电话照车辆信息表。'
            '基本工资、提成、期初备用金、期初欠的工资都没资料，空着。',
            f'【往来单位】：{len(data["units"])} 个：客户（道创公司、四标项目部、煤炭的乌什县宏顺建材、阿瓦提华腾水泥、别迭里项目部、图木舒克、广播文旅局）、'
            '供应商（天池张旭萍、佘总）、加气站（阿拉尔捷威能源、阿克苏利莱依稀来其）、修理厂（五团、阿克苏老杨、阿克苏小松电器：修车样表里签字挂账的）。期初都空着。',
            '【线路运价】：道创 鸿盛达-K1、金坤-K1（130 公里，按方，系数 2.1，44.2 元／方）、金坤-K7（135 公里，45.9）；四标 千泉-碎石（按方，系数 1.6，'
            '150 公里×0.7＝105 元／方，料单价 30 按吨）、黄羊滩-沙子（250 公里×0.55＝137.5，料单价 20）。是 1 月样表的价；外部车运价、司机提成单价样表没有，空着。',
            '【基础资料】：账套名称＝宝航公司，资金账户、收支类别用预设的（宝航0829对公、许正权建行卡7416、现金、许微信、诚航微信、李娟卡），期初余额空着。',
        ]),
        ('二、没搬的', [
            '车队工作簿的拉运（道创 424 车、四标 31 车）、加气、修车、费用：是 2026 年 1 月的样表（3～4 月统计的），只拿来设计格式，也用来验算新帐套算出来的数跟她的表一样'
            '（程式 samples112.py，一行一行填进新帐套算一次，934 项都对）：四标运费 106,452.01、料款 31,600.80；道创她算了运费的每一车都一样，合计 357,160.17'
            '（她每一车没四舍五入，加起来 357,160.19）；加气 36,574.24（每一笔四舍五入到分，她的 36,574.25）；费用 659；修车 8,070；五团签字挂账 4,030；'
            '宏顺煤款 279,678.80、阿瓦提 63,611.80；进货天池张旭萍 91,307.10、佘总 12,274、运费 21,745.20。',
            '她的表上对不上的（新帐套按每一行算）：修车费 1 月总计写 8,060，每一行加起来 8,070（新N53823 的小计写 1,165，那几行加起来 1,175）；'
            '加气汇总表新N43386 写 7,597，每一行加起来 7,596.18；加气表有几行日期打成 1900 年（1 月 4 日、1 月 7 日）或「1月20」，验算时当 2026 年 1 月那一天。',
            '煤炭记账表的进货、销售、收付款：开账以后的在新帐套记（商贸进货、商贸销售、资金台帐），开账前没结清的在【往来单位】填期初（见三）。',
        ]),
        ('三、煤炭账截至 2026-11-03 的欠款（开账那天还没结的，填到【往来单位】的期初应收／期初应付）', [
            f'{n}：{d} {a:,.2f}（{s}）' for n, d, a, s in data['owe']
        ] + ['别迭里 2026.7.2 那一车（58521，31.92 吨）没写单价，还没算钱。']),
        ('四、要确认的', [
            '开账日期（现在是 2027-01-01）：从哪天开始用这套帐；各账户那天的余额、往来单位的期初（上面三）、司机手上的备用金和欠的工资。',
            '12 台自有车里车辆信息表没有的 6 台（新N57886、新N55980、新N43386、新N43036、新N53435、新N56897）的证照、保险日期、挂车、驾驶员。',
            '车辆的原值、购置日期（要算折旧就填；不填不算折旧）。',
            '外部车的车主、结算单位、结算方式（扣费用或只结运费）、运价（跟线路的外部车运价不一样就填运价扣减）。',
            '司机的工资：按车（基本工资）还是按趟（线路的提成单价），各多少。',
            '线路的运价、系数现在还是不是样表那样；四标项目部跟别迭里项目部是不是同一家。',
            '「五团」「阿克苏老杨」这些修理厂、加气站的名字（拉运、费用登记要写一样的才对得上）。',
            '道创的样表有几车写了单价、没写系数和方数（她还没算运费）：新帐套选了线路就按线路的系数算方数和运费；要是那几车不算钱，运费那一格填 0。',
        ]),
    ]
    x = 3
    for head_, lines in secs:
        ws.cell(x, 1, head_).font = Font(bold=True, size=12)
        x += 1
        for line in lines:
            c = ws.cell(x, 2, line)
            c.alignment = Alignment(wrap_text=True, vertical='top')
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1


if __name__ == '__main__':
    d = load(sys.argv[1])
    for k in ('vehicles', 'persons', 'units', 'routes'):
        print(k, len(d[k]))
        for row in d[k]:
            print('  ', {a: b for a, b in row.items() if b is not None and not a.startswith('_')})
    for o in d['owe']:
        print('owe', o)
