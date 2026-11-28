"""A093 把 extract93 整理好的 10 月资料写进录入本（【供应商】93 家、【进货明细】一笔一行），加第二张「搬资料说明」；
verify() 用合并验算算好的值跟她的《2026年10月支出汇总表》对数。只适用 2026-11-28 那次上传。"""
import datetime as dt
from collections import OrderedDict, defaultdict
from openpyxl.comments import Comment
from openpyxl.styles import Alignment
import extract93
from layout93 import *
from common import *

NOTE = '搬资料说明'


def load(path):
    return extract93.extract(path)


def xround(x, n=2):
    """Excel / LibreOffice ROUND: 先取 15 位有效数字，再四舍五入（0.5 往外）"""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(f'{x:.15g}').quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def _default_amt(l):
    """the 金额 the entry formula would give (None = the formula gives nothing)"""
    q = l['sqty'] if l['sqty'] is not None else l['qty']
    if q is None or l['price'] is None:
        return None
    return xround(q * l['price'], 2)


def fill_entry(X):
    def f(wb):
        ws = wb[GY]
        c = GYc
        for i, s in enumerate(X['suppliers']):
            r = R0 + i
            ws[f'{c["name"]}{r}'] = s['name']
            ws[f'{c["item"]}{r}'] = s['item']
            ws[f'{c["tax"]}{r}'] = s['tax'] or None
            ws[f'{c["way"]}{r}'] = s['way']
            ws[f'{c["payee"]}{r}'] = s['payee']
            ws[f'{c["acct"]}{r}'] = s['acct']
            ws[f'{c["bank"]}{r}'] = s['bank']
            ws[f'{c["note"]}{r}'] = s['note']
        assert len(X['suppliers']) <= N_GY
        ws = wb[JH]
        c = JHc
        lines = X['lines']
        assert len(lines) <= N_JH
        for i, l in enumerate(lines):
            r = R0 + i
            ws[f'{c["date"]}{r}'] = dt.datetime(l['date'].year, l['date'].month, l['date'].day)
            for k in ('sup', 'doc', 'style', 'name', 'color', 'pcs', 'qty', 'unit', 'price', 'note'):
                v = l[k]
                if v is not None:
                    ws[f'{c[k]}{r}'] = v
            if l['sqty'] is not None:
                ws[f'{c["sqty"]}{r}'] = l['sqty']
            d = _default_amt(l)
            if d is None or abs(d - l['amt']) > 1e-9:
                ws[f'{c["amt"]}{r}'] = l['amt']
            ws[f'{c["note"]}{r}'].comment = Comment(f'来源：{l["src"]}', '搬资料')
        note_sheet(wb, X)
    return f


def fill_report(X):
    def f(wb):
        from rbase93 import HOME, MX
        from report93 import MX_SEL
        wb[HOME]['B4'] = dt.datetime(2026, 10, 1)
        wb[HOME]['E4'] = dt.datetime(2026, 10, 31)
        wb[MX][MX_SEL['sup']] = '中铭纺织'
    return f


def per_supplier(X):
    out = OrderedDict()
    for s in X['suppliers']:
        out[s['name']] = dict(s=s, all=0.0, oct=0.0, n=0, other=defaultdict(float))
    for l in X['lines']:
        o = out[l['sup']]
        o['all'] += l['amt']
        o['n'] += 1
        if (l['date'].year, l['date'].month) == (2026, 10):
            o['oct'] += l['amt']
        else:
            o['other'][(l['date'].year, l['date'].month)] += l['amt']
    return out


HOW = [
    '支出汇总表（第 3～103 行）每一家 → 【供应商】：名称、项目、税点、收款方式（→ 结算方式）、收款单位、账号、开户行照抄；'
    '月份不是「10月」的写在备注。缴税、社保（第 7～10 行）、三张工资表（第 99～101 行）、李总明细（第 102 行）不是供应商，没搬。',
    '每家的对账单 → 【进货明细】：对账单上每一笔有金额的行搬一行（合计、小计、上期结欠、客户来款、只有件数尺码没有金额的行没搬）；'
    '日期、单号空着的照上一行（她的表、对方的系统都是这样写）。每一行【进货明细】的备注格有批注写着它在原表的哪一张、第几行。',
    '对方的数量和结算数量不一样的（扣空差、标签数量和结算数量、开单数和结算数）：数量填前一个、结算数量填后一个；金额照原表（东粤按单四舍五入到元、'
    '电费没有四舍五入），跟「结算数量×单价」差 1 元以上的有橙色「注意」（只有 2 行：电费第 3 个表 +1、创达印花 10/18 按数量 228 算的）。',
    '日期：东晟写成 10.02、10.1（＝10 月 10 日）的照前后顺序换成日期；金丰「10月6号」、三彩「10-18」、永恒线业「10.2」这种文字也换成日期；'
    '华新纽扣只写「2026/10/」的记 10/31；没有日期的（支出汇总表直接填的数字、鼎盖裁床、货拉拉、厂房租金电费水费）记 10/31。',
    '加工厂（洪海、许振彬、凯利、衣皇、熠伟、中胜、隆盛、豪东、绘杰）：日期按「出货时间」（来货的那天），外发日期写在备注；'
    '还没对数（结算数空着、金额 0）的也搬了一行，结算数量填 0。衣皇的计时返修原表是正数、合计时减掉，这里记负数。',
    '对账单里另外加的税点（秀泰 6%、艺彩 8%、达熙 8%）是一行金额，照搬；这三家【供应商】的税点是 0（跟她的汇总表一样），税额不会重复算。',
    '支出汇总表直接填数字、没有对账单的（别致纺织、鹏展、阳光修色、全球通…）一笔一行，=456+198 这种拆成几行；货拉拉（D76＝33 笔加起来）搬 33 行。'
    '厂房电费照「厂房租金明细」：4 个电表（单价×度数）、电损、基本电费 6 行。',
    '祥瑞服装、宏雅纺织：她的 10 月对账金额是对方的「货款明细」（每单四舍五入到元），比各行金额加起来多 0.10、0.17，补一行「抹零」，合计才跟她的一样。'
    '金丰辅料：她的 6,120.6＝10 月 5,120.6＋8 月份 1,000，8 月份那 1,000 记一行 2026-08-31。',
]
CONFIRM = [
    '广州艺彩纺织：她的合计公式（J28＝J3+J4+J14+J15+J24+J25+J26+J27）少加了 J5（10/3 26皮粉 9.8KG×39＝382.2），新账有算这一行，'
    '所以多 382.2。是漏加了，还是这一行不用付？不用付就把【进货明细】那一行删掉。',
    '杰之盛纺织：10 月退货比进货多，对账单合计 -11,646.50，她的汇总表这一家没有填对账金额。新账照对账单搬，对账金额是负数（对方欠我们）。',
    '裙紫纺织：对方 10/9 的「应收调整」-100（补损 10 米）她的 10 月对账金额没有扣（她用的是各行金额 75,329.10，对方算的欠款是 75,275）。'
    '要扣就在【进货明细】加一行 -100。',
    '有几家的 10 月对账单包括别的月份的货（黄欢炒粉 9/23～11/20、倾情 11 月退布、朋诚 11 月的货、联昊通 8～10 月、杨文龙 9 月、金丰 8 月份、'
    '许振彬 11/2 出货那一批）：新账按日期记，所以报表看 10 月的时候比她的汇总表少（或多），看下面那张表的「不在 10 月的」。'
    '要跟对方对数，【供应商明细】选对方对账单的起止日期就一样。',
    '供应商的税点、结算方式、收款单位、账号照她的汇总表填了，联系人、电话空着；名称跟她的汇总表一样（「10月份厂房租金」改成「厂房租金」，'
    '加工厂去掉中间的空格）。',
]


def note_sheet(wb, X):
    ws = wb.create_sheet(NOTE, 1)
    ws.sheet_properties.tabColor = TAB_GREEN
    widths(ws, {'A': 6, 'B': 22, 'C': 16, 'D': 15, 'E': 15, 'F': 12, 'G': 15, 'H': 30, 'I': 60})
    title(ws, '搬资料说明（2026-11-28 上传的《弛得开供应商汇总表2026.10》）', 'I')
    lines = X['lines']
    oct_ = sum(l['amt'] for l in lines if (l['date'].year, l['date'].month) == (2026, 10))
    her = sum(s['d'] for s in X['suppliers'])
    note(ws, f'搬了 {len(X["suppliers"])} 家供应商、{len(lines):,} 行进货明细，合计 {sum(l["amt"] for l in lines):,.2f}'
             f'（她的 10 月对账金额加起来 {her:,.2f}，差的是杰之盛 -11,646.50 和艺彩 +382.20，见下面）；其中来货日期在 10 月的 {oct_:,.2f}。',
         'I', height=36)
    r = 4
    section(ws, r, '一、怎么搬的')
    r += 1
    for t in HOW:
        ws.merge_cells(f'A{r}:I{r}')
        cell = ws.cell(r, 1, t)
        cell.font, cell.alignment = F_PLAIN, A_WRAP
        ws.row_dimensions[r].height = 16 * (1 + len(t) // 95)
        r += 1
    r += 1
    section(ws, r, '二、要她确认的')
    r += 1
    for i, t in enumerate(CONFIRM, 1):
        ws.merge_cells(f'A{r}:I{r}')
        cell = ws.cell(r, 1, f'{i}. {t}')
        cell.font, cell.alignment = F_PLAIN, A_WRAP
        ws.row_dimensions[r].height = 16 * (1 + len(t) // 95)
        r += 1
    r += 1
    section(ws, r, '三、每一家跟她的汇总表对数（她的 10 月对账金额＝支出汇总表 D 列）')
    r += 1
    heads(ws, r, 'A', ['行', '供应商', '项目', '她的10月对账金额', '搬过来的合计', '差额', '其中10月来货', '不在10月的', '说明'], height=30)
    r += 1
    ps = per_supplier(X)
    skipped = X['skipped']
    for nm_, o in ps.items():
        s = o['s']
        diff = round(o['all'] - s['d'], 2)
        other = '；'.join(f'{y}-{m:02d} {a:,.2f}' for (y, m), a in sorted(o['other'].items()) if abs(a) >= 0.005)
        why = extract93.EXPLAIN.get(nm_, '')
        if not why and abs(diff) < 0.005:
            why = '一样'
        if nm_ in skipped:
            why += f'（对账单上 {len(skipped[nm_])} 行没有金额，没搬）'
        vals = [s['r'], nm_, s['item'], s['d'], round(o['all'], 2), diff, round(o['oct'], 2), other, why]
        for k, v in enumerate(vals, 1):
            cell = ws.cell(r, k, v)
            cell.font, cell.border = F_PLAIN, BORDER
            if k in (4, 5, 6, 7):
                cell.number_format = MONEY
            if k in (8, 9):
                cell.alignment = A_WRAP
        if abs(diff) >= 0.005:
            for k in (6, 9):
                ws.cell(r, k).font = F_WARN
        ws.row_dimensions[r].height = max(16, 15 * max(1 + len(other) // 26, 1 + len(why) // 50))
        r += 1
    tot = [None, '合计', None, her, round(sum(o['all'] for o in ps.values()), 2), round(sum(o['all'] for o in ps.values()) - her, 2),
           round(oct_, 2), None, None]
    for k, v in enumerate(tot, 1):
        cell = ws.cell(r, k, v)
        cell.font, cell.border, cell.fill = F_TOTAL, BORDER, FILL_TOTAL
        if k in (4, 5, 6, 7):
            cell.number_format = MONEY
    r += 2
    section(ws, r, '四、没搬的')
    r += 1
    items = [f'{v}（支出汇总表第 {k} 行）' for k, v in extract93.NOT_SUPPLIER.items()]
    ws.merge_cells(f'A{r}:I{r}')
    t = '不是供应商：' + '、'.join(items) + '。'
    cell = ws.cell(r, 1, t)
    cell.font, cell.alignment = F_PLAIN, A_WRAP
    ws.row_dimensions[r].height = 16 * (1 + len(t) // 95)
    r += 1
    t = ('没有用到的表：' + '、'.join(extract93.NOT_SHEETS) + '（工资表、发放工资、李总明细、建行明细、Sheet1 裁床记录、'
         'Sheet2 是我们当供应商给客户的对账，都不是供应商来货）。')
    ws.merge_cells(f'A{r}:I{r}')
    cell = ws.cell(r, 1, t)
    cell.font, cell.alignment = F_PLAIN, A_WRAP
    ws.row_dimensions[r].height = 16 * (1 + len(t) // 95)
    r += 1
    t = ('对账单上别的月份、已经结清的部分（恒泰颗粒 2025～2026 年 9 月以前、华新纽扣 8～9 月、鼎盖裁床 9 月（11/12 已付）、合诚压花 8～9 月）'
         '不在她的 10 月对账金额里，没搬。')
    ws.merge_cells(f'A{r}:I{r}')
    cell = ws.cell(r, 1, t)
    cell.font, cell.alignment = F_PLAIN, A_WRAP
    ws.row_dimensions[r].height = 16 * (1 + len(t) // 95)
    ws.freeze_panes = 'A4'
    return ws


def verify(X, src):
    """合并验算算好的值：录入本每一家的金额、行数、红字，报表本 10 月的汇总 跟 extract93 整理的一样"""
    from rbase93 import LB, L0, HOME
    from report93 import LBc
    ok = 0
    bad = []
    ws = src[JH]
    c = JHc
    per = defaultdict(float)
    n = 0
    red = 0
    for i in range(len(X['lines']) + 5):
        r = R0 + i
        if ws[f'{c["ok"]}{r}'].value == 1:
            per[ws[f'{c["sup"]}{r}'].value] += ws[f'{c["amt"]}{r}'].value or 0
            n += 1
        red += ws[f'{c["err"]}{r}'].value or 0
    want = per_supplier(X)
    for nm_, o in want.items():
        if abs(per.get(nm_, 0) - o['all']) < 0.005:
            ok += 1
        else:
            bad.append((nm_, per.get(nm_, 0), o['all']))
    print('进货明细：算进报表的行', n, '应该', len(X['lines']), '红字', red, '每家金额一样', ok, '家，不一样', bad)
    lb = src[LB]
    oct_ok = 0
    for i, (nm_, o) in enumerate(want.items(), 1):
        rr = L0 + i - 1
        assert lb[f'{LBc["name"]}{rr}'].value == nm_, (lb[f'{LBc["name"]}{rr}'].value, nm_)
        got = lb[f'{LBc["mh"]}{rr}'].value or 0
        if abs(got - o['oct']) < 0.005:
            oct_ok += 1
        else:
            print('  10 月不一样', nm_, got, o['oct'])
    h = src[HOME]
    tot = sum(o['oct'] for o in want.values())
    print('报表本列表 10 月每家一样', oct_ok, '/', len(want), '；首页 10 月对账金额', h['D11'].value, '应该', round(tot, 2), '核对', h['D14'].value)
    print('首页 红字', h['H8'].value, '注意', h['H9'].value, '供应商红字', h['H11'].value)
    return not bad and oct_ok == len(want) and n == len(X['lines']) and red == 0
