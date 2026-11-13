"""A013 门窗业: move the 2026-11-13 upload (前期投入整理 + 3 份手写流水账转录表, read and checked by extractmc.extract()) into the
entry book. Only for that upload: the counts and totals the extraction reports are asserted, every row keeps its source in a cell
comment on 备注, and a second sheet 「搬资料说明」 says what was moved, how, what did not add up, what was left out and what to ask.
  load(folder) -> the extraction dict;  apply(wb, x) writes it into a freshly built entry book;  verify(src, x) compares the
  recalculated merged copy with the extraction's own totals (by kind, item, month; investments; fixed assets; 赊销; balances)."""
import collections
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
from layoutmc import *

COMPANY = '星河门窗厂'            # 手写稿 S02 的抬头，待确认
ACC_MAIN = '管钱人（资金保管）'
ACC_ADV = '代垫报销人'
KIND_CAT = {'sale_cash': '现款销售', 'collect': '收客户款', 'sale_refund': '销售退款', 'purchase_cash': '现付进货',
            'pay_supplier': '付供应商款', 'supplier_refund': '现付进货', 'asset': '购置设备', 'owner_in': '股东投入',
            'owner_out': '股东取款', 'loan_in': '借入款', 'loan_out': '归还借款', 'other_recv': '其他往来', 'other_pay': '其他往来',
            'transfer': '内部转账'}
ITEM_CAT = {'工资': '工资', '伙食生活': '伙食生活', '运费物流': '运费物流', '差旅交通': '差旅交通', '房租': '房租', '水电费': '水电费',
            '通讯网费': '通讯网费', '办公用品': '办公用品', '招待烟酒茶': '招待烟酒茶', '安装费': '安装费', '维修防水': '维修防水',
            '广告': '广告', '证照税费': '证照税费', '销售返利': '销售返利', '其他': '其他费用'}
PTYPE = {'客户': '客户', '供应商': '供应商', '员工': '员工', '个人': '个人', '个人/客户': '客户', '员工/客户': '客户', '其他': '其他'}
FA_CAT = {'GD001': '厂房设备', 'GD002': '车辆', 'GD003': '机器设备', 'GD004': '机器设备', 'GD005': '办公设备', 'GD006': '办公设备',
          'GD007': '车辆', 'GD008': '机器设备'}
FA_SRC = {'GD001': '期初', 'GD002': '实物出资'}
FLAG_TXT = {'checked_photo': '看过原图改判', 'doubtful': '存疑', 'date_order': '日期跟前后行不顺（照原文）'}
# the coordinator's decisions on the extraction (all to be confirmed with her)
DECISIONS = [
    '201621 第 19、20 页 6.7、6.8 两笔黄华江房租各 50,000：按重复登记，只记 6.8 那一笔（6.7 写在进货栏的没记）。',
    '1.16 红笔补记的「收力哥 9,204」记了收款；1.15 补写在表头、有红叉的「支付欧斯雅门窗 6,501」没记。',
    '转录跟原图、她自己的合计对不上的，按原图和合计改：11.25 新河 1,502（转录 1,602）、1.21 遵义铝材 5,015、3.27 五金 16.5、9.12 凤铝 8,310（存疑）。',
    '5.14「买车」4,520 和 9.2 切割机 1,480 记固定资产（小额工具要不要直接记费用，待确认）。',
    '11.22 转账收「韦总」13,200 记成销售（现款销售）；是不是韦的投资款，待确认。',
    '收款没写客户、只写了楼盘的，往来单位用楼盘名（客户写法统一过，原来的写法在往来单位的备注里）。',
    '后来收的钱比记下的欠款多的（例如 6.28 收张学辉 8,600、欠 8,360），拆成收回欠款＋多出的一笔现款销售。',
]
OWN = [
    '所有收付都记在「管钱人（资金保管）」账户（原表就是管钱人一个人收付）；开账余额 377,000＝252,000（15.2 万周转金＋10 万增投，流水第一页 11.5 页眉）'
    '＋125,000（30 万增资原稿已投的现金：王 110,000、韦 15,000）。「代垫报销人」期初 0，原表没有他垫付的记录，名字待填。',
    '收支类别：收款都当「现款销售」（原表没有订单金额）；写了「下欠／欠 X」的记【销售登记】（当天收的＋欠的），当天收的和后来的尾款记「收客户款」；'
    '退订金、退款记「销售退款」（冲减销售）；卖废铝、废料、纸壳记「卖废料」；付材料、成品、订金记「现付进货」；高登铝材 11.13 赊的 147,206 记【进货登记】，'
    '后面三次付款记「付供应商款」；费用按原表的项目（其他＝其他费用）；买设备记「购置设备」、填固定资产编号。',
    '前期投资照「前期投资整理」「增资分配复核」：王最初 480,000、韦最初 200,000、徐最初 120,000（实缴 0，已撤股）、中途增投 100,000（出资方待分配，'
    '不编造出资人）、30 万增资王 211,765（已投 110,000）、韦 88,235（已投现金 15,000＋车 8,000，车记固定资产 GD002，拆成两行）。实缴合计 913,000＝开账的'
    '资金 377,000＋固定资产 536,000，所以开账倒算的未分配利润是 0。持股比例照原稿：王 60、韦 25（徐退出），只是显示，不改历史出资额。',
    '固定资产：GD001 原有厂房设备及库存（购厂）528,000（按这次的要求作固定资产；64.8 万购厂价里含徐的 12 万实物、没付现金）、GD002 车辆（韦实物出资）'
    '8,000，来源「期初」「实物出资」，从开账那个月起提折旧；GD003～GD008 是这一段买的（来源「购置」，买的下一个月起提）。折旧月数（购厂 120、机器 60、'
    '电脑软件 36、车 48 个月）和残值率 5% 都是占位，要按实际改。',
    '开账库存 0（原来的库存按要求算在 52.8 万的固定资产里），【月末库存】没有盘点数，进货都当当月用掉了。',
    '往来单位：转录里出现的客户、供应商、员工、个人 170 个，名称统一过，原来的写法写在备注里；「个人/客户」「员工/客户」两个（潘记、关沛书）按客户。'
    '项目（楼盘）照转录写的放进【基础资料】⑤，资金台帐、销售登记的项目写了楼盘名的都归到项目。',
]


def load(folder):
    import extractmc
    return extractmc.extract(folder)


def d_(v):
    if not v:
        return None
    if isinstance(v, dt.date):
        return v
    return dt.date.fromisoformat(str(v)[:10])


def _lines(text, width):
    """wrapped lines of a 10-point cell: a CJK character is about 1.9 width units, others 1"""
    per, n, used = width - 0.8, 1, 0.0
    for ch in str(text):
        w = 1.9 if ord(ch) > 255 else 1.0
        if used + w > per:
            n, used = n + 1, 0.0
        used += w
    return n


def comment(cell, text):
    from openpyxl.comments import Comment
    c = Comment(text, '搬资料')
    c.width = 360
    c.height = 40 + 18 * (len(text) // 22 + 1)
    cell.comment = c


def src_text(s, extra=()):
    if not s:
        return ''
    parts = [f'{s.get("file", "")} {s.get("sheet", "")}'.strip()]
    if s.get('row'):
        parts[0] += f' 第{s["row"]}行'
    loc = []
    if s.get('page'):
        loc.append(f'原图第{s["page"]}页')
    if s.get('line'):
        loc.append(f'第{s["line"]}行')
    if s.get('col_name'):
        loc.append(s['col_name'])
    if loc:
        parts.append('（' + '，'.join(loc) + '）')
    out = '来源：' + ''.join(parts)
    for e in extra:
        if e:
            out += '；' + e
    return out


def cat_of(x):
    k = x['kind']
    if k == 'expense':
        return ITEM_CAT[x['item']]
    if k == 'other_income':
        t = (x.get('summary') or '') + (x.get('desc') or '') + (x.get('what') or '') + (x.get('note') or '')
        return '卖废料' if ('卖' in t or '废' in t) else '其他收入'
    return KIND_CAT[k]


def projects(x):
    """the 项目 list: every project text the extraction gives (most used first; one that lists several projects is left out)"""
    cnt = collections.Counter()
    for z in x['cash']:
        if z.get('project'):
            cnt[z['project']] += 1
    for s in x['sales']:
        if s.get('project'):
            cnt[s['project']] += 1
    for p in x['parties']:
        if p.get('project'):
            cnt[p['project']] += 0
    names = [n for n, _c in sorted(cnt.items(), key=lambda t: (-t[1], t[0])) if '、' not in n]
    assert len(names) <= XM1 - XM0 + 1, len(names)
    return names


def build(x):
    """the extraction → rows of the entry book (the same shapes tdatamc uses)"""
    assert x['meta']['open_date'] == '2025-11-01'
    assert len(x['cash']) == 1369, len(x['cash'])
    assert len(x['sales']) == 12 and len(x['purchases']) == 1 and len(x['fixed_assets']) == 8 and len(x['investments']) == 6
    d = {'settings': {'name': COMPANY, 'open': dt.date(2025, 11, 1)}}
    acc = {a['name']: a for a in x['accounts']}
    assert set(acc) == {ACC_MAIN, ACC_ADV}, acc.keys()
    d['accounts'] = [dict(name=ACC_MAIN, type='个人保管', open=acc[ACC_MAIN]['opening'], note=acc[ACC_MAIN]['note']),
                     dict(name=ACC_ADV, type='个人垫付', open=acc[ACC_ADV]['opening'] or None, note=acc[ACC_ADV]['note'])]
    d['persons'] = [dict(name='王', role='出资人'), dict(name='韦', role='出资人'), dict(name='徐', role='出资人', note='已撤股')]
    d['projects'] = [dict(name=n) for n in projects(x)]
    d['parties'] = []
    for p in x['parties']:
        t = PTYPE[p['type']]
        note = p.get('note') or ''
        if p['type'] != t:
            note = f'原来的类型：{p["type"]}' + ('；' + note if note else '')
        if p.get('original_spellings'):
            note += ('；' if note else '') + '转录写法：' + '、'.join(p['original_spellings'])
        d['parties'].append(dict(name=p['name'], type=t, proj=p.get('project') or None, note=note or None))
    weights = {s['investor']: s['weight'] for s in x['shareholding']['after_xu_exit']}
    d['investors'] = [dict(name='王', w=weights['王'], state='在册'), dict(name='韦', w=weights['韦'], state='在册'),
                      dict(name='徐', state='已退出', note='12 万已全部退出（实物，没付现金）'),
                      dict(name='出资方待分配', state='待确认', note='中途增投 10 万，没写是谁投的')]
    d['investments'] = []
    for t in x['investments']:
        base = dict(no=t['id'], inv=t['investor'], stage=t['stage'], doc=t['doc_amount'], src=t['source'], state=t['status'],
                    note=t['note'], date=d_(t.get('date')))
        if t.get('parts'):
            for k, part in enumerate(t['parts']):
                row = dict(base, paid=part['amount'], way=part['method'])
                if k:
                    row.update(no=f'{t["id"]}-{k + 1}', doc=None, stage=t['stage'] + '（' + part.get('what', part['method']) + '）')
                if part['method'] == '实物':
                    row['to'] = 'GD002'
                else:
                    row['to'] = ACC_MAIN
                d['investments'].append(row)
        else:
            way = t['method']
            d['investments'].append(dict(base, paid=t['paid'], way=way, to=ACC_MAIN if way == '现金' else None))
    d['assets'] = []
    for a in x['fixed_assets']:
        d['assets'].append(dict(no=a['no'], name=a['name'], cat=FA_CAT.get(a['no']), date=d_(a['date']), cost=a['cost'], months=a['months'],
                                rate=a['residual'], src=FA_SRC.get(a['no'], '购置'), note=a.get('note'), _src=a.get('src')))
    d['sales'] = [dict(date=d_(s['date']), cus=s['customer'], proj=s.get('project') or None, item=s.get('summary'), amt=s['amount'],
                       note=s.get('note'), _src=s.get('src'), _id=s['id']) for s in x['sales']]
    d['purchases'] = [dict(date=d_(p['date']), sup=p['supplier'], item='铝材', amt=p['amount'], note=p.get('note'), _src=p.get('src'),
                           _id=p['id']) for p in x['purchases']]
    d['cash'] = []
    for z in x['cash']:
        assert z['account'] == ACC_MAIN, z['id']
        amt = z['amount']
        row = dict(date=d_(z['date']), acct=ACC_MAIN, memo=z.get('desc') or z.get('summary'), way=z.get('method') or None,
                   cat=cat_of(z), party=z.get('party') or None, proj=z.get('project') or None, asset=z.get('asset_no'),
                   note=z.get('note') or None, _z=z)
        row['inc' if z['direction'] == 'in' else 'out'] = amt
        d['cash'].append(row)
    d['stock'] = []
    d['qc'] = []
    return d


# ===================================================================================== write into the entry book
def apply(wb, x):
    import tdatamc
    d = build(x)
    tdatamc.fill(wb, d)
    info = {'d': d}
    # sources on the 备注 cells
    ws = wb[ZJ]
    for i, row in enumerate(d['cash']):
        z = row['_z']
        extra = [f'编号 {z["id"]}', f'原格：{z["cell"]}' if z.get('cell') not in (None, '') else '',
                 f'原文摘要：{z["summary"]}' if z.get('summary') and z.get('summary') != row['memo'] else '',
                 f'转录金额 {z["transcribed_amount"]}，按原图改' if z.get('transcribed_amount') not in (None, '') else '',
                 f'原文日期：{z["date_raw"]}' if z.get('date_raw') else '',
                 '、'.join(FLAG_TXT.get(f, f) for f in z.get('flags') or []),
                 f'对应 {z["link"]}' if z.get('link') else '']
        comment(ws[f'{ZJc["note"]}{R0 + i}'], src_text(z.get('src'), extra))
    ws = wb[XS]
    for i, s in enumerate(d['sales']):
        comment(ws[f'{XSc["note"]}{R0 + i}'], src_text(s['_src'], [f'编号 {s["_id"]}']))
    ws = wb[JH]
    for i, p in enumerate(d['purchases']):
        comment(ws[f'{JHc["note"]}{R0 + i}'], src_text(p['_src'], [f'编号 {p["_id"]}']))
    ws = wb[GZ]
    for i, a in enumerate(d['assets']):
        if a.get('_src'):
            comment(ws[f'{GDc["note"]}{R0 + i}'], src_text(a['_src']))
        else:
            comment(ws[f'{GDc["note"]}{R0 + i}'], '来源：门窗厂_前期投入及财务模板需求整理.xlsx（前期投资整理、手写原图 S01、S02、S03）')
    ws = wb[TZ]
    for i, t in enumerate(d['investments']):
        comment(ws[f'{TZc["note"]}{TZ0 + i}'], f'来源：门窗厂_前期投入及财务模板需求整理.xlsx「前期投资整理」「增资分配复核」，{t["src"]}')
    note_sheet(wb, x, d)
    return info


def note_sheet(wb, x, d):
    from common import title, note, heads, plain, section, widths, A_WRAP, MONEY
    ws = wb.create_sheet('搬资料说明', 1)
    ws.sheet_properties.tabColor = '00C00000'
    last = 'F'
    title(ws, f'{CO} · 搬资料说明（2026-11-13 上传的资料怎么搬进这套新帐）', last)
    note(ws, '这张表只是说明，看完可以删掉（删掉不影响别的表）。每一行从哪里来（哪个文件、第几页第几行、原格写的什么），写在各表「备注」格的批注里'
             '（鼠标移到备注格上就看到）；编号 MC0001… 是整理时给每一笔的号。最下面「要确认的」问清楚以后，在录入本改，报表本的数字会自动跟着变。', last, height=44)
    widths(ws, {'A': 40, 'B': 14, 'C': 14, 'D': 12, 'E': 10, 'F': 90})
    r = 4
    section(ws, r, '一、搬了什么')
    r += 1
    heads(ws, r, 'A', ['原来的资料', '搬到', '行数', '', '', '说明'], height=22)
    cash = x['cash']
    n_in = sum(1 for z in cash if z['direction'] == 'in')
    tot_in = sum(z['amount'] for z in cash if z['direction'] == 'in')
    tot_out = sum(z['amount'] for z in cash if z['direction'] == 'out')
    moved = [
        ('门窗厂_前期投入及财务模板需求整理（前期投资整理、增资分配复核、手写原图）', '投资登记', len(d['investments']),
         f'出资人 4 个（王、韦、徐、出资方待分配），前期投资 {len(d["investments"])} 行（韦的 30 万增资拆成现金、车两行），实缴合计 '
         f'{sum(t["paid"] or 0 for t in d["investments"]):,.0f}。'),
        ('同上（原有资产、车）', '固定资产、基础资料', 2, '原有厂房设备及库存（购厂）528,000 → GD001；韦实物出资的车 8,000 → GD002；管钱人账户期初 377,000。'),
        ('200325、201621、202020 三份手写流水账转录表', '资金台帐', len(cash),
         f'转录表 {x["meta"]["rows_read"]:,} 行明细（用了 {x["meta"]["rows_used"]:,} 行，整行不记的 {x["meta"]["rows_skipped"]} 行）整理成 {len(cash):,} 笔'
         f'（一行拆成两笔、不记的见下面）：收款 {n_in} 笔 {tot_in:,.2f}，付款 {len(cash) - n_in} 笔 '
         f'{tot_out:,.2f}，全部记在管钱人（资金保管）。'),
        ('同上（写了「下欠／欠 X」的收款）', '销售登记', len(d['sales']),
         f'赊销 {len(d["sales"])} 笔 {sum(s["amt"] for s in d["sales"]):,.2f}，到最后一笔还没收清的 {x["checks"]["summary"]["sales_outstanding"]:,.2f}。'),
        ('同上（高登铝材 11.13 赊的铝材）', '进货登记', len(d['purchases']), '147,206（5.41 吨×27,210），后面三次付清。'),
        ('同上（买的设备）', '固定资产', len(d['assets']) - 2, 'GD003 穿条机～GD008 切割机。'),
        ('同上（客户、供应商、员工、个人的名字）', '往来单位', len(d['parties']), '名称统一过的写法；原来的几种写法在备注里。'),
        ('同上（楼盘）', '基础资料 ⑤ 项目', len(d['projects']), '转录写的楼盘名。'),
    ]
    for a, b, c, t in moved:
        r += 1
        plain(ws, r, 'A', a, wrap=True)
        plain(ws, r, 'B', b, wrap=True)
        plain(ws, r, 'C', c)
        ws.merge_cells(f'D{r}:F{r}')
        plain(ws, r, 'D', t, wrap=True)
        ws.row_dimensions[r].height = max(18, 4 + 14 * max(_lines(a, 40), _lines(b, 14), _lines(t, 112)))

    def items(sec, lst):
        nonlocal r
        r += 2
        section(ws, r, sec)
        for k, t in enumerate(lst, 1):
            r += 1
            txt = f'{k}. {t}'
            plain(ws, r, 'A', txt, wrap=True)
            ws.merge_cells(f'A{r}:{last}{r}')
            ws.row_dimensions[r].height = max(18, 4 + 14 * _lines(txt, 178))
    items('二、怎么搬的', OWN + DECISIONS)
    bal = x['checks']['summary']['balance']
    items('三、管钱人（资金保管）的余额是负数', [
        f'从开账的 377,000 起逐笔算，{bal["first_negative_date"]} 起变成负数，到最后一笔（{bal["end_date"]}）是 {bal["end"]:,.2f}（也是最低的）。'
        '意思是：照流水账记下来的钱，付出去的比收进来的多 570,694.75；多出来的钱从哪里来的，账上没有记（例如 30 万增资还没投的 167,000、汇总里写的'
        '「欠款 45,000」、股东另外拿出来的钱）。没有补记、没有硬凑：资产负债表把这个负数算在「其他应付款—管钱人垫付」（欠管钱人的），'
        '问清楚是谁出的钱以后，在资金台帐记「股东投入」或「借入款」，这个负数就会变小。'])
    # 四、手写合计核对
    r += 2
    section(ws, r, '四、她手写的合计跟流水算出来的比')
    r += 1
    heads(ws, r, 'A', ['手写的合计', '她写的', '流水算出来', '差', '对不对', '说明'], height=22)
    for h in x['checks']['handwritten']:
        r += 1
        plain(ws, r, 'A', h['name'], wrap=True)
        plain(ws, r, 'B', h['handwritten'], MONEY)
        plain(ws, r, 'C', h['computed'] if h['computed'] is not None else '', MONEY)
        plain(ws, r, 'D', h['diff'] if h['diff'] is not None else '', MONEY)
        plain(ws, r, 'E', h['status'])
        plain(ws, r, 'F', h['explain'], wrap=True)
        ws.row_dimensions[r].height = max(18, 4 + 14 * max(_lines(h['name'], 40), _lines(h['explain'], 90)))
    # 五、存疑的行
    dbt = [z for z in cash if 'doubtful' in (z.get('flags') or [])]
    r += 2
    section(ws, r, f'五、存疑的行（{len(dbt)} 笔：字迹、金额、栏位没把握的，照下面的理解记了，资金台帐备注格的批注有原文）')
    r += 1
    heads(ws, r, 'A', ['编号、日期、摘要', '收入', '支出', '', '', '怎么理解的'], height=22)
    for z in dbt:
        r += 1
        a = f'{z["id"]}  {z["date"]}  {z.get("desc") or z.get("summary")}'
        plain(ws, r, 'A', a, wrap=True)
        plain(ws, r, 'B', z['amount'] if z['direction'] == 'in' else '', MONEY)
        plain(ws, r, 'C', z['amount'] if z['direction'] == 'out' else '', MONEY)
        ws.merge_cells(f'D{r}:F{r}')
        plain(ws, r, 'D', z.get('note') or '', wrap=True)
        ws.row_dimensions[r].height = max(18, 4 + 14 * max(_lines(a, 40), _lines(z.get('note') or '', 112)))
    items('六、读原表时记下的', x['notes'])
    sk = []
    for s in x['skipped']:
        so = s.get('src') or {}
        where = f'{so.get("file", "")} 第{so.get("page")}页' + (f'第{so.get("line")}行' if so.get('line') else '')
        sk.append(f'{where} {s.get("date_raw") or ""} {s.get("summary") or ""}：{s.get("reason")}')
    items(f'七、没搬的（{len(sk)} 处）', sk)
    items('八、要确认的', x['questions'] + [
        f'公司名称先填「{COMPANY}」（手写稿 S02 的抬头），对不对？',
        '管钱人、代垫报销人叫什么名字？两个账户的名称可以直接改（资金台帐会跟着找不到旧名称，要一起改；或者只填【基础资料】的保管人）。',
        '固定资产的折旧月数、残值率（现在是占位）；GD001 的 52.8 万里有没有库存（材料）要单独算？',
        '开账那天（2025-11-01）有没有客户欠的、欠供应商的、借别人的钱？有的话填【往来单位】的期初、【期初余额】。',
    ])
    ws.freeze_panes = 'A4'
    ws.print_area = f'A1:{last}{r}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def fill_report(wb):
    """the report book opens on the last month (首页 空着)"""
    return None


# ===================================================================================== checks after the recalculation
def verify(src, x):
    """compare the recalculated merged book with the extraction's own totals (printed; nothing is changed)"""
    import tmodelmc as M
    out = []

    def chk(name, got, exp, tol=0.006):
        ok = abs((got or 0) - (exp or 0)) <= tol
        out.append(ok)
        print(f'  {"ok  " if ok else "FAIL"} {name}: {got:,.2f} / 整理 {exp:,.2f}')
    num = lambda v: float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0
    print('verify（新帐 / 整理结果）')
    d = build(x)
    z = src[ZJ]
    Z = ZJc
    rows = range(R0, R0 + len(d['cash']))
    cats = [z[f'{Z["cat"]}{r}'].value for r in rows]
    inc = [num(z[f'{Z["inc"]}{r}'].value) for r in rows]
    out_ = [num(z[f'{Z["out"]}{r}'].value) for r in rows]
    okk = [num(z[f'{Z["ok"]}{r}'].value) for r in rows]
    cls = [num(z[f'{Z["cls"]}{r}'].value) for r in rows]
    s = x['checks']['summary']
    chk('资金台帐 笔数（有效）', sum(okk), s['cash_count'])
    chk('资金台帐 待查（类别、单位没对上）', sum(1 for c in cls if c == PEND), 0)
    chk('收入合计', sum(inc), s['total_in'])
    chk('支出合计', sum(out_), s['total_out'])
    want = collections.defaultdict(float)
    for k, v in s['by_kind'].items():
        want[k] += v
    got = collections.defaultdict(float)
    for zz, c, a, b in zip(x['cash'], cats, inc, out_):
        k = zz['kind'] + ('：' + zz['item'] if zz['kind'] == 'expense' else '')
        assert c == cat_of(zz)
        got[k] += a - b
    for k in sorted(want):
        chk(f'按种类 {k}', got[k], want[k])
    bym = collections.defaultdict(lambda: [0.0, 0.0])
    for r, a, b in zip(rows, inc, out_):
        dv = z[f'{Z["date"]}{r}'].value
        bym[f'{dv.year}-{dv.month:02d}'][0] += a
        bym[f'{dv.year}-{dv.month:02d}'][1] += b
    last_bal = {}
    for r in rows:
        dv = z[f'{Z["date"]}{r}'].value
        last_bal[f'{dv.year}-{dv.month:02d}'] = num(z[f'{Z["bal"]}{r}'].value)
    for m, v in s['by_month'].items():
        chk(f'{m} 收入', bym[m][0], v['in'])
        chk(f'{m} 支出', bym[m][1], v['out'])
        chk(f'{m} 月末管钱人余额', last_bal.get(m, 0), v['end_balance'])
    bad_bal = sum(1 for r, zz in zip(rows, x['cash']) if abs(num(z[f'{Z["bal"]}{r}'].value) - zz['balance']) > 0.005)
    chk('逐笔余额跟整理的不一样（笔）', bad_bal, 0)
    jc = src[JC]
    chk('管钱人账户当前余额', num(jc[f'{ACCc["bal"]}{ACC0}'].value), s['balance']['end'])
    # investments, opening
    t = src[TZ]
    paid = sum(num(t[f'{TZc["paid_u"]}{r}'].value) for r in range(TZ0, TZ0 + len(d['investments'])))
    chk('前期投资 实缴合计', paid, x['opening']['paid_in_capital']['total'])
    for name in ('王', '韦', '出资方待分配'):
        r = INV0 + [q['name'] for q in d['investors']].index(name)
        chk(f'实缴 {name}', num(t[f'{INVc["paid"]}{r}'].value), x['opening']['paid_in_capital'][name])
    chk('开账倒算的未分配利润', num(jc[f'{HC}{HROW["开账倒算"]}'].value), 0)
    chk('开账资产', num(jc[f'{HC}{HROW["开账资产"]}'].value), x['opening']['balance']['assets'])
    g = src[GZ]
    chk('固定资产 原值合计', sum(num(g[f'{GDc["cost_u"]}{r}'].value) for r in range(R0, R0 + len(d['assets']))),
        sum(a['cost'] for a in x['fixed_assets']))
    chk('固定资产 有效', sum(num(g[f'{GDc["ok"]}{r}'].value) for r in range(R0, R0 + len(d['assets']))), len(x['fixed_assets']))
    xs = src[XS]
    chk('赊销 合计', sum(num(xs[f'{XSc["amt_u"]}{r}'].value) for r in range(R0, R0 + len(d['sales']))), sum(q['amount'] for q in x['sales']))
    chk('赊销 未收（到截止日）', sum(num(xs[f'{XSc["left"]}{r}'].value) for r in range(R0, R0 + len(d['sales']))), s['sales_outstanding'])
    for k, q in enumerate(x['sales']):
        r = R0 + k
        chk(f'赊销 {q["id"]} {q["customer"]} 未收', num(xs[f'{XSc["left"]}{r}'].value), q['outstanding'])
    jh = src[JH]
    chk('赊购 合计', sum(num(jh[f'{JHc["amt_u"]}{r}'].value) for r in range(R0, R0 + len(d['purchases']))), 147206)
    chk('赊购 未付', sum(num(jh[f'{JHc["left"]}{r}'].value) for r in range(R0, R0 + len(d['purchases']))), s['purchases_outstanding'])
    # red tips of the entry sheets
    reds = 0
    for sh, col_, r0, r1 in ((ZJ, ZJc['tip'], R0, R0 + len(d['cash'])), (XS, XSc['tip'], R0, R0 + len(d['sales'])),
                             (JH, JHc['tip'], R0, R0 + 1), (GZ, GDc['tip'], R0, R0 + 8), (WL, WLc['tip'], R0, R0 + len(d['parties'])),
                             (TZ, TZc['tip'], TZ0, TZ0 + len(d['investments']))):
        w = src[sh]
        for r in range(r0, r1):
            v = w[f'{col_}{r}'].value
            if v and not str(v).startswith('注意') and not str(v).startswith('（'):
                reds += 1
                if reds <= 10:
                    print('   红字', sh, r, v)
    chk('录入本红字', reds, 0)
    bs = src['资产负债表']
    from rbasemc import ROWS
    if ROWS.get('bs_check'):
        for c_ in 'BCD':
            chk(f'资产负债表核对 {c_}', num(bs[f'{c_}{ROWS["bs_check"]}'].value), 0)
    print(f'verify: {sum(out)} / {len(out)} ok')
    return all(out)
