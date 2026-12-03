"""A099：把她 2026-12-03 传的 10 月资料搬进录入本（只适用那次上传，见 extract99.py）。
fills(src) → (fill(wb), fill_report(wb), after(合并验算的值))：build99.py 用；fill 写进录入本，加第二张「搬资料说明」；after 跟她的表对数。"""
import datetime as dt
from collections import OrderedDict, defaultdict

from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font

import extract99 as E
import presets99 as P
from common import FONT, F_HEAD, FILL_HEAD, BORDER, F_SECTION, F_TITLE, FILL_TITLE, F_PLAIN, F_TOTAL, A_WRAP, A_HEAD
from entry99 import fill_jc, fill_rows
from layout99 import *

OPEN = dt.datetime(2026, 10, 1)
NOV = dt.datetime(2026, 11, 1)
AUTHOR = '搬资料'

# 往来单位（她的财务报表：预付尚真、应付坐垫、其他应收／应付的对象；工厂对账单的三个厂；10 月订单没写哪个厂发的，先记「工厂（待分）」）
DW_ROWS = [
    dict(name=E.PLACEHOLDER, type='工厂', note='10 月的开单没写是哪个厂发货：先都记这里；工厂对账单来了，在开单那一行改发货方、填对账成本'),
    dict(name='南筝（一厂）', type='工厂', note='她的应付账款表：10月应付一厂南筝 475,594；另一行「10月 应付南筝 2,715,439」不知道是不是累计，期初先空着'),
    dict(name='北栈（二厂）', type='工厂', note='她的应付账款表：10月应付二厂北栈 467,316'),
    dict(name='尚真', type='工厂', ap0=9848, note='期初应付 9,848＝10 月付的 130,000－她写的「一共预付款 120,152」；10 月货款 107,834（她的预付账款表）'),
    dict(name='坐垫', type='外购供应商', ap0=2091, note='她的应付账款表：9月 应付坐垫 2,091'),
    dict(name='平台保证金', type='其他', note='建行 10-06 那笔 34,533.8 里的南序保证金 10,000'),
    dict(name='房东（办公室）', type='房东', pp0=37995.5, note='办公租金预付 37,995.5（3 个月），每月在应付登记摊 12,665.17'),
    dict(name='房东（仓库）', type='房东', pp0=1500, note='仓库租金预付 1,500（3 个月），每月在应付登记摊 500'),
    dict(name='黄总', type='个人', note='老板：应收黄总、黄总借支、个人开支'),
    dict(name='熊总', type='个人'), dict(name='何总', type='个人', note='应付何总 2025 年未分配利润 21,714.5（其他应付）'),
    dict(name='悦万邦', type='其他'), dict(name='运营', type='其他'), dict(name='米兰', type='其他', note='米兰入场保证金 40,000'),
]

QC_ROWS = [
    dict(item='其他应收', party='悦万邦', amt=32922.4, note='她的其他应收款表：期初 应收悦万邦'),
    dict(item='其他应收', party='熊总', amt=64196, note='期初 应收熊总'),
    dict(item='其他应收', party='黄总', amt=150588.1, note='期初 应收黄总'),
    dict(item='其他应收', party='黄总', amt=47047.19, note='9月 黄总借支'),
    dict(item='其他应收', party='运营', amt=303979.4, note='期初 应收运营'),
    dict(item='其他应收', party='米兰', amt=40000, note='期初 米兰入场保证金'),
    dict(item='其他应收', party='廖善微', amt=4434.7, note='9月 廖善微借支'),
    dict(item='其他应收', party='赖兴国', amt=4000, note='9月 赖兴国借支'),
    dict(item='存货', amt=102790, note='期初 库存商品-米兰新中式样'),
    dict(item='其他应付', party='何总', amt=21714.5, note='2025年 应付何总2025年未分配利润'),
]

YF_ROWS = [
    dict(date=dt.datetime(2026, 10, 31), party='房东（办公室）', cat='房租', amt=12665.17, memo='10月办公租金摊销（37,995.5÷3）'),
    dict(date=dt.datetime(2026, 10, 31), party='房东（仓库）', cat='房租', amt=500, memo='10月仓库租金摊销'),
]

DEPT_TO = {'财务': '管理费用', '管理': '管理费用'}
EXTRA_STAFF = [dict(name='卢娟', dept='私域', note='已离职（10 月资金台帐付卢娟 9 月工资；10 月开单有她 1 单）'),
               dict(name='钟剑芳', dept='主播', note='已离职（10 月资金台帐付钟剑芳 10 月工资；10 月开单有她 2 单）')]


def staff_rows(X):
    pay = {p['name']: p for p in X['pay']}
    att = OrderedDict((a['name'], a) for a in X['att'])
    names = list(att) + [n for n in pay if n not in att]
    rows = []
    for n in names:
        p, a = pay.get(n, {}), att.get(n, {})
        dept = (p.get('dept') or a.get('dept') or ('管理' if n in ('廖善微', '黄文锋') else None))
        r = dict(name=n, dept=dept, to=DEPT_TO.get(dept, '销售费用'), base=p.get('base'),
                 rest=p.get('rest') if p.get('rest') not in (None, 3) else None,
                 full=None if n in ('幸健婷', '王樟英', '廖善微', '黄文锋') else 200)
        if dept in ('跟单', '私域'):
            r.update(tier='是', r_dl=0.015, r_rb=0.03)
        if dept == '主播':
            r.update(r_an=0.01)
        if n in ('廖善微', '黄文锋'):
            r['note'] = '11 月工资明细没有出勤天数（她的表算不出来），工资表没搬'
        rows.append(r)
    for e in EXTRA_STAFF:
        rows.append(dict(e, to='销售费用'))
    return rows


def store_r0(X):
    """期初待结算：10 月平台流水里开账以前下单的订单（有下单时间的抖店流水）到账、退款加起来"""
    kws = list(P.KEYWORDS)
    out = defaultdict(float)
    for store, rows in X['ls_blocks']:
        head = [str(h).strip() if h is not None else '' for h in rows[0]]
        if '下单时间' not in head:
            continue
        ti, si, di, ai = (head.index(k) for k in ('下单时间', '动账场景', '动账方向', '动账金额'))
        for r in rows[1:]:
            od = E.txt_time(r[ti])
            if not od or od >= OPEN:
                continue
            scene = str(r[si] or '')
            cls = None
            for kw, plat, c in kws:
                if kw in scene:
                    cls = c
            if cls not in ('货款到账', '订单退款'):
                continue
            a = abs(E.num(r[ai]) or 0)
            out[store] += a if '入' in str(r[di]) else -a
    return {k: round(v, 2) for k, v in out.items()}


def accounts(X):
    fi = X['flow_info']
    op = dict(X['bank_open'])
    op.update(X['unused'])
    wallet = {'溪木钱包': '溪木', '南序钱包': '南序', '清檀居钱包': '清檀居', '霖茶抖音钱包': '霖茶抖音', '茗轩钱包': '茗轩',
              '霖茶微店钱包': '霖茶微店', '北栈钱包': '北栈', '木居钱包': '木居'}
    notes = {'南筝公账': '没有 10 月流水，期初空着（她的资产负债表 10 月底 145,488）', '北栈公账': '没有 10 月流水，期初空着（10 月底 365,730.95）',
             '优木坊支付宝': '10 月没有用（公账收支汇总「10月未使用银行余额」）'}
    rows = []
    for name, typ in P.ACCOUNTS:
        o, note = op.get(name), notes.get(name)
        if name in wallet:
            f = fi.get(wallet[name])
            if f and f['opening'] is not None:
                o = f['opening']
                note = f'按平台流水最早一笔的余额倒推（{f["tmin"]:%m-%d}）'
            elif f:
                note = '抖店的资金流水没有余额栏，期初先空着（请按后台 10 月 1 日的余额补）'
        if name in ('银座银行', '农行', '工商银行'):
            note = '10 月没有用（公账收支汇总「10月未使用银行余额」）'
        rows.append((name, typ, o, note))
    return rows


def receipts(X):
    """东峥公账的客户收款按客户名字对到线下开单（金额加起来一样的）：定金、尾款填进那一单"""
    groups = OrderedDict()
    for r in X['zj']:
        if r['acct'] != '东峥公账':
            continue
        key = ''.join(ch for ch in r['memo'] if not ch.isdigit()).replace('：', '').replace(':', '').strip()
        for w in ('全款付清', '全款', '定金', '尾款'):
            key = key.replace(w, '')
        groups.setdefault(key.strip(), []).append(r)
    done = {}
    used = set()
    for key, rs in groups.items():
        tot = sum(r['inc'] or 0 for r in rs)
        for i, o in enumerate(X['orders']):
            if i in used or o['store'] not in ('线下', '经销商') or not o['cust']:
                continue
            if o['cust'] in key and abs((o['amt'] or 0) - tot) < 0.005:
                done[i] = rs
                used.add(i)
                break
    return done


def apply(wb, X):
    r0 = store_r0(X)
    stores = []
    for s in P.STORES:
        name, typ, acct, bname = s[0], s[1], s[2], s[3]
        note = f'期初＝10 月平台流水里开账以前下单的订单到账 {r0[name]:,.2f}' if r0.get(name) else None
        stores.append((name, typ, acct, bname, r0.get(name), None, note))
    fill_jc(wb, name=P.NAME, open_date=OPEN, stores=stores, accounts=accounts(X), cats=list(P.CATEGORIES))
    fill_rows(wb[DW], DWc, DW_ROWS, DW_INPUT)
    fill_rows(wb[YG], YGc, staff_rows(X), YG_INPUT)
    wage0 = round(-sum((z['inc'] or 0) - (z['out'] or 0) for z in X['zj'] if z['cat'] == '发工资'), 2)
    qc_rows = QC_ROWS + ([dict(item='应付工资', amt=wage0, note='开账时欠的工资＝10 月资金台帐「发工资」付的（9 月工资、补发、离职员工的工资）')]
                         if wage0 else [])
    fill_rows(wb[QC], QCc, qc_rows, QC_INPUT)
    fill_rows(wb[YF], YFc, YF_ROWS, YF_INPUT)
    # 销售开单
    ws = wb[KD]
    rec = receipts(X)
    for i, o in enumerate(X['orders']):
        r = R0 + i
        put = lambda k, v: ws.cell(r, col_no(KDc[k]), v) if v not in (None, '') else None
        for k in ('date', 'store', 'ono2', 'ono3', 'cust', 'info', 'goods', 'amt', 'sales', 'anchor', 'ship', 'maker', 'ecost', 'cancel', 'note'):
            put(k, o.get(k))
        if o['ono']:
            put('ono', o['ono'])
        if o.get('kind'):
            put('kind', o['kind'])
        cm = [f'来源：{o["src"][0]}第{o["src"][1]}行', f'开单日期：{o["date_src"]}'] + o['comments']
        if i in rec:
            rs = rec[i]
            first, rest = rs[0], rs[1:]
            if rest:
                put('dep', first['inc'])
                put('depd', first['date'])
                put('depa', '东峥公账')
                put('bal', sum(x['inc'] for x in rest))
                put('bald', rest[-1]['date'])
                put('bala', '东峥公账')
            else:
                put('bal', first['inc'])
                put('bald', first['date'])
                put('bala', '东峥公账')
            cm.append('定金、尾款按东峥公账的收款填（' + '、'.join(f'{x["date"]:%m-%d} {x["inc"]:g}' for x in rs) + '）')
        c = ws.cell(r, col_no(KDc['note']))
        c.comment = Comment('\n'.join(cm), AUTHOR, width=360, height=120)
    # 贴上的三张表：一批一批往下贴，表头那一行填店铺
    for sheet, cmap, blocks in ((DD, DDc, X['dd_blocks']), (LS, LSc, X['ls_blocks']), (TK, TKc, X['tk_blocks'])):
        ws = wb[sheet]
        r = R0
        for store, rows in blocks:
            ws.cell(r, col_no(cmap['st_in']), store)
            for row in rows:
                for j, v in enumerate(row, 1):
                    if v not in (None, ''):
                        ws.cell(r, j, v)
                r += 1
    # 资金台帐：按日期排（同一天按建行、九江、东峥原来的顺序）
    ws = wb[ZJ]
    order = {'建行': 0, '九江银行': 1, '东峥公账': 2}
    rows = sorted(X['zj'], key=lambda z: (z['date'], order[z['acct']], z['src'][1]))
    for i, z in enumerate(rows):
        r = R0 + i
        put = lambda k, v: ws.cell(r, col_no(ZJc[k]), v) if v not in (None, '') else None
        put('date', z['date'])
        put('acct', z['acct'])
        put('memo', z['memo'])
        put('inc', z['inc'])
        put('out', z['out'])
        put('cat', z['cat'])
        put('party', z['party'])
        put('note', z['note'])
        ws.cell(r, col_no(ZJc['memo'])).comment = Comment(f'来源：公账收支汇总【{z["src"][0]}】第{z["src"][1]}行', AUTHOR, width=260, height=40)
    # 考勤（11 月）
    ws = wb[KQ]
    for i, a in enumerate(X['att']):
        r = R0 + i
        ws.cell(r, col_no(KQc['mon']), NOV)
        ws.cell(r, col_no(KQc['name']), a['name'])
        for d in range(1, 31):
            m = a['marks'].get(d)
            if m:
                ws.cell(r, col_no(KQc[f'd{d}']), m)
    # 工资表（11 月，照她的工资明细）
    ws = wb[GZ]
    i = 0
    for p in X['pay']:
        if not p.get('days'):
            continue
        r = R0 + i
        i += 1
        put = lambda k, v: ws.cell(r, col_no(GZc[k]), v) if v not in (None, '') else None
        put('mon', NOV)
        put('name', p['name'])
        put('base', p['base'])
        put('rest', p['rest'])
        put('att', p['att'])
        put('leave', p['leave'] or 0)
        put('unrest', p['unrest'] or 0)
        anchor = (p.get('dept') == '主播')
        put('p_an' if anchor else 'p_rt', p['m'] or 0)
        put('p_rt' if anchor else 'p_an', 0)
        put('p_dl', p['o'] or 0)
        put('p_rb', p['p'] or 0)
        put('p_ref', p['q'] or None)
        put('comm', round(p['z'] or 0, 2))
        put('ot', round(p['ot'] or 0, 2))
        put('fullb', p['fullb'] or 0)
        put('late', p['late'] or None)
        lv = round(p['lv'] or 0, 2)
        note = None
        if p['name'] == '王樟英':
            lv = round(p['base'] - p['net'], 2)
            note = '她按出勤天数算：5000÷30×17＝2,833.33'
        put('lv', lv)
        put('oth', round(p['over'] or 0, 2) or None)
        put('adv', p['adv'] or 0)
        put('note', note)
        ws.cell(r, col_no(GZc['name'])).comment = Comment('照 11月-员工考勤【工资明细】那一行搬的（业绩、提成是她算的数，不是开单带的）',
                                                           AUTHOR, width=300, height=50)
    note_sheet(wb, X, r0)


def fill_report(wb):
    from rbase99 import HOME, GC, ROWS
    wb[HOME]['B4'] = 2026
    wb[HOME]['D4'] = 10
    if 'gc_pick' in ROWS:
        wb[GC][f'B{ROWS["gc_pick"]}'] = E.PLACEHOLDER


# ===================================================================== 搬资料说明
def note_sheet(wb, X, r0):
    ws = wb.create_sheet('搬资料说明', 1)
    ws.sheet_properties.tabColor = '00C00000'
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 30
    for c in 'CDEFG':
        ws.column_dimensions[c].width = 16
    ws.merge_cells('A1:G1')
    ws['A1'] = 'A099 · 搬资料说明（2026-12-03 她传的六份原表）'
    ws['A1'].font, ws['A1'].fill = F_TITLE, FILL_TITLE
    ws.row_dimensions[1].height = 26
    x = [3]

    def para(text, bold=False, h=None):
        ws.merge_cells(f'B{x[0]}:G{x[0]}')
        c = ws.cell(x[0], 2, text)
        c.font = F_TOTAL if bold else F_PLAIN
        c.alignment = A_WRAP
        n = sum(2 if ord(ch) > 255 else 1 for ch in text)
        ws.row_dimensions[x[0]].height = h or max(16, 16 * (1 + n // 118))
        x[0] += 1

    def sec(text):
        x[0] += 1
        c = ws.cell(x[0], 1, text)
        c.font = F_SECTION
        x[0] += 1

    def table(head, rows, fmts, wide_last=False):
        for j, h in enumerate(head):
            c = ws.cell(x[0], 2 + j, h)
            c.font, c.fill, c.border, c.alignment = F_HEAD, FILL_HEAD, BORDER, A_HEAD
        if wide_last:
            ws.merge_cells(start_row=x[0], start_column=1 + len(head), end_row=x[0], end_column=7)
        x[0] += 1
        for row in rows:
            for j, v in enumerate(row):
                c = ws.cell(x[0], 2 + j, v)
                c.border = BORDER
                c.font = F_PLAIN
                if j and isinstance(v, (int, float)):
                    c.number_format = fmts
            if wide_last:
                ws.merge_cells(start_row=x[0], start_column=1 + len(head), end_row=x[0], end_column=7)
                ws.cell(x[0], 1 + len(head)).alignment = A_WRAP
            x[0] += 1

    o = X['orders']
    shipped = [z for z in o if z['ship'] and not z['cancel']]
    sec('一、搬了什么')
    para(f'开账日期 2026-10-01。【销售开单】{len(o)} 单：各店的开单表（线下开单、溪木、南序、北栈、霖茶微店、木居、茗轩、优木坊、霖茶抖音、清檀居）'
         f'一单一行；一单拆成两、三个平台订单的（她的表下面只有订单号和后台金额的那几行）记成订单号2、订单号3（{sum(1 for z in o if z["ono2"])} 单）。'
         '成本都填「预估成本」，发货方先记「工厂（待分）」（10 月的开单没写是哪个厂发的）。开单日期：平台订单按后台的下单时间，线下按备注写的日期'
         '（9月24号单…），都没有的按发货日期；每一单的来源、开单日期怎么来的写在「备注」格的批注里。')
    para('【平台订单】【平台流水】【平台退款】：她的各店后台订单、资金流水、售后退款原样一批一批贴上（表头那一行填店铺）；优木坊的资金流水是保证金账户（只有 1 笔 '
         '扣 3 元），没有贴。【资金台帐】建行、九江、东峥公账 10 月的流水，收支类别按她的摘要前缀（销售费用、成本费用、售后费用…）和关键词分。'
         '【员工】【考勤】【工资表】：11 月的考勤和工资明细（工资表的业绩、提成照她算的数）。【期初余额】【往来单位】按她财务报表的其他应收、预付、应付。')
    sec('二、开账那天的余额（期初）')
    acc = accounts(X)
    table(['账户', '期初余额', '说明'], [(a[0], a[2], a[3] or '') for a in acc], '#,##0.00', wide_last=True)
    para('店铺的期初待结算：10 月抖店流水里开账以前下单的订单到账（她的流水有「下单时间」）：' +
         '、'.join(f'{k} {v:,.2f}' for k, v in r0.items()) + '。以后到账的开账以前订单也算期初，没到的要补（填【基础资料】②）。')
    para('应付工资期初 ＝ 10 月资金台帐「发工资」付的（9 月工资、补发、离职员工工资）加起来：' +
         f'{-sum((z["inc"] or 0) - (z["out"] or 0) for z in X["zj"] if z["cat"] == "发工资"):,.2f}' +
         '（填在【期初余额】）。10 月的工资表没有资料，所以利润表 10 月没有工资费用；请补 10 月工资表（11 月发的 10 月工资）。')
    sec('三、跟她的表不一样的地方')
    rev = defaultdict(float)
    for z in shipped:
        rev[z['store']] += z['amt'] or 0
    her = X['her_rev']
    names = [('霖茶微店', '霖茶微店'), ('霖茶抖音', '霖茶抖音'), ('溪木', '溪木'), ('南序', '南序'), ('茗轩', '茗轩'), ('优木坊', '优木坊'),
             ('北栈', '北栈'), ('木居', '木居'), ('清檀居', '清檀居'), ('经销商线下成交', None)]
    rows_ = []
    for hk, mine in names:
        m = rev[mine] if mine else rev['线下'] + rev['经销商']
        rows_.append((hk, her.get(hk), m, m - (her.get(hk) or 0)))
    table(['店铺（她的汇总1）', '她的 10 月收入', '新账套：10 月发货的成交金额', '差额'], rows_, '#,##0.00')
    para('收入按发货日期确认：她的汇总1 线下成交是线下开单全部加起来（含没写发货日期的、11 月才付的），新账套只算有发货日期的；原表没有发货日期的平台订单'
         '按后台的发货时间补了。平台退款：她的利润表减掉 10 月全部退款 171,307.3，新账套只扣已发货订单的退款（没发货就退的不算收入，也不用扣）。')
    para('资金台帐的分类：建行「售后费用」里退回定金、转公账的几笔（客户已经全款付到公账）记成「退客户款」（她记售后费用）；9 月工资记「发工资」冲期初应付工资'
         '（她记 10 月的销售费用）；「付尚真货款」记付工厂货款（冲尚真的应付；她记成本）；建行 10-06 那笔 34,533.8 拆成运费 680、南序保证金 10,000、'
         '其余 23,853.8 算充值（摘要写的充值加起来对不上，请看一下）。')
    sec('四、报表本首页「要处理的」为什么有数（10 月的资料只有一部分）')
    for t in ['「后台有付款、开单没有」：10 月后台的有效订单里开单没有的 75 单——45 单 260,678 是 11 月才发货的（她的开单表只有 10 月发货的），'
              '10 单 58,900 还没发货，20 单 105,228 是 10 月发货的（溪木 6、南序 6、清檀居 2、霖茶微店 2，北栈、木居、优木坊、霖茶抖音各 1），'
              '请看是不是漏开单或订单号填错（报表本【平台对账】④一单一单列出来）。溪木的直播福袋（「勿拍不发」）30 单 300 行 1,170 不用开单，'
              '不列进来（【基础资料】①「不用开单」填了「勿拍」），它们的到账 1,081.50 算 10 月的收入。',
              '「平台到账对不上开单的」10 月 146,609.32：茗轩 19 笔 130,432.32（茗轩只有 1 单开单、没有后台订单：多半是 9 月以前的单 10 月才结算，'
              '那就是开账时的待结算，要填【基础资料】②茗轩的期初待结算）；北栈 2 笔 13,680；木居 1,697（到账 4 笔 23,193.20、退款出账 3 笔 −21,496.20）；'
              '霖茶微店 800（到账 2 笔 5,200、退款出账 1 笔 −4,400）。霖茶抖音（198 笔 50,254.74）、清檀居（2 笔 7,379.70）的流水是 11 月的，'
              '首页选 2026 年 11 月才看得到。抖店流水有「下单时间」的，开账以前下单的到账已经算期初待结算，不列进来。',
              '「发货超过提醒天数还没收清」：截止日期空着＝今天，10 月发货的平台订单要贴了 11 月的流水才对得上（溪木 75 单只对上 7 单的到账）；'
              '线下订单收的钱没有分到每一单（见上面）。「已发货、还没填对账成本」：等工厂对账单。',
              '霖茶抖音钱包是负数：它的流水是 11 月 21～27 日的、没有余额栏，期初没填（提现比到账多）；溪木、南序、清檀居的钱包也一样要补期初。']:
        para('・' + t)
    sec('五、要她确认的')
    for t in ['10 月开单的成本都先记在「工厂（待分）」（合计 ' + f'{sum(z["ecost"] or 0 for z in shipped):,.0f}' +
              '），跟三个厂的对账单（南筝 475,594＋北栈 467,316＋尚真 107,834＝1,050,744）差不多；对账单来了请在开单那一行改发货方、填对账成本。',
              '南筝公账、北栈公账没有 10 月流水（期初空着）；茗轩 10 月提现 485,026.87 到了哪个账户没有记，报表在「平台往来在途」。',
              '抖店（溪木、南序、清檀居、霖茶抖音）的钱包期初余额：她的资金流水没有余额栏，先空着；清檀居、霖茶抖音的流水是 11 月的。',
              '「10月 应付南筝 2,715,439」是不是开账以前累计欠的（现在没算进期初）；尚真期初应付 9,848 是倒推的。',
              '线下订单收了多少钱没有分到每一单（开单表的定金、尾款是截图），只有东峥公账 4 个客户对上了；资产负债表「收款没分到订单」和线下应收都会很大。',
              '没有成交金额的 2 单（梁先生、谭先生）是红字，请补；成交金额 0 的补件单当作还没发货。',
              '廖善微、黄文锋 11 月工资明细没有出勤天数，工资表没搬；卢娟、钟剑芳（已离职）加在员工表。']:
        para('・' + t)
    ws.sheet_view.showGridLines = False


# ===================================================================== 验算以后跟她的表对数
def after_check(X):
    def check(src):
        from rbase99 import ROWS, LR, ZC, HOME
        jc = src[JC]
        print('== 资金账户（记到最后）')
        expect = {'建行': 274224.22, '九江银行': 12664.42, '东峥公账': 121084.89, '茗轩钱包': 52379.24, '北栈钱包': 78145.21,
                  '霖茶微店钱包': 51288.35, '木居钱包': 10135, '优木坊支付宝': 50924.28}
        for i in range(N_ACC):
            r = ACC0 + i
            name = jc[f'{ACCc["name"]}{r}'].value
            if not name:
                continue
            bal = jc[f'{ACCc["bal"]}{r}'].value
            e = expect.get(name)
            flag = '' if e is None else ('✓' if abs((bal or 0) - e) < 0.005 else f'✗ 她的 {e:,.2f}')
            print(f'  {name}: {bal if bal is None else round(bal, 2)} {flag}')
        lr = src[LR]
        print('== 利润表 10 月（本月）')
        for k in ('inc', 'rev', 'ref', 'adj', 'ccost', 'cost', 'c1', 'gp', 'sales', 'fee', 'i3', 'i4', 'i5', 'w1', 'i6', 'i7', 'mgmt', 'w2', 'i8',
                  'i9', 'fin', 'tax', 'op', 'i12', 'i13', 'i14', 'ebt', 'i15', 'np', 'n_ship', 'n_open'):
            print(f'  {lr.cell(ROWS["lr_" + k], 1).value.strip()}: {lr.cell(ROWS["lr_" + k], 2).value}')
        zc = src[ZC]
        print('== 资产负债表核对', [zc[f'{c}{ROWS["zc_chk"]}'].value for c in 'BCD'])
        for k in ('cashsum', 'transit', 'ar_p', 'ar_o', 'prepaid', 'or_pos', 'tbd', 'asum', 'ap', 'adv', 'pool', 'wage', 'oap', 'lsum', 'cap', 'ret'):
            rr = ROWS['zc_' + k]
            print(f'  {zc.cell(rr, 1).value.strip()}: {[zc[c + str(rr)].value for c in "BCD"]}')
        from rbase99 import PT
        pt = src[PT]
        print('== 平台对账②（每家店：到账对不上开单、不用开单的到账）',
              [(pt.cell(ROWS['pt_2'] + s, 1).value, pt.cell(ROWS['pt_2'] + s, 13).value, pt.cell(ROWS['pt_2'] + s, 9).value)
               for s in range(1, N_ST + 1) if pt.cell(ROWS['pt_2'] + s, 1).value])
        print('== 平台对账①（后台有付款、开单没有：单数行数、金额）',
              [(pt.cell(ROWS['pt_1'] + s, 1).value, pt.cell(ROWS['pt_1'] + s, 8).value, pt.cell(ROWS['pt_1'] + s, 9).value)
               for s in range(1, N_ST + 1) if pt.cell(ROWS['pt_1'] + s, 1).value])
        home = src[HOME]
        print('== 首页检查', [(home.cell(ROWS[f'home_chk{i}'], 1).value, home.cell(ROWS[f'home_chk{i}'], 2).value) for i in range(8)])
        print('== 红字／注意', [(home.cell(ROWS['home_cnt0'] + i, 1).value, home.cell(ROWS['home_cnt0'] + i, 2).value,
                                home.cell(ROWS['home_cnt0'] + i, 4).value) for i in range(len(COUNT_SHEETS))])
    return check


def fills(src):
    X = E.load(src)
    print('extract:', len(X['orders']), 'orders', len(X['zj']), 'cash rows', flush=True)
    return (lambda wb: apply(wb, X)), fill_report, after_check(X)
