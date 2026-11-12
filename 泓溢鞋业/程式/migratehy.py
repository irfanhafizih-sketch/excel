"""Move her 2026 data into the 泓溢鞋业 entry book (最新版). Only for the 2026-11-12 upload: extracthy.extract() reads the nine files
(and checks them), this file decides where every record goes, writes it into a freshly built entry book with a 批注 on the
备注 cell saying where it came from, adds the 「搬资料说明」 sheet (second sheet), and verify() compares the recalculated books
with her own totals.
    buildhy.py <输出资料夹> <recalc.py> <原版/2026-11-12 的副本>     (python3 -I; the uploads are read by extracthy only)"""
import datetime as dt
import re
from collections import OrderedDict, defaultdict

from layouthy import *
import tdatahy

COMPANY = '惠州市泓溢鞋业有限公司'
CAT_MAP = {'付供应商货款': '付货款'}
FREIGHT = ('海运费', '国内运费', '订舱费', '报关费', '其他运杂费', '运杂费退款')
PLACEHOLDER_RATE = 7.10
RATE_NOTE = '待确认：没有结汇、汇率资料，先用 7.10 占位'
DEFAULT_CAT = {'客户': '收货款', '货代': '海运费', '房东': '房租', '个人': '借入款'}
KK_TYPE_WORDS = [('补柜', '补柜费用'), ('延期', '延期扣款'), ('返工', '返工扣款'), ('质量', '质量扣款'), ('机票', '客户机票等费用')]


def load(folder):
    import extracthy
    return extracthy.extract(folder)


def d_(v):
    if v is None or v == '':
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return dt.date.fromisoformat(str(v)[:10])


def r2(x):
    return None if x is None else round(float(x) + 0.0, 2)


def split_amounts(total, weights):
    """split total by weights into cents; the last part takes the rounding"""
    s = sum(weights)
    out = []
    acc = 0.0
    for k, w in enumerate(weights):
        if k == len(weights) - 1:
            out.append(round(total - acc, 2))
        else:
            v = round(total * w / s, 2) if s else round(total / len(weights), 2)
            out.append(v)
            acc = round(acc + v, 2)
    return out


# ===================================================================================== the data
def build(x):
    """her extracted records → the entry-book rows (same shape as tdatahy.data()), plus what the 搬资料说明 needs"""
    d = {'settings': {'name': COMPANY, 'open': d_(x['open_date'])}, 'cats_extra': [], 'subjects_extra': [], 'qc': [], 'sg': []}
    info = {'decisions': [], 'own': [], 'anomalies': [], 'counts': OrderedDict()}
    # ---- accounts
    d['accounts'] = [dict(name=a['name'], cur={'CNY': '人民币', 'USD': '美元'}[a['cur']], type=a['type'], note=a['note'])
                     for a in x['accounts']]
    # ---- 往来单位 (+ a default 收支类别 where she always used the same one and it is not the type's default)
    used = defaultdict(set)
    for c in x['cash']:
        if c['party']:
            used[c['party']].add(CAT_MAP.get(c['category'], c['category']))
    parties = []
    for p in x['parties']:
        row = dict(name=p['name'], kind=p['kind'], full=p['full'], frt=p['freight_mode'] or None, cbm=p['cbm_rate'], note=p['note'])
        cats = used.get(p['name'], set())
        if len(cats) == 1:
            c = next(iter(cats))
            if c != DEFAULT_CAT.get(p['kind']) and p['kind'] in ('货代', '房东'):
                row['cat'] = c
        parties.append(row)
    d['parties'] = parties
    pkind = {p['name']: p['kind'] for p in x['parties']}
    pcbm = {p['name']: p['cbm_rate'] for p in x['parties']}
    # ---- 员工
    d['employees'] = [dict(name=e['name'], pos=e['position'], idno=e['idno'], phone=e['phone'], bank=e['bank'], join=d_(e['join_date']),
                           leave=d_(e['leave_date']), base=e['base'], note=e['note']) for e in x['employees']]
    ebase = {e['name']: e['base'] for e in x['employees']}
    # ---- 月度汇率 (placeholder, every month of 2026)
    d['rates'] = {202600 + m: (PLACEHOLDER_RATE, None, RATE_NOTE) for m in range(1, 13)}
    # ---- 出口明细
    ck = []
    prev = None
    usd_of = defaultdict(float)
    for ln in x['lines']:
        aq = ln['act_qty'] if ln['act_qty'] is not None else ln['decl_qty']
        ap = ln['act_price'] if ln['act_price'] is not None else ln['decl_price']
        usd_of[ln['contract_no']] += round((aq or 0) * (ap or 0), 2)
    gross_fix = []
    for ln in x['lines']:
        row = {}
        new = prev is None or ln['contract_no'] != prev['contract_no']
        if new:
            row.update(load=d_(ln['load_date']), dno=ln['decl_no'], cdate=d_(ln['contract_date']), cno=ln['contract_no'])
        if new or ln['supplier'] != prev['supplier']:
            row['sup'] = ln['supplier']
        if new or ln['supplier'] != prev['supplier'] or ln['sup_contract'] != prev['sup_contract'] or ln['sup_date'] != prev['sup_date']:
            if ln['sup_date']:
                row['sdate'] = d_(ln['sup_date'])
            if ln['sup_contract']:
                row['sno'] = ln['sup_contract']
        parts = (ln['note'] or '').split('；')
        orig = [p for p in parts if p.startswith('原订单号')]          # her order number with the factory name: in the 批注
        rest = [p for p in parts if p and not p.startswith('原订单号')]
        row.update(ord=ln['order_no'] or None, item=ln['item_no'] or None, prod=ln['product'], spec=ln['spec'], qty=ln['decl_qty'],
                   price=ln['decl_price'], bprice=ln['buy_price'], note='；'.join(rest) or None)
        if orig:
            row['why'] = '；'.join(orig)
        if ln['act_qty'] is not None or ln['act_price'] is not None:
            row['aqty'] = ln['act_qty']
            row['aprice'] = ln['act_price']
        aq = ln['act_qty'] if ln['act_qty'] is not None else (ln['decl_qty'] or 0)
        if ln['buy_amt'] is not None and ln['buy_price'] is not None and abs(ln['buy_amt'] - round(aq * ln['buy_price'], 2)) >= 0.005:
            gross = round(aq * ln['buy_price'], 2)
            if ln['supplier'] == '欣楷楷' and ln['contract_no'] == 'HY2658' and abs(gross - ln['buy_amt'] - 136000) < 0.5:
                gross_fix.append((ln, gross))          # decision 1: gross amount + a 扣款登记 row
            else:
                row['bamt'] = ln['buy_amt']
        if ln['supplier'] == '丰足' and ln['contract_no'] == 'HY2658':
            row['batch'] = '2026-08上'                 # decision 5
        row['src'] = ln['src']
        ck.append(row)
        prev = ln
    d['ck'] = ck
    # ---- 扣款登记
    kk, zj_extra = [], []
    for k in x['deductions']:
        note = k['note'] or ''
        ty = next((t for w, t in KK_TYPE_WORDS if w in note), '其他扣款')
        row = dict(date=d_(k['date']), type=ty, cno=k['contract_no'], note=note, src=k['src'])
        if k['kind'] == '客户扣款':
            row['cusd'] = k['customer_usd']
        else:
            row.update(sup=k['supplier'], scny=k['supplier_cny'])
            if k['mode'] and k['mode'] != '抵货款':
                row['mode'] = k['mode']
            if k['mode'] == '退私账':                  # decision 2: the money back into 私账
                zj_extra.append(dict(date=d_(k['date']), acct='私账', memo=f'{k["supplier"]}退回{ty}', inc=k['supplier_cny'],
                                     cat='收回供应商扣款', party=k['supplier'], cno=k['contract_no'],
                                     note='退回日期原表没写，按扣款那天记（待确认）', src=k['src'], why='搬资料：扣款登记退私账的钱'))
        kk.append(row)
    for ln, gross in gross_fix:
        kk.append(dict(date=d_(ln['load_date']), type='返工扣款', cno=ln['contract_no'], sup=ln['supplier'], scny=round(gross - ln['buy_amt'], 2),
                       note='应付明细这行「返工扣款已从货款中扣除」（=数量×单价－136000）：货款按全额记，扣款记这里（抵货款）',
                       src=ln['src']))
    d['kk'] = kk
    # ---- 发票登记
    d['fj'] = [dict(date=d_(v['date']), sup=v['supplier'], batch=v['batch'], ino=v['inv_no'], amt=v['amount'],
                    note=(v['note'] or '') + (f'；内销合同号 {v["sup_contract"]}' if v['sup_contract'] else ''), src=v['src'])
               for v in x['invoices']]
    # ---- 代垫运费
    dd = []
    for a in x['advances']:
        row = dict(date=d_(a['date']), sup=a['supplier'], cno=a['contract_no'], cbm=a['cbm'], note=a['note'], src=a['src'])
        if pcbm.get(a['supplier']) != a['rate']:
            row['price'] = a['rate']
        if abs(round(a['cbm'] * a['rate'], 2) - a['amount']) >= 0.005:
            row['amt'] = a['amount']
        dd.append(row)
    d['dd'] = dd
    # ---- 资金台帐 (+ 按合同分配)
    zj, fp = [], []
    nref = 0
    for c in x['cash']:
        cat = CAT_MAP.get(c['category'], c['category'])
        row = dict(date=d_(c['date']), acct=c['account'], memo=c['summary'], inc=c['inc'], out=c['out'], cat=cat, party=c['party'],
                   batch=c['batch'], note=c['note'], src=c['src'])
        note = c['note'] or ''
        if cat in FREIGHT:
            row['box'] = c['container']
            if c['contract_no']:
                row['cno'] = c['contract_no']
            elif c['belong_month']:
                row['bm'] = d_(c['belong_month']).strftime('%Y-%m')
            elif c['load_date']:
                groups = parse_boxes(note, c['container'])
                if groups and (len(groups) > 1 or '同日没有报关单' in note):
                    nref += 1
                    ref = f'YF-{nref:02d}'
                    row['ref'] = ref
                    amt = c['out'] if c['out'] else -(c['inc'] or 0)
                    shares = split_amounts(amt, [1] * len(groups))
                    parts = []
                    for (box, decls), share in zip(groups, shares):
                        vals = split_amounts(share, [usd_of[k_] for k_ in decls])
                        parts += list(zip(decls, vals, [box] * len(decls)))
                    merged = OrderedDict()
                    for k_, v_, box in parts:
                        merged.setdefault(k_, [0.0, []])
                        merged[k_][0] = round(merged[k_][0] + v_, 2)
                        merged[k_][1].append(box)
                    for k_, (v_, boxes) in merged.items():
                        fp.append(dict(ref=ref, cno=k_, amt=v_, note='柜 ' + '/'.join(dict.fromkeys(boxes)),
                                       src=c['src'], why='搬资料：柜号对报关单，一个柜平均分，一个柜几张报关单按货值分'))
                else:
                    row['load'] = d_(c['load_date'])
        elif c['contract_no']:
            row['cno'] = c['contract_no']
        zj.append(row)
    for rc in x['receipts']:
        row = dict(date=d_(rc['date']), acct=rc['account'], memo=f'收汇 {rc["ref"]}', inc=rc['net_usd'], fee=rc['fee_usd'] or None,
                   cat='收货款', party=x['customer'], note=rc['note'], src=rc['src'])
        if len(rc['alloc']) == 1:
            row['cno'] = rc['alloc'][0][0]
        elif rc['alloc']:
            row['ref'] = rc['ref']
            for k_, v_ in rc['alloc']:
                fp.append(dict(ref=rc['ref'], cno=k_, amt=v_, note='原表合并单元格', src=rc['src']))
        zj.append(row)
    pay_re = re.compile(r'发放日期(\d{4}-\d{2}-\d{2})')
    for p in x['payroll']:
        m = pay_re.search(p['note'] or '')
        if m and p['net']:
            mo = d_(p['month'])
            zj.append(dict(date=dt.date.fromisoformat(m.group(1)), acct='公账-8159', memo=f'发 {mo.month} 月工资（{p["name"]}）',
                           out=round(p['net'], 2), cat='发工资', party=p['name'],
                           note='发放日期按工资表批注；哪个账户发的原表没写，先记公账-8159（待确认）', src='总工资表 批注',
                           why='搬资料：工资表批注的发放日期'))
    zj += zj_extra
    order = {id(r): k for k, r in enumerate(zj)}
    zj.sort(key=lambda r: (r['date'], order[id(r)]))
    d['zj'] = zj
    d['fp'] = fp
    # ---- 工资表
    gz = []
    for p in x['payroll']:
        row = dict(month=d_(p['month']), name=p['name'], due=p['due_days'], att=p['att_days'], other=p['other'], social=p['social'],
                   iit=p['iit'], oded=p['other_ded'], note=p['note'], src='总工资表')
        base = p['base'] if p['base'] is not None else ebase.get(p['name'])
        if base != ebase.get(p['name']):
            row['base'] = base
        if p['gross'] is not None:
            if base and p['due_days'] and p['att_days'] is not None and p['due_days'] > 0:
                dflt = round(base / p['due_days'] * p['att_days'] + (p['other'] or 0), 2)
            else:
                dflt = round((base or 0) + (p['other'] or 0), 2)
            if abs(dflt - round(p['gross'], 2)) >= 0.005:
                row['gross'] = round(p['gross'], 2)
        gz.append(row)
    d['gz'] = gz
    info['counts'] = OrderedDict([('出口明细', len(ck)), ('资金台帐', len(zj)), ('按合同分配', len(fp)), ('扣款登记', len(kk)),
                                  ('发票登记', len(d['fj'])), ('代垫运费', len(dd)), ('工资表', len(gz)), ('员工', len(d['employees'])),
                                  ('往来单位', len(parties))])
    info['n_salary'] = sum(1 for r in zj if r.get('why') == '搬资料：工资表批注的发放日期')
    info['n_refund'] = len(zj_extra)
    info['n_yf'] = nref
    return d, info


def parse_boxes(note, containers):
    """'柜号→报关单：A(05-01)→HY2609/HY2610；B(05-03)→HY2612' or 'MM-DD装柜的报关单：HY2609/HY2610' → [(box, [contracts])]"""
    out = []
    for m in re.finditer(r'([A-Z0-9]+)\((\d\d-\d\d)\)→((?:HY\d+/?)+)', note or ''):
        out.append((m.group(1), m.group(3).strip('/').split('/')))
    if out:
        return out
    m = re.search(r'装柜的报关单(?:（[^）]*）)?：((?:HY\d+/?)+)', note or '')
    if m:
        return [(containers or '', m.group(1).strip('/').split('/'))]
    return []


# ===================================================================================== into the workbook
DATA, INFO = {}, {}
COMMENT_COL = {'ck': 'note', 'zj': 'note', 'fp': 'note', 'kk': 'note', 'fj': 'note', 'dd': 'note', 'gz': 'note'}


def apply(wb, x):
    d, info = build(x)
    DATA.clear()
    DATA.update(d)
    INFO.clear()
    INFO.update(info)
    clean = {k: ([{kk_: vv for kk_, vv in r.items() if kk_ not in ('src', 'why')} for r in v] if isinstance(v, list) else v)
             for k, v in d.items()}
    tdatahy.fill(wb, clean)
    jc = wb[JC]
    for j, a in enumerate(d['accounts']):          # the account notes are long: let their rows show all of it
        rd = jc.row_dimensions[ACC0 + j]
        rd.height = max(rd.height or 15, 4 + 14 * _lines(a.get('note') or '', 26))
    for key, sheet, cmap in tdatahy.SHEET_ROWS:
        if key not in COMMENT_COL:
            continue
        ws = wb[sheet]
        for n, r in enumerate(d.get(key, [])):
            text = '来源：' + (r.get('src') or '') + ('' if not r.get('why') else '\n' + r['why'])
            comment(ws[f'{cmap[COMMENT_COL[key]]}{R0 + n}'], text)
    note_sheet(wb, x, d, info)


# extracthy wrote its notes and questions before the decisions above were taken: these say what was done instead
# (key = the start of extracthy's text, must match exactly once; a value starting with "+" is added at the end)
NOTE_FIX = {
    '收汇共 6 笔（P/Q 栏）': '收汇共 6 笔（P/Q 栏），合计 1,081,911.44 美元，进美元账户；合并单元格的按合并的报关单核销；SH-01、SH-02、SH-04 每笔少 35 美元'
                         '是银行手续费，SH-05、SH-06 也按 35 估；SH-03 少的 2,137.80 记客户扣款（见上面 SH-03 那条）。',
    '欣楷楷 HY2658 CELLO 9：': '欣楷楷 HY2658 CELLO 9：应付明细 =K61*L61-136000＝7,200×40.5－136,000＝155,600（「返工扣款已从货款中扣除」）。'
                             '这里货款按全额 291,600 记，另在扣款登记记一笔返工扣款 136,000（抵货款），欣楷楷的应付总数不变（见第二段）。',
    '柜运费单柜付款：': '柜运费单柜付款：一个柜号只对到一张报关单（同一天只有一张）的填出口合同号；同一天有几张报关单的填装柜日期（按货值分到那天的'
                 '报关单），原表写的报关单在备注。',
    '工资：「26总工资表」': '工资：「26总工资表」3～10 月按原表的应发、实发搬（每人每月四舍五入到分，实发合计 177,105.47；原表 177,105.48 是没四舍五入的'
                     '加起来）；批注写了发放日期的 {n_salary} 笔在资金台帐记了「发工资」（哪个账户发的原表没写，先记公账-8159）。',
    '丰足「2026年7月31日至8月15日」那笔': '丰足「2026年7月31日至8月15日」那笔 117,374.40 包括 7/31 装柜的 HY2658（50,544，按规则算 7 月下半月）：'
                                 '这行的付款批次改成 2026-08上（照原表的付款），所以 2026-07下、2026-08上 都对得上。',
}
QUESTION_FIX = {
    'HY2604＋HY2605 收汇少了 2,137.80 美元': '+（现在记 HY2605 的客户扣款）',
    '欣楷楷 HY2658 返工扣款 136,000 元：': '欣楷楷 HY2658 返工扣款 136,000 元：客户那边扣了我们多少美元？（现在货款按全额 291,600 记，另在扣款登记记返工扣款 '
                                    '136,000 抵货款；客户扣的美元要另记一笔客户扣款。）',
    '工资是从哪个账户发的': '工资是从哪个账户发的（公账还是私账）？批注有发放日期的 {n_salary} 笔已经记进资金台帐（先记公账-8159）；'
                   '杨琦琦（法人）每月 8,000 有没有发？10 月工资发了没有？',
}


def _fixed(texts, fixes, info):
    out = list(texts)
    for key, new in fixes.items():
        hit = [k for k, t in enumerate(out) if t.startswith(key)]
        assert len(hit) == 1, (key, hit)
        new = new.format(n_salary=info['n_salary'])
        out[hit[0]] = out[hit[0]] + new[1:] if new.startswith('+') else new
    return out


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


def fill_report(wb):
    sel = {'供应商对账单': {'B3': '丰足', 'D3': '2026-05上'}, '供应商明细': {'B3': '盛裕发'}, '明细账': {'B3': '应付账款', 'D3': '盛裕发'}}
    for sh, cells in sel.items():
        for ref, v in cells.items():
            wb[sh][ref] = v


DECISIONS = [
    '开账日期 2026-01-01，期初都是 0（最早的业务是 3/25 装柜的 HY2601，应付明细上年结欠是 0）；客户只有一个，记「国外客户」。',
    '出口明细：一张报关单＝出口清单那几行，出口合同号、签订日期、内销合同号、签订日期都照原表填（不用默认的编号）；美元单价、数量按出口清单，'
    '采购含税单价、货款按应付明细；报关和实际不一样的（HY2630 实际 828 双、HY2684 10/16 柜）实际数量、实际单价另填。',
    '欣楷楷 HY2658 CELLO 9：应付明细是扣了 136,000 返工扣款以后的 155,600，这里货款按全额 291,600 记，另在扣款登记记一笔返工扣款 136,000（抵货款），'
    '欣楷楷的应付总数不变，这张报关单的扣款看得到。展辉「扣除运费做合同」（70 元/方）是合同价，货款照应付明细（扣了运费的）。',
    '退私账的供应商扣款（HY2630 欣楷楷 2,988、丰足补柜费用 400、辰林 9,200 和 2,600）：在资金台帐记私账「收回供应商扣款」，日期按扣款那天（原表没写哪天退回）。',
    '工资：总工资表 3～10 月照搬（应发、实发跟原表一样）；批注写了发放日期的，在资金台帐记一笔「发工资」（公账-8159，哪个账户发的待确认）；'
    '没写发放日期的（杨琦琦、10 月）先算没发，在资产负债表的应付职工薪酬里。',
    '收汇 6 笔进美元账户：SH-01 只有 HY2601，填出口合同号；SH-02～SH-04 几张报关单一起收，在按合同分配按原表的合并单元格分；SH-05、SH-06 原表没写是哪几张，'
    '按先后冲（先收先抵），手续费按 35 美元估。SH-03 少的 2,137.80 美元记 HY2605 的客户扣款（原因待确认）。',
    '付款批次：一般按装柜日期（1～15 日＝上、16 日～月底＝下）；丰足 HY2658 7/31 装柜，原表在「2026年7月31日至8月15日」那批付，付款批次改成 2026-08上。',
    '发票 52 行（工厂×批次×发票日期），只有 25 行有日期，都没有发票号：没写收票日期的照样算收到（橙色注意）。',
    '柜运费 86 笔（另有茂林退回的 2 笔记运杂费退款）：只对到一张报关单的填出口合同号（39 笔）；一笔付了几个柜的，在按合同分配每个柜平均分、'
    '一个柜几张报关单按货值分（16 笔）；一个柜同一天几张报关单的填装柜日期（14 笔，模板按货值分）；月结的（龙畅通国内运费、共赢报关费、'
    '海鹏通达订舱费，17 笔）填所属月份，按那个月入账的报关单分摊。',
    '代垫运费 50 笔，都对到报关单（出口合同号照原表）；收回的 23 笔进私账，日期按那批最后一次出货日（原表没写哪天收的）。期末还没收回 6,634.00'
    '（盛裕发 1,544.75、欣楷楷 5,089.75、丰足 −0.25、辰林 −0.25）。',
    f'汇率：没有结汇、汇率资料，2026 年每个月先用 {PLACEHOLDER_RATE} 占位（月度汇率备注写了待确认）；人民币收入、汇兑损益都要等真的汇率才对。',
]

OWN = [
    '没有银行流水、结汇记录：公账-8159 只有付出去的钱（供应商货款、运费、房租、税费）和法人借款，所以公账余额是负数，资金台帐那几行有橙色「余额是负数」；'
    '美元账户只有收汇，没有结汇。补上结汇（美元账户支出、对方账户公账-8159、对方金额＝收到的人民币）和期初余额以后就对了。',
    '出口退税：原表没有退税资料，【基础资料】先设「估算」（报关入账就记预计退税＝采购÷1.13×13%）；实际退税率、到账要补。',
    '往来单位：货代、房东只用一种收支类别的（龙畅通＝国内运费、共赢＝报关费…）在「默认收支类别」填了，以后资金台帐选它会自动带。',
    '原表的说明（下面第四段）是读原表时记下的，每一行从哪里来写在【出口明细】【资金台帐】等表「备注」格的批注里（鼠标移到格子上就看到）；'
    '订单号去掉了后面粘着的工厂名（原来的写法也在批注里），备注只留原表真的备注（柜运费已减、散货…），供应商对账单的备注才干净。',
]

ANOMALIES = [
    '文鑫隆付款 91,200：付款登记表写 2026-09-09，应付明细写 2026-09-01（按付款登记表）。',
    '鑫步达 HY2631 NILE 38（93,639.84）应付明细写「未对账、转给盛程」，没开票也没付，还在鑫步达的应付里。',
    '盛程 2026-03下 多付了 0.20（付 59,723.00，货款 59,722.80）。',
    '供应商合同号重复：HY251207（HY2601、HY2605）、HY260519 和 HY260520（HY2661、HY2662）：内销合同号重复的有橙色注意，发票按付款批次对，不按合同号。',
    '柜号和报关单对不上的日子：4/18（HY2606 没有柜运费）、4/24（两个柜只有 HY2608）、7/4～7/5、8/22～8/23；柜号 WHSU6510013 有两笔海运费（东方、联骏），都照记。',
]


def note_sheet(wb, x, d, info):
    from common import title, note, heads, plain, section, widths, A_WRAP
    ws = wb.create_sheet('搬资料说明', 1)
    ws.sheet_properties.tabColor = '00C00000'
    last = 'D'
    title(ws, f'{CO} · 搬资料说明（2026-11-12 上传的表格怎么搬进这套新帐）', last)
    note(ws, '这张表只是说明，看完可以删掉（删掉不影响别的表）。每一行从哪里来，写在各表「备注」格的批注里（鼠标移到备注格上就看到）。'
             '最下面「要确认的」改好以后，报表本的数字会自动跟着变。', last, height=40)
    widths(ws, {'A': 30, 'B': 14, 'C': 8, 'D': 110})
    r = 4
    section(ws, r, '一、搬了什么')
    r += 1
    heads(ws, r, 'A', ['原来的表', '搬到', '行数', '说明'], height=22)
    moved = [
        ('2026年出口清单 ＋ 应付账款明细（13 个工厂）', '出口明细', info['counts']['出口明细'],
         '86 张报关单 323 行（出口清单 321 行＋HY2684 实际出货多的 2 行）；报关数量 835,618 双、报关金额 5,069,563.08 美元；实际 833,386 双、'
         '5,053,740.78 美元。'),
        ('出口清单的收汇（P、Q 栏）', '资金台帐、按合同分配', 6, '6 笔收汇，合计实收 1,081,911.44 美元。'),
        ('供应商付款登记表', '资金台帐', sum(1 for z in d['zj'] if z.get('cat') == '付货款'), '每一笔都是公账-8159 付的，合计 23,782,849.25。'),
        ('2026年柜运费明细', '资金台帐、按合同分配', sum(1 for z in d['zj'] if z.get('cat') in FREIGHT),
         f'付运费 {sum(1 for z in d["zj"] if z.get("cat") in FREIGHT and z.get("cat") != "运杂费退款")} 笔（其中 {info["n_yf"]} 笔一次付几个柜的，'
         f'在按合同分配分到报关单）＋茂林退回 {sum(1 for z in d["zj"] if z.get("cat") == "运杂费退款")} 笔（运杂费退款）。'),
        ('各项费用明细（房租、税费、法人往来）', '资金台帐', sum(1 for z in d['zj'] if z.get('cat') in ('房租', '押金', '物业水电费', '企业所得税',
                                                                                     '印花税', '个人所得税', '借入款', '归还借款')),
         '房租、押金、物业水电合计 18,658.50；税费合计 84,780.73；法人杨琦琦借给公司 300,000、还了 250,000，还欠 50,000。'),
        ('应收供应商运费明细', '代垫运费、资金台帐', info['counts']['代垫运费'], '代垫 50 笔，收回 23 笔（私账）。'),
        ('应付明细的发票（R 栏）、两份付款明细、应付账款跟踪表', '发票登记', info['counts']['发票登记'], '工厂×批次×发票日期一行。'),
        ('扣款（应付明细备注、付款明细、收汇差额）', '扣款登记', info['counts']['扣款登记'], '见下面第二段。'),
        ('26总工资表', '员工、工资表', info['counts']['工资表'],
         f'员工 6 人、工资 27 行（实发合计 177,105.47：每人每月四舍五入到分，原表 177,105.48 是没四舍五入的加起来）；'
         f'有发放日期的 {info["n_salary"]} 笔记了发工资。'),
    ]
    for a, b, c, t in moved:
        r += 1
        plain(ws, r, 'A', a, wrap=True)
        plain(ws, r, 'B', b, wrap=True)
        plain(ws, r, 'C', c)
        plain(ws, r, 'D', t, wrap=True)
        ws.row_dimensions[r].height = max(18, 4 + 14 * max(_lines(a, 30), _lines(b, 14), _lines(t, 110)))
    for sec, items in (('二、怎么搬的', DECISIONS + OWN), ('三、原表里对不上的（照原样，没有改）', ANOMALIES),
                       ('四、读原表时记下的', _fixed(x['notes'], NOTE_FIX, info)),
                       ('五、没搬的', [f'{s["src"]}：{s["what"]} —— {s["why"]}' for s in x['skipped']]),
                       ('六、要确认的', _fixed(x['questions'], QUESTION_FIX, info) + [
                           '公账-8159、美元账户、私账开账那天（2026-01-01）的余额是多少？结汇（美元换人民币）的日期、金额、汇率？',
                           '每个月的美元记账汇率（当月 1 日中间价）和月末汇率？现在都是 7.10 占位。',
                           '出口退税：实际退税率、每次退税到账的日期和金额？退税记其他收益还是营业外收入（现在其他收益）？'])):
        r += 2
        section(ws, r, sec)
        for k, t in enumerate(items, 1):
            r += 1
            plain(ws, r, 'A', f'{k}. {t}', wrap=True)
            ws.merge_cells(f'A{r}:{last}{r}')
            ws.row_dimensions[r].height = max(18, 4 + 14 * _lines(f'{k}. {t}', 30 + 14 + 8 + 110))
    ws.freeze_panes = 'A4'
    ws.print_area = f'A1:{last}{r}'


# ===================================================================================== checks after the recalculation
def verify(src, x):
    """compare the recalculated merged book with her own totals (printed; nothing is changed)"""
    d = DATA
    out = []

    def chk(name, got, exp, tol=0.006):
        ok = abs((got or 0) - (exp or 0)) <= tol
        out.append(ok)
        print(f'  {"ok  " if ok else "FAIL"} {name}: {got:,.2f} / 原表 {exp:,.2f}')
    print('verify（新帐 / 原表）')
    ws = src[CK]
    C = CKc
    rows = range(R0, R0 + len(d['ck']))
    num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0
    chk('出口明细 报关数量', sum(num(ws[f'{C["qty"]}{r}'].value) for r in rows), 835618)
    chk('出口明细 报关金额（美元）', sum(num(ws[f'{C["amt"]}{r}'].value) for r in rows), 5069563.08)
    chk('出口明细 实际数量', sum(num(ws[f'{C["aqty_u"]}{r}'].value) for r in rows), 833386)
    chk('出口明细 实际金额（美元）', sum(num(ws[f'{C["aamt_u"]}{r}'].value) for r in rows), 5053740.78)
    chk('出口明细 报关单张数', sum(num(ws[f'{C["dok"]}{r}'].value) for r in rows), 86)
    chk('出口明细 有效行', sum(num(ws[f'{C["ok"]}{r}'].value) for r in rows), 323)
    chk('出口明细 采购金额（全额）', sum(num(ws[f'{C["bamt_u"]}{r}'].value) for r in rows), 34004901.57 + 136000)
    z = src[ZJ]
    Z = ZJc
    zr = range(R0, R0 + len(d['zj']))
    s_by = lambda cat, k: sum(num(z[f'{Z[k]}{r}'].value) for r in zr if z[f'{Z["cat"]}{r}'].value == cat)
    chk('收汇 实收（美元）', s_by('收货款', 'inc'), 1081911.44)
    chk('付供应商货款', s_by('付货款', 'out'), 23782849.25)
    chk('房租＋押金＋物业水电', s_by('房租', 'out') + s_by('押金', 'out') + s_by('物业水电费', 'out'), 18658.50)
    chk('税费', s_by('企业所得税', 'out') + s_by('印花税', 'out') + s_by('个人所得税', 'out'), 84780.73)
    chk('法人借款余额', s_by('借入款', 'inc') - s_by('归还借款', 'out'), 50000)
    chk('收回代垫运费', s_by('收回代垫运费', 'inc'), 98620.75)
    g = src[GZ]
    got = sum(num(g[f'{GZc["n_u"]}{r}'].value) for r in range(R0, R0 + len(d['gz'])))
    cents = sum(round(p['net'] + 1e-9, 2) for p in x['payroll'] if p['net'] is not None)
    chk('工资 实发合计（每人每月四舍五入到分）', got, cents)
    print(f'       原表实发合计 177,105.48 是没四舍五入的加起来（例如 7000÷30×22＝5,133.333…），差 {177105.48 - got:,.2f}')
    # 应付汇总 (首页空着 = 最后一个月)
    ap = src['应付汇总']
    tot = {k: 0.0 for k in 'DEFHIJ'}
    her = {}
    for r in range(7, 7 + 80):
        n = ap[f'B{r}'].value
        if not n:
            break
        her[n] = {k: num(ap[f'{k}{r}'].value) for k in 'DEFHIJ'}
        for k in tot:
            tot[k] += her[n][k]
    chk('应付 本年货款－抵货款扣款', tot['D'] - tot['E'], 34004901.57)
    chk('应付 本年付款', tot['F'], 23782849.25)
    chk('应付 结欠', tot['H'], 10222052.32)
    chk('应付 已开票', tot['I'], 19039299.20)
    chk('应付 未开票（货款－已开票）', tot['J'], 14965602.37)
    for name, (buy, pay, inv) in SUPPLIER_TOTALS.items():
        h = her.get(name, {})
        chk(f'应付 {name} 货款', h.get('D', 0) - h.get('E', 0), buy)
        chk(f'应付 {name} 付款', h.get('F', 0), pay)
        chk(f'应付 {name} 已开票', h.get('I', 0), inv)
    dh = src['代垫运费汇总']
    adv = {}
    for r in range(7, 7 + 80):
        n = dh[f'B{r}'].value
        if not n:
            break
        adv[n] = num(dh[f'G{r}'].value)
    for name, v in (('盛裕发', 1544.75), ('欣楷楷', 5089.75), ('丰足', -0.25), ('辰林', -0.25)):
        chk(f'代垫运费 {name} 结欠', adv.get(name, 0.0), v)
    chk('代垫运费 结欠合计', sum(adv.values()), 6634.00)
    bs = src['资产负债表']
    from rbasehy import ROWS
    chk('资产负债表 核对', num(bs[f'C{ROWS["bs_check"]}'].value), 0.0)
    kb = src['科目余额表']
    chk('科目余额表 借贷核对', num(kb['J7'].value), 0.0)
    # 付款批次: every supplier × batch, her payment register (资金台帐 付货款 with 批次) vs the 应付
    pc = src['应付跟踪']
    print('  付款批次（应付跟踪：多付或没付清，已经到期的）')
    for r in range(7, 7 + 600):
        n = pc[f'B{r}'].value
        if not n:
            break
        left, st = num(pc[f'K{r}'].value), pc[f'M{r}'].value
        if st in ('多付', '逾期'):
            print(f'     {n} {pc[f"C{r}"].value} 应付 {num(pc[f"H{r}"].value):,.2f} 已付 {num(pc[f"J{r}"].value):,.2f} 未付 {left:,.2f} {st}')
    # tips
    print('  录入本的红字／注意：')
    from reporthy import ENTRY_TIPS
    for label, sh, cl, r0, r1 in ENTRY_TIPS:
        vals = [str(v) for v in (src[sh][f'{cl}{rr}'].value for rr in range(r0, r1 + 1)) if v not in (None, '')]
        red = [v for v in vals if not v.startswith('注意') and not v.startswith('（')]
        nt = [v for v in vals if v.startswith('注意')]
        if red or nt:
            kinds = defaultdict(int)
            for v in red + nt:
                kinds[v] += 1
            print(f'     {label}: 红字 {len(red)}、注意 {len(nt)}：' + '；'.join(f'{k}×{n}' for k, n in kinds.items()))
    print(f'verify: {sum(out)} / {len(out)} ok')
    return all(out)


# her 应付账款汇总表 per supplier: 本年货款, 本年还款, 已开票 (extracthy checks)
SUPPLIER_TOTALS = {'盛裕发': (3504238.20, 2982442.20, 3172450.20), '鑫步达': (4245442.44, 3986961.96, 3986961.96),
                   '盛程': (1648459.20, 1367061.80, 1367061.60), '丰足': (4452618.90, 3742723.74, 2815169.58),
                   '展辉': (15356188.33, 8197807.05, 4191803.36), '欣楷楷': (2147741.60, 1542909.60, 1542909.60)}
