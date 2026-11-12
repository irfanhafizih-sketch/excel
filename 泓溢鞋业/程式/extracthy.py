"""extracthy.py — 搬资料第一步：把泓溢鞋业 2026-11-12 上传的 9 个文件读成一个 dict（migratehy.py 用它写进录入本）。

    python3 -I extracthy.py <原版/2026-11-12 或它的副本> [--json out.json]

印出：每一项核对（原表的数 vs 搬出来的数，ok/FAIL）、出口清单跟应付明细逐行配对的统计和所有不一样的地方、
付款登记表跟应付明细的付款比对、收汇核销、代垫运费对报关单、柜运费对报关单、发票批次，最后是 notes / questions / skipped。

What comes from where (all decisions are written into notes, in Simplified Chinese, for the entry book's 搬资料说明):
  lines      2026年出口清单 (declaration, USD) joined with 应付账款明细 (supplier sheet = the supplier, CNY price/amount):
             same 报关单号, then order/item/spec/qty passes; HY2684 follows the 10月16日柜报关情况/实际情况 blocks;
             HY2630 is 828 pairs (her notes). decl_* = the export list, act_* only when the shipment differs.
  receipts   the 6 收汇 cells (P/Q): merged ranges say which declarations; P28 is the only exact 2-declaration match
             (HY2606+HY2609−35); P29/P30 are left to first-in-first-out.
  deductions only money effects that are NOT already inside the AP amount (展辉 freight and 欣楷楷's 136,000 返工扣款 are
             netted into 应付 M, so they stay in the line notes).
  cash       付款登记表 (supplier payments), 2026年柜运费明细 (the 出口清单 workbook's version), 茂林's two refunds, 房租,
             税费, 法人往来, and the advanced-freight lump receipts (私账). No salary payments (payroll only).
  invoices   应付 R column per supplier × batch × invoice date (dates from the two 付款明细 and the tracker's 开票录入).
  advances   应收供应商运费明细, one row per shipment, matched to a declaration by 出货日期 + supplier.
Only for that upload: layouts, totals and the special cases are checked with assert."""
import datetime as dt
import itertools
import json
import os
import re
import sys
from collections import OrderedDict, defaultdict

here = os.path.dirname(os.path.abspath(__file__))
if here not in sys.path:
    sys.path.insert(0, here)
import extracthy_read as R  # noqa: E402
from extracthy_read import D, money, num, qty, txt, to_date  # noqa: E402

YEAR = 2026
OPEN_DATE = D(2026, 1, 1)
CUSTOMER = '国外客户'
ACC_PUB, ACC_USD, ACC_PRIV = '公账-8159', '美元账户', '私账'
BANK_FEE = 35.0                     # USD per remittance seen on every receipt whose declarations are known

AP_ORDER = ['盛裕发', '鑫步达', '盛程', '丰足', '展辉', '欣楷楷', '健利', '联盟', '会宏', '文鑫隆', '辰林', '通宇', '逸凯']
ALIAS = {'欣楷': '欣楷楷'}
NAME_TOKENS = sorted(AP_ORDER + ['宏业', '诗恬', '欣楷'], key=len, reverse=True)
CATEGORIES = ('付供应商货款', '海运费', '国内运费', '订舱费', '报关费', '其他运杂费', '运杂费退款', '房租', '物业水电费', '押金',
              '企业所得税', '印花税', '个人所得税', '其他税费', '发工资', '收回代垫运费', '借入款', '归还借款', '银行手续费',
              '内部转账', '其他费用', '其他收入', '往来款', '股东投入', '收出口退税')
AP_BOILERPLATE = ('柜运费退私账', '运费退私账', '5月份开始含税价减0.5元/对，作为运费', '7月份开始含税价减0.5元/对，作为运费')
CONTRACT_FIX = {'HT2636': 'HY2636'}


def canon(name):
    return ALIAS.get(name, name)


def split_order(raw):
    """'MAGGIE-26-403盛裕发' -> ('MAGGIE-26-403', '盛裕发'); '鑫步达SP-LIM-26-01' -> ('SP-LIM-26-01', '鑫步达');
    '欣楷' -> ('', '欣楷'); 'MIKE-26-433 辰林' -> ('MIKE-26-433', '辰林')."""
    s = (raw or '').strip()
    for n in NAME_TOKENS:
        if s.endswith(n):
            return s[:-len(n)].strip(), n
        if s.startswith(n):
            return s[len(n):].strip(), n
    return s, ''


def n_order(raw):
    return re.sub(r'\s+', '', split_order(raw)[0]).upper()


def n_item(raw):
    return re.sub(r'[\s\-_]+', '', raw or '').upper()


def batch_of(d):
    return '%d-%02d%s' % (d.year, d.month, '上' if d.day <= 15 else '下')


def batch_from(v):
    """A date -> its batch; a text such as '2026年7月31日至8月15日' -> the batch of its end date ('2026-08上')."""
    d = to_date(v)
    if d:
        return batch_of(d)
    s = txt(v)
    y = re.search(r'(\d{4})年', s)
    year = int(y.group(1)) if y else YEAR
    month, end = None, None
    for m in re.finditer(r'(?:(\d{1,2})月)?(\d{1,2})日', s):
        if m.group(1):
            month = int(m.group(1))
        end = (month, int(m.group(2)))
    if not end or not end[0]:
        return None
    return '%d-%02d%s' % (year, end[0], '上' if end[1] <= 15 else '下')


def r2(v):
    return None if v is None else round(float(v) + 0.0, 2)


def same(a, b, tol=0.005):
    if a is None or b is None:
        return a is None and b is None
    return abs(float(a) - float(b)) <= tol


def price(v):
    """Unit prices / rates as float (a =M/K price like 4.8999999999 -> 4.9)."""
    if v is None:
        return None
    return round(float(v), 6) + 0.0


def ds(d):
    return d.strftime('%m-%d') if d else '-'


def dstr(d):
    return d.isoformat() if d else '-'


def fmt(v):
    if isinstance(v, float):
        return ('%.2f' % v) if abs(v - round(v, 2)) < 1e-9 else repr(v)
    return str(v)


def zh_date(s, year=YEAR):
    """'2026年4月18日发放' / '6月17日已发放' -> date of the last 'M月D日' in the text."""
    found = None
    for m in re.finditer(r'(?:(\d{4})年)?(\d{1,2})月(\d{1,2})日', s or ''):
        found = D(int(m.group(1) or year), int(m.group(2)), int(m.group(3)))
    return found


class Out:
    """Collects notes / questions / skipped / checks and the CLI report text."""

    def __init__(self):
        self.notes, self.questions, self.skipped = [], [], []
        self.checks = OrderedDict()
        self.report = defaultdict(list)

    def note(self, s):
        if s not in self.notes:
            self.notes.append(s)

    def ask(self, s):
        if s not in self.questions:
            self.questions.append(s)

    def skip(self, src, what, why):
        self.skipped.append({'src': src, 'what': what, 'why': why})

    def check(self, name, src, got):
        assert name not in self.checks, name
        self.checks[name] = (src if not isinstance(src, float) else r2(src), got if not isinstance(got, float) else r2(got))

    def rep(self, section, line):
        self.report[section].append(line)


# =============================================================== export list ↔ AP matching
def match_decl(E, P, o):
    """Pair export lines E with AP lines P of one declaration. Returns (pairs, e_only, p_only); pairs carry the pass."""
    def compat(e, p):
        hint = canon(split_order(e['order_raw'])[1])
        if not hint or hint == p['sheet']:
            return True
        return hint == '丰足' and p['sheet'] == '鑫步达'   # 新丰足转鑫步达

    def sp(e, p):     # 规格 empty on one side (应付 盛程 HY2607) counts as the same
        return e['spec'] == p['spec'] or not e['spec'] or not p['spec']

    keys = {
        'P1 订单+货号+面料+数量': lambda e, p: (n_order(e['order_raw']), n_item(e['item_raw']), e['qty']) ==
                                       (n_order(p['order_raw']), n_item(p['item_raw']), p['qty']) and sp(e, p),
        'P2 货号+面料+数量（订单号写法不同）': lambda e, p: (n_item(e['item_raw']), e['qty']) ==
                                          (n_item(p['item_raw']), p['qty']) and sp(e, p),
        'P3 订单+货号+面料（数量不同）': lambda e, p: (n_order(e['order_raw']), n_item(e['item_raw'])) ==
                                        (n_order(p['order_raw']), n_item(p['item_raw'])) and sp(e, p),
        'P4 订单+面料+数量（货号不同）': lambda e, p: (n_order(e['order_raw']), e['qty']) ==
                                        (n_order(p['order_raw']), p['qty']) and sp(e, p),
    }
    pairs, e_left, p_left = [], list(E), list(P)
    for name, cond in keys.items():
        for e in list(e_left):
            cands = [p for p in p_left if compat(e, p) and cond(e, p)]
            if cands:
                p = cands[0]
                pairs.append((e, p, name))
                e_left.remove(e)
                p_left.remove(p)
    return pairs, e_left, p_left


def build(folder):
    o = Out()
    F = R.find_files(folder)
    o.rep('files', '\n'.join('  %-8s %s' % (k, os.path.basename(v)) for k, v in F.items()))
    ex = R.load_xlsx(F['export'])
    X = R.read_export(ex)
    xp = R.load_xlsx(F['expense'])
    apb = R.load_xlsx(F['ap'])
    AP = R.read_ap(apb)
    REG = R.read_payreg(R.load_xlsx(F['payreg'], formulas=False))
    ADV = R.read_adv(R.load_xls(F['adv']))
    TR = R.read_tracker(F['tracker'])
    B1 = R.read_boss(R.load_xls(F['boss1']))
    B2 = R.read_boss(R.load_xls(F['boss2']))
    FR = R.read_freight(ex['2026年柜运费明细'])
    FR2 = R.read_freight(xp['26运费明细'])
    PAY = R.read_payroll(xp['26总工资表'])
    OCT = R.read_payroll_oct(ex['工资表'])
    LOAN = R.read_loans(xp['26法人往来明细'])
    TAX = R.read_taxes(xp['26年税费明细'])
    RENT = R.read_rent(xp['26年房租明细'])

    res = OrderedDict()
    res['open_date'] = OPEN_DATE
    res['customer'] = CUSTOMER
    o.note('开账日期先设 2026-01-01：最早的业务是 3/25 装柜的 HY2601，应付明细「上年结欠」、应付账款跟踪表「上年结转」都是 0，所以期初都是 0。')
    o.note('出口清单没有客户栏，所有报关单的客户都记「国外客户」。')

    lines, decl = build_lines(X, AP, o)
    res['accounts'] = accounts(o)
    res['parties'] = parties(AP, FR, PAY, B1, B2, o)
    res['lines'] = lines
    res['receipts'], ded_cust = receipts(X, decl, o)
    res['deductions'] = deductions(ded_cust, AP, B1, decl, o)
    adv = advances_rows(ADV, decl, o)          # first: the recoveries in cash use its declaration matches
    res['cash'] = cash(REG, AP, TR, FR, FR2, RENT, TAX, LOAN, ADV, decl, o)
    res['invoices'] = invoices(AP, B1, B2, TR, o)
    res['advances'] = adv
    res['employees'], res['payroll'] = payroll(PAY, OCT, o)
    checks(res, X, AP, REG, ADV, FR, PAY, OCT, RENT, TAX, LOAN, TR, B1, B2, decl, o)
    batch_recon(res, AP, o)
    skipped_static(X, AP, o)
    res['notes'] = o.notes
    res['questions'] = o.questions
    res['skipped'] = o.skipped
    res['checks'] = o.checks
    for c in res['cash']:
        assert c['category'] in CATEGORIES, c
    return res, o


# =============================================================== lines
def build_lines(X, AP, o):
    ap_by_decl = defaultdict(list)
    for name in AP_ORDER:
        for g in AP['suppliers'][name]['goods']:
            ap_by_decl[g['decl_no']].append(g)
    ex_by_decl = OrderedDict()
    for ln in X['lines']:
        ex_by_decl.setdefault(ln['decl_no'], []).append(ln)
    unknown = set(ap_by_decl) - set(ex_by_decl)
    assert not unknown, unknown

    # one record per declaration (first export row)
    decl = OrderedDict()
    for dno, E in ex_by_decl.items():
        e0 = E[0]
        cno = CONTRACT_FIX.get(e0['contract_no'], e0['contract_no'])
        assert all(e['contract_no'] == e0['contract_no'] and e['load_date'] == e0['load_date'] for e in E), dno
        decl[dno] = {'decl_no': dno, 'contract_no': cno, 'contract_raw': e0['contract_no'], 'load_date': e0['load_date'],
                     'contract_date': e0['contract_date'], 'row': e0['row'], 'lines': [], 'sup_qty': defaultdict(float)}
    cnos = [d['contract_no'] for d in decl.values()]
    assert len(set(cnos)) == len(cnos), 'duplicate contract numbers'
    for raw, fixed in CONTRACT_FIX.items():
        d = next(d for d in decl.values() if d['contract_raw'] == raw)
        o.note('出口清单第 %d 行协议号写成「%s」（前后是 HY2635、HY2637，应付明细展辉那行也写 %s），改成 %s。' % (d['row'], raw, fixed, fixed))

    # the 10月16日柜 blocks: declared = the export lines, actual = what was shipped
    blk = X['blocks']
    assert set(blk) == {'declared', 'actual'}
    act_decl = blk['actual']['items'][0]['decl_no']
    assert all(i['decl_no'] == act_decl for i in blk['actual']['items'] + blk['declared']['items'])
    dec_items = blk['declared']['items']
    assert [(i['qty'], i['price']) for i in dec_items] == \
           [(e['qty'], e['price']) for e in ex_by_decl[act_decl]], 'declared block = export rows'

    stats = defaultdict(int)
    out = []
    diffs = defaultdict(list)
    for dno, E in ex_by_decl.items():
        P = ap_by_decl.get(dno, [])
        d = decl[dno]
        if dno == act_decl:
            rows = lines_actual_block(d, E, P, blk, o, stats, diffs)
        else:
            pairs, e_only, p_only = match_decl(E, P, o)
            assert not p_only, ('AP line not in the export list', dno, [(p['sheet'], p['row']) for p in p_only])
            pmap = {id(e): (p, how) for e, p, how in pairs}
            rows = []
            for e in E:
                if id(e) in pmap:
                    p, how = pmap[id(e)]
                    stats[how] += 1
                    rows.append(make_line(d, e, p, None, how, o, diffs))
                else:
                    stats['出口清单有、应付明细没有'] += 1
                    rows.append(make_line(d, e, None, None, None, o, diffs))
                    diffs['出口清单有、应付明细没有'].append('r%d %s %s %s %s' % (e['row'], d['contract_no'], e['order_raw'],
                                                                         e['item_raw'], e['qty']))
        for ln in rows:
            d['lines'].append(ln)
            q = ln['act_qty'] if ln['act_qty'] is not None else ln['decl_qty']
            d['sup_qty'][ln['supplier']] += q or 0
        out.extend(rows)
    o.note('订单号栏后面（少数在前面）粘着工厂名，例如「MAGGIE-26-403盛裕发」「鑫步达SP-LIM-26-01」：订单号去掉工厂名，原文写在那行备注；'
           '工厂按这行货在应付明细哪个工厂的表里（%d 行订单号上的工厂跟应付明细不一样，都是「新丰足转鑫步达」，记鑫步达）。' % len(
               diffs.get('订单号上的工厂跟应付明细的表不一样（工厂按应付明细）', [])))
    o.note('出口清单、代垫运费表、柜运费扣减情况的「欣楷」跟应付明细、付款登记表的「欣楷楷」是同一家，统一叫欣楷楷。')
    o.note('出口清单每一行都在应付明细里找到同一张报关单、同一个订单号、货号、数量的那一行（%d 行），数量、货号都一样；'
           '只有 HY2684（10/16 柜）和 HY2630（828 双）不一样（见下面两条）。美元单价、金额按出口清单，人民币含税单价、货款按应付明细。' % stats[
               'P1 订单+货号+面料+数量'])
    if diffs.get('供应商合同号不一样'):
        o.note('转给鑫步达的丰足货有两行内销合同号跟应付明细不一样（%s），照出口清单。' % '；'.join(diffs['供应商合同号不一样']))
    if diffs.get('装柜日期不一样'):
        o.note('HY2648 应付明细（鑫步达、盛程）装柜日期写 7/5，出口清单是 7/4，按出口清单（都算 7 月上半月）；柜运费明细 7/5 也有一个柜，可能 7/5 才对。')
    o.rep('match', '出口清单 %d 行，应付明细 %d 行（%d 个工厂表）' % (
        len(X['lines']), sum(len(v) for v in ap_by_decl.values()), len(AP_ORDER)))
    for k in sorted(stats):
        o.rep('match', '  %-28s %d' % (k, stats[k]))
    for k, v in diffs.items():
        o.rep('diff', '%s（%d）' % (k, len(v)))
        for s in v:
            o.rep('diff', '    ' + s)
    # supplier contract numbers used twice
    seen = defaultdict(set)
    for ln in out:
        if ln['sup_contract']:
            seen[ln['sup_contract']].add((ln['contract_no'], ln['supplier']))
    dup = {k: sorted(v) for k, v in seen.items() if len({c for c, _ in v}) > 1}
    for k, v in sorted(dup.items()):
        o.rep('diff', '供应商合同号重复 %s: %s' % (k, ', '.join('%s %s' % x for x in v)))
    if dup:
        o.note('供应商合同号（内销合同号）有重复：%s，照原表搬，没有改。' % '；'.join(
            '%s 用在 %s' % (k, '、'.join(sorted({c for c, _ in v}))) for k, v in sorted(dup.items())))
        o.ask('供应商合同号重复（%s）要不要重新编号？HY2601 盛程那行写 HY250119（其他都是 HY2512xx、HY26xxxx），是不是打错了？' % '、'.join(sorted(dup)))
    return out, decl


def ap_notes(p, o):
    """Line-specific remarks of an AP row (supplier-wide boilerplate dropped)."""
    out = []
    if p['note'] and p['note'] not in AP_BOILERPLATE:
        out.append(p['note'])
    ex = p['extra']
    nums = [(k, v) for k, v in ex.items() if isinstance(v, (int, float))]
    for (k1, a), (k2, b) in zip(nums, nums[1:]):
        if a and abs(a * 70 - b) < 1:
            out.append('运费方数%s方×70＝%s' % (fmt(money(a)), fmt(money(b))))
    for k, v in ex.items():
        if isinstance(v, str) and v.strip():
            out.append(re.sub(r'\s+', ' ', v.strip()))
    return out


def make_line(d, e, p, act, how, o, diffs):
    """One output line. e = export row (None for a shipped-only line), p = AP row (None when not bought),
    act = {'qty','price','amt','src','item','product','note'} override for the actual side."""
    base = e or p
    order_no, hint = split_order(base['order_raw'])
    supplier = p['sheet'] if p else canon(hint)
    notes = []
    if e:
        for s in (e['note'], e['o_note']):
            if s and s not in notes:
                notes.append(s)
    # actual side
    act_qty = act_price = act_amt = None
    decl_qty = qty(e['qty']) if e else 0
    decl_price = price(e['price']) if e else None
    decl_amt = None
    if e:
        if not same(e['amt'], round(e['qty'] * e['price'], 2)):
            decl_amt = money(e['amt'])
    if act is not None:
        act_qty, act_price = qty(act['qty']), price(act['price'])
        if act.get('amt') is not None and not same(act['amt'], round(act['qty'] * act['price'], 2)):
            act_amt = money(act['amt'])
        if act.get('note'):
            notes.append(act['note'])
    elif e and p and p['qty'] != e['qty']:
        act_qty, act_price = qty(p['qty']), decl_price
        notes.append('应付明细数量%s双（报关%s双），实际数量按应付明细' % (fmt(p['qty']), fmt(e['qty'])))
    if e and act is None:
        m = re.search(r'(?:其实只有|实际数量|实际只有)\s*(\d+)\s*双?', e['note'] + ' ' + ((p or {}).get('note') or ''))
        if m and int(m.group(1)) != e['qty']:
            act_qty, act_price = int(m.group(1)), decl_price
            diffs['实际数量按备注'].append('r%d %s %s 报关%s 实际%s' % (e['row'], d['contract_no'], e['item_raw'], e['qty'],
                                                                 act_qty))
    if act_qty is not None and act_qty == decl_qty and act_price == decl_price and act_amt is None:
        act_qty = act_price = None
    # purchase side
    buy_price = buy_amt = None
    if p:
        buy_price = price(p['price'])
        basis = act_qty if act_qty is not None else decl_qty
        if not same(p['amt'], round(basis * p['price'], 2)):
            buy_amt = money(p['amt'])
        notes.extend(s for s in ap_notes(p, o) if s not in notes)
        if e:
            if p['load_date'] != e['load_date']:
                notes.append('应付明细装柜日期写%s' % dstr(p['load_date']))
                diffs['装柜日期不一样'].append('%s %s 出口清单%s 应付%s r%d' % (d['contract_no'], p['sheet'], dstr(e['load_date']),
                                                                       dstr(p['load_date']), p['row']))
            if n_item(p['item_raw']) != n_item(e['item_raw']):
                notes.append('应付明细货号写%s' % p['item_raw'])
                diffs['货号不一样'].append('%s r%d %s / 应付 %s r%d %s' % (d['contract_no'], e['row'], e['item_raw'], p['sheet'],
                                                                     p['row'], p['item_raw']))
            if n_order(p['order_raw']) != n_order(e['order_raw']):
                diffs['订单号写法不一样'].append('%s r%d %s / 应付 %s' % (d['contract_no'], e['row'], e['order_raw'], p['order_raw']))
            if p['sup_contract'] and p['sup_contract'] != e['sup_contract']:
                notes.append('应付明细（%s）把这行写在内销合同 %s 下' % (p['sheet'], p['sup_contract']))
                diffs['供应商合同号不一样'].append('%s r%d %s / 应付 %s r%d %s' % (d['contract_no'], e['row'], e['sup_contract'],
                                                                         p['sheet'], p['row'], p['sup_contract']))
            if p['contract_date'] != e['contract_date']:
                diffs['出口合同签订日期不一样（不影响，按出口清单）'].append('%s %s 出口清单%s 应付%s' % (
                    d['contract_no'], p['sheet'], dstr(e['contract_date']), dstr(p['contract_date'])))
            if p['sup_date'] != e['sup_date']:
                diffs['供应商签订日期不一样（不影响，按出口清单）'].append('%s %s 出口清单%s 应付%s' % (
                    d['contract_no'], p['sheet'], dstr(e['sup_date']), dstr(p['sup_date'])))
            if p['spec'] != e['spec']:
                diffs['面料不一样'].append('%s r%d %s / %s' % (d['contract_no'], e['row'], e['spec'], p['spec']))
            hint_sup = canon(split_order(e['order_raw'])[1])
            if hint_sup and hint_sup != p['sheet']:
                diffs['订单号上的工厂跟应付明细的表不一样（工厂按应付明细）'].append('%s r%d %s → %s' % (
                    d['contract_no'], e['row'], e['order_raw'], p['sheet']))
            if p['product'] != e['product']:
                diffs['品名不一样（按出口清单）'].append('%s r%d %s / %s' % (d['contract_no'], e['row'], e['product'], p['product']))
    if base['order_raw'] and order_no != base['order_raw'].strip():
        notes.append('原订单号 %s' % base['order_raw'].strip())
    elif not order_no and base['order_raw']:
        notes.append('订单号栏只写了「%s」' % base['order_raw'].strip())
    sup_contract = (e['sup_contract'] if e else '') or (p['sup_contract'] if p else '')
    sup_date = (e['sup_date'] if e else None) or (p['sup_date'] if p else None)
    item = (act or {}).get('item') if not e else e['item_raw']
    product = (act or {}).get('product') if not e else e['product']
    spec = e['spec'] if e else (act or {}).get('spec') or p['spec']
    src = []
    if e:
        src.append('出口清单 r%d' % e['row'])
    if p:
        src.append('应付 %s r%d' % (p['sheet'], p['row']))
    if act and act.get('src'):
        src.append(act['src'])
    return OrderedDict([
        ('load_date', d['load_date']), ('decl_no', d['decl_no']), ('contract_date', d['contract_date']),
        ('contract_no', d['contract_no']), ('customer', CUSTOMER), ('sup_date', sup_date), ('sup_contract', sup_contract or None),
        ('supplier', supplier), ('order_no', order_no or None), ('item_no', (item or '').strip() or None),
        ('product', product or None), ('spec', spec or None),
        ('decl_qty', decl_qty), ('decl_price', decl_price), ('decl_amt', decl_amt),
        ('act_qty', act_qty), ('act_price', act_price), ('act_amt', act_amt),
        ('buy_price', buy_price), ('buy_amt', buy_amt),
        ('note', '；'.join(notes) or None), ('src', ' / '.join(src)),
    ])


def lines_actual_block(d, E, P, blk, o, stats, diffs):
    """HY2684: declared lines get the actual qty/price of the same order+item in 实际情况 (else 0 = not ours / not
    shipped); actual items left over become shipped-only lines (decl_qty 0). AP rows attach to the actual side."""
    acts = list(blk['actual']['items'])
    p_left = list(P)
    rows = []
    used = set()

    def ap_for(item):
        for p in p_left:
            if (n_order(p['order_raw']), n_item(p['item_raw']), p['qty']) == (n_order(item['order_raw']),
                                                                            n_item(item['item_raw']), item['qty']):
                return p
        return None

    for e in E:
        a = next((x for x in acts if id(x) not in used and n_order(x['order_raw']) == n_order(e['order_raw'])
                  and n_item(x['item_raw']) == n_item(e['item_raw'])), None)
        if a is not None:
            used.add(id(a))
            p = ap_for(a)
            assert p is not None, a
            p_left.remove(p)
            act = {'qty': a['qty'], 'price': a['price'], 'amt': a['amt'], 'src': '出口清单 r%d（%s）' % (a['row'], blk['actual']['title'])}
            stats['HY2684 按实际情况'] += 1
            rows.append(make_line(d, e, p, act, 'actual', o, diffs))
        else:
            why = e['o_note'] or e['note'] or '实际情况表里没有这一行'
            if '诗恬' in e['order_raw']:
                why_note = '实际0双：不是我们的货（%s没有这一行）' % blk['actual']['title']
            else:
                twin = next((x for x in acts if n_order(x['order_raw']) == n_order(e['order_raw'])), None)
                why_note = '实际0双：%s里这个订单是 %s %s双 %s美元（另记一行）' % (
                    blk['actual']['title'], twin['item_raw'].strip(), fmt(twin['qty']), fmt(twin['price'])) if twin else \
                    '实际0双（%s没有这一行）' % blk['actual']['title']
            act = {'qty': 0, 'price': e['price'], 'amt': None, 'note': why_note}
            stats['HY2684 报关有、实际没有'] += 1
            rows.append(make_line(d, e, None, act, 'actual', o, diffs))
            diffs['10月16日柜：报关有、实际没有'].append('r%d %s %s %s双 (%s)' % (e['row'], e['order_raw'], e['item_raw'], e['qty'], why))
    for a in acts:
        if id(a) in used:
            continue
        p = ap_for(a)
        assert p is not None, a
        p_left.remove(p)
        act = {'qty': a['qty'], 'price': a['price'], 'amt': a['amt'], 'item': a['item_raw'], 'product': a['product'],
               'spec': a['spec'], 'src': '出口清单 r%d（%s）' % (a['row'], blk['actual']['title']),
               'note': '报关单上没有这一行（实际出货），美元单价按%s' % blk['actual']['title']}
        stats['HY2684 实际有、报关没有'] += 1
        ln = make_line(d, None, p, act, 'actual', o, diffs)
        # put it after the last line of the same supplier
        pos = max((i for i, x in enumerate(rows) if x['supplier'] == ln['supplier']), default=len(rows) - 1)
        rows.insert(pos + 1, ln)
        diffs['10月16日柜：实际有、报关没有'].append('%s %s %s双 @%s（应付 %s r%d）' % (a['order_raw'], a['item_raw'], a['qty'],
                                                                         a['price'], p['sheet'], p['row']))
    assert not p_left, p_left
    dq = sum(x['qty'] for x in blk['declared']['items'])
    aq = sum(x['qty'] for x in blk['actual']['items'])
    o.note('%s（%s 装柜，%s）按出口清单下面的「%s／%s」：报关 %s 双 %s 美元，实际 %s 双 %s 美元。报关的 WYNN 14 8,724 双实际 3,600 双；'
           '丰足 MIKE-26-350-7 报关写 CALISTA 80（5.45 美元），实际是 MUSE-1（4 美元），另记一行实际出货；盛裕发 CALISTA 80 5,124 双'
           '（SP-WIN23-26-81-10049811，5.45 美元）报关单上没有，另记一行；诗恬 2,160 双是诗恬工厂的货报错到我们名下，实际 0 双。'
           '这两行实际出货的买价按应付明细（盛裕发 37 元、丰足 26.87 元）。' % (
               d['contract_no'], dstr(d['load_date']), d['decl_no'], blk['declared']['title'], blk['actual']['title'],
               '{:,}'.format(int(dq)), '{:,.2f}'.format(blk['declared']['total_amt']), '{:,}'.format(int(aq)),
               '{:,.2f}'.format(blk['actual']['total_amt'])))
    return rows


# =============================================================== receipts / customer deductions
def receipts(X, decl, o):
    by_row = {}
    for d in decl.values():
        for ln in X['lines']:
            if ln['decl_no'] == d['decl_no']:
                by_row[ln['row']] = d
    tot = {d['contract_no']: round(sum((ln['decl_amt'] if ln['decl_amt'] is not None else round(ln['decl_qty'] * (ln['decl_price'] or 0), 2))
                                       for ln in d['lines']), 2) for d in decl.values()}
    out, deds = [], []
    paid = set()
    diff_cell = next((x['value'] for x in X['extras'] if x['col'] == 18), None)
    diff_text = next((x['value'] for x in X['extras'] if x['col'] == 19), '')
    rec = sorted(X['receipts'], key=lambda x: (x['date'], x['row']))
    for i, rc in enumerate(rec, 1):
        ref = 'SH-%02d' % i
        net = money(rc['amount'])
        src = '出口清单 P%d:Q%d' % (rc['rows'][0], rc['rows'][-1]) if rc['merged'] else '出口清单 P%d/Q%d' % (rc['row'], rc['row'])
        item = OrderedDict([('date', rc['date']), ('account', ACC_USD), ('net_usd', net), ('fee_usd', None), ('ref', ref),
                            ('alloc', []), ('note', None), ('src', src)])
        if rc['merged']:
            cons = []
            for r in rc['rows']:
                c = by_row[r]['contract_no']
                if c not in cons:
                    cons.append(c)
            gross = round(sum(tot[c] for c in cons), 2)
            gap = round(gross - net, 2)
            if same(gap, BANK_FEE):
                item['fee_usd'] = BANK_FEE
                item['alloc'] = [(c, tot[c]) for c in cons]
                item['note'] = '合并单元格收汇，%s 应收 %s，实收少 %s＝银行手续费' % ('＋'.join(cons), '{:,.2f}'.format(gross), fmt(gap))
            else:
                assert diff_cell is not None and same(gap, diff_cell), (ref, gap, diff_cell)
                last = cons[-1]
                item['fee_usd'] = 0.0
                item['alloc'] = [(c, tot[c]) for c in cons[:-1]] + [(last, round(tot[last] - gap, 2))]
                item['note'] = '合并单元格收汇，%s 应收 %s，实收 %s，少 %s（原表 R%d「%s」），记 %s 客户扣款' % (
                    '＋'.join(cons), '{:,.2f}'.format(gross), '{:,.2f}'.format(net), '{:,.2f}'.format(gap),
                    rc['row'] + 5, diff_text, last)
                deds.append(OrderedDict([('date', rc['date']), ('kind', '客户扣款'), ('contract_no', last), ('customer_usd', gap),
                                         ('supplier', None), ('supplier_cny', None), ('mode', '抵货款'),
                                         ('note', '差额，原因待确认（%s 一起收汇，少收 %s 美元；原表 R24/S24 写「%s」）' % (
                                             '＋'.join(cons), '{:,.2f}'.format(gap), diff_text)),
                                         ('src', '出口清单 R24:S24 / %s' % src)]))
                o.note('收汇 %s（%s）%s 一起收，应收 %s 美元、实收 %s，少 %s（原表写「%s」），没有手续费，全部记 %s 的客户扣款（原因待确认）。' % (
                    ref, dstr(rc['date']), '＋'.join(cons), '{:,.2f}'.format(gross), '{:,.2f}'.format(net), '{:,.2f}'.format(gap),
                    diff_text, last))
                o.ask('%s＋%s 收汇少了 %s 美元（原表「%s」）是什么扣款？是不是需求里说的客户来中国的机票钱？要不要找工厂扣？' % (
                    cons[0], last, '{:,.2f}'.format(gap), diff_text))
            paid.update(cons)
        else:
            # an unmerged cell: accept only a unique exact match of ≤3 unpaid declarations loaded before the receipt
            cands = [d for d in decl.values() if d['contract_no'] not in paid and d['load_date'] <= rc['date']]
            sols = []
            for n in (1, 2, 3):
                for comb in itertools.combinations(cands, n):
                    g = round(sum(tot[d['contract_no']] for d in comb), 2)
                    for fee in (0.0, BANK_FEE):
                        if same(g - fee, net, 0.001):
                            sols.append((comb, fee))
            o.rep('receipts', '%s %s %s：%d 张以内的组合 %d 个 %s' % (ref, dstr(rc['date']), '{:,.2f}'.format(net), 3, len(sols),
                                                              [('+'.join(d['contract_no'] for d in c), f) for c, f in sols]))
            if len(sols) == 1:
                comb, fee = sols[0]
                cons = [d['contract_no'] for d in comb]
                item['fee_usd'] = fee
                item['alloc'] = [(c, tot[c]) for c in cons]
                item['note'] = '原表没合并单元格（写在 HY2606 那几行旁边）；没收汇的报关单里只有 %s 合计 %s 减 %s 手续费正好等于这笔，按这几张核销（待确认）' % (
                    '＋'.join(cons), '{:,.2f}'.format(sum(tot[c] for c in cons)), fmt(fee))
                paid.update(cons)
                o.note('收汇 %s（%s，%s 美元）原表没写是哪几张报关单：还没收汇的报关单里只有 %s（%s）减 %s 美元手续费正好等于这笔，'
                       '别的 1～3 张组合都对不上，所以按这两张核销。' % (
                           ref, dstr(rc['date']), '{:,.2f}'.format(net), '＋'.join(cons),
                           '＋'.join('{:,.2f}'.format(tot[c]) for c in cons), fmt(fee)))
            else:
                item['fee_usd'] = BANK_FEE
                item['note'] = '原表没写是哪几张报关单，按先后核销；手续费按 %s 美元估（前面每笔都是 35）' % fmt(BANK_FEE)
        out.append(item)
    left = [r for r in out if not r['alloc']]
    if left:
        o.note('收汇 %s原表没写是哪几张报关单（找不到唯一对得上的 1～3 张组合），按装柜先后核销，手续费按每笔 35 美元估。' % '、'.join(
            '%s（%s，%s）' % (r['ref'], dstr(r['date']), '{:,.2f}'.format(r['net_usd'])) for r in left))
        o.ask('收汇 %s 是哪几张报关单的？手续费是不是也是 35 美元？SH-04 按 HY2606＋HY2609 对不对？' % '、'.join(
            '%s %s %s' % (r['ref'], dstr(r['date']), '{:,.2f}'.format(r['net_usd'])) for r in left))
    o.note('收汇共 %d 笔（P/Q 栏），合计 %s 美元，进美元账户；合并单元格的按合并的报关单核销，每笔少 35 美元是银行手续费。' % (
        len(out), '{:,.2f}'.format(sum(r['net_usd'] for r in out))))
    return out, deds


# =============================================================== deductions (only effects not inside 应付 M)
def deductions(ded_cust, AP, B1, decl, o):
    out = list(ded_cust)
    # 欣楷楷 HY2630: 900 billed, 828 shipped, difference refunded to 私账
    g = next(g for g in AP['suppliers']['欣楷楷']['goods'] if '实际数量' in (g['note'] or ''))
    m = re.search(r'实际数量\s*(\d+)', g['note'])
    real = int(m.group(1))
    assert g['extra'].get('AG') == '差额已退私账' and g['qty'] == 900 and real == 828, g
    d = decl[g['decl_no']]
    amt = round((g['qty'] - real) * g['price'], 2)
    out.append(OrderedDict([('date', d['load_date']), ('kind', '供应商扣款'), ('contract_no', d['contract_no']), ('customer_usd', None),
                            ('supplier', '欣楷楷'), ('supplier_cny', amt), ('mode', '退私账'),
                            ('note', '实际只出%d双，应付按%d双%s元；差%d双×%s＝%s元，应付明细「差额已退私账」；退款日期没写，按装柜日' % (
                                real, g['qty'], fmt(g['amt']), g['qty'] - real, fmt(g['price']), fmt(amt))),
                            ('src', '应付 欣楷楷 r%d T/AG' % g['row'])]))
    o.note('%s（%s 装柜）欣楷楷 CELLO-5：报关和应付都是 900 双，出口清单备注「注意其实只有828双」、应付明细「实际数量828」「差额已退私账」：'
           '实际数量按 828 双（美元单价 6.2 不变，少 446.40 美元）；应付还是 900 双 37,350 元，差的 72 双×41.5＝2,988 元记一笔退私账的'
           '供应商扣款（日期没写，按装柜日）。' % (d['contract_no'], dstr(d['load_date'])))
    o.ask('%s 实际 828 双：客户是按 828 双付款（5,133.60 美元）吗？欣楷楷退的 2,988 元是哪天进私账的？' % d['contract_no'])
    # 丰足 2026/5/3 补柜费用 400 退私账 (boss list 1, 丰足 对账单)
    for x in B1['deductions']:
        if '柜运费' in x['item']:
            continue
        m = re.match(r'(\d{4})/(\d{1,2})/(\d{1,2})(.+)', x['item'])
        assert m and x['note'] == '退私账', x
        day = D(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        sup = canon(x['sheet'])
        cands = [dd['contract_no'] for dd in decl.values() if dd['load_date'] == day and dd['sup_qty'].get(sup)]
        cno = cands[0] if len(cands) == 1 else None
        out.append(OrderedDict([('date', day), ('kind', '供应商扣款'), ('contract_no', cno), ('customer_usd', None), ('supplier', sup),
                                ('supplier_cny', money(x['amount'])), ('mode', '退私账'),
                                ('note', '%s（%s对账单「应扣材料款项明细」，退私账）%s' % (
                                    x['item'], sup, '' if cno else '；%s 那天%s有 %s 两张报关单，没写是哪一张' % (
                                        '%d/%d' % (day.month, day.day), sup, '、'.join(cands)))),
                                ('src', '6月30日付款明细 %s r%d' % (x['sheet'], x['row']))]))
        o.note('丰足 5/1-15 对账单「应扣材料款项明细」有一笔「%s」%s 元，退私账，记供应商扣款；%s。' % (
            x['item'], fmt(money(x['amount'])), '报关单 %s' % cno if cno else '那天丰足有 %s 两张报关单，没对报关单' % '、'.join(cands)))
        if not cno:
            o.ask('丰足 %s 补柜费用 %s 元（退私账）是 %s 的？' % ('%d/%d' % (day.month, day.day), fmt(money(x['amount'])),
                                                        ' 还是 '.join(cands)))
    # 辰林: 「7-29延期扣款扣款9200已退回」「返工扣款2600，10月30日已退回」 (separate money, the AP amount is full)
    for g in AP['suppliers']['辰林']['goods']:
        for k, v in g['extra'].items():
            if not isinstance(v, str) or '扣款' not in v:
                continue
            amt = max(float(x) for x in re.findall(r'(\d{3,})', v))
            m1 = re.search(r'(\d{1,2})-(\d{1,2})延期扣款', v)
            m2 = re.search(r'(\d{1,2})月(\d{1,2})日已退回', v)
            day = D(YEAR, int(m1.group(1)), int(m1.group(2))) if m1 else D(YEAR, int(m2.group(1)), int(m2.group(2)))
            kind_txt = '延期扣款' if m1 else '返工扣款'
            dd = decl[g['decl_no']]
            out.append(OrderedDict([('date', day), ('kind', '供应商扣款'), ('contract_no', dd['contract_no']), ('customer_usd', None),
                                    ('supplier', '辰林'), ('supplier_cny', money(amt)), ('mode', '退私账'),
                                    ('note', '%s：辰林应付明细%s那行备注「%s」；应付和付款都是全额，所以是辰林另外把钱退回来；退到哪个账户没写，先按退私账' % (
                                        kind_txt, dd['contract_no'], v.strip())),
                                    ('src', '应付 辰林 r%d %s' % (g['row'], k))]))
            o.note('辰林 %s 那行备注「%s」：记一笔 %s 元的供应商扣款（%s），应付和付款都是全额，按辰林另外退回；退到哪个账户没写，先记退私账。' % (
                dd['contract_no'], v.strip(), fmt(money(amt)), kind_txt))
    o.ask('辰林「7-29延期扣款扣款9200已退回」「返工扣款2600，10月30日已退回」：是辰林把钱退给我们吗？进哪个账户（现在按私账）？客户那边有没有对应的扣款（美元）？')
    # 欣楷楷 HY2658 返工扣款 136,000 is inside 应付 M (K*L-136000): no deduction row, see the line note
    g = next(g for g in AP['suppliers']['欣楷楷']['goods'] if '返工扣款' in (g['note'] or ''))
    assert g['m_formula'] and g['m_formula'].replace(' ', '').endswith('-136000'), g['m_formula']
    dd = decl[g['decl_no']]
    o.note('欣楷楷 %s CELLO 9：应付明细 %s＝7,200×40.5－136,000＝155,600（「返工扣款已从货款中扣除」），买价金额按扣后的 155,600，'
           '扣款登记没有另记这 136,000（另记会扣两次）。' % (dd['contract_no'], g['m_formula']))
    o.ask('欣楷楷 %s 返工扣款 136,000 元：客户那边扣了我们多少美元？要不要在扣款登记里单独列出来（列的话买价要改回 291,600）？' % dd['contract_no'])
    o.note('展辉的货款是数量×单价减柜运费（「扣除运费做合同」，70 元/方），应付明细「柜运费XXXX元已减」：买价金额按应付明细扣了运费的数，扣的运费写在那行备注，'
           '扣款登记没有另记。')
    out.sort(key=lambda x: (x['date'], x['kind']))
    return out


# =============================================================== cash
FREIGHT_SEA = ('环明', '东方', '联骏', '华南中远', '长荣', '创兴发', '奋发', '宇骁', '茂林', '鑫辉翔')


def freight_category(it, cont0):
    lt = cont0['load_text']
    note = it['note'] if '退回' not in it['note'] else ''
    if lt:
        m = re.match(r'(\d{1,2})月', lt)
        month = D(YEAR, int(m.group(1)), 1) if m else None
        if '订舱' in lt:
            return '订舱费', month
        if '报关' in lt:
            return '报关费', month
        if '运费' in lt:
            return '国内运费', month
    if '改单' in cont0['container'] or '改单' in note:
        return '其他运杂费', None
    if note in ('入仓费', '港杂费'):
        return '其他运杂费', None
    if note == '报关费':
        return '报关费', None
    if note in ('运费', '报关费和运费'):
        return '海运费', None
    if it['payee'] == '华捷':
        return '报关费', None
    assert it['payee'] in FREIGHT_SEA, it
    return '海运费', None


def cash(REG, AP, TR, FR, FR2, RENT, TAX, LOAN, ADV, decl, o):
    rows = []
    seq = [0]

    def add(**kw):
        seq[0] += 1
        row = OrderedDict([(k, kw.get(k)) for k in ('date', 'account', 'category', 'party', 'contract_no', 'summary', 'inc', 'out',
                                                    'batch', 'container', 'load_date', 'belong_month', 'note', 'src')])
        row['_seq'] = seq[0]
        rows.append(row)
        return row

    # ---- supplier payments: 付款登记表 (cross-checked with the AP payment rows and the tracker)
    for sup in AP_ORDER:
        if sup not in REG:
            assert not AP['suppliers'][sup]['pays'], sup
            continue
        reg = REG[sup]['rows']
        aps = list(AP['suppliers'][sup]['pays'])
        for x in reg:
            b = batch_from(x['batch_raw'])
            assert b, x
            btxt = x['batch_raw'].strftime('%Y-%m-%d') + '出货' if to_date(x['batch_raw']) else txt(x['batch_raw']).replace('货款', '')
            hit = next((p for p in aps if same(p['amount'], x['amount']) and p['date'] == x['date']), None) or \
                next((p for p in aps if same(p['amount'], x['amount'])), None)
            notes = []
            if x['note']:
                notes.append(x['note'])
            if hit is None:
                o.rep('pay', '  %s %s %s 应付明细没有这笔' % (sup, dstr(x['date']), fmt(x['amount'])))
                notes.append('应付明细没有这笔付款')
            else:
                aps.remove(hit)
                if hit['date'] != x['date']:
                    o.rep('pay', '  %s %s：付款登记表 %s，应付明细 %s（r%d「%s」）' % (sup, fmt(x['amount']), dstr(x['date']),
                                                                       dstr(hit['date']) if hit['date'] else repr(hit['date_raw']),
                                                                       hit['row'], hit['text']))
                    notes.append('应付明细写%s付' % dstr(hit['date']))
                    o.note('%s 付款 %s 元：付款登记表写 %s，应付明细写 %s，按付款登记表。' % (sup, '{:,.2f}'.format(x['amount']), dstr(x['date']),
                                                                         dstr(hit['date'])))
                    o.ask('%s 付款 %s 元是 %s 还是 %s 付的？' % (sup, '{:,.2f}'.format(x['amount']), dstr(x['date']), dstr(hit['date'])))
                hb = batch_from(hit['text'])
                if hb != b:
                    o.rep('pay', '  %s %s：批次 付款登记表 %s，应付明细 %s' % (sup, fmt(x['amount']), b, hb))
                if '结清' in hit['text'] or '尚欠' in hit['text']:
                    notes.append(re.sub(r'^.*?(（.*）)$', r'\1', hit['text']) if '（' in hit['text'] else '')
            add(date=x['date'], account=ACC_PUB, category='付供应商货款', party=sup, summary='支付%s货款' % btxt, out=money(x['amount']),
                batch=b, note='；'.join(s for s in notes if s) or None, src='付款登记表 %s r%d' % (sup, x['row']))
        for p in aps:
            o.rep('pay', '  %s 应付明细 r%d %s %s 付款登记表没有' % (sup, p['row'], dstr(p['date']), fmt(p['amount'])))
    trk = {(t['supplier'], round(t['amount'], 2)): t for t in TR['pay']}
    for (sup, amt), t in trk.items():
        r = next((r for r in rows if r['party'] == sup and same(r['out'], amt)), None)
        if r is None:
            o.rep('pay', '  跟踪表付款 %s %s %s 付款登记表没有' % (sup, dstr(t['date']), fmt(amt)))
        elif r['date'] != t['date']:
            o.rep('pay', '  跟踪表付款录入 %s %s 写 %s，付款登记表 %s' % (sup, fmt(amt), dstr(t['date']), dstr(r['date'])))
            o.note('应付账款跟踪表「付款录入」盛裕发 600,000 写 %s，付款登记表和应付明细都是 %s，按付款登记表。' % (dstr(t['date']), dstr(r['date'])))
    o.note('供应商货款按「供应商付款登记表」逐笔记（都是公账-8159 付的），批次按原表「出货日期」那栏：写日期的按那天，写「X月X日至X月X日」的按结束那天（1～15 日＝上，16 日到月底＝下）。')

    # ---- freight (出口清单那本的「2026年柜运费明细」)
    by_load = defaultdict(list)
    for d in decl.values():
        by_load[d['load_date']].append(d['contract_no'])
    refunds = []
    for it in FR['items']:
        conts = [c for c in it['containers']]
        c0 = conts[0]
        cat, month = freight_category(it, c0)
        names = []
        for c in conts:
            cn = re.sub(r'改单费$', '', c['container']).strip()
            if cn and cn not in names:
                names.append(cn)
        loads = [c['load'] for c in conts if c['load']]
        load = loads[0] if loads else None
        per = []          # (container, load, [declarations]) with ±1 day when the day itself has none
        for c in conts:
            if not c['load']:
                continue
            ks = by_load.get(c['load'], [])
            near = ''
            if not ks:
                for dlt in (-1, 1):
                    ks = ks + by_load.get(c['load'] + dt.timedelta(days=dlt), [])
                near = '（同日没有报关单，前后一天的）' if ks else '（前后一天也没有报关单）'
            per.append((re.sub(r'改单费$', '', c['container']).strip(), c['load'], ks, near))
        cands = sorted({k for _, _, ks, _ in per for k in ks})
        exact = all(len(ks) == 1 and not near for _, _, ks, near in per)
        cno = cands[0] if per and len(cands) == 1 and exact else None
        acc = ACC_PRIV if '私账' in it['note2'] else ACC_PUB
        notes = []
        if it['note'] and '退回' not in it['note']:
            notes.append(it['note'])
        if it['note2']:
            notes.append(it['note2'])
        if any('改单费' in c['container'] for c in conts):
            notes.append('改单费')
        if it['tax_text']:
            notes.append('税点 %s' % it['tax_text'])
        if it['formula'] and re.search(r'[+\-]', it['formula'][1:]):
            notes.append('原表金额 %s' % it['formula'])
        if load and not cno:
            if len(per) == 1:
                notes.append('%s装柜的报关单%s：%s' % (ds(per[0][1]), per[0][3], '/'.join(per[0][2]) or '没有'))
            else:
                notes.append('柜号→报关单：%s' % '；'.join('%s(%s)→%s%s' % (cn, ds(ld), '/'.join(ks) or '没有', nr)
                                                       for cn, ld, ks, nr in per))
        if it['payee'] in ('华捷',):
            notes.append('原表没写费用类别，250 跟别的单柜报关费一样，先记报关费')
        if it['payee'] == '鑫辉翔':
            notes.append('《各项费用明细》写 2,213.32（=2113.64+99.68，没有那 250）')
        summ = {'海运费': '海运费', '国内运费': '国内运费', '订舱费': '订舱费', '报关费': '报关费', '其他运杂费': '运杂费'}[cat]
        if month:
            summ = '%d月%s（月结）' % (month.month, summ)
        elif names:
            summ = '%s 柜号%s' % (summ, '/'.join(names))
        r = add(date=it['date'], account=acc, category=cat, party=it['payee'], contract_no=cno, summary=summ, out=money(it['amount']),
                container='/'.join(names) or None, load_date=load, belong_month=month, note='；'.join(notes) or None,
                src='柜运费明细 r%d' % it['row'])
        if '10月23日汇的那两笔已退回' in it['note'] and it['payee'] == '华捷':
            refunds.append(it)
    # the same container paid twice as 海运费 (WHSU6510013: 东方 9/4 and 联骏 9/6)
    seen = defaultdict(list)
    for r in rows:
        if r['category'] == '海运费' and r['container']:
            for cn in r['container'].split('/'):
                seen[cn].append(r)
    for cn, rs in seen.items():
        if len(rs) > 1:
            o.rep('freight', '  同一个柜号两次海运费：%s %s' % (cn, '；'.join('%s %s %s' % (dstr(r['date']), r['party'], fmt(r['out'])) for r in rs)))
            o.note('柜号 %s 有两笔海运费（%s），照原表都记；可能其中一个柜号写错了。' % (
                cn, '、'.join('%s 付%s %s' % (ds(r['date']), r['party'], fmt(r['out'])) for r in rs)))
            loads = {}
            for it in FR['items']:
                for c in it['containers']:
                    if c['container'] == cn:
                        loads['柜运费明细 r%d' % it['row']] = c['load']
            o.ask('柜号 %s 出现在两笔海运费里（%s），是不是有一个柜号写错了？' % (
                cn, '；'.join('%s 付%s %s，这个柜写 %s 装柜' % (ds(r['date']), r['party'], fmt(r['out']), ds(loads.get(r['src'])))
                             for r in rs)))
    # containers vs declarations per 装柜日期 (for the allocation design)
    cont_by_day = defaultdict(set)
    for it in FR['items']:
        for c in it['containers']:
            if c['load'] and c['container']:
                cont_by_day[c['load']].add(re.sub(r'改单费$', '', c['container']).strip())
    days = sorted(set(cont_by_day) | set(by_load))
    nodecl = [d for d in days if d not in by_load]
    nocont = [d for d in days if d not in cont_by_day]
    o.rep('freight', '  装柜日期 %d 天：报关单 %d 张、柜号 %d 个；有报关单没柜号 %d 天（%s），有柜号没报关单 %d 天（%s）' % (
        len(days), sum(len(v) for v in by_load.values()), sum(len(v) for v in cont_by_day.values()), len(nocont),
        ' '.join('%s:%s' % (ds(d), '/'.join(by_load[d])) for d in nocont), len(nodecl), ' '.join(ds(d) for d in nodecl)))
    odd = []
    for d in days:
        nd, nc = len(by_load.get(d, [])), len(cont_by_day.get(d, []))
        if nd != nc:
            o.rep('freight', '    %s 报关单 %d（%s）柜 %d（%s）' % (ds(d), nd, '/'.join(by_load.get(d, [])), nc, '/'.join(sorted(cont_by_day.get(d, [])))))
            odd.append('%s 报关单 %s、柜 %s' % (ds(d), '/'.join(by_load.get(d, [])) or '没有', '/'.join(sorted(cont_by_day.get(d, []))) or '没有'))
    o.note('柜运费明细的柜号按装柜日期跟报关单对：%d 天里大多数一张报关单一个柜，对不上的有 %s；10/29 的 HY2686、10/31 的 HY2685 还没有柜运费。' % (
        len(days), '；'.join(x for x in odd if not x.startswith('10-29') and not x.startswith('10-31'))))
    o.ask('4/18 装柜的 HY2606 没有柜运费，4/24 却有两个柜（东方 232467220、联骏 234697220）只对到 HY2608，是不是其中一个是 HY2606 的？'
          '7/5 有一个柜（6505796250）、8/23 有一个柜（CSNU6950783）同日没有报关单：HY2648 是 7/4 还是 7/5 装柜（应付明细写 7/5）？'
          '8/22 的 HY2668、HY2669 是不是一个 8/22、一个 8/23？')
    # 茂林's two 10/23 payments came back (note on rows 118-119)
    assert len(refunds) == 1
    back = [r for r in rows if r['party'] == '茂林' and r['date'] == D(YEAR, 10, 23)]
    assert len(back) == 2 and same(sum(r['out'] for r in back), 915.34 + 2113.64), back
    for r in back:
        add(date=D(YEAR, 10, 26), account=ACC_PUB, category='运杂费退款', party='茂林', contract_no=r['contract_no'],
            summary='茂林退回 10/23 付的%s 柜号%s' % (r['summary'].split(' ')[0], r['container']), inc=r['out'],
            container=r['container'], load_date=r['load_date'],
            note='原表「10月23日汇的那两笔已退回」，退回日期没写，按记这句备注那天（10/26）', src='柜运费明细 r%d L列' % refunds[0]['row'])
        r['note'] = '；'.join(x for x in (r['note'], '这笔已退回（10/26 记退款）') if x)
    o.note('柜运费用《出口清单…》那本的「2026年柜运费明细」（%d 笔、合计 %s、%d 柜）；《各项费用明细》的「26运费明细」只有鑫辉翔一笔不一样（%s，少 250），没用。' % (
        len(FR['items']), '{:,.2f}'.format(FR['total']), FR['count_total'],
        '{:,.2f}'.format(next(i['amount'] for i in FR2['items'] if i['payee'] == '鑫辉翔'))))
    o.ask('鑫辉翔 10/26 那笔：《出口清单》那本是 2,463.32（=250+2,113.64+99.68），《各项费用明细》是 2,213.32（税点 2,191.41×1.01 也是 2,213.32），'
          '差的 250 是不是华捷那笔 250 算了两次？现在按 2,463.32。')
    o.note('柜运费分类：单柜付给船公司/货代（东方、联骏、环明、华南中远、长荣等）记海运费；龙畅通「X月运费」记国内运费，共赢「X月报关费」记报关费，'
           '海鹏通达「X月订舱费」记订舱费，这三家按原表写的月份记归属月份；单柜备注写报关费的记报关费，入仓费、港杂费、改单费记其他运杂费；'
           '宇骁、创兴发、奋发、茂林备注写「运费」的单柜费用先记海运费；华捷 250 没写类别，先记报关费。')
    o.ask('柜运费：宇骁、创兴发、奋发、茂林写「运费」的单柜费用是海运费还是国内运费？华捷 250 是不是报关费？')
    o.note('茂林 10/23 汇的两笔（915.34、2,113.64）原表写「已退回」，没写退回日期，按写这句备注的 10/26 记运杂费退款（公账）。')
    o.ask('茂林退回的两笔（915.34、2,113.64）是哪天退的、退到哪个账户？鑫辉翔 2,463.32 里的 2,113.64 是不是重新付茂林那个柜（CSNU6950783）的钱？')
    o.note('敏邦仓储入仓费 672 原表写「私账付款」，记私账。')
    o.note('柜运费单柜付款：一个柜号只对到一张报关单（同一天只有一张）的才填报关单号，同一天有几张报关单的写在备注，归集时要选。')

    # ---- rent / property
    for x in RENT['rows']:
        if x['summary'] == '两押一租':
            rent = 2186.0
            dep = round(x['amount'] - rent, 2)
            assert same(dep, 2 * rent), x
            add(date=x['date'], account=ACC_PUB, category='押金', party=x['payee'], summary='房租押金（两押一租的两押）', out=dep,
                note='原表「两押一租」%s 拆成押金 %s＋房租 %s；没写哪个账户付的，先记公账' % (fmt(x['amount']), fmt(dep), fmt(rent)),
                src='房租明细 r%d' % x['row'])
            add(date=x['date'], account=ACC_PUB, category='房租', party=x['payee'], summary='房租（两押一租的一租）', out=rent,
                note='见上一行', src='房租明细 r%d' % x['row'])
        else:
            cat = {'房租': '房租', '物业水电费': '物业水电费'}[x['summary']]
            add(date=x['date'], account=ACC_PUB, category=cat, party=x['payee'], summary=x['summary'], out=money(x['amount']),
                note=x['note'] or None, src='房租明细 r%d' % x['row'])
    o.note('房租：5/30「两押一租」6,558 拆成押金 4,372（两个月）＋房租 2,186；中科慧谷收房租，读吧收物业水电费。')
    o.ask('房租 8/4 付 2,932、9/4 付 1,440，跟月租 2,186 不一样，里面有什么？押金 4,372 退房时退回吗？')

    # ---- taxes
    for x in TAX['rows']:
        k = x['kind']
        cat = '企业所得税' if '企业所得税' in k else '印花税' if '印花税' in k else '个人所得税' if '个人所得税' in k else '其他税费'
        add(date=x['date'], account=ACC_PUB, category=cat, party=None, summary=k, out=money(x['amount']),
            note=('日期是合并单元格，跟上一行同一天' if x['date_merged'] else None), src='税费明细 r%d' % x['row'])
    o.note('税费按「26年税费明细」逐笔记，没写日期的两行是合并单元格（跟上一行同一天）；没写哪个账户，先记公账-8159。')
    o.ask('6/15 交了个人所得税 92.40，工资表上个税都是 0，这是谁的个税？')

    # ---- legal representative's loan
    for x in LOAN['rows']:
        if x['amount'] > 0:
            add(date=x['date'], account=ACC_PUB, category='借入款', party='杨琦琦', summary='收到法人杨琦琦借款', inc=money(x['amount']),
                note='对方户名%s，开户行%s（她自己的卡，工资表上也是这张）；进哪个账户没写，先记公账' % (x['name'], x['bank']),
                src='法人往来明细 r%d' % x['row'])
        else:
            add(date=x['date'], account=ACC_PUB, category='归还借款', party='杨琦琦', summary='归还法人杨琦琦借款', out=money(-x['amount']),
                note='原表「%s」；从哪个账户还的没写，先记公账' % x['name'], src='法人往来明细 r%d' % x['row'])
    o.note('法人杨琦琦：4/1～5/28 借给公司 300,000（从她的工行卡尾号 8842 转来），8/29～11/4 还了 250,000，还欠她 50,000。')
    o.ask('税费、房租、物业水电、法人借款和还款是从哪个账户付/收的？现在都记公账-8159。')

    # ---- advanced freight recovered into 私账 (lump sums, no dates)
    for sup_sheet, v in ADV['suppliers'].items():
        sup = canon(sup_sheet)
        by_row = {s['row']: s for s in v['ships']}
        for g in v['groups']:
            ships = [by_row[r] for r in g['rows'] if r in by_row]
            assert ships, g
            last = max(s['date'] for s in ships)
            cons = sorted({s['_contract'] for s in ships if s.get('_contract')})
            notes = ['收款没有日期，按这批最后一次出货日（%s）记' % ds(last)]
            if g['note']:
                notes.append('原表备注「%s」' % g['note'])
            if len(cons) > 1:
                notes.append('包括报关单 %s' % '/'.join(cons))
            add(date=last, account=ACC_PRIV, category='收回代垫运费', party=sup, contract_no=cons[0] if len(cons) == 1 else None,
                summary='收回代垫柜运费（%s出货）' % '、'.join(ds(s['date']) for s in ships), inc=money(g['amount']),
                load_date=min(s['date'] for s in ships), note='；'.join(notes),
                src='应收供应商运费 %s r%s' % (sup_sheet, '-'.join(str(r) for r in (g['rows'][0], g['rows'][-1])) if len(g['rows']) > 1 else g['row']))
    o.note('代垫运费收回：原表「已收款」是一批出货合在一起收的、没有日期，按那批最后一次出货日记，都进私账（需求说代垫运费走私账收）。')

    rows.sort(key=lambda r: (r['date'], r['_seq']))
    for r in rows:
        del r['_seq']
    return rows


# =============================================================== invoices
def invoices(AP, B1, B2, TR, o):
    # invoice date per AP line from the boss lists
    inv_date = {}
    used = set()
    for B, tag in ((B1, '6月30日付款明细'), (B2, '7月15日付款明细')):
        for bl in B['lines']:
            sup = canon(bl['supplier'])
            goods = AP['suppliers'][sup]['goods']
            # the 6月30日 list has no 规格 column: two rows (PU面/布面) can match, take them in order
            hit = [g for g in goods if g['load_date'] == bl['load_date'] and n_order(g['order_raw']) == n_order(bl['order_raw'])
                   and n_item(g['item_raw']) == n_item(bl['item_raw']) and g['qty'] == bl['qty'] and (sup, g['row']) not in used]
            assert hit and same(hit[0]['amt'], bl['amt']), (tag, bl, [(g['row'], g['amt']) for g in hit])
            g = hit[0]
            used.add((sup, g['row']))
            if bl['inv_date']:
                old = inv_date.get((sup, g['row']))
                assert old is None or old[0] == bl['inv_date'], (sup, g['row'])
                inv_date[(sup, g['row'])] = (bl['inv_date'], '%s r%d' % (tag, bl['inv_rows'][0]))
    trk = defaultdict(list)
    for t in TR['inv']:
        sup, b = t['batch'].split('|')
        trk[(canon(sup), b)].append(t)
    groups = OrderedDict()
    for sup in AP_ORDER:
        for g in AP['suppliers'][sup]['goods']:
            if not g['inv']:
                continue
            b = batch_of(g['load_date'])
            dt_src = inv_date.get((sup, g['row']))
            if dt_src is None and (sup, b) in trk:
                tt = trk[(sup, b)]
                assert len(tt) == 1, tt
                dt_src = (tt[0]['date'], '应付账款跟踪表 开票录入 r%d' % tt[0]['row'])
            elif dt_src is not None and (sup, b) in trk:
                assert trk[(sup, b)][0]['date'] == dt_src[0], (sup, b)
            key = (sup, b, dt_src[0] if dt_src else None)
            grp = groups.setdefault(key, {'amount': 0.0, 'rows': [], 'cons': [], 'src': set()})
            grp['amount'] += g['inv']
            grp['rows'].append(g['row'])
            if g['sup_contract'] and g['sup_contract'] not in grp['cons']:
                grp['cons'].append(g['sup_contract'])
            if dt_src:
                grp['src'].add(dt_src[1].split(' r')[0])
    out = []
    for (sup, b, d), grp in groups.items():
        out.append(OrderedDict([('date', d), ('supplier', sup), ('batch', b), ('sup_contract', '/'.join(grp['cons']) or None),
                                ('inv_no', None), ('amount', money(grp['amount'])),
                                ('note', ('发票日期取自%s' % '、'.join(sorted(grp['src']))) if d else '原表没有发票日期'),
                                ('src', '应付 %s R列 r%s' % (sup, ','.join(str(r) for r in grp['rows'])))]))
    # tracker amounts per batch must equal the AP R sums
    for (sup, b), tt in trk.items():
        got = sum(x['amount'] for x in out if x['supplier'] == sup and x['batch'] == b)
        assert same(got, sum(t['amount'] for t in tt)), (sup, b, got)
    nd = sum(1 for x in out if x['date'] is None)
    o.note('发票：没有发票号码；已开票金额按应付明细 R 列，按工厂、装柜批次（1～15 日＝上，16 日到月底＝下）、发票日期合成一行；'
           '发票日期只有两份付款明细（5 月上、下半月）和应付账款跟踪表「开票录入」（只有盛裕发）有，其余 %d 行没有日期。' % nd)
    o.ask('发票日期：只有 5 月两份付款明细和盛裕发有发票日期，其他工厂各批次的发票是哪天开的（或收到的）？发票号码要不要登记？')
    return out


# =============================================================== advances
def advances_rows(ADV, decl, o):
    out = []
    by = defaultdict(list)
    for sup_sheet, v in ADV['suppliers'].items():
        for s in v['ships']:
            by[(canon(sup_sheet), s['date'])].append((sup_sheet, s))
    for (sup, day), items in by.items():
        cands = []
        for delta in (0, 1, -1, 2, -2):
            dd = day + dt.timedelta(days=delta)
            cands = [d for d in decl.values() if d['load_date'] == dd and d['sup_qty'].get(sup)]
            if cands:
                break
        note = ''
        if len(cands) == len(items) == 1:
            items[0][1]['_contract'] = cands[0]['contract_no']
        elif len(cands) == len(items) > 1:
            ss = sorted(items, key=lambda x: -x[1]['cbm'])
            cc = sorted(cands, key=lambda d: -d['sup_qty'][sup])
            for (sh, s), d in zip(ss, cc):
                s['_contract'] = d['contract_no']
                s['_note'] = '同一天%s有%d张报关单，按方数和双数大小对应（%s方↔%s %s双）' % (
                    sup, len(cc), fmt(s['cbm']), d['contract_no'], fmt(d['sup_qty'][sup]))
        else:
            for sh, s in items:
                s['_note'] = '对不到唯一的报关单（候选：%s）' % ('/'.join(d['contract_no'] for d in cands) or '没有')
        if cands and cands[0]['load_date'] != day:
            for sh, s in items:
                s['_note'] = '出货日期%s，对到%s装柜的%s' % (ds(day), ds(cands[0]['load_date']), cands[0]['contract_no'])
    for sup_sheet, v in ADV['suppliers'].items():
        sup = canon(sup_sheet)
        for s in v['ships']:
            notes = []
            if s.get('_note'):
                notes.append(s['_note'])
            calc = round(s['cbm'] * s['rate'], 2)
            if not same(calc, s['amount']):
                notes.append('原表金额%s（%s方×%s＝%s）' % (fmt(money(s['amount'])), fmt(s['cbm']), fmt(s['rate']), fmt(calc)))
            if s['note']:
                notes.append('原表备注「%s」' % s['note'])
            if s['block_month'] != s['date'].month:
                notes.append('原表放在%d月那一块' % s['block_month'])
            out.append(OrderedDict([('date', s['date']), ('supplier', sup), ('contract_no', s.get('_contract')), ('cbm', float(s['cbm'])),
                                    ('rate', price(s['rate'])), ('amount', money(s['amount'])), ('note', '；'.join(notes) or None),
                                    ('src', '应收供应商运费 %s r%d' % (sup_sheet, s['row']))]))
            o.rep('adv', '  %s %s %s方 %s → %s %s' % (sup, ds(s['date']), fmt(s['cbm']), fmt(money(s['amount'])),
                                                      s.get('_contract') or '-', s.get('_note') or ''))
    out.sort(key=lambda x: (x['date'], AP_ORDER.index(x['supplier'])))
    o.note('代垫运费：「应收供应商运费明细」每次出货一行（方数×75 元，原表有些取整到元，按原表金额），按出货日期和工厂对到报关单；'
           '同一天有两张报关单的按方数和双数大小对应（盛裕发 5/1、欣楷 6/26），欣楷 6/7 那次对到 6/6 装柜的 HY2630。')
    return out


# =============================================================== payroll
def payroll(PAY, OCT, o):
    oct_by = {r['name']: r for r in OCT['rows']}
    emps, rows = [], []
    for e in PAY['emps']:
        name = e['name']
        note = []
        idno, phone, bank, join = e['idno'], e['phone'], e['bank'], e['join']
        leave = None
        m = re.search(r'(\d{4})/(\d{1,2})/(\d{1,2})已离职', e['note'])
        if m:
            leave = D(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        copied = [x for x in PAY['emps'] if x is not e and x['idno'] == e['idno']]
        if copied and copied[0]['row'] < e['row']:
            src = copied[0]
            ot = oct_by.get(name)
            assert ot and ot['idno'] != src['idno'], name
            idno, phone, bank = ot['idno'], ot['phone'], None
            sep = next((zh_date(c['comment_net']) for c in e['months'].values() if '计薪时间' in c['comment_net']), None)
            m2 = re.search(r'计薪时间(\d{1,2})月(\d{1,2})日', ' '.join(c['comment_net'] for c in e['months'].values()))
            join = D(YEAR, int(m2.group(1)), int(m2.group(2))) if m2 else None
            note.append('总工资表这一行的身份证、电话、银行卡、入职日期跟%s一样（复制的）：身份证、电话按10月工资表，银行卡不明，'
                        '入职日按批注「计薪时间%d月%d日」' % (src['name'], join.month, join.day))
            e['_copied_from'] = src
        if e['note'] and not m:
            note.append(re.sub(r'\s+', ' ', e['note']))
        emps.append(OrderedDict([('name', name), ('position', e['position']), ('idno', idno or None), ('phone', phone or None),
                                 ('bank', bank or None), ('join_date', join), ('leave_date', leave), ('base', money(e['base'])),
                                 ('note', '；'.join(note) or None)]))
        for mth, c in e['months'].items():
            if c['due'] is None and c['gross'] is None and c['net'] is None:
                continue
            if c['net'] is None:
                o.skip('总工资表 %s %d月（第%d行）' % (name, mth, e['row']), '应发 %s，没有实发' % fmt(c['gross']),
                       '这一行是从%s复制的，%d月实发是空的，实发合计也没算，不搬' % (e.get('_copied_from', {}).get('name', '别人'), mth))
                continue
            notes = []
            if c['comment_net']:
                pd = zh_date(c['comment_net'].split('\n')[-1])
                if '计薪时间' in c['comment_net']:
                    notes.append(c['comment_net'].split('\n')[0].strip())
                if pd and '发放' in c['comment_net']:
                    notes.append('发放日期%s（批注）' % pd.isoformat())
            if c['gross_formula'] is None and c['gross'] is not None and c['due']:
                notes.append('应发是直接填的%s（%s）' % (fmt(c['gross']), re.sub(r'\s+', ' ', e['note']) or '没写原因'))
            if c['att_formula']:
                notes.append('出勤 %s' % c['att_formula'].lstrip('='))
            if mth == 10 and name in oct_by and oct_by[name]['note']:
                notes.append(oct_by[name]['note'])
            rows.append(OrderedDict([('month', D(YEAR, mth, 1)), ('name', name), ('base', money(e['base'])), ('due_days', qty(c['due'])),
                                     ('att_days', qty(c['att'])), ('other', money(c['other'])), ('gross', money(c['gross'])),
                                     ('social', money(c['social'])), ('iit', money(c['iit'])), ('other_ded', money(c['other_ded'])),
                                     ('net', money(c['net'])), ('note', '；'.join(notes) or None)]))
    rows.sort(key=lambda r: (r['month'], [x['name'] for x in emps].index(r['name'])))
    o.note('工资：「26总工资表」3～10 月按原表的应发、实发搬（实发合计 177,105.48 跟原表一样）；批注里的发放日期写在备注。'
           '工资是从哪个账户发的原表没写，资金台账没有记发工资。')
    o.note('李玉妹：总工资表那一行的身份证、电话、银行卡、入职日期跟纪彩梅一样（复制的），6～8 月有应发（2,016.67、5,500、5,500）没有实发、'
           '也没算进实发合计，没搬；身份证、电话按 10 月工资表；9 月按批注「计薪时间9月17日至10月16日」直接填的 5,000（第一个月 5,000），'
           '10 月按 10/17～10/31 共 15 天。')
    o.ask('工资是从哪个账户发的（公账还是私账）？批注有发放日期，确认后可以补进资金台账；杨琦琦（法人）每月 8,000 有没有发？10 月工资发了没有？')
    o.ask('李玉妹是不是 9/17 入职？总工资表 6～8 月那几格是不是复制纪彩梅的（没有发）？她的银行卡号是多少？')
    return emps, rows


# =============================================================== accounts / parties
def accounts(o):
    o.note('资金账户：公账-8159（人民币对公户，付供应商货款）、美元账户（收汇）、私账（老板/法人私人账户，收代垫运费和退私账的钱）；'
           '杨琦琦的工行-8842 是她自己的卡，不是公司的账户。')
    o.ask('美元账户的开户行和账号是多少？私账是不是尾号 3237 的卡（盛裕发 6 月代垫运费收款备注「3237卡」）？')
    return [
        OrderedDict([('name', ACC_PUB), ('cur', 'CNY'), ('type', '公户'),
                     ('note', '人民币对公户（尾号8159）：供应商货款都从这里付；货代、房租、税费、法人借还款没写账户的也先记这里')]),
        OrderedDict([('name', ACC_USD), ('cur', 'USD'), ('type', '公户'), ('note', '收外汇的美元账户（开户行、账号原表没有）')]),
        OrderedDict([('name', ACC_PRIV), ('cur', 'CNY'), ('type', '私户'),
                     ('note', '老板/法人私人账户：收回代垫运费、供应商退私账的钱、敏邦仓储入仓费（私账付款）；盛裕发 6 月代垫运费收款备注「3237卡」')]),
    ]


def parties(AP, FR, PAY, B1, B2, o):
    out = [OrderedDict([('name', CUSTOMER), ('kind', '客户'), ('full', None), ('freight_mode', ''), ('cbm_rate', None),
                        ('note', '出口清单没有客户栏，所有报关单都记这一个客户')])]
    fr = AP['freight']
    mode_map = {}
    for k, v in fr.items():
        mode_map[canon(k)] = v
    short = {
        '运费退私账': '代垫按方退私账', '9月份现在暂定不含运费': '代垫按方退私账', '扣除运费做合同': '扣除运费做合同',
        '报价不含运费（FOB）': 'FOB不含运费',
    }
    sup_notes = {
        '盛裕发': '对账单抬头「盛裕发鞋厂」',
        '丰足': '对账单抬头「丰足鞋厂」；4 月以前代垫运费按 75 元/方退私账；5/3 补柜费用 400 退私账；'
               '6～7 月一些丰足订单号的货（「新丰足转鑫步达」）记在鑫步达',
        '鑫步达': '4 月以前代垫运费按 75 元/方退私账；6～7 月有「新丰足转鑫步达」的货（订单号写丰足）；HY2631 NILE 38 2,604 双「未对账、转给盛程」',
        '盛程': '6 月以前代垫运费按 75 元/方退私账',
        '欣楷楷': '出口清单、代垫运费表、柜运费扣减情况写「欣楷」',
        '辰林': '柜运费扣减情况原文「9月份现在暂定不含运费」75/方；应付明细「运费退私账」',
        '展辉': '货款＝数量×单价－柜运费（70 元/方）',
    }
    for name in AP_ORDER + ['宏业', '诗恬']:
        v = mode_map.get(name)
        raw = re.sub(r'\s+', '', v['mode']) if v else ''
        if raw.startswith('5月份开始'):
            fm = '单价减0.5(5月起)'
        elif raw.startswith('7月份开始'):
            fm = '单价减0.5(7月起)'
        else:
            fm = short.get(raw, raw)
        rate = None
        if v and v['rate']:
            m = re.match(r'(\d+)/方', v['rate'])
            rate = float(m.group(1)) if m else None
        note = sup_notes.get(name, '')
        if name == '宏业':
            note = '只在「柜运费扣减情况」出现，其他表没有数据'
        if name == '诗恬':
            note = '不是我们的工厂：10/16 柜（HY2684）报关时把诗恬工厂 2,160 双童鞋报到我们名下'
        if v and v['mode_merged']:
            note = '；'.join(x for x in (note, '柜运费扣减情况是合并单元格，跟上面那家一样「%s」' % raw) if x)
        out.append(OrderedDict([('name', name), ('kind', '工厂'), ('full', {'盛裕发': '盛裕发鞋厂', '丰足': '丰足鞋厂'}.get(name)),
                                ('freight_mode', fm), ('cbm_rate', rate), ('note', note or None)]))
    o.note('柜运费扣减情况 B6:B12 是合并单元格，丰足、健利、联盟、宏业、会宏、文鑫隆跟鑫步达一样「5月份开始含税单价减0.5元/双」；B2:B3 合并，欣楷跟盛裕发一样「运费退私账」。')
    o.ask('辰林「9月份现在暂定不含运费」是什么意思：9 月以后辰林的运费还要我们代垫再收回吗？')
    fw_notes = {'龙畅通': '国内段运费，按月结', '共赢': '报关费，按月结', '海鹏通达': '订舱费，按月结', '茂林': '10/23 付的两笔（915.34、2,113.64）已退回',
                '鑫辉翔': '10/26 付 2,463.32＝250＋2,113.64＋99.68', '敏邦仓储': '入仓费，私账付款', '华捷': '没写费用类别（250）'}
    seen = []
    for it in FR['items']:
        if it['payee'] and it['payee'] not in seen:
            seen.append(it['payee'])
    for p in seen:
        out.append(OrderedDict([('name', p), ('kind', '货代'), ('full', None), ('freight_mode', ''), ('cbm_rate', None),
                                ('note', fw_notes.get(p))]))
    out.append(OrderedDict([('name', '中科慧谷'), ('kind', '房东'), ('full', None), ('freight_mode', ''), ('cbm_rate', None),
                            ('note', '收房租和押金')]))
    out.append(OrderedDict([('name', '读吧'), ('kind', '房东'), ('full', None), ('freight_mode', ''), ('cbm_rate', None),
                            ('note', '收物业水电费')]))
    out.append(OrderedDict([('name', '杨琦琦'), ('kind', '个人'), ('full', None), ('freight_mode', ''), ('cbm_rate', None),
                            ('note', '法人：借给公司钱（工行-8842 是她的卡）；也在工资表上（法人，月薪 8,000）')]))
    for e in PAY['emps']:
        if e['name'] == '杨琦琦':
            continue
        out.append(OrderedDict([('name', e['name']), ('kind', '员工'), ('full', None), ('freight_mode', ''), ('cbm_rate', None),
                                ('note', e['position'] or None)]))
    names = [p['name'] for p in out]
    assert len(set(names)) == len(names), names
    return out


# =============================================================== checks
def checks(res, X, AP, REG, ADV, FR, PAY, OCT, RENT, TAX, LOAN, TR, B1, B2, decl, o):
    L = res['lines']

    def damt(ln):
        return ln['decl_amt'] if ln['decl_amt'] is not None else round(ln['decl_qty'] * (ln['decl_price'] or 0), 2)

    def aqty(ln):
        return ln['act_qty'] if ln['act_qty'] is not None else ln['decl_qty']

    def aamt(ln):
        if ln['act_amt'] is not None:
            return ln['act_amt']
        if ln['act_qty'] is not None:
            return round(ln['act_qty'] * (ln['act_price'] if ln['act_price'] is not None else ln['decl_price'] or 0), 2)
        return damt(ln)

    def bamt(ln):
        if ln['buy_amt'] is not None:
            return ln['buy_amt']
        if ln['buy_price'] is None:
            return 0.0
        return round(aqty(ln) * ln['buy_price'], 2)

    t = X['totals']
    o.check('出口清单 数量合计（K333）', t['qty'], sum(ln['decl_qty'] for ln in L))
    o.check('出口清单 金额合计USD（M333）', t['amt'], round(sum(damt(ln) for ln in L), 2))
    o.check('出口清单 收汇合计USD（Q333）', t['rec'], round(sum(r['net_usd'] for r in res['receipts']), 2))
    o.check('出口清单 尚未收汇USD（Q2＝M333－Q3）', t['Q2'], round(sum(damt(ln) for ln in L) - sum(r['net_usd'] for r in res['receipts']), 2))
    o.check('出口清单 报关单张数（协议号）', len({e['contract_no'] for e in X['lines']}), len({ln['contract_no'] for ln in L}))
    o.check('出口清单 行数（＋HY2684 实际出货2行）', len(X['lines']) + 2, len(L))
    for kind, b in X['blocks'].items():
        dn = b['items'][0]['decl_no']
        mine = [ln for ln in L if ln['decl_no'] == dn]
        if kind == 'declared':
            o.check('10月16日柜 报关数量', b['total_qty'], sum(ln['decl_qty'] for ln in mine))
            o.check('10月16日柜 报关金额USD', b['total_amt'], round(sum(damt(ln) for ln in mine), 2))
        else:
            o.check('10月16日柜 实际数量', b['total_qty'], sum(aqty(ln) for ln in mine))
            o.check('10月16日柜 实际金额USD', b['total_amt'], round(sum(aamt(ln) for ln in mine), 2))
    o.check('收汇 笔数（Q栏有金额的格）', len(X['receipts']), len(res['receipts']))
    for r in res['receipts']:
        if r['alloc']:
            o.check('收汇 %s 核销＝实收＋手续费' % r['ref'], r['net_usd'], round(sum(a for _, a in r['alloc']) - (r['fee_usd'] or 0), 2))
    gap = next(x['value'] for x in X['extras'] if x['col'] == 18)
    o.check('收汇 HY2604+HY2605 差额（R24）', money(gap), sum(d['customer_usd'] for d in res['deductions'] if d['kind'] == '客户扣款'))
    # AP
    Y = AP['year']
    tot = AP['total']
    buy_by = defaultdict(float)
    for ln in L:
        buy_by[ln['supplier']] += bamt(ln)
    pay_by = defaultdict(float)
    for c in res['cash']:
        if c['category'] == '付供应商货款':
            pay_by[c['party']] += c['out']
    inv_by = defaultdict(float)
    for x in res['invoices']:
        inv_by[x['supplier']] += x['amount']
    o.check('应付 本年货款合计（汇总表C17）', tot['goods'], round(sum(buy_by.values()), 2))
    o.check('应付 本年还款合计（汇总表D17）', tot['paid'], round(sum(pay_by.values()), 2))
    o.check('应付 本年结欠合计（汇总表G17）', tot['due'], round(sum(buy_by.values()) - sum(pay_by.values()), 2))
    o.check('应付 已开票合计（汇总表H17）', tot['inv'], round(sum(inv_by.values()), 2))
    o.check('应付 未开票合计（汇总表I17＝货款－已开票）', tot['uninv'], round(sum(buy_by.values()) - sum(inv_by.values()), 2))
    for sup in AP_ORDER:
        y = Y[sup]
        o.check('应付 %s 本年货款' % sup, y['goods'], round(buy_by[sup], 2))
        o.check('应付 %s 本年还款' % sup, y['paid'], round(pay_by[sup], 2))
        o.check('应付 %s 已开票' % sup, y['inv'], round(inv_by[sup], 2))
        blocks_m = sum(b['total']['M'] for b in AP['suppliers'][sup]['blocks'] if b['total'])
        o.check('应付明细 %s 各月本月合计M＝明细行' % sup, round(blocks_m, 2),
                round(sum(g['amt'] for g in AP['suppliers'][sup]['goods']), 2))
        blocks_n = sum(b['total']['N'] for b in AP['suppliers'][sup]['blocks'] if b['total'])
        o.check('应付明细 %s 各月本月还款N＝付款行' % sup, round(blocks_n, 2),
                round(sum(p['amount'] for p in AP['suppliers'][sup]['pays']), 2))
        if sup in REG:
            o.check('付款登记表 %s 合计' % sup, REG[sup]['total'], round(pay_by[sup], 2))
    o.check('诗恬 买价（没有应付）', 0, round(buy_by.get('诗恬', 0), 2))
    # tracker / boss lists
    o.check('跟踪表 开票录入合计（盛裕发）', round(sum(t['amount'] for t in TR['inv']), 2), round(inv_by['盛裕发'], 2))
    o.check('跟踪表 付款录入合计（盛裕发）', round(sum(t['amount'] for t in TR['pay']), 2), round(pay_by['盛裕发'], 2))
    po_sum = defaultdict(float)
    for p in TR['po']:
        po_sum[p['supplier']] += p['amt']
    for sup, v in po_sum.items():
        o.check('跟踪表 采购订单录入 %s 货款' % sup, round(v, 2), round(buy_by[sup], 2))
    for B, tag in ((B1, '6月30日付款明细'), (B2, '7月15日付款明细')):
        o.check('%s 合计' % tag, B['total'], round(sum(x['amt'] for x in B['lines']), 2))
    # freight
    fr_rows = [c for c in res['cash'] if c['src'].startswith('柜运费明细 r') and c['category'] != '运杂费退款']
    o.check('柜运费 合计（出口清单那本 D129）', FR['total'], round(sum(c['out'] or 0 for c in fr_rows), 2))
    o.check('柜运费 柜数（J129）', FR['count_total'], sum(int(c['count'] or 0) for it in FR['items'] for c in it['containers']))
    for st in FR['subtotals']:
        m = re.match(r'=SUM\(D(\d+):D(\d+)\)', st['formula'] or '')
        a, b = int(m.group(1)), int(m.group(2))
        got = sum(c['out'] for c in fr_rows if a <= int(re.search(r'r(\d+)', c['src']).group(1)) <= b)
        o.check('柜运费 小计 r%d' % st['row'], st['value'], round(got, 2))
    refund = [c for c in res['cash'] if c['category'] == '运杂费退款']
    o.check('柜运费 茂林退回 2 笔', round(915.34 + 2113.64, 2), round(sum(c['inc'] for c in refund), 2))
    # payroll
    net_by = defaultdict(float)
    for p in res['payroll']:
        net_by[p['month'].month] += p['net'] or 0
    o.check('工资 实发合计（C12）', money(PAY['grand']), round(sum(net_by.values()), 2))
    for m, tt in PAY['totals'].items():
        o.check('工资 %d月实发合计' % m, money(tt['net']), round(net_by[m], 2))
    o.check('工资 10月工资表实发（N8）＝总工资表10月', round(sum(r['net'] for r in OCT['rows']), 2), round(net_by[10], 2))
    o.check('工资 员工人数', len(PAY['emps']), len(res['employees']))
    # rent / tax / loan
    o.check('房租明细 合计（D31）', RENT['total'], round(sum(c['out'] for c in res['cash'] if c['src'].startswith('房租明细')), 2))
    o.check('税费明细 合计（C19）', TAX['total'], round(sum(c['out'] for c in res['cash'] if c['src'].startswith('税费明细')), 2))
    lo = [c for c in res['cash'] if c['src'].startswith('法人往来明细')]
    o.check('法人往来 净额（D19）', LOAN['total'], round(sum((c['inc'] or 0) - (c['out'] or 0) for c in lo), 2))
    # advances
    rec_by = defaultdict(float)
    for c in res['cash']:
        if c['category'] == '收回代垫运费':
            rec_by[c['party']] += c['inc']
    adv_by = defaultdict(float)
    for a in res['advances']:
        adv_by[a['supplier']] += a['amount']
    summ_last = {}
    summ_f, summ_g = defaultdict(float), defaultdict(float)
    for s in ADV['summary']:
        sup = canon(s['supplier'])
        summ_f[sup] += s['freight'] or 0
        summ_g[sup] += s['received'] or 0
        summ_last[sup] = s['close']
    src_bal = 0.0
    for sup_sheet, v in ADV['suppliers'].items():
        sup = canon(sup_sheet)
        f_tot = sum(b['total']['F'] or 0 for b in v['blocks'] if b['total'])
        g_tot = sum(b['total']['G'] or 0 for b in v['blocks'] if b['total'])
        o.check('代垫运费 %s 本月运费合计（各月合计行）' % sup, round(f_tot, 2), round(adv_by[sup], 2))
        o.check('代垫运费 %s 已收款合计（各月合计行）' % sup, round(g_tot, 2), round(rec_by[sup], 2))
        last_h = [b['total']['H'] for b in v['blocks'] if b['total']][-1]
        bal = round(f_tot - g_tot, 2)
        src_bal += bal
        # the sheet's last 本月结欠 and the 汇总表 disagree for 丰足 and 辰林: check against the one that agrees with
        # the sheet's own 运费 − 已收款, the other one is written in the notes
        if same(last_h, bal):
            o.check('代垫运费 %s 期末结欠（分表最后的本月结欠）' % sup, money(last_h), round(adv_by[sup] - rec_by[sup], 2))
        else:
            o.check('代垫运费 %s 期末结欠（汇总表10月）' % sup, round(summ_last[sup], 2), round(adv_by[sup] - rec_by[sup], 2))
        if not same(last_h, adv_by[sup] - rec_by[sup]):
            o.rep('adv', '  %s 分表最后的本月结欠 %s，汇总表 %s，算出来 %s' % (sup, fmt(money(last_h)), fmt(summ_last[sup]),
                                                                fmt(round(adv_by[sup] - rec_by[sup], 2))))
            o.note('%s 代垫运费：分表最后一块的「本月结欠」写 %s，汇总表和逐笔算的都是 %s（分表把上月 −0.25 归零了），按汇总表。' % (
                sup, fmt(money(last_h)), fmt(round(adv_by[sup] - rec_by[sup], 2))))
        if not same(summ_f[sup], adv_by[sup]):
            o.rep('adv', '  %s 汇总表本月运费合计 %s，分表逐笔 %s' % (sup, fmt(round(summ_f[sup], 2)), fmt(round(adv_by[sup], 2))))
            o.note('%s 代垫运费：汇总表的本月运费合计 %s，分表逐笔合计 %s（汇总表 4 月写 9,046，分表 9,045.75），按分表，所以期末结欠是 %s'
                   '（汇总表写 %s）。' % (sup, fmt(round(summ_f[sup], 2)), fmt(round(adv_by[sup], 2)),
                                       fmt(round(adv_by[sup] - rec_by[sup], 2)), fmt(round(summ_last[sup], 2))))
    o.check('代垫运费 期末结欠合计（各分表 运费－已收款）', round(src_bal, 2), round(sum(adv_by.values()) - sum(rec_by.values()), 2))
    if not same(sum(summ_last.values()), src_bal):
        o.note('代垫运费期末结欠合计 %s（盛裕发 1,544.75、欣楷 5,089.75、丰足和辰林各 −0.25）；汇总表 10 月合计写 %s，差在丰足那 0.25。' % (
            fmt(round(src_bal, 2)), fmt(round(sum(summ_last.values()), 2))))
    # boss lists' freight deductions = advances
    for B, tag in ((B1, '6月30日付款明细'), (B2, '7月15日付款明细')):
        fr_items = [x for x in B['deductions'] if '柜运费' in x['item']]
        hits = 0
        for x in fr_items:
            sup = canon(x['sheet'])
            a = next((a for a in res['advances'] if a['supplier'] == sup and same(a['cbm'], x['cbm'])), None)
            if a is not None:
                hits += 1
                if not same(a['amount'], x['amount']):
                    o.rep('adv', '  %s %s %s %s方：对账单 %s，代垫运费明细 %s' % (tag, sup, x['item'], fmt(x['cbm']), fmt(x['amount']),
                                                                     fmt(a['amount'])))
            else:
                o.rep('adv', '  %s %s %s %s 在代垫运费明细里找不到' % (tag, sup, x['item'], fmt(x['amount'])))
        o.check('%s 应扣柜运费都在代垫运费里' % tag, len(fr_items), hits)


def batch_recon(res, AP, o):
    """Per supplier × batch (装柜 1–15 = 上, 16–月底 = 下): 应付 (应付明细 M by its 装柜日期), paid (付款登记表 by its 出货日期),
    invoiced (R). Printed in the report; the odd ones go to notes/questions."""
    due, paid, inv, rows = defaultdict(float), defaultdict(float), defaultdict(float), defaultdict(list)
    for sup in AP_ORDER:
        for g in AP['suppliers'][sup]['goods']:
            k = (sup, batch_of(g['load_date']))
            due[k] += g['amt']
            inv[k] += g['inv']
            rows[k].append(g)
    for c in res['cash']:
        if c['category'] == '付供应商货款':
            paid[(c['party'], c['batch'])] += c['out']
    keys = sorted(set(due) | set(paid), key=lambda k: (AP_ORDER.index(k[0]), k[1]))
    o.rep('batch', '  %-6s %-9s %14s %14s %14s %14s' % ('工厂', '批次', '应付货款', '已付', '未付', '已开票'))
    odd = []
    for k in keys:
        d, p_, i = round(due[k], 2), round(paid[k], 2), round(inv[k], 2)
        o.rep('batch', '  %-6s %-9s %14s %14s %14s %14s%s' % (k[0], k[1], '{:,.2f}'.format(d), '{:,.2f}'.format(p_),
                                                         '{:,.2f}'.format(d - p_), '{:,.2f}'.format(i),
                                                         '  ←付款多于货款' if p_ - d > 0.5 else ('  ←已付没开票' if p_ - i > 0.5 else '')))
        if p_ - d > 0.5:
            odd.append(k)
    # 丰足 paid 7/31 (HY2658) with '2026年7月31日至8月15日'
    for k in odd:
        prev = [kk for kk in keys if kk[0] == k[0] and kk[1] < k[1] and due[kk] - paid[kk] > 0.5]
        if k[0] == '丰足' and prev:
            gap = round(paid[k] - due[k], 2)
            moved = [g for kk in prev for g in rows[kk] if same(g['amt'], gap) or True]
            o.note('丰足「2026年7月31日至8月15日」那笔 117,374.40 包括 7/31 装柜的 HY2658（50,544，按规则算 7 月下半月）：'
                   '付款批次照原表写 2026-08上，所以 2026-07下 显示没付、2026-08上 多付 %s，两批加起来是平的。' % '{:,.2f}'.format(gap))
    k = ('鑫步达', '2026-06上')
    if due[k] - paid[k] > 0.5:
        o.note('鑫步达 HY2631 SP-WIN23-26-48-10043767 NILE 38 2,604 双 93,639.84 元：应付明细写「未对账、转给盛程」，没开票，'
               '8/3 付 6 月上半月货款时没付（付款登记表「6月5月2604对未对账未付款」），还在鑫步达的应付里。')
        o.ask('鑫步达 HY2631 NILE 38 2,604 双（93,639.84 元）「未对账、转给盛程」是什么意思？要从鑫步达的应付转到盛程吗？')
    paid_noinv = [k for k in keys if paid[k] - inv[k] > 0.5]
    if paid_noinv:
        o.ask('这些批次已经付款，但应付明细 R 列（已开票）比付款少，是还没开票还是 R 列没填：%s。' % '、'.join(
            '%s %s（付 %s，开票 %s）' % (k[0], k[1], '{:,.2f}'.format(paid[k]), '{:,.2f}'.format(inv[k])) for k in paid_noinv))


def skipped_static(X, AP, o):
    o.skip('出口清单 第%d～%d行' % (X['blank_rows'][0], X['blank_rows'][-1]), '只有金额公式（=K*L，结果 0）的空行', '没有数据')
    o.skip('出口清单 第344～353行', '10月16日柜报关情况／实际情况', '用来做 HY2684 的实际出货，不另外搬')
    o.skip('出口清单那本「工资表」', '10 月工资表', '跟总工资表 10 月一样（核对过），只用来取李玉妹的身份证和电话')
    o.skip('出口清单那本「需求内容」、需求说明那本', '需求文字和付款规则截图', '不是数据')
    o.skip('各项费用明细「26运费明细」', '柜运费明细的另一份', '用出口清单那本的（只有鑫辉翔差 250，见问题）')
    o.skip('应付账款明细 各工厂表的付款行（「公账-8159支付…」）', '付款', '付款按供应商付款登记表搬，这些只用来核对')
    o.skip('应付账款明细「应付账款汇总表」「柜运费扣减情况」「模板」', '汇总和说明', '用来核对和填工厂的运费方式')
    o.skip('应付账款明细 丰足 第196～200行', '丰足 8～10 月货款小表', '是汇总，不是明细')
    o.skip('应付账款汇总表 K7:P8', '欣楷楷 已开票 1,866,309.60、未开票 281,432（=50232+75600+155600）', '跟 R 列（1,542,909.60）不一样，按 R 列，见问题')
    o.ask('欣楷楷已开票：汇总表旁边写已开票 1,866,309.60、未开票 281,432（HY2661 50,232、HY2670 75,600、HY2658 155,600），'
          '应付明细 R 列只有 1,542,909.60；HY2655 323,400 是不是已经开票了？现在按 R 列。')
    o.skip('应付账款跟踪表（豆包做的）', '采购订单录入（盛裕发、鑫步达）、付款录入、开票录入（只有盛裕发）', '只拿开票录入的发票日期，其他用来核对')
    o.skip('两份付款明细（6月30日、7月15日）', '5 月上、下半月的应付明细和对账单', '跟应付明细一样，只拿发票日期和丰足补柜费用 400')
    o.skip('应收供应商运费明细「应收运费汇总表」', '每月汇总', '用来核对')
    o.skip('应付账款明细 欣楷楷 AH77、展辉 U62～U64', '旁边算的数（125,832、360,220.80 等）', '不是数据')


# =============================================================== report / CLI
def extract(folder):
    return build(folder)[0]


def print_report(res, o):
    p = print
    p('=' * 100)
    p('泓溢鞋业 搬资料（extracthy.py）')
    p(o.report['files'][0])
    p('-' * 100)
    p('核对（原表 / 搬出来）')
    bad = 0
    for name, (a, b) in o.checks.items():
        ok = (same(a, b) if isinstance(a, (int, float)) and isinstance(b, (int, float)) else a == b)
        bad += not ok
        p('  %-4s %-46s %18s %18s' % ('ok' if ok else 'FAIL', name, fmt(a), fmt(b)))
    p('  共 %d 项，%d 项不对' % (len(o.checks), bad))
    p('-' * 100)
    p('出口清单 ↔ 应付明细 配对')
    for s in o.report['match']:
        p('  ' + s)
    for s in o.report['diff']:
        p('  ' + s)
    p('-' * 100)
    p('付款：付款登记表 vs 应付明细 / 跟踪表（不一样的）')
    for s in o.report['pay'] or ['  （全部一样）']:
        p(s)
    p('-' * 100)
    p('收汇')
    for r in res['receipts']:
        p('  %s %s 净%s 手续费%s 核销%s %s' % (r['ref'], dstr(r['date']), fmt(r['net_usd']), fmt(r['fee_usd']),
                                        r['alloc'] or '（按先后）', r['note'] or ''))
    for s in o.report['receipts']:
        p('  ' + s)
    p('-' * 100)
    p('扣款')
    for d in res['deductions']:
        p('  %s %s %s %s USD%s CNY%s %s | %s' % (dstr(d['date']), d['kind'], d['contract_no'], d['supplier'], fmt(d['customer_usd']),
                                              fmt(d['supplier_cny']), d['mode'], d['note']))
    p('-' * 100)
    p('代垫运费 → 报关单')
    for s in o.report['adv']:
        p(s)
    p('-' * 100)
    p('柜运费：柜号和报关单（按装柜日期）')
    for s_ in o.report['freight']:
        p(s_)
    p('-' * 100)
    p('资金台账（按类别）')
    cat = defaultdict(lambda: [0, 0.0, 0.0])
    for c in res['cash']:
        x = cat[(c['account'], c['category'])]
        x[0] += 1
        x[1] += c['inc'] or 0
        x[2] += c['out'] or 0
    for (acc, k), (n, i, ou) in sorted(cat.items()):
        p('  %-8s %-8s %4d 笔  收 %14s  付 %14s' % (acc, k, n, '{:,.2f}'.format(i), '{:,.2f}'.format(ou)))
    p('  柜运费单柜付款对报关单：%d 笔填了报关单号，%d 笔同一天有几张报关单（备注列出）' % (
        sum(1 for c in res['cash'] if c['src'].startswith('柜运费') and c['contract_no']),
        sum(1 for c in res['cash'] if c['src'].startswith('柜运费') and c['load_date'] and not c['contract_no'])))
    p('-' * 100)
    p('应付按批次（应付明细装柜日期 / 付款登记表出货日期）')
    for s_ in o.report['batch']:
        p(s_)
    p('-' * 100)
    p('发票（工厂×批次×发票日期）%d 行，有日期 %d 行' % (len(res['invoices']), sum(1 for x in res['invoices'] if x['date'])))
    p('-' * 100)
    p('数量：accounts %d, parties %d, lines %d, receipts %d, deductions %d, cash %d, invoices %d, advances %d, employees %d, payroll %d' % (
        len(res['accounts']), len(res['parties']), len(res['lines']), len(res['receipts']), len(res['deductions']), len(res['cash']),
        len(res['invoices']), len(res['advances']), len(res['employees']), len(res['payroll'])))
    p('-' * 100)
    p('notes（%d）' % len(res['notes']))
    for i, s in enumerate(res['notes'], 1):
        p('  %d. %s' % (i, s))
    p('questions（%d）' % len(res['questions']))
    for i, s in enumerate(res['questions'], 1):
        p('  %d. %s' % (i, s))
    p('skipped（%d）' % len(res['skipped']))
    for s in res['skipped']:
        p('  - %s：%s —— %s' % (s['src'], s['what'], s['why']))
    p('=' * 100)
    p('核对 %d 项，%s' % (len(o.checks), '全部 ok' if not bad else '%d 项 FAIL' % bad))
    return bad


def main(argv):
    if len(argv) < 2:
        print(__doc__.split('\n\n')[1])
        return 2
    folder = argv[1]
    out_json = None
    if '--json' in argv:
        out_json = argv[argv.index('--json') + 1]
    res, o = build(folder)
    bad = print_report(res, o)
    if out_json:
        with open(out_json, 'w', encoding='utf-8') as f:
            json.dump(res, f, ensure_ascii=False, indent=1, default=lambda v: v.isoformat() if hasattr(v, 'isoformat') else str(v))
        print('json →', out_json)
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main(sys.argv))
