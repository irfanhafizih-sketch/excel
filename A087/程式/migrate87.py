"""A087: move the 2026 data of her 2026-10-30 upload (A087/原版/) into the entry book.
- 订单明细 ← 4个板块台账登记表 (窗帘台账, 家纺台帐, 非主营台帐, 家具台帐): every 2026 line;
- 资金流水 ← 收入登记、支出登记、内部转账 of the four cash books (家纺非主营, 家具, 窗帘, 运营公司), 2026;
- 资金分配 ← receipts that list several 2026 orders (split by what each order should pay);
- 费用登记 ← 报销明细 of the four books (2026 claims, owed to the staff member until 付报销款) and the 运营公司 costs no account
  paid (the other books paid them);
- 基础资料 ← 开账 2026-01-01, account balances on that day (期初金额 + what the book recorded before 2026), shops she uses
  that the template did not have; 往来单位 ← parties the rows need; 期初余额 ← what the 2026 rows show was owed on 2026-01-01.
Money one book records for another book is booked once (see CROSS in the checks / 搬资料说明).
Only for that upload: sheet names, headers and the cross-book pairs are asserted.
usage: python3 -I migrate87.py <原版资料夹>      (reads, prints the summary and the checks; writes nothing)
       build87.py <out> <recalc.py> <原版资料夹>  (fills the entry book with it)"""
import datetime as dt
import os
import re
import sys
import unicodedata
from collections import defaultdict, Counter

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.comments import Comment
from layout87 import *
import presets87 as P

D = dt.date
OPEN = D(2026, 1, 1)
NOTE = '搬资料说明'
FILES = dict(tz='4个板块台账登记表.xlsx', fz='家纺非主营流水账_2601011.xlsx', jj='家具流水账_2601012.xlsx',
             cl='窗帘流水账_2403222.xlsx', yy='运营公司财务管理系统260120-260420(2).xlsx', tj='2026订单统计（陪标、过单）_3.xlsx')
ALIAS_SHEETS = ['山业齐心', '怡亚通', '阳采', '得力', '山业京东', '爱的港湾京东', '齐心借码业务', '怡亚通供应商']
BOOK = dict(fz='家纺非主营流水账', jj='家具流水账', cl='窗帘流水账', yy='运营公司')
SHORT = dict(fz='家纺账', jj='家具账', cl='窗帘账', yy='运营账')


RADICAL = {'⻝': '食', '⼴': '广', '⼜': '又'}


def nz(s):
    """text cleaned: Kangxi-radical look-alikes → the normal characters (⼴西好⼜鲜⻝品 → 广西好又鲜食品), line breaks and runs of
    spaces → one space, trimmed"""
    if s is None:
        return ''
    s = ''.join(RADICAL.get(ch) or (unicodedata.normalize('NFKC', ch) if 0x2E80 <= ord(ch) <= 0x2FDF else ch) for ch in str(s))
    return re.sub(r'\s+', ' ', s).strip()


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def day(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, D):
        return v
    return None


def r2(x):
    return round(x + 0.0, 2)


# ============================================================================================ 订单（4个板块台账登记表）
TZ = [  # sheet, 业务线, header row, {key: (column, header)}
    ('窗帘台账', '窗帘', 3, dict(date=('A', '下单日期'), cus=('B', '采购单位'), shop=('C', '下单店铺'), no=('D', '订单号'), item=('E', '商品名称'),
                                qty=('F', '数量'), price=('G', '单价'), amt=('H', '金额'), btype=('J', '业务类型'), c1=('K', '布款'),
                                c2=('L', '加工费'), c3=('M', '人工费'), c4=('N', '物流费'), c5=('O', '轨道'), c6=('P', '其他费用'),
                                fee10=('Q', '平台费10%'), fee=('R', '过单费'), tax=('S', '税费*85%*11%'), paid=('U', '回款状态'),
                                note=('Y', '备注'))),
    ('家纺台帐', '家纺', 2, dict(date=('A', '下单日期'), cus=('B', '采购单位'), shop=('C', '下单店铺'), no=('D', '订单号'), item=('E', '商品名称'),
                                qty=('F', '数量'), price=('G', '单价'), amt=('H', '金额'), btype=('J', '业务类型'), c1=('K', '货物成本'),
                                c3=('L', '人工费'), c4=('M', '物流费'), c6=('N', '其他费用'), fee10=('O', '平台费10%'), fee=('P', '过单费'),
                                tax=('Q', '税费*96%*10%'), paid=('S', '回款状态'), note=('U', '备注'))),
    ('非主营台帐', '非主营', 3, dict(date=('A', '下单日期'), cus=('B', '采购单位'), shop=('C', '下单店铺'), no=('D', '订单号'), item=('E', '商品名称'),
                                  qty=('F', '数量'), price=('G', '单价'), amt=('H', '金额'), btype=('J', '业务类型'), sup=('K', '供应商'),
                                  c1=('L', '货物成本'), c3=('M', '人工费'), c4=('N', '物流费'), c6=('O', '其他费用'), fee10=('P', '平台费'),
                                  fee=('Q', '过单费'), tax=('R', '进项税费'), paid=('U', '回款状态'))),
    ('家具台帐', '家具', 3, dict(date=('A', '下单日期'), cus=('B', '采购单位'), shop=('C', '下单店铺'), no=('D', '订单号'), item=('E', '商品名称'),
                                qty=('F', '数量'), price=('G', '单价'), amt=('H', '金额'), btype=('J', '业务类型'), sup=('K', '供应商'),
                                c1=('L', '货物成本'), c3=('M', '人工费'), c4=('N', '物流费'), c6=('O', '其他费用'), fee10=('P', '平台费10%'),
                                fee=('Q', '过单费'), tax=('R', '税费金额*93%*10%'), paid=('V', '回款状态'), note=('AA', '备注'))),
]
SHOP_FIX = {'南昌市红谷滩区捷诚家居用品馆(个体工商户)': '捷诚家居', '南昌市红谷滩区捷诚家居用品馆（个体工商户）': '捷诚家居'}
BTYPE_FIX = {'自有业务': '自有', '自有订单': '自有', '过单业务': '他方过单'}
SUP_FIX = {'邯鬲郸市聪安金属制品有限公司': '邯郸市聪安金属制品有限公司', '成都彩虹集团股份有限公司': '成都彩虹集团股份有限公司'}


def col_i(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_orders(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    out = []
    for sheet, line, hr, cmap in TZ:
        ws = wb[sheet]
        rows = ws.iter_rows(min_row=hr, max_col=27, values_only=True)
        hdr = next(rows)
        for k, (c, h) in cmap.items():
            got = re.sub(r'\s', '', str(hdr[col_i(c)] or ''))
            assert got == re.sub(r'\s', '', h), (sheet, c, got, h)
        for r, row in enumerate(rows, hr + 1):
            v = {k: row[col_i(c)] for k, (c, h) in cmap.items()}
            if day(v['date']) is None:
                assert not nz(v['no']) or nz(v['no']) in ('',), (sheet, r, v['no'])
                continue
            v['sheet'], v['row'], v['line'] = sheet, r, line
            out.append(v)
    return out


# ============================================================================================ 流水账
def register(ws):
    """[(row, {header: value})] of a register sheet (header = the first of rows 1..8 that has 日期)"""
    out, hdr = [], None
    for r, row in enumerate(ws.iter_rows(max_col=25, values_only=True), 1):
        cells = [nz(v) for v in row]
        if hdr is None:
            if r <= 8 and '日期' in cells:
                hdr = cells
            continue
        d = {h: row[i] for i, h in enumerate(hdr) if h and i < len(row) and row[i] not in (None, '')}
        if d:
            out.append((r, d))
    return out


UPLOADED = D(2026, 10, 30)
FUTURE = []                      # dates after the upload: typed with the wrong year (窗帘账 2026-12-30/31 among the 2025 rows)


def fix_day(v, src):
    d = day(v)
    if d and d > UPLOADED:
        FUTURE.append((src, d))
        return d.replace(year=d.year - 1)
    return d


def read_book(tag, path):
    wb = load_workbook(path, read_only=True, data_only=True)
    B = dict(tag=tag, flows=[], xfers=[], claims=[], open={}, stat={})
    # 设置表: 账户 / 期初金额 from row 4 down (A, B)
    st = wb['设置表']
    assert nz(st['A3'].value) == '账户' and nz(st['B3'].value) == '期初金额', tag
    for r in range(4, 60):
        a = nz(st.cell(r, 1).value)
        if a:
            B['open'][a] = num(st.cell(r, 2).value) or 0
    # 账户统计 (C account, D 期初, E 收入, F 内部转入, G 支出, H 内部转出, I 结余), for the checks
    ws = wb['账户统计']
    for row in ws.iter_rows(min_row=7, max_row=100, min_col=3, max_col=9, values_only=True):
        if nz(row[0]):
            B['stat'][nz(row[0])] = tuple(num(x) or 0 for x in row[1:])
    for sheet, sign in (('收入登记', 1), ('支出登记', -1)):
        for r, d in register(wb[sheet]):
            amt = next((num(d[k]) for k in ('收入金额', '支出金额', '金额') if k in d), None)
            if amt is None and day(d.get('日期')) is None:
                continue
            if tag == 'fz':
                k1, k2 = nz(d.get('一级科目')), nz(d.get('科目明细'))
            else:
                k1, k2 = '', nz(d.get('收入科目') or d.get('支出科目') or d.get('科目明细'))
            f = dict(src=(tag, sheet, r), date=fix_day(d.get('日期'), (tag, sheet, r)), month=fix_day(d.get('费用归属期'), None), no=nz(d.get('订单号')),
                     buyer=nz(d.get('采购单位')), memo=nz(d.get('业务摘要')), dept=nz(d.get('部门') or d.get('归属科目')),
                     acct=nz(d.get('账户')), k1=k1, k2=k2, amt=amt or 0, sign=sign,
                     cp=nz(d.get('付款单位') or d.get('收款单位') or d.get('客户')), person=nz(d.get('经手人') or d.get('实付人') or d.get('实收人')),
                     note=nz(' '.join(nz(d.get(k)) for k in ('备注', '备注22', '备注23', '备注2') if nz(d.get(k)))))
            B['flows'].append(f)
    for r, d in register(wb['内部转账']):
        if num(d.get('金额')) is None:
            continue
        B['xfers'].append(dict(src=(tag, '内部转账', r), date=fix_day(d.get('日期'), (tag, '内部转账', r)), memo=nz(d.get('业务描述')), to=nz(d.get('转入账户')),
                               frm=nz(d.get('转出账户')), amt=num(d['金额'])))
    for r, d in register(wb['报销明细']):
        amt = num(d.get('支出金额'))
        if amt is None:
            continue
        B['claims'].append(dict(src=(tag, '报销明细', r), date=fix_day(d.get('日期'), (tag, '报销明细', r)), month=fix_day(d.get('费用归属期'), None), no=nz(d.get('订单号')),
                                buyer=nz(d.get('采购单位')), memo=nz(d.get('业务摘要')), dept=nz(d.get('归属科目') or d.get('部门')),
                                k1=nz(d.get('一级科目')), k2=nz(d.get('科目明细') or d.get('支出科目')), amt=amt,
                                person=nz(d.get('经手人')), note=nz(' '.join(nz(d.get(k)) for k in ('备注', '备注2', '备注223') if nz(d.get(k))))))
    return B


def read_aliases(path):
    """订单统计: the platform's number (齐心 LINK…, 怡亚通 600…, 阳采 RO…, 京东) and the 国铁 number of the same order, in one row
    → groups of numbers that are the same order"""
    wb = load_workbook(path, read_only=True, data_only=True)
    parent = {}

    def find(x):
        while parent.setdefault(x, x) != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x
    for sh in ALIAS_SHEETS:
        rows = wb[sh].iter_rows(min_row=2, max_col=30, values_only=True)
        hdr = [nz(v) for v in next(rows)]
        cols = [i for i, h in enumerate(hdr) if ('编号' in h or '单号' in h) and '序号' not in h]
        assert len(cols) >= 2, sh
        for row in rows:
            ids = [re.sub(r'\s', '', nz(row[i])) for i in cols if i < len(row)]
            ids = [re.sub(r'^LLINK', 'LINK', x) for x in ids if x and x != 'None' and len(x) >= 8]
            for a in ids[1:]:
                parent[find(a)] = find(ids[0])
    groups = defaultdict(set)
    for x in list(parent):
        groups[find(x)].add(x)
    return {x: g for g in groups.values() if len(g) > 1 for x in g}


def read(folder):
    FUTURE.clear()
    data = dict(orders=read_orders(os.path.join(folder, FILES['tz'])), alias=read_aliases(os.path.join(folder, FILES['tj'])))
    YYT_2026[0] = min(int(x) for x in data['alias'] if re.match(r'^600\d{8}$', x))
    for tag in ('fz', 'jj', 'cl', 'yy'):
        data[tag] = read_book(tag, os.path.join(folder, FILES[tag]))
    return build(data)


# ============================================================================================ build: her rows → template rows
ACC_NAMES = [a[0] for a in P.ACCOUNTS]
ACCT_FIX = {('fz', '现金'): '现金（家纺）', ('jj', '现金'): '现金（家具）', ('cl', '现金'): '现金（窗帘）', ('cl', '微信'): '微信（窗帘）',
            ('yy', '建行'): '建行（办公室）', ('yy', '现金'): '现金（办公室）'}
VIRTUAL = ('山业0946', '爱的港湾0036')        # 家具账 used these for money paid out of 山业／爱的港湾 accounts (家纺账 has the real rows)
PLAT_RATE = {p[0]: p[1] for p in P.PLATFORMS}
STAFF = list(P.STAFF) + ['雷利芳', '陈裕发', '龚琴', '黄银秀', '李春华', '王星', '曾爱琴', '邓澄才', '熊燕', '张慧超', '鲍雅兰', '程志学']
DUAI = '家纺（代付）'                       # 家纺 paid the office's things; the office paid 家纺 back (运营账「付家纺…报销」)


def acct_of(tag, a):
    if not a:
        return None
    a2 = ACCT_FIX.get((tag, a), a)
    assert a2 in ACC_NAMES or a2 in VIRTUAL, (tag, a)
    return a2


def line_of(tag, dept):
    if tag == 'jj':
        return '家具'
    if tag == 'cl':
        return '窗帘'
    if tag == 'yy':
        return '共同'
    return {'家纺': '家纺', '非主营': '非主营', '家具': '家具', '窗帘': '窗帘', '运营': '共同', '办公室': '共同', '业务': '家纺'}.get(dept, '家纺')


def staff_in(*texts):
    for t in texts:
        for n in STAFF:
            if n and n in (t or ''):
                return n
    return None


def person_of(cp):
    """陈正5646 / 李叶微信 / 吴友根支付宝 → the name"""
    s = re.sub(r'(微信|支付宝)', '', cp or '')
    return re.sub(r'[0-9]+$', '', s).strip()


class Reg:
    """shops and 往来单位 the rows use (template presets + the ones her books add)"""
    def __init__(self):
        self.shops = {s[0]: dict(name=s[0], plat=s[1], comp=s[2], line=s[3], rate=s[4], ic=s[5] or 0) for s in P.SHOPS}
        self.extra_shops = []
        self.parties = {p[0]: p for p in P.PARTIES}
        self.extra_parties = []

    def shop(self, name):
        if not name:
            return None
        name = SHOP_FIX.get(name, name)
        if name not in self.shops:
            s = dict(name=name, plat='他方店铺', comp=None, line=None, rate=None, ic=0)
            self.shops[name] = s
            self.extra_shops.append(s)
        return name

    def party(self, name, typ='其他', line=None):
        if not name:
            return None
        if typ == '员工' and name not in STAFF:
            typ = '其他'
        if name not in self.parties:
            p = (name, typ, line)
            self.parties[name] = p
            self.extra_parties.append(p)
        return name

    def supplier(self, cp, line=None):
        """a payee written as a company / person name → the 往来单位 it is (屿木 for 江西屿木家具有限公司), None when not one of hers"""
        cp = nz(cp)
        if not cp:
            return None
        if cp in self.parties:
            return cp
        best = None
        for n, p in self.parties.items():
            if p[1] in ('供应商', '合作方') and len(n) >= 2 and n in cp and (best is None or len(n) > len(best)):
                best = n
        return best

    def rate_u(self, shop):
        s = self.shops.get(shop)
        if not s:
            return 0
        return s['rate'] if num(s['rate']) is not None else PLAT_RATE.get(s['plat'], 0)

    def ic_default(self, shop, line, amt):
        s = self.shops.get(shop)
        if not s or s['line'] in (None, line):
            return 0
        return r2(amt * (s['ic'] or 0))


def build(data):
    reg = Reg()
    log = defaultdict(list)          # topic -> lines for the 搬资料说明 / checks
    M = dict(data=data, reg=reg, log=log)
    build_orders(M)
    build_cash(M)
    build_claims(M)
    build_opening(M)
    return M


# -------------------------------------------------------------------------------------------- 订单明细
def build_orders(M):
    reg, log = M['reg'], M['log']
    rows, line_of_no, rename = [], {}, {}
    bt_names = [b[0] for b in P.BTYPES]
    for v in M['data']['orders']:
        line = v['line']
        no0 = re.sub(r'\s', '', nz(v['no']))
        no = no0
        if no in line_of_no and line_of_no[no] != line:
            no = f'{no0}-{line}'
            log['订单号改名'].append(f'{v["sheet"]}第{v["row"]}行 {no0} 在{line_of_no[no0]}台账也有，这里改成 {no}')
            rename[(v['sheet'], no0)] = no
        line_of_no.setdefault(no, line)
        shop = reg.shop(nz(v['shop']))
        bt = nz(v['btype'])
        bt = BTYPE_FIX.get(bt, bt) or None
        if bt and bt not in bt_names:
            log['业务类型不在'].append(f'{v["sheet"]}第{v["row"]}行 {bt}')
        sup = nz(v.get('sup'))
        sup = SUP_FIX.get(sup, sup)
        if sup:
            sup = reg.supplier(sup) or reg.party(sup, '供应商', line)
        qty, price, amt = num(v['qty']), num(v['price']), num(v['amt'])
        amt_text = None
        if amt is None:
            amt_text = nz(v['amt'])
            assert amt_text == '退货', (v['sheet'], v['row'], v['amt'])
            amt = 0
        c7d = r2(amt * reg.rate_u(shop)) if shop else 0
        icd = reg.ic_default(shop, line, amt) if shop else 0
        fees = (num(v.get('fee10')) or 0) + (num(v.get('fee')) or 0)
        c8 = r2(fees - c7d - icd)
        ic = None
        if c8 < -0.005 and icd:                 # her 扣点 is smaller than the shop's rate: keep hers
            ic = r2(max(0, fees - c7d))
            c8 = r2(fees - c7d - ic)
            icd = ic
        if c8 < -0.005:
            log['平台扣的比台账的平台费、过单费多'].append((v['sheet'], v['row'], -c8))
        tax = num(v.get('tax'))
        costs = {k: num(v.get(k)) for k in ('c1', 'c2', 'c3', 'c4', 'c5', 'c6')}
        note = f'原{v["sheet"]}第{v["row"]}行'
        if nz(v.get('note')):
            note += '；' + nz(v.get('note'))
        if not qty or price is None:
            note += f'；原数量{nz(v["qty"])}、单价{nz(v["price"])}'
        if amt_text:
            note += f'；原金额写「{amt_text}」（金额记 0，成本照原表）'
            log['金额写退货'].append((v['sheet'], v['row']))
        row = dict(line=line, date=day(v['date']), cus=nz(v['cus']) or None, shop=shop, no=no, item=nz(v['item']) or None,
                   qty=qty, price=price, btype=bt, sup=sup, **costs,
                   c8=c8 if c8 > 0.005 else None, ic=ic, tax=r2(tax) if tax is not None else 0,
                   done='是' if any((x or 0) > 0 for x in costs.values()) else None, note=note,
                   _amt=amt, _c7=c7d, _ic=icd, _paid=nz(v.get('paid')), _src=(v['sheet'], v['row']), _fees=fees)
        if qty is None or price is None or abs(r2(qty * price) - amt) > 0.005:
            row['amt'] = amt
        rows.append(row)
    M['orders'], M['rename'] = rows, rename
    arx = defaultdict(float)
    oline = {}
    for o in rows:
        arx[o['no']] += o['_amt'] - o['_c7']
        oline.setdefault(o['no'], o['line'])
    M['arx'], M['oline'] = arx, oline


# -------------------------------------------------------------------------------------------- 资金流水
def Z(M, f, **k):
    """one 资金流水 row from her row f (k overrides)"""
    tag, sheet, r = f['src']
    row = dict(date=f['date'], acct=acct_of(tag, f['acct']), inc=None, out=None, cat=None, line=None, no=None, party=None, peer=None,
               month=f.get('month'), memo=f.get('memo') or None, person=f.get('person') or None, voucher=None,
               note=f'{SHORT[tag]}{sheet}第{r}行' + (f'；{f["note"]}' if f.get('note') else ''), _src=f['src'], _alloc=[],
               _m0=f.get('month'))
    amt = k.pop('amt', f['amt'])
    if f['sign'] > 0:
        row['inc'] = r2(amt)
    else:
        row['out'] = r2(amt)
    row.update(k)
    if row['month'] is not None and row['month'] >= OPEN and row['date'] and (row['month'].year, row['month'].month) == (row['date'].year, row['date'].month):
        row['month'] = None                        # 归属月份 = 日期那个月: leave it blank
    if row['month'] is not None and row['month'] < OPEN:
        row['note'] += f'；原费用归属期 {row["month"]:%Y-%m}'
        row['month'] = None
    return row


def orders_in(text):
    return [re.sub(r'\s', '', t) for t in re.split(r'[\s,，、;；/]+', nz(text)) if re.sub(r'\s', '', t)]


def build_cash(M):
    D_ = M['data']
    reg, log = M['reg'], M['log']
    cash, skip = [], []
    M['cash'], M['skip'] = cash, skip
    M['open_ar'] = defaultdict(float)             # line -> 开账时应收（推算）
    M['open_ap'] = defaultdict(float)             # (line, party) -> 开账时应付（推算）
    M['open_dep'] = defaultdict(float)            # (line, party) -> 开账时押金（推算）
    flows = {t: [f for f in D_[t]['flows'] if f['date'] and f['date'] >= OPEN] for t in ('fz', 'jj', 'cl', 'yy')}
    used = set()

    def drop(f, why):
        skip.append((f, why))
        used.add(f['src'])

    # ---- 1. 家纺账「内部往来-家具款」= 家具账里记在山业0946、爱的港湾0036 的钱：用家纺的账户、日期，家具账的用途
    jj_in = [f for f in flows['jj'] if f['acct'] in VIRTUAL and f['sign'] > 0]
    jj_out = [f for f in flows['jj'] if f['acct'] in VIRTUAL and f['sign'] < 0]
    for f in jj_in:
        drop(f, '家具账记在山业0946／爱的港湾0036 的收入＝家纺账「内部往来-家具款」那笔（用家纺账那一行）')
    fz_jk = [f for f in flows['fz'] if f['k1'] == '内部往来' and f['k2'] == '家具款']
    left = list(jj_out)
    for f in sorted(fz_jk, key=lambda x: x['date']):
        virt = '爱的港湾0036' if f['acct'].startswith('爱的港湾') else '山业0946'
        cand = [g for g in left if g['acct'] == virt]
        same = [g for g in cand if abs(g['amt'] - f['amt']) < 0.005]
        if same:
            pick = [min(same, key=lambda g: abs((g['date'] - f['date']).days))]
        else:
            pick = None
            for i, a in enumerate(cand):
                for b in cand[i + 1:]:
                    if abs(a['amt'] + b['amt'] - f['amt']) < 0.005 and abs((a['date'] - f['date']).days) <= 10:
                        pick = [a, b]
                        break
                if pick:
                    break
        assert pick, ('家具款 not matched', f['src'], f['amt'])
        for g in pick:
            left.remove(g)
            drop(g, '家具账记在山业0946／爱的港湾0036 的付款：用家纺账「内部往来-家具款」那一行的账户、日期记')
            if g['k2'] == '过账':
                cat, party = '过账', reg.party('开票过账')
            else:
                cat, party = '付货款', reg.supplier(g['cp'])
            row = Z(M, f, amt=g['amt'], cat=cat, line='家具', party=party, month=g['month'],
                    memo=(g['memo'] or f['memo']), note=f'{SHORT["fz"]}支出登记第{f["src"][2]}行（内部往来-家具款）＝{SHORT["jj"]}支出登记第{g["src"][2]}行（{g["acct"]}，{g["k2"]}）')
            if g['no']:
                row['note'] += f'；订单 {g["no"][:60]}'
            cash.append(row)
        used.add(f['src'])
    assert not left, [g['src'] for g in left]
    # ---- 2. 家纺账「内部往来-窗帘款」＝窗帘账 2026-01-10 那 12 笔收入：内部转账
    cl_in = [f for f in flows['cl'] if f['sign'] > 0 and f['k2'] == '销售收入' and f['date'] == D(2026, 1, 10)]
    for f in sorted([f for f in flows['fz'] if f['k1'] == '内部往来' and f['k2'] == '窗帘款'], key=lambda x: x['src']):
        g = next((g for g in cl_in if abs(g['amt'] - f['amt']) < 0.005 and g['src'] not in used), None)
        assert g, ('窗帘款 not matched', f['src'])
        drop(g, '窗帘账收到家纺转来的窗帘款＝家纺账「内部往来-窗帘款」（记成内部转账）')
        cash.append(Z(M, f, cat='内部转账', peer=acct_of('cl', g['acct']), line=None,
                      note=f'{SHORT["fz"]}支出登记第{f["src"][2]}行（内部往来-窗帘款，2025 年的窗帘订单）＝{SHORT["cl"]}收入登记第{g["src"][2]}行'))
        used.add(f['src'])
    # ---- 3. 运营费：家纺、家具付给运营公司现金＝运营账「运营费」收入：内部转账
    yy_in = [f for f in flows['yy'] if f['sign'] > 0 and f['k2'] == '运营费']
    for tag, cond in (('fz', lambda f: f['k2'] == '运营费'), ('jj', lambda f: f['k2'] == '运营费')):
        for f in [f for f in flows[tag] if f['sign'] < 0 and cond(f)]:
            g = next((g for g in yy_in if abs(g['amt'] - f['amt']) < 0.005 and g['date'] == f['date'] and g['src'] not in used), None)
            assert g, ('运营费 not matched', f['src'])
            drop(g, f'运营账收到的运营费＝{SHORT[tag]}「运营费」那笔（记成内部转账）')
            cash.append(Z(M, f, cat='内部转账', peer='现金（办公室）', line=None,
                          note=f'{SHORT[tag]}支出登记第{f["src"][2]}行（运营费）＝{SHORT["yy"]}收入登记第{g["src"][2]}行'))
            used.add(f['src'])
    # ---- 4. 2025 年业务费：家具付 431,800 现金（家纺账没写账户）＋10.18
    for f in flows['jj']:
        if f['k2'] == '业务费' and f['month'] and f['month'] < OPEN:
            if f['acct'] == '现金':
                cash.append(Z(M, f, cat='其他往来', line='家纺', party=reg.party('业务费现金（账外）'),
                              note=f'{SHORT["jj"]}支出登记第{f["src"][2]}行：付家纺 2025 年业务费（家纺账记了收入、没写哪个账户：这笔现金不在任何账户里）'))
            else:
                cash.append(Z(M, f, cat='内部转账', peer='专用微信账户', line=None,
                              note=f'{SHORT["jj"]}支出登记第{f["src"][2]}行：付家纺 2025 年业务费的零头'))
            used.add(f['src'])
    for f in flows['fz']:
        if f['k1'] == '其他业务收入' and f['k2'] == '业务费':
            drop(f, '家纺账收到的 2025 年业务费＝家具账付的那笔（家具那边记）')
    M['open_ic'] = {'家纺': -207631.97 + 431810.18, '窗帘': 207631.97, '家具': -431810.18}
    # ---- 5. 家具账「支付家纺代付…」＝家纺账「其他应收款-应收收款」（部门家具）：内部转账
    fz_back = [f for f in flows['fz'] if f['sign'] > 0 and f['k1'] == '其他应收款' and f['k2'] == '应收收款' and f['dept'] == '家具']
    for f in [f for f in flows['jj'] if f['sign'] < 0 and re.search(r'家纺代付|家仿代付|支付家纺', f['memo'])]:
        g = min((g for g in fz_back if abs(g['amt'] - f['amt']) < 0.005 and g['src'] not in used),
                key=lambda g: abs((g['date'] - f['date']).days), default=None)
        if g is None:
            log['家具付回家纺代付，家纺账找不到'].append((f['src'], f['amt'], f['memo']))
            continue
        drop(g, '家纺账收到家具付回的代付款＝家具账「支付家纺代付…」（记成内部转账）')
        cash.append(Z(M, f, cat='内部转账', peer=acct_of('fz', g['acct']), line=None,
                      note=f'{SHORT["jj"]}支出登记第{f["src"][2]}行（付回家纺代付的{f["k2"]}）＝{SHORT["fz"]}收入登记第{g["src"][2]}行'))
        used.add(f['src'])
    # ---- 6. 窗帘账没写账户的「家纺代付窗帘布开票付款」：家纺账有（其他应收款-过账，部门窗帘）
    for f in flows['cl']:
        if not f['acct'] and f['sign'] < 0:
            drop(f, '窗帘账没写账户的「家纺代付…开票付款」：家纺账记了那笔付款（部门窗帘）')
    # ---- 7. everything else, by the rules of each book
    for tag in ('fz', 'jj', 'cl', 'yy'):
        for f in flows[tag]:
            if f['src'] in used:
                continue
            if not f['acct']:
                if tag == 'yy':
                    continue                       # 运营账没账户的：费用登记（build_claims）
                drop(f, '没写账户')
                log['没写账户'].append((f['src'], f['amt'], f['memo']))
                continue
            if f['acct'] in VIRTUAL:
                drop(f, '家具账的山业0946／爱的港湾0036（上面配过了）')
                continue
            row = rule(M, tag, f)
            if row is None:
                continue
            cash.append(row)
    match_by_amount(M)
    # ---- transfers of each book
    for tag in ('fz', 'jj', 'cl', 'yy'):
        for x in D_[tag]['xfers']:
            if not x['date'] or x['date'] < OPEN:
                continue
            f = dict(src=x['src'], date=x['date'], acct=x['frm'], amt=x['amt'], sign=-1, memo=x['memo'], note='')
            cash.append(Z(M, f, cat='内部转账', peer=acct_of(tag, x['to'])))
    order = lambda r: 1 if r['cat'] == '内部转账' else (0 if r['inc'] else 2)        # same day: money in, transfers, money out
    cash.sort(key=lambda r: (r['date'], order(r), r['_src'][0], r['_src'][1], r['_src'][2]))
    M['flows'] = flows


YYT_2026 = [10 ** 12]           # the smallest 怡亚通 number of a 2026 order (from 订单统计), set in read()


def is_old(n):
    """an order number of 2025 or before (国铁 1YYMMDD…, LINK20YY…, XSDD20YYMMDD…, 怡亚通 600… below the 2026 ones)"""
    m = re.match(r'^1(\d{2})(\d{2})(\d{2})\d{6,}$', n)
    if m:
        return int(m.group(1)) <= 25
    m = re.match(r'^(?:LINK|XSDD)(20\d{2})', n)
    if m:
        return int(m.group(1)) <= 2025
    if re.match(r'^600\d{8}$', n):
        return int(n) < YYT_2026[0]
    return False


def resolve(M, n, line):
    """an order number written on a receipt → the order in 订单明细 (the same number, the renamed one of this 业务线, or the
    台账's number of the same order from 订单统计)"""
    arx = M['arx']
    for x in (f'{n}-{line}', n):
        if x in arx:
            return x
    al = [a for a in M['data']['alias'].get(n, ()) if a in arx]
    al = [a for a in al if M['oline'][a] == line] or al
    if al:
        M['log']['回款单号换成台账单号'].append((n, al[0]))
        return al[0]
    return n


def receipt(M, tag, f, line):
    """a customer / platform receipt: its order(s) → 订单号, or 资金分配 rows, or 开账时的应收 (2025 orders); receipts whose
    order numbers are not in the 台账 (or have none) are tried by amount afterwards (match_by_amount)"""
    log = M['log']
    nos = list(dict.fromkeys(resolve(M, n, line) for n in orders_in(f['no'])))      # one order written with both numbers counts once
    known = [n for n in nos if n in M['arx']]
    new = [n for n in nos if n not in M['arx'] and not is_old(n)]
    row = Z(M, f, cat='销售回款', line=line)
    amt = f['amt'] * f['sign']
    if f['no']:
        row['note'] += f'；原订单号 {f["no"][:80]}' if len(nos) > 1 or not known else ''
    if len(nos) == 1 and known:
        row['no'] = known[0]
        row['line'] = None
        return row
    if not nos:
        row['_try'] = '回款没写订单号'
        return row
    if known:
        mine = [n for n in known if M['oline'][n] == line] or known
        for cand in (mine, known):
            tot = sum(M['arx'][n] for n in cand)
            if abs(tot - amt) <= max(1, 0.01 * abs(amt)):
                row['sn'] = f'{SHORT[tag][:2]}{f["src"][1][:2]}{f["src"][2]}'
                acc = 0
                for i, n in enumerate(cand):
                    a = r2(M['arx'][n]) if i < len(cand) - 1 else r2(amt - acc)
                    acc += a
                    row['_alloc'].append((n, a))
                return row
        if not new:
            tot = sum(M['arx'][n] for n in known)
            if 0 < tot <= amt + 1:
                row['sn'] = f'{SHORT[tag][:2]}{f["src"][1][:2]}{f["src"][2]}'
                for n in known:
                    row['_alloc'].append((n, r2(M['arx'][n])))
                M['open_ar'][line] += amt - tot
                log['回款一部分是2025年订单'].append((f['src'], f['amt'], r2(amt - tot)))
                return row
        log['回款对不上订单金额'].append((f['src'], f['amt'], r2(sum(M['arx'][n] for n in known))))
        return row
    if not new:
        M['open_ar'][line] += amt
        log['回款是2025年订单'].append((f['src'], f['amt']))
        return row
    row['_try'] = '回款的订单号台账里没有'
    return row


def match_by_amount(M):
    """receipts without a usable 订单号: link to the one 2026 order of that 业务线 with exactly that amount still unpaid (ordered
    before the receipt); otherwise they stay with the 业务线 (没对上订单的回款)"""
    log = M['log']
    paid = set(r['no'] for r in M['cash'] if r['no']) | set(n for r in M['cash'] for n, a in r['_alloc'])
    first = {}
    for o in M['orders']:
        first.setdefault(o['no'], o)
    for r in M['cash']:
        why = r.pop('_try', None)
        if not why:
            continue
        line, amt = r['line'], (r['inc'] or 0) - (r['out'] or 0)
        cand = [n for n, a in M['arx'].items() if n not in paid and abs(a - amt) < 0.01 and M['oline'][n] == line and first[n]['date'] <= r['date']]
        if len(cand) == 1:
            r['no'], r['line'] = cand[0], None
            r['note'] += '；按金额对上的订单（原表没写这个订单号）'
            paid.add(cand[0])
            log['回款按金额对上订单'].append((r['_src'], amt, cand[0]))
        else:
            log[why].append((r['_src'], amt))


def rule(M, tag, f):
    """her 科目 → template 收支类别 / 往来单位 / 业务线"""
    reg, log = M['reg'], M['log']
    k1, k2, sign = f['k1'], f['k2'], f['sign']
    line = line_of(tag, f['dept'])
    z = lambda **k: Z(M, f, **k)
    P_ = reg.party
    who = person_of(f['cp'])
    if tag == 'fz':
        if sign > 0:
            if (k1, k2) in (('主营业务收入', '销售收入'), ('主营业务收入', '过单货款'), ('其他应付款', '过单货款')):
                return receipt(M, tag, f, line)
            if k2 == '返点收入':
                return z(cat='返点收入', line=line)
            if k2 == '借码收入':
                return z(cat='借码收入', line=line)
            if (k1, k2) in (('其他业务收入', '其他收入'), ('其他收入', '其它收入'), ('其他收入', '其他收入')):
                return z(cat='其他业务收入', line=line)
            if k2 == '利息收入':
                return z(cat='利息收入', line=line)
            if k2 == '窗帘分红':
                return z(cat='股东投入', line='家纺', note=Z(M, f)['note'] + '；原「窗帘分红」：窗帘分的红放进家纺的现金（记成股东投入）')
            if (k1, k2) == ('其他应付款', '借款'):
                return z(cat='借款', line=line, party=P_(staff_in(who, f['memo']) or who, '借款方', line))
            if (k1, k2) == ('其他应付款', '代收款'):
                return z(cat='代收代付', line=line, party=P_(staff_in(f['memo'], who) or '其他往来', '员工'))
            if k1 == '其他应付款' and k2 in ('过账', '开票过账'):
                return z(cat='过账退款', line=line, party=P_('代收过账'))
            if k1 == '其他应收款' and k2 in ('过账退款', '过账', '开票过账'):
                return z(cat='过账退款', line=line, party=P_('开票过账'))
            if k1 == '其他应收款' and k2 in ('工资退款', '社保'):
                return z(cat='工资走账', line=line, party=P_('工资走账'))
            if k1 == '其他应收款' and k2 == '保证金':
                return z(cat='押金保证金', line=line, party=P_(f['cp'] or '押金保证金', '其他', line))
            if k1 == '其他应收款' and f['dept'] == '运营':
                return z(cat='代收代付', line='共同', party=P_(DUAI))
            if k1 == '其他应收款':
                return z(cat='代收代付', line=line, party=P_(staff_in(f['memo'], who) or '其他往来', '员工'))
        else:
            if (k1, k2) in (('主营业务成本', '货款'), ('其他业务成本', '货款')):
                return z(cat='付货款', line=line, party=reg.supplier(f['cp']))
            if (k1, k2) == ('其他应付款', '过单退款'):
                return z(cat='付货款', line=line, party=reg.supplier(f['cp']))
            if k1 in ('主营业务成本', '其他业务成本') and k2 in ('快递费', '运费', '物流费'):
                return z(cat='付物流费', line=line, party=reg.supplier(f['cp']))
            if k1 in ('主营业务成本', '其他业务成本') and k2 in ('安装费',):
                return z(cat='付安装费', line=line)
            if k1 == '其他应收款' and k2 == '过账':
                return z(cat='过账', line=line, party=P_('开票过账'))
            if k1 == '其他应付款' and k2 in ('过账', '过账退款'):
                return z(cat='过账', line=line, party=P_('代收过账'))
            if k1 == '其他应收款' and k2 in ('工资', '社保'):
                return z(cat='工资走账', line=line, party=P_('工资走账'))
            if k1 == '其他应收款' and k2 in ('投标保证金', '保证金'):
                return z(cat='押金保证金', line=line, party=P_(f['cp'] or '押金保证金', '其他', line))
            if k1 == '其他应收款' and f['dept'] == '运营':
                return z(cat='代收代付', line='共同', party=P_(DUAI))
            if k1 == '其他应收款':
                return z(cat='代收代付', line=line, party=P_(staff_in(f['memo'], who) or '其他往来', '员工'))
            if (k1, k2) == ('其他应付款', '还款'):
                return z(cat='借款', line=line, party=P_(staff_in(f['memo'], who) or who, '借款方', line))
            if (k1, k2) == ('其他应付款', '应付付款'):
                return z(cat='代收代付', line=line, party=P_(staff_in(f['memo'], who) or '其他往来', '员工'))
            if k1 == '财务费用':
                return z(cat='转账手续费', line=line)
            if k2 == '税费':
                return z(cat='税费', line=line)
            if k2 == '报销':
                return z(cat='付报销款', line=line, party=P_(staff_in(f['memo'], who) or who, '员工'))
            if (k1, k2) == ('税费', '社保'):
                return z(cat='社保', line=line)
            if k2 == '业务提成':
                return z(cat='业务提成', line=line)
            if k2 in ('苏宁运营费', '京东运营费', '京东'):
                return z(cat='京东苏宁运营费', line=line)
            if k2 == '办公费':
                return z(cat='办公费', line=line)
            if k2 == '分红':
                return z(cat='分红', line=line)
            if k2 == '商标':
                return z(cat='商标条码', line=line)
            if k2 == '外账代理费':
                return z(cat='外账代理费', line=line)
            if k2 == '年终奖':
                return z(cat='工资', line=line)
            if k2 in ('标书文件费', '标书制作费'):
                return z(cat='标书费', line=line)
            if k2 == '电话费':
                return z(cat='电话网络', line=line)
            if k2 == '维修费':
                return z(cat='维修费', line=line)
            if k2 == '围标配合费':
                return z(cat='围标配合费', line=line)
            if k2 == '快递费':
                return z(cat='快递费', line=line)
            if (k1, k2) == ('销售费用', '货款'):
                return z(cat='业务费', line=line)
    elif tag == 'jj':
        if sign > 0:
            if k2 == '销售收入':
                return receipt(M, tag, f, line)
            if k2 in ('社保',):
                return z(cat='社保', line=line, note=Z(M, f)['note'] + '；个人退回的社保（冲社保费）')
            if k2 in ('工资退款',):
                return z(cat='工资', line=line, note=Z(M, f)['note'] + '；个人退回的工资（冲工资）')
            if k2 == '过账退款':
                return z(cat='过账退款', line=line, party=P_('开票过账'))
            if k2 == '利息收入':
                return z(cat='利息收入', line=line)
            if k2 == '借码收入':
                return z(cat='借码收入', line=line)
            if k2 == '其它收入':
                return z(cat='其他业务收入', line=line)
            if k2 == '应收收款':
                return z(cat='付货款', line=line, note=Z(M, f)['note'] + '；货款退回')
            if k2 in ('其他应收款', '其他应付款'):
                return z(cat='其他往来', line=line, party=P_('雷华香', '其他', line))
            if k2 == '投标保证金':
                return z(cat='押金保证金', line=line, party=P_(f['cp'] or '押金保证金', '其他', line))
        else:
            if k2 in ('货款', '过单退款', '喷漆费'):
                return z(cat='付货款', line=line, party=reg.supplier(f['cp']))
            if k2 in ('安装费', '搬楼费', '上楼费', '装卸费', '测量费'):
                return z(cat='付安装费', line=line)
            if k2 in ('物流费', '运费'):
                return z(cat='付物流费', line=line)
            if k2 == '社保':
                return z(cat='社保', line=line)
            if k2 == '工资':
                return z(cat='工资', line=line)
            if k2 == '维修费':
                return z(cat='维修费', line=line)
            if k2 in ('转账手续费', '短信费', '网银收费', '回单服务费'):
                return z(cat='转账手续费', line=line)
            if k2 == '过账':
                return z(cat='过账', line=line, party=P_('开票过账'))
            if k2 == '税费':
                return z(cat='税费', line=line)
            if k2 == '报销':
                return z(cat='付报销款', line=line, party=P_(staff_in(f['memo'], who) or who, '员工'))
            if k2 == '分红':
                return z(cat='分红', line=line)
            if k2 == '业务提成':
                return z(cat='业务提成', line=line)
            if k2 in ('业务费', '借码费'):
                return z(cat='业务费', line=line)
            if k2 == '办公费':
                return z(cat='办公费', line=line)
            if k2 in ('检测费', '认证费'):
                return z(cat='检测认证费', line=line)
            if k2 in ('苏宁年费', '苏宁运营费', '京东运营费'):
                return z(cat='京东苏宁运营费', line=line)
            if k2 == '苏宁保证金':
                return z(cat='押金保证金', line=line, party=P_('苏宁保证金', '其他', line))
            if k2 == '外账代理费':
                return z(cat='外账代理费', line=line)
            if k2 in ('其他应收款', '还款'):
                return z(cat='其他往来', line=line, party=P_('雷华香', '其他', line))
    elif tag == 'cl':
        if sign > 0:
            if k2 == '销售收入':
                return receipt(M, tag, f, line)
            if k2 == '过账退款':
                return z(cat='过账退款', line=line, party=P_('开票过账'))
            if k2 == '利息收入':
                return z(cat='利息收入', line=line)
            if k2 == '其它收入':
                return z(cat='陪标配合费收入', line=line)
        else:
            if k2 == '货款':
                return z(cat='付货款', line=line, party=reg.supplier(f['cp']))
            if k2 == '加工费':
                return z(cat='付加工费', line=line, party=reg.supplier(f['cp']))
            if k2 in ('安装费', '测量费', '维修费'):
                return z(cat='付安装费', line=line)
            if k2 in ('物流费', '快递费', '运费'):
                return z(cat='付物流费', line=line)
            if k2 == '过账':
                return z(cat='过账', line=line, party=P_('开票过账'))
            if k2 == '分红':
                return z(cat='分红', line=line)
            if k2 == '业务提成':
                return z(cat='业务提成', line=line)
            if k2 == '报销':
                return z(cat='付报销款', line=line, party=P_(staff_in(f['memo'], who) or who, '员工'))
            if k2 == '围标配合费':
                return z(cat='围标配合费', line=line)
            if k2 == '苏宁运营费':
                return z(cat='京东苏宁运营费', line=line)
            if k2 == '办公费':
                return z(cat='转账手续费', line=line)
    elif tag == 'yy':
        if sign > 0:
            if k2 == '其他收入':
                return z(cat='陪标配合费收入', line=line)
            if k2 == '利息收入':
                return z(cat='利息收入', line=line)
        else:
            if k2 == '员工工资':
                return z(cat='工资', line=line)
            if k2 == '报销':
                p = DUAI if '家纺' in f['memo'] else (staff_in(f['memo'], who) or who)
                return z(cat='付报销款', line=line, party=P_(p, '员工'))
            if k2 == '社保医保':
                return z(cat='社保', line=line)
            if k2 == '办公室租金':
                return z(cat='办公室租金', line=line)
            if k2 == '办公费':
                return z(cat='办公费', line=line)
    log['没有规则'].append((f['src'], k1, k2, f['amt'], f['memo']))
    return z(cat=None, line=line)


# -------------------------------------------------------------------------------------------- 费用登记（报销、运营账没账户的）
CLAIM_CAT = {  # her 科目明细 → 收支类别 (费用登记)
    '招待费': '招待费', '餐费': '招待费', '差旅费': '差旅费', '交通费': '交通费', '停车费': '交通费', '快递费': '快递费', '办公费': '办公费',
    '电话费': '电话网络', '业务提成': '业务提成', '业务费': '业务费', '维修费': '维修费', '围标配合费': '围标配合费',
    '京东运营费': '京东苏宁运营费', '苏宁运营费': '京东苏宁运营费', '运营费': '京东苏宁运营费', '车辆使用费': '车辆费用',
    '办公室电费': '水电燃气', '办公室水费': '水电燃气', '燃气费': '水电燃气', '办公室燃气费': '水电燃气', '食材': '办公费', '保证金': '其他管理费',
    '员工工资': '工资', '社保医保': '社保', '办公室租金': '办公室租金',
    '货款': '订单货款（直接付）', '运费': '物流运费', '物流费': '物流运费', '装卸费': '物流运费', '搬运费': '物流运费',
    '安装费': '安装费', '测量费': '安装费', '加工费': '加工费（直接付）',
}
FZ_SELL = {'货款': '业务费', '运费': '快递费', '物流费': '快递费', '安装费': '维修费', '装卸费': '快递费'}   # 家纺账「销售费用-…」的这几个不是订单成本


def build_claims(M):
    reg, log = M['reg'], M['log']
    fy, open_staff = [], defaultdict(float)
    M['claims'], M['open_staff'] = fy, open_staff
    for tag in ('fz', 'jj', 'cl', 'yy'):                  # 2026 年以前付掉的报销（窗帘账从 2024 年记起）
        for f in M['data'][tag]['flows']:
            if f['date'] and f['date'] < OPEN and f['sign'] < 0 and f['k2'] == '报销':
                who = staff_in(f['memo'], f['cp']) or person_of(f['cp'])
                open_staff[(line_of(tag, f['dept']), who)] -= f['amt']
    for tag in ('fz', 'jj', 'cl', 'yy'):
        for c in M['data'][tag]['claims']:
            line = line_of(tag, c['dept'])
            who = DUAI if c['person'] == '家纺' else staff_in(c['person']) or person_of(c['person'].replace('报销', ''))
            reg.party(who, '员工' if who != DUAI else '其他')
            if not c['date'] or c['date'] < OPEN:
                open_staff[(line, who)] += c['amt']
                continue
            if tag == 'fz' and c['k1'] == '销售费用' and c['k2'] in FZ_SELL:
                cat = FZ_SELL[c['k2']]
            else:
                cat = CLAIM_CAT.get(c['k2'])
            if cat is None:
                log['报销没有规则'].append((c['src'], c['k1'], c['k2'], c['amt']))
            nos = [n for n in orders_in(c['no']) if n in M['arx']]
            no = nos[0] if len(nos) == 1 else None
            fy.append(dict(date=c['date'], month=None, line=None if (no and cat in ORDER_CATS) else line, no=no, cat=cat, amt=r2(c['amt']),
                           party=who, state='实际', eno=None, memo=c['memo'] or None, person=who,
                           note=f'{SHORT[tag]}报销明细第{c["src"][2]}行' + (f'；{c["note"]}' if c['note'] else ''), _src=c['src']))
    # 运营账没写账户的支出（工资、单位社保…）：别的账付的（家纺账「其他应收款-工资／社保」、家具账「工资」），这里只记成本
    jj_wage = defaultdict(list)
    for f in M['flows']['jj']:
        if f['sign'] < 0 and f['k2'] in ('工资', '社保'):
            who = staff_in(f['memo'], f['cp'])
            if who:
                jj_wage[who].append(f)
    for f in M['flows']['yy']:
        if f['acct'] or f['sign'] > 0:
            continue
        who = staff_in(f['memo'])
        cat = CLAIM_CAT.get(f['k2'])
        mon = re.search(r'(\d{4})年(\d{1,2})月', f['memo'])
        twin = [g for g in jj_wage.get(who, []) if f['k2'] == '员工工资' and g['k2'] == '工资' and abs(g['amt'] - f['amt']) < 0.005]
        if twin:
            M['skip'].append((f, f'运营账没写账户的{who}工资＝家具账付的工资（家具账第{twin[0]["src"][2]}行，算家具的）'))
            continue
        fy.append(dict(date=f['date'], month=D(int(mon.group(1)), int(mon.group(2)), 1) if mon else None, line='共同', no=None, cat=cat,
                       amt=r2(f['amt']), party=reg.party('工资走账'), state='实际', eno=None, memo=f['memo'] or None, person=who,
                       note=f'{SHORT["yy"]}支出登记第{f["src"][2]}行（没写账户：家纺账、家具账付的，这里记办公室的成本）', _src=f['src']))
    fy.sort(key=lambda r: (r['date'], r['_src']))


ORDER_CATS = {'订单货款（直接付）', '物流运费', '安装费', '加工费（直接付）'}


# -------------------------------------------------------------------------------------------- 期初
def build_opening(M):
    reg, log = M['reg'], M['log']
    acc = defaultdict(float)
    M['acc_open'] = acc
    for tag in ('fz', 'jj', 'cl', 'yy'):
        B = M['data'][tag]
        for a, v in B['open'].items():
            acc[acct_of(tag, a)] += v
        for f in B['flows']:
            if f['date'] and f['date'] < OPEN and f['acct']:
                acc[acct_of(tag, f['acct'])] += f['sign'] * f['amt']
        for x in B['xfers']:
            if x['date'] and x['date'] < OPEN:
                acc[acct_of(tag, x['to'])] += x['amt']
                acc[acct_of(tag, x['frm'])] -= x['amt']
    for a in VIRTUAL:
        assert abs(acc.pop(a, 0)) < 0.005
    qc = []
    M['qc'] = qc
    for line, v in sorted(M['open_ar'].items()):
        if abs(v) > 0.005:
            qc.append(dict(line=line, item='应收账款', party=None, no=None, amt=r2(v),
                           note='推算：2026 年收到的 2025 年订单的货款（开账那天还没收；没收到的这里没有，要补）'))
    ap = defaultdict(float)
    for r in M['cash']:
        m0 = r.get('_m0')
        if m0 and m0 < OPEN and r['cat'] in ('付货款', '付物流费', '付安装费', '付加工费'):
            ap[(r['line'] or M['oline'].get(r['no']), r['party'])] += (r['out'] or 0) - (r['inc'] or 0)
    for (line, party), v in sorted(ap.items(), key=lambda kv: (kv[0][0] or '', kv[0][1] or '')):
        if abs(v) > 0.005:
            qc.append(dict(line=line, item='应付账款', party=party, no=None, amt=r2(v),
                           note='推算：2026 年付的、费用归属期在 2025 年的货款'))
    for (line, who), v in sorted(M['open_staff'].items()):
        if abs(v) > 0.005:
            qc.append(dict(line=line, item='应付账款' if v > 0 else '预付账款', party=who, no=None, amt=r2(abs(v)),
                           note='2026 年以前的报销还没付的（报销明细 2026 年以前的－那以前付的报销）'))
    dep = defaultdict(float)
    for r in M['cash']:
        if r['cat'] == '押金保证金':
            dep[(r['line'], r['party'])] += (r['out'] or 0) - (r['inc'] or 0)
    for (line, party), v in sorted(dep.items()):
        if v < -0.005:
            qc.append(dict(line=line, item='其他应收', party=party, no=None, amt=r2(-v), note='推算：2026 年退回来的押金、保证金是开账以前交的'))
    for line, v in M['open_ic'].items():
        qc.append(dict(line=line, item='板块往来', party=None, no=None, amt=r2(v),
                       note={'家纺': '开账时欠窗帘 207,631.97（1/10 转过去的 2025 年窗帘款），家具欠家纺 431,810.18（2025 年业务费）',
                             '窗帘': '家纺欠窗帘的 2025 年窗帘款（1/10 转过来）', '家具': '欠家纺的 2025 年业务费（2/14 付）'}[line]))


# -------------------------------------------------------------------------------------------- checks
def her_balance(M):
    """end balance of every template account from her 账户统计 (结余)"""
    out = defaultdict(float)
    for tag in ('fz', 'jj', 'cl', 'yy'):
        for a, st in M['data'][tag]['stat'].items():
            out[acct_of(tag, a)] += st[5]
    return out


def my_balance(M):
    out = defaultdict(float, M['acc_open'])
    for r in M['cash']:
        out[r['acct']] += (r['inc'] or 0) - (r['out'] or 0)
        if r['cat'] == '内部转账':
            out[r['peer']] += (r['out'] or 0) - (r['inc'] or 0)
    return out


def summary(M):
    lines = []
    o = M['orders']
    lines.append(f'订单明细 {len(o)} 行、{len({x["no"] for x in o})} 个订单；按业务线金额：' +
                 '，'.join(f'{l} {sum(x["_amt"] for x in o if x["line"] == l):,.2f}' for l in LINES))
    lines.append(f'资金流水 {len(M["cash"])} 行（资金分配 {sum(len(r["_alloc"]) for r in M["cash"])} 行）；费用登记 {len(M["claims"])} 行；期初余额 {len(M["qc"])} 行；'
                 f'新加店铺 {len(M["reg"].extra_shops)} 个、往来单位 {len(M["reg"].extra_parties)} 个；没搬的 {len(M["skip"])} 行')
    hb, mb = her_balance(M), my_balance(M)
    bad = [(a, round(hb.get(a, 0), 2), round(mb.get(a, 0), 2)) for a in sorted(set(hb) | set(mb), key=str) if abs(hb.get(a, 0) - mb.get(a, 0)) > 0.005]
    lines.append(f'账户余额跟她的账户统计比：{len(set(hb) | set(mb))} 个账户，不一样的 {bad}')
    lines.append(f'日期写成以后的（当成去年）：{[x for x in FUTURE if x[0]]}')
    for k, v in M['log'].items():
        lines.append(f'{k}: {len(v)} → {v[:6]}')
    cats = Counter(r['cat'] for r in M['cash'])
    lines.append(f'资金流水类别：{cats.most_common()}')
    return '\n'.join(lines)



# ============================================================================================ write into the entry book
def dtv(d):
    return dt.datetime.combine(d, dt.time()) if isinstance(d, D) and not isinstance(d, dt.datetime) else d


def put(ws, r, cmap, row, keys):
    for k in keys:
        v = row.get(k)
        if v is not None and v != '':
            ws[f'{cmap[k]}{r}'] = dtv(v)


def apply(wb, M):
    """her 2026 data into a freshly built entry book"""
    note_sheet(wb, M)
    J = wb[JC]
    J[f'B{SET["open"]}'] = dt.datetime(2026, 1, 1)
    J[f'B{SET["note"]}'] = '2026-10-30 上传的六份表搬进来的（见第二张【搬资料说明】）'
    for i, a in enumerate(P.ACCOUNTS):
        v = M['acc_open'].get(a[0], 0)
        if abs(v) > 0.005:
            J[f'{ACc["open"]}{AC0 + i}'] = r2(v)
    for i, sh in enumerate(M['reg'].extra_shops):
        x = SH0 + len(P.SHOPS) + i
        assert x <= SH1, 'too many shops'
        J[f'{SHc["name"]}{x}'] = sh['name']
        J[f'{SHc["plat"]}{x}'] = sh['plat']
        J[f'{SHc["note"]}{x}'] = '她台账里的下单店铺（搬资料加的；所属业务线、扣费率请补）'
    W = wb[DW]
    for i, p in enumerate(M['reg'].extra_parties):
        r = R0 + len(P.PARTIES) + i
        assert r <= DW1, 'too many parties'
        W[f'{DWc["name"]}{r}'] = p[0]
        W[f'{DWc["type"]}{r}'] = p[1]
        if p[2]:
            W[f'{DWc["line"]}{r}'] = p[2]
        W[f'{DWc["note"]}{r}'] = PARTY_NOTE.get(p[0], '搬资料加的')
    assert len(M['orders']) <= DD1 - R0 + 1 and len(M['cash']) <= ZJ1 - R0 + 1 and len(M['claims']) <= FY1 - R0 + 1
    ws = wb[DD]
    for i, o in enumerate(M['orders']):
        put(ws, R0 + i, DDc, o, DD_INPUT)
    ws = wb[ZJ]
    alloc = []
    for i, z in enumerate(M['cash']):
        put(ws, R0 + i, ZJc, z, ZJ_INPUT)
        for no, a in z['_alloc']:
            alloc.append(dict(sn=z['sn'], no=no, amt=a, note=f'按订单应收分（{z["note"].split("；")[0]}）'))
    ws = wb[FP]
    assert len(alloc) <= FP1 - R0 + 1
    for i, a in enumerate(alloc):
        put(ws, R0 + i, FPc, a, FP_INPUT)
    ws = wb[FY]
    for i, c in enumerate(M['claims']):
        put(ws, R0 + i, FYc, c, FY_INPUT)
    ws = wb[QC]
    for i, q in enumerate(M['qc']):
        put(ws, R0 + i, QCc, q, QC_INPUT)


PARTY_NOTE = {'开票过账': '公司账户付出去开票、再退回来的钱（原「其他应收款-过账／过账退款」）；余额＝还没退回的',
              '代收过账': '别人打进来过账、再退出去的钱（原「其他应付款-过账／过账退款」）',
              '工资走账': '公账发工资、交社保，本人再转回来（原「其他应收款-工资／工资退款／社保」）；运营账没写账户的工资、单位社保也记在这里',
              '家纺（代付）': '家纺替办公室付的（运营账报销明细经手人「家纺」），办公室再付回家纺',
              '业务费现金（账外）': '家具付给家纺的 2025 年业务费现金 431,800：家纺账记了、没写进哪个账户',
              '其他往来': '搬资料时分不出是谁的其他往来'}


# ============================================================================================ 搬资料说明
def note_sheet(wb, M):
    from common import title, section, F_PLAIN, F_HEAD, FILL_HEAD, A_WRAP, A_HEAD, BORDER, TAB_GREEN
    ws = wb.create_sheet(NOTE, 1)
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} · 搬资料说明（2026-10-30 上传的六份表 → 2026 年的资料）', 'H')
    widths = {'A': 4, 'B': 12, 'C': 10, 'D': 8, 'E': 11, 'F': 13, 'G': 40, 'H': 50}
    for c, w in widths.items():
        ws.column_dimensions[c].width = w
    o = M['orders']
    nline = {l: sum(x['_amt'] for x in o if x['line'] == l) for l in LINES}
    cats = Counter(r['cat'] for r in M['cash'])
    sk = Counter(w for f, w in M['skip'])
    lg = M['log']
    ar = M['open_ar']
    blocks = [
        ('搬了什么', [
            f'开账日期 2026-01-01。资金账户的期初＝各本流水账「设置表」的期初金额＋2026 年以前记的收支（窗帘流水账从 2024 年记起；家纺流水账有 5 笔 2025 年 12 月的），'
            f'所以每个账户记到最后的余额跟她各本流水账「账户统计」的结余一样（39 个账户都对上）。',
            f'订单明细 {len(o)} 行（{len({x["no"] for x in o})} 个订单）＝4个板块台账登记表 2026 年的每一行：家纺 {nline["家纺"]:,.2f}、非主营 {nline["非主营"]:,.2f}、'
            f'家具 {nline["家具"]:,.2f}、窗帘 {nline["窗帘"]:,.2f}（跟台账的合计一样）。成本照台账填：货物成本（窗帘的布款）、加工费、人工费、物流费、轨道、其他费用、'
            f'税费（台账的暂估数）；平台费按平台实际扣的（国铁商城 0、齐心 5%、阳采 7%、怡亚通 5%）；内部扣点按店铺（窗帘用家纺的店 12%、家具用山业齐心 2.5%）；'
            f'台账的「平台费10%」和「过单费」扣掉这两样剩下的记在「过单费」，所以每一单的成本合计跟台账一样。有成本的「成本已齐」填了 是。',
            f'资金流水 {len(M["cash"])} 行＝四本流水账（家纺非主营、家具、窗帘、运营公司）2026 年的收入登记、支出登记、内部转账，原来的科目换成收支类别'
            f'（对照见下面），部门＝业务线（家纺账的「业务」算家纺，运营公司算共同）。备注写了原表第几行。',
            f'回款：只有一个订单号、找得到的直接填订单号；一格写了好几个订单号、金额对得上的，在资金分配按每单应收拆（{sum(len(r["_alloc"]) for r in M["cash"])} 行）；'
            f'订单号是 2025 年的（台账里没有）{len(lg["回款是2025年订单"])} 笔、一部分是 2025 年的 {len(lg["回款一部分是2025年订单"])} 笔：算开账时的应收，'
            f'期初余额按业务线推算（家纺 {ar.get("家纺", 0):,.2f}、非主营 {ar.get("非主营", 0):,.2f}、家具 {ar.get("家具", 0):,.2f}、窗帘 {ar.get("窗帘", 0):,.2f}）；'
            f'没写订单号、或者写的单号台账里没有（平台的 LINK 长单号跟台账的国铁单号不一样）的回款，同一条业务线刚好有一张金额一样、还没收的订单就对上它'
            f'（{len(lg["回款按金额对上订单"])} 笔，备注有写）；剩下没写订单号的 {len(lg["回款没写订单号"])} 笔、单号台账里没有的 {len(lg["回款的订单号台账里没有"])} 笔、'
            f'金额对不上的 {len(lg["回款对不上订单金额"])} 笔先不拆（报表算在那条业务线「没对上订单的回款」，资产负债表在预收；下面有清单）。',
            f'费用登记 {len(M["claims"])} 行：四本流水账 2026 年的报销明细（欠报销人，付报销款时冲掉；2026 年以前的还没付的记在期初余额应付），'
            f'运营公司支出登记没写账户的工资、单位社保（家纺账、家具账付的）记办公室的成本、欠「工资走账」。',
            f'期初余额 {len(M["qc"])} 行：开账时的应收（上面推算的）、应付（2026 年付的、费用归属期在 2025 年的货款）、2026 年以前没付的报销、退回来的押金、'
            f'板块往来（家纺欠窗帘 207,631.97＝1/10 转过去的 2025 年窗帘款；家具欠家纺 431,810.18＝2/14 付的 2025 年业务费）。',
            f'基础资料加了她台账里有、范本没有的下单店铺 {len(M["reg"].extra_shops)} 个（平台记「他方店铺」）；往来单位加了 {len(M["reg"].extra_parties)} 个'
            f'（开票过账、代收过账、工资走账、家纺（代付）这几个是把一类往来放在一起看的）。发票：四本流水账的销项、进项发票登记都是空的，没有可搬的。',
            '窗帘流水账支出登记第 415、416 行日期写成 2026-12-30、12-31（夹在 2025 年那些行中间，付的是 2025 年 12 月的订单）：当成 2025 年，算在开账余额里。'
            '「李叶微信」有 17 笔记完余额是负数（先用她自己的钱付、后来才转进来），资金流水那几行有橙色提示，照原表没改。',
        ]),
        ('同一笔钱两本账都记了的，只记一次', [
            f'家纺账「内部往来-家具款」12 笔（家纺的山业公账、爱的港湾公账付给屿木）＝家具账记在「山业0946」「爱的港湾0036」的收入和付款：'
            f'用家纺账的账户、日期，家具账的用途（开票过账、付屿木货款），算家具的；家具账那两个账户的 25 行不搬。',
            '家纺账「内部往来-窗帘款」12 笔＝窗帘账 1/10 收到的 12 笔货款：记成内部转账（家纺的账户 → 窗帘专用私账），窗帘账那 12 笔不搬。',
            '家纺账、家具账付给运营公司的「运营费」4 笔＝运营账收到的运营费：记成内部转账（→ 现金（办公室）），运营账那 4 笔不搬。办公室的费用按⑨的比例分给四条业务线，'
            '运营费不再算业务线的费用。',
            '家具账「支付家纺代付…」（家纺替家具付的苏宁年费、认证费、检测费这些，家具付回家纺现金）＝家纺账「其他应收款-应收收款」：记成内部转账；家纺账那几笔不搬'
            '（家纺当初付的那笔已经算家具的费用）。',
            '家具账 2/14 付的 2025 年业务费：431,800 现金（家纺账记了收入、没写账户，钱不在任何账户里）记其他往来「业务费现金（账外）」；10.18 记内部转账到专用微信账户。',
            '窗帘账没写账户的「家纺代付窗帘布开票付款」8 笔：家纺账有那几笔付款（部门窗帘），不搬。运营账没写账户的工资里，曹颖的 7 笔家具账也付了（算家具的），不搬。',
        ]),
        ('科目怎么换', [
            '收入：主营业务收入-销售收入、过单货款 → 销售回款；返点收入、借码收入、利息收入 → 同名；其他收入、其它收入 → 其他业务收入；窗帘分红 → 股东投入（家纺）；'
            '其他应付款-借款 → 借款；其他应收款-过账退款 → 过账退款（开票过账）；其他应付款-过账 → 过账退款（代收过账）；其他应收款-工资退款、社保 → 工资走账；'
            '保证金 → 押金保证金；其他应收款的其他 → 代收代付。',
            '支出：主营业务成本、其他业务成本-货款，过单退款 → 付货款（订单的成本在订单明细，付钱只冲应付，不再算一次成本）；运费、快递费、物流费 → 付物流费；'
            '安装费 → 付安装费；加工费 → 付加工费；其他应收款-过账 → 过账（开票过账）；其他应付款-过账、过账退款 → 过账（代收过账）；其他应收款-工资、社保 → 工资走账；'
            '财务费用 → 转账手续费；税费 → 税费；报销 → 付报销款；业务提成、苏宁京东运营费、办公费、商标、外账代理费、标书费、维修费、围标配合费 → 同名或相近的费用类别；'
            '分红 → 分红；其他应付款-还款 → 借款（还）。家具账的工资、社保是家具的费用，工资退款、社保退回冲减它们。',
        ]),
        ('要妈妈确认的', [
            '开账时的应收、应付是用 2026 年的收付推算的：2025 年的订单到现在还没收、没付的不在里面；每条业务线开账时实际欠的、被欠的，请按 2025 年底的账补齐（改期初余额）。',
            '开账时的板块往来只填了两笔（窗帘款、业务费）。2025 年家纺的账户里替家具、窗帘收的钱还有多少没转，请补（期初余额「板块往来」，几条加起来要等于 0）。',
            '台账的「平台费10%」（家纺、家具、窗帘、非主营每一单都有，国铁商城实际是全额回款）现在算进订单成本的「过单费」：它是给谁的？家具的 10% 是不是就是付给家纺的业务费？'
            '如果是，家纺那边要不要记收入（现在没有）？',
            '他方过单、返点的订单：台账记全额、成本是退给合作方的；现在他方过单按净额（只算留下的）。非主营的返点单（阳采）实际只收到返点，订单明细的应收会一直挂着，'
            '要不要改成净额、成本记成阳采拿走的？',
            '运营公司的工资、单位社保有 47 笔没写账户（家纺账记在其他应收款-工资／社保），现在记成办公室的成本、欠「工资走账」；家纺账付出去的工资记「工资走账」的其他应收，'
            '两边加起来才是真正的结果。谁的工资算办公室的（分摊）、谁的算家纺自己的，请确认。',
            '家纺账「业务」部门（陈正、官丽琴的招待费、业务提成）现在算家纺的费用；是不是应该算共同（四条业务线分摊）？',
            '「开票过账」「代收过账」的余额＝付出去还没退回（或收进来还没退出）的过账款；开票的税点、手续费（退回少的那部分）请确认要不要记成费用。',
            '她的台账有 18 个订单号在两本台账都有（同一个订单有家纺也有窗帘的货、或「线下订单2」这种编号重复）：后面那一本的订单号加了「-业务线」。',
            '1 月初两笔只写「线下订单」的大额回款：家具账 1/6 鹰潭文化宫 191,691（陈正民生5646 收、当天分红）、窗帘账 1/10 陈正5646 转来的 92,793.57，'
            '看起来是 2025 年的订单，但没有单号，现在算在那条业务线「没对上订单的回款」（所以窗帘月末是预收）。如果是 2025 年的，在期初余额那条业务线的应收加上这个数就平了。',
        ]),
    ]
    r = 3
    for head_, items in blocks:
        section(ws, r, head_)
        r += 1
        for i, t in enumerate(items, 1):
            ws.cell(r, 1, f'{i}.').font = F_PLAIN
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
            c = ws.cell(r, 2, t)
            c.font, c.alignment = F_PLAIN, A_WRAP
            ws.row_dimensions[r].height = 15 * max(1, (len(t) + 89) // 90)
            r += 1
        r += 1
    # the rows that were not moved, and the receipts that were not split
    section(ws, r, f'没搬的行（{len(M["skip"])} 行：都是上面说的「两本账都记了」的另一边）')
    r += 1
    heads = ['', '原表', '页', '行', '日期', '金额', '摘要', '为什么']
    for j, h in enumerate(heads[1:], 2):
        c = ws.cell(r, j, h)
        c.font, c.fill, c.alignment, c.border = F_HEAD, FILL_HEAD, A_HEAD, BORDER
    r += 1
    for f, why in sorted(M['skip'], key=lambda t: t[0]['src']):
        tag, sheet, row = f['src']
        for j, v in enumerate([BOOK[tag], sheet, row, dtv(f['date']), f['amt'] * f.get('sign', 1), f.get('memo', ''), why], 2):
            c = ws.cell(r, j, v)
            c.font, c.border = F_PLAIN, BORDER
            if j == 5:
                c.number_format = 'yyyy-mm-dd'
            if j == 6:
                c.number_format = '#,##0.00'
        r += 1
    r += 1
    lst = ([(t, '没写订单号') for t in lg['回款没写订单号']] + [(t, '订单号台账里没有（不是 2025 年的单号）') for t in lg['回款的订单号台账里没有']]
           + [(t[:2], f'订单号对不上金额（那几单应收 {t[2]:,.2f}）') for t in lg['回款对不上订单金额']])
    section(ws, r, f'回款没拆到订单的（{len(lst)} 笔：报表算在那条业务线「没对上订单的回款」，可以在资金流水补订单号或在资金分配拆）')
    r += 1
    for j, h in enumerate(['原表', '页', '行', '金额', '', '原因'], 2):
        c = ws.cell(r, j, h)
        c.font, c.fill, c.alignment, c.border = F_HEAD, FILL_HEAD, A_HEAD, BORDER
    r += 1
    for (src, amt), why in lst:
        for j, v in enumerate([BOOK[src[0]], src[1], src[2], amt, '', why], 2):
            c = ws.cell(r, j, v)
            c.font, c.border = F_PLAIN, BORDER
            if j == 5:
                c.number_format = '#,##0.00'
        r += 1
    ws.freeze_panes = 'A3'


# ============================================================================================ after the recalculation
def verify(src, M):
    """the recalculated merged copy vs her books: account balances, order amounts per 业务线, red hints"""
    out = []
    J = src[JC]
    hb = her_balance(M)
    for i, a in enumerate(P.ACCOUNTS):
        got = J[f'{ACc["bal"]}{AC0 + i}'].value
        want = round(hb.get(a[0], 0), 2)
        if abs((got or 0) - want) > 0.005:
            out.append(f'账户 {a[0]}：录入本 {got}，她的账户统计 {want}')
    ws = src[DD]
    got = defaultdict(float)
    for r in range(R0, R0 + len(M['orders'])):
        if ws[f'{DDc["ok"]}{r}'].value == 1:
            got[ws[f'{DDc["line"]}{r}'].value] += ws[f'{DDc["amt"]}{r}'].value or 0
    for l in LINES:
        want = sum(x['_amt'] for x in M['orders'] if x['line'] == l)
        if abs(got[l] - want) > 0.005:
            out.append(f'订单金额 {l}：录入本 {got[l]:,.2f}，台账 {want:,.2f}')
    for sh, cmap, n in ((DD, DDc, len(M['orders'])), (ZJ, ZJc, len(M['cash'])), (FY, FYc, len(M['claims'])), (QC, QCc, len(M['qc'])),
                        (DW, DWc, len(P.PARTIES) + len(M['reg'].extra_parties))):
        ws = src[sh]
        reds = Counter()
        for r in range(R0, R0 + n):
            t = ws[f'{cmap["tip"]}{r}'].value or ''
            if t and not t.startswith('注意') and not t.startswith('（'):
                reds[t] += 1
        if reds:
            out.append(f'{sh} 红字 {sum(reds.values())} 行：{reds.most_common(8)}')
    return out


if __name__ == '__main__':
    M = read(sys.argv[1])
    print(summary(M))
