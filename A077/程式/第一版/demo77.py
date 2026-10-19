"""Real-data demos of the A077 books, taken from mom's old workbooks:
  2022年3月 — sales (产值登记表), supplier bills and staff-paid expenses (费用流水), costs, three bank accounts
  2024年1月 — four bank accounts with internal transfers (银行日记账, every month-end marked 此处OK)
Each demo is a pair of linked books plus a 示范核对 sheet comparing the old figures with the new books."""
import datetime as dt
import json
import os
import re
import subprocess
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.external_link.external import ExternalLink, ExternalBook, ExternalSheetNames
from openpyxl.packaging.relationship import Relationship
import report77
from common import *
from entry77 import build_entry
from report77 import build_report, ROWS
from layout77 import *
from inject import inject

D = dt.date


# ============================================================================ reading the old books
def norm_date(v, year, month):
    """old sheets mix real dates, Excel serials, '03-05', '3月', '应是3/29号'."""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 30000 < v < 60000:
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=int(v))).date()
    s = str(v or '').strip()
    m = re.match(r'^(\d{1,2})-(\d{1,2})$', s)
    if m:
        return D(year, int(m.group(1)), int(m.group(2)))
    m = re.search(r'(\d{1,2})/(\d{1,2})', s)
    if m:
        return D(year, int(m.group(1)), int(m.group(2)))
    if s == f'{month}月':
        return D(year, month, 28 if month == 2 else 30 if month in (4, 6, 9, 11) else 31)
    return None


def num(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


# ---------------------------------------------------------------------------- 2022年3月
OLD22 = '2022-03_交帐单_费用流水_工资_产值应收帐.xlsx'

# old 费用流水 category -> (总帐科目, 明细科目, 成本类别 or None)
CAT22 = {
    '原材料': ('生产成本', '原材料', '原材料'), '原材料-钩': ('生产成本', '原材料', '原材料'),
    '辅助材料': ('生产成本', '辅助材料', '辅助材料'), '备品配件': ('生产成本', '备品配件', '备品配件'),
    '外发加工': ('生产成本', '外发加工', '外发加工'), '外发加工-钩': ('生产成本', '外发加工', '外发加工'),
    '工资': ('生产成本', '其他生产成本', '其他生产成本'),          # 邦泰 借调剪折工 (billed by the supplier)
    '办公用品': ('管理费用', '办公用品', None), '网络通讯费': ('管理费用', '网络通讯费', None),
    '财务费用': ('管理费用', '网络通讯费', None),                     # 金山WPS会员
    '托运快递费': ('交通费用', '快递费用/外叫车', None), '托运快递费-钩': ('交通费用', '快递费用/外叫车', None),
    '差旅费-汽油': ('交通费用', '汽油费', None), '差旅费': ('业务费用', '礼品应酬差旅招待费', None),
    '福利费/餐费': ('应付工资', '员工福利/餐费', None), '福利费/餐费-钩': ('应付工资', '员工福利/餐费', None),
    '机物料消耗': ('车间费用', '机器维修/配件等', None), '维修费': ('车间费用', '机器维修/配件等', None),
    '维修费-钩': ('车间费用', '机器维修/配件等', None),
}
PERSON22 = {'贺': '贺斌代付', '梅': '梅雨冰代付', '辉': '王辉代付', '吴亿保': '吴亿保代付', '王凤月': '王凤月代付', '代光': '代光代付'}
SUPPLIER22 = {'锦涤': '锦涤/良方', '双龙': '旭鹏（原双龙）', '变色龙': '变色龙', '国光': '国光', '开喜': '开喜', '龙鑫': '龙鑫',
              '邦泰': '邦泰', '邦泰钩针': '邦泰', '黄雨冰': '黄雨冰', '张立军': '张立军设备', '小曾': '东杰/小曾', '荣晶': '荣晶',
              '启诚': '启诚辅料', '彭文福': '彭文福', '李勇': '李勇', '彭憉嘭': '彭嘭憉（彭思雪）'}
# 费用流水 rows deliberately left out of the March demo, by 收款方 (with the reason shown in 示范核对)
SKIP22 = {'工资-烧': '3月工资（4月才发）', '工资-钩': '3月工资（4月才发）', '应付帐款-骆总': '电费 1.15-3.15（还没付）',
          '应付帐款-轩昊': '3月餐费（还没付）', '应付帐款-邦远公司': '钩针机↔邦远内部', '应付帐款-邦远-钩': '钩针机↔邦远内部',
          '应收帐款-邦远钩边': '钩针机↔邦远内部', '营业外收入-梅': '废边收入转入梅个人'}


def read22(orig_dir):
    wb = load_workbook(os.path.join(orig_dir, OLD22), data_only=True)
    out = {}
    # -- sales: 产值登记表 rows with a customer and an amount
    ws = wb['产值应收帐']
    sales = []
    for r in range(5, ws.max_row + 1):
        a, amt = ws.cell(r, 1).value, ws.cell(r, 12).value
        if a in (None, '往来单位') or not isinstance(amt, (int, float)):
            continue
        sales.append([str(a)] + [ws.cell(r, c).value for c in range(2, 12)] + [amt])
    for row in sales:
        row.extend([None] * 4)                          # M 日期, N 类型, O 税点, P 备注
        dn, po = str(row[1] or ''), str(row[2] or '')
        if dn.startswith('SS') and po.startswith('S') and not po.startswith('SS'):
            row[1], row[2] = row[2], row[1]               # 送货单号 and 生产单号 were typed in each other's column
            row[15] = '原表送货单号、生产单号两栏填反了，示范已对调'
        qty, price, amt = row[8], row[9], row[11]
        if isinstance(qty, (int, float)) and isinstance(price, (int, float)) and abs(qty * price - amt) > 1 and amt == 50:
            row[15] = f'最低收费 50（数量×单价＝{qty * price:g}）'
    out['sales'] = sales
    out['sales_total_row'] = wb['产值应收帐']['L433'].value          # her 总计 (skips one 小计)
    out['sales_summary'] = wb['产值应收帐']['P32'].value             # her 烧边、钩边机汇总
    out['invoice_summary'] = wb['产值应收帐']['U16'].value           # her 需开票汇总
    # -- 交帐单
    ws = wb['当月交帐单']
    out['jzd'] = {ws.cell(r, 1).value: tuple(round(num(ws.cell(r, c).value), 2) for c in range(2, 6)) for r in (4, 5, 6)}
    # -- bank journals
    bank = []
    ws = wb['农行']
    for r in range(4, 24):
        cat, d, memo, inc, out_ = (ws.cell(r, c).value for c in range(2, 7))
        bank.append(dict(acct='农行', cat=cat, date=norm_date(d, 2022, 3), memo=memo, inc=num(inc), out=num(out_)))
    ws = wb['邮政3月']
    for r in range(4, 12):
        cat, d, memo, inc, out_ = (ws.cell(r, c).value for c in range(2, 7))
        bank.append(dict(acct='邮政', cat=cat, date=norm_date(d, 2022, 3), memo=memo, inc=num(inc), out=num(out_),
                         note=f'收款人：{ws.cell(r, 9).value}' if ws.cell(r, 9).value else None))
    ws = wb['现金+微信']
    for r in range(4, 7):
        d, cat, memo, inc, out_ = (ws.cell(r, c).value for c in range(2, 7))
        bank.append(dict(acct='现金', cat=cat, date=norm_date(d, 2022, 3), memo=memo, inc=num(inc), out=num(out_)))
    out['bank'] = bank
    # -- 费用流水 (陈总 2023-1-7 revision)
    ws = wb['3月费用陈总2023-1-7']
    flow, voucher = [], None
    for r in range(4, 143):
        d, _, side, cat, item, qty, price, out_, inc, payee, remark, _, voucher_no = (ws.cell(r, c).value for c in range(1, 14))
        voucher = voucher_no or voucher
        if cat is None and out_ is None and inc is None:
            continue
        flow.append(dict(row=r, date=d, side=side, cat=cat, item=item, qty=qty, price=price, out=num(out_), inc=num(inc),
                         payee=payee or '', remark=remark, voucher=voucher))
    out['flow'] = flow
    return out


def demo22(orig_dir):
    src = read22(orig_dir)
    accounts = [('农行', '银行', 4524.19, '2022-03 交帐单期初'), ('邮政', '银行', 5148.59, '2022-03 交帐单期初'),
                ('现金', '现金', 10748, '2022-03 交帐单期初')]
    accounts += [(p, '个人代付', None, '3月费用流水「应付帐款-' + k + '」：个人先垫付、还没报销') for k, p in PERSON22.items()]
    zj, cg, cb = [], [], []
    seq = 0

    def bank_row(**k):
        nonlocal seq
        seq += 1
        zj.append(dict(seq=seq, **k))

    # -- bank journals -> 资金台帐
    for b in src['bank']:
        cat, memo, amt_in, amt_out = b['cat'], b['memo'] or '', b['inc'], b['out']
        base = dict(date=b['date'], acct=b['acct'], memo=memo, inc=amt_in or None, out=amt_out or None,
                    note=b.get('note') or f'原科目：{cat}')
        if cat == '农行邮政往来款':
            if amt_out:      # 农行 -> 邮政 (3/9); the money came back on 3/18: 邮政 -> 农行
                bank_row(**dict(base, gl='内部转账', det='账户互转', peer='邮政', memo='农行转邮政（农行邮政往来款）'))
            else:
                bank_row(**dict(base, acct='邮政', gl='内部转账', det='账户互转', peer='农行', inc=None, out=amt_in,
                                memo='邮政转回农行（农行邮政往来款）', note='邮政 3 月表这两笔没写金额，按农行流水补'))
            continue
        if cat.startswith('应收帐款'):
            party = {'应收帐款-国光': '国光(钩边)', '应收帐款-至和': '上海至和'}.get(cat)
            party = party or ('张飞' if '张飞' in memo else '吴亿保')
            bank_row(**dict(base, gl='应收账款', det='客户货款', party=party))
        elif '工资' in cat:
            bank_row(**dict(base, gl='应付工资', det='员工工资'))
        elif cat.startswith('托运快递费'):
            bank_row(**dict(base, gl='交通费用', det='快递费用/外叫车'))
        elif cat == '财务费用':
            bank_row(**dict(base, gl='财务费用', det='银行各类收费/利息'))
        elif cat == '应交税金':
            if '社保' in memo:
                bank_row(**dict(base, gl='应交社保', det='社保个税'))
            else:
                bank_row(**dict(base, gl='应交税金', det='增值税等附加'))
        elif cat == '原材料-双龙':       # memo: 变色龙2月原材料 -> pays February's bill
            bank_row(**dict(base, gl='应付账款', det='供应商货款', party='变色龙'))
        elif cat in ('原材料', '原材料-钩', '备品配件'):
            party = '宏发纬纱' if '宏发' in memo else '兴利来经纱' if '兴利来' in memo else None
            bank_row(**dict(base, gl='生产成本', det='备品配件' if cat == '备品配件' else '原材料', party=party))
        elif cat == '装修费':
            bank_row(**dict(base, gl='管理费用', det='行政/外围费用'))
        elif cat == '维修费':
            bank_row(**dict(base, gl='车间费用', det='机器维修/配件等'))
        else:
            raise ValueError(f'unmapped bank category {cat}')

    # -- 费用流水 -> staff-paid expenses (资金台帐), supplier bills (采购入账), monthly costs (成本明细)
    skipped, bank_paid_cost = [], []
    cost = {}     # (类别, 来源) -> amount
    for f in src['flow']:
        payee, cat = f['payee'], f['cat']
        amount = f['out'] - f['inc']
        if payee.startswith('农行') or payee.startswith('邮政') or payee.startswith('现金'):
            g = CAT22.get(cat)
            if g and g[2]:                               # cost paid straight from a bank account
                cost[(g[2], '银行直接付')] = cost.get((g[2], '银行直接付'), 0) + amount
                bank_paid_cost.append(f)
            continue                                     # the payment itself is in the bank journals (or in April)
        if payee in SKIP22 or payee.startswith('其他收入'):
            skipped.append((f, SKIP22.get(payee, '其他收入（纬纱等，应收）')))
            continue
        who = payee.replace('应付帐款-', '')
        g = CAT22[cat]
        d = norm_date(f['date'], 2022, 3) or D(2022, 3, 31)
        memo = ('【钩针】' if f['side'] == '钩针应付' else '') + str(f['item'])
        if who in PERSON22:
            bank_row(date=d, acct=PERSON22[who], gl=g[0], det=g[1], memo=memo, inc=None, out=amount, voucher=f['voucher'],
                     note=f'原类别：{cat}' + (f'；{f["remark"]}' if f['remark'] else ''))
            if g[2]:
                cost[(g[2], who + '代付')] = cost.get((g[2], who + '代付'), 0) + amount
        elif who in SUPPLIER22:
            sup = SUPPLIER22[who]
            qty, price = (f['qty'], f['price']) if isinstance(f['qty'], (int, float)) and isinstance(f['price'], (int, float)) else (None, None)
            cg.append(dict(date=d, sup=sup, doc=f['voucher'], item=memo, qty=qty, price=price, amt=amount,
                           note=f'原类别：{cat}' + (f'；{f["remark"]}' if f['remark'] else '')))
            cost[(g[2], sup)] = cost.get((g[2], sup), 0) + amount
        else:
            raise ValueError(f'unmapped payee {payee}')
    for (cat, srcname), amt in sorted(cost.items()):
        cb.append(dict(month=D(2022, 3, 1), cat=cat, det=srcname, amt=round(amt, 2), src='3月费用流水',
                       note='银行直接付的同时记在资金台帐（利润表「直接付的生产成本」核对行）' if srcname == '银行直接付' else None))

    zj.sort(key=lambda x: (x['date'], x['seq']))
    parties_new = [('', '龙鑫', '供应商', '外发加工'), ('', '黄雨冰', '供应商', '外发加工'), ('', '荣晶', '供应商', '外发加工'),
                   ('', '李勇', '供应商', '外发加工'), ('', '吴亿保', '客户', None)]
    party_set = {'启诚辅料': dict(T='客户+供应商', U='外发加工'),
                 # opening balances: what was received / paid in March for February (the old books have no opening figures)
                 '国光(钩边)': dict(Z=49066.29, AD='示范期初＝3/1 收的国光货款（旧表没有期初）'),
                 '上海至和': dict(Z=15311.61, AD='示范期初＝3/31 收的至和货款（旧表没有期初）'),
                 '张飞': dict(Z=9975, AD='示范期初＝3/6 收的张飞货款 6982.5+2992.5（旧表没有期初）'),
                 '吴亿保': dict(Z=79.8, AD='示范期初＝3/7 收的钩针机货款 79.8（旧表没有期初）'),
                 '变色龙': dict(AA=19987.93, AD='示范期初＝3/18 农行付的「变色龙2月原材料」（旧表没有期初）')}
    return dict(key='2022年3月', year=2022, month=3, accounts=accounts, zj=zj, cg=cg, cb=cb, sales=src['sales'],
                parties_new=parties_new, party_set=party_set, src=src, skipped=skipped, bank_paid_cost=bank_paid_cost,
                statement='开喜', query={'B3': '贺斌代付'})


# ---------------------------------------------------------------------------- 2024年1月
OLD24 = '2024_科目表_银行帐_利润表_应付.xlsx'
PARTY24 = {'新晨': '新晨', '刘总': '刘总', '时光术': '时光术', '罗老板': '罗老板', '利兴': '嘉兴全正(利兴)', '至和': '上海至和'}
TRANSFER_TO = {'农行': '农行', '台行': '台州行', '泰隆8796': '泰隆8796'}


def read24(orig_dir):
    wb = load_workbook(os.path.join(orig_dir, OLD24), data_only=True)
    out = {'rows': [], 'open': {}, 'close': {}, 'totals': {}}
    for sheet, acct in (('台州行', '台州行'), ('农行', '农行'), ('泰隆', '泰隆8796'), ('现金', '现金8424卡')):
        ws = wb[sheet]
        out['open'][acct] = round(num(ws['H4'].value), 2)
        for r in range(5, ws.max_row + 1):
            d = ws.cell(r, 1).value
            if isinstance(d, str) and d.startswith('本月合计'):
                out['totals'][acct] = (round(num(ws.cell(r, 6).value), 2), round(num(ws.cell(r, 7).value), 2))
                out['close'][acct] = round(num(ws.cell(r, 8).value), 2)
                break
            if not isinstance(d, dt.datetime):
                continue
            out['rows'].append(dict(acct=acct, date=d.date(), voucher=ws.cell(r, 2).value, gl=ws.cell(r, 3).value,
                                    det=ws.cell(r, 4).value, memo=ws.cell(r, 5).value, inc=num(ws.cell(r, 6).value),
                                    out=num(ws.cell(r, 7).value), sheetrow=r))
    return out


def demo24(orig_dir):
    src = read24(orig_dir)
    accounts = [('台州行', '银行', src['open']['台州行'], '公帐（台州银行）；2024-01 日记账期初'),
                ('农行', '银行', src['open']['农行'], '公帐（农业银行）；2024-01 日记账期初'),
                ('泰隆8796', '银行', src['open']['泰隆8796'], '泰隆银行卡 8796；2024-01 日记账期初'),
                ('现金8424卡', '现金', src['open']['现金8424卡'], '私人银行卡 8424（现金日记账）；2024-01 期初'),
                ('微信', '微信', None, ''), ('贺斌代付', '个人代付', None, '个人先垫付、还没报销的费用'),
                ('邮政', '银行', None, '公帐（邮政银行）'), ('农商行', '银行', None, '农商行')]
    zj, seq = [], 0
    for x in src['rows']:
        gl, det, memo = x['gl'] or '', x['det'] or '', x['memo'] or ''
        row = dict(date=x['date'], acct=x['acct'], voucher=x['voucher'], memo=memo, inc=x['inc'] or None, out=x['out'] or None,
                   note=f'原科目：{gl}/{det}' if gl or det else '原表没分类')
        if gl in ('往来款*', '备用金*', '备用金'):
            if x['out']:                      # record each transfer once, on the paying account
                peer = next((v for k, v in TRANSFER_TO.items() if k in memo), None)
                if peer is None:
                    raise ValueError(f'transfer without peer: {memo}')
                row.update(gl='内部转账', det='账户互转', peer=peer)
            else:
                continue                      # the receiving side is the same transfer
        elif gl == '应收账款':
            row.update(gl='应收账款', det='客户货款', party=PARTY24[det])
        elif gl == '借款':
            row.update(gl='借款', det='借款/还款')
        elif gl == '财务费用':
            row.update(gl='财务费用', det=det)
        elif gl == '水电费用':
            row.update(gl='水电费用', det='水电费', party='国大管业')
        elif gl == '交通费用':
            row.update(gl='交通费用', det=det)
        elif gl == '成本费用':
            row.update(gl='生产成本', det='原材料' if det.startswith('原材料') else det,
                       party='环球金银丝' if '环球' in memo else None)
        elif gl == '应付工资':
            row.update(gl='应付工资', det='员工工资')
        elif gl == '其他应付*':
            row.update(gl='其他应付', det='发票往来', party='铄洸')
        elif gl == '应交税金':
            row.update(gl='应交税金', det='增值税等附加')
        elif gl == '应交社保':
            row.update(gl='应交社保', det='社保个税')
        elif gl == '/' and det == '错误往来':
            row.update(gl='错误往来', det='转账错误')
        elif not gl and '提现到贺斌' in memo:
            row.update(gl='股东往来', det='投资款/分红', note='原表没分类（日记账旁注：是个人款？）；示范暂记股东往来，请确认')
        else:
            raise ValueError(f'unmapped 2024 row {gl}/{det} {memo}')
        seq += 1
        zj.append(dict(seq=seq, **row))
    zj.sort(key=lambda x: (x['date'], x['seq']))
    parties_new = [('', '铄洸', '其他', None)]
    party_set = {'铄洸': dict(V='绍兴市铄洸服装辅料有限公司', AD='2024-01 代开票：12311.84 转进来、由贺斌转付、留 8% 984.95')}
    return dict(key='2024年1月', year=2024, month=1, accounts=accounts, zj=zj, cg=[], cb=[], sales=[],
                parties_new=parties_new, party_set=party_set, src=src, statement='新晨', query={'B4': '应付工资'})


# ============================================================================ writing a demo into the entry book
def fill(wb, demo):
    jc = wb[JC]
    for i, r in enumerate(range(ACC0, ACC1 + 1)):
        a = demo['accounts'][i] if i < len(demo['accounts']) else (None, None, None, None)
        jc[f'A{r}'], jc[f'B{r}'], jc[f'C{r}'], jc[f'E{r}'] = a
    names = {jc[f'S{r}'].value: r for r in range(PTY0, PTY1 + 1) if jc[f'S{r}'].value}
    nxt = max(names.values()) + 1
    for code, name, typ, cat in demo['parties_new']:
        if name in names:
            continue
        jc[f'R{nxt}'], jc[f'S{nxt}'], jc[f'T{nxt}'], jc[f'U{nxt}'] = code or None, name, typ, cat
        jc[f'AD{nxt}'] = f'示范新增（{demo["key"]}旧表里出现）'
        names[name] = nxt
        nxt += 1
    for name, fields in demo['party_set'].items():
        r = names[name]
        for c, v in fields.items():
            jc[f'{c}{r}'] = v
    ws = wb[ZJ]
    for i, x in enumerate(demo['zj']):
        r = R0 + i
        for c, k in zip('ABCDEFGHIJL', ('date', 'voucher', 'acct', 'gl', 'party', 'det', 'memo', 'inc', 'out', 'peer', 'note')):
            v = x.get(k)
            if v not in (None, ''):
                ws[f'{c}{r}'] = round(v, 2) if isinstance(v, float) else v
    ws = wb[XS]
    for i, s in enumerate(demo['sales']):
        r = R0 + i
        for j, v in enumerate(s):
            if v not in (None, ''):
                ws.cell(r, 1 + j, v)
    ws = wb[CG]
    for i, x in enumerate(demo['cg']):
        r = R0 + i
        for c, k in zip('ABDEFGHJ', ('date', 'sup', 'doc', 'item', 'qty', 'price', 'amt', 'note')):
            v = x.get(k)
            if v not in (None, ''):
                ws[f'{c}{r}'] = round(v, 2) if isinstance(v, float) else v
    ws = wb[CB]
    for i, x in enumerate(demo['cb']):
        r = R0 + i
        for c, k in zip('ABCDEF', ('month', 'cat', 'det', 'amt', 'src', 'note')):
            v = x.get(k)
            if v not in (None, ''):
                ws[f'{c}{r}'] = v
    jc['A1'] = f'{CO} 商标辅料 · 基础资料（录入本）【示范：{demo["key"]}实际资料】'
    return wb


def report_inputs(wb, demo):
    h = wb['首页']
    h['B4'], h['E4'] = demo['year'], demo['month']
    h['A1'] = f'{CO} 商标辅料财务帐套 · 首页（报表本）【示范：{demo["key"]}实际资料】'
    wb['往来对账单']['B3'] = demo['statement']
    for ref, v in demo['query'].items():
        wb['收支查询'][ref] = v


# ============================================================================ 示范核对 sheet (in the report book)
def check_rows(demo):
    """(项目, 旧表数字, 旧表出处, 新帐套公式, 说明) — the new figures are live formulas on the report sheets."""
    acc = lambda name, col: f"INDEX('首页'!${col}$7:${col}$30,MATCH(\"{name}\",'首页'!$A$7:$A$30,0))"
    zy = lambda name, col: f"INDEX('资金月报'!${col}$5:${col}$28,MATCH(\"{name}\",'资金月报'!$A$5:$A$28,0))"
    ys = lambda name, col: f"INDEX('应收账款'!${col}$6:${col}$405,MATCH(\"{name}\",'应收账款'!$B$6:$B$405,0))"
    yf = lambda name, col: f"INDEX('应付账款'!${col}$6:${col}$105,MATCH(\"{name}\",'应付账款'!$B$6:$B$105,0))"
    m = get_column_letter(3 + demo['month'])                  # month column on 利润表 / 费用汇总
    lr = lambda label: f"INDEX('利润表'!${m}$5:${m}$100,MATCH(\"{label}\",'利润表'!$C$5:$C$100,0))"
    fy = lambda label: f"SUMIFS('费用汇总'!${m}$5:${m}$56,'费用汇总'!$C$5:$C$56,\"{label}\")"
    rows = []
    if demo['key'] == '2024年1月':
        src = demo['src']
        rows.append(('section', '一、银行结余（旧日记账月末都标了「此处OK」＝已跟银行对过）'))
        for a in ('台州行', '农行', '泰隆8796', '现金8424卡'):
            rows.append((f'{a} 1月末余额', src['close'][a], f'2024 日记账「{a}」本月合计行', acc(a, 'B'), ''))
        rows.append(('section', '二、各账户本月收入、支出（自己账户互转两边都算，跟日记账一样）'))
        for a in ('台州行', '农行', '泰隆8796', '现金8424卡'):
            i, o = src['totals'][a]
            rows.append((f'{a} 本月收入', i, '日记账本月合计', zy(a, 'D'), ''))
            rows.append((f'{a} 本月支出', o, '日记账本月合计', zy(a, 'E'), ''))
        rows.append(('section', '三、费用（资金台帐按明细科目汇总）'))
        tot = {}
        for x in src['rows']:
            tot.setdefault((x['gl'], x['det']), [0, 0])
            tot[(x['gl'], x['det'])][0] += x['inc']; tot[(x['gl'], x['det'])][1] += x['out']
        wages = round(sum(v[1] - v[0] for k, v in tot.items() if k[0] == '应付工资'), 2)
        rows.append(('员工工资（制造费用）', wages, '日记账 应付工资 合计', fy('员工工资'), '本月发的工资（含补发以前月份的）'))
        rows.append(('水电费（制造费用）', round(sum(v[1] for k, v in tot.items() if k[0] == '水电费用'), 2), '日记账 水电费用', fy('水电费'), '付国大管业电费'))
        rows.append(('社保', round(sum(v[1] for k, v in tot.items() if k[0] == '应交社保'), 2), '日记账「社保共8773.94」', fy('社保个税'), ''))
        rows.append(('应交税金（个税、印花税、工会经费、增值税）', round(sum(v[1] for k, v in tot.items() if k[0] == '应交税金'), 2), '日记账 应交税金', fy('增值税等附加'), ''))
        rows.append(('快递费用/外叫车', round(sum(v[1] for k, v in tot.items() if k[1] == '快递费用/外叫车'), 2), '日记账 交通费用', fy('快递费用/外叫车'), ''))
        rows.append(('借款利息', round(sum(v[1] for k, v in tot.items() if k[1] == '借款利息'), 2), '日记账 财务费用', fy('借款利息'), '仲利融资利息'))
        fee = tot.get(('财务费用', '银行各类收费/利息'), [0, 0])
        rows.append(('银行各类收费/利息（净）', round(fee[1] - fee[0], 2), '日记账：手续费 4.5－铄洸 8% 984.95', fy('银行各类收费/利息'), '负数＝这一行收入大于支出（铄洸代开票留的 8%）'))
        rows.append(('section', '四、只记录（不算利润）'))
        rows.append(('客户货款收款（应收账款）', round(sum(v[0] for k, v in tot.items() if k[0] == '应收账款'), 2), '日记账 应收账款', f"INDEX('利润表'!${m}$84:${m}$91,MATCH(\"应收账款\",'利润表'!$B$84:$B$91,0))", '新晨、刘总、时光术、罗老板、利兴、至和'))
        rows.append(('仲利还款（借款）', -round(sum(v[1] for k, v in tot.items() if k[0] == '借款'), 2), '日记账 借款', f"INDEX('利润表'!${m}$84:${m}$91,MATCH(\"借款\",'利润表'!$B$84:$B$91,0))", ''))
        direct = round(sum(v[1] for k, v in tot.items() if k[0] == '成本费用'), 2)
        rows.append(('直接付的材料（成本费用）', direct, '日记账 成本费用', lr('直接付的生产成本（应已含在成本明细）'), '金银丝、中普纱线、版费、胶带、色卡；旧表没有 1 月成本明细，所以利润表成本是 0'))
    else:
        src = demo['src']
        jzd = src['jzd']
        rows.append(('section', '一、银行结余（2022-03 当月交帐单）'))
        for a in ('农行', '邮政', '现金'):
            rows.append((f'{a} 3月末余额', jzd[a][3], '当月交帐单 期末余额', acc(a, 'B'), '邮政：见下面说明' if a == '邮政' else ''))
            rows.append((f'{a} 本月收入', jzd[a][1], '当月交帐单 收入', zy(a, 'D'), '新帐套多算农行↔邮政互转 20,000（两边都算），月末余额不受影响' if a == '邮政' else ''))
            rows.append((f'{a} 本月支出', jzd[a][2], '当月交帐单 支出', zy(a, 'E'), '同上' if a == '邮政' else ''))
        rows.append(('section', '二、销售、应收（产值登记表）'))
        rows.append(('3月销售（产值）', round(src['sales_total_row'], 2), '产值应收帐 L433「总计」',
                     f"INDEX('利润表'!${m}$5:${m}$6,1)+INDEX('利润表'!${m}$5:${m}$6,2)",
                     '张飞那笔 4,860 送货单号 S220413001（4/13），新帐套按单号算到 4 月；旧表总计公式也漏了张飞那一个小计。'
                     '另有 4 行（嘉顺印刷、利兴）送货单号和生产单号两栏填反，新帐套提示「缺日期」，示范已对调（备注有写）'))
        rows.append(('产值汇总（含张飞）', round(src['sales_summary'], 2), '产值应收帐 P32「烧边、钩边机汇总」', "'应收账款'!$F$5", '全年销售（3 月＋4 月那一笔）'))
        rows.append(('需开票（含税）销售', round(src['invoice_summary'], 2), '产值应收帐 U16「需开票汇总」', f"INDEX('发票管理'!$J$5:$J$16,{demo['month']})",
                     '旧汇总把国光(钩边) 22,150 算成要开票（明细行写的是否）、另减国光纱线 148.30；新帐套按每行「是否含税」'))
        for cust, want, why in (('开喜', None, ''), ('国光(钩边)', None, '示范期初＝3/1 收的 49,066.29'), ('上海至和', None, '示范期初＝3/31 收的 15,311.61'),
                                ('张飞', None, '4 月那笔送货 4,860 还没收')):
            total = round(sum(s[11] for s in src['sales'] if s[0] == cust), 2)
            rows.append((f'应收 {cust} 期末欠款', total, '产值应收帐 该客户小计', ys(cust, 'J'), why))
        rows.append(('应收合计 期末', round(src['sales_summary'], 2), '产值汇总（3 月的收款都当作 2 月的欠款）', "'应收账款'!$J$5", ''))
        rows.append(('section', '三、应付（3月费用流水里「应付帐款-供应商」的账单）'))
        bills = {}
        for x in demo['cg']:
            bills[x['sup']] = bills.get(x['sup'], 0) + x['amt']
        for sup in ('旭鹏（原双龙）', '锦涤/良方', '邦泰', '变色龙', '龙鑫', '张立军设备', '黄雨冰'):
            rows.append((f'应付 {sup} 3月账单', round(bills[sup], 2), '3月费用流水', yf(sup, 'E'), ''))
        rows.append(('应付 变色龙 期末欠款', round(bills['变色龙'], 2), '3 月账单（2 月的 19,987.93 已于 3/18 付清）', yf('变色龙', 'H'), '示范期初应付＝3/18 付的 2 月货款'))
        rows.append(('应付合计 期末欠款', round(sum(bills.values()), 2), '3月费用流水 供应商账单合计', "'应付账款'!$H$5", f'{len(demo["cg"])} 笔账单、{len(bills)} 家供应商（东杰/小曾有一笔 2021-12-23 的，所以「本年采购」少 205）'))
        rows.append(('section', '四、成本、费用'))
        rows.append(('3月成本明细合计', round(sum(x['amt'] for x in demo['cb']), 2), '3月费用流水 原材料／辅助材料／备品配件／外发加工', lr('原材料') + '+' + lr('辅助材料') + '+' + lr('备品配件') + '+' + lr('外发加工') + '+' + lr('其他生产成本'), '含钩针机；钩针机↔邦远内部的 1,964.28、44,000 不算'))
        staff = {}
        for x in demo['zj']:
            if x['acct'].endswith('代付'):
                staff[x['acct']] = staff.get(x['acct'], 0) + (x.get('out') or 0)
        for p in ('贺斌代付', '梅雨冰代付', '王辉代付'):
            who = next(k for k, v in PERSON22.items() if v == p)
            rows.append((f'{p}（3月垫付、还没报销）', round(staff.get(p, 0), 2), f'3月费用流水「应付帐款-{who}」', '-' + acc(p, 'B'), '首页余额是负数＝公司欠他'))
        rows.append(('汽油费（贺斌、梅雨冰垫付）', round(sum(x['out'] for x in demo['zj'] if x.get('det') == '汽油费'), 2), '3月费用流水 差旅费-汽油', fy('汽油费'), ''))
        rows.append(('办公用品', round(sum(x['out'] for x in demo['zj'] if x.get('det') == '办公用品'), 2), '3月费用流水 办公用品', fy('办公用品'), ''))
        rows.append(('员工工资（3月实际发的）', round(sum(x['out'] or 0 for x in demo['zj'] if x.get('det') == '员工工资'), 2), '农行、邮政日记账（补发 10～12 月）', fy('员工工资'),
                     '3 月本身的工资 65,958.68＋18,486.20 是 4 月才发，新帐套按发的时候算'))
    return rows


def add_check_sheet(wb, demo):
    ws = wb.create_sheet('示范核对', 1)
    ws.sheet_properties.tabColor = TAB_ORANGE
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 示范核对（{demo["key"]}实际资料：旧表数字 vs 新帐套算出来的）', 'F')
    note(ws, '旧表数字是从旧表抄来的固定数（C 列写出处）；新帐套数字是公式，直接取这本报表算出来的结果。差额不是 0 的，说明栏写了原因。'
             '这两本是示范用的，正式记帐请用最新版（没有资料的那两本）。', 'F', height=40)
    heads(ws, 4, 'A', ['项目', '旧表数字', '旧表出处', '新帐套数字', '差额', '说明'])
    widths(ws, {'A': 34, 'B': 14, 'C': 34, 'D': 14, 'E': 12, 'F': 60})
    ws.freeze_panes = 'A5'
    row = 5
    for x in check_rows(demo):
        if x[0] == 'section':
            section(ws, row, x[1])
            row += 1
            continue
        label, old, where, formula, why = x
        plain(ws, row, 'A', label, wrap=True)
        inp(ws, row, 'B', old, MONEY)
        plain(ws, row, 'C', where, wrap=True)
        auto(ws, row, 'D', f'=IFERROR({formula},"取不到")', MONEY)
        auto(ws, row, 'E', f'=IFERROR(ROUND(D{row}-B{row},2),"")', MONEY)
        plain(ws, row, 'F', why, wrap=True)
        lines = max(-(-len(label) // 16), -(-len(where) // 16), -(-len(why) // 30), 1)   # ~CJK characters per line
        ws.row_dimensions[row].height = max(18, 14 * lines + 4)
        row += 1
    cf_good(ws, f'E5:E{row}', 'AND(ISNUMBER(E5),E5=0)')
    cf_bad(ws, f'E5:E{row}', 'AND(ISNUMBER(E5),E5<>0)')
    return ws


# ============================================================================ build
RECALC = '/root/.claude/skills/synced/c52b2a13-e51a-440a-a7c1-760dcc920208_f2f7d2e1-08f1-46be-9b55-d11bd18c88d0/xlsx/scripts/recalc.py'


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def build_demo(demo, outdir):
    os.makedirs(outdir, exist_ok=True)
    entry_name = f'A077-1_录入本_示范{demo["key"]}.xlsx'
    report_name = f'A077-2_报表本_示范{demo["key"]}.xlsx'
    report77.ENTRY_FILE, report77.REPORT_FILE = entry_name, report_name
    merged = os.path.join(outdir, f'_merged_{demo["key"]}.xlsx')
    wb = fill(build_entry(), demo)
    build_report(wb, ext=False)
    report_inputs(wb, demo)
    add_check_sheet(wb, demo)
    wb.save(merged)
    res = subprocess.run([sys.executable, RECALC, merged, '1500'], capture_output=True, text=True)
    info = json.loads(res.stdout)
    print(demo['key'], 'recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary'))
    src = load_workbook(merged, data_only=True)
    entry_path = os.path.join(outdir, entry_name)
    wb = fill(build_entry(), demo)
    calc_settings(wb)
    wb.save(entry_path)
    inject(entry_path, src, ENTRY_SHEETS)
    report_path = os.path.join(outdir, report_name)
    wb = Workbook(); wb.remove(wb.active)
    build_report(wb, ext=True)
    report_inputs(wb, demo)
    add_check_sheet(wb, demo)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=entry_name, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calc_settings(wb)
    wb.save(report_path)
    inject(report_path, src, report77.REPORT_SHEETS + ['示范核对'])
    report77.ENTRY_FILE, report77.REPORT_FILE = ENTRY_FILE, REPORT_FILE
    return src, entry_path, report_path


if __name__ == '__main__':
    orig_dir, outdir = sys.argv[1], sys.argv[2]
    which = sys.argv[3:] or ['2022年3月', '2024年1月']
    for key in which:
        demo = demo22(orig_dir) if key == '2022年3月' else demo24(orig_dir)
        print(key, '资金台帐', len(demo['zj']), '销售', len(demo['sales']), '采购', len(demo['cg']), '成本', len(demo['cb']))
        src, e, r = build_demo(demo, outdir)
        ws = src['示范核对']
        for row in ws.iter_rows(min_row=5, max_col=6, values_only=True):
            if row[0] is None:
                continue
            if row[1] is None and row[3] is None:
                print('  ', row[0])
            else:
                flag = 'ok ' if isinstance(row[4], (int, float)) and abs(row[4]) < 0.005 else 'DIF'
                print(f'   {flag} {row[0]}: 旧 {row[1]} 新 {row[3]} 差 {row[4]}')
