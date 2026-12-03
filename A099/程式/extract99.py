"""A099：读她 2026-12-03 传的六份原表，整理成新账套要填的东西（只适用那次上传：表名、表头、合计都有 assert）。
usage: python3 -I extract99.py <原版资料夹>     印出整理的结果和核对
  10月梦洁已登记已发货(1).xlsx（GitHub 分两卷：.xlsx.001、.xlsx.002，这里自动接回去）：各店的开单表、后台订单
  10月资金流水.xlsx：各店的平台资金流水；10月退款订单-.xlsx：各店的售后退款
  公账收支汇总.xlsx：建行、九江、东峥公账的流水和 10 月没用的账户余额；财务报表.xlsx：利润表、资产负债表、预付、应付、其他应收
  11月-员工考勤(1)(1).xl.xlsx：11 月考勤、工资明细（员工、基本工资、提成）"""
import datetime as dt
import os
import re
import shutil
import sys
import tempfile
from collections import OrderedDict, defaultdict

import openpyxl

OPEN = dt.datetime(2026, 10, 1)
BIG = '10月梦洁已登记已发货(1).xlsx'
FILES = ['10月资金流水.xlsx', '10月退款订单-.xlsx', '公账收支汇总.xlsx', '财务报表.xlsx', '11月-员工考勤(1)(1).xl.xlsx']

# 她的店铺名／表名 → 新账套的店铺（presets99.STORES 的名字）
SHEET_STORE = {'溪木开单': '溪木', '南序开单': '南序', '北栈开单': '北栈', '霖茶微开单': '霖茶微店', '木居开单': '木居', '茗轩开单': '茗轩',
               '优木坊开单': '优木坊', '霖茶抖音开单': '霖茶抖音', '清檀居开单': '清檀居', '线下开单': None}
KD_SHEETS = ['线下开单', '溪木开单', '南序开单', '北栈开单', '霖茶微开单', '木居开单', '茗轩开单', '优木坊开单', '霖茶抖音开单', '清檀居开单']
OFFLINE_STORE = {'线下': '线下', '经销商': '经销商', '补件': '线下', None: '线下', '南序': '线下'}
BACKEND = OrderedDict([('溪木后台', '溪木'), ('南序后台', '南序'), ('清檀居后台', '清檀居'), ('霖茶抖音后台', '霖茶抖音'),
                       ('北栈后台', '北栈'), ('霖茶微后台', '霖茶微店'), ('木居后台', '木居'), ('优木坊后台', '优木坊')])
FLOWS = OrderedDict([('溪木资金流水', '溪木'), ('南序资金流水', '南序'), ('茗轩资金流水', '茗轩'), ('清檀居资金流水', '清檀居'),
                     ('霖茶抖音资金流水', '霖茶抖音'), ('北栈资金流水', '北栈'), ('霖茶微信资金流水', '霖茶微店'), ('木居资金流水', '木居')])
REFUNDS = OrderedDict([('溪木', '溪木'), ('南序', '南序'), ('茗轩', '茗轩'), ('清檀居', '清檀居'), ('霖茶抖', '霖茶抖音'), ('木居', '木居'),
                       ('霖茶V', '霖茶微店')])
SALES_FIX = {'小凤': '邱小凤', '黄婷、贺银花': '黄婷', '徐艳、黄婷': '徐艳'}
ANCHOR_FIX = {'聂彦萍': '聂彦苹', '林泓妹': '林鸿妹'}
PLACEHOLDER = '工厂（待分）'


def big_path(src):
    """the order workbook: the restored file, or the two GitHub parts joined into a temp copy"""
    p = os.path.join(src, BIG)
    if os.path.exists(p):
        return p, None
    parts = [os.path.join(src, BIG + ext) for ext in ('.001', '.002')]
    assert all(os.path.exists(x) for x in parts), ('没有找到', BIG)
    tmp = tempfile.mkdtemp(prefix='a099_')
    out = os.path.join(tmp, BIG)
    with open(out, 'wb') as f:
        for x in parts:
            with open(x, 'rb') as g:
                shutil.copyfileobj(g, f)
    return out, tmp


def rows_of(wb, name):
    ws = wb[name]
    out = [list(r) for r in ws.iter_rows(values_only=True)]
    while out and all(v is None for v in out[-1]):
        out.pop()
    return out


def clean(v):
    """values to paste: Excel error strings left by her VLOOKUPs become empty"""
    if isinstance(v, str) and v.strip() in ('#N/A', '#REF!', '#VALUE!', '#DIV/0!', '#NAME?'):
        return None
    return v


def serial(v):
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, (int, float)) and 40000 < v < 60000:
        return dt.datetime(1899, 12, 30) + dt.timedelta(days=int(v))
    return None


def txt_time(v):
    """datetime cells or text '2026-10-31 18:39:25' / '2026/10/20 17:22'"""
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, str):
        s = v.strip().replace('/', '-')
        for f in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M', '%Y-%m-%d'):
            try:
                return dt.datetime.strptime(s, f)
            except ValueError:
                pass
    return None


def okey(v):
    if v is None:
        return ''
    s = str(v).strip().replace("'", '').replace('`', '').replace(' ', '')
    if s.endswith('.0') and s[:-2].isdigit():
        s = s[:-2]
    return s


def num(v):
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.replace(',', '').replace('¥', '').replace('￥', '').strip()
        try:
            return float(s)
        except ValueError:
            return None
    return None


NOTE_DATE = [(re.compile(r'(\d{1,2})月(\d{1,2})[号日]'), lambda m: (int(m.group(1)), int(m.group(2)))),
             (re.compile(r'(\d{1,2})\.(\d{1,2})[号日]?的?单'), lambda m: (int(m.group(1)), int(m.group(2)))),
             (re.compile(r'(\d{1,2})月的单'), lambda m: (int(m.group(1)), 1))]


def note_date(note):
    """'9月24号单' '9.28号单' '6月6号的订单' '8月的单' → a 2026 date (only months up to October)"""
    if not isinstance(note, str):
        return None
    for pat, fn in NOTE_DATE:
        m = pat.search(note)
        if m:
            mo, d = fn(m)
            if 1 <= mo <= 10 and 1 <= d <= 31:
                try:
                    return dt.datetime(2026, mo, d)
                except ValueError:
                    return None
    return None


# ===================================================================== 后台订单
def backend(B):
    """per store: the pasted block (header + rows) and an index 订单号 → (下单时间, 发货时间, 金额, 状态)"""
    blocks, idx = [], {}
    for sheet, store in BACKEND.items():
        rows = B[sheet]
        head = [str(h).strip() if h is not None else '' for h in rows[0]]
        pos = {h: i for i, h in reversed(list(enumerate(head))) if h}
        k_ono = next(h for h in ('主订单编号', '订单号', '订单编号') if h in pos)
        k_time = next(h for h in ('订单提交时间', '订单下单时间', '订单创建时间') if h in pos)
        k_ship = next((h for h in ('发货时间', '订单发货时间') if h in pos), None)
        k_stat = '订单状态'
        data = [r for r in rows[1:] if any(v is not None for v in r)]
        blocks.append((store, [[clean(v) for v in rows[0]]] + [[clean(v) for v in r] for r in data]))
        for r in data:
            o = okey(r[pos[k_ono]])
            if not o:
                continue
            if '商品单价' in pos:
                amt = (num(r[pos['商品单价']]) or 0) * (num(r[pos['商品数量']]) or 1)
            elif '商品总价' in pos:
                amt = num(r[pos['商品总价']]) or 0
            else:
                amt = num(r[pos['买家应付货款']]) or 0
            stat = str(r[pos[k_stat]] or '')
            bad = any(w in stat for w in ('关闭', '取消', '待付款', '未付款', '待支付'))
            e = idx.setdefault(o, dict(store=store, time=txt_time(r[pos[k_time]]), ship=None, amt=0.0, ok_amt=0.0, stat=stat))
            e['amt'] += amt
            if not bad:
                e['ok_amt'] += amt
                e['stat'] = stat
            sh = txt_time(r[pos[k_ship]]) if k_ship else None
            if sh and (e['ship'] is None or sh > e['ship']):
                e['ship'] = sh
    return blocks, idx


# ===================================================================== 开单
def orders(B, bk, refunds_ok):
    """one row per order; extra rows (only an order number and 后台金额) become 订单号2／3 of the order above"""
    out, notes, dropped = [], [], []
    seen = {}
    for sheet in KD_SHEETS:
        rows = B[sheet]
        head = [str(h).strip() if h is not None else None for h in rows[0]]
        pos = {}
        for i, h in enumerate(head):
            if h and h not in pos:
                pos[h] = i
        get = lambda r, k: r[pos[k]] if k in pos and pos[k] < len(r) else None
        last = None
        for rn, r in enumerate(rows[1:], 2):
            if all(v is None for v in r) or get(r, '客户姓名') == '客户姓名':
                continue
            cust, amt0 = get(r, '客户简称'), get(r, '成交金额')
            ono = okey(get(r, '订单号'))
            if cust is None and amt0 is None and get(r, '客户姓名') is None:
                if sheet == '线下开单' and last is None and amt0 is None and ono == '':
                    continue
                if not ono:
                    assert isinstance(amt0, (int, float)) or amt0 is None, (sheet, rn)
                    if isinstance(get(r, '成交金额'), (int, float)) and sheet == '线下开单':
                        continue
                    dropped.append((sheet, rn, '空行'))
                    continue
                if last is None or last['src'][0] != sheet:
                    dropped.append((sheet, rn, f'订单号 {ono} 上面没有开单'))
                    continue
                if last.get('offline_dup'):
                    dropped.append((sheet, rn, f'订单号 {ono}（线下补款那一单的平台订单，南序开单已经有）'))
                    continue
                slot = 'ono2' if not last.get('ono2') else 'ono3'
                assert not last.get('ono3'), (sheet, rn, '一单超过 3 个平台订单')
                last[slot] = ono
                last['extra_bk'].append((ono, get(r, '后台金额')))
                continue
            if sheet == '线下开单' and cust is None and get(r, '客户姓名') is None and isinstance(amt0, (int, float)) and amt0 > 100000:
                continue                                    # 合计行 794960
            store = SHEET_STORE[sheet] or OFFLINE_STORE.get(get(r, '店铺名'), '线下')
            o = dict(src=(sheet, rn), store=store, cust=cust, info=get(r, '客户姓名'), goods=get(r, '配置'), amt=None, ono='', ono2='',
                     ono3='', sales=None, anchor=None, kind=None, ship=None, ecost=None, note=None, cancel=None, extra_bk=[], comments=[],
                     date=None, maker=PLACEHOLDER)
            her_store = get(r, '店铺名')
            # 备注：「备注」栏（有的表有两栏）和表头右边没有名字的栏（她写 9月20号的单、退货…）
            extra = [r[i] for i in range(len(r)) if (i >= len(head) or head[i] in (None, '备注')) and r[i] not in (None, '')]
            extra = [str(v).strip() for v in extra if str(v).strip() not in ('1个订单',) and not str(v).startswith('=')]
            note = '；'.join(dict.fromkeys(extra)) or None
            notes_ = [note] if note else []
            if isinstance(amt0, (int, float)):
                o['amt'] = float(amt0)
            elif isinstance(amt0, str):
                m = re.findall(r'实收\s*(\d+(?:\.\d+)?)', amt0)
                first = re.match(r'\s*(\d+(?:\.\d+)?)', amt0)
                o['amt'] = float(m[-1]) if m else (float(first.group(1)) if first else None)
                o['comments'].append(f'原表成交金额：{amt0}')
            if store in ('线下', '经销商'):
                if ono and not ono.isdigit():
                    notes_.append(f'原表订单号栏：{get(r, "订单号")}')
                    ono = ''
                if ono:
                    o['offline_dup'] = True
                    o['comments'].append(f'原表订单号 {ono}（平台订单，在{"南序" if her_store == "南序" else "店铺"}开单表也有一行）：'
                                         '这一行当作线下另外收的钱，订单号不填')
                    notes_.append(f'线下补款（平台订单{ono}）')
                    ono = ''
            o['ono'] = ono
            if her_store == '补件':
                notes_.append('补件')
            if her_store != o['store'] and her_store not in (None, '补件') and SHEET_STORE[sheet] is None:
                o['comments'].append(f'原表店铺名：{her_store}')
            sales = get(r, '销售员')
            if sales in SALES_FIX:
                if '、' in str(sales):
                    o['comments'].append(f'原表销售员：{sales}（业绩先算第一个人）')
                sales = SALES_FIX[sales]
            o['sales'] = sales
            anchor = get(r, '主播')
            o['anchor'] = ANCHOR_FIX.get(anchor, anchor)
            if get(r, '经销商') == '√' and store != '经销商':
                o['kind'] = '经销商'
            ship = serial(get(r, '发货日期'))
            o['ship'] = ship
            cost = get(r, '成 本')
            if isinstance(cost, (int, float)):
                o['ecost'] = float(cost)
            elif cost not in (None, ''):
                notes_.append(f'成本栏：{cost}')
            o['note'] = '；'.join(notes_) or None
            # 开单日期：后台的下单时间 → 备注里的日期 → 发货日期 → 10月31日
            b = bk.get(ono) if ono else None
            if b and b['time']:
                o['date'] = dt.datetime(b['time'].year, b['time'].month, b['time'].day)
                o['date_src'] = '后台下单时间'
            elif note_date(note):
                o['date'] = note_date(note)
                o['date_src'] = f'备注「{note}」'
            elif ship:
                o['date'] = ship
                o['date_src'] = '发货日期（原表没有开单日期）'
            else:
                o['date'] = dt.datetime(2026, 10, 31)
                o['date_src'] = '原表没有开单日期，也没有发货日期，先填 10 月 31 日'
            if ship is None and b and b['ship'] and b['ship'] >= OPEN:
                o['ship'] = dt.datetime(b['ship'].year, b['ship'].month, b['ship'].day)
                o['comments'].append(f'原表没有发货日期，按后台的发货时间 {b["ship"]:%Y-%m-%d %H:%M}')
            if o['amt'] == 0 and isinstance(note, str) and ('退货' in note or '退款' in note):
                if o['ship'] is None:
                    o['cancel'] = '撤单'
                    o['comments'].append('原表成交金额 0（退货），没有发货：填撤单')
                elif ono and ono in refunds_ok and b and b['amt'] > 0:
                    o['amt'] = b['amt']
                    o['comments'].append(f'原表成交金额 0（退货）：按后台金额 {b["amt"]:g} 填，平台退款自动扣回')
                else:
                    o['comments'].append('原表成交金额 0（退货、已发货）：成本照算；货退回工厂的话，对账成本填 0')
            if o['store'] in ('线下', '经销商') and o['amt'] == 0 and o['ship'] is None:
                o['comments'].append('成交金额 0、没有发货日期（补发？）：算未发货，发了要填发货日期')
            if ono:
                if ono in seen:
                    dropped.append((sheet, rn, f'订单号 {ono} 重复（{seen[ono]} 已经有）'))
                    continue
                seen[ono] = f'{sheet}第{rn}行'
            out.append(o)
            last = o
    for o in out:
        for k in ('ono2', 'ono3'):
            if o[k]:
                seen.setdefault(o[k], f'{o["src"][0]}第{o["src"][1]}行')
    return out, dropped


# ===================================================================== 平台流水、退款（整张贴）
def flows(wbf):
    blocks, info = [], {}
    for sheet, store in FLOWS.items():
        rows = rows_of(wbf, sheet)
        head = [str(h).strip() if h is not None else '' for h in rows[0]]
        tcol = next(i for i, h in enumerate(head) if h in ('动账时间', '记账时间'))
        data = [r for r in rows[1:] if txt_time(r[tcol])]
        skipped = len([r for r in rows[1:] if any(v is not None for v in r)]) - len(data)
        blocks.append((store, [[clean(v) for v in rows[0]]] + [[clean(v) for v in r] for r in data]))
        # 钱包期初：有余额栏的按最早一笔倒推
        bcol = next((i for i, h in enumerate(head) if h in ('账户余额', '账户余额(元)')), None)
        acol = next(i for i, h in enumerate(head) if h in ('动账金额', '收支金额', '动账金额(元)'))
        dcol = next(i for i, h in enumerate(head) if h in ('动账方向', '收支类型', '账户方向'))
        opening = None
        if bcol is not None:
            first = min(data, key=lambda r: txt_time(r[tcol]))
            a = abs(num(first[acol]) or 0)
            sign = 1 if any(w in str(first[dcol]) for w in ('入', '收')) else -1
            opening = round(num(first[bcol]) - sign * a, 2)
            last = max(data, key=lambda r: txt_time(r[tcol]))
            closing = num(last[bcol])
        else:
            closing = None
        tmin = min(txt_time(r[tcol]) for r in data)
        tmax = max(txt_time(r[tcol]) for r in data)
        info[store] = dict(rows=len(data), skipped=skipped, opening=opening, closing=closing, tmin=tmin, tmax=tmax)
    return blocks, info


def refunds(wbr):
    blocks, ok = [], {}
    for sheet, store in REFUNDS.items():
        rows = rows_of(wbr, sheet)
        head = [str(h).strip() if h is not None else '' for h in rows[0]]
        data = [r for r in rows[1:] if any(v is not None for v in r)]
        blocks.append((store, [[clean(v) for v in rows[0]]] + [[clean(v) for v in r] for r in data]))
        ocol = next(i for i, h in enumerate(head) if h in ('订单号', '订单编号'))
        scol = next(i for i, h in enumerate(head) if h in ('售后状态', '退款状态'))
        for r in data:
            if '退款成功' in str(r[scol] or ''):
                ok[okey(r[ocol])] = store
    return blocks, ok


# ===================================================================== 资金台帐（公账流水）
def classify(memo, inc):
    """她的「交易摘要」前缀（销售费用-、成本费用-…）和关键词 → (收支类别, 往来单位／员工)"""
    pre, _, rest = memo.partition('-')
    if pre.startswith('10月收入'):
        return '销售收款', None
    if pre.startswith('退回充值费'):
        return '推广充值', None
    if pre == '销售费用':
        if '工资' in rest and '预支' not in rest:
            return '发工资', None
        if '好评' in rest:
            return '其他销售费用', None
        if any(k in rest for k in ('奖励', '提成')):
            return '奖励提成（工资外）', None
        if '话费' in rest:
            return '话费办公', None
        if '招聘' in rest:
            return '其他管理费用', None
        if any(k in rest for k in ('充值', '千川', '本地推')):
            return '推广充值', None
        if any(k in rest for k in ('运费', '快递', '物流', '货拉拉', '送装', '搬楼', '搬运', '安装', '提货', '过路')):
            return '运费', None
        if any(k in rest for k in ('桌旗', '画册', '茶盘', '煮茶', '烧水壶', '纸巾')):
            return '物料包装', None
        return '其他销售费用', None
    if pre == '成本费用':
        if '尚真' in rest:
            return '付工厂货款', '尚真'
        if '补件' in rest or rest.startswith(('张翠翠补', '郭飚补')):
            return '补件配件', None
        return '现付货款（零星采购）', None
    if pre == '售后费用':
        if any(k in rest for k in ('退回定金', '定金退回', '转公账', '退款给客户', '赵先生退回')):
            return '退客户款', None
        return '售后费用', None
    if pre == '管理费用':
        if '油' in rest:
            return '车辆油费', None
        if '话费' in rest:
            return '话费办公', None
        if '电费' in rest:
            return '水电费', None
        return '其他管理费用', None
    if pre == '应收账款':
        if '预支' in rest:
            return '预支工资', '赖兴国'
        if '黄总' in rest:
            return '老板个人开支', '黄总'
    if pre == '应交税费':
        return '税费', None
    raise AssertionError(('认不得的摘要', memo))


def bank(wbb):
    """建行、九江、东峥的流水 → 资金台帐行；开账那天的余额"""
    out, opening = [], {}
    for sheet, acct in (('建行', '建行'), ('九江', '九江银行'), ('东峥公账户', '东峥公账')):
        ws = wbb[sheet]
        for r in range(3, ws.max_row + 1):
            d, memo, inc, out_, bal, vou = [ws.cell(r, c).value for c in range(1, 7)]
            memo = (memo or '').strip()
            if memo in ('期初余额',):
                continue
            if memo == '卡内余额':
                opening[acct] = bal
                continue
            if inc is None and out_ is None:
                continue
            day = serial(d)
            if acct == '东峥公账' and day and day < OPEN:          # 9 月 22 日收王琴 4580：开账以前，算进期初
                opening[acct] = round(opening[acct] + (inc or 0) - (out_ or 0), 2)
                continue
            if acct == '东峥公账':
                cat, party = '销售收款', None
            else:
                cat, party = classify(memo, inc)
            note = vou if isinstance(vou, str) else None
            row = dict(src=(sheet, r), date=day, acct=acct, memo=memo, inc=inc, out=out_, cat=cat, party=party, note=note, bal=bal)
            if acct == '建行' and memo.startswith('销售费用-彭显明运费680。充值付费'):
                # 一笔 34533.8 里有南序保证金 10000（凭证栏写的）、运费 680，剩下的算充值
                base = dict(row)
                out.append(dict(base, out=680, cat='运费', memo=memo + '（拆：运费 680）'))
                out.append(dict(base, out=10000, cat='押金保证金', party='平台保证金', memo=memo + '（拆：南序保证金 10000）', bal=None))
                out.append(dict(base, out=round(out_ - 10680, 2), cat='推广充值', memo=memo + '（拆：其余算充值）', bal=bal))
                continue
            out.append(row)
    return out, opening


def unused_accounts(wbb):
    ws = wbb['10月未使用银行余额']
    names = {'银座银行': '银座银行', '农行': '农行', '工商': '工商银行', '优木坊支付宝余额': '优木坊支付宝'}
    return {names[ws.cell(r, 1).value]: ws.cell(r, 2).value for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value in names}


# ===================================================================== 员工、考勤、工资（11 月）
def staff(wbk):
    ws = wbk['员工考勤统计表']
    att = []
    for r in range(5, ws.max_row + 1):
        name = ws.cell(r, 3).value
        if not name:
            continue
        marks = {d: ws.cell(r, 3 + d).value for d in range(1, 32)}
        att.append(dict(name=name.strip(), dept=ws.cell(r, 2).value, marks=marks, rest=ws.cell(r, 42).value))
    wz = wbk['工资明细']
    pay = []
    for r in range(5, wz.max_row + 1):
        name = wz.cell(r, 3).value
        if not name or name == '合计':
            continue
        v = {k: wz.cell(r, c).value for k, c in (('dept', 2), ('days', 4), ('rest', 5), ('att', 6), ('rested', 7), ('unrest', 8),
                                                   ('leave', 9), ('j', 10), ('k', 11), ('base', 12), ('m', 13), ('n', 14), ('o', 15),
                                                   ('p', 16), ('q', 17), ('z', 26), ('ot', 27), ('fullb', 28), ('gross', 29),
                                                   ('adv', 30), ('late', 31), ('lv', 32), ('over', 33), ('net', 35))}
        v['name'] = name.strip()
        pay.append(v)
    return att, pay


def load(src):
    path, tmp = big_path(src)
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        B = {ws.title: rows_of(wb, ws.title) for ws in wb.worksheets}
        wb.close()
    finally:
        if tmp:
            shutil.rmtree(tmp, ignore_errors=True)
    wbf = openpyxl.load_workbook(os.path.join(src, FILES[0]), read_only=True, data_only=True)
    wbr = openpyxl.load_workbook(os.path.join(src, FILES[1]), read_only=True, data_only=True)
    wbb = openpyxl.load_workbook(os.path.join(src, FILES[2]), data_only=True)
    wbk = openpyxl.load_workbook(os.path.join(src, FILES[4]), data_only=True)
    X = {}
    X['dd_blocks'], bk = backend(B)
    X['tk_blocks'], rf_ok = refunds(wbr)
    X['orders'], X['dropped'] = orders(B, bk, rf_ok)
    X['ls_blocks'], X['flow_info'] = flows(wbf)
    X['zj'], X['bank_open'] = bank(wbb)
    X['unused'] = unused_accounts(wbb)
    X['att'], X['pay'] = staff(wbk)
    X['bk'] = bk
    X['her_rev'] = {B['汇总1'][i][0]: B['汇总1'][i][1] for i in range(2, 12)}
    return X


def summary(X):
    o = X['orders']
    print('开单', len(o), '行；拆单', sum(1 for x in o if x['ono2']), '个有订单号2，', sum(1 for x in o if x['ono3']), '个有订单号3')
    by = defaultdict(lambda: [0, 0.0, 0, 0.0])
    for x in o:
        b = by[x['store']]
        b[0] += 1
        b[1] += x['amt'] or 0
        if x['ship'] and not x['cancel']:
            b[2] += 1
            b[3] += x['amt'] or 0
    for k, v in by.items():
        print(f'  {k}: {v[0]} 单 {v[1]:,.2f}；发货 {v[2]} 单 {v[3]:,.2f}')
    print('  没发货', sum(1 for x in o if not x['ship']), '单；撤单', sum(1 for x in o if x['cancel']), '单；开单日期来源',
          dict(__import__('collections').Counter(x['date_src'].split('（')[0].split('「')[0] for x in o)))
    print('丢掉的行', X['dropped'])
    print('后台', [(s, len(r) - 1) for s, r in X['dd_blocks']])
    print('流水', {k: (v['rows'], v['skipped'], v['opening'], v['closing'], f"{v['tmin']:%m-%d}~{v['tmax']:%m-%d}") for k, v in X['flow_info'].items()})
    print('退款', [(s, len(r) - 1) for s, r in X['tk_blocks']])
    z = X['zj']
    print('资金台帐', len(z), '行', {a: round(sum((r['inc'] or 0) - (r['out'] or 0) for r in z if r['acct'] == a), 2) for a in ('建行', '九江银行', '东峥公账')})
    cats = defaultdict(float)
    for r in z:
        cats[r['cat']] += (r['inc'] or 0) - (r['out'] or 0)
    print('  按类别', {k: round(v, 2) for k, v in cats.items()})
    print('  开账余额', X['bank_open'], X['unused'])
    print('考勤', len(X['att']), '人；工资明细', len(X['pay']), '人')


if __name__ == '__main__':
    summary(load(sys.argv[1]))
