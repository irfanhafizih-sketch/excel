"""Move the client's 2026 日报明细 into the A081 entry book.
Her upload (A081/原版/A081_现有表格.xlsx) links to 2026新疆金兆进销存汇总.xlsx; the linked 日报明细 is cached in the upload
(externalLink, header on row 9), so it is read from there.
  - a 采购 row and a 销售 row of the same truck on the same day with the same 原发数量 → one 直发 row (her 日报 keeps the two halves);
  - other rows with tons → 采购 / 销售 (in and out of 新疆金兆's stock);
  - rows without tons: 粉碎机 → 固定资产, 破碎费 / 铲车租金 charged to 内蒙古鑫坤 → 费用登记 (收入), legal fees, guarantee and insurance
    → 费用登记 (费用); 2025 carry-overs, the 定金 and rows with 0 amount are listed in NOTES (not moved).
Weights, prices, 含税, freight (price, tons, 补助, 信息费, 装卸费, 其他扣奖, 扣款, 抹零, 承运人, 司机) are copied as they are; her 扣款金额 goes
to 亏吨扣款 so the freight is exactly hers."""
import datetime as dt
import re
import zipfile
from xml.etree import ElementTree as ET
from decimal import Decimal, ROUND_HALF_UP
from layout81 import *

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
CO1 = '新疆金兆'
XK = '内蒙古鑫坤能源有限公司'
CARRIER = {'个人': '个人司机'}
NOTES = []


def rd(x, n=2):
    return float(Decimal(repr(x)).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP)) if x >= 0 else -rd(-x, n)


def read_daily(path):
    """rows of the cached 日报明细 (the external link whose cached sheet has 单号 / 业务类型 on row 9)"""
    z = zipfile.ZipFile(path)
    for name in sorted(n for n in z.namelist() if re.match(r'xl/externalLinks/externalLink\d+\.xml$', n)):
        root = ET.fromstring(z.read(name))
        names = [e.get('val') for e in root.iter(NS + 'sheetName')]
        for sd in root.iter(NS + 'sheetData'):
            if names[int(sd.get('sheetId'))].strip() != '日报明细':
                continue
            cells = {}
            for r in sd.findall(NS + 'row'):
                for c in r.findall(NS + 'cell'):
                    v = c.find(NS + 'v')
                    if v is None or v.text is None:
                        continue
                    ref = c.get('r')
                    m = re.match(r'([A-Z]+)(\d+)$', ref)
                    val = v.text
                    if c.get('t') not in ('str', 's', 'e'):
                        try:
                            val = float(val)
                            val = int(val) if val.is_integer() else val
                        except ValueError:
                            pass
                    cells.setdefault(int(m.group(2)), {})[m.group(1)] = val
            head = cells.get(9, {})
            if '单号' not in head.values() or '业务类型' not in head.values():
                continue
            out = []
            for rr in sorted(cells):
                if rr <= 9:
                    continue
                d = {head[c]: v for c, v in cells[rr].items() if c in head}
                d['_row'] = rr
                out.append(d)
            return out
    raise SystemExit('上传的文件里找不到日报明细的缓存（外部链接）')


def num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def pos(v):
    return v if num(v) and v > 0 else None


def clean(s):
    return str(s).strip().replace('*', '×') if s is not None else None


def date_of(r):
    try:
        return dt.date(int(r['发货年']), int(r['发货月']), int(r['发货日']))
    except (KeyError, TypeError, ValueError):
        return None


def no_of(r):
    v = r.get('单号')
    return str(int(v)) if num(v) else (str(v).strip() if v else None)


def is_coal(r):
    return num(r.get('原发数量')) and r['原发数量'] > 0 and r.get('煤种') not in (None, '')


def freight(src):
    """freight columns of one row of her 日报 (empty when there is no 运费单价)"""
    if not num(src.get('运费单价')) or not src['运费单价']:
        return {}
    car = clean(src.get('承运人'))
    return dict(car=CARRIER.get(car, car), driver=clean(src.get('姓名')), fp=src['运费单价'], fq=pos(src.get('运费结算数量')),
                fbonus=src.get('司机补助') or None, finfo=src.get('信息费') or None, fload=src.get('装卸费') or None,
                fother=src.get('其他扣奖') or None, fdin=rd(src.get('扣款金额') or 0), fround=round_rule(src))


def round_rule(src):
    """是＝抹到十元；她没勾抹零、最终结算运费却抹掉了角分的＝元"""
    if src.get('是否抹零结算') == '是':
        return '是'
    raw, fin = src.get('不抹零运费'), src.get('最终结算运费')
    if num(raw) and num(fin) and abs(fin - raw) > 1e-9 and abs(fin - int(raw)) < 1e-9:
        return '元'
    return '否'


def weights(src, side):
    g, t, n = ('原发毛重', '原发皮重', '原发数量') if side == 1 else ('到场毛重', '到场皮重', '到场数量')
    return {f'g{side}': pos(src.get(g)), f't{side}': pos(src.get(t)), f'n{side}': pos(src.get(n))}


def tax_flag(src):
    return '不含税' if src.get('货物是否含税') == '不含税' else None


def note_of(*rows):
    parts = [str(r.get('备注')).strip() for r in rows if r.get('备注') not in (None, '')]
    return '；'.join(parts) or None


def convert(rows):
    """→ (日报 rows, 固定资产 rows, 费用登记 rows, new 往来单位 (name, kind, note)) and NOTES"""
    NOTES.clear()
    rows = [r for r in rows if r.get('业务类型') in ('采购', '销售') and not ('测试' in str(r.get('单号'))
                                                                        or '勿删' in str(r.get('单号')))]
    coal = [r for r in rows if is_coal(r) and date_of(r)]
    other = [r for r in rows if r not in coal]
    groups = {}
    for r in coal:
        groups.setdefault((date_of(r), clean(r.get('车号')), r['原发数量']), []).append(r)
    rb = []
    for key, g in groups.items():
        types = sorted(x['业务类型'] for x in g)
        if types == ['采购', '销售'] and clean(g[0]['煤种']) == clean(g[1]['煤种']):
            b = next(x for x in g if x['业务类型'] == '采购')
            s = next(x for x in g if x['业务类型'] == '销售')
            d = dict(date=date_of(b), no=no_of(b), type='直发', co=None, coal=clean(b['煤种']), sup=clean(b['客户名称（全称）']),
                     cus=clean(s['客户名称（全称）']), truck=clean(b.get('车号')), src=clean(b.get('装货地')),
                     dst=clean(s.get('卸货地') or b.get('卸货地')), bq=pos(b.get('采/销结算数量')), bp=b.get('采/销单价'), btax=tax_flag(b),
                     sq=pos(s.get('采/销结算数量')), sp=s.get('采/销单价'), stax=tax_flag(s),
                     note='；'.join(x for x in (f'销售单号 {no_of(s)}', note_of(b, s)) if x))
            d.update(weights(b, 1))
            d.update(weights(s, 2) if pos(s.get('到场数量')) else weights(b, 2))
            d.update(freight(b) or freight(s))
            d['_her'] = (b, s)
            rb.append(d)
        else:
            for x in g:
                t = x['业务类型']
                d = dict(date=date_of(x), no=no_of(x), type=t, co=None, coal=clean(x['煤种']), truck=clean(x.get('车号')),
                         src=clean(x.get('装货地')), dst=clean(x.get('卸货地')), note=note_of(x))
                d['sup' if t == '采购' else 'cus'] = clean(x['客户名称（全称）'])
                if t == '采购':
                    d.update(bq=pos(x.get('采/销结算数量')), bp=x.get('采/销单价'), btax=tax_flag(x))
                else:
                    d.update(sq=pos(x.get('采/销结算数量')), sp=x.get('采/销单价'), stax=tax_flag(x))
                d.update(weights(x, 1))
                d.update(weights(x, 2))
                d.update(freight(x))
                d['_her'] = (x,) if t == '采购' else (None, x)
                rb.append(d)
    rb.sort(key=lambda d: (d['date'], d['no'] or ''))
    gd, fy, parties = [], [], []
    for r in other:
        amt = r.get('最终结算金额') if num(r.get('最终结算金额')) else 0
        name = clean(r.get('客户名称（全称）'))
        item = clean(r.get('煤种')) or ''
        d = date_of(r)
        tag = f'日报 {no_of(r)}'
        if not amt:
            NOTES.append(f'{tag}（{r["业务类型"]}，{name}，{item or "没有煤种"}）：没有吨数、金额是 0，没搬（看起来是先占位的单价）')
        elif '粉碎机' in item:
            cost = rd(amt / 1.13)
            gd.append(dict(no='GD-001', co=CO1, name='粉碎机', kind='加工设备', use='加工', buy=d, cost=cost, vat=rd(amt - cost), salv=0.05,
                           months=60, vendor=name, note=f'{tag}：含税 {amt:,.2f}；按专票 13% 拆了进项税，没有专票的请把原值改成含税价、进项税清空；'
                                                       '残值率、折旧月数按实际改'))
        elif r['业务类型'] == '销售' and name == XK and item in ('破碎费', '柳工装载机铲车'):
            net = rd(amt / 1.13)
            q, p = r.get('采/销结算数量'), r.get('采/销单价')
            fy.append(dict(date=d, co=CO1, cat='破碎加工收入' if item == '破碎费' else '铲车收入', party=name,
                           memo=f'{item} {q:g}×{p:g}' if num(q) and num(p) else item, amt=net, tax=rd(amt - net), ref=no_of(r),
                           note=f'{tag}：含税 {amt:,.2f}，按 13% 拆税'))
        elif r['业务类型'] == '采购' and d and any(k in item for k in ('律师', '诉讼', '担保', '保费', '代理费')):
            fy.append(dict(date=d, co=CO1, cat='保险费' if '保费' in item else '诉讼律师费', party=name, memo=item, amt=amt, tax=None,
                           ref=no_of(r), note=f'{tag}：{clean(r.get("装货地")) or ""}'))
            if name not in parties:
                parties.append(name)
        else:
            NOTES.append(f'{tag}（{r["业务类型"]}，{name}，{item or "没有煤种"}，金额 {amt:,.2f}，日期 {d or "没有"}）：不是一车煤，没搬，请看是不是期初往来或资金台帐的')
    return rb, gd, fy, parties


def check(rb):
    """our formulas vs her amounts: 采购、销售价税合计（最终结算金额）、司机运费 per month"""
    from collections import defaultdict
    tot = defaultdict(lambda: [0.0] * 6)
    for d in rb:
        b = d['_her'][0]
        s = d['_her'][1] if len(d['_her']) > 1 else None
        ym = d['date'].year * 100 + d['date'].month
        bq = d.get('bq') or d.get('n1') or 0
        sq = d.get('sq') or (d.get('n2') or d.get('n1') or 0)
        if b is not None:
            tot[ym][0] += b.get('最终结算金额') or 0
            tot[ym][1] += rd(bq * (d.get('bp') or 0))
        if s is not None:
            tot[ym][2] += s.get('最终结算金额') or 0
            tot[ym][3] += rd(sq * (d.get('sp') or 0))
        src = b if b is not None and num(b.get('运费单价')) and b.get('运费单价') else s
        if src is not None and num(src.get('运费单价')) and src.get('运费单价'):
            tot[ym][4] += src.get('最终结算运费') or 0
    return dict(tot)


def fill(wb, path):
    """write her data into a freshly built entry book (presets already there); returns (rows moved, notes)"""
    rows = read_daily(path)
    rb, gd, fy, parties = convert(rows)
    jc = wb[JC]
    jc[f'B{SET["open"]}'] = dt.date(2026, 1, 1)
    ws = wb[RB]
    for i, d in enumerate(rb):
        for k in RB_INPUT:
            v = d.get(k)
            if v is not None and v != '':
                ws[f'{RBc[k]}{R0 + i}'] = v
    for i, d in enumerate(gd):
        for k in GD_INPUT:
            if d.get(k) is not None:
                wb[GD][f'{GDc[k]}{R0 + i}'] = d[k]
    for i, d in enumerate(fy):
        for k in FY_INPUT:
            if d.get(k) is not None:
                wb[FY][f'{FYc[k]}{R0 + i}'] = d[k]
    wl = wb[WL]
    have = {wl[f'A{r}'].value for r in range(R0, WL1 + 1) if wl[f'A{r}'].value}
    free = next(r for r in range(R0, WL1 + 1) if not wl[f'A{r}'].value)
    for name in parties:
        if name not in have:
            wl[f'A{free}'] = name
            wl[f'B{free}'] = '其他'
            wl[f'K{free}'] = '日报里的' + ('（跟甘肃梓钦律师事务所只差一个字，是不是同一家？）' if '梓钊' in name else '')
            free += 1
            have.add(name)
    for d in rb:
        for k, kind in (('sup', '供应商'), ('cus', '客户'), ('car', '承运商')):
            name = d.get(k)
            if name and name not in have:
                wl[f'A{free}'] = name
                wl[f'B{free}'] = kind
                wl[f'K{free}'] = '日报里的（新加的）'
                free += 1
                have.add(name)
    mz = wb[MZ]
    coals = {mz[f'A{r}'].value for r in range(R0, MZ1 + 1) if mz[f'A{r}'].value}
    free = next(r for r in range(R0, MZ1 + 1) if not mz[f'A{r}'].value)
    for d in rb:
        if d['coal'] not in coals:
            mz[f'A{free}'] = d['coal']
            mz[f'J{free}'] = '日报里的（新加的）：类别、大卡请补'
            free += 1
            coals.add(d['coal'])
    return rb, gd, fy, check(rb)
