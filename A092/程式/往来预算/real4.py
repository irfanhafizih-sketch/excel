"""把用户 2026-12 的真资料（12 份部门档＋她们手工整理的滚动预算）搬进录入本，做「实数试算 202612」，再跟手工的概况逐项对。
只适用 2026-12-22 那次上传（表名、表头、合计都有 assert）。资金流水不搬：她们的滚动预算是从 11 月 30 日的余额开始排的，全月都是预算，这样才对得上。
make(部门档资料夹, 滚动预算.xls) → fill, pick"""
import datetime
import glob
import os
import re
from collections import defaultdict

from openpyxl import load_workbook
from openpyxl.styles import Alignment, PatternFill, Font
from demo4 import day, write
from lay4 import *

TB = 202612
CO = ['广东力王', '湖南力王', '广东铭磁', '湖北铭磁', '惠州力凯', '创盛鑫', '顺尔晟', '中立升', '力普', '致成']
OUT = CO[6:]                                                       # 不进预算的主体
# 2026-11-30 月底资金余额（现金、银行、银承、平台票据），跟她们概况的期初 106,062,798.44 一样
OPEN = {'广东力王': (1750894.70, 26032910.77, 24778591.13, 326926.87), '湖南力王': (0, 656566.87, 0, 0), '广东铭磁': (0, 583496.65, 48747334.05, 0), '湖北铭磁': (0, 432582.92, 0, 0),
        '惠州力凯': (0, 31564.50, 0, 0), '创盛鑫': (0, 2721929.98, 0, 0), '顺尔晟': (0, 9068.32, 0, 0), '中立升': (0, 21122.58, 0, 0), '力普': (0, 21663.61, 0, 0), '致成': (0, 31191.22, 0, 0)}
SAME = {'南京博兰得电子科技有限公司': '南京博兰得电子科技股份有限公司'}
LAID_REAL = {DA: 1000, AR: 900, AP: 4000, FY: 2600, LN: 100, JH: 150}      # 已经搬进去的＋大约两个月
KEEP = {}                                                          # 搬的过程里记下来的数，对数表要用


def sheets(path):
    if path.lower().endswith('.xls'):
        import xlrd
        b = xlrd.open_workbook(path)
        out = {}
        for s in b.sheets():
            R = []
            for r in range(s.nrows):
                row = []
                for i in range(s.ncols):
                    c_ = s.cell(r, i)
                    v = c_.value
                    if c_.ctype == 3 and v >= 1:
                        v = xlrd.xldate_as_datetime(v, b.datemode)
                    elif c_.ctype in (0, 6) or v == '':
                        v = None
                    row.append(v)
                R.append(row)
            out[s.name.strip()] = R
        return out
    wb = load_workbook(path, data_only=True, read_only=False)
    out = {}
    for ws in wb.worksheets:
        cs = {k: c_.value for k, c_ in ws._cells.items() if c_.value is not None and k[0] < 5000}
        R, C_ = max((k[0] for k in cs), default=0), max((k[1] for k in cs), default=0)
        rows = [[None] * C_ for _ in range(R)]
        for (r, i), v in cs.items():
            rows[r - 1][i - 1] = v
        out[ws.title.strip()] = rows
    return out


def name(s):
    """单位名称统一：去掉「其中：」「/平台票据」、括号统一、多余空格"""
    s = re.sub(r'\s+', ' ', str(s or '')).strip()
    s = re.sub(r'^其中[：:]', '', s)
    s = re.sub(r'/平台票据$', '', s)
    if re.search(r'[\u4e00-\u9fff]', s):
        s = s.replace('(', '（').replace(')', '）').replace(' ', '')
    s = s.replace('*', '＊').replace('?', '？').replace('~', '～')
    return SAME.get(s, s)


def ym(v):
    """2026-07、202607.0、202607月、202608-1、2026.05-06、202605/06 → 202607；认不出来＝None"""
    if isinstance(v, datetime.datetime):
        return v.year * 100 + v.month
    m = re.match(r'\s*(20\d\d)[-./年]?(\d{1,2})', str(v or ''))
    if not m or not 1 <= int(m.group(2)) <= 12:
        return None
    return int(m.group(1)) * 100 + int(m.group(2))


def date(v):
    if isinstance(v, datetime.datetime):
        return day(v.year, v.month, v.day)
    m = re.match(r'\s*(20\d\d)[-./年](\d{1,2})[-./月](\d{1,2})', str(v or ''))
    return day(*map(int, m.groups())) if m else None


def txt(v, n=60):
    if v is None:
        return None
    if isinstance(v, float) and v == int(v):
        v = int(v)
    if isinstance(v, datetime.datetime):
        v = v.strftime('%Y-%m-%d')
    return re.sub(r'\s+', ' ', str(v)).strip()[:n] or None


def days(z):
    m = re.search(r'(\d+)\s*天', str(z or ''))
    return int(m.group(1)) if m else None


def num(v):
    return round(v, 2) if isinstance(v, (int, float)) else 0


def way(v):
    v = str(v or '')
    return '平台票据' if '平台' in v or '迪链' in v or '金单' in v else '电票' if '票' in v and '银行转账' not in v else '银行转账' if v else None


def near(a, b, t=0.011):
    assert abs(a - b) <= t, (a, b, round(a - b, 2))
    return a


def read(folder, xls):
    F = {}
    for p in sorted(glob.glob(os.path.join(folder, '*.xlsx'))):
        b = os.path.basename(p)
        for k, t in (('01', '新能源事业部：销售回款'), ('02', '新能源事业部：月结供应商'), ('06', 'LED预算'), ('08', '消费事业部：202612月结'), ('09', '消费事业部：销售回款')):
            if t in b:
                F[k] = sheets(p)
    assert len(F) == 5, F.keys()
    return sheets(xls), F


# ---------- 往来 ----------
def receivables(X, F, P):
    rows = []
    info = {}                                                      # (主体, 客户) → 业务员、周期、方式
    def note(co, nm, ywy=None, zq=None, fs=None):
        o = info.setdefault((co, name(nm)), {})
        for k, v in (('ywy', txt(ywy, 10)), ('zq', txt(zq, 14)), ('fs', way(fs))):
            if v and not o.get(k):
                o[k] = v
    for k, t, h in (('01', '滚动预算-5个月', 5), ('09', '5个月滚动资金预算', 4)):
        for x in F[k][t][h:]:
            if x[1] in CO and x[2]:
                note(x[1], x[2], x[5], x[3], x[16] if len(x) > 16 else None)
    for x in F['06']['202612-202704预算'][3:]:
        if x[1] in CO and x[3]:
            note(x[1], x[3], x[2], x[4], '平台票据' if '平台' in str(x[3]) else None)
    det = defaultdict(list)                                        # 明细表里的到期日、到账
    for t in ('消费类(逾期未回款)', '新能源(逾期未回款)', '消费类202612回款', '新能源202612回款'):
        for x in X[t][2:]:
            if x[2] in CO and x[4]:
                note(x[2], x[4], x[3], x[5], x[15])
                det[(x[2], name(x[4]))].append((num(x[10]), date(x[6]), date(x[11]), txt(x[12]), num(x[13]), '逾期' in t))
    S = X['收付汇总明细']
    assert [txt(v) for v in S[3][4:8]][0] and num(S[4][6]) == 106062798.44
    KEEP['期初'] = num(S[4][6])
    tot = 0
    def formal(x, later):
        co, nm, amt = x[2], name(x[4]), num(x[6])
        d = date(x[3])
        hit = [q for q in det.get((co, nm), []) if abs(q[0] - amt) < .02]
        due = hit[0][1] if hit and hit[0][1] else d or TB
        o = info.get((co, nm), {})
        bz = [txt(x[9], 40)] + ([f'{hit[0][2]:%Y-%m-%d} {hit[0][3] or ""} 已到账 {hit[0][4]:,.2f}'] if hit and hit[0][2] and hit[0][4] else [])
        if hit:
            det[(co, nm)].remove(hit[0])
        P['应收'][(co, nm)][x[1]] += abs(amt)
        rows.append(dict(tb=TB, lx='应收', bu=x[1], co=co, nm=nm, hm=ym(x[5]), amt=amt, due=due, exp=(d if later or (d and d.year * 100 + d.month >= TB) else day(2026, 12, 31)), fs='平台票据' if '平台票据' in str(x[4]) else o.get('fs'),
                         ywy=o.get('ywy'), bz='；'.join(b for b in bz if b) or None))
        return amt
    for x in S[5:86]:
        tot += formal(x, False)
    near(tot, 137442570.66)
    push = defaultdict(float)
    for x in S[100:110]:
        push[(x[2], name(x[4]))] += formal(x, True)
    near(sum(push.values()), 27007757.19)
    for co, nm, hm, amt, due, why in (('广东力王', '正信（深圳）科技有限公司', 202408, 29331.0, day(2025, 1, 31), '已转给柳总跟进，手工预算没排'), ('广东力王', '惠州市西迪恩材料经销有限公司', 202505, 10000.0, day(2025, 7, 30), '押金，手工预算没排')):
        o = info.get((co, nm), {})
        P['应收'][(co, nm)]['消费类'] += amt
        rows.append(dict(tb=TB, lx='应收', bu='消费类', co=co, nm=nm, hm=hm, amt=amt, due=due, exp='不计', ywy=o.get('ywy'), bz=why))
    R = X['滚动资金预算']
    months = {202701: 158931042.88, 202702: 135366069.38, 202703: 134612881.03, 202704: 132120307.82}
    for j, (m, want) in enumerate(months.items()):
        s = 0
        left = dict(push) if m == 202701 else {}
        for x in R[9:54] + R[57:108]:
            v = num(x[15 + j])
            if not v or x[1] not in CO:
                continue
            s += v
            k = (x[1], name(x[2]))
            if left.get(k):
                cut = min(left[k], v); left[k] = round(left[k] - cut, 2); v = round(v - cut, 2)
            if abs(v) < .005:
                continue
            P['应收'][k][x[0]] += abs(v)
            o = info.get(k, {})
            rows.append(dict(tb=TB, lx='预估', bu=x[0], co=k[0], nm=k[1], amt=v, due=m, fs='平台票据' if '平台票据' in str(x[2]) else o.get('fs'), ywy=o.get('ywy')))
        near(s, want)
        assert not any(left.values()), left
    return rows, info


def payables(X, F, P):
    rows, info = [], {}
    def note(k, ywy, zq):
        o = info.setdefault(k, {})
        for a, v in (('ywy', txt(ywy, 10)), ('zq', txt(zq, 14))):
            if v and not o.get(a):
                o[a] = v
    s = 0
    for t, end in (('供应商到期未付款', 944), ('202612供应商', 515)):
        for x in X[t][2:end]:
            amt = num(x[7])
            if not amt:
                continue
            s += amt
            k = (x[2], name(x[4]))
            P['应付'][k][x[1]] += abs(amt)
            note(k, x[13], None)
            est = '预估' in str(x[11])
            bz = ([f'{date(x[8]):%Y-%m-%d} {txt(x[9])} 已付'] if x[8] else []) + [txt(x[11], 40)]
            rows.append(dict(tb=TB, lx='预估' if est else '应付', bu=x[1], co=k[0], nm=k[1], hm=None if est else ym(x[6]), amt=amt, due=ym(x[3]), dh=txt(x[10], 40), ywy=txt(x[13], 10), bz='；'.join(b for b in bz if b) or None,
                             lb=txt(x[5]), cp=txt(x[14]), fk=txt(x[12])))
    near(s, 146885587.25 + 125010868.15)
    want = {('02', 202701): 92883093.93, ('02', 202702): 101031599.09, ('02', 202703): 87504974.40, ('02', 202704): 87009272.82,
            ('08', 202701): 18180683.96, ('08', 202702): 15891857.05, ('08', 202703): 14553103.31, ('08', 202704): 14993594.23}
    M = {'02': dict(nm0=1, nm=2, buyer=3, typ=4, lb=0, hm=6, dz=7, co=8, inv=13, amt=18, due=22, bz=23, zq=25), '08': dict(nm0=1, nm=2, buyer=10, typ=5, lb=4, hm=6, dz=7, co=8, inv=14, amt=22, due=19, bz=27, zq=26)}
    KEEP['没发票'] = 0
    for (f, m), w in want.items():
        g, bu, s = M[f], '新能源' if f == '02' else '消费类', 0
        for x in F[f]['20203' if (f, m) == ('08', 202703) else str(m)][1:]:
            x = x + [None] * (30 - len(x))
            amt = num(x[g['amt']])
            if not amt or x[g['co']] not in CO:
                continue
            s += amt
            nm = name(x[g['nm']] or x[g['nm0']])
            nm = '预测（供应商待定）' if nm == '预测' else nm
            k = (x[g['co']], nm)
            P['应付'][k][bu] += abs(amt)
            note(k, x[g['buyer']], x[g['zq']])
            hm = ym(x[g['hm']]) or ym(x[g['dz']])
            est = not x[g['inv']] or not hm or hm > TB
            KEEP['没发票'] += amt if est else 0
            d = date(x[g['due']])
            due = d if d and d.year * 100 + d.month == m else m
            rows.append(dict(tb=TB, lx='预估' if est else '应付', bu=bu, co=k[0], nm=nm, hm=None if est else hm, amt=amt, due=due, dh=txt(x[g['inv']], 40), ywy=txt(x[g['buyer']], 10),
                             bz='；'.join(b for b in (f'货款月份 {txt(x[g["hm"]])}' if est and x[g['hm']] else None, txt(x[g['bz']], 40)) if b) or None, lb=txt(x[g['lb']], 8), cp=txt(x[g['typ']], 8)))
        near(s, w)
    return rows, info


# ---------- 费用 ----------
ITEM = {'工程款': '基建支出', 'SST高压实验室': '设备'}


def costs(X):
    rows, s = [], defaultdict(float)
    names = {x[0] for x in XM}
    for x in X['费用明细附件'][1:]:
        amt = num(x[8])
        if not amt:
            continue
        xm = ITEM.get(x[4], x[4])
        xm = '设备' if xm.startswith('设备') else xm
        assert xm in names, xm
        qj = ym(x[1])
        s[qj] += amt
        d = date(x[11])
        rows.append(dict(tb=TB, qj=qj, bu=x[2], co='广东铭磁' if x[3] == '联达铭磁' else x[3], xm=xm, sk=txt(x[5]), zy=txt(x[6]), fs=txt(x[7]), amt=amt, dz=ym(x[9]) or txt(x[9], 10), zq=txt(x[10], 10),
                         pay=d if d and d.year * 100 + d.month == qj else None, tr=txt(x[12], 10), bm=txt(x[13], 14), bz=txt(x[14], 40)))
    KEEP['费用附件'] = dict(s)
    add = lambda qj, co, xm, amt, zy, bu='财务中心', pay=None, bz='滚动预算里有、费用附件没有': rows.append(dict(tb=TB, qj=qj, bu=bu, co=co, xm=xm, amt=amt, zy=zy, pay=pay, tr='财务', bz=bz))
    for co, v in (('广东力王', 1715145.47), ('广东铭磁', 993061.34), ('湖南力王', 340923.13), ('湖北铭磁', 270435.55)):
        add(202612, co, '工资', v, '202610 工资，11 月底没发完的', pay=day(2026, 12, 1), bz='收付汇总明细第 6～9 行')
    for co, v in (('广东力王', 10000), ('湖南力王', 2000), ('广东铭磁', 10000), ('湖北铭磁', 200), ('创盛鑫', 100)):
        add(202612, co, '银行手续费', v, '银行手续费')
    for qj in (202701, 202702, 202703, 202704):
        add(qj, '广东力王', '银行手续费', 12300, '银行手续费（各主体合计）')
    for qj, v in ((202612, 28369.47), (202701, 380000), (202702, 100000), (202703, 200000), (202704, 200000)):
        add(qj, '广东力王', '其他支出', v, '过账手续费＋税费' if qj == 202612 else '其他经营支出', pay=day(2026, 12, 15) if qj == 202612 else None)
    for qj in (202612, 202701, 202702, 202703, 202704):
        add(qj, '广东力王', '其他收入', 2800000, '废品款（预估）', '集团', day(2026, 12, 25) if qj == 202612 else None, '手工表记在「集团」，这里先放广东力王')
    add(202612, '广东力王', '供应商货款', -80000000, '供应商货款暂不排的部分', '集团', bz='概况：尚有 8000 万供应商货款未排预算')
    for co, xm, v in (('广东力王', '设备', -7000000), ('湖北铭磁', '设备', -1200000), ('广东力王', '日常费用报销', -1000000), ('广东力王', '房租', 0), ('广东力王', '物流运输', -500000), ('湖南力王', '日常费用报销', -300000)):
        if v:
            add(202612, co, xm, v, '费用压缩 1000 万', '集团', bz='概况：设备 820 万、广东力王日常 150 万、湖南力王日常 30 万；这里按能扣的项目分')
    return rows


# ---------- 贷款 ----------
def loans(X):
    T = X['202612集团利息预算']
    full = {'广东力王高新科技股份有限公司': '广东力王', '广东联达铭磁科技有限公司': '广东铭磁', '湖南力王新能源有限公司': '湖南力王'}
    rows, plan = [], []
    ln = lambda **k: rows.append(k)
    JQ = lambda bh, items: [plan.append(dict(bh=bh, rq=d, bj=b or None, lx=l or None, bz=z)) for d, b, l, z in items]
    fixed = {4: [(day(2027, 3, 21), 400000)], 5: [(day(2027, 2, 21), 300000)], 7: [(day(2027, 2, 21), 1250000)], 8: [(day(2026, 12, 21), 1000000), (day(2027, 6, 21), 1000000)], 9: [(day(2027, 5, 21), 800000)],
             10: [(day(2027, 1, 21), 550000)], 15: [(day(2026, 12, 30), 7000000)], 17: [(day(2026, 12, 21), 100000)], 18: [(day(2026, 12, 21), 170000)], 19: [(day(2026, 12, 21), 130000)],
             24: [(day(2026, 12, 21), 500000), (day(2027, 6, 21), 500000)], 25: [(day(2027, 5, 21), 250000)], 27: [(day(2027, 3, 21), 180000)], 33: [(day(2027, 3, 21), 1500000)], 52: [(day(2027, 4, 21), 600000)],
             41: [(day(2026, 12, 21), 442215.97), (day(2027, 6, 21), 442215.97)], 40: [(day(2027, 5, 21), 354410.09)]}
    for r, v in ((39, 1193301.30), (42, 730446.38), (43, 436312.23), (44, 725972.63), (45, 389742.50), (46, 583603.36), (47, 686396.83), (48, 793883.10)):
        fixed[r] = [(day(2027, 4, 21), v)]
    KEEP['利息表'] = 0
    KEEP['余额表'] = 0
    for r in list(range(4, 35)) + list(range(39, 55)) + list(range(57, 67)):
        x = T[r - 1] + [None] * 4
        co = full[re.sub(r'\s', '', str(x[1]))]
        jg, pz = txt(x[2]), txt(x[3])
        bal, amt, note = num(x[8]), num(x[7]), []
        KEEP['余额表'] += bal
        m = re.findall(r'20\d{6}', str(x[4] or ''))
        ds = [day(int(q[:4]), int(q[4:6]), int(q[6:])) for q in m]
        rate = x[6] if isinstance(x[6], (int, float)) else 0
        KEEP['利息表'] += num(x[13]) if r != 49 else 0            # 第 49 行北京银行是 2027 年 2 月才付的
        fx, hb, fxr, dl, zt = '按月', '到期一次', 21, '银行贷款', '在贷'
        if 39 <= r <= 48:
            fx, dl = '按季', '固定资产贷款'
        if 50 <= r <= 54:
            fx = '按季'
            if r in (50, 53):
                note.append('原表写按月付息，但按 91 天算，这里按季')
        if 57 <= r <= 66:
            fx, fxr = '到期付息', None
        if r in (57, 58):
            ds[1] = day(2027, 9, 22); note.append('原表到期日写 2026-09-22（比放款日早），先按 2027-09-22，请核对')
        if r in (62, 63, 66):
            fx, rate = '到期付息', 0; note.append(f'银行承兑，不算利息；原表费率 {x[6]:.2%}，手续费在费用预算里报')
        if r == 14:
            ds = [day(2026, 12, 1), day(2027, 11, 30)]; zt = '预计'; note.append('原表的旧借据 2026-11-30 到期，利息从 12-01 起算 → 当作 12 月新提款')
        if r == 64:
            ds = [day(2026, 12, 10), day(2027, 12, 9)]; fx, zt = '前置', '预计'; note.append('信用证，利息前置 364 天')
        if r == 34:
            fx, hb, fxr, dl, ds = '按计划', '按计划', None, '融资租赁', [day(2025, 6, 30), day(2027, 6, 30)]; note.append('等额本息，利息看还款计划')
        if r == 49:
            fx, hb, fxr = '按计划', '按计划', None; note.append('等额本息，2/5/8/11 月 15 日')
        if r in fixed:
            hb = '按计划'
        if r == 62:
            note.append('滚动预算把这笔的还款和续贷记在广东铭磁，利息表写的是广东力王，请核对')
        bh = f'DK{r:02d}' if r != 34 else 'ZL34'
        ln(bh=bh, co=co, jg=jg, dl=dl, pz=pz, d0=ds[0], d1=ds[1], rate=rate, amt=amt, bal=None if zt == '预计' else bal, fx=fx, fxr=fxr, hb=hb, jt=360, zt=zt, bz='；'.join([f'利息表第 {r} 行'] + note))
        JQ(bh, [(d, v, None, None) for d, v in fixed.get(r, [])])
    near(KEEP['余额表'], 873948390.16)
    near(KEEP['利息表'] + 30954.41, 3131302.29, 0.06)
    R = X['滚动资金预算']
    for j, (y, m) in enumerate(((2026, 12), (2027, 1), (2027, 2), (2027, 3), (2027, 4), (2027, 5), (2027, 6))):
        JQ('ZL34', [(day(y, m, 30 if m != 2 else 28), num(R[172][14 + j]), num(R[174][14 + j]), '滚动预算第 173、175 行')])
    JQ('DK49', [(day(2027, 2, 15), 2876394.03, 444619.06, None), (day(2027, 5, 15), 2905977.91, 403454.04, '利息按余额 × 3.75% × 89 天估的')])
    ln(bh='XM01', co='广东力王', jg='小米金融（天星商业保理）', dl='其他融资', pz='供应链金融', d0=day(2026, 11, 30), d1=day(2026, 12, 30), rate=.065, amt=25000000, bal=25000000, fx='按计划', hb='到期一次', jt=360, zt='在贷',
       bz='利息还款时才算，手工预算没排；放款日不知道，先写 11-30')
    new = [('广东力王', '广发银行惠州分行', (2026, 12, 31), 7000000, .032, 'DK15'), ('广东铭磁', '招商银行佛山分行', (2026, 12, 18), 7000000, 0, 'DK66'), ('广东力王', '广发银行惠州分行', (2027, 1, 14), 16600000, .032, 'DK16'),
           ('广东力王', '中国农业银行惠州分行', (2027, 1, 25), 30000000, .029, None), ('广东铭磁', '珠海华润银行惠州分行', (2027, 1, 18), 16000000, .028, 'DK26'), ('广东力王', '浦发银行惠州分行', (2027, 2, 25), 18750000, 0, 'DK62'),
           ('广东力王', '中国银行惠州分行', (2027, 3, 22), 15000000, .027, 'DK11'), ('广东力王', '中国民生银行惠州分行', (2027, 4, 19), 20000000, .027, 'DK20'), ('广东铭磁', '中国银行佛山分行', (2027, 4, 19), 30000000, .026, 'DK54')]
    for i, (co, jg, d, amt, rate, old) in enumerate(new, 1):
        d0 = day(*d)
        ln(bh=f'YJ{i:02d}', co=co, jg=jg, dl='银行贷款', pz='银行承兑' if not rate else '流动资金', d0=d0, d1=day(d[0] + 1, d[1], min(d[2], 28)), rate=rate, amt=amt, fx='到期付息' if not rate else '按季' if old == 'DK54' else '按月', fxr=21, hb='到期一次', jt=360, zt='预计',
           bz=(f'还 {old} 以后续贷' if old else '新增贷款') + '；放款日、利率是先估的（金额照滚动预算）')
    return rows, plan


def make(folder, xls):
    X, F = read(folder, xls)
    P = {'应收': defaultdict(lambda: defaultdict(float)), '应付': defaultdict(lambda: defaultdict(float))}
    ar, i1 = receivables(X, F, P)
    ap, i2 = payables(X, F, P)
    fy = costs(X)
    ln, jh = loans(X)
    bus = BU
    da = []
    for t, info in (('应收', i1), ('应付', i2)):
        for (co, nm), v in sorted(P[t].items(), key=lambda q: (CO.index(q[0][0]), bus.index(max(q[1], key=q[1].get)), q[0][1])):
            o = info.get((co, nm), {})
            da.append(dict(xz=t, co=co, nm=nm, bu=max(v, key=v.get), ywy=o.get('ywy'), zq=o.get('zq'), days=days(o.get('zq')), fs=o.get('fs'), bz='两个事业部都有：' + '、'.join(v) if len(v) > 1 else None))
    KEEP['家数'] = (len(P['应收']), len(P['应付']), sum(1 for q in P['应付'].values() if len(q) > 1))
    KEEP['行数'] = {DA: len(da), AR: len(ar), AP: len(ap), FY: len(fy), LN: len(ln), JH: len(jh)}

    def fill(wb):
        ws = wb[ZJ]
        for r in range(5, ws.max_row + 1):
            for L in 'BDEFGHJKNOP':
                ws[f'{L}{r}'].value = None
        ws = wb[PJ]
        for r in range(5, ws.max_row + 1):
            for L in 'BCDEFGHIJKLMNOPR':
                ws[f'{L}{r}'].value = None
        ws = wb[JC]
        for r in range(5, 105):
            for L in 'BCDEF':
                ws[f'{L}{r}'].value = None
        for r in range(5, 205):
            ws[f'W{r}'].value = ws[f'Y{r}'].value = None
        for i in range(20):
            ws[f'J{5 + i}'].value = CO[i] if i < len(CO) else None
            ws[f'S{5 + i}'].value = '否' if i < len(CO) and CO[i] in OUT else None
        for r in range(11, 21):
            ws[f'AC{r}'].value = None
        ws['AC11'].value, ws['AC12'].value = '广东力王', '广东铭磁'
        ws['AD5'].value = 2026
        r = 5
        for co in CO:
            cash, bank = OPEN[co][:2]
            for nm, typ, v in ((f'{co}-银行（合计）', '银行存款', bank), (f'{co}-现金', '现金', cash)):
                if v or typ == '银行存款':
                    ws[f'B{r}'].value, ws[f'C{r}'].value, ws[f'D{r}'].value, ws[f'E{r}'].value = nm, co, typ, v
                    ws[f'F{r}'].value = day(2026, 12, 1)
                    r += 1
        ws = wb[PJ]
        r = 5
        for co in ('广东力王', '广东铭磁'):
            for kind, v in (('银行承兑汇票', OPEN[co][2]), ('平台票据', OPEN[co][3])):
                if v:
                    for L, q in dict(B=co, C='收到', D=day(2026, 11, 30), E=f'期初合计-{co}-{kind[:2]}', F=kind, I=day(2027, 5, 31), K=v, R='只有合计数，请换成一张一张的').items():
                        ws[f'{L}{r}'].value = q
                    r += 1
        ws = wb[SZ]
        ws['K5'].value, ws['K6'].value = day(2026, 12, 1), 21
        for s, rows in ((DA, da), (AR, ar), (AP, ap), (FY, fy), (LN, ln), (JH, jh)):
            write(wb[s], s, rows)

    def pick(wb):
        wb['首页']['C5'].value = 202612
        ws = wb['往来对账单']
        ws['B3'].value, ws['D3'].value, ws['B4'].value = '应付', '广东力王', max((k for k in P['应付'] if k[0] == '广东力王' and '预测' not in k[1]), key=lambda k: sum(P['应付'][k].values()))[1]
        compare(wb)
    return fill, pick


# ---------- 对数 ----------
NAME = '对数说明'
# (项目, 滚动预算的行, 手工 202612～202704, 为什么不一样)
MAN = [('销售回款', '回款', (137442570.66, 158931042.88, 135366069.38, 134612881.03, 132120307.82), '首航智慧 12 月有一笔 -187.38（多收的），手工表当 12 月少收，系统拿它抵一月的货款；两个月加起来一样'),
       ('其他收入', '其他收入', (2800000,) * 5, ''),
       ('支付供应商货款', '货款', (191896455.40, 111063777.89, 116923456.14, 102058077.71, 102002867.05), ''),
       ('　其中：消费类', '付1', (32741388.53, 18180683.96, 15891857.05, 14553103.31, 14993594.23), ''),
       ('　其中：新能源', '付2', (239155066.87, 92883093.93, 101031599.09, 87504974.40, 87009272.82), ''),
       ('工资奖金', 21, (18611793.35, 15897088.09, 15706083.97, 15932020.27, 14401162.76), ''),
       ('保险公积金', 22, (2552691.01, 2563214.91, 2568631.66, 2577420.06, 2582008.46), ''),
       ('税金支出', 23, (2409000, 2778500, 1161500, 1126500, 1594500), ''),
       ('基建支出', 24, (6200628.17, 8795000, 2000000, 2800000, 2000000), ''),
       ('各项费用', 25, (10958441.18, 10420153.96, 8103650.63, 9481603.74, 7947021.64), ''),
       ('其他支出', 26, (28369.47, 380000, 100000, 200000, 200000), ''),
       ('新增提款', '提款', (35400000, 62600000, 18750000, 15000000, 50000000), ''),
       ('归还贷款本金', '还本', (42189575.04, 34000769.18, 24030587.05, 17937630.63, 57000740.41), ''),
       ('支付贷款利息', '付息', (3131302.29, 1189753.48, 1648983.70, 2858302.29, 1189753.48), '12 月：手工的项目贷季度利息是手填数，比逐笔算多 30,954.41。以后月份手工是估的，系统按每笔余额、利率、天数算'),
       ('资金差异（当月）', '差异', (-102335685.25, 37242785.37, -15326823.77, -2558673.67, -3997745.98), '上面两项的差'),
       ('期末资金', '期末', (3727113.19, 40969898.56, 25643074.79, 23084401.12, 19086655.14), '')]


def compare(wb):
    from types import SimpleNamespace
    from view4 import ROLL, F_SEC, F_SUB, ALW, MON0, put, sheet
    months = (202612, 202701, 202702, 202703, 202704)
    ws = sheet(SimpleNamespace(wb=wb), NAME, '实数试算 2026 年 12 月：跟手工滚动预算逐项对', '用您 12 月 22 日传来的滚动预算和 12 份部门档。「系统」是本机公式从【滚动预算】取的；换了预算月份，这张对照就不适用了。', [22] + [16, 16, 13] * 5 + [46])
    put(ws, 'A4', '项目', al='center', bold=True, fill=F_SUB); put(ws, 'Q4', '为什么不一样', al='center', bold=True, fill=F_SUB); put(ws, 'A5', '', fill=F_SUB); put(ws, 'Q5', '', fill=F_SUB)
    from openpyxl.utils import get_column_letter as L
    for j, m in enumerate(months):
        a, b, d = (L(2 + j * 3 + i) for i in range(3))
        for q in (a, b, d):
            put(ws, f'{q}4', m if q == a else '', al='center', bold=True, fill=F_SUB)
        ws.merge_cells(f'{a}4:{d}4')
        for q, s in ((a, '手工'), (b, '系统'), (d, '系统－手工')):
            put(ws, f'{q}5', s, al='center', bold=True, fill=F_SUB)
    r = 6
    for t, row, man, why in MAN:
        row = ROLL[row] if isinstance(row, str) else row
        big = not t.startswith('　') and row in (ROLL['差异'], ROLL['期末'])
        put(ws, f'A{r}', t, bold=big)
        for j, v in enumerate(man):
            a, b, d = (L(2 + j * 3 + i) for i in range(3))
            put(ws, f'{a}{r}', v, MON0, 'right', big)
            put(ws, f'{b}{r}', f'=滚动预算!{L(5 + j)}{row}', MON0, 'right', big)
            put(ws, f'{d}{r}', f'=ROUND({b}{r}-{a}{r},2)', MON0, 'right', big, F_SEC)
        put(ws, f'Q{r}', why, al=ALW, size=9)
        ws.row_dimensions[r].height = 40 if len(why) > 30 else 20
        r += 1
    n = KEEP['行数']
    parts = [('怎么搬的', [
        f'应收登记 {n[AR]} 行：12 月的照【收付汇总明细】一行一行搬；推到一月的 10 笔也是正式应收；一月以后的是预估，每个客户每个月一行（照滚动预算的数，扣掉推过去的那 10 笔）。',
        f'应付登记 {n[AP]} 行：【供应商到期未付款】942 行＋【202612供应商】，再加两个事业部以后四个月的付款明细。有发票、货款月份到 202612 为止的记应付，没发票的记预估。',
        f'费用预算 {n[FY]} 行：【费用明细附件】1,502 行照搬，附件里没有、滚动预算里有的另外补：10 月没发完的工资、银行手续费、其他支出、废品款；8000 万货款和 1000 万费用先不排，写成负数。',
        f'贷款台账 {n[LN]} 笔、还款计划 {n[JH]} 行：照【202612集团利息预算】，以后几个月的还本照滚动预算；续贷、新贷先估了放款日和利率（编号 YJ 开头）。',
        f'往来档案 {n[DA]} 行：从上面的名字整理的（全角半角括号、空格、「其中：」「/平台票据」统一了）。',
        '资金：每家公司只有 11 月底的合计数，所以一家公司一个「银行（合计）」账户，承兑也只有合计一张。换成真的账户、一张一张的票据，才能对资金日报。',
        '12 月已经收付的（固德威、隆基等收款，12/1～12/2 付供应商 29,586,197.97）没有记成流水，只在备注写「已到账」「已付」。在【数据录入】记了流水，应收应付和「本月已发生」会马上跟着变。']),
        ('请您确认', [
        '8000 万供应商货款：12 月减掉了，但手工表一月、二月都没有加回去。如果一月要付，一月底不是剩 4,097 万，是缺 3,903 万。确定哪个月付以后，在【费用预算】那个月补一行「供应商货款」正数。1000 万费用也一样。',
        '湖南力王交行土地解押保证金 4,776,300：只在【短期预算】12/1 有，月度的滚动预算和概况都没有。付的话 12 月底就是负数。',
        '【202612供应商】最下面的合计：新能源到期未付写 128,861,607.63，明细加起来是 129,099,838.71，少 238,231.08。概况用的是明细数，这里也用明细数。',
        '项目贷 12 月的季度利息：手工 1,186,222.47，逐笔按 91 天算是 1,155,268.06，多 30,954.41。',
        '兴业两笔 1000 万信用证（利息表第 57、58 行）：到期日写 20260922，比放款日 20260929 早，先当作 2027-09-22。',
        '浦发 1875 万承兑（利息表第 62 行）：利息表写广东力王，滚动预算 2 月的还款、续贷写在广东铭磁。这里照利息表。',
        '10 月没发完的工资 3,319,565.49：滚动预算算了，【费用资金预算汇总】没有。',
        '正信 29,331、西迪恩 10,000（逾期很久）：手工没排进预算，这里登记了、预计回款日写「不计」。',
        f'有 {KEEP["家数"][2]} 家供应商同时有两个事业部的货款：每一行按自己填的事业部算，往来档案只写金额大的那个。',
        '小米金融 2500 万：年化 6.5%，手工没排利息；利息还款时才算，这里也没算，知道数以后在【还款计划】填付息金额。',
        '可能重复的行（都照搬、都算进去了，登记表右边有 △）：2026-12 新能源 广东力王 设备「常州欧耐斯特机电科技」全款 20,000 两行；2027-03 行政中心「加薪水商贸」桶装水 1,200 两行；2027-04 创盛鑫 材料预估 100,000 两行；麦捷博 202608 货款 8,550 消费类、新能源各一行（发票号不同）。真的重复就删掉一行。'])]
    for title, items in parts:
        r += 1
        put(ws, f'A{r}', title, bold=True, box=False, size=12)
        r += 1
        for i, s in enumerate(items, 1):
            put(ws, f'A{r}', f'{i}', al='center')
            put(ws, f'B{r}', s, al=ALW)
            ws.merge_cells(f'B{r}:P{r}')
            ws.row_dimensions[r].height = 34 if len(s) > 100 else 20
            r += 1
    ws.freeze_panes = 'B6'
    wb._sheets.remove(ws)
    wb._sheets.insert(wb.sheetnames.index('预算说明') + 1, ws)
