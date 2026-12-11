"""test117.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--pair]

假资料（tdata117）做成一本，LibreOffice 算完，每一张新表（还有原来几张表的几个数）跟 tmodel117 照规则独立算的逐格比。
看三次（tdata117.VIEWS：各表的选择都空着；选 2025 年 12 月、陈某、2025 年；开账以前那天、开账以后没有记录的月份、没有的往来对象）。
--clean：不放填错的；--reuse：不重做，只重看上次算好的檔；--pair：做示范（tdata117.make_demo）到 A117/示范/ 并跟模型比一次。
环境变数 A117_VIEWS=1,3 只算其中几次。"""
import datetime
import os
import sys

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build117
import tdata117
from tmodel117 import Model, ser, num
from layout117 import (JC, LR, WD, YW, RZ, LS, WL, MX, LB, SY, HB, ZM, ACC1, ACC2, LR1, WD1, YW1, PI1, PI2, PARAM_ROWS as P,
                       BOOK)

EPOCH = datetime.datetime(1899, 12, 30)


def norm(v):
    if v is None:
        return ''
    if isinstance(v, datetime.datetime):
        return (v - EPOCH).days + (v - EPOCH).seconds / 86400
    if isinstance(v, datetime.date):
        return (datetime.datetime(v.year, v.month, v.day) - EPOCH).days
    if isinstance(v, datetime.time):
        return 0
    return v


def same(a, e):
    a, e = norm(a), norm(e)
    if num(e) and num(a):
        return abs(a - e) < 0.005
    if num(e) and a == '' or num(a) and e == '':
        return False
    return str(a) == str(e)


class Cmp:
    def __init__(self):
        self.n = 0
        self.bad = []

    def sheet(self, R, name, exp):
        ws = R[name]
        for ref, e in exp.items():
            self.n += 1
            a = ws[ref].value
            if not same(a, e):
                self.bad.append(f'{name}!{ref}: 算出 {a!r} / 应该 {e!r}')


def compare(R, data, view):
    m = Model(data)
    c = Cmp()
    # 基础资料
    exp = {}
    for i, h in enumerate(m.acc_hints()):
        exp[f'F{ACC1 + i}'] = h
    exp[f'R{P["last"]}'] = m.last if m.last else 0
    exp[f'R{P["open"]}'] = m.open_avail
    for it in m.it:
        r = PI1 + it['i'] - 1
        exp[f'W{r}'] = it['W']
        exp[f'X{r}'] = it['X']
        exp[f'Y{r}'] = it['Y']
    c.sheet(R, JC, exp)
    # 数据录入
    exp = {}
    for f in m.fl[:len(data['flows']) + 2]:
        r = f['row']
        for col in 'AHKLP':
            exp[f'{col}{r}'] = f[col]
        exp[f'R{r}'], exp[f'S{r}'], exp[f'T{r}'] = f['R'], f['S'], f['T']
    c.sheet(R, LR, exp)
    # 往来单位
    exp = {'B3': m.ar0_tot, 'D3': m.ap0_tot, 'F3': f'{sum(p["K"] for p in m.pt)} / 300',
           'H3': sum(1 for p in m.pt if str(p['I']).startswith('※'))}
    for p in m.pt[:len(data['parties']) + 2]:
        r = WD1 + p['k'] - 1
        exp[f'A{r}'], exp[f'I{r}'], exp[f'K{r}'], exp[f'L{r}'] = p['A'], p['I'], p['K'], p['L']
    c.sheet(R, WD, exp)
    # 业务明细
    exp = {}
    for b in m.bz[:len(data['biz']) + 2]:
        r = b['row']
        for col in ('A', 'K', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'X', 'Y', 'Z', 'AA'):
            exp[f'{col}{r}'] = b[col]
        src = data['biz'][b['row'] - YW1] if b['row'] - YW1 < len(data['biz']) else {}
        if src.get('amount') is None:
            exp[f'F{r}'] = b['F']
    vb = [b for b in m.bz if b['R'] > 0]
    exp['B3'] = sum(b['P'] for b in vb if b['M'] == 1)
    exp['D3'] = sum(b['P'] for b in vb if b['M'] == 2)
    exp['F3'] = sum(b['P'] for b in vb if b['M'] == 3)
    exp['H3'] = sum(b['P'] for b in vb if b['M'] == 4)
    exp['J3'] = round(sum(b['U'] for b in m.bz) - sum(b['V'] for b in m.bz), 2)
    nb = sum(1 for b in data['biz'] if b.get('date') not in (None, ''))
    exp['K3'] = f'已用 {nb} / 5000 行；红字 {sum(1 for b in m.bz if str(b["K"]).startswith("※"))} 行（不算）'
    c.sheet(R, YW, exp)
    c.sheet(R, RZ, m.meiri(view.get('rz_month')))
    c.sheet(R, LS, m.liushui(view.get('ls_month')))
    c.sheet(R, WL, m.taizhang(view.get('wl_day')))
    c.sheet(R, MX, m.mingxi(view.get('mx_party'), view.get('mx_from'), view.get('mx_to')))
    c.sheet(R, LB, m.lirun(view.get('lb_year')))
    c.sheet(R, SY, m.home(view.get('home_day')))
    # 原来的汇报表 ②（按账户名称取数）：某一天每个账户的本日余额
    hb = m.template_huibao2(data['report_dates'][2])
    c.sheet(R, HB, {f'H{43 + i}': v for i, v in hb.items()})
    # 账户明细（FILTER 的结果是 Python 写的）：上面汇总、选的账户
    return c


def run_view(i, view, outdir, recalc_py, clean, reuse):
    data = tdata117.make(clean=clean)
    view = dict(view)
    if 'share' in view:                      # 默认分成比例换一个（80 也当 80%）
        data['share'] = view.pop('share')
    data['views'] = dict(view)
    out = os.path.join(outdir, f'view{i}.xlsx')
    rc = os.path.join(outdir, f'view{i}_build1_rc.xlsx')
    if reuse and os.path.exists(rc):
        R = load_workbook(rc, data_only=True)
        bad = build117.scan_errors(R)
    else:
        R, bad = build117.build(data, out, recalc_py, keep=True, final_check=(i == 1))
    c = compare(R, data, view)
    print(f'看法 {i}：比了 {c.n} 项，不对 {len(c.bad)} 项；公式错误 {len(bad)}', flush=True)
    for x in c.bad[:40]:
        print('   ', x)
    return c.n, len(c.bad) + len(bad)


def pair(outdir, recalc_py):
    data = tdata117.make_demo()
    data['views'] = {}
    dest = os.path.join(HERE, '..', '示范')
    os.makedirs(dest, exist_ok=True)
    out = os.path.join(dest, BOOK)
    R, bad = build117.build(data, out, recalc_py, keep=False, work=os.path.join(outdir, 'demo'))
    c = compare(R, data, {})
    print(f'示范：比了 {c.n} 项，不对 {len(c.bad)} 项；公式错误 {len(bad)}', flush=True)
    for x in c.bad[:40]:
        print('   ', x)


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    recalc_py, outdir = args[:2]
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        pair(outdir, recalc_py)
        return
    clean = '--clean' in sys.argv
    pick = os.environ.get('A117_VIEWS')
    pick = [int(x) for x in pick.split(',')] if pick else None
    tot = bad = 0
    for i, v in enumerate(tdata117.VIEWS, 1):
        if pick and i not in pick:
            continue
        n, b = run_view(i, v, outdir, recalc_py, clean, '--reuse' in sys.argv)
        tot += n
        bad += b
    print(f'合计：{tot} 项，不对 {bad} 项', 'OK' if bad == 0 else '有问题')


if __name__ == '__main__':
    main()
