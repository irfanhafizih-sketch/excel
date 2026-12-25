"""usage: test_wg.py <暂存夹> [demo|hard|past|other|empty|big ...]  不写就全跑（同时跑）。每组资料用独立算法 check_wg 逐格比。"""
import datetime as dt, os, sys, time
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
from openpyxl import load_workbook
import build_wg, check_wg, demo_wg
from lay_wg import *
D = dt.date


def getter(path):
    wb = load_workbook(path, data_only=True); K = {}
    def get(s, r, c):
        if s not in K:
            K[s] = [row for row in wb[s].iter_rows(values_only=True)]
        g = K[s]; v = g[r - 1][c - 1] if r <= len(g) and c <= len(g[r - 1]) else None
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400 if isinstance(v, dt.time) else v
    return get


S1 = {'资产负债表!B3': '综合利用', '利润表!B3': '社区食堂', '合并利润表!B3': '本月', '资金汇总!B3': '本年累计', '资金汇总!D3': '广东厂', '资金明细!C3': '回收站', '资金明细!G3': '内部转账', '资金明细!J3': '全部', '进销存!B3': '综合利用', '进销存!E3': '本年累计', '加工统计!C3': '综合利用', '加工统计!E3': '全部',
      '应收应付!B3': '广东厂', '应收应付!D3': '应付', '对账单!B3': '广东厂', '对账单!E3': '回收站', '对账单!H3': '应付', '对账单!J3': dt.datetime(2026, 11, 20), '发票跟进!B31': '广东厂', '发票跟进!D31': '采购', '工资汇总!B3': '回收站'}
S2 = {'资产负债表!B3': '广东厂', '利润表!B3': '广东厂', '资金明细!E3': '回收站-基本户', '资金明细!J3': '本年累计', '进销存!B3': '广东厂', '加工统计!E3': '本年累计', '应收应付!B3': '回收站', '应收应付!D3': '应收', '对账单!E3': '机械厂处理部', '对账单!H3': '应付', '对账单!J4': dt.datetime(2027, 1, 31), '发票跟进!B31': '回收站', '发票跟进!D31': '销售'}
S3 = {'资产负债表!B3': '回收站', '利润表!B3': '综合利用', '进销存!B3': '社区食堂', '应收应付!B3': '综合利用', '对账单!B3': '综合利用', '对账单!E3': '回收站', '对账单!H3': '应付', '发票跟进!B31': '综合利用'}
CASES = {'nice': (dict(nice=1), None, {}), 'demo': (dict(), None, {'对账单!E3': '铜业公司'}), 'hard': (dict(hard=1), (2027, 2), S1), 'past': (dict(hard=1), (2027, 1), S2), 'other': (dict(hard=1, seed=11), (2026, 12), S3), 'empty': (dict(open_=False, seed=3), None, {'对账单!E3': '钢铁厂', '进销存!E3': '本年累计'}),
         'big': (dict(last=D(2027, 12, 31), per=1.0, seed=5), (2027, 12), {**S1, '对账单!J3': None})}


def run(tmp, name):
    t = time.time(); kw, ym, sel = CASES[name]; dat = demo_wg.make(**{k: bool(v) if k == 'hard' else v for k, v in kw.items()}); T = dat['表']
    def pick(wb):
        if ym:
            wb['首页']['C4'].value, wb['首页']['C5'].value = ym
        for a, v in sel.items():
            s, c = a.split('!'); wb[s][c].value = v
    os.makedirs(f'{tmp}/{name}', exist_ok=True); m = f'{tmp}/{name}/_merged.xlsx'
    laid = {k: len(T[k]) + 5 for k in LEDGERS}; big = name == 'big'
    caps = {k: max(CAP[k], len(T[k]) + 5) if big else len(T[k]) + 8 for k in LEDGERS}; caps['库'] = N_KC if big else len(T[CG]) + 2 * len(T[XS]) + 2 * len(T[JG]) + 20
    build_wg._merged(m, lambda wb: demo_wg.write(wb, dat), pick, laid, caps)
    r = check_wg.compare(getter(m), dat, *(ym or (None, None)))
    print(f'{name}: ' + '、'.join(f'{k} {len(v)}' for k, v in T.items()) + f'；{r.n:,} 项，{len(r.bad)} 项不一样，{round(time.time() - t)} 秒', *r.bad[:14], sep='\n   ', flush=True)
    if r.bad:
        raise SystemExit(1)


if __name__ == '__main__':
    tmp = sys.argv[1]; os.makedirs(tmp, exist_ok=True)
    build_wg.together(*[(run, tmp, n) for n in (sys.argv[2:] or list(CASES))])
