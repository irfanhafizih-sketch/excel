"""Compare the report book's 底稿 (and reports) with tmodel89. Each 底稿 table has its keys on row 7 and data from row 8."""
import datetime as dt
from collections import defaultdict

from layout89 import *
from rbase89 import D0

TOL = 0.006


def find_cols(ws, keys, start=1):
    """columns of a table whose keys are written consecutively on row 7 (the first match of keys[0] at or after `start`)"""
    c = start
    mx = ws.max_column
    while c <= mx:
        if ws.cell(7, c).value == keys[0] and all(ws.cell(7, c + j).value == k for j, k in enumerate(keys[:3])):
            out = {}
            j = c
            while j <= mx and ws.cell(7, j).value not in (None, ''):    # the whole table: keys run on until a blank column
                out.setdefault(ws.cell(7, j).value, j)
                j += 1
            return out
        c += 1
    raise KeyError(keys[:3])


def val(v):
    if v is None or v == '':
        return 0
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, dt.datetime):             # date-formatted cells come back as datetimes: compare the serial number
        return (v - dt.datetime(1899, 12, 30)).total_seconds() / 86400
    if isinstance(v, dt.time):
        return 0
    return v


def same(got, want):
    g, w = val(got), val(want)
    if isinstance(g, (int, float)) and isinstance(w, (int, float)):
        return abs(g - w) <= TOL
    return str(g) == str(w)


class Cmp:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, where, got, want):
        self.n += 1
        if not same(got, want):
            self.bad.append((where, got, want))

    def table(self, src, sheet, keys_all, rows, check_keys, label=None, start=1, row_of=None):
        """rows: {i (1-based): dict}; compares check_keys"""
        ws = src[sheet]
        cols = find_cols(ws, keys_all, start)
        for i, want in rows.items():
            rr = D0 + i - 1 if row_of is None else row_of(i)
            for k in check_keys:
                if k in want and k in cols:
                    self.eq(f'{label or sheet}[{i}].{k}', ws.cell(rr, cols[k]).value, want[k])


def compare(src, m):
    C = Cmp()
    from ledger89b import build_xd  # noqa: keys only
    xd_keys = ['blk', 'src', 'date_r', 'doc', 'biz_t', 'cus_t', 'sp_t', 'prod_t', 'qty_r', 'price_r', 'amt_r', 'inv_t', 'settle_t',
               'exp_r', 'dj_r', 'xtype_t', 'tobiz_t', 'note']
    ck = ['d', 'k', 'biz', 'bt', 'cus', 'pid0', 'spx', 'sp', 'rt', 'mode', 'p', 'xt', 'tb', 'tbt', 'q', 'gh', 'price', 'amt', 'djp',
          'djamt', 'gk', 'inv', 'st', 'cstd', 'okey', 'odj', 'exr', 'eshare', 'exp', 'expsp', 'burden', 'net', 'avg', 'cost', 'ar',
          'pid', 'prow', 'arpos', 'arneg', 'key', 'cumb', 'pe', 'ps', 'pq', 'wfe', 'wfs', 'due', 'hold', 'back', 'rel', 'unrel',
          'opene', 'gbiz', 'openq', 'days', 'odq', 'age', 'tc', 'tr', 'oq', 'bp', 'tbp', 'b1', 'b2', 'b3', 'b4', 'pf', 'feec', 'fee',
          'dept', 'reg', 'sup', 'err', 'warn', 'ok', 'sk']
    rows = {}
    for r in m.xd:
        if r['has'] or r['i'] <= 3:
            w = dict(r)
            w['has'] = 1 if r['has'] else 0
            rows[r['i']] = w
    C.table(src, '销售底稿', xd_keys, rows, ck + ['has'])
    gd_keys = ['date_r', 'doc', 'sup_t', 'prod_t', 'qty_r', 'price_r', 'amt_r', 'biz_t', 'region_t', 'terms', 'inv_t', 'note']
    C.table(src, '购进底稿', gd_keys, {r['i']: r for r in m.gd if r['has']},
            ['d', 'mi', 'k', 'pre', 'sup', 'p', 'biz', 'bt', 'q', 'cstd', 'price', 'amt', 'reg', 'tr', 'bp', 'bal', 'err', 'warn', 'st',
             'sk'])
    zd_keys = ['date_r', 'acct_t', 'memo', 'inc_r', 'out_r', 'cat_t', 'obj_t', 'dept_t', 'peer_t', 'note']
    C.table(src, '资金底稿', zd_keys, {r['i']: r for r in m.zd if r['has']},
            ['d', 'mi', 'pre', 'acct', 'cat', 'ct', 'pli', 'opid', 'peer', 'dept', 'inc', 'out', 'net', 'err', 'pc', 'warn', 'st', 'ok',
             'cls', 'peer_t2', 'prow', 'tf', 'ff', 'w1f', 'w2f', 'hf', 'duf', 'ddf', 'of', 'lf', 'eqf', 'plx', 'poolx', 'pend', 'sk', 'skp'])
    qk_keys = ['biz_t', 'prod_t', 'qty_r', 'price_r', 'amt_r', 'has', 'biz', 'bt', 'p', 'q', 'price', 'amt', 'err', 'ok', 'bp']
    C.table(src, '期初底稿', qk_keys, {i: r for i, r in enumerate(m.qk, 1)}, ['biz', 'p', 'q', 'price', 'amt', 'err', 'ok', 'bp'],
            label='期初库存')
    qy_keys = ['item_t', 'obj_t', 'amt_r', 'has', 'it', 'opid', 'odept', 'amt', 'err', 'ok', 'prow']
    C.table(src, '期初底稿', qy_keys, {i: r for i, r in enumerate(m.qy, 1)},
            ['it', 'opid', 'odept', 'amt', 'err', 'ok', 'prow', 't', 'du', 'dd', 'o', 'l', 'f', 'w1', 'w2', 'h', 'inv'], label='期初余额',
            start=len(qk_keys) + 2)
    gz_keys = (['month_r', 'name_t'] + [k + '_r' for k in ('days', 'base', 'sen', 'bonus', 'travel', 'oadd', 'ins1', 'ins2', 'ins3',
                                                          'ins4', 'adv', 'oded')])
    C.table(src, '工资底稿', gz_keys, {r['i']: r for r in m.gz},
            ['m', 'mend', 'mi', 'ry', 'base', 'sen', 'ins1', 'ins2', 'ins3', 'ins4', 'bonus', 'travel', 'oadd', 'adv', 'oded', 'gross', 'ins',
             'pay', 'exp', 'key', 'err', 'ok', 'pid', 'prow'])
    hb_keys = ['month_r', 'cus_t', 'prod_t', 'qty_r', 'unit_r', 'amt_r', 'who']
    C.table(src, '红包底稿', hb_keys, {i: r for i, r in enumerate(m.hb, 1)}, ['m', 'mend', 'mi', 'cus', 'p', 'amt', 'err', 'ok', 'pid',
                                                                                'prow', 'dept'])
    tz_keys = ['date_r', 'obj_t', 'atype_t', 'amt_r', 'memo']
    C.table(src, '调整底稿', tz_keys, {r['i']: r for r in m.tz}, ['d', 'mi', 'at', 'opid', 'amt', 'err', 'ok', 'prow', 't', 'w1', 'f',
                                                                 'credit', 'sk'])
    fy_keys = ['month_r', 'biz_t'] + [k + '_r' for k in FY_FEES]
    C.table(src, '费用底稿', fy_keys, {i: r for i, r in enumerate(m.fy, 1)}, ['m', 'k', 'biz'] + FY_FEES + ['tot', 'err', 'ok', 'bk'])
    fp_keys = ['biz_t', 'date_r', 'party', 'no', 'amt_r', 'tax_r', 'has', 'd', 'mi', 'biz', 'amt', 'tax', 'err', 'ok']
    C.table(src, '发票底稿', fp_keys, {i: r for i, r in enumerate(m.fp['fj'], 1)}, ['d', 'mi', 'biz', 'amt', 'tax', 'err', 'ok'],
            label='进项')
    C.table(src, '发票底稿', fp_keys, {i: r for i, r in enumerate(m.fp['fx'], 1)}, ['d', 'mi', 'biz', 'amt', 'tax', 'err', 'ok'],
            label='销项', start=len(fp_keys) + 2)
    # 库存底稿 A (商品 × month) and B (商品: avg of the month, quantity in every 商业 at 月末)
    kd_keys = ['p', 'k', 'mi', 'mend', 'qo', 'vo', 'qin', 'vin', 'avg', 'qout', 'vout', 'qc', 'vc']
    rows = {}
    for (p, k), v in m.kd.items():
        if p <= N_SP:
            rows[(p - 1) * NM + k + 1] = dict(v, p=p, k=k)
    C.table(src, '库存底稿', kd_keys, rows, ['p', 'k', 'mend', 'qo', 'vo', 'qin', 'vin', 'avg', 'qout', 'vout', 'qc', 'vc'], label='库存A')
    brows = {}
    for p in range(1, N_SP + 1):
        inr = 0 <= m.sel_k < NM
        avg = m.kd[(p, m.sel_k)]['avg'] if inr else m.price_at('cost', p, m.mend)
        res = (m.kd[(p, m.sel_k)]['vc'] - m.kd[(p, m.sel_k)]['qc'] * avg) if inr else 0
        w = dict(p=p, avg=avg, res=res)
        for b in range(1, N_SY + 1):
            w[f'q{b}'] = m.stock_qty(b * 1000 + p, m.mend)
        brows[p] = w
    C.table(src, '库存底稿', ['p', 'avg', 'res'] + [f'q{b}' for b in range(1, N_SY + 1)], brows,
            ['p', 'avg', 'res'] + [f'q{b}' for b in range(1, N_SY + 1)], label='库存B', start=len(kd_keys) + 2)
    sd_keys = ['b', 'k', 'mi', 'mend', 'bt', 'b1', 'b2', 'b3', 'b4', 'np', 'f1', 'f2', 'f3', 'f4', 'f6', 'calc', 'er3']
    C.table(src, '商业底稿', sd_keys, {(b - 1) * NM + k + 1: dict(v, b=b, k=k) for (b, k), v in m.sd.items()},
            ['b', 'k', 'mend', 'b1', 'b2', 'b3', 'b4', 'np', 'f1', 'f2', 'f3', 'f4', 'f6', 'calc', 'er3', 'bill', 'ytot', 'fee', 'factor',
             'unal', 'burden', 'sales'] + ['y' + n for n in FY_FEES])
    wd_keys = ['pid', 't', 'j', 'name', 'first', 'dept', 'grp', 't0', 'te', 'tq', 'tq0', 'poole', 'pools', 'poolq']
    wck = (['first', 't0', 'te', 'tq', 'tq0', 'poole', 'pools', 'poolq', 'qsale', 'qpur', 'qcash', 'qadj', 'qopen', 'qod', 'a1', 'a2',
            'a3', 'a4'] + [f'{d}{s}' for d in ('f', 'w1', 'w2', 'h', 'o', 'du', 'dd', 'l') for s in ('e', 'q', 'q0')]
           + ['inv0', 'eqe', 'hold'])
    C.table(src, '往来底稿', wd_keys, m.wd, wck)
    rd_keys = ['j', 'name', 'first', 'rt', 'mode', 'dept', 'sales', 'dj', 'gk', 'bur', 'due', 'hold', 'back', 'adj', 'tc', 'tcb', 'pay']
    C.table(src, '人员底稿', rd_keys, m.rd, ['sales', 'dj', 'gk', 'bur', 'due', 'hold', 'back', 'adj', 'tc', 'tcb', 'pay', 'm3ar', 'paid',
                                             'act'])
    md_keys = ['k', 'mi', 'y', 'm', 'sales', 'rebate', 'oinc', 'mat', 'dist', 'rpt']
    E = [f'e{i + 1}' for i in range(len(PL_EXP_ITEMS))]
    C.table(src, '月度底稿', md_keys, {k + 1: v for k, v in m.md.items()},
            ['mi', 'y', 'm', 'sales', 'rebate', 'oinc', 'mat', 'dist', 'rpt'] + E + ['rev', 'cost', 'exp', 'gp', 'profit', 'eq', 'unal', 'gk',
                                                                                    'tc', 'dj'])
    ac_keys = ['j', 'name', 'first', 'type', 'open', 'be', 'bs', 'bq0', 'bq', 'ine', 'oute', 'inq', 'outq']
    C.table(src, '月度底稿', ac_keys, m.ac, ['first', 'open', 'be', 'bs', 'bq0', 'bq', 'ine', 'oute', 'inq', 'outq'], label='账户',
            start=len(md_keys) + len(E) + 10)
    return C
