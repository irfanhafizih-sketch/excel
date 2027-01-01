"""把一份纯资料（dict）写进录入本。资料的样子看 demo.make()、real.make()。"""
import datetime as dt
from kit_e import *


def write(wb, dat):
    S = lambda s: wb[s] if s in wb.sheetnames else None; day = lambda v: dt.datetime.combine(v, dt.time()) if isinstance(v, dt.date) and not isinstance(v, dt.datetime) else v
    if S(JC) is not None:
        j = wb[JC]; put_ = lambda k, i, v: setattr(j[f'{B[k]}{T0 + i}'], 'value', day(v)); CO = [x[0] for x in dat['公司']]
        def table(keys, rows):
            for i in range(BN[keys[0]]):                                    # 先把预填的例子清掉
                x = rows[i] if i < len(rows) else (None,) * len(keys)
                [put_(k, i, v) for k, v in zip(keys, x)]
        table(('简称', '门店', '成法', '全称'), dat['公司']); table(('账公司', '账户', '账型', '账期初'), dat['账户']); table(('单位', '单类', '单字'), dat['单位']); table(('结公司', '结字', '结账'), dat['结算'])
        ks = ('员工', '员公司', '岗位', '员用途', '底薪', '提率', '员个社', '员公社'); table(ks, [[x.get(k) for k in ks] for x in dat['员工']]); table(('剩月', '剩家', '剩额'), dat['剩余'])
        for k in P_:
            j[f'C{P_[k][0]}'].value = day(dat[k]) if k in dat else None
        q = wb[QC]; X = opening_cols()
        for k, vs in dat['科目期初'].items():
            for i, v in enumerate(vs):
                q[f'{CL(2 + i)}{QR[k]}'].value = v or None
        for i, (c, w, s, v) in enumerate(dat['往来期初']):
            r = T0 + i; q[f'{X["往公司"]}{r}'].value, q[f'{X["往单位"]}{r}'].value, q[f'{X[s]}{r}'].value = CO[c], w, v
    for sh in LEDGERS:
        if S(sh) is None:
            continue
        if sh in (WX, CG, XP, JP) and dat['表'][sh]:
            for i in range(1, {WX: N_WP, CG: N_CP}.get(sh, N_FP) + 1):
                wb[sh][f'{C[sh][f"p{i}"]}{T0}'].value = None
            wb[sh][f'{C[sh]["公司"]}{T0}'].value = None
        for i, x in enumerate(dat['表'][sh]):
            for k, v in x.items():
                if v is not None:
                    c = wb[sh][f'{C[sh][k]}{T0 + i}']; c.value = day(v)
                    if k[0] == 'p' and k[1:].isdigit() and isinstance(v, dt.date):
                        c.number_format = 'yyyy/mm/dd'


def pasted(rows, head=None, **first):
    """一批贴进来的：第一行是表头（左边带 公司 等），后面照样"""
    out = [dict(first, **{f'p{i}': v for i, v in enumerate(rows[0], 1) if v is not None})]
    return out + [{f'p{i}': v for i, v in enumerate(r, 1) if v is not None} for r in rows[1:]]


def laid_for(dat, spare=60):
    return {k: max(LAID[k], len(v) + spare) for k, v in dat['表'].items()}
