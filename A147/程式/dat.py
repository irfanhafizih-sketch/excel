"""把一份纯资料（dict）写进录入本。资料的样子看 demo.make()。"""
import datetime as dt
from lay import *
_day = lambda v: dt.datetime.combine(v, dt.time()) if isinstance(v, dt.date) and not isinstance(v, dt.datetime) else v


def write(wb, dat):
    if JC in wb.sheetnames:
        j = wb[JC]
        for k in PR:
            if k in dat:
                j[f'B{PR[k]}'].value = _day(dat[k])
        for n, ks in (('账户', ('账户', '账类', '账初', '账启')), ('类别', ('类别', '类性', '类对')), ('其他', ('他名', '他类', '他初', '他备')), ('部门', ('部门',))):
            if n in dat:
                for i in range(BN[ks[0]]):
                    x = dat[n][i] if i < len(dat[n]) else (None,) * len(ks)
                    for k, v in zip(ks, x):
                        j[f'{B[k]}{T0 + i}'].value = _day(v)
    for sh in LEDGERS:
        if sh in wb.sheetnames:
            for i, x in enumerate(dat['表'].get(sh, [])):
                for k, v in x.items():
                    if v is not None and k[0] != '_':
                        c = wb[sh][f'{C[sh][k]}{T0 + i}']; c.value = _day(v)
                        if k[0] == 'p' and k[1:].isdigit() and isinstance(v, dt.date):
                            c.number_format = 'yyyy/mm/dd'


def laid_for(dat, spare=60):
    return {k: max(LAID[k], len(v) + spare) for k, v in dat['表'].items()}
