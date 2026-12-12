"""Entry book, 货物进出 (store): the customers' goods that come in and go out of the cold store — not our stock, no postings.
One row per 入库 / 出库 (期初在库 = what is in the store on the 开账 day). Every row works out its 吨天 of the month
(入库: the day it comes in counts, 出库: the day it goes out does not): 吨天 of a customer and month = 月初在库×当月天数 + this
month's rows; 【服务收入】 rows of the 仓储费 收入项目 take it as the default 数量 (×the customer's 仓储单价), 装卸费 rows the
month's 入库＋出库."""
from ebase import *
from calc import code_of, idx, dval, numok, wild
from e_core import vidx
import guide


def names():
    t = ST_T
    for k in ('ui', 'mi', 'sq', 'tday', 'qmv'):
        nm(f'货物_{k}', t.rng(k))
    nm('单位仓储单价', DW_T.rng('sprice'))
    nm('单位装卸单价', DW_T.rng('mprice'))


def build_st(ws):
    t = ST_T
    C = t.c
    list_sheet(t, ws, f'{IND_NAME} · {ST}（客户的货一笔一行：入库、出库；不是我们的存货，按吨天算仓储费）', guide.ST_NOTE(),
               dict(date=12, unit=16, goods=16, spec=10, type=9, pieces=8, qty=10, sloc=9, plate=11, memo=18, tip=30),
               ['date', 'unit', 'goods', 'spec', 'type', 'pieces', 'qty', 'plate', 'memo'], 'C4', TAB_BLUE, note_h=64,
               fmts=dict(date=DATE, qty=QTY, pieces=QTY, plate=TEXT))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        any_ = f'COUNTA({g("unit")},{g("goods")},{g("qty")})>0'
        f['tc'] = '=' + code_of(g('type'), ST_TYPES)
        f['du'] = f'=IF({g("tc")}=3,IF({any_},开账日,0),{dval(g("date"))})'
        f['mi'] = f'=IF({g("du")}<开账日,0,{mon(g("du"))})'
        f['ui'] = '=' + vidx(g('unit'), '单位', '单位有效')
        f['li'] = f'=IF({tr(g("sloc"))}="",0,{idx(g("sloc"), "库房")})'
        f['qu'] = f'=IF(ISNUMBER({g("qty")}),{g("qty")},0)'
        qty_ok = f'AND(ISNUMBER({g("qty")}),N({g("qty")})>0)'
        f['ok'] = (f'=IF(AND({g("mi")}>=1,{g("mi")}<={N_MON},{g("tc")}>0,{g("ui")}>0,{tr(g("goods"))}<>"",NOT({wild(g("goods"))}),'
                   f'{qty_ok},{g("li")}>0),1,0)')
        f['sq'] = f'=IF({g("ok")}=1,IF({g("tc")}=2,-1,1)*{g("qu")},0)'
        f['qin'] = f'=IF(AND({g("ok")}=1,{g("tc")}<>2),{g("qu")},0)'
        f['qout'] = f'=IF(AND({g("ok")}=1,{g("tc")}=2),{g("qu")},0)'
        f['qmv'] = f'=IF(AND({g("ok")}=1,{g("tc")}<>3),{g("qu")},0)'
        f['tday'] = f'=IF({g("ok")}=1,{g("sq")}*(EOMONTH({g("du")},0)-{g("du")}+1),0)'
        put(ws, t, r, f, fmts=dict(qu=QTY, sq=QTY, qin=QTY, qout=QTY, qmv=QTY, tday=QTY))
        calc_cell(ws, r, C['sloc'], f'=IF({g("du")}=0,"",INDEX(库房,1)&"")', GEN)
        chain = datechk(g('date'), g('du'), before='（开账以前的不算；开账那天在库的货记「期初在库」）')
        chain[1:1] = [(f'AND({g("du")}=0,{any_})', '没填日期')]
        chain += [(f'AND({g("du")}>0,{g("tc")}<=0)', '类型只选 ' + '、'.join(ST_TYPES)),
                  (f'AND({g("du")}>0,{tr(g("unit"))}="")', '没填客户'),
                  (f'{g("ui")}<0', '客户不在【往来单位】表里'),
                  (f'AND({g("du")}>0,{tr(g("goods"))}="")', '没填货物名称'),
                  (wild(g('goods')), WILD_MSG),
                  (f'AND({g("du")}>0,NOT({qty_ok}))', '重量要填正数'),
                  (f'AND({g("du")}>0,{g("li")}<=0)', '库房要选【基础资料】的库房'),
                  (f'AND({g("tc")}=3,{tr(g("date"))}<>"",{dval(g("date"))}<>开账日)', '注意：期初在库按开账日期算（日期可以不填）')]
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, ','.join(ST_TYPES), f'{C["type"]}{t.r0}:{C["type"]}{t.r1}')
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    dv(ws, '=L_库房', f'{C["sloc"]}{t.r0}:{C["sloc"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['date', 'unit'])


BUILDERS = {ST: build_st}
TIPS = {ST: [ST_T.c['tip']]}
