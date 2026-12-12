"""Entry book, production sheet 生产记录: one row per 领料 (materials taken into production), 产出 (finished goods made) or 退料.
The cost of the month's output (领料＋制造费用, the month's 在产品 carried in) is worked out in the report book and spread over the
output by 数量×分配系数."""
from ebase import *
from calc import code_of, idx, dval, numok
from e_core import vidx
from e_inv import item_of
import guide


def build_sc(ws):
    t = SC_T
    C = t.c
    list_sheet(t, ws, f'{IND_NAME} · 生产记录（领料、产出一行一个商品）', guide.SC_NOTE(),
               dict(date=12, co=11, type=7, item=16, iname=18, iunit=6, qty=10, loc=8, coef=9, batch=12, memo=22, tip=30),
               ['date', 'type', 'item', 'qty', 'batch', 'memo'] + (['co'] if MULTI else []), 'C4', TAB_PURPLE, note_h=64,
               fmts=dict(date=DATE, qty=QTY, batch=TEXT))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('date'))
        f['mi'] = f'=IF({g("du")}<开账日,0,{mon(g("du"))})'
        f['tc'] = '=' + code_of(g('type'), SC_TYPES)
        f['ii'] = '=' + item_of(g('item'))
        f['kc'] = f'=IF({g("ii")}>0,INDEX(商品类型码,{g("ii")}),0)'
        f['qu'] = f'=IF(ISNUMBER({g("qty")}),{g("qty")},0)'
        f['li'] = f'=IF({tr(g("loc"))}="",0,{idx(g("loc"), "位置")})'
        f['cf'] = f'=IF({g("tc")}=2,IF(ISNUMBER({g("coef")}),{g("coef")},1),0)'
        f['bci'] = ('=' + vidx(g('co'), '公司', '公司有效')) if MULTI else '=1'
        tc, kc = g('tc'), g('kc')
        mat_ok = f'OR({tc}=2,{kc}=1,{kc}=2)'
        out_ok = f'OR({tc}<>2,{kc}=3)'
        coef_ok = f'OR({tc}<>2,AND(ISNUMBER({g("coef")}),N({g("coef")})>0))'
        f['ok'] = (f'=IF(AND({g("mi")}>=1,{g("mi")}<={N_MON},{tc}>0,{g("ii")}>0,ISNUMBER({g("qty")}),N({g("qty")})>0,{g("li")}>0,'
                   f'{mat_ok},{out_ok},{coef_ok},{g("bci")}>0),1,0)')
        put(ws, t, r, f)
        auto(ws, r, C['iname'], f'=IF({g("ii")}>0,INDEX(商品名称,{g("ii")})&"","")', None)
        auto(ws, r, C['iunit'], f'=IF({g("ii")}>0,INDEX(商品单位,{g("ii")})&"","")', None)
        calc_cell(ws, r, C['loc'], f'=IF({g("ii")}>0,INDEX(位置,IF({tc}=2,产出位置,领料位置))&"","")', GEN)
        calc_cell(ws, r, C['coef'], f'=IF(AND({tc}=2,{g("ii")}>0),INDEX(商品系数,{g("ii")}),"")', GEN)
        if MULTI:
            calc_cell(ws, r, C['co'], f'=IF({g("du")}=0,"",INDEX(公司,1)&"")', GEN)
        chain = datechk(g('date'), g('du'), before='（开账以前的，不算）')
        chain[1:1] = [(f'AND({g("du")}=0,COUNTA({g("type")},{g("item")},{g("qty")})>0)', '没填日期')]
        chain += [(f'AND({g("du")}>0,{tc}<=0)', '类型只选 ' + '、'.join(SC_TYPES)),
                  (f'AND({g("du")}>0,{g("ii")}=0)', '没填商品'),
                  (f'{g("ii")}<0', '商品不在【商品】表里'),
                  (f'AND({g("du")}>0,OR(NOT(ISNUMBER({g("qty")})),N({g("qty")})<=0))', '数量填正数'),
                  (f'AND({g("ii")}>0,{g("li")}<=0)', '位置要选【基础资料】的库存位置'),
                  (f'AND({g("ii")}>0,{tc}=2,{kc}<>3)', '产出的商品，【商品】表的类型要是「产品」'),
                  (f'AND({g("ii")}>0,OR({tc}=1,{tc}=3),{kc}<>1,{kc}<>2)', '领料、退料的商品，【商品】表的类型要是「原料」或「包材」'),
                  (f'NOT({coef_ok})', '分配系数要填正数')]
        if MULTI:
            chain.append((f'AND({g("du")}>0,{g("bci")}<=0)', '公司不在【基础资料】的公司里'))
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, ','.join(SC_TYPES), f'{C["type"]}{t.r0}:{C["type"]}{t.r1}')
    dv(ws, '=L_商品', f'{C["item"]}{t.r0}:{C["item"]}{t.r1}', stop=False)
    dv(ws, '=L_位置', f'{C["loc"]}{t.r0}:{C["loc"]}{t.r1}')
    if MULTI:
        dv(ws, '=L_公司', f'{C["co"]}{t.r0}:{C["co"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['date'])


BUILDERS = {SC: build_sc}
TIPS = {SC: [SC_T.c['tip']]}
