"""Entry book, 服务收入 (svc): revenue rows without goods — 订单汇总、服务费、仓储费… one row each: 数量×单价＝金额 (淡绿), the
customer owes it from that day (收款 in 资金台帐 clears it); 是否开票 (淡绿＝客户的默认开票) feeds 发票跟踪."""
from ebase import *
from calc import idx, dval, numok
from e_core import vidx
import guide


def build_sv(ws):
    t = SV_T
    C = t.c
    inputs = ['date', 'unit', 'sales', 'no', 'content', 'note'] + ([] if HAS_STORE else ['qty', 'price']) + (['co'] if MULTI else [])
    list_sheet(t, ws, f'{IND_NAME} · {SV}（一笔收入一行：数量×单价＝金额）', guide.SV_NOTE(),
               dict(date=12, co=11, ch=max(12, CH_W), unit=18, sales=9, no=13, content=22, qty=10, price=10, amt=13, inv=7, note=16, tip=30),
               inputs, 'C4', TAB_BLUE, note_h=64, fmts=dict(date=DATE, no=TEXT, qty=QTY, price=MONEY))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('date'))
        f['mi'] = f'=IF({g("du")}<开账日,0,{mon(g("du"))})'
        f['ui'] = '=' + vidx(g('unit'), '单位', '单位有效')
        f['chi'] = f'=IF({tr(g("ch"))}="",0,{idx(g("ch"), "收入项目")})'
        f['qu'] = f'=IF(ISNUMBER({g("qty")}),{g("qty")},0)'
        f['amtu'] = f'=IF(ISNUMBER({g("amt")}),{g("amt")},0)'
        f['invu'] = f'=IF({tr(g("inv"))}="是",1,0)'
        f['bci'] = ('=' + vidx(g('co'), '公司', '公司有效')) if MULTI else '=1'
        inv_ok = f'OR({tr(g("inv"))}="",{tr(g("inv"))}="是",{tr(g("inv"))}="否")'
        f['ok'] = (f'=IF(AND({g("mi")}>=1,{g("mi")}<={N_MON},{g("ui")}>0,{g("chi")}>0,ISNUMBER({g("amt")}),{numok(g("qty"), g("price"))},'
                   f'{g("bci")}>0,{inv_ok}),1,0)')
        put(ws, t, r, f, fmts=dict(amtu=MONEY))
        calc_cell(ws, r, C['ch'], (f'=IF({g("du")}=0,"",IF({g("ui")}>0,IF(INDEX(单位收入项目,{g("ui")})>0,'
                                   f'INDEX(收入项目,INDEX(单位收入项目,{g("ui")})),INDEX(收入项目,1)),INDEX(收入项目,1))&"")'), GEN)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({g("qty")}),ISNUMBER({g("price")})),ROUND({g("qty")}*{g("price")},2),"")', MONEY)
        if HAS_STORE:       # 仓储费: 吨天 of the customer that month × 仓储单价; 装卸费: 入库＋出库 × 装卸单价
            ch_, ui_, mi_ = tr(g('ch')), g('ui'), g('mi')
            tday = (f'SUMIFS(货物_sq,货物_ui,{ui_},货物_mi,"<"&{mi_})*DAY(EOMONTH({g("du")},0))'
                    f'+SUMIFS(货物_tday,货物_ui,{ui_},货物_mi,{mi_})')
            calc_cell(ws, r, C['qty'], (f'=IF(OR({ui_}<=0,{mi_}<1,{mi_}>{N_MON}),"",IF({ch_}="{STORE_FEE}",{tday},'
                                        f'IF({ch_}="{STORE_MOVE}",SUMIFS(货物_qmv,货物_ui,{ui_},货物_mi,{mi_}),"")))'), QTY)
            pr = lambda nm_: f'IF(N(INDEX({nm_},{ui_}))=0,"",N(INDEX({nm_},{ui_})))'
            calc_cell(ws, r, C['price'], (f'=IF({ui_}<=0,"",IF({ch_}="{STORE_FEE}",{pr("单位仓储单价")},'
                                          f'IF({ch_}="{STORE_MOVE}",{pr("单位装卸单价")},"")))'), '#,##0.00##')
        calc_cell(ws, r, C['inv'], f'=IF({g("ui")}>0,IF(INDEX(单位开票,{g("ui")})=1,"是","否"),"")', GEN)
        if MULTI:
            calc_cell(ws, r, C['co'], f'=IF({g("du")}=0,"",INDEX(公司,1)&"")', GEN)
        chain = datechk(g('date'), g('du'), before='（开账以前的，不算）')
        filled = (g('unit'), g('no'), g('content')) if HAS_STORE else (g('unit'), g('qty'), g('price'))
        chain[1:1] = [(f'AND({g("du")}=0,COUNTA({",".join(filled)})>0)', '没填日期')]
        chain += [(f'AND({g("du")}>0,{tr(g("unit"))}="")', '没填客户'),
                  (f'{g("ui")}<0', '客户不在【往来单位】表里'),
                  (f'AND({g("du")}>0,{g("chi")}<=0)', '收入项目要选【基础资料】的收入项目'),
                  (f'NOT({numok(g("qty"), g("price"))})', '数量、单价要填数字'),
                  (f'AND({g("du")}>0,NOT(ISNUMBER({g("amt")})))', '金额要填数字（单价空着时自己填金额）'),
                  (f'NOT({inv_ok})', '开票只填 是 或 否')]
        if MULTI:
            chain.append((f'AND({g("du")}>0,{g("bci")}<=0)', '公司不在【基础资料】的公司里'))
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    dv(ws, '=L_收入项目', f'{C["ch"]}{t.r0}:{C["ch"]}{t.r1}')
    dv(ws, '是,否', f'{C["inv"]}{t.r0}:{C["inv"]}{t.r1}')
    if MULTI:
        dv(ws, '=L_公司', f'{C["co"]}{t.r0}:{C["co"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['date'])


BUILDERS = {SV: build_sv}
TIPS = {SV: [SV_T.c['tip']]}
