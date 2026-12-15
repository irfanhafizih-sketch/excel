"""录入本 (b 系统导入版): 导入字段对照、导入-商品／订单／出库／入库／库存 (system exports pasted at A4), 订单补充."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout_wd import *
from calc_wd import esc, tr, idx, mon, numok, code_of, wild, dval, skey, num, isnumtxt, datev
from ebase_wd import *

PASTE_NOTES = {
    DS: '系统的商品资料（商品档案）：要有商品编码、品牌两栏。出库、入库、库存导出的表没有品牌栏时，按商品编码到这里找品牌；出库没有成本时用这里的参考成本×数量。'
        '整张从 A4 贴（连表头），以后有新商品接着往下贴（同一个编码只认第一次）。',
    DO: '系统的销售订单（订单明细一个商品一行，或订单列表一单一行，都可以）：同一个订单号的几行算一张订单，金额加起来＝合同金额（含国补）。整张从 A4 贴，'
        '下个月接着往下贴（同一批里一模一样的行照算，再贴一次的整批不算）。系统的订金、已收栏不用（收款以资金流水为准）。没有门店栏的，在表头那一行的右边填门店。'
        '订单改了金额：在【订单补充】填合同金额调整。',
    DX: '系统的销售出库（送货、交付）明细：出库日期那天算收入（销售金额）和成本，按这一行的门店、品牌（没有门店栏按订单的门店；没有品牌栏按商品编码找）。'
        '退货：单据类型写了「退」的行，金额、成本按负数算（导出本来就是负数的照负数）。整张从 A4 贴，接着往下贴。订单号要先在【导入-订单】或【订单补充】里有。',
    DR: '系统的采购入库（进货、退货）明细：入库日期那天算进那个品牌的库存，也记欠这个供应商的货款（供应商在【往来单位】的名称或「系统里的名称」里找，'
        '找不到的记到「往来单位表里没有的供应商」）。退货：单据类型写了「退」的行按负数。整张从 A4 贴，接着往下贴。开账以前的进货不算。',
    DK: '系统的库存余额（库存汇总）：最好按品牌汇总一个品牌一行；按商品导出也可以（按商品编码找品牌）。每个月底贴一次，跟账上的品牌库存比（报表本【品牌库存周转】）。'
        '导出没有日期栏的，在表头那一行的右边填这一批是哪天的库存。只是核对用，不改账上的库存（要改在【库存调整】记）。',
}


# ---------------------------------------------------------------- 导入字段对照
def build_dz(ws):
    CUR[0] = DZ
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{VER_NAME} · 导入字段对照（系统导出的表贴在哪里、每一栏对到模板的哪个字段）', 'G')
    note(ws, '这次没有拿到系统真正导出的表，下面「示例字段名」是我们设想的常见名字（只是示例，不是你们系统的）。第一次贴之前，把系统导出的表头跟这里对一下：'
             '名字不一样的，在「你的系统实际字段名」填导出表头上的名字（照抄，一个字都不能差）；空着＝按示例里的名字找（左边的先找）。贴好以后看「最近一次贴的表头里'
             '找到了吗」：必须有的字段没找到，那一张表的资料都不算。导出的表每一张都从 A4 开始贴（连表头；标题、合计行一起贴也可以），A～AD 是贴的地方，'
             'AE 永远空着，右边是模板自己算的。', 'G', height=88)
    for s in IMP_SHEETS:
        fields = IMP[s]['fields']
        r_title = DZ_ROW[(s, fields[0][0])] - 2
        c = ws.cell(r_title, 1, f'【{s}】' + PASTE_NOTES[s])
        c.font = F_SECTION
        c.alignment = A_WRAP
        ws.merge_cells(f'A{r_title}:G{r_title}')
        ws.row_dimensions[r_title].height = 48
        heads(ws, r_title + 1, 'A', ['表', '模板里的字段', '必须有', '示例字段名（我们设想的，左边的先找）', '你的系统实际字段名（照导出的表头填；空着＝按示例找）',
                                     '最近一次贴的表头里找到了吗', '说明'], height=44)
        C, H = IMP_COL[s], IMP_H[s]
        cap = IMP[s]['cap']
        hk = f"'{s}'!${C['hk']}${R0}:${C['hk']}${R0 + cap - 1}"
        last_k = f'MAX({hk})'
        for k, zh, need, names, expl in fields:
            r = DZ_ROW[(s, k)]
            plain(ws, r, 'A', s)
            plain(ws, r, 'B', zh)
            plain(ws, r, 'C', '是' if need else '')
            plain(ws, r, 'D', '／'.join(names), wrap=True)
            inp(ws, r, 'E', None, TEXT)
            pcol = f"'{s}'!${H['p_' + k]}${R0}:${H['p_' + k]}${R0 + N_HDR - 1}"
            hrow = f"INDEX('{s}'!${H['h_row']}${R0}:${H['h_row']}${R0 + N_HDR - 1},MAX(1,MIN({last_k},{N_HDR})))"
            pos = f'INDEX({pcol},MAX(1,MIN({last_k},{N_HDR})))'
            hdr_txt = f"INDEX('{s}'!$A${R0}:${PASTE_LAST}${R0 + cap - 1},MAX(1,{hrow}),MAX(1,MIN({pos},{PASTE_MISS - 1})))&\"\""
            auto(ws, r, 'F', f'=IF({last_k}=0,"还没贴",IF({pos}={PASTE_MISS},"{"没找到（必须有）" if need else "没有（可以没有）"}",'
                             f'"找到：第"&{pos}&"栏「"&{hdr_txt}&"」"))')
            plain(ws, r, 'G', expl, wrap=True)
            ws.row_dimensions[r].height = 30
    last = DZ_LAST
    cf_bad(ws, f'F5:F{last}', 'LEFT($F5,3)="没找到"')
    cf_good(ws, f'F5:F{last}', 'LEFT($F5,2)="找到"')
    widths(ws, {'A': 11, 'B': 12, 'C': 7, 'D': 34, 'E': 30, 'F': 30, 'G': 40})
    ws.freeze_panes = 'A3'
    landscape_print(ws)


# ---------------------------------------------------------------- the import sheets
def build_paste(ws, s):
    CUR[0] = s
    C, H = IMP_COL[s], IMP_H[s]
    cap = IMP[s]['cap']
    r1 = R0 + cap - 1
    ins, vis, hid = IMP_SPEC[s]
    ws.sheet_properties.tabColor = TAB_PURPLE
    tipc = C['tip']
    title(ws, f'{VER_NAME} · {s}（系统导出的整张表从 A4 贴）', tipc)
    note(ws, PASTE_NOTES[s] + ' 每一栏对到哪个字段见【导入字段对照】。', tipc, height=70)
    ws.freeze_panes = 'A4'
    for c in range(1, PASTE_MISS):
        ws.column_dimensions[CL(c)].width = 12
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions[CL(PASTE_MISS)].width = 2
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{PASTE_LAST}，连表头），下一次接着往下贴')
    c3.font = F_NOTE
    for k, h in ins:
        head(ws, 3, C[k], h)
    for k, h in vis:
        head(ws, 3, C[k], h)
    for k, h in hid:
        head(ws, 3, C[k], h, helper=True)
    ws.row_dimensions[3].height = 72
    P = Paste(ws, s, C, H, r1)
    P.header_table()
    fmts = dict(du=DATE, r_date=DATE, r_amt=MONEY, r_gb=MONEY, r_cost=MONEY, va=MONEY, vg=MONEY, vc=MONEY, qty=QTY,
                c_date=DATE, key=GEN, okey=GEN, okk=GEN, ckey=GEN, ckk=GEN, braw=GEN, dkey=GEN, c_shop=GEN, c_supp=GEN)
    for r in range(R0, r1 + 1):
        g = lambda k: f'${C[k]}{r}'
        f = dict(P.base(r))
        data = P.data(r)
        for k, _ in ins:
            inp(ws, r, C[k], None, DATE if k == 'in_date' else None)
        if s == DS:
            f.update(_ds(P, g, r, data))
        elif s == DO:
            f.update(_do(P, g, r, data))
        elif s == DX:
            f.update(_dx(P, g, r, data))
        elif s == DR:
            f.update(_dr(P, g, r, data))
        else:
            f.update(_dk(P, g, r, data))
        for k, v in f.items():
            if k == 'tip':
                continue
            if k in dict(vis):
                auto(ws, r, C[k], v, fmts.get(k))
            else:
                helper(ws, r, C[k], v, fmts.get(k, INT))
        auto(ws, r, tipc, f['tip'])
        helper(ws, r, C['err'], '=' + red_of(g('tip')), INT)
    counts(ws, tipc, C['err'], R0, r1)
    tip_rules(ws, tipc, R0, r1)
    for k, _ in hid:
        ws.column_dimensions[C[k]].hidden = True
    gap = CL(CI(tipc) + 1)
    ws.column_dimensions[gap].width = 2
    widths(ws, {C[k]: 14 for k, _ in vis if k != 'tip'})
    for k, _ in ins:
        ws.column_dimensions[C[k]].width = 16
    if 'r_date' in C:
        date_widths(ws, [C['r_date']], 12)
    # names the other sheets and the report book use
    rng = lambda k: f"'{s}'!${C[k]}${R0}:${C[k]}${r1}"
    if s == DS:
        nm('商品码键', rng('ckk'))
        nm('商品品牌序', rng('bq'))
        nm('商品参考成本', rng('vc'))
    elif s == DO:
        nm('导出订单键', rng('okk'))
        nm('导出订单序', rng('oq'))
        nm('导出门店序', rng('sq'))
        helper(ws, 2, C['nfirst'], f'=MAX({rng("nfirst")})', INT)
        nm('导出订单数', f"'{s}'!${C['nfirst']}$2")
    return P


def _brand(P, g, r, data):
    """品牌: the row's brand text, else the product's brand (by 商品编码), else 认不出品牌记到"""
    out = {}
    out['braw'] = f'=IF({data},{P.t("brand", r)},"")'
    pos = f'IFERROR(MATCH({esc(skey(P.v("code", r)))},商品码键,0),0)'
    out['bq0'] = (f'=IF(NOT({data}),0,IF({g("braw")}<>"",{brand_raw(g("braw"))},IF({P.t("code", r)}<>"",'
                  f'IF({pos}>0,INDEX(商品品牌序,{pos}),0),0)))')
    out['bq'] = f'=IF(NOT({data}),0,IF({g("bq0")}>0,{g("bq0")},IF(其他品牌序>0,其他品牌序,-1)))'
    return out


def _ds(P, g, r, data):
    f = {'ok0': f'=IF({data},1,0)',
         'ckey': f'=IF(AND({g("ok0")}=1,{P.t("code", r)}<>""),{skey(P.v("code", r))},"")'}
    prior = '0' if r == R0 else f'IFERROR(MATCH({esc(g("ckey"))},${P.C["ckey"]}${R0}:{P.C["ckey"]}{r - 1},0),0)'
    f['first'] = f'=IF({g("ckey")}="",0,IF({prior}=0,1,0))'
    f['bq0'] = f'=IF({g("ok0")}=1,{brand_raw(P.t("brand", r))},0)'
    f['bq'] = f'=IF({g("ckey")}="",0,IF({g("bq0")}>0,{g("bq0")},IF(其他品牌序>0,其他品牌序,-1)))'
    f['vc'] = f'=IF({g("ok0")}=1,{num(P.v("cost", r))},0)'
    f['ok'] = f'=IF(AND({g("ok0")}=1,{g("ckey")}<>"",{g("first")}=1,{g("bq")}>0),1,0)'
    f['ckk'] = f'=IF({g("ok")}=1,{g("ckey")},"")'
    f['r_code'] = f'=IF({g("ok0")}=1,{P.t("code", r)},"")'
    f['r_brand'] = f'=IF({g("bq")}>0,INDEX(品牌名单,{g("bq")})&"","")'
    f['r_cost'] = f'=IF({g("ok0")}=1,{g("vc")},"")'
    f['tip'] = codechain(P.head_tips(r) + [
        (f'AND({g("ok0")}=1,{g("ckey")}="")', '没有商品编码'),
        (f'AND({g("ckey")}<>"",{g("first")}=0)', '（重复：上面已经有这个编码，只认上面那一行）'),
        (f'AND({g("ckey")}<>"",{g("bq")}<0)', '品牌认不出（基础资料①「认不出的品牌记到」没填对）'),
        (f'AND({g("ckey")}<>"",{g("bq0")}<=0)', '注意：品牌认不出，记到基础资料①设的品牌'),
        (f'AND({g("ok0")}=1,NOT({isnumtxt(P.v("cost", r))}))', '注意：参考成本不是数字（按 0 算）')], empty_if=f'COUNTA({P.row(r)})=0')
    return f


def _do(P, g, r, data):
    f = {}
    f['c_shop'] = P.carry('c_shop', 'in_shop', r)
    f['du'] = f'=IF({data},{datev(P.v("date", r))},0)'
    f['key'] = (f'=IF({data},{P.t("no", r)}&"|"&{P.t("code", r)}&"|"&{num(P.v("qty", r))}&"|"&{num(P.v("amt", r))}&"|"&{g("du")},"")')
    st = P.t('st', r)
    f['void'] = (f'=IF({data},IF(OR(' + ','.join(f'ISNUMBER(SEARCH("{w}",{st}))' for w in ('作废', '取消', '关闭')) + '),1,0),0)')
    f['okey'] = f'=IF(AND({data},{P.t("no", r)}<>""),{skey(P.v("no", r))},"")'
    own = f'IF({P.t("shop", r)}<>"",{shop_of(P.t("shop", r))},IF({g("c_shop")}<>"",{shop_of(g("c_shop"))},0))'
    bcpos = f'IFERROR(MATCH({esc(g("okey"))},补充原键,0),0)'
    f['sq'] = f'=IF({g("okey")}="",0,IF({bcpos}>0,IF(INDEX(补充门店序,{bcpos})>0,INDEX(补充门店序,{bcpos}),{own}),{own}))'
    f['ms'] = f'=IF({g("du")}>0,{mon(g("du"))},0)'
    f['ok'] = (f'=IF(AND({data},{g("du")}>0,{g("okey")}<>"",{isnumtxt(P.v("amt", r))},{P.first(r)},{g("void")}=0,{g("sq")}>0,'
               f'{g("ms")}<={N_MON}),1,0)')
    f['okk'] = f'=IF({g("ok")}=1,{g("okey")},"")'
    C = P.C
    prior = '0' if r == R0 else f'IFERROR(MATCH({esc(g("okk"))},${C["okk"]}${R0}:{C["okk"]}{r - 1},0),0)'
    f['ofirst'] = f'=IF(AND({g("ok")}=1,{prior}=0),1,0)'
    f['frow'] = f'=IF({g("ok")}=0,0,IF({g("ofirst")}=1,{r - R0 + 1},{prior}))'
    f['nfirst'] = f'={g("ofirst")}' if r == R0 else f'=N(${C["nfirst"]}{r - 1})+{g("ofirst")}'
    f['oq'] = (f'=IF({g("ok")}=0,0,IF({g("ofirst")}=1,{g("nfirst")},INDEX(${C["nfirst"]}${R0}:{C["nfirst"]}{max(R0, r - 1)},'
               f'MAX(1,{g("frow")}))))')
    f['va'] = f'=IF({g("ok")}=1,{num(P.v("amt", r))},0)'
    f['vg'] = f'=IF({g("ok")}=1,{num(P.v("gb", r))},0)'
    f['r_date'] = f'=IF({g("du")}>0,{g("du")},"")'
    f['r_no'] = f'=IF({data},{P.t("no", r)},"")'
    f['r_cust'] = f'=IF({data},{P.t("cust", r)},"")'
    f['r_shop'] = f'=IF({g("sq")}>0,INDEX(店铺名单,{g("sq")})&"","")'
    f['r_amt'] = f'=IF({g("ok")}=1,{g("va")},"")'
    f['r_gb'] = f'=IF(AND({g("ok")}=1,{g("vg")}<>0),{g("vg")},"")'
    f['tip'] = codechain(P.head_tips(r) + [
        (f'AND({data},{P.t("date", r)}<>"",{g("du")}=0)', '认不出订单日期'),
        (f'AND({data},{g("du")}=0)', '没有订单日期'),
        (f'AND({data},{g("okey")}="")', '没有订单号'),
        (f'AND({data},NOT({P.first(r)}))', '（重复贴的，不算）'),
        (f'AND({data},{g("void")}=1)', '（作废、取消、关闭的单，不算）'),
        (f'AND({data},NOT({isnumtxt(P.v("amt", r))}))', '金额不是数字'),
        (f'AND({data},{g("sq")}<0)', '认不出门店：在基础资料②填「系统里的名称」'),
        (f'AND({data},{g("sq")}=0)', '没有门店：在右边或【订单补充】填门店'),
        (f'AND({data},{g("ms")}>{N_MON})', MON_MSG),
        (f'AND({g("ok")}=1,{g("ofirst")}=1,{P.t("cust", r)}="")', '注意：没有客户名（可以在订单补充填）')], empty_if=f'COUNTA({P.row(r)})=0')
    return f


def _dx(P, g, r, data):
    f = {}
    f['c_shop'] = P.carry('c_shop', 'in_shop', r)
    f['du'] = f'=IF({data},{datev(P.v("date", r))},0)'
    f['ret'] = f'=IF({data},IF(ISNUMBER(SEARCH("退",{P.t("typ", r)})),1,0),0)'
    f['key'] = (f'=IF({data},{P.t("no", r)}&"|"&{P.t("dno", r)}&"|"&{g("du")}&"|"&{P.t("code", r)}&"|"&{num(P.v("qty", r))}&"|"'
                f'&{num(P.v("amt", r))},"")')
    f['okey'] = (f'=IF({data},IF({P.t("no", r)}<>"",{skey(P.v("no", r))},IF({P.t("dno", r)}<>"",{skey(P.v("dno", r))},"")),"")')
    pa = f'IFERROR(MATCH({esc(g("okey"))},导出订单键,0),0)'
    pb = f'IFERROR(MATCH({esc(g("okey"))},补充订单键,0),0)'
    f['oq'] = f'=IF({g("okey")}="",0,IF({pa}>0,INDEX(导出订单序,{pa}),IF({pb}>0,INDEX(补充订单序,{pb}),-1)))'
    f['osq'] = f'=IF({g("oq")}<=0,0,IF({pa}>0,INDEX(导出门店序,{pa}),IF({pb}>0,INDEX(补充门店序,{pb}),0)))'
    own = f'IF({P.t("shop", r)}<>"",{shop_of(P.t("shop", r))},IF({g("c_shop")}<>"",{shop_of(g("c_shop"))},0))'
    f['sq'] = f'=IF(NOT({data}),0,IF({own}<>0,{own},{g("osq")}))'
    f.update(_brand(P, g, r, data))
    f['md'] = f'=IF({g("du")}>0,{mon(g("du"))},{FAR})'
    f['qty'] = f'=IF({data},{num(P.v("qty", r))},0)'
    pos = f'IFERROR(MATCH({esc(skey(P.v("code", r)))},商品码键,0),0)'
    f['cq'] = f'=IF(AND({data},{P.t("code", r)}<>""),{pos},0)'
    sgn = f'IF(OR({g("ret")}=1,{num(P.v("amt", r))}<0),-1,1)'
    ref = f'IF({g("cq")}>0,INDEX(商品参考成本,{g("cq")}),0)'
    rate = f'IF({g("bq")}>0,INDEX(品牌成本率,{g("bq")}),0)'
    cost_raw = (f'IF({P.t("cost", r)}<>"",{num(P.v("cost", r))},IF({P.t("ucost", r)}<>"",{num(P.v("ucost", r))}*ABS({g("qty")}),'
                f'IF(AND({ref}>0,{g("qty")}<>0),{ref}*ABS({g("qty")}),IF({rate}>0,ABS({num(P.v("amt", r))})*{rate},""))))')
    f['ok'] = (f'=IF(AND({data},{g("du")}>0,{P.first(r)},{g("oq")}>0,{g("sq")}>0,{g("bq")}>0,{isnumtxt(P.v("amt", r))},'
               f'{g("md")}<={N_MON}),1,0)')
    f['va'] = f'=IF({g("ok")}=1,{sgn}*ABS({num(P.v("amt", r))}),0)'
    f['vc'] = f'=IF({g("ok")}=1,IF({cost_raw}="",0,{sgn}*ABS(ROUND({cost_raw},2))),0)'
    f['dkey'] = f'=IF({g("ok")}=1,IF({P.t("dno", r)}<>"",{skey(P.v("dno", r))},{g("okey")}&"|"&{g("du")}),"")'
    C = P.C
    prior = '0' if r == R0 else f'IFERROR(MATCH({esc(g("dkey"))},${C["dkey"]}${R0}:{C["dkey"]}{r - 1},0),0)'
    f['dfirst'] = f'=IF({g("dkey")}="",0,IF({prior}=0,1,0))'
    src = (f'IF({P.t("cost", r)}<>"","导出成本",IF({P.t("ucost", r)}<>"","成本单价×数量",IF(AND({ref}>0,{g("qty")}<>0),"商品参考成本",'
           f'IF({rate}>0,"按成本率","没有成本"))))')
    f['r_date'] = f'=IF({g("du")}>0,{g("du")},"")'
    f['r_no'] = f'=IF({data},{P.t("no", r)},"")'
    f['r_shop'] = f'=IF({g("sq")}>0,INDEX(店铺名单,{g("sq")})&"","")'
    f['r_brand'] = f'=IF({g("bq")}>0,INDEX(品牌名单,{g("bq")})&"","")'
    f['r_amt'] = f'=IF({g("ok")}=1,{g("va")},"")'
    f['r_cost'] = f'=IF({g("ok")}=1,{g("vc")},"")'
    f['r_src'] = f'=IF({g("ok")}=1,{src},"")'
    f['tip'] = codechain(P.head_tips(r) + [
        (f'AND({data},{P.t("date", r)}<>"",{g("du")}=0)', '认不出出库日期'),
        (f'AND({data},{g("du")}=0)', '没有出库日期'),
        (f'AND({data},NOT({P.first(r)}))', '（重复贴的，不算）'),
        (f'AND({data},{g("okey")}="")', '没有订单号（也没有出库单号）'),
        (f'AND({data},{g("oq")}<0)', '订单号在【导入-订单】【订单补充】里都找不到：先贴订单，或在订单补充加这一单'),
        (f'AND({data},{g("sq")}<0)', '认不出门店：在基础资料②填「系统里的名称」'),
        (f'AND({data},{g("sq")}=0)', '没有门店：右边填门店，或订单要有门店'),
        (f'AND({data},NOT({isnumtxt(P.v("amt", r))}))', '销售金额不是数字'),
        (f'AND({data},{g("bq")}<0)', '品牌认不出（基础资料①「认不出的品牌记到」没填对）'),
        (f'AND({data},{g("du")}>0,{g("md")}>{N_MON})', MON_MSG),
        (f'AND({g("ok")}=1,{g("bq0")}<=0)', '注意：品牌认不出，记到基础资料①设的品牌'),
        (f'AND({g("ok")}=1,{cost_raw}="")', '注意：没有成本（按 0 算）'),
        (f'AND({g("ok")}=1,{g("du")}<开账日)', '（开账前交的货：不算本账收入、成本，只算客户还欠多少）')], empty_if=f'COUNTA({P.row(r)})=0')
    return f


def _dr(P, g, r, data):
    f = {}
    f['c_supp'] = P.carry('c_supp', 'in_supp', r)
    f['du'] = f'=IF({data},{datev(P.v("date", r))},0)'
    f['ret'] = f'=IF({data},IF(ISNUMBER(SEARCH("退",{P.t("typ", r)})),1,0),0)'
    f['key'] = (f'=IF({data},{P.t("dno", r)}&"|"&{g("du")}&"|"&{P.t("supp", r)}&"|"&{P.t("code", r)}&"|"&{num(P.v("qty", r))}&"|"'
                f'&{num(P.v("amt", r))},"")')
    stext = f'IF({P.t("supp", r)}<>"",{P.t("supp", r)},{g("c_supp")})'
    f['uq'] = f'=IF({data},MAX(0,{unit_of(stext, alias=True)}),0)'
    f.update(_brand(P, g, r, data))
    f['mi'] = f'=IF({g("du")}>0,{mon(g("du"))},0)'
    sgn = f'IF(OR({g("ret")}=1,{num(P.v("amt", r))}<0),-1,1)'
    f['ok'] = (f'=IF(AND({data},{g("du")}>=开账日,{g("mi")}<={N_MON},{P.first(r)},{isnumtxt(P.v("amt", r))},{g("bq")}>0),1,0)')
    f['va'] = f'=IF({g("ok")}=1,{sgn}*ABS({num(P.v("amt", r))}),0)'
    f['dkey'] = (f'=IF({g("ok")}=1,IF({P.t("dno", r)}<>"",{skey(P.v("dno", r))},"@"&{g("du")})&"|"&{g("uq")},"")')
    C = P.C
    prior = '0' if r == R0 else f'IFERROR(MATCH({esc(g("dkey"))},${C["dkey"]}${R0}:{C["dkey"]}{r - 1},0),0)'
    f['dfirst'] = f'=IF({g("dkey")}="",0,IF({prior}=0,1,0))'
    f['r_date'] = f'=IF({g("du")}>0,{g("du")},"")'
    f['r_supp'] = f'=IF({g("uq")}>0,INDEX(单位名单,{g("uq")})&"",IF({data},{stext},""))'
    f['r_brand'] = f'=IF({g("bq")}>0,INDEX(品牌名单,{g("bq")})&"","")'
    f['r_amt'] = f'=IF({g("ok")}=1,{g("va")},"")'
    f['tip'] = codechain(P.head_tips(r) + [
        (f'AND({data},{P.t("date", r)}<>"",{g("du")}=0)', '认不出入库日期'),
        (f'AND({data},{g("du")}=0)', '没有入库日期'),
        (f'AND({data},{g("du")}>0,{g("du")}<开账日)', '（开账以前的进货：算在期初库存、往来单位期初，这里不算）'),
        (f'AND({data},{g("mi")}>{N_MON})', MON_MSG),
        (f'AND({data},NOT({P.first(r)}))', '（重复贴的，不算）'),
        (f'AND({data},NOT({isnumtxt(P.v("amt", r))}))', '金额不是数字'),
        (f'AND({data},{g("bq")}<0)', '品牌认不出（基础资料①「认不出的品牌记到」没填对）'),
        (f'AND({g("ok")}=1,{stext}="")', '注意：没有供应商（应付记到「往来单位表里没有的供应商」）'),
        (f'AND({g("ok")}=1,{g("uq")}=0)', '注意：供应商不在往来单位里（应付记到「往来单位表里没有的供应商」）'),
        (f'AND({g("ok")}=1,{g("bq0")}<=0)', '注意：品牌认不出，记到基础资料①设的品牌')], empty_if=f'COUNTA({P.row(r)})=0')
    return f


def _dk(P, g, r, data):
    f = {}
    f['c_date'] = P.carry('c_date', 'in_date', r, date=True)
    f['du'] = f'=IF({data},IF({datev(P.v("date", r))}>0,{datev(P.v("date", r))},N({g("c_date")})),0)'
    f['key'] = (f'=IF({data},{g("du")}&"|"&{P.t("code", r)}&"|"&{P.t("brand", r)}&"|"&{P.t("wh", r)}&"|"&{num(P.v("amt", r))},"")')
    f.update(_brand(P, g, r, data))
    f['sm'] = f'=IF({g("du")}>0,{mon(g("du"))},0)'
    f['ok'] = (f'=IF(AND({data},{g("du")}>0,{P.first(r)},{isnumtxt(P.v("amt", r))},{g("bq")}>0,{g("sm")}>=0,{g("sm")}<={N_MON}),1,0)')
    f['va'] = f'=IF({g("ok")}=1,{num(P.v("amt", r))},0)'
    f['r_date'] = f'=IF({g("du")}>0,{g("du")},"")'
    f['r_brand'] = f'=IF({g("bq")}>0,INDEX(品牌名单,{g("bq")})&"","")'
    f['r_amt'] = f'=IF({g("ok")}=1,{g("va")},"")'
    f['tip'] = codechain(P.head_tips(r) + [
        (f'AND({data},{g("du")}=0)', '不知道是哪天的库存：在表头那一行的右边填日期'),
        (f'AND({data},{g("du")}>0,{g("sm")}<0)', '（开账以前的库存，不算）'),
        (f'AND({data},{g("sm")}>{N_MON})', MON_MSG),
        (f'AND({data},NOT({P.first(r)}))', '（重复贴的，不算）'),
        (f'AND({data},NOT({isnumtxt(P.v("amt", r))}))', '库存金额不是数字'),
        (f'AND({data},{g("bq")}<0)', '品牌认不出（基础资料①「认不出的品牌记到」没填对）'),
        (f'AND({g("ok")}=1,{g("bq0")}<=0)', '注意：品牌认不出，记到基础资料①设的品牌')], empty_if=f'COUNTA({P.row(r)})=0')
    return f


# ---------------------------------------------------------------- 订单补充
def build_bc(ws):
    t = BC_T
    C = t.c
    CUR[0] = BC
    list_sheet(t, ws, f'{VER_NAME} · 订单补充（国补、开账前已收、导出里没有的订单）',
               '一个订单一行。导出里有的订单：填国补金额（系统没有国补栏时）、开账前已收、开账前国补已到；门店填了就按这里的门店（导出没有门店时）；订单后来改了金额填「合同金额调整」'
               '（加了填正数、减了填负数）。导出里没有的订单（零售小单、系统外的单）：签单日期、客户、门店、合同金额（填在合同金额调整栏）都要填，出库也要能对到这个订单号。',
               dict(no=14, d=12, cust=16, shop=8, adj=14, gb=12, pp=13, pg=13, note=20, tip=34),
               ['no', 'd', 'cust', 'shop', 'adj', 'gb', 'pp', 'pg', 'note'], 'B4', TAB_GREEN, note_h=60, hdr_h=58,
               fmts=dict(no=TEXT, d=DATE, adj=MONEY, gb=MONEY, pp=MONEY, pg=MONEY))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['key'] = f'=IF({tr(g("no"))}="","",{skey(g("no"))})'
        prior = '0' if r == t.r0 else f'IFERROR(MATCH({esc(g("key"))},${C["key"]}${t.r0}:{C["key"]}{r - 1},0),0)'
        f['first'] = f'=IF({g("key")}="",0,IF({prior}=0,1,0))'
        f['frow'] = f'=IF({g("key")}="",0,IFERROR(MATCH({esc(g("key"))},导出订单键,0),0))'
        f['inx'] = f'=IF({g("frow")}>0,1,0)'
        f['du'] = '=' + dval(g('d'))
        f['ms'] = f'=IF({g("du")}>0,{mon(g("du"))},0)'
        f['sq'] = '=' + shop_of(g('shop'))
        nums = numok(g('adj'), g('gb'), g('pp'), g('pg'))
        need_new = f'AND({g("du")}>0,{tr(g("cust"))}<>"",{g("sq")}>0,{g("ms")}<={N_MON})'
        f['ok'] = f'=IF(AND({g("key")}<>"",{g("first")}=1,{nums},{g("sq")}>=0,OR({g("inx")}=1,{need_new})),1,0)'
        newf = f'IF(AND({g("ok")}=1,{g("inx")}=0),1,0)'
        f['nnew'] = f'={newf}' if r == t.r0 else f'=N(${C["nnew"]}{r - 1})+{newf}'
        f['oq'] = f'=IF({g("ok")}=0,0,IF({g("inx")}=1,INDEX(导出订单序,{g("frow")}),导出订单数+{g("nnew")}))'
        f['okk'] = f'=IF({g("ok")}=1,{g("key")},"")'
        for k, src in (('va', 'adj'), ('vg', 'gb'), ('vp', 'pp'), ('vq', 'pg')):
            f[k] = f'=IF({g("ok")}=1,N({g(src)}),0)'
        put(ws, t, r, f, fmts=dict(key=GEN, okk=GEN, du=DATE, va=MONEY, vg=MONEY, vp=MONEY, vq=MONEY))
        filled = f'COUNTA({g("no")}:{g("note")})>0'
        chain = [(f'AND({filled},{g("key")}="")', '没填订单号'),
                 (f'AND({g("key")}<>"",{g("first")}=0)', '订单号跟上面重复（一个订单只填一行）'),
                 (f'NOT({nums})', '金额要填数字'),
                 (f'{g("sq")}<0', '门店不在【基础资料】②里'),
                 (f'AND({tr(g("d"))}<>"",{g("du")}=0)', DATE_BAD),
                 (f'AND({g("key")}<>"",{g("inx")}=0,{g("du")}=0)', '导出里没有这一单：要填签单日期'),
                 (f'AND({g("key")}<>"",{g("inx")}=0,{tr(g("cust"))}="")', '导出里没有这一单：要填客户'),
                 (f'AND({g("key")}<>"",{g("inx")}=0,{g("sq")}=0)', '导出里没有这一单：要填门店'),
                 (f'AND({g("key")}<>"",{g("inx")}=0,{g("ms")}>{N_MON})', MON_MSG),
                 (f'AND({g("inx")}=1,{g("du")}>0)', '注意：导出里有这一单，签单日期按导出的（这里的不算）'),
                 (f'AND({g("inx")}=0,{g("key")}<>"",N({g("adj")})=0)', '注意：导出里没有这一单，合同金额（调整栏）是 0')]
        auto(ws, r, C['tip'], codechain(chain))
        helper(ws, r, C['err'], '=' + red_of(g('tip')), INT)
    dv(ws, '=店铺名单', f'{C["shop"]}{t.r0}:{C["shop"]}{t.r1}')
    finish(ws, t, err=False)
    print_to_last(ws, t, ['no'])
    nm('补充原键', t.rng('key'))
    nm('补充门店序', t.rng('sq'))
    nm('补充订单键', t.rng('okk'))
    nm('补充订单序', t.rng('oq'))
