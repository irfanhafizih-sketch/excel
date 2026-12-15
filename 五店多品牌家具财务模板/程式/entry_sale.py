"""录入本 (a 金额简录版): 销售订单、采购登记、商品价格、套餐算价."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout_wd import *
from calc_wd import esc, tr, idx, rate_of, mon, numok, code_of, wild, dval, skey
from ebase_wd import *


# ---------------------------------------------------------------- 销售订单
def build_xs(ws):
    t = XS_T
    C = t.c
    CUR[0] = XS
    inputs = ['d', 'no', 'cust', 'shop', 'brand', 'amt', 'gb', 'dd', 'pp', 'pg', 'note']
    list_sheet(t, ws, f'{VER_NAME} · 销售订单（每个品牌、每一批交货一行；同一单用同一个订单号）',
               '签单时就记：签单日期、订单号、客户、门店、品牌、成交金额（含国补）、国补金额；交货那天补上交付日期（销售成本淡绿＝成交金额×品牌的默认成本率，'
               '知道实际成本就直接改）。一单几个品牌、分几批交货：每个品牌、每一批一行，订单号、客户、门店都一样，总价按各自的售价拆开。退货：用原订单号'
               '另记一行负数（成交金额、国补、成本都填负数，交付日期填退货那天）。订金、尾款、国补到账都记在【资金流水】（填订单号），这里不用记收款。'
               '开账以前签的单：照原来的签单日期、交付日期（还没交货就空着）记，开账前收过的钱填「开账前已收」（填在哪一行都可以，按订单合计）。',
               dict(d=12, no=12, cust=16, shop=8, brand=10, amt=13, gb=11, cost=12, dd=12, pp=12, pg=12, note=18, tip=34),
               inputs, 'C4', TAB_GREEN, note_h=80, hdr_h=58,
               fmts=dict(d=DATE, dd=DATE, amt=MONEY, gb=MONEY, pp=MONEY, pg=MONEY, no=TEXT))
    K = C['key']
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('d'))
        f['ddu'] = '=' + dval(g('dd'))
        f['key'] = f'=IF({tr(g("no"))}="","",{skey(g("no"))})'
        prior = '0' if r == t.r0 else f'IFERROR(MATCH({esc(g("key"))},${K}${t.r0}:{K}{r - 1},0),0)'
        f['frow'] = f'=IF({g("key")}="",0,IF({prior}=0,{r - t.r0 + 1},{prior}))'
        f['first'] = f'=IF(AND({g("key")}<>"",{g("frow")}={r - t.r0 + 1}),1,0)'
        # 订单序: the k-th first line is order k; later lines take their first line's number (rows above only: no circular reference)
        if r == t.r0:
            f['oq'] = f'=IF({g("key")}="",0,1)'
        else:
            f['oq'] = (f'=IF({g("key")}="",0,IF({g("first")}=1,1+MAX(${C["oq"]}${t.r0}:{C["oq"]}{r - 1}),'
                       f'INDEX(${C["oq"]}${t.r0}:{C["oq"]}{r - 1},{g("frow")})))')
        f['sq'] = '=' + shop_of(g('shop'))
        f['bq'] = '=' + brand_raw(g('brand'))
        f['ms'] = f'=IF({g("du")}=0,0,{mon(g("du"))})'
        f['md'] = f'=IF({g("ddu")}=0,{FAR},{mon(g("ddu"))})'
        put(ws, t, r, f, fmts=dict(du=DATE, ddu=DATE, key=GEN))
        calc_cell(ws, r, C['cost'],
                  f'=IF(AND(ISNUMBER({g("amt")}),{g("bq")}>0),IF(INDEX(品牌成本率,MAX(1,{g("bq")}))>0,'
                  f'ROUND({g("amt")}*INDEX(品牌成本率,MAX(1,{g("bq")})),2),""),"")', MONEY)
        first_cust = f'INDEX(${C["cust"]}${t.r0}:${C["cust"]}${t.r1},MAX(1,{g("frow")}))'
        first_shop = f'INDEX(${C["sq"]}${t.r0}:${C["sq"]}${t.r1},MAX(1,{g("frow")}))'
        filled = f'(COUNTA({g("d")}:{g("amt")})+COUNTA({g("dd")}:{g("pg")}))>0'
        nums = numok(g('gb'), g('pp'), g('pg'))
        chain = [(f'AND({filled},{g("key")}="")', '没填订单号'),
                 (f'AND({tr(g("d"))}<>"",{g("du")}=0)', DATE_BAD),
                 (f'AND({g("key")}<>"",{g("du")}=0)', '没填签单日期'),
                 (f'{g("ms")}>{N_MON}', MON_MSG),
                 (f'AND({g("key")}<>"",{tr(g("cust"))}="")', '没填客户'),
                 (f'AND({g("key")}<>"",{g("first")}=0,TRIM({first_cust}&"")<>{tr(g("cust"))})',
                  '这个订单号前面是别的客户（订单号重复了？）'),
                 (f'AND({g("key")}<>"",{g("sq")}=0)', '没填门店'),
                 (f'{g("sq")}<0', '门店不在【基础资料】②里'),
                 (f'AND({g("key")}<>"",{g("bq")}=0)', '没填品牌'),
                 (f'{g("bq")}<0', '品牌不在【基础资料】③里'),
                 (f'AND({g("key")}<>"",NOT(ISNUMBER({g("amt")})))', '成交金额要填数字'),
                 (f'NOT({nums})', '国补、开账前已收要填数字'),
                 (f'AND(N({g("gb")})<>0,OR(N({g("gb")})*N({g("amt")})<0,ABS(N({g("gb")}))>ABS(N({g("amt")}))))',
                  '国补金额不对（不能比成交金额大，正负要跟成交金额一样）'),
                 (f'AND({tr(g("dd"))}<>"",{g("ddu")}=0)', '交付日期不对（要填真的日期）'),
                 (f'AND({g("ddu")}>0,{g("du")}>0,{g("ddu")}<{g("du")})', '交付日期比签单日期早'),
                 (f'AND({g("ddu")}>0,{g("md")}>{N_MON})', MON_MSG),
                 (f'AND(N({g("amt")})<0,{g("ddu")}=0)', '退货（负数）要填退货那天（交付日期栏）'),
                 (f'AND({g("ddu")}>0,NOT(ISNUMBER({g("cost")})))', '交货了要填销售成本（或在基础资料③填默认成本率）'),
                 (f'AND({tr(g("cost"))}<>"",NOT(ISNUMBER({g("cost")})))', '销售成本要填数字'),
                 (f'AND(OR(N({g("pp")})<>0,N({g("pg")})<>0),{g("du")}>=开账日)', '开账以后签的单不用填开账前已收（收款记在资金流水）'),
                 (f'AND({g("key")}<>"",{g("first")}=0,{g("sq")}>0,{first_shop}<>{g("sq")})',
                  '注意：门店跟这一单第一行不一样（收款、尾款按第一行的门店；收入按这一行的门店）'),
                 (f'AND(ISNUMBER({g("cost")}),N({g("cost")})*N({g("amt")})<0)', '注意：销售成本跟成交金额一正一负'),
                 (f'AND({g("ddu")}>0,N({g("amt")})>0,N({g("cost")})>N({g("amt")}))', '注意：销售成本比成交金额大（亏本卖）'),
                 (f'AND({g("ddu")}>0,{g("ddu")}<开账日)', '（开账前交的货：不算本账的收入、成本，只算客户还欠多少）')]
        # an empty line stops at the first test (nothing typed: no message), so lines below a new one cost nothing
        empty = f'AND(COUNTA({g("d")}:{g("gb")})+COUNTA({g("dd")}:{g("note")})=0,LEN({g("cost")}&"")=0)'
        auto(ws, r, C['tip'], codechain(chain, empty_if=empty))
        helper(ws, r, C['err'], '=' + red_of(g('tip')), INT)
        helper(ws, r, C['ok'], f'=IF(AND({g("key")}<>"",{g("err")}=0),1,0)', INT)
        helper(ws, r, C['va'], f'=IF({g("ok")}=1,N({g("amt")}),0)', MONEY)
        helper(ws, r, C['vg'], f'=IF({g("ok")}=1,N({g("gb")}),0)', MONEY)
        helper(ws, r, C['vc'], f'=IF(AND({g("ok")}=1,{g("ddu")}>0),N({g("cost")}),0)', MONEY)
        helper(ws, r, C['vp'], f'=IF({g("ok")}=1,N({g("pp")}),0)', MONEY)
        helper(ws, r, C['vq'], f'=IF({g("ok")}=1,N({g("pg")}),0)', MONEY)
    dv(ws, '=店铺名单', f'{C["shop"]}{t.r0}:{C["shop"]}{t.r1}')
    dv(ws, '=品牌名单', f'{C["brand"]}{t.r0}:{C["brand"]}{t.r1}')
    finish(ws, t, err=False)
    print_to_last(ws, t, ['d', 'no'])
    date_widths(ws, [C['d'], C['dd']], 12)
    nm('订单号键', t.rng('key'))
    nm('订单序号', t.rng('oq'))


def _maxabove(colref, r0, r):
    """the largest 订单序 above row r (0 at the top)"""
    if r == r0:
        return '0'
    return f'MAX(${colref}${r0}:{colref}{r - 1})'

# ---------------------------------------------------------------- 采购登记
def build_cg(ws):
    t = CG_T
    C = t.c
    CUR[0] = CG
    inputs = ['d', 'unit', 'buy', 'ret', 'no', 'note']
    list_sheet(t, ws, f'{VER_NAME} · 采购登记（进货、退货按金额记，不记数量）',
               '一张进货单一行，或者一个供应商一个月汇总一行（入账日期填那个月的实际入账日）。品牌淡绿＝供应商的主营品牌（一张单有几个品牌就拆几行）。'
               '进货、退货都填正数：实际进货＝进货－退货，算进那个品牌的库存，也记欠这个供应商的货款。付款、预付在【资金流水】记「付供应商货款」。',
               dict(d=12, unit=18, brand=12, buy=14, ret=14, no=12, note=20, tip=34),
               inputs, 'C4', TAB_GREEN, note_h=54, fmts=dict(d=DATE, buy=MONEY, ret=MONEY, no=TEXT))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {'du': '=' + dval(g('d')),
             'mi': f'=IF({g("du")}=0,0,{mon(g("du"))})',
             'uq': '=' + unit_of(g('unit')),
             'bq': '=' + brand_raw(g('brand'))}
        put(ws, t, r, f, fmts=dict(du=DATE))
        calc_cell(ws, r, C['brand'], f'=IF({g("uq")}>0,INDEX(单位品牌,{g("uq")})&"","")', GEN)
        nums = numok(g('buy'), g('ret'))
        filled = f'(COUNTA({g("d")}:{g("unit")})+COUNTA({g("buy")}:{g("no")}))>0'
        chain = [(f'AND({tr(g("d"))}<>"",{g("du")}=0)', DATE_BAD),
                 (f'AND({filled},{g("du")}=0)', '没填入账日期'),
                 (f'AND({g("du")}>0,{g("du")}<开账日)', '开账以前的进货不用记（算在期初库存、往来单位的期初）'),
                 (f'{g("mi")}>{N_MON}', MON_MSG),
                 (f'AND({g("du")}>0,{g("uq")}=0)', '没填供应商'),
                 (f'{g("uq")}<0', '供应商不在【往来单位】里'),
                 (f'AND({g("du")}>0,{g("bq")}=0)', '没填品牌'),
                 (f'{g("bq")}<0', '品牌不在【基础资料】③里'),
                 (f'NOT({nums})', '进货、退货金额要填数字'),
                 (f'OR(N({g("buy")})<0,N({g("ret")})<0)', '进货、退货都填正数'),
                 (f'AND({g("du")}>0,COUNT({g("buy")}:{g("ret")})=0)', '没填金额'),
                 (f'AND({g("uq")}>0,INDEX(单位类型码,MAX(1,{g("uq")}))<>1)', '注意：这个往来单位的类型不是供应商')]
        auto(ws, r, C['tip'], codechain(chain))
        helper(ws, r, C['err'], '=' + red_of(g('tip')), INT)
        helper(ws, r, C['ok'], f'=IF(AND({g("du")}>0,{g("err")}=0),1,0)', INT)
        helper(ws, r, C['vb'], f'=IF({g("ok")}=1,N({g("buy")}),0)', MONEY)
        helper(ws, r, C['vr'], f'=IF({g("ok")}=1,N({g("ret")}),0)', MONEY)
        helper(ws, r, C['net'], f'={g("vb")}-{g("vr")}', MONEY)
    dv(ws, '=单位名单', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    dv(ws, '=品牌名单', f'{C["brand"]}{t.r0}:{C["brand"]}{t.r1}')
    finish(ws, t, err=False)
    print_to_last(ws, t, ['d', 'unit'])



# ---------------------------------------------------------------- 商品价格 (reference costs for 套餐算价; the books do not use it)
def build_spj(ws):
    t = SPJ_T
    C = t.c
    CUR[0] = SPJ
    list_sheet(t, ws, f'{VER_NAME} · 商品价格（参考成本库，只给【套餐算价】用）',
               '进销存软件里的商品清单可以整块贴过来（编码、品牌、名称、规格），再补上参考成本单价（按采购凭证核实）。编码不要重复；以 0 开头的编码先把这一栏'
               '设成文字再贴。这里改价不会改到销售订单里已经记的成本。',
               dict(code=14, brand=12, name=22, spec=16, unit=6, cost=13, price=13, d=12, note=18, tip=30),
               ['code', 'brand', 'name', 'spec', 'unit', 'cost', 'price', 'd', 'note'], 'B4', TAB_GRAY, note_h=48,
               fmts=dict(code=TEXT, cost=MONEY, price=MONEY, d=DATE))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {'key': f'=IF({tr(g("code"))}="","",{skey(g("code"))})'}
        prior = '0' if r == t.r0 else f'IFERROR(MATCH({esc(g("key"))},${C["key"]}${t.r0}:{C["key"]}{r - 1},0),0)'
        f['first'] = f'=IF({g("key")}="",0,IF({prior}=0,1,0))'
        put(ws, t, r, f, fmts=dict(key=GEN))
        chain = [(f'AND({g("key")}<>"",{g("first")}=0)', '商品编码跟上面重复（套餐算价只认上面那一行）'),
                 (f'AND({g("key")}="",COUNTA({g("brand")}:{g("price")})>0)', '没填商品编码'),
                 (f'{brand_raw(g("brand"))}<0', '注意：品牌不在【基础资料】③里'),
                 (f'NOT({numok(g("cost"), g("price"))})', '成本、售价要填数字')]
        auto(ws, r, C['tip'], codechain(chain))
        helper(ws, r, C['err'], '=' + red_of(g('tip')), INT)
    dv(ws, '=品牌名单', f'{C["brand"]}{t.r0}:{C["brand"]}{t.r1}', stop=False)
    finish(ws, t, err=False)
    nm('价格键', t.rng('key'))
    nm('价格首个', t.rng('first'))
    for k in ('brand', 'name', 'spec', 'cost'):
        nm(f'价格_{k}', t.rng(k))


# ---------------------------------------------------------------- 套餐算价
def build_tc(ws):
    CUR[0] = TC
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{VER_NAME} · 套餐算价（按商品编码试算一单的成本，再按品牌填进销售订单）', 'I')
    note(ws, '填商品编码和数量（同一个编码可以填几行）；单价、品牌、名称从【商品价格】带出来。下面按品牌合计：核对以后，把每个品牌的成本填到销售订单那一单'
             '对应品牌那一行的「销售成本」（填数字，不要连到这里）。算完清掉编码和数量再算下一单。', 'I', height=48)
    plain(ws, 3, 'A', '这一单的订单号（只是备忘）')
    inp(ws, 3, 'C', None, TEXT)
    heads(ws, 4, 'A', ['商品编码', '数量', '品牌', '商品名称', '规格型号', '参考成本单价', '成本金额', '', '这一行的问题'], height=30)
    r0, r1 = 5, 5 + TC_N - 1
    for r in range(r0, r1 + 1):
        inp(ws, r, 'A', None, TEXT)
        inp(ws, r, 'B', None, QTY)
        pos = f'IFERROR(MATCH({skey(f"A{r}")},价格键,0),0)'
        auto(ws, r, 'C', f'=IF({tr(f"A{r}")}="","",IF({pos}=0,"",INDEX(价格_brand,{pos})&""))')
        auto(ws, r, 'D', f'=IF({tr(f"A{r}")}="","",IF({pos}=0,"",INDEX(价格_name,{pos})&""))')
        auto(ws, r, 'E', f'=IF({tr(f"A{r}")}="","",IF({pos}=0,"",INDEX(价格_spec,{pos})&""))')
        auto(ws, r, 'F', f'=IF({tr(f"A{r}")}="","",IF({pos}=0,"",INDEX(价格_cost,{pos})))', MONEY)
        auto(ws, r, 'G', f'=IF(AND(ISNUMBER(F{r}),ISNUMBER(B{r})),ROUND(F{r}*B{r},2),"")', MONEY)
        auto(ws, r, 'I', f'=IF({tr(f"A{r}")}="","",IF({pos}=0,"商品价格里没有这个编码",IF(NOT(ISNUMBER(F{r})),"商品价格里没有参考成本",'
                         f'IF(NOT(ISNUMBER(B{r})),"没填数量",""))))')
    cf_bad(ws, f'I{r0}:I{r1}', f'I{r0}<>""')
    total(ws, r1 + 1, 'A', '合计')
    total(ws, r1 + 1, 'G', f'=SUM(G{r0}:G{r1})', MONEY)
    rb = r1 + 3
    section(ws, rb, '按品牌合计（填到销售订单对应品牌那一行的销售成本）', 1)
    heads(ws, rb + 1, 'A', ['品牌', '成本合计'], height=24)
    for i in range(N_BRAND):
        r = rb + 2 + i
        auto(ws, r, 'A', f'=INDEX(品牌名单,{i + 1})&""')
        auto(ws, r, 'B', f'=IF(A{r}="","",SUMIFS($G${r0}:$G${r1},$C${r0}:$C${r1},A{r}))', MONEY)
    widths(ws, {'A': 16, 'B': 10, 'C': 12, 'D': 22, 'E': 16, 'F': 13, 'G': 14, 'H': 2, 'I': 28})
    ws.freeze_panes = 'A5'
