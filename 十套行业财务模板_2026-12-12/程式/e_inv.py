"""Entry book, inventory sheets: 商品, 采购入库, 销售出库, 库存调整. The cost of what goes out (每个商品每月一次加权平均) is worked out
in the report book; here every row only checks itself and fills its 淡绿 defaults (商品名称、单价、金额、位置、开票)."""
from ebase import *
from calc import code_of, idx, rate_of, wild, dval, numok
from e_core import vidx, dyn


def item_of(x):
    """商品 position by 编码 first, then by 名称 (0 blank, −1 not there or not valid)"""
    k = esc(f'"#"&TRIM({x}&"")')
    m1, m2 = f'MATCH({k},商品编码键,0)', f'MATCH({k},商品名称键,0)'
    return (f'IF({tr(x)}="",0,IFERROR(IF(INDEX(商品有效,{m1})=1,{m1},-1),IFERROR(IF(INDEX(商品有效,{m2})=1,{m2},-1),-1)))')


def names():
    t = SP_T
    nm('商品编码键', t.rng('ck'))
    nm('商品名称键', t.rng('nk'))
    nm('商品有效', t.rng('ok'))
    nm('商品名称', t.rng('name'))
    nm('商品规格', t.rng('spec'))
    nm('商品单位', t.rng('unit'))
    nm('商品进价', t.rng('buy'))
    nm('商品售价', t.rng('sell'))
    nm('商品停用', t.rng('stop'))
    nm('商品类型码', t.rng('kc'))
    nm('商品系数', t.rng('cfu'))
    nm('L_商品', dyn(SP, t.c['name'], t.r0, t.r1))
    if QUOTE:
        nm('报价键', BJ_T.rng('key'))
        nm('报价用', BJ_T.rng('pu'))


# ===================================================================== 商品
def _kg_default(unit):
    """每单位公斤 淡绿: 公斤 1, 斤 0.5, 克 0.001, 吨 1000; other units (袋、箱、个) have to be filled"""
    u = f'LOWER({tr(unit)})'
    return (f'=IF({u}="","",IF(OR({u}="公斤",{u}="千克",{u}="kg"),1,IF({u}="斤",0.5,IF(OR({u}="克",{u}="g"),0.001,'
            f'IF({u}="吨",1000,"")))))')


def _yt_default(name, kc, cat):
    """出成率口径 淡绿: 产品＝产出（类别是 skip 的＝不算）; 原料: 类别是 main＝主料, oil＝用油; the rest 不算"""
    c = tr(cat)
    any_of = lambda names: 'OR(' + ','.join(f'{c}="{n_}"' for n_ in names) + ')' if names else 'FALSE'
    return (f'=IF({tr(name)}="","",IF({kc}=3,IF({any_of(YIELD.get("skip", []))},"不算","产出"),IF({kc}=1,IF({any_of(YIELD.get("main", []))},'
            f'"主料",IF({any_of(YIELD.get("oil", []))},"用油","不算")),"不算")))')


def _yield_chain(g):
    return [(f'{g("ytc")}<0', '注意：出成率口径只选 ' + '、'.join(YT_TYPES) + '（不算出成率）'),
            (f'AND({tr(g("kgu"))}<>"",{g("kgv")}=0)', '注意：每单位公斤填正数（出成率不算这个商品）'),
            (f'AND({tr(g("name"))}<>"",OR({g("ytc")}=1,{g("ytc")}=2,{g("ytc")}=3),{g("kgv")}=0)',
             '注意：没填每单位公斤，出成率不算这个商品（单位是袋、箱的，填一袋、一箱几公斤）'),
            (f'AND({tr(g("ystd"))}<>"",{g("stdv")}=0)', '注意：标准出成率填百分数，例如 88%（不算）'),
            (f'AND({g("ytc")}=3,{g("kc")}<>3)', '注意：口径「产出」只给产品用（不算）'),
            (f'AND(OR({g("ytc")}=1,{g("ytc")}=2),{g("kc")}<>1,{g("kc")}<>2)', '注意：口径「主料」「用油」只给原料、包材用（不算）')]


def build_sp(ws):
    t = SP_T
    C = t.c
    qcols = [f'q0_{i}' for i in range(1, NLOC + 1)]
    inputs = ['code', 'name', 'spec', 'unit', 'cat'] + (['kind', 'coef'] if HAS_PROD else []) + (['ystd'] if YIELD else []) + qcols \
        + ['v0', 'buy', 'sell', 'safe', 'stop', 'note']
    w = dict(code=10, name=20, spec=14, unit=6, cat=11, kind=7, coef=8, kgu=9, ytype=10, ystd=9, v0=13, buy=10, sell=10, safe=8, stop=6,
             note=16, tip=30)
    # 期初数量（位置）: two header lines of about width/2 characters each (辅料包材仓 needs 12, short names 10)
    w.update({q: max(10, 2 * ((len(t.head[q]) + 1) // 2)) for q in qcols})
    list_sheet(t, ws, f'{IND_NAME} · 商品（一个商品一行；期初填开账那天的库存）', guide.SP_NOTE(), w, inputs, 'C4', TAB_BLUE, note_h=78,
               hdr_h=44, fmts=dict(code=TEXT, v0=MONEY, buy=MONEY, sell=MONEY, **{q: QTY for q in qcols}, safe=QTY, ystd=RATE))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['ck'] = f'=IF({tr(g("code"))}="","",{skey(g("code"))})'
        f['nk'] = f'=IF({tr(g("name"))}="","",{skey(g("name"))})'
        f['cfirst'] = f'=IF({g("ck")}="",1,IF(IFERROR(MATCH({esc(g("ck"))},${C["ck"]}${t.r0}:${C["ck"]}${t.r1},0),0)={r - t.r0 + 1},1,0))'
        f['nfirst'] = f'=IF({g("nk")}="",0,IF(IFERROR(MATCH({esc(g("nk"))},${C["nk"]}${t.r0}:${C["nk"]}${t.r1},0),0)={r - t.r0 + 1},1,0))'
        nums = numok(*[g(q) for q in qcols], g('v0'), g('buy'), g('sell'), g('safe'))
        f['q0'] = '=' + '+'.join(f'N({g(q)})' for q in qcols)
        f['v0u'] = f'=N({g("v0")})'
        if HAS_PROD:
            f['kc'] = f'=IF({tr(g("kind"))}="",4,{code_of(g("kind"), SP_KINDS)})'
            f['cls'] = f'=IF(OR({g("kc")}=1,{g("kc")}=2),1,2)'
            f['cfu'] = f'=IF(ISNUMBER({g("coef")}),{g("coef")},1)'
        else:
            f['kc'] = '=4'
            f['cls'] = '=2'
            f['cfu'] = '=1'
        if YIELD:
            f['kgv'] = f'=IF(AND(ISNUMBER({g("kgu")}),N({g("kgu")})>0),{g("kgu")},0)'
            f['ytc'] = '=' + code_of(g('ytype'), YT_TYPES).replace(f'IF({tr(g("ytype"))}="",0,', f'IF({tr(g("ytype"))}="",4,', 1)
            f['stdv'] = f'=IF(AND(ISNUMBER({g("ystd")}),N({g("ystd")})>0,N({g("ystd")})<=3),{g("ystd")},0)'
        cross = (f'AND({g("ck")}<>"",ISNUMBER(MATCH({esc(g("ck"))},${C["nk"]}${t.r0}:${C["nk"]}${t.r1},0)),'
                 f'IFERROR(MATCH({esc(g("ck"))},${C["nk"]}${t.r0}:${C["nk"]}${t.r1},0),0)<>{r - t.r0 + 1})')
        prod_ok = f',{g("kc")}>0,OR({tr(g("coef"))}="",AND(ISNUMBER({g("coef")}),N({g("coef")})>0))' if HAS_PROD else ''
        f['ok'] = f'=IF(AND({g("nfirst")}=1,{g("cfirst")}=1,{nums},NOT({cross}){prod_ok}),1,0)'
        put(ws, t, r, f, fmts=dict(q0=QTY, v0u=MONEY, kgv='0.####', stdv=RATE))
        if YIELD:
            calc_cell(ws, r, C['kgu'], _kg_default(g('unit')), '0.####')
            calc_cell(ws, r, C['ytype'], _yt_default(g('name'), g('kc'), g('cat')), GEN)
        chain = [(f'AND({tr(g("name"))}="",COUNTA({g("code")},{g("spec")},{g("v0")},{g("buy")},{g("sell")})>0)', '没填商品名称'),
                 (f'AND({tr(g("name"))}<>"",{g("nfirst")}=0)', '名称重复（只认第一个；同名不同规格要在名称里写上规格）'),
                 (f'{g("cfirst")}=0', '编码重复（只认第一个）'),
                 (cross, '编码跟别的商品的名称一样（认不出是哪个）'),
                 (f'NOT({nums})', '数量、金额、单价要填数字'),
                 *([(f'{g("kc")}<0', '类型只选 ' + '、'.join(SP_KINDS)),
                    (f'AND({tr(g("coef"))}<>"",OR(NOT(ISNUMBER({g("coef")})),N({g("coef")})<=0))', '分配系数填正数（空着＝1）')] if HAS_PROD else []),
                 (f'AND({g("q0")}<>0,{g("v0u")}=0)', '注意：有期初数量没有期初金额（成本先按 0 算）'),
                 (f'AND({g("q0")}=0,{g("v0u")}<>0)', '注意：有期初金额没有期初数量'),
                 (f'AND({tr(g("name"))}<>"",{tr(g("stop"))}<>"")', '注意：停用了（还可以用，只是提醒）')]
        if YIELD:
            chain += _yield_chain(g)
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, '=L_商品类别', f'{C["cat"]}{t.r0}:{C["cat"]}{t.r1}', stop=False)
    if YIELD:
        dv(ws, ','.join(YT_TYPES), f'{C["ytype"]}{t.r0}:{C["ytype"]}{t.r1}')
    dv(ws, '是', f'{C["stop"]}{t.r0}:{C["stop"]}{t.r1}')
    if HAS_PROD:
        dv(ws, ','.join(SP_KINDS), f'{C["kind"]}{t.r0}:{C["kind"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['name'])


# ===================================================================== 采购入库 / 销售出库 (same goods columns)
def _goods(ws, t, r, g, f, price_name, unit_default):
    C = t.c
    f['ii'] = '=' + item_of(g('item'))
    f['qu'] = f'=IF(ISNUMBER({g("qty")}),{g("qty")},0)'
    f['amtu'] = f'=IF(ISNUMBER({g("amt")}),{g("amt")},0)'
    auto(ws, r, C['iname'], f'=IF({g("ii")}>0,INDEX(商品名称,{g("ii")})&"","")', None)
    auto(ws, r, C['ispec'], f'=IF({g("ii")}>0,INDEX(商品规格,{g("ii")})&"","")', None)
    auto(ws, r, C['iunit'], f'=IF({g("ii")}>0,INDEX(商品单位,{g("ii")})&"","")', None)
    calc_cell(ws, r, C['price'], f'=IF({g("ii")}>0,IF(ISNUMBER(INDEX({price_name},{g("ii")})),INDEX({price_name},{g("ii")}),""),"")', MONEY)
    calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({g("qty")}),ISNUMBER({g("price")})),ROUND({g("qty")}*{g("price")},2),"")', MONEY)
    calc_cell(ws, r, C['inv'], f'=IF({g("ui")}>0,IF(INDEX(单位开票,{g("ui")})=1,"是","否"),"")', GEN)


def _goods_chain(g, who):
    return [(f'AND({tr(g("item"))}<>"",{g("ii")}<0)', '商品不在【商品】表里（编码或名称要一样）'),
            (f'AND({g("ii")}>0,NOT(ISNUMBER({g("qty")})))', '有商品要填数量'),
            (f'AND({tr(g("item"))}="",{tr(g("qty"))}<>"")', '填了数量没填商品'),
            (f'AND({tr(g("qty"))}<>"",NOT(ISNUMBER({g("qty")})))', '数量要填数字'),
            (f'AND({g("du")}>0,NOT(ISNUMBER({g("amt")})))', '金额要填数字（单价空着时自己填金额）'),
            (f'AND({g("ii")}>0,{g("li")}<=0)', f'{who}位置要选【基础资料】的库存位置'),
            (f'AND({tr(g("inv"))}<>"",{tr(g("inv"))}<>"是",{tr(g("inv"))}<>"否")', '开票只填 是 或 否')]


def build_cg(ws):
    t = CG_T
    C = t.c
    inputs = ['date', 'unit', 'no', 'item', 'note'] + (['gw', 'kw'] if WEIGH else ['qty']) + (['co'] if MULTI else []) \
        + (['proj'] if HAS_PROJ else [])
    list_sheet(t, ws, f'{IND_NAME} · {CG}（进货一个商品一行；退货填负数）', guide.CG_NOTE(),
               dict(date=12, co=11, unit=16, no=12, item=19, iname=16, ispec=12, iunit=6, gw=10, kw=10, qty=13 if WEIGH else 10, price=10, amt=13, loc=8,
                    proj=14, inv=10, note=14, tip=30), inputs, 'C4', TAB_BLUE, note_h=64, fmts=dict(date=DATE, qty=QTY, gw=QTY, kw=QTY, no=TEXT))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('date'))
        f['mi'] = f'=IF({g("du")}<开账日,0,{mon(g("du"))})'
        if HAS_SUPP:
            f['ui'] = f'=IF({tr(g("unit"))}="",IF({g("du")}=0,0,IF(散户序>0,散户序,-2)),{vidx(g("unit"), "单位", "单位有效")})'
        else:
            f['ui'] = '=' + vidx(g('unit'), '单位', '单位有效')
        _goods(ws, t, r, g, f, '商品进价', None)
        if WEIGH:
            calc_cell(ws, r, C['qty'], f'=IF(AND({tr(g("gw"))}="",{tr(g("kw"))}=""),"",IF({numok(g("gw"), g("kw"))},N({g("gw")})-N({g("kw")}),""))',
                      QTY)
        f['li'] = f'=IF({tr(g("loc"))}="",0,{idx(g("loc"), "位置")})'
        f['invu'] = f'=IF({tr(g("inv"))}="是",1,0)'
        f['bci'] = ('=' + vidx(g('co'), '公司', '公司有效')) if MULTI else '=1'
        goods_ok = f'OR(AND({g("ii")}>0,ISNUMBER({g("qty")}),{g("li")}>0),AND({tr(g("item"))}="",{tr(g("qty"))}=""))'
        pj_ok = ''
        if HAS_PROJ:
            from e_proj import proj_of
            f['pi'] = '=' + proj_of(g('proj'))
            pj_ok = f',{g("pi")}>=0'
        f['ok'] = (f'=IF(AND({g("mi")}>=1,{g("mi")}<={N_MON},{g("ui")}>0,{goods_ok},ISNUMBER({g("amt")}),{g("bci")}>0{pj_ok},'
                   f'OR({tr(g("inv"))}="",{tr(g("inv"))}="是",{tr(g("inv"))}="否")),1,0)')
        put(ws, t, r, f)
        calc_cell(ws, r, C['loc'], f'=IF({g("ii")}>0,INDEX(位置,默认入库位置)&"","")', GEN)
        if MULTI:
            calc_cell(ws, r, C['co'], f'=IF({g("du")}=0,"",INDEX(公司,1)&"")', GEN)
        chain = datechk(g('date'), g('du'), before='（开账以前的，不算）')
        qcells = f'{g("gw")},{g("kw")}' if WEIGH else g('qty')
        chain[1:1] = [(f'AND({g("du")}=0,COUNTA({g("unit")},{g("item")},{qcells})>0)', '没填日期')]
        if HAS_SUPP:
            chain += [(f'AND({g("du")}>0,{g("ui")}=-2)', '没填供应商（散户在【基础资料】① 设好散户供应商）'),
                      (f'{g("ui")}=-1', '供应商不在【往来单位】表里')]
        else:
            chain += [(f'AND({g("du")}>0,{tr(g("unit"))}="")', '没填供应商'),
                      (f'{g("ui")}<0', '供应商不在【往来单位】表里')]
        if WEIGH:
            chain.append((f'NOT({numok(g("gw"), g("kw"))})', '毛重、扣重要填数字'))
        chain += _goods_chain(g, '入库')
        if MULTI:
            chain.append((f'AND({g("du")}>0,{g("bci")}<=0)', '公司不在【基础资料】的公司里'))
        if HAS_PROJ:
            chain.append((f'{g("pi")}<0', '项目不在【' + PJ + '】表里'))
        chain += [(f'AND({g("du")}>0,{tr(g("item"))}="",ISNUMBER({g("amt")})' + (f',{g("pi")}=0' if HAS_PROJ else '') + ')',
                   '注意：没填商品，只记金额（进货运费、差价，记营业成本）'),
                  (f'AND({g("ii")}>0,TRIM(INDEX(商品停用,MAX(1,{g("ii")}))&"")<>"")', '注意：这个商品停用了')]
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    dv(ws, '=L_商品', f'{C["item"]}{t.r0}:{C["item"]}{t.r1}', stop=False)
    dv(ws, '=L_位置', f'{C["loc"]}{t.r0}:{C["loc"]}{t.r1}')
    dv(ws, '是,否', f'{C["inv"]}{t.r0}:{C["inv"]}{t.r1}')
    if MULTI:
        dv(ws, '=L_公司', f'{C["co"]}{t.r0}:{C["co"]}{t.r1}')
    if HAS_PROJ:
        dv(ws, '=L_项目', f'{C["proj"]}{t.r0}:{C["proj"]}{t.r1}', stop=False)
    finish(ws, t)
    print_to_last(ws, t, ['date'])


def build_xs(ws):
    t = XS_T
    C = t.c
    inputs = ['date', 'unit', 'no', 'item', 'qty', 'sales', 'note'] + (['co'] if MULTI else [])
    list_sheet(t, ws, f'{IND_NAME} · {XS}（卖出一个商品一行；退货填负数）', guide.XS_NOTE(),
               dict(date=12, co=11, ch=max(11, CH_W), unit=16, no=12, item=19, iname=16, ispec=12, iunit=6, qty=9, price=10, amt=13, loc=8, inv=10,
                    sales=8, note=14, tip=30), inputs, 'C4', TAB_BLUE, note_h=64, fmts=dict(date=DATE, qty=QTY, no=TEXT))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('date'))
        f['mi'] = f'=IF({g("du")}<开账日,0,{mon(g("du"))})'
        f['ui'] = f'=IF({tr(g("unit"))}="",IF({g("du")}=0,0,IF(零售客户序>0,零售客户序,-2)),{vidx(g("unit"), "单位", "单位有效")})'
        _goods(ws, t, r, g, f, '商品售价', None)
        if DISC or QUOTE:   # 单价淡绿＝送货那天的报价（报价表；没有＝参考售价）×(1－客户的下浮率)
            ii, ui = g('ii'), g('ui')
            base = f'INDEX(商品售价,{ii})'
            if QUOTE:
                f['qk'] = f'=IF({ii}>0,_xlfn.MAXIFS(报价键,报价键,">="&{ii}*100000,报价键,"<="&{ii}*100000+{g("du")}),0)'
                base = f'IF({g("qk")}>0,INDEX(报价用,MATCH({g("qk")},报价键,0)),{base})'
            val = f'ROUND({base}*(1-IF({ui}>0,INDEX(单位下浮率,{ui}),0)),2)' if DISC else base
            calc_cell(ws, r, C['price'], f'=IF({ii}>0,IF(ISNUMBER({base}),{val},""),"")', MONEY)
        f['chi'] = f'=IF({tr(g("ch"))}="",0,{idx(g("ch"), "收入项目")})'
        f['li'] = f'=IF({tr(g("loc"))}="",0,{idx(g("loc"), "位置")})'
        f['invu'] = f'=IF({tr(g("inv"))}="是",1,0)'
        f['bci'] = ('=' + vidx(g('co'), '公司', '公司有效')) if MULTI else '=1'
        goods_ok = f'OR(AND({g("ii")}>0,ISNUMBER({g("qty")}),{g("li")}>0),AND({tr(g("item"))}="",{tr(g("qty"))}=""))'
        f['ok'] = (f'=IF(AND({g("mi")}>=1,{g("mi")}<={N_MON},{g("ui")}>0,{g("chi")}>0,{goods_ok},ISNUMBER({g("amt")}),{g("bci")}>0,'
                   f'OR({tr(g("inv"))}="",{tr(g("inv"))}="是",{tr(g("inv"))}="否")),1,0)')
        put(ws, t, r, f)
        calc_cell(ws, r, C['ch'], (f'=IF({g("du")}=0,"",IF({g("ui")}>0,IF(INDEX(单位收入项目,{g("ui")})>0,'
                                   f'INDEX(收入项目,INDEX(单位收入项目,{g("ui")})),INDEX(收入项目,1)),INDEX(收入项目,1))&"")'), GEN)
        calc_cell(ws, r, C['loc'], f'=IF({g("ii")}>0,INDEX(位置,IF({g("chi")}>0,INDEX(收入项目位置,{g("chi")}),1))&"","")', GEN)
        if MULTI:
            calc_cell(ws, r, C['co'], f'=IF({g("du")}=0,"",INDEX(公司,1)&"")', GEN)
        chain = datechk(g('date'), g('du'), before='（开账以前的，不算）')
        chain[1:1] = [(f'AND({g("du")}=0,COUNTA({g("unit")},{g("item")},{g("qty")})>0)', '没填日期')]
        chain += [(f'AND({g("du")}>0,{g("ui")}=-2)', '没填客户（零售的客户在【基础资料】① 设好零售客户）'),
                  (f'{g("ui")}=-1', '客户不在【往来单位】表里'),
                  (f'AND({g("du")}>0,{g("chi")}<=0)', '收入项目要选【基础资料】的收入项目')]
        chain += _goods_chain(g, '出库')
        if MULTI:
            chain.append((f'AND({g("du")}>0,{g("bci")}<=0)', '公司不在【基础资料】的公司里'))
        chain += [(f'AND({g("du")}>0,{tr(g("item"))}="",ISNUMBER({g("amt")}))', '注意：没填商品，只记金额（运费、抹零、折让，记收入）'),
                  (f'AND({g("ii")}>0,TRIM(INDEX(商品停用,MAX(1,{g("ii")}))&"")<>"")', '注意：这个商品停用了')]
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    dv(ws, '=L_商品', f'{C["item"]}{t.r0}:{C["item"]}{t.r1}', stop=False)
    dv(ws, '=L_位置', f'{C["loc"]}{t.r0}:{C["loc"]}{t.r1}')
    dv(ws, '=L_收入项目', f'{C["ch"]}{t.r0}:{C["ch"]}{t.r1}')
    dv(ws, '是,否', f'{C["inv"]}{t.r0}:{C["inv"]}{t.r1}')
    if MULTI:
        dv(ws, '=L_公司', f'{C["co"]}{t.r0}:{C["co"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['date'])


# ===================================================================== 库存调整
def build_kt(ws):
    t = KT_T
    C = t.c
    list_sheet(t, ws, f'{IND_NAME} · 库存调整（调拨、盘盈盘亏、报损）', guide.KT_NOTE(),
               dict(date=12, type=9, item=19, iname=16, qty=9, lf=8, lt=8, amt=12, proj=14, memo=24, tip=30),
               ['date', 'type', 'item', 'qty', 'lf', 'lt', 'amt', 'memo'] + (['co'] if MULTI else []) + (['proj'] if HAS_PROJ else []), 'C4',
               TAB_BLUE, note_h=64,
               fmts=dict(date=DATE, qty=QTY, amt=MONEY))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('date'))
        f['mi'] = f'=IF({g("du")}<开账日,0,{mon(g("du"))})'
        f['tc'] = '=' + code_of(g('type'), KT_TYPES)
        f['ii'] = '=' + item_of(g('item'))
        f['qu'] = f'=IF(ISNUMBER({g("qty")}),{g("qty")},0)'
        f['lfi'] = f'=IF({tr(g("lf"))}="",0,{idx(g("lf"), "位置")})'
        f['lti'] = f'=IF({tr(g("lt"))}="",0,{idx(g("lt"), "位置")})'
        f['amtu'] = f'=IF(ISNUMBER({g("amt")}),{g("amt")},0)'
        f['hv'] = f'=IF(ISNUMBER({g("amt")}),1,0)'
        f['bci'] = ('=' + vidx(g('co'), '公司', '公司有效')) if MULTI else '=1'
        tc = g('tc')
        need_from = 'OR(' + ','.join(f'{tc}={k}' for k, d_ in enumerate(KT_DIR, 1) if d_ == -1 or k == 1) + ')'
        need_to = 'OR(' + ','.join(f'{tc}={k}' for k, d_ in enumerate(KT_DIR, 1) if d_ == 1 or k == 1) + ')'
        pj_ok = ''
        if HAS_PROJ:
            from e_proj import proj_of
            f['pi'] = '=' + proj_of(g('proj'))
            pj_ok = f',OR({g("pi")}>=0,{tc}<={len(KT_BASE)})'
        f['ok'] = (f'=IF(AND({g("mi")}>=1,{g("mi")}<={N_MON},{tc}>0,{g("ii")}>0,ISNUMBER({g("qty")}),N({g("qty")})>0,'
                   f'OR(NOT({need_from}),{g("lfi")}>0),OR(NOT({need_to}),{g("lti")}>0),OR({tc}<>1,{g("lfi")}<>{g("lti")}),'
                   f'{numok(g("amt"))},{g("bci")}>0{pj_ok}),1,0)')
        put(ws, t, r, f, fmts=dict(amtu=MONEY))
        auto(ws, r, C['iname'], f'=IF({g("ii")}>0,INDEX(商品名称,{g("ii")})&"","")', None)
        if MULTI:
            calc_cell(ws, r, C['co'], f'=IF({g("du")}=0,"",INDEX(公司,1)&"")', GEN)
        chain = datechk(g('date'), g('du'), before='（开账以前的，不算）')
        chain[1:1] = [(f'AND({g("du")}=0,COUNTA({g("type")},{g("item")},{g("qty")},{g("amt")})>0)', '没填日期')]
        chain += [(f'AND({g("du")}>0,{tc}<=0)', '类型只选 ' + '、'.join(KT_TYPES)),
                  (f'AND({g("du")}>0,{g("ii")}=0)', '没填商品'),
                  (f'{g("ii")}<0', '商品不在【商品】表里'),
                  (f'AND({g("du")}>0,OR(NOT(ISNUMBER({g("qty")})),N({g("qty")})<=0))', '数量填正数（方向按类型）'),
                  (f'AND({tc}>0,{need_from},{g("lfi")}<=0)', '要选从哪个位置（【基础资料】的库存位置）'),
                  (f'AND({tc}>0,{need_to},{g("lti")}<=0)', '要选到哪个位置（【基础资料】的库存位置）'),
                  (f'AND({tc}=1,{g("lfi")}>0,{g("lfi")}={g("lti")})', '调拨的两个位置一样'),
                  (f'NOT({numok(g("amt"))})', '金额要填数字')]
        if MULTI:
            chain.append((f'AND({g("du")}>0,{g("bci")}<=0)', '公司不在【基础资料】的公司里'))
        if HAS_PROJ:
            chain += [(f'AND({tc}>{len(KT_BASE)},{g("pi")}<0)', '项目不在【' + PJ + '】表里'),
                      (f'AND({tr(g("proj"))}<>"",{tc}>0,{tc}<={len(KT_BASE)})', '注意：只有领用才按项目算（项目不算）')]
        chain.append((f'AND({tr(g("amt"))}<>"",{need_from})', '注意：出库按当月平均成本算，金额不用填（不算）'))
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, ','.join(KT_TYPES), f'{C["type"]}{t.r0}:{C["type"]}{t.r1}')
    dv(ws, '=L_商品', f'{C["item"]}{t.r0}:{C["item"]}{t.r1}', stop=False)
    dv(ws, '=L_位置', f'{C["lf"]}{t.r0}:{C["lf"]}{t.r1}')
    dv(ws, '=L_位置', f'{C["lt"]}{t.r0}:{C["lt"]}{t.r1}')
    if MULTI:
        dv(ws, '=L_公司', f'{C["co"]}{t.r0}:{C["co"]}{t.r1}')
    if HAS_PROJ:
        dv(ws, '=L_项目', f'{C["proj"]}{t.r0}:{C["proj"]}{t.r1}', stop=False)
    finish(ws, t)
    print_to_last(ws, t, ['date'])



# ===================================================================== 报价表
def build_bj(ws):
    t = BJ_T
    C = t.c
    list_sheet(t, ws, f'{IND_NAME} · 报价表（调价记一行：这个商品从这一天起的报价）', guide.BJ_NOTE(),
               dict(date=12, item=19, iname=16, iunit=6, price=10, note=24, tip=30), ['date', 'item', 'price', 'note'], 'C4', TAB_BLUE,
               note_h=52, fmts=dict(date=DATE, price=MONEY))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('date'))
        f['ii'] = '=' + item_of(g('item'))
        f['ok'] = f'=IF(AND({g("du")}>0,{g("ii")}>0,ISNUMBER({g("price")}),N({g("price")})>=0),1,0)'
        f['key'] = f'=IF({g("ok")}=1,{g("ii")}*100000+{g("du")},0)'
        f['pu'] = f'=IF({g("ok")}=1,{g("price")},0)'
        put(ws, t, r, f, fmts=dict(du=DATE, pu=MONEY))
        auto(ws, r, C['iname'], f'=IF({g("ii")}>0,INDEX(商品名称,{g("ii")})&"","")', None)
        auto(ws, r, C['iunit'], f'=IF({g("ii")}>0,INDEX(商品单位,{g("ii")})&"","")', None)
        dup = '0' if r == t.r0 else f'COUNTIF(${C["key"]}${t.r0}:{C["key"]}{r - 1},{g("key")})'
        chain = [(f'AND({tr(g("date"))}<>"",{g("du")}=0)', DATE_BAD),
                 (f'AND({g("du")}=0,COUNTA({g("item")},{g("price")})>0)', '没填起用日期'),
                 (f'AND({g("du")}>0,{g("ii")}=0)', '没填商品'),
                 (f'{g("ii")}<0', '商品不在【商品】表里'),
                 (f'AND({g("du")}>0,OR(NOT(ISNUMBER({g("price")})),N({g("price")})<0))', '报价要填数字'),
                 (f'AND({g("key")}>0,{dup}>0)', '注意：这个商品同一天有两个报价（只认上面那一行）')]
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, '=L_商品', f'{C["item"]}{t.r0}:{C["item"]}{t.r1}', stop=False)
    finish(ws, t)
    print_to_last(ws, t, ['date'])

import guide
BUILDERS = {SP: build_sp, CG: build_cg, XS: build_xs, KT: build_kt}
TIPS = {SP: [SP_T.c['tip']], CG: [CG_T.c['tip']], XS: [XS_T.c['tip']], KT: [KT_T.c['tip']]}
if QUOTE:
    BUILDERS[BJ] = build_bj
    TIPS[BJ] = [BJ_T.c['tip']]
