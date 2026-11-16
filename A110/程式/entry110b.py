"""A110 entry book, part 2: 采购入库 and 销售出库 (a system export pasted at A4, batch after batch, or typed under our own header on
row 4), 猪只变动 (断奶转入、死亡、屠宰、自用、转种猪、盘亏盘盈、种猪淘汰死亡), 领用登记, 物料盘点."""
from ebase110 import *


def _sw_net(sw, heads, mi):
    """net value of `heads` sows of 种猪台账 row sw culled in month mi: per head 原值 − 开账前已提 − 月折旧 × months depreciated
    up to and with month mi"""
    n = f'MIN(INDEX(种猪要提月数,{sw}),MAX(0,{mi}-INDEX(种猪起提,{sw})+1))'
    return f'{heads}*(INDEX(种猪每头原值,{sw})-INDEX(种猪每头已提,{sw})-INDEX(种猪每头月折旧,{sw})*{n})'


# ===================================================================== 采购入库
def build_cg(ws):
    C, H = CGc, CGh
    P = paste_sheet(ws, C, H, CG_HSPEC, CG_HDR, CG_ANCHORS, CG_LAST, CG_MISS, CG1, N_HDR_CG, CG_SPEC, CG_SHOW, CG_INPUT,
                    f'{CO} · 采购入库（饲料、兽药疫苗、其他物料、外购仔猪、外购种猪；系统导出整张贴在 A4，往下接着贴；也可以照第 4 行的表头手填）',
                    '系统导出的采购／入库明细从 A4 开始整张贴（标题、表头、合计一起贴也可以），下一次接着往下贴；第 4 行是我们自己的表头，也可以在下面照着手填。每一批按表头认栏位'
                    '（日期、单号、供应商、编码、名称、单位、数量、单价、金额、头数、重量、批次）；物料先按编码对，对不上再按名称（【物料】表）。导出没有供应商栏的，在右边'
                    '「供应商」填（填在表头那一行或第一行，往下沿用）。买来进仓库的「用在」空着（领用的时候再记到猪群）；外购仔猪「用在」填批次号（导出有批次栏的不用填），'
                    '外购种猪填种猪编号；买来直接用掉、不进仓库的，「用在」填种猪群、商品猪（共同）、制造费用或批次号。同一张单第二次贴的整批不算（灰字）。记应付给供应商。',
                    {'sup_in': 13, 'use_in': 16, 'sow_in': 11, 'h_in': 9, 'date': 12, 'sup_x': 15, 'item_x': 16, 'qty_x': 11, 'amt': 12,
                     'heads': 7, 'use_x': 14, 'use': 5, 'tip': 50},
                    prefill=CG_PREFILL)
    for r in range(R0, CG1 + 1):
        inp(ws, r, C['sup_in'])
        inp(ws, r, C['use_in'])
        inp(ws, r, C['sow_in'])
        inp(ws, r, C['h_in'], None, INT)
        g = lambda k: P.g(k, r)
        v = lambda k: P.v(k, r)
        t = lambda k: P.t(k, r)
        d0 = f'AND({P.data(r)},COUNTA({P.row(r)})>0)'
        f = P.base(r)
        f.update({
            'sup_c': P.carry('sup_c', 'sup_in', r),
            'no': f'=IF({d0},{t("no")},"")', 'code': f'=IF({d0},{t("code")},"")', 'pname': f'=IF({d0},{t("name")},"")',
            'unit': f'=IF({d0},{t("unit")},"")',
            'q': f'=IF({d0},{num(v("qty"))},0)', 'pr': f'=IF({d0},{num(v("price"))},0)',
            'a': f'=IF({d0},IF({t("amt")}<>"",{num(v("amt"))},ROUND({num(v("qty"))}*{num(v("price"))},2)),0)',
            'hx': f'=IF({d0},{num(v("heads"))},0)', 'wx': f'=IF({d0},{num(v("wt"))},0)', 'bx': f'=IF({d0},{t("batch")},"")',
            'nok': (f'=IF({d0},IF(AND({isnumtxt(v("qty"))},{isnumtxt(v("price"))},{isnumtxt(v("amt"))},{isnumtxt(v("heads"))},'
                    f'{isnumtxt(v("wt"))}),1,0),1)'),
            'supn': f'=IF({d0},IF({t("sup")}<>"",{t("sup")},{g("sup_c")}),"")',
            'd_raw': f'=IF({d0},IF(ISNUMBER({v("date")}),{v("date")},{t("date")}),"")',
        })
        has = f'OR({g("code")}<>"",{g("pname")}<>"")'
        j = g('j')
        U = f'IF(TRIM(INDEX(物料单位,{j})&"")="","公斤",TRIM(INDEX(物料单位,{j})&""))'
        Pu = f'TRIM(INDEX(物料采购单位,{j})&"")'
        cv = f'N(INDEX(物料换算,{j}))'
        uU, uP, u = f'INDEX(物料单位公斤,{j})', f'INDEX(物料采购公斤,{j})', f'TRIM({g("unit")}&"")'
        cat = g('cat_i')
        utx = f'IF({tr(g("use_in"))}<>"",{tr(g("use_in"))},IF({cat}=4,{g("bx")},""))'
        md = f'IF(ISNUMBER({g("date")}),{mon(g("date"))},0)'
        f.update({
            'date': f'=IF(NOT({d0}),"",IF({g("d_raw")}<>"",{datev(g("d_raw"))},""))',
            'j': f'=IF(AND({d0},{has}),{item_of(g("code"), g("pname"))},0)',
            'cat_i': f'=IF({j}>0,INDEX(物料类别码,{j}),0)',
            'nat': f'=IF({j}>0,INDEX(物料性质码,{j}),0)',
            'uf': (f'=IF({j}=0,0,IF({cat}>3,1,IF(OR({u}="",{u}={U}),1,IF(AND({Pu}<>"",{u}={Pu}),IF({cv}>0,{cv},IF(AND({uP}>0,{uU}>0),'
                   f'{uP}/{uU},0)),IF(AND({wfac(u)}>0,{uU}>0),{wfac(u)}/{uU},0)))))'),
            'sp': f'=IF(AND({d0},{has}),{idx(g("supn"), "单位")},0)',
            'ut': f'=IF(AND({d0},{has}),{use_code(utx)},0)',
            'k': f'=IF({g("ut")}=6,{batch_of(utx)},0)',
            'sw': f'=IF({cat}=5,{sow_of(g("sow_in"))},0)',
            'heads': (f'=IF(AND({d0},{has},{cat}>=4),IF(N({g("h_in")})>0,N({g("h_in")}),IF({g("hx")}>0,{g("hx")},'
                      f'IF(OR({u}="头",{u}=""),{g("q")},0))),"")'),
            'qty_x': f'=IF(AND({d0},{has},{cat}>0,{cat}<=3),{g("q")}*{g("uf")},"")',
            'amt': f'=IF(AND({d0},{has}),{g("a")},"")',
            'key': (f'=IF(AND({d0},{has},ISNUMBER({g("date")})),"#"&{g("date")}&"|"&{g("no")}&"|"&{g("code")}&"|"&{g("pname")}&"|"&'
                    f'{g("q")}&"|"&{g("a")},"")'),
        })
        hd_ = f'N({g("heads")})'
        okc = (f'AND({has},{g("nok")}=1,OR({g("q")}<>0,{g("a")}<>0),ISNUMBER({g("date")}),{g("date")}>=开账日,{md}<={N_MON},{mv(j)},'
               f'{pv(g("sp"))},{g("ut")}>=0,IF({cat}<=3,AND({g("uf")}>0,OR({g("ut")}<>6,{bv(g("k"), md)})),'
               f'IF({cat}=4,AND({g("ut")}=6,{bv(g("k"), md)},{hd_}>0),AND({zv(g("sw"))},{hd_}>0))),{P.first(r, text_key=True)})')
        ok = g('ok')
        f.update({
            'ok': f'=IF(NOT(AND({d0},{has})),0,IF({okc},1,0))',
            'use': f'={ok}',
            'mi': f'=IF({ok}=1,{md},0)',
            'sup_x': f'=IF({g("sp")}>0,INDEX(单位,{g("sp")})&"",IF(AND({d0},{has}),{g("supn")},""))',
            'item_x': f'=IF({j}>0,INDEX(物料名称,{j})&"",IF(AND({d0},{has}),IF({g("pname")}<>"",{g("pname")},{g("code")}),""))',
            'use_x': (f'=IF({ok}=0,"",IF({cat}=4,"批次 "&INDEX(批次号,MAX(1,{g("k")})),IF({cat}=5,"种猪 "&INDEX(种猪编号,MAX(1,{g("sw")})),'
                      f'IF({g("ut")}=0,"入库",{utx}))))'),
            'pk': f'=IF(AND({ok}=1,{cat}<=3,{g("ut")}=0),{j}*100+{g("mi")},0)',
            'dm': f'=IF(AND({ok}=1,{cat}<=3,{g("ut")}>=1),{g("a")},0)',
            'bk': f'=IF(AND({ok}=1,OR({cat}=4,AND({cat}<=3,{g("ut")}=6))),{g("k")}*100+{g("mi")},0)',
            'bkn': f'=IF(AND({ok}=1,{cat}<=3,{g("ut")}=6),{g("bk")}*10+{g("nat")},0)',
            'bn': f'=IF(AND({ok}=1,{cat}<=3,{g("ut")}=6),{g("k")}*10+{g("nat")},0)',
            'onk': f'=IF(AND({ok}=1,{cat}<=3,{g("ut")}>=1,{g("ut")}<>6),({g("ut")}*10+{g("nat")})*100+{g("mi")},0)',
            'gk': f'=IF(AND({ok}=1,{cat}<=3,{g("ut")}>=1,{g("ut")}<>6),{g("ut")}*100+{g("mi")},0)',
            'kg': (f'=IF({ok}=0,0,IF({cat}=4,{g("wx")},IF({g("nat")}=1,{g("q")}*{g("uf")}*INDEX(物料公斤,{j}),0)))'),
            'hd': f'=IF(AND({ok}=1,{cat}=4),{hd_}*{left(g("date"))},0)',
        })
        f['tip'] = codechain(P.head_tips(r) + [
            (f'NOT({has})', '（没有物料的行：标题、空行等，不算）'),
            (f'{g("nok")}=0', '数量、单价、金额、头数、重量认不出来（要是数字；这行不算）'),
            (f'AND({g("q")}=0,{g("a")}=0)', '（没有数量和金额的行，不算）'),
            (f'AND({g("d_raw")}<>"",NOT(ISNUMBER({g("date")})))', '日期认不出来（要像 2026-01-05 这样；这行不算）'),
            (f'NOT(ISNUMBER({g("date")}))', '没有日期（这行不算）'),
            (f'{g("date")}<开账日', '（开账以前的，不算：开账那天的库存在【物料】填期初）'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'{j}=0', '物料认不出来：编码、名称都不在【物料】表（先到【物料】加上；这行不算）'),
            (f'NOT({mv(j)})', '【物料】表这个物料那一行有问题（这行不算）'),
            (f'{g("supn")}=""', '没有供应商：导出没有供应商栏的，在右边「供应商」填（这行不算）'),
            (f'{g("sp")}=0', '供应商不在【往来单位】表（这行不算）'),
            (f'NOT({pv(g("sp"))})', '【往来单位】表这个供应商那一行有问题（这行不算）'),
            (f'{g("ut")}=-1', '「用在」认不出来（填种猪群、商品猪（共同）、制造费用、管理费用、销售费用或批次号；这行不算）'),
            (f'AND({cat}=4,{utx}="")', '外购仔猪要在右边「用在」填批次号（这行不算）'),
            (f'AND({cat}=4,{g("ut")}<>6)', '外购仔猪的「用在」要填批次号（这行不算）'),
            (f'AND({cat}<=3,{g("uf")}=0)', '单位对不上：导出的单位跟【物料】的库存单位不一样（在【物料】填采购单位和换算；这行不算）'),
            (f'AND({g("ut")}=6,NOT({bv(g("k"))}))', '【批次】表这一批那一行有问题（这行不算）'),
            (f'AND({g("ut")}=6,{win_bad(g("k"), md)})', f'日期不在这一批的期间（进栏起 {N_LIFE} 个月；这行不算）'),
            (f'AND({cat}>=4,{hd_}<=0)', '买猪要有头数（导出没有头数栏的在右边「头数」填；这行不算）'),
            (f'AND({cat}=5,{tr(g("sow_in"))}="")', '外购种猪要在右边「种猪编号」填【种猪台账】的编号（这行不算）'),
            (f'AND({cat}=5,{g("sw")}=0)', '种猪编号不在【种猪台账】（这行不算）'),
            (f'AND({cat}=5,NOT({zv(g("sw"))}))', '【种猪台账】这个编号那一行有问题（这行不算）'),
            (f'NOT({P.first(r, text_key=True)})', '（同一张单上面另一批已经贴过，这行不算）'),
            (f'AND({cat}=5,INDEX(种猪来源码,MAX(1,{g("sw")}))<>1)', '注意：【种猪台账】这个编号的来源不是「外购」'),
            (f'AND({cat}<=3,{tr(g("sow_in"))}<>"")', '注意：不是种猪，种猪编号不算'),
            (f'AND({cat}<=3,N({g("h_in")})<>0)', '注意：不是猪，头数不算'),
            (f'OR({g("q")}<0,{g("a")}<0)', '注意：退货（数量或金额是负数）'),
            (f'AND({cat}<=3,{g("ut")}>=1)', '（买来直接用掉的：不进仓库，记到「用在」）'),
        ], empty_if=f'AND(COUNTA({P.row(r)})=0,{tr(g("sup_in"))}="",{tr(g("use_in"))}="",{tr(g("sow_in"))}="",{tr(g("h_in"))}="")')
        fm = {'sup_c': None, 'no': None, 'code': None, 'pname': None, 'unit': None, 'q': GEN, 'pr': GEN, 'a': GEN, 'hx': GEN, 'wx': GEN,
              'bx': None, 'supn': None, 'd_raw': None, 'date': DATE, 'uf': GEN, 'heads': INT, 'qty_x': QTY, 'amt': MONEY, 'key': None,
              'sup_x': None, 'item_x': None, 'use_x': None, 'use': USE_FMT, 'tip': None, 'dm': MONEY, 'kg': GEN}
        for k, val in f.items():
            if k in CG_SHOW:
                auto(ws, r, C[k], val, fm.get(k))
            else:
                helper(ws, r, C[k], val, fm.get(k, INT))
    tip_rules(ws, C['tip'], R0, CG1)
    dv(ws, '=L_单位', f'{C["sup_in"]}{R0}:{C["sup_in"]}{CG1}', warn=True)
    dv(ws, '=L_用在', f'{C["use_in"]}{R0}:{C["use_in"]}{CG1}', warn=True)
    dv(ws, '=L_种猪', f'{C["sow_in"]}{R0}:{C["sow_in"]}{CG1}', warn=True)


# ===================================================================== 销售出库
def build_xs(ws):
    C, H = XSc, XSh
    P = paste_sheet(ws, C, H, XS_HSPEC, XS_HDR, XS_ANCHORS, XS_LAST, XS_MISS, XS1, N_HDR_XS, XS_SPEC, XS_SHOW, XS_INPUT,
                    f'{CO} · 销售出库（卖活猪、猪肉、副产品、仔猪、淘汰种猪；系统导出整张贴在 A4，往下接着贴；也可以照第 4 行的表头手填）',
                    '系统导出的销售明细从 A4 开始整张贴（标题、表头、合计一起贴也可以），下一次接着往下贴；第 4 行是我们自己的表头，也可以照着手填。每一批按表头认栏位（日期、'
                    '单号、客户、品名、单位、数量、重量、头数、单价、金额、批次）。销售类型按【基础资料】④ 产品的品名认，认不出来的在右边选。卖猪（商品猪、仔猪）要填'
                    '批次号和头数：这批猪就转出了，成本按这一批当月的单位成本算；卖淘汰种猪填种猪编号和头数（净值转出）。屠宰卖肉的：杀了几头在【猪只变动】记「屠宰」，'
                    '卖肉的行不用填批次（导出的肉品行有批次和头数的也可以直接在这里填）。导出没有客户栏的在右边填（往下沿用）。同一张单第二次贴的整批不算。记应收给客户。',
                    {'cust_in': 13, 'type_in': 10, 'batch_in': 12, 'sow_in': 11, 'h_in': 9, 'date': 12, 'cust_x': 15, 'pname_x': 14,
                     'type_x': 9, 'heads': 7, 'kg': 10, 'amt': 12, 'batch_x': 13, 'use': 5, 'tip': 50},
                    prefill=XS_PREFILL)
    for r in range(R0, XS1 + 1):
        inp(ws, r, C['cust_in'])
        inp(ws, r, C['type_in'])
        inp(ws, r, C['batch_in'])
        inp(ws, r, C['sow_in'])
        inp(ws, r, C['h_in'], None, INT)
        g = lambda k: P.g(k, r)
        v = lambda k: P.v(k, r)
        t = lambda k: P.t(k, r)
        d0 = f'AND({P.data(r)},COUNTA({P.row(r)})>0)'
        f = P.base(r)
        f.update({
            'cust_c': P.carry('cust_c', 'cust_in', r),
            'no': f'=IF({d0},{t("no")},"")', 'code': f'=IF({d0},{t("code")},"")', 'pname': f'=IF({d0},{t("name")},"")',
            'unit': f'=IF({d0},{t("unit")},"")',
            'q': f'=IF({d0},{num(v("qty"))},0)', 'wx': f'=IF({d0},{num(v("wt"))},0)', 'wjx': f'=IF({d0},{num(v("wtj"))},0)',
            'hx': f'=IF({d0},{num(v("heads"))},0)', 'pr': f'=IF({d0},{num(v("price"))},0)',
            'a': f'=IF({d0},IF({t("amt")}<>"",{num(v("amt"))},ROUND({num(v("qty"))}*{num(v("price"))},2)),0)',
            'bx': f'=IF({d0},{t("batch")},"")',
            'nok': (f'=IF({d0},IF(AND({isnumtxt(v("qty"))},{isnumtxt(v("wt"))},{isnumtxt(v("wtj"))},{isnumtxt(v("heads"))},'
                    f'{isnumtxt(v("price"))},{isnumtxt(v("amt"))}),1,0),1)'),
            'custn': f'=IF({d0},IF({t("cust")}<>"",{t("cust")},{g("cust_c")}),"")',
            'd_raw': f'=IF({d0},IF(ISNUMBER({v("date")}),{v("date")},{t("date")}),"")',
        })
        has = f'OR({g("code")}<>"",{g("pname")}<>"")'
        bt = f'IF({tr(g("batch_in"))}<>"",{tr(g("batch_in"))},{g("bx")})'
        u = f'TRIM({g("unit")}&"")'
        ti = code_of(g('type_in'), SALE_TYPES)
        md = f'IF(ISNUMBER({g("date")}),{mon(g("date"))},0)'
        sw = g('sw')
        f.update({
            'date': f'=IF(NOT({d0}),"",IF({g("d_raw")}<>"",{datev(g("d_raw"))},""))',
            'cp': f'=IF(AND({d0},{has}),{idx(g("custn"), "单位")},0)',
            'pt': f'=IF(OR(NOT({d0}),{g("pname")}=""),0,IFERROR(INDEX(产品类型码,MATCH({esc(g("pname"))},产品名,0)),0))',
            'k': f'=IF(AND({d0},{has}),{batch_of(bt)},0)',
            'sw': f'=IF(AND({d0},{has}),{sow_of(g("sow_in"))},0)',
            'typ': (f'=IF(NOT(AND({d0},{has})),0,IF({ti}>0,{ti},IF({g("pt")}>0,{g("pt")},IF({bt}<>"",1,'
                    f'IF({tr(g("sow_in"))}<>"",5,6)))))'),
            'heads': (f'=IF(AND({d0},{has}),IF(N({g("h_in")})>0,N({g("h_in")}),IF({g("hx")}>0,{g("hx")},IF({u}="头",{g("q")},0))),"")'),
            'kg': (f'=IF(AND({d0},{has}),IF({g("wx")}>0,{g("wx")},IF({g("wjx")}>0,{g("wjx")}*0.5,IF({wfac(u)}>0,{g("q")}*{wfac(u)},0))),"")'),
            'amt': f'=IF(AND({d0},{has}),{g("a")},"")',
            'key': (f'=IF(AND({d0},{has},ISNUMBER({g("date")})),"#"&{g("date")}&"|"&{g("no")}&"|"&{g("code")}&"|"&{g("pname")}&"|"&'
                    f'{g("q")}&"|"&{g("a")}&"|"&{g("wx")},"")'),
        })
        hd_ = f'N({g("heads")})'
        typ = g('typ')
        okc = (f'AND({g("nok")}=1,OR({g("a")}<>0,{hd_}<>0,N({g("kg")})<>0),ISNUMBER({g("date")}),{g("date")}>=开账日,{md}<={N_MON},'
               f'{pv(g("cp"))},OR({tr(g("type_in"))}="",{ti}>0),NOT(AND({bt}<>"",{tr(g("sow_in"))}<>"")),'
               f'OR({bt}="",{bv(g("k"), md)}),OR({tr(g("sow_in"))}="",AND({zv(sw)},{hd_}>0)),'
               f'NOT(AND(OR({typ}=1,{typ}=4),OR({bt}="",{hd_}<=0))),{hd_}>=0,{P.first(r, text_key=True)})')
        ok = g('ok')
        f.update({
            'ok': f'=IF(NOT(AND({d0},{has})),0,IF({okc},1,0))',
            'use': f'={ok}',
            'mi': f'=IF({ok}=1,{md},0)',
            'bk': f'=IF(AND({ok}=1,{g("k")}>0),{g("k")}*100+{g("mi")},0)',
            'hd': f'=IF({g("bk")}>0,-{hd_}*{left(g("date"))},0)',
            'tk': f'=IF({ok}=1,{typ}*100+{g("mi")},0)',
            'nv': f'=IF(AND({ok}=1,{sw}>0),{_sw_net(sw, hd_, g("mi"))},0)',
            'sdh': f'=IF(AND({ok}=1,{sw}>0),{hd_}*INDEX(种猪每头月折旧,{sw}),0)',
            'ss1': f'=IF(AND({ok}=1,{sw}>0),INDEX(种猪起提,{sw}),0)',
            'se': f'=IF(AND({ok}=1,{sw}>0),INDEX(种猪止提,{sw}),0)',
            'shd': f'=IF(AND({ok}=1,{sw}>0),-{hd_}*{left(g("date"))},0)',
            'cust_x': f'=IF({g("cp")}>0,INDEX(单位,{g("cp")})&"",IF(AND({d0},{has}),{g("custn")},""))',
            'pname_x': f'=IF(AND({d0},{has}),IF({g("pname")}<>"",{g("pname")},{g("code")}),"")',
            'type_x': f'=IF({typ}>0,{chooser(SALE_TYPES, typ)},"")',
            'batch_x': (f'=IF(NOT(AND({d0},{has})),"",IF({g("k")}>0,INDEX(批次号,{g("k")})&"",IF({sw}>0,"种猪 "&INDEX(种猪编号,{sw}),{bt})))'),
        })
        f['tip'] = codechain(P.head_tips(r) + [
            (f'NOT({has})', '（没有品名的行：标题、空行等，不算）'),
            (f'{g("nok")}=0', '数量、重量、头数、单价、金额认不出来（要是数字；这行不算）'),
            (f'AND({g("a")}=0,{hd_}=0,N({g("kg")})=0)', '（没有金额、头数、重量的行，不算）'),
            (f'AND({g("d_raw")}<>"",NOT(ISNUMBER({g("date")})))', '日期认不出来（要像 2026-01-05 这样；这行不算）'),
            (f'NOT(ISNUMBER({g("date")}))', '没有日期（这行不算）'),
            (f'{g("date")}<开账日', '（开账以前的，不算：开账那天的应收在【往来单位】填期初）'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'{g("custn")}=""', '没有客户：导出没有客户栏的，在右边「客户」填（散客可以填「零售客户」；这行不算）'),
            (f'{g("cp")}=0', '客户不在【往来单位】表（这行不算）'),
            (f'NOT({pv(g("cp"))})', '【往来单位】表这个客户那一行有问题（这行不算）'),
            (f'AND({tr(g("type_in"))}<>"",{ti}=0)', '销售类型只选 ' + '、'.join(SALE_TYPES) + '（这行不算）'),
            (f'AND({bt}<>"",{tr(g("sow_in"))}<>"")', '批次号、种猪编号只能填一个（这行不算）'),
            (f'AND({bt}<>"",{g("k")}=0)', '批次号不在【批次】表（这行不算）'),
            (f'AND({bt}<>"",NOT({bv(g("k"))}))', '【批次】表这一批那一行有问题，或者还没进栏（这行不算）'),
            (f'AND({bt}<>"",{win_bad(g("k"), md)})', f'日期不在这一批的期间（进栏起 {N_LIFE} 个月；这行不算）'),
            (f'AND(OR({typ}=1,{typ}=4),{bt}="")', '卖商品猪、仔猪要填批次号（右边「批次号」；成本才转得出来；这行不算）'),
            (f'AND(OR({typ}=1,{typ}=4),{hd_}<=0)', '卖商品猪、仔猪要有头数（导出没有头数栏的在右边「头数」填；这行不算）'),
            (f'{hd_}<0', '头数不能是负数（退货的猪在【猪只变动】记盘盈；这行不算）'),
            (f'AND({tr(g("sow_in"))}<>"",{sw}=0)', '种猪编号不在【种猪台账】（这行不算）'),
            (f'AND({tr(g("sow_in"))}<>"",NOT({zv(sw)}))', '【种猪台账】这个编号那一行有问题（这行不算）'),
            (f'AND({tr(g("sow_in"))}<>"",{hd_}<=0)', '卖淘汰种猪要有头数（这行不算）'),
            (f'NOT({P.first(r, text_key=True)})', '（同一张单上面另一批已经贴过，这行不算）'),
            (f'AND({typ}=5,{tr(g("sow_in"))}="")', '注意：淘汰种猪没填种猪编号：种猪台账不会减少（没卖的、自宰的在【猪只变动】记种猪淘汰）'),
            (f'AND({ti}=0,{g("pt")}=0,{g("pname")}<>"")', '注意：品名不在【基础资料】④ 产品，按有没有批次、种猪编号认类型（可以在右边选）'),
            (f'AND({typ}<>1,{typ}<>4,{bt}<>"",{hd_}>0)', '（卖的是这一批的猪：头数和成本从这一批转出）'),
            (f'{g("a")}<0', '注意：金额是负数（退货、折让）'),
        ], empty_if=(f'AND(COUNTA({P.row(r)})=0,{tr(g("cust_in"))}="",{tr(g("type_in"))}="",{tr(g("batch_in"))}="",'
                     f'{tr(g("sow_in"))}="",{tr(g("h_in"))}="")'))
        fm = {'cust_c': None, 'no': None, 'code': None, 'pname': None, 'unit': None, 'q': GEN, 'wx': GEN, 'wjx': GEN, 'hx': GEN,
              'pr': GEN, 'a': GEN, 'bx': None, 'custn': None, 'd_raw': None, 'date': DATE, 'heads': INT, 'kg': QTY, 'amt': MONEY,
              'key': None, 'cust_x': None, 'pname_x': None, 'type_x': None, 'batch_x': None, 'use': USE_FMT, 'tip': None, 'nv': MONEY,
              'sdh': '0.0000'}
        for k, val in f.items():
            if k in XS_SHOW:
                auto(ws, r, C[k], val, fm.get(k))
            else:
                helper(ws, r, C[k], val, fm.get(k, INT))
    tip_rules(ws, C['tip'], R0, XS1)
    dv(ws, '=L_单位', f'{C["cust_in"]}{R0}:{C["cust_in"]}{XS1}', warn=True)
    dv(ws, ','.join(SALE_TYPES), f'{C["type_in"]}{R0}:{C["type_in"]}{XS1}')
    dv(ws, '=L_批次', f'{C["batch_in"]}{R0}:{C["batch_in"]}{XS1}', warn=True)
    dv(ws, '=L_种猪', f'{C["sow_in"]}{R0}:{C["sow_in"]}{XS1}', warn=True)


# ===================================================================== 猪只变动
def build_bd(ws):
    C = BDc
    fm = {'date': DATE_CN, 'heads': INT, 'wt': QTY, 'val': MONEY}
    last = list_sheet(ws, BD_SPEC, C, BD_INPUT, BD_HIDDEN, BD1, f'{CO} · 猪只变动（断奶转入、死亡、屠宰、自用、转种猪、盘点；种猪淘汰、死亡）',
                      '一次变动一行（同一天同一批可以合成一行）：断奶转入＝自繁仔猪断奶进批次（成本＝当月自繁仔猪单位成本）；死亡、盘亏＝这一批少了（死亡的成本按基础资料'
                      '设的：存活猪负担或计入损失）；屠宰＝杀了自己卖肉（成本转营业成本「屠宰猪成本」，肉在销售出库卖，不用填批次）；自用＝自己吃、招待（成本算管理费用）；'
                      '转种猪＝从批次选出来留种（填种猪编号和价值，价值手填，【种猪台账】那一行的原值要一样）；盘盈＝多出来的（不算成本）。种猪淘汰（没卖的：自宰、送人）、'
                      '种猪死亡填种猪编号（卖掉的在销售出库填种猪编号）。卖猪不在这里记（销售出库填批次号和头数）。',
                      {'date': 15, 'type': 10, 'batch': 13, 'sow': 13, 'heads': 8, 'wt': 10, 'val': 12, 'note': 22, 'tip': 46},
                      'C4', TAB_GREEN, note_h=86, hdr_h=58, fmts=fm)
    for r in range(R0, BD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        md = f'IF(ISNUMBER({c("date")}),{mon(c("date"))},0)'
        typ, k, sw = c('typ'), c('k'), c('sw')
        hd_ = f'N({c("heads")})'
        isb = f'AND({typ}>=1,{typ}<=7)'
        okc = (f'AND(ISNUMBER({c("date")}),{c("date")}>=开账日,{md}<={N_MON},{typ}>0,{numok(c("heads"), c("wt"), c("val"))},{hd_}>0,'
               f'IF({isb},AND({bv(c("kraw"), md)},IF({typ}=5,AND({zv(c("swraw"))},INDEX(种猪来源码,MAX(1,{c("swraw")}))=2,'
               f'ISNUMBER({c("val")}),N({c("val")})>=0),{tr(c("sow"))}="")),AND({zv(c("swraw"))},{tr(c("batch"))}="")))')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'typ': f'=IF({tr(c("type"))}="",0,{code_of(c("type"), BD_TYPES)})',
            'kraw': '=' + batch_of(c('batch')),
            'swraw': '=' + sow_of(c('sow')),
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'k': f'=IF(AND({c("ok")}=1,{isb}),{c("kraw")},0)',
            'sw': f'=IF(AND({c("ok")}=1,OR({typ}=5,{typ}>=8)),{c("swraw")},0)',
            'bk': f'=IF({k}>0,{k}*100+{c("mi")},0)',
            'tk': f'=IF({c("bk")}>0,{c("bk")}*10+{typ},0)',
            'hd': f'=IF({c("bk")}>0,IF(OR({typ}=1,{typ}=7),1,-1)*{hd_}*{left(c("date_u"))},0)',
            'shd': f'=IF(AND({c("ok")}=1,{typ}>=8),-{hd_}*{left(c("date_u"))},0)',
            'nv': f'=IF(AND({c("ok")}=1,{typ}>=8),{_sw_net(sw, hd_, c("mi"))},0)',
            'sdh': f'=IF(AND({c("ok")}=1,{typ}>=8),{hd_}*INDEX(种猪每头月折旧,{sw}),0)',
            'ss1': f'=IF(AND({c("ok")}=1,{typ}>=8),INDEX(种猪起提,{sw}),0)',
            'se': f'=IF(AND({c("ok")}=1,{typ}>=8),INDEX(种猪止提,{sw}),0)',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的猪填在【批次】【种猪台账】的期初）') + [
            (f'{tr(c("type"))}=""', '类型没选（' + '、'.join(BD_TYPES) + '）'),
            (f'{typ}=0', '类型只选 ' + '、'.join(BD_TYPES)),
            (f'NOT({numok(c("heads"), c("wt"), c("val"))})', '头数、重量、价值要填数字'),
            (f'{hd_}<=0', '头数要填（大于 0）'),
            (f'AND({isb},{tr(c("batch"))}="")', '要填批次号'),
            (f'AND({isb},{c("kraw")}=0)', '批次号不在【批次】表'),
            (f'AND({isb},{typ}<>1,{typ}<>7,NOT({bv(c("kraw"))}))', '【批次】表这一批那一行有问题，或者还没进栏'),
            (f'AND({isb},NOT({bv(c("kraw"))}))', '【批次】表这一批那一行有问题'),
            (f'AND({isb},{win_bad(c("kraw"), md)})', f'日期不在这一批的期间（进栏起 {N_LIFE} 个月）'),
            (f'AND({typ}=5,{tr(c("sow"))}="")', '转种猪要填种猪编号（先在【种猪台账】建一行，来源选自留）'),
            (f'AND(OR({typ}=5,{typ}>=8),{tr(c("sow"))}<>"",{c("swraw")}=0)', '种猪编号不在【种猪台账】'),
            (f'AND(OR({typ}=5,{typ}>=8),NOT({zv(c("swraw"))}))', '【种猪台账】这个编号那一行有问题'),
            (f'AND({typ}=5,INDEX(种猪来源码,MAX(1,{c("swraw")}))<>2)', '转种猪的那一行【种猪台账】来源要选「自留」'),
            (f'AND({typ}=5,NOT(ISNUMBER({c("val")})))', '转种猪要填价值（转出这一批的成本，也是种猪的原值；可以看报表本【批次成本】这一批的单位成本）'),
            (f'AND({typ}=5,N({c("val")})<0)', '价值不能是负数'),
            (f'AND({typ}>=8,{tr(c("sow"))}="")', '种猪淘汰、死亡要填种猪编号'),
            (f'AND({typ}>=8,{tr(c("batch"))}<>"")', '种猪的不用填批次号（这行不算）'),
            (f'AND({isb},{typ}<>5,{tr(c("sow"))}<>"")', '这个类型不用填种猪编号（这行不算）'),
            (f'AND({typ}<>5,ISNUMBER({c("val")}))', '注意：只有转种猪才填价值（这个不算）'),
            (f'AND({hd_}<>INT({hd_}),{hd_}>0)', '注意：头数不是整数'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("type"))}="",{tr(c("batch"))}="",{tr(c("sow"))}="",{tr(c("heads"))}="")')
        put(ws, r, C, f, BD_HIDDEN, {'date_u': DATE, 'nv': MONEY, 'sdh': '0.0000'})
    finish(ws, C, BD_HIDDEN, C['tip'], BD1, last)
    dv(ws, ','.join(BD_TYPES), f'{C["type"]}{R0}:{C["type"]}{BD1}')
    dv(ws, '=L_批次', f'{C["batch"]}{R0}:{C["batch"]}{BD1}', warn=True)
    dv(ws, '=L_种猪', f'{C["sow"]}{R0}:{C["sow"]}{BD1}', warn=True)


# ===================================================================== 领用登记
def build_ly(ws):
    C = LYc
    fm = {'date': DATE_CN, 'qty': QTY}
    last = list_sheet(ws, LY_SPEC, C, LY_INPUT, LY_HIDDEN, LY1, f'{CO} · 领用登记（饲料、兽药疫苗、其他物料从仓库领出来用）',
                      '领一次记一行（可以按日或按月、按批次汇总一行）：物料填编码或名称，数量用【物料】的库存单位，「用在」选种猪群、某个批次号（只算这一批）、商品猪（共同）'
                      '（按分摊依据分给所有批次）、制造费用（种猪群和批次一起分）、管理费用或销售费用。成本＝数量×这个物料当月的加权单价（报表本算）。不想每次登记的，'
                      '也可以只在【物料盘点】月底盘点：账面－实盘的差额当作领用，记到「差额记到」。',
                      {'date': 15, 'item': 18, 'qty': 12, 'use': 16, 'note': 22, 'unit': 8, 'tip': 46},
                      'C4', TAB_GREEN, note_h=58, hdr_h=58, fmts=fm)
    for r in range(R0, LY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        md = f'IF(ISNUMBER({c("date")}),{mon(c("date"))},0)'
        j, ut = c('j'), c('ut')
        okc = (f'AND(ISNUMBER({c("date")}),{c("date")}>=开账日,{md}<={N_MON},{mv(j)},INDEX(物料类别码,MAX(1,{j}))<=3,'
               f'{numok(c("qty"))},N({c("qty")})<>0,{ut}>=1,OR({ut}<>6,{bv(c("k"), md)}))')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'j': '=' + item_one(c('item')),
            'cat_i': f'=IF({j}>0,INDEX(物料类别码,{j}),0)',
            'nat': f'=IF({j}>0,INDEX(物料性质码,{j}),0)',
            'ut': '=' + use_code(c('use')),
            'k': f'=IF({ut}=6,{batch_of(c("use"))},0)',
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'pk': f'=IF({c("ok")}=1,{j}*100+{c("mi")},0)',
            'unit': f'=IF({j}>0,IF(TRIM(INDEX(物料单位,{j})&"")="","公斤",TRIM(INDEX(物料单位,{j})&"")),"")',
            'kg': f'=IF(AND({c("ok")}=1,{c("nat")}=1),N({c("qty")})*INDEX(物料公斤,{j}),0)',
        }
        keys(f, c, ut, c('k'), c('mi'), c('nat'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("item"))}=""', '物料没填'),
            (f'{j}=0', '物料不在【物料】表（编码或名称对不上）'),
            (f'NOT({mv(j)})', '【物料】表这个物料那一行有问题'),
            (f'{c("cat_i")}>3', '仔猪、种猪不用领用（外购的在采购入库就进批次、种猪台账了）'),
            (f'NOT({numok(c("qty"))})', '数量要填数字'),
            (f'N({c("qty")})=0', '没填数量'),
            (f'{tr(c("use"))}=""', '「用在」没选（种猪群、批次号、商品猪（共同）、制造费用…）'),
            (f'{ut}=-1', '「用在」认不出来（填种猪群、商品猪（共同）、制造费用、管理费用、销售费用或批次号）'),
            (f'AND({ut}=6,NOT({bv(c("k"))}))', '【批次】表这一批那一行有问题，或者还没进栏'),
            (f'AND({ut}=6,{win_bad(c("k"), md)})', f'日期不在这一批的期间（进栏起 {N_LIFE} 个月）'),
            (f'N({c("qty")})<0', '注意：数量是负数（退回仓库）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("item"))}="",{tr(c("qty"))}="",{tr(c("use"))}="")')
        put(ws, r, C, f, LY_HIDDEN, {'date_u': DATE, 'unit': None, 'kg': GEN})
    finish(ws, C, LY_HIDDEN, C['tip'], LY1, last)
    dv(ws, '=L_物料', f'{C["item"]}{R0}:{C["item"]}{LY1}', warn=True)
    dv(ws, '=L_用在', f'{C["use"]}{R0}:{C["use"]}{LY1}', warn=True)


# ===================================================================== 物料盘点
def build_pd(ws):
    C = PDc
    fm = {'date': DATE_CN, 'count': QTY}
    last = list_sheet(ws, PD_SPEC, C, PD_INPUT + PD_CALC, PD_HIDDEN, PD1, f'{CO} · 物料盘点（月底盘点：账面－实盘＝没登记的领用）',
                      '月底盘点一次填一行（一个物料一个月一行）：实盘数量用库存单位。账面数量＝上次盘点（没有＝期初）＋中间的采购入库－领用登记。差额（账面－实盘）当作那个月'
                      '没登记的领用，成本按当月加权单价，记到「差额记到」（淡绿＝制造费用：种猪群和批次一起分；饲料只给商品猪的改成商品猪（共同），只给一批的填批次号）。'
                      '负数＝盘盈。领用都登记了的，差额就是损耗。',
                      {'date': 15, 'item': 18, 'count': 12, 'use': 16, 'note': 18, 'unit': 8, 'book': 12, 'diff': 12, 'tip': 46},
                      'C4', TAB_GREEN, note_h=58, hdr_h=58, fmts=fm)
    for r in range(R0, PD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        md = f'IF(ISNUMBER({c("date")}),{mon(c("date"))},0)'
        j, ut = c('j'), c('ut')
        content = f'OR({tr(c("date"))}<>"",{tr(c("item"))}<>"",{tr(c("count"))}<>"")'
        calc_cell(ws, r, C['use'], f'=IF({content},"制造费用","")', GEN)
        okc = (f'AND(ISNUMBER({c("date")}),{c("date")}>=开账日,{md}<={N_MON},{mv(j)},INDEX(物料类别码,MAX(1,{j}))<=3,'
               f'ISNUMBER({c("count")}),N({c("count")})>=0,{ut}>=1,OR({ut}<>6,{bv(c("k"), md)}))')
        pk_lo, pk_hi = f'{j}*100+{c("pm")}', f'{j}*100+{c("mi")}'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'j': '=' + item_one(c('item')),
            'nat': f'=IF({j}>0,INDEX(物料性质码,{j}),0)',
            'ut': '=' + use_code(c('use')),
            'k': f'=IF({ut}=6,{batch_of(c("use"))},0)',
            'mi': f'=IF({c("ok")}=1,{md},0)',
        }
        # duplicates: a second count of the same item in the same month does not count
        prev = (f'COUNTIFS(${C["j"]}${R0}:{C["j"]}{r - 1},{j},${C["mi"]}${R0}:{C["mi"]}{r - 1},{md})' if r > R0 else '0')
        f['ok'] = f'=IF(AND({okc},{prev}=0),1,0)'
        f.update({
            'pm': f'=IF({c("ok")}=0,0,_xlfn.MAXIFS({pd_("mi")},{pd_("j")},{j},{pd_("mi")},"<"&{c("mi")},{pd_("ok")},1))',
            'pq': (f'=IF({c("ok")}=0,0,IF({c("pm")}=0,N(INDEX(物料期初数量,{j})),SUMIFS({pd_("count")},{pd_("j")},{j},{pd_("mi")},{c("pm")},'
                   f'{pd_("ok")},1)))'),
            'book': (f'=IF({c("ok")}=0,"",{c("pq")}+SUMIFS({cg_("qty_x")},{cg_("pk")},">"&({pk_lo}),{cg_("pk")},"<="&({pk_hi}))'
                     f'-SUMIFS({ly_("qty")},{ly_("pk")},">"&({pk_lo}),{ly_("pk")},"<="&({pk_hi})))'),
            'diff': f'=IF({c("ok")}=0,"",{c("book")}-N({c("count")}))',
            'pk': f'=IF({c("ok")}=1,{j}*100+{c("mi")},0)',
            'unit': f'=IF({j}>0,IF(TRIM(INDEX(物料单位,{j})&"")="","公斤",TRIM(INDEX(物料单位,{j})&"")),"")',
            'kg': f'=IF(AND({c("ok")}=1,{c("nat")}=1),N({c("diff")})*INDEX(物料公斤,{j}),0)',
        })
        keys(f, c, ut, c('k'), c('mi'), c('nat'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填盘点日期', '（开账以前的，不算：开账那天的库存填在【物料】期初）') + [
            (f'{tr(c("item"))}=""', '物料没填'),
            (f'{j}=0', '物料不在【物料】表（编码或名称对不上）'),
            (f'NOT({mv(j)})', '【物料】表这个物料那一行有问题'),
            (f'INDEX(物料类别码,MAX(1,{j}))>3', '仔猪、种猪不在这里盘（猪的盘点在【猪只变动】记盘亏、盘盈）'),
            (f'NOT(ISNUMBER({c("count")}))', '实盘数量要填数字'),
            (f'N({c("count")})<0', '实盘数量不能是负数'),
            (f'{ut}=-1', '「差额记到」认不出来（填种猪群、商品猪（共同）、制造费用、管理费用、销售费用或批次号）'),
            (f'{ut}=0', '「差额记到」没填'),
            (f'AND({ut}=6,NOT({bv(c("k"))}))', '【批次】表这一批那一行有问题，或者还没进栏'),
            (f'AND({ut}=6,{win_bad(c("k"), md)})', f'日期不在这一批的期间（进栏起 {N_LIFE} 个月）'),
            (f'{prev}>0', '这个物料这个月上面已经盘过了（只认第一行）'),
            (f'AND({c("ok")}=1,N({c("diff")})<0)', '注意：实盘比账面多（盘盈）'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, PD_HIDDEN, {'date_u': DATE, 'unit': None, 'book': QTY, 'diff': QTY, 'pq': GEN, 'kg': GEN})
    finish(ws, C, PD_HIDDEN, C['tip'], PD1, last)
    dv(ws, '=L_物料', f'{C["item"]}{R0}:{C["item"]}{PD1}', warn=True)
    dv(ws, '=L_用在', f'{C["use"]}{R0}:{C["use"]}{PD1}', warn=True)
