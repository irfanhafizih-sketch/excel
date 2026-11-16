"""商砼 entry book, part 2: 发货汇总 (one row a day or batch × project × strength grade), 采购入库, 原材料盘点, 车辆月报."""
from ebasest import *


# ===================================================================== 发货汇总
def build_fh(ws):
    C = FHc
    fm = {'date': DATE_CN, 'trips': INT, 'vol': VOLF, 'extra': MONEY}
    last = list_sheet(ws, FH_SPEC, C, FH_INPUT + FH_CALC, FH_HIDDEN, FH1, f'{CO} · 发货汇总（一天或一批、一个项目、一个强度等级一行）',
                      '每天（或者每一批）按项目、强度等级汇总一行：车数、发货方量（出厂的，算材料消耗和成本）、结算方量（客户签收、按它收钱：淡绿＝发货方量，签收少了直接改）。'
                      '运距、单价、超距加价、泵送单价（淡绿）从【工程项目】【价格表】带出来，可以直接改；其他加价（抗渗、早强、冬施、小方量补差…）手填。'
                      '金额（淡绿）＝结算方量×（单价＋超距加价＋其他加价＋泵送单价），按合同算的总价不一样也可以直接改。退回来的灰（退货）填负数的方量。'
                      '不要在中间插行；红字的行不算。',
                      {'date': 15, 'no': 10, 'proj': 20, 'prod': 10, 'part': 12, 'pump': 10, 'trips': 7, 'vol': 11, 'svol': 11, 'km': 9,
                       'price': 10, 'over': 10, 'extra': 10, 'pprice': 10, 'amt': 13, 'note': 14, 'tip': 40}, 'D4', TAB_GREEN,
                      note_h=72, hdr_h=72, fmts=fm)
    for r in range(R0, FH1 + 1):
        c = lambda k: f'{C[k]}{r}'
        x, p, pm = c('x'), c('p'), c('pm')
        content = f'OR({tr(c("date"))}<>"",{tr(c("proj"))}<>"",{tr(c("prod"))}<>"",{tr(c("vol"))}<>"")'
        du = c('date_u')
        calc_cell(ws, r, C['svol'], f'=IF(AND({content},ISNUMBER({c("vol")})),{c("vol")},"")', VOLF)
        calc_cell(ws, r, C['km'], f'=IF(AND({content},{x}>0),N(INDEX(项目运距,{x})),"")', '0.##')
        calc_cell(ws, r, C['price'], (f'=IF(AND({content},{p}>0),IF({c("kp")}>0,{price_of(c("kp"))},IF({c("kg")}>0,{price_of(c("kg"))},'
                                      f'N(INDEX(产品默认价,{p})))),"")'), MONEY)
        calc_cell(ws, r, C['over'], f'=IF(AND({content},{x}>0),N(INDEX(项目超距,{x})),"")', MONEY)
        calc_cell(ws, r, C['pprice'], (f'=IF(AND({content},{pm}>0),IF({c("qp")}>0,{price_of(c("qp"))},IF({c("qg")}>0,{price_of(c("qg"))},'
                                       f'N(INDEX(泵送默认价,{pm})))),"")'), MONEY)
        calc_cell(ws, r, C['amt'], (f'=IF({content},ROUND(N({c("svol")})*(N({c("price")})+N({c("over")})+N({c("extra")})+N({c("pprice")})),2),"")'),
                  MONEY)
        md = mon(du)
        nums = numok(c('trips'), c('vol'), c('svol'), c('km'), c('price'), c('over'), c('extra'), c('pprice'), c('amt'))
        pm_ok = f'OR({tr(c("pump"))}="",AND({pm}>0,INDEX(泵送第一个,MAX(1,{pm}))=1))'
        okc = (f'AND({du}>=开账日,{md}<={N_MON},{xv(x)},{prv(p)},{pm_ok},{nums},ISNUMBER({c("vol")}),N({c("vol")})<>0,'
               f'ISNUMBER({c("amt")}))')
        okr = f'{c("ok")}=1'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'x': '=' + idx(c('proj'), '项目'),
            'c': f'=IF({x}>0,N(INDEX(项目客户序,{x})),0)',
            'p': '=' + idx(c('prod'), '产品'),
            'pm': '=' + idx(c('pump'), '泵送方式'),
            'pumped': f'=IF({pm}>0,N(INDEX(泵送标记,{pm})),0)',
            'kp': f'=IF(AND({x}>0,{p}>0,{du}>0),{price_at(f"({x}*1000+{p})*100000", du)},0)',
            'kg': f'=IF(AND({p}>0,{du}>0),{price_at(f"{p}*100000", du)},0)',
            'qp': f'=IF(AND({x}>0,{pm}>0,{du}>0),{price_at(f"({x}*1000+{JG_PM}+{pm})*100000", du)},0)',
            'qg': f'=IF(AND({pm}>0,{du}>0),{price_at(f"({JG_PM}+{pm})*100000", du)},0)',
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'rv2': f'=IF({okr},ROUND(N({c("svol")})*N({c("pprice")}),2),0)',
            'rv3': f'=IF({okr},ROUND(N({c("svol")})*N({c("over")}),2),0)',
            'rv4': f'=IF({okr},ROUND(N({c("svol")})*N({c("extra")}),2),0)',
            'rv1': f'=IF({okr},N({c("amt")})-{c("rv2")}-{c("rv3")}-{c("rv4")},0)',
            'fk': f'=IF({okr},N({c("vol")})*N({c("km")}),0)',
            'pv': f'=IF(AND({okr},{c("pumped")}=1),N({c("vol")}),0)',
            'pkm': f'=IF({okr},{p}*100+{c("mi")},0)',
            'xm': f'=IF({okr},{x}*100+{c("mi")},0)',
            'cm': f'=IF({okr},{c("c")}*100+{c("mi")},0)',
            'sk': f'=IF({okr},{du}*100000+{SK_OFF["fh"] + r - R0 + 1},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天工地欠的填在【工程项目】期初应收）') + [
            (f'{tr(c("proj"))}=""', '项目没填'),
            (f'{x}=0', '项目不在【工程项目】表'),
            (f'NOT({xv(x)})', '【工程项目】表这个项目那一行有问题'),
            (f'{tr(c("prod"))}=""', '强度等级没填'),
            (f'{p}=0', '强度等级不在【配合比】表'),
            (f'NOT({prv(p)})', '【配合比】这个强度等级那一行有问题'),
            (f'AND({tr(c("pump"))}<>"",{pm}=0)', '泵送方式不在【基础资料】④'),
            (f'NOT({pm_ok})', '【基础资料】④ 这个泵送方式那一行有问题'),
            (f'NOT({nums})', '车数、方量、运距、单价、金额要填数字'),
            (f'NOT(ISNUMBER({c("vol")}))', '没填发货方量'),
            (f'N({c("vol")})=0', '发货方量是 0'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额'),
            (f'N({c("vol")})<0', '注意：发货方量是负数（退货）'),
            (f'N({c("price")})=0', '注意：单价是 0（价格表、配合比都没有这个等级的价）'),
            (f'N(INDEX(项目状态码,MAX(1,{x})))>1', '注意：这个项目的状态是已完工或停供'),
            (f'AND(N({c("km")})=0,运输依据码=1)', '注意：没有运距（运输成本按方公里分不到这一行）'),
            (f'AND(N(INDEX(产品合计,MAX(1,{p})))=0)', '注意：这个等级的配合比没填材料用量（理论材料成本 0）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FH_HIDDEN, {'date_u': DATE, 'rv1': MONEY, 'rv2': MONEY, 'rv3': MONEY, 'rv4': MONEY, 'fk': '0.##', 'pv': '0.##',
                                    'kp': '0', 'kg': '0', 'qp': '0', 'qg': '0', 'sk': '0'})
    finish(ws, C, FH_HIDDEN, C['tip'], FH1, last)
    print_to_last(ws, [C['date'], C['proj'], C['vol']], C['err'], last, FH1)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{FH1}', warn=True)
    dv(ws, '=L_产品', f'{C["prod"]}{R0}:{C["prod"]}{FH1}', warn=True)
    dv(ws, '=L_泵送', f'{C["pump"]}{R0}:{C["pump"]}{FH1}', warn=True)


# ===================================================================== 采购入库
def build_cg(ws):
    C = CGc
    fm = {'date': DATE_CN, 'qty': QTY, 'deduct': RATE, 'price': '#,##0.00##', 'qx': QTY}
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT + CG_CALC, CG_HIDDEN, CG1, f'{CO} · 采购入库（水泥、砂石、外加剂…：一车一行，或一天一个供应商一个材料一行）',
                      '每一车（或者按天汇总）记一行：供应商、材料（编码或名称）、数量（采购单位：吨或方；退货填负数）、扣杂（砂石扣水扣杂，例如 2%）、单价。'
                      '结算数量（淡绿）＝数量×（1－扣杂），金额（淡绿）＝结算数量×单价，按供应商的对账单不一样直接改。只填金额不填数量的＝补差价、运费补贴这种'
                      '（只调整成本，不加库存）。记欠供应商的货款（应付），付钱在资金流水记「付材料款」选这个供应商。不要在中间插行；红字的行不算。',
                      {'date': 15, 'no': 10, 'sup': 18, 'item': 12, 'qty': 11, 'deduct': 9, 'sqty': 11, 'price': 10, 'amt': 13, 'note': 14,
                       'unit': 8, 'qx': 11, 'tip': 40}, 'D4', TAB_GREEN, note_h=72, hdr_h=58, fmts=fm)
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j, sp = c('j'), c('sp')
        content = f'OR({tr(c("date"))}<>"",{tr(c("sup"))}<>"",{tr(c("item"))}<>"",{tr(c("qty"))}<>"",{tr(c("price"))}<>"")'
        du = c('date_u')
        calc_cell(ws, r, C['sqty'], f'=IF(AND({content},ISNUMBER({c("qty")})),ROUND({c("qty")}*(1-N({c("ded_u")})),4),"")', QTY)
        calc_cell(ws, r, C['amt'], (f'=IF(AND({content},ISNUMBER({c("sqty")}),ISNUMBER({c("price")})),ROUND({c("sqty")}*{c("price")},2),"")'),
                  MONEY)
        md = mon(du)
        rt = rate_of(c('deduct'))
        nums = numok(c('qty'), c('sqty'), c('price'), c('amt'))
        okc = (f'AND({du}>=开账日,{md}<={N_MON},{mv(j)},{pv(sp)},{nums},OR({tr(c("deduct"))}="",AND({rt}<>"",N({rt})>=0,N({rt})<1)),'
               f'ISNUMBER({c("amt")}),OR(N({c("sqty")})<>0,N({c("amt")})<>0),OR(N({c("sqty")})=0,{c("cv")}>0))')
        okr = f'{c("ok")}=1'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'j': '=' + item_one(c('item')),
            'sp': '=' + idx(c('sup'), '单位'),
            'ded_u': f'=IF({tr(c("deduct"))}="",0,IF({rt}="",0,{rt}))',
            'cv': f'=IF({j}>0,N(INDEX(材料换算,{j})),0)',
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'pk': f'=IF({okr},{j}*100+{c("mi")},0)',
            'sk': f'=IF({okr},{du}*100000+{SK_OFF["cg"] + r - R0 + 1},0)',
        }
        unit_d = (f'IF({j}>0,IF(INDEX(材料采购单位,{j})&""<>"",INDEX(材料采购单位,{j})&"",IF(INDEX(材料单位,{j})&""<>"",'
                  f'INDEX(材料单位,{j})&"","吨")),"")')
        f['unit'] = f'=IF({content},{unit_d},"")'
        f['qx'] = f'=IF({okr},N({c("sqty")})*{c("cv")},"")'
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天的库存填在【原材料】期初）') + [
            (f'{tr(c("sup"))}=""', '供应商没填'),
            (f'{sp}=0', '供应商不在【往来单位】表'),
            (f'NOT({pv(sp)})', '【往来单位】表这个单位那一行有问题'),
            (f'{tr(c("item"))}=""', '材料没填'),
            (f'{j}=0', '材料不在【原材料】表（编码或名称对不上）'),
            (f'NOT({mv(j)})', '【原材料】表这个材料那一行有问题'),
            (f'NOT({nums})', '数量、单价、金额要填数字'),
            (f'AND({tr(c("deduct"))}<>"",OR({rt}="",N({rt})<0,N({rt})>=1))', '扣杂填 0～100% 之间（2% 这样）'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填单价，或者直接填金额）'),
            (f'AND(N({c("sqty")})=0,N({c("amt")})=0)', '数量、金额都是 0'),
            (f'AND(N({c("sqty")})<>0,{c("cv")}<=0)', '【原材料】这个材料的采购单位没有换算'),
            (f'INDEX(单位类型码,MAX(1,{sp}))<>2', '注意：这个单位的类型不是供应商'),
            (f'AND(N({c("sqty")})=0,N({c("amt")})<>0)', '注意：只填了金额（只调整成本，不加库存）'),
            (f'N({c("sqty")})<0', '注意：数量是负数（退货）'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, CG_HIDDEN, {'date_u': DATE, 'ded_u': '0.0000', 'cv': '0.####', 'sk': '0'})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    dv(ws, '=L_单位', f'{C["sup"]}{R0}:{C["sup"]}{CG1}', warn=True)
    dv(ws, '=L_材料', f'{C["item"]}{R0}:{C["item"]}{CG1}', warn=True)


# ===================================================================== 原材料盘点
def build_pd(ws):
    C = PDc
    last = list_sheet(ws, PD_SPEC, C, PD_INPUT, PD_HIDDEN, PD1, f'{CO} · 原材料盘点（月底量料仓：一个材料一个月一行）',
                      '月底量一次料仓（水泥罐、粉煤灰罐、砂石料场、外加剂罐），每个材料一行：盘点日期（算那个月的月底）、实盘数量（库存单位）。报表按账面（月初＋采购－理论消耗）'
                      '－实盘＝损耗（盘亏，负数＝盘盈），按当月单价记「原材料盘亏」，再按实盘接着算。没盘的月份当作理论消耗就是实际用的。同一个材料一个月只认第一行。',
                      {'date': 15, 'item': 14, 'count': 13, 'note': 22, 'unit': 8, 'tip': 36}, 'C4', TAB_GREEN, note_h=58, hdr_h=44,
                      fmts={'date': DATE_CN, 'count': QTY})
    for r in range(R0, PD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = c('j')
        content = f'OR({tr(c("date"))}<>"",{tr(c("item"))}<>"",{tr(c("count"))}<>"")'
        du = c('date_u')
        md = mon(du)
        prev = (f'COUNTIF(${C["pk"]}${R0}:{C["pk"]}{r - 1},{j}*100+{md})' if r > R0 else '0')
        okc = f'AND({du}>=开账日,{md}<={N_MON},{mv(j)},ISNUMBER({c("count")}),N({c("count")})>=0,{prev}=0)'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'j': '=' + item_one(c('item')),
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'pk': f'=IF({c("ok")}=1,{j}*100+{c("mi")},0)',
            'unit': f'=IF(AND({content},{j}>0),IF(INDEX(材料单位,MAX(1,{j}))&""="","吨",INDEX(材料单位,MAX(1,{j}))&""),"")',
            'tip': codechain(datechk(c('date'), du, '没填盘点日期', '（开账以前的，不算：开账那天的库存填在【原材料】期初）') + [
                (f'{tr(c("item"))}=""', '材料没填'),
                (f'{j}=0', '材料不在【原材料】表'),
                (f'NOT({mv(j)})', '【原材料】表这个材料那一行有问题'),
                (f'NOT(ISNUMBER({c("count")}))', '实盘数量要填数字'),
                (f'N({c("count")})<0', '实盘数量不能是负数'),
                (f'{prev}>0', '这个材料这个月上面已经盘过了（只认第一行）'),
            ], empty_if=f'NOT({content})'),
        }
        put(ws, r, C, f, PD_HIDDEN, {'date_u': DATE})
    finish(ws, C, PD_HIDDEN, C['tip'], PD1, last)
    dv(ws, '=L_材料', f'{C["item"]}{R0}:{C["item"]}{PD1}', warn=True)


# ===================================================================== 车辆月报
def build_cy(ws):
    C = CYc
    fm = {'month': MONTH_CN, 'trips': INT, 'vol': VOLF, 'km': '#,##0.#', 'fuel': '#,##0.##'}
    last = list_sheet(ws, CY_SPEC, C, CY_INPUT + CY_CALC, CY_HIDDEN, CY1, f'{CO} · 车辆月报（一台车一个月一行：趟数、方量、里程、加油）',
                      '每台车（罐车、泵车）每个月一行：月份（那个月哪天都可以）、司机（淡绿＝【车辆】的默认司机，换人了直接改；两个司机开一台车就记两行）、趟数、运送方量、'
                      '里程、加油（升）。计件工资＝趟数或方量×司机的计件单价（【员工】），工资表自动带出来。车辆分析按这张表算每台车的单方成本、百公里油耗。',
                      {'month': 12, 'veh': 12, 'drv': 12, 'trips': 9, 'vol': 11, 'km': 10, 'fuel': 10, 'note': 16, 'piece': 12, 'tip': 36},
                      'C4', TAB_GREEN, note_h=58, hdr_h=58, fmts=fm)
    for r in range(R0, CY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        v, e = c('v'), c('e')
        content = f'OR({tr(c("month"))}<>"",{tr(c("veh"))}<>"",{tr(c("trips"))}<>"",{tr(c("vol"))}<>"")'
        calc_cell(ws, r, C['drv'], (f'=IF(AND({content},{v}>0),IF(N(INDEX(车辆司机序,MAX(1,{v})))>0,'
                                    f'INDEX(员工,N(INDEX(车辆司机序,MAX(1,{v}))))&"",""),"")'), GEN)
        md = f'IF(ISNUMBER({c("month")}),{mon(c("month"))},0)'
        prev = (f'COUNTIFS(${C["v"]}${R0}:{C["v"]}{r - 1},{v},${C["e"]}${R0}:{C["e"]}{r - 1},{e},${C["mi"]}${R0}:{C["mi"]}{r - 1},{md})'
                if r > R0 else '0')
        nums = numok(c('trips'), c('vol'), c('km'), c('fuel'))
        okc = (f'AND(ISNUMBER({c("month")}),{md}>=1,{md}<={N_MON},{vv(v)},OR({tr(c("drv"))}="",{ev(e)}),{nums},{prev}=0)')
        pm = f'N(INDEX(员工计件码,MAX(1,{e})))'
        rate = f'N(INDEX(员工计件单价,MAX(1,{e})))'
        f = {
            'v': f'=IF({tr(c("veh"))}="",0,IFERROR(MATCH({esc(skey(c("veh")))},车辆键,0),0))',
            'e': '=' + idx(c('drv'), '员工'),
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'vm': f'=IF({c("ok")}=1,{v}*100+{c("mi")},0)',
            'em': f'=IF(AND({c("ok")}=1,{e}>0),{e}*100+{c("mi")},0)',
            'piece': (f'=IF(AND({c("ok")}=1,{e}>0),ROUND(IF({pm}=1,N({c("trips")})*{rate},IF({pm}=2,N({c("vol")})*{rate},0)),2),"")'),
            'tip': codechain([
                (f'NOT(ISNUMBER({c("month")}))', '月份要填日期（那个月哪天都可以）'),
                (f'{md}<1', '（开账以前的月份，不算）'),
                (f'{md}>{N_MON}', MON_MSG),
                (f'{tr(c("veh"))}=""', '车号没填'),
                (f'{v}=0', '车号不在【车辆】表'),
                (f'NOT({vv(v)})', '【车辆】表这台车那一行有问题'),
                (f'AND({tr(c("drv"))}<>"",{e}=0)', '司机不在【员工】表'),
                (f'AND({tr(c("drv"))}<>"",NOT({ev(e)}))', '【员工】表这个人那一行有问题'),
                (f'NOT({nums})', '趟数、方量、里程、加油要填数字'),
                (f'{prev}>0', '这台车、这个司机、这个月上面已经有一行了（只认第一行）'),
                (f'{tr(c("drv"))}=""', '注意：没填司机（计件工资算不了）'),
                (f'AND({e}>0,{pm}=0)', '注意：这个司机在【员工】表不计件（计件工资 0）'),
            ], empty_if=f'NOT({content})'),
        }
        put(ws, r, C, f, CY_HIDDEN, {'piece': MONEY})
    finish(ws, C, CY_HIDDEN, C['tip'], CY1, last)
    dv(ws, '=L_车号', f'{C["veh"]}{R0}:{C["veh"]}{CY1}', warn=True)
    dv(ws, '=L_员工', f'{C["drv"]}{R0}:{C["drv"]}{CY1}', warn=True)
