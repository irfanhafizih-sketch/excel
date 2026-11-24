"""Entry book, part 2: 收入登记, 销售出库, 采购入库, 库存盘点."""
from ebaseyz import *


def _content(*cells):
    return 'OR(' + ','.join(f'{tr(x)}<>""' for x in cells) + ')'


# ===================================================================== 收入登记
def build_sr(ws):
    C = SRc
    fm = {'date': DATE_CN, 'qty': QTY, 'price': MONEY, 'amt': MONEY, 'no': TEXT}
    last = list_sheet(ws, SR_SPEC, C, SR_INPUT + SR_CALC, SR_HIDDEN, SR1, f'{CO} · 收入登记（运输运费、装载机租金、场地租金…：一车一行、一天一行或一个月一行）',
                      '运输车队、装载机租赁、场地租赁的收入记这里（矿产品的货款记【销售出库】）：日期、项目（版块、客户、单位、单价淡绿＝项目的，不一样可以改）、'
                      '车辆设备（谁干的活，车辆设备分析用）、数量（吨、趟、台班、小时、月…）、单价，金额淡绿＝数量×单价（按合同总价、包月的直接填金额）。'
                      '记的是应收（客户欠我们），收钱在资金台帐记「收款」。没填项目的要填版块（算「版块未分项目」）。'
                      '内部服务：自己的车给自己的矿产品拉货、装载机给自己的场地装车…，「内部：服务给」填接受服务的项目（或版块），客户不填：不记应收，'
                      '这个版块记内部服务收入、那个项目记内部服务成本，公司的利润表两边抵掉。',
                      {'date': 15, 'no': 11, 'proj': 20, 'bk': 12, 'party': 18, 'veh': 11, 'memo': 22, 'qty': 10, 'unit': 7, 'price': 10,
                       'amt': 13, 'inner': 18, 'note': 14, 'tip': 40}, 'D4', TAB_GREEN, note_h=86, hdr_h=58, fmts=fm)
    for r in range(R0, SR1 + 1):
        c = lambda k: f'{C[k]}{r}'
        x, ix, isin = c('x'), c('ix'), c('isin')
        content = _content(c('date'), c('proj'), c('qty'), c('memo'), c('inner'))
        calc_cell(ws, r, C['bk'], f'=IF(NOT({content}),"",IF({x}>0,{bk_name(f"INDEX(项目版块码,{x})")},""))', GEN)
        calc_cell(ws, r, C['party'], (f'=IF(OR(NOT({content}),{tr(c("inner"))}<>""),"",IF({x}>0,IF(N(INDEX(项目客户序,{x}))>0,'
                                      f'INDEX(单位,N(INDEX(项目客户序,{x})))&"",""),""))'), GEN)
        calc_cell(ws, r, C['unit'], f'=IF(AND({content},{x}>0),INDEX(项目单位,{x})&"","")', GEN)
        calc_cell(ws, r, C['price'], f'=IF(AND({content},{x}>0),IF(ISNUMBER(INDEX(项目单价,{x})),INDEX(项目单价,{x}),""),"")', MONEY)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY)
        du = c('date_u')
        md = mon(du)
        bki = c('bk_i')
        pbk = f'INDEX(项目版块码,MAX(1,{x}))'
        typed = bk_code(c('bk'))
        ib = c('ib')
        okc = (f'AND({du}>=开账日,{md}<={N_MON},OR({tr(c("proj"))}="",{xv(x)}),{bki}>=1,{bki}<={N_BK},ISNUMBER({c("amt")}),N({c("amt")})<>0,'
               f'{numok(c("qty"), c("price"))},IF({isin}=1,AND({ib}>=1,OR({ix}=0,{xv(ix)}),OR({ix}=0,{ix}<>{x}),{tr(c("party"))}=""),'
               f'{pv(c("p_i"))}))')
        okr = f'{c("ok")}=1'
        f = {
            'date_u': '=' + dval(c('date')),
            'x': '=' + idx(c('proj'), '项目'),
            'bk_i': f'=IF({x}>0,{pbk},IF({typed}={PUB},-1,{typed}))',
            'p_i': '=' + idx(c('party'), '单位'),
            'v': '=' + veh_of(c('veh')),
            'isin': f'=IF({tr(c("inner"))}="",0,1)',
            'ix': f'=IF({isin}=0,0,{idx(c("inner"), "项目")})',
            'ib': f'=IF({isin}=0,0,IF({ix}>0,INDEX(项目版块码,{ix}),{bk_code(c("inner"))}))',
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'kr': f'=IF({okr},({bki}*100+IF({isin}=1,{LF["ri"]},{LF["rx"]}))*100+{c("mi")},0)',
            'kc': f'=IF(AND({okr},{isin}=1),({ib}*100+{LF["ci"]})*100+{c("mi")},0)',
            'xk': f'=IF(AND({okr},{x}>0),{x}*100+{c("mi")},0)',
            'ixk': f'=IF(AND({okr},{isin}=1,{ix}>0),{ix}*100+{c("mi")},0)',
            'vk': f'=IF(AND({okr},{c("v")}>0),{c("v")}*100+{c("mi")},0)',
            'sk': f'=IF(AND({okr},{isin}=0),{du}*100000+{SK_OFF["sr"] + r - R0 + 1},0)',
            'dk': f'=IF({okr},{du}*100000+{SK_OFF["sr"] + r - R0 + 1},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天客户欠的填在【往来单位】期初应收）') + [
            (f'AND({tr(c("proj"))}<>"",{x}=0)', '项目不在【项目】表'),
            (f'AND({tr(c("proj"))}<>"",NOT({xv(x)}))', '【项目】表这个项目那一行有问题'),
            (f'AND({x}=0,{tr(c("bk"))}="")', '没填项目的要填版块'),
            (f'AND({x}=0,{typed}={PUB})', f'收入要记到业务版块（不能是{PUB_NAME}）'),
            (f'AND({x}=0,{typed}<0)', '版块不在【基础资料】④'),
            (f'NOT({numok(c("qty"), c("price"))})', '数量、单价要填数字'),
            (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填数量和单价，或者直接填金额）'),
            (f'N({c("amt")})=0', '金额是 0'),
            (f'AND({isin}=1,{tr(c("party"))}<>"")', '内部服务不要填客户（不记应收）'),
            (f'AND({isin}=1,{ib}=0)', '「内部：服务给」不在【项目】表，也不是版块名称'),
            (f'AND({isin}=1,{ib}<0)', '「内部：服务给」不在【项目】表，也不是版块名称'),
            (f'AND({isin}=1,{ix}>0,NOT({xv(ix)}))', '【项目】表「内部：服务给」那个项目那一行有问题'),
            (f'AND({isin}=1,{ix}>0,{ix}={x})', '内部服务给的是同一个项目（不用记）'),
            (f'AND({isin}=0,{tr(c("party"))}="")', '没填客户（项目没设客户的要自己填）'),
            (f'AND({isin}=0,{c("p_i")}=0)', '客户不在【往来单位】表'),
            (f'AND({isin}=0,NOT({pv(c("p_i"))}))', '【往来单位】表这个客户那一行有问题'),
            (f'{c("v")}<0', '注意：车辆设备不在【车辆设备】表（车辆设备分析算不到它）'),
            (f'AND({x}>0,{typed}<>0,{typed}<>{pbk})', '注意：版块跟项目的不一样（按项目的版块算）'),
            (f'AND({isin}=1,{ix}=0,{ib}={bki})', '注意：内部服务给的是同一个版块（版块利润两边抵掉）'),
            (f'AND({isin}=0,{c("p_i")}>0,INDEX(单位类型码,MAX(1,{c("p_i")}))<>1,INDEX(单位类型码,MAX(1,{c("p_i")}))<>3)', '注意：这个单位的类型不是客户'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, SR_HIDDEN, {'date_u': DATE, 'sk': '0', 'dk': '0'})
    finish(ws, C, SR_HIDDEN, C['tip'], SR1, last)
    print_to_last(ws, [C['date'], C['proj'], C['amt']], C['err'], last, SR1)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{SR1}', warn=True)
    dv(ws, '=L_业务版块', f'{C["bk"]}{R0}:{C["bk"]}{SR1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{SR1}', warn=True)
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{SR1}', warn=True)
    dv(ws, '=L_项目', f'{C["inner"]}{R0}:{C["inner"]}{SR1}', warn=True)


# ===================================================================== 销售出库
def build_xs(ws):
    C = XSc
    fm = {'date': DATE_CN, 'qty': QTY, 'price': MONEY, 'amt': MONEY, 'fee': MONEY, 'no': TEXT}
    last = list_sheet(ws, XS_SPEC, C, XS_INPUT + XS_CALC, XS_HIDDEN, XS1, f'{CO} · 销售出库（矿产品卖出去：一车一行，或一天一个客户一个品种一行）',
                      '日期、客户、品种（编码或名称）、数量（吨；退货填负数）、单价，金额淡绿＝数量×单价（按结算单的直接填金额）：记客户的应收和收入，成本＝数量×这个品种'
                      '当月的加权平均单价（报表本算）。项目＝销售合同（可以不填；版块淡绿＝项目的，没项目＝【基础资料】① 矿产品的版块）。送货运费：外雇车拉的填运费和付给谁'
                      '（记欠他的运费、算这个项目的成本）；自己的车队拉的，在【收入登记】记一行内部服务给这个项目。',
                      {'date': 15, 'no': 12, 'party': 18, 'proj': 18, 'bk': 12, 'item': 12, 'qty': 11, 'price': 10, 'amt': 14, 'fee': 12,
                       'fpay': 16, 'memo': 16, 'note': 14, 'tip': 40}, 'D4', TAB_GREEN, note_h=72, hdr_h=72, fmts=fm)
    for r in range(R0, XS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        x, p, j, fp = c('x'), c('p_i'), c('j'), c('fp_i')
        content = _content(c('date'), c('party'), c('item'), c('qty'), c('amt'))
        calc_cell(ws, r, C['bk'], f'=IF(NOT({content}),"",IF({x}>0,{bk_name(f"INDEX(项目版块码,{x})")},{bk_name("矿产版块码")}))', GEN)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY)
        du = c('date_u')
        md = mon(du)
        typed = bk_code(c('bk'))
        bki = c('bk_i')
        pbk = f'INDEX(项目版块码,MAX(1,{x}))'
        okc = (f'AND({du}>=开账日,{md}<={N_MON},{pv(p)},OR({tr(c("proj"))}="",{xv(x)}),{mv(j)},ISNUMBER({c("qty")}),N({c("qty")})<>0,'
               f'ISNUMBER({c("amt")}),{numok(c("price"), c("fee"))},{bki}>=1,{bki}<={N_BK},OR(N({c("fee")})=0,{pv(fp)}))')
        okr = f'{c("ok")}=1'
        f = {
            'date_u': '=' + dval(c('date')),
            'p_i': '=' + idx(c('party'), '单位'),
            'x': '=' + idx(c('proj'), '项目'),
            'bk_i': f'=IF({x}>0,{pbk},IF({typed}=0,矿产版块码,IF({typed}={PUB},-1,{typed})))',
            'j': '=' + item_of(c('item')),
            'fp_i': '=' + idx(c('fpay'), '单位'),
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'pk': f'=IF({okr},{j}*100+{c("mi")},0)',
            'kr': f'=IF({okr},({bki}*100+{LF["rx"]})*100+{c("mi")},0)',
            'kf': f'=IF(AND({okr},N({c("fee")})<>0),({bki}*100+{nat_leaf(8)})*100+{c("mi")},0)',
            'xk': f'=IF(AND({okr},{x}>0),{x}*100+{c("mi")},0)',
            'sk': f'=IF({okr},{du}*100000+{SK_OFF["xs"] + r - R0 + 1},0)',
            'fsk': f'=IF(AND({okr},N({c("fee")})<>0),{du}*100000+{SK_OFF["xsf"] + r - R0 + 1},0)',
            'dk': f'=IF({okr},{du}*100000+{SK_OFF["xs"] + r - R0 + 1},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("party"))}=""', '没填客户'),
            (f'{p}=0', '客户不在【往来单位】表'),
            (f'NOT({pv(p)})', '【往来单位】表这个客户那一行有问题'),
            (f'AND({tr(c("proj"))}<>"",{x}=0)', '项目不在【项目】表'),
            (f'AND({tr(c("proj"))}<>"",NOT({xv(x)}))', '【项目】表这个项目那一行有问题'),
            (f'{tr(c("item"))}=""', '没填品种'),
            (f'{j}=0', '品种不在【矿产品】表'),
            (f'NOT({mv(j)})', '【矿产品】表这个品种那一行有问题'),
            (f'NOT({numok(c("qty"), c("price"), c("fee"))})', '数量、单价、运费要填数字'),
            (f'N({c("qty")})=0', '没填数量'),
            (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填单价，或者直接填金额）'),
            (f'AND({x}=0,{typed}={PUB})', f'收入要记到业务版块（不能是{PUB_NAME}）'),
            (f'AND({x}=0,{typed}<0)', '版块不在【基础资料】④'),
            (f'AND(N({c("fee")})<>0,{tr(c("fpay"))}="")', '填了运费要填付给谁'),
            (f'AND(N({c("fee")})<>0,{fp}=0)', '运费付给的单位不在【往来单位】表'),
            (f'AND(N({c("fee")})<>0,NOT({pv(fp)}))', '【往来单位】表运费付给的那个单位那一行有问题'),
            (f'AND({x}>0,{typed}<>0,{typed}<>{pbk})', '注意：版块跟项目的不一样（按项目的版块算）'),
            (f'AND({p}>0,INDEX(单位类型码,MAX(1,{p}))<>1,INDEX(单位类型码,MAX(1,{p}))<>3)', '注意：这个单位的类型不是客户'),
            (f'AND(N({c("fee")})=0,{tr(c("fpay"))}<>"")', '注意：填了运费付给谁，没填运费（不算）'),
            (f'AND(ISNUMBER({c("amt")}),ISNUMBER({c("qty")}),N({c("amt")})*N({c("qty")})<0)', '注意：金额和数量一正一负'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, XS_HIDDEN, {'date_u': DATE, 'sk': '0', 'fsk': '0', 'dk': '0'})
    finish(ws, C, XS_HIDDEN, C['tip'], XS1, last)
    print_to_last(ws, [C['date'], C['party'], C['qty']], C['err'], last, XS1)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{XS1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{XS1}', warn=True)
    dv(ws, '=L_业务版块', f'{C["bk"]}{R0}:{C["bk"]}{XS1}', warn=True)
    dv(ws, '=L_品种', f'{C["item"]}{R0}:{C["item"]}{XS1}', warn=True)
    dv(ws, '=L_单位', f'{C["fpay"]}{R0}:{C["fpay"]}{XS1}', warn=True)


# ===================================================================== 采购入库
def build_cg(ws):
    C = CGc
    fm = {'date': DATE_CN, 'qty': QTY, 'price': MONEY, 'amt': MONEY, 'fee': MONEY, 'no': TEXT}
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT + CG_CALC, CG_HIDDEN, CG1, f'{CO} · 采购入库（矿产品买进来：一车一行，或一天一个供应商一个品种一行）',
                      '日期、供应商、品种、数量（吨；退货填负数）、单价，金额淡绿＝数量×单价（按结算单的直接填金额）：记欠供应商的货款，进库存。运费：外雇车拉回来的填运费，'
                      '付给谁空着＝供应商包运（跟货款一起欠供应商），不是就填运费付给的单位；运费算进入库成本。自己的车队拉回来的，在【收入登记】记一行内部服务'
                      '（服务给矿产品的项目），不算进入库成本。付钱在资金台帐记「付款」。',
                      {'date': 15, 'no': 12, 'party': 18, 'item': 12, 'qty': 11, 'price': 10, 'amt': 14, 'fee': 12, 'fpay': 16, 'memo': 16,
                       'note': 14, 'tip': 40}, 'D4', TAB_GREEN, note_h=72, hdr_h=72, fmts=fm)
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        p, j, fp = c('p_i'), c('j'), c('fp_i')
        content = _content(c('date'), c('party'), c('item'), c('qty'), c('amt'))
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY)
        du = c('date_u')
        md = mon(du)
        okc = (f'AND({du}>=开账日,{md}<={N_MON},{pv(p)},{mv(j)},ISNUMBER({c("qty")}),N({c("qty")})<>0,ISNUMBER({c("amt")}),'
               f'{numok(c("price"), c("fee"))},OR({tr(c("fpay"))}="",{pv(fp)}))')
        okr = f'{c("ok")}=1'
        f = {
            'date_u': '=' + dval(c('date')),
            'p_i': '=' + idx(c('party'), '单位'),
            'j': '=' + item_of(c('item')),
            'fp_i': '=' + idx(c('fpay'), '单位'),
            'fp_u': f'=IF({tr(c("fpay"))}="",{p},{fp})',
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'pk': f'=IF({okr},{j}*100+{c("mi")},0)',
            'cost': f'=IF({okr},N({c("amt")})+N({c("fee")}),0)',
            'hd': f'=IF({okr},-(N({c("amt")})+IF({c("fp_u")}={p},N({c("fee")}),0)),0)',
            'sk': f'=IF({okr},{du}*100000+{SK_OFF["cg"] + r - R0 + 1},0)',
            'fsk': f'=IF(AND({okr},N({c("fee")})<>0,{c("fp_u")}<>{p}),{du}*100000+{SK_OFF["cgf"] + r - R0 + 1},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天的库存填在【矿产品】期初）') + [
            (f'{tr(c("party"))}=""', '没填供应商'),
            (f'{p}=0', '供应商不在【往来单位】表'),
            (f'NOT({pv(p)})', '【往来单位】表这个供应商那一行有问题'),
            (f'{tr(c("item"))}=""', '没填品种'),
            (f'{j}=0', '品种不在【矿产品】表'),
            (f'NOT({mv(j)})', '【矿产品】表这个品种那一行有问题'),
            (f'NOT({numok(c("qty"), c("price"), c("fee"))})', '数量、单价、运费要填数字'),
            (f'N({c("qty")})=0', '没填数量'),
            (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填单价，或者直接填金额）'),
            (f'AND({tr(c("fpay"))}<>"",{fp}=0)', '运费付给的单位不在【往来单位】表'),
            (f'AND({tr(c("fpay"))}<>"",NOT({pv(fp)}))', '【往来单位】表运费付给的那个单位那一行有问题'),
            (f'AND({p}>0,INDEX(单位类型码,MAX(1,{p}))<>2,INDEX(单位类型码,MAX(1,{p}))<>3)', '注意：这个单位的类型不是供应商'),
            (f'AND(N({c("fee")})=0,{tr(c("fpay"))}<>"")', '注意：填了运费付给谁，没填运费（不算）'),
            (f'AND(ISNUMBER({c("amt")}),ISNUMBER({c("qty")}),N({c("amt")})*N({c("qty")})<0)', '注意：金额和数量一正一负'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CG_HIDDEN, {'date_u': DATE, 'cost': MONEY, 'hd': MONEY, 'sk': '0', 'fsk': '0'})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['party'], C['qty']], C['err'], last, CG1)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{CG1}', warn=True)
    dv(ws, '=L_品种', f'{C["item"]}{R0}:{C["item"]}{CG1}', warn=True)
    dv(ws, '=L_单位', f'{C["fpay"]}{R0}:{C["fpay"]}{CG1}', warn=True)


# ===================================================================== 库存盘点
def build_pd(ws):
    C = PDc
    fm = {'date': DATE_CN, 'count': QTY}
    last = list_sheet(ws, PD_SPEC, C, PD_INPUT, PD_HIDDEN, PD1, f'{CO} · 库存盘点（月底量堆场：一个品种一个月一行）',
                      '月底量一次堆场：日期（算那个月的月底）、品种、实盘数量。账面（月初＋入库－出库）－实盘＝盘亏（按当月加权单价记「存货盘亏」，算矿产品的版块；实盘比账面多是负数）。'
                      '同一个品种一个月只认第一行。不盘也可以（账面就是库存）。',
                      {'date': 15, 'item': 14, 'count': 13, 'note': 24, 'unit': 7, 'tip': 40}, 'C4', TAB_GREEN, note_h=46, hdr_h=44, fmts=fm)
    for r in range(R0, PD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = c('j')
        content = _content(c('date'), c('item'), c('count'))
        du = c('date_u')
        md = mon(du)
        base = f'AND({du}>=开账日,{md}<={N_MON},{mv(j)},ISNUMBER({c("count")}))'
        f = {
            'date_u': '=' + dval(c('date')),
            'j': '=' + item_of(c('item')),
            'pk': f'=IF(AND({content},{base}),{j}*100+{md},0)',
            'first': f'=IF({c("pk")}=0,0,IF(MATCH({c("pk")},${C["pk"]}${R0}:${C["pk"]}${PD1},0)={r - R0 + 1},1,0))',
            'ok': f'=IF(AND({c("pk")}>0,{c("first")}=1),1,0)',
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'unit': f'=IF({mv(j)},IF(TRIM(INDEX(品种单位,{j})&"")="","吨",TRIM(INDEX(品种单位,{j})&"")),"")',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天的库存填在【矿产品】期初）') + [
            (f'{tr(c("item"))}=""', '没填品种'),
            (f'{j}=0', '品种不在【矿产品】表'),
            (f'NOT({mv(j)})', '【矿产品】表这个品种那一行有问题'),
            (f'NOT(ISNUMBER({c("count")}))', '实盘数量要填数字'),
            (f'{c("first")}=0', '这个品种这个月已经盘过了（只认上面那一行）'),
            (f'N({c("count")})<0', '注意：实盘数量是负数'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, PD_HIDDEN, {'date_u': DATE})
    finish(ws, C, PD_HIDDEN, C['tip'], PD1, last)
    dv(ws, '=L_品种', f'{C["item"]}{R0}:{C["item"]}{PD1}', warn=True)
