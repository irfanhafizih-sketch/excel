"""A013 门窗业 entry book: 投资登记 (出资人 + 前期投资), 销售登记 / 进货登记 (赊的, 先欠先还), 固定资产 (折旧、处置、设备款),
月末库存 (盘点了才填) and 期初余额 (往来单位、账户、固定资产以外的)."""
from ebasemc import *
from calcmc import esc, tr, idx, code_of, pct, mi, dep_t, cum_after, month_in


def proj_idx(x):
    """项目 of a free text (麒龙13-15-2): the project whose name is the text, else the last project whose name the text contains"""
    t = tr(x)
    return (f'IF({t}="",0,IFERROR(MATCH({esc(t)},项目,0),IFERROR(LOOKUP(2,1/((项目<>"")*ISNUMBER(SEARCH(项目,{t}))),项目序),0)))')


# ===================================================================== 投资登记
def build_tz(ws):
    C, V = TZc, INVc
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 投资登记（出资人和前期投资）', C['tip'])
    note(ws, '上面①是出资人（最多 10 个）：持股权重照原稿填（例如王 60、韦 25，徐退出了填 0），持股比例＝权重÷权重合计，只是显示，不会回头改历史出资金额。'
             '下面②一笔投资一行（接手以前的最初投入、中途追加、增资都算「前期投资」）：资料金额＝原稿写的，实缴金额＝算进实收资本的（没核实到账的先空着或填 0，'
             '只记资料金额）。方式：现金（记入填钱进了哪个账户）、实物（记入填【固定资产】的编号，例如车辆）、无（例如退出的）。日期空着＝开账以前。'
             '开账以后再投进来的钱不要登在这里，记在【资金台帐】类别选「股东投入」、往来单位填出资人。实收资本＝实缴＋开账以后的股东投入－股东取款。'
             '投资总额不等于开账那天的资金余额：开账那天的钱填在【基础资料】账户的期初余额。', C['tip'], height=78)
    ws.freeze_panes = f'B{INV_H + 1}'
    widths(ws, {'A': 12, 'B': 13, 'C': 15, 'D': 15, 'E': 15, 'F': 14, 'G': 16, 'H': 16, 'I': 16, 'J': 14, 'K': 32, 'L': 40})
    section(ws, INV_H - 1, '① 出资人（持股比例只是显示）', 'A')
    for k, h in INV_SPEC:
        head(ws, INV_H, V[k], h)
    ws.row_dimensions[INV_H].height = 44
    for k, col_ in INV_X.items():
        head(ws, INV_H, col_, k, helper=True)
    tz = lambda k: rng(TZ, C[k], TZ0, TZ1)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    for j in range(1, N_INV + 1):
        r = INV0 + j - 1
        c = lambda k: f'{V[k]}{r}'
        for k in ('name', 'w', 'state', 'note'):
            inp(ws, r, V[k], None, GEN if k == 'w' else None)
        n = tr(c('name'))
        first = f'{INV_X["first"]}{r}'
        helper(ws, r, INV_X['first'], f'=IF({n}="",0,IFERROR(IF(MATCH({esc(n)},出资人,0)={j},1,0),0))', INT)
        helper(ws, r, INV_X['len'], f'=LEN({n})', INT)
        helper(ws, r, INV_X['lk'], f'={"0" if j == 1 else INV_X["lk"] + str(r - 1)}+{first}', INT)
        g = lambda body: f'=IF({first}=0,"",{body})'
        wsum = f'SUMPRODUCT(({INV_X["first"]}${INV0}:{INV_X["first"]}${INV1}=1)*ISNUMBER(${V["w"]}${INV0}:${V["w"]}${INV1}),${V["w"]}${INV0}:${V["w"]}${INV1})'
        f = {
            'doc': g(f'ROUND(SUMIFS({tz("doc_u")},{tz("inv_i")},{j},{tz("ok")},1),2)'),
            'paid': g(f'ROUND(SUMIFS({tz("paid_u")},{tz("inv_i")},{j},{tz("ok")},1),2)'),
            'zin': g(f'ROUND(SUMIFS({zj("cap")},{zj("inv_i")},{j},{zj("cls")},{CT["股东投入"]},{zj("date_u")},"<="&截止),2)'),
            'zout': g(f'ROUND(-SUMIFS({zj("cap")},{zj("inv_i")},{j},{zj("cls")},{CT["股东取款"]},{zj("date_u")},"<="&截止),2)'),
            'cap': g(f'ROUND({c("paid")}+{c("zin")}-{c("zout")},2)'),
            'ratio': g(f'IF(AND(ISNUMBER({c("w")}),{wsum}>0),{c("w")}/{wsum},"")'),
            'tip': codechain([
                (wild(c('name')), WILD_MSG),
                (f'{first}=0', '出资人重复（只认第一个）'),
                (f'AND({tr(c("w"))}<>"",NOT(ISNUMBER({c("w")})))', '持股权重要填数字（例如 60）'),
                (f'AND(SUMPRODUCT((LEN(人员)>0)*1)>0,ISNA(MATCH({esc(n)},人员,0)))', '注意：【基础资料】的人员里没有这个名字'),
                (f'AND(ISNUMBER(SEARCH("退出",{c("state")}&"")),ABS(N({c("cap")}))>0.005)', '注意：已退出的出资人还有实收资本（退出的钱怎么处理要核对）'),
            ], empty_if=f'{n}=""'),
        }
        for k, v in f.items():
            auto(ws, r, V[k], v, {'ratio': PCT1, 'tip': None}.get(k, MONEY))
    tip_rules(ws, V['tip'], INV0, INV1)
    total(ws, INV1 + 1, 'A', '合计')
    for k in ('doc', 'paid', 'zin', 'zout', 'cap'):
        total(ws, INV1 + 1, V[k], f'=SUM({V[k]}{INV0}:{V[k]}{INV1})', MONEY)
    total(ws, INV1 + 1, V['w'], f'=SUM({V["w"]}{INV0}:{V["w"]}{INV1})', GEN)
    dv(ws, '=L_人员', f'{V["name"]}{INV0}:{V["name"]}{INV1}', warn=True)
    dv(ws, '在册,已退出', f'{V["state"]}{INV0}:{V["state"]}{INV1}', stop=False)
    # ② 投资登记
    section(ws, TZ_H - 1, '② 前期投资（一笔一行；开账以后的投入记在资金台帐）', 'A')
    for k, h in TZ_SPEC:
        head(ws, TZ_H, C[k], h, helper=k in TZ_HIDDEN)
    ws.row_dimensions[TZ_H].height = 44
    for r in range(TZ0, TZ1 + 1):
        for k in TZ_INPUT:
            inp(ws, r, C[k], None, {'doc': MONEY, 'paid': MONEY, 'date': DATE_CN}.get(k))
    for r in range(TZ0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        inv, way, to = tr(c('inv')), tr(c('way')), tr(c('to'))
        gk = f'IF({to}="",0,IFERROR(MATCH({esc(chr(34) + "#" + chr(34) + "&" + to)},资产键,0),0))'
        f = {
            'inv_i': '=' + idx(c('inv'), '出资人'),
            'way_i': '=' + code_of(c('way'), INV_WAYS),
            'date_u': date_u(c('date')),
            'ok': (f'=IF(AND({c("inv_i")}>0,OR({tr(c("paid"))}="",ISNUMBER({c("paid")})),OR({tr(c("doc"))}="",ISNUMBER({c("doc")})),'
                   f'OR(N({c("paid")})<>0,N({c("doc")})<>0),OR({tr(c("date"))}="",AND({c("date_u")}>0,{c("date_u")}<=开账日)),'
                   f'OR({way}="",{c("way_i")}>0),OR({c("way_i")}<>2,{c("gd_i")}>0)),1,0)'),
            'paid_u': f'=IF({c("ok")}=1,N({c("paid")}),0)',
            'doc_u': f'=IF({c("ok")}=1,N({c("doc")}),0)',
            'gd_i': f'=IF({c("way_i")}=2,{gk},0)',
        }
        f['tip'] = codechain([
            (f'{inv}=""', '没填出资人'),
            (f'{c("inv_i")}=0', '出资人不在上面①出资人表（先在①加上）'),
            (f'OR({notnum(c("doc"))},{notnum(c("paid"))})', '金额要填数字'),
            (f'AND(N({c("paid")})=0,N({c("doc")})=0)', '没填金额'),
            (f'AND({tr(c("date"))}<>"",{c("date_u")}=0)', '日期不对（要填真的日期，或者空着＝开账以前）'),
            (f'{c("date_u")}>开账日', '开账以后的投资不登在这里：记在【资金台帐】，类别选「股东投入」（这一行不算）'),
            (f'AND({way}<>"",{c("way_i")}=0)', '方式只选 现金、实物、无'),
            (f'AND({c("way_i")}=2,{c("gd_i")}=0)', '实物出资要在「记入」填【固定资产】的编号（先在固定资产登记这项资产）'),
            (f'AND({c("way_i")}=2,INDEX(资产来源码,MAX(1,{c("gd_i")}))<>3)', '注意：这项固定资产的来源不是「实物出资」'),
            (f'AND({c("way_i")}=1,{to}<>"",ISNA(MATCH({esc(to)},账户,0)))', '注意：「记入」不是【基础资料】的账户'),
            (f'AND({c("way_i")}=3,N({c("paid")})<>0)', '注意：方式是「无」却有实缴金额'),
            (f'AND(ISNUMBER({c("doc")}),N({c("paid")})>N({c("doc")})+0.005)', '注意：实缴比资料金额多'),
            (f'AND(N({c("paid")})=0,N({c("doc")})<>0)', '（没有实缴：只记资料金额，不算实收资本）'),
        ], empty_if='AND(' + ','.join(f'{tr(c(k))}=""' for k in TZ_INPUT) + ')')
        f['err'] = err_flag(c('tip'))
        for k, v in f.items():
            if k in TZ_HIDDEN:
                helper(ws, r, C[k], v, {'paid_u': MONEY, 'doc_u': MONEY, 'date_u': DATE}.get(k, INT))
            else:
                auto(ws, r, C[k], v)
    tip_rules(ws, C['tip'], TZ0, TZ1)
    total(ws, TZ1 + 1, 'A', '合计')
    for k in ('doc', 'paid'):
        total(ws, TZ1 + 1, C[k], f'=SUMIFS({C[k + "_u"]}{TZ0}:{C[k + "_u"]}{TZ1},{C["ok"]}{TZ0}:{C["ok"]}{TZ1},1)', MONEY)
    for k in TZ_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    for col_ in INV_X.values():
        ws.column_dimensions[col_].hidden = True
    ws.auto_filter.ref = f'A{TZ_H}:{C["tip"]}{TZ1}'
    dv(ws, '=L_出资人', f'{C["inv"]}{TZ0}:{C["inv"]}{TZ1}', warn=True)
    dv(ws, ','.join(INV_WAYS), f'{C["way"]}{TZ0}:{C["way"]}{TZ1}')
    dv(ws, '最初投入,中途追加,增资,其他', f'{C["stage"]}{TZ0}:{C["stage"]}{TZ1}', stop=False)
    ws.print_title_rows = f'{TZ_H}:{TZ_H}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    filled = '&'.join(f'${C[k]}${TZ0}:${C[k]}${TZ1}' for k in ('no', 'inv', 'doc', 'paid'))
    helper(ws, 2, INV_X['first'], f'=MAX({TZ_H},IFERROR(LOOKUP(2,1/(LEN({filled})>0),ROW(${C["no"]}${TZ0}:${C["no"]}${TZ1})),0))', INT)
    ENTRY_PRINT[TZ] = f"'{TZ}'!$A$1:INDEX('{TZ}'!${C['tip']}$1:${C['tip']}${TZ1},'{TZ}'!${INV_X['first']}$2)"


# ===================================================================== 销售登记 / 进货登记
def _trade(ws, sale):
    C = XSc if sale else JHc
    r1 = XS1 if sale else JH1
    spec = XS_SPEC if sale else JH_SPEC
    hidden = XS_HIDDEN if sale else JH_HIDDEN
    who, pk = ('cus', 'cus_i') if sale else ('sup', 'sup_i')
    if sale:
        txt = ('赊的销售（先交货后收钱、先收订金后交货、收了一部分还欠的）一笔一行：日期＝交货（算收入）那天，客户、项目／楼栋（淡绿＝客户的项目，可以改，'
               '写到小区名就能归到【基础资料】的项目）、内容、金额。当场收清的不用登这里：资金台帐记「现款销售」就行。收的钱（订金、货款、尾款）记在【资金台帐】'
               '「收客户款」，先欠先还：客户的钱先冲开账时欠的，再按日期冲最早的销售（订金在交货那天自动冲掉）。右边灰格到截止日期：已收、未收、状态。'
               '退货、折让填负数。不要在中间插行，在下面空行接着填。')
        wd = {'date': 16, 'cus': 14, 'proj': 18, 'item': 22, 'amt': 13, 'note': 22, 'pname': 11, 'paid': 13, 'left': 13, 'state': 10,
              'tip': 40}
    else:
        txt = ('赊的进货（先拿货后付钱的）一笔一行：日期＝到货那天，供应商、材料、金额。当场付钱的不用登这里：资金台帐记「现付进货」就行。付的钱记在【资金台帐】'
               '「付供应商款」，先欠先还：先冲开账时欠的，再按日期冲最早的进货（先付的钱＝预付，到货那天自动冲掉）。右边灰格到截止日期：已付、未付、状态。'
               '退货填负数。不要在中间插行，在下面空行接着填。')
        wd = {'date': 16, 'sup': 14, 'item': 24, 'amt': 13, 'note': 24, 'paid': 13, 'left': 13, 'state': 10, 'tip': 40}
    inputs = XS_INPUT if sale else JH_INPUT
    last = list_sheet(ws, spec, C, inputs, hidden, r1, f'{CO} · {"销售登记（赊销、订金交货）" if sale else "进货登记（赊购）"}', txt, wd,
                      'C4', TAB_BLUE, note_h=64, hdr_h=44, fmts={'date': DATE_CN, 'amt': MONEY})
    pos_all = f'${C["pos"]}${R0}:${C["pos"]}${r1}'
    pi_all = f'${C[pk]}${R0}:${C[pk]}${r1}'
    key_all = f'${C["key"]}${R0}:${C["key"]}${r1}'
    pool = '单位销售池' if sale else '单位进货池'
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        p = tr(c(who))
        if sale:
            calc_cell(ws, r, C['proj'], f'=IF({c("cus_i")}=0,"",INDEX(单位项目,{c("cus_i")})&"")', GEN)
        ok = c('ok')
        f = {
            'date_u': date_u(c('date')),
            pk: '=' + idx(c(who), '单位'),
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c(pk)}>0,ISNUMBER({c("amt")}),N({c("amt")})<>0),1,0)'),
            'amt_u': f'=IF({ok}=1,ROUND({c("amt")},2),0)',
            'pos': f'=MAX(0,{c("amt_u")})',
            'key': f'=IF({ok}=1,{c("date_u")}*10000+{i},0)',
            'ear': f'=IF({c("pos")}>0,SUMIFS({pos_all},{pi_all},{c(pk)},{key_all},"<"&{c("key")}),0)',
            'ym': f'=IF({ok}=1,YEAR({c("date_u")})*100+MONTH({c("date_u")}),0)',
            'skey': f'=IF({ok}=1,{c("date_u")}*{SKM}+{i},0)',
        }
        if sale:
            f['neg'] = f'=MAX(0,-{c("amt_u")})'
            f['proj_i'] = '=' + proj_idx(c('proj'))
            f['pname'] = f'=IF({c("proj_i")}=0,"",INDEX(项目,{c("proj_i")})&"")'
        f['paid'] = (f'=IF(OR({ok}=0,{c("pos")}=0,{c("date_u")}>截止),"",ROUND(MAX(0,MIN({c("pos")},INDEX({pool},{c(pk)})-{c("ear")})),2))')
        f['left'] = f'=IF({c("paid")}="","",ROUND({c("pos")}-{c("paid")},2))'
        done, none_, part = ('已收清', '未收', '部分已收') if sale else ('已付清', '未付', '部分已付')
        f['state'] = (f'=IF({ok}=0,"",IF({c("amt_u")}<0,"退货冲减",IF({c("date_u")}>截止,"截止日以后",IF({c("left")}<0.005,"{done}",'
                      f'IF({c("paid")}<0.005,"{none_}","{part}")))))')
        lab = '客户' if sale else '供应商'
        chain = datechk(c('date'), c('date_u'), '没填日期',
                        '（开账以前的，不算：开账时欠的钱填在【往来单位】的期初）') + [
            (f'{p}=""', f'没填{lab}'),
            (f'{c(pk)}=0', f'{lab}不在【往来单位】（先去加上）'),
            (notnum(c('amt')), '金额要填数字'),
            (f'N({c("amt")})=0', '没填金额'),
        ]
        ptype = f'INDEX(单位类型码,{c(pk)})'
        if sale:
            chain += [(f'{ptype}={PT["供应商"]}', '注意：这个往来单位是供应商'),
                      (f'AND(项目数>0,{tr(c("proj"))}<>"",{c("proj_i")}=0)', '注意：项目不在【基础资料】的项目表（销售汇总按项目统计不到）'),
                      (f'N({c("amt")})<0', '（退货、折让：冲减销售和应收）')]
        else:
            chain += [(f'AND({ptype}<>{PT["供应商"]})', '注意：这个往来单位不是供应商'),
                      (f'N({c("amt")})<0', '（退货：冲减进货和应付）')]
        keys = ['date', who, 'item', 'amt', 'note']
        f['tip'] = codechain(chain, empty_if='AND(' + ','.join(f'{tr(c(k))}=""' for k in keys) + ')')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, hidden, {'date_u': DATE, 'amt_u': MONEY, 'pos': MONEY, 'neg': MONEY, 'ear': MONEY, 'paid': MONEY,
                                  'left': MONEY, 'key': GEN, 'skey': GEN, 'pname': None, 'state': None})
    finish(ws, C, hidden, C['tip'], r1, last)
    print_to_last(ws, [C['date'], C[who], C['amt']], C['err'], last, r1)
    dv(ws, '=L_单位', f'{C[who]}{R0}:{C[who]}{r1}', warn=True)
    if sale:
        dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{r1}', stop=False)
        dv(ws, '铝合金门窗,断桥门窗,防盗门,木门,纱窗,玻璃,安装,维修,其他', f'{C["item"]}{R0}:{C["item"]}{r1}', stop=False)
    else:
        dv(ws, '铝材,玻璃,五金,胶条,隔热条,角码,纱网,木门,防盗门,辅料,其他', f'{C["item"]}{R0}:{C["item"]}{r1}', stop=False)
    st = C['state']
    cf_remind(ws, f'{st}{R0}:{st}{r1}', f'OR(${st}{R0}="未收",${st}{R0}="部分已收",${st}{R0}="未付",${st}{R0}="部分已付")')
    cf_good(ws, f'{st}{R0}:{st}{r1}', f'OR(${st}{R0}="已收清",${st}{R0}="已付清")')


def build_xs(ws):
    _trade(ws, True)


def build_jh(ws):
    _trade(ws, False)


# ===================================================================== 固定资产
def build_gz(ws):
    C = GDc
    last = list_sheet(ws, GD_SPEC, C, GD_INPUT, GD_HIDDEN, GZ1, f'{CO} · 固定资产（折旧、处置、设备款）',
                      '一项资产一行，编号要唯一（资金台帐「购置设备」按编号找）。来源（淡绿）：期初＝开账那天已经有的（原有厂房设备及库存 52.8 万按要求算这里）；'
                      '购置＝开账以后买的（购置日期那天记原值，原值－资金台帐付的钱＝还欠的设备款，多付＝预付）；实物出资＝出资人拿东西作价投进来的（【投资登记】'
                      '方式选实物、记入填这个编号）。残值率、折旧月数（淡绿）＝【基础资料】的默认，可以改。直线法：月折旧额＝原值×(1－残值率)÷折旧月数；开账那天'
                      '已经有的从开账那个月起提，开账以后买的从买的下一个月起提，提满为止（尾差放最后一个月），处置那个月照提。开账前已提（淡绿）＝按购置日期算的，'
                      '不对就直接改。卖掉、报废的填处置日期和处置价款（收的钱资金台帐记「购置设备」的收入栏、填编号），净值和价款的差记营业外收支。',
                      {'no': 9, 'name': 22, 'cat': 10, 'date': 16, 'cost': 13, 'rate': 9, 'months': 9, 'pre': 12, 'ddate': 16, 'dval': 12,
                       'src': 10, 'owe0': 12, 'note': 22, 'md': 11, 'acc': 13, 'nbv': 13, 'paid': 13, 'owe': 14, 'state': 12, 'tip': 40},
                      'C4', TAB_GRAY, note_h=92, hdr_h=58,
                      fmts={'date': DATE_CN, 'cost': MONEY, 'ddate': DATE_CN, 'dval': MONEY, 'owe0': MONEY, 'no': '@'})
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    tz = lambda k: rng(TZ, TZc[k], TZ0, TZ1)
    for r in range(R0, GZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        key, ok, src = c('key'), c('ok'), c('src_i')
        calc_cell(ws, r, C['rate'], f'=IF({key}="","",默认残值率)', PCT1)
        calc_cell(ws, r, C['months'], f'=IF({key}="","",默认折旧月数)', GEN)
        calc_cell(ws, r, C['src'], f'=IF({key}="","",IF(AND({c("date_u")}>0,{c("date_u")}>=开账日),"购置","期初"))', GEN)
        calc_cell(ws, r, C['pre'], (f'=IF(OR({key}="",{src}=2,{ok}=0),"",IF({c("date_u")}>0,MIN({c("base")},ROUND({c("D")}*MAX(0,开账月序-'
                                    f'({mi(c("date_u"))}+1)),2)),0))'), MONEY)
        rr = pct(c('rate'), '默认残值率')
        L_ = c('L')
        cum = lambda x: cum_after(x, c('D'), c('s0'), c('last'), c('dm'), c('R'), c('adj'))
        t = c('t')
        bought_later = f'AND({src}=2,{c("date_u")}>截止)'
        gone = f'AND({c("dd_u")}>0,{c("dd_u")}<=截止)'
        f = {
            'key': f'=IF({tr(c("no"))}="","","#"&{tr(c("no"))})',
            'first': f'=IF({key}="",0,IFERROR(IF(MATCH({esc(key)},资产键,0)={i},1,0),0))',
            'src_i': '=' + code_of(c('src'), GD_SRC),
            'date_u': date_u(c('date')),
            'dd_u': date_u(c('ddate')),
            'L': f'=IF(AND(ISNUMBER({c("months")}),N({c("months")})>=1),INT({c("months")}),默认折旧月数)',
            'ok': (f'=IF(AND({c("first")}=1,ISNUMBER({c("cost")}),N({c("cost")})>0,{src}>0,'
                   f'OR({tr(c("date"))}="",{c("date_u")}>0),OR({tr(c("ddate"))}="",{c("dd_u")}>0),'
                   f'IF({src}=2,{c("date_u")}>=开账日,OR({c("date_u")}=0,{c("date_u")}<=开账日)),'
                   f'OR({c("dd_u")}=0,{c("dd_u")}>=MAX(开账日,{c("date_u")})),{rr}>=0,{rr}<1,'
                   f'OR({tr(c("months"))}="",AND(ISNUMBER({c("months")}),N({c("months")})>=1))),1,0)'),
            'cost_u': f'=IF({ok}=1,ROUND({c("cost")},2),0)',
            'base': f'=IF({ok}=1,ROUND({c("cost_u")}*(1-{rr}),2),0)',
            'D': f'=IF({ok}=1,ROUND({c("base")}/{L_},2),0)',
            's0': f'=IF({ok}=0,0,IF({src}=2,{mi(c("date_u"))}+1,开账月序))',
            'pu': f'=IF(OR({ok}=0,{src}=2),0,MIN({c("base")},MAX(0,N({c("pre")}))))',
            'R': f'=IF(AND({ok}=1,{c("D")}>0),MAX(0,ROUNDUP(ROUND(({c("base")}-{c("pu")})/{c("D")},6),0)),0)',
            'last': f'={c("s0")}+{c("R")}-1',
            'adj': f'=ROUND({c("base")}-{c("pu")}-{c("D")}*{c("R")},2)',
            'dm': f'=IF({c("dd_u")}>0,{mi(c("dd_u"))},999999)',
            'rd': f'=IF({src}=2,{c("date_u")},0)',
            'accd': f'=IF(AND({ok}=1,{c("dd_u")}>0),ROUND({c("pu")}+{cum(c("dm"))},2),0)',
            'gain': f'=IF(AND({ok}=1,{c("dd_u")}>0),ROUND(N({c("dval")})-({c("cost_u")}-{c("accd")}),2),0)',
            'cnew': f'=IF(AND({ok}=1,{src}=2),{c("cost_u")},0)',
            'due0': f'=IF(AND({ok}=1,{src}<>2),N({c("owe0")}),0)',
            't': f'={dep_t("截止")}',
            'md': f'=IF({ok}=0,"",IF({c("R")}>0,{c("D")},0))',
            'acc': f'=IF({ok}=0,"",IF({bought_later},0,IF({gone},{c("accd")},ROUND({c("pu")}+{cum(t)},2))))',
            'nbv': f'=IF({ok}=0,"",IF(OR({bought_later},{gone}),0,ROUND({c("cost_u")}-{c("acc")},2)))',
            'paid': f'=IF({ok}=0,"",ROUND(SUMIFS({zj("af")},{zj("asset_i")},{i},{zj("date_u")},"<="&截止),2))',
            'owe': (f'=IF({ok}=0,"",ROUND({c("due0")}+IF(AND({src}=2,{c("date_u")}<=截止),{c("cost_u")},0)-IF({gone},N({c("dval")}),0)'
                    f'-{c("paid")},2))'),
            'state': (f'=IF({ok}=0,"",IF({bought_later},"截止日以后买的",IF({gone},"已处置",IF(OR({c("R")}=0,{t}>={c("last")}),"已提足",'
                      f'IF({t}<{c("s0")},"还没开始提","在用")))))'),
            'len': f'=LEN({tr(c("no"))})',
            'lk': f'={"0" if r == R0 else C["lk"] + str(r - 1)}+{c("first")}',
        }
        inv_link = f'SUMIFS({tz("paid_u")},{tz("gd_i")},{i},{tz("ok")},1)'
        f['tip'] = codechain([
            (f'{key}=""', '没填编号'),
            (f'{c("first")}=0', '编号重复（只认第一个）'),
            (f'OR(NOT(ISNUMBER({c("cost")})),N({c("cost")})<=0)', '原值要填正数'),
            (f'AND({tr(c("src"))}<>"",{src}=0)', '来源只选 期初、购置、实物出资'),
            (f'AND({tr(c("date"))}<>"",{c("date_u")}=0)', '购置日期不对（要填真的日期）'),
            (f'AND({src}=2,{c("date_u")}=0)', '购置的要填购置日期'),
            (f'AND({src}=2,{c("date_u")}<开账日)', '开账以前买的来源选「期初」'),
            (f'AND({src}<>2,{c("date_u")}>开账日)', '开账以后买的来源选「购置」（实物出资只算开账以前投进来的）'),
            (f'AND({tr(c("ddate"))}<>"",{c("dd_u")}=0)', '处置日期不对（要填真的日期）'),
            (f'AND({c("dd_u")}>0,{c("dd_u")}<MAX(开账日,{c("date_u")}))', '处置日期不能早于开账日、购置日期'),
            (f'AND({tr(c("months"))}<>"",OR(NOT(ISNUMBER({c("months")})),N({c("months")})<1))', '折旧月数填正整数（例如 60）'),
            (f'OR({rr}<0,{rr}>=1)', '残值率填 0～100% 之间（例如 5%）'),
            (f'OR({notnum(c("dval"))},{notnum(c("owe0"))})', '金额要填数字'),
            (f'AND(N({c("dval")})<>0,{c("dd_u")}=0)', '注意：填了处置价款没填处置日期（不算处置）'),
            (f'AND({src}=2,N({c("owe0")})<>0)', '注意：开账以后买的不用填开账时还欠的（按原值－付款算）'),
            (f'AND({src}=2,ISNUMBER({c("pre")}))', '注意：开账以后买的不用填开账前已提（不算）'),
            (f'N({c("pre")})>{c("base")}+0.005', '注意：开账前已提比可提总额多（按提满算）'),
            (f'AND({src}=3,{inv_link}=0)', '注意：实物出资在【投资登记】没有对应的一行（方式选实物，记入填这个编号）'),
            (f'AND({src}=3,{inv_link}<>0,ABS({inv_link}-{c("cost_u")})>0.005)', '注意：【投资登记】实物出资的实缴跟原值不一样'),
            (f'AND(ISNUMBER({c("owe")}),{c("owe")}<-0.005)', '注意：付的比还欠的多（算预付设备款，或者处置价款还没收）'),
        ], empty_if='AND(' + ','.join(f'{tr(c(k))}=""' for k in GD_INPUT) + ')')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GD_HIDDEN, {'md': MONEY, 'acc': MONEY, 'nbv': MONEY, 'paid': MONEY, 'owe': MONEY, 'state': None, 'key': None,
                                    'cost_u': MONEY, 'base': MONEY, 'D': MONEY, 'pu': MONEY, 'adj': MONEY, 'accd': MONEY, 'gain': MONEY,
                                    'cnew': MONEY, 'due0': MONEY, 'date_u': DATE, 'dd_u': DATE, 'rd': DATE})
    finish(ws, C, GD_HIDDEN, C['tip'], GZ1, last)
    print_to_last(ws, [C['no']], C['len'], last, GZ1)
    dv(ws, ','.join(GD_SRC), f'{C["src"]}{R0}:{C["src"]}{GZ1}')
    dv(ws, '厂房设备,机器设备,车辆,工具,办公设备,其他', f'{C["cat"]}{R0}:{C["cat"]}{GZ1}', stop=False)


# ===================================================================== 月末库存
def build_kc(ws):
    C = KCc
    last = list_sheet(ws, KC_SPEC, C, KC_INPUT, KC_HIDDEN, KC1, f'{CO} · 月末库存（盘点了才填）',
                      '月底盘点了材料、货（铝材、玻璃、五金、木门……）就填一行：月份、库存金额（按进价估）。填了的月份：材料成本＝上次的库存＋这个月进货－这个月月末'
                      '库存；没填的月份当进货都用掉了（库存跟上次一样，进货就是成本）。开账时的库存金额填在【基础资料】（原来的库存按要求算在 52.8 万的固定资产里，'
                      '开账库存是 0）。一个月填一行。',
                      {'month': 13, 'amt': 15, 'how': 24, 'note': 24, 'm_u': 11, 'buy': 14, 'cost': 18, 'tip': 40},
                      'B4', TAB_GRAY, note_h=52, hdr_h=58, fmts={'amt': MONEY, 'month': GEN})
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    jh = lambda k: rng(JH, JHc[k], R0, JH1)
    keys = f'${C["key"]}${R0}:${C["key"]}${KC1}'
    amts = f'${C["amt"]}${R0}:${C["amt"]}${KC1}'
    for r in range(R0, KC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ym_, ok = c('ym'), c('ok')
        open_ym = 'YEAR(开账日)*100+MONTH(开账日)'
        f = {
            'm_u': f'=IF(N({month_in(c("month"))})>0,{month_in(c("month"))},"")',
            'ym': f'=IF(N({c("m_u")})>0,YEAR({c("m_u")})*100+MONTH({c("m_u")}),0)',
            'ok': (f'=IF(AND({ym_}>0,{ym_}>={open_ym},ISNUMBER({c("amt")}),COUNTIF(${C["ym"]}${R0}:{C["ym"]}{r},{ym_})=1),1,0)'),
            'key': f'=IF({ok}=1,{ym_},0)',
            'eom': f'=IF(N({c("m_u")})>0,EOMONTH({c("m_u")},0),0)',
            'prev': (f'=IF({ok}=0,0,IF(_xlfn.MAXIFS({keys},{keys},"<"&{ym_})=0,期初库存,'
                     f'SUMIFS({amts},{keys},_xlfn.MAXIFS({keys},{keys},"<"&{ym_}))))'),
            'buy': f'=IF({ok}=0,"",ROUND(SUMIFS({zj("buy")},{zj("ym")},{ym_})+SUMIFS({jh("amt_u")},{jh("ym")},{ym_}),2))',
            'cost': f'=IF({ok}=0,"",ROUND({c("prev")}+{c("buy")}-{c("amt")},2))',
        }
        f['tip'] = codechain([
            (f'{tr(c("month"))}=""', '没填月份'),
            (f'N({c("m_u")})=0', '月份看不懂（填 2026-03 这样，或者那个月的任何一天）'),
            (f'{ym_}<{open_ym}', '（开账以前的，不算：开账时的库存填在【基础资料】）'),
            (notnum(c('amt')), '库存金额要填数字'),
            (f'{tr(c("amt"))}=""', '没填库存金额'),
            (f'COUNTIF(${C["ym"]}${R0}:{C["ym"]}{r},{ym_})>1', '这个月登过了（只算第一行）'),
            (f'AND(ISNUMBER({c("cost")}),{c("cost")}<-0.005)', '注意：材料成本是负数（库存比上次＋进货还多：进货漏记了？）'),
        ], empty_if='AND(' + ','.join(f'{tr(c(k))}=""' for k in KC_INPUT) + ')')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, KC_HIDDEN, {'m_u': MONTH_CN, 'buy': MONEY, 'cost': MONEY, 'eom': DATE, 'prev': MONEY, 'key': GEN})
    finish(ws, C, KC_HIDDEN, C['tip'], KC1, last)
    print_to_last(ws, [C['month'], C['amt']], C['err'], last, KC1)


# ===================================================================== 期初余额
def build_qc(ws):
    C = QCc
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（借款、其他应收应付）',
                      '开账那天的其他余额：其他应收款（押金、借给别人的钱、员工借支：对方欠我们）、其他应付款（欠的工资、暂收的钱：我们欠对方）、借款（借别人的钱）。'
                      '往来单位填了的，以后资金台帐记「押金」「借支」「借入款」「归还借款」就接着这个余额算；空着＝不分单位。资金、客户供应商的货款、固定资产的期初'
                      '不要填在这里（各自的表里有期初）。',
                      {'item': 16, 'party': 16, 'amt': 15, 'note': 34, 'tip': 40},
                      'B4', TAB_GRAY, note_h=52, hdr_h=44, fmts={'amt': MONEY})
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ok = c('ok')
        f = {
            'item_i': '=' + code_of(c('item'), QC_ITEMS),
            'party_i': '=' + idx(c('party'), '单位'),
            'ok': (f'=IF(AND({c("item_i")}>0,ISNUMBER({c("amt")}),N({c("amt")})<>0,OR({tr(c("party"))}="",{c("party_i")}>0)),1,0)'),
            'amt_u': f'=IF({ok}=1,ROUND({c("amt")},2),0)',
            'o': f'=IF({c("item_i")}=1,{c("amt_u")},IF({c("item_i")}=2,-{c("amt_u")},0))',
            'l': f'=IF({c("item_i")}=3,{c("amt_u")},0)',
        }
        f['tip'] = codechain([
            (f'{tr(c("item"))}=""', '没选项目'),
            (f'{c("item_i")}=0', '项目只选 其他应收款、其他应付款、借款'),
            (f'AND({tr(c("party"))}<>"",{c("party_i")}=0)', '往来单位不在【往来单位】（先去加上）'),
            (notnum(c('amt')), '金额要填数字'),
            (f'N({c("amt")})=0', '没填金额'),
            (f'N({c("amt")})<0', '注意：金额是负数（反方向：例如其他应收是负的＝我们欠对方）'),
        ], empty_if='AND(' + ','.join(f'{tr(c(k))}=""' for k in QC_INPUT) + ')')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, QC_HIDDEN, {'amt_u': MONEY, 'o': MONEY, 'l': MONEY})
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    print_to_last(ws, [C['item'], C['amt']], C['err'], last, QC1)
    dv(ws, ','.join(QC_ITEMS), f'{C["item"]}{R0}:{C["item"]}{QC1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{QC1}', warn=True)
