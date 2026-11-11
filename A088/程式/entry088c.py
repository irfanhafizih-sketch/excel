"""A088 entry book: 销项发票 (the 挂靠单位 invoice the owners: matched to the contract, the 管理费 and 税费 the 挂靠单位 may deduct are
worked out per invoice from the contract's and the 挂靠单位's rates) and 进项发票 (suppliers invoice a 挂靠单位 or us: matched to the
往来单位 and the site). Both take the 电子税务局 export pasted as it is (A4..AA): header recognition, column positions carried down,
"#"-prefixed numbers, duplicates / 作废 / both formats handled like A100."""
from openpyxl.utils import get_column_letter as CL
from ebase088 import *
from calc088 import esc, tr, idx, mkey, midx, pct, rate_of, num, datev, code_of

TEXT_KEYS = ('no', 'sell', 'buy', 'status', 'goods', 'rtxt', 'fmt', 'dkey')


def _paste_area(ws, C, kind, r1, note_text):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, note_text, C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(cc)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2


def _common(r, c, R0_, r1):
    """the header recognition and the pasted cells of row r: formulas of is_hdr, p_*, no, sell, buy, status, goods, rtxt, fmt, data,
    date_u, amt, tax, total, dkey, rate, use (C = the column map through c)"""
    row = f'$A{r}:${FP_LAST}{r}'
    f = {'is_hdr': f'=IF(AND(COUNTIF({row},"开票日期")>0,COUNTIF({row},"金额")+COUNTIF({row},"价税合计")>0),1,0)'}
    for k in FP_POS:
        m = '0'
        for nm_ in reversed(FP_NAMES[k]):
            m = f'IFERROR(MATCH("{nm_}",{row},0),{m})'
        prev = str(FP_DEFAULT[k]) if r == R0_ else c('p_' + k, r - 1)
        f['p_' + k] = f'=IF({c("is_hdr")}=1,{m},{prev})'
    v = lambda k: f'IF({c("p_" + k)}=0,"",INDEX({row},1,{c("p_" + k)}))'
    no_t = f'TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&""))'
    f.update({
        'no': f'=IF({c("is_hdr")}=1,"",IF({no_t}="","","#"&{no_t}))',
        'sell': f'=IF({c("is_hdr")}=1,"",TRIM({v("sell")}&""))',
        'buy': f'=IF({c("is_hdr")}=1,"",TRIM({v("buy")}&""))',
        'status': f'=IF({c("is_hdr")}=1,"",TRIM({v("status")}&""))',
        'goods': f'=IF({c("is_hdr")}=1,"",TRIM({v("goods")}&""))',
        'rtxt': f'=IF({c("is_hdr")}=1,"",TRIM({v("rate")}&""))',
        'fmt': f'=IF({c("p_goods")}>0,"明细","基础")',
        'data': (f'=IF({c("is_hdr")}=1,0,IF(AND({c("no")}<>"",OR({num(v("amt"))}<>0,{num(v("tax"))}<>0,{num(v("total"))}<>0)),1,0))'),
        'date_u': f'=IF({c("data")}=0,"",{datev(v("date"))})',
        'amt': f'=IF({c("data")}=0,"",{num(v("amt"))})',
        'tax': f'=IF({c("data")}=0,"",{num(v("tax"))})',
        'total': f'=IF({c("data")}=0,"",IF({c("p_total")}>0,{num(v("total"))},{num(v("amt"))}+{num(v("tax"))}))',
        'dkey': (f'=IF({c("data")}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT(N({c("amt")}),"0.00")&"|"&TEXT(N({c("tax")}),"0.00"))'),
    })
    rt = c('rtxt')
    f['rate'] = (f'=IF({c("data")}=0,"",IF(ISNUMBER({rate_of(rt)}),{rate_of(rt)},IF(N({c("amt")})=0,"",ROUND(N({c("tax")})/N({c("amt")}),3))))')
    return f


def _use(c, C_, r, r1):
    dup = f'COUNTIF(${C_["dkey"]}$3:{C_["dkey"]}{r - 1},{esc(c("dkey", r))})>0'
    basic = (f'AND({c("fmt", r)}="明细",COUNTIFS(${C_["no"]}${R0}:${C_["no"]}${r1},{esc(c("no", r))},${C_["fmt"]}${R0}:${C_["fmt"]}${r1},"基础",'
             f'${C_["data"]}${R0}:${C_["data"]}${r1},1)>0)')
    void = f'ISNUMBER(FIND("作废",{c("status", r)}))'
    use = (f'=IF({c("data", r)}=0,0,IF(NOT(ISNUMBER({c("date_u", r)})),0,IF({c("date_u", r)}<开账日,0,IF({void},0,IF({dup},0,'
           f'IF({basic},0,1))))))')
    first = (f'=IF({c("use", r)}=0,0,IF(COUNTIFS(${C_["no"]}$3:{C_["no"]}{r - 1},{esc(c("no", r))},${C_["use"]}$3:{C_["use"]}{r - 1},1)=0,1,0))')
    return use, first, dup, basic, void


def _head_chain(c, r, dup, basic, void, kind_word):
    return [
        (f'NOT(ISNUMBER({c("date_u", r)}))', '开票日期认不出来（这行不算）'),
        (f'{c("date_u", r)}<开账日', '（开账以前开的票，不算）'),
        (void, '（作废的票，不算）'),
        (dup, '（重复贴的，不算）'),
        (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
    ]


def _match(name_cell, list_name, inv_name):
    """position of an invoice party name in a list: 开票名称, then 简称, then the longest 简称 the full name contains (LOOKUP takes
    the last such row; names shorter than 2 characters are skipped)"""
    contain = f'IFERROR(LOOKUP(2,1/(ISNUMBER(SEARCH({list_name},{name_cell}))*(LEN({list_name})>=2)),ROW({list_name})-{R0 - 1}),0)'
    return f'IF({name_cell}="",0,IFERROR(MATCH({esc(name_cell)},{inv_name},0),IFERROR(MATCH({esc(name_cell)},{list_name},0),{contain})))'


# ===================================================================== 销项发票
def build_xx(ws):
    C_ = XXc
    r1 = XX1
    _paste_area(ws, C_, '销项', r1, '挂靠单位开给业主的发票（我们挂靠的公司开的）：电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「开具发票」导出（要用挂靠单位的'
                '账号导出，或者请挂靠单位导出给你），打开导出的表整张复制（带表头），贴到这张表 A4，下一次接着往下贴（重复贴的同一张票只算一次；「发票基础信息」'
                '「发票明细」两种都可以，同一张票两种都贴了只算基础信息）。右边自动按销方名称对挂靠单位、购方名称对业主，这家挂靠单位和这个业主只有一份合同就自动'
                '对上合同，有好几份的在「对应合同」手选。每张票按合同和挂靠单位的费率算应扣的管理费、税费。作废的票不算，红字发票（负数）照算。'
                '拿不到导出的表，也可以照导出的格式手填（第一行写表头：数电发票号码、销方名称、购买方名称、开票日期、金额、税额、价税合计）。')
    labels = {}
    for k, h in XX_SPEC:
        head(ws, 3, C_[k], labels.get(k, h), helper=k in XX_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C_['pick']: 14, C_['ht']: 13, C_['host']: 13, C_['owner']: 13, C_['date_u']: 16, C_['amt']: 13, C_['tax']: 12,
                C_['total']: 14, C_['rate']: 7, C_['fee']: 13, C_['use']: 6, C_['tip']: 64})
    for r in range(R0, r1 + 1):
        inp(ws, r, C_['pick'], None, '@')
    for r in range(R0, r1 + 1):
        cc = lambda k, rr=r: f'{C_[k]}{rr}'
        f = _common(r, cc, R0, r1)
        use, first, dup, basic, void = _use(cc, C_, r, r1)
        f['use'] = use
        f['first'] = first
        pk = tr(cc('pick'))
        hi, oi, ci, ch = cc('h_i'), cc('o_i'), cc('c_i'), cc('ch')
        f['h_i'] = f'=IF({cc("data")}=0,0,{_match(cc("sell"), "挂靠单位", "挂靠开票名")})'
        f['o_i'] = f'=IF({cc("data")}=0,0,{_match(cc("buy"), "往来单位", "往来单位开票名")})'
        oh = f'{oi}*100+{hi}'
        auto_c = f'IF(AND({hi}>0,{oi}>0),IF(COUNTIF(合同业主挂靠键,{oh})=1,MATCH({oh},合同业主挂靠键,0),0),0)'
        f['c_i'] = f'=IF({cc("data")}=0,0,IF({pk}<>"",{midx(cc("pick"), "合同键")},{auto_c}))'
        f['s_i'] = f'=IF({ci}>0,INDEX(合同工地序,{ci}),0)'
        f['ch'] = f'=IF({ci}>0,INDEX(合同挂靠序,{ci}),0)'
        f['ht'] = f'=IF({ci}>0,INDEX(合同简称,{ci})&"","")'
        f['host'] = f'=IF({ch}>0,INDEX(挂靠单位,{ch})&"",IF({hi}>0,INDEX(挂靠单位,{hi})&"",""))'
        f['owner'] = f'=IF({oi}>0,INDEX(往来单位,{oi})&"","")'
        live = f'AND({cc("use")}=1,{ci}>0,{ch}>0)'
        hx = lambda nm_: f'INDEX({nm_},MAX(1,{ch}))'
        f['base'] = f'=IF({live},IF({hx("挂靠基数码")}=2,N({cc("amt")}),N({cc("total")})),0)'
        cvat = f'INDEX(合同税率,MAX(1,{ci}))'
        f['vat'] = (f'=IF({live},ROUND(CHOOSE({hx("挂靠扣法码")},N({cc("tax")}),N({cc("total")})/(1+{cvat})*{cvat},0),2),0)')
        f['fj'] = f'=ROUND({cc("vat")}*{hx("挂靠附加")},2)'
        for k, nm_ in (('yh', '挂靠印花'), ('qs', '挂靠所得税'), ('yj', '挂靠预缴'), ('sl', '挂靠水利'), ('qt', '挂靠其他费率')):
            f[k] = f'=ROUND({cc("base")}*{hx(nm_)},2)'
        f['gl'] = f'=ROUND({cc("base")}*INDEX(合同管理费率,MAX(1,{ci})),2)'
        f['fee'] = f'=IF({live},{"+".join(cc(k) for k in FX_KEYS)},"")'
        f['xkey'] = f'=IF({live},{cc("date_u")}*{SKM}+{OFF_XX}+{r - R0 + 1},0)'
        chain = codechain(_head_chain(cc, r, dup, basic, void, '销项') + [
            (f'AND({pk}<>"",{ci}=0)', '手选的合同不在【合同台账】'),
            (f'AND({pk}="",{hi}=0)', '销方名称对不上挂靠单位：在【挂靠单位】填开票名称，或者在「对应合同」手选'),
            (f'AND({pk}="",{oi}=0)', '购方名称对不上业主：在【往来单位】填开票名称，或者在「对应合同」手选'),
            (f'{ci}=0', '这家挂靠单位和这个业主有好几份合同（或者没有）：在「对应合同」手选'),
            (f'AND({pk}<>"",{hi}>0,{hi}<>{ch})', '注意：销方不是这份合同的挂靠单位'),
            (f'AND({pk}<>"",{oi}>0,{oi}<>INDEX(合同业主序,MAX(1,{ci})))', '注意：购方不是这份合同的业主'),
            (f'ABS(N({cc("amt")})+N({cc("tax")})-N({cc("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ])[1:]
        f['tip'] = f'=IF({cc("is_hdr")}=1,"（表头）",IF({cc("data")}=0,"",{chain}))'
        f['err'] = err_flag(cc('tip'))
        for k, val in f.items():
            if k in XX_HIDDEN:
                helper(ws, r, C_[k], val, None if k in TEXT_KEYS else (GEN if k == 'xkey' else (MONEY if k in FX_KEYS or k == 'base' else INT)))
            else:
                auto(ws, r, C_[k], val, {'date_u': DATE_CN, 'total': MONEY, 'amt': MONEY, 'tax': MONEY, 'use': USE_FMT, 'rate': RATE,
                                         'fee': MONEY}.get(k))
    tip_rules(ws, C_['tip'], R0, r1)
    for k in XX_HIDDEN:
        ws.column_dimensions[C_[k]].hidden = True
    dv(ws, '=L_合同', f'{C_["pick"]}{R0}:{C_["pick"]}{r1}', warn=True)
    ws.auto_filter.ref = f'A3:{C_["tip"]}{r1}'


# ===================================================================== 进项发票
def build_jx(ws):
    C_ = JXc
    r1 = JX1
    _paste_area(ws, C_, '进项', r1, '供应商、班组开给挂靠单位或者我们公司的发票：电子税务局 → 全量发票查询，选「取得发票」导出（开给挂靠单位的，用挂靠单位的账号导出或者请它导出），'
                '整张复制（带表头）贴到 A4，下一次接着往下贴（重复贴的只算一次；基础信息、明细两种都可以）。右边按销方名称对到【往来单位】（先对开票名称、再对简称、'
                '再看全称里有没有简称），对不上的在「对应单位」手选；工地＝这家的默认工地，不一样的在「对应工地」手选。作废的票不算，红字发票（负数）照算。'
                '报表本【发票跟踪】按这里算每家已收票、已付未收票。')
    for k, h in JX_SPEC:
        head(ws, 3, C_[k], h, helper=k in JX_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C_['pick']: 14, C_['spick']: 13, C_['unit']: 14, C_['site']: 12, C_['buyer']: 20, C_['date_u']: 16, C_['amt']: 13,
                C_['tax']: 12, C_['total']: 14, C_['rate']: 7, C_['use']: 6, C_['tip']: 64})
    for r in range(R0, r1 + 1):
        inp(ws, r, C_['pick'])
        inp(ws, r, C_['spick'])
    for r in range(R0, r1 + 1):
        cc = lambda k, rr=r: f'{C_[k]}{rr}'
        f = _common(r, cc, R0, r1)
        use, first, dup, basic, void = _use(cc, C_, r, r1)
        f['use'] = use
        f['first'] = first
        pk, sp = tr(cc('pick')), tr(cc('spick'))
        ui, si = cc('u_i'), cc('s_i')
        f['u_i'] = f'=IF({cc("data")}=0,0,IF({pk}<>"",{idx(cc("pick"), "往来单位")},{_match(cc("sell"), "往来单位", "往来单位开票名")}))'
        f['s_i'] = f'=IF({cc("data")}=0,0,IF({sp}<>"",{idx(cc("spick"), "工地")},IF({ui}>0,INDEX(往来单位默认工地序,{ui}),0)))'
        f['unit'] = f'=IF({ui}>0,INDEX(往来单位,{ui})&"","")'
        f['site'] = f'=IF({si}>0,INDEX(工地,{si})&"","")'
        f['buyer'] = f'=IF({cc("data")}=0,"",{cc("buy")})'
        chain = codechain(_head_chain(cc, r, dup, basic, void, '进项') + [
            (f'AND({pk}<>"",{ui}=0)', '手选的单位不在【往来单位】表'),
            (f'AND({sp}<>"",{si}=0)', '手选的工地不在【工地】表'),
            (f'{ui}=0', '销方名称对不上往来单位：在「对应单位」手选，或者在【往来单位】填开票名称'),
            (f'{si}=0', '注意：没有工地（这家没设默认工地，可以在「对应工地」手选）'),
            (f'INDEX(往来单位要票,MAX(1,{ui}))=0', '注意：这家在【往来单位】设的是不要发票'),
            (f'ABS(N({cc("amt")})+N({cc("tax")})-N({cc("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ])[1:]
        f['tip'] = f'=IF({cc("is_hdr")}=1,"（表头）",IF({cc("data")}=0,"",{chain}))'
        f['err'] = err_flag(cc('tip'))
        for k, val in f.items():
            if k in JX_HIDDEN:
                helper(ws, r, C_[k], val, None if k in TEXT_KEYS else INT)
            else:
                auto(ws, r, C_[k], val, {'date_u': DATE_CN, 'total': MONEY, 'amt': MONEY, 'tax': MONEY, 'use': USE_FMT, 'rate': RATE}.get(k))
    tip_rules(ws, C_['tip'], R0, r1)
    for k in JX_HIDDEN:
        ws.column_dimensions[C_[k]].hidden = True
    dv(ws, '=L_往来单位', f'{C_["pick"]}{R0}:{C_["pick"]}{r1}', warn=True)
    dv(ws, '=L_工地', f'{C_["spick"]}{R0}:{C_["spick"]}{r1}', warn=True)
    ws.auto_filter.ref = f'A3:{C_["tip"]}{r1}'
