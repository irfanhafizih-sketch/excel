"""Entry book, part 4 (第二版): 销项发票, 进项发票 — the 电子税务局 export (全量发票查询, 发票基础信息 or 发票明细) pasted as it is from A4.
Each row finds the header of its batch (the last header row above it), reads its fields there, matches the buyer (销项) / seller (进项)
name to a 往来单位 (手选 → 开票名称 → 名称 → 开票名称关键词 → 名称 contained), and counts the invoice once (the same 号码＋货物＋金额＋税额
pasted again does not count; a 明细 line whose invoice was also pasted as 基础信息 does not count; void invoices do not count).
Every row's formulas are the same (only this row, the rows above, ranges from the top down to this row), so a blank row copied down adds rows."""
from ebase118 import *


def build_fp(ws, kind):
    xx = kind == '销项'
    C = FPc
    sh = XF if xx else JF
    r1 = PHYS[sh]
    cap = XF1 if xx else JF1
    other = 'buy' if xx else 'sell'
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，整张复制（带表头），贴到 A 列第一个空行，'
             '下一次接着往下贴（同一张票重复贴只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算基础信息；作废的票不算，红字发票照算）。'
             f'右边自动认出开票日期、金额，按{"购方" if xx else "销方"}名称对到往来单位：先对【往来单位】的开票名称、名称，再看名称里有没有「开票名称关键词」'
             f'（{"保险公司各地分公司开的票，关键词填「中国人民财产保险」这种，就都算同一家" if xx else "配件商开票的全称不一样的，填关键词"}），'
             '对不上的在「对应单位」手选。报表本【发票跟踪】按单位比' + ('收款和开票（开账以来累计，跨年也接着算）。' if xx else '付款和收票。')
             + '空行用完了：复制一整行空行往下贴。',
         C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从 A4 开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(cc)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2
    for k, h in FP_SPEC:
        head(ws, 3, C[k], h, helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C['pick']: 16, C['party']: 16, C['date_u']: 16, C['amt']: 13, C['tax']: 11, C['total']: 13, C['use']: 6, C['tip']: 46})
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    for r in range(R0, r1 + 1):
        inp(ws, r, C['pick'])
        c = lambda k: f'{C[k]}{r}'
        hdr, hr, data = c('is_hdr'), c('hr'), c('data')
        f = {'flag': f'=IF(COUNTA({row(r)},{c("pick")})=0,0,1)',
             'is_hdr': (f'=IF({c("flag")}=0,0,IF(AND(COUNTIF({row(r)},"开票日期")>0,COUNTIF({row(r)},"金额")+COUNTIF({row(r)},"价税合计")>0),'
                        f'1,0))'),
             'hrow': f'=IF({hdr}=1,ROW(),"")',
             'hr': f'=MAX(${C["hrow"]}${R0}:{C["hrow"]}{r})'}
        for k in FP_FIELDS:
            m = '0'
            for nm_ in reversed(FP_NAMES[k]):
                m = f'IFERROR(MATCH("{nm_}",{row(r)},0),{m})'
            f['p_' + k] = f'=IF({hdr}=1,{m},"")'

        def pos(k):
            return f'IF({hr}=0,{FP_DEFAULT[k]},INDEX(${C["p_" + k]}$1:{C["p_" + k]}{r},{hr}))'

        def v(k):
            p = pos(k)
            return f'IF({p}=0,"",INDEX({row(r)},1,{p}))'
        no_t = f'TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&""))'
        ds = f'{dtext(v("date"))}'
        f.update({
            'no': f'=IF(OR({c("flag")}=0,{hdr}=1),"",IF({no_t}="","","#"&{no_t}))',
            'other': f'=IF(OR({c("flag")}=0,{hdr}=1),"",TRIM({v(other)}&""))',
            'status': f'=IF(OR({c("flag")}=0,{hdr}=1),"",TRIM({v("status")}&""))',
            'goods': f'=IF(OR({c("flag")}=0,{hdr}=1),"",TRIM({v("goods")}&""))',
            'fmt': f'=IF({c("flag")}=0,"",IF({pos("goods")}>0,"明细","基础"))',
            'data': (f'=IF(OR({c("flag")}=0,{hdr}=1),0,IF(AND({c("no")}<>"",OR({num(v("amt"))}<>0,{num(v("tax"))}<>0,'
                     f'{num(v("total"))}<>0)),1,0))'),
            'date_u': f'=IF({data}=0,"",{dval(v("date"), ds)})',
            'amt': f'=IF({data}=0,"",{num(v("amt"))})',
            'tax': f'=IF({data}=0,"",{num(v("tax"))})',
            'total': f'=IF({data}=0,"",IF({pos("total")}>0,{num(v("total"))},{num(v("amt"))}+{num(v("tax"))}))',
            'dkey': f'=IF({data}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT(N({c("amt")}),"0.00")&"|"&TEXT(N({c("tax")}),"0.00"))',
        })
        pk = tr(c('pick'))
        oth = c('other')
        kw_hit = f'IFERROR(LOOKUP(2,1/(ISNUMBER(SEARCH(单位关键词,{oth}))*(LEN(单位关键词)>=2)),ROW(单位关键词)-{R0 - 1}),0)'
        nm_hit = f'IFERROR(LOOKUP(2,1/(ISNUMBER(SEARCH(单位,{oth}))*(LEN(单位)>=2)),ROW(单位)-{R0 - 1}),0)'
        f['party_i'] = (f'=IF({data}=0,0,IF({pk}<>"",IFERROR(MATCH({esc(pk)},单位,0),-1),IF({oth}="",0,'
                        f'IFERROR(MATCH({esc(oth)},单位开票名,0),IFERROR(MATCH({esc(oth)},单位,0),'
                        f'IF({kw_hit}>0,{kw_hit},{nm_hit}))))))')
        pi = c('party_i')
        f['party'] = f'=IF({pi}>0,INDEX(单位,{pi})&"","")'
        dup = f'COUNTIF(${C["dkey"]}$3:{C["dkey"]}{r - 1},{esc(c("dkey"))})>0'
        basic = (f'IF({c("fmt")}="明细",COUNTIFS(${C["no"]}${R0}:${C["no"]}${cap},{esc(c("no"))},${C["fmt"]}${R0}:${C["fmt"]}${cap},"基础",'
                 f'${C["data"]}${R0}:${C["data"]}${cap},1)>0,FALSE)')
        void = f'ISNUMBER(FIND("作废",{c("status")}))'
        du = c('date_u')
        f['use'] = (f'=IF({data}=0,0,IF(NOT(ISNUMBER({du})),0,IF({du}<开账日,0,IF({mon(du)}>{N_MON},0,IF({void},0,IF({dup},0,'
                    f'IF({basic},0,IF({pv(pi)},1,0))))))))')
        f['mi'] = f'=IF({c("use")}=1,{mon(du)},0)'
        want = ((f'INDEX(单位要开票,MAX(1,{pi}))=0', '注意：这家在【往来单位】设的是不要开票') if xx else
                (f'N(INDEX(单位类型码,MAX(1,{pi})))=3', '注意：对到的是保险公司（进项发票一般是配件商、外修厂开的）'))
        f['tip'] = codechain([
            (f'{hdr}=1', '（表头）'),
            (f'{data}=0', '（不是发票行：没有发票号码或金额，不计）'),
            (f'OR(NOT(ISNUMBER({du})),N({du})=0)', '开票日期认不出来（这行不算）'),
            (f'{du}<开账日', '（开账以前开的票，不算：开账那天的票差填在【往来单位】期初票差）'),
            (f'{mon(du)}>{N_MON}', MON_MSG),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'AND({pk}<>"",{pi}<0)', '手选的单位不在【往来单位】'),
            (f'{pi}=0', f'{"购方" if xx else "销方"}名称对不上往来单位：在「对应单位」手选，或者在【往来单位】填开票名称、关键词'),
            (f'NOT({pv(pi)})', '【往来单位】这个单位那一行有问题'),
            want,
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        text_keys = ('no', 'other', 'status', 'goods', 'fmt', 'dkey', 'hrow')
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, GEN if k in text_keys else INT)
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEY, 'amt': MONEY, 'tax': MONEY, 'use': INT}.get(k))
    tip_rules(ws, C['tip'], R0, r1)
    for k in FP_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, '=L_单位', f'{C["pick"]}{R0}:{C["pick"]}{r1}', warn=True)
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
