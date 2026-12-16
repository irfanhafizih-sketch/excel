"""Entry book, part 3: the three 汽修 imports (export pasted as is in A..Z; from A078), 汽修_补录调整, 维修单补充 (付款方、业务类型、外勤绩效)."""
from ebase118 import *


def _sheet_head(ws, title_text, what, auto_spec, cmap, hidden, headers, pos, pos0):
    ws.sheet_properties.tabColor = TAB_PURPLE
    vis = [k for k, _ in auto_spec if k not in hidden]
    last = cmap[vis[-1]]
    title(ws, title_text, 'Z')
    import_note(ws, what, last)
    paste_area(ws, headers, pos, pos0)
    for k, h in auto_spec:
        head(ws, 3, cmap[k], h, helper=k in hidden)
    ws.row_dimensions[3].height = 44
    return last


# ===================================================================== 汽修_销售导入
def build_xs(ws):
    C = XSc
    last = _sheet_head(ws, f'{CO} 汽修_销售导入（维修清单汇总表 → 维修收入、应收）', '维修清单汇总表', XS_AUTO, C, XS_HIDDEN,
                       XS_HEADERS, XS_POS, XS_POS0)
    widths(ws, {'AA': 9, C['doc']: 14, C['date']: 12, C['plate']: 11, C['owner']: 12, C['cat']: 11, C['payer']: 15, C['btype']: 17,
                C['amt']: 11, C['otot']: 11, C['ym']: 8, C['cnt']: 5, C['tip']: 40})
    stats(ws, C['tip'], C['doc'], C['cnt'], C['amt'], XS1)
    for r in range(R0, XS1 + 1):
        v = lambda k, opt=False: pv_(XS, k, r, opt)
        c = lambda k: f'{C[k]}{r}'
        up = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        doc = f'${C["doc"]}{r}'
        dt = c('date')
        g = f'IF({c("gzraw")}="",0,IFERROR(MATCH({esc(c("gzraw"))},单位,0),0))'
        car = f'IFERROR(INDEX(挂账车辆单位序,MATCH({c("pk")},挂账车辆键,0)),0)'
        o = f'IF({c("owner")}="",0,IFERROR(MATCH({esc(c("owner"))},单位,0),0))'
        # 付款方、业务类型只算自动的（【维修单补充】改的在报表本才换：这里要是去看维修单补充，录一行维修单补充这张表就整张重算）
        ins = f'AND({c("pa")}>0,N(INDEX(单位类型码,MAX(1,{c("pa")})))=3)'
        f = batch_f(r, C)
        f.update({
            'doc': f'IF(AND(ISNUMBER({v("date")}),{v("doc")}&""<>""),TRIM({v("doc")}&""),"")',
            # 首次行、修理类别、本批累计都只往上找（到这一行为止）：一贴在最下面，上面已经贴好的行不用重算（往下找的话每贴一次，
            # 已经贴好的几千行都要重算）；「接着的最后一行」只看下一行
            'first': f'IF({doc}="","",MATCH({esc(doc)},{up("doc")},0))',
            'cnt': f'IF({doc}="",0,IF({R0 - 1}+{c("first")}>={c("bs")},1,0))',
            'date': f'IF({doc}="","",INT({v("date")}))',
            'plate': f'IF({doc}="","",TRIM({v("plate")}&""))',
            'owner': f'IF({doc}="","",TRIM({v("owner")}&""))',
            'catraw': f'IF({doc}="","",TRIM({v("cat")}&""))',
            # 这张单第一行的修理类别（系统导出每一行都有修理类别）
            'cat': f'IF({doc}="","",INDEX({up("catraw")},{c("first")})&"")',
            'gzraw': f'IF({doc}="","",TRIM({v("gz", True)}&""))',
            'pk': f'IF({doc}="","",{skey(c("plate"))})',
            'dk': f'IF({doc}="","","#"&{doc})',
            'dpk': f'IF({doc}="","",{c("pk")}&"|"&{dt})',
            'oft': f'IF(AND({c("cnt")}=1,{c("first")}={r - R0 + 1}),1,0)',
            'amt': f'IF({doc}="",0,N({v("total")}))',
            # 本批累计：这张单在这一批、到这一行为止的产值（按「首次行」比：数字比单号文字快）；接着的最后一行：下一行换了单号或换批
            'brun': f'IF({doc}="",0,SUMIFS({up("amt")},{up("first")},{c("first")},{up("rn")},">="&{c("bs")}))',
            'lst': (f'IF({doc}="",0,1)' if r == XS1 else
                    f'IF({doc}="",0,IF(OR({C["dk"]}{r + 1}<>{c("dk")},{C["bnd"]}{r + 1}=1),1,0))'),
            # 本单合计：显示在这张单（计入的那一批）最后一行
            'otot': f'IF(AND({c("cnt")}=1,{c("lst")}=1),{c("brun")},"")',
            'pa': f'IF({doc}="",0,IF({pv(g)},{g},IF({car}>0,{car},IF({pv(o)},{o},散客序))))',
            'payer': f'IF({doc}="","",IF({c("pa")}>0,INDEX(单位,{c("pa")})&"",""))',
            'base': f'IF({c("cat")}="",0,IFERROR(INDEX(类别对照码,MATCH({esc(c("cat"))},修理类别,0)),0))',
            'tauto': f'IF({doc}="",0,IF({c("base")}=1,IF({ins},1,2),IF({c("base")}=0,4,{c("base")}-1)))',
            'btype': f'IF({doc}="","",{chooser(BTYPES, f"MAX(1,{c('tauto')})")})',
            'ok': f'IF({c("cnt")}<>1,0,IF(AND({c("pa")}>0,{dt}>=开账日,{mon(dt)}<={N_MON}),1,0))',
            'mi': f'IF({c("ok")}=1,{mon(dt)},0)',
            'ym': f'IF({doc}="","",YEAR({dt})*100+MONTH({dt}))',
        })
        # 重复贴的单：在这一批的最后一行，这一批的合计跟计入的那一批（都在上面）比
        counted_amt = f'SUMIFS({up("amt")},{up("first")},{c("first")},{up("cnt")},1)'
        hdr = f'{v("doc")}&""=INDEX($A$3:$Z$3,{posname(XS, "doc")})&""'
        f['tip'] = codechain([
            (f'AND({doc}="",OR(COUNTIF($A{r}:$Z{r},"合计*")>0,{v("doc")}&""="",{hdr}))', '（不是明细行，不计）'),
            (f'AND({doc}="",{v("date")}&""="")', '注意：没有完工日期（还没完工？）先不算，完工后再导入会自动算进去'),
            (f'{doc}=""', '日期不对（不是日期），这行没算进去'),
            # IF 不用 AND：AND 每一项都算，合计只在重复的单最后一行才算
            (f'IF(AND({c("cnt")}=0,{c("lst")}=1),ROUND({c("brun")}-{counted_amt},2)<>0,FALSE)',
             '重复（前面批次导入过，不计）；金额跟前面的不一样：单据改过的话把前面那批的这张单删掉'),
            (f'{c("cnt")}=0', '（重复：前面批次导入过，不计）'),
            (f'{dt}<开账日', '（开账以前的维修单，不算：开账那天还欠的填【往来单位】期初应收）'),
            (f'{mon(dt)}>{N_MON}', MON_MSG),
            (f'{c("pa")}=0', '付款方找不到（【基础资料】① 散客要在往来单位表）'),
            (f'AND({c("gzraw")}<>"",NOT({pv(g)}))', '注意：挂账单位不在【往来单位】（先加上；现在按车牌、车主找，找不到算散客）'),
            (f'AND({c("oft")}=1,{c("cat")}="")', '注意：没有修理类别（按维修算）'),
            (f'AND({c("oft")}=1,{c("base")}=0)', '注意：修理类别在【基础资料】③ 没有（按维修算）'),
            (f'AND({c("cnt")}=1,{c("lst")}=1,ROUND({c("brun")},2)=0)', '注意：这张单合计是 0')], empty_if=f'COUNTA($A{r}:$AA{r})=0')
        f['err'] = err_flag(c('tip'))
        fm = {'date': DATE, 'amt': MONEY, 'otot': MONEY, 'brun': MONEY, 'ym': INT, 'cnt': INT}
        for k, fx in f.items():
            fx = fx if fx.startswith('=') else '=' + fx
            if k in XS_HIDDEN:
                helper(ws, r, C[k], fx, fm.get(k, GEN))
            else:
                auto(ws, r, C[k], fx, fm.get(k))
    for k in XS_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{XS1}'
    tip_rules(ws, C['tip'], R0, XS1)


# ===================================================================== 汽修_采购导入
def build_cg(ws):
    C = CGc
    last = _sheet_head(ws, f'{CO} 汽修_采购导入（入库明细表 → 库存、应付）', '入库明细表', CG_AUTO, C, CG_HIDDEN, CG_HEADERS, CG_POS, CG_POS0)
    widths(ws, {'AA': 9, C['doc']: 14, C['date']: 12, C['sup']: 20, C['item']: 16, C['wh']: 12, C['qty']: 7, C['amt']: 11,
                C['otot']: 11, C['ym']: 8, C['cnt']: 5, C['mode']: 9, C['tip']: 36})
    stats(ws, C['tip'], C['doc'], C['cnt'], C['amt'], CG1)
    for r in range(R0, CG1 + 1):
        v = lambda k: pv_(CG, k, r)
        c = lambda k: f'{C[k]}{r}'
        up = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        doc = f'${C["doc"]}{r}'
        dt = c('date')
        f = batch_f(r, C)
        del f['br']
        f.update({
            'doc': f'IF(AND(ISNUMBER({v("date")}),{v("doc")}&""<>""),TRIM({v("doc")}&""),"")',
            'first': f'IF({doc}="","",MATCH({esc(doc)},{up("doc")},0))',        # 只往上找（同销售导入）
            'cnt': f'IF({doc}="",0,IF({R0 - 1}+{c("first")}>={c("bs")},1,0))',
            'date': f'IF({doc}="","",INT({v("date")}))',
            'sup': f'IF({doc}="","",TRIM({v("sup")}&""))',
            'item': f'IF({doc}="","",{v("item")}&"")',
            'wh': f'IF({doc}="","",TRIM({v("wh")}&""))',
            'qty': f'IF({doc}="",0,N({v("qty")}))',
            'amt': f'IF({doc}="",0,ROUND(N({v("amt")})+N({v("freight")}),2))',
            'p': f'IF({doc}="",0,{idx_or_bad(c("sup"), "单位")})',
            'mode_i': f'IF({doc}="",0,MAX(1,IFERROR(INDEX(仓库处理码,MATCH({esc(c("wh"))},仓库,0)),1)))',
            'mode': f'IF({doc}="","",{chooser(WH_MODES, c("mode_i"))})',
            'dk': f'IF({doc}="","","#"&{doc})',
            'dkc': f'IF({c("cnt")}=1,{c("dk")},"")',
            'oft': f'IF(AND({c("cnt")}=1,{c("first")}={r - R0 + 1}),1,0)',
            'okl': f'IF({doc}="",0,IF(AND({pv(c("p"))},{dt}>=开账日,{mon(dt)}<={N_MON}),1,0))',
            'ok': f'IF({c("cnt")}<>1,0,{c("okl")})',
            'mi': f'IF({c("ok")}=1,{mon(dt)},0)',
            # 本批累计、接着的最后一行、本单合计（显示在最后一行）：同销售导入（只算本行有效的）
            'brun': f'IF({doc}="",0,SUMIFS({up("amt")},{up("first")},{c("first")},{up("rn")},">="&{c("bs")},{up("okl")},1))',
            'lst': (f'IF({doc}="",0,1)' if r == CG1 else
                    f'IF({doc}="",0,IF(OR({C["dk"]}{r + 1}<>{c("dk")},{C["bnd"]}{r + 1}=1),1,0))'),
            'otot': f'IF(AND({c("ok")}=1,{c("lst")}=1),{c("brun")},"")',
            'ym': f'IF({doc}="","",YEAR({dt})*100+MONTH({dt}))',
        })
        hdr = f'{v("doc")}&""=INDEX($A$3:$Z$3,{posname(CG, "doc")})&""'
        f['tip'] = codechain([
            (f'AND({doc}="",OR(COUNTIF($A{r}:$Z{r},"合计*")>0,{v("doc")}&""="",{hdr}))', '（不是明细行，不计）'),
            (f'{doc}=""', '日期不对，这行没算进去'),
            (f'{c("cnt")}=0', '（重复：前面批次导入过，不计）'),
            (f'{dt}<开账日', '（开账以前的入库，不算：开账那天的库存填【期初余额】，欠的填【往来单位】期初应付）'),
            (f'{mon(dt)}>{N_MON}', MON_MSG),
            (f'{c("sup")}=""', '缺供应商'),
            (f'{c("p")}<0', '供应商不在【往来单位】（先加上，类型选供应商）'),
            (f'NOT({pv(c("p"))})', '【往来单位】这个供应商那一行有问题'),
            (f'AND({c("wh")}<>"",ISNA(MATCH({esc(c("wh"))},仓库,0)))', '注意：仓库不在【基础资料】⑤（按入库存算）'),
            (f'{c("amt")}=0', '注意：金额是 0')], empty_if=f'COUNTA($A{r}:$AA{r})=0')
        f['err'] = err_flag(c('tip'))
        fm = {'date': DATE, 'amt': MONEY, 'otot': MONEY, 'brun': MONEY, 'qty': QTY, 'ym': INT, 'cnt': INT}
        for k, fx in f.items():
            fx = fx if fx.startswith('=') else '=' + fx
            if k in CG_HIDDEN:
                helper(ws, r, C[k], fx, fm.get(k, GEN))
            else:
                auto(ws, r, C[k], fx, fm.get(k))
    for k in CG_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{CG1}'
    tip_rules(ws, C['tip'], R0, CG1)


# ===================================================================== 汽修_领料导入
def build_ll(ws):
    C = LLc
    last = _sheet_head(ws, f'{CO} 汽修_领料导入（维修领料统计表 → 配件成本）', '维修领料统计表', LL_AUTO, C, LL_HIDDEN, LL_HEADERS, LL_POS, LL_POS0)
    widths(ws, {'AA': 9, C['date']: 12, C['plate']: 11, C['item']: 18, C['qty']: 6, C['cost']: 10, C['sales']: 10, C['ym']: 8,
                C['key']: 16, C['cnt']: 5, C['tip']: 36})
    stats(ws, C['tip'], C['key'], C['cnt'], C['cost'], LL1)
    for r in range(R0, LL1 + 1):
        v = lambda k: pv_(LL, k, r)
        c = lambda k: f'{C[k]}{r}'
        d = c('date')
        k_ = c('key')
        f = batch_f(r, C)
        del f['br'], f['rn']
        f.update({
            'date': (f'IF(AND(ISNUMBER({v("date")}),OR({v("item")}&""<>"",N({v("cost")})<>0,N({v("sales")})<>0)),'
                     f'INT({v("date")}),"")'),
            'plate': f'IF({d}="","",TRIM({v("plate")}&""))',
            'item': f'IF({d}="","",{v("item")}&"")',
            'qty': f'IF({d}="",0,N({v("qty")}))',
            'cost': f'IF({d}="",0,ROUND(N({v("cost")}),2))',
            'sales': f'IF({d}="",0,ROUND(N({v("sales")}),2))',
            'key': f'IF({d}="","",LEFT({d}&"|"&{c("plate")}&"|"&{v("code")}&"|"&{c("item")}&"|"&{c("qty")}&"|"&{c("cost")},250))',
            'first': f'IF({k_}="","",MATCH({esc(k_)},${C["key"]}${R0}:{C["key"]}{r},0))',        # 只往上找（同销售导入）
            'cnt': f'IF({k_}="",0,IF({R0 - 1}+{c("first")}>={c("bs")},1,0))',
            'pk': f'IF({d}="","",{skey(c("plate"))})',
            'ok': f'IF({c("cnt")}<>1,0,IF(AND({d}>=开账日,{mon(d)}<={N_MON}),1,0))',
            'mi': f'IF({c("ok")}=1,{mon(d)},0)',
            'ym': f'IF({d}="","",YEAR({d})*100+MONTH({d}))',
        })
        hdr = f'{v("date")}&""=INDEX($A$3:$Z$3,{posname(LL, "date")})&""'
        f['tip'] = codechain([
            (f'AND({d}="",OR(COUNTIF($A{r}:$Z{r},"合计*")>0,{hdr},NOT(ISNUMBER({v("qty")}))))', '（不是明细行，不计）'),
            (f'{d}=""', '日期不对，这行没算进去'),
            (f'{c("cnt")}=0', '（重复：前面批次导入过，不计）'),
            (f'{d}<开账日', '（开账以前的领料，不算）'),
            (f'{mon(d)}>{N_MON}', MON_MSG),
            (f'AND({c("cost")}=0,{c("sales")}<>0)', '注意：成本是 0（系统没有成本价），这笔毛利会偏高'),
            (f'{c("plate")}=""', '注意：没有车牌（对不上维修单）')], empty_if=f'COUNTA($A{r}:$AA{r})=0')
        f['err'] = err_flag(c('tip'))
        fm = {'date': DATE, 'cost': MONEY, 'sales': MONEY, 'qty': QTY, 'ym': INT, 'cnt': INT}
        for k, fx in f.items():
            fx = fx if fx.startswith('=') else '=' + fx
            if k in LL_HIDDEN:
                helper(ws, r, C[k], fx, fm.get(k, GEN))
            else:
                auto(ws, r, C[k], fx, fm.get(k))
    for k in LL_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{LL1}'
    tip_rules(ws, C['tip'], R0, LL1)


# ===================================================================== 汽修_补录调整
def build_bl(ws):
    C = BLc
    last = list_sheet(ws, BL_SPEC, C, BL_INPUT, BL_HIDDEN, BL1, f'{CO} 汽修_补录调整（漏录的采购、直接领用、盘点差异 → 库存、成本、应付）',
                      '系统里的原始导入不要改，差异都记在这里（有日期、原因，可以追溯）。补录入库：漏录的采购（填供应商，记应付、加库存）。'
                      '补录直接领用：没走入库、直接用掉的配件耗材，有供应商的记应付；供应商不填＝从库存直接拿、系统没记领料（减库存）。都算成本。'
                      '盘盈、盘亏：盘点跟账上的库存差多少（金额填正数），盘亏加成本、盘盈减成本。其他调整：金额正数＝加库存减成本，负数＝减库存加成本。',
                      {'date': 16, 'kind': 12, 'sup': 18, 'item': 18, 'qty': 7, 'amt': 12, 'reason': 20, 'doc': 13, 'note': 14, 'tip': 32,
                       'inv': 11, 'cost': 11, 'ap': 11}, 'C4', TAB_PURPLE, note_h=58, hdr_h=36,
                      fmts={'date': DATE_CN, 'qty': QTY, 'amt': MONEY})
    for r in range(R0, BL1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        du, p, ki = c('du'), c('p'), c('kind_i')
        F = f'N({c("amt")})'
        content = 'OR(' + ','.join(f'{tr(c(k))}<>""' for k in ('date', 'kind', 'sup', 'item', 'amt')) + ')'
        okr = f'{c("ok")}=1'
        f = {'du': '=' + dval(c('date')),
             'kind_i': '=' + code_of(c('kind'), BL_KINDS),
             'p': '=' + idx_or_bad(c('sup'), '单位'),
             'ok': (f'=IF(AND({du}>=开账日,{mon(du)}<={N_MON},{ki}>0,ISNUMBER({c("amt")}),{F}<>0,OR({F}>0,{ki}=5),'
                    f'OR({tr(c("sup"))}="",{pv(p)}),OR({ki}<>1,{pv(p)})),1,0)'),
             'mi': f'=IF({okr},{mon(du)},0)',
             'inv': f'=IF({okr},CHOOSE({ki},{F},IF({p}>0,0,-{F}),{F},-{F},{F}),0)',
             'cost': f'=IF({okr},CHOOSE({ki},0,{F},-{F},{F},-{F}),0)',
             'ap': f'=IF(AND({okr},{p}>0,OR({ki}=1,{ki}=2)),{F},0)',
             'sk': f'=IF(AND({okr},{p}>0,OR({ki}=1,{ki}=2)),{du}*100000+{SK_OFF["bl"] + j},0)'}
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{ki}=0', '没选类型'), (f'{ki}<0', '类型只选 ' + '、'.join(BL_KINDS)),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'), (f'{F}=0', '缺金额'),
            (f'AND({F}<0,{ki}<>5)', '金额填正数（盘盈、盘亏已经分开了）'),
            (f'AND({ki}=1,{tr(c("sup"))}="")', '补录入库要填供应商（记应付）'),
            (f'AND({tr(c("sup"))}<>"",{p}<0)', '供应商不在【往来单位】'),
            (f'AND({tr(c("sup"))}<>"",NOT({pv(p)}))', '【往来单位】这个供应商那一行有问题'),
            (f'AND(OR({ki}=3,{ki}=4,{ki}=5),{tr(c("reason"))}="")', '注意：盘点调整最好写原因')], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, BL_HIDDEN, {'du': DATE, 'inv': MONEY, 'cost': MONEY, 'ap': MONEY, 'sk': '0'})
    finish(ws, C, BL_HIDDEN, C['tip'], BL1, last)
    print_to_last(ws, [C['date'], C['kind'], C['amt']], C['err'], last, BL1)
    dv(ws, ','.join(BL_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{BL1}')
    dv(ws, '=L_单位', f'{C["sup"]}{R0}:{C["sup"]}{BL1}', warn=True)


# ===================================================================== 维修单补充
def build_wb(ws):
    C = WBc
    last = list_sheet(ws, WB_SPEC, C, WB_INPUT + WB_CALC, WB_HIDDEN, WB1, f'{CO} · 维修单补充（付款方、业务类型、外勤绩效：一台车一行）',
                      '要改付款方（保险公司、挂账单位）、改业务类型、或者算外勤绩效的车，一台车（一张维修单）记一行：接车日期、车牌，单号可以不填（自动找这台车接车以后'
                      '第一张完工的维修单），完工日期、车主、修理类别、产值从【汽修_销售导入】带出来。付款方、业务类型是淡绿的默认值，直接改就行（保险车选保险公司）。'
                      '外勤绩效＝计绩效产值（默认＝维修单产值，按定损金额算的直接改）×比例（默认 5%）－客户返点－施救费；返点、施救费默认＝资金流水、应收应付登记里'
                      '「支-业务费」「支-背车费」这种有外勤扣减的类别、车牌填这台车的（接车前 7 天到下一次接车前 7 天）或单号填这张维修单的，也可以直接改。绩效月份默认＝完工那个月，'
                      '工资表那个月的外勤绩效就加上这一行。还没完工的车先记着，导入维修单以后自动算。',
                      {'rd': 16, 'plate': 11, 'doc': 14, 'fd': 16, 'owner': 12, 'cat': 11, 'amt': 12, 'payer': 14, 'btype': 15, 'emp': 9,
                       'rate': 9, 'base': 12, 'reb': 11, 'res': 11, 'perf': 12, 'pm': 12, 'note': 16, 'tip': 40},
                      'C4', TAB_PURPLE, note_h=86, hdr_h=72,
                      fmts={'rd': DATE_CN, 'plate': TEXT, 'doc': TEXT})
    for r in range(R0, WB1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        du, xr, e = c('du'), c('xr'), c('e')
        content = 'OR(' + ','.join(f'{tr(c(k))}<>""' for k in ('rd', 'plate', 'doc', 'emp', 'note')) + ')'
        calc_cell(ws, r, C['payer'], f'=IF({xr}>0,IFERROR(INDEX(单位,INDEX(销售自动付款方,{xr}))&"",""),"")', GEN)
        calc_cell(ws, r, C['btype'], f'=IF({xr}>0,{chooser(BTYPES, f"MAX(1,{c('ta')})")},"")', GEN)
        calc_cell(ws, r, C['rate'], f'=IF({e}>0,N(INDEX(员工比例,{e})),"")', RATE)
        calc_cell(ws, r, C['base'], f'=IF({xr}>0,{c("otot")},"")', MONEY)
        calc_cell(ws, r, C['reb'], f'=IF({c("ok")}=1,{c("rebs")},"")', MONEY)
        calc_cell(ws, r, C['res'], f'=IF({c("ok")}=1,{c("ress")},"")', MONEY)
        calc_cell(ws, r, C['pm'], f'=IF({c("fdate")}>0,{c("fdate")},"")', MONTH_CN)
        # 上面有同一张维修单（导入行一样：跟对上的单号一样，数字比得快）
        dup = 'FALSE' if r == R0 else f'AND({xr}>0,COUNTIF(${C["xr"]}${R0}:{C["xr"]}{r - 1},{xr})>0)'
        pyr = tr(c('payer'))
        pm_ok = f'AND(ISNUMBER({c("pm")}),N({c("pm")})>0)'
        ta_base = f'IF({c("cat")}="",0,IFERROR(INDEX(类别对照码,MATCH({esc(c("cat"))},修理类别,0)),0))'

        jc = q(JC)

        def segs(term):
            """资金流水一段一项，应收应付登记一项：term(扣减键范围, 扣减额范围, 扣减单号键范围, 那一段的统计栏)"""
            out = []
            for sg in range(1, N_SEG + 2):
                if sg <= N_SEG:
                    a, b = R0 + (sg - 1) * ZJ_SEG, min(ZJ1, R0 + sg * ZJ_SEG - 1)
                    sh, cm = q(ZJ), ZJc
                else:
                    a, b, sh, cm = R0, YS1, q(YS), YSc
                rg_ = lambda k: f'{sh}${cm[k]}${a}:${cm[k]}${b}'
                out.append(term(rg_('wk'), rg_('dza'), rg_('kkd'), cp_col(sg)))
            return '+'.join(out)

        def deds(k):
            # 返点、施救费（填车牌的）：资金流水、应收应付登记那边已经对好是这一行的（扣减键＝这一行×10＋扣减码），这里按段加总：
            # 一段只有扣减键在那一段的最小、最大之间才加（大多数段一下就跳过，录一笔资金流水不用每一行都加总整张）
            key = f'((ROW()-{R0 - 1})*10+{k})'
            return segs(lambda wk, amt, kd, L_: (f'IF(AND({key}>={jc}${L_}${SEG_LO},{key}<={jc}${L_}${SEG_HI}),'
                                                 f'SUMIF({wk},{key},{amt}),0)'))

        def by_doc(k):
            # 填维修单号的：扣减单号键＝这张单｜扣减码（只加有「扣减额、没对上车牌」的段：一般一段也没有）
            return segs(lambda wk, amt, kd, L_: (f'IF({jc}${L_}${SEG_DOC}>0,SUMIF({kd},{c("mdoc")}&"|{k}",{amt}),0)'))

        def ded_total(k):
            # 车牌对上这一行的＋对上下面重复行（同一张维修单：导入行一样、没有效）的＋填这张单单号的；导入行是数字（比单号文字快）
            rw = f'${C["rw" + str(k)]}${R0}:${C["rw" + str(k)]}${WB1}'
            xc, okc = f'${C["xr"]}${R0}:${C["xr"]}${WB1}', f'${C["ok"]}${R0}:${C["ok"]}${WB1}'
            return (f'=IF({c("ok")}=1,{c("rw" + str(k))}+IF({xr}=0,0,SUMIFS({rw},{xc},{xr},{okc},0)+{by_doc(k)}),0)')
        ta_payer = f'IF({c("pu")}>0,{c("pu")},N(INDEX(销售自动付款方,{xr})))'
        f = {
            'du': '=' + dval(c('rd')),
            'pk': f'=IF(AND({du}>0,{tr(c("plate"))}<>""),{skey(c("plate"))},"")',
            'dk': f'=IF({tr(c("doc"))}="","",{skey(c("doc"))})',
            # 对上【汽修_销售导入】哪一行（这张单第一行）：填了单号按单号；不然这台车接车以后第一张完工的（完工日最早的，那天的第一行）。
            # 每一行只扫销售导入一两次（一贴就要重算的就是这几栏）
            'fa': (f'=IF(OR({c("pk")}="",{c("dk")}<>""),0,N(_xlfn.MINIFS(销售完工日,销售车牌键,{c("pk")},销售完工日,">="&{du})))'),
            'xr': (f'=IF({c("pk")}="",0,IF({c("dk")}<>"",IFERROR(MATCH({c("dk")},销售单号,0),0),'
                   f'IF({c("fa")}>0,IFERROR(MATCH({c("pk")}&"|"&{c("fa")},销售车牌日期,0),0),0)))'),
            'fdate': f'=IF({xr}=0,0,INDEX(销售完工日,{xr}))',
            'mdoc': f'=IF({xr}=0,"",IF({c("dk")}<>"",{c("dk")},INDEX(销售单号,{xr})))',
            'nb': f'=IF({xr}=0,0,_xlfn.MINIFS(销售分批行,销售分批行,">"&({R0 - 1}+{xr})))',
            'ok': f'=IF(AND({c("pk")}<>"",NOT({dup})),1,0)',
            'pkf': f'=IF({c("ok")}=1,{c("pk")},"")',
            'mdocf': f'=IF(AND({c("ok")}=1,{c("mdoc")}<>""),{c("mdoc")},"")',
            'pu': f'=IF({pyr}="",0,IFERROR(IF(INDEX(单位有效,MATCH({esc(pyr)},单位,0))=1,MATCH({esc(pyr)},单位,0),-1),-1))',
            'tu': '=' + code_of(c('btype'), BTYPES),
            'e': '=' + idx_or_bad(c('emp'), '员工'),
            'rate_u': f'=IF({rate_of(c("rate"))}="",IF({e}>0,N(INDEX(员工比例,{e})),外勤比例),{rate_of(c("rate"))})',
            # 给资金流水、应收应付登记找这一行用的：车牌|接车日（只看这一行自己填的，不看有效、不看销售导入：见 entry118b.ded_cols）
            'pkd': f'=IF({c("pk")}="","",{c("pk")}&"|"&{du})',
            'rw1': f'=IF({c("pk")}="",0,{deds(1)})',
            'rw2': f'=IF({c("pk")}="",0,{deds(2)})',
            'rebs': ded_total(1),
            'ress': ded_total(2),
            # 这台车第一次接车 DED_BEFORE 天以前就记的返点、施救费（扣不到外勤绩效：扣减键是负的这一行），提示在这台车最早接车那一行
            'early': (f'=IF({c("pk")}="",0,'
                      + segs(lambda wk, amt, kd, L_: f'IF({jc}${L_}${SEG_NEG}>0,COUNTIF({wk},-{j}),0)') + ')'),
            'perf': (f'=IF(AND({c("ok")}=1,{e}>0,{xr}>0,{numok(c("base"), c("reb"), c("res"))}),'
                     f'ROUND(N({c("base")})*{c("rate_u")}-N({c("reb")})-N({c("res")}),2),"")'),
            'pmi': f'=IF(AND({c("ok")}=1,{e}>0,{pm_ok}),{mon(c("pm"))},0)',
            'perfu': f'=IF(AND({ev(e)},{c("pmi")}>=1,{c("pmi")}<={N_MON},ISNUMBER({c("perf")})),{c("perf")},0)',
            'fd': f'=IF({c("fdate")}>0,{c("fdate")},"")',
            'owner': f'=IF({xr}>0,INDEX(销售车主,{xr})&"","")',
            'cat': f'=IF({xr}>0,INDEX(销售类别本行,{xr})&"","")',        # 这张单第一行的（同销售导入）
            'amt': f'=IF({xr}>0,{c("otot")},"")',
            # 这张维修单的合计：这张单在第一行（销售导入第 xr 行）那一批的行（下一批开始以前；这张单的行不会在第一行以前），
            # 跟【汽修_销售导入】本单合计一样。只用销售导入每一行自己的栏（单号、行号、分批行）：首次行、计入在贴的那一行下面每一行都会变，
            # 这里要是用它们，一贴就要等
            'otot': f'=IF({xr}>0,SUMIFS(销售产值,销售单号,{c("mdoc")},销售行号,"<"&IF({c("nb")}=0,1E+9,{c("nb")})),0)',
            # 自动的业务类型：修理类别对照；事故维修按付款方（这一行的付款方，没有就自动的）分保险、自费
            'ta': (f'=IF({xr}=0,0,IF({ta_base}=1,IF(N(INDEX(单位类型码,MAX(1,{ta_payer})))=3,1,2),IF({ta_base}=0,4,{ta_base}-1)))'),
        }
        f['tip'] = codechain(datechk(c('rd'), du, '没填接车日期') + [
            (f'{tr(c("plate"))}=""', '没填车牌'),
            (dup, '这张维修单上面已经有一行（只算上面那行）'),
            (f'AND({c("dk")}<>"",{c("fdate")}=0)', '单号在【汽修_销售导入】找不到（还没导入？）'),
        ] + [
            (f'{c("pu")}<0', '付款方不在【往来单位】（或那一行有问题）'),
            (f'{c("tu")}<0', '业务类型只选 ' + '、'.join(BTYPES)),
            (f'AND({tr(c("emp"))}<>"",{e}<0)', '外勤不在【员工】'),
            (f'AND({e}>0,NOT({ev(e)}))', '【员工】这个人那一行有问题'),
            (f'AND({tr(c("rate"))}<>"",{rate_of(c("rate"))}="")', '绩效比例要填数字（5% 这样）'),
            (f'NOT({numok(c("base"), c("reb"), c("res"))})', '产值、返点、施救费要填数字'),
            (f'AND({tr(c("pm"))}<>"",NOT({pm_ok}))', '绩效月份要填日期'),
            (f'{c("fdate")}=0', '注意：这台车接车以后还没有完工的维修单（还没导入，或者还在修）'),
            (f'AND({e}>0,{pm_ok},OR({c("pmi")}<1,{c("pmi")}>{N_MON}))', '注意：绩效月份在开账以前或太远（不算到工资表）'),
            (f'AND({e}>0,N(INDEX(员工外勤,MAX(1,{e})))<>1)', '注意：这个人在【员工】不是外勤（照样算绩效）'),
            (f'AND(ISNUMBER({c("perf")}),N({c("perf")})<0)', '注意：返点、施救费比绩效多（绩效是负数，会扣工资）'),
            (f'{c("early")}>0', f'注意：资金流水、应收应付登记有这台车接车 {DED_BEFORE} 天以前的返点、施救费（扣不到外勤绩效：接车日期对吗？）')],
            empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, WB_HIDDEN, {'du': DATE, 'fdate': DATE, 'rate_u': '0.0000', 'rebs': MONEY, 'ress': MONEY, 'perfu': MONEY,
                                     'otot': MONEY, 'rw1': MONEY, 'rw2': MONEY, 'early': INT,
                                     'fd': DATE_CN, 'amt': MONEY, 'perf': MONEY, 'pk': GEN, 'dk': GEN, 'mdoc': GEN, 'pkf': GEN,
                                     'mdocf': GEN})
    finish(ws, C, WB_HIDDEN, C['tip'], WB1, last)
    print_to_last(ws, [C['rd'], C['plate']], C['err'], last, WB1)
    dv(ws, '=L_单位', f'{C["payer"]}{R0}:{C["payer"]}{WB1}', warn=True)
    dv(ws, ','.join(BTYPES), f'{C["btype"]}{R0}:{C["btype"]}{WB1}')
    dv(ws, '=L_外勤', f'{C["emp"]}{R0}:{C["emp"]}{WB1}', stop=False)
