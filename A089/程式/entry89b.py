"""Entry book (第四版), the light 录入 sheets: 资金录入, 采购录入, 销售录入, 直营红包费用, 后勤工资费用, 往来调整, and 实时自动库存.
Every row has the same formulas (ebase89: its own row, ranges from the header row down to it, whole columns), so rows can be
inserted (also above the first one), deleted, or copied below the last one. 已付／未付 follow the 核销状态 she types."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, Alignment
from ebase89 import *
from calc89 import code_of, month_in

CT_ARR = '{' + ','.join(f'"{t}"' for t in CAT_TYPES + list(OLD_TYPES)) + '}'
ACC_N = rng(JC, ACCc['name'], JR0, ACC1)
ACC_O = rng(JC, ACCc['open'], JR0, ACC1)
CAT_N = rng(JC, CATc['name'], JR0, CAT1)
CAT_T = rng(JC, CATc['type'], JR0, CAT1)
SY_N = rng(SY, SYc['name'], SY_R0, SY1)
SP_N = rng(SP, SPc['name'], SP_R0, SP1)
KH_N = rng(KH, KHc['name'], KH_R0, KH1)
RY_N = rng(RY, RYc['name'], RY_R0, RY1)
JS_N = rng(KH, JSc['name'], JS_R0, JS1)


def rows(sh):
    return range(ROW0[sh], PHYS[sh] + 1)


def idx(x, lst, bad='-1'):
    """position of the trimmed text in cell x in the list (0 blank, `bad` not there)"""
    return f'IF({tx(x)}="",0,IFERROR(MATCH({esc(tx(x))},{lst},0),{bad}))'


def ctype(cat):
    """收支类别 position → 类型码 (the old names 发高开提成／发高开返点／发提成 read as 高开返点)"""
    m = f'IFERROR(MATCH(TRIM(INDEX({CAT_T},{cat})&""),{CT_ARR},0),0)'
    return f'IF({cat}<=0,0,IF({m}>{len(CAT_TYPES)},{CT["高开返点"]},{m}))'


def status_cf(ws, c_, r0, r1):
    a = f'{c_}{r0}'
    ws.conditional_formatting.add(f'{a}:{c_}{r1}', FormulaRule(formula=[f'TRIM({a}&"")="未付清"'], font=Font(color='FFC00000')))
    ws.conditional_formatting.add(f'{a}:{c_}{r1}', FormulaRule(formula=[f'TRIM({a}&"")="部分清"'], font=Font(color='FFC55A11')))


def red_if(ws, c_, r0, r1, cond):
    """cond uses row r0's cells (relative)"""
    ws.conditional_formatting.add(f'{c_}{r0}:{c_}{r1}', FormulaRule(formula=[cond], fill=BAD_FILL, font=BAD_FONT))


def orange_if(ws, c_, r0, r1, cond):
    ws.conditional_formatting.add(f'{c_}{r0}:{c_}{r1}', FormulaRule(formula=[cond], fill=FILL_REMIND, font=FONT_REMIND))


def grey_row(ws, first, last, r0, r1, cond):
    ws.conditional_formatting.add(f'{first}{r0}:{last}{r1}', FormulaRule(formula=[cond], font=Font(color='FFA6A6A6')))


# ===================================================================================== 资金录入
def build_zj(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '资金台帐（所有账户收支混合登记，一笔一行）', 'A', 'J')
    heads_spec(ws, ZJ_HR, ZJc, ZJ_SPEC, height=40)
    H, C = ZJH, ZJc
    r1 = PHYS[ZJ]
    inputs(ws, C, ['date', 'acct', 'memo', 'inc', 'out', 'cat', 'peer', 'obj', 'note'], ZJ_R0, r1,
           dict(date=DATE, inc=MONEY0, out=MONEY0))
    for k in ZJH_KEYS:
        head(ws, ZJ_HR, H[k], k, helper=True)
    typed = [C[k] for k in ('date', 'acct', 'memo', 'inc', 'out', 'cat', 'peer', 'obj')]
    for r in rows(ZJ):
        z = lambda k: f'{C[k]}{r}'
        h = lambda k: f'{H[k]}{r}'
        u = lambda k: upto(ZJ, H[k], r)
        inc, out = z('inc'), z('out')
        amt_ok = (f'AND(OR({inc}&""<>"",{out}&""<>""),OR({inc}&""="",{out}&""=""),OR({inc}&""="",ISNUMBER({inc})),'
                  f'OR({out}&""="",ISNUMBER({out})))')
        helper(ws, r, H['has'], flag_f(r, typed), '0')
        helper(ws, r, H['du'], f'=IF({h("has")}=0,0,{dday(z("date"))})', '0')
        helper(ws, r, H['acc'], f'=IF({h("has")}=0,0,{idx(z("acct"), ACC_N)})', '0')
        helper(ws, r, H['cat'], f'=IF({h("has")}=0,0,{idx(z("cat"), CAT_N)})', '0')
        helper(ws, r, H['ct'], f'={ctype(h("cat"))}', '0')
        helper(ws, r, H['peer'], f'=IF({h("has")}=0,0,{idx(z("peer"), ACC_N)})', '0')
        helper(ws, r, H['ok'], f'=IF(AND({h("du")}>=录_开账日,{h("du")}>0,{h("acc")}>0,{amt_ok}),1,0)', '0')
        helper(ws, r, H['pe'], (f'=IF(AND({h("ok")}=1,{h("ct")}={CT["内部转账"]},{h("peer")}>0,{h("peer")}<>{h("acc")}),'
                                f'{h("peer")},0)'), '0')
        helper(ws, r, H['net'], f'=IF({h("ok")}=0,0,N({inc})-N({out}))', MONEY0)
        auto(ws, r, C['bal'], (f'=IF({h("ok")}=0,"",N(INDEX({ACC_O},{h("acc")}))+SUMIFS({u("net")},{u("acc")},{h("acc")},'
                               f'{u("ok")},1)-SUMIFS({u("net")},{u("pe")},{h("acc")}))'), MONEY0)
    hide(ws, H.values())
    R0 = ZJ_R0
    hh = lambda k: f'${H[k]}{R0}'
    red_if(ws, C['date'], R0, r1, f'AND({hh("has")}=1,{hh("du")}=0)')
    red_if(ws, C['acct'], R0, r1, f'{hh("acc")}<0')
    red_if(ws, C['cat'], R0, r1, f'OR({hh("cat")}<0,AND({hh("cat")}>0,{hh("ct")}=0))')
    red_if(ws, C['peer'], R0, r1, f'{hh("peer")}<0')
    orange_if(ws, C['cat'], R0, r1, f'AND({hh("ok")}=1,{hh("cat")}=0)')
    orange_if(ws, C['bal'], R0, r1, f'AND({hh("ok")}=1,N(${C["bal"]}{R0})<-0.005)')
    grey_row(ws, 'A', 'J', R0, r1, f'AND({hh("has")}=1,{hh("du")}>0,{hh("du")}<录_开账日)')
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{r1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{r1}')
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{r1}')
    _zj_dash(ws)
    widths(ws, {'A': 12, 'B': 13, 'C': 40, 'D': 12, 'E': 12, 'F': 14, 'G': 18, 'H': 16, 'I': 30, 'J': 16, 'K': 2})
    ws.freeze_panes = f'A{ZJ_R0}'
    print_to_last(ws, ZJ, [C['date'], C['acct'], C['inc'], C['out']], H['has'], 'J', ZJ_HR)


def _zj_dash(ws):
    """rows 2..9: her 资金 dashboard (date range, 收入／支出／结余, and the accounts; 内部转账 counts on both sides)"""
    D = ZJ_DASH
    W = lambda k: whole(ZJ, ZJH[k])
    dd, di, do = whole(ZJ, ZJc['date']), whole(ZJ, ZJc['inc']), whole(ZJ, ZJc['out'])
    acc, pe, ok, net = W('acc'), W('pe'), W('ok'), W('net')
    du = W('du')
    s = f'IF(ISNUMBER({D["start"]}),INT({D["start"]}),录_开账日)'
    e = f'IF(ISNUMBER({D["end"]}),INT({D["end"]}),录_最后日)'
    for rr in range(2, 10):
        ws.row_dimensions[rr].height = 21
    merge_val(ws, 'A2:A9', '资金\n汇总\n看板', Font(name=FONT, size=13, bold=True, color='FFFFFFFF'), FILL_BAND,
              Alignment(horizontal='center', vertical='center', wrap_text=True))
    lab = [('开始日期：', D['start'], DATE, 'in'), ('结束日期：', D['end'], DATE, 'in'), ('总收入金额：', D['inc'], YUAN, 'v'),
           ('总支出金额：', D['out'], YUAN, 'v'), ('总结余：', D['net'], YUAN, 'v'), ('期末余额合计：', D['bal'], YUAN, 'v')]
    for i, (t, ref, fmt, kind) in enumerate(lab):
        rr = 2 + i
        c = ws.cell(rr, 2, t)
        c.font, c.fill, c.border, c.alignment = F_DLABEL, FILL_LBL, BOX, A_R
        v = ws[ref]
        v.number_format = fmt
        v.border = BOX
        if kind == 'in':
            v.fill, v.font, v.alignment = FILL_SEL, Font(name=FONT, size=11), A_L
        else:
            v.font = Font(name=FONT, size=12, bold=True, color={'inc': 'FF1F3864', 'out': 'FFC00000', 'net': 'FF2E7D32',
                                                               'bal': 'FF1F3864'}[[k for k, x in D.items() if x == ref][0]])
            v.alignment = A_L
    ws['B8'].value = '空着＝开账日到最后一笔'
    ws['B8'].font = Font(name=FONT, size=9, color='FF7F7F7F')
    ws.merge_cells('B8:C8')
    for c_, t in (('F', '账户名称'), ('G', '收入'), ('H', '支出'), ('I', '结余（收入－支出）'), ('J', '期末余额')):
        c = ws[f'{c_}2']
        c.value, c.font, c.fill, c.border, c.alignment = t, Font(name=FONT, size=10, bold=True, color='FF833C0B'), fill('FFFBE4D5'), BOX, A_C
    nrow = D['acc1'] - D['acc0'] + 1
    per = lambda: f'{du},">="&{s},{du},"<="&{e}'
    for i in range(nrow):
        rr = D['acc0'] + i
        k = i + 1
        last = i == nrow - 1
        if last:
            name = f'IF(录_n账户>{nrow},"其余 "&(录_n账户-{nrow - 1})&" 个账户",IF({k}>录_n账户,"",INDEX({ACC_N},{k})&""))'
        else:
            name = f'IF({k}>录_n账户,"",INDEX({ACC_N},{k})&"")'
        c = ws[f'F{rr}']
        c.value, c.font, c.border, c.alignment = f'={name}', Font(name=FONT, size=10, bold=True), BOX, A_L
        inn = lambda a: f'SUMIFS({di},{acc},{a},{ok},1,{per()})+SUMIFS({do},{pe},{a},{per()})'
        outf = lambda a: f'SUMIFS({do},{acc},{a},{ok},1,{per()})+SUMIFS({di},{pe},{a},{per()})'
        bal = lambda a: (f'N(INDEX({ACC_O},{a}))+SUMIFS({net},{acc},{a},{ok},1,{du},"<="&{e})'
                         f'-SUMIFS({net},{pe},{a},{du},"<="&{e})')
        if last:
            others = lambda col_: f'SUM({col_}{D["acc0"]}:{col_}{rr - 1})'
            allin = f'SUMIFS({di},{acc},">0",{ok},1,{per()})+SUMIFS({do},{pe},">0",{per()})'
            allout = f'SUMIFS({do},{acc},">0",{ok},1,{per()})+SUMIFS({di},{pe},">0",{per()})'
            allbal = f'SUM({ACC_O})+SUMIFS({net},{acc},">0",{ok},1,{du},"<="&{e})-SUMIFS({net},{pe},">0",{du},"<="&{e})'
            fg = f'=IF($F{rr}="","",IF(录_n账户>{nrow},{allin}-{others("G")},{inn(k)}))'
            fh = f'=IF($F{rr}="","",IF(录_n账户>{nrow},{allout}-{others("H")},{outf(k)}))'
            fj = f'=IF($F{rr}="","",IF(录_n账户>{nrow},{allbal}-{others("J")},{bal(k)}))'
        else:
            fg = f'=IF($F{rr}="","",{inn(k)})'
            fh = f'=IF($F{rr}="","",{outf(k)})'
            fj = f'=IF($F{rr}="","",{bal(k)})'
        for c_, f_, color in (('G', fg, 'FF1F3864'), ('H', fh, 'FFC00000'), ('I', f'=IF($F{rr}="","",G{rr}-H{rr})', 'FF2E7D32'),
                              ('J', fj, 'FF1F3864')):
            c = ws[f'{c_}{rr}']
            c.value, c.number_format, c.border = f_, YUAN, BOX
            c.font = Font(name=FONT, size=10, color=color)
    a0, a1 = D['acc0'], D['acc1']
    ws[D['inc']].value = f'=SUM(G{a0}:G{a1})'
    ws[D['out']].value = f'=SUM(H{a0}:H{a1})'
    ws[D['net']].value = f'={D["inc"]}-{D["out"]}'
    ws[D['bal']].value = f'=SUM(J{a0}:J{a1})'
    ws['D2'].value = '内部转账两边都算'
    ws['D2'].font = Font(name=FONT, size=9, color='FF7F7F7F')


# ===================================================================================== the 跟踪看板 of 采购录入 / 销售录入
def _dash(ws, title_text, spans, flt, data, unit_label, labels, flabels, chart_labels):
    """spans: column ranges of the cards; flt: cells of the query row; data: formulas (tot, paid, open, ftot, fpaid, fopen);
    labels: the three card titles; flabels: the three query results' titles; chart_labels: (key, label) of the data bars"""
    for rr, h_ in ((2, 20), (3, 32), (4, 6), (5, 24), (6, 18), (7, 30)):
        ws.row_dimensions[rr].height = h_
    first, last = spans['band']
    for rr in (2, 3):
        for cc in range(col(first), col(last) + 1):
            ws.cell(rr, cc).fill = FILL_BAND
    t0, t1 = spans['title']
    merge_val(ws, f'{t0}2:{t1}3', title_text, F_DTITLE, FILL_BAND, Alignment(horizontal='center', vertical='center'))
    for key, lab in zip(('tot', 'paid', 'open'), labels):
        c0, c1 = spans[key]
        merge_val(ws, f'{c0}2:{c1}2', lab, F_DLABEL, FILL_CARD, Alignment(horizontal='left', vertical='bottom', indent=1))
        merge_val(ws, f'{c0}3:{c1}3', data[key], F_DV[key], FILL_CARD, Alignment(horizontal='center', vertical='center'),
                  '#,##0.00')
    m0, m1 = spans['chart']
    for i, (key, lab) in enumerate(chart_labels):
        rr = 5 + i
        c = ws[f'{m0}{rr}']
        c.value, c.font, c.alignment = lab, F_DSMALL, A_R
        nxt = letter(col(m0) + 1)
        merge_val(ws, f'{nxt}{rr}:{m1}{rr}', f'={spans[key][0]}3', F_DSMALL, None, Alignment(horizontal='left', vertical='center'),
                  '#,##0.00')
    databar(ws, f'{letter(col(m0) + 1)}5:{letter(col(m0) + 1)}7')
    for key, txt in (('label', unit_label), ('dlabel', '日期查询'), ('to', '至')):
        c0, c1 = flt[key]
        merge_val(ws, f'{c0}5:{c1}5' if c0 != c1 else f'{c0}5', txt, F_DLABEL, FILL_LBL, A_C, border=BOX)
    for key in ('unit', 'd1', 'd2'):
        c0, c1 = flt[key]
        merge_val(ws, f'{c0}5:{c1}5' if c0 != c1 else f'{c0}5', None, Font(name=FONT, size=11), FILL_SEL, A_C,
                  DATE if key != 'unit' else None, border=BOX)
    for key, lab in zip(('tot', 'paid', 'open'), flabels):
        c0, c1 = spans['f' + key]
        merge_val(ws, f'{c0}6:{c1}6' if c0 != c1 else f'{c0}6', lab, Font(name=FONT, size=10, color='FF595959'), FILL_CARD2[key], A_C)
        merge_val(ws, f'{c0}7:{c1}7' if c0 != c1 else f'{c0}7', data['f' + key], F_DV2[key], FILL_CARD2[key], A_C, YUAN)


def _side_note(ws, rng_, text, size=9, color='FF7F7F7F', bold=False):
    a = rng_.split(':')[0]
    c = ws[a]
    c.value = text
    c.font = Font(name=FONT, size=size, color=color, bold=bold)
    c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.merge_cells(rng_)


# ===================================================================================== 采购录入
def build_gj(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '采购（厂家发到商业的货；来票日期＝发货日期）', 'A', 'M')
    heads_spec(ws, GJ_HR, GJc, GJ_SPEC, height=44)
    H, C = GJH, GJc
    r1 = PHYS[GJ]
    inputs(ws, C, ['date', 'idate', 'biz', 'prod', 'qty', 'disc', 'invst', 'st'], GJ_R0, r1, dict(date=DATE, idate=DATE, disc=MONEY0))
    for k in GJH_KEYS:
        head(ws, GJ_HR, H[k], k, helper=True)
    sp_sup = rng(SP, SPc['sup'], SP_R0, SP1)
    typed = [C[k] for k in ('date', 'idate', 'biz', 'prod', 'qty', 'disc')]
    for r in rows(GJ):
        g = lambda k: f'{C[k]}{r}'
        h = lambda k: f'{H[k]}{r}'
        helper(ws, r, H['has'], flag_f(r, typed), '0')
        helper(ws, r, H['du'], f'=IF({h("has")}=0,0,{dday(g("date"))})', '0')
        helper(ws, r, H['idu'], f'=IF({h("has")}=0,0,{dday(g("idate"))})', '0')
        helper(ws, r, H['brow'], f'=IF({h("has")}=0,0,{idx(g("biz"), SY_N)})', '0')
        helper(ws, r, H['prow'], f'=IF({h("has")}=0,0,{idx(g("prod"), SP_N)})', '0')
        dflt(ws, r, C['sup'], f'=IF({h("prow")}<=0,"",INDEX({sp_sup},{h("prow")})&"")')
        dflt(ws, r, C['price'], f'=IF({tx(g("prod"))}="","",IFERROR({price_expr("cost", g("prod"), g("date"))},""))', PRICE)
        auto(ws, r, C['amt'], f'=IF(OR(NOT(ISNUMBER({g("qty")})),NOT(ISNUMBER({g("price")}))),"",ROUND({g("qty")}*{g("price")},2))',
             MONEY0)
        sup_above = above(GJ, C['sup'], r)
        terms_above = above(GJ, C['terms'], r)
        dflt(ws, r, C['terms'], (f'=IF({tx(g("sup"))}="","",IFERROR(LOOKUP(2,1/((TRIM({sup_above}&"")={tx(g("sup"))})*'
                                 f'({terms_above}<>"")),{terms_above}),""))'))
        dflt(ws, r, C['invamt'], f'=IF(NOT(ISNUMBER({g("amt")})),"",{g("amt")}-N({g("disc")}))', MONEY0)
        helper(ws, r, H['ok'], f'=IF(AND({h("du")}>=录_开账日,{h("du")}>0,{tx(g("sup"))}<>"",ISNUMBER({g("amt")})),1,0)', '0')
        helper(ws, r, H['ibpk'], (f'=IF(AND({h("brow")}>0,{h("prow")}>0,ISNUMBER({g("qty")}),{h("idu")}>=录_开账日),'
                                  f'{h("brow")}*1000+{h("prow")},0)'), '0')
    hide(ws, H.values())
    R0 = GJ_R0
    hh = lambda k: f'${H[k]}{R0}'
    red_if(ws, C['date'], R0, r1, f'AND({hh("has")}=1,{hh("du")}=0)')
    red_if(ws, C['biz'], R0, r1, f'{hh("brow")}<0')
    red_if(ws, C['prod'], R0, r1, f'{hh("prow")}<0')
    orange_if(ws, C['idate'], R0, r1, f'AND({hh("has")}=1,{hh("idu")}=0,{hh("du")}>0)')
    status_cf(ws, C['st'], R0, r1)
    grey_row(ws, 'A', 'M', R0, r1, f'AND({hh("has")}=1,{hh("du")}>0,{hh("du")}<录_开账日)')
    dv(ws, '=L_商业', f'{C["biz"]}{R0}:{C["biz"]}{r1}')
    dv(ws, '=L_商品', f'{C["prod"]}{R0}:{C["prod"]}{r1}')
    dv(ws, ','.join(GJ_TERMS), f'{C["terms"]}{R0}:{C["terms"]}{r1}')
    dv(ws, ','.join(ST_NAMES), f'{C["st"]}{R0}:{C["st"]}{r1}')
    # dashboard: 采购净额 (金额－折算) and what is marked 已付清
    W = lambda k: whole(GJ, C[k])
    ok = whole(GJ, H['ok'])
    du = whole(GJ, H['du'])
    unit, d1, d2 = 'E5', 'H5', 'K5'
    rngd = f'{du},">="&IF(ISNUMBER({d1}),INT({d1}),0),{du},"<="&IF(ISNUMBER({d2}),INT({d2}),3E+5)'
    sup = f'{W("sup")},IF({tx(unit)}="","<>",{esc(tx(unit))})'
    net = lambda more='': f'(SUMIFS({W("amt")},{ok},1{more})-SUMIFS({W("disc")},{ok},1{more}))'
    paid = ',' + f'{W("st")},"已付清"'
    data = dict(tot=f'={net()}', paid=f'={net(paid)}',
                ftot=f'={net("," + sup + "," + rngd)}', fpaid=f'={net("," + sup + "," + rngd + paid)}')
    spans = dict(band=('A', 'M'), title=('A', 'C'), tot=('D', 'D'), paid=('E', 'F'), open=('G', 'J'), chart=('A', 'C'),
                 ftot=('D', 'D'), fpaid=('E', 'F'), fopen=('G', 'J'))
    data['open'] = f'={spans["tot"][0]}3-{spans["paid"][0]}3'
    data['fopen'] = f'={spans["ftot"][0]}7-{spans["fpaid"][0]}7'
    flt = dict(label=('D', 'D'), unit=('E', 'F'), dlabel=('G', 'G'), d1=('H', 'I'), to=('J', 'J'), d2=('K', 'K'))
    _dash(ws, '采购付款跟踪看板', spans, flt, data, '供应商名称', ('采购净额', '已付金额', '未付金额'),
          ('采购净额', '已付金额', '未付金额'), (('open', '未付金额'), ('paid', '已付金额'), ('tot', '采购净额')))
    _side_note(ws, 'L2:M3', '采购净额＝金额－折算；已付＝核销状态标“已付清”的（部分清、空着都算没付清）。')
    _side_note(ws, 'L5:M7', '按供应商名称和发货日期查；空着＝全部。')
    widths(ws, {'A': 12, 'B': 12, 'C': 13, 'D': 26, 'E': 22, 'F': 8, 'G': 10, 'H': 12, 'I': 10, 'J': 10, 'K': 12, 'L': 14, 'M': 16,
                'N': 2})
    ws.freeze_panes = f'A{GJ_R0}'
    print_to_last(ws, GJ, [C['date'], C['prod'], C['qty']], H['has'], 'M', GJ_HR)


# ===================================================================================== 销售录入
def build_xs(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '销售（直营KA、代理、业务员）', 'A', 'R')
    heads_spec(ws, XS_HR, XSc, XS_SPEC, height=44)
    H, C = XSH, XSc
    r1 = PHYS[XS]
    inputs(ws, C, ['date', 'cus', 'prod', 'qty', 'inv', 'exp', 'st'], XS_R0, r1, dict(date=DATE, exp=MONEY0))
    for k in XSH_KEYS:
        head(ws, XS_HR, H[k], k, helper=True)
    K = lambda c_: rng(KH, KHc[c_], KH_R0, KH1)
    JS = lambda c_: rng(KH, JSc[c_], JS_R0, JS1)
    sy = lambda c_: rng(SY, SYc[c_], SY_R0, SY1)
    sy_st, sy_in = rng(SY, SYH['st'], SY_R0, SY1), rng(SY, SYH['insc'], SY_R0, SY1)
    ry_rt, ry_fa = rng(RY, RYH['rt'], RY_R0, RY1), rng(RY, RYH['fa'], RY_R0, RY1)
    js_fast = rng(KH, JSH['fast'], JS_R0, JS1)
    typed = [C[k] for k in ('date', 'cus', 'prod', 'qty')]
    for r in rows(XS):
        x = lambda k: f'{C[k]}{r}'
        h = lambda k: f'{H[k]}{r}'
        helper(ws, r, H['has'], flag_f(r, typed), '0')
        helper(ws, r, H['du'], f'=IF({h("has")}=0,0,{dday(x("date"))})', '0')
        helper(ws, r, H['krow'], f'=IF({h("has")}=0,0,{idx(x("cus"), KH_N, "0")})', '0')
        helper(ws, r, H['prow'], f'=IF({h("has")}=0,0,{idx(x("prod"), SP_N)})', '0')
        dflt(ws, r, C['biz'], f'=IF({h("krow")}=0,"",INDEX({K("biz")},{h("krow")})&"")')
        dflt(ws, r, C['sp'], f'=IF({h("krow")}=0,"",INDEX({K("sp")},{h("krow")})&"")')
        helper(ws, r, H['prw'], f'=IF({h("has")}=0,0,{idx(x("sp"), RY_N, "0")})', '0')
        helper(ws, r, H['rt'], f'=IF({h("prw")}=0,0,INDEX({ry_rt},{h("prw")}))', '0')
        helper(ws, r, H['fa'], f'=IF({h("prw")}=0,0,INDEX({ry_fa},{h("prw")}))', '0')
        helper(ws, r, H['brow'], f'=IF({h("has")}=0,0,{idx(x("biz"), SY_N)})', '0')
        helper(ws, r, H['bt'], f'=IF({h("brow")}<=0,0,INDEX({sy_st},{h("brow")}))', '0')
        helper(ws, r, H['insc'], f'=IF({h("brow")}<=0,0,INDEX({sy_in},{h("brow")}))', '0')
        dflt(ws, r, C['price'], f'=IF({tx(x("prod"))}="","",IFERROR({price_expr("gh", x("prod"), x("date"))},""))', PRICE)
        auto(ws, r, C['amt'], f'=IF(OR(NOT(ISNUMBER({x("qty")})),NOT(ISNUMBER({x("price")}))),"",ROUND({x("qty")}*{x("price")},2))',
             MONEY0)
        dflt(ws, r, C['settle'], f'=IF({h("krow")}=0,"",INDEX({K("settle")},{h("krow")})&"")')
        jsr = f'IFERROR(MATCH({esc(tx(x("settle")))},{JS("name")},0),0)'
        days = (f'IF(AND({h("krow")}>0,ISNUMBER(INDEX({K("days")},MAX(1,{h("krow")})))),INDEX({K("days")},{h("krow")}),'
                f'IF({jsr}>0,IF(ISNUMBER(INDEX({JS("days")},MAX(1,{jsr}))),INDEX({JS("days")},MAX(1,{jsr})),""),""))')
        dflt(ws, r, C['days'], f'=IF({tx(x("cus"))}="","",{days})', '0')
        dflt(ws, r, C['invamt'], f'=IF(AND({tx(x("inv"))}="是",ISNUMBER({x("amt")})),{x("amt")},"")', MONEY0)
        # 底价 only for 业务员 (直营、代理、公司 have none)
        dflt(ws, r, C['dj'], f'=IF(OR({h("rt")}<>1,{tx(x("prod"))}=""),"",IFERROR({price_expr("dj", x("prod"), x("date"))},""))', PRICE)
        auto(ws, r, C['djamt'], f'=IF(OR(NOT(ISNUMBER({x("qty")})),NOT(ISNUMBER({x("dj")}))),"",ROUND({x("qty")}*{x("dj")},2))', MONEY0)
        # 3.5点／16.5点: 业务员 who gets 高开返点 (发), 出库商业 in the scope: (单价－底价)×数量×商业登记 M／N (单价 below 底价: 0)
        app = (f'AND({h("rt")}=1,{h("fa")}=1,{h("insc")}=1,ISNUMBER({x("amt")}),ISNUMBER({x("dj")}),N({x("qty")})<>0)')
        unit_gk = f'MAX(0,{x("amt")}/{x("qty")}-{x("dj")})*{x("qty")}'
        rate_no = pct(f'INDEX({sy("s_noinv")},{h("brow")})')
        rate_inv = pct(f'INDEX({sy("s_inv")},{h("brow")})')
        dflt(ws, r, C['p35'], f'=IF(NOT({app}),"",IF({tx(x("inv"))}="是","",ROUND({unit_gk}*{rate_no},2)))', MONEYB)
        dflt(ws, r, C['p165'], f'=IF(NOT({app}),"",IF({tx(x("inv"))}="是",ROUND({unit_gk}*{rate_inv},2),""))', MONEYB)
        helper(ws, r, H['ok'], (f'=IF(AND({h("du")}>=录_开账日,{h("du")}>0,{tx(x("cus"))}<>"",{h("prow")}>0,{h("brow")}>0,'
                                f'ISNUMBER({x("qty")}),ISNUMBER({x("amt")})),1,0)'), '0')
        helper(ws, r, H['bpk'], f'=IF({h("ok")}=1,{h("brow")}*1000+{h("prow")},0)', '0')
        helper(ws, r, H['fast'], f'=IF({h("ok")}=0,0,IF({jsr}=0,0,INDEX({js_fast},MAX(1,{jsr}))))', '0')
        # the small codes packed into two numbers: the report book reads them with two lookups (layout89 PK)
        helper(ws, r, H['pk1'], (f'=IF({h("has")}=0,0,{h("krow")}+{PK["k1"]}*({h("prow")}+1)+{PK["k2"]}*{h("prw")}'
                                 f'+{PK["du"]}*{h("du")})'), '0')
        stc = f'IF({tx(x("st"))}="",0,IFERROR(MATCH({tx(x("st"))},{{"已付清","部分清","未付清"}},0),4))'
        invc = f'IF({tx(x("inv"))}="",0,IF({tx(x("inv"))}="是",1,IF({tx(x("inv"))}="否",2,3)))'
        setc = f'IF({tx(x("settle"))}="",0,IF({jsr}>0,{jsr},{PK["settle_bad"]}))'
        helper(ws, r, H['pk2'], (f'=IF({h("has")}=0,0,{h("rt")}+4*{h("fa")}+16*({h("brow")}+1)+512*{h("bt")}+2048*{h("insc")}'
                                 f'+4096*{h("ok")}+8192*{h("fast")}+{PK["st"]}*{stc}+{PK["inv"]}*{invc}+{PK["settle"]}*{setc})'), '0')
    hide(ws, H.values())
    R0 = XS_R0
    hh = lambda k: f'${H[k]}{R0}'
    red_if(ws, C['date'], R0, r1, f'AND({hh("has")}=1,{hh("du")}=0)')
    red_if(ws, C['biz'], R0, r1, f'AND({hh("has")}=1,{hh("brow")}<=0)')
    red_if(ws, C['prod'], R0, r1, f'{hh("prow")}<0')
    orange_if(ws, C['cus'], R0, r1, f'AND({tx("$" + C["cus"] + str(R0))}<>"",{hh("krow")}=0)')
    orange_if(ws, C['sp'], R0, r1, f'AND({tx("$" + C["sp"] + str(R0))}<>"",{hh("prw")}=0)')
    orange_if(ws, C['settle'], R0, r1, f'AND({tx("$" + C["settle"] + str(R0))}<>"",ISNA(MATCH({tx("$" + C["settle"] + str(R0))},{JS_N},0)))')
    orange_if(ws, C['inv'], R0, r1, f'AND({hh("rt")}=1,{hh("fa")}=1,{hh("insc")}=1,{tx("$" + C["inv"] + str(R0))}="",{hh("ok")}=1)')
    status_cf(ws, C['st'], R0, r1)
    grey_row(ws, 'A', 'R', R0, r1, f'AND({hh("has")}=1,{hh("du")}>0,{hh("du")}<录_开账日)')
    dv(ws, '=L_商业', f'{C["biz"]}{R0}:{C["biz"]}{r1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{r1}')
    dv(ws, '=L_人员', f'{C["sp"]}{R0}:{C["sp"]}{r1}')
    dv(ws, '=L_商品', f'{C["prod"]}{R0}:{C["prod"]}{r1}')
    dv(ws, '=L_结算', f'{C["settle"]}{R0}:{C["settle"]}{r1}')
    dv(ws, '是,否', f'{C["inv"]}{R0}:{C["inv"]}{r1}')
    dv(ws, ','.join(ST_NAMES), f'{C["st"]}{R0}:{C["st"]}{r1}')
    # dashboard: 供货价的销售额 (金额) — 本年、本月、今日; the query: one customer and dates, by 核销状态
    A_, D_, OK_, C_, S_ = (whole(XS, C['amt']), whole(XS, H['du']), whole(XS, H['ok']), whole(XS, C['cus']), whole(XS, C['st']))
    today = '录_今日'
    yr0 = f'DATE(YEAR({today}),1,1)'
    mo0 = f'DATE(YEAR({today}),MONTH({today}),1)'
    unit, d1, d2 = 'E5', 'I5', 'L5'
    dr = f'{D_},">="&IF(ISNUMBER({d1}),INT({d1}),0),{D_},"<="&IF(ISNUMBER({d2}),INT({d2}),3E+5)'
    cu = f'{C_},IF({tx(unit)}="","<>",{esc(tx(unit))})'
    f_all = f'SUMIFS({A_},{OK_},1,{cu},{dr})'
    data = dict(tot=f'=SUMIFS({A_},{OK_},1,{D_},">="&{yr0},{D_},"<="&{today})',
                paid=f'=SUMIFS({A_},{OK_},1,{D_},">="&{mo0},{D_},"<="&{today})',
                open=f'=SUMIFS({A_},{OK_},1,{D_},{today})',
                ftot=f'={f_all}', fpaid=f'=SUMIFS({A_},{OK_},1,{cu},{dr},{S_},"已付清")')
    spans = dict(band=('A', 'R'), title=('A', 'C'), tot=('E', 'G'), paid=('H', 'K'), open=('L', 'N'), chart=('A', 'C'),
                 ftot=('E', 'G'), fpaid=('H', 'K'), fopen=('L', 'N'))
    data['fopen'] = f'={spans["ftot"][0]}7-{spans["fpaid"][0]}7'
    flt = dict(label=('D', 'D'), unit=('E', 'G'), dlabel=('H', 'H'), d1=('I', 'J'), to=('K', 'K'), d2=('L', 'L'))
    _dash(ws, '销售看板（供货价）', spans, flt, data, '客户名称',
          ('总销售额（本年）', '本月销售额', '今日销售额'), ('销售额', '已付清', '未付清'),
          (('open', '今日'), ('paid', '本月'), ('tot', '本年')))
    c = ws['O2']
    c.value = '="按供货价（金额）统计，和底价无关。今日＝"&TEXT(录_今日,"yyyy-mm-dd")&"（基础资料可以改）"'
    c.font = Font(name=FONT, size=10, bold=True, color='FFFFC000')
    c.alignment = Alignment(wrap_text=True, vertical='center')
    ws.merge_cells('O2:R3')
    _side_note(ws, 'O5:R7', '下面按客户名称和日期查（空着＝全部）：销售额、已付清、未付清（按核销状态；部分清、空着都算未付清）。')
    widths(ws, {'A': 12, 'B': 13, 'C': 30, 'D': 11, 'E': 22, 'F': 8, 'G': 9, 'H': 12, 'I': 10, 'J': 8, 'K': 8, 'L': 11, 'M': 8,
                'N': 9, 'O': 11, 'P': 11, 'Q': 11, 'R': 14, 'S': 2})
    ws.freeze_panes = f'A{XS_R0}'
    print_to_last(ws, XS, [C['date'], C['cus'], C['prod'], C['qty']], H['has'], 'R', XS_HR)


# ===================================================================================== 实时自动库存
def build_kc(ws, P):
    ws.sheet_properties.tabColor = TAB_GREEN
    gq, gk = whole(GJ, GJc['qty']), whole(GJ, GJH['ibpk'])
    sq, sk = whole(XS, XSc['qty']), whole(XS, XSH['bpk'])
    for b in range(1, N_KCB + 1):
        C = kc_cols(b)
        c0, c9 = C['no'], C['count']
        hdr = f'{C["biz"]}{KC_HR}'
        for k, h in KC_SPEC:
            head(ws, KC_HR, C[k], h)
        ws.row_dimensions[KC_HR].height = 46
        inp(ws, KC_HR, C['biz'])           # the block's 商业 (her header cell)
        ws[hdr].value = None
        ws[hdr].font = Font(name=FONT, size=10, bold=True, color='FF1F3864')
        mid = letter(col(c0) + 5)
        ws.merge_cells(f'{c0}1:{mid}1')
        t = ws[f'{c0}1']
        t.value = f'=IF({tx(hdr)}="","（第{b}块：在{hdr}填商业）",{tx(hdr)}&" 实时库存")'
        t.font, t.fill, t.alignment = F_TITLE, FILL_TITLE, A_VC
        for r in range(KC_R0, KC1 + 1):
            p = f'{C["prod"]}{r}'
            for k in ('no', 'biz', 'prod', 'q0', 'safe', 'count'):
                inp(ws, r, C[k], None, QTY0 if k in ('q0', 'safe') else None)
            ws[f'{C["count"]}{r}'].alignment = A_WRAP
            bz = f'IF({tx(C["biz"] + str(r))}="",{tx(hdr)},{tx(C["biz"] + str(r))})'
            key = f'IFERROR(MATCH({esc(bz)},{SY_N},0)*1000+MATCH({esc(tx(p))},{SP_N},0),-1)'   # not found: matches no row
            auto(ws, r, C['qin'], f'=IF({tx(p)}="","",SUMIF({gk},{key},{gq})-SUMIFS({sq},{sk},{key},{sq},"<0"))', QTY0)
            auto(ws, r, C['qout'], f'=IF({tx(p)}="","",SUMIFS({sq},{sk},{key},{sq},">0"))', QTY0)
            auto(ws, r, C['qc'], f'=IF({tx(p)}="","",N({C["q0"]}{r})+{C["qin"]}{r}-{C["qout"]}{r})', QTY0)
            auto(ws, r, C['remind'], (f'=IF({tx(p)}="","",IF({C["qc"]}{r}<0,"负库存",IF(AND(ISNUMBER({C["safe"]}{r}),'
                                      f'{C["qc"]}{r}<{C["safe"]}{r}),"低于安全库存","")))'))
        ws.conditional_formatting.add(f'{C["remind"]}{KC_R0}:{C["remind"]}{KC1}',
                                      FormulaRule(formula=[f'{C["remind"]}{KC_R0}<>""'], fill=BAD_FILL,
                                                  font=Font(color='FFC00000', bold=True)))
        ws.conditional_formatting.add(f'{C["qc"]}{KC_R0}:{C["qc"]}{KC1}',
                                      FormulaRule(formula=[f'{C["remind"]}{KC_R0}<>""'], font=Font(color='FFC00000', bold=True)))
        # check: the 商业's whole 入库／销售 against the rows listed here
        bk = f'IFERROR(MATCH({esc(tx(hdr))},{SY_N},0),0)'
        lo, hi = f'{bk}*1000', f'{bk}*1000+999'
        tin = (f'SUMIFS({gq},{gk},">"&{lo},{gk},"<="&{hi})-SUMIFS({sq},{sk},">"&{lo},{sk},"<="&{hi},{sq},"<0")')
        tout = f'SUMIFS({sq},{sk},">"&{lo},{sk},"<="&{hi},{sq},">0")'
        lin = f'SUM({C["qin"]}{KC_R0}:{C["qin"]}{KC1})'
        lout = f'SUM({C["qout"]}{KC_R0}:{C["qout"]}{KC1})'
        low = f'COUNTIF({C["remind"]}{KC_R0}:{C["remind"]}{KC1},"?*")'
        chk = letter(col(c0) + 6)
        ws.merge_cells(f'{chk}1:{c9}1')
        t = ws[f'{chk}1']
        n2 = lambda x: f'IF(ROUND({x},2)=INT(ROUND({x},2)),TEXT({x},"0"),TEXT({x},"0.##"))'    # TEXT(100,"0.##") is "100." in Excel
        t.value = (f'=IF({tx(hdr)}="","",IF({low}>0,{low}&" 个要补货","库存都够")&IF(ABS({tin}-{lin})+ABS({tout}-{lout})>0.0001,'
                   f'"；有商品没列在下面（入库差 "&{n2(tin + "-" + lin)}&"，销售差 "&{n2(tout + "-" + lout)}&"）",""))')
        t.font = Font(name=FONT, size=10, bold=True, color='FFC00000')
        t.alignment = A_WRAP
        t.fill = fill('FFFFF2CC')
        w = {'no': 5, 'biz': 13, 'prod': 22, 'q0': 9, 'qin': 10, 'qout': 9, 'qc': 9, 'safe': 8, 'remind': 12, 'count': 12}
        for k, v in w.items():
            ws.column_dimensions[C[k]].width = v
        ws.column_dimensions[letter(col(c9) + 1)].width = 2
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = f'A{KC_R0}'


# ===================================================================================== 直营红包费用、后勤工资费用、往来调整
def build_hb(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '直营连锁红包（每月连锁店员晒单、分享）', 'A', 'I')
    heads_spec(ws, HB_HR, HBc, HB_SPEC, height=34)
    r1 = PHYS[HB]
    inputs(ws, HBc, ['month', 'cus', 'prod', 'unit', 'policy', 'note'], HB_R0, r1, dict(unit=PRICE))
    for k, t in (('has', 'has'), ('lo', '月初'), ('hi', '月末')):
        head(ws, HB_HR, HBH[k], t, helper=True)
    S = lambda c_: whole(XS, XSc[c_])
    sok = whole(XS, XSH['ok'])
    sdu = whole(XS, XSH['du'])
    typed = [HBc[k] for k in ('month', 'cus', 'prod', 'unit')]
    for r in rows(HB):
        b = lambda k: f'{HBc[k]}{r}'
        m = f'{HBH["lo"]}{r}'
        helper(ws, r, HBH['has'], flag_f(r, typed), '0')
        helper(ws, r, HBH['lo'], f'=IF({HBH["has"]}{r}=0,0,{month_in(b("month"))})', DATE)
        helper(ws, r, HBH['hi'], f'=IF({m}=0,0,EOMONTH({m},0))', DATE)
        prod = f'IF({tx(b("prod"))}="","<>",{esc(tx(b("prod")))})'
        dflt(ws, r, HBc['qty'], (f'=IF(OR({tx(b("cus"))}="",{m}=0),"",SUMIFS({S("qty")},{S("cus")},{esc(tx(b("cus")))},{S("prod")},{prod},'
                                 f'{sok},1,{sdu},">="&{m},{sdu},"<="&{HBH["hi"]}{r}))'), QTY0)
        dflt(ws, r, HBc['amt'], f'=IF(AND(ISNUMBER({b("qty")}),ISNUMBER({b("unit")})),ROUND({b("qty")}*{b("unit")},2),"")', MONEY0)
        ws[b('policy')].alignment = A_WRAP
    hide(ws, HBH.values())
    dv(ws, '=L_客户', f'{HBc["cus"]}{HB_R0}:{HBc["cus"]}{r1}')
    dv(ws, '=L_商品', f'{HBc["prod"]}{HB_R0}:{HBc["prod"]}{r1}')
    red_if(ws, HBc['month'], HB_R0, r1, f'AND(${HBH["has"]}{HB_R0}=1,${HBH["lo"]}{HB_R0}=0)')
    widths(ws, {'A': 10, 'B': 30, 'C': 22, 'D': 10, 'E': 10, 'F': 12, 'G': 4, 'H': 40, 'I': 24, 'J': 2})
    ws.freeze_panes = f'A{HB_R0}'
    print_to_last(ws, HB, [HBc['month'], HBc['cus']], HBH['has'], 'I', HB_HR)


def build_gz(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '后勤工资（一人一月一行）', 'A', 'M')
    heads_spec(ws, GZ_HR, GZc, GZ_SPEC, height=34)
    r1 = PHYS[GZ]
    inputs(ws, GZc, ['month', 'name', 'bonus', 'travel', 'oded'], GZ_R0, r1, dict(bonus=MONEY0, travel=MONEY0, oded=MONEY0))
    head(ws, GZ_HR, GZH['has'], 'has', helper=True)
    n = GZc['name']
    for r in rows(GZ):
        g = lambda k: f'{GZc[k]}{r}'
        helper(ws, r, GZH['has'], flag_f(r, [GZc['month'], GZc['name']]), '0')
        na = above(GZ, n, r)
        pr = f'IFERROR(LOOKUP(2,1/(TRIM({na}&"")={tx(g("name"))}),ROW({na})),0)'
        for k in GZ_CARRY:
            src = f'INDEX(${GZc[k]}:${GZc[k]},{pr})'
            if k == 'post':
                f = f'=IF(OR({tx(g("name"))}="",{pr}=0),"",{src}&"")'
            else:
                f = f'=IF(OR({tx(g("name"))}="",{pr}=0),"",IF({src}&""="","",{src}))'
            dflt(ws, r, GZc[k], f, None if k == 'post' else MONEY0)
        parts = '+'.join(f'N({g(k)})' for k in ('base', 'sen', 'bonus', 'travel'))
        minus = '-'.join(f'N({g(k)})' for k in ('ins1', 'ins2', 'ins3', 'ins4', 'oded'))
        auto(ws, r, GZc['pay'], f'=IF({tx(g("name"))}="","",{parts}-{minus})', MONEY0)
    hide(ws, [GZH['has']])
    dv(ws, '=L_人员', f'{GZc["name"]}{GZ_R0}:{GZc["name"]}{r1}')
    widths(ws, {'A': 10, 'B': 10, 'C': 10, 'D': 10, 'E': 10, 'F': 12, 'G': 10, 'H': 10, 'I': 10, 'J': 11, 'K': 12, 'L': 10, 'M': 12})
    ws.freeze_panes = f'A{GZ_R0}'
    c = ws.cell(1, 16, '岗位、基本工资、工龄工资、养老、医疗、失业、大额医疗（淡绿）＝这个人上一行的，可以改。实发＝基本＋工龄＋奖金＋出差－个人社保－其他扣款。'
                       '发工资在资金录入记“发工资”（对象填他）。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.column_dimensions['P'].width = 40
    print_to_last(ws, GZ, [GZc['month'], GZc['name']], GZH['has'], 'M', GZ_HR)


def build_tz(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '往来调整（不经过账户的）', 'A', 'E')
    note(ws, '客户折让（票折、让价：减收入）；坏账核销（记坏账损失）；业务员扣款／补发（少发／多发他的高开）；商业费用调整（商业实际收的跟测算的差额，'
             '正数＝多收）；厂家返利（厂家欠我们的返利，记营业返利）。金额填正数。应收、应付按核销状态：折让、核销的单子在销售录入标“已付清”。',
         'E', height=46)
    heads_spec(ws, TZ_HR, TZc, TZ_SPEC, height=30)
    r1 = PHYS[TZ]
    inputs(ws, TZc, [k for k, _ in TZ_SPEC], TZ_R0, r1, dict(date=DATE, amt=MONEY0))
    head(ws, TZ_HR, TZH['has'], 'has', helper=True)
    head(ws, TZ_HR, TZH['nk'], '对象键', helper=True)
    for r in rows(TZ):
        helper(ws, r, TZH['has'], flag_f(r, [TZc[k] for k in ('date', 'obj', 'atype', 'amt')]), '0')
        helper(ws, r, TZH['nk'], f'={nk(TZc["obj"] + str(r))}')
    hide(ws, [TZH['has'], TZH['nk']])
    dv(ws, ','.join(TZ_TYPES), f'{TZc["atype"]}{TZ_R0}:{TZc["atype"]}{r1}')
    widths(ws, {'A': 12, 'B': 30, 'C': 12, 'D': 12, 'E': 50, 'F': 2})
    ws.freeze_panes = f'A{TZ_R0}'
    print_to_last(ws, TZ, [TZc['date'], TZc['obj']], TZH['has'], 'E', TZ_HR)
