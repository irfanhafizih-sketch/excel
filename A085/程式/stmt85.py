"""A085 report book: 完工结算单, 项目成本明细, 往来对账单.
完工结算单: pick a project; 合同造价、设计费、每一笔增减项、结算总额，开账前已收、每一笔收款、已收合计、尾款（大写），签字栏 — to
            print for the customer.
项目成本明细: pick a project (空＝完工结算单那个); every 材料采购、项目工费、供应商扣款（冲减成本）、项目费用、提成 line with
            subtotals, 成本合计, 应收总额, 毛利, 毛利率 — the internal 损益 of one project.
往来对账单: pick a 材料商／项目经理／单位 and the dates; 采购、工费、扣款、付款、质保金、其他往来 in date order with the running
            应付余额, 本期合计 and signature lines.
Only the rows used are printed (the print area ends at a row worked out by a formula)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from rbase85 import *
from ledger85 import DZ_OFF, u_moves, ap_delta

F_BIG_TITLE = Font(name=FONT, size=16, bold=True)
A_CENTER = Alignment(horizontal='center', vertical='center')
A_RIGHT = Alignment(horizontal='right', vertical='center')


def boxes_row(ws, boxes, r0=8):
    for label, f, a, b, fm in boxes:
        for cc in range(CI(a), CI(b) + 1):
            head(ws, r0, cc, None)
            total(ws, r0 + 1, cc, None, fm)
        head(ws, r0, a, label)
        c_ = total(ws, r0 + 1, a, '=' + f, fm)
        c_.alignment = Alignment(horizontal='center', vertical='center', shrink_to_fit=True)
        if a != b:
            ws.merge_cells(f'{a}{r0}:{b}{r0}')
            ws.merge_cells(f'{a}{r0 + 1}:{b}{r0 + 1}')
    ws.row_dimensions[r0].height = 30
    ws.row_dimensions[r0 + 1].height = 22


def print_setup(ws, title_rows, portrait=False):
    ws.print_title_rows = title_rows
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def seg_items(prefix, segs):
    """cumulative row counts of the segments: {prefix}T1 = rows of segment 1, T2 = T1 + rows of segment 2, …"""
    out = []
    for n_, (name, cnt) in enumerate(segs, start=1):
        prev = '0' if n_ == 1 else f'{prefix}T{n_ - 1}'
        out.append((f'{prefix}T{n_}', f'={prev}+{cnt}', INT))
    return out


def seg_rows(ws, prefix, segs, keys, line0, hcs, cells, fmts, line_segs, total_segs, last):
    """write the hidden seg / k / key columns and the visible cells of a segmented statement.
    keys: segment name -> named range of sort keys (SMALL(range, k)); cells: column -> [(segment name, expression)],
    expressions may use {k}, {key}. Returns the last row."""
    SEG = {name: n_ for n_, (name, _) in enumerate(segs, start=1)}
    nseg = len(segs)
    maxrows = 0
    for name, cnt in segs:
        maxrows += int(cnt.split('MIN(')[-1].split(',')[-1].rstrip(')')) if 'MIN(' in cnt else 1
    end = line0 + maxrows - 1
    tl = ','.join(f'{prefix}T{n_}' for n_ in range(1, nseg))
    sg_c, k_c, key_c = hcs
    for x_ in range(1, maxrows + 1):
        x = line0 + x_ - 1
        sg, kk, key = (f'${h}{x}' for h in hcs)
        nested = '0'
        for n_ in range(nseg, 0, -1):
            nested = f'IF({x_}<={prefix}T{n_},{n_},{nested})'
        helper(ws, x, sg_c, f'={nested}', INT)
        helper(ws, x, k_c, f'=IF({sg}=0,0,{x_}-CHOOSE({sg},0,{tl}))', INT)
        kf = '0'
        for name, rng in reversed(list(keys.items())):
            kf = f'IF({sg}={SEG[name]},SMALL({rng},{kk}),{kf})'
        helper(ws, x, key_c, f'={kf}', '0')
        for colx, pairs in cells.items():
            f = '""'
            for s_, e in reversed(pairs):
                f = f'IF({sg}={SEG[s_]},{e.replace("{k}", kk).replace("{key}", key)},{f})'
            c_ = ws.cell(x, CI(colx), '=' + f)
            c_.font = F_PLAIN
            if colx in fmts:
                c_.number_format = fmts[colx]
            if colx in ('C', 'D', 'F', 'G', 'K'):
                c_.alignment = A_WRAP
    rng = f'A{line0}:{last}{end}'
    line = ','.join(f'${sg_c}{line0}={SEG[s]}' for s in line_segs)
    tot = ','.join(f'${sg_c}{line0}={SEG[s]}' for s in total_segs)
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'OR({line})'], border=BORDER))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'OR({tot})'], border=BORDER, fill=FILL_TOTAL, font=Font(bold=True)))
    return end, SEG


def selector(ws, label, cell_range, dd, hint, last):
    plain(ws, 3, 'A', label).font = F_TOTAL
    a = cell_range.split(':')[0].rstrip('0123456789')
    ws.merge_cells(cell_range)
    inp(ws, 3, a)
    dv_list(ws, dd, f'{a}3')
    return a


def status_line(ws, last, f):
    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', f)
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    cf_remind(ws, 'A4', 'LEFT($A$4,2)="注意"')


# ===================================================================================== 完工结算单
NZX, NRC = 40, 60
JS_LINE0 = 14


def build_js(ws, r):
    sel = '选结算项目序'
    last = 'G'
    hcs = ['I', 'J', 'K']
    lab, valc = 'M', 'N'
    title(ws, '完工结算单（选项目，打印给客户核对、签字）', last)
    note(ws, '黄格选项目（下拉）：空着＝最近完工结算的那个项目。结算总额＝合同造价＋另收的设计费＋每一笔增减项（【增减项】表）；'
             '已收款＝开账前已收＋【资金台帐】这个项目的每一笔客户款（定金、首期款……，退款是负数）；尾款＝结算总额－已收合计。'
             '都是记到现在的。直接打印：只打第 5 行以下用到的行。要看这个项目的成本、毛利到【项目成本明细】。', last, height=48)
    a = selector(ws, '项目', 'B3:D3', '=xmd_list', None, last)
    ws.merge_cells(f'E3:{last}3')
    plain(ws, 3, 'E', '（空着＝最近完工结算的项目）').font = F_HELPER
    I = lambda k: f'INDEX({r.xm(k)},MAX(1,{sel}))'
    g = lambda body: f'=IF({sel}=0,0,{body})'
    segs = [('合同', '1'), ('设计费', 'IF(结设计费<>0,1,0)'), ('增减项', f'MIN(结增减项数,{NZX})'), ('结算总额', '1'), ('空1', '1'),
            ('开账前已收', 'IF(结开账前已收<>0,1,0)'), ('收款', f'MIN(结收款数,{NRC})'), ('已收合计', '1'), ('尾款', '1'), ('空2', '1'),
            ('签章', '1'), ('日期', '1')]
    items = [
        (sel, f'=IF({tr(f"${a}$3")}="",IF(MAX(xmd_sd)>0,MATCH(MAX(xmd_sd),xmd_sd,0),IFERROR(MATCH(1,xmd_kx,0),0)),'
              f'IFERROR(MATCH({esc(tr(f"${a}$3"))},xmd_name,0),0))', INT),
        ('结项目', f'=IF({sel}=0,"",INDEX(xmd_name,{sel}))', None),
        ('结客户', f'=IF({sel}=0,"",INDEX(xmd_cus,{sel}))', None),
        ('结造价', g(f'N({I("price")})'), MONEY),
        ('结设计费', g(f'N({I("dfee")})'), MONEY),
        ('结增减项', g(f'SUMIFS({r.zx("amt_u")},{r.zx("proj_i")},{sel})'), MONEY),
        ('结总额', '=ROUND(结造价+结设计费+结增减项,2)', MONEY),
        ('结开账前已收', g(f'N({I("rec0")})'), MONEY),
        ('结收款', g(f'SUMIFS({r.zj("gross")},{r.zj("proj_i")},{sel},{r.zj("kind")},{K["客户款"]})'), MONEY),
        ('结已收', '=ROUND(结开账前已收+结收款,2)', MONEY),
        ('结尾款', '=ROUND(结总额-结已收,2)', MONEY),
        ('结确认日', g(f'N({I("sd")})'), DATE),
        ('结增减项数', '=COUNT(jsd_A)', INT),
        ('结收款数', '=COUNT(jsd_B)', INT),
    ] + seg_items('结', segs)
    items.append(('结打印止', f'={JS_LINE0 - 1}+结T{len(segs)}', INT))
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS['js'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}
    status_line(ws, last, f'=IF({sel}=0,IF({tr(f"${a}$3")}="","（还没有项目：先在录入本【项目台账】加）","✘ 选的项目不在【项目台账】"),'
                          f'IF(OR(结增减项数>{NZX},结收款数>{NRC}),"⚠ 增减项、收款太多，只列前面的（合计、尾款是对的）",'
                          f'IF(结确认日=0,"注意：这个项目还没填完工日期（还在施工，先看）","")))')
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=公司名&"　工程结算单"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    ws.merge_cells('A6:D6')
    ws.cell(6, 1, f'="客户："&结客户&IF({I("tel")}&""="","","（"&{I("tel")}&"）")&"　　项目："&结项目').font = F_TOTAL
    ws.merge_cells(f'E6:{last}6')
    c_ = ws.cell(6, 5, f'=IF({I("no")}&""="","","合同编号："&{I("no")})')
    c_.font, c_.alignment = F_TOTAL, A_RIGHT
    ws.merge_cells(f'A7:{last}7')
    d = lambda k, lab_: f'IF(ISNUMBER({I(k)}),"{lab_}："&TEXT({I(k)},"yyyy年m月d日")&"　","")'
    ws.cell(7, 1, (f'={d("sign", "签单")}&{d("start", "开工")}&{d("done", "完工")}&{d("settle", "结算")}'
                   f'&IF({I("mode")}&""="","","装修方式："&{I("mode")}&"　")&IF({I("designer")}&""="","","设计师："&{I("designer")}&"　")'
                   f'&IF({I("pm")}&""="","","项目经理："&{I("pm")})')).font = F_PLAIN
    boxes_row(ws, [('合同造价', '结造价', 'A', 'B', MONEY), ('设计费', '结设计费', 'C', 'C', MONEY), ('增减项', '结增减项', 'D', 'D', MONEY),
                   ('结算总额', '结总额', 'E', 'E', MONEY), ('已收款', '结已收', 'F', 'F', MONEY), ('尾款（应收未收）', '结尾款', 'G', 'G', MONEY)])
    ws.merge_cells(f'A10:{last}10')
    ws.cell(10, 1, f'="尾款（大写）："&IF(结尾款<0,"（多收，应退）","")&{upper("结尾款")}').font = F_TOTAL
    ws.merge_cells(f'A11:{last}11')
    c_ = ws.cell(11, 1, '=结算说明&IF(联系人&电话="","","　联系人："&联系人&" "&电话)')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    ws.merge_cells(f'A12:{last}12')
    c_ = ws.cell(12, 1, '=IF(收款账户="","","收款账户："&收款账户)')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    ws.row_dimensions[11].height = 28
    heads(ws, 13, 'A', ['序号', '日期', '类别', '内容／摘要', '金额', '收款账户', '备注'], height=22)
    for c, w in zip('ABCDEFG', [5, 11, 10, 40, 14, 12, 26]):
        ws.column_dimensions[c].width = w
    zx, zj = r.zx, r.zj
    j = lambda: 'MOD({key},10000)'
    dt = 'INT({key}/10000)'
    zx_ = lambda k: f'INDEX({zx(k)},{j()})'
    zj_ = lambda k: f'INDEX({zj(k)},{j()})'
    cells = {
        'A': [('增减项', '{k}'), ('收款', '{k}')],
        'B': [('增减项', dt), ('收款', dt), ('签章', '"客户签字："'), ('日期', '"日期："')],
        'C': [('合同', '"合同造价"'), ('设计费', '"设计费"'), ('增减项', f'IF({zx_("amt_u")}<0,"减项","增项")'),
              ('开账前已收', '"开账前已收"'), ('收款', f'INDEX({r.lb("name")},{zj_("cat_i")})&""')],
        'D': [('合同', f'IF({I("mode")}&""="","",{I("mode")}&"　")&IF(N({I("area")})=0,"",TEXT({I("area")},"0.##")&" m²")'),
              ('增减项', f'{zx_("item")}&""'), ('结算总额', '"结算总额（合同造价＋设计费＋增减项）"'),
              ('收款', f'{zj_("memo")}&""'), ('已收合计', '"已收合计"'), ('尾款', '"尾款（结算总额－已收合计）"'),
              ('签章', '"本公司签章："'), ('日期', '"日期："')],
        'E': [('合同', '结造价'), ('设计费', '结设计费'), ('增减项', zx_('amt_u')), ('结算总额', '结总额'), ('开账前已收', '结开账前已收'),
              ('收款', zj_('gross')), ('已收合计', '结已收'), ('尾款', '结尾款')],
        'F': [('收款', f'INDEX({r.acc("name")},{zj_("acct_i")})&""')],
        'G': [('增减项', f'{zx_("note")}&""'), ('收款', f'{zj_("note")}&""')],
    }
    end, SEG = seg_rows(ws, '结', segs, {'增减项': 'jsd_A', '收款': 'jsd_B'}, JS_LINE0, hcs, cells,
                        {'A': INT, 'B': DATE, 'E': MONEY}, ['合同', '设计费', '增减项', '开账前已收', '收款'],
                        ['结算总额', '已收合计', '尾款'], last)
    for h in hcs + [lab, valc]:
        ws.column_dimensions[h].hidden = True
    ws.freeze_panes = 'A14'
    print_setup(ws, '13:13', portrait=True)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$5:INDEX('{t}'!${last}$1:${last}${end},'{t}'!${valc}${ROWS['js']['结打印止']})"
    ROWS['js_cols'] = dict(val=valc, hcs=hcs, last=last, end=end, line0=JS_LINE0, seg=SEG)


# ===================================================================================== 项目成本明细
NMAT, NLAB, NDED, NEXP, NCOM = 150, 80, 30, 60, 30
CB_LINE0 = 12


def build_cb(ws, r):
    sel = '选成本项目序'
    last = 'F'
    hcs = ['H', 'I', 'J']
    lab, valc = 'L', 'M'
    title(ws, '项目成本明细（一个项目的收入、每一笔成本、毛利）', last)
    note(ws, '黄格选项目（下拉）：空着＝【完工结算单】选的那个。材料＝【材料采购】这个项目的净额（采购金额－返点－下浮），工费＝【项目工费】'
             '（扣下的质保金不算成本），扣款＝【供应商扣款】冲减成本的，项目费用＝【资金台帐】项目费用类，提成＝【提成登记】；'
             '都记到现在。毛利＝应收总额－成本合计（还没完工的，成本还不完整）。', last, height=48)
    a = selector(ws, '项目', 'B3:C3', '=xmd_list', None, last)
    ws.merge_cells(f'D3:{last}3')
    plain(ws, 3, 'D', '（空着＝完工结算单选的项目）').font = F_HELPER
    I = lambda k: f'INDEX({r.xm(k)},MAX(1,{sel}))'
    g = lambda body: f'=IF({sel}=0,0,{body})'
    segs = [('材料', f'MIN(本材料数,{NMAT})'), ('材料小计', 'IF(本材料数>0,1,0)'), ('工费', f'MIN(本工费数,{NLAB})'),
            ('工费小计', 'IF(本工费数>0,1,0)'), ('扣款', f'MIN(本扣款数,{NDED})'), ('扣款小计', 'IF(本扣款数>0,1,0)'),
            ('项目费用', f'MIN(本费用数,{NEXP})'), ('费用小计', 'IF(本费用数>0,1,0)'), ('提成', f'MIN(本提成数,{NCOM})'),
            ('提成小计', 'IF(本提成数>0,1,0)'), ('开账前成本', 'IF(本开账前<>0,1,0)'), ('成本合计', '1'), ('空', '1'),
            ('收入', '1'), ('毛利', '1'), ('毛利率', '1')]
    items = [
        (sel, f'=IF({tr(f"${a}$3")}="",选结算项目序,IFERROR(MATCH({esc(tr(f"${a}$3"))},xmd_name,0),0))', INT),
        ('本项目', f'=IF({sel}=0,"",INDEX(xmd_name,{sel}))', None),
        ('本材料', g(f'SUMIFS({r.cg("net_u")},{r.cg("proj_i")},{sel})'), MONEY),
        ('本工费', g(f'SUMIFS({r.gf("cost_u")},{r.gf("proj_i")},{sel})'), MONEY),
        ('本扣款', g(f'SUMIFS({r.kk("cost_u")},{r.kk("proj_i")},{sel})'), MONEY),
        ('本费用', g(f'-SUMIFS({r.zj("gross")},{r.zj("proj_i")},{sel},{r.zj("kind")},{K["项目费用"]})'), MONEY),
        ('本提成', g(f'SUMIFS({r.tc("amt_u")},{r.tc("proj_i")},{sel})'), MONEY),
        ('本开账前', g(f'INDEX(xmd_c0,{sel})'), MONEY),
        ('本成本', '=ROUND(本材料+本工费+本扣款+本费用+本提成+本开账前,2)', MONEY),
        ('本收入', g(f'ROUND(INDEX(xmd_base,{sel})+SUMIFS({r.zx("amt_u")},{r.zx("proj_i")},{sel}),2)'), MONEY),
        ('本已收', g(f'ROUND(INDEX(xmd_rec0,{sel})+SUMIFS({r.zj("gross")},{r.zj("proj_i")},{sel},{r.zj("kind")},{K["客户款"]}),2)'), MONEY),
        ('本毛利', '=ROUND(本收入-本成本,2)', MONEY),
        ('本毛利率', '=IF(本收入=0,"",本毛利/本收入)', PCT),
        ('本确认日', g(f'INDEX(xmd_sd,{sel})'), DATE),
        ('本材料数', '=COUNT(jsd_C)', INT), ('本工费数', '=COUNT(jsd_D)', INT), ('本扣款数', '=COUNT(jsd_E)', INT),
        ('本费用数', '=COUNT(jsd_F)', INT), ('本提成数', '=COUNT(jsd_G)', INT),
    ] + seg_items('本', segs)
    items.append(('本打印止', f'={CB_LINE0 - 1}+本T{len(segs)}', INT))
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS['cb'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}
    status_line(ws, last, f'=IF({sel}=0,IF({tr(f"${a}$3")}="","（还没有项目：先在录入本【项目台账】加）","✘ 选的项目不在【项目台账】"),'
                          f'IF(OR(本材料数>{NMAT},本工费数>{NLAB},本扣款数>{NDED},本费用数>{NEXP},本提成数>{NCOM}),'
                          f'"⚠ 行数太多，只列前面的（小计、合计是对的）",IF(本确认日=0,"注意：还没完工，成本、毛利还不完整","")))')
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=公司名&"　项目成本明细"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    ws.merge_cells(f'A6:{last}6')
    ws.cell(6, 1, (f'="项目："&本项目&"　　客户："&IF({sel}=0,"",INDEX(xmd_cus,{sel}))&IF({I("pm")}&""="","","　　项目经理："&{I("pm")})'
                   f'&IF(本确认日=0,"　　（还没完工）","　　完工确认："&TEXT(本确认日,"yyyy年m月d日"))')).font = F_TOTAL
    boxes_row(ws, [('应收总额（收入）', '本收入', 'A', 'B', MONEY), ('成本合计', '本成本', 'C', 'C', MONEY), ('毛利', '本毛利', 'D', 'D', MONEY),
                   ('毛利率', '本毛利率', 'E', 'E', PCT), ('已收款', '本已收', 'F', 'F', MONEY)], r0=7)
    ws.merge_cells(f'A9:{last}9')
    ws.cell(9, 1, ('="材料 "&TEXT(本材料,"#,##0.00")&"　工费 "&TEXT(本工费,"#,##0.00")&"　扣款冲减 "&TEXT(本扣款,"#,##0.00")'
                   '&"　项目费用 "&TEXT(本费用,"#,##0.00")&"　提成 "&TEXT(本提成,"#,##0.00")'
                   '&IF(本开账前=0,"","　开账前成本 "&TEXT(本开账前,"#,##0.00"))')).font = F_PLAIN
    heads(ws, 11, 'A', ['序号', '日期', '单位／员工', '内容', '金额', '备注'], height=22)
    for c, w in zip('ABCDEF', [5, 11, 16, 40, 13, 34]):
        ws.column_dimensions[c].width = w
    j = 'MOD({key},10000)'
    dt = 'INT({key}/10000)'
    E = lambda src, k: f'INDEX({getattr(r, src)(k)},{j})'
    dwn = lambda src, k: f'INDEX({r.dw("name")},{E(src, k)})&""'
    cg_note = (f'IF(AND(N({E("cg", "rebate")})=0,N({E("cg", "down")})=0),"","采购 "&TEXT({E("cg", "amt")},"#,##0.00")'
               f'&IF(N({E("cg", "rebate")})=0,"","，返点 "&TEXT({E("cg", "rebate")},"#,##0.00"))'
               f'&IF(N({E("cg", "down")})=0,"","，下浮 "&TEXT({E("cg", "down")},"#,##0.00"))&"；")&{E("cg", "note")}&""')
    cells = {
        'A': [(s, '{k}') for s in ('材料', '工费', '扣款', '项目费用', '提成')],
        'B': [(s, dt) for s in ('材料', '工费', '扣款', '项目费用', '提成')],
        'C': [('材料', dwn('cg', 'sup_i')), ('工费', dwn('gf', 'unit_i')), ('扣款', dwn('kk', 'unit_i')),
              ('项目费用', f'INDEX({r.lb("name")},{E("zj", "cat_i")})&""'), ('提成', f'INDEX({r.yg("name")},{E("tc", "emp_i")})&""')],
        'D': [('材料', f'IF({E("cg", "cat")}&""="","",{E("cg", "cat")}&"　")&{E("cg", "item")}&""'), ('材料小计', '"材料小计"'),
              ('工费', f'{E("gf", "item")}&IF({E("gf", "calc")}&""="","","　"&{E("gf", "calc")})'), ('工费小计', '"工费小计"'),
              ('扣款', f'{E("kk", "type")}&""'), ('扣款小计', '"供应商扣款冲减小计"'),
              ('项目费用', f'{E("zj", "memo")}&""'), ('费用小计', '"项目费用小计"'),
              ('提成', f'{E("tc", "type")}&IF(ISNUMBER({E("tc", "rate")}),"　"&TEXT(N({E("tc", "base")}),"#,##0.##")&"×"'
                       f'&TEXT({E("tc", "rate")},"0.##%"),"")'), ('提成小计', '"提成小计"'),
              ('开账前成本', '"开账前已发生的成本"'), ('成本合计', '"成本合计"'), ('收入', '"应收总额（合同造价＋设计费＋增减项）"'),
              ('毛利', '"毛利（应收总额－成本合计）"'), ('毛利率', '"毛利率"')],
        'E': [('材料', E('cg', 'net_u')), ('材料小计', '本材料'), ('工费', E('gf', 'cost_u')), ('工费小计', '本工费'),
              ('扣款', E('kk', 'cost_u')), ('扣款小计', '本扣款'), ('项目费用', f'-{E("zj", "gross")}'), ('费用小计', '本费用'),
              ('提成', E('tc', 'amt_u')), ('提成小计', '本提成'), ('开账前成本', '本开账前'), ('成本合计', '本成本'), ('收入', '本收入'),
              ('毛利', '本毛利'), ('毛利率', 'IF(本毛利率="","",TEXT(本毛利率,"0.0%"))')],
        'F': [('材料', cg_note), ('工费', f'{E("gf", "note")}&""'), ('扣款', f'{E("kk", "note")}&""'),
              ('项目费用', f'INDEX({r.acc("name")},{E("zj", "acct_i")})&IF({E("zj", "note")}&""="","","；"&{E("zj", "note")})'),
              ('提成', f'{E("tc", "note")}&""')],
    }
    end, SEG = seg_rows(ws, '本', segs, {'材料': 'jsd_C', '工费': 'jsd_D', '扣款': 'jsd_E', '项目费用': 'jsd_F', '提成': 'jsd_G'},
                        CB_LINE0, hcs, cells, {'A': INT, 'B': DATE, 'E': MONEY},
                        ['材料', '工费', '扣款', '项目费用', '提成', '开账前成本', '收入'],
                        ['材料小计', '工费小计', '扣款小计', '费用小计', '提成小计', '成本合计', '毛利', '毛利率'], last)
    for x in range(CB_LINE0, end + 1):
        ws.cell(x, 5).alignment = A_RIGHT
    for h in hcs + [lab, valc]:
        ws.column_dimensions[h].hidden = True
    ws.freeze_panes = 'A12'
    print_setup(ws, '11:11', portrait=True)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$5:INDEX('{t}'!${last}$1:${last}${end},'{t}'!${valc}${ROWS['cb']['本打印止']})"
    ROWS['cb_cols'] = dict(val=valc, hcs=hcs, last=last, end=end, line0=CB_LINE0, seg=SEG)


# ===================================================================================== 往来对账单
LMAX = 300
DZ_LINE0 = 14            # first line row (row 12 header, row 13 上期结转)


def build_dz(ws, r):
    sel, d0, d1 = '选对账单位序', '对账起', '对账止'
    last = 'K'
    hc = ['M', 'N', 'O', 'P']            # key, src (1 采购 2 工费 3 扣款 4 资金台帐), row, seg
    lab, valc = 'R', 'S'
    title(ws, '往来对账单（材料商、项目经理、关联公司……；选单位和起止日期）', last)
    note(ws, '黄格选单位（下拉）和起止日期：单位空着＝应付汇总的第一个，日期空着＝【首页】的月份。上期结转＝起始日以前欠他的；'
             '明细按日期排：采购（【材料采购】净额）、工费（【项目工费】，扣下的质保金另列）、扣款（【供应商扣款】）、付款（【资金台帐】'
             '付材料款、付项目经理工费）、退质保金、往来（代收代付、借支）。应付余额正数＝我们欠他，负数＝我们多付。', last, height=52)
    plain(ws, 3, 'A', '单位').font = F_TOTAL
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B')
    dv_list(ws, '=dwd_list', 'B3')
    plain(ws, 3, 'D', '起始日').font = F_TOTAL
    ws.merge_cells('E3:F3')
    inp(ws, 3, 'E', None, DATE_CN)
    plain(ws, 3, 'G', '截止日').font = F_TOTAL
    ws.merge_cells('H3:I3')
    inp(ws, 3, 'H', None, DATE_CN)
    ws.merge_cells(f'J3:{last}3')
    plain(ws, 3, 'J', '（单位空着＝应付汇总第一个；日期空着＝首页的月份）').font = F_HELPER
    pre = u_moves(r, sel, lambda rng: before(rng, d0))
    cur = u_moves(r, sel, lambda rng: per(rng, d0, d1))
    g = lambda body: f'=IF({sel}=0,0,{body})'
    items = [
        (sel, f'=IF({tr("$B$3")}="",IFERROR(MATCH(1,dwd_k_yf,0),0),IFERROR(MATCH({esc(tr("$B$3"))},dwd_name,0),0))', INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),月初)', DATE),
        (d1, '=IF(ISNUMBER($H$3),INT($H$3),月末)', DATE),
        ('对账单位', f'=IF({sel}=0,"",INDEX(dwd_name,{sel}))', None),
        ('对账期初', g(f'ROUND(INDEX(dwd_apo,{sel})+{ap_delta(pre)},2)'), MONEY),
        ('对账期初质保金', g(f'ROUND(INDEX(dwd_ret0,{sel})+{pre["ret"]},2)'), MONEY),
        ('对账期初其他', g(f'ROUND(INDEX(dwd_o0,{sel})+{pre["o"]},2)'), MONEY),
        ('对账采购', g(cur['pur']), MONEY),
        ('对账工费', g(cur['lab']), MONEY),
        ('对账扣款', g(cur['ded']), MONEY),
        ('对账付款', g(cur['pay']), MONEY),
        ('对账质保金', g(cur['ret']), MONEY),
        ('对账其他', g(cur['o']), MONEY),
        ('对账期末', '=ROUND(对账期初+对账采购+对账工费-对账扣款-对账付款,2)', MONEY),
        ('对账期末质保金', '=ROUND(对账期初质保金+对账质保金,2)', MONEY),
        ('对账期末其他', '=ROUND(对账期初其他+对账其他,2)', MONEY),
        ('对账笔数', '=COUNT(dzd_key)', INT),
        ('对账列数', f'=MIN(对账笔数,{LMAX})', INT),
        ('对账打印止', f'={DZ_LINE0 - 1}+对账列数+4', INT),
    ]
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS['dz'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}
    status_line(ws, last, f'=IF({sel}=0,IF({tr("$B$3")}="","（还没有往来：先在录入本记材料采购、项目工费、付款）","✘ 选的单位不在【往来单位】"),'
                          f'IF({d0}>{d1},"✘ 起始日比截止日晚",IF(对账笔数>{LMAX},"⚠ 这段期间有 "&对账笔数&" 笔，只列前 {LMAX} 笔'
                          f'（本期合计、期末是对的）：把期间缩短，分几张打",IF({tr("$B$3")}="","（单位空着：先显示应付汇总的第一个，在 B3 下拉选别的）",""))))')
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=公司名&"　往来对账单"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    ws.merge_cells('A6:F6')
    ws.cell(6, 1, f'="单位："&对账单位&IF(INDEX(dwd_contact,MAX(1,{sel}))="","","　联系人："&INDEX(dwd_contact,MAX(1,{sel})))').font = F_TOTAL
    ws.merge_cells(f'G6:{last}6')
    c_ = ws.cell(6, 7, f'="对账期间："&TEXT({d0},"yyyy年m月d日")&" 至 "&TEXT({d1},"yyyy年m月d日")')
    c_.font, c_.alignment = F_TOTAL, A_RIGHT
    ws.merge_cells(f'A7:{last}7')
    ws.cell(7, 1, f'=IF(INDEX(dwd_bank,MAX(1,{sel}))="","","开户行及账号："&INDEX(dwd_bank,MAX(1,{sel})))').font = F_PLAIN
    boxes_row(ws, [('上期结转（期初应付）', '对账期初', 'A', 'B', MONEY), ('本期采购', '对账采购', 'C', 'C', MONEY),
                   ('本期工费', '对账工费', 'D', 'D', MONEY), ('本期扣款', '对账扣款', 'E', 'E', MONEY),
                   ('本期付款', '对账付款', 'F', 'G', MONEY), ('期末应付', '对账期末', 'H', 'H', MONEY),
                   ('质保金余额', '对账期末质保金', 'I', 'I', MONEY), ('其他往来余额', '对账期末其他', 'J', 'K', MONEY)])
    ws.merge_cells(f'A10:{last}10')
    ws.cell(10, 1, (f'="期末应付（大写）："&IF(对账期末<0,"（我们多付）","")&{upper("对账期末")}&"　　应付余额正数＝我们欠他，负数＝我们多付；'
                    f'质保金＝扣着他的（以后退）；其他往来正数＝他欠我们。"')).font = F_TOTAL
    ws.row_dimensions[10].height = 30
    ws['A10'].alignment = A_WRAP
    heads(ws, 12, 'A', ['序号', '日期', '项目', '内容', '应付增加（采购、工费）', '扣款', '付款', '应付余额', '质保金（＋扣下／－退回）',
                        '其他往来（＋他欠我们）', '备注'], height=36)
    for c in 'ABCDEFGHIJK':
        plain(ws, 13, c)
    plain(ws, 13, 'B', '上期结转')
    plain(ws, 13, 'D', f'="（"&TEXT({d0},"yyyy年m月d日")&" 以前）"')
    plain(ws, 13, 'H', '=对账期初', MONEY)
    plain(ws, 13, 'I', '=对账期初质保金', MONEY)
    plain(ws, 13, 'J', '=对账期初其他', MONEY)
    for c, w in zip('ABCDEFGHIJK', [5, 11, 16, 30, 12, 10, 12, 13, 12, 12, 22]):
        ws.column_dimensions[c].width = w
    E = lambda src, k, i: f'INDEX({getattr(r, src)(k)},{i})'
    proj = lambda src, i: f'IF({E(src, "proj_i", i)}=0,"",INDEX({r.xm("name")},{E(src, "proj_i", i)})&"")'
    kind = lambda i: E('zj', 'kind', i)
    # column: (format, 采购, 工费, 扣款, 资金台帐, 本期合计, 签章, 日期)
    spec = [
        ('A', INT, 'K', 'K', 'K', 'K', '""', '""', '""'),
        ('B', DATE, 'D', 'D', 'D', 'D', '"本期合计"', '"单位签章："', '"日期："'),
        ('C', None, proj('cg', '{i}'), proj('gf', '{i}'), proj('kk', '{i}'), proj('zj', '{i}'), '""', '""', '""'),
        ('D', None, f'IF({E("cg", "cat", "{i}")}&""="","",{E("cg", "cat", "{i}")}&"　")&{E("cg", "item", "{i}")}&""',
         f'{E("gf", "item", "{i}")}&IF({E("gf", "calc", "{i}")}&""="","","　"&{E("gf", "calc", "{i}")})',
         f'{E("kk", "type", "{i}")}&""',
         f'INDEX({r.lb("name")},{E("zj", "cat_i", "{i}")})&"（"&INDEX({r.acc("name")},{E("zj", "acct_i", "{i}")})&"）"'
         f'&IF({E("zj", "memo", "{i}")}&""="","","："&{E("zj", "memo", "{i}")})', '""', '""', '""'),
        ('E', MONEY, E('cg', 'net_u', '{i}'), E('gf', 'pay_u', '{i}'), '""', '""', '对账采购+对账工费', '""', '""'),
        ('F', MONEY, '""', '""', E('kk', 'amt_u', '{i}'), '""', '对账扣款', '""', '""'),
        ('G', MONEY, '""', '""', '""', f'IF(OR({kind("{i}")}={K["材料款"]},{kind("{i}")}={K["工费"]}),-{E("zj", "gross", "{i}")},"")',
         '对账付款', '"本公司签章："', '"日期："'),
        ('H', MONEY, 'BAL', 'BAL', 'BAL', 'BAL', '对账期末', '""', '""'),
        ('I', MONEY, '""', f'IF({E("gf", "ret_u", "{i}")}=0,"",{E("gf", "ret_u", "{i}")})',
         f'IF({E("kk", "ret_u", "{i}")}=0,"",{E("kk", "ret_u", "{i}")})',
         f'IF({kind("{i}")}={K["质保金"]},{E("zj", "gross", "{i}")},"")', '对账质保金', '""', '""'),
        ('J', MONEY, '""', '""', '""', f'IF({kind("{i}")}={K["往来"]},-{E("zj", "gross", "{i}")},"")', '对账其他', '""', '""'),
        ('K', None, f'{E("cg", "note", "{i}")}&""', f'{E("gf", "note", "{i}")}&""', f'{E("kk", "note", "{i}")}&""',
         f'{E("zj", "note", "{i}")}&""', '""', '""', '""'),
    ]
    end = DZ_LINE0 + LMAX + 3
    for k in range(1, LMAX + 5):
        x = DZ_LINE0 + k - 1
        key, src, ii, sg = (f'${h}{x}' for h in hc)
        helper(ws, x, hc[3], f'=IF({k}<=对账列数,1,IF({k}=对账列数+1,2,IF({k}=对账列数+3,3,IF({k}=对账列数+4,4,0))))', INT)
        helper(ws, x, hc[0], f'=IF({sg}=1,SMALL(dzd_key,{k}),0)', '0')
        off = f'MOD({key},100000)'
        helper(ws, x, hc[1], f'=IF({key}=0,0,IF({off}>{DZ_OFF["zj"]},4,IF({off}>{DZ_OFF["kk"]},3,IF({off}>{DZ_OFF["gf"]},2,1))))', INT)
        helper(ws, x, hc[2], f'=IF({key}=0,0,{off}-CHOOSE({src},{DZ_OFF["cg"]},{DZ_OFF["gf"]},{DZ_OFF["kk"]},{DZ_OFF["zj"]}))', INT)
        for colx, fm, a1, a2, a3, a4, tot, s3, s4 in spec:
            def one(e):
                if e == 'K':
                    return str(k)
                if e == 'D':
                    return f'INT({key}/100000)'
                if e == 'BAL':
                    return f'ROUND(N(H{x - 1})+N(E{x})-N(F{x})-N(G{x}),2)'
                return e.replace('{i}', ii)
            fs = [one(e) for e in (a1, a2, a3, a4)]
            line = fs[0] if len(set(fs)) == 1 else f'CHOOSE({src},{",".join(fs)})'
            f = f'=IF({sg}=1,{line},IF({sg}=2,{tot},IF({sg}=3,{s3},IF({sg}=4,{s4},""))))'
            c_ = ws.cell(x, CI(colx), f)
            c_.font = F_PLAIN
            if fm:
                c_.number_format = fm
            if colx in ('C', 'D', 'K'):
                c_.alignment = A_WRAP
    rng = f'A{DZ_LINE0}:{last}{end}'
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${hc[3]}{DZ_LINE0}=1'], border=BORDER))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${hc[3]}{DZ_LINE0}=2'], border=BORDER, fill=FILL_TOTAL,
                                                   font=Font(bold=True)))
    for h in hc + [lab, valc]:
        ws.column_dimensions[h].hidden = True
    ws.freeze_panes = 'A13'
    print_setup(ws, '12:12')
    t = ws.title
    PRINT[t] = f"'{t}'!$A$5:INDEX('{t}'!${last}$1:${last}${end},'{t}'!${valc}${ROWS['dz']['对账打印止']})"
    ROWS['dz_cols'] = dict(val=valc, hc=hc, last=last, end=end, line0=DZ_LINE0)
