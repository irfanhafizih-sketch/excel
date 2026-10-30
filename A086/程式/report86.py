"""Build A086-2_报表本.xlsx: 首页, 每日流水明细 (her format, 预估), 线路明细 (the route sub-tables, grouped by route), 线路汇总,
运费结算表 (应收／已收／未收 per 结算对象), 实收统计 (actual receipts, apart from the estimate), 月度汇总表, 单车月度汇总表,
司机工资汇总. ext=True reads the entry book through an external link ('[1]表名'!), ext=False reads local sheets (merged copy)."""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from rbase86 import *
import ledger86
from ledger86 import TDc, FDc, RTc, OBc, VHc, DRc, NRT, NOB

N_LS, N_XM, N_SA, N_SC = 1200, 2000, 60, 400
TABS = {HOME: TAB_NAVY, LS: TAB_BLUE, XM: TAB_BLUE, XH: TAB_BLUE, JSB: TAB_PURPLE, SST: TAB_PURPLE, YH: TAB_GREEN, DC: TAB_GREEN,
        GZ: TAB_GREEN}
F_SONG = Font(name='宋体', size=10)


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS), set(REPORT_SHEETS) & set(ENTRY_SHEETS)   # the merged copy holds both books
    r = R(ext)
    s = {}
    for n in REPORT_SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    home_names(s[HOME], r)
    xm_names(s[XM], r)
    ledger86.build_td(s[TD], r)
    ledger86.build_fd(s[FD], r)
    ledger86.build_sd(s[SD], r)
    ledger86.build_lb(s[LB], r)
    dropdowns(s[LB], r)
    build_ls(s[LS], r)
    build_xm(s[XM], r)
    build_xh(s[XH], r)
    build_jsb(s[JSB], r)
    build_sst(s[SST], r)
    build_yh(s[YH], r)
    build_dc(s[DC], r)
    build_gz(s[GZ], r)
    build_home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash                     # entry-book names in the merged copy
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def dv(ws, formula1, sqref):
    d = DataValidation(type='list', formula1=formula1.lstrip('='), allow_blank=True)
    d.showErrorMessage = False
    ws.add_data_validation(d)
    d.add(sqref)


def dropdowns(ws, r):
    """compact local copies of the 线路、结算对象、车牌 lists (a data validation list cannot point at another book)"""
    c0 = CI(DRc['plate']) + 2
    cols = {'route': CL(c0), 'obj': CL(c0 + 1), 'plate': CL(c0 + 2)}
    heads(ws, 5, cols['route'], ['线路下拉', '结算对象下拉', '车牌下拉'])
    for k in range(1, N_XL + 1):
        helper(ws, D0 + k - 1, cols['route'], f'=TRIM({r.cell(JC, XLc["lst"], XL0 + k - 1)}&"")')
    for k in range(1, N_OB + 1):
        helper(ws, D0 + k - 1, cols['obj'], f'=TRIM({r.cell(JC, JHc["obj"], OB0 + k - 1)}&"")')
    for k in range(1, N_CL + 1):
        helper(ws, D0 + k - 1, cols['plate'], f'=TRIM({r.cell(JC, CLc["plate"], CL0 + k - 1)}&"")')
    for key, n in (('route', N_XL), ('obj', N_OB), ('plate', N_CL)):
        c = cols[key]
        nm(f'dl_{key}', f"OFFSET('{LB}'!${c}${D0},0,0,MAX(1,COUNTIF('{LB}'!${c}${D0}:${c}${D0 + n - 1},\"?*\")),1)")


def money(ws, x, c, f, fm=NUM2, font=None):
    cell = plain(ws, x, c, f, fm)
    nob(cell)
    if font:
        cell.font = font
    return cell


def last_row_helper(ws, col_, list0, kmax):
    """hidden cell (row 2) with the last listing row in use (print area ends there)"""
    helper(ws, 2, col_, f'={list0 - 1}+MAX(1,{kmax})', INT)
    ws.column_dimensions[col_].hidden = True


# ===================================================================================== 每日流水明细
LS_COLS = [('A', '日期', 8.7), ('B', '车辆号牌', 7.1), ('C', '司机姓名', 8.8), ('D', '运输线路', 40), ('E', '运货品类', 6),
           ('F', '趟次', 4.2), ('G', '载重吨数（净重）', 10.7), ('H', '运输单价', 9.4), ('I', '营业收入（元，预估）', 12.3),
           ('J', '收入备注', 15), ('K', '司机工资', 10.5), ('L', '装车费', 9), ('M', '卸车费', 9), ('N', '能源费用（元）', 9.7),
           ('O', '过路费（元）', 8.2), ('P', '停车费（元）', 9.8), ('Q', '维修保养费（元）', 10.3), ('R', '罚款/违章（元）', 10),
           ('S', '其他杂费（元）', 9.7), ('T', '当日总支出（元）', 12), ('U', '当日单车毛利（元，预估）', 13.8), ('V', '里程（km）', 7.7),
           ('W', '车辆状态', 8), ('X', '备注', 40)]
LS0 = 5


def build_ls(ws, r):
    ys, fy = r.ys, r.fy
    last = 'X'
    title(ws, '=公司名&" · 每日流水账明细（"&期间&"）"', last)
    note(ws, '营业收入＝净重×运价，是预估收入（不是实际收款，实收看【实收统计】【运费结算表】）；毛利也是预估。司机工资、装车费、卸车费按趟次'
             '（【基础资料】月度单价带的）；能源、过路、停车、维修、罚款、杂费来自【每日费用登记】，放在这辆车这一天的第一趟，这一天没有趟次的'
             '在那天最后单独一行。只列自有车（外协车在线路明细、运费结算表）。月份在【首页】改。', last, height=46)
    for c, h, w in LS_COLS:
        head(ws, 3, c, h)
        ws.column_dimensions[c].width = w
    ws.row_dimensions[3].height = 30
    H = dict(t='Z', f='AA', d='AB', p='AC', fv='AD', vd='AE')
    for k, c in H.items():
        head(ws, 3, c, {'t': '车次行', 'f': '费用行', 'd': '日期', 'p': '车辆序', 'fv': '第一趟', 'vd': '当天费用行'}[k], helper=True)
    r1 = LS0 + N_LS - 1
    total(ws, 4, 'A', '合计')
    total(ws, 4, 'B', f'=COUNTIF($Z${LS0}:$Z${r1},">0")&"车"')
    for c in 'CDEJWX':
        total(ws, 4, c)
    for c in 'FGIKLMNOPQRSTUV':
        total(ws, 4, c, f'=SUM({c}{LS0}:{c}{r1})', INT if c == 'F' else NUM2)
    costs = {'N': 'fuel', 'O': 'toll', 'P': 'park', 'Q': 'repair', 'R': 'fine', 'S': 'misc'}
    for n in range(1, N_LS + 1):
        x = LS0 + n - 1
        t, f_, d, p, fv, vd = (f'${H[k]}{x}' for k in ('t', 'f', 'd', 'p', 'fv', 'vd'))
        helper(ws, x, H['t'], f'=IFERROR(MATCH({n},td_pos,0),0)', INT)
        helper(ws, x, H['f'], f'=IF({t}>0,0,IFERROR(MATCH({n},fd_spos,0),0))', INT)
        helper(ws, x, H['d'], f'=IF({t}>0,INDEX({ys("date_u")},{t}),0)', INT)
        helper(ws, x, H['p'], f'=IF({t}>0,INDEX({ys("plate_i")},{t}),0)', INT)
        helper(ws, x, H['fv'], f'=IF({t}>0,INDEX({ys("fv")},{t}),0)', INT)
        helper(ws, x, H['vd'], f'=IF({t}>0,IF({fv}=1,IFERROR(MATCH({d}*100+{p},fd_vdkey,0),0),0),{f_})', INT)
        T = lambda k: f'INDEX({ys(k)},{t})'
        Fy = lambda k: f'INDEX({fy(k)},{f_})'
        both = lambda a, b, empty='""': f'=IF({t}>0,{a},IF({f_}>0,{b},{empty}))'
        status = (f'IF({T("done")}="是","·已结",IF({T("done")}="部分","·部分结",IF({T("done")}="逾期未结","·逾期未结",'
                  f'IF({T("done")}="","","·未结"))))')
        row = {
            'A': both(T('date_u'), Fy('date_u')),
            'B': both(f'{T("plate")}&""', f'{Fy("plate")}&""'),
            'C': both(f'{T("driver")}&""', f'{Fy("driver")}&""'),
            'D': both(f'{T("route")}&""', '"（当天没有趟次）"'),
            'E': both(f'{T("mat")}&""', '""'),
            'F': both('1', '""'),
            'G': both(T('net'), '""'),
            'H': both(T('rate'), '""'),
            'I': both(T('amt'), '""'),
            'J': both(f'{T("pay")}&{status}', '""'),
            'K': both(T('wage'), '""'),
            'L': both(T('loadfee'), '""'),
            'M': both(T('unload'), '""'),
        }
        fd_, fp_ = fy('date_u'), fy('plate_i')
        vsum = lambda k: nz(f'SUMIFS({fy(k)},{fd_},{d},{fp_},{p})')
        for c, k in costs.items():
            row[c] = both(f'IF({fv}=1,{vsum(k)},"")', nz(Fy(k)))
        row['T'] = f'=IF(OR({t}>0,{f_}>0),SUM(K{x}:S{x}),"")'
        row['U'] = f'=IF(OR({t}>0,{f_}>0),N(I{x})-T{x},"")'
        row['V'] = both(f'IF({fv}=1,{vsum("km")},"")', nz(Fy('km')))
        row['W'] = f'=IF(OR({t}>0,{f_}>0),IF({vd}>0,IF(INDEX({fy("state")},{vd})&""="","正常",INDEX({fy("state")},{vd})&""),"正常"),"")'
        row['X'] = both(f'TRIM({T("note")}&IF({vd}>0," "&INDEX({fy("note")},{vd}),""))', f'{Fy("note")}&""')
        fm = {'A': YMD, 'F': INT, 'G': NUM2, 'H': NUM2, 'I': NUM2, 'V': INT}
        for c, v in row.items():
            cell = plain(ws, x, c, v, fm.get(c, NUM2 if c in 'KLMNOPQRSTU' else None))
            cell.font = F_SONG
            nob(cell)
    lined(ws, f'A{LS0}:{last}{r1}', f'OR($Z{LS0}>0,$AA{LS0}>0)')
    for c in H.values():
        ws.column_dimensions[c].hidden = True
    last_row_helper(ws, 'AF', LS0, f'COUNTIF(Z{LS0}:Z{r1},">0")+COUNTIF(AA{LS0}:AA{r1},">0")')
    ws.freeze_panes = f'C{LS0}'
    ws.auto_filter.ref = f'A3:{last}{r1}'
    landscape(ws)
    ws.print_title_rows = '3:3'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!$AF$2)"
    ROWS['ls'] = dict(list0=LS0, n=N_LS)


# ===================================================================================== 线路明细（线路子表）
XM_SEL = dict(route='B4', obj='E4', plate='H4', start='K4', end='N4', mode='Q4')
XM0 = 7


def xm_names(ws, r):
    q = lambda c: f"'{XM}'!${c[0]}${c[1:]}"
    items = {
        '明细起': f'=IF(ISNUMBER({q(XM_SEL["start"])}),INT({q(XM_SEL["start"])}),期起)',
        '明细止': f'=IF(ISNUMBER({q(XM_SEL["end"])}),INT({q(XM_SEL["end"])}),期止)',
        '选线路名': f'=TRIM({q(XM_SEL["route"])}&"")',
        '选线路序': f'=IF(选线路名="",0,IFERROR(MATCH(选线路名,{r.xl("name")},0),-1))',
        '选对象名': f'=TRIM({q(XM_SEL["obj"])}&"")',
        '选对象序': f'=IF(选对象名="",0,IFERROR(MATCH(选对象名,{r.ob("obj")},0),-1))',
        '选车牌': f'=TRIM({q(XM_SEL["plate"])}&"")',
        '分组': f'=IF(TRIM({q(XM_SEL["mode"])}&"")="按日期",0,1)',
    }
    hidden_names(ws, [(k, v, DATE if k in ('明细起', '明细止') else None) for k, v in items.items()], 'AI', 'AJ')


XM_COLS = [('A', '序号', 5), ('B', '日期', 8), ('C', '车牌号', 6.6), ('D', '毛重', 7.2), ('E', '皮重', 7.2), ('F', '净重（吨）', 9),
           ('G', '装货净重', 8.8), ('H', '磅差', 7), ('I', '运价（元/吨）', 8), ('J', '金额', 10), ('K', '司机', 8), ('L', '发货地', 26),
           ('M', '收货地', 24), ('N', '物料', 7), ('O', '备注', 14), ('P', '结算方式', 11), ('Q', '吨位', 9), ('R', '运价', 6),
           ('S', '应收金额', 10.5), ('T', '实收金额', 10.5), ('U', '差额', 9), ('V', '是否结算', 8), ('W', '结算日期', 8),
           ('X', '结算批次', 10), ('Y', '线路', 20)]
XM_SRC = {'B': 'date_u', 'C': 'plate', 'D': 'gross', 'E': 'tare', 'F': 'net', 'G': 'load', 'H': 'diff', 'I': 'rate', 'J': 'amt',
          'K': 'driver', 'L': 'src', 'M': 'dst', 'N': 'mat', 'O': 'note', 'P': 'pay', 'Q': 'tons', 'R': 'srate', 'S': 'due',
          'T': 'got', 'U': 'gap', 'V': 'done', 'W': 'sdate', 'X': 'batch', 'Y': 'route'}
XM_SUM = 'DFGJQSTU'


def build_xm(ws, r):
    ys = r.ys
    last = 'Y'
    title(ws, '=公司名&" · 线路明细（"&IF(选线路名="","全部线路",选线路名)&IF(选对象名="",""," · "&选对象名)&"）"', last)
    note(ws, '原来手动复制的线路子表：选线路（或结算对象、车牌）和起止日期，就把【车辆运输统计表】的车次列出来，按线路分组、每条线路一个小计，'
             '可以直接打印给商户对账。线路、结算对象、车牌空着＝全部；日期空着＝【首页】的起止日期（再空＝首页那个月）；'
             '排列选「按日期」就不分组。最多列 2000 行。', last, height=40)
    ws.merge_cells(f'A3:{last}3')
    nob(plain(ws, 3, 'A', '="期间："&TEXT(明细起,"yyyy年m月d日")&"～"&TEXT(明细止,"yyyy年m月d日")&IF(选线路序<0,"　✘ 线路不在清单",'
                         '"")&IF(选对象序<0,"　✘ 结算对象不在清单","")')).font = F_SECTION
    for c, lab in (('A', '线路'), ('D', '结算对象'), ('G', '车牌'), ('J', '起始日期'), ('M', '截止日期'), ('P', '排列')):
        nob(plain(ws, 4, c, lab)).font = F_TOTAL
        ws[f'{c}4'].alignment = Alignment(horizontal='right')
    ws.merge_cells('B4:C4')
    ws.merge_cells('E4:F4')
    for k, a in XM_SEL.items():
        inp(ws, 4, a[0], None, DATE if k in ('start', 'end') else None)
    dv(ws, '=dl_route', 'B4')
    dv(ws, '=dl_obj', 'E4')
    dv(ws, '=dl_plate', 'H4')
    dv(ws, '"按线路分组,按日期"', 'Q4')
    ws.row_dimensions[4].height = 20
    for c, h, w in XM_COLS:
        head(ws, 5, c, h)
        ws.column_dimensions[c].width = w
    ws.row_dimensions[5].height = 30
    H = dict(t='AA', k='AB', g='AC', tr='AD')
    for k, c in H.items():
        head(ws, 5, c, {'t': '车次行', 'k': '小计线路', 'g': '线路组', 'tr': '是车次'}[k], helper=True)
    r1 = XM0 + N_XM - 1
    total(ws, 6, 'A', '合计')
    total(ws, 6, 'B', f'=SUM($AD${XM0}:$AD${r1})&"车"')
    for c, _, _ in XM_COLS:
        if c in 'AB':
            continue
        total(ws, 6, c, f'=SUMIFS({c}{XM0}:{c}{r1},$AD${XM0}:$AD${r1},1)' if c in XM_SUM else None,
              TON if c in 'DFGQ' else NUM2)
    for n in range(1, N_XM + 1):
        x = XM0 + n - 1
        t, sk, g, isT = (f'${H[k]}{x}' for k in ('t', 'k', 'g', 'tr'))
        helper(ws, x, H['t'], f'=IFERROR(MATCH({n},td_ppos,0),0)', INT)
        helper(ws, x, H['k'], f'=IF({t}>0,0,IFERROR(MATCH({n},lb_rsub,0),0))', INT)
        helper(ws, x, H['g'], f'=IF({t}>0,INDEX(td_rk,{t}),{sk})', INT)
        helper(ws, x, H['tr'], f'=IF({t}>0,1,0)', INT)
        sub_sum = lambda c: f'SUMIFS({c}${XM0}:{c}${r1},$AC${XM0}:$AC${r1},{sk},$AD${XM0}:$AD${r1},1)'
        for c, _, _ in XM_COLS:
            fm = {'B': YMD, 'W': YMD, 'D': TON, 'E': TON, 'F': TON, 'G': TON, 'H': TON, 'Q': TON, 'I': NUM2, 'J': NUM2, 'R': NUM2,
                  'S': NUM2, 'T': NUM2, 'U': NUM2}.get(c)
            if c == 'A':
                f = f'=IF({t}>0,INDEX(td_pseq,{t}),IF({sk}>0,"小计",""))'
            elif c == 'L':
                f = (f'=IF({t}>0,INDEX({ys("src")},{t})&"",IF({sk}>0,INDEX(rt_name,{sk})&"（"&INDEX(rt_rcnt,{sk})&"车）",""))')
            elif c in XM_SUM:
                v = nz(f'INDEX({ys(XM_SRC[c])},{t})') if c in 'DG' else f'INDEX({ys(XM_SRC[c])},{t})'
                f = f'=IF({t}>0,{v},IF({sk}>0,{sub_sum(c)},""))'
            elif c in 'BW':
                f = f'=IF({t}>0,{nz(f"INDEX({ys(XM_SRC[c])},{t})")},"")'
            elif c in 'EHIR':
                v = nz(f'INDEX({ys(XM_SRC[c])},{t})') if c == 'E' else f'INDEX({ys(XM_SRC[c])},{t})'
                f = f'=IF({t}>0,{v},"")'
            else:
                f = f'=IF({t}>0,INDEX({ys(XM_SRC[c])},{t})&"","")'
            cell = plain(ws, x, c, f, fm)
            cell.font = F_SONG
            nob(cell)
    lined(ws, f'A{XM0}:{last}{r1}', f'$AA{XM0}>0')
    bold_rows(ws, f'A{XM0}:{last}{r1}', f'$AB{XM0}>0')
    for c in H.values():
        ws.column_dimensions[c].hidden = True
    last_row_helper(ws, 'AE', XM0, f'COUNTIF(AA{XM0}:AA{r1},">0")+COUNTIF(AB{XM0}:AB{r1},">0")')
    ws.freeze_panes = f'C{XM0}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!$AE$2)"
    ROWS['xm'] = dict(list0=XM0, n=N_XM, sel=XM_SEL)


# ===================================================================================== 线路汇总
def listing_head(ws, last, title_f, note_text, line3, note_h=40):
    title(ws, title_f, last)
    note(ws, note_text, last, height=note_h)
    ws.merge_cells(f'A3:{last}3')
    nob(plain(ws, 3, 'A', line3)).font = F_SECTION


def list_rows(ws, cols, kname, prefix, list0, nrows, hid, tot_row, label_col='B', hdr_row=5):
    """k-th listing row shows the 列表 row whose running count kname reaches k.
    cols = (letter, header, width, format, key | callable(i) | 'K', total?)"""
    for colx, h, w, fm, key, tot in cols:
        head(ws, hdr_row, colx, h)
        ws.column_dimensions[colx].width = w
    r1 = list0 + nrows - 1
    for colx, h, w, fm, key, tot in cols:
        total(ws, tot_row, colx, f'=SUM({colx}{list0}:{colx}{r1})' if tot else None, fm)
    total(ws, tot_row, label_col, '合计')
    for k in range(1, nrows + 1):
        x = list0 + k - 1
        helper(ws, x, hid, f'=IFERROR(MATCH({k},{kname},0),0)', INT)
        i = f'${hid}{x}'
        for colx, _, _, fm, key, _ in cols:
            if key == 'K':
                f = f'=IF({i}=0,"",{k})'
            elif callable(key):
                f = f'=IF({i}=0,"",{key(i)})'
            elif fm in (DATE, YMD):
                f = f'=IF({i}=0,"",{nz(f"INDEX({prefix}_{key},{i})")})'
            else:
                f = f'=IF({i}=0,"",INDEX({prefix}_{key},{i}))'
            nob(plain(ws, x, colx, f, fm))
    lined(ws, f'{cols[0][0]}{list0}:{cols[-1][0]}{r1}', f'${hid}{list0}>0')
    ws.column_dimensions[hid].hidden = True
    return r1


def build_xh(ws, r):
    last = 'V'
    listing_head(ws, last, '=公司名&" · 线路汇总"',
                 '每条线路在【首页】起止日期内的车次、净重、预估金额（净重×运价）、应收（按计费吨位、结算运价，扣了磅差扣款）、已结清、实收、未结。'
                 '毛利只算自有车：预估金额－司机工资－装卸车费－车辆当天费用（这辆车这一天的油费、过路费等按趟次平分）；外协车的运费成本没有算。',
                 '="期间："&期间文字&"（在【首页】改）"')
    X = lambda k: (lambda i: f'INDEX(rt_{k},{i})')
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '线路', 30, None, 'name', False), ('C', '商户', 14, None, 'obj', False),
            ('D', '默认结算方式', 11, None, 'pay', False), ('E', '车次', 6, INT, 'n', True), ('F', '其中外协', 6, INT, 'nx', True),
            ('G', '净重', 10, TON, 'net', True), ('H', '预估金额', 12, NUM2, 'amt', True), ('I', '计费吨位', 10, TON, 'tons', True),
            ('J', '应收金额', 12, NUM2, 'due', True), ('K', '磅差扣款', 9, NUM2, 'dedu', True), ('L', '已结清', 12, NUM2, 'clr', True),
            ('M', '实收金额', 12, NUM2, 'got', True), ('N', '未结', 11, NUM2, lambda i: f'INDEX(rt_due,{i})-INDEX(rt_clr,{i})', True),
            ('O', '其中逾期未结', 11, NUM2, 'od', True), ('P', '司机工资', 10, NUM2, 'wage', True),
            ('Q', '装车费', 9, NUM2, 'loadfee', True), ('R', '卸车费', 9, NUM2, 'unload', True),
            ('S', '车辆当天费用（分摊）', 11, NUM2, 'vds', True),
            ('T', '毛利（预估，自有车）', 12, NUM2,
             lambda i: f'INDEX(rt_amt_own,{i})-INDEX(rt_wage,{i})-INDEX(rt_loadfee,{i})-INDEX(rt_unload,{i})-INDEX(rt_vds,{i})', True),
            ('U', '自有车每车毛利', 10, NUM2,
             lambda i: f'IF(INDEX(rt_n,{i})-INDEX(rt_nx,{i})=0,"",(INDEX(rt_amt_own,{i})-INDEX(rt_wage,{i})-INDEX(rt_loadfee,{i})'
                       f'-INDEX(rt_unload,{i})-INDEX(rt_vds,{i}))/(INDEX(rt_n,{i})-INDEX(rt_nx,{i})))', False),
            ('V', '平均运价', 8, NUM2, lambda i: f'IF(INDEX(rt_net,{i})=0,"",INDEX(rt_amt,{i})/INDEX(rt_net,{i}))', False)]
    ws.row_dimensions[5].height = 30
    r1 = list_rows(ws, cols, 'rt_xk', 'rt', 7, NRT, 'X', 6)
    total(ws, 6, 'V', '=IF(G6=0,"",H6/G6)', NUM2)
    total(ws, 6, 'U', '=IF(E6-F6=0,"",T6/(E6-F6))', NUM2)
    last_row_helper(ws, 'Y', 7, 'MAX(rt_xk)')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!$Y$2)"
    ROWS['xh'] = dict(list0=7, n=NRT)


# ===================================================================================== 运费结算表
def build_jsb(ws, r):
    last = 'R'
    listing_head(ws, last, '=公司名&" · 运费结算表（应收、已收、未收）"',
                 '每个结算对象（平台、商户、没有商户的线路）：期初未收＋本期应收－本期结清＝期末未收。应收按计费吨位×结算运价－磅差扣款；结清＝现金实收'
                 '＋消费金额（油卡）＋扣款－加价（【实收登记】）。逾期未结、未到期是统计表按现在的收款分到车次算的（截止日期以前的车次；'
                 '应结日期＝运输日期＋结算周期，线下约 3 天、线上 T＋10，过了对账日期还没结清＝逾期）。',
                 '="期间："&期间文字&"（在【首页】改）　对账日期："&TEXT(对账日,"yyyy年m月d日")', note_h=52)
    O = lambda k: (lambda i: f'INDEX(ob2_{k},{i})')
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '结算对象', 20, None, 'name', False), ('C', '类型', 6, None, 'type', False),
            ('D', '结算周期', 6, None, 'cycle', False), ('E', '期初未收', 12, NUM2, 'b0', True), ('F', '本期车次', 6, INT, 'n', True),
            ('G', '计费吨位', 10, TON, 'tons', True), ('H', '本期应收', 12, NUM2, 'due', True), ('I', '现金实收', 12, NUM2, 'cash', True),
            ('J', '消费金额（油卡）', 10, NUM2, 'fuel', True), ('K', '扣款', 9, NUM2, 'ded', True), ('L', '加价', 8, NUM2, 'plus', True),
            ('M', '本期结清', 12, NUM2, 'done', True),
            ('N', '期末未收', 12, NUM2, lambda i: f'INDEX(ob2_b0,{i})+INDEX(ob2_due,{i})-INDEX(ob2_done,{i})', True),
            ('O', '其中逾期未结', 11, NUM2, 'od', True), ('P', '未到期', 11, NUM2, 'nd', True),
            ('Q', '最早未结车次', 9, YMD, 'fopen', False), ('R', '最后收款日', 9, YMD, 'lrec', False)]
    for c, h, w, fm, key, tot in cols:
        head(ws, 5, c, h)
        ws.column_dimensions[c].width = w
    ws.row_dimensions[5].height = 30
    list0 = 9
    r1 = list_rows(ws, cols, 'ob2_k', 'ob2', list0, NOB, 'T', 6)
    for x, lab, cond in ((7, '其中线上（平台）', '"平台"'), (8, '其中线下（商户、线路）', '"<>平台"')):
        total(ws, x, 'B', lab)
        for c, h, w, fm, key, tot in cols:
            if tot:
                total(ws, x, c, f'=SUMIFS({c}{list0}:{c}{r1},$C${list0}:$C${r1},{cond})', fm)
            elif c not in 'B':
                total(ws, x, c, None, fm)
    last_row_helper(ws, 'U', list0, 'MAX(ob2_k)')
    cf_bad(ws, f'O{list0}:O{r1}', f'N($O{list0})>0.005')
    ws.freeze_panes = f'C{list0}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!$U$2)"
    ROWS['jsb'] = dict(list0=list0, n=NOB)


# ===================================================================================== 实收统计
def build_sst(ws, r):
    ys, ss = r.ys, r.ss
    last = 'R'
    listing_head(ws, last, '=公司名&" · 实收统计（"&选年&"年）"',
                 '实际收到的运费，跟预估收入分开：预估收入＝净重×运价（每日流水明细的营业收入，全部车次）；应收＝按计费吨位、结算运价算的，扣了磅差扣款；'
                 '实收＝【实收登记】的现金实收＋消费金额（油卡），按收款日期算月份；结清＝实收＋扣款－加价。月末未收＝到月末的应收－到月末的结清。',
                 '="年份："&选年&"年（在【首页】改）"', note_h=46)
    heads(ws, 5, 'A', ['月份', '预估收入（净重×运价）', '应收金额', '其中磅差扣款', '现金实收', '消费金额（油卡）', '实收合计', '扣款',
                       '加价', '结清合计', '月末未收', '预估－实收'], height=30)
    for c, w in zip('ABCDEFGHIJKLMNOPQR', [12, 13, 13, 10, 12, 12, 12, 10, 9, 12, 12, 12, 10, 10, 10, 10, 11, 11]):
        ws.column_dimensions[c].width = w
    for m in range(1, 13):
        x = 5 + m
        ym = f'选年*100+{m}'
        me = f'DATE(选年,{m}+1,0)'
        nob(plain(ws, x, 'A', f'{m}月'))
        f = {
            'B': f'=SUMIFS({ys("amt")},{ys("ym")},{ym})', 'C': f'=SUMIFS({ys("due")},{ys("ym")},{ym})',
            'D': f'=SUMIFS({ys("dedu")},{ys("ym")},{ym})', 'E': f'=SUMIFS({ss("cash")},{ss("ym")},{ym})',
            'F': f'=SUMIFS({ss("fuel")},{ss("ym")},{ym})', 'G': f'=E{x}+F{x}', 'H': f'=SUMIFS({ss("deduct")},{ss("ym")},{ym})',
            'I': f'=SUMIFS({ss("plus")},{ss("ym")},{ym})', 'J': f'=SUMIFS({ss("done")},{ss("ym")},{ym})',
            'K': f'=SUMIFS({ys("due")},{ys("date_u")},"<="&{me})-SUMIFS({ss("done")},{ss("date_u")},"<="&{me})',
            'L': f'=B{x}-G{x}',
        }
        for c, v in f.items():
            money(ws, x, c, v)
    total(ws, 18, 'A', '全年合计')
    for c in 'BCDEFGHIJL':
        total(ws, 18, c, f'=SUM({c}6:{c}17)', NUM2)
    total(ws, 18, 'K', '=K17', NUM2)
    lined(ws, 'A6:L17', 'TRUE')
    # ---- by 结算对象 × 月
    a0 = 21
    section(ws, a0 - 1, '每个结算对象每月实收（现金＋油卡，按收款日期）')
    ws.row_dimensions[a0].height = 30
    O = lambda k: (lambda i: f'INDEX(ob2_{k},{i})')
    cols = ([('A', '序号', None, INT, 'K', False), ('B', '结算对象', None, None, 'name', False), ('C', '类型', None, None, 'type', False)] +
            [(CL(3 + m), f'{m}月', None, NUM2, f'm{m}', True) for m in range(1, 13)] +
            [('P', '全年实收', None, NUM2, lambda i: '+'.join(f'INDEX(ob2_m{m},{i})' for m in range(1, 13)), True),
             ('Q', '全年扣款', None, NUM2, 'yded', True), ('R', '全年结清', None, NUM2, 'ydone', True)])
    for c, h, w, fm, key, tot in cols:
        head(ws, a0, c, h)
    list0 = a0 + 2
    r1 = list0 + N_SA - 1
    total(ws, a0 + 1, 'B', '合计')
    for c, h, w, fm, key, tot in cols:
        if tot:
            total(ws, a0 + 1, c, f'=SUM({c}{list0}:{c}{r1})', fm)
        elif c != 'B':
            total(ws, a0 + 1, c)
    for k in range(1, N_SA + 1):
        x = list0 + k - 1
        helper(ws, x, 'T', f'=IFERROR(MATCH({k},ob2_yk,0),0)', INT)
        i = f'$T{x}'
        for c, h, w, fm, key, tot in cols:
            if key == 'K':
                f = f'=IF({i}=0,"",{k})'
            elif callable(key):
                f = f'=IF({i}=0,"",{key(i)})'
            else:
                f = f'=IF({i}=0,"",INDEX(ob2_{key},{i}))'
            nob(plain(ws, x, c, f, fm))
    lined(ws, f'A{list0}:R{r1}', f'$T{list0}>0')
    # ---- receipts of the selected month
    c0 = r1 + 3
    section(ws, c0 - 1, '="本月收款明细（"&期间&"）"')
    hdr = ['序号', '收款日期', '结算对象', '结算批次/运单号', '车牌号（运单）', '运输日期（运单）', '车次', '吨位', '运费金额（对方算的）',
           '扣款合计', '加价', '结算金额', '消费金额（油卡）', '现金实收', '收款账户', '收款凭证', '备注']
    heads(ws, c0, 'A', hdr, height=30)
    src = [None, 'date_u', 'obj', 'waybill', 'plate', 'tdate', 'trips', 'tons', 'gross', 'deduct', 'plus', 'settle', 'fuel', 'cash',
           'acct', 'voucher', 'note']
    l0 = c0 + 2
    l1 = l0 + N_SC - 1
    total(ws, c0 + 1, 'B', '合计')
    for j, key in enumerate(src):
        c = CL(1 + j)
        if key in ('trips', 'tons', 'gross', 'deduct', 'plus', 'settle', 'fuel', 'cash'):
            total(ws, c0 + 1, c, f'=SUM({c}{l0}:{c}{l1})', INT if key == 'trips' else NUM2)
        elif c != 'B':
            total(ws, c0 + 1, c)
    for k in range(1, N_SC + 1):
        x = l0 + k - 1
        helper(ws, x, 'T', f'=IFERROR(MATCH({k},sd_k,0),0)', INT)
        i = f'$T{x}'
        for j, key in enumerate(src):
            c = CL(1 + j)
            if key is None:
                f, fm = f'=IF({i}=0,"",{k})', INT
            elif key in ('date_u',):
                f, fm = f'=IF({i}=0,"",INDEX({ss(key)},{i}))', YMD
            elif key == 'tdate':
                f, fm = f'=IF({i}=0,"",{nz(f"INDEX({ss(key)},{i})")})', YMD
            elif key in ('trips', 'tons', 'gross', 'deduct', 'plus', 'settle', 'fuel', 'cash'):
                f, fm = f'=IF({i}=0,"",{nz(f"INDEX({ss(key)},{i})")})', INT if key == 'trips' else NUM2
            else:
                f, fm = f'=IF({i}=0,"",INDEX({ss(key)},{i})&"")', None
            nob(plain(ws, x, c, f, fm))
    lined(ws, f'A{l0}:Q{l1}', f'$T{l0}>0')
    ws.column_dimensions['T'].hidden = True
    helper(ws, 2, 'U', f'={l0 - 1}+MAX(1,MAX(sd_k))', INT)
    ws.column_dimensions['U'].hidden = True
    ws.freeze_panes = 'B6'
    landscape(ws)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${l1},'{t}'!$U$2)"
    ROWS['sst'] = dict(months=6, obj0=list0, rec0=l0)


# ===================================================================================== 月度汇总表
def build_yh(ws, r):
    ys, fy, ss = r.ys, r.fy, r.ss
    last = 'Q'
    listing_head(ws, last, '=公司名&" · 月度运营汇总（"&选年&"年）"',
                 'B～N 跟每日流水明细一样只算自有车（营业收入、毛利是预估）；O～Q 是全部车次的应收、实收（按收款月）和月末未收。'
                 '总其他支出＝停车费＋维修保养＋罚款/违章＋其他杂费；单车平均毛利＝总毛利÷那个月出车的车辆数。',
                 '="年份："&选年&"年（在【首页】改）"')
    hdr = ['统计月份', '总营业收入（元，预估）', '司机工资', '装卸车费', '总能源费用（元）', '总过路费（元）', '总其他支出（元）', '总支出（元）',
           '总毛利（元，预估）', '总趟次', '总载重吨数', '总里程（km）', '出车车辆', '单车平均毛利（元）', '应收金额（全部车次）',
           '实收金额（收款月）', '月末未收']
    heads(ws, 5, 'A', hdr, height=44)
    for c, w in zip('ABCDEFGHIJKLMNOPQ', [9, 14, 11, 11, 12, 11, 11, 13, 13, 7, 11, 10, 7, 12, 14, 14, 13]):
        ws.column_dimensions[c].width = w
    for m in range(1, 13):
        x = 5 + m
        ym = f'选年*100+{m}'
        t = f'{ys("ym")},{ym},{ys("own")},1'
        fm_ = f'{fy("ym")},{ym}'
        me = f'DATE(选年,{m}+1,0)'
        nob(plain(ws, x, 'A', f'{m}月'))
        f = {
            'B': f'=SUMIFS({ys("amt")},{t})', 'C': f'=SUMIFS({ys("wage")},{t})',
            'D': f'=SUMIFS({ys("loadfee")},{t})+SUMIFS({ys("unload")},{t})',
            'E': f'=SUMIFS({fy("fuel")},{fm_})', 'F': f'=SUMIFS({fy("toll")},{fm_})',
            'G': '=' + '+'.join(f'SUMIFS({fy(k)},{fm_})' for k in ('park', 'repair', 'fine', 'misc')),
            'H': f'=SUM(C{x}:G{x})', 'I': f'=B{x}-H{x}', 'J': f'=COUNTIFS({t})', 'K': f'=SUMIFS({ys("net")},{t})',
            'L': f'=SUMIFS({fy("km")},{fm_})', 'M': f'=COUNTIF(vh_t{m},">0")', 'N': f'=IF(M{x}=0,"",I{x}/M{x})',
            'O': f'=SUMIFS({ys("due")},{ys("ym")},{ym})', 'P': f'=SUMIFS({ss("cash")},{ss("ym")},{ym})+SUMIFS({ss("fuel")},{ss("ym")},{ym})',
            'Q': f'=SUMIFS({ys("due")},{ys("date_u")},"<="&{me})-SUMIFS({ss("done")},{ss("date_u")},"<="&{me})',
        }
        for c, v in f.items():
            money(ws, x, c, v, INT if c in 'JLM' else NUM2)
    total(ws, 18, 'A', '全年合计')
    for c in 'BCDEFGHIJKLOP':
        total(ws, 18, c, f'=SUM({c}6:{c}17)', INT if c in 'JL' else NUM2)
    total(ws, 18, 'M', '=SUMPRODUCT((' + '+'.join(f'vh_t{m}' for m in range(1, 13)) + '>0)*1)', INT)
    total(ws, 18, 'N', '=IF(M18=0,"",I18/M18)', NUM2)
    total(ws, 18, 'Q', '=Q17', NUM2)
    lined(ws, 'A6:Q17', 'TRUE')
    ws.freeze_panes = 'B6'
    landscape(ws)
    ROWS['yh'] = dict(m0=6)


# ===================================================================================== 单车月度汇总表
def build_dc(ws, r):
    last = 'Q'
    listing_head(ws, last, '=公司名&" · 单车月度汇总（"&期间&"）"',
                 '自有车（【基础资料】②车辆，类型不是外协）每辆一行：营业收入、毛利是预估；支出＝司机工资＋装卸车费＋【每日费用登记】的费用；'
                 '出勤天数＝有趟次的天数；车辆状态：这个月【每日费用登记】有故障维修、停用的写出来，没有就是②车辆的状态。下面是全年每个月的毛利。',
                 '="月份："&期间&"（在【首页】改）"')
    V = lambda k: (lambda i: f'INDEX(vh_{k},{i})')
    cols = [('A', '统计月份', 9, None, lambda i: '选月&"月"', False), ('B', '车辆号牌', 9, None, 'plate', False),
            ('C', '总营业收入（元，预估）', 13, NUM2, 'amt', True), ('D', '司机工资', 10, NUM2, 'wage', True),
            ('E', '装卸车费', 10, NUM2, 'lu', True), ('F', '能源费用', 10, NUM2, 'fuel', True), ('G', '过路费', 9, NUM2, 'toll', True),
            ('H', '其他费用', 9, NUM2, 'oth', True),
            ('I', '总支出（元）', 12, NUM2, lambda i: '+'.join(f'INDEX(vh_{k},{i})' for k in ('wage', 'lu', 'fuel', 'toll', 'oth')), True),
            ('J', '总毛利（元，预估）', 12, NUM2,
             lambda i: f'INDEX(vh_amt,{i})-(' + '+'.join(f'INDEX(vh_{k},{i})' for k in ('wage', 'lu', 'fuel', 'toll', 'oth')) + ')', True),
            ('K', '总趟次', 6, INT, 'n', True), ('L', '总载重吨数', 10, TON, 'net', True), ('M', '总里程（km）', 9, INT, 'km', True),
            ('N', '出勤天数', 6, INT, 'days', True), ('O', '车辆状态', 16, None, 'state', False), ('P', '备注', 24, None, 'note', False)]
    for c, h, w, fm, key, tot in cols:
        head(ws, 5, c, h)
        ws.column_dimensions[c].width = w
    ws.row_dimensions[5].height = 30
    r1 = list_rows(ws, cols, 'vh_k', 'vh', 7, N_CL, 'S', 6, label_col='B')
    ws['A6'] = None
    # ---- 12 months
    b0 = r1 + 3
    section(ws, b0 - 1, '="全年每个月的毛利（"&选年&"年，预估）"')
    heads(ws, b0, 'A', ['序号', '车辆号牌'] + [f'{m}月' for m in range(1, 13)] + ['全年'], height=22)
    l0 = b0 + 2
    l1 = l0 + N_CL - 1
    total(ws, b0 + 1, 'B', '合计')
    total(ws, b0 + 1, 'A')
    for m in range(1, 14):
        c = CL(2 + m)
        total(ws, b0 + 1, c, f'=SUM({c}{l0}:{c}{l1})', NUM2)
    for k in range(1, N_CL + 1):
        x = l0 + k - 1
        helper(ws, x, 'S', f'=IFERROR(MATCH({k},vh_k,0),0)', INT)
        i = f'$S{x}'
        nob(plain(ws, x, 'A', f'=IF({i}=0,"",{k})', INT))
        nob(plain(ws, x, 'B', f'=IF({i}=0,"",INDEX(vh_plate,{i}))'))
        for m in range(1, 13):
            nob(plain(ws, x, CL(2 + m), f'=IF({i}=0,"",INDEX(vh_g{m},{i}))', NUM2))
        nob(plain(ws, x, 'O', f'=IF({i}=0,"",SUM(C{x}:N{x}))', NUM2))
    lined(ws, f'A{l0}:O{l1}', f'$S{l0}>0')
    ws.column_dimensions['S'].hidden = True
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['dc'] = dict(list0=7, grid0=l0)


# ===================================================================================== 司机工资汇总
def build_gz(ws, r):
    last = 'H'
    listing_head(ws, last, '=公司名&" · 司机工资汇总（"&期间&"）"',
                 '自有车的趟次按【车辆运输统计表】的司机算：司机工资是按趟次带的（【基础资料】月度单价，个别车次在统计表改过的照改的算）。'
                 '出车天数＝有趟次的天数；车辆是这个月第一趟开的车。借支、扣款（例如矸石没卸净要扣的）现在没有登记的地方，发工资时另外扣。',
                 '="月份："&期间&"（在【首页】改）"')
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '司机', 10, None, 'name', False), ('C', '车辆（本月第一趟）', 10, None, 'plate', False),
            ('D', '出车天数', 8, INT, 'days', True), ('E', '趟次', 7, INT, 'n', True), ('F', '载重吨数', 11, TON, 'net', True),
            ('G', '司机工资', 12, NUM2, 'wage', True), ('H', '每趟平均', 10, NUM2,
                                                          lambda i: f'IF(INDEX(dr2_n,{i})=0,"",INDEX(dr2_wage,{i})/INDEX(dr2_n,{i}))', False)]
    for c, h, w, fm, key, tot in cols:
        head(ws, 5, c, h)
        ws.column_dimensions[c].width = w
    ws.row_dimensions[5].height = 30
    r1 = list_rows(ws, cols, 'dr2_k', 'dr2', 7, N_DR, 'J', 6)
    last_row_helper(ws, 'K', 7, 'MAX(dr2_k)')
    ws.freeze_panes = 'C7'
    landscape(ws, portrait=True)
    ws.print_title_rows = '5:5'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!$K$2)"
    ROWS['gz'] = dict(list0=7)


# ===================================================================================== 首页
def build_home(ws, r):
    ys, fy, ss = r.ys, r.fy, r.ss
    title(ws, '=公司名&" · 运输车辆追踪管理（报表本）"', 'H')
    ws['A2'] = '录入本连接：'
    ws['A2'].font = F_TOTAL
    ws.merge_cells('B2:H2')
    ws['B2'] = (f'=IF(ISERROR({r.misc(5)}),"✘ 找不到录入本：两本要放在同一个资料夹、文件名别改；先打开录入本，再打开这本点「更新链接」",'
                f'"✔ 录入本已连上（数取自 {ENTRY_FILE}）；最后一趟："&IF(末运输日=0,"还没有",TEXT(末运输日,"yyyy年m月d日"))'
                f'&"，最后一笔收款："&IF(末收款日=0,"还没有",TEXT(末收款日,"yyyy年m月d日"))'
                f'&"；统计表已记 "&SUM({r.ys("ok")})&" 车（最多 {N_YS} 车"&IF(SUM({r.ys("ok")})>{N_YS - 500},"，快满了","")&"）")')
    cf_bad(ws, 'B2', 'LEFT($B$2,1)="✘"')
    ws.merge_cells('A3:H3')
    ws['A3'] = ('用法：车次、费用、收款都在录入本记（车辆运输统计表最常用），这本只看报表。年份、月份空着＝最后一趟那个月（每日流水明细、'
                '单车汇总、司机工资、实收统计看这个）；起始、截止日期空着＝那个月（线路汇总、运费结算表、线路明细看这个）。')
    ws['A3'].font, ws['A3'].alignment = F_NOTE, A_WRAP
    ws.row_dimensions[3].height = 32
    for c, lab in (('A', '年份'), ('C', '月份'), ('E', '起始日期'), ('G', '截止日期')):
        nob(plain(ws, 4, c, lab)).font = F_TOTAL
        ws[f'{c}4'].alignment = Alignment(horizontal='right')
    ws.merge_cells('A5:H5')
    nob(plain(ws, 5, 'A', '="现在看："&期间&"；起止："&期间文字&"；对账日期（算逾期）："&TEXT(对账日,"yyyy年m月d日")')).font = F_SECTION
    for c, w in zip('ABCDEFGH', [30, 15, 15, 4, 30, 15, 15, 30]):
        ws.column_dimensions[c].width = w
    # ---- left: 本月（自有车，预估）
    heads(ws, 7, 'A', ['本月（自有车，预估）', '金额', '说明'], height=22)
    t = f'{ys("ym")},选月键,{ys("own")},1'
    fm_ = f'{fy("ym")},选月键'
    left = [('趟次', f'=COUNTIFS({t})', INT, '另有外协车 "&COUNTIFS(ys_ym,选月键,ys_own,0)&" 趟'),
            ('载重吨数（净重）', f'=SUMIFS({ys("net")},{t})', TON, None),
            ('营业收入（预估）', f'=SUMIFS({ys("amt")},{t})', NUM2, '净重×运价'),
            ('司机工资', f'=SUMIFS({ys("wage")},{t})', NUM2, None),
            ('装车费、卸车费', f'=SUMIFS({ys("loadfee")},{t})+SUMIFS({ys("unload")},{t})', NUM2, None),
            ('能源、过路、停车、维修、罚款、杂费', f'=SUMIFS({fy("total")},{fm_})', NUM2, '每日费用登记'),
            ('毛利（预估）', '=B10-B11-B12-B13', NUM2, '看【每日流水明细】【单车月度汇总表】')]
    for n_, (lab, f, fm, note_) in enumerate(left):
        x = 8 + n_
        plain(ws, x, 'A', lab)
        plain(ws, x, 'B', f, fm)
        plain(ws, x, 'C', ('="' + note_ + '"') if note_ and '&' in note_ else (note_ or '')).font = F_HELPER
    # ---- right: 应收和实收（起止）
    heads(ws, 7, 'E', ['应收和实收（起止日期内）', '金额', '说明'], height=22)
    jr = ROWS['jsb']
    J = lambda c, row=6: f"='{JSB}'!{c}{row}"
    right = [('期初未收', J('E'), '起始日期以前的车次没收完的'),
             ('本期应收', J('H'), '计费吨位×运价－磅差扣款'),
             ('本期结清（实收＋扣款－加价）', J('M'), '看【实收统计】'),
             ('其中实收（现金＋油卡）', f"='{JSB}'!I6+'{JSB}'!J6", None),
             ('期末未收', J('N'), '看【运费结算表】'),
             ('其中逾期未结', J('O'), '过了应结日期还没结清'),
             ('线上（平台）期末未收', J('N', 7), None),
             ('线下期末未收', J('N', 8), None)]
    for n_, (lab, f, note_) in enumerate(right):
        x = 8 + n_
        plain(ws, x, 'E', lab)
        plain(ws, x, 'F', f, NUM2)
        plain(ws, x, 'G', note_ or '').font = F_HELPER
        ws.merge_cells(f'G{x}:H{x}')
    cf_bad(ws, 'F13', 'N($F$13)>0.005')
    # ---- alerts
    a0 = 18
    section(ws, a0 - 1, '要处理的（有数字就去看）')
    heads(ws, a0, 'A', ['提示', '笔数', '金额', '', '去哪里看、怎么处理'], height=22)
    ws.merge_cells(f'E{a0}:H{a0}')
    alerts = [
        ('统计表有红字的车次', f'=SUM({ys("err")})', None, '录入本【车辆运输统计表】问题提示是红字的行（线路认不出来、没有运价、日期不对……）'),
        ('线路认不出来的车次', f'=COUNTIFS({ys("ok")},1,{ys("route_i")},0)', f'=SUMIFS({ys("amt")},{ys("ok")},1,{ys("route_i")},0)',
         '【基础资料】④线路加上这一车的发货地＋收货地（或在统计表「线路」直接选）'),
        ('没有运价的车次', f'=COUNTIFS({ys("ok")},1,{ys("rate")},"")', None, '【基础资料】⑤月度单价设这条线路（或在统计表直接填运价）'),
        ('逾期未结的车次', f'=COUNTIFS({ys("opn")},1,{ys("duedate")},"<"&对账日)',
         f'=SUMIFS({ys("due")},{ys("opn")},1,{ys("duedate")},"<"&对账日)-SUMIFS({ys("clr")},{ys("opn")},1,{ys("duedate")},"<"&对账日)',
         '看【运费结算表】；收到钱记【实收登记】'),
        ('每日费用登记有红字', f'=SUM({fy("err")})', None, '日期、车牌、金额不对'),
        ('实收登记有红字', f'=SUM({ss("err")})', None, '结算对象没选或不在清单、金额不是数字'),
        ('基础资料有红字', f"=SUM({r.js('err')})+SUM({r.xl('err')})+SUM({r.c(JC, DJc['err'], DJ0, DJ1)})", None,
         '结算方式、线路、月度单价的问题提示'),
    ]
    for n_, (lab, fa, fb, note_) in enumerate(alerts):
        x = a0 + 1 + n_
        plain(ws, x, 'A', lab)
        plain(ws, x, 'B', fa, INT)
        plain(ws, x, 'C', fb, NUM2)
        ws.merge_cells(f'E{x}:H{x}')
        plain(ws, x, 'E', note_, wrap=True).font = F_HELPER
        cf_bad(ws, f'B{x}', f'N($B${x})>0')
    # ---- sheet index
    i0 = a0 + len(alerts) + 3
    section(ws, i0 - 1, '报表（点名字跳过去）')
    idx = [(LS, '照原来的格式，选的那个月每车每趟一行，营业收入、毛利是预估'),
           (XM, '原来的线路子表：选线路、结算对象、日期，按线路分组列车次，可以打印对账'),
           (XH, '每条线路的车次、预估金额、应收、实收、未结、毛利'),
           (JSB, '每个平台、商户的应收、已收、未收、逾期'),
           (SST, '每月实收（跟预估分开），每个结算对象每月实收，本月收款明细'),
           (YH, '全年每月营业收入、支出、毛利、趟次，加应收、实收'),
           (DC, '每辆车这个月的收入、支出、毛利、趟次、出勤天数，全年每月毛利'),
           (GZ, '每个司机这个月的趟次、出车天数、工资')]
    for n_, (sh, desc) in enumerate(idx):
        x = i0 + n_
        c = ws.cell(x, 1, sh)
        c.hyperlink = f"#'{sh}'!A1"
        c.font = F_LINK
        ws.merge_cells(f'B{x}:H{x}')
        plain(ws, x, 'B', desc).border = Border()
    ws.freeze_panes = 'A6'
    landscape(ws, portrait=True)
    ROWS['home'] = dict(alerts=a0 + 1, left=8, right=8)
