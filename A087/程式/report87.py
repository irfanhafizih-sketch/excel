"""Build A087-2_报表本.xlsx: every report reads the entry book (A087-1) through short names (ext=True: '[1]表名'! external
references; ext=False: local references, for the merged test copy).
首页, 利润表 (五个核算单位＋抵销＋合计, 本月和本年), 业务线经营, 月度利润 (选一条业务线／单位看 12 个月), 资产负债表, 订单利润,
应收账款, 客户分析, 往来余额, 资金报表, 共同费用分摊, 发票汇总, 利润与现金差异, 使用说明 + hidden 底稿 (ledger87)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from rbase87 import *
import ledger87 as L
import guide87

TABS = {HOME: TAB_NAVY, LR: TAB_GREEN, YW: TAB_GREEN, YD: TAB_GREEN, ZC: TAB_GREEN, DLR: TAB_BLUE, YS: TAB_BLUE, KF: TAB_BLUE,
        WL: TAB_ORANGE, ZB: TAB_ORANGE, FT: TAB_PURPLE, FPH: TAB_PURPLE, CX: TAB_PURPLE, SM: TAB_GRAY}
UNIT_BUCKETS = {1: (1, 2), 2: (3,), 3: (4,), 4: (5,), 5: (6,)}
LIST0 = 8                # first list row of the list reports


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    for n in VISIBLE:
        s[n].sheet_properties.tabColor = TABS[n]
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    home_names(s[HOME], r)
    # selectors that live on their own sheets (defined before the 底稿 use them)
    _selectors(s, r)
    L.build_md(s[MDG], r)
    L.build_od(s[ODG], r)
    L.build_wd(s[WDG], r)
    L.build_ud(s[UDG], r)
    L.build_kd(s[KDG], r)
    L.build_zd(s[ZDG], r)
    build_home(s[HOME], r)
    build_pl(s[LR], r)
    build_yw(s[YW], r)
    build_yd(s[YD], r)
    build_bs(s[ZC], r)
    build_orders(s[DLR], r)
    build_ar(s[YS], r)
    build_cus(s[KF], r)
    build_parties(s[WL], r)
    build_cash(s[ZB], r)
    build_share(s[FT], r)
    build_inv(s[FPH], r)
    build_cx(s[CX], r)
    guide87.report_guide(s[SM])
    for n in REPORT_SHEETS:
        s[n].sheet_view.showGridLines = n in HIDDEN
    entry_names = set(wb.defined_names.keys()) if not ext else set()
    for k, v in NAMES.items():
        assert k not in entry_names, f'report name {k} clashes with an entry-book name'
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def dv_local(ws, items, ref):
    d = DataValidation(type='list', formula1='"' + ','.join(items) + '"', allow_blank=True)
    d.showErrorMessage = True
    ws.add_data_validation(d)
    d.add(ref)


def _selectors(s, r):
    """sheet-level selectors: 订单利润 D3 (本月／本年), 客户分析 D3 (本月／本年), 月度利润 B3 (看哪条业务线／单位)"""
    for sh in (DLR, KF):
        ws = s[sh]
        inp(ws, 3, 'D', '本月')
        dv_local(ws, ['本月', '本年'], 'D3')
    nm('订单期间', f"IF(TRIM('{DLR}'!$D$3&\"\")=\"本年\",2,1)")
    nm('客户起', f"IF(TRIM('{KF}'!$D$3&\"\")=\"本年\",MAX(年初,开账日期),MAX(月初,开账日期))")
    nm('客户止', '月末')
    ws = s[YD]
    inp(ws, 3, 'B', '合计')
    views = LINES + ['家纺非主营', '办公室', '待分配', '合计']
    dv_local(ws, views, 'B3')
    nm('月度看', f"IFERROR(MATCH(TRIM('{YD}'!$B$3&\"\"),{{{','.join(chr(34) + v + chr(34) for v in views)}}},0),8)")


def mb_month(b, key, m):
    """block B value of bucket b, line key, month m (1..12) or 0 = 年前"""
    rr = L.mb_row(b, key)
    return f"'{MDG}'!${L.MB_COL[m]}${rr}"


def mb_now(b, key):
    """this month (选月) and this year (1..选月) of bucket b / line key"""
    rr = L.mb_row(b, key)
    rngm = f"'{MDG}'!${L.MB_COL[1]}${rr}:${L.MB_COL[12]}${rr}"
    return f'SUMIFS({rngm},md_mon,选月)', f'SUMIFS({rngm},md_mon,"<="&选月)'


def unit_val(u, key, which):
    """which: 0 = 本月, 1 = 本年"""
    return '+'.join(mb_now(b, key)[which] for b in UNIT_BUCKETS[u])


def section_row(ws, row, text, last):
    ws.merge_cells(f'A{row}:{last}{row}')
    c = ws.cell(row, 1, text)
    c.font = F_SECTION


# ===================================================================================== 首页
def build_home(ws, r):
    title(ws, '', 'J')
    ws['A1'] = '=公司名&" · 经营总览（"&期间&"）"'
    plain(ws, 4, 'A', '年份').border = Border()
    plain(ws, 4, 'C', '月份').border = Border()
    note(ws, '黄格选年份、月份（空着＝最后一笔记录的那个月），所有报表跟着变。先打开录入本，再打开这一本点「更新链接」。'
             '利润是按订单的收入确认日、费用的归属月份算的（不是收付款）；资金是账户实际的钱。', 'J', row=2, height=36)
    ws['F4'] = '="期间："&期间&"（"&TEXT(月初,"yyyy-mm-dd")&" 至 "&TEXT(月末,"yyyy-mm-dd")&"）"'
    ws['F4'].font = F_PLAIN
    ws['A3'] = (f'=IF(ISNUMBER({r.jch(5)}),"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"，税费口径："&IF(税费口径=2,"实缴","暂估")&"）",'
                f'"✘ 没读到录入本：先打开 {ENTRY_FILE}，再点「更新链接」")')
    ws['A3'].font = F_WARN
    widths(ws, {'A': 22, 'B': 14, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 14})
    # ① 核算单位
    row = 6
    section_row(ws, row, '① 各核算单位（利润按权责；资金、应收、应付是月末）', 'J')
    heads(ws, row + 1, 'A', ['核算单位', '本月营业收入', '本月净利润', '本年营业收入', '本年净利润', '月末资金（账户）', '月末应收', '月末应付',
                             '月末板块往来', '核对'], height=36)
    ud = lambda key, u: f"'{UDG}'!${L.UD_COL[(u, 'e')]}${L.ud_row(key)}"
    revk = ('rev_full', 'rev_net', 'rev_ic', 'rev_oth')
    for i, u in enumerate(range(1, 7)):
        x = row + 2 + i
        name = (UNITS + ['合计'])[u - 1]
        plain(ws, x, 'A', name)
        if u <= 5:
            rev = lambda w: '+'.join(unit_val(u, k, w) for k in revk)
            np_ = lambda w: unit_val(u, 'np', w)
        else:
            rev = lambda w: '+'.join(unit_val(v, k, w) for v in range(1, 6) for k in revk) + '-(' + '+'.join(unit_val(v, 'rev_ic', w) for v in range(1, 6)) + ')'
            np_ = lambda w: '+'.join(unit_val(v, 'np', w) for v in range(1, 6))
        plain(ws, x, 'B', f'=ROUND({rev(0)},2)', MONEY)
        plain(ws, x, 'C', f'=ROUND({np_(0)},2)', MONEY)
        plain(ws, x, 'D', f'=ROUND({rev(1)},2)', MONEY)
        plain(ws, x, 'E', f'=ROUND({np_(1)},2)', MONEY)
        plain(ws, x, 'F', f'={ud("cash", u)}', MONEY)
        plain(ws, x, 'G', f'={ud("ar", u)}-{ud("adv", u)}', MONEY)
        plain(ws, x, 'H', f'={ud("ap", u)}-{ud("pre", u)}', MONEY)
        plain(ws, x, 'I', f'={ud("icn", u)}' if u <= 5 else f'={ud("icr", u)}-{ud("icp", u)}', MONEY)
        plain(ws, x, 'J', f'=IF(ABS({ud("chk", u)})<0.01,"✔ 平","✘ 差 "&TEXT({ud("chk", u)},"#,##0.00"))')
    for x in (row + 2 + 5,):
        for col in 'ABCDEFGHIJ':
            ws[f'{col}{x}'].font = F_TOTAL
    ROWS['home_units'] = row + 2
    # ② 业务线
    row = 16
    section_row(ws, row, '② 四条业务线', 'J')
    heads(ws, row + 1, 'A', ['业务线', '负责人', '本月订单数', '本月销售额', '本月净利润', '本年订单数', '本年销售额', '本年净利润',
                             '本年毛利', '本年共同费用分摊'], height=36)
    d = r.dd
    for b in range(1, 5):
        x = row + 1 + b
        plain(ws, x, 'A', LINES[b - 1])
        plain(ws, x, 'B', f'=INDEX({r.bl("boss")},{b})&""')
        for col, lo, kind in (('C', '月初', 'n'), ('D', '月初', 's'), ('F', '年初', 'n'), ('G', '年初', 's')):
            per_ = f'{d("date_u")},">="&{lo},{d("date_u")},"<="&月末'
            if kind == 'n':
                plain(ws, x, col, f'=COUNTIFS({d("first")},1,{d("ok")},1,{d("line_i")},{b},{per_})', INT)
            else:
                plain(ws, x, col, f'=SUMIFS({d("amt")},{d("ok")},1,{d("line_i")},{b},{per_})', MONEY)
        plain(ws, x, 'E', f'=ROUND({mb_now(b, "np")[0]},2)', MONEY)
        plain(ws, x, 'H', f'=ROUND({mb_now(b, "np")[1]},2)', MONEY)
        plain(ws, x, 'I', f'=ROUND({mb_now(b, "gp")[1]},2)', MONEY)
        plain(ws, x, 'J', f'=ROUND({mb_now(b, "share")[1]},2)', MONEY)
    ROWS['home_lines'] = row + 2
    # ③ 要处理的问题
    row = 23
    section_row(ws, row, '③ 要处理的问题', 'J')
    heads(ws, row + 1, 'A', ['录入表', '红字（要改）', '注意（看一下）'], height=30)
    tips = [('订单明细', DD), ('费用登记', FY), ('资金流水', ZJ), ('资金分配', FP), ('期初余额', QC), ('销项发票', XP), ('进项发票', JP),
            ('往来单位', DW)]
    ROWS['home_tips'] = row + 2
    ROWS['home_tip_sheets'] = [t[1] for t in tips]
    for i, (label, sh) in enumerate(tips):
        x = row + 2 + i
        t = r.tip(sh)
        plain(ws, x, 'A', label)
        plain(ws, x, 'B', f'=SUMPRODUCT(({t}<>"")*(LEFT({t},2)<>"注意")*(LEFT({t},1)<>"（"))', INT)
        plain(ws, x, 'C', f'=SUMPRODUCT(--(LEFT({t},2)="注意"))', INT)
    cf_bad(ws, f'B{row + 2}:B{row + 1 + len(tips)}', f'B{row + 2}>0')
    cf_remind(ws, f'C{row + 2}:C{row + 1 + len(tips)}', f'C{row + 2}>0')
    # other checks (right side)
    heads(ws, row + 1, 'E', ['检查', '', '', '', '数量', '金额'], height=30)
    ws.merge_cells(f'E{row + 1}:H{row + 1}')
    z, f_, y, q = r.zj, r.fp, r.fy, r.qc
    checks = [
        ('流水没写业务线、也没对上订单（待分配）', f'=SUMPRODUCT(({z("own_u")}=5)*(ABS({z("own")})>0.005))+SUMPRODUCT(({f_("unit_i")}=5)*({f_("ok")}=1))',
         f'=ROUND(SUMPRODUCT(ABS({z("own")})*({z("own_u")}=5))+SUMPRODUCT(ABS({f_("cash")})*({f_("unit_i")}=5)),2)'),
        ('资金分配没分完或分超了的流水', f'=SUMPRODUCT(({z("alloc_u")}>0)*(ABS({z("alloc_u")}-ABS({z("gross")}))>0.005))',
         f'=ROUND(SUMPRODUCT(({z("alloc_u")}>0)*(ABS({z("alloc_u")}-ABS({z("gross")}))>0.005)*(ABS({z("gross")})-{z("alloc_u")})),2)'),
        ('还没冲掉的暂估费用', f'=COUNTIFS({y("est")},1,{y("live")},1)', f'=SUMIFS({y("amt_u")},{y("est")},1)'),
        ('本期订单利润「待核」（还没有成本）', '=COUNTIF(od_status,"待核")', '=SUMIFS(od_amt,od_status,"待核")'),
        ('结账以后补登到已结账月份的', (f'=IF(已结账日=0,0,SUMPRODUCT(({y("live")}=1)*({y("rd")}<=已结账日)*({y("date_u")}>已结账日))'
                                       f'+SUMPRODUCT(({z("ok")}=1)*({z("kind")}>={K["订单费用"]})*({z("kind")}<={K["税费"]})*({z("rd")}<=已结账日)*({z("date_u")}>已结账日)))'),
         (f'=IF(已结账日=0,0,ROUND(SUMPRODUCT({y("amt_u")}*({y("rd")}<=已结账日)*({y("date_u")}>已结账日))'
          f'-SUMPRODUCT({z("own")}*({z("kind")}>={K["订单费用"]})*({z("kind")}<={K["税费"]})*({z("rd")}<=已结账日)*({z("date_u")}>已结账日)),2))')),
        ('本年有共同费用、没设分摊比例的月份', f'=SUMPRODUCT((md_ym>=年初码)*(md_ym<=年月码)*(ABS(md_pool)>0.005)*(md_ok=0))', '=""'),
        ('期初板块往来加起来不是 0', f'=IF(ABS(SUM({q("ic")}))>0.005,1,0)', f'=ROUND(SUM({q("ic")}),2)'),
    ]
    ROWS['home_checks'] = row + 2
    for i, (label, n, amt) in enumerate(checks):
        x = row + 2 + i
        ws.merge_cells(f'E{x}:H{x}')
        plain(ws, x, 'E', label)
        plain(ws, x, 'I', n, INT)
        plain(ws, x, 'J', amt, MONEY)
    cf_remind(ws, f'I{row + 2}:I{row + 1 + len(checks)}', f'I{row + 2}>0')
    ws.freeze_panes = 'A5'
    landscape(ws)


# ===================================================================================== 利润表
def build_pl(ws, r):
    last = 'P'
    title(ws, '', last)
    ws['A1'] = '=公司名&" · 利润表（"&期间&"）"'
    note(ws, '每个核算单位一栏：家纺非主营（家纺＋非主营）、家具、窗帘、办公室（共同费用分摊出去以后是 0）、待分配（流水没写业务线的，'
             '要补）；内部抵销＝业务线之间的扣点、业务费，合计不重复算。订单收入、成本在收入确认日那个月；费用、其他收入按归属月份。'
             '税费口径在录入本【基础资料】①。', last, height=48)
    cols_m = ['B', 'C', 'D', 'E', 'F', 'G', 'H']
    cols_y = ['I', 'J', 'K', 'L', 'M', 'N', 'O']
    ws.merge_cells('B3:H3')
    ws.merge_cells('I3:O3')
    head(ws, 3, 'B', '="本月（"&选月&"月）"')
    head(ws, 3, 'I', '="本年累计（1～"&选月&"月）"')
    heads(ws, 4, 'A', ['项目'] + UNITS + ['内部抵销', '合计'] + UNITS + ['内部抵销', '合计'] + ['合计占收入'], height=36)
    widths(ws, {'A': 30, **{c: 13 for c in cols_m + cols_y}, 'P': 9})
    rows = {}
    for i, (key, label) in enumerate(L.PL_LINES):
        x = 5 + i
        rows[key] = x
        bold = key in ('gp', 'op', 'np')
        c = plain(ws, x, 'A', ('　' if not bold else '') + label)
        if bold:
            c.font = F_TOTAL
        for which, cols in ((0, cols_m), (1, cols_y)):
            for u in range(1, 6):
                plain(ws, x, cols[u - 1], f'=ROUND({unit_val(u, key, which)},2)', MONEY)
            sumu = '+'.join(f'{cols[u - 1]}{x}' for u in range(1, 6))
            e = cols[5]
            if key in ('rev_ic', 'ic'):
                el = f'=-({sumu})'
            elif key == 'gp':
                el = f'={e}{rows["rev_ic"]}-{e}{rows["ic"]}'
            elif key in ('op', 'np'):
                el = f'={e}{rows["gp"]}'
            else:
                el = '=0'
            plain(ws, x, e, el, MONEY)
            plain(ws, x, cols[6], f'={sumu}+{e}{x}', MONEY)
            if bold:
                for cc in cols:
                    ws[f'{cc}{x}'].font = F_TOTAL
    xr_ = 5 + len(L.PL_LINES)
    for x in range(5, xr_):
        plain(ws, x, 'P', f'=IF(O$5+O$6+O$8=0,"",O{x}/(O$5+O$6+O$8))', '0.0%')
    plain(ws, xr_, 'A', '毛利率（毛利÷订单收入）').font = F_TOTAL
    plain(ws, xr_ + 1, 'A', '净利率（净利润÷订单收入）').font = F_TOTAL
    for cols in (cols_m, cols_y):
        for cc in cols:
            rev = f'({cc}{rows["rev_full"]}+{cc}{rows["rev_net"]})'
            plain(ws, xr_, cc, f'=IF({rev}=0,"",{cc}{rows["gp"]}/{rev})', '0.0%')
            plain(ws, xr_ + 1, cc, f'=IF({rev}=0,"",{cc}{rows["np"]}/{rev})', '0.0%')
    ws.freeze_panes = 'B5'
    landscape(ws)
    ROWS['pl'] = rows
    ROWS['pl_cols'] = (cols_m, cols_y)


# ===================================================================================== 业务线经营
def build_yw(ws, r):
    last = 'O'
    title(ws, '', last)
    ws['A1'] = '=公司名&" · 业务线经营（"&期间&"）"'
    note(ws, '四条业务线分开看：订单数、销售额（订单金额）、确认收入（净额的过单只算留下的）、成本、毛利、费用、分到的共同费用、净利润。'
             '共同＝办公室的共同费用和收入（分摊出去以后是 0），待分配＝流水没写业务线的。', last, height=36)
    names_ = LINES + [COMMON, '待分配', '合计']
    cols_m = ['B', 'C', 'D', 'E', 'F', 'G', 'H']
    cols_y = ['I', 'J', 'K', 'L', 'M', 'N', 'O']
    ws.merge_cells('B3:H3')
    ws.merge_cells('I3:O3')
    head(ws, 3, 'B', '="本月（"&选月&"月）"')
    head(ws, 3, 'I', '="本年累计（1～"&选月&"月）"')
    heads(ws, 4, 'A', ['项目'] + names_ + names_, height=30)
    widths(ws, {'A': 28, **{c: 13 for c in cols_m + cols_y}})
    d = r.dd
    items = [('boss', '负责人'), ('n', '订单数'), ('sales', '订单销售额'), ('rev', '确认收入（订单）'), ('cost1', '货物成本'),
             ('costo', '其他直接成本（加工、人工、物流、辅料、其他、平台费、过单费）'), ('icn', '内部扣点净额（收－付）'), ('oth', '其他业务收入'),
             ('gp', '毛利'), ('tax', '税费'), ('exp', '销售、管理、财务费用'), ('share', '共同费用分摊'), ('nonop', '营业外净额'),
             ('np', '净利润'), ('gpr', '毛利率'), ('npr', '净利率')]
    rows = {}
    for i, (key, label) in enumerate(items):
        x = 5 + i
        rows[key] = x
        plain(ws, x, 'A', label).font = F_TOTAL if key in ('gp', 'np') else F_PLAIN
        for which, cols, lo in ((0, cols_m, '月初'), (1, cols_y, '年初')):
            for bi, cc in enumerate(cols):
                b = bi + 1
                if b == 7:                                            # 合计
                    if key == 'boss':
                        f = '=""'
                    elif key in ('gpr', 'npr'):
                        f = None
                    elif key == 'icn':
                        f = '=0'
                    else:
                        f = '=' + '+'.join(f'{cols[k]}{x}' for k in range(6))
                    if key == 'gp':
                        f = '=' + '+'.join(f'{cols[k]}{x}' for k in range(6))
                elif key == 'boss':
                    f = f'=INDEX({r.bl("boss")},{b})&""' if b <= 5 else '=""'
                elif key in ('n', 'sales'):
                    if b > 4:
                        f = '=0'
                    else:
                        per_ = f'{d("date_u")},">="&{lo},{d("date_u")},"<="&月末'
                        f = (f'=COUNTIFS({d("first")},1,{d("ok")},1,{d("line_i")},{b},{per_})' if key == 'n' else
                             f'=SUMIFS({d("amt")},{d("ok")},1,{d("line_i")},{b},{per_})')
                else:
                    v = lambda k: mb_now(b, k)[which]
                    if key == 'rev':
                        e = f'{v("rev_full")}+{v("rev_net")}'
                    elif key == 'cost1':
                        e = v('c1')
                    elif key == 'costo':
                        e = '+'.join(v(f'c{i}') for i in range(2, 9))
                    elif key == 'icn':
                        e = f'{v("rev_ic")}-{v("ic")}'
                    elif key == 'oth':
                        e = v('rev_oth')
                    elif key == 'exp':
                        e = f'{v("sell")}+{v("admin")}+{v("fin")}'
                    elif key == 'nonop':
                        e = f'{v("nin")}-{v("nout")}'
                    elif key in ('gpr', 'npr'):
                        e = None
                    else:
                        e = v(key)
                    f = f'=ROUND({e},2)' if e else None
                if key in ('gpr', 'npr'):
                    num = rows['gp'] if key == 'gpr' else rows['np']
                    f = f'=IF({cc}{rows["rev"]}=0,"",{cc}{num}/{cc}{rows["rev"]})'
                plain(ws, x, cc, f, '0.0%' if key in ('gpr', 'npr') else INT if key == 'n' else None if key == 'boss' else MONEY)
                if key in ('gp', 'np'):
                    ws[f'{cc}{x}'].font = F_TOTAL
    ws.freeze_panes = 'B5'
    landscape(ws)
    ROWS['yw'] = rows
    ROWS['yw_cols'] = (cols_m, cols_y)


# ===================================================================================== 月度利润
def build_yd(ws, r):
    last = 'N'
    title(ws, '', last)
    ws['A1'] = '=公司名&" · 月度利润（"&选年&"年，"&TRIM(\'' + YD + '\'!$B$3&"")&"）"'
    plain(ws, 3, 'A', '看哪个（黄格选）').border = Border()
    note(ws, '黄格选一条业务线（家纺、非主营、家具、窗帘）或核算单位（家纺非主营、办公室、待分配）、合计，看选的年份 12 个月。'
             '后来补登到以前月份的成本、费用会改那个月的数（暂估补齐以后就是最终利润）。', last, row=2, height=36)
    heads(ws, 4, 'A', ['项目'] + [f'{m}月' for m in range(1, 13)] + ['全年'], height=30)
    widths(ws, {'A': 28, **{CL(1 + m): 12 for m in range(1, 14)}})
    # weights of the six buckets for the chosen view (hidden Q..V row 3)
    wcols = ['Q', 'R', 'S', 'T', 'U', 'V']
    sets = {1: {1}, 2: {2}, 3: {3}, 4: {4}, 5: {1, 2}, 6: {5}, 7: {6}, 8: {1, 2, 3, 4, 5, 6}}
    for b in range(1, 7):
        cond = '+'.join(f'(月度看={k})' for k, v in sets.items() if b in v)
        helper(ws, 3, wcols[b - 1], f'=IF({cond},1,0)', INT)
        ws.column_dimensions[wcols[b - 1]].hidden = True
    rows = {}
    for i, (key, label) in enumerate(L.PL_LINES):
        x = 5 + i
        rows[key] = x
        bold = key in ('gp', 'op', 'np')
        plain(ws, x, 'A', ('　' if not bold else '') + label).font = F_TOTAL if bold else F_PLAIN
        for m in range(1, 13):
            terms = '+'.join(f'${wcols[b - 1]}$3*{mb_month(b, key, m)}' for b in range(1, 7))
            f = f'=ROUND({terms},2)'
            if key in ('rev_ic', 'ic'):
                f = f'=IF(月度看=8,0,ROUND({terms},2))'
            plain(ws, x, CL(1 + m), f, MONEY).font = F_TOTAL if bold else F_PLAIN
        plain(ws, x, 'N', f'=SUM(B{x}:M{x})', MONEY).font = F_TOTAL
    ws.freeze_panes = 'B5'
    landscape(ws)
    ROWS['yd'] = rows


# ===================================================================================== 资产负债表
def build_bs(ws, r):
    last = 'M'
    title(ws, '', last)
    ws['A1'] = '="资产负债表（"&期间&"末）"'
    note(ws, '每个核算单位一栏（月末、年初两列）：货币资金＝这个单位的账户实际的钱；应收、预收按订单，应付、预付、其他往来按往来单位分正负；'
             '板块往来＝钱放在别的单位的账户（或别人的钱放在这里）、内部扣点、共同费用分摊；合计栏板块往来抵掉。开账未分配利润＝期初倒算。'
             '最后一行核对要等于 0。', last, height=48)
    heads(ws, 3, 'A', ['项目'] + [f'{u}' for u in UNITS for _ in (0, 1)] + ['合计', '合计'], height=24)
    for i, u in enumerate(UNITS + ['合计']):
        c0 = CL(2 + i * 2)
        ws.merge_cells(f'{c0}3:{CL(3 + i * 2)}3')
        head(ws, 3, c0, u)
    heads(ws, 4, 'B', [t for _ in range(6) for t in ('月末', '年初')], height=20)
    widths(ws, {'A': 30, **{CL(2 + i): 14 for i in range(12)}})
    rows = {}
    for i, (key, label) in enumerate(L.BS_LINES):
        x = 5 + i
        rows[key] = x
        bold = key in ('ta', 'tl', 'te', 'tle', 'chk')
        plain(ws, x, 'A', ('　' if not bold else '') + label).font = F_TOTAL if bold else F_PLAIN
        for u in range(1, 7):
            for j, dk in enumerate(('e', 's')):
                cc = CL(2 + (u - 1) * 2 + j)
                plain(ws, x, cc, f"='{UDG}'!${L.UD_COL[(u, dk)]}${L.ud_row(key)}", MONEY).font = F_TOTAL if bold else F_PLAIN
    cf_bad(ws, f'B{rows["chk"]}:M{rows["chk"]}', f'ABS(B{rows["chk"]})>0.005')
    ws.freeze_panes = 'B5'
    landscape(ws)
    ROWS['bs'] = rows


# ===================================================================================== 订单利润
ORD_COLS = [('K', '序号', 5, INT), ('no', '订单号', 20, None), ('line', '业务线', 7, None), ('shop', '店铺', 12, None),
            ('cus', '客户', 18, None), ('btype', '业务类型', 9, None), ('date', '确认日', 11, DATE), ('amt', '订单金额', 11, MONEY),
            ('rev', '收入', 11, MONEY), ('c1', '货物成本', 10, MONEY), ('c2', '加工费', 9, MONEY), ('c3', '人工安装', 9, MONEY),
            ('c4', '物流费', 9, MONEY), ('c5', '辅料轨道', 9, MONEY), ('c6', '其他直接', 9, MONEY), ('c7', '平台费', 9, MONEY),
            ('c8', '过单费', 9, MONEY), ('ic', '内部扣点', 9, MONEY), ('xc', '另付订单费用', 10, MONEY), ('gp', '毛利', 10, MONEY),
            ('tax', '税费（暂估）', 9, MONEY), ('oe', '订单专属费用', 9, MONEY), ('op', '订单利润', 10, MONEY),
            ('rate', '利润率', 7, '0.0%'), ('share', '分摊共同费用', 9, MONEY), ('mp', '管理净利', 10, MONEY), ('status', '状态', 7, None),
            ('rcv', '已收', 10, MONEY), ('ar', '未收', 10, MONEY)]


def build_orders(ws, r):
    cols = {k: CL(i + 1) for i, (k, *_r) in enumerate(ORD_COLS)}
    last = cols['ar']
    title(ws, '', last)
    ws['A1'] = '="订单利润（"&IF(订单期间=2,选年&"年1～"&选月&"月","本月 "&期间)&"）"'
    note(ws, '这个期间确认收入的每一个订单（黄格选本月、本年）：毛利＝收入－直接成本（订单明细的成本、内部扣点、另付的订单费用）；订单利润＝毛利－暂估税费'
             '－填了这个订单的费用；管理净利＝再扣按收入比例分到的共同费用。状态：待核＝还没有成本；暂估＝有成本没写「成本已齐」或还有暂估费用；'
             '已确认＝成本齐了。已收、未收是到月末的。', last, row=2, height=48)
    plain(ws, 3, 'A', '期间').border = Border()
    plain(ws, 3, 'B', '（黄格选本月或本年）').border = Border()
    heads(ws, 5, 'A', [c[1] for c in ORD_COLS], height=36)
    for k, h, w, fm in ORD_COLS:
        ws.column_dimensions[cols[k]].width = w
    ws.merge_cells(f'A4:{last}4')
    plain(ws, 4, 'A', '="共 "&MAX(od_kl)&" 个订单；订单金额 "&TEXT(SUMIFS(od_amt,od_sel,1),"#,##0.00")&"，订单利润 "&'
                      'TEXT(SUMIFS(od_op,od_sel,1),"#,##0.00")&"，管理净利 "&TEXT(SUMIFS(od_mp,od_sel,1),"#,##0.00")').border = Border()
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for k, h, w, fm in ORD_COLS[2:]:
        if fm == MONEY:
            total(ws, 6, cols[k], f'=SUMIFS(od_{ {"rcv": "rcv_e", "ar": "ar_e"}.get(k, k)},od_sel,1)', MONEY)
        else:
            total(ws, 6, cols[k])
    hid = CL(CI(last) + 2)
    r0 = LIST0 - 1
    for j in range(1, LIST_ORD + 1):
        x = r0 + j
        helper(ws, x, hid, f'=IFERROR(MATCH({j},od_kl,0),0)', INT)
        i = f'${hid}{x}'
        for k, h, w, fm in ORD_COLS:
            if k == 'K':
                f = f'=IF({i}=0,"",{j})'
            elif k == 'line':
                f = f'=IF({i}=0,"",IFERROR({chooser(LINES, f"INDEX(od_line,{i})")},""))'
            elif k == 'date':
                f = f'=IF({i}=0,"",INDEX(od_date,{i}))'
            elif k == 'rate':
                f = f'=IF({i}=0,"",IF(INDEX(od_amt,{i})=0,"",INDEX(od_op,{i})/INDEX(od_amt,{i})))'
            elif k in ('rcv', 'ar'):
                f = f'=IF({i}=0,"",INDEX(od_{k}_e,{i}))'
            else:
                f = f'=IF({i}=0,"",INDEX(od_{k},{i}))'
            plain(ws, x, cols[k], f, fm).border = Border()
    rng = f'A{LIST0}:{last}{r0 + LIST_ORD}'
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${hid}{LIST0}>0'], border=BORDER))
    cf_remind(ws, f'{cols["status"]}{LIST0}:{cols["status"]}{r0 + LIST_ORD}', f'${cols["status"]}{LIST0}="暂估"')
    cf_bad(ws, f'{cols["status"]}{LIST0}:{cols["status"]}{r0 + LIST_ORD}', f'${cols["status"]}{LIST0}="待核"')
    ws.column_dimensions[hid].hidden = True
    ws.freeze_panes = f'C{LIST0}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    helper(ws, 2, CL(CI(hid) + 1), f'={LIST0 - 1}+MAX(1,MAX(od_kl))', INT)
    ws.column_dimensions[CL(CI(hid) + 1)].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r0 + LIST_ORD},'{t}'!${CL(CI(hid) + 1)}$2)"
    ROWS['ord'] = dict(cols=cols, list0=LIST0)


# ===================================================================================== 应收账款
AR_COLS = [('K', '序号', 5, INT), ('no', '订单号', 20, None), ('line', '业务线', 7, None), ('cus', '客户', 22, None),
           ('shop', '店铺', 12, None), ('date', '确认日', 11, DATE), ('due', '应收（到月末）', 12, MONEY), ('got', '已收（到月末）', 12, MONEY),
           ('left', '未收（负数＝预收）', 12, MONEY), ('age', '账龄（天）', 8, INT), ('od', '逾期', 6, None)]


def build_ar(ws, r):
    cols = {k: CL(i + 1) for i, (k, *_r) in enumerate(AR_COLS)}
    last = cols['od']
    title(ws, '', last)
    ws['A1'] = '="应收账款（"&期间&"末）"'
    note(ws, '到月末还没收齐的订单（负数＝客户、平台先付了、订单还没确认）：应收＝订单金额－平台回款时扣的＋期初应收；已收＝资金流水、资金分配里'
             '这个订单的回款。账龄从收入确认日算，超过【基础资料】①的天数算逾期。没写订单号的回款算在下面「没对上订单的回款」。', last, height=48)
    heads(ws, 5, 'A', [c[1] for c in AR_COLS], height=36)
    for k, h, w, fm in AR_COLS:
        ws.column_dimensions[cols[k]].width = w
    ws.merge_cells(f'A3:{last}3')
    ud = lambda key, u: f"'{UDG}'!${L.UD_COL[(u, 'e')]}${L.ud_row(key)}"
    plain(ws, 3, 'A', '="订单应收合计 "&TEXT(SUMIFS(od_ar_e,od_ar_e,">0"),"#,##0.00")&"，预收 "&TEXT(-SUMIFS(od_ar_e,od_ar_e,"<0"),"#,##0.00")'
                      f'&"；没对上订单的回款、期初应收 "&TEXT({"+".join(ud("oth", u) for u in range(1, 6))},"#,##0.00")').border = Border()
    ws.merge_cells(f'A4:{last}4')
    plain(ws, 4, 'A', '="逾期 "&COUNTIFS(od_ar_e,">0",od_date,"<"&(月末-应收逾期天))&" 个订单，"&TEXT(SUMIFS(od_ar_e,od_ar_e,">0",od_date,"<"&(月末-应收逾期天)),"#,##0.00")').border = Border()
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, cols['due'], '=SUMIFS(od_arx_e,od_fa,1)+SUMIFS(od_ar0,od_fa,1)', MONEY)
    total(ws, 6, cols['got'], '=SUMIFS(od_rcv_e,od_fa,1)', MONEY)
    total(ws, 6, cols['left'], '=SUMIFS(od_ar_e,od_fa,1)', MONEY)
    for k in ('line', 'cus', 'shop', 'date', 'age', 'od'):
        total(ws, 6, cols[k])
    hid = CL(CI(last) + 2)
    r0 = LIST0 - 1
    for j in range(1, LIST_AR + 1):
        x = r0 + j
        helper(ws, x, hid, f'=IFERROR(MATCH({j},od_ka,0),0)', INT)
        i = f'${hid}{x}'
        for k, h, w, fm in AR_COLS:
            f = {'K': f'=IF({i}=0,"",{j})',
                 'line': f'=IF({i}=0,"",IFERROR({chooser(LINES, f"INDEX(od_line,{i})")},""))',
                 'date': f'=IF({i}=0,"",INDEX(od_date,{i}))',
                 'due': f'=IF({i}=0,"",INDEX(od_arx_e,{i})+INDEX(od_ar0,{i}))',
                 'got': f'=IF({i}=0,"",INDEX(od_rcv_e,{i}))',
                 'left': f'=IF({i}=0,"",INDEX(od_ar_e,{i}))',
                 'age': f'=IF({i}=0,"",IF(INDEX(od_date,{i})=0,"",月末-INDEX(od_date,{i})))',
                 'od': f'=IF({i}=0,"",IF(AND(INDEX(od_ar_e,{i})>0,INDEX(od_date,{i})>0,月末-INDEX(od_date,{i})>应收逾期天),"逾期",""))',
                 }.get(k, f'=IF({i}=0,"",INDEX(od_{k},{i}))')
            plain(ws, x, cols[k], f, fm).border = Border()
    rng = f'A{LIST0}:{last}{r0 + LIST_AR}'
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${hid}{LIST0}>0'], border=BORDER))
    cf_bad(ws, f'{cols["od"]}{LIST0}:{cols["od"]}{r0 + LIST_AR}', f'${cols["od"]}{LIST0}="逾期"')
    ws.column_dimensions[hid].hidden = True
    ws.freeze_panes = f'C{LIST0}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    ROWS['ar'] = dict(cols=cols, list0=LIST0)


# ===================================================================================== 客户分析
def build_cus(ws, r):
    pc = [('K', '序号', 5, INT), ('cus', '客户', 24, None), ('plat', '平台', 9, None), ('shop', '店铺', 13, None), ('n', '订单数', 7, INT),
          ('sales', '销售额', 12, MONEY), ('ref', '退款', 10, MONEY), ('rev', '确认收入', 12, MONEY), ('gp', '毛利（扣暂估税费）', 12, MONEY),
          ('ar', '月末未收', 12, MONEY)]
    cc = [('K', '序号', 5, INT), ('cus', '客户（各平台、店铺合计）', 24, None), ('n', '订单数', 7, INT), ('sales', '销售额', 12, MONEY),
          ('ref', '退款', 10, MONEY), ('rev', '确认收入', 12, MONEY), ('gp', '毛利', 12, MONEY), ('ar', '月末未收', 12, MONEY)]
    colp = {k: CL(i + 1) for i, (k, *_r) in enumerate(pc)}
    colc = {k: CL(len(pc) + 2 + i) for i, (k, *_r) in enumerate(cc)}
    last = colc['ar']
    title(ws, '', last)
    ws['A1'] = '="客户分析（"&IF(TRIM(\'' + KF + '\'!$D$3&"")="本年",选年&"年1～"&选月&"月",期间)&"）"'
    note(ws, '左边：每个客户在每个店铺（平台）下了多少单、多少钱、退了多少、毛利、还没收的；右边：同一个客户各平台、店铺加起来。'
             '客户名称按录入本【基础资料】⑩归并以后的算。毛利＝订单收入－订单明细的成本－暂估税费（另付的订单费用在订单利润表）。', last, row=2, height=36)
    plain(ws, 3, 'A', '期间').border = Border()
    plain(ws, 3, 'B', '（黄格选本月或本年）').border = Border()
    for ccols, spec in ((colp, pc), (colc, cc)):
        for k, h, w, fm in spec:
            head(ws, 5, ccols[k], h)
            ws.column_dimensions[ccols[k]].width = w
    ws.row_dimensions[5].height = 36
    hp, hc = CL(CI(last) + 2), CL(CI(last) + 3)
    r0 = LIST0 - 1
    for side, ccols, spec, N, hid in (('p', colp, pc, N_PAIR, hp), ('c', colc, cc, N_CUS, hc)):
        total(ws, 6, ccols['K'])
        total(ws, 6, ccols['cus'], '合计')
        for k, h, w, fm in spec[2:]:
            if fm in (MONEY, INT):
                total(ws, 6, ccols[k], f'=SUMIFS(kd{side}_{k},kd{side}_act,1)', fm)
            else:
                total(ws, 6, ccols[k])
        for j in range(1, N + 1):
            x = r0 + j
            helper(ws, x, hid, f'=IFERROR(MATCH({j},kd{side}_kk,0),0)', INT)
            i = f'${hid}{x}'
            for k, h, w, fm in spec:
                f = f'=IF({i}=0,"",{j})' if k == 'K' else f'=IF({i}=0,"",INDEX(kd{side}_{k},{i}))'
                plain(ws, x, ccols[k], f, fm).border = Border()
        a, b = ccols['K'], ccols['ar']
        ws.conditional_formatting.add(f'{a}{LIST0}:{b}{r0 + N}', FormulaRule(formula=[f'${hid}{LIST0}>0'], border=BORDER))
        ws.column_dimensions[hid].hidden = True
    ws.freeze_panes = f'B{LIST0}'
    landscape(ws)
    ROWS['kf'] = dict(colp=colp, colc=colc, list0=LIST0)


# ===================================================================================== 往来余额
def build_parties(ws, r):
    spec = [('K', '序号', 5, INT), ('name', '往来单位', 22, None), ('type', '类型', 8, None), ('apTs', '应付·年初', 12, MONEY),
            ('apin', '应付·本年增加', 12, MONEY), ('apout', '应付·本年付款', 12, MONEY), ('apTe', '应付·月末（负数＝预付）', 13, MONEY),
            ('oTs', '其他往来·年初', 12, MONEY), ('oTe', '其他往来·月末（正＝他欠我们）', 13, MONEY), ('loanTs', '借款·年初', 11, MONEY),
            ('loanTe', '借款·月末', 11, MONEY)]
    cols = {k: CL(i + 1) for i, (k, *_r) in enumerate(spec)}
    last = cols['loanTe']
    title(ws, '', last)
    ws['A1'] = '="往来余额（"&期间&"末）"'
    note(ws, '供应商、合作方、员工、股东、平台、借款方：应付＝订单明细里他的货物成本、加工费＋费用登记欠他的＋期初－付给他的；其他往来＝借支、押金、'
             '保证金、过账、代收代付；借款＝借进来还没还的。「未指定单位」＝订单明细没写供应商的成本、人工、物流和付款时没填单位的，'
             '对不上的看这一行。', last, height=48)
    heads(ws, 5, 'A', [c[1] for c in spec], height=40)
    for k, h, w, fm in spec:
        ws.column_dimensions[cols[k]].width = w
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    for k, h, w, fm in spec[3:]:
        total(ws, 6, cols[k], f'=SUMIFS(wd_{k},wd_act,1)', MONEY)
    hid = CL(CI(last) + 2)
    r0 = LIST0 - 1
    for j in range(1, N_DW + 2):
        x = r0 + j
        helper(ws, x, hid, f'=IFERROR(MATCH({j},wd_kw,0),0)', INT)
        i = f'${hid}{x}'
        for k, h, w, fm in spec:
            f = f'=IF({i}=0,"",{j})' if k == 'K' else f'=IF({i}=0,"",INDEX(wd_{k},{i}))'
            plain(ws, x, cols[k], f, fm).border = Border()
    ws.conditional_formatting.add(f'A{LIST0}:{last}{r0 + N_DW + 1}', FormulaRule(formula=[f'${hid}{LIST0}>0'], border=BORDER))
    ws.column_dimensions[hid].hidden = True
    ws.freeze_panes = f'C{LIST0}'
    landscape(ws)
    ROWS['wl'] = dict(cols=cols, list0=LIST0)


# ===================================================================================== 资金报表
def build_cash(ws, r):
    spec = [('name', '账户', 22, None), ('unit', '所属单位', 10, None), ('b_y', '年初余额', 12, MONEY), ('inc_y', '本年收入', 12, MONEY),
            ('out_y', '本年支出', 12, MONEY), ('tin_y', '本年转入', 11, MONEY), ('tout_y', '本年转出', 11, MONEY),
            ('b_m', '月初余额', 12, MONEY), ('inc_m', '本月收入', 12, MONEY), ('out_m', '本月支出', 12, MONEY), ('tin_m', '本月转入', 11, MONEY),
            ('tout_m', '本月转出', 11, MONEY), ('b_e', '月末余额', 13, MONEY)]
    cols = {k: CL(i + 1) for i, (k, *_r) in enumerate(spec)}
    last = cols['b_e']
    title(ws, '', last)
    ws['A1'] = '="资金报表（"&期间&"）"'
    note(ws, '每个真实账户：期初＋收入－支出＋转入－转出＝期末（内部转账只改变钱在哪个账户，合计里转入＝转出）。下面按核算单位：账户实存＝这个单位的账户'
             '里的钱；归属资金＝流水按业务线算是这个单位的钱；两个的差＝钱放在别的单位账户里（正）或别人的钱放在这里（负）。', last, height=48)
    heads(ws, 4, 'A', [c[1] for c in spec], height=30)
    for k, h, w, fm in spec:
        ws.column_dimensions[cols[k]].width = w
    for j in range(1, N_ACC + 1):
        x = 4 + j
        for k, h, w, fm in spec:
            if k == 'unit':
                f = f'=IF(INDEX(zd_name,{j})="","",IFERROR({chooser(HOLDERS, f"INDEX(zd_unit,{j})")},""))'
            elif k == 'name':
                f = f'=INDEX(zd_name,{j})'
            else:
                f = f'=IF(INDEX(zd_name,{j})="","",INDEX(zd_{k},{j}))'
            plain(ws, x, cols[k], f, fm)
    xt = 5 + N_ACC
    total(ws, xt, 'A', '合计')
    total(ws, xt, 'B')
    for k, h, w, fm in spec[2:]:
        total(ws, xt, cols[k], f'=SUM({cols[k]}5:{cols[k]}{xt - 1})', MONEY)
    # per unit
    x0 = xt + 2
    section_row(ws, x0, '按核算单位（月末）', last)
    heads(ws, x0 + 1, 'A', ['核算单位', '', '账户实存', '归属资金', '差（板块往来里的资金部分）'], height=30)
    ud = lambda key, u: f"'{UDG}'!${L.UD_COL[(u, 'e')]}${L.ud_row(key)}"
    for u in range(1, 6):
        x = x0 + 1 + u
        plain(ws, x, 'A', UNITS[u - 1])
        plain(ws, x, 'C', f'={ud("cash", u)}', MONEY)
        plain(ws, x, 'D', f'={ud("own", u)}', MONEY)
        plain(ws, x, 'E', f'=C{x}-D{x}', MONEY)
    x = x0 + 7
    total(ws, x, 'A', '合计')
    for c_ in 'CDE':
        total(ws, x, c_, f'=SUM({c_}{x0 + 2}:{c_}{x0 + 6})', MONEY)
    ws.freeze_panes = 'B5'
    landscape(ws)
    ROWS['zb'] = dict(cols=cols, first=5, total=xt, units=x0 + 2)


# ===================================================================================== 共同费用分摊
def build_share(ws, r):
    last = 'J'
    title(ws, '', last)
    ws['A1'] = '="共同费用分摊（"&选年&"年）"'
    note(ws, '办公室（共同）每个月的净费用（费用－共同收入）按录入本【基础资料】⑨的比例分给四条业务线；最后一条业务线拿尾数，四条加起来等于净费用。'
             '比例按月生效（起用月份以后用新比例）。', last, height=36)
    heads(ws, 3, 'A', ['月份', '共同净费用', '比例·家纺', '比例·非主营', '比例·家具', '比例·窗帘', '分到·家纺', '分到·非主营', '分到·家具',
                       '分到·窗帘'], height=36)
    widths(ws, {'A': 10, **{CL(i): 12 for i in range(2, 11)}})
    for m in range(1, 13):
        x = 3 + m
        plain(ws, x, 'A', f'=选年&"年{m}月"')
        ym = f'年初码+{m - 1}'
        plain(ws, x, 'B', f'=SUMIFS(md_pool,md_ym,{ym})', MONEY)
        for b in range(1, 5):
            plain(ws, x, CL(2 + b), f'=SUMIFS(md_r{b},md_ym,{ym})', '0.0%')
            plain(ws, x, CL(6 + b), f'=SUMIFS(md_a{b},md_ym,{ym})', MONEY)
    total(ws, 16, 'A', '全年')
    for c_ in 'BGHIJ':
        total(ws, 16, c_, f'=SUM({c_}4:{c_}15)', MONEY)
    for c_ in 'CDEF':
        total(ws, 16, c_)
    ws.freeze_panes = 'B4'
    landscape(ws)


# ===================================================================================== 发票汇总
def build_inv(ws, r):
    last = 'J'
    title(ws, '', last)
    ws['A1'] = '="发票汇总（"&选年&"年）"'
    note(ws, '销项、进项发票按月、按公司、按业务线汇总（作废的不算，红冲是负数）；下面按供应商比应到票（订单明细里他的货物成本、加工费＋费用登记欠他的，'
             '本年）和已到票（进项价税合计，本年）。发票不影响利润和资金，只用来跟踪。', last, height=36)
    xp, jp = r.xp, r.jp
    heads(ws, 3, 'A', ['月份', '销项价税合计', '销项税额', '进项价税合计', '进项税额', '已认证税额', '销项－进项税额'], height=30)
    widths(ws, {'A': 16, **{CL(i): 13 for i in range(2, 11)}})
    for m in range(1, 13):
        x = 3 + m
        ym = f'年初码+{m - 1}'
        plain(ws, x, 'A', f'=选年&"年{m}月"')
        plain(ws, x, 'B', f'=SUMIFS({xp("total")},{xp("mi")},{ym},{xp("ok")},1)', MONEY)
        plain(ws, x, 'C', f'=SUMIFS({xp("tax_u")},{xp("mi")},{ym})', MONEY)
        plain(ws, x, 'D', f'=SUMIFS({jp("total")},{jp("mi")},{ym},{jp("ok")},1)', MONEY)
        plain(ws, x, 'E', f'=SUMIFS({jp("tax_u")},{jp("mi")},{ym})', MONEY)
        plain(ws, x, 'F', f'=SUMIFS({jp("auth_u")},{jp("mi")},{ym})', MONEY)
        plain(ws, x, 'G', f'=C{x}-F{x}', MONEY)
    total(ws, 16, 'A', '全年')
    for c_ in 'BCDEFG':
        total(ws, 16, c_, f'=SUM({c_}4:{c_}15)', MONEY)
    # by company and by 业务线 (本年 1..选月)
    yr = lambda rng: f'{rng},">="&年初码,{rng},"<="&年月码'
    x0 = 18
    section_row(ws, x0, '本年（1～选月）按公司', last)
    heads(ws, x0 + 1, 'A', ['公司', '销项价税合计', '销项税额', '进项价税合计', '进项税额', '已认证税额'], height=30)
    for i in range(CP1 - CP0 + 2):
        x = x0 + 2 + i
        if i <= CP1 - CP0:
            plain(ws, x, 'A', f'=INDEX({r.cp("name")},{i + 1})&""')
            ci_ = i + 1
        else:
            plain(ws, x, 'A', '（没填或不在公司表）')
            ci_ = 0
        plain(ws, x, 'B', f'=SUMIFS({xp("total")},{xp("comp_i")},{ci_},{xp("ok")},1,{yr(xp("mi"))})', MONEY)
        plain(ws, x, 'C', f'=SUMIFS({xp("tax_u")},{xp("comp_i")},{ci_},{yr(xp("mi"))})', MONEY)
        plain(ws, x, 'D', f'=SUMIFS({jp("total")},{jp("comp_i")},{ci_},{jp("ok")},1,{yr(jp("mi"))})', MONEY)
        plain(ws, x, 'E', f'=SUMIFS({jp("tax_u")},{jp("comp_i")},{ci_},{yr(jp("mi"))})', MONEY)
        plain(ws, x, 'F', f'=SUMIFS({jp("auth_u")},{jp("comp_i")},{ci_},{yr(jp("mi"))})', MONEY)
    x1 = x0 + 2 + CP1 - CP0 + 2 + 1
    section_row(ws, x1, '本年（1～选月）按业务线', last)
    heads(ws, x1 + 1, 'A', ['业务线', '销项价税合计', '销项税额', '进项价税合计', '进项税额', '已认证税额'], height=30)
    for i, name in enumerate(LINE_CHOICES + ['（没分）']):
        x = x1 + 2 + i
        li = i + 1 if i < 5 else 0
        plain(ws, x, 'A', name)
        plain(ws, x, 'B', f'=SUMIFS({xp("total")},{xp("line_i")},{li},{xp("ok")},1,{yr(xp("mi"))})', MONEY)
        plain(ws, x, 'C', f'=SUMIFS({xp("tax_u")},{xp("line_i")},{li},{yr(xp("mi"))})', MONEY)
        plain(ws, x, 'D', f'=SUMIFS({jp("total")},{jp("line_i")},{li},{jp("ok")},1,{yr(jp("mi"))})', MONEY)
        plain(ws, x, 'E', f'=SUMIFS({jp("tax_u")},{jp("line_i")},{li},{yr(jp("mi"))})', MONEY)
        plain(ws, x, 'F', f'=SUMIFS({jp("auth_u")},{jp("line_i")},{li},{yr(jp("mi"))})', MONEY)
    x2 = x1 + 2 + 6 + 1
    section_row(ws, x2, '本年按供应商：应到票、已到票', last)
    heads(ws, x2 + 1, 'A', ['往来单位', '应到票（成本，本年）', '已到票（进项价税，本年）', '差（正＝还没到票）'], height=30)
    d, y = r.dd, r.fy
    hid = 'L'
    for j in range(1, N_DW + 1):
        x = x2 + 1 + j
        # hidden per-party sums, list the ones with a number
        due = (f'SUMIFS({d("aps")},{d("sup_i")},{j},{d("date_u")},">="&年初,{d("date_u")},"<="&月末)'
               f'+SUMIFS({y("apv")},{y("party_i")},{j},{y("kind")},{K["订单费用"]},{y("rd")},">="&年初,{y("rd")},"<="&月末)')
        got = f'SUMIFS({jp("total")},{jp("sup_i")},{j},{jp("ok")},1,{yr(jp("mi"))})'
        helper(ws, x, hid, f'=IF(INDEX({r.dw("one")},{j})=1,ROUND({due},2),0)', MONEY)
        helper(ws, x, CL(CI(hid) + 1), f'=IF(INDEX({r.dw("one")},{j})=1,ROUND({got},2),0)', MONEY)
        helper(ws, x, CL(CI(hid) + 2), f'=IF(OR(ABS({hid}{x})>0.005,ABS({CL(CI(hid) + 1)}{x})>0.005),1,0)', INT)
        helper(ws, x, CL(CI(hid) + 3), f'={"0" if j == 1 else CL(CI(hid) + 3) + str(x - 1)}+{CL(CI(hid) + 2)}{x}', INT)
    first, lastr = x2 + 2, x2 + 1 + N_DW
    kcol = CL(CI(hid) + 3)
    for j in range(1, N_DW + 1):
        x = x2 + 1 + j
        ii = f'IFERROR(MATCH({j},${kcol}${first}:${kcol}${lastr},0),0)'
        pos = f'(${first - 1}+{ii})'
        plain(ws, x, 'A', f'=IF({ii}=0,"",INDEX({r.dw("name")},{ii})&"")').border = Border()
        plain(ws, x, 'B', f'=IF({ii}=0,"",INDEX(${hid}${first}:${hid}${lastr},{ii}))', MONEY).border = Border()
        plain(ws, x, 'C', f'=IF({ii}=0,"",INDEX(${CL(CI(hid) + 1)}${first}:${CL(CI(hid) + 1)}${lastr},{ii}))', MONEY).border = Border()
        plain(ws, x, 'D', f'=IF({ii}=0,"",B{x}-C{x})', MONEY).border = Border()
    for k in range(4):
        ws.column_dimensions[CL(CI(hid) + k)].hidden = True
    ws.freeze_panes = 'B4'
    landscape(ws)
    ROWS['fph'] = dict(month0=4, comp0=x0 + 2, line0=x1 + 2, sup0=x2 + 2)


# ===================================================================================== 利润与现金差异
def build_cx(ws, r):
    last = 'G'
    title(ws, '', last)
    ws['A1'] = '="利润与现金差异（"&选年&"年1～"&选月&"月）"'
    note(ws, '为什么有利润、账上却没有同样多的钱：本年利润加减各项变动，就是这个单位账户里的钱增加多少（年初到月末）。应收增加＝利润里有、钱还没收到；'
             '应付增加＝成本算了、钱还没付；预付、暂估、借款、股东投入分红、板块往来（钱放在别的单位的账户里）都会让钱和利润不一样。', last, height=48)
    heads(ws, 3, 'A', ['项目'] + UNITS + ['合计'], height=30)
    widths(ws, {'A': 34, **{CL(i): 14 for i in range(2, 8)}})
    ud = lambda key, u, dk: f"'{UDG}'!${L.UD_COL[(u, dk)]}${L.ud_row(key)}"
    dlt = lambda e: f'({e("e")})-({e("s")})'
    items = [
        ('np', '本年净利润', lambda u: dlt(lambda dk: ud("re", u, dk))),
        ('ar', '减：应收增加（预收增加是加）', lambda u: '-(' + dlt(lambda dk: f'{ud("ar", u, dk)}-{ud("adv", u, dk)}') + ')'),
        ('ap', '加：应付增加（预付增加是减）', lambda u: dlt(lambda dk: f'{ud("ap", u, dk)}-{ud("pre", u, dk)}')),
        ('o', '减：其他应收增加（其他应付增加是加）', lambda u: '-(' + dlt(lambda dk: f'{ud("oar", u, dk)}-{ud("oap", u, dk)}') + ')'),
        ('loan', '加：借款增加', lambda u: dlt(lambda dk: ud("loan", u, dk))),
        ('tax', '加：应交税费增加', lambda u: dlt(lambda dk: ud("taxp", u, dk))),
        ('t', '减：预付费用增加（预提费用增加是加）', lambda u: '-(' + dlt(lambda dk: f'{ud("tpre", u, dk)}-{ud("tacc", u, dk)}') + ')'),
        ('cap', '加：股东投入（分红是减）', lambda u: dlt(lambda dk: ud("cap", u, dk))),
        ('ic', '减：板块往来增加（钱放到别的单位的账户）', lambda u: '-(' + dlt(lambda dk: f'{ud("icr", u, dk)}-{ud("icp", u, dk)}') + ')'),
    ]
    rows = {}
    for i, (key, label, fn) in enumerate(items):
        x = 4 + i
        rows[key] = x
        plain(ws, x, 'A', label)
        for u in range(1, 7):
            plain(ws, x, CL(1 + u), f'=ROUND({fn(u)},2)', MONEY)
    x = 4 + len(items)
    rows['sum'] = x
    total(ws, x, 'A', '＝本单位账户资金增加')
    for u in range(1, 7):
        cc = CL(1 + u)
        total(ws, x, cc, f'=SUM({cc}4:{cc}{x - 1})', MONEY)
    rows['act'] = x + 1
    plain(ws, x + 1, 'A', '账户实际增加（月末－年初）')
    rows['chk'] = x + 2
    plain(ws, x + 2, 'A', '核对（应为 0）')
    for u in range(1, 7):
        cc = CL(1 + u)
        plain(ws, x + 1, cc, f'=ROUND({ud("cash", u, "e")}-{ud("cash", u, "s")},2)', MONEY)
        plain(ws, x + 2, cc, f'=ROUND({cc}{x}-{cc}{x + 1},2)', MONEY)
    cf_bad(ws, f'B{x + 2}:G{x + 2}', f'ABS(B{x + 2})>0.005')
    ws.freeze_panes = 'B4'
    landscape(ws)
    ROWS['cx'] = rows
