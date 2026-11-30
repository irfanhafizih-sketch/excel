"""A094 报表本（一）：首页、库存结存、商品明细账、销货明细、利润汇总。
库存、成本都从【动账流水】（隐藏，按商品、日期排好的移动加权平均）二分查找：任何一个商品、任何一天的结存和期间的进出，都只要找一两次。"""
from openpyxl.styles import Alignment, Border, Font
from openpyxl.formatting.rule import FormulaRule
from rbase94 import *
from ledger94 import *

CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
RIGHT = Alignment(horizontal='right', vertical='center')
XS_T = ','.join(f'"{t}"' for t in XS_TYPES)
JH_T = ','.join(f'"{t}"' for t in JH_TYPES)
TZ_T = ','.join(f'"{t}"' for t in TZ_TYPES)


# ───────────────────────────── shared formula pieces
def p_sales(a, b): return f'SUMIFS(xsm_a,xsm_ok,1,xsm_du,">="&{a},xsm_du,"<="&{b})'
def p_cost(a, b): return f'SUMIFS(xsm_cost,xsm_ok,1,xsm_du,">="&{a},xsm_du,"<="&{b})'
def p_gain(a, b): return f'SUMIFS(dyl_dv,dyl_src,3,dyl_dv,">0",dyl_d,">="&{a},dyl_d,"<="&{b})'
def p_loss(a, b): return f'-SUMIFS(dyl_dv,dyl_src,3,dyl_dv,"<0",dyl_d,">="&{a},dyl_d,"<="&{b})'
def p_diff(a, b): return f'(SUMIFS(dyl_cx,dyl_d,">="&{a},dyl_d,"<="&{b})+SUMIFS(jhm_a,jhm_ok,1,jhm_pi,0,jhm_du,">="&{a},jhm_du,"<="&{b}))'
def p_purch(a, b): return f'SUMIFS(jhm_a,jhm_ok,1,jhm_du,">="&{a},jhm_du,"<="&{b})'
def p_profit(a, b): return f'({p_sales(a, b)}-{p_cost(a, b)}+{p_gain(a, b)}-{p_loss(a, b)}-{p_diff(a, b)})'
def inv_at(x): return f'(SUMIFS(spm_v0,spm_ok,1)+SUMIFS(dyl_dv,dyl_d,"<="&{x},dyl_d,">0"))'


def ar_at(x):
    return (f'(SUMIFS(khm_open,khm_ok,1)+SUMIFS(xsm_net,xsm_ok,1,xsm_du,"<="&{x})-SUMIFS(skm_amt,skm_ok,1,skm_du,"<="&{x})'
            f'-SUMIFS(ydm_dp,ydm_du,"<="&{x}))')


def ap_at(x):
    return f'(SUMIFS(gym_open,gym_ok,1)+SUMIFS(jhm_net,jhm_ok,1,jhm_du,"<="&{x})-SUMIFS(fkm_amt,fkm_ok,1,fkm_du,"<="&{x}))'


def ix_at(i, x):
    """row of 动账流水 with the last movement of product i on or before day x (0 = none: the opening)"""
    k = f'{i}*{KEY_P}+({x}-{D_BASE})*{KEY_D}+{KEY_D - 1}'
    return f'IFERROR(IF(INDEX(dyl_p,MATCH({k},dyl_S,1))={i},MATCH({k},dyl_S,1),0),0)'


def ix_last(i):
    k = f'({i}+1)*{KEY_P}-1'
    return f'IFERROR(IF(INDEX(dyl_p,MATCH({k},dyl_S,1))={i},MATCH({k},dyl_S,1),0),0)'


def qv(kind, i, j):
    base = {'qa': f'INDEX(spm_q0,{i})', 'va': f'INDEX(spm_v0,{i})'}.get(kind, '0')
    return f'IF({j}=0,{base},INDEX(dyl_{kind},{j}))'


def hdrs(ws, row, start, texts, height=32):
    for i, t in enumerate(texts):
        head(ws, row, CI(start) + i, t)
    ws.row_dimensions[row].height = height


def note_line(ws, text, last, row=2, height=40):
    note(ws, text, last, row=row, height=height)


def put(ws, ref, value, fmt=None, font=None, align=None):
    c = ws[ref]
    c.value = value
    if fmt:
        c.number_format = fmt
    c.font = font or F_PLAIN
    if align:
        c.alignment = align
    return c


# ───────────────────────────── 首页
def sheet_home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    widths(ws, {'A': 26, 'B': 16, 'C': 16, 'D': 16, 'E': 4, 'F': 26, 'G': 14, 'H': 4, 'I': 30, 'J': 12})
    ws.merge_cells('A1:J1')
    t = ws['A1']
    t.value = f'=TRIM({r.setting("shop")}&"")&"  进销存"'
    t.font, t.fill, t.alignment = F_TITLE, FILL_TITLE, Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = 30
    note_line(ws, '数都从录入本（A094-1_录入本，放在同一个资料夹）读：打开时选「更新」。黄格选年、月（空着＝最后记帐的那个月），各张表的黄格空着也照这里。'
                  '利润＝销售额－销售成本（移动加权平均）＋盘盈－盘亏报损－进货差价。', 'J')
    label(ws, 'A4', '年')
    sel(ws, 'B4', '0')
    label(ws, 'C4', '月')
    sel(ws, 'D4', '0')
    dv_list(ws, ','.join(str(y) for y in range(2024, 2041)), 'B4')
    dv_list(ws, ','.join(str(mm) for mm in range(1, 13)), 'D4')
    put(ws, 'F4', '="现在看："&首_年&"年"&首_月&"月"&IF(首_最后>0,"（最后一笔 "&TEXT(首_最后,"yyyy-mm-dd")&"）","（还没有记帐）")',
        font=F_TOTAL)
    ws.merge_cells('F4:J4')
    # ① 利润
    section(ws, 6, '① 利润', 'A')
    hdrs(ws, 7, 'A', ['项目', '本月', '本年累计', '开账以来'], height=22)
    rows = [('销售额', p_sales), ('销售成本', p_cost), ('销售毛利', None), ('盘盈', p_gain), ('盘亏、报损', p_loss),
            ('进货差价', p_diff), ('利润', p_profit), ('进货金额', p_purch)]
    per = [('首_月初', '首_月末'), ('首_年初', '首_月末'), ('1', '首_月末')]
    for i, (lab, fn) in enumerate(rows):
        rr = 8 + i
        plain(ws, rr, 'A', lab)
        for j, (a, b) in enumerate(per):
            cl = 'BCD'[j]
            f = f'={fn(a, b)}' if fn else f'={cl}8-{cl}9'
            cell = plain(ws, rr, cl, f, MONEYZ)
            if lab in ('销售毛利', '利润'):
                cell.font = F_TOTAL
    # ② 月末
    section(ws, 17, '② 月末（选的那个月最后一天）', 'A')
    for i, (lab, f) in enumerate([('库存价值（移动加权平均）', f'={inv_at("首_月末")}'), ('应收合计（客户还欠的）', f'={ar_at("首_月末")}'),
                                  ('应付合计（还欠供应商的）', f'={ap_at("首_月末")}')]):
        plain(ws, 18 + i, 'A', lab)
        plain(ws, 18 + i, 'B', f, MONEYZ)
    jump(ws, 18, 'C', '→ 库存结存', f"'{KC}'!A1")
    jump(ws, 19, 'C', '→ 应收汇总', f"'{YS}'!A1")
    jump(ws, 20, 'C', '→ 应付汇总', f"'{YF}'!A1")
    # ③ 库存预警、④ 预订
    section(ws, 6, '③ 库存预警（现在的结存）', 'F')
    for i, (lab, code_) in enumerate([('缺货（结存是 0）', 2), ('低于预警', 1), ('负库存（先卖后进）', 3)]):
        plain(ws, 7 + i, 'F', lab)
        c = plain(ws, 7 + i, 'G', f'=COUNTIF(kc_stn,{code_})', INT)
        c.font = F_WARN
    jump(ws, 10, 'F', '→ 库存结存（状态栏筛选）', f"'{KC}'!A1")
    section(ws, 12, '④ 预订（自动核销）', 'F')
    for i, (lab, f) in enumerate([('未订货', '=COUNTIF(ydm_st,1)'), ('已订货待到货', '=COUNTIF(ydm_st,2)'), ('部分到货', '=COUNTIF(ydm_st,3)'),
                                  ('已到货待出库', '=COUNTIF(ydm_st,4)'), ('过了约定交货日期还没完成', '=COUNTIF(ydm_ov,1)')]):
        plain(ws, 13 + i, 'F', lab)
        plain(ws, 13 + i, 'G', f, INT)
    jump(ws, 18, 'F', '→ 预订跟踪', f"'{YG}'!A1")
    c = plain(ws, 19, 'F', f'=IF(核销数>{N_HL},"预订和核销的笔数超过 {N_HL}：后面的没算，要结转了","")')
    c.font, c.border = F_WARN, Border()          # 平常是空的：不要框线
    # ⑤ 录入本要改的
    section(ws, 22, '⑤ 录入本要改的（红字＝那一行不算；注意＝看一下）', 'A')
    chk = [('销货登记', '销货红字', '销货注意'), ('进货登记', '进货红字', '进货注意'), ('收款登记', '收款红字', None), ('付款登记', '付款红字', None),
           ('库存调整', '调整红字', None), ('预订登记', '预订红字', '预订注意'), ('商品资料', '商品红字', None), ('客户', '客户红字', None),
           ('供应商', '供应商红字', None)]
    hdrs(ws, 23, 'A', ['录入本的表', '红字行数', '注意行数'], height=20)
    for i, (sh, red, warn) in enumerate(chk):
        rr = 24 + i
        plain(ws, rr, 'A', sh)
        c = plain(ws, rr, 'B', f'=N({r.helper(red)})', INT)
        if warn:
            plain(ws, rr, 'C', f'=N({r.helper(warn)})', INT)
        else:
            plain(ws, rr, 'C', '')
    cf_bad(ws, 'B24:B32', 'B24>0')
    cf_remind(ws, 'C24:C32', 'N(C24)>0')
    # ⑥ 各张表
    section(ws, 22, '⑥ 各张表', 'F')
    links = [(KC, '每个商品的结存、库存价值、整体利润、本月进出'), (MXZ, '一个商品每一笔进出（平均成本怎么来的）'), (XM, '每一行销货的进价、成本、利润'),
             (LR, '每个月的利润、开账以来'), (YS, '每个客户还欠多少'), (YF, '还欠每个供应商多少'), (DZ, '可以打印'), (YG, '到货、出库、状态'),
             (FH, '核销了预订的来货'), (JZ, '表格快用完、或新一年开新的一套'), (SM, '')]
    for i, (sh, txt) in enumerate(links):
        jump(ws, 23 + i, 'F', f'→ {sh}', f"'{sh}'!A1")
        put(ws, f'G{23 + i}', txt, font=F_NOTE)
    items = [('首_最后', f'=N({r.helper("最后记录日")})', DATE),
             ('首_开账', f'=N({r.setting("open")})', DATE),
             ('首_基准', '=IF(首_最后>0,首_最后,IF(首_开账>0,首_开账,DATE(2026,12,1)))', DATE),
             ('首_年', '=IF(ISNUMBER(B4),INT(B4),YEAR(首_基准))', INT),
             ('首_月', '=IF(ISNUMBER(D4),MAX(1,MIN(12,INT(D4))),MONTH(首_基准))', INT),
             ('首_月初', '=DATE(首_年,首_月,1)', DATE),
             ('首_月末', '=EOMONTH(首_月初,0)', DATE),
             ('首_年初', '=DATE(首_年,1,1)', DATE),
             ('报_公司', f'=TRIM({r.setting("company")}&"")', GEN),
             ('报_店名', f'=TRIM({r.setting("shop")}&"")', GEN),
             ('报_制单', f'=TRIM({r.setting("maker")}&"")', GEN)]
    hidden_names(ws, items, 'S', 'T')
    ws.freeze_panes = 'A5'
    setup_print(ws, landscape=False)


# ───────────────────────────── 库存结存
KC_VIS = ['seq', 'code', 'name', 'spec', 'unit', 'cat', 'q0', 'cqi', 'cqo', 'adj', 'qc', 'avg', 'vc', 'rev', 'prof',
          'qs', 'vs', 'mqi', 'mvi', 'mqo', 'mvo', 'mrv', 'mpf', 'qe', 've', 'warn', 'st']
KC_HEAD = ['序号', '产品编码', '品名', '规格型号', '单位', '分类', '期初数量', '累计入库\n（进货）', '累计出库\n（销货）', '盘点调整',
           '结存数量', '平均成本', '库存价值', '累计销售额', '整体利润', '月初数量', '月初金额', '本月入库量', '本月入库金额', '本月出库量',
           '本月出库金额\n（成本）', '本月销售额', '本月利润', '月末数量', '月末金额', '预警值', '状态']
KC_HID = ['ok', 'ic', 'is_', 'ie', 'il', 'qn', 'stn']
KCc = {k: CL(i + 1) for i, k in enumerate(KC_VIS)}
KCc.update({k: CL(len(KC_VIS) + 2 + i) for i, k in enumerate(KC_HID)})
KC0 = 8


def sheet_kc(ws, r):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = KCc
    last = c['st']
    sheet_title(ws, '库存结存（移动加权平均）', last)
    note_line(ws, '每个商品一行（照【商品资料】的顺序）。左边是截至「截止日期」（空着＝最后一笔）的累计：结存数量＝期初＋累计入库－累计出库＋盘点调整，'
                  '库存价值按移动加权平均；整体利润＝累计销售额－销售成本。右边是选的年、月（空着＝首页的）：月初、本月入库、本月出库（成本）、本月销售额、'
                  '本月利润、月末。状态：缺货（结存 0）、低于预警（结存≤预警值）、负库存（先卖后进）。表头可以筛选。没有产品编码的销货（送货费、补差价、退款）'
                  '不在这张表，首页、利润汇总有算。', last, height=44)
    label(ws, 'A3', '截止日期')
    sel(ws, 'B3', DATE)
    label(ws, 'D3', '年')
    sel(ws, 'E3', '0')
    label(ws, 'F3', '月')
    sel(ws, 'G3', '0')
    dv_list(ws, ','.join(str(y) for y in range(2024, 2041)), 'E3')
    dv_list(ws, ','.join(str(mm) for mm in range(1, 13)), 'G3')
    put(ws, 'I3', '="截至 "&TEXT(库_截止,"yyyy-mm-dd")&"；本月＝"&库_年&"年"&库_月&"月"', font=F_TOTAL)
    ws.merge_cells('I3:P3')
    tot = KC0 - 1
    boxes = [('A4', '总进货金额', 'C4', f'={p_purch("1", "库_截止")}'), ('D4', '总销售额', 'F4', f'={p_sales("1", "库_截止")}'),
             ('H4', '本月入库金额', 'J4', f'=S{tot}'), ('L4', '本月销售额', 'N4', f'=V{tot}'), ('P4', '库存总值', 'R4', f'=M{tot}'),
             ('T4', '整体利润', 'V4', f'=O{tot}')]
    for lref, txt, vref, f in boxes:          # 标签、数字各占两栏（序号栏很窄；大一点的金额不会变 ###）
        ws.merge_cells(f'{lref}:{CL(CI(lref[:-1]) + 1)}4')
        label(ws, lref, txt, bold=True)
        put(ws, vref, f, MONEYZ, F_BIG)
        if vref != 'C4':
            ws.merge_cells(f'{vref}:{CL(CI(vref[:-1]) + 1)}4')
    for rg, txt in (('G5:O5', '="截至 "&TEXT(库_截止,"yyyy-mm-dd")'), ('P5:Y5', '=库_年&"年"&库_月&"月"'), ('Z5:AA5', '预警')):
        ws.merge_cells(rg)
        cell = ws[rg.split(':')[0]]
        cell.value, cell.font, cell.fill, cell.alignment = txt, F_HEAD, FILL_HEAD, CENTER
    for k, h in zip(KC_VIS, KC_HEAD):
        head(ws, 6, c[k], h)
    for k in KC_HID:
        head(ws, 6, c[k], k, helper=True)
    ws.row_dimensions[6].height = 34
    total(ws, tot, c['seq'], '合计')
    for k in ('code', 'name', 'spec', 'unit', 'cat', 'avg', 'warn', 'st'):
        total(ws, tot, c[k], '')
    for k in ('q0', 'cqi', 'cqo', 'adj', 'qc', 'vc', 'rev', 'prof', 'qs', 'vs', 'mqi', 'mvi', 'mqo', 'mvo', 'mrv', 'mpf', 'qe', 've'):
        money = k in ('vc', 'rev', 'prof', 'vs', 'mvi', 'mvo', 'mrv', 'mpf', 've')
        total(ws, tot, c[k], f'=SUM({c[k]}{KC0}:{c[k]}{KC0 + N_SP - 1})', MONEYZ if money else NUMZ)
    for i in range(1, N_SP + 1):
        x = KC0 + i - 1
        C = lambda k: f'{c[k]}{x}'
        ok = C('ok')
        g = lambda body: f'=IF({ok}=1,{body},"")'
        helper(ws, x, c['ok'], f'=INDEX(spm_ok,{i})', INT)
        helper(ws, x, c['ic'], f'=IF({ok}=1,{ix_at(i, "库_截止")},0)', INT)
        helper(ws, x, c['is_'], f'=IF({ok}=1,{ix_at(i, "库_月初-1")},0)', INT)
        helper(ws, x, c['ie'], f'=IF({ok}=1,{ix_at(i, "库_月末")},0)', INT)
        helper(ws, x, c['il'], f'=IF({ok}=1,{ix_last(i)},0)', INT)
        ic, is_, ie, il = C('ic'), C('is_'), C('ie'), C('il')
        warn = f'INDEX(spm_warn,{i})'
        stop = f'INDEX(spm_stop,{i})="是"'
        helper(ws, x, c['qn'], f'=IF({ok}=1,{qv("qa", i, il)},0)', NUM)
        qn = C('qn')
        helper(ws, x, c['stn'], f'=IF({ok}<>1,0,IF({stop},0,IF({qn}<-{EPS},3,IF({qn}<={EPS},2,IF(AND({warn}>=0,{qn}<={warn}),1,0)))))', INT)
        f = {'seq': g(i), 'code': g(f'INDEX(spm_code,{i})'), 'name': g(f'INDEX(spm_name,{i})'), 'spec': g(f'INDEX(spm_spec,{i})'),
             'unit': g(f'INDEX(spm_unit,{i})'), 'cat': g(f'INDEX(spm_cat,{i})'),
             'q0': g(f'INDEX(spm_q0,{i})'), 'cqi': g(qv('cqi', i, ic)), 'cqo': g(qv('cqo', i, ic)),
             'qc': g(qv('qa', i, ic)), 'vc': g(qv('va', i, ic)), 'rev': g(qv('crv', i, ic)),
             'prof': g(f'{qv("crv", i, ic)}-{qv("cvo", i, ic)}'),
             'qs': g(qv('qa', i, is_)), 'vs': g(qv('va', i, is_)),
             'mqi': g(f'{qv("cqi", i, ie)}-{qv("cqi", i, is_)}'), 'mvi': g(f'{qv("cvi", i, ie)}-{qv("cvi", i, is_)}'),
             'mqo': g(f'{qv("cqo", i, ie)}-{qv("cqo", i, is_)}'), 'mvo': g(f'{qv("cvo", i, ie)}-{qv("cvo", i, is_)}'),
             'mrv': g(f'{qv("crv", i, ie)}-{qv("crv", i, is_)}'),
             'qe': g(qv('qa', i, ie)), 've': g(qv('va', i, ie)),
             'warn': g(f'IF({warn}>=0,{warn},"")')}
        f['adj'] = g(f'{C("qc")}-{C("q0")}-{C("cqi")}+{C("cqo")}')
        f['avg'] = g(f'IF({C("qc")}>{EPS},{C("vc")}/{C("qc")},"")')
        f['mpf'] = g(f'{C("mrv")}-{C("mvo")}')
        qc = C('qc')
        f['st'] = g(f'IF({stop},"停用",IF({qc}<-{EPS},"负库存",IF({qc}<={EPS},"缺货",IF(AND({warn}>=0,{qc}<={warn}),"低于预警","正常"))))')
        fm = {k: NUMZ for k in ('q0', 'cqi', 'cqo', 'adj', 'qc', 'qs', 'mqi', 'mqo', 'qe', 'warn')}
        fm.update({k: MONEYZ for k in ('vc', 'rev', 'prof', 'vs', 'mvi', 'mvo', 'mrv', 'mpf', 've')})
        fm.update({'avg': PRICE, 'seq': INT})
        for k, v in f.items():
            plain(ws, x, c[k], v, fm.get(k))
    rng_ = f'A{KC0}:{last}{KC0 + N_SP - 1}'
    stc = f'{c["st"]}{KC0}:{c["st"]}{KC0 + N_SP - 1}'
    cf_bad_b(ws, stc, f'OR(${c["st"]}{KC0}="缺货",${c["st"]}{KC0}="负库存")')
    cf_remind_b(ws, stc, f'${c["st"]}{KC0}="低于预警"')
    lined(ws, rng_, f'${c["ok"]}{KC0}=1')
    for k in KC_HID:
        ws.column_dimensions[c[k]].hidden = True
    nm('kc_stn', loc(KC, c['stn'], KC0, KC0 + N_SP - 1))
    widths(ws, {c['seq']: 9, c['code']: 12, c['name']: 22, c['spec']: 14, c['unit']: 6, c['cat']: 9, **{c[k]: 12 for k in KC_VIS[6:25]},
                c['vc']: 14, c['rev']: 14, c['prof']: 13, c['ve']: 14, c['warn']: 8, c['st']: 9, **{c[k]: 7 for k in KC_HID}})
    ws.freeze_panes = f'D{KC0}'
    ws.auto_filter.ref = f'A6:{last}{KC0 + N_SP - 1}'
    helper(ws, 2, 'AJ', f'=MAX({KC0},IFERROR(LOOKUP(2,1/({c["ok"]}{KC0}:{c["ok"]}{KC0 + N_SP - 1}=1),ROW({c["ok"]}{KC0}:{c["ok"]}{KC0 + N_SP - 1})),{KC0}))', INT)
    PRINT[KC] = f"'{KC}'!$A$1:INDEX('{KC}'!${last}$1:${last}${KC0 + N_SP - 1},'{KC}'!$AJ$2)"
    ws.print_title_rows = '5:6'
    setup_print(ws)
    items = [('库_截止', '=IF(ISNUMBER(B3),INT(B3),IF(首_最后>0,首_最后,首_基准))', DATE),
             ('库_年', '=IF(ISNUMBER(E3),INT(E3),首_年)', INT),
             ('库_月', '=IF(ISNUMBER(G3),MAX(1,MIN(12,INT(G3))),首_月)', INT),
             ('库_月初', '=DATE(库_年,库_月,1)', DATE),
             ('库_月末', '=EOMONTH(库_月初,0)', DATE)]
    hidden_names(ws, items, 'AL', 'AM')


# ───────────────────────────── 商品明细账
MX_COLS = ['seq', 'date', 'type', 'no', 'party', 'qin', 'qout', 'price', 'amt', 'qa', 'va', 'avg', 'rev', 'gp', 'tip']
MX_HEAD = ['序号', '日期', '类型', '单据编号', '往来单位／原因', '入库数量', '出库数量', '单价\n（进价成本）', '金额\n（入＋、出－）', '结存数量',
           '结存金额', '平均成本', '销售额', '毛利', '说明']
MXc = {k: CL(i + 1) for i, k in enumerate(MX_COLS)}
MXc.update({'t': 'R', 'src': 'S', 'srow': 'T'})
MX0 = 8


def sheet_mxz(ws, r):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = MXc
    sheet_title(ws, '商品明细账（一个商品每一笔进出，移动加权平均）', 'O')
    note_line(ws, '黄格选产品编码（空着＝第一个有进出的商品）和起止日期（空着＝全部）。同一天先算进货、再算销货、最后算库存调整；单价：进货＝进价，'
                  '出库、客户退货、盘点＝当时的平均成本。卖光的那一笔用剩下的金额（不留零头）。最多列 ' + f'{N_MXZ:,}' + ' 笔。', 'O', height=36)
    label(ws, 'A3', '产品编码')
    sel(ws, 'B3')
    ws['B3'].number_format = '@'
    label(ws, 'D3', '起始日期')
    sel(ws, 'E3', DATE)
    label(ws, 'F3', '截止日期')
    sel(ws, 'G3', DATE)
    dv_list(ws, '=报_商品下拉', 'B3')
    for d_ in ws.data_validations.dataValidation:
        d_.errorStyle = 'warning'
        d_.error = '不在【商品资料】里'
    put(ws, 'I3', '=IF(账_商品<=0,"没有这个产品编码",INDEX(spm_name,账_商品)&"  "&INDEX(spm_spec,账_商品)&"（"&INDEX(spm_unit,账_商品)&"）  共 "'
                  '&账_笔数&" 笔"&IF(账_笔数>' + str(N_MXZ) + ',"，只列前 ' + f'{N_MXZ:,}' + ' 笔",""))', font=F_TOTAL)
    ws.merge_cells('I3:O3')
    infos = [('A4', '期初结存（起始日期以前）'), ('A5', '期末结存（截止日期）')]
    put(ws, 'A4', '起始以前结存', font=F_TOTAL)
    put(ws, 'C4', '数量')
    put(ws, 'D4', '=账_前量', NUM)
    put(ws, 'E4', '金额')
    put(ws, 'F4', '=账_前额', MONEY)
    put(ws, 'G4', '本期入库')
    put(ws, 'H4', '=账_入', NUM)
    put(ws, 'I4', '本期出库')
    put(ws, 'J4', '=账_出', NUM)
    put(ws, 'A5', '截止结存', font=F_TOTAL)
    put(ws, 'C5', '数量')
    put(ws, 'D5', '=账_后量', NUM)
    put(ws, 'E5', '金额')
    put(ws, 'F5', '=账_后额', MONEY)
    put(ws, 'G5', '本期销售额')
    put(ws, 'H5', '=账_销', MONEY)
    put(ws, 'I5', '本期毛利')
    put(ws, 'J5', '=账_利', MONEY)
    for k, h in zip(MX_COLS, MX_HEAD):
        head(ws, 7, c[k], h)
    for k in ('t', 'src', 'srow'):
        head(ws, 7, c[k], k, helper=True)
    ws.row_dimensions[7].height = 32
    for k in range(1, N_MXZ + 1):
        x = MX0 + k - 1
        t = f'${c["t"]}{x}'
        helper(ws, x, c['t'], f'=IF({k}<=MIN(账_笔数,{N_MXZ}),账_首+{k}-1,0)', INT)
        helper(ws, x, c['src'], f'=IF({t}>0,INDEX(dyl_src,{t}),0)', INT)
        helper(ws, x, c['srow'], f'=IF({t}>0,INDEX(dyl_srow,{t}),0)', INT)
        s_, sr = f'${c["src"]}{x}', f'MAX(1,${c["srow"]}{x})'
        g = lambda body: f'=IF({t}>0,{body},"")'
        L_ = lambda k_: f'INDEX(dyl_{k_},{t})'
        f = {'seq': g(k), 'date': g(L_('d')),
             'type': g(f'IF({s_}=1,CHOOSE(INDEX(jhm_tc,{sr}),{JH_T}),IF({s_}=2,CHOOSE(INDEX(xsm_tc,{sr}),{XS_T}),'
                       f'CHOOSE(INDEX(tzm_tc,{sr}),{TZ_T})))'),
             'no': g(f'IF({s_}=1,INDEX({r.jh("bn")},{sr})&"",IF({s_}=2,INDEX({r.xs("bn")},{sr})&"",""))'),
             'party': g(f'IF({s_}=1,INDEX(jhm_su,{sr}),IF({s_}=2,INDEX(xsm_cu,{sr}),INDEX({r.c(TZ, TZc["note"], R0, TZ1)},{sr})&""))'),
             'qin': g(f'IF({L_("dq")}>0,{L_("dq")},"")'), 'qout': g(f'IF({L_("dq")}<0,-{L_("dq")},"")'),
             'price': g(f'IF({L_("dq")}<>0,ABS({L_("dv")}/{L_("dq")}),"")'), 'amt': g(L_('dv')),
             'qa': g(L_('qa')), 'va': g(L_('va')), 'avg': g(f'IF({L_("qa")}>{EPS},{L_("va")}/{L_("qa")},"")'),
             'rev': g(f'IF({s_}=2,{L_("rv")},"")'), 'gp': g(f'IF({s_}=2,{L_("rv")}+{L_("dv")},"")'),
             'tip': g(f'IF({L_("fb")}=1,"没有库存：成本按最近的平均价（没有就按参考进价）",IF({L_("qa")}<-{EPS},"负库存（先卖后进）",'
                      f'IF({L_("cx")}<>0,"那时没有库存：这笔进货差价算进利润","")))')}
        fm = {'date': DATE, 'qin': NUM, 'qout': NUM, 'price': PRICE, 'amt': MONEY, 'qa': NUM, 'va': MONEY, 'avg': PRICE, 'rev': MONEY,
              'gp': MONEY, 'seq': INT}
        for k_, v in f.items():
            plain(ws, x, c[k_], v, fm.get(k_))
    cf_bad_b(ws, f'O{MX0}:O{MX0 + N_MXZ - 1}', f'LEFT($O{MX0},3)="负库存"')
    cf_remind_b(ws, f'O{MX0}:O{MX0 + N_MXZ - 1}', f'AND($O{MX0}<>"",LEFT($O{MX0},3)<>"负库存")')
    lined(ws, f'A{MX0}:O{MX0 + N_MXZ - 1}', f'${c["t"]}{MX0}>0')
    for k in ('t', 'src', 'srow'):
        ws.column_dimensions[c[k]].hidden = True
    widths(ws, {'A': 9, 'B': 12, 'C': 10, 'D': 22, 'E': 20, 'F': 10, 'G': 10, 'H': 11, 'I': 13, 'J': 10, 'K': 13, 'L': 11, 'M': 12,
                'N': 12, 'O': 40})
    ws.freeze_panes = f'A{MX0}'
    helper(ws, 2, 'V', f'={MX0 - 1}+MIN(账_笔数,{N_MXZ})', INT)
    PRINT[MXZ] = f"'{MXZ}'!$A$1:INDEX('{MXZ}'!$O$1:$O${MX0 + N_MXZ - 1},'{MXZ}'!$V$2)"
    ws.print_title_rows = '7:7'
    setup_print(ws)
    code_ = 'B3'
    k0 = f'账_商品*{KEY_P}+(账_起-{D_BASE})*{KEY_D}-1'
    k1 = f'账_商品*{KEY_P}+(账_止-{D_BASE})*{KEY_D}+{KEY_D - 1}'
    items = [('账_商品', f'=IF(TRIM({code_}&"")="",IF(动账数>0,INDEX(dyl_p,1),IFERROR(MATCH(1,spm_ok,0),0)),'
                        f'IFERROR(MATCH({esc(tr(code_))},spm_code,0),-1))', INT),
             ('账_起', '=IF(ISNUMBER(E3),INT(E3),1)', DATE),
             ('账_止', f'=IF(ISNUMBER(G3),INT(G3),{D_MAX})', DATE),
             ('账_前', f'=IF(账_商品<=0,0,IFERROR(IF(INDEX(dyl_p,MATCH({k0},dyl_S,1))=账_商品,MATCH({k0},dyl_S,1),0),0))', INT),
             ('账_后', f'=IF(账_商品<=0,0,IFERROR(IF(INDEX(dyl_p,MATCH({k1},dyl_S,1))=账_商品,MATCH({k1},dyl_S,1),0),0))', INT),
             ('账_首', f'=IF(账_商品<=0,0,IFERROR(MATCH({k0},dyl_S,1),0)+1)', INT),
             ('账_笔数', '=IF(账_商品<=0,0,IF(账_后=0,0,MAX(0,账_后-账_首+1)))', INT),
             ('账_前量', f'=IF(账_商品<=0,0,{qv("qa", "账_商品", "账_前")})', NUM),
             ('账_前额', f'=IF(账_商品<=0,0,{qv("va", "账_商品", "账_前")})', MONEY),
             ('账_后量', f'=IF(账_商品<=0,0,{qv("qa", "账_商品", "账_后")})', NUM),
             ('账_后额', f'=IF(账_商品<=0,0,{qv("va", "账_商品", "账_后")})', MONEY),
             ('账_入', f'=IF(账_商品<=0,0,{qv("cqi", "账_商品", "账_后")}-{qv("cqi", "账_商品", "账_前")})', NUM),
             ('账_出', f'=IF(账_商品<=0,0,{qv("cqo", "账_商品", "账_后")}-{qv("cqo", "账_商品", "账_前")})', NUM),
             ('账_销', f'=IF(账_商品<=0,0,{qv("crv", "账_商品", "账_后")}-{qv("crv", "账_商品", "账_前")})', MONEY),
             ('账_利', f'=IF(账_商品<=0,0,账_销-({qv("cvo", "账_商品", "账_后")}-{qv("cvo", "账_商品", "账_前")}))', MONEY)]
    hidden_names(ws, items, 'X', 'Y')


# ───────────────────────────── 销货明细
XM_COLS = ['seq', 'date', 'no', 'cust', 'type', 'code', 'name', 'spec', 'unit', 'qty', 'price', 'amt', 'rcv', 'unpaid', 'uc', 'cost',
           'prof', 'note']
XM_HEAD = ['序号', '日期', '单据编号', '客户', '类型', '产品编码', '品名', '规格', '单位', '数量', '单价', '金额', '已收', '未收',
           '进价\n（平均成本）', '本单成本', '本单利润', '备注']
XMc = {k: CL(i + 1) for i, k in enumerate(XM_COLS)}
XMc.update({'key': 'T', 'srow': 'U', 'pos': 'V'})
XM0 = 7


def sheet_xm(ws, r):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = XMc
    sheet_title(ws, '销货明细（进价、本单成本、本单利润）', 'R')
    note_line(ws, '黄格选起止日期（空着＝首页的那个月）；客户、产品编码可以不选（＝全部）。按日期排，同一天按录的先后。进价＝出库那时的平均成本（移动加权平均），'
                  '本单成本＝数量×进价（客户退货是负的），本单利润＝金额－本单成本。补差价、退款、送货费这种只有金额的行没有成本。最多列 '
                  f'{N_XM:,} 行（合计是全部的）。', 'R', height=44)
    for ref, lab in (('A3', '起始日期'), ('C3', '截止日期'), ('E3', '客户'), ('H3', '产品编码')):
        label(ws, ref, lab)
    sel(ws, 'B3', DATE)
    sel(ws, 'D3', DATE)
    sel(ws, 'F3')
    ws.merge_cells('F3:G3')
    sel(ws, 'I3')
    ws['I3'].number_format = '@'
    dv_list(ws, '=报_客户下拉', 'F3')
    dv_list(ws, '=报_商品下拉', 'I3')
    for d_ in ws.data_validations.dataValidation:
        d_.errorStyle = 'warning'
        d_.error = '不在表里（照样可以选，要跟销货登记填的一样）'
    put(ws, 'K3', '=TEXT(明细_起,"yyyy-mm-dd")&" 至 "&TEXT(明细_止,"yyyy-mm-dd")&"  共 "&明细_数&" 行"&IF(明细_数>' + str(N_XM) +
        ',"（只列前 ' + f'{N_XM:,}' + ' 行）","")&IF(明细_商品=-1,"  产品编码不在商品资料里","")', font=F_TOTAL)
    ws.merge_cells('K3:R3')
    for k, h in zip(XM_COLS, XM_HEAD):
        head(ws, 5, c[k], h)
    for k in ('key', 'srow', 'pos'):
        head(ws, 5, c[k], k, helper=True)
    ws.row_dimensions[5].height = 32
    tot = XM0 - 1
    for k in XM_COLS:
        total(ws, tot, c[k], '')
    ws[f'A{tot}'] = '合计'
    for k, f in (('qty', 'SUMIFS(xsm_q,xsm_fk,">0")'), ('amt', 'SUMIFS(xsm_a,xsm_fk,">0")'), ('rcv', 'SUMIFS(xsm_rv,xsm_fk,">0")'),
                 ('cost', 'SUMIFS(xsm_cost,xsm_fk,">0")')):
        ws[f'{c[k]}{tot}'] = '=' + f
        ws[f'{c[k]}{tot}'].number_format = NUMZ if k == 'qty' else MONEYZ
    ws[f'{c["unpaid"]}{tot}'] = f'={c["amt"]}{tot}-{c["rcv"]}{tot}'
    ws[f'{c["prof"]}{tot}'] = f'={c["amt"]}{tot}-{c["cost"]}{tot}'
    for k in ('unpaid', 'prof'):
        ws[f'{c[k]}{tot}'].number_format = MONEYZ
    for k in range(1, N_XM + 1):
        x = XM0 + k - 1
        key, sr_, pos = f'${c["key"]}{x}', f'${c["srow"]}{x}', f'${c["pos"]}{x}'
        helper(ws, x, c['key'], f'=IF({k}<=MIN(明细_数,{N_XM}),SMALL(xsm_fk,{k}),0)', '0')
        helper(ws, x, c['srow'], f'=IF({key}>0,{key}-INT({key}/{KEY_S})*{KEY_S},0)', INT)
        sr = f'MAX(1,{sr_})'
        X = lambda k_: f'INDEX(xsm_{k_},{sr})'
        mk = f'{X("pi")}*{KEY_P}+({X("du")}-{D_BASE})*{KEY_D}+2*{KEY_S}+{DY_XS}+{sr_}'
        helper(ws, x, c['pos'], f'=IF({sr_}>0,IF({X("pi")}>0,MATCH({mk},dyl_S,1),0),0)', INT)
        g = lambda body: f'=IF({sr_}>0,{body},"")'
        E = lambda k_: f'INDEX({r.xs(k_)},{sr})'
        f = {'seq': g(k), 'date': g(X('du')), 'no': g(f'{E("bn")}&""'), 'cust': g(X('cu')),
             'type': g(f'CHOOSE(MAX(1,{X("tc")}),{XS_T})'), 'code': g(f'{E("code")}&""'), 'name': g(f'{E("name")}&""'),
             'spec': g(f'{E("spec")}&""'), 'unit': g(f'{E("unit")}&""'), 'qty': g(f'IF({X("q")}=0,"",{X("q")})'),
             'price': g(f'IF(ISNUMBER({E("price")}),{E("price")},"")'), 'amt': g(X('a')), 'rcv': g(X('rv')),
             'unpaid': g(f'{X("a")}-{X("rv")}'),
             'uc': g(f'IF(AND({pos}>0,{X("q")}<>0),INDEX(dyl_uc,MAX(1,{pos})),"")'), 'cost': g(X('cost')),
             'prof': g(f'{X("a")}-{X("cost")}'), 'note': g(f'{E("note")}&""')}
        fm = {'date': DATE, 'qty': NUM, 'price': PRICE, 'amt': MONEY, 'rcv': MONEY, 'unpaid': MONEYZ, 'uc': PRICE, 'cost': MONEY,
              'prof': MONEY, 'seq': INT}
        for k_, v in f.items():
            plain(ws, x, c[k_], v, fm.get(k_))
    cf_bad_b(ws, f'{c["prof"]}{XM0}:{c["prof"]}{XM0 + N_XM - 1}', f'AND(ISNUMBER(${c["prof"]}{XM0}),${c["prof"]}{XM0}<0)')
    lined(ws, f'A{XM0}:R{XM0 + N_XM - 1}', f'${c["srow"]}{XM0}>0')
    for k in ('key', 'srow', 'pos'):
        ws.column_dimensions[c[k]].hidden = True
    widths(ws, {'A': 9, 'B': 12, 'C': 22, 'D': 18, 'E': 9, 'F': 12, 'G': 20, 'H': 12, 'I': 6, 'J': 9, 'K': 10, 'L': 13, 'M': 12, 'N': 12,
                'O': 12, 'P': 13, 'Q': 13, 'R': 20})
    ws.freeze_panes = f'D{XM0}'
    helper(ws, 2, 'X', f'={XM0 - 1}+MIN(明细_数,{N_XM})', INT)
    PRINT[XM] = f"'{XM}'!$A$1:INDEX('{XM}'!$R$1:$R${XM0 + N_XM - 1},'{XM}'!$X$2)"
    ws.print_title_rows = '5:5'
    setup_print(ws)
    items = [('明细_起', '=IF(ISNUMBER(B3),INT(B3),首_月初)', DATE),
             ('明细_止', '=IF(ISNUMBER(D3),INT(D3),IF(ISNUMBER(B3),MAX(明细_起,首_月末),首_月末))', DATE),
             ('明细_客户', '=TRIM(F3&"")', GEN),
             ('明细_商品', f'=IF(TRIM(I3&"")="",0,IFERROR(MATCH({esc(tr("I3"))},spm_code,0),-1))', INT),
             ('明细_数', '=COUNT(xsm_fk)', INT)]
    hidden_names(ws, items, 'Z', 'AA')


# ───────────────────────────── 利润汇总
def sheet_lr(ws, r):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_title(ws, '利润汇总', 'J')
    note_line(ws, '黄格选年份（空着＝首页的）。销售额＝销货登记的金额（退货、退款是负的）；销售成本＝移动加权平均算的；盘盈、盘亏报损＝库存调整按当时的'
                  '平均成本；进货差价＝厂家补差价、退款里算不进库存的（那时候没有库存，或没有产品编码的进货）。利润＝销售额－销售成本＋盘盈－盘亏报损－进货差价。', 'J',
              height=44)
    label(ws, 'A3', '年份')
    sel(ws, 'B3', '0')
    dv_list(ws, ','.join(str(y) for y in range(2024, 2041)), 'B3')
    put(ws, 'D3', '=利_年&"年"', font=F_TOTAL)
    hdrs(ws, 5, 'A', ['月份', '销售额', '销售成本', '销售毛利', '毛利率', '盘盈', '盘亏、报损', '进货差价', '利润', '进货金额'])
    for mth in range(1, 13):
        x = 5 + mth
        a, b = f'DATE(利_年,{mth},1)', f'EOMONTH(DATE(利_年,{mth},1),0)'
        plain(ws, x, 'A', f'{mth}月')
        lr_row(ws, x, a, b)
    x = 18
    total(ws, x, 'A', '全年')
    for cl in 'BCDFGHIJ':
        total(ws, x, cl, f'=SUM({cl}6:{cl}17)', MONEYZ)
    total(ws, x, 'E', f'=IF(B{x}=0,"",D{x}/B{x})', PCTZ)
    x = 19
    total(ws, x, 'A', '开账以来（整体利润）')
    lr_row(ws, x, '1', f'{D_MAX}', tot=True)
    widths(ws, {'A': 22, **{cl: 14 for cl in 'BCDFGHIJ'}, 'E': 9})
    ws.freeze_panes = 'B6'
    PRINT[LR] = f"'{LR}'!$A$1:$J$19"
    setup_print(ws)
    items = [('利_年', '=IF(ISNUMBER(B3),INT(B3),首_年)', INT)]
    hidden_names(ws, items, 'L', 'M')


def lr_row(ws, x, a, b, tot=False):
    put_ = total if tot else plain
    put_(ws, x, 'B', f'={p_sales(a, b)}', MONEYZ)
    put_(ws, x, 'C', f'={p_cost(a, b)}', MONEYZ)
    put_(ws, x, 'D', f'=B{x}-C{x}', MONEYZ)
    put_(ws, x, 'E', f'=IF(B{x}=0,"",D{x}/B{x})', PCTZ)
    put_(ws, x, 'F', f'={p_gain(a, b)}', MONEYZ)
    put_(ws, x, 'G', f'={p_loss(a, b)}', MONEYZ)
    put_(ws, x, 'H', f'={p_diff(a, b)}', MONEYZ)
    put_(ws, x, 'I', f'=D{x}+F{x}-G{x}-H{x}', MONEYZ)
    put_(ws, x, 'J', f'={p_purch(a, b)}', MONEYZ)
    ws[f'I{x}'].font = F_TOTAL
