"""Build the A089 entry book (录入本, 第三版 = her 12-01 layout). Inputs are yellow, light-green cells are default formulas (typing
over them is fine), grey cells are worked out. Hidden helper columns (right of every table, after an empty column) carry what the
defaults, the 已付／未付 and the dashboards need. Every formula only looks at its own row, a few rows above, or one short sum —
typing a row stays quick. presets: None (the cells stay empty: migrate89 fills them) or a module with the base data (空白范本／示范)."""
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from ebase89 import *
from calc89 import code_of, month_in

W_DATE = 12


def build_entry(presets=None):
    NAMES.clear()
    wb = Workbook()
    wb.remove(wb.active)
    sh = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _names(wb)
    _jc(sh[JC], presets)
    _sy(sh[SY], presets)
    _kh(sh[KH], presets)
    _ry(sh[RY], presets)
    _sp(sh[SP], presets)
    _rw(sh[RW])
    _jg(sh[JG])
    _qy(sh[QY])
    _bz(sh[BZ])
    _zj(sh[ZJ])
    _gj(sh[GJ])
    _xs(sh[XS])
    _kc(sh[KC], presets)
    _hb(sh[HB])
    _fy(sh[FY], presets)
    _gz(sh[GZ])
    _tz(sh[TZ])
    for ws in wb.worksheets:
        fit_widths(ws)
    return wb


# ===================================================================================== names
LIST_OF = {  # list name: (sheet, column, first row, last row)
    'L_账户': (JC, ACCc['name'], JR0, ACC1), 'L_类别': (JC, CATc['name'], JR0, CAT1), 'L_商业': (SY, SYc['name'], SY_R0, SY1),
    'L_客户': (KH, KHc['name'], KH_R0, KH1), 'L_人员': (RY, RYc['name'], RY_R0, RY1), 'L_商品': (SP, SPc['name'], SP_R0, SP1),
    'L_结算': (KH, JSc['name'], JS_R0, JS1)}
HV = []      # (name, label, formula, fmt) of the hidden helper cells of 基础资料 (L label, M value)


def _names(wb):
    HV.clear()
    op = cell(JC, 'B', SET['open'])
    asof = cell(JC, 'B', SET['asof'])
    HV.append(('录_开账日', '开账日期（空＝2026-01-01）', f'=IF(ISNUMBER({op}),INT({op}),DATE(2026,1,1))', DATE))
    last = ','.join(f'IFERROR(_xlfn.MAXIFS({rng(sh_, c_, r0, r1)},{rng(sh_, c_, r0, r1)},"<3E+5"),0)'
                    for sh_, c_, r0, r1 in ((XS, XSc['date'], XS_R0, XS1), (GJ, GJc['date'], GJ_R0, GJ1),
                                            (ZJ, ZJc['date'], ZJ_R0, ZJ1)))
    HV.append(('录_最后日', '最后一笔记录的日期', f'=INT(MAX(录_开账日,{last}))', DATE))
    HV.append(('录_截止日', '截止日期（空＝最后一笔）', f'=IF(ISNUMBER({asof}),INT({asof}),录_最后日)', DATE))
    for nm_, (sh_, c_, r0, r1) in LIST_OF.items():
        r_ = rng(sh_, c_, r0, r1)
        HV.append((f'录_n{nm_[2:]}', f'{nm_[2:]}清单有几行', f'=IFERROR(LOOKUP(2,1/({r_}<>""),ROW({r_}))-{r0 - 1},0)', '0'))
    for i, (name, _l, _f, _fmt) in enumerate(HV):
        add_name(wb, name, cell(JC, JC_HV, JR0 + i))
    for nm_, (sh_, c_, r0, r1) in LIST_OF.items():
        add_name(wb, nm_, f'OFFSET({cell(sh_, c_, r0)},0,0,MAX(1,录_n{nm_[2:]}),1)')


# ===================================================================================== 基础资料
def _jc(ws, P):
    ws.sheet_properties.tabColor = TAB_NAVY
    sheet_title(ws, '基础资料', 'A', 'J')
    for c_, t, last in (('A', '① 设置', 'B'), ('D', '② 资金账户', 'E'), ('G', '③ 收支类别', 'J')):
        ws.merge_cells(f'{c_}2:{last}2')
        section(ws, 2, t, col(c_))
    for c_, t in (('A', '项目'), ('B', '设置'), ('D', '账户名称★'), ('E', '期初余额\n（开账那天）'), ('G', '类别名称★'), ('H', '类型★'),
                  ('I', '利润表项目\n（费用、其他收入填）'), ('J', '备注')):
        head(ws, JC_HR, c_, t)
    ws.row_dimensions[JC_HR].height = 34
    for k in SET_KEYS:
        r = SET[k]
        plain(ws, r, 'A', SET_LABELS[k], wrap=True)
        inp(ws, r, 'B', None, DATE if k in ('open', 'asof') else None)
        ws.row_dimensions[r].height = 44
    for r in range(JR0, ACC1 + 1):
        inp(ws, r, 'D')
        inp(ws, r, 'E', None, MONEY0)
    for r in range(JR0, CAT1 + 1):
        for c_ in 'GHIJ':
            inp(ws, r, c_)
    dv(ws, ','.join(CAT_TYPES), f'H{JR0}:H{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'I{JR0}:I{CAT1}')
    # 类型 explained, under ①
    r = SET['asof'] + 2
    section(ws, r, '收支类别的“类型”决定一笔钱记到哪里')
    expl = [('收货款', '客户、商业（代收货款）、业务员（业务结算交底价款）打来的货款，对象填他；退款记支出'),
            ('付货款', '付给厂家（供应商）的进货款，对象填供应商（采购录入里的名字）；商品登记、期初余额（预付／应付货款）里有的供应商'
                       '自动带这个类别，只在采购录入出现的要自己选'),
            ('付商业费用', '付给商业的过票费、配送费、高开费，对象填商业'),
            ('发高开提成', '发给业务员的高开返点、提成，对象填业务员'),
            ('发工资', '发后勤工资，对象填人员'), ('付返利红包', '发连锁店员的红包，对象填客户'),
            ('费用', '公司的费用，选利润表项目（配送成本、返点成本或营业费用的一项）'),
            ('其他收入', '营业返利、利息等，选利润表项目'),
            ('上游保证金／下游保证金', '交给厂家的（支出）、厂家退回（收入）／代理交来的（收入）、退给代理（支出）'),
            ('借款', '借入（收入）、还本（支出），对象填借款方'), ('往来款', '备用金、借支、其他往来，对象填他'),
            ('股东往来', '股东投入（收入）、提款（支出）'), ('内部转账', '自己账户之间转钱，填对方账户')]
    for i, (t, d) in enumerate(expl):
        rr = r + 1 + i
        plain(ws, rr, 'A', t)
        plain(ws, rr, 'B', d, wrap=True)
        ws.row_dimensions[rr].height = max(32, 15 * -(-len(d) // 21) + 2)     # about 21 characters a line in column B
    widths(ws, {'A': 30, 'B': 46, 'C': 2, 'D': 16, 'E': 14, 'F': 2, 'G': 16, 'H': 12, 'I': 14, 'J': 34, 'K': 2,
                JC_HL: 22, JC_HV: 12})
    # hidden helper cells (L label, M value)
    head(ws, JC_HR, JC_HL, '（自动）', helper=True)
    head(ws, JC_HR, JC_HV, '值', helper=True)
    for i, (name, label, f, fmt) in enumerate(HV):
        helper(ws, JR0 + i, JC_HL, f'{name}：{label}')
        helper(ws, JR0 + i, JC_HV, f, fmt)
    hide(ws, [JC_HL, JC_HV])
    if P:
        ws.cell(SET['name'], 2, P.CO_NAME)
        ws.cell(SET['open'], 2, P.OPEN)
        for i, (n, amt) in enumerate(P.ACCOUNTS):
            ws.cell(JR0 + i, 4, n)
            if amt is not None:
                ws.cell(JR0 + i, 5, amt)
        for i, (n, t, item, nt) in enumerate(P.CATS):
            for j, v in enumerate((n, t, item, nt)):
                if v:
                    ws.cell(JR0 + i, 7 + j, v)


# ===================================================================================== 商业登记
PK_OFF = {'客户': 100000, '代收货款': 200000, '业务结算': 300000}   # 资金录入 pk: list × 100000 + row in 客户／商业／人员登记


def _pool_cols(ws, cmap, keyexpr, r0, r1, name_col, hdr_row, label):
    """hidden: what this party has paid (资金录入 收货款), credits (往来调整 客户折让／坏账核销), returns (销售录入 负数), 期初应收 and the pool
    the 已付 of 销售录入 is taken from (先欠先还 by row order)"""
    for k, t in (('rcv', '收款'), ('adj', '折让核销'), ('ret', '退货'), ('open', '期初应收'), ('pool', '可冲（' + label + '）')):
        head(ws, hdr_row, cmap[k], t, helper=True)
    zk, zn = rng(ZJ, ZJH['pk'], ZJ_R0, ZJ1), rng(ZJ, ZJH['net'], ZJ_R0, ZJ1)
    tzo, tzt, tza, tzd = (rng(TZ, TZc['obj'], TZ_R0, TZ1), rng(TZ, TZc['atype'], TZ_R0, TZ1), rng(TZ, TZc['amt'], TZ_R0, TZ1),
                          rng(TZ, TZc['date'], TZ_R0, TZ1))
    rlk, rla = rng(XS, XSH['lk'], XS_R0, XS_R0 + N_RET - 1), rng(XS, XSH['la'], XS_R0, XS_R0 + N_RET - 1)
    qi, qo, qa = rng(QY, QYc['item'], QY_R0, QY1), rng(QY, QYc['obj'], QY_R0, QY1), rng(QY, QYc['amt'], QY_R0, QY1)
    for r in range(r0, r1 + 1):
        nmx = f'{name_col}{r}'
        key = keyexpr(nmx)
        e = lambda body: f'=IF({tx(nmx)}="",0,{body})'
        crit = esc(tx(nmx))
        helper(ws, r, cmap['rcv'], e(f'SUMIF({zk},{PK_OFF[label]}+ROW()-{r0 - 1},{zn})'), MONEY0)
        helper(ws, r, cmap['adj'], e(f'SUMIFS({tza},{tzo},{crit},{tzt},"客户折让",{tzd},">="&录_开账日)'
                                     f'+SUMIFS({tza},{tzo},{crit},{tzt},"坏账核销",{tzd},">="&录_开账日)'), MONEY0)
        helper(ws, r, cmap['ret'], e(f'-SUMIF({rlk},{esc(key)},{rla})'), MONEY0)
        helper(ws, r, cmap['open'], e(f'SUMIFS({qa},{qi},"应收账款",{qo},{crit})'), MONEY0)
        c = lambda k: f'{cmap[k]}{r}'
        helper(ws, r, cmap['pool'], f'={c("rcv")}+{c("adj")}+{c("ret")}-{c("open")}', MONEY0)
    hide(ws, [cmap[k] for k in POOL_KEYS])


def _sy(ws, P):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_title(ws, '商业（过票商业、厂家直发、自营）', 'A', 'L')
    ws.merge_cells('M1:T1')
    c = ws['M1']
    c.value, c.font, c.fill, c.alignment = '核算业务提成标准（业务员承担的高开扣点、快递）', F_TITLE, FILL_TITLE, A_VC
    heads_spec(ws, SY_HR, SYc, SY_SPEC, height=58)
    inputs(ws, SYc, [k for k, _ in SY_SPEC], SY_R0, SY1, dict(r1=RATE, r2=RATE, r3a=RATE, r3b=RATE, s_noinv=RATE, s_inv=RATE,
                                                               e_half=RATE, t3=MONEY0, e_hi=MONEY0))
    dv(ws, ','.join(SY_TYPES), f'{SYc["type"]}{SY_R0}:{SYc["type"]}{SY1}')
    dv(ws, '出库金额（票面金额）,进货金额,提款金额', f'{SYc["b1"]}{SY_R0}:{SYc["b1"]}{SY1}')
    dv(ws, ','.join(B3_BASES), f'{SYc["b3"]}{SY_R0}:{SYc["b3"]}{SY1}')
    _pool_cols(ws, SYH, lambda n: f'"2|"&{tx(n)}', SY_R0, SY1, SYc['name'], SY_HR, '代收货款')
    widths(ws, {'A': 6, 'B': 14, 'C': 24, 'D': 12, 'E': 8, 'F': 12, 'G': 18, 'H': 10, 'I': 10, 'J': 10, 'K': 10, 'L': 12, 'M': 13,
                'N': 13, 'O': 12, 'P': 14, 'Q': 12, 'R': 10, 'S': 18, 'T': 20, 'U': 2})
    ws.freeze_panes = f'C{SY_R0}'
    if P:
        for i, row in enumerate(P.BIZ):
            for k, v in row.items():
                if v not in (None, ''):
                    ws[f'{SYc[k]}{SY_R0 + i}'] = v


# ===================================================================================== 客户登记 (+ 结算方式)
def _kh(ws, P):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_title(ws, '客户（开户）', 'A', 'I')
    ws.merge_cells('K1:O1')
    c = ws['K1']
    c.value, c.font, c.fill, c.alignment = '销售结算方式（客户登记、销售录入选这里的；新的方式往下加）', F_TITLE, FILL_TITLE, A_VC
    heads_spec(ws, KH_HR, KHc, KH_SPEC, height=40)
    heads_spec(ws, KH_HR, JSc, JS_SPEC, height=40)
    inputs(ws, KHc, ['code', 'name', 'region', 'sp', 'biz', 'ktype', 'settle', 'note'], KH_R0, KH1)
    jsn, jsd = rng(KH, JSc['name'], JS_R0, JS1), rng(KH, JSc['days'], JS_R0, JS1)
    for r in range(KH_R0, KH1 + 1):
        s = f'{KHc["settle"]}{r}'
        dflt(ws, r, KHc['days'], f'=IF({tx(s)}="","",IFERROR(IF(INDEX({jsd},MATCH({esc(tx(s))},{jsn},0))&""="","",'
                                 f'INDEX({jsd},MATCH({esc(tx(s))},{jsn},0))),""))', '0')
    dv(ws, '=L_人员', f'{KHc["sp"]}{KH_R0}:{KHc["sp"]}{KH1}')
    dv(ws, '=L_商业', f'{KHc["biz"]}{KH_R0}:{KHc["biz"]}{KH1}')
    dv(ws, ','.join(KH_TYPES), f'{KHc["ktype"]}{KH_R0}:{KHc["ktype"]}{KH1}')
    dv(ws, '=L_结算', f'{KHc["settle"]}{KH_R0}:{KHc["settle"]}{KH1}')
    # 结算方式 table
    inputs(ws, JSc, [k for k, _ in JS_SPEC], JS_R0, JS1, dict(days='0'))
    dv(ws, ','.join(WHO), f'{JSc["who"]}{JS_R0}:{JSc["who"]}{JS1}')
    dv(ws, ','.join(GKR), f'{JSc["gkr"]}{JS_R0}:{JSc["gkr"]}{JS1}')
    head(ws, KH_HR, JSH['who'], 'who', helper=True)
    head(ws, KH_HR, JSH['gkr'], 'gkr', helper=True)
    for r in range(JS_R0, JS1 + 1):
        w, g = f'{JSc["who"]}{r}', f'{JSc["gkr"]}{r}'
        helper(ws, r, JSH['who'], f'=IF({tx(w)}="商业",2,IF({tx(w)}="业务员",3,1))', '0')
        helper(ws, r, JSH['gkr'], f'=IF({tx(g)}="当月发",2,IF({tx(g)}="不发",3,1))', '0')
    hide(ws, JSH.values())
    _pool_cols(ws, KHH, lambda n: f'"1|"&{tx(n)}', KH_R0, KH1, KHc['name'], KH_HR, '客户')
    widths(ws, {'A': 6, 'B': 38, 'C': 9, 'D': 12, 'E': 13, 'F': 11, 'G': 11, 'H': 9, 'I': 18, 'J': 2, 'K': 12, 'L': 14, 'M': 15,
                'N': 9, 'O': 46, 'R': 2})
    ws.freeze_panes = f'C{KH_R0}'
    if P:
        for i, row in enumerate(P.SETTLES):
            for k, v in zip(('name', 'who', 'gkr', 'days', 'note'), row):
                if v not in (None, ''):
                    ws[f'{JSc[k]}{JS_R0 + i}'] = v
        for i, row in enumerate(getattr(P, 'CUSTOMERS', [])):
            for k, v in row.items():
                if v not in (None, ''):
                    ws[f'{KHc[k]}{KH_R0 + i}'] = v


# ===================================================================================== 人员登记
def _ry(ws, P):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_title(ws, '人员（公司、后勤、业务员、代理）', 'A', 'E')
    heads_spec(ws, RY_HR, RYc, RY_SPEC, height=30)
    inputs(ws, RYc, [k for k, _ in RY_SPEC], RY_R0, RY1)
    for r in range(RY_R0, RY1 + 1):
        ws[f'{RYc["rule"]}{r}'].alignment = A_WRAP
    dv(ws, ','.join(RY_TYPES), f'{RYc["rtype"]}{RY_R0}:{RYc["rtype"]}{RY1}')
    head(ws, RY_HR, RYH['rt'], '类型码', helper=True)
    for r in range(RY_R0, RY1 + 1):
        t = f'{RYc["rtype"]}{r}'
        helper(ws, r, RYH['rt'], f'={code_of(tx(t), RY_TYPES)}', '0')
    _pool_cols(ws, RYH, lambda n: f'"3|"&{tx(n)}', RY_R0, RY1, RYc['name'], RY_HR, '业务结算')
    hide(ws, [RYH['rt']])
    widths(ws, {'A': 6, 'B': 12, 'C': 9, 'D': 9, 'E': 100, 'F': 2})
    ws.freeze_panes = f'C{RY_R0}'
    if P:
        for i, row in enumerate(P.PERSONS):
            for k, v in row.items():
                if v not in (None, ''):
                    ws[f'{RYc[k]}{RY_R0 + i}'] = v


# ===================================================================================== 商品登记
def _sp(ws, P):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_title(ws, '商品（价格表）', 'A', 'L')
    heads_spec(ws, SP_HR, SPc, SP_SPEC, height=40)
    inputs(ws, SPc, [k for k, _ in SP_SPEC], SP_R0, SP1, dict(cost=PRICE, dj=PRICE, gh=PRICE, retail=PRICE))
    widths(ws, {'A': 6, 'B': 24, 'C': 18, 'D': 6, 'E': 7, 'F': 26, 'G': 26, 'H': 10, 'I': 11, 'J': 10, 'K': 10, 'L': 16})
    ws.freeze_panes = f'C{SP_R0}'
    if P:
        for i, row in enumerate(P.PRODUCTS):
            for k, v in row.items():
                if v not in (None, ''):
                    ws[f'{SPc[k]}{SP_R0 + i}'] = v


# ===================================================================================== 任务登记
def _period(x):
    """(first day, last day) of what a 任务 日期 cell says: a year (2026), a month (2026-11 / 2026年11月 / 202611) or a date (that month)"""
    yr = f'AND(ISNUMBER({x}),{x}>=2000,{x}<=2100)'
    lo = f'IF({yr},DATE({x},1,1),{month_in(x)})'
    hi = f'IF({yr},DATE({x},12,31),IF({month_in(x)}=0,0,EOMONTH({month_in(x)},0)))'
    return lo, hi


def _rw(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    sheet_title(ws, '任务目标（业务员每月；供应商、客户、业务员全年）', 'A', 'O')
    heads_spec(ws, RW_HR, RWLc, RWL_SPEC, height=40)
    heads_spec(ws, RW_HR, RWRc, RWR_SPEC, height=40)
    inputs(ws, RWLc, ['ym', 'sp', 'target'], RW_R0, RW1, dict(target=MONEY0))
    inputs(ws, RWRc, ['y', 'obj', 'prod', 'metric', 'target', 'award', 'pre'], RW_R0, RW1, dict(target=MONEY0, pre=MONEY0))
    dv(ws, '=L_人员', f'{RWLc["sp"]}{RW_R0}:{RWLc["sp"]}{RW1}')
    dv(ws, ','.join(RW_METRICS), f'{RWRc["metric"]}{RW_R0}:{RWRc["metric"]}{RW1}')
    S = lambda c_: rng(XS, XSc[c_], XS_R0, XS1)
    G = lambda c_: rng(GJ, GJc[c_], GJ_R0, GJ1)
    for k, t in (('llo', '左·起'), ('lhi', '左·止'), ('rlo', '右·起'), ('rhi', '右·止'), ('rmt', '指标码')):
        head(ws, RW_HR, RWH[k], t, helper=True)
    for r in range(RW_R0, RW1 + 1):
        L_ = lambda k: f'{RWLc[k]}{r}'
        R_ = lambda k: f'{RWRc[k]}{r}'
        H_ = lambda k: f'{RWH[k]}{r}'
        lo, hi = _period(L_('ym'))
        helper(ws, r, RWH['llo'], f'=IF({tx(L_("ym"))}="",0,{lo})', DATE)
        helper(ws, r, RWH['lhi'], f'=IF({tx(L_("ym"))}="",0,{hi})', DATE)
        lo, hi = _period(R_('y'))
        helper(ws, r, RWH['rlo'], f'=IF({tx(R_("y"))}="",0,{lo})', DATE)
        helper(ws, r, RWH['rhi'], f'=IF({tx(R_("y"))}="",0,{hi})', DATE)
        helper(ws, r, RWH['rmt'], f'={code_of(tx(R_("metric")), RW_METRICS)}', '0')
        inr = lambda a: f'{a},">="&{H_("llo")},{a},"<="&{H_("lhi")}'
        dflt(ws, r, RWLc['done'], f'=IF(OR({tx(L_("sp"))}="",{H_("llo")}=0),"",SUMIFS({S("djamt")},{S("sp")},{esc(tx(L_("sp")))},'
                                  f'{inr(S("date"))}))', MONEY0)
        auto(ws, r, RWLc['rate'], f'=IF(AND(ISNUMBER({L_("done")}),N({L_("target")})<>0),{L_("done")}/{L_("target")},"")', PCT1)
        obj = esc(tx(R_('obj')))
        prod = f'IF(OR({tx(R_("prod"))}="",{tx(R_("prod"))}="所有产品"),"<>",{esc(tx(R_("prod")))})'
        inr2 = lambda a: f'{a},">="&{H_("rlo")},{a},"<="&{H_("rhi")}'
        sale = lambda v: (f'SUMIFS({S(v)},{S("cus")},{obj},{S("prod")},{prod},{inr2(S("date"))})'
                          f'+SUMIFS({S(v)},{S("sp")},{obj},{S("prod")},{prod},{inr2(S("date"))})'
                          f'+SUMIFS({S(v)},{S("biz")},{obj},{S("prod")},{prod},{inr2(S("date"))})')
        pur = lambda v: (f'SUMIFS({G(v)},{G("sup")},{obj},{G("prod")},{prod},{inr2(G("date"))})'
                         f'+SUMIFS({G(v)},{G("biz")},{obj},{G("prod")},{prod},{inr2(G("date"))})')
        body = f'CHOOSE({H_("rmt")},{sale("amt")},{sale("qty")},{pur("amt")}-({pur("disc")}),{pur("qty")})'
        dflt(ws, r, RWRc['done'], f'=IF(OR({tx(R_("obj"))}="",{H_("rlo")}=0,{H_("rmt")}=0,{H_("rmt")}>4),"",N({R_("pre")})+{body})',
             MONEY0)
        auto(ws, r, RWRc['rate'], f'=IF(AND(ISNUMBER({R_("done")}),N({R_("target")})<>0),{R_("done")}/{R_("target")},"")', PCT1)
        ws[R_('award')].alignment = A_WRAP
    hide(ws, RWH.values())
    for c_ in (RWLc['rate'], RWRc['rate']):
        ws.conditional_formatting.add(f'{c_}{RW_R0}:{c_}{RW1}',
                                      DataBarRule(start_type='num', start_value=0, end_type='num', end_value=1, color='FF63BE7B',
                                                  showValue=True))
    widths(ws, {'A': 10, 'B': 10, 'C': 11, 'D': 13, 'E': 16, 'F': 2, 'G': 8, 'H': 28, 'I': 20, 'J': 9, 'K': 15, 'L': 15, 'M': 16,
                'N': 40, 'O': 15, 'P': 2})
    ws.freeze_panes = f'A{RW_R0}'
    c = ws.cell(1, 16, '已完成（淡绿）＝录入本算的：左边＝这个月他的底价结算（销售录入 P 列）；右边＝那一年（或那个月）的销售额、销售数量、'
                      '进货额（减折算）、进货数量（对象是客户、业务员、商业或供应商都认；商品空着或“所有产品”＝全部）＋开账前已完成。'
                      '毛利、费用、利润看报表本。可以直接改。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.column_dimensions['P'].width = 2


# ===================================================================================== 价格调整、期初余额、保证金登记、往来调整
def _jg(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_title(ws, '价格调整', 'A', 'F')
    note(ws, '某个商品从哪天起换价：只填要改的价（空着的不变）。销售、采购按单子的日期取那天有效的价（起用日期 ≤ 那天、最近的一行）。', 'F', height=34)
    heads_spec(ws, JG_HR, JGc, JG_SPEC, height=34)
    inputs(ws, JGc, [k for k, _ in JG_SPEC], JG_R0, JG1, dict(date=DATE, cost=PRICE, dj=PRICE, gh=PRICE))
    dv(ws, '=L_商品', f'{JGc["prod"]}{JG_R0}:{JGc["prod"]}{JG1}')
    widths(ws, {'A': 12, 'B': 24, 'C': 12, 'D': 12, 'E': 12, 'F': 40})
    ws.freeze_panes = f'A{JG_R0}'


def _qy(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_title(ws, '期初余额（含应收账款、不含库存）', 'A', 'D')
    note(ws, '开账那天的余额（库存的期初数量填在【实时自动库存】，资金账户的期初填在【基础资料】），金额都填正数：应收账款（客户、'
             '商业、业务员欠的货款，一个对象一行）、预付货款、应收保证金、其他应收＝人家欠我们；应付货款、应付保证金、其他应付、借款、'
             '应付商业费用、应付高开提成、应付工资、应返红包＝我们欠人家。', 'D', height=46)
    heads_spec(ws, QY_HR, QYc, QY_SPEC, height=34)
    inputs(ws, QYc, [k for k, _ in QY_SPEC], QY_R0, QY1, dict(amt=MONEY0))
    dv(ws, ','.join(QY_ITEMS), f'{QYc["item"]}{QY_R0}:{QYc["item"]}{QY1}')
    head(ws, QY_HR, QYH['nk'], '对象键', helper=True)
    for r in range(QY_R0, QY1 + 1):
        helper(ws, r, QYH['nk'], f'={nk(QYc["obj"] + str(r))}')
    hide(ws, [QYH['nk']])
    widths(ws, {'A': 18, 'B': 30, 'C': 17, 'D': 60, 'E': 2})
    ws.freeze_panes = f'A{QY_R0}'


def _bz(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_title(ws, '保证金（上游）', 'A', 'E')
    sheet_title(ws, '保证金（下游）', 'G', 'M')
    heads_spec(ws, BZ_HR, BZLc, BZL_SPEC, height=30)
    heads_spec(ws, BZ_HR, BZRc, BZR_SPEC, height=30)
    inputs(ws, BZLc, [k for k, _ in BZL_SPEC], BZ_R0, BZ1, dict(amt=MONEY0))
    inputs(ws, BZRc, [k for k, _ in BZR_SPEC], BZ_R0, BZ1, dict(amt=MONEY0))
    for r in range(BZ_R0, BZ1 + 1):
        ws[f'{BZRc["prod"]}{r}'].alignment = A_WRAP
    widths(ws, {'A': 6, 'B': 28, 'C': 12, 'D': 8, 'E': 28, 'F': 2, 'G': 6, 'H': 28, 'I': 10, 'J': 26, 'K': 10, 'L': 8, 'M': 20})
    ws.freeze_panes = f'A{BZ_R0}'
    c = ws.cell(1, 15, '这张是登记簿（备查）：保证金的帐按【期初余额】的应收保证金／应付保证金和【资金录入】的上游保证金／下游保证金算，'
                       '报表本【保证金台账】看余额。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.column_dimensions['O'].width = 40


def _tz(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '往来调整（不经过账户的）', 'A', 'E')
    note(ws, '客户折让（票折、让价：冲应收、减收入）；坏账核销（冲应收、记坏账损失）；业务员扣款／补发（少发／多发他的高开，例如客户不回款扣他的'
             '底价和费用）；商业费用调整（商业实际收的跟测算的差额，正数＝多收）；厂家返利（厂家欠我们的返利，冲货款、记营业返利）。金额填正数。',
         'E', height=46)
    heads_spec(ws, TZ_HR, TZc, TZ_SPEC, height=30)
    inputs(ws, TZc, [k for k, _ in TZ_SPEC], TZ_R0, TZ1, dict(date=DATE, amt=MONEY0))
    dv(ws, ','.join(TZ_TYPES), f'{TZc["atype"]}{TZ_R0}:{TZc["atype"]}{TZ1}')
    head(ws, TZ_HR, TZH['nk'], '对象键', helper=True)
    for r in range(TZ_R0, TZ1 + 1):
        helper(ws, r, TZH['nk'], f'={nk(TZc["obj"] + str(r))}')
    hide(ws, [TZH['nk']])
    widths(ws, {'A': 12, 'B': 30, 'C': 12, 'D': 12, 'E': 50, 'F': 2})
    ws.freeze_panes = f'A{TZ_R0}'


# ===================================================================================== 资金录入
def _zj(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '资金台帐（所有账户收支混合登记，一笔一行）', 'A', 'J')
    heads_spec(ws, ZJ_HR, ZJc, ZJ_SPEC, height=40)
    inputs(ws, ZJc, ['date', 'acct', 'memo', 'inc', 'out', 'peer', 'obj', 'note'], ZJ_R0, ZJ1, dict(date=DATE, inc=MONEY0, out=MONEY0))
    dv(ws, '=L_账户', f'{ZJc["acct"]}{ZJ_R0}:{ZJc["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{ZJc["cat"]}{ZJ_R0}:{ZJc["cat"]}{ZJ1}')
    dv(ws, '=L_账户', f'{ZJc["peer"]}{ZJ_R0}:{ZJc["peer"]}{ZJ1}')
    H = ZJH
    for k, t in (('key', '账户键'), ('pkey', '对方键'), ('prow', '上一笔·本账户'), ('pprow', '上一笔·对方'), ('pbal', '对方余额'),
                 ('ct', '类型码'), ('ot', '对象类型'), ('pk', '收货款键'), ('net', '收－支'), ('spk', '付货款键')):
        head(ws, ZJ_HR, H[k], t, helper=True)
    acc_names, acc_open = rng(JC, ACCc['name'], JR0, ACC1), rng(JC, ACCc['open'], JR0, ACC1)
    cat_names, cat_types = rng(JC, CATc['name'], JR0, CAT1), rng(JC, CATc['type'], JR0, CAT1)
    isacc = lambda x: f'ISNUMBER(MATCH({esc(tx(x))},{acc_names},0))'
    found = lambda sh_, c_, r0, r1, x: f'ISNUMBER(MATCH({esc(tx(x))},{rng(sh_, c_, r0, r1)},0))'
    qnk, qit = rng(QY, QYH['nk'], QY_R0, QY1), rng(QY, QYc['item'], QY_R0, QY1)
    # a category of a given type (the last one in the list whose name has `kw`, else the last of that type)
    def cat_of(ctype, kw=None):
        base = f'INDEX({cat_names},MATCH(1,INDEX(({cat_types}="{ctype}")*1,0),0))&""'
        if kw:
            kwm = f'INDEX({cat_names},MATCH(1,INDEX(({cat_types}="{ctype}")*ISNUMBER(SEARCH("{kw}",{cat_names})),0),0))&""'
            return f'IFERROR({kwm},IFERROR({base},""))'
        return f'IFERROR({base},"")'
    L_, M_, F_, P_ = H['key'], H['pkey'], ZJc['bal'], H['pbal']

    def prev_bal(key, prow, r):
        opening = f'N(IFERROR(INDEX({acc_open},MATCH({esc(key)},{acc_names},0)),0))'
        if r == ZJ_R0:
            return opening
        i = f'{prow}-{ZJ_R0 - 1}'
        return (f'IF({prow}=0,{opening},IF(INDEX(${L_}${ZJ_R0}:{L_}{r - 1},{i})={key},INDEX(${F_}${ZJ_R0}:{F_}{r - 1},{i}),'
                f'INDEX(${P_}${ZJ_R0}:{P_}{r - 1},{i})))')

    for r in range(ZJ_R0, ZJ1 + 1):
        z = lambda k: f'{ZJc[k]}{r}'
        h = lambda k: f'{H[k]}{r}'
        d, a, inc, out, cat, peer, obj = z('date'), z('acct'), z('inc'), z('out'), z('cat'), z('peer'), z('obj')
        ok = (f'AND(ISNUMBER({d}),INT(N({d}))>=录_开账日,{isacc(a)},OR({inc}&""<>"",{out}&""<>""),OR({inc}&""="",{out}&""=""),'
              f'OR({inc}&""="",ISNUMBER({inc})),OR({out}&""="",ISNUMBER({out})))')
        helper(ws, r, L_, f'=IF({ok},{tx(a)},"")')
        helper(ws, r, H['ct'], f'=IF({tx(cat)}="",0,IFERROR(MATCH(TRIM(INDEX({cat_types},MATCH({esc(tx(cat))},{cat_names},0))&""),{CT_ARR},0),0))', '0')
        helper(ws, r, M_, f'=IF({h("key")}="","",IF(AND({h("ct")}={CT["内部转账"]},{isacc(peer)},{tx(peer)}<>{h("key")}),{tx(peer)},""))')
        helper(ws, r, H['prow'], f'=IF({h("key")}="",0,{prev_row(L_, h("key"), r, ZJ_R0, ZJ_WIN, two=M_)})', '0')
        helper(ws, r, H['pprow'], f'=IF({h("pkey")}="",0,{prev_row(L_, h("pkey"), r, ZJ_R0, ZJ_WIN, two=M_)})', '0')
        auto(ws, r, F_, f'=IF({h("key")}="","",{prev_bal(h("key"), h("prow"), r)}+N({inc})-N({out}))', MONEY0)
        helper(ws, r, P_, f'=IF({h("pkey")}="","",{prev_bal(h("pkey"), h("pprow"), r)}-N({inc})+N({out}))', MONEY0)
        helper(ws, r, H['ot'], (f'=IF({tx(obj)}="",0,IF({found(KH, KHc["name"], KH_R0, KH1, obj)},1,'
                                f'IF({found(SY, SYc["name"], SY_R0, SY1, obj)},2,IF({found(RY, RYc["name"], RY_R0, RY1, obj)},3,4))))'), '0')
        pos = (f'CHOOSE({h("ot")},MATCH({esc(tx(obj))},{rng(KH, KHc["name"], KH_R0, KH1)},0),'
               f'MATCH({esc(tx(obj))},{rng(SY, SYc["name"], SY_R0, SY1)},0),MATCH({esc(tx(obj))},{rng(RY, RYc["name"], RY_R0, RY1)},0))')
        helper(ws, r, H['pk'], f'=IF(AND({h("key")}<>"",{h("ct")}={CT["收货款"]},{h("ot")}>=1,{h("ot")}<=3),'
                               f'{h("ot")}*100000+{pos},0)', '0')
        helper(ws, r, H['net'], f'=IF({h("key")}="",0,N({inc})-N({out}))', MONEY0)
        helper(ws, r, H['spk'], f'=IF(AND({h("key")}<>"",{h("ct")}={CT["付货款"]}),{nk(obj)},"")')
        # 收支类别 default: 对方账户 → 内部转账; else by who the 对象 is and which way the money goes
        isin = f'N({inc})>0'
        rt = f'IFERROR(INDEX({rng(RY, RYH["rt"], RY_R0, RY1)},MATCH({esc(tx(obj))},{rng(RY, RYc["name"], RY_R0, RY1)},0)),0)'
        issup = (f'OR({found(SP, SPc["sup"], SP_R0, SP1, obj)},'
                 f'ISNUMBER(MATCH(1,INDEX(({qnk}={nk(obj)})*(({qit}="预付货款")+({qit}="应付货款")),0),0)))')
        guess = (f'IF({tx(peer)}<>"",{cat_of("内部转账")},CHOOSE({h("ot")}+1,"",{cat_of("收货款", "客户")},'
                 f'IF({isin},{cat_of("收货款", "商业")},{cat_of("付商业费用")}),'
                 f'IF({rt}=1,IF({isin},{cat_of("收货款", "业务")},{cat_of("发高开提成", "高开")}),IF({rt}=2,IF({isin},{cat_of("往来款")},'
                 f'{cat_of("发工资")}),IF({isin},{cat_of("收货款", "客户")},{cat_of("往来款")}))),IF({issup},{cat_of("付货款")},"")))')
        dflt(ws, r, ZJc['cat'], f'=IF(OR({tx(a)}="",AND({tx(peer)}="",{tx(obj)}="")),"",{guess})')
    hide(ws, H.values())
    _zj_dash(ws)
    widths(ws, {'A': 12, 'B': 13, 'C': 40, 'D': 12, 'E': 12, 'F': 14, 'G': 16, 'H': 18, 'I': 34, 'J': 16, 'K': 2})
    ws.freeze_panes = f'A{ZJ_R0}'


def _zj_dash(ws):
    """rows 2..9: her 资金 dashboard (date range, 收入／支出／结余, and the accounts)"""
    D = ZJ_DASH
    k_, p_ = rng(ZJ, ZJH['key'], ZJ_R0, ZJ1), rng(ZJ, ZJH['pkey'], ZJ_R0, ZJ1)
    dd, di, do = rng(ZJ, ZJc['date'], ZJ_R0, ZJ1), rng(ZJ, ZJc['inc'], ZJ_R0, ZJ1), rng(ZJ, ZJc['out'], ZJ_R0, ZJ1)
    s = f'IF(ISNUMBER({D["start"]}),INT({D["start"]}),录_开账日)'
    e = f'IF(ISNUMBER({D["end"]}),INT({D["end"]}),录_截止日)'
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
    ws['B8'].value = '空着＝开账日到截止日'
    ws['B8'].font = Font(name=FONT, size=9, color='FF7F7F7F')
    ws.merge_cells('B8:C8')
    hdr = [('F', '账户名称'), ('G', '收入'), ('H', '支出'), ('I', '结余（收入－支出）'), ('J', '期末余额')]
    for c_, t in hdr:
        c = ws[f'{c_}2']
        c.value, c.font, c.fill, c.border, c.alignment = t, Font(name=FONT, size=10, bold=True, color='FF833C0B'), fill('FFFBE4D5'), BOX, A_C
    acc_names, acc_open = rng(JC, ACCc['name'], JR0, ACC1), rng(JC, ACCc['open'], JR0, ACC1)
    nrow = D['acc1'] - D['acc0'] + 1
    for i in range(nrow):
        rr = D['acc0'] + i
        k = i + 1
        last = i == nrow - 1
        # the last row: the account in that place, or "其余 n 个账户" when there are more accounts than rows
        if last:
            name = f'IF(录_n账户>{nrow},"其余 "&(录_n账户-{nrow - 1})&" 个账户",IF({k}>录_n账户,"",INDEX({acc_names},{k})&""))'
        else:
            name = f'IF({k}>录_n账户,"",INDEX({acc_names},{k})&"")'
        c = ws[f'F{rr}']
        c.value, c.font, c.border, c.alignment = f'={name}', Font(name=FONT, size=10, bold=True), BOX, A_L
        inn = lambda acc: (f'SUMIFS({di},{k_},{acc},{dd},">="&{s},{dd},"<="&{e})+SUMIFS({do},{p_},{acc},{dd},">="&{s},{dd},"<="&{e})')
        out = lambda acc: (f'SUMIFS({do},{k_},{acc},{dd},">="&{s},{dd},"<="&{e})+SUMIFS({di},{p_},{acc},{dd},">="&{s},{dd},"<="&{e})')
        bal = lambda acc: (f'N(INDEX({acc_open},MATCH({acc},{acc_names},0)))+SUMIFS({di},{k_},{acc},{dd},"<="&{e})'
                           f'-SUMIFS({do},{k_},{acc},{dd},"<="&{e})+SUMIFS({do},{p_},{acc},{dd},"<="&{e})-SUMIFS({di},{p_},{acc},{dd},"<="&{e})')
        a = f'$F{rr}'
        if last:
            # 其余: the totals over all accounts minus the rows above
            others = lambda col_: f'SUM({col_}{D["acc0"]}:{col_}{rr - 1})'
            allin = (f'SUMIFS({di},{k_},"<>",{dd},">="&{s},{dd},"<="&{e})+SUMIFS({do},{p_},"<>",{dd},">="&{s},{dd},"<="&{e})')
            allout = (f'SUMIFS({do},{k_},"<>",{dd},">="&{s},{dd},"<="&{e})+SUMIFS({di},{p_},"<>",{dd},">="&{s},{dd},"<="&{e})')
            allbal = (f'SUM({acc_open})+SUMIFS({di},{k_},"<>",{dd},"<="&{e})-SUMIFS({do},{k_},"<>",{dd},"<="&{e})')
            fg = f'=IF({a}="","",IF(录_n账户>{nrow},{allin}-{others("G")},{inn(a)}))'
            fh = f'=IF({a}="","",IF(录_n账户>{nrow},{allout}-{others("H")},{out(a)}))'
            fj = f'=IF({a}="","",IF(录_n账户>{nrow},{allbal}-{others("J")},{bal(a)}))'
        else:
            fg = f'=IF({a}="","",{inn(a)})'
            fh = f'=IF({a}="","",{out(a)})'
            fj = f'=IF({a}="","",{bal(a)})'
        for c_, f_, color in (('G', fg, 'FF1F3864'), ('H', fh, 'FFC00000'), ('I', f'=IF({a}="","",G{rr}-H{rr})', 'FF2E7D32'),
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
def _dash(ws, title_text, spans, flt, data, unit_label):
    """spans: dict(title, c1, c2, c3) = column ranges like 'A:C'; flt: dict(label, unit, dlabel, d1, to, d2) = cells (ranges);
    data: dict(tot, paid, open, f_tot, f_paid, f_open) = formulas"""
    for rr, h_ in ((2, 20), (3, 32), (4, 6), (5, 24), (6, 18), (7, 30)):
        ws.row_dimensions[rr].height = h_
    first, last = spans['band']
    for rr in (2, 3):
        for cc in range(col(first), col(last) + 1):
            ws.cell(rr, cc).fill = FILL_BAND
    t0, t1 = spans['title']
    merge_val(ws, f'{t0}2:{t1}3', title_text, F_DTITLE, FILL_BAND, Alignment(horizontal='center', vertical='center'))
    for key, lab in (('tot', '总金额'), ('paid', '已付金额'), ('open', '未付金额')):
        c0, c1 = spans[key]
        merge_val(ws, f'{c0}2:{c1}2', lab, F_DLABEL, FILL_CARD, Alignment(horizontal='left', vertical='bottom', indent=1))
        merge_val(ws, f'{c0}3:{c1}3', data[key], F_DV[key], FILL_CARD, Alignment(horizontal='center', vertical='center'),
                  '#,##0.00')
    # mini chart (data bars) left of the query
    m0, m1 = spans['chart']
    for i, (key, lab) in enumerate((('open', '未付金额'), ('paid', '已付金额'), ('tot', '总金额'))):
        rr = 5 + i
        c = ws[f'{m0}{rr}']
        c.value, c.font, c.alignment = lab, F_DSMALL, A_R
        nxt = letter(col(m0) + 1)
        merge_val(ws, f'{nxt}{rr}:{m1}{rr}', f'={spans[key][0]}3', F_DSMALL, None, Alignment(horizontal='left', vertical='center'),
                  '#,##0.00')
    databar(ws, f'{letter(col(m0) + 1)}5:{letter(col(m0) + 1)}7')
    # query row
    for key, txt in (('label', unit_label), ('dlabel', '日期查询'), ('to', '至')):
        c0, c1 = flt[key]
        merge_val(ws, f'{c0}5:{c1}5' if c0 != c1 else f'{c0}5', txt, F_DLABEL, FILL_LBL, A_C, border=BOX)
    for key in ('unit', 'd1', 'd2'):
        c0, c1 = flt[key]
        merge_val(ws, f'{c0}5:{c1}5' if c0 != c1 else f'{c0}5', None, Font(name=FONT, size=11), FILL_SEL, A_C,
                  DATE if key != 'unit' else None, border=BOX)
    for key, lab in (('tot', '总金额'), ('paid', '已付金额'), ('open', '未付金额')):
        c0, c1 = spans['f' + key]
        merge_val(ws, f'{c0}6:{c1}6' if c0 != c1 else f'{c0}6', lab, Font(name=FONT, size=10, color='FF595959'), FILL_CARD2[key], A_C)
        merge_val(ws, f'{c0}7:{c1}7' if c0 != c1 else f'{c0}7', data['f' + key], F_DV2[key], FILL_CARD2[key], A_C, YUAN)


# ===================================================================================== 采购录入
def _gj(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '采购（厂家发到商业的货；来票日期＝发货日期）', 'A', 'N')
    heads_spec(ws, GJ_HR, GJc, GJ_SPEC, height=44)
    inputs(ws, GJc, ['date', 'idate', 'biz', 'qty', 'disc', 'invno'], GJ_R0, GJ1, dict(date=DATE, idate=DATE, disc=MONEY0, invno=TEXT))
    dv(ws, '=L_商业', f'{GJc["biz"]}{GJ_R0}:{GJc["biz"]}{GJ1}')
    dv(ws, '=L_商品', f'{GJc["prod"]}{GJ_R0}:{GJc["prod"]}{GJ1}')
    dv(ws, ','.join(GJ_TERMS), f'{GJc["terms"]}{GJ_R0}:{GJc["terms"]}{GJ1}')
    H = GJH
    for k, t in (('ok', '算不算'), ('skey', '供应商键'), ('grp', '同一张票的首行'), ('net', '应付（金额－折算）'), ('cum', '累计应付'),
                 ('pool', '可冲（付款）'), ('paid', '已付'), ('gnet', '这张票应付'), ('gpaid', '这张票已付'),
                 ('shown', '已付（按核销状态）')):
        head(ws, GJ_HR, H[k], t, helper=True)
    sp_name, sp_sup = rng(SP, SPc['name'], SP_R0, SP1), rng(SP, SPc['sup'], SP_R0, SP1)
    zs, zn = rng(ZJ, ZJH['spk'], ZJ_R0, ZJ1), rng(ZJ, ZJH['net'], ZJ_R0, ZJ1)
    qi, qk, qa = rng(QY, QYc['item'], QY_R0, QY1), rng(QY, QYH['nk'], QY_R0, QY1), rng(QY, QYc['amt'], QY_R0, QY1)
    tzk, tzt, tza, tzd = (rng(TZ, TZH['nk'], TZ_R0, TZ1), rng(TZ, TZc['atype'], TZ_R0, TZ1), rng(TZ, TZc['amt'], TZ_R0, TZ1),
                          rng(TZ, TZc['date'], TZ_R0, TZ1))
    allq, alls, allg = (f'${H["skey"]}${GJ_R0}:${H["skey"]}${GJ1}', f'${H["net"]}${GJ_R0}:${H["net"]}${GJ1}',
                        f'${H["grp"]}${GJ_R0}:${H["grp"]}${GJ1}')
    for r in range(GJ_R0, GJ1 + 1):
        g = lambda k: f'{GJc[k]}{r}'
        h = lambda k: f'{H[k]}{r}'
        dflt(ws, r, GJc['sup'], f'=IF({tx(g("prod"))}="","",IFERROR(INDEX({sp_sup},MATCH({esc(tx(g("prod")))},{sp_name},0))&"",""))')
        inp(ws, r, GJc['prod'])
        dflt(ws, r, GJc['price'], f'=IF({tx(g("prod"))}="","",IFERROR({price_expr("cost", g("prod"), g("date"))},""))', PRICE)
        auto(ws, r, GJc['amt'], f'=IF(OR(NOT(ISNUMBER({g("qty")})),NOT(ISNUMBER({g("price")}))),"",ROUND({g("qty")}*{g("price")},2))', MONEY0)
        if r == GJ_R0:
            terms = '""'
        else:
            terms = (f'IFERROR(LOOKUP(2,1/((TRIM(${GJc["sup"]}${GJ_R0}:{GJc["sup"]}{r - 1}&"")={tx(g("sup"))})*'
                     f'(${GJc["terms"]}${GJ_R0}:{GJc["terms"]}{r - 1}<>"")),${GJc["terms"]}${GJ_R0}:{GJc["terms"]}{r - 1}),"")')
        dflt(ws, r, GJc['terms'], f'=IF({tx(g("sup"))}="","",{terms})')
        dflt(ws, r, GJc['invamt'], f'=IF(NOT(ISNUMBER({g("amt")})),"",{g("amt")}-N({g("disc")}))', MONEY0)
        dflt(ws, r, GJc['invst'], f'=IF(NOT(ISNUMBER({g("amt")})),"","已开")')
        # hidden helpers
        helper(ws, r, H['ok'], f'=IF(AND(ISNUMBER({g("date")}),INT(N({g("date")}))>=录_开账日,{tx(g("sup"))}<>"",ISNUMBER({g("amt")})),1,0)', '0')
        helper(ws, r, H['skey'], f'=IF({h("ok")}=0,"",{nk(g("sup"))})')
        if r == GJ_R0:
            grp = f'=IF({h("ok")}=0,"",ROW())'
        else:
            pv = lambda k: f'{GJc[k]}{r - 1}'
            # (核销状态 is not looked at: its default reads this group, that would go round in a circle)
            starts = (f'OR({g("terms")}&""<>"",{g("invno")}&""<>"",{g("invamt")}&""<>"",{g("invst")}&""<>"",'
                      f'{tx(g("sup"))}<>{tx(pv("sup"))},N({g("date")})<>N({pv("date")}),{H["grp"]}{r - 1}="")')
            grp = f'=IF({h("ok")}=0,"",IF({starts},ROW(),{H["grp"]}{r - 1}))'
        helper(ws, r, H['grp'], grp, '0')
        helper(ws, r, H['net'], f'=IF({h("ok")}=0,0,N({g("amt")})-N({g("disc")}))', MONEY0)
        helper(ws, r, H['cum'], (f'=IF({h("ok")}=0,0,SUMIFS(${H["net"]}${GJ_R0}:{H["net"]}{r},${H["skey"]}${GJ_R0}:{H["skey"]}{r},'
                                 f'{h("skey")},${H["net"]}${GJ_R0}:{H["net"]}{r},">0"))'), MONEY0)
        pool = (f'-SUMIF({zs},{esc(h("skey"))},{zn})+SUMIFS({qa},{qi},"预付货款",{qk},{esc(h("skey"))})'
                f'-SUMIFS({qa},{qi},"应付货款",{qk},{esc(h("skey"))})+SUMIFS({tza},{tzk},{esc(h("skey"))},{tzt},"厂家返利",{tzd},">="&录_开账日)'
                f'-SUMIFS({alls},{allq},{h("skey")},{alls},"<0")')
        helper(ws, r, H['pool'], f'=IF({h("ok")}=0,0,ROUND({pool},2))', MONEY0)
        helper(ws, r, H['paid'], f'=IF({h("net")}<=0,0,MIN({h("net")},MAX(0,{h("pool")}-({h("cum")}-{h("net")}))))', MONEY0)
        helper(ws, r, H['gnet'], f'=IF(AND({h("ok")}=1,{h("grp")}=ROW()),SUMIF({allg},ROW(),{alls}),"")', MONEY0)
        helper(ws, r, H['gpaid'], f'=IF(AND({h("ok")}=1,{h("grp")}=ROW()),SUMIF({allg},ROW(),${H["paid"]}${GJ_R0}:${H["paid"]}${GJ1}),"")', MONEY0)
        dflt(ws, r, GJc['st'], (f'=IF(OR({h("ok")}=0,{h("grp")}<>ROW()),"",IF({h("gnet")}<0,"退货",IF({h("gnet")}=0,"",'
                                f'IF({h("gpaid")}>={h("gnet")}-0.005,"已付清",IF({h("gpaid")}>0.005,"部分清","未付清")))))'))
        gst = f'TRIM(INDEX(${GJc["st"]}${GJ_R0}:${GJc["st"]}${GJ1},MAX(1,N({h("grp")})-{GJ_R0 - 1}))&"")'
        helper(ws, r, H['shown'], (f'=IF(OR({h("ok")}=0,{h("net")}<=0),0,IF({gst}="已付清",{h("net")},IF({gst}="未付清",0,'
                                   f'{h("paid")})))'), MONEY0)
    hide(ws, H.values())
    # dashboard
    q_, n_, p_, d_ = (rng(GJ, H['skey'], GJ_R0, GJ1), rng(GJ, H['net'], GJ_R0, GJ1), rng(GJ, H['shown'], GJ_R0, GJ1),
                      rng(GJ, GJc['date'], GJ_R0, GJ1))
    unit, d1, d2 = 'E5', 'H5', 'K5'
    crit = (f'{q_},IF({tx(unit)}="","<>",{esc(nk(unit))}),{d_},">="&IF(ISNUMBER({d1}),INT({d1}),0),'
            f'{d_},"<="&IF(ISNUMBER({d2}),INT({d2}),3E+5)')
    data = dict(tot=f'=SUMIF({n_},">0")', paid=f'=SUM({p_})', ftot=f'=SUMIFS({n_},{n_},">0",{crit})', fpaid=f'=SUMIFS({p_},{crit})')
    spans = dict(band=('A', 'N'), title=('A', 'C'), tot=('D', 'D'), paid=('E', 'F'), open=('G', 'J'), chart=('A', 'C'),
                 ftot=('D', 'D'), fpaid=('E', 'F'), fopen=('G', 'J'))
    data['open'] = f'={spans["tot"][0]}3-{spans["paid"][0]}3'
    data['fopen'] = f'={spans["ftot"][0]}7-{spans["fpaid"][0]}7'
    flt = dict(label=('D', 'D'), unit=('E', 'F'), dlabel=('G', 'G'), d1=('H', 'I'), to=('J', 'J'), d2=('K', 'K'))
    _dash(ws, '采购付款跟踪看板', spans, flt, data, '供应商名称')
    widths(ws, {'A': 12, 'B': 12, 'C': 13, 'D': 26, 'E': 22, 'F': 8, 'G': 10, 'H': 12, 'I': 9, 'J': 10, 'K': 22, 'L': 12, 'M': 10, 'N': 13,
                'O': 2})
    ws.freeze_panes = f'A{GJ_R0}'



# ===================================================================================== 销售录入
def _xs(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '销售（直营KA、代理、业务员）', 'A', 'R')
    heads_spec(ws, XS_HR, XSc, XS_SPEC, height=44)
    inputs(ws, XSc, ['date', 'cus', 'prod', 'qty', 'inv', 'invno', 'exp'], XS_R0, XS1, dict(date=DATE, exp=MONEY0, invno=TEXT))
    dv(ws, '=L_商业', f'{XSc["biz"]}{XS_R0}:{XSc["biz"]}{XS1}')
    dv(ws, '=L_客户', f'{XSc["cus"]}{XS_R0}:{XSc["cus"]}{XS1}')
    dv(ws, '=L_人员', f'{XSc["sp"]}{XS_R0}:{XSc["sp"]}{XS1}')
    dv(ws, '=L_商品', f'{XSc["prod"]}{XS_R0}:{XSc["prod"]}{XS1}')
    dv(ws, '=L_结算', f'{XSc["settle"]}{XS_R0}:{XSc["settle"]}{XS1}')
    dv(ws, '是,否', f'{XSc["inv"]}{XS_R0}:{XSc["inv"]}{XS1}')
    H = XSH
    for k, t in (('krow', '客户行'), ('js', '结算行'), ('who', '应收记谁'), ('prw', '人员行'), ('rt', '人员类型'), ('brow', '商业行'),
                 ('kd', '高开扣点'), ('ok', '算不算'), ('ar', '应收额'), ('pkey', '欠款对象'), ('prow', '上一笔'), ('cum', '累计应收'),
                 ('pool', '可冲'), ('paid', '已收'), ('shown', '已收（按核销状态）'), ('pname', '对象名'), ('exs', '他承担的运费'),
                 ('gkr', '高开怎么发'), ('ng', '退货行数（累计）'), ('lr', '第几个退货的行'), ('lk', '退货·欠款对象'),
                 ('la', '退货·应收额')):
        head(ws, XS_HR, H[k], t, helper=True)
    K = lambda c_: rng(KH, KHc[c_], KH_R0, KH1)
    JS = lambda c_: rng(KH, JSc[c_], JS_R0, JS1)
    jsw, jsg = rng(KH, JSH['who'], JS_R0, JS1), rng(KH, JSH['gkr'], JS_R0, JS1)
    RYn, RYt = rng(RY, RYc['name'], RY_R0, RY1), rng(RY, RYH['rt'], RY_R0, RY1)
    SYn = rng(SY, SYc['name'], SY_R0, SY1)
    sy = lambda c_: rng(SY, SYc[c_], SY_R0, SY1)
    pools = {1: rng(KH, KHH['pool'], KH_R0, KH1), 2: rng(SY, SYH['pool'], SY_R0, SY1), 3: rng(RY, RYH['pool'], RY_R0, RY1)}
    tzo, tzt, tza, tzd = (rng(TZ, TZc['obj'], TZ_R0, TZ1), rng(TZ, TZc['atype'], TZ_R0, TZ1), rng(TZ, TZc['amt'], TZ_R0, TZ1),
                          rng(TZ, TZc['date'], TZ_R0, TZ1))
    qi, qo, qa = rng(QY, QYc['item'], QY_R0, QY1), rng(QY, QYc['obj'], QY_R0, QY1), rng(QY, QYc['amt'], QY_R0, QY1)
    alla, allk = f'${H["ar"]}${XS_R0}:${H["ar"]}${XS1}', f'${H["pkey"]}${XS_R0}:${H["pkey"]}${XS1}'
    rlk, rla = f'${H["lk"]}${XS_R0}:${H["lk"]}${XS_R0 + N_RET - 1}', f'${H["la"]}${XS_R0}:${H["la"]}${XS_R0 + N_RET - 1}'
    ngall, nglast = f'${H["ng"]}${XS_R0}:${H["ng"]}${XS1}', f'${H["ng"]}${XS1}'
    for r in range(XS_R0, XS1 + 1):
        x = lambda k: f'{XSc[k]}{r}'
        h = lambda k: f'{H[k]}{r}'
        helper(ws, r, H['krow'], f'=IF({tx(x("cus"))}="",0,IFERROR(MATCH({esc(tx(x("cus")))},{K("name")},0),0))', '0')
        dflt(ws, r, XSc['biz'], f'=IF({h("krow")}=0,"",INDEX({K("biz")},{h("krow")})&"")')
        dflt(ws, r, XSc['sp'], f'=IF({h("krow")}=0,"",INDEX({K("sp")},{h("krow")})&"")')
        dflt(ws, r, XSc['price'], f'=IF({tx(x("prod"))}="","",IFERROR({price_expr("gh", x("prod"), x("date"))},""))', PRICE)
        auto(ws, r, XSc['amt'], f'=IF(OR(NOT(ISNUMBER({x("qty")})),NOT(ISNUMBER({x("price")}))),"",ROUND({x("qty")}*{x("price")},2))', MONEY0)
        dflt(ws, r, XSc['settle'], f'=IF({h("krow")}=0,"",INDEX({K("settle")},{h("krow")})&"")')
        helper(ws, r, H['js'], f'=IF({tx(x("settle"))}="",0,IFERROR(MATCH({esc(tx(x("settle")))},{JS("name")},0),0))', '0')
        days = (f'IF(AND({h("krow")}>0,ISNUMBER(INDEX({K("days")},MAX(1,{h("krow")})))),INDEX({K("days")},{h("krow")}),'
                f'IF({h("js")}>0,IF(ISNUMBER(INDEX({JS("days")},{h("js")})),INDEX({JS("days")},{h("js")}),""),""))')
        dflt(ws, r, XSc['days'], f'=IF({tx(x("cus"))}="","",{days})', '0')
        dflt(ws, r, XSc['invamt'], f'=IF(AND({tx(x("inv"))}="是",ISNUMBER({x("amt")})),{x("amt")},"")', MONEY0)
        dflt(ws, r, XSc['dj'], f'=IF({tx(x("prod"))}="","",IFERROR({price_expr("dj", x("prod"), x("date"))},""))', PRICE)
        auto(ws, r, XSc['djamt'], f'=IF(OR(NOT(ISNUMBER({x("qty")})),NOT(ISNUMBER({x("dj")}))),"",ROUND({x("qty")}*{x("dj")},2))', MONEY0)
        # 厂家直发: the money is owed by the 直发 商业 (售价－进价), whatever the 结算方式 says
        zf = f'AND({h("brow")}>0,TRIM(INDEX({sy("type")},MAX(1,{h("brow")}))&"")="厂家直发")'
        helper(ws, r, H['who'], f'=IF({zf},2,IF({h("js")}=0,1,INDEX({jsw},{h("js")})))', '0')
        helper(ws, r, H['gkr'], f'=IF({zf},1,IF({h("js")}=0,1,INDEX({jsg},{h("js")})))', '0')
        helper(ws, r, H['prw'], f'=IF({tx(x("sp"))}="",0,IFERROR(MATCH({esc(tx(x("sp")))},{RYn},0),0))', '0')
        helper(ws, r, H['rt'], f'=IF({h("prw")}=0,0,INDEX({RYt},{h("prw")}))', '0')
        helper(ws, r, H['brow'], f'=IF({tx(x("biz"))}="",0,IFERROR(MATCH({esc(tx(x("biz")))},{SYn},0),0))', '0')
        rate = f'IF({tx(x("inv"))}="是",{pct(f"INDEX({sy("s_inv")},{h("brow")})")},{pct(f"INDEX({sy("s_noinv")},{h("brow")})")})'
        helper(ws, r, H['kd'], (f'=IF(AND({h("rt")}=1,{h("brow")}>0,ISNUMBER({x("amt")}),ISNUMBER({x("djamt")})),'
                                f'ROUND(MAX(0,{x("amt")}-{x("djamt")})*{rate},2),0)'), MONEY0)
        helper(ws, r, H['ok'], (f'=IF(AND(ISNUMBER({x("date")}),INT(N({x("date")}))>=录_开账日,{tx(x("cus"))}<>"",{tx(x("prod"))}<>"",'
                                f'ISNUMBER({x("qty")}),ISNUMBER({x("amt")})),1,0)'), '0')
        # 运费 he bears (only rows with 运费): by the bill's 底价 (同一天、同一商业、同一客户) and the 商业's thresholds
        dd, bb, cc_, jj = (f'${XSc["date"]}${XS_R0}:${XSc["date"]}${XS1}', f'${XSc["biz"]}${XS_R0}:${XSc["biz"]}${XS1}',
                           f'${XSc["cus"]}${XS_R0}:${XSc["cus"]}${XS1}', f'${XSc["djamt"]}${XS_R0}:${XSc["djamt"]}${XS1}')
        bill = f'SUMIFS({jj},{dd},{x("date")},{bb},{x("biz")},{cc_},{x("cus")})'
        hi_, mid_ = numtxt(f'INDEX({sy("e_hi")},{h("brow")})'), numtxt(f'INDEX({sy("e_mid")},{h("brow")})')
        share = (f'IF({hi_}<=0,0,IF({bill}>={hi_},0,IF(AND({mid_}>0,{bill}>={mid_}),'
                 f'{pct(f"INDEX({sy("e_half")},{h("brow")})")},1)))')
        helper(ws, r, H['exs'], (f'=IF(OR({h("rt")}<>1,{h("brow")}=0,N({x("exp")})=0,NOT(ISNUMBER({x("date")}))),0,'
                                 f'ROUND(N({x("exp")})*{share},2))'), MONEY0)
        cost_ = f'ROUND(N({x("qty")})*N(IFERROR({price_expr("cost", x("prod"), x("date"))},0)),2)'
        helper(ws, r, H['ar'], (f'=IF({h("ok")}=0,0,IF({zf},{x("amt")}-{cost_},IF(AND({h("who")}=3,{h("rt")}=1,{h("gkr")}=3),'
                                f'N({x("djamt")})+{h("kd")}+{h("exs")},{x("amt")})))'), MONEY0)
        helper(ws, r, H['pkey'], f'=IF({h("ok")}=0,"",{h("who")}&"|"&TRIM(CHOOSE({h("who")},{x("cus")},{x("biz")},{x("sp")})&""))')
        helper(ws, r, H['prow'], f'=IF({h("pkey")}="",0,{prev_row(H["pkey"], h("pkey"), r, XS_R0, XS_WIN)})', '0')
        if r == XS_R0:
            prevcum = '0'
        else:
            prevcum = f'IF({h("prow")}=0,0,INDEX(${H["cum"]}${XS_R0}:{H["cum"]}{r - 1},{h("prow")}-{XS_R0 - 1}))'
        helper(ws, r, H['cum'], f'=IF({h("pkey")}="",0,{prevcum}+MAX(0,{h("ar")}))', MONEY0)
        # the party's pool: its row in 客户登记／商业登记／人员登记, else worked out here (a name that is not registered)
        reg = {1: h('krow'), 2: h('brow'), 3: h('prw')}
        direct = (f'SUMIFS({tza},{tzo},{esc("MID(" + h("pkey") + ",3,999)")},{tzt},"客户折让",{tzd},">="&录_开账日)'
                  f'+SUMIFS({tza},{tzo},{esc("MID(" + h("pkey") + ",3,999)")},{tzt},"坏账核销",{tzd},">="&录_开账日)'
                  f'-SUMIF({rlk},{esc(h("pkey"))},{rla})-SUMIFS({qa},{qi},"应收账款",{qo},{esc("MID(" + h("pkey") + ",3,999)")})')
        pool = (f'CHOOSE({h("who")},IF({reg[1]}>0,INDEX({pools[1]},{reg[1]}),{direct}),IF({reg[2]}>0,INDEX({pools[2]},{reg[2]}),{direct}),'
                f'IF({reg[3]}>0,INDEX({pools[3]},{reg[3]}),{direct}))')
        helper(ws, r, H['pool'], f'=IF({h("pkey")}="",0,ROUND({pool},2))', MONEY0)
        helper(ws, r, H['paid'], f'=IF({h("ar")}<=0,0,MIN({h("ar")},MAX(0,{h("pool")}-({h("cum")}-{h("ar")}))))', MONEY0)
        helper(ws, r, H['pname'], f'=IF({h("pkey")}="","",MID({h("pkey")},3,999))')
        dflt(ws, r, XSc['st'], (f'=IF({h("ok")}=0,"",IF({h("ar")}<0,"退货",IF({h("ar")}=0,"",IF({h("paid")}>={h("ar")}-0.005,"已付清",'
                                f'IF({h("paid")}>0.005,"部分清","未付清")))))'))
        st = tx(x('st'))
        helper(ws, r, H['shown'], (f'=IF(OR({h("ok")}=0,{h("ar")}<=0),0,IF({st}="已付清",{h("ar")},IF({st}="未付清",0,'
                                   f'{h("paid")})))'), MONEY0)
        due = f'(INT({x("date")})+N({x("days")}))'      # in brackets: 截止日－(日期＋帐期)
        auto(ws, r, XSc['od'], (f'=IF(OR({h("ok")}=0,{h("ar")}<=0,{h("shown")}>={h("ar")}-0.005),"",IF(录_截止日-{due}>0,'
                                f'录_截止日-{due},""))'), '0')
        # 退货 rows counted down the sheet, and the first N_RET of them listed (the k-th one: binary search on the count)
        isneg = f'IF(N({h("ar")})<0,1,0)'
        helper(ws, r, H['ng'], f'={isneg}' if r == XS_R0 else f'={H["ng"]}{r - 1}+{isneg}', '0')
        if r < XS_R0 + N_RET:
            k = f'(ROW()-{XS_R0 - 1})'
            helper(ws, r, H['lr'], f'=IF({k}>{nglast},0,IFERROR(MATCH({k}-0.5,{ngall},1),0)+1)', '0')
            helper(ws, r, H['lk'], f'=IF({h("lr")}=0,"",INDEX({allk},{h("lr")}))')
            helper(ws, r, H['la'], f'=IF({h("lr")}=0,0,INDEX({alla},{h("lr")}))', MONEY0)
    hide(ws, H.values())
    # names that are not registered: red
    for c_, lst in (('cus', K('name')), ('biz', SYn), ('sp', RYn), ('prod', rng(SP, SPc['name'], SP_R0, SP1))):
        a = f'{XSc[c_]}{XS_R0}'
        ta = tx(a)
        ws.conditional_formatting.add(f'{XSc[c_]}{XS_R0}:{XSc[c_]}{XS1}', FormulaRule(
            formula=[f'AND({ta}<>"",ISNA(MATCH({esc(ta)},{lst},0)))'], fill=BAD_FILL, font=BAD_FONT))
    a = f'{XSc["settle"]}{XS_R0}'
    ws.conditional_formatting.add(f'{a}:{XSc["settle"]}{XS1}', FormulaRule(
        formula=[f'AND(TRIM({a}&"")<>"",ISNA(MATCH(TRIM({a}&""),{JS("name")},0)))'], fill=BAD_FILL, font=BAD_FONT))
    a = f'{XSc["st"]}{XS_R0}'
    ws.conditional_formatting.add(f'{a}:{XSc["st"]}{XS1}', FormulaRule(formula=[f'{a}="未付清"'], font=Font(color='FFC00000')))
    ws.conditional_formatting.add(f'{a}:{XSc["st"]}{XS1}', FormulaRule(formula=[f'{a}="部分清"'], font=Font(color='FFC55A11')))
    a = f'{XSc["od"]}{XS_R0}'
    ws.conditional_formatting.add(f'{a}:{XSc["od"]}{XS1}', FormulaRule(formula=[f'N({a})>0'], font=Font(color='FFC00000', bold=True)))
    # dashboard
    A_, P_, N_, W_, D_, C_ = (rng(XS, H['ar'], XS_R0, XS1), rng(XS, H['shown'], XS_R0, XS1), rng(XS, H['pname'], XS_R0, XS1),
                              rng(XS, H['who'], XS_R0, XS1), rng(XS, XSc['date'], XS_R0, XS1), rng(XS, XSc['cus'], XS_R0, XS1))
    unit, d1, d2 = 'E5', 'I5', 'L5'
    dr = (f'{D_},">="&IF(ISNUMBER({d1}),INT({d1}),0),{D_},"<="&IF(ISNUMBER({d2}),INT({d2}),3E+5)')
    u = esc(tx(unit))
    sel = lambda v: (f'IF({tx(unit)}="",SUMIFS({v},{A_},">0",{dr}),SUMIFS({v},{A_},">0",{C_},{u},{dr})'
                     f'+SUMIFS({v},{A_},">0",{N_},{u},{W_},"<>1",{dr}))')
    data = dict(tot=f'=SUMIF({A_},">0")', paid=f'=SUM({P_})', ftot=f'={sel(A_)}', fpaid=f'={sel(P_)}')
    spans = dict(band=('A', 'R'), title=('A', 'C'), tot=('E', 'G'), paid=('H', 'K'), open=('L', 'N'), chart=('A', 'C'),
                 ftot=('E', 'G'), fpaid=('H', 'K'), fopen=('L', 'N'))
    data['open'] = f'={spans["tot"][0]}3-{spans["paid"][0]}3'
    data['fopen'] = f'={spans["ftot"][0]}7-{spans["fpaid"][0]}7'
    flt = dict(label=('D', 'D'), unit=('E', 'G'), dlabel=('H', 'H'), d1=('I', 'J'), to=('K', 'K'), d2=('L', 'L'))
    _dash(ws, '销售回款跟踪看板', spans, flt, data, '单位名称')
    c = ws['O5']
    c.value = ('单位＝客户、商业（代收货款）或业务员（业务结算）；空着＝全部。总金额＝应收：业务结算的按底价＋业务员承担的扣点、运费，'
               '厂家直发的按售价－进价，其他按金额')
    c.font = Font(name=FONT, size=9, color='FF7F7F7F')
    c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.merge_cells('O5:R7')
    # more 退货 rows than the short list holds: the 已收 here leave out the later ones (the report book counts them all)
    c = ws['O2']
    c.value = (f'=IF(${H["ng"]}${XS1}>{N_RET},"退货超过{N_RET}行：这里的已收、核销状态只算前{N_RET}行退货'
               f'（报表本照全部算）","")')
    c.font = Font(name=FONT, size=10, bold=True, color='FFFFC000')
    c.alignment = Alignment(wrap_text=True, vertical='center')
    ws.merge_cells('O2:R3')
    widths(ws, {'A': 12, 'B': 13, 'C': 30, 'D': 11, 'E': 22, 'F': 8, 'G': 9, 'H': 12, 'I': 10, 'J': 8, 'K': 8, 'L': 21, 'M': 11, 'N': 8,
                'O': 8, 'P': 11, 'Q': 11, 'R': 8, 'S': 2})
    ws.freeze_panes = f'A{XS_R0}'


# ===================================================================================== 实时自动库存
def _kc(ws, P):
    ws.sheet_properties.tabColor = TAB_GREEN
    G = lambda c_: rng(GJ, GJc[c_], GJ_R0, GJ1)
    S = lambda c_: rng(XS, XSc[c_], XS_R0, XS1)
    for b in range(1, N_KCB + 1):
        C = kc_cols(b)
        c0, c9 = C['no'], C['count']
        hdr = f'{C["biz"]}{KC_HR}'
        bizname = f'{C["biz"]}'           # per row: the row's 商业, else the block's header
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
        biz = lambda r: f'IF({tx(C["biz"] + str(r))}="",{tx(hdr)},{tx(C["biz"] + str(r))})'
        rows_ = range(KC_R0, KC1 + 1)
        for r in rows_:
            p = f'{C["prod"]}{r}'
            for k in ('no', 'biz', 'prod', 'q0', 'safe', 'count'):
                inp(ws, r, C[k], None, QTY0 if k in ('q0', 'safe') else None)
            ws[f'{C["count"]}{r}'].alignment = A_WRAP
            bz = biz(r)
            qin = (f'SUMIFS({G("qty")},{G("biz")},{esc(bz)},{G("prod")},{esc(tx(p))},{G("idate")},">="&录_开账日)'
                   f'-SUMIFS({S("qty")},{S("biz")},{esc(bz)},{S("prod")},{esc(tx(p))},{S("qty")},"<0",{S("date")},">="&录_开账日)')
            qout = f'SUMIFS({S("qty")},{S("biz")},{esc(bz)},{S("prod")},{esc(tx(p))},{S("qty")},">0",{S("date")},">="&录_开账日)'
            auto(ws, r, C['qin'], f'=IF({tx(p)}="","",{qin})', QTY0)
            auto(ws, r, C['qout'], f'=IF({tx(p)}="","",{qout})', QTY0)
            auto(ws, r, C['qc'], f'=IF({tx(p)}="","",N({C["q0"]}{r})+{C["qin"]}{r}-{C["qout"]}{r})', QTY0)
            auto(ws, r, C['remind'], (f'=IF({tx(p)}="","",IF({C["qc"]}{r}<0,"负库存",IF(AND(ISNUMBER({C["safe"]}{r}),'
                                      f'{C["qc"]}{r}<{C["safe"]}{r}),"低于安全库存","")))'))
        a = f'{C["remind"]}{KC_R0}'
        ws.conditional_formatting.add(f'{C["remind"]}{KC_R0}:{C["remind"]}{KC1}',
                                      FormulaRule(formula=[f'{a}<>""'], fill=BAD_FILL, font=Font(color='FFC00000', bold=True)))
        a = f'{C["qc"]}{KC_R0}'
        ws.conditional_formatting.add(f'{C["qc"]}{KC_R0}:{C["qc"]}{KC1}',
                                      FormulaRule(formula=[f'{C["remind"]}{KC_R0}<>""'], font=Font(color='FFC00000', bold=True)))
        # check: the 商业's whole 入库／销售 against the rows listed here
        tin = (f'SUMIFS({G("qty")},{G("biz")},{esc(tx(hdr))},{G("idate")},">="&录_开账日)'
               f'-SUMIFS({S("qty")},{S("biz")},{esc(tx(hdr))},{S("qty")},"<0",{S("date")},">="&录_开账日)')
        tout = f'SUMIFS({S("qty")},{S("biz")},{esc(tx(hdr))},{S("qty")},">0",{S("date")},">="&录_开账日)'
        lin = f'SUM({C["qin"]}{KC_R0}:{C["qin"]}{KC1})'
        lout = f'SUM({C["qout"]}{KC_R0}:{C["qout"]}{KC1})'
        low = f'COUNTIF({C["remind"]}{KC_R0}:{C["remind"]}{KC1},"?*")'
        chk = letter(col(c0) + 6)
        ws.merge_cells(f'{chk}1:{c9}1')
        t = ws[f'{chk}1']
        t.value = (f'=IF({tx(hdr)}="","",IF({low}>0,{low}&" 个要补货","库存都够")&IF(ABS({tin}-{lin})+ABS({tout}-{lout})>0.0001,'
                   f'"；有商品没列在下面（入库差 "&TEXT({tin}-{lin},"0.##")&"，销售差 "&TEXT({tout}-{lout},"0.##")&"）",""))')
        t.font = Font(name=FONT, size=10, bold=True, color='FFC00000')
        t.alignment = A_WRAP
        t.fill = fill('FFFFF2CC')
        w = {'no': 5, 'biz': 13, 'prod': 22, 'q0': 9, 'qin': 10, 'qout': 9, 'qc': 9, 'safe': 8, 'remind': 12, 'count': 12}
        for k, v in w.items():
            ws.column_dimensions[C[k]].width = v
        ws.column_dimensions[letter(col(c9) + 1)].width = 2
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = f'A{KC_R0}'


# ===================================================================================== 直营红包费用、商业费用、后勤工资费用
def _hb(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '直营连锁红包（每月连锁店员晒单、分享）', 'A', 'I')
    heads_spec(ws, HB_HR, HBc, HB_SPEC, height=34)
    inputs(ws, HBc, ['month', 'cus', 'prod', 'unit', 'policy', 'note'], HB_R0, HB1, dict(unit=PRICE))
    dv(ws, '=L_客户', f'{HBc["cus"]}{HB_R0}:{HBc["cus"]}{HB1}')
    dv(ws, '=L_商品', f'{HBc["prod"]}{HB_R0}:{HBc["prod"]}{HB1}')
    head(ws, HB_HR, HBH['lo'], '月初', helper=True)
    head(ws, HB_HR, HBH['hi'], '月末', helper=True)
    S = lambda c_: rng(XS, XSc[c_], XS_R0, XS1)
    for r in range(HB_R0, HB1 + 1):
        b = lambda k: f'{HBc[k]}{r}'
        m = f'{HBH["lo"]}{r}'
        helper(ws, r, HBH['lo'], f'={month_in(b("month"))}', DATE)
        helper(ws, r, HBH['hi'], f'=IF({m}=0,0,EOMONTH({m},0))', DATE)
        prod = f'IF({tx(b("prod"))}="","<>",{esc(tx(b("prod")))})'
        dflt(ws, r, HBc['qty'], (f'=IF(OR({tx(b("cus"))}="",{m}=0),"",SUMIFS({S("qty")},{S("cus")},{esc(tx(b("cus")))},{S("prod")},{prod},'
                                 f'{S("date")},">="&{m},{S("date")},"<="&{HBH["hi"]}{r}))'), QTY0)
        dflt(ws, r, HBc['amt'], f'=IF(AND(ISNUMBER({b("qty")}),ISNUMBER({b("unit")})),ROUND({b("qty")}*{b("unit")},2),"")', MONEY0)
        ws[b('policy')].alignment = A_WRAP
    hide(ws, HBH.values())
    widths(ws, {'A': 10, 'B': 30, 'C': 22, 'D': 10, 'E': 10, 'F': 12, 'G': 4, 'H': 40, 'I': 24, 'J': 2})
    ws.freeze_panes = f'A{HB_R0}'


def _fy(ws, P):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '商业费用（商业每月费用单）', 'A', 'J')
    heads_spec(ws, FY_HR, FYc, FY_SPEC, height=34)
    inputs(ws, FYc, ['month', 'biz'] + FY_FEES + ['note'], FY_R0, FY1, {k: MONEY0 for k in FY_FEES})
    dv(ws, '=L_商业', f'{FYc["biz"]}{FY_R0}:{FYc["biz"]}{FY1}')
    a, b = FYc[FY_FEES[0]], FYc[FY_FEES[-1]]
    for r in range(FY_R0, FY1 + 1):
        auto(ws, r, FYc['tot'], f'=IF(COUNT({a}{r}:{b}{r})=0,"",SUM({a}{r}:{b}{r}))', MONEY0)
    widths(ws, {'A': 10, 'B': 14, 'C': 12, 'D': 10, 'E': 10, 'F': 10, 'G': 10, 'H': 10, 'I': 12, 'J': 24})
    ws.freeze_panes = f'A{FY_R0}'
    c = ws.cell(1, 12, '照商业每月的费用单填；有登记的月份报表本按登记，没登记的按【商业登记】的费率测算（报表本【过票费用】两个都列）。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.column_dimensions['L'].width = 40


def _gz(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    sheet_title(ws, '后勤工资（一人一月一行）', 'A', 'M')
    heads_spec(ws, GZ_HR, GZc, GZ_SPEC, height=34)
    inputs(ws, GZc, ['month', 'name', 'bonus', 'travel', 'oded'], GZ_R0, GZ1, dict(bonus=MONEY0, travel=MONEY0, oded=MONEY0))
    dv(ws, '=L_人员', f'{GZc["name"]}{GZ_R0}:{GZc["name"]}{GZ1}')
    n = GZc['name']
    for r in range(GZ_R0, GZ1 + 1):
        g = lambda k: f'{GZc[k]}{r}'
        if r == GZ_R0:
            pr = '0'
        else:
            pr = f'IFERROR(LOOKUP(2,1/(TRIM(${n}${GZ_R0}:{n}{r - 1}&"")={tx(g("name"))}),ROW(${n}${GZ_R0}:{n}{r - 1})),0)'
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
    widths(ws, {'A': 10, 'B': 10, 'C': 10, 'D': 10, 'E': 10, 'F': 12, 'G': 10, 'H': 10, 'I': 10, 'J': 11, 'K': 12, 'L': 10, 'M': 12})
    ws.freeze_panes = f'A{GZ_R0}'
    c = ws.cell(1, 15, '岗位、基本工资、工龄工资、养老、医疗、失业、大额医疗（淡绿）＝这个人上一行的，可以改。实发＝基本＋工龄＋奖金＋出差－个人社保－其他扣款。'
                       '发工资在资金录入记“发工资”（对象填他）。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.column_dimensions['O'].width = 40
