"""Build the A089 entry book (录入本, 第四版 = her 12-20 layout). Inputs are yellow, light-green cells are default formulas (typing
over them is fine), grey cells are worked out. Hidden helper columns (right of every table, after an empty column) carry what the
defaults and the report book need. The 录入 sheets are light (ebase89): formulas only on the rows in use plus about two months.

build_entry(sizes, presets): sizes = {sheet: rows in use} of the light sheets (migrate89 / the tests know them), presets: None
(migrate89 fills the cells) or a module with the base data (空白范本／示范)."""
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from ebase89 import *
from calc89 import code_of, month_in
import entry89b as B
import guide89

W_DATE = 12


def build_entry(sizes=None, presets=None):
    NAMES.clear()
    PRINT_AREAS.clear()
    sizes = sizes or {}
    for sh in LIGHT:
        USED[sh] = sizes.get(sh, 0)
        PHYS[sh] = ROW0[sh] + USED[sh] + RESERVE[sh] - 1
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
    B.build_zj(sh[ZJ])
    B.build_gj(sh[GJ])
    B.build_xs(sh[XS])
    B.build_kc(sh[KC], presets)
    B.build_hb(sh[HB])
    _fy(sh[FY], presets)
    B.build_gz(sh[GZ])
    B.build_tz(sh[TZ])
    guide89.entry_guide(sh[SM])
    for ws in wb.worksheets:
        fit_widths(ws)
    wb.active = 0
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
    scope = cell(JC, 'B', SET['scope'])
    sign = cell(JC, 'B', SET['sign'])
    kdkw = cell(JC, 'B', SET['kdkw'])
    HV.append(('录_开账日', '开账日期（空＝2026-01-01）', f'=IF(ISNUMBER({op}),INT({op}),DATE(2026,1,1))', DATE))
    last = ','.join(f'IFERROR(_xlfn.MAXIFS({whole(sh_, c_)},{whole(sh_, c_)},"<3E+5"),0)'
                    for sh_, c_ in ((XS, XSc['date']), (GJ, GJc['date']), (ZJ, ZJc['date'])))
    HV.append(('录_最后日', '最后一笔记录的日期', f'=INT(MAX(录_开账日,{last}))', DATE))
    HV.append(('录_今日', '今日（空＝电脑今天的日期）', f'=IF(ISNUMBER({asof}),INT({asof}),TODAY())', DATE))
    HV.append(('录_范围', '算 3.5、16.5 点的出库商业', f'="、"&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(IF(TRIM({scope}&"")="",'
                                                 f'"{SCOPE_DEFAULT}",TRIM({scope}&"")),"，","、"),",","、")," ","")&"、"', None))
    HV.append(('录_符号', '实发高开：扣＝1，加＝-1', f'=IF(TRIM({sign}&"")="加",-1,1)', '0'))
    HV.append(('录_快递词', '快递转回的摘要关键词', f'=IF(TRIM({kdkw}&"")="","{KDKW_DEFAULT}",TRIM({kdkw}&""))', None))
    for nm_, (sh_, c_, r0, r1) in LIST_OF.items():
        r_ = rng(sh_, c_, r0, r1)
        HV.append((f'录_n{nm_[2:]}', f'{nm_[2:]}清单有几行', f'=IFERROR(LOOKUP(2,1/({r_}<>""),ROW({r_}))-{r0 - 1},0)', '0'))
    assert [h[0] for h in HV] == HV_KEYS, [h[0] for h in HV]
    for i, (name, _l, _f, _fmt) in enumerate(HV):
        add_name(wb, name, cell(JC, JC_HV, JR0 + i))
    for nm_, (sh_, c_, r0, r1) in LIST_OF.items():
        add_name(wb, nm_, f'OFFSET({cell(sh_, c_, r0)},0,0,MAX(1,录_n{nm_[2:]}),1)')


# ===================================================================================== 基础资料
TYPE_EXPL = [('收货款', '客户、商业（代收货款）、业务员（底价结算交的底价款）打来的货款：普通收款选实际账户，对象可空；销售录入标“已付清”的单子冲应收。'
                       '快递公司转回的代收货款选“快递代收回款”，只减快递待转款。退款记支出。'),
             ('付货款', '付给厂家（供应商）的货款：选实际账户，对象可空；采购录入标“已付清”的单子冲应付。退款记收入。'),
             ('付商业费用', '付给商业的过票费、配送费、高开费，对象填商业'),
             ('高开返点', '发给业务员的高开返点（报表本【业务员高开】的实发高开）、提成，对象填业务员'),
             ('发工资', '发后勤工资，对象填人员'), ('付返利红包', '发连锁店员的红包，对象填客户'),
             ('费用', '公司的费用，选利润表项目（配送成本、返点成本或营业费用的一项；空＝其他费用）'),
             ('收费用', '收回来的费用（业务员交的开票税点、快递费等），选利润表项目（选配送成本等＝冲减那一项；空＝其他收入）'),
             ('其他收入', '营业返利、利息等，选利润表项目（空＝其他收入）'),
             ('上游保证金／下游保证金', '交给厂家的（支出）、厂家退回（收入）／代理交来的（收入）、退给代理（支出）'),
             ('借款', '借入（收入）、还本（支出），对象填借款方'), ('往来款', '备用金、借支、其他往来，对象填他'),
             ('股东往来', '股东投入（收入）、提款（支出）'), ('内部转账', '自己账户之间转钱，填对方账户')]
KD_ROWS = ['开账前快递待转款', '已结清的代收货款', '快递已转回', '快递尚未转回']


def _jc(ws, P):
    ws.sheet_properties.tabColor = TAB_NAVY
    sheet_title(ws, '基础资料', 'A', 'J')
    for c_, t, last in (('A', '① 设置', 'B'), ('D', '② 资金账户', 'E'), ('G', '③ 收支类别', 'J')):
        ws.merge_cells(f'{c_}2:{last}2')
        section(ws, 2, t, col(c_))
    for c_, t in (('A', '项目'), ('B', '设置'), ('D', '账户名称★'), ('E', '期初余额\n（开账那天）'), ('G', '类别名称★'), ('H', '类型★'),
                  ('I', '利润表项目\n（费用、收费用、其他收入填）'), ('J', '备注')):
        head(ws, JC_HR, c_, t)
    ws.row_dimensions[JC_HR].height = 34
    for k in SET_KEYS:
        r = SET[k]
        plain(ws, r, 'A', SET_LABELS[k], wrap=True)
        inp(ws, r, 'B', None, DATE if k in ('open', 'asof') else (MONEY0 if k == 'kdpre' else None))
        ws.row_dimensions[r].height = 44
    dv(ws, ','.join(SIGNS), f'B{SET["sign"]}')
    for r in range(JR0, ACC1 + 1):
        inp(ws, r, 'D')
        inp(ws, r, 'E', None, MONEY0)
    for r in range(JR0, CAT1 + 1):
        for c_ in 'GHIJ':
            inp(ws, r, c_)
    dv(ws, ','.join(CAT_TYPES), f'H{JR0}:H{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'I{JR0}:I{CAT1}')
    # the types not in the list: red (旧的“发高开提成”“发高开返点”“发提成”都改成“高开返点”)
    a = f'H{JR0}'
    lst = ','.join(f'"{t}"' for t in CAT_TYPES)
    ws.conditional_formatting.add(f'H{JR0}:H{CAT1}', FormulaRule(
        formula=[f'AND(TRIM({a}&"")<>"",ISNA(MATCH(TRIM({a}&""),{{{lst}}},0)))'], fill=BAD_FILL, font=BAD_FONT))
    a = f'G{JR0}'
    ws.conditional_formatting.add(f'G{JR0}:G{CAT1}', FormulaRule(
        formula=[f'AND(TRIM({a}&"")<>"",COUNTIF($G${JR0}:{a},{esc(f"TRIM({a}&{chr(34)}{chr(34)})")})>1)'],
        fill=BAD_FILL, font=BAD_FONT))
    # 类型 explained, under ①
    r = SET[SET_KEYS[-1]] + 2
    section(ws, r, '收支类别的“类型”决定一笔钱记到哪里')
    for i, (t, d) in enumerate(TYPE_EXPL):
        rr = r + 1 + i
        plain(ws, rr, 'A', t)
        plain(ws, rr, 'B', d, wrap=True)
        ws.row_dimensions[rr].height = max(32, 15 * -(-len(d) // 21) + 2)     # about 21 characters a line in column B
    # 快递代收款 (her rows): the money the courier collected for 代收货款 sales and has not sent back yet
    r = r + len(TYPE_EXPL) + 2
    KD_AT['r0'] = r
    section(ws, r, '快递代收款（元）：开账以来，按录入本全部单据')
    xs = lambda k: whole(XS, XSc[k])
    for i, t in enumerate(KD_ROWS):
        rr = r + 1 + i
        plain(ws, rr, 'A', t)
        KD_AT[t] = rr
    # 已结清的代收货款: sales whose 结算方式 has 回款走快递代收＝是, marked 已付清 (their money went to the courier)
    auto(ws, KD_AT['开账前快递待转款'], 'B', f'=N(B{SET["kdpre"]})', MONEY0)
    auto(ws, KD_AT['已结清的代收货款'], 'B', (f'=SUMIFS({xs("amt")},{whole(XS, XSH["ok"])},1,{whole(XS, XSH["fast"])},1,'
                                         f'{xs("st")},"已付清")'), MONEY0)
    zjw = lambda k: whole(ZJ, ZJc[k])
    back = (f'=SUMIFS({whole(ZJ, ZJH["net"])},{zjw("cat")},"{CAT_FAST}",{whole(ZJ, ZJH["ok"])},1)'
            f'+SUMIFS({whole(ZJ, ZJH["net"])},{whole(ZJ, ZJH["ct"])},{CT["收货款"]},{zjw("cat")},"<>{CAT_FAST}",'
            f'{zjw("memo")},"*"&录_快递词&"*",{whole(ZJ, ZJH["ok"])},1)')
    auto(ws, KD_AT['快递已转回'], 'B', back, MONEY0)
    a, b, c_ = (f'B{KD_AT["开账前快递待转款"]}', f'B{KD_AT["已结清的代收货款"]}', f'B{KD_AT["快递已转回"]}')
    auto(ws, KD_AT['快递尚未转回'], 'B', f'=ROUND({a}+{b}-{c_},2)', MONEY0)
    plain(ws, r + 5, 'A', '回款走快递代收的结算方式在【客户登记】K 列那张表的“回款走快递代收”填“是”；快递转回的钱在资金录入选“快递代收回款”'
                          '（或者收货款的摘要里有上面设置的关键词）。', wrap=True)
    ws.merge_cells(f'A{r + 5}:B{r + 5}')
    ws.row_dimensions[r + 5].height = 46
    widths(ws, {'A': 30, 'B': 46, 'C': 2, 'D': 16, 'E': 14, 'F': 2, 'G': 18, 'H': 12, 'I': 16, 'J': 34, 'K': 2,
                JC_HL: 22, JC_HV: 12})
    # hidden helper cells (L label, M value)
    head(ws, JC_HR, JC_HL, '（自动）', helper=True)
    head(ws, JC_HR, JC_HV, '值', helper=True)
    for i, (name, label, f, fmt) in enumerate(HV):
        helper(ws, JR0 + i, JC_HL, f'{name}：{label}')
        helper(ws, JR0 + i, JC_HV, f, fmt)
    hide(ws, [JC_HL, JC_HV])
    ws.freeze_panes = 'A4'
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


KD_AT = {}


# ===================================================================================== 商业登记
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
    dv(ws, '出库金额（票面金额）,进货金额,提款金额,高开金额', f'{SYc["b1"]}{SY_R0}:{SYc["b1"]}{SY1}')
    dv(ws, ','.join(B3_BASES), f'{SYc["b3"]}{SY_R0}:{SYc["b3"]}{SY1}')
    for k, t in (('st', '类型码'), ('insc', '算3.5/16.5点'), ('first', '第一个')):
        head(ws, SY_HR, SYH[k], t, helper=True)
    nm = SYc['name']
    for r in range(SY_R0, SY1 + 1):
        n_ = f'{nm}{r}'
        helper(ws, r, SYH['st'], f'={code_of(tx(SYc["type"] + str(r)), SY_TYPES)}', '0')
        helper(ws, r, SYH['insc'], f'=IF({tx(n_)}="",0,IF(ISNUMBER(SEARCH("、"&{tx(n_)}&"、",录_范围)),1,0))', '0')
        helper(ws, r, SYH['first'], f'=IF({tx(n_)}="",0,IF(COUNTIF(${nm}${SY_R0}:{n_},{esc(tx(n_))})=1,1,0))', '0')
    hide(ws, SYH.values())
    ws.conditional_formatting.add(f'{nm}{SY_R0}:{nm}{SY1}', FormulaRule(
        formula=[f'AND({tx(nm + str(SY_R0))}<>"",{SYH["first"]}{SY_R0}=0)'], fill=BAD_FILL, font=BAD_FONT))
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
    ws.merge_cells('K1:P1')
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
    # duplicate names: red (the second one is never used: 销售录入 finds the first)
    nmc = KHc['name']
    a = f'{nmc}{KH_R0}'
    ws.conditional_formatting.add(f'{nmc}{KH_R0}:{nmc}{KH1}', FormulaRule(
        formula=[f'AND({tx(a)}<>"",COUNTIF(${nmc}${KH_R0}:{a},{esc(tx(a))})>1)'], fill=BAD_FILL, font=BAD_FONT))
    # 结算方式 table
    inputs(ws, JSc, [k for k, _ in JS_SPEC], JS_R0, JS1, dict(days='0'))
    dv(ws, ','.join(WHO), f'{JSc["who"]}{JS_R0}:{JSc["who"]}{JS1}')
    dv(ws, '按回款,当月发,不发', f'{JSc["gkr"]}{JS_R0}:{JSc["gkr"]}{JS1}')
    dv(ws, '是,否', f'{JSc["fast"]}{JS_R0}:{JSc["fast"]}{JS1}')
    for k, t in (('who', 'who'), ('gkr', 'gkr'), ('fast', '快递')):
        head(ws, KH_HR, JSH[k], t, helper=True)
    for r in range(JS_R0, JS1 + 1):
        w, g, f_ = f'{JSc["who"]}{r}', f'{JSc["gkr"]}{r}', f'{JSc["fast"]}{r}'
        helper(ws, r, JSH['who'], f'=IF({tx(w)}="商业",2,IF({tx(w)}="业务员",3,1))', '0')
        helper(ws, r, JSH['gkr'], f'=IF({tx(g)}="当月发",2,IF({tx(g)}="不发",3,1))', '0')
        helper(ws, r, JSH['fast'], f'=IF({tx(f_)}="是",1,0)', '0')
    hide(ws, JSH.values())
    widths(ws, {'A': 6, 'B': 38, 'C': 9, 'D': 12, 'E': 13, 'F': 11, 'G': 11, 'H': 9, 'I': 18, 'J': 2, 'K': 12, 'L': 14, 'M': 15,
                'N': 9, 'O': 46, 'P': 13, 'Q': 2})
    ws.freeze_panes = f'C{KH_R0}'
    if P:
        for i, row in enumerate(P.SETTLES):
            for k, v in zip(('name', 'who', 'gkr', 'days', 'note', 'fast'), row):
                if v not in (None, ''):
                    ws[f'{JSc[k]}{JS_R0 + i}'] = v
        for i, row in enumerate(getattr(P, 'CUSTOMERS', [])):
            for k, v in row.items():
                if v not in (None, ''):
                    ws[f'{KHc[k]}{KH_R0 + i}'] = v


# ===================================================================================== 人员登记
def _ry(ws, P):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_title(ws, '人员（公司、后勤、业务员、代理）', 'A', 'F')
    heads_spec(ws, RY_HR, RYc, RY_SPEC, height=40)
    inputs(ws, RYc, [k for k, _ in RY_SPEC], RY_R0, RY1)
    for r in range(RY_R0, RY1 + 1):
        ws[f'{RYc["rule"]}{r}'].alignment = A_WRAP
    dv(ws, ','.join(RY_TYPES), f'{RYc["rtype"]}{RY_R0}:{RYc["rtype"]}{RY1}')
    dv(ws, ','.join(FA), f'{RYc["fa"]}{RY_R0}:{RYc["fa"]}{RY1}')
    for k, t in (('rt', '类型码'), ('fa', '发码'), ('first', '第一个')):
        head(ws, RY_HR, RYH[k], t, helper=True)
    nm = RYc['name']
    for r in range(RY_R0, RY1 + 1):
        t = f'{RYc["rtype"]}{r}'
        n_ = f'{nm}{r}'
        helper(ws, r, RYH['rt'], f'={code_of(tx(t), RY_TYPES)}', '0')
        helper(ws, r, RYH['fa'], f'=IF({RYH["rt"]}{r}<>1,0,IF({tx(RYc["fa"] + str(r))}="不发",2,1))', '0')
        helper(ws, r, RYH['first'], f'=IF({tx(n_)}="",0,IF(COUNTIF(${nm}${RY_R0}:{n_},{esc(tx(n_))})=1,1,0))', '0')
    hide(ws, RYH.values())
    # a name twice: red (销售录入 uses the first one)
    ws.conditional_formatting.add(f'{nm}{RY_R0}:{nm}{RY1}', FormulaRule(
        formula=[f'AND({tx(nm + str(RY_R0))}<>"",{RYH["first"]}{RY_R0}=0)'], fill=BAD_FILL, font=BAD_FONT))
    widths(ws, {'A': 6, 'B': 12, 'C': 9, 'D': 9, 'E': 90, 'F': 16, 'G': 2})
    ws.freeze_panes = f'C{RY_R0}'
    if P:
        for i, row in enumerate(P.PERSONS):
            for k, v in row.items():
                if v not in (None, ''):
                    ws[f'{RYc[k]}{RY_R0 + i}'] = v


# ===================================================================================== 商品登记
def _sp(ws, P):
    ws.sheet_properties.tabColor = TAB_BLUE
    sheet_title(ws, '商品（价格表）', 'A', 'N')
    heads_spec(ws, SP_HR, SPc, SP_SPEC, height=44)
    inputs(ws, SPc, [k for k, _ in SP_SPEC], SP_R0, SP1, dict(cost=PRICE, dj=PRICE, gh=PRICE, retail=PRICE))
    nmc = SPc['name']
    a = f'{nmc}{SP_R0}'
    ws.conditional_formatting.add(f'{nmc}{SP_R0}:{nmc}{SP1}', FormulaRule(
        formula=[f'AND({tx(a)}<>"",COUNTIF(${nmc}${SP_R0}:{a},{esc(tx(a))})>1)'], fill=BAD_FILL, font=BAD_FONT))
    widths(ws, {'A': 6, 'B': 24, 'C': 18, 'D': 6, 'E': 7, 'F': 26, 'G': 26, 'H': 10, 'I': 11, 'J': 10, 'K': 10, 'L': 16, 'M': 16,
                'N': 18})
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
    S = lambda c_: whole(XS, XSc[c_])
    SOK = whole(XS, XSH['ok'])
    G = lambda c_: whole(GJ, GJc[c_])
    GOK = whole(GJ, GJH['ok'])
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
                                  f'{SOK},1,{inr(S("date"))}))', MONEY0)
        auto(ws, r, RWLc['rate'], f'=IF(AND(ISNUMBER({L_("done")}),N({L_("target")})<>0),{L_("done")}/{L_("target")},"")', PCT1)
        obj = esc(tx(R_('obj')))
        prod = f'IF(OR({tx(R_("prod"))}="",{tx(R_("prod"))}="所有产品"),"<>",{esc(tx(R_("prod")))})'
        inr2 = lambda a: f'{a},">="&{H_("rlo")},{a},"<="&{H_("rhi")}'
        sale = lambda v: (f'SUMIFS({S(v)},{S("cus")},{obj},{S("prod")},{prod},{SOK},1,{inr2(S("date"))})'
                          f'+SUMIFS({S(v)},{S("sp")},{obj},{S("prod")},{prod},{SOK},1,{inr2(S("date"))})'
                          f'+SUMIFS({S(v)},{S("biz")},{obj},{S("prod")},{prod},{SOK},1,{inr2(S("date"))})')
        pur = lambda v: (f'SUMIFS({G(v)},{G("sup")},{obj},{G("prod")},{prod},{GOK},1,{inr2(G("date"))})'
                         f'+SUMIFS({G(v)},{G("biz")},{obj},{G("prod")},{prod},{GOK},1,{inr2(G("date"))})')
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
    c = ws.cell(1, 16, '已完成（淡绿）＝录入本算的：左边＝这个月他的底价结算（销售录入 O 列）；右边＝那一年（或那个月）的销售额、销售数量、'
                      '进货额（减折算）、进货数量（对象是客户、业务员、商业或供应商都认；商品空着或“所有产品”＝全部）＋开账前已完成。'
                      '毛利、费用、利润看报表本。可以直接改。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.column_dimensions['P'].width = 2


# ===================================================================================== 价格调整、期初余额、保证金登记、商业费用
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
    sheet_title(ws, '期初余额（含应收账款、不含库存）', 'A', 'E')
    note(ws, '开账那天的余额（库存的期初数量填在【实时自动库存】，资金账户的期初填在【基础资料】），金额都填正数：应收账款（客户、'
             '商业、业务员欠的货款，一个对象一行）、预付货款、应收保证金、其他应收＝人家欠我们；应付货款、应付保证金、其他应付、借款、'
             '应付商业费用、应付高开返点、应付工资、应返红包＝我们欠人家。应收账款、预付／应付货款的核销状态：收（付）清了填“已付清”，'
             '空着＝没清（报表本应收汇总、应付汇总的“以前”一栏）。', 'E', height=58)
    heads_spec(ws, QY_HR, QYc, QY_SPEC, height=40)
    inputs(ws, QYc, [k for k, _ in QY_SPEC], QY_R0, QY1, dict(amt=MONEY0))
    dv(ws, ','.join(QY_ITEMS), f'{QYc["item"]}{QY_R0}:{QYc["item"]}{QY1}')
    dv(ws, ','.join(ST_NAMES), f'{QYc["st"]}{QY_R0}:{QYc["st"]}{QY1}')
    head(ws, QY_HR, QYH['nk'], '对象键', helper=True)
    for r in range(QY_R0, QY1 + 1):
        helper(ws, r, QYH['nk'], f'={nk(QYc["obj"] + str(r))}')
    hide(ws, [QYH['nk']])
    widths(ws, {'A': 18, 'B': 30, 'C': 17, 'D': 40, 'E': 18, 'F': 2})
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
                       '报表本【资产负债表】看余额。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.column_dimensions['O'].width = 40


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
    c = ws.cell(1, 12, '照商业每月的费用单填；有登记的月份报表本按登记，没登记的按【商业登记】的费率测算。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.column_dimensions['L'].width = 40
