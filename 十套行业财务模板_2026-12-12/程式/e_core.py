"""Entry book, core sheets: 填写说明, 基础资料 (① 设置 ② 公司 ③ 资金账户 ④ 收支类别 ⑤ 清单), 往来单位, 资金台帐, 费用登记, 往来调整,
发票登记, 固定资产, 期初余额, 提示文字; build_entry() puts the industry modules' sheets in between.
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金台帐: the money still counts in the account, the row
goes to 待查 until it is fixed). Formulas only look at their own row, the rows just above (running balances) and the small master lists,
so typing a row stays quick."""
import datetime as _dt
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase import *
from calc import code_of, idx, rate_of, wild, dval, num
import guide

JCs = lambda c, r0=JC0, r1=None: f"'{JC}'!${c}${r0}:${c}${r1 or r0}"


def vidx(x, names, okname):
    """position of x in a master list when that row is valid (0 blank, −1 not there / not valid)"""
    m = f'MATCH({esc(tr(x))},{names},0)'
    return f'IF({tr(x)}="",0,IFERROR(IF(INDEX({okname},{m})=1,{m},-1),-1))'


def setting(k):
    return f"'{JC}'!$B${SET[k]}"


# ===================================================================== workbook
MODULES = []          # (sheet, builder) of the industry modules, put in by build order


def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    USED.clear()
    NAMES.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    builders = {JC: build_jc, DW: build_dw, ZJ: build_zj, FY: build_fy, TZ: build_tz, FP: build_fp, QC: build_qc}
    if HAS_FA:
        builders[ZC] = build_zc
    if HAS_INV:
        import e_inv
        builders.update(e_inv.BUILDERS)
    if HAS_PROD:
        import e_prod
        builders.update(e_prod.BUILDERS)
    if HAS_PROJ:
        import e_proj
        builders.update(e_proj.BUILDERS)
    if HAS_SVC:
        import e_svc
        builders.update(e_svc.BUILDERS)
    if HAS_STORE:
        import e_store
        builders.update(e_store.BUILDERS)
    for extra in CFG.get('entry_modules', []):
        import importlib
        builders.update(importlib.import_module(extra).BUILDERS)
    _names_core()
    if HAS_INV:
        e_inv.names()
    if HAS_PROJ:
        e_proj.names()
    if HAS_STORE:
        e_store.names()
    for sh in ENTRY_SHEETS:
        if sh in builders:
            CUR[0] = sh
            builders[sh](s[sh])
    CUR[0] = None
    build_gd(s[GD])
    tips = {DW: [DW_T.c['tip']], ZJ: [ZJ_T.c['tip']], FY: [FY_T.c['tip']], TZ: [TZ_T.c['tip']], FP: [FP_T.c['tip']], QC: [QC_T.c['tip']]}
    if HAS_FA:
        tips[ZC] = [ZC_T.c['tip']]
    if HAS_INV:
        tips.update(e_inv.TIPS)
    if HAS_PROD:
        tips.update(e_prod.TIPS)
    if HAS_PROJ:
        tips.update(e_proj.TIPS)
    if HAS_SVC:
        tips.update(e_svc.TIPS)
    if HAS_STORE:
        tips.update(e_store.TIPS)
    fit_tips(wb, tips)
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 598, len(MSGS)
    nm('提示', f"'{MSG}'!$A$2:$A$600")
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    _date_widths(wb)
    return wb


def _date_widths(wb):
    """a yyyy年m月d日 date (2025年12月20日) needs a column 16 wide: widen every visible column that shows one"""
    for ws in wb.worksheets:
        cols = set()
        for row in ws.iter_rows(min_row=1, max_row=R0 + 2):
            for c_ in row:
                if c_.number_format == DATE_CN:
                    cols.add(c_.column_letter)
        for col_ in cols:
            d = ws.column_dimensions[col_]
            if not d.hidden and (d.width or 0) < 16:
                d.width = 16


def dyn(sh, c, r0, r1):
    """drop-down list that stops at the last filled row"""
    return f"OFFSET('{sh}'!${c}${r0},0,0,MAX(1,COUNTIF('{sh}'!${c}${r0}:${c}${r1},\"?*\")),1)"


def _names_core():
    hc = JC_H['set_val']
    for i, k in enumerate(SET_HELP):
        nm(k, f"'{JC}'!${hc}${JC0 + i}")
    if MULTI:
        nm('公司', JCs(JC_CO[0], JC0, CO1))
        nm('公司有效', JCs(JC_H['co_ok'], JC0, CO1))
        nm('L_公司', dyn(JC, JC_CO[0], JC0, CO1))
    a, c = JC_ACC, JC_CAT
    nm('账户', JCs(a['name'], JC0, ACC1))
    nm('账户有效', JCs(JC_H['acc_ok'], JC0, ACC1))
    nm('账户类型码', JCs(JC_H['acc_type'], JC0, ACC1))
    nm('账户公司', JCs(JC_H['acc_co'], JC0, ACC1))
    nm('账户期初', JCs(a['open'], JC0, ACC1))
    nm('L_账户', dyn(JC, a['name'], JC0, ACC1))
    nm('类别', JCs(c['name'], JC0, CAT1))
    nm('类别有效', JCs(JC_H['cat_ok'], JC0, CAT1))
    nm('类别类型码', JCs(JC_H['cat_type'], JC0, CAT1))
    nm('类别科目', JCs(JC_H['cat_pl'], JC0, CAT1))
    nm('L_类别', dyn(JC, c['name'], JC0, CAT1))
    t = DW_T
    nm('单位', t.rng('name'))
    nm('单位有效', t.rng('ok'))
    nm('单位类型码', t.rng('tc'))
    nm('单位账期', t.rng('termu'))
    nm('单位开票', t.rng('invu'))
    nm('L_单位', dyn(DW, t.c['name'], t.r0, t.r1))
    if HAS_CH:
        nm('单位收入项目', t.rng('chi'))
    if DISC:
        nm('单位下浮率', t.rng('discu'))
    if HAS_FA:
        nm('资产编号', ZC_T.rng('code'))
        nm('资产有效', ZC_T.rng('ok'))
        nm('L_资产', dyn(ZC, ZC_T.c['code'], ZC_T.r0, ZC_T.r1))
    for k, h, vals, w in LISTS:
        nm(LIST_NAME[k], JCs(JC_LST[k], JC0, LST1))
        if k != 'chloc':
            nm('L_' + LIST_NAME[k], dyn(JC, JC_LST[k], JC0, LST1))


LIST_NAME = {'loc': '位置', 'ch': '收入项目', 'chloc': '收入项目默认位置', 'icat': '商品类别'}
LIST_NAME.update({k: h for k, h, _, _ in CFG.get('lists_extra', [])})
DEF_CATS = [('默认收款类别', T_SK), ('默认付款类别', T_FK), ('默认往来类别', T_WL), ('默认投入类别', T_TR), ('默认取款类别', T_TQ),
            ('默认资产类别', T_ZC), ('默认转账类别', T_NZ)]


# ===================================================================== 填写说明
def build_gd(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{IND_NAME} · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide.entry_guide():
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 基础资料
def build_jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    last_vis = _last_visible_jc()
    title(ws, f'=帐套名称&" · 基础资料（录入本）"', last_vis)
    note(ws, guide.JC_NOTE(), last_vis, height=92)
    ws.freeze_panes = f'A{JC0}'
    need = {}

    def want(row, h):
        need[row] = max(need.get(row, 0), h)
    # ① 设置
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容', '说明'])
    defaults = dict(CFG.get('settings_default', {}))
    notes = dict(guide.SET_NOTES)
    notes.update(CFG.get('settings_notes', {}))
    for k, label in SET_ITEMS:
        row = SET[k]
        plain(ws, row, 'A', label, wrap=True)
        v = defaults.get(k)
        if k == 'open' and isinstance(v, str):
            v = _dt.date(*map(int, v.split('-')))
        inp(ws, row, 'B', v, DATE_CN if k == 'open' else None)
        c_ = plain(ws, row, 'C', notes.get(k, ''), wrap=True)
        c_.font = F_HELPER
        want(row, 30)
    widths(ws, {'A': 30, 'B': 18, 'C': 40, 'D': 2})
    b = lambda k: f'$B${SET[k]}'
    open_def = defaults.get('open', '2027-01-01')
    y, mth, d = map(int, open_def.split('-'))
    hv = []
    hv.append(('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE({y},{mth},{d}))', DATE))
    hv.append(('帐套名称', f'=IF({tr(b("name"))}="","{defaults.get("name", IND_NAME)}",{tr(b("name"))})', None))
    hv.append(('默认账期', f'=IF(ISNUMBER({b("term")}),MAX(0,INT({b("term")})),30)', INT))
    hv.append(('最后记录日', '=' + _last_date(), DATE))
    if HAS_INV:
        hv.append(('零售客户序', f'=IF({tr(b("retail"))}="",0,{vidx(b("retail"), "单位", "单位有效")})', INT))
        hv.append(('默认入库位置', f'=MAX(1,IF({tr(b("loc_buy"))}="",1,{idx(b("loc_buy"), "位置")}))', INT))
    if HAS_SUPP:
        hv.append(('散户序', f'=IF({tr(b("supp"))}="",0,{vidx(b("supp"), "单位", "单位有效")})', INT))
    if HAS_PROD:
        hv.append(('领料位置', f'=MAX(1,IF({tr(b("loc_mat"))}="",1,{idx(b("loc_mat"), "位置")}))', INT))
        hv.append(('产出位置', f'=MAX(1,IF({tr(b("loc_out"))}="",1,{idx(b("loc_out"), "位置")}))', INT))
    assert [h[0] for h in hv] == SET_HELP, ([h[0] for h in hv], SET_HELP)
    hl, hvc = JC_H['set_lbl'], JC_H['set_val']
    helper(ws, 4, hvc, '自动（别改）')
    for i, (lab, f, fm) in enumerate(hv):
        helper(ws, JC0 + i, hl, lab)
        helper(ws, JC0 + i, hvc, f, fm)
    last_set = max(SET.values())
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'AND(ISNUMBER({b("open")}),DAY(N({b("open")}))<>1)', '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
            (f'AND({tr(b("term"))}<>"",NOT(ISNUMBER({b("term")})))', '默认账期填天数（数字）')]
    if HAS_INV:
        tips += [(f'AND({tr(b("retail"))}<>"",零售客户序<=0)', '零售客户要先在【往来单位】加上（类型＝客户）'),
                 (f'AND({tr(b("loc_buy"))}<>"",{idx(b("loc_buy"), "位置")}<=0)', '采购默认入库位置要选 ⑤ 的库存位置')]
        if HAS_SUPP:
            tips.append((f'AND({tr(b("supp"))}<>"",散户序<=0)', '散户供应商要先在【往来单位】加上（类型＝供应商）'))
        if HAS_PROD:
            tips += [(f'AND({tr(b("loc_mat"))}<>"",{idx(b("loc_mat"), "位置")}<=0)', '领料默认位置要选 ⑤ 的库存位置'),
                     (f'AND({tr(b("loc_out"))}<>"",{idx(b("loc_out"), "位置")}<=0)', '产出默认位置要选 ⑤ 的库存位置')]
    tips += list(CFG.get('settings_tips', []))
    CUR[0] = JC
    warn_cell(ws, last_set + 1, 'A', codechain(tips))
    ws.merge_cells(f'A{last_set + 1}:C{last_set + 1}')
    cf_bad(ws, f'A{last_set + 1}', f'AND(LEN($A${last_set + 1})>0,LEFT($A${last_set + 1},2)<>"注意")')
    cf_remind(ws, f'A{last_set + 1}', f'LEFT($A${last_set + 1},2)="注意"')
    if HAS_INV:
        dv(ws, '=L_位置', f'B{SET["loc_buy"]}')
        dv(ws, '=L_单位', f'B{SET["retail"]}', stop=False)
        if HAS_SUPP:
            dv(ws, '=L_单位', f'B{SET["supp"]}', stop=False)
        if HAS_PROD:
            dv(ws, '=L_位置', f'B{SET["loc_mat"]}')
            dv(ws, '=L_位置', f'B{SET["loc_out"]}')
    # ② 公司
    if MULTI:
        e, f_, g, h = JC_CO
        section(ws, 3, '② 公司（最多 8 家）', e)
        heads(ws, 4, e, ['公司简称★', '全称（开票用）', '纳税人类型', '备注'])
        widths(ws, {e: 14, f_: 26, g: 12, h: 20, 'I': 2})
        for i in range(JC0, CO1 + 1):
            k = i - JC0
            inp(ws, i, e, COMPANIES[k] if k < NCO else None)
            for c_ in (f_, g, h):
                inp(ws, i, c_)
            helper(ws, i, JC_H['co_first'], f'={first_of(e, i, JC0, CO1)}', INT)
            helper(ws, i, JC_H['co_ok'], f'=IF(AND({JC_H["co_first"]}{i}=1,NOT({wild(e + str(i))})),1,0)', INT)
        cf_bad(ws, f'{e}{JC0}:{e}{CO1}', f'AND({tr(f"${e}{JC0}")}<>"",${JC_H["co_ok"]}{JC0}=0)')
        dv(ws, '一般纳税人,小规模纳税人,个体户', f'{g}{JC0}:{g}{CO1}')
    # ③ 资金账户
    a = JC_ACC
    section(ws, 3, ('③' if MULTI else '②') + f' 资金账户（最多 {N_ACC} 个）', a['name'])
    hdr = ['账户名称★'] + (['所属公司★'] if MULTI else []) + ['类型', '期初余额\n（开账那天）', '备注', '问题']
    heads(ws, 4, a['name'], hdr, height=36)
    widths(ws, {a['name']: 16, a['type']: 10, a['open']: 14, a['note']: 22, a['tip']: 30})
    if MULTI:
        widths(ws, {a['co']: 12})
    accs = CFG.get('accounts', [])
    for i in range(JC0, ACC1 + 1):
        k = i - JC0
        p = accs[k] if k < len(accs) else None
        inp(ws, i, a['name'], p[0] if p else None)
        if MULTI:
            inp(ws, i, a['co'], COMPANIES[p[1] - 1] if p else None)
        inp(ws, i, a['type'], p[2] if p else None)
        inp(ws, i, a['open'], p[3] if p and len(p) > 3 else None, MONEY)
        inp(ws, i, a['note'], p[4] if p and len(p) > 4 else None)
        nm_, ty, op = f'{a["name"]}{i}', f'{a["type"]}{i}', f'{a["open"]}{i}'
        fst = f'{JC_H["acc_first"]}{i}'
        helper(ws, i, JC_H['acc_first'], f'={first_of(a["name"], i, JC0, ACC1)}', INT)
        helper(ws, i, JC_H['acc_type'], f'=IF({tr(nm_)}="",0,IF({tr(ty)}="",1,{code_of(ty, ACC_TYPES)}))', INT)
        if MULTI:
            co_ = f'{a["co"]}{i}'
            helper(ws, i, JC_H['acc_co'], f'=IF({tr(nm_)}="",0,{vidx(co_, "公司", "公司有效")})', INT)
        else:
            helper(ws, i, JC_H['acc_co'], f'=IF({tr(nm_)}="",0,1)', INT)
        tyc, coc = f'{JC_H["acc_type"]}{i}', f'{JC_H["acc_co"]}{i}'
        helper(ws, i, JC_H['acc_ok'], f'=IF(AND({fst}=1,{tyc}>0,{coc}>0,{numok(op)},NOT({wild(nm_)})),1,0)', INT)
        chain = [(wild(nm_), WILD_MSG),
                 (f'AND({tr(nm_)}="",OR({tr(ty)}<>"",{tr(op)}<>""))', '没填账户名称'),
                 (f'AND({tr(nm_)}<>"",{fst}=0)', '账户名称重复（只认第一个）'),
                 (f'{tyc}<0', '类型只选 ' + '、'.join(ACC_TYPES)),
                 (f'NOT({numok(op)})', '期初余额要填数字')]
        if MULTI:
            chain.insert(3, (f'AND({tr(nm_)}<>"",{coc}<=0)', '所属公司要选 ② 里的公司'))
        chain.append((f'AND({tr(nm_)}<>"",{tr(ty)}="")', '注意：类型没选（按银行公户算）'))
        auto(ws, i, a['tip'], codechain(chain))
    tip_rules(ws, a['tip'], JC0, ACC1)
    dv(ws, ','.join(ACC_TYPES), f'{a["type"]}{JC0}:{a["type"]}{ACC1}')
    if MULTI:
        dv(ws, '=L_公司', f'{a["co"]}{JC0}:{a["co"]}{ACC1}')
    # ④ 收支类别
    c = JC_CAT
    section(ws, 3, ('④' if MULTI else '③') + f' 收支类别（最多 {N_CAT} 个；类型决定怎么记）', c['name'])
    heads(ws, 4, c['name'], ['类别名称★', '类型★', '利润表项目\n（费用、其他收入要选）', '说明', '问题'], height=36)
    widths(ws, {c['name']: 16, c['type']: 10, c['pl']: 14, c['note']: 30, c['tip']: 30})
    cats = CFG.get('categories', [])
    exp_codes = [PL_CODE[x] for x in PL_EXP]
    inc_codes = [PL_CODE[x] for x in PL_INC]
    for i in range(JC0, CAT1 + 1):
        k = i - JC0
        p = cats[k] if k < len(cats) else None
        inp(ws, i, c['name'], p[0] if p else None)
        inp(ws, i, c['type'], p[1] if p else None)
        inp(ws, i, c['pl'], (p[2] or None) if p else None)
        cc = inp(ws, i, c['note'], (p[3] or None) if p and len(p) > 3 else None)
        cc.alignment = A_WRAP
        nm_, ty, pl = f'{c["name"]}{i}', f'{c["type"]}{i}', f'{c["pl"]}{i}'
        fst, tyc, plc = f'{JC_H["cat_first"]}{i}', f'{JC_H["cat_type"]}{i}', f'{JC_H["cat_pl"]}{i}'
        helper(ws, i, JC_H['cat_first'], f'={first_of(c["name"], i, JC0, CAT1)}', INT)
        helper(ws, i, JC_H['cat_type'], f'=IF({tr(nm_)}="",0,{code_of(ty, CAT_TYPES)})', INT)
        pl_chain = '0'
        for name_ in reversed(PL_ITEMS):
            pl_chain = f'IF({tr(pl)}="{name_}",{PL_CODE[name_]},{pl_chain})'
        exp_ok = 'OR(' + ','.join(f'{plc}={x}' for x in exp_codes) + ')'
        inc_ok = 'OR(' + ','.join(f'{plc}={x}' for x in inc_codes) + ')'
        helper(ws, i, JC_H['cat_pl'], f'=IF(OR({tyc}={T_FY},{tyc}={T_QS}),{pl_chain},0)', INT)
        helper(ws, i, JC_H['cat_ok'], (f'=IF(AND({fst}=1,{tyc}>0,NOT({wild(nm_)}),OR(AND({tyc}<>{T_FY},{tyc}<>{T_QS}),'
                                       f'AND({tyc}={T_FY},{exp_ok}),AND({tyc}={T_QS},{inc_ok}))),1,0)'), INT)
        auto(ws, i, c['tip'], codechain([
            (wild(nm_), WILD_MSG),
            (f'AND({tr(nm_)}="",OR({tr(ty)}<>"",{tr(pl)}<>""))', '没填类别名称'),
            (f'AND({tr(nm_)}<>"",{fst}=0)', '类别名称重复（只认第一个）'),
            (f'AND({tr(nm_)}<>"",{tyc}<=0)', '类型只选下拉里的（收款、付款、费用、其他收入…）'),
            (f'AND({tyc}={T_FY},NOT({exp_ok}))', '费用要选利润表项目：' + '、'.join(PL_EXP)),
            (f'AND({tyc}={T_QS},NOT({inc_ok}))', '其他收入要选利润表项目：' + '、'.join(PL_INC) + '（利息收入）'),
            (f'AND({tyc}<>{T_FY},{tyc}<>{T_QS},{tr(pl)}<>"")', '注意：只有费用、其他收入才用利润表项目（不算）'),
        ]))
    tip_rules(ws, c['tip'], JC0, CAT1)
    dv(ws, ','.join(CAT_TYPES), f'{c["type"]}{JC0}:{c["type"]}{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'{c["pl"]}{JC0}:{c["pl"]}{CAT1}')
    # first category of each type (the defaults 资金台帐 offers)
    dc = JC_H['set_lbl']
    base = JC0 + len(SET_HELP) + 1
    for j, (name_, t) in enumerate(DEF_CATS):
        helper(ws, base + j, dc, name_)
        f = f'=IFERROR(INDEX(类别,MATCH(1,INDEX((类别类型码={t})*(类别有效=1),0),0))&"","")'
        helper(ws, base + j, JC_H['set_val'], f, None)
        nm(name_, f"'{JC}'!${JC_H['set_val']}${base + j}")
    # ⑤ lists
    if LISTS:
        n0 = {True: '⑤', False: '④'}[MULTI]
        first_list = JC_LST[LISTS[0][0]]
        section(ws, 3, n0 + ' 清单（下拉用；可以改名、往下加）', first_list)
        for k, h, vals, w in LISTS:
            col_ = JC_LST[k]
            head(ws, 4, col_, h)
            widths(ws, {col_: w})
            for i in range(JC0, LST1 + 1):
                j = i - JC0
                inp(ws, i, col_, vals[j] if j < len(vals) else None)
            if k != 'chloc':
                cf_bad(ws, f'{col_}{JC0}:{col_}{LST1}',
                       f'AND({tr(f"{col_}{JC0}")}<>"",COUNTIF(${col_}${JC0}:${col_}${LST1},{col_}{JC0})>1)')
        if 'chloc' in JC_LST:
            dv(ws, '=L_位置', f'{JC_LST["chloc"]}{JC0}:{JC_LST["chloc"]}{LST1}')
        if 'ch_loc' in JC_H:
            for i in range(JC0, LST1 + 1):
                helper(ws, i, JC_H['ch_loc'], f'=IF({tr(JC_LST["ch"] + str(i))}="",0,MAX(1,{idx(JC_LST["chloc"] + str(i), "位置")}))',
                       INT)
            nm('收入项目位置', JCs(JC_H['ch_loc'], JC0, LST1))
    for k in JC_H.values():
        ws.column_dimensions[k].hidden = True
    want(4, 36)
    for row, h in need.items():
        ws.row_dimensions[row].height = h
    ws.print_area = f'A1:{last_vis}{CAT1}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _last_visible_jc():
    cols = [JC_ACC['tip'], JC_CAT['tip']] + list(JC_LST.values())
    from layout import col_no
    return max(cols, key=col_no)


def _last_date():
    """the latest date of any row that counts (开账日 when nothing yet)"""
    parts = ['开账日']
    for t in (ZJ_T, FY_T, TZ_T):
        parts.append(f"_xlfn.MAXIFS({t.rng('du')},{t.rng('ok')},1)")
    if HAS_INV:
        for t in (CG_T, XS_T, KT_T) + ((SC_T,) if HAS_PROD else ()):
            parts.append(f"_xlfn.MAXIFS({t.rng('du')},{t.rng('ok')},1)")
    if HAS_FA:
        parts.append(f"_xlfn.MAXIFS({ZC_T.rng('du')},{ZC_T.rng('ok')},1)")
        parts.append(f"_xlfn.MAXIFS({ZC_T.rng('ddu')},{ZC_T.rng('ok')},1)")
    if HAS_PROJ:
        parts.append(f"_xlfn.MAXIFS({PJ_T.rng('ddu')},{PJ_T.rng('ok')},1)")
    if HAS_SVC:
        parts.append(f"_xlfn.MAXIFS({SV_T.rng('du')},{SV_T.rng('ok')},1)")
    if HAS_STORE:
        parts.append(f"_xlfn.MAXIFS({ST_T.rng('du')},{ST_T.rng('ok')},1)")
    parts += list(CFG.get('last_date_extra', []))
    return 'MAX(' + ','.join(parts) + ')'


# ===================================================================== 往来单位
def build_dw(ws):
    t = DW_T
    C = t.c
    inputs = [k for k in t.vis if k != 'tip']
    list_sheet(t, ws, f'{IND_NAME} · 往来单位（客户、供应商、员工、股东…）', guide.DW_NOTE(),
               dict(name=18, type=11, invname=22, taxno=18, inv=8, term=11, ch=max(12, CH_W), sprice=11, mprice=11, ar0=13, ap0=13, or0=12, op0=12,
                    ni0=12, nr0=12, contact=10, tel=13, note=30, tip=30),
               inputs, 'B4', TAB_BLUE, note_h=78, hdr_h=44,
               fmts=dict(ar0=MONEY, ap0=MONEY, or0=MONEY, op0=MONEY, ni0=MONEY, nr0=MONEY, tel=TEXT, taxno=TEXT, sprice='#,##0.00##',
                         mprice=MONEY, disc=RATE))
    if DISC:
        widths(ws, {C['disc']: 9})
    units = CFG.get('units', [])
    for r in range(t.r0, t.r1 + 1):
        k = r - t.r0
        if k < len(units):
            p = units[k]
            for key, v in zip(('name', 'type', 'inv', 'ch', 'note'), tuple(p[:4]) + (p[-1],)):
                if key in C and v:
                    ws[f'{C[key]}{r}'] = v
        g = lambda key: f'{C[key]}{r}'
        nmc = g('name')
        f = {}
        f['first'] = '=' + first_of(C['name'], r, t.r0, t.r1)
        f['tc'] = f'=IF({tr(nmc)}="",0,IF({tr(g("type"))}="",7,{code_of(g("type"), UNIT_TYPES)}))'
        f['termu'] = f'=IF(ISNUMBER({g("term")}),MAX(0,INT({g("term")})),默认账期)'
        f['invu'] = f'=IF({tr(g("inv"))}="是",1,0)'
        if HAS_CH:
            f['chi'] = f'=IF({tr(g("ch"))}="",0,{idx(g("ch"), "收入项目")})'
        if DISC:
            f['discu'] = f'=IF(ISNUMBER({rate_of(g("disc"))}),{rate_of(g("disc"))},0)'
        f['h0'] = f'=N({g("ar0")})-N({g("ap0")})'
        f['o0'] = f'=N({g("or0")})-N({g("op0")})'
        nums = numok(g('ar0'), g('ap0'), g('or0'), g('op0'), g('ni0'), g('nr0'))
        chk = [f'{g("first")}=1', f'{g("tc")}>0', nums, f'NOT({wild(nmc)})', f'OR({tr(g("inv"))}="",{tr(g("inv"))}="是",{tr(g("inv"))}="否")']
        if HAS_CH:
            chk.append(f'{g("chi")}>=0')
        if HAS_STORE:
            chk.append(numok(g('sprice'), g('mprice')))
        f['ok'] = f'=IF(AND({",".join(chk)}),1,0)'
        put(ws, t, r, f, fmts=dict(discu=RATE))
        chain = [(wild(nmc), WILD_MSG),
                 (f'AND({tr(nmc)}="",COUNTA({",".join(g(k) for k in ("type", "ar0", "ap0", "or0", "op0", "ni0", "nr0"))})>0)', '没填名称'),
                 (f'AND({tr(nmc)}<>"",{g("first")}=0)', '名称重复（只认第一个）'),
                 (f'{g("tc")}<0', '类型只选 ' + '、'.join(UNIT_TYPES)),
                 (f'NOT(OR({tr(g("inv"))}="",{tr(g("inv"))}="是",{tr(g("inv"))}="否"))', '默认开票只填 是 或 否'),
                 (f'NOT({nums})', '期初的金额要填数字'),
                 (f'AND({tr(g("term"))}<>"",NOT(ISNUMBER({g("term")})))', '账期填天数（数字）')]
        if HAS_CH:
            chain.append((f'{g("chi")}<0', '默认收入项目要选【基础资料】的收入项目'))
        if HAS_STORE:
            chain.append((f'NOT({numok(g("sprice"), g("mprice"))})', '仓储单价、装卸单价要填数字'))
        chain.append((f'AND({tr(nmc)}<>"",{tr(g("type"))}="")', '注意：类型没选（按「其他」算：正数其他应收、负数其他应付）'))
        if DISC:
            chain.append((f'AND({tr(g("disc"))}<>"",NOT(ISNUMBER({rate_of(g("disc"))})))', '注意：下浮率填百分数，例如 8%（不算）'))
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, ','.join(UNIT_TYPES), f'{C["type"]}{t.r0}:{C["type"]}{t.r1}')
    dv(ws, '是,否', f'{C["inv"]}{t.r0}:{C["inv"]}{t.r1}')
    if HAS_CH:
        dv(ws, '=L_收入项目', f'{C["ch"]}{t.r0}:{C["ch"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['name'])


# ===================================================================== 资金台帐
def build_zj(ws):
    t = ZJ_T
    C = t.c
    inputs = ['date', 'acc', 'inc', 'exp', 'unit', 'no', 'memo', 'peer', 'note'] + (['asset'] if HAS_FA else []) + (['proj'] if HAS_PROJ else [])
    list_sheet(t, ws, f'{IND_NAME} · 资金台帐（所有账户的收支都记在这里，每一行即时算这个账户的余额）', guide.ZJ_NOTE(),
               dict(date=12, acc=13, inc=13, exp=13, bal=14, cat=14, unit=16, proj=12, no=12, memo=26, bmon=11, bco=11, asset=10, peer=13,
                    note=14, tip=34),
               inputs, 'C4', TAB_GREEN, note_h=92, hdr_h=40,
               fmts=dict(date=DATE, inc=MONEY, exp=MONEY, no=TEXT))
    A, PE, BAL, PB = C['a'], C['pe'], C['bal'], C['pbal']
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('date'))
        f['mi'] = f'=IF({g("du")}<开账日,0,{mon(g("du"))})'
        f['a'] = '=' + vidx(g('acc'), '账户', '账户有效')
        nums = numok(g('inc'), g('exp'))
        f['net'] = f'=IF({nums},N({g("inc")})-N({g("exp")}),0)'
        f['ok'] = (f'=IF(AND({g("du")}>=开账日,{g("mi")}>=1,{g("mi")}<={N_MON},{g("a")}>0,{nums},'
                   f'OR({tr(g("inc"))}="",{tr(g("exp"))}="")),1,0)')
        f['ci'] = '=' + vidx(g('cat'), '类别', '类别有效')
        f['ct'] = f'=IF({g("ci")}>0,INDEX(类别类型码,{g("ci")}),0)'
        f['ui'] = '=' + vidx(g('unit'), '单位', '单位有效')
        f['co'] = f'=IF({g("a")}>0,INDEX(账户公司,{g("a")}),0)'
        if MULTI:
            f['bci'] = '=' + vidx(g('bco'), '公司', '公司有效')
        else:
            f['bci'] = f'={g("co")}'
        f['ai'] = ('=' + vidx(g('asset'), '资产编号', '资产有效')) if HAS_FA else '=0'
        if HAS_PROJ:
            from e_proj import proj_of
            f['pi'] = '=' + proj_of(g('proj'))
        f['bm'] = (f'=IF(ISNUMBER({g("bmon")}),{mon(g("bmon"))},IF({tr(g("bmon"))}="",{g("mi")},-1))')
        peer_raw = vidx(g('peer'), '账户', '账户有效')
        f['pe'] = f'=IF(AND({g("ct")}={T_NZ},{peer_raw}>0,{peer_raw}<>{g("a")}),{peer_raw},0)'
        need_unit = f'OR({g("ct")}={T_SK},{g("ct")}={T_FK},{g("ct")}={T_WL},{g("ct")}={T_JK})'
        cls = [f'{g("ci")}>0', f'OR(NOT({need_unit}),{g("ui")}>0)', f'OR({g("ct")}<>{T_NZ},{g("pe")}>0)',
               f'OR(AND({g("ct")}<>{T_FY},{g("ct")}<>{T_QS}),AND({g("bm")}>=1,{g("bm")}<={N_MON}))', f'{g("bci")}>0',
               f'OR({g("ct")}<>{T_ZC},{g("ai")}>0,{g("ui")}>0)']
        f['cls'] = f'=IF(AND({",".join(cls)}),1,0)'
        # running balance: the last row above that touches this account (as 账户 or as 对方账户 of a transfer)
        f['prow'] = f'=IF({g("a")}<=0,0,{prev_row([A, PE], g("a"), r)})'
        f['pprow'] = f'=IF({g("pe")}<=0,0,{prev_row([A, PE], g("pe"), r)})'
        prev_of = lambda acc_i, prow: (f'IF({prow}=0,N(INDEX(账户期初,{acc_i})),IF({at_row(A, prow, r)}={acc_i},'
                                       f'{at_row(BAL, prow, r)},{at_row(PB, prow, r)}))') if r > R0 else f'N(INDEX(账户期初,{acc_i}))'
        f['pbal'] = (f'=IF({g("pe")}<=0,"",ROUND({prev_of(g("pe"), g("pprow"))}-IF({g("ok")}=1,{g("net")},0),2))')
        put(ws, t, r, f, fmts=dict(pbal=MONEY))
        auto(ws, r, C['bal'], f'=IF({g("a")}<=0,"",ROUND({prev_of(g("a"), g("prow"))}+IF({g("ok")}=1,{g("net")},0),2))', MONEY)
        # 淡绿 defaults
        unit_def = (f'IF({g("ui")}>0,CHOOSE(INDEX(单位类型码,{g("ui")}),默认收款类别,默认付款类别,IF({g("net")}>=0,默认收款类别,默认付款类别),'
                    f'默认往来类别,IF({g("net")}>=0,默认投入类别,默认取款类别),默认往来类别,默认往来类别),"")')
        asset_def = f'IF({tr(g("asset"))}<>"",默认资产类别,' if HAS_FA else 'IF(FALSE,"",'
        calc_cell(ws, r, C['cat'], f'=IF({tr(g("peer"))}<>"",默认转账类别,{asset_def}{unit_def}))', GEN)
        calc_cell(ws, r, C['bmon'], f'=IF({g("du")}=0,"",DATE(YEAR({g("du")}),MONTH({g("du")}),1))', MONTH_CN)
        if MULTI:
            calc_cell(ws, r, C['bco'], f'=IF({g("a")}>0,INDEX(公司,INDEX(账户公司,{g("a")}))&"","")', GEN)
        need = lambda what: f'这个类别要填{what}（这笔钱先算待查）'
        chain = [(f'AND({tr(g("date"))}<>"",{g("du")}=0)', DATE_BAD),
                 (f'AND({g("du")}=0,COUNTA({g("acc")},{g("inc")},{g("exp")})>0)', '没填日期'),
                 (f'AND({g("du")}>0,{g("du")}<开账日)', '（开账以前的，不算）'),
                 (f'{g("mi")}>{N_MON}', MON_MSG),
                 (f'NOT({nums})', '收入、支出要填数字'),
                 (f'AND({tr(g("inc"))}<>"",{tr(g("exp"))}<>"")', '收入、支出只填一个（一笔一行）'),
                 (f'AND({g("du")}>0,{tr(g("acc"))}="")', '没选账户'),
                 (f'{g("a")}<0', '账户不在【基础资料】的资金账户里'),
                 (f'AND({g("ok")}=1,{tr(g("cat"))}="")', '没选收支类别（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{g("ci")}<0)', '收支类别不在【基础资料】里（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{g("ui")}<0)', '往来单位不在【往来单位】表里（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{need_unit},{g("ui")}=0)', need('往来单位')),
                 (f'AND({g("ok")}=1,{g("ct")}={T_NZ},{tr(g("peer"))}="")', '内部转账要填对方账户（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{g("ct")}={T_NZ},{peer_raw}<0)', '对方账户不在【基础资料】的资金账户里'),
                 (f'AND({g("ok")}=1,{g("ct")}={T_NZ},{peer_raw}={g("a")})', '对方账户跟账户一样'),
                 (f'AND({g("ok")}=1,OR({g("ct")}={T_FY},{g("ct")}={T_QS}),OR({g("bm")}<1,{g("bm")}>{N_MON}))',
                  '归属月份不对（填 2027-1 这样的月份，要在开账以后）')]
        if HAS_FA:
            chain += [(f'AND({g("ok")}=1,{g("ai")}<0)', '资产编号不在【固定资产】里'),
                      (f'AND({g("ok")}=1,{g("ct")}={T_ZC},{g("ai")}=0,{g("ui")}=0)', '买资产要填资产编号（或供应商）'),
                      (f'AND({tr(g("asset"))}<>"",{g("ct")}<>{T_ZC},{g("ct")}>0)', '注意：填了资产编号，类别却不是资产购置（资产编号不算）')]
        if MULTI:
            chain.append((f'AND({g("ok")}=1,{g("bci")}<=0)', '归属公司不在【基础资料】的公司里'))
        if HAS_PROJ:
            chain += [(f'AND({tr(g("proj"))}<>"",{g("pi")}<0)', '注意：项目不在【' + PJ + '】表里（这笔不算到项目）'),
                      (f'AND({g("pi")}>0,{g("ct")}>0,{g("ct")}<>{T_FY},{g("ct")}<>{T_SK})', '注意：只有费用、收款才按项目算（项目不算）')]
        chain += [(f'AND({tr(g("peer"))}<>"",{g("ct")}>0,{g("ct")}<>{T_NZ})', '注意：填了对方账户，类别却不是内部转账（对方账户不算）'),
                  (f'AND({g("a")}>0,ISNUMBER({g("bal")}),N({g("bal")})<-0.005,INDEX(账户类型码,MAX(1,{g("a")}))<>6)',
                   '注意：记到这一行余额是负数（查一下有没有漏记收入）')]
        auto(ws, r, C['tip'], codechain(chain))
        helper(ws, r, C['err'], '=' + red_of(g('tip')), INT)
    dv(ws, '=L_账户', f'{C["acc"]}{t.r0}:{C["acc"]}{t.r1}')
    dv(ws, '=L_账户', f'{C["peer"]}{t.r0}:{C["peer"]}{t.r1}')
    dv(ws, '=L_类别', f'{C["cat"]}{t.r0}:{C["cat"]}{t.r1}', stop=False)
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    if MULTI:
        dv(ws, '=L_公司', f'{C["bco"]}{t.r0}:{C["bco"]}{t.r1}')
    if HAS_FA:
        dv(ws, '=L_资产', f'{C["asset"]}{t.r0}:{C["asset"]}{t.r1}', stop=False)
    if HAS_PROJ:
        dv(ws, '=L_项目', f'{C["proj"]}{t.r0}:{C["proj"]}{t.r1}', stop=False)
    finish(ws, t)
    print_to_last(ws, t, ['date', 'acc'])


# ===================================================================== 费用登记
def build_fy(ws):
    t = FY_T
    C = t.c
    inputs = ['date', 'unit', 'cat', 'amt', 'no', 'memo'] + (['co'] if MULTI else []) + (['proj'] if HAS_PROJ else [])
    list_sheet(t, ws, f'{IND_NAME} · 费用登记（发生了还没付的费用；一次付几个月的可以分摊）', guide.FY_NOTE(),
               dict(date=12, co=11, unit=16, cat=14, proj=12, amt=13, bmon=11, n=9, no=12, memo=28, tip=30),
               inputs, 'B4', TAB_GREEN, note_h=64, fmts=dict(date=DATE, amt=MONEY, no=TEXT))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('date'))
        f['mi'] = f'=IF({g("du")}<开账日,0,{mon(g("du"))})'
        f['ui'] = '=' + vidx(g('unit'), '单位', '单位有效')
        f['ci'] = '=' + vidx(g('cat'), '类别', '类别有效')
        f['ct'] = f'=IF({g("ci")}>0,INDEX(类别类型码,{g("ci")}),0)'
        f['bm'] = f'=IF(ISNUMBER({g("bmon")}),{mon(g("bmon"))},IF({tr(g("bmon"))}="",{g("mi")},-1))'
        f['nu'] = f'=IF(ISNUMBER({g("n")}),INT({g("n")}),IF({tr(g("n"))}="",1,0))'
        f['em'] = f'={g("bm")}+{g("nu")}-1'
        f['amtu'] = f'=IF(ISNUMBER({g("amt")}),{g("amt")},0)'
        f['monthly'] = f'=IF({g("nu")}>0,{g("amtu")}/{g("nu")},0)'
        f['bci'] = ('=' + vidx(g('co'), '公司', '公司有效')) if MULTI else '=1'
        ok = [f'{g("mi")}>=1', f'{g("mi")}<={N_MON}', f'{g("ui")}>0', f'OR({g("ct")}={T_FY},{g("ct")}={T_QS})', f'ISNUMBER({g("amt")})',
              f'{g("bm")}>=1', f'{g("bm")}<={N_MON}', f'{g("nu")}>=1', f'{g("bci")}>0']
        if HAS_PROJ:
            from e_proj import proj_of
            f['pi'] = '=' + proj_of(g('proj'))
            ok += [f'{g("pi")}>=0', f'OR({g("pi")}=0,{g("ct")}<>{T_FY},{g("nu")}=1)']
        f['ok'] = f'=IF(AND({",".join(ok)}),1,0)'
        put(ws, t, r, f, fmts=dict(monthly=MONEY))
        calc_cell(ws, r, C['bmon'], f'=IF({g("du")}=0,"",DATE(YEAR({g("du")}),MONTH({g("du")}),1))', MONTH_CN)
        calc_cell(ws, r, C['n'], f'=IF({g("du")}=0,"",1)', GEN)
        if MULTI:
            calc_cell(ws, r, C['co'], f'=IF({g("du")}=0,"",INDEX(公司,1)&"")', GEN)
        chain = datechk(g('date'), g('du'), missing=None, before='（开账以前的，不算）')
        chain[1:1] = [(f'AND({g("du")}=0,COUNTA({g("unit")},{g("cat")},{g("amt")})>0)', '没填日期')]
        chain += [(f'AND({g("du")}>0,{tr(g("unit"))}="")', '没填往来单位（欠谁的）'),
                  (f'{g("ui")}<0', '往来单位不在【往来单位】表里'),
                  (f'AND({g("du")}>0,{tr(g("cat"))}="")', '没选收支类别'),
                  (f'{g("ci")}<0', '收支类别不在【基础资料】里'),
                  (f'AND({g("ci")}>0,{g("ct")}<>{T_FY},{g("ct")}<>{T_QS})', '这里只记费用、其他收入类的类别'),
                  (f'AND({g("du")}>0,NOT(ISNUMBER({g("amt")})))', '金额要填数字'),
                  (f'OR({g("bm")}<0,AND({g("du")}>0,OR({g("bm")}<1,{g("bm")}>{N_MON})))', '归属月份不对（填 2027-1 这样的月份，要在开账以后）'),
                  (f'AND({g("du")}>0,{g("nu")}<1)', '摊销月数填 1 以上的整数')]
        if MULTI:
            chain.append((f'AND({g("du")}>0,{g("bci")}<=0)', '公司不在【基础资料】的公司里'))
        if HAS_PROJ:
            chain += [(f'{g("pi")}<0', '项目不在【' + PJ + '】表里'),
                      (f'AND({g("pi")}>0,{g("ct")}={T_FY},{g("nu")}<>1)', '记到项目的不能分摊（摊销月数空着或填 1）'),
                      (f'AND({g("pi")}>0,{g("ct")}={T_QS})', '注意：其他收入不按项目算（项目不算）')]
        chain.append((f'AND({g("du")}>0,{g("em")}>{N_MON})', '注意：摊销到这套账以后的月份（以后的不算）'))
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, '=L_类别', f'{C["cat"]}{t.r0}:{C["cat"]}{t.r1}', stop=False)
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    if MULTI:
        dv(ws, '=L_公司', f'{C["co"]}{t.r0}:{C["co"]}{t.r1}')
    if HAS_PROJ:
        dv(ws, '=L_项目', f'{C["proj"]}{t.r0}:{C["proj"]}{t.r1}', stop=False)
    finish(ws, t)
    print_to_last(ws, t, ['date'])


# ===================================================================== 往来调整
def build_tz(ws):
    t = TZ_T
    C = t.c
    inputs = ['date', 'unit', 'type', 'amt', 'no', 'memo'] + (['co'] if MULTI else [])
    list_sheet(t, ws, f'{IND_NAME} · 往来调整（不经过账户的：抹零、折让、坏账、返利）', guide.TZ_NOTE(),
               dict(date=12, co=11, unit=16, type=14, amt=13, no=12, memo=30, tip=30),
               inputs, 'B4', TAB_GREEN, note_h=64, fmts=dict(date=DATE, amt=MONEY, no=TEXT))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('date'))
        f['mi'] = f'=IF({g("du")}<开账日,0,{mon(g("du"))})'
        f['ui'] = '=' + vidx(g('unit'), '单位', '单位有效')
        f['tc'] = '=' + code_of(g('type'), TZ_TYPES)
        f['amtu'] = f'=IF(ISNUMBER({g("amt")}),{g("amt")},0)'
        f['bci'] = ('=' + vidx(g('co'), '公司', '公司有效')) if MULTI else '=1'
        f['ok'] = (f'=IF(AND({g("mi")}>=1,{g("mi")}<={N_MON},{g("ui")}>0,{g("tc")}>0,ISNUMBER({g("amt")}),{g("bci")}>0),1,0)')
        put(ws, t, r, f)
        if MULTI:
            calc_cell(ws, r, C['co'], f'=IF({g("du")}=0,"",INDEX(公司,1)&"")', GEN)
        chain = datechk(g('date'), g('du'), before='（开账以前的，不算）')
        chain[1:1] = [(f'AND({g("du")}=0,COUNTA({g("unit")},{g("type")},{g("amt")})>0)', '没填日期')]
        chain += [(f'AND({g("du")}>0,{tr(g("unit"))}="")', '没填往来单位'),
                  (f'{g("ui")}<0', '往来单位不在【往来单位】表里'),
                  (f'AND({g("du")}>0,{g("tc")}<=0)', '类型只选 ' + '、'.join(TZ_TYPES)),
                  (f'AND({g("du")}>0,NOT(ISNUMBER({g("amt")})))', '金额要填数字（正数）')]
        if MULTI:
            chain.append((f'AND({g("du")}>0,{g("bci")}<=0)', '公司不在【基础资料】的公司里'))
        chain.append((f'AND(ISNUMBER({g("amt")}),N({g("amt")})<0)', '注意：金额是负数（反方向调）'))
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, ','.join(TZ_TYPES), f'{C["type"]}{t.r0}:{C["type"]}{t.r1}')
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    if MULTI:
        dv(ws, '=L_公司', f'{C["co"]}{t.r0}:{C["co"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['date'])


# ===================================================================== 发票登记
def build_fp(ws):
    t = FP_T
    C = t.c
    inputs = ['date', 'dir', 'unit', 'no', 'kind', 'amt', 'tax', 'ref', 'note'] + (['co'] if MULTI else [])
    list_sheet(t, ws, f'{IND_NAME} · 发票登记（开出去的、收到的）', guide.FP_NOTE(),
               dict(date=12, dir=7, co=11, unit=18, no=22, kind=10, amt=13, tax=12, tot=13, ref=14, note=16, tip=30),
               inputs, 'C4', TAB_ORANGE, note_h=64, fmts=dict(date=DATE, amt=MONEY, tax=MONEY, no=TEXT, ref=TEXT))
    NK = C['nk']
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('date'))
        f['mi'] = f'=IF({g("du")}<开账日,0,{mon(g("du"))})'
        f['di'] = '=' + code_of(g('dir'), FP_DIRS)
        f['ui'] = '=' + vidx(g('unit'), '单位', '单位有效')
        f['totu'] = f'=IF(ISNUMBER({g("tot")}),{g("tot")},0)'
        f['bci'] = ('=' + vidx(g('co'), '公司', '公司有效')) if MULTI else '=1'
        f['nk'] = f'=IF({tr(g("no"))}="","",{g("di")}&"#"&TRIM({g("no")}&""))'
        dup = f'AND({g("nk")}<>"",IFERROR(MATCH({g("nk")},${NK}${t.r0}:${NK}${t.r1},0),0)<>{r - t.r0 + 1})'
        f['ok'] = (f'=IF(AND({g("mi")}>=1,{g("mi")}<={N_MON},{g("di")}>0,{g("ui")}>0,ISNUMBER({g("tot")}),{g("bci")}>0,NOT({dup})),1,0)')
        put(ws, t, r, f)
        calc_cell(ws, r, C['tot'], f'=IF(AND({tr(g("amt"))}="",{tr(g("tax"))}=""),"",N({g("amt")})+N({g("tax")}))', MONEY)
        if MULTI:
            calc_cell(ws, r, C['co'], f'=IF({g("du")}=0,"",INDEX(公司,1)&"")', GEN)
        chain = datechk(g('date'), g('du'), before='（开账以前的，不算）')
        chain[1:1] = [(f'AND({g("du")}=0,COUNTA({g("dir")},{g("unit")},{g("no")},{g("amt")},{g("tax")})>0)', '没填开票日期')]
        chain += [(f'AND({g("du")}>0,{g("di")}<=0)', '方向只选 开出（我们开给客户）、收到（供应商开给我们）'),
                  (f'AND({g("du")}>0,{tr(g("unit"))}="")', '没填往来单位'),
                  (f'{g("ui")}<0', '往来单位不在【往来单位】表里'),
                  (f'AND({g("du")}>0,NOT({numok(g("amt"), g("tax"), g("tot"))}))', '金额、税额要填数字'),
                  (dup, '发票号码重复（只算第一张）')]
        if MULTI:
            chain.append((f'AND({g("du")}>0,{g("bci")}<=0)', '公司不在【基础资料】的公司里'))
        chain.append((f'AND({g("du")}>0,{tr(g("no"))}="")', '注意：没填发票号码'))
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, ','.join(FP_DIRS), f'{C["dir"]}{t.r0}:{C["dir"]}{t.r1}')
    dv(ws, ','.join(FP_KINDS), f'{C["kind"]}{t.r0}:{C["kind"]}{t.r1}', stop=False)
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    if MULTI:
        dv(ws, '=L_公司', f'{C["co"]}{t.r0}:{C["co"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['date'])


# ===================================================================== 固定资产
def build_zc(ws):
    t = ZC_T
    C = t.c
    inputs = ['code', 'name', 'cat', 'date', 'cost', 'use', 'unit', 'ddate', 'dprice', 'note'] + (['co'] if MULTI else [])
    list_sheet(t, ws, f'{IND_NAME} · 固定资产（每月自动提折旧）', guide.ZC_NOTE(),
               dict(code=9, name=18, cat=10, co=11, date=12, cost=13, rate=8, months=8, acc0=12, use=8, unit=16, ddate=12, dprice=12,
                    note=16, tip=30),
               inputs, 'C4', TAB_PURPLE, note_h=78, fmts=dict(date=DATE, ddate=DATE, cost=MONEY, dprice=MONEY, code=TEXT))
    cats_months = '0'
    for nm_, mo in reversed(FA_CATS):
        cats_months = f'IF({{c}}="{nm_}",{mo},{cats_months})'
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['first'] = '=' + first_of(C['code'], r, t.r0, t.r1)
        f['du'] = '=' + dval(g('date'))
        f['bm'] = f'=IF({g("du")}=0,0,IF({g("du")}<开账日,0,{mon(g("du"))}))'
        f['costu'] = f'=IF(ISNUMBER({g("cost")}),{g("cost")},0)'
        f['rateu'] = f'=IF({rate_of(g("rate"))}="",0,{rate_of(g("rate"))})'
        f['mu'] = f'=IF(ISNUMBER({g("months")}),MAX(0,INT({g("months")})),0)'
        before = f'(({g("du")}>0)*({g("du")}<开账日))'
        done0 = f'MIN({g("mu")},MAX(0,(YEAR(开账日)-YEAR({g("du")}))*12+MONTH(开账日)-MONTH({g("du")})-1))'
        f['a0'] = f'=IF({before}=1,N({g("acc0")}),0)'
        f['sm'] = f'=IF({before}=1,1,{g("bm")}+1)'
        f['rem'] = f'=IF({before}=1,MAX(0,{g("mu")}-{done0}),{g("mu")})'
        f['monthly'] = f'=IF({g("rem")}>0,MAX(0,{g("costu")}*(1-{g("rateu")})-{g("a0")})/{g("rem")},0)'
        f['dm'] = f'=IF(ISNUMBER({g("ddate")}),IF(INT({g("ddate")})<开账日,-1,{mon(g("ddate"))}),IF({tr(g("ddate"))}="",0,-1))'
        f['em'] = f'=IF({g("rem")}<=0,0,IF({g("dm")}>0,MIN({g("sm")}+{g("rem")}-1,{g("dm")}),{g("sm")}+{g("rem")}-1))'
        f['dpu'] = f'=IF(ISNUMBER({g("dprice")}),{g("dprice")},0)'
        f['ddu'] = '=' + dval(g('ddate'))
        f['use_i'] = f'=IF({tr(g("use"))}="",2,{code_of(g("use"), FA_USE)})'
        f['ui'] = '=' + vidx(g('unit'), '单位', '单位有效')
        f['bci'] = ('=' + vidx(g('co'), '公司', '公司有效')) if MULTI else '=1'
        ok = [f'{g("first")}=1', f'{g("du")}>0', f'{g("costu")}>0', f'{g("mu")}>=1', f'{g("use_i")}>0', f'{g("ui")}>=0', f'{g("bci")}>0',
              f'{g("bm")}<={N_MON}', f'{g("dm")}>=0', f'OR({g("dm")}=0,{g("dm")}>={g("bm")})', f'{numok(g("dprice"), g("acc0"))}',
              f'{rate_of(g("rate"))}<>""', f'N({g("rateu")})<1']
        f['ok'] = f'=IF(AND({",".join(ok)}),1,0)'
        put(ws, t, r, f, fmts=dict(monthly=MONEY, costu=MONEY, a0=MONEY, dpu=MONEY, rateu='0.00%'))
        calc_cell(ws, r, C['rate'], f'=IF({tr(g("code"))}="","",0.05)', '0%')
        calc_cell(ws, r, C['months'], f'=IF({tr(g("code"))}="","",{cats_months.format(c=tr(g("cat")))})', GEN)
        calc_cell(ws, r, C['acc0'], (f'=IF({tr(g("code"))}="","",IF({before}=1,ROUND({g("costu")}*(1-{g("rateu")})/MAX(1,{g("mu")})*'
                                     f'{done0},2),0))'), MONEY)
        if MULTI:
            calc_cell(ws, r, C['co'], f'=IF({tr(g("code"))}="","",INDEX(公司,1)&"")', GEN)
        chain = [(f'AND({tr(g("code"))}="",COUNTA({g("name")},{g("date")},{g("cost")},{g("ddate")},{g("dprice")})>0)', '没填编号（资金台帐付钱时填这个编号）'),
                 (f'AND({tr(g("code"))}<>"",{g("first")}=0)', '编号重复（只认第一个）'),
                 (f'AND({tr(g("code"))}<>"",{g("du")}=0)', '购置日期要填日期'),
                 (f'AND({tr(g("code"))}<>"",{g("costu")}<=0)', '原值要填正数'),
                 (f'AND({tr(g("code"))}<>"",OR({rate_of(g("rate"))}="",N({g("rateu")})>=1))', '残值率填 5% 这样'),
                 (f'AND({tr(g("code"))}<>"",{g("mu")}<1)', '折旧月数填 1 以上的整数'),
                 (f'{g("use_i")}<0', '用途只选 ' + '、'.join(FA_USE)),
                 (f'{g("ui")}<0', '供应商不在【往来单位】表里'),
                 (f'{g("bm")}>{N_MON}', MON_MSG),
                 (f'{g("dm")}<0', '处置日期不对（要填开账以后的日期）'),
                 (f'AND({g("dm")}>0,{g("dm")}<{g("bm")})', '处置日期早于购置日期'),
                 (f'NOT({numok(g("dprice"), g("acc0"))})', '处置价款、开账前已提要填数字')]
        if MULTI:
            chain.append((f'AND({tr(g("code"))}<>"",{g("bci")}<=0)', '公司不在【基础资料】的公司里'))
        chain += [(f'AND({g("bm")}>0,N({g("acc0")})<>0)', '注意：开账以后买的，开账前已提不算'),
                  (f'AND({tr(g("code"))}<>"",{tr(g("cat"))}<>"",{cats_months.format(c=tr(g("cat")))}=0)',
                   '注意：类别不在下拉里（折旧月数要自己填）')]
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, ','.join(n_ for n_, _ in FA_CATS), f'{C["cat"]}{t.r0}:{C["cat"]}{t.r1}', stop=False)
    dv(ws, ','.join(FA_USE), f'{C["use"]}{t.r0}:{C["use"]}{t.r1}')
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    if MULTI:
        dv(ws, '=L_公司', f'{C["co"]}{t.r0}:{C["co"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['code'])


# ===================================================================== 期初余额
def build_qc(ws):
    t = QC_T
    C = t.c
    list_sheet(t, ws, f'{IND_NAME} · 期初余额（开账那天的其他余额）', guide.QC_NOTE(),
               dict(item=22, unit=16, amt=14, note=30, tip=30), ['item', 'unit', 'amt', 'note'], 'B4', TAB_GRAY, note_h=78,
               fmts=dict(amt=MONEY))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['it'] = '=' + code_of(g('item'), QC_ITEMS)
        f['ui'] = '=' + vidx(g('unit'), '单位', '单位有效')
        f['amtu'] = f'=IF(ISNUMBER({g("amt")}),{g("amt")},0)'
        f['ok'] = f'=IF(AND({g("it")}>0,{g("ui")}>=0,ISNUMBER({g("amt")})),1,0)'
        put(ws, t, r, f)
        chain = [(f'AND({tr(g("item"))}="",COUNTA({g("unit")},{g("amt")})>0)', '没选项目'),
                 (f'{g("it")}<0', '项目只选下拉里的'),
                 (f'{g("ui")}<0', '往来单位不在【往来单位】表里'),
                 (f'AND({g("it")}>0,NOT(ISNUMBER({g("amt")})))', '金额要填数字'),
                 (f'AND(OR({g("it")}=1,{g("it")}=2),{g("ui")}=0)', '注意：借款最好填往来单位（借款汇总按单位列）')]
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, ','.join(QC_ITEMS), f'{C["item"]}{t.r0}:{C["item"]}{t.r1}')
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    finish(ws, t)
    print_to_last(ws, t, ['item'])
