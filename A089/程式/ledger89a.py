"""列表 (local copies of the entry book's lists + the 首页 selectors) and 价格底稿 (价格调整 rows) of the A089 report book (第三版).
Lookups by name always go against these local copies (MATCH against a range of another workbook misbehaves in LibreOffice).
第三版: the 结算方式 table (客户登记 K..O), 商业登记 her columns (rates typed as 2% / 0.02 / 2, thresholds typed as text such as
“≥225元<450元” or “资质2元一本” are read as numbers), 事业部 = the names in 人员登记 C (no list of its own any more), and 往来单位 = the
names in 采购录入 供应商、商品登记 供应商、资金录入 对象、期初余额 对象、往来调整 对象 (and the 全称 of a 厂家直发 商业) that are not a
客户、商业 or 人员 (her book has no 往来单位 table: suppliers, lenders, shareholders… are known by the names she types)."""
from rbase89 import *


def first_flag(name_cell, lst, i):
    return f'=IF({name_cell}="",0,IF(IFERROR(MATCH({esc(name_cell)},{lst},0),0)={i},1,0))'


def person_idx(x):
    """人员 by 姓名, else by 编号 (x already trimmed)"""
    return f'IF({x}="",0,IFERROR(MATCH({esc(x)},ry_name,0),IFERROR(MATCH({esc(x)},ry_code,0),0)))'


def nk(x):
    """a free-typed name (supplier, lender…) as a key: trimmed, （）→ ()"""
    return f'SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"（","("),"）",")")'


def numtxt(x):
    """a number, or the first number in a text like “≥225元<450元”, “资质2元一本”, “<225元” (0 when there is none)"""
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x}&"","资质",""),"≥",""),">=",""),"<",""),"＜",""),"元",REPT(" ",60))'
    return f'IF(ISNUMBER({x}),{x},IFERROR(--TRIM(LEFT({s},60)),0))'


# the sources of the 往来单位 names (sheet, column key map, first row, rows)
WL_SRC = [(GJ, GJc['sup'], GJ_R0, N_GJ), (SP, SPc['sup'], SP_R0, N_SP), (ZJ, ZJc['obj'], ZJ_R0, N_ZJ), (QY, QYc['obj'], QY_R0, N_QY),
          (TZ, TZc['obj'], TZ_R0, N_TZ), (SY, SYc['full'], SY_R0, N_SY)]
N_WS = sum(n for *_x, n in WL_SRC)


def build_lb(ws, r):
    ws['A1'] = '列表（隐藏）：录入本各张基础表的本地副本、首页的选择'
    ws['A1'].font = F_SECTION
    S = lambda k: r.e(JC, 'B', SET[k])
    c0 = 4
    # ---------------------------------------------------------------- 账户
    table(ws, 'acc', ['name', 'open', 'first'], N_ACC, lambda i, rr, c: {
        'name': f'={tr(r.e(JC, ACCc["name"], JR0 + i - 1))}',
        'open': f'=N({r.e(JC, ACCc["open"], JR0 + i - 1)})',
        'first': first_flag(c('name'), 'acc_name', i)}, text_keys=('name',), c0=c0)
    c0 += 4
    # ---------------------------------------------------------------- 收支类别
    table(ws, 'cat', ['name', 'ct', 'pli', 'first'], N_CAT, lambda i, rr, c: {
        'name': f'={tr(r.e(JC, CATc["name"], JR0 + i - 1))}',
        'ct': f'={code_of(tr(r.e(JC, CATc["type"], JR0 + i - 1)), CAT_TYPES)}',
        'pli': f'={code_of(tr(r.e(JC, CATc["item"], JR0 + i - 1)), PL_ITEMS)}',
        'first': first_flag(c('name'), 'cat_name', i)}, text_keys=('name',), c0=c0)
    c0 += 5
    # ---------------------------------------------------------------- 结算方式 (客户登记 K..O)
    def js_row(i, rr, c):
        e = lambda k: r.e(KH, JSc[k], JS_R0 + i - 1)
        return {'name': f'={tr(e("name"))}', 'who': f'=IF({tr(e("who"))}="商业",2,IF({tr(e("who"))}="业务员",3,1))',
                'gkr': f'=IF({tr(e("gkr"))}="当月发",2,IF({tr(e("gkr"))}="不发",3,1))',
                'days': f'=IF(ISNUMBER({e("days")}),{e("days")},0)', 'first': first_flag(c('name'), 'js_name', i)}
    table(ws, 'js', ['name', 'who', 'gkr', 'days', 'first'], N_JS, js_row, text_keys=('name',), c0=c0)
    c0 += 6
    # ---------------------------------------------------------------- 往来单位: the names typed in the entry book that are not 客户／商业／人员
    def wn_row(i, rr, c):
        k = i
        for sh_, col_, r0, n in WL_SRC:
            if k <= n:
                break
            k -= n
        cell_ = r.e(sh_, col_, r0 + k - 1)
        if sh_ == SY:          # the 全称 of a 厂家直发 商业 = its supplier
            raw = f'IF({tr(r.e(SY, SYc["type"], r0 + k - 1))}="厂家直发",{cell_},"")'
        elif sh_ == QY:        # 期初余额“应付高开提成” may name a 事业部 (人员登记 C): that is not a 往来单位
            raw = (f'IF(AND({tr(r.e(QY, QYc["item"], r0 + k - 1))}="应付高开提成",ISNUMBER(MATCH({esc(tr(cell_))},dept_name,0))),"",'
                   f'{cell_})')
        else:
            raw = cell_
        f = {'n': f'={nk(raw)}'}
        known = (f'OR(ISNUMBER(MATCH({esc(tr(raw))},kh_name,0)),ISNUMBER(MATCH({esc(tr(raw))},sy_name,0)),'
                 f'ISNUMBER(MATCH({esc(tr(raw))},ry_name,0)))')
        f['new'] = f'=IF({c("n")}="",0,IF({known},0,IF(MATCH({esc(c("n"))},wn_n,0)={i},1,0)))'
        f['cum'] = f'={c("new")}' if i == 1 else f'={c("new")}+{c("cum").replace(str(rr), str(rr - 1))}'
        return f
    # (kh/sy/ry names are defined below; the formulas only refer to them by name)
    table(ws, 'wn', ['n', 'new', 'cum'], N_WS, wn_row, text_keys=('n',), c0=c0)
    c0 += 4
    table(ws, 'wl', ['name', 'first'], N_WL, lambda i, rr, c: {
        'name': f'=IFERROR(INDEX(wn_n,MATCH({i},wn_cum,0)),"")',
        'first': f'=IF({c("name")}="",0,1)'}, text_keys=('name',), c0=c0)
    c0 += 3
    # ---------------------------------------------------------------- 商业
    sy = ['name', 'full', 'type', 'sup', 'region', 'r1', 'b1', 'r2', 'r3a', 't3', 'r3b', 'paper', 's_noinv', 's_inv', 's_exp',
          'e_hi', 'e_mid', 'e_half', 'b3', 'first']
    def sy_row(i, rr, c):
        e = lambda k: r.e(SY, SYc[k], SY_R0 + i - 1)
        return {
            'name': f'={tr(e("name"))}', 'full': f'={tr(e("full"))}', 'type': f'={code_of(tr(e("type")), SY_TYPES)}',
            'sup': f'=IF({c("type")}={ST["厂家直发"]},IF({c("full")}="",0,IFERROR(MATCH({esc(nk(c("full")))},wl_name,0),0)),0)',
            'region': f'={tr(e("region"))}',
            'r1': f'={pct(e("r1"))}',
            'b1': f'=IF(ISNUMBER(SEARCH("提款",{e("b1")}&"")),3,IF(ISNUMBER(SEARCH("进货",{e("b1")}&"")),2,1))',
            'r2': f'={pct(e("r2"))}', 'r3a': f'={pct(e("r3a"))}',
            't3': f'=IF(ISNUMBER({e("t3")}),{e("t3")},0)', 'r3b': f'={pct(e("r3b"))}',
            'paper': f'={numtxt(e("paper"))}', 's_noinv': f'={pct(e("s_noinv"))}', 's_inv': f'={pct(e("s_inv"))}',
            # 快递: thresholds filled = by the bill's 底价 (≥ 公司承担 / ≥ 各担 / below: 业务员); none = the company pays it all
            's_exp': f'=IF({numtxt(e("e_hi"))}>0,1,3)',
            'e_hi': f'={numtxt(e("e_hi"))}', 'e_mid': f'={numtxt(e("e_mid"))}', 'e_half': f'={pct(e("e_half"))}',
            'b3': f'=IF(ISNUMBER(SEARCH("底价",{e("b3")}&"")),2,1)',
            'first': first_flag(c('name'), 'sy_name', i)}
    table(ws, 'sy', sy, N_SY, sy_row, text_keys=('name', 'full', 'region'), c0=c0)
    c0 += len(sy) + 1
    # ---------------------------------------------------------------- 商品
    sp = ['name', 'spec', 'unit', 'sup_t', 'sup', 'maker', 'cost', 'dj', 'gh', 'retail', 'first']
    def sp_row(i, rr, c):
        e = lambda k: r.e(SP, SPc[k], SP_R0 + i - 1)
        return {
            'name': f'={tr(e("name"))}', 'spec': f'={tr(e("spec"))}', 'unit': f'={tr(e("unit"))}',
            'sup_t': f'={tr(e("sup"))}', 'sup': f'=IF({c("sup_t")}="",0,IFERROR(MATCH({esc(nk(c("sup_t")))},wl_name,0),0))',
            'maker': f'={tr(e("maker"))}',
            'cost': f'=N({e("cost")})', 'dj': f'=N({e("dj")})', 'gh': f'=N({e("gh")})', 'retail': f'=N({e("retail")})',
            'first': first_flag(c('name'), 'sp_name', i)}
    table(ws, 'sp', sp, N_SP, sp_row, text_keys=('name', 'spec', 'unit', 'sup_t', 'maker'), c0=c0)
    c0 += len(sp) + 1
    # ---------------------------------------------------------------- 人员 (+ 事业部 = the distinct names in its column C)
    ry = ['name', 'code', 'dept_t', 'dfirst', 'dcum', 'dept', 'rtype', 'rule', 'first']
    def ry_row(i, rr, c):
        e = lambda k: r.e(RY, RYc[k], RY_R0 + i - 1)
        prev = lambda k: f'{c(k).replace(str(rr), str(rr - 1))}'
        return {
            'name': f'={tr(e("name"))}', 'code': f'={tr(e("code"))}', 'dept_t': f'={tr(e("dept"))}',
            'dfirst': f'=IF({c("dept_t")}="",0,IF(MATCH({esc(c("dept_t"))},ry_dept_t,0)={i},1,0))',
            'dcum': f'={c("dfirst")}' if i == 1 else f'={c("dfirst")}+{prev("dcum")}',
            'dept': f'=IF({c("dept_t")}="",0,IFERROR(MATCH({esc(c("dept_t"))},dept_name,0),0))',
            'rtype': f'={code_of(tr(e("rtype")), RY_TYPES)}', 'rule': f'={tr(e("rule"))}',
            'first': first_flag(c('name'), 'ry_name', i)}
    table(ws, 'ry', ry, N_RY, ry_row, text_keys=('name', 'code', 'dept_t', 'rule'), c0=c0)
    c0 += len(ry) + 1
    table(ws, 'dept', ['name', 'first'], N_RY, lambda i, rr, c: {
        'name': f'=IFERROR(INDEX(ry_dept_t,MATCH({i},ry_dcum,0)),"")', 'first': f'=IF({c("name")}="",0,1)'},
        text_keys=('name',), c0=c0)
    c0 += 3
    # ---------------------------------------------------------------- 客户
    kh = ['name', 'region', 'sp_t', 'sp', 'biz_t', 'biz', 'settle_t', 'js', 'days', 'ktype', 'first']
    def kh_row(i, rr, c):
        e = lambda k: r.e(KH, KHc[k], KH_R0 + i - 1)
        return {
            'name': f'={tr(e("name"))}', 'region': f'={tr(e("region"))}',
            'sp_t': f'={tr(e("sp"))}', 'sp': f'={person_idx(c("sp_t"))}',
            'biz_t': f'={tr(e("biz"))}', 'biz': f'={idx(c("biz_t"), "sy_name")}',
            'settle_t': f'={tr(e("settle"))}', 'js': f'={idx(c("settle_t"), "js_name")}',
            'days': f'=IF(ISNUMBER({e("days")}),{e("days")},IF({c("js")}>0,INDEX(js_days,{c("js")}),0))',
            'ktype': f'={tr(e("ktype"))}',
            'first': first_flag(c('name'), 'kh_name', i)}
    table(ws, 'kh', kh, N_KH, kh_row, text_keys=('name', 'region', 'sp_t', 'biz_t', 'settle_t', 'ktype'), c0=c0)
    # ---------------------------------------------------------------- settings and 首页 selectors (A:B)
    h = f"'{HOME}'!"
    items = [
        ('公司名', f'=IF({tr(S("name"))}="","{CO}",{tr(S("name"))})', None),
        ('报_开账日', f'=IF(ISNUMBER({S("open")}),INT({S("open")}),DATE(2026,1,1))', DATE),
        ('报_开账有', f'=IF(ISNUMBER({S("open")}),1,0)', '0'),
        ('报_开账前', '=报_开账日-1', DATE),
        ('报_开账mi', f'={mi("报_开账日")}', '0'),
        ('报_最后日', f'=MAX(报_开账日,xd_d,gd_d,zd_d)', DATE),
        ('报_xdk', '=MAX(xd_k)', '0'),          # last month (from 开账) with a 销售 row: later months skip their sums
        ('报_gdk', '=MAX(gd_k,gd_ik)', '0'),
        ('报_截止日', f'=IF(ISNUMBER({S("asof")}),INT({S("asof")}),报_最后日)', DATE),
        ('选年', f"=IF(AND(ISNUMBER({h}$B$4),{h}$B$4>=2000,{h}$B$4<=2100),INT({h}$B$4),YEAR(报_截止日))", '0'),
        ('选月', f"=IF(AND(ISNUMBER({h}$D$4),{h}$D$4>=1,{h}$D$4<=12),INT({h}$D$4),IF(选年=YEAR(报_截止日),MONTH(报_截止日),12))", '0'),
        ('选mi', '=选年*12+选月', '0'),
        ('选k', '=选mi-报_开账mi', '0'),
        ('月末日', '=DATE(选年,选月+1,0)', DATE),
        ('月初前', '=DATE(选年,选月,0)', DATE),
        ('年初前', '=DATE(选年,1,0)', DATE),
        ('年初点', '=MAX(年初前,报_开账前)', DATE),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('区间止', f"=IF(ISNUMBER({h}$H$4),INT({h}$H$4),报_截止日)", DATE),
        ('区间起', f"=MAX(报_开账日,IF(ISNUMBER({h}$F$4),INT({h}$F$4),DATE(YEAR(区间止),1,1)))", DATE),
        ('区间前', '=区间起-1', DATE),
        ('区间', '=TEXT(区间起,"yyyy-mm-dd")&" 至 "&TEXT(区间止,"yyyy-mm-dd")', None),
    ]
    # drop-down lists for the selector cells: each list up to its last name; 对象 = 客户、商业、人员、往来单位 (no blanks, no repeats)
    c0 = CI(NAMES['kh_name'].split('$')[1]) + 12
    for g in ('kh', 'sy', 'ry', 'wl'):
        n = {'kh': N_KH, 'sy': N_SY, 'ry': N_RY, 'wl': N_WL}[g]
        table(ws, f'{g}dv', ['cum'], n, lambda i, rr, c, g=g: {
            'cum': f'=INDEX({g}_first,{i})' if i == 1 else f'={c("cum").replace(str(rr), str(rr - 1))}+INDEX({g}_first,{i})'}, c0=c0)
        c0 += 2
    lastpos = lambda nm_: f'=IFERROR(LOOKUP(2,1/({nm_}<>""),ROW({nm_})-{D0 - 1}),1)'
    for g, lstname in (('ry', 'ry_name'), ('kh', 'kh_name'), ('sy', 'sy_name'), ('dept', 'dept_name'), ('wl', 'wl_name'),
                       ('acc', 'acc_name'), ('sp', 'sp_name')):
        items.append((f'dvn_{g}', lastpos(lstname), '0'))
    items.append(('dvn_n1', '=MAX(0,khdv_cum)', '0'))
    items.append(('dvn_n2', '=dvn_n1+MAX(0,sydv_cum)', '0'))
    items.append(('dvn_n3', '=dvn_n2+MAX(0,rydv_cum)', '0'))
    items.append(('dvn_obj', '=dvn_n3+MAX(0,wldv_cum)', '0'))
    def orow(i, rr, c):
        m = lambda g, k: f'INDEX({g}_name,MATCH({k},{g}dv_cum,0))'
        return {'v': (f'=IF({i}<=dvn_n1,{m("kh", i)},IF({i}<=dvn_n2,{m("sy", f"{i}-dvn_n1")},IF({i}<=dvn_n3,{m("ry", f"{i}-dvn_n2")},'
                      f'IF({i}<=dvn_obj,{m("wl", f"{i}-dvn_n3")},""))))')}
    table(ws, 'dvo', ['v'], N_PARTY, orow, text_keys=('v',), c0=c0)
    hidden_names(ws, items, 'A', 'B')
    widths(ws, {'A': 14, 'B': 14})
    first_cell = lambda nm_: NAMES[nm_].split(':')[0]
    for g, lstname in (('ry', 'ry_name'), ('kh', 'kh_name'), ('sy', 'sy_name'), ('dept', 'dept_name'), ('wl', 'wl_name'),
                       ('acc', 'acc_name'), ('sp', 'sp_name')):
        nm(f'dvl_{g}', f'OFFSET({first_cell(lstname)},0,0,MAX(1,dvn_{g}),1)')
    nm('dvl_obj', f'OFFSET({first_cell("dvo_v")},0,0,MAX(1,dvn_obj),1)')
    # years and months for 首页
    yc = CL(c0 + 2)
    ws.cell(D0 - 1, c0 + 2, 'year')
    ws.cell(D0 - 1, c0 + 3, 'month')
    for k in range(12):
        ws.cell(D0 + k, c0 + 2, 2024 + k)
        ws.cell(D0 + k, c0 + 3, k + 1)
    nm('dvl_year', f"'{ws.title}'!${yc}${D0}:${yc}${D0 + 11}")
    nm('dvl_month', f"'{ws.title}'!${CL(c0 + 3)}${D0}:${CL(c0 + 3)}${D0 + 11}")


def price_at(field, p, d):
    """price (cost / dj / gh) of product p on day d: the latest 价格调整 row with that price filled and 起用日期 ≤ d (two on the same
    day: the lower one, like the entry book's defaults), else 商品登记"""
    k = f'jg_k{field}'
    lo = f'{p}*{SKM}'
    mx = f'_xlfn.MAXIFS({k},{k},">"&{lo},{k},"<="&{lo}+{d})'
    return f'IF({p}<=0,0,IF({mx}>0,LOOKUP(2,1/({k}={mx}),jg_{field}),INDEX(sp_{field},{p})))'


def build_jgd(ws, r):
    def row(i, rr, c):
        e = lambda k: r.e(JG, JGc[k], JG_R0 + i - 1)
        f = {'d': f'=IF(ISNUMBER({e("date")}),INT({e("date")}),0)',
             'pn': f'={tr(e("prod"))}', 'p': f'={idx(c("pn"), "sp_name")}'}
        for fld in ('cost', 'dj', 'gh'):
            f[fld] = f'=N({e(fld)})'
            f[f'k{fld}'] = f'=IF(AND({c("d")}>0,{c("p")}>0,ISNUMBER({e(fld)})),{c("p")}*{SKM}+{c("d")},0)'
        f['has'] = f'=IF(OR({c("pn")}<>"",{e("date")}&""<>"",{e("cost")}&""<>"",{e("dj")}&""<>"",{e("gh")}&""<>""),1,0)'
        f['err'] = (f'=IF({c("has")}=0,0,IF({c("d")}=0,1,IF({c("p")}=0,2,IF(AND({e("cost")}&""="",{e("dj")}&""="",'
                    f'{e("gh")}&""=""),3,0))))')
        return f
    keys = ['d', 'pn', 'p', 'cost', 'kcost', 'dj', 'kdj', 'gh', 'kgh', 'has', 'err']
    table(ws, 'jg', keys, N_JG, row, text_keys=('pn',), title_text='价格底稿（隐藏）：价格调整每一行的价格键＝商品序×1E5＋起用日期')


def obj_pid(x):
    """pid of a typed name x (already trimmed): 客户 → 商业 → 人员 → 往来单位 (0 when blank or not found)"""
    kh, sy, ry = idx(x, 'kh_name'), idx(x, 'sy_name'), person_idx(x)
    wl = f'IF({x}="",0,IFERROR(MATCH({esc(nk(x))},wl_name,0),0))'
    return (f'IF({x}="",0,IF({kh}>0,{PIDM}+{kh},IF({sy}>0,{2 * PIDM}+{sy},IF({ry}>0,{3 * PIDM}+{ry},'
            f'IF({wl}>0,{4 * PIDM}+{wl},0)))))')


def ptype_ok(pid, allowed):
    """the pid's type is one of the allowed 对象 types"""
    return 'OR(' + ','.join(f'INT({pid}/{PIDM})={t}' for t in allowed) + ')'
