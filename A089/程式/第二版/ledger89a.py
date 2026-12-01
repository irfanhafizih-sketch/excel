"""列表 (local copies of the entry book's lists + the 首页 selectors) and 价格底稿 (价格调整 rows) of the A089 report book.
Lookups by name always go against these local copies (MATCH against a range of another workbook misbehaves in LibreOffice)."""
from rbase89 import *


def first_flag(name_cell, lst, i):
    return f'=IF({name_cell}="",0,IF(IFERROR(MATCH({esc(name_cell)},{lst},0),0)={i},1,0))'


def person_idx(x):
    """人员 by 姓名, else by 编号 (x already trimmed)"""
    return f'IF({x}="",0,IFERROR(MATCH({esc(x)},ry_name,0),IFERROR(MATCH({esc(x)},ry_code,0),0)))'


def build_lb(ws, r):
    ws['A1'] = '列表（隐藏）：录入本各张基础表的本地副本、首页的选择'
    ws['A1'].font = F_SECTION
    S = lambda k: r.e(JC, 'B', SET[k])
    c0 = 4
    # ---------------------------------------------------------------- 账户
    acc = ['name', 'type', 'open', 'first']
    C = table(ws, 'acc', acc, N_ACC, lambda i, rr, c: {
        'name': f'={tr(r.e(JC, ACCc["name"], JR0 + i - 1))}',
        'type': f'={code_of(tr(r.e(JC, ACCc["type"], JR0 + i - 1)), ACC_TYPES)}',
        'open': f'=N({r.e(JC, ACCc["open"], JR0 + i - 1)})',
        'first': first_flag(c('name'), 'acc_name', i)}, text_keys=('name',), c0=c0)
    c0 += len(acc) + 1
    # ---------------------------------------------------------------- 收支类别
    cat = ['name', 'ct', 'pli', 'first']
    table(ws, 'cat', cat, N_CAT, lambda i, rr, c: {
        'name': f'={tr(r.e(JC, CATc["name"], JR0 + i - 1))}',
        'ct': f'={code_of(tr(r.e(JC, CATc["type"], JR0 + i - 1)), CAT_TYPES)}',
        'pli': f'={code_of(tr(r.e(JC, CATc["item"], JR0 + i - 1)), PL_ITEMS)}',
        'first': first_flag(c('name'), 'cat_name', i)}, text_keys=('name',), c0=c0)
    c0 += len(cat) + 1
    # ---------------------------------------------------------------- 事业部、区域
    dept = ['name', 'tc', 'first']
    table(ws, 'dept', dept, N_DEPT, lambda i, rr, c: {
        'name': f'={tr(r.e(JC, DEPTc["name"], JR0 + i - 1))}',
        'tc': f'={pct(r.e(JC, DEPTc["tc"], JR0 + i - 1))}',
        'first': first_flag(c('name'), 'dept_name', i)}, text_keys=('name',), c0=c0)
    c0 += len(dept) + 1
    reg = ['name', 'first']
    table(ws, 'reg', reg, N_REG, lambda i, rr, c: {
        'name': f'={tr(r.e(JC, REGc["name"], JR0 + i - 1))}',
        'first': first_flag(c('name'), 'reg_name', i)}, text_keys=('name',), c0=c0)
    c0 += len(reg) + 1
    # ---------------------------------------------------------------- 往来单位 (before 商业／商品: they look suppliers up here)
    wl = ['name', 'wtype', 'first']
    table(ws, 'wl', wl, N_WL, lambda i, rr, c: {
        'name': f'={tr(r.e(WL, WLc["name"], R0 + i - 1))}',
        'wtype': f'={code_of(tr(r.e(WL, WLc["wtype"], R0 + i - 1)), WL_TYPES)}',
        'first': first_flag(c('name'), 'wl_name', i)}, text_keys=('name',), c0=c0)
    c0 += len(wl) + 1
    # ---------------------------------------------------------------- 商业
    sy = ['name', 'full', 'type', 'sup_t', 'sup', 'region', 'reg', 'r1', 'b1', 'r2', 'b3', 'r3a', 't3', 'r3b', 'r4', 'paper',
          's_dj', 's_inv', 's_noinv', 's_exp', 'e_hi', 'e_mid', 'e_half', 'first']
    def sy_row(i, rr, c):
        e = lambda k: r.e(SY, SYc[k], R0 + i - 1)
        return {
            'name': f'={tr(e("name"))}', 'full': f'={tr(e("full"))}',
            'type': f'={code_of(tr(e("type")), SY_TYPES)}',
            'sup_t': f'={tr(e("sup"))}', 'sup': f'={idx(c("sup_t"), "wl_name")}',
            'region': f'={tr(e("region"))}', 'reg': f'={idx(c("region"), "reg_name")}',
            'r1': f'={pct(e("r1"))}', 'b1': f'={code_of(tr(e("b1")), B1_BASES)}', 'r2': f'={pct(e("r2"))}',
            'b3': f'={code_of(tr(e("b3")), B3_BASES)}', 'r3a': f'={pct(e("r3a"))}',
            't3': f'=IF(ISNUMBER({e("t3")}),{e("t3")},{BIG})', 'r3b': f'={pct(e("r3b"))}', 'r4': f'={pct(e("r4"))}',
            'paper': f'=N({e("paper")})', 's_dj': f'={pct(e("s_dj"))}', 's_inv': f'={pct(e("s_inv"))}',
            's_noinv': f'={pct(e("s_noinv"))}', 's_exp': f'={code_of(tr(e("s_exp")), EXP_RULES)}',
            'e_hi': f'=N({e("e_hi")})', 'e_mid': f'=N({e("e_mid")})', 'e_half': f'={pct(e("e_half"))}',
            'first': first_flag(c('name'), 'sy_name', i)}
    table(ws, 'sy', sy, N_SY, sy_row, text_keys=('name', 'full', 'sup_t', 'region'), c0=c0)
    c0 += len(sy) + 1
    # ---------------------------------------------------------------- 商品
    sp = ['name', 'gname', 'spec', 'unit', 'cat', 'sup_t', 'sup', 'cost', 'dj', 'gh', 'tc', 'safe', 'stop', 'first']
    def sp_row(i, rr, c):
        e = lambda k: r.e(SP, SPc[k], R0 + i - 1)
        return {
            'name': f'={tr(e("name"))}', 'gname': f'={tr(e("gname"))}', 'spec': f'={tr(e("spec"))}',
            'unit': f'={tr(e("unit"))}', 'cat': f'={tr(e("cat"))}',
            'sup_t': f'={tr(e("sup"))}', 'sup': f'={idx(c("sup_t"), "wl_name")}',
            'cost': f'=N({e("cost")})', 'dj': f'=N({e("dj")})', 'gh': f'=N({e("gh")})',
            'tc': f'=IF({tr(e("tc"))}="否",0,1)',
            'safe': f'=IF(ISNUMBER({e("safe")}),{e("safe")},报_安全库存)',
            'stop': f'=IF({tr(e("state"))}="停售",1,0)',
            'first': first_flag(c('name'), 'sp_name', i)}
    table(ws, 'sp', sp, N_SP, sp_row, text_keys=('name', 'gname', 'spec', 'unit', 'cat', 'sup_t'), c0=c0)
    c0 += len(sp) + 1
    # ---------------------------------------------------------------- 人员 (before 客户: customers look their 业务员 up here)
    ry = ['name', 'code', 'dept_t', 'dept', 'rtype', 'mode', 'tc', 'stop', 'post', 'base', 'sen', 'ins1', 'ins2', 'ins3', 'ins4',
          'first']
    def ry_row(i, rr, c):
        e = lambda k: r.e(RY, RYc[k], R0 + i - 1)
        return {
            'name': f'={tr(e("name"))}', 'code': f'={tr(e("code"))}',
            'dept_t': f'={tr(e("dept"))}', 'dept': f'={idx(c("dept_t"), "dept_name")}',
            'rtype': f'={code_of(tr(e("rtype")), RY_TYPES)}',
            'mode': f'=IF({tr(e("mode"))}="底价结算",2,1)',
            'tc': f'=IF(ISNUMBER({e("tc")}),{pct(e("tc"))},IF({c("dept")}>0,INDEX(dept_tc,{c("dept")}),0))',
            'stop': f'=IF({tr(e("state"))}="离职",1,0)', 'post': f'={tr(e("post"))}',
            'base': f'=N({e("base")})', 'sen': f'=N({e("sen")})', 'ins1': f'=N({e("ins1")})', 'ins2': f'=N({e("ins2")})',
            'ins3': f'=N({e("ins3")})', 'ins4': f'=N({e("ins4")})',
            'first': first_flag(c('name'), 'ry_name', i)}
    table(ws, 'ry', ry, N_RY, ry_row, text_keys=('name', 'code', 'dept_t', 'post'), c0=c0)
    c0 += len(ry) + 1
    # ---------------------------------------------------------------- 客户
    kh = ['name', 'region', 'reg', 'sp_t', 'sp', 'biz_t', 'biz', 'settle', 'days', 'ktype', 'first']
    def kh_row(i, rr, c):
        e = lambda k: r.e(KH, KHc[k], R0 + i - 1)
        return {
            'name': f'={tr(e("name"))}', 'region': f'={tr(e("region"))}', 'reg': f'={idx(c("region"), "reg_name")}',
            'sp_t': f'={tr(e("sp"))}', 'sp': f'={person_idx(c("sp_t"))}',
            'biz_t': f'={tr(e("biz"))}', 'biz': f'={idx(c("biz_t"), "sy_name")}',
            'settle': f'=IF({tr(e("settle"))}="代收货款",2,1)',
            'days': f'=IF(ISNUMBER({e("days")}),{e("days")},报_账期)',
            'ktype': f'={tr(e("ktype"))}',
            'first': first_flag(c('name'), 'kh_name', i)}
    table(ws, 'kh', kh, N_KH, kh_row, text_keys=('name', 'region', 'sp_t', 'biz_t', 'ktype'), c0=c0)
    # ---------------------------------------------------------------- settings and 首页 selectors (A:B)
    h = f"'{HOME}'!"
    items = [
        ('公司名', f'=IF({tr(S("name"))}="","{CO}",{tr(S("name"))})', None),
        ('报_开账日', f'=IF(ISNUMBER({S("open")}),INT({S("open")}),DATE(2026,1,1))', DATE),
        ('报_开账有', f'=IF(ISNUMBER({S("open")}),1,0)', '0'),
        ('报_开账前', '=报_开账日-1', DATE),
        ('报_开账mi', f'={mi("报_开账日")}', '0'),
        ('报_最后日', f'=MAX(报_开账日,xd_d,gd_d,zd_d)', DATE),
        ('报_xdk', '=MAX(xd_k)', '0'),          # last month (from 开账) with a 销售／期初应收 row: later months skip their sums
        ('报_gdk', '=MAX(gd_k)', '0'),
        ('报_截止日', f'=IF(ISNUMBER({S("asof")}),INT({S("asof")}),报_最后日)', DATE),
        ('报_账期', f'=IF(ISNUMBER({S("days")}),{S("days")},30)', '0'),
        ('报_安全库存', f'=IF(ISNUMBER({S("safe")}),{S("safe")},0)', '0'),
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
        nfirst = NAMES[f'{g}_first']
        n = {'kh': N_KH, 'sy': N_SY, 'ry': N_RY, 'wl': N_WL}[g]
        table(ws, f'{g}dv', ['cum'], n, lambda i, rr, c, g=g: {
            'cum': f'=INDEX({g}_first,{i})' if i == 1 else f'={c("cum").replace(str(rr), str(rr - 1))}+INDEX({g}_first,{i})'}, c0=c0)
        c0 += 2
    lastpos = lambda nm_: f'=IFERROR(LOOKUP(2,1/({nm_}<>""),ROW({nm_})-{D0 - 1}),1)'
    for g, lstname in (('ry', 'ry_name'), ('reg', 'reg_name'), ('kh', 'kh_name'), ('sy', 'sy_name'), ('dept', 'dept_name'),
                       ('wl', 'wl_name'), ('acc', 'acc_name'), ('sp', 'sp_name')):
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
    for g, lstname in (('ry', 'ry_name'), ('reg', 'reg_name'), ('kh', 'kh_name'), ('sy', 'sy_name'), ('dept', 'dept_name'),
                       ('wl', 'wl_name'), ('acc', 'acc_name'), ('sp', 'sp_name')):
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
    day: the lower one, like the 金额 formulas of the entry book), else 商品"""
    k = f'jg_k{field}'
    lo = f'{p}*{SKM}'
    mx = f'_xlfn.MAXIFS({k},{k},">"&{lo},{k},"<="&{lo}+{d})'
    return f'IF({p}<=0,0,IF({mx}>0,LOOKUP(2,1/({k}={mx}),jg_{field}),INDEX(sp_{field},{p})))'


def build_jgd(ws, r):
    def row(i, rr, c):
        e = lambda k: r.e(JG, JGc[k], R0 + i - 1)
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
    kh, sy, ry, wl = idx(x, 'kh_name'), idx(x, 'sy_name'), person_idx(x), idx(x, 'wl_name')
    return (f'IF({x}="",0,IF({kh}>0,{PIDM}+{kh},IF({sy}>0,{2 * PIDM}+{sy},IF({ry}>0,{3 * PIDM}+{ry},'
            f'IF({wl}>0,{4 * PIDM}+{wl},0)))))')


def ptype_ok(pid, allowed):
    """the pid's type is one of the allowed 对象 types"""
    return 'OR(' + ','.join(f'INT({pid}/{PIDM})={t}' for t in allowed) + ')'
