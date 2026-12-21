"""Report book (第四版) hidden sheet 列表: the settings (首页 selections, 开账日, …) and the entry book's lists read by position
(商业, 客户, 人员, 商品 and their 大类, 账户, 收支类别, 价格调整, 商业费用, 实时自动库存 期初, 期初余额). Every entry cell is read with
INDEX(src_<表>_<栏>, 行) — rows inserted in the entry book's lists move the report book's reading with them."""
from rbase89 import *

LB_COL = {}          # list prefix -> first column
SET_LIST = []        # (name, formula, fmt)


def _src_cell(r, sheet, col_, row):
    return f'INDEX({r.src(sheet, col_)},{row})'


def build_lb(ws, r, home):
    """home: the 首页 sheet title (its selector cells B4 / D4 / F4 / H4 / B5)"""
    ws.sheet_state = 'hidden'
    S = lambda k: _src_cell(r, JC, 'B', SET[k])
    H = lambda a: f"'{home}'!${a[0]}${a[1:]}"
    xm_du, xm_ok = 'xm_du', 'xm_ok'
    items = [
        ('报_公司', f'={S("name")}&""', GEN),
        ('报_开账日', f'=IF(ISNUMBER({S("open")}),INT({S("open")}),DATE(2026,1,1))', DATE),
        ('报_开账mi', f'=YEAR(报_开账日)*12+MONTH(报_开账日)', '0'),
        ('报_符号', f'=IF(TRIM({S("sign")}&"")="加",-1,1)', '0'),
        ('报_开账前待转', f'=N({S("kdpre")})', MONEYF),
        ('报_快递词', f'=IF(TRIM({S("kdkw")}&"")="","{KDKW_DEFAULT}",TRIM({S("kdkw")}&""))', GEN),
        ('报_最后日', ('=INT(MAX(报_开账日,IFERROR(_xlfn.MAXIFS(xm_du,xm_ok,1),0),IFERROR(_xlfn.MAXIFS(gm_du,gm_ok,1),0),'
                     'IFERROR(_xlfn.MAXIFS(gm_idu,gm_ok,1),0),IFERROR(_xlfn.MAXIFS(zm_du,zm_ok,1),0)))'), DATE),
        ('报_lastk', '=YEAR(报_最后日)*12+MONTH(报_最后日)-报_开账mi+1', '0'),
        ('选年', f'=IF(ISNUMBER({H("B4")}),INT({H("B4")}),YEAR(报_最后日))', '0'),
        ('选月', (f'=IF(AND(ISNUMBER({H("D4")}),{H("D4")}>=1,{H("D4")}<=12),INT({H("D4")}),'
                  f'IF(选年=YEAR(报_最后日),MONTH(报_最后日),12))'), '0'),
        ('选k', '=选年*12+选月-报_开账mi+1', '0'),
        ('月末日', '=DATE(选年,选月+1,0)', DATE),
        ('月初前', '=DATE(选年,选月,0)', DATE),
        ('年初前', '=DATE(选年,1,0)', DATE),
        ('区间止', f'=IF(ISNUMBER({H("H4")}),INT({H("H4")}),月末日)', DATE),
        ('区间前', f'=IF(ISNUMBER({H("F4")}),INT({H("F4")})-1,年初前)', DATE),
        ('报_期', f'=IF(TRIM({H("B5")}&"")="本年",2,IF(TRIM({H("B5")}&"")="区间",3,1))', '0'),
        ('期lo', '=CHOOSE(报_期,月初前,年初前,区间前)', DATE),
        ('期hi', '=CHOOSE(报_期,月末日,月末日,区间止)', DATE),
        ('期间', ('=CHOOSE(报_期,选年&"年"&选月&"月",选年&"年1～"&选月&"月",TEXT(区间前+1,"yyyy-mm-dd")&" 至 "&'
                 'TEXT(区间止,"yyyy-mm-dd"))'), GEN),
        ('报_年初k', '=选年*12+1-报_开账mi+1', '0'),
    ]
    # how long the entry book's 客户、人员、商品 lists are (录_n* cells of 基础资料): rows below are not looked up
    for k in ('客户', '人员', '商品'):
        items.append((f'报_n{k}', f'=N({_src_cell(r, JC, JC_HV, JR0 + HV_KEYS.index("录_n" + k))})', '0'))
    SET_LIST[:] = items
    head(ws, 1, 'A', '设置', helper=True)
    head(ws, 1, 'B', '值', helper=True)
    hidden_names(ws, items, 'A', 'B', 2)
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 14

    c0 = [4]

    def lst(prefix, keys, n, rowfn, fmts=None):
        C = table(ws, prefix, keys, n, rowfn, fmts=fmts, c0=c0[0])
        LB_COL[prefix] = C
        c0[0] += len(keys) + 1
        return C

    # ---- 商业 (商业登记 rows SY_R0..)
    sy = lambda k, i: _src_cell(r, SY, SYc[k], SY_R0 + i - 1)
    syh = lambda k, i: _src_cell(r, SY, SYH[k], SY_R0 + i - 1)
    b1codes = '{"出库金额","进货金额","提款金额","高开金额"}'

    def sy_row(i, rr, c):
        return {'name': f'={sy("name", i)}&""', 'full': f'={sy("full", i)}&""', 'type': f'=N({syh("st", i)})',
                'insc': f'=N({syh("insc", i)})', 'first': f'=N({syh("first", i)})',
                'r1': f'={pct(sy("r1", i))}', 'b1': (f'=IFERROR(MATCH(LEFT(TRIM({sy("b1", i)}&""),4),{b1codes},0),'
                                                     f'IF(TRIM({sy("b1", i)}&"")="",1,1))'),
                'r2': f'={pct(sy("r2", i))}', 'r3a': f'={pct(sy("r3a", i))}', 't3': f'=N({sy("t3", i)})',
                'r3b': f'={pct(sy("r3b", i))}', 'paper': f'={numtxt_r(sy("paper", i))}',
                'e_hi': f'={numtxt_r(sy("e_hi", i))}', 'e_mid': f'={numtxt_r(sy("e_mid", i))}',
                'e_half': f'={pct(sy("e_half", i), "0.5")}',
                'b3': f'=IF(TRIM({sy("b3", i)}&"")="开票减底价",2,1)'}
    lst('sy', ['name', 'full', 'type', 'insc', 'first', 'r1', 'b1', 'r2', 'r3a', 't3', 'r3b', 'paper', 'e_hi', 'e_mid', 'e_half', 'b3'],
        N_SY, sy_row)

    # ---- 客户 (names only; the entry book's krow is the place)
    gate = lambda n, i, look: f'IF({i}>{n},"",{look})'
    kh = lambda k, i: gate('报_n客户', i, _src_cell(r, KH, KHc[k], KH_R0 + i - 1))

    def kh_row(i, rr, c):
        return {'name': f'={kh("name", i)}&""', 'sp': f'={kh("sp", i)}&""'}
    lst('kh', ['name', 'sp'], N_KH, kh_row)

    # ---- 人员
    ry = lambda k, i: gate('报_n人员', i, _src_cell(r, RY, RYc[k], RY_R0 + i - 1))
    ryh = lambda k, i: gate('报_n人员', i, _src_cell(r, RY, RYH[k], RY_R0 + i - 1))

    def ry_row(i, rr, c):
        # 事业部 (C 列): dk ＝ the first 人员 row (among each name's first row) with the same 事业部, dfirst ＝ that row
        return {'name': f'={ry("name", i)}&""', 'dept': f'={ry("dept", i)}&""', 'rt': f'=N({ryh("rt", i)})',
                'fa': f'=N({ryh("fa", i)})', 'first': f'=N({ryh("first", i)})',
                'dkey': f'=IF(AND({c("first")}=1,TRIM({c("dept")})<>""),TRIM({c("dept")}),"")',
                'dk': f'=IF({c("dkey")}="",0,IFERROR(MATCH({esc(c("dkey"))},ry_dkey,0),0))',
                'dfirst': f'=IF(AND({c("dk")}>0,{c("dk")}={i}),1,0)'}
    lst('ry', ['name', 'dept', 'rt', 'fa', 'first', 'dkey', 'dk', 'dfirst'], N_RY, ry_row)

    # ---- 商品 and 大类 (大类 空着＝自己一类; 赠品计入＝那个大类)
    sp = lambda k, i: gate('报_n商品', i, _src_cell(r, SP, SPc[k], SP_R0 + i - 1))

    def sp_row(i, rr, c):
        return {'name': f'={sp("name", i)}&""', 'cost': f'=N({sp("cost", i)})', 'dj': f'=N({sp("dj", i)})',
                'gh': f'=N({sp("gh", i)})', 'sup': f'={sp("sup", i)}&""',
                'first': f'=IF(TRIM({c("name")})="",0,IF(COUNTIF($#NAME#$2:{c("name")},{esc("TRIM(" + c("name") + ")")})=1,1,0))',
                'ckey': f'=IF({c("first")}=0,"",IF(TRIM({sp("cat", i)}&"")="",TRIM({c("name")}),TRIM({sp("cat", i)}&"")))',
                'cfirst': f'=IF({c("ckey")}="",0,IF(COUNTIF($#CKEY#$2:{c("ckey")},{esc(c("ckey"))})=1,1,0))',
                'cidx': f'=IF({c("cfirst")}=0,0,SUM($#CF#$2:{c("cfirst")}))',
                'grp': f'=IF({c("ckey")}="",0,INDEX($#CI#$2:$#CI#${N_SP + 1},MATCH({esc(c("ckey"))},$#CKEY#$2:$#CKEY#${N_SP + 1},0)))',
                'gtxt': f'=TRIM({sp("gift", i)}&"")',
                'gift': (f'=IF(OR({c("first")}=0,{c("gtxt")}=""),0,IFERROR(INDEX($#CI#$2:$#CI#${N_SP + 1},'
                         f'MATCH({esc(c("gtxt"))},$#CKEY#$2:$#CKEY#${N_SP + 1},0)),0))'),
                'gname': f'=IFERROR(INDEX($#CKEY#$2:$#CKEY#${N_SP + 1},MATCH({i},$#CI#$2:$#CI#${N_SP + 1},0))&"","")'}
    keys = ['name', 'cost', 'dj', 'gh', 'sup', 'first', 'ckey', 'cfirst', 'cidx', 'grp', 'gtxt', 'gift', 'gname']
    C = {k: CL(c0[0] + j) for j, k in enumerate(keys)}
    rep = {'#NAME#': C['name'], '#CKEY#': C['ckey'], '#CF#': C['cfirst'], '#CI#': C['cidx']}

    def sp_row2(i, rr, c):
        f = sp_row(i, rr, c)
        out = {}
        for k, v in f.items():
            for a, b in rep.items():
                v = v.replace(a, b)
            out[k] = v
        return out
    lst('sp', keys, N_SP, sp_row2)
    nm('报_n大类', f"MAX('{LB}'!${C['cidx']}$2:${C['cidx']}${N_SP + 1})")

    # ---- 账户
    def acc_row(i, rr, c):
        return {'name': f'={_src_cell(r, JC, ACCc["name"], JR0 + i - 1)}&""',
                'open': f'=N({_src_cell(r, JC, ACCc["open"], JR0 + i - 1)})'}
    lst('ac', ['name', 'open'], N_ACC, acc_row)

    # ---- 收支类别: 类型码 (old type names read as 高开返点) and 利润表项目码 (blank: by type)
    ct_arr = '{' + ','.join(f'"{t}"' for t in CAT_TYPES + list(OLD_TYPES)) + '}'
    pl_arr = '{' + ','.join(f'"{t}"' for t in PL_ITEMS) + '}'

    def cat_row(i, rr, c):
        t = f'TRIM({_src_cell(r, JC, CATc["type"], JR0 + i - 1)}&"")'
        m = f'IFERROR(MATCH({t},{ct_arr},0),0)'
        it = f'TRIM({_src_cell(r, JC, CATc["item"], JR0 + i - 1)}&"")'
        dflt_ = f'CHOOSE(MAX(1,{c("ct")}),{",".join(str(PL_DEF.get(k + 1, 0)) for k in range(len(CAT_TYPES)))})'
        return {'name': f'={_src_cell(r, JC, CATc["name"], JR0 + i - 1)}&""',
                'ct': f'=IF({m}>{len(CAT_TYPES)},{CT["高开返点"]},{m})',
                'pl': f'=IF({c("ct")}=0,0,IFERROR(MATCH({it},{pl_arr},0),{dflt_}))'}
    lst('ca', ['name', 'ct', 'pl'], N_CAT, cat_row)

    # ---- 结算方式 (客户登记 K..P)
    def js_row(i, rr, c):
        return {'name': f'=TRIM({_src_cell(r, KH, JSc["name"], JS_R0 + i - 1)}&"")',
                'fast': f'=IF(TRIM({_src_cell(r, KH, JSc["fast"], JS_R0 + i - 1)}&"")="是",1,0)'}
    lst('js', ['name', 'fast'], N_JS, js_row)

    # ---- 价格调整: keys 商品×1E5＋日期 per price (the price filled)
    jg = lambda k, i: _src_cell(r, JG, JGc[k], JG_R0 + i - 1)

    def jg_row(i, rr, c):
        pr = 'TRIM(' + jg('prod', i) + '&"")'
        p = f'IFERROR(MATCH({esc(pr)},sp_name,0),0)'
        d = f'IF(ISNUMBER({jg("date", i)}),INT({jg("date", i)}),0)'
        out = {'p': f'={p}', 'd': f'={d}'}
        for k in ('cost', 'dj', 'gh'):
            out[k] = f'=N({jg(k, i)})'
            out['k' + k] = f'=IF(AND({c("p")}>0,{c("d")}>0,ISNUMBER({jg(k, i)})),{c("p")}*100000+{c("d")},0)'
        return out
    lst('jg', ['p', 'd', 'cost', 'kcost', 'dj', 'kdj', 'gh', 'kgh'], N_JG, jg_row)

    # ---- 商业费用 (费用单): key 商业×1000＋月序 (开账那个月＝1)
    fy = lambda k, i: _src_cell(r, FY, FYc[k], FY_R0 + i - 1)

    def fy_row(i, rr, c):
        m0 = month_in(fy('month', i))
        bz = 'TRIM(' + fy('biz', i) + '&"")'
        b = f'IFERROR(MATCH({esc(bz)},sy_name,0),0)'
        out = {'bk': f'=IF(OR({b}=0,{m0}=0),0,{b}*1000+YEAR({m0})*12+MONTH({m0})-报_开账mi+1)'}
        for k in FY_FEES:
            out[k] = f'=N({fy(k, i)})'
        out['has'] = f'=IF(COUNT({",".join(fy(k, i) for k in FY_FEES)})>0,1,0)'
        return out
    lst('fy', ['bk'] + FY_FEES + ['has'], N_FY, fy_row)

    # ---- 实时自动库存 期初数量 (every block row): 商品, qty
    def qk_row(i, rr, c):
        b = (i - 1) // N_KC + 1
        rw = KC_R0 + (i - 1) % N_KC
        C_ = kc_cols(b)
        prod = f'TRIM({_src_cell(r, KC, C_["prod"], rw)}&"")'
        return {'p': f'=IF({prod}="",0,IFERROR(MATCH({esc(prod)},sp_name,0),0))',
                'q': f'=N({_src_cell(r, KC, C_["q0"], rw)})'}
    lst('qk', ['p', 'q'], N_KCB * N_KC, qk_row)
    return ws


def numtxt_r(x):
    """a number, or the first number in a text like “≥225元<450元”, “资质2元一本”, “<225元” (0 when there is none)"""
    s = (f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x}&"","资质",""),"≥",""),">=",""),"<",""),"＜",""),'
         f'"元",REPT(" ",60))')
    return f'IF(ISNUMBER({x}),{x},IFERROR(--TRIM(LEFT({s},60)),0))'


def price_at(field, p, d):
    """the price (cost / dj / gh) of product index p on day d: the 价格调整 row of that product with that price and the latest
    起用日期 on or before d (two on the same day: the lower one), else 商品登记"""
    k = f'jg_k{field}'
    mx = f'_xlfn.MAXIFS({k},{k},">"&({p})*100000,{k},"<="&({p})*100000+{d})'
    hit = f'LOOKUP(2,1/({k}={mx}),jg_{field})'
    return f'IF(OR({p}<=0,{d}<=0),0,IF({mx}>0,{hit},INDEX(sp_{field},{p})))'


def build_qd(ws, r):
    """期初余额 rows: item code, object key, amount, cleared (核销状态 已付清)"""
    ws.sheet_state = 'hidden'
    qy = lambda k, i: _src_cell(r, QY, QYc[k], QY_R0 + i - 1)
    items = '{' + ','.join(f'"{t}"' for t in QY_ITEMS) + '}'

    def row(i, rr, c):
        return {'it': f'=IFERROR(MATCH(TRIM({qy("item", i)}&""),{items},0),0)',
                'obj': f'={nk_r(qy("obj", i))}', 'amt': f'=IF({c("it")}=0,0,N({qy("amt", i)}))',
                'cl': f'=IF(TRIM({qy("st", i)}&"")="已付清",1,0)'}
    table(ws, 'qy', ['it', 'obj', 'amt', 'cl'], N_QY, row)
    return ws


def nk_r(x):
    return f'SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"（","("),"）",")")'
