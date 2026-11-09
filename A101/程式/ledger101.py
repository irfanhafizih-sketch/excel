"""Calculation sheets of the A101 report book.
  动账源 (hidden)   — one slot per 采购入库 / 销售出库 / 库存调整 row (the rows that change the cost: not 调拨), with the sort key the
                      entry book worked out (日期×1E6 + 先后×1E5 + 行: 采购 1, 其他入库 2, 销售 3, 损耗/其他出库 4, 盘点 5) and its rank
  库存流水 (visible) — those movements in rank order; moving weighted average per 商品 (all warehouses together): every row only looks
                      at the rows above it (SUMIFS of the same 商品), so there is no circular reference
  商品底稿 / 仓库底稿 / 资产底稿 / 月度底稿 / 客户底稿 / 供应商底稿 / 对账底稿 (hidden) — per product, product × warehouse, fixed asset,
  利润表 line × period, party, and the statement sort keys."""
from rbase101 import *
from calc101 import accd

LOWER = 0.00005
GEN = "General"


# ===================================================================================== 动账源
DY_COLS = [('src', '来源'), ('srow', '行序'), ('act', '有效'), ('key', '排序键'), ('rank', '顺序'), ('date', '日期'), ('kk', '商品序'),
           ('wh', '仓库序'), ('pi', '单位序'), ('tc', '类型'), ('dq0', '数量'), ('inv', '金额'), ('byavg', '按均价'), ('cost', '销售成本')]
DYc = cols_of(DY_COLS)


def build_dy(ws, r):
    C = DYc
    ws['A1'] = ('动账源（隐藏）：采购入库、销售出库、库存调整每一行一个动作（调拨不影响成本，不在这里）；排序键是录入本算的'
                '（日期、同一天先采购、再其他入库、再销售、再损耗和其他出库、最后盘点，再按行），顺序＝库存流水里的位置')
    for k, h in DY_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_DY - 1
    keyrng = loc(DY, C['key'], D0, last)
    rr = D0
    for src, sh, CC, n in ((1, CG, CGc, N_CG), (2, XS, XSc, N_XS), (3, TZ, TZc, N_TZ)):
        for i in range(1, n + 1):
            er = R0 + i - 1
            e = lambda k: r.cell(sh, CC[k], er)
            c = lambda k: f'{C[k]}{rr}'
            act = c('act')
            g = lambda body, z='0': f'=IF({act}=1,{body},{z})'
            f = {'src': src, 'srow': i}
            if src == 1:
                f['act'] = f'=N({e("mv")})'
                f['pi'] = g(f'N({e("sup_i")})')
                f['dq0'] = g(f'N({e("bq")})')
                f['tc'] = g(f'IF({c("dq0")}>=0,1,2)')
                f['inv'] = g(f'N({e("cost")})')
                f['byavg'] = 0
                f['cost'] = 0
            elif src == 2:
                f['act'] = f'=N({e("mv")})'
                f['pi'] = g(f'N({e("cus_i")})')
                f['dq0'] = g(f'-N({e("bq")})')
                f['tc'] = g(f'IF({c("dq0")}<=0,3,4)')
                f['inv'] = 0
                f['byavg'] = 1
                f['cost'] = g(f'IFERROR(-INDEX(ls_dv,{c("rank")}),0)')
            else:
                t = f'N({e("tc")})'
                f['act'] = f'=IF(AND(N({e("ok")})=1,{t}<>3,N({e("dq")})<>0),1,0)'
                f['pi'] = 0
                f['dq0'] = g(f'N({e("dq")})')
                f['tc'] = g(f'CHOOSE({t},5,6,0,7,8)')
                f['inv'] = g(f'IF(ISNUMBER({e("amt_u")}),N({e("amt_u")}),0)')
                f['byavg'] = g(f'IF(AND({t}=4,ISNUMBER({e("amt_u")})),0,1)')
                f['cost'] = 0
            f['key'] = g(f'N({e("key")})', '""')
            f['rank'] = f'=IF({act}=1,COUNTIF({keyrng},"<"&{c("key")})+1,"")'
            f['date'] = g(f'N({e("date_u")})')
            f['kk'] = g(f'N({e("prod_i")})')
            f['wh'] = g(f'N({e("wh_i")})')
            for k, v in f.items():
                helper(ws, rr, C[k], v, DATE if k == 'date' else (MONEY if k in ('inv', 'cost') else None))
            rr += 1
    for k, _ in DY_COLS:
        nm(f'dy_{k}', loc(DY, C[k], D0, last))
    ws['A2'] = '动作数'
    helper(ws, 2, 'B', f'=COUNT(dy_rank)', INT)
    nm('动账数', f"'{DY}'!$B$2")


# ===================================================================================== 库存流水
LS_VIS = [('seq', '序'), ('date', '日期'), ('typ', '类型'), ('no', '单号'), ('prod', '商品'), ('wh', '仓库'), ('party', '对方／原因'),
          ('qin', '入库数量'), ('qout', '出库数量'), ('unit', '单位'), ('amt', '金额\n（出库为负）'), ('price', '单价'), ('qa', '结存数量'),
          ('va', '结存金额'), ('avg', '结存均价'), ('src', '来源'), ('tip', '提示')]
LS_CALC = [('dr', '动作行'), ('s', '来源'), ('srow', '行序'), ('kk', '商品序'), ('tc', '类型'), ('dt', '日期'), ('dq', '数量'), ('inv', '金额'),
           ('byavg', '按均价'), ('whi', '仓库序'), ('pi', '单位序'), ('q0', '期初数量'), ('v0', '期初金额'), ('qb', '前结存数量'),
           ('vb', '前结存金额'), ('uc', '出库单价'), ('fb', '按参考'), ('dv', '金额'), ('qa', '结存数量'), ('va', '结存金额')]
LSv = cols_of(LS_VIS)
LSc = cols_of(LS_CALC, start=len(LS_VIS) + 2)


def build_ls(ws, r):
    V, C = LSv, LSc
    title(ws, '库存流水（所有影响成本的进出库，按日期排；成本按移动加权平均算）', 'Q')
    note(ws, '采购入库、销售出库、库存调整（盘点、损耗、其他出入库）每一个动作一行，按日期排（同一天先采购入库、再其他入库、再销售、再损耗和其他出库、'
             '最后盘点）。每个商品所有仓库一起算：入库成本＝不含税金额＋运杂费（无票、普票、小规模按全额），出库成本＝出库前的结存金额÷结存数量'
             '（移动加权平均），客户退货按当时的均价退回，退货给供应商按退货金额冲减。调拨只挪仓库、不影响成本，不在这里（看【仓库库存】）。'
             '表头有筛选，可以按商品、类型、日期筛。负库存（卖的比库存多）有红字：成本先按【商品】的参考成本（空着按平均进价）算，采购补上了就对了。',
         'Q', height=58)
    period_line(ws, 3, 'Q', '库存流水列出所有日期的动作（不按首页期间）；结存是记到这一行的')
    ws.freeze_panes = f'C{D0}'
    for k, h in LS_VIS:
        head(ws, D0 - 1, V[k], h)
    ws.row_dimensions[D0 - 1].height = 32
    widths(ws, {'A': 6, 'B': 11, 'C': 9, 'D': 11, 'E': 18, 'F': 9, 'G': 16, 'H': 10, 'I': 10, 'J': 6, 'K': 13, 'L': 10, 'M': 11, 'N': 13,
                'O': 10, 'P': 14, 'Q': 34})
    for k, h in LS_CALC:
        head(ws, D0 - 1, C[k], h, helper=True)
    dy = lambda k, x: f'INDEX(dy_{k},{x})'
    tnames = ','.join(f'"{t}"' for t in TC_NAMES)
    for p in range(1, NL + 1):
        rr = D0 + p - 1
        c = lambda k: f'${C[k]}{rr}'
        a = lambda k: f'${C[k]}${D0}:${C[k]}{rr - 1}'          # the rows above (earlier movements)
        dr = c('dr')
        g = lambda body: f'=IF({dr}="","",{body})'
        f = {'dr': f'=IF({p}>动账数,"",MATCH({p},dy_rank,0))'}
        for k, src in (('s', 'src'), ('srow', 'srow'), ('kk', 'kk'), ('tc', 'tc'), ('dt', 'date'), ('dq', 'dq0'), ('inv', 'inv'),
                       ('byavg', 'byavg'), ('whi', 'wh'), ('pi', 'pi')):
            f[k] = g(dy(src, dr))
        f['q0'] = g(f'INDEX(sd_q0,{c("kk")})')
        f['v0'] = g(f'INDEX(sd_v0,{c("kk")})')
        if p == 1:
            f['qb'] = g(c('q0'))
            f['vb'] = g(c('v0'))
        else:
            f['qb'] = g(f'{c("q0")}+SUMIFS({a("dq")},{a("kk")},{c("kk")})')
            f['vb'] = g(f'{c("v0")}+SUMIFS({a("dv")},{a("kk")},{c("kk")})')
        good = f'AND({c("qb")}>{LOWER},{c("vb")}>=0)'
        f['uc'] = g(f'IF({c("byavg")}=1,IF({good},{c("vb")}/{c("qb")},INDEX(sd_fb,{c("kk")})),"")')
        f['fb'] = g(f'IF(AND({c("byavg")}=1,NOT({good})),1,0)')
        f['dv'] = g(f'IF({c("byavg")}=1,IF(AND({c("dq")}<0,{c("qb")}>{LOWER},ABS({c("qb")}+{c("dq")})<{LOWER}),-{c("vb")},'
                    f'ROUND({c("dq")}*{c("uc")},2)),{c("inv")})')
        f['qa'] = g(f'{c("qb")}+{c("dq")}')
        f['va'] = g(f'{c("vb")}+{c("dv")}')
        for k, v in f.items():
            helper(ws, rr, C[k], v)
        s_, sr = c('s'), c('srow')
        vis = {
            'seq': g(p), 'date': g(c('dt')), 'typ': g(f'CHOOSE({c("tc")},{tnames})'),
            'no': g(f'IF({s_}=1,INDEX({r.cg("no")},{sr})&"",IF({s_}=2,INDEX({r.xs("no")},{sr})&"",""))'),
            'prod': g(f'INDEX({r.sp("name")},{c("kk")})&""'),
            'wh': g(f'IF({c("whi")}>0,INDEX({r.wh("name")},{c("whi")})&"","")'),
            'party': g(f'IF({s_}=1,INDEX({r.gy("name")},MAX(1,{c("pi")}))&"",IF({s_}=2,INDEX({r.kh("name")},MAX(1,{c("pi")}))&"",'
                       f'INDEX({r.tz("note")},{sr})&""))'),
            'qin': g(f'IF({c("dq")}>0,{c("dq")},"")'), 'qout': g(f'IF({c("dq")}<0,-{c("dq")},"")'),
            'unit': g(f'INDEX({r.sp("unit")},{c("kk")})&""'),
            'amt': g(c('dv')), 'price': g(f'IF({c("dq")}=0,"",ABS({c("dv")}/{c("dq")}))'),
            'qa': g(c('qa')), 'va': g(c('va')), 'avg': g(f'IF({c("qa")}>{LOWER},{c("va")}/{c("qa")},"")'),
            'src': g(f'CHOOSE({s_},"采购入库","销售出库","库存调整")&"第"&({sr}+{R0 - 1})&"行"'),
            'tip': g(f'IF(AND({c("dq")}<0,{c("qa")}<-{LOWER}),"负库存：出库前只有 "&TEXT({c("qb")},"0.###")&INDEX({r.sp("unit")},{c("kk")})&"，"'
                     f'&IF({c("fb")}=1,"成本按参考成本算","")&"（采购漏记了？）",IF({c("fb")}=1,"注意：出库前库存是 0，成本按参考成本（空着按平均进价）算",""))'),
        }
        fmts = {'date': DATE, 'qin': QTY, 'qout': QTY, 'amt': MONEY, 'price': NUM4, 'qa': QTY, 'va': MONEY, 'avg': NUM4, 'seq': INT}
        for k, v in vis.items():
            plain(ws, rr, V[k], v, fmts.get(k))
    cf_bad(ws, f'Q{D0}:Q{D0 + NL - 1}', f'LEFT($Q{D0},3)="负库存"')
    cf_remind(ws, f'Q{D0}:Q{D0 + NL - 1}', f'LEFT($Q{D0},2)="注意"')
    for k, _ in LS_CALC:
        ws.column_dimensions[C[k]].hidden = True
        nm(f'ls_{k}', loc(LS, C[k], D0, D0 + NL - 1))
    nm('ls_tip', loc(LS, V['tip'], D0, D0 + NL - 1))
    ws.auto_filter.ref = f'A{D0 - 1}:Q{D0 + NL - 1}'
    ws.print_title_rows = f'{D0 - 1}:{D0 - 1}'
    helper(ws, 2, C['dr'], f'={D0 - 1}+MAX(1,MIN(动账数,{NL}))', INT)        # last row to print
    PRINT[LS] = f"'{LS}'!$A$1:INDEX('{LS}'!$Q$1:$Q${D0 + NL - 1},'{LS}'!${C['dr']}$2)"
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ROWS['ls_first'] = D0


def period_line(ws, row, last, extra=None):
    from openpyxl.styles import Border
    ws.merge_cells(f'A{row}:{last}{row}')
    txt = f'"期间："&期间&"（在【首页】改起止日期{"；" + extra if extra else ""}）"'
    plain(ws, row, 'A', '=' + txt).font = F_SECTION
    ws[f'A{row}'].border = Border()


# ===================================================================================== 商品底稿
SD_COLS = [('i', '序'), ('name', '商品'), ('spec', '规格'), ('unit', '单位'), ('q0', '期初数量'), ('v0', '期初金额'), ('fb', '参考成本'),
           ('qs', '起前数量'), ('vs', '起前金额'), ('bq', '采购数量'), ('bv', '采购金额'), ('sq', '销售数量'), ('sv', '销售成本'),
           ('oq', '其他数量'), ('ov', '其他金额'), ('qe', '期末数量'), ('ve', '期末金额'), ('avg', '期末均价'), ('avgc', '估值单价'),
           ('rev', '销售收入'), ('gp', '毛利'), ('act', '列进销存'), ('k', '累计'), ('act_m', '列毛利'), ('k_m', '累计毛利')]
SDc = cols_of(SD_COLS)


def build_sd(ws, r):
    C = SDc
    ws['A1'] = '商品底稿（隐藏）：每个商品一行：期初、本期（首页起止日期）进销存、期末、销售收入和毛利'
    for k, h in SD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_SP - 1
    for i in range(1, N_SP + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        e = lambda k: f'INDEX({r.sp(k)},{i})'
        nmv = c('name')
        lsum = lambda col_, crit: f'SUMIFS(ls_{col_},ls_kk,{i}{crit},{per("ls_dt")})'
        T2, T34, T5 = ',ls_tc,"<=2"', ',ls_tc,">=3",ls_tc,"<=4"', ',ls_tc,">=5"'
        mvp = f'{r.cg("prod_i")},{i},{r.cg("mv")},1'
        f = {
            'i': i,
            'name': f'=TRIM({e("name")}&"")',
            'spec': f'=TRIM({e("spec")}&"")',
            'unit': f'=TRIM({e("unit")}&"")',
            'q0': f'=IF({nmv}="",0,N({e("q0")}))',
            'v0': f'=IF({nmv}="",0,N({e("v0")}))',
            'fb': (f'=IF(N({e("cost")})>0,N({e("cost")}),IF(SUMIFS({r.cg("bq")},{mvp})>0,SUMIFS({r.cg("cost")},{mvp})/SUMIFS({r.cg("bq")},{mvp}),'
                   f'IF({c("q0")}>0,{c("v0")}/{c("q0")},0)))'),
            'qs': f'=ROUND({c("q0")}+SUMIFS(ls_dq,ls_kk,{i},ls_dt,"<="&起前),4)',
            'vs': f'=ROUND({c("v0")}+SUMIFS(ls_dv,ls_kk,{i},ls_dt,"<="&起前),2)',
            'bq': f'=ROUND({lsum("dq", T2)},4)',
            'bv': f'=ROUND({lsum("dv", T2)},2)',
            'sq': f'=-ROUND({lsum("dq", T34)},4)',
            'sv': f'=-ROUND({lsum("dv", T34)},2)',
            'oq': f'=ROUND({lsum("dq", T5)},4)',
            'ov': f'=ROUND({lsum("dv", T5)},2)',
            'qe': f'=ROUND({c("qs")}+{c("bq")}-{c("sq")}+{c("oq")},4)',
            've': f'=ROUND({c("vs")}+{c("bv")}-{c("sv")}+{c("ov")},2)',
            'avg': f'=IF({c("qe")}>{LOWER},{c("ve")}/{c("qe")},"")',
            'avgc': f'=IF({c("qe")}>{LOWER},{c("ve")}/{c("qe")},{c("fb")})',
            'rev': f'=SUMIFS({r.xs("net")},{r.xs("prod_i")},{i},{r.xs("ok")},1,{per(r.xs("date_u"))})',
            'gp': f'=ROUND({c("rev")}-{c("sv")},2)',
        }
        nz = lambda k, t=0.005: f'ABS({c(k)})>{t}'
        f['act'] = (f'=IF(AND({nmv}<>"",OR({nz("qs", LOWER)},{nz("vs")},{nz("bq", LOWER)},{nz("bv")},{nz("sq", LOWER)},{nz("sv")},'
                    f'{nz("oq", LOWER)},{nz("ov")},{nz("qe", LOWER)},{nz("ve")})),1,0)')
        f['act_m'] = f'=IF(AND({nmv}<>"",OR({nz("rev")},{nz("sv")},{nz("sq", LOWER)})),1,0)'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        f['k'] = f'={prev("k")}+{c("act")}'
        f['k_m'] = f'={prev("k_m")}+{c("act_m")}'
        for k, v in f.items():
            fm = None if k in ('name', 'spec', 'unit') else INT if k in ('i', 'act', 'k', 'act_m', 'k_m') else MONEY
            helper(ws, rr, C[k], v, fm)
    for k, _ in SD_COLS:
        nm(f'sd_{k}', loc(SD, C[k], D0, last))
    widths(ws, {C['name']: 16})


# ===================================================================================== 仓库底稿（商品 × 仓库，截止日的数量）
WD_COLS = [('i', '商品序'), ('w', '仓库序'), ('name', '商品'), ('whn', '仓库'), ('qty', '数量'), ('val', '金额'), ('act', '列'), ('k', '累计')]
WDc = cols_of(WD_COLS)


def build_wd(ws, r):
    C = WDc
    ws['A1'] = '仓库底稿（隐藏）：每个仓库每个商品一行，截止日的数量（期初＋采购－销售＋调整，调拨两边都算）；金额＝数量×这个商品截止日的平均成本'
    for k, h in WD_COLS:
        head(ws, 5, C[k], h, helper=True)
    rr = D0
    upto = '"<="&止日'
    for w in range(1, N_WH + 1):                 # warehouse first: the list on 仓库库存 comes warehouse by warehouse
        for i in range(1, N_SP + 1):
            c = lambda k: f'{C[k]}{rr}'
            mv = lambda x, wk='wh_i': f'{x("prod_i")},{i},{x(wk)},{w},{x("mv")},1,{x("date_u")},{upto}'
            tzc = lambda wk: f'{r.tz("prod_i")},{i},{r.tz(wk)},{w},{r.tz("ok")},1,{r.tz("date_u")},{upto}'
            q = (f'IF(N(INDEX({r.sp("wh0_i")},{i}))={w},N(INDEX({r.sp("q0")},{i})),0)+SUMIFS({r.cg("bq")},{mv(r.cg)})'
                 f'-SUMIFS({r.xs("bq")},{mv(r.xs)})+SUMIFS({r.tz("dqw")},{tzc("wh_i")})+SUMIFS({r.tz("q2")},{tzc("wh2_i")})')
            f = {'i': i, 'w': w, 'name': f'=INDEX(sd_name,{i})&""', 'whn': f'=TRIM(INDEX({r.wh("name")},{w})&"")',
                 'qty': f'=IF(OR({c("name")}="",{c("whn")}=""),0,ROUND({q},4))',
                 'val': f'=ROUND({c("qty")}*INDEX(sd_avgc,{i}),2)',
                 'act': f'=IF(ABS({c("qty")})>{LOWER},1,0)',
                 'k': f'={"0" if rr == D0 else C["k"] + str(rr - 1)}+{c("act")}'}
            for k, v in f.items():
                helper(ws, rr, C[k], v, None if k in ('name', 'whn') else MONEY if k == 'val' else QTY if k == 'qty' else INT)
            rr += 1
    for k, _ in WD_COLS:
        nm(f'wd_{k}', loc(WD, C[k], D0, rr - 1))


# ===================================================================================== 资产底稿
BOUNDS = [('a_o', '开账前'), ('a_s', '起前c'), ('a_e', '止日'), ('a_y', '年初点')] + [(f'a_{m}', f'月界{m}') for m in range(1, 13)]
AD_COLS = [('ok', '有效'), ('S', '购入日'), ('D', '处置日'), ('cost', '原值'), ('cap', '可提总额'), ('mdep', '月折旧'), ('p0', '开账前已提'),
           ('bm', '起算月序'), ('mD', '处置月序')] + [(k, '已提·' + b) for k, b in BOUNDS] + [
           ('own_e', '止日在册'), ('own_y', '年初在册'), ('ce', '止日原值'), ('ae', '止日累计'), ('cy', '年初原值'), ('ay', '年初累计'),
           ('loss', '处置损失'), ('ov', '开账时净值')]
ADc = cols_of(AD_COLS)


def build_ad(ws, r):
    C = ADc
    ws['A1'] = '资产底稿（隐藏）：每项固定资产一行：各个日子的已提折旧（利润表每一期的折旧＝两头相减）、在册的原值和累计折旧、处置损失'
    for k, h in AD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_GD - 1
    for g_ in range(1, N_GD + 1):
        rr = D0 + g_ - 1
        c = lambda k: f'{C[k]}{rr}'
        e = lambda k: f'INDEX({r.gd(k)},{g_})'
        ok = c('ok')
        f = {'ok': f'=N({e("ok")})', 'S': f'=N({e("s_u")})', 'D': f'=N({e("d_u")})', 'cost': f'=IF({ok}=1,N({e("cost")}),0)',
             'cap': f'=N({e("cap")})', 'mdep': f'=N({e("mdep")})', 'p0': f'=N({e("p0")})', 'bm': f'=N({e("bm")})', 'mD': f'=N({e("md")})'}
        for k, b in BOUNDS:
            f[k] = '=ROUND(' + accd(b, ok, c('cap'), c('p0'), c('mdep'), c('mD'), c('bm')) + ',2)'
        S, D = c('S'), c('D')
        f.update({
            'own_e': f'=IF(AND({ok}=1,{S}<=止日,OR({D}=0,{D}>止日)),1,0)',
            'own_y': f'=IF(AND({ok}=1,{S}<=年初点,OR({D}=0,{D}>年初点)),1,0)',
            'ce': f'={c("own_e")}*{c("cost")}', 'ae': f'={c("own_e")}*{c("a_e")}',
            'cy': f'={c("own_y")}*{c("cost")}', 'ay': f'={c("own_y")}*{c("a_y")}',
            'loss': f'=IF(AND({ok}=1,{D}>0),ROUND({c("cost")}-MIN({c("cap")},{c("p0")}+{c("mdep")}*MAX(0,{c("mD")}-1-{c("bm")})),2),0)',
            'ov': f'=IF(AND({ok}=1,{S}<开账日期),ROUND({c("cost")}-{c("p0")},2),0)',
        })
        for k, v in f.items():
            helper(ws, rr, C[k], v, DATE if k in ('S', 'D') else INT if k in ('ok', 'bm', 'mD', 'own_e', 'own_y') else MONEY)
    for k, _ in AD_COLS:
        nm(f'ad_{k}', loc(AD, C[k], D0, last))


# ===================================================================================== 月度底稿（利润表每一行 × 每一期）
PERIODS = ([('本期', '起前c', '止日', 'a_s', 'a_e'), ('本年', '年初点', '止日', 'a_y', 'a_e')]
           + [(f'{m}月', '年初点' if m == 1 else f'月界{m - 1}', f'月界{m}', 'a_y' if m == 1 else f'a_{m - 1}', f'a_{m}') for m in range(1, 13)]
           + [('开账至止日', '开账前', '止日', 'a_o', 'a_e'), ('开账至年初', '开账前', '年初点', 'a_o', 'a_y')])
PL = [('rev', '一、营业收入（不含税）'), ('cogs', '  减：营业成本'), ('cs', '      其中：销售成本（移动加权平均）'),
      ('ls', '            库存盘亏、损耗及其他出入库（盘盈为负）'), ('adj', '            只记金额的采购（折让、扣款等）'), ('gp', '  毛利'),
      ('gpr', '  毛利率'), ('tax', '  减：税金及附加'), ('sell', '      销售费用'), ('admin', '      管理费用'), ('dep', '      其中：折旧'),
      ('fin', '      财务费用（利息收入为负）'), ('oi', '  加：其他收入'), ('op', '二、营业利润'), ('noi', '  加：营业外收入'),
      ('noe', '  减：营业外支出'), ('loss', '      其中：资产处置损失'), ('tp', '三、利润总额'), ('it', '  减：所得税费用'), ('np', '四、净利润')]
PL_ROW = {k: 6 + i for i, (k, _) in enumerate(PL)}
BOLD = {'rev', 'gp', 'op', 'tp', 'np'}


def md_col(j):
    """column of period j (0-based) in 月度底稿"""
    return CL(2 + j)


def build_md(ws, r):
    ws['A1'] = '月度底稿（隐藏）：利润表每一行 × 每一期（本期、本年、1～12 月、开账至止日、开账至年初）；第 4、5 行是这一期的头尾（不含头、含尾）'
    head(ws, 3, 'A', '期间', helper=True)
    head(ws, 4, 'A', '从（不含）', helper=True)
    head(ws, 5, 'A', '到（含）', helper=True)
    z = r.zj
    T5 = 'ls_tc,">=5"'
    for j, (lab, lo, hi, alo, ahi) in enumerate(PERIODS):
        cl = md_col(j)
        head(ws, 3, cl, lab, helper=True)
        helper(ws, 4, cl, f'={lo}', DATE)
        helper(ws, 5, cl, f'={hi}', DATE)
        L_, H_ = f'{cl}$4', f'{cl}$5'
        pr = lambda rng_: per(rng_, L_, H_)
        item = lambda code_: f'SUMIFS({z("plv")},{z("plc")},{code_},{pr(z("date_u"))})'
        lsd = lambda crit: f'SUMIFS(ls_dv,{crit},{pr("ls_dt")})'
        c = lambda k: f'{cl}{PL_ROW[k]}'
        f = {
            'rev': f'=SUMIFS({r.xs("net")},{r.xs("ok")},1,{pr(r.xs("date_u"))})',
            'cs': f'=-({lsd("ls_tc,3")}+{lsd("ls_tc,4")})',
            'ls': f'=-{lsd(T5)}',
            'adj': f'=SUMIFS({r.cg("cost")},{r.cg("ok")},1,{r.cg("mv")},0,{pr(r.cg("date_u"))})',
            'cogs': f'={c("cs")}+{c("ls")}+{c("adj")}',
            'gp': f'={c("rev")}-{c("cogs")}',
            'gpr': f'=IF(ABS({c("rev")})<0.005,"",{c("gp")}/{c("rev")})',
            'tax': '=' + item(4),
            'sell': '=' + item(1),
            'dep': f'=SUM(ad_{ahi})-SUM(ad_{alo})',
            'admin': f'={item(2)}+{c("dep")}',
            'fin': '=' + item(3),
            'oi': '=-' + item(5),
            'op': f'={c("gp")}-{c("tax")}-{c("sell")}-{c("admin")}-{c("fin")}+{c("oi")}',
            'noi': '=-' + item(6),
            'loss': f'=SUMIFS(ad_loss,ad_ok,1,{pr("ad_D")})',
            'noe': f'={item(7)}+{c("loss")}',
            'tp': f'={c("op")}+{c("noi")}-{c("noe")}',
            'it': '=' + item(8),
            'np': f'={c("tp")}-{c("it")}',
        }
        for k, v in f.items():
            helper(ws, PL_ROW[k], cl, v, PCT if k == 'gpr' else MONEY)
    for k, lab in PL:
        helper(ws, PL_ROW[k], 'A', lab.strip())
        nm(f'md_{k}', f"'{MD}'!$B${PL_ROW[k]}:${md_col(len(PERIODS) - 1)}${PL_ROW[k]}")
    ws.column_dimensions['A'].width = 30


# ===================================================================================== 客户底稿 / 供应商底稿
PD_COLS = [('i', '序'), ('name', '名称'), ('open', '期初'), ('term', '账期'), ('inv0o', '期初未开票'), ('contact', '联系人'), ('phone', '电话'),
           ('b0', '期初余额'), ('bill', '本期应收付'), ('cash', '本期收付'), ('b1', '期末余额'), ('by', '年初余额'),
           ('m1', '收付止日'), ('u0', '逾期'), ('u30', '逾期30'), ('u60', '逾期60'), ('u90', '逾期90'), ('nd', '未到期'),
           ('ninv0', '期初未开票'), ('needp', '本期应开票'), ('invd', '本期已开票'), ('ninv1', '期末未开票'), ('last_cash', '最近收付'),
           ('rev', '销售收入'), ('cogs', '销售成本'), ('gp', '毛利'),
           ('act', '列'), ('k', '累计'), ('act_m', '列毛利'), ('k_m', '累计毛利'), ('act_i', '列发票'), ('k_i', '累计发票')]
PDc = cols_of(PD_COLS)
PD_TEXT = {'name', 'contact', 'phone'}
PD_INT = {'i', 'term', 'act', 'k', 'act_m', 'k_m', 'act_i', 'k_i'}


def build_pd(ws, r, kind):
    kh = kind == 'kh'
    C = PDc
    p = 'kd' if kh else 'gd2'
    P = r.kh if kh else r.gy
    n_ = N_KH if kh else N_GY
    ws['A1'] = f'{"客户" if kh else "供应商"}底稿（隐藏）：每个{"客户" if kh else "供应商"}一行，期间＝首页的起止日期'
    for k, h in PD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + n_ - 1
    z = r.zj
    for i in range(1, n_ + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        if kh:
            x = r.xs
            bill = lambda d, op='<=': f'SUMIFS({x("amt_u")},{x("cus_i")},{i},{x("ok")},1,{x("date_u")},"{op}"&{d})'
            cash = lambda d: f'SUMIFS({z("recv")},{z("cus_i")},{i},{z("date_u")},"<="&{d})'
            need = lambda d: f'SUMIFS({x("amt_u")},{x("cus_i")},{i},{x("ok")},1,{x("need_u")},1,{x("date_u")},"<="&{d})'
            F = r.xx
        else:
            x = r.cg
            bill = lambda d, op='<=': (f'(SUMIFS({x("own")},{x("sup_i")},{i},{x("date_u")},"{op}"&{d})'
                                       f'+SUMIFS({x("oth")},{x("fpu")},{i},{x("date_u")},"{op}"&{d}))')
            cash = lambda d: f'SUMIFS({z("paid")},{z("sup_i")},{i},{z("date_u")},"<="&{d})'
            need = lambda d: f'SUMIFS({x("amt_u")},{x("sup_i")},{i},{x("need")},1,{x("date_u")},"<="&{d})'
            F = r.jx
        inv = lambda d: f'SUMIFS({F("total")},{F("party_i")},{i},{F("use")},1,{F("date_u")},"<="&{d})'
        nmv = c('name')
        bal = lambda d: f'ROUND({c("open")}+{bill(d)}-{cash(d)},2)'
        f = {
            'i': i,
            'name': f'=TRIM(INDEX({P("name")},{i})&"")',
            'open': f'=IF({nmv}="",0,N(INDEX({P("open")},{i})))',
            'term': f'=N(INDEX({P("term_u")},{i}))',
            'inv0o': f'=IF({nmv}="",0,N(INDEX({P("inv0")},{i})))',
            'contact': f'=TRIM(INDEX({P("contact")},{i})&"")',
            'phone': f'=TRIM(INDEX({P("phone")},{i})&"")',
            'b0': '=' + bal('起前'),
            'b1': '=' + bal('止日'),
            'by': '=' + bal('年初点'),
            'bill': f'=ROUND({bill("止日")}-{bill("起前")},2)',
            'cash': f'=ROUND({cash("止日")}-{cash("起前")},2)',
            'm1': '=' + cash('止日'),
        }
        for tag in ('0', '30', '60', '90'):
            cut = f'(止日-{tag}-{c("term")})'
            f['u' + tag] = f'=ROUND(MAX(0,IF(开账前+{c("term")}<=止日-{tag},{c("open")},0)+{bill(cut)}-{c("m1")}),2)'
        f.update({
            'nd': f'=ROUND(MAX(0,{c("b1")}-{c("u0")}),2)',
            'ninv0': f'=ROUND({c("inv0o")}+{need("起前")}-{inv("起前")},2)',
            'needp': f'=ROUND({need("止日")}-{need("起前")},2)',
            'invd': f'=ROUND({inv("止日")}-{inv("起前")},2)',
            'ninv1': f'=ROUND({c("ninv0")}+{c("needp")}-{c("invd")},2)',
            'last_cash': f'=_xlfn.MAXIFS({z("date_u")},{z("cus_i" if kh else "sup_i")},{i},{z("cls")},{1 if kh else 2},{z("date_u")},"<="&止日)',
        })
        if kh:
            f['rev'] = f'=SUMIFS({r.xs("net")},{r.xs("cus_i")},{i},{r.xs("ok")},1,{per(r.xs("date_u"))})'
            f['cogs'] = f'=SUMIFS(dy_cost,dy_src,2,dy_pi,{i},{per("dy_date")})'
            f['gp'] = f'=ROUND({c("rev")}-{c("cogs")},2)'
        else:
            f['rev'] = f['cogs'] = f['gp'] = 0
        nz = lambda k: f'ABS({c(k)})>0.005'
        f['act'] = f'=IF(AND({nmv}<>"",OR({nz("b0")},{nz("bill")},{nz("cash")},{nz("b1")})),1,0)'
        f['act_m'] = f'=IF(AND({nmv}<>"",OR({nz("rev")},{nz("cogs")})),1,0)' if kh else 0
        f['act_i'] = f'=IF(AND({nmv}<>"",OR({nz("ninv0")},{nz("needp")},{nz("invd")},{nz("ninv1")})),1,0)'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        for a_, k_ in (('act', 'k'), ('act_m', 'k_m'), ('act_i', 'k_i')):
            f[k_] = f'={prev(k_)}+{c(a_)}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in PD_TEXT else INT if k in PD_INT else DATE if k == 'last_cash' else MONEY)
    for k, _ in PD_COLS:
        nm(f'{p}_{k}', loc(ws.title, C[k], D0, last))
    widths(ws, {C['name']: 16})


# ===================================================================================== 对账底稿（两张对账单要列的行）
def build_dz(ws, r):
    """A = 客户对账单: 销售出库 rows 1..N_XS (日期×1E5＋行), then 资金台帐 rows (＋50000); B = 供应商对账单: 采购入库 rows as the supplier
    (日期×1E5＋行), 采购入库 rows as the 运杂费 payee (＋20000), then 资金台帐 rows (＋50000). "" when the row is not on the statement."""
    ws['A1'] = '对账底稿（隐藏）：对账单要列的行（排序键＝日期×100000＋行号；运杂费＋20000、收付款＋50000，同一天先列货、再列钱）'
    head(ws, 5, 'A', '客户对账单', helper=True)
    head(ws, 5, 'B', '供应商对账单', helper=True)
    assert N_XS < 20000 and N_CG < 20000 and N_ZJ < 50000
    inr = lambda d, p: f'{d}>={p}对账起,{d}<={p}对账止'
    rr = D0
    for i in range(1, N_XS + 1):
        e = lambda k: r.cell(XS, XSc[k], R0 + i - 1)
        d = f'N({e("date_u")})'
        helper(ws, rr, 'A', f'=IF(AND(选客户序>0,N({e("cus_i")})=选客户序,N({e("ok")})=1,{inr(d, "客户")}),{d}*100000+{i},"")', GEN)
        rr += 1
    for j in range(1, N_ZJ + 1):
        e = lambda k: r.cell(ZJ, ZJc[k], R0 + j - 1)
        d = f'N({e("date_u")})'
        helper(ws, rr, 'A', f'=IF(AND(选客户序>0,N({e("cls")})=1,N({e("cus_i")})=选客户序,{inr(d, "客户")}),{d}*100000+50000+{j},"")', GEN)
        rr += 1
    nm('dz_kh', loc(DZ, 'A', D0, rr - 1))
    rr = D0
    for i in range(1, N_CG + 1):
        e = lambda k: r.cell(CG, CGc[k], R0 + i - 1)
        d = f'N({e("date_u")})'
        helper(ws, rr, 'B', f'=IF(AND(选供应商序>0,N({e("sup_i")})=选供应商序,N({e("ok")})=1,{inr(d, "供应商")}),{d}*100000+{i},"")', GEN)
        rr += 1
    for i in range(1, N_CG + 1):
        e = lambda k: r.cell(CG, CGc[k], R0 + i - 1)
        d = f'N({e("date_u")})'
        helper(ws, rr, 'B', (f'=IF(AND(选供应商序>0,N({e("oth")})<>0,N({e("fpu")})=选供应商序,{inr(d, "供应商")}),'
                             f'{d}*100000+20000+{i},"")'), GEN)
        rr += 1
    for j in range(1, N_ZJ + 1):
        e = lambda k: r.cell(ZJ, ZJc[k], R0 + j - 1)
        d = f'N({e("date_u")})'
        helper(ws, rr, 'B', f'=IF(AND(选供应商序>0,N({e("cls")})=2,N({e("sup_i")})=选供应商序,{inr(d, "供应商")}),{d}*100000+50000+{j},"")', GEN)
        rr += 1
    nm('dz_gy', loc(DZ, 'B', D0, rr - 1))
    widths(ws, {'A': 14, 'B': 14})
