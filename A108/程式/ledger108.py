"""Calculation sheets of the A108 report book.
  动账源 (hidden)   — one slot per 采购 / 销售 / 库存调整 row that moves the stock, with the sort key the entry book worked out
                      (日期×1E6 + 先后×1E5 + 行: 采购 1, 其他入库 2, 销售 3, 损坏/其他出库 4, 盘点 5) and its rank
  库存流水 (visible) — those movements in rank order; moving weighted average per 型号: every row only looks at the rows above it
                      (SUMIFS of the same 型号), so there is no circular reference
  商品底稿 / 月度底稿 / 客户底稿 / 供应商底稿 / 往来底稿 / 代购底稿 (hidden) — per model, 利润表 line × period, customer (货款, 代购,
  发票, 毛利), supplier, every party's 往来款, 代购单."""
from rbase108 import *

LOWER = 0.00005
GEN = "General"


def period_line(ws, row, last, extra=None):
    from openpyxl.styles import Border
    ws.merge_cells(f'A{row}:{last}{row}')
    txt = f'"期间："&期间&"（在【首页】改起止日期{"；" + extra if extra else ""}）"'
    plain(ws, row, 'A', '=' + txt).font = F_SECTION
    ws[f'A{row}'].border = Border()


# ===================================================================================== 动账源
DY_COLS = [('src', '来源'), ('srow', '行序'), ('act', '有效'), ('key', '排序键'), ('rank', '顺序'), ('date', '日期'), ('kk', '商品序'),
           ('pi', '单位序'), ('tc', '类型'), ('dq0', '数量'), ('inv', '金额'), ('byavg', '按均价'), ('cost', '销售成本')]
DYc = cols_of(DY_COLS)


def build_dy(ws, r):
    C = DYc
    ws['A1'] = ('动账源（隐藏）：采购、销售、库存调整每一行动库存的一个动作；排序键是录入本算的'
                '（日期、同一天先采购、再其他入库、再销售、再损坏和其他出库、最后盘点，再按行），顺序＝库存流水里的位置')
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
                f['dq0'] = g(f'N({e("qty")})')
                f['tc'] = g(f'IF({c("dq0")}>=0,1,2)')
                f['inv'] = g(f'N({e("net")})')
                f['byavg'] = 0
                f['cost'] = 0
            elif src == 2:
                f['act'] = f'=N({e("mv")})'
                f['pi'] = g(f'N({e("cus_i")})')
                f['dq0'] = g(f'-N({e("qty")})')
                f['tc'] = g(f'IF({c("dq0")}<=0,3,4)')
                f['inv'] = 0
                f['byavg'] = 1
                f['cost'] = g(f'IFERROR(-INDEX(ls_dv,{c("rank")}),0)')
            else:
                t = f'N({e("tc")})'
                f['act'] = f'=IF(AND(N({e("ok")})=1,N({e("dq")})<>0),1,0)'
                f['pi'] = 0
                f['dq0'] = g(f'N({e("dq")})')
                f['tc'] = g(f'CHOOSE({t},5,6,7,8)')
                f['inv'] = g(f'IF(ISNUMBER({e("amt_u")}),N({e("amt_u")}),0)')
                f['byavg'] = g(f'IF(AND({t}=3,ISNUMBER({e("amt_u")})),0,1)')
                f['cost'] = 0
            f['key'] = g(f'N({e("key")})', '""')
            f['rank'] = f'=IF({act}=1,COUNTIF({keyrng},"<"&{c("key")})+1,"")'
            f['date'] = g(f'N({e("date_u")})')
            f['kk'] = g(f'N({e("prod_i")})')
            for k, v in f.items():
                helper(ws, rr, C[k], v, DATE if k == 'date' else (MONEY if k in ('inv', 'cost') else None))
            rr += 1
    for k, _ in DY_COLS:
        nm(f'dy_{k}', loc(DY, C[k], D0, last))
    ws['A2'] = '动作数'
    helper(ws, 2, 'B', '=COUNT(dy_rank)', INT)
    nm('动账数', f"'{DY}'!$B$2")


# ===================================================================================== 库存流水
LS_VIS = [('seq', '序'), ('date', '日期'), ('typ', '类型'), ('no', '单号'), ('model', '型号'), ('name', '品名'), ('party', '对方／原因'),
          ('qin', '入库数量'), ('qout', '出库数量'), ('amt', '金额\n（出库为负）'), ('price', '单价'), ('qa', '结存数量'),
          ('va', '结存金额'), ('avg', '结存均价'), ('src', '来源'), ('tip', '提示')]
LS_CALC = [('dr', '动作行'), ('s', '来源'), ('srow', '行序'), ('kk', '商品序'), ('tc', '类型'), ('dt', '日期'), ('dq', '数量'), ('inv', '金额'),
           ('byavg', '按均价'), ('pi', '单位序'), ('q0', '期初数量'), ('v0', '期初金额'), ('qb', '前结存数量'),
           ('vb', '前结存金额'), ('uc', '出库单价'), ('fb', '按参考'), ('dv', '金额'), ('qa', '结存数量'), ('va', '结存金额')]
LSv = cols_of(LS_VIS)
LSc = cols_of(LS_CALC, start=len(LS_VIS) + 2)


def build_ls(ws, r):
    V, C = LSv, LSc
    last_v = LSv['tip']
    title(ws, '库存流水（自营库存所有的进出，按日期排；成本按移动加权平均算）', last_v)
    note(ws, '采购（自营的，代购不进库存）、销售、库存调整（盘点、损坏报废、其他出入库）每一个动作一行，按日期排（同一天先采购、再其他入库、再销售、'
             '再损坏和其他出库、最后盘点）。每个型号一起算：入库成本＝采购的不含税金额（普票、无票和小规模纳税人按全额），出库成本＝出库前的结存金额÷结存数量'
             '（移动加权平均），客户退货按当时的均价退回，退货给供应商按退货金额冲减。表头有筛选，可以按型号、类型、日期筛。负库存（卖的比库存多）有红字：'
             '成本先按【商品】的参考成本（空着按平均进价）算，采购补上了就对了。', last_v, height=58)
    period_line(ws, 3, last_v, '库存流水列出所有日期的动作（不按首页期间）；结存是记到这一行的')
    ws.freeze_panes = f'C{D0}'
    for k, h in LS_VIS:
        head(ws, D0 - 1, V[k], h)
    ws.row_dimensions[D0 - 1].height = 32
    widths(ws, {'A': 6, 'B': 11, 'C': 9, 'D': 11, 'E': 16, 'F': 18, 'G': 16, 'H': 9, 'I': 9, 'J': 13, 'K': 10, 'L': 10, 'M': 13,
                'N': 10, 'O': 14, 'P': 40})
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
                       ('byavg', 'byavg'), ('pi', 'pi')):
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
            'model': g(f'INDEX({r.sp("model")},{c("kk")})&""'),
            'name': g(f'INDEX({r.sp("name")},{c("kk")})&""'),
            'party': g(f'IF({s_}=1,INDEX({r.gy("name")},MAX(1,{c("pi")}))&"",IF({s_}=2,INDEX({r.kh("name")},MAX(1,{c("pi")}))&"",'
                       f'INDEX({r.tz("typ")},{sr})&IF(INDEX({r.tz("note")},{sr})&""="","","："&INDEX({r.tz("note")},{sr}))))'),
            'qin': g(f'IF({c("dq")}>0,{c("dq")},"")'), 'qout': g(f'IF({c("dq")}<0,-{c("dq")},"")'),
            'amt': g(c('dv')), 'price': g(f'IF({c("dq")}=0,"",ABS({c("dv")}/{c("dq")}))'),
            'qa': g(c('qa')), 'va': g(c('va')), 'avg': g(f'IF({c("qa")}>{LOWER},{c("va")}/{c("qa")},"")'),
            'src': g(f'CHOOSE({s_},"采购","销售","库存调整")&"第"&({sr}+{R0 - 1})&"行"'),
            'tip': g(f'IF(AND({c("dq")}<0,{c("qa")}<-{LOWER}),"负库存：出库前只有 "&TEXT({c("qb")},"0.###")'
                     f'&IF({c("fb")}=1,"（成本按参考成本）",""),IF({c("fb")}=1,"注意：出库前没有库存，成本按参考成本算",""))'),
        }
        fmts = {'date': DATE, 'qin': QTY, 'qout': QTY, 'amt': MONEY, 'price': NUM4, 'qa': QTY, 'va': MONEY, 'avg': NUM4, 'seq': INT}
        for k, v in vis.items():
            plain(ws, rr, V[k], v, fmts.get(k))
    tipc = V['tip']
    cf_bad(ws, f'{tipc}{D0}:{tipc}{D0 + NL - 1}', f'LEFT(${tipc}{D0},3)="负库存"')
    cf_remind(ws, f'{tipc}{D0}:{tipc}{D0 + NL - 1}', f'LEFT(${tipc}{D0},2)="注意"')
    for k, _ in LS_CALC:
        ws.column_dimensions[C[k]].hidden = True
        nm(f'ls_{k}', loc(LS, C[k], D0, D0 + NL - 1))
    nm('ls_tip', loc(LS, tipc, D0, D0 + NL - 1))
    ws.auto_filter.ref = f'A{D0 - 1}:{tipc}{D0 + NL - 1}'
    ws.print_title_rows = f'{D0 - 1}:{D0 - 1}'
    helper(ws, 2, C['dr'], f'={D0 - 1}+MAX(1,MIN(动账数,{NL}))', INT)        # last row to print
    PRINT[LS] = f"'{LS}'!$A$1:INDEX('{LS}'!${tipc}$1:${tipc}${D0 + NL - 1},'{LS}'!${C['dr']}$2)"
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ROWS['ls_first'] = D0


# ===================================================================================== 商品底稿
SD_COLS = [('i', '序'), ('model', '型号'), ('name', '品名'), ('unit', '单位'), ('q0', '期初数量'), ('v0', '期初金额'), ('fb', '参考成本'),
           ('qs', '起前数量'), ('vs', '起前金额'), ('bq', '采购数量'), ('bv', '采购金额'), ('sq', '销售数量'), ('sv', '销售成本'),
           ('oq', '其他数量'), ('ov', '其他金额'), ('qe', '期末数量'), ('ve', '期末金额'), ('avg', '期末均价'), ('avgc', '估值单价'),
           ('rev', '销售收入'), ('gp', '毛利'), ('act', '列进销存'), ('k', '累计'), ('act_m', '列毛利'), ('k_m', '累计毛利')]
SDc = cols_of(SD_COLS)


def build_sd(ws, r):
    C = SDc
    ws['A1'] = '商品底稿（隐藏）：每个型号一行：期初、本期（首页起止日期）进销存、期末、销售收入和毛利'
    for k, h in SD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_SP - 1
    for i in range(1, N_SP + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        e = lambda k: f'INDEX({r.sp(k)},{i})'
        key = f'INDEX({r.sp("key")},{i})&""'
        lsum = lambda col_, crit: f'SUMIFS(ls_{col_},ls_kk,{i}{crit},{per("ls_dt")})'
        T2, T34, T5 = ',ls_tc,"<=2"', ',ls_tc,">=3",ls_tc,"<=4"', ',ls_tc,">=5"'
        mvp = f'{r.cg("prod_i")},{i},{r.cg("mv")},1'
        f = {
            'i': i,
            'model': f'=IF({key}="","",{e("model")}&"")',
            'name': f'=TRIM({e("name")}&"")',
            'unit': f'=TRIM({e("unit")}&"")',
            'q0': f'=IF({key}="",0,N({e("q0")}))',
            'v0': f'=IF({key}="",0,N({e("v0")}))',
            'fb': (f'=IF(N({e("cost")})>0,N({e("cost")}),IF(SUMIFS({r.cg("qty")},{mvp})>0,SUMIFS({r.cg("net")},{mvp})/SUMIFS({r.cg("qty")},{mvp}),'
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
        mdl = c('model')
        f['act'] = (f'=IF(AND({mdl}<>"",OR({nz("qs", LOWER)},{nz("vs")},{nz("bq", LOWER)},{nz("bv")},{nz("sq", LOWER)},{nz("sv")},'
                    f'{nz("oq", LOWER)},{nz("ov")},{nz("qe", LOWER)},{nz("ve")})),1,0)')
        f['act_m'] = f'=IF(AND({mdl}<>"",OR({nz("rev")},{nz("sv")},{nz("sq", LOWER)})),1,0)'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        f['k'] = f'={prev("k")}+{c("act")}'
        f['k_m'] = f'={prev("k_m")}+{c("act_m")}'
        for k, v in f.items():
            fm = None if k in ('model', 'name', 'unit') else INT if k in ('i', 'act', 'k', 'act_m', 'k_m') else MONEY
            helper(ws, rr, C[k], v, fm)
    for k, _ in SD_COLS:
        nm(f'sd_{k}', loc(SD, C[k], D0, last))
    widths(ws, {C['model']: 16, C['name']: 16})


# ===================================================================================== 月度底稿（利润表每一行 × 每一期）
PERIODS = ([('本期', '起前c', '止日'), ('本年', '年初点', '止日')]
           + [(f'{m}月', '年初点' if m == 1 else f'月界{m - 1}', f'月界{m}') for m in range(1, 13)]
           + [('开账至止日', '开账前', '止日'), ('开账至年初', '开账前', '年初点')])
PL = [('rev', '一、营业收入（自营销售，不含税）'), ('cogs', '  减：营业成本'), ('cs', '      其中：销售成本（移动加权平均）'),
      ('ls', '            盘点盘亏、损坏报废及其他出入库（盘盈为负）'), ('adj', '            只记金额的采购（折让、返利等）'), ('gp', '  销售毛利'),
      ('gpr', '  毛利率'), ('dgi', '  加：代购收益（服务费、差价，不含税）'), ('tax', '  减：税金及附加'), ('sell', '      销售费用'),
      ('admin', '      管理费用'), ('fin', '      财务费用（利息收入为负）'), ('oi', '  加：其他收益'), ('op', '二、营业利润'),
      ('noi', '  加：营业外收入'), ('noe', '  减：营业外支出'), ('bad', '      其中：坏账、往来款核销'), ('tp', '三、利润总额'),
      ('it', '  减：所得税费用'), ('np', '四、净利润')]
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
    for j, (lab, lo, hi) in enumerate(PERIODS):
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
            'ls': f'=-{lsd("ls_tc,"+chr(34)+">=5"+chr(34))}',
            'adj': f'=SUMIFS({r.cg("net")},{r.cg("own")},1,{r.cg("mv")},0,{pr(r.cg("date_u"))})',
            'cogs': f'={c("cs")}+{c("ls")}+{c("adj")}',
            'gp': f'={c("rev")}-{c("cogs")}',
            'gpr': f'=IF(ABS({c("rev")})<0.005,"",{c("gp")}/{c("rev")})',
            'dgi': f'=SUMIFS({r.dg("incn")},{pr(r.dg("d_u"))})',
            'tax': '=' + item(4),
            'sell': '=' + item(1),
            'admin': '=' + item(2),
            'fin': '=' + item(3),
            'oi': '=-' + item(5),
            'op': f'={c("gp")}+{c("dgi")}-{c("tax")}-{c("sell")}-{c("admin")}-{c("fin")}+{c("oi")}',
            'noi': '=-' + item(6),
            'bad': f'=SUMIFS({r.wt("d_pl")},{pr(r.wt("date_u"))})',
            'noe': f'={item(7)}+{c("bad")}',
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


# ===================================================================================== 客户底稿
KD_COLS = [('i', '序'), ('name', '名称'), ('open', '期初货款'), ('dg0', '期初代购'), ('term', '账期'), ('need', '要票'), ('inv0o', '期初未开票'),
           ('contact', '联系人'), ('phone', '电话'),
           ('b0', '货款起前'), ('b1', '货款止日'), ('by', '货款年初'), ('sale', '本期销售'), ('rcv', '本期收款'), ('adjp', '本期调整'),
           ('m1', '收款止日'), ('a1', '调整止日'), ('u0', '逾期'), ('u30', '逾期30'), ('u60', '逾期60'), ('u90', '逾期90'), ('nd', '未到期'),
           ('last', '最近收款'),
           ('pool0', '代购可扣起前'), ('pool1', '代购可扣止日'), ('pooly', '代购可扣年初'), ('sp0', '代购扣起前'), ('sp1', '代购扣止日'),
           ('spy', '代购扣年初'), ('dgb0', '代购余款起前'), ('dgb1', '代购余款止日'), ('dgby', '代购余款年初'), ('dgin', '本期收代购款'),
           ('dgout', '本期退代购款'), ('dgbuy', '本期代购采购'), ('dginc', '本期代购收益'), ('dgincn', '本期代购收益不含税'),
           ('dgadj', '本期代购调整'), ('dgopen', '进行中的代购单'),
           ('ninv0', '期初未开票'), ('needp', '本期应开票'), ('invd', '本期已开票'), ('ninv1', '期末未开票'),
           ('rev', '销售收入'), ('cogs', '销售成本'), ('gp', '毛利'), ('wl1', '往来止日'),
           ('act', '列应收'), ('k', '累计'), ('act_m', '列毛利'), ('k_m', '累计毛利'), ('act_i', '列发票'), ('k_i', '累计发票'),
           ('act_dg', '列代购'), ('k_dg', '累计代购'), ('any', '有往来'), ('k_any', '累计有往来')]
KDc = cols_of(KD_COLS)
KD_TEXT = {'name', 'contact', 'phone'}
KD_INT = {'i', 'term', 'need', 'dgopen', 'act', 'k', 'act_m', 'k_m', 'act_i', 'k_i', 'act_dg', 'k_dg', 'any', 'k_any'}


def build_kd(ws, r):
    C = KDc
    ws['A1'] = '客户底稿（隐藏）：每个客户一行，货款、代购、发票、毛利分开算；期间＝首页的起止日期'
    for k, h in KD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_KH - 1
    x, z, w, cg, dg = r.xs, r.zj, r.wt, r.cg, r.dg
    for i in range(1, N_KH + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        nmv = c('name')
        bill = lambda d: f'SUMIFS({x("amt_u")},{x("cus_i")},{i},{x("ok")},1,{upto(x("date_u"), d)})'
        cash = lambda d: f'SUMIFS({z("recv")},{z("cus_i")},{i},{upto(z("date_u"), d)})'
        adj = lambda d: f'SUMIFS({w("d_ar")},{w("pt")},1,{w("pi")},{i},{upto(w("date_u"), d)})'
        bal = lambda d: f'ROUND({c("open")}+{bill(d)}-{cash(d)}+{adj(d)},2)'
        pool = lambda d: (f'ROUND({c("dg0")}+SUMIFS({z("dgk")},{z("cus_i")},{i},{upto(z("date_u"), d)})'
                          f'+SUMIFS({w("d_dg")},{w("pt")},1,{w("pi")},{i},{upto(w("date_u"), d)}),2)')
        spent = lambda d: (f'ROUND(SUMIFS({cg("amt_u")},{cg("dcus")},{i},{cg("ok")},1,{upto(cg("date_u"), d)})'
                           f'+SUMIFS({dg("incf")},{dg("cus_i")},{i},{dg("d_u")},">0",{upto(dg("d_u"), d)}),2)')
        need = lambda d: (f'(SUMIFS({x("amt_u")},{x("cus_i")},{i},{x("ok")},1,{x("need_u")},1,{upto(x("date_u"), d)})'
                          f'+SUMIFS({cg("amt_u")},{cg("dcus")},{i},{cg("dneed")},1,{upto(cg("date_u"), d)})'
                          f'+SUMIFS({dg("incf")},{dg("cus_i")},{i},{dg("need_u")},1,{dg("d_u")},">0",{upto(dg("d_u"), d)}))')
        inv = lambda d: f'SUMIFS({r.xx("total")},{r.xx("party_i")},{i},{r.xx("use")},1,{upto(r.xx("date_u"), d)})'
        f = {
            'i': i,
            'name': f'=TRIM(INDEX({r.kh("name")},{i})&"")',
            'open': f'=IF({nmv}="",0,N(INDEX({r.kh("open")},{i})))',
            'dg0': f'=IF({nmv}="",0,N(INDEX({r.kh("dg0")},{i})))',
            'term': f'=N(INDEX({r.kh("term_u")},{i}))',
            'need': f'=N(INDEX({r.kh("need_u")},{i}))',
            'inv0o': f'=IF({nmv}="",0,N(INDEX({r.kh("inv0")},{i})))',
            'contact': f'=TRIM(INDEX({r.kh("contact")},{i})&"")',
            'phone': f'=TRIM(INDEX({r.kh("phone")},{i})&"")',
            'b0': '=' + bal('起前'), 'b1': '=' + bal('止日'), 'by': '=' + bal('年初点'),
            'sale': f'=ROUND({bill("止日")}-{bill("起前")},2)',
            'rcv': f'=ROUND({cash("止日")}-{cash("起前")},2)',
            'adjp': f'=ROUND({adj("止日")}-{adj("起前")},2)',
            'm1': '=' + cash('止日'),
            'a1': '=' + adj('止日'),
        }
        for tag in ('0', '30', '60', '90'):
            cut = f'(止日-{tag}-{c("term")})'
            f['u' + tag] = (f'=ROUND(MAX(0,IF(开账前+{c("term")}<=止日-{tag},{c("open")},0)+{bill(cut)}-({c("m1")}-{c("a1")})),2)')
        f.update({
            'nd': f'=ROUND(MAX(0,{c("b1")}-{c("u0")}),2)',
            'last': f'=_xlfn.MAXIFS({z("date_u")},{z("cus_i")},{i},{z("cls")},1,{upto(z("date_u"), "止日")})',
            'pool0': '=' + pool('起前'), 'pool1': '=' + pool('止日'), 'pooly': '=' + pool('年初点'),
            'sp0': '=' + spent('起前'), 'sp1': '=' + spent('止日'), 'spy': '=' + spent('年初点'),
            'dgb0': f'=ROUND({c("pool0")}-{c("sp0")},2)', 'dgb1': f'=ROUND({c("pool1")}-{c("sp1")},2)',
            'dgby': f'=ROUND({c("pooly")}-{c("spy")},2)',
            'dgin': f'=SUMIFS({z("dgk")},{z("cus_i")},{i},{z("dgk")},">0",{per(z("date_u"))})',
            'dgout': f'=-SUMIFS({z("dgk")},{z("cus_i")},{i},{z("dgk")},"<0",{per(z("date_u"))})',
            'dgbuy': f'=SUMIFS({cg("amt_u")},{cg("dcus")},{i},{cg("ok")},1,{per(cg("date_u"))})',
            'dginc': f'=SUMIFS({dg("incf")},{dg("cus_i")},{i},{per(dg("d_u"))})',
            'dgincn': f'=SUMIFS({dg("incn")},{dg("cus_i")},{i},{per(dg("d_u"))})',
            'dgadj': f'=SUMIFS({w("d_dg")},{w("pt")},1,{w("pi")},{i},{per(w("date_u"))})',
            'dgopen': f'=COUNTIFS(dd_cus,{i},dd_ok,1,dd_date,"<="&止日,dd_open,1)',
            'ninv0': f'=ROUND({c("inv0o")}+{need("起前")}-{inv("起前")},2)',
            'needp': f'=ROUND({need("止日")}-{need("起前")},2)',
            'invd': f'=ROUND({inv("止日")}-{inv("起前")},2)',
            'ninv1': f'=ROUND({c("ninv0")}+{c("needp")}-{c("invd")},2)',
            'rev': f'=SUMIFS({x("net")},{x("cus_i")},{i},{x("ok")},1,{per(x("date_u"))})',
            'cogs': f'=SUMIFS(dy_cost,dy_src,2,dy_pi,{i},{per("dy_date")})',
            'gp': f'=ROUND({c("rev")}-{c("cogs")},2)',
            'wl1': f'=INDEX(wd_b1,{i})',
        })
        nz = lambda k: f'ABS({c(k)})>0.005'
        f['act'] = f'=IF(AND({nmv}<>"",OR({nz("b0")},{nz("sale")},{nz("rcv")},{nz("adjp")},{nz("b1")})),1,0)'
        f['act_m'] = f'=IF(AND({nmv}<>"",OR({nz("rev")},{nz("cogs")})),1,0)'
        f['act_i'] = f'=IF(AND({nmv}<>"",OR({nz("ninv0")},{nz("needp")},{nz("invd")},{nz("ninv1")})),1,0)'
        f['act_dg'] = (f'=IF(AND({nmv}<>"",OR({nz("dgb0")},{nz("dgin")},{nz("dgout")},{nz("dgbuy")},{nz("dginc")},{nz("dgadj")},'
                       f'{nz("dgb1")},{c("dgopen")}>0)),1,0)')
        f['any'] = f'=IF(OR({c("act")}=1,{c("act_dg")}=1,INDEX(wd_act,{i})=1),1,0)'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        for a_, k_ in (('act', 'k'), ('act_m', 'k_m'), ('act_i', 'k_i'), ('act_dg', 'k_dg'), ('any', 'k_any')):
            f[k_] = f'={prev(k_)}+{c(a_)}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in KD_TEXT else INT if k in KD_INT else DATE if k == 'last' else MONEY)
    for k, _ in KD_COLS:
        nm(f'kd_{k}', loc(ws.title, C[k], D0, last))
    widths(ws, {C['name']: 16})


# ===================================================================================== 供应商底稿
GD_COLS = [('i', '序'), ('name', '名称'), ('open', '期初货款'), ('term', '账期'), ('need', '票种'), ('inv0o', '期初未收票'),
           ('contact', '联系人'), ('phone', '电话'),
           ('b0', '货款起前'), ('b1', '货款止日'), ('by', '货款年初'), ('pown', '本期自营采购'), ('pdg', '本期代购采购'), ('pay', '本期付款'),
           ('adjp', '本期调整'), ('m1', '付款止日'), ('a1', '调整止日'), ('u0', '到期没付'), ('u30', '到期30'), ('u60', '到期60'),
           ('u90', '到期90'), ('nd', '未到期'), ('last', '最近付款'),
           ('ninv0', '期初未收票'), ('needp', '本期应收票'), ('invd', '本期已收票'), ('ninv1', '期末未收票'), ('wl1', '往来止日'),
           ('act', '列应付'), ('k', '累计'), ('act_i', '列发票'), ('k_i', '累计发票'), ('any', '有往来'), ('k_any', '累计有往来')]
GDc = cols_of(GD_COLS)
GD_TEXT = {'name', 'need', 'contact', 'phone'}
GD_INT = {'i', 'term', 'act', 'k', 'act_i', 'k_i', 'any', 'k_any'}


def build_gd(ws, r):
    C = GDc
    ws['A1'] = '供应商底稿（隐藏）：每个供应商一行（货款含代购采购）；期间＝首页的起止日期'
    for k, h in GD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_GY - 1
    x, z, w = r.cg, r.zj, r.wt
    for i in range(1, N_GY + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        nmv = c('name')
        bill = lambda d: f'SUMIFS({x("amt_u")},{x("sup_i")},{i},{x("ok")},1,{upto(x("date_u"), d)})'
        cash = lambda d: f'SUMIFS({z("paid")},{z("sup_i")},{i},{upto(z("date_u"), d)})'
        adj = lambda d: f'SUMIFS({w("d_ap")},{w("pt")},2,{w("pi")},{i},{upto(w("date_u"), d)})'
        bal = lambda d: f'ROUND({c("open")}+{bill(d)}-{cash(d)}+{adj(d)},2)'
        need = lambda d: f'SUMIFS({x("amt_u")},{x("sup_i")},{i},{x("need")},1,{upto(x("date_u"), d)})'
        inv = lambda d: f'SUMIFS({r.jx("total")},{r.jx("party_i")},{i},{r.jx("use")},1,{upto(r.jx("date_u"), d)})'
        f = {
            'i': i,
            'name': f'=TRIM(INDEX({r.gy("name")},{i})&"")',
            'open': f'=IF({nmv}="",0,N(INDEX({r.gy("open")},{i})))',
            'term': f'=N(INDEX({r.gy("term_u")},{i}))',
            'need': f'=INDEX({r.gy("need_u")},{i})&""',
            'inv0o': f'=IF({nmv}="",0,N(INDEX({r.gy("inv0")},{i})))',
            'contact': f'=TRIM(INDEX({r.gy("contact")},{i})&"")',
            'phone': f'=TRIM(INDEX({r.gy("phone")},{i})&"")',
            'b0': '=' + bal('起前'), 'b1': '=' + bal('止日'), 'by': '=' + bal('年初点'),
            'pown': f'=SUMIFS({x("amt_u")},{x("sup_i")},{i},{x("own")},1,{per(x("date_u"))})',
            'pdg': f'=SUMIFS({x("amt_u")},{x("sup_i")},{i},{x("ok")},1,{x("dg_i")},">0",{per(x("date_u"))})',
            'pay': f'=ROUND({cash("止日")}-{cash("起前")},2)',
            'adjp': f'=ROUND({adj("止日")}-{adj("起前")},2)',
            'm1': '=' + cash('止日'),
            'a1': '=' + adj('止日'),
        }
        for tag in ('0', '30', '60', '90'):
            cut = f'(止日-{tag}-{c("term")})'
            f['u' + tag] = (f'=ROUND(MAX(0,IF(开账前+{c("term")}<=止日-{tag},{c("open")},0)+{bill(cut)}-({c("m1")}-{c("a1")})),2)')
        f.update({
            'nd': f'=ROUND(MAX(0,{c("b1")}-{c("u0")}),2)',
            'last': f'=_xlfn.MAXIFS({z("date_u")},{z("sup_i")},{i},{z("cls")},2,{upto(z("date_u"), "止日")})',
            'ninv0': f'=ROUND({c("inv0o")}+{need("起前")}-{inv("起前")},2)',
            'needp': f'=ROUND({need("止日")}-{need("起前")},2)',
            'invd': f'=ROUND({inv("止日")}-{inv("起前")},2)',
            'ninv1': f'=ROUND({c("ninv0")}+{c("needp")}-{c("invd")},2)',
            'wl1': f'=INDEX(wd_b1,{N_KH + i})',
        })
        nz = lambda k: f'ABS({c(k)})>0.005'
        f['act'] = f'=IF(AND({nmv}<>"",OR({nz("b0")},{nz("pown")},{nz("pdg")},{nz("pay")},{nz("adjp")},{nz("b1")})),1,0)'
        f['act_i'] = f'=IF(AND({nmv}<>"",OR({nz("ninv0")},{nz("needp")},{nz("invd")},{nz("ninv1")})),1,0)'
        f['any'] = f'=IF(OR({c("act")}=1,INDEX(wd_act,{N_KH + i})=1),1,0)'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        for a_, k_ in (('act', 'k'), ('act_i', 'k_i'), ('any', 'k_any')):
            f[k_] = f'={prev(k_)}+{c(a_)}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in GD_TEXT else INT if k in GD_INT else DATE if k == 'last' else MONEY)
    for k, _ in GD_COLS:
        nm(f'gd2_{k}', loc(ws.title, C[k], D0, last))
    widths(ws, {C['name']: 16})


# ===================================================================================== 往来底稿（客户、供应商、其他单位的往来款）
WD_COLS = [('i', '序'), ('typ', '单位类'), ('j', '单位序'), ('name', '名称'), ('open', '期初往来'), ('b0', '起前'), ('up', '本期增加'),
           ('dn', '本期减少'), ('adj', '本期调整'), ('b1', '止日'), ('by', '年初'), ('act', '列'), ('k', '累计')]
WDc = cols_of(WD_COLS)


def build_wd(ws, r):
    C = WDc
    ws['A1'] = (f'往来底稿（隐藏）：往来款每个单位一行（1～{N_KH} 客户、{N_KH + 1}～{N_KH + N_GY} 供应商、后面是其他往来单位）；'
                '正数＝对方欠我们（其他应收），负数＝我们欠对方（其他应付）')
    for k, h in WD_COLS:
        head(ws, 5, C[k], h, helper=True)
    z, w = r.zj, r.wt
    rr = D0
    for typ, n, names, opens in ((1, N_KH, r.kh('name'), r.kh('wl0')), (2, N_GY, r.gy('name'), r.gy('wl0')),
                                 (3, N_OT, r.ot('name'), r.ot('open'))):
        for j in range(1, n + 1):
            c = lambda k: f'{C[k]}{rr}'
            bal = lambda d: (f'ROUND({c("open")}+SUMIFS({z("wl")},{z("pt")},{typ},{z("pi")},{j},{upto(z("date_u"), d)})'
                             f'+SUMIFS({w("d_wl")},{w("pt")},{typ},{w("pi")},{j},{upto(w("date_u"), d)}),2)')
            f = {
                'i': rr - D0 + 1, 'typ': typ, 'j': j,
                'name': f'=TRIM(INDEX({names},{j})&"")',
                'open': f'=IF({c("name")}="",0,N(INDEX({opens},{j})))',
                'b0': '=' + bal('起前'), 'b1': '=' + bal('止日'), 'by': '=' + bal('年初点'),
                'up': f'=SUMIFS({z("wl")},{z("pt")},{typ},{z("pi")},{j},{z("wl")},">0",{per(z("date_u"))})',
                'dn': f'=-SUMIFS({z("wl")},{z("pt")},{typ},{z("pi")},{j},{z("wl")},"<0",{per(z("date_u"))})',
                'adj': f'=SUMIFS({w("d_wl")},{w("pt")},{typ},{w("pi")},{j},{per(w("date_u"))})',
            }
            nz = lambda k: f'ABS({c(k)})>0.005'
            f['act'] = f'=IF(AND({c("name")}<>"",OR({nz("b0")},{nz("up")},{nz("dn")},{nz("adj")},{nz("b1")})),1,0)'
            f['k'] = f'={"0" if rr == D0 else C["k"] + str(rr - 1)}+{c("act")}'
            for k, v in f.items():
                helper(ws, rr, C[k], v, None if k == 'name' else INT if k in ('i', 'typ', 'j', 'act', 'k') else MONEY)
            rr += 1
    for k, _ in WD_COLS:
        nm(f'wd_{k}', loc(WD, C[k], D0, rr - 1))
    widths(ws, {C['name']: 16})


# ===================================================================================== 代购底稿
DD_COLS = [('i', '序'), ('ok', '有效'), ('no', '代购单号'), ('cus', '客户序'), ('party', '客户'), ('date', '下单日期'), ('content', '内容'),
           ('mode', '计费方式'), ('need', '要票'), ('d_u', '交付日'), ('cancel', '取消'), ('incf', '收益'), ('incn', '收益不含税'),
           ('c0', '采购起前'), ('c1', '采购止日'), ('i0', '收益起前'), ('i1', '收益止日'), ('ch0', '应扣起前'), ('ch1', '应扣止日'),
           ('prev1', '前面的应扣'), ('paid1', '已用预付款扣'), ('due1', '待客户补'), ('state', '进度'), ('open', '进行中'),
           ('act', '列'), ('k', '累计')]
DDc = cols_of(DD_COLS)
DD_TEXT = {'no', 'party', 'content', 'mode', 'state'}
DD_INT = {'i', 'ok', 'cus', 'need', 'cancel', 'open', 'act', 'k'}
DD_DATE = {'date', 'd_u'}


def build_dd(ws, r):
    C = DDc
    ws['A1'] = '代购底稿（隐藏）：每张代购单一行：起始日前一天、截止日的已采购、收益、应扣客户款，截止日按单的先后用客户的代购款扣'
    for k, h in DD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_DG - 1
    cg = r.cg
    for i in range(1, N_DG + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        e = lambda k: f'INDEX({r.dg(k)},{i})'
        ok = c('ok')
        buy = lambda d: f'SUMIFS({cg("amt_u")},{cg("dg_i")},{i},{cg("ok")},1,{upto(cg("date_u"), d)})'
        prev = '0' if i == 1 else (f'SUMIFS(${C["ch1"]}${D0}:{C["ch1"]}{rr - 1},${C["cus"]}${D0}:{C["cus"]}{rr - 1},{c("cus")},'
                                   f'${C["ok"]}${D0}:{C["ok"]}{rr - 1},1)')
        f = {
            'i': i,
            'ok': f'=N({e("ok")})',
            'no': f'=IF({ok}=0,"",{e("no")}&"")',
            'cus': f'=IF({ok}=0,0,N({e("cus_i")}))',
            'party': f'=IF({ok}=0,"",{e("cus")}&"")',
            'date': f'=IF({ok}=0,0,N({e("date_u")}))',
            'content': f'=IF({ok}=0,"",{e("content")}&"")',
            'mode': f'=IF({ok}=0,"",{e("mode")}&"")',
            'need': f'=IF({ok}=0,0,N({e("need_u")}))',
            'd_u': f'=IF({ok}=0,0,N({e("d_u")}))',
            'cancel': f'=IF({ok}=0,0,IF(TRIM({e("status")}&"")="取消",1,0))',
            'incf': f'=IF({ok}=0,0,N({e("incf")}))',
            'incn': f'=IF({ok}=0,0,N({e("incn")}))',
            'c0': f'=IF({ok}=0,0,{buy("起前")})',
            'c1': f'=IF({ok}=0,0,{buy("止日")})',
            'i0': f'=IF(AND({c("d_u")}>0,{c("d_u")}<=起前),{c("incf")},0)',
            'i1': f'=IF(AND({c("d_u")}>0,{c("d_u")}<=止日),{c("incf")},0)',
            'ch0': f'=ROUND({c("c0")}+{c("i0")},2)',
            'ch1': f'=ROUND({c("c1")}+{c("i1")},2)',
            'prev1': f'={prev}',
            'paid1': f'=IF(OR({ok}=0,{c("ch1")}<=0),0,ROUND(MAX(0,MIN({c("ch1")},INDEX(kd_pool1,MAX(1,{c("cus")}))-{c("prev1")})),2))',
            'due1': f'=ROUND({c("ch1")}-{c("paid1")},2)',
            'state': (f'=IF({ok}=0,"",IF({c("cancel")}=1,"已取消",IF(AND({c("d_u")}>0,{c("d_u")}<=止日),"已交付"&IF({c("due1")}>0.005,"，待客户补款",""),'
                      f'IF(ABS({c("c1")})>0.005,"采购中","还没采购"))))'),
            'open': f'=IF(AND({ok}=1,{c("cancel")}=0,OR({c("d_u")}=0,{c("d_u")}>止日)),1,0)',
        }
        f['act'] = (f'=IF(AND({ok}=1,{c("date")}<=止日,OR(ABS({c("ch1")}-{c("ch0")})>0.005,ABS({c("due1")})>0.005,'
                    f'AND({c("cancel")}=0,OR({c("d_u")}=0,{c("d_u")}>起前)))),1,0)')
        f['k'] = f'={"0" if i == 1 else C["k"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in DD_TEXT else INT if k in DD_INT else DATE if k in DD_DATE else MONEY)
    for k, _ in DD_COLS:
        nm(f'dd_{k}', loc(ws.title, C[k], D0, last))
    widths(ws, {C['no']: 12, C['party']: 14})
