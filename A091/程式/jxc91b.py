"""A091 book 1 (进销存): the hidden calculation sheets.
  列表      期初库存、往来单位、运输平台 helpers, the resolved dates (开账, 汇总起/止, 对账…), drop-down lists
  入库计算  one row per 入库明细 row: 到场日期, 供应商序, 含税煤款, 含税运费, 问题码, keys for the sums
  库存计算  one row per 供应商: 期初, period sums for 进销存汇总表 / 库存日报 (起始 … 截止), list flags
  出库计算  one row per 出库 row (block = 列次, cost read back from the sorted part) + the sorted moving-average part
  批次计算  one row per 列次: dates, 收货单位, 合同单价, 出库吨位, cost, the 销售管理 row, 收入/状态, 毛利, 损耗
  销售计算  one row per 销售管理 row: which 批次, problems"""
from openpyxl.utils import get_column_letter as CL
from base91 import *
from jxc91a import CK_KEYS, CK_SORT, PC_KEYS, XG_KEYS, ck_col, pc_col, xg_col

B1 = 1
TYPES = '{"含税","含税到场","不含税","不含税到场"}'
RULES = '{"矿发","站收","较小"}'
CKT = '{"销售","调出","损耗"}'


def col_rng(sheet, c, r1, r0=R0):
    return f"'{sheet}'!${c}${r0}:${c}${r1}"


RKG = col_rng(RK, RKc['gw'], RK1)          # 站收净重 (库存数量)
RKF = col_rng(RK, RKc['fw'], RK1)          # 矿发净重
RKL = col_rng(RK, RKc['heat'], RK1)
RKS = col_rng(RK, RKc['s'], RK1)


# ===================================================================== 列表
def build_lb(ws):
    ws.sheet_state = 'hidden'
    ws['A1'] = '列表（下拉清单、期初库存、往来单位、平台、日期）'
    ws['A1'].font = F_SECTION
    Q = q(QK)

    def qk_row(i, rr, c):
        r = R0 + i - 1
        a, b_, c_, d_, e_, f_ = (f'{Q}${QKc[k]}{r}' for k in ('name', 'qty', 'price', 'amt', 'fprice', 'famt'))
        return {'k': f'={idx_of(a, "供应商名")}', 'q': f'=N({b_})',
                'c': f'=ROUND(IF(ISNUMBER({d_}),{d_},N({b_})*N({c_})),2)',
                'f': f'=ROUND(IF(ISNUMBER({f_}),{f_},N({b_})*N({e_})),2)',
                'bad': f'=IF(AND({tr(a)}<>"",{c("k")}=0),1,0)'}
    table(ws, 'qk', ['k', 'q', 'c', 'f', 'bad'], N_QK, qk_row, B1, c0=1)
    W = q(WL)

    def wl_row(i, rr, c):
        r = R0 + i - 1
        a, b_ = f'{W}$A{r}', f'{W}$B{r}'
        first = f'{W}$A${R0}:$A{r}'
        return {'name': f'={tr(a)}', 't': f'=IFERROR(MATCH({tr(b_)},{{{",".join(chr(34) + t + chr(34) for t in WL_TYPES)}}},0),0)',
                'dup': f'=IF({c("name")}="",0,IF(COUNTIF({first},{esc(c("name"))})>1,1,0))',
                'f': f'=IF(AND({c("name")}<>"",{c("dup")}=0,COUNTIFS(批次_cus_i,{i},批次_f_sh,1)>0),1,0)',
                'c': f'={c("f")}' if i == 1 else f'={c("f")}+{CL(11)}{rr - 1}'}
    table(ws, 'wl', ['name', 't', 'dup', 'f', 'c'], N_WL, wl_row, B1, c0=7, text_keys=('name',))
    J = q(JC)

    def pt_row(i, rr, c):
        r = JR0 + i - 1
        g, h, i_ = (f'{J}${PTc[k]}{r}' for k in ('name', 'rate', 'party'))
        pname = f'IF({tr(i_)}="",{tr(g)},{tr(i_)})'
        return {'rate': f'=IF(ISNUMBER({h}),{h},默认费率)',
                'party': f'=IF({tr(g)}="",0,{idx_of(pname, "往来名")})'}
    table(ws, '平台', ['rate', 'party'], N_PT, pt_row, B1, c0=13)

    def mz_row(i, rr, c):
        nm_ = f'{J}$D{JR0 + i - 1}' if i <= N_MZ else '"（其他）"'
        act = (f'SUMIFS(kc_eq,kc_kind_i,{i})<>0,SUMIFS(kc_iq_d,kc_kind_i,{i})<>0,SUMIFS(kc_oq_d,kc_kind_i,{i})<>0,'
               f'SUMIFS(kc_inq,kc_kind_i,{i})<>0,SUMIFS(kc_outq,kc_kind_i,{i})<>0')
        return {'name': f'={tr(nm_)}' if i <= N_MZ else '="（其他）"',
                'f': f'=IF(OR({act}),1,0)',
                'c': f'={c("f")}' if i == 1 else f'={c("f")}+{CL(18)}{rr - 1}'}
    table(ws, 'mz', ['name', 'f', 'c'], N_MZ + 1, mz_row, B1, c0=16, text_keys=('name',))
    # scalars
    H, D_ = q(HZ), q(DZ)
    items = [
        ('开账', f'=IF({isdate("开账日")},INT(开账日),DATE(2026,1,1))', DATE_CN),
        ('最后到场', f'=IFERROR(_xlfn.MAXIFS(rk_dk,rk_dk,"<"&{BIG}),0)', DATE_CN),
        ('最后出库', f'=IFERROR(_xlfn.MAXIFS(ck_okd,ck_okd,"<"&{BIG}),0)', DATE_CN),
        ('最后日', '=MAX(最后到场,最后出库,开账)', DATE_CN),
        ('汇总止', f'=IF({isdate(H + "$D$2")},INT({H}$D$2),最后日)', DATE_CN),
        ('汇总起', f'=MAX(开账,IF({isdate(H + "$B$2")},INT({H}$B$2),DATE(YEAR(汇总止),MONTH(汇总止),1)))', DATE_CN),
        ('汇总n1', '=MAX(kc_c1)', '0'), ('汇总n2', '=MAX(kc_c2)', '0'), ('汇总n3', '=MAX(kc_c3)', '0'), ('汇总n4', '=MAX(kc_c4)', '0'),
        ('日报n1', '=MAX(mz_c)', '0'), ('日报n2', '=MAX(kc_rk5)', '0'), ('日报n3', '=MAX(批次_c_rb)', '0'),
        ('损耗n1', '=MAX(批次_c_sh)', '0'), ('损耗n2', '=MAX(wl_c)', '0'), ('损耗n4', '=MAX(批次_c_ls)', '0'),
        ('批次数', '=MAX(批次_cnt)', '0'),
        ('对账k', f'={idx_of(D_ + "$B$3", "供应商名")}', '0'),
        ('对账止', f'=IF({isdate(D_ + "$F$3")},INT({D_}$F$3),汇总止)', DATE_CN),
        ('对账起', f'=IF({isdate(D_ + "$D$3")},INT({D_}$D$3),DATE(YEAR(对账止),MONTH(对账止),1))', DATE_CN),
        ('对账天数', f'=MAX(0,MIN({N_DAYS},对账止-对账起+1))', '0'),
        ('对账日', f'=IF({isdate(D_ + "$H$3")},INT({D_}$H$3),对账止)', DATE_CN),
        ('对账名', f'=IF(对账k=0,"",INDEX(kc_name,对账k))', GEN),
    ]
    hidden_names(ws, items, 'X', 'Y', B1, row0=2)
    widths(ws, {'X': 14, 'Y': 14})
    for name, ref in (('L_供应商', '供应商名'), ('L_往来', '往来名'), ('L_煤种', '煤种名'), ('L_平台', '平台名')):
        nm(name, NAMES[ref][1], B1)
    nm('L_批次', f"OFFSET('{PCJ}'!${pc_col('label')}${D0},0,0,MAX(1,批次数),1)", B1)


# ===================================================================== 入库计算
def build_rkj(ws):
    ws.sheet_state = 'hidden'
    X = q(RK)

    def row(i, rr, c):
        r = R0 + i - 1
        x = {k: f'{X}${RKc[k]}{r}' for k in RKc}
        e0 = f'AND({x["no"]}="",{x["sup"]}="",{x["fw"]}="",{x["gw"]}="",{x["time"]}="",{x["date"]}="")'
        ctc = (f'IF({tr(x["ct"])}<>"",IFERROR(MATCH({tr(x["ct"])},{TYPES},0),0),IF({c("k")}>0,INDEX(kc_ct0,{c("k")}),1))')
        rule = f'IF({c("k")}>0,INDEX(kc_rule,{c("k")}),1)'
        sq = f'IF(ISNUMBER({x["sq"]}),{x["sq"]},CHOOSE({rule},N({x["fw"]}),N({x["gw"]}),MIN(N({x["fw"]}),N({x["gw"]}))))'
        rate = f'IF(ISNUMBER({x["rate"]}),{x["rate"]},IF({c("pf")}>0,INDEX(平台_rate,{c("pf")}),默认费率))'
        mn = f'MIN(N({x["fw"]}),N({x["gw"]}))'
        a = x['no']
        fdate = (f'IF({tr(x["fdate"])}<>"",IF({datev(x["fdate"])}>0,{datev(x["fdate"])},{c("d")}),'
                 f'IF(AND(LEFT({a},2)="YD",MID({a},7,1)="-",MID({a},10,1)="-"),'
                 f'IFERROR(DATE(MID({a},3,4),MID({a},8,2),MID({a},11,2)),{c("d")}),{c("d")}))')
        dup = 'FALSE' if r == R0 else f'AND({tr(a)}<>"",COUNTIF({X}${RKc["no"]}${R0}:${RKc["no"]}{r - 1},{esc(tr(a))})>0)'
        pcs = codechain([
            (dup, 5), (f'{tr(x["sup"])}=""', 1), (f'{c("k")}=0', 2), (f'{c("d")}=0', 3),
            (f'OR(NOT(ISNUMBER({x["gw"]})),N({x["gw"]})<=0)', 4), (f'NOT(ISNUMBER({x["fw"]}))', 7), (f'{ctc}=0', 6),
            (f'{c("d")}<开账', -1), (f'AND(NOT(ISNUMBER({x["price"]})),NOT(ISNUMBER({x["amt"]})))', 51),
            (f'AND({tr(x["frt"])}="",N({x["fprice"]})>0)', 52), (f'AND(OR(N({x["fprice"]})>0,{c("fr")}>0),{c("pf")}=0)', 53),
            (f'{c("pf")}=-1', 54), (f'AND(OR({ctc}=2,{ctc}=4),{c("fr")}>0)', 55)])
        return {
            'd': f'=IF({e0},0,IF({tr(x["date"])}<>"",{datev(x["date"])},{datev(x["time"])}))',
            'k': f'=IF({e0},0,{idx_of(x["sup"], "供应商名")})',
            'amt': f'=IF({e0},0,ROUND(IF(ISNUMBER({x["amt"]}),{x["amt"]},N({x["price"]})*{sq})*IF(OR({ctc}=3,{ctc}=4),1+税率,1),2))',
            'fr': (f'=IF({e0},0,IF({tr(x["frt"])}<>"",ROUND({num(x["frt"])},2),'
                   f'IF(N({x["fprice"]})>0,ROUND(N({x["fprice"]})*{mn}*(1+{rate}),2),0)))'),
            'drv': f'=IF({e0},0,ROUND(N({x["fprice"]})*{mn},2))',
            'pt': f'=IF({c("k")}>0,INDEX(kc_party,{c("k")}),0)',
            'pf': f'=IF({e0},0,IF({tr(x["plat"])}="",0,IFERROR(MATCH({esc(tr(x["plat"]))},平台名,0),-1)))',
            'pc': f'=IF({e0},0,{pcs})',
            'dk': f'=IF(AND({c("d")}>0,OR({c("pc")}=0,{c("pc")}>=50)),{c("d")},{BIG})',
            'dkey': f'=IF(AND({c("d")}>0,OR({c("pc")}=0,{c("pc")}>=50,{c("pc")}=-1)),{c("k")}*100000+{c("d")},0)',
            'fkey': f'=IF({c("dkey")}=0,0,{c("k")}*100000+{fdate})',
        }
    table(ws, 'rk', ['d', 'k', 'amt', 'fr', 'drv', 'pt', 'pf', 'pc', 'dk', 'dkey', 'fkey'], N_RK, row, B1,
          fmts={'d': '0', 'dk': '0', 'dkey': '0', 'fkey': '0'}, title_text='入库计算（一行对入库明细一行）')


# ===================================================================== 库存计算（一个供应商一行）
KC_KEYS = ['name', 'ok', 'kind', 'kind_i', 'party', 'ct0', 'rule', 'q0', 'c0', 'f0', 'heat0', 's0', 'ash0',
           'iq_s', 'ic_s', 'if_s', 'iq_e', 'ic_e', 'if_e', 'iq_d', 'it_d', 'it_p', 'ifw_p', 'heat_p', 's_p',
           'oq_s', 'oc_s', 'of_s', 'oq_e', 'oc_e', 'of_e', 'oq_d',
           'bq', 'bc', 'bf', 'inq', 'inc', 'inf', 'outq', 'outc', 'outf', 'eq', 'ec', 'ef', 'yq',
           'heat', 's', 'ash', 'f1', 'c1', 'f2', 'c2', 'f3', 'c3', 'f4', 'c4', 'f5', 'key5', 'rk5']


def build_kcj(ws):
    ws.sheet_state = 'hidden'
    G = q(GY)
    S, E = '汇总起', '汇总止'

    def row(i, rr, c):
        r = R0 + i - 1
        g = {k: f'{G}${GYc[k]}{r}' for k in GYc}
        ok = c('ok')
        si = lambda body, z='0': f'=IF({ok}=0,{z},{body})'
        rin = lambda rng_, cond: f'SUMIFS({rng_},rk_k,{i},{cond})'
        rout = lambda rng_, cond: f'SUMIFS({rng_},ck_k,{i},{cond})'
        prev = lambda k: f'{CL(1 + KC_KEYS.index(k))}{rr - 1}'
        cum = lambda f_: f'={c(f_)}' if i == 1 else f'={c(f_)}+{prev("c" + f_[1:])}'
        per = f'rk_dk,">="&{S},rk_dk,"<="&{E}'
        pname = f'IF({tr(g["party"])}="",{tr(g["name"])},{tr(g["party"])})'
        f = {
            'name': f'={tr(g["name"])}',
            'ok': f'=IF({c("name")}="",0,IF(COUNTIF({G}$A${R0}:$A{r},{esc(c("name"))})>1,0,1))',
            'kind': f'={tr(g["kind"])}',
            'kind_i': f'=IF({ok}=0,0,IF({c("kind")}="",{N_MZ + 1},IFERROR(MATCH({esc(c("kind"))},煤种名,0),{N_MZ + 1})))',
            'party': f'=IF({ok}=0,0,{idx_of(pname, "往来名")})',
            'ct0': f'=IF({tr(g["ct"])}="",1,IFERROR(MATCH({tr(g["ct"])},{TYPES},0),0))',
            'rule': f'=IF({tr(g["rule"])}="",1,IFERROR(MATCH({tr(g["rule"])},{RULES},0),1))',
            'q0': si(f'SUMIFS(qk_q,qk_k,{i})'), 'c0': si(f'SUMIFS(qk_c,qk_k,{i})'), 'f0': si(f'SUMIFS(qk_f,qk_k,{i})'),
            'heat0': f'=IF(ISNUMBER({g["heat"]}),{g["heat"]},"")', 's0': f'=IF(ISNUMBER({g["s"]}),{g["s"]},"")',
            'ash0': f'=IF(ISNUMBER({g["ash"]}),{g["ash"]},"")',
            'iq_s': si(rin(RKG, f'rk_dk,"<"&{S}')), 'ic_s': si(rin('rk_amt', f'rk_dk,"<"&{S}')),
            'if_s': si(rin('rk_fr', f'rk_dk,"<"&{S}')),
            'iq_e': si(rin(RKG, f'rk_dk,"<="&{E}')), 'ic_e': si(rin('rk_amt', f'rk_dk,"<="&{E}')),
            'if_e': si(rin('rk_fr', f'rk_dk,"<="&{E}')),
            'iq_d': si(rin(RKG, f'rk_dk,{E}')), 'it_d': si(f'COUNTIFS(rk_k,{i},rk_dk,{E})'),
            'it_p': si(f'COUNTIFS(rk_k,{i},{per})'), 'ifw_p': si(rin(RKF, per)),
            'heat_p': si(f'IFERROR(SUMIFS({RKL},rk_k,{i},{per})/COUNTIFS(rk_k,{i},{per},{RKL},">0"),"")', '""'),
            's_p': si(f'IFERROR(SUMIFS({RKS},rk_k,{i},{per})/COUNTIFS(rk_k,{i},{per},{RKS},">0"),"")', '""'),
            'oq_s': si(rout('ck_q', f'ck_okd,"<"&{S}')), 'oc_s': si(rout('ck_ccost', f'ck_okd,"<"&{S}')),
            'of_s': si(rout('ck_cfrt', f'ck_okd,"<"&{S}')),
            'oq_e': si(rout('ck_q', f'ck_okd,"<="&{E}')), 'oc_e': si(rout('ck_ccost', f'ck_okd,"<="&{E}')),
            'of_e': si(rout('ck_cfrt', f'ck_okd,"<="&{E}')),
            'oq_d': si(rout('ck_q', f'ck_okd,{E}')),
            'bq': f'={c("q0")}+{c("iq_s")}-{c("oq_s")}', 'bc': f'={c("c0")}+{c("ic_s")}-{c("oc_s")}',
            'bf': f'={c("f0")}+{c("if_s")}-{c("of_s")}',
            'inq': f'={c("iq_e")}-{c("iq_s")}', 'inc': f'={c("ic_e")}-{c("ic_s")}', 'inf': f'={c("if_e")}-{c("if_s")}',
            'outq': f'={c("oq_e")}-{c("oq_s")}', 'outc': f'={c("oc_e")}-{c("oc_s")}', 'outf': f'={c("of_e")}-{c("of_s")}',
            'eq': f'={c("q0")}+{c("iq_e")}-{c("oq_e")}', 'ec': f'={c("c0")}+{c("ic_e")}-{c("oc_e")}',
            'ef': f'={c("f0")}+{c("if_e")}-{c("of_e")}', 'yq': f'={c("eq")}-{c("iq_d")}+{c("oq_d")}',
            'heat': f'=IF(N({c("heat_p")})>0,{c("heat_p")},N({c("heat0")}))', 's': f'=IF(N({c("s_p")})>0,{c("s_p")},N({c("s0")}))',
            'ash': f'=N({c("ash0")})',
            'f1': f'=IF(AND({ok}=1,OR(ABS({c("bq")})>0.005,ABS({c("bc")}+{c("bf")})>0.005)),1,0)',
            'f2': f'=IF(AND({ok}=1,{c("it_p")}>0),1,0)',
            'f3': f'=IF(AND({ok}=1,OR(ABS({c("outq")})>0.005,ABS({c("outc")}+{c("outf")})>0.005)),1,0)',
            'f4': f'=IF(AND({ok}=1,OR(ABS({c("eq")})>0.005,ABS({c("ec")}+{c("ef")})>0.005)),1,0)',
            'f5': f'=IF(AND({ok}=1,OR(ABS({c("eq")})>0.005,{c("it_d")}>0,ABS({c("oq_d")})>0.005)),1,0)',
            'key5': f'=IF({c("f5")}=1,{c("kind_i")}*1000+{i},"")',
            'rk5': f'=IF({c("f5")}=1,COUNTIF(kc_key5,"<"&{c("key5")})+1,0)',
        }
        for s_ in ('1', '2', '3', '4'):
            f['c' + s_] = cum('f' + s_)
        return f
    table(ws, 'kc', KC_KEYS, N_GY, row, B1, text_keys=('name', 'kind'), title_text='库存计算（一个供应商一行）')


# ===================================================================== 出库计算
def build_ckj(ws):
    ws.sheet_state = 'hidden'
    Y = q(CK)
    N = CK1

    def rowa(i, rr, c):
        r = R0 + i - 1
        y = {k: f'{Y}${CKc[k]}{r}' for k in CKc}
        hdv = lambda k: f'INDEX({Y}${CKc[k]}${R0}:${CKc[k]}${N},{c("hd")})'
        prev = lambda k: f'{ck_col(k)}{rr - 1}'
        mism = 'OR(' + ','.join(f'AND({tr(y[k])}<>"",{tr(y[k])}<>{tr(hdv(k))})' for k in ('ship', 'cus', 'ctr', 'typ')) + ')'
        bi = c('b')
        pdd = '""' if i == 1 else prev('dd')
        pcs = codechain([
            (f'{bi}=0', 1), (f'AND({c("dv")}<>"",N({c("dv")})=0)', 4), (f'N({c("dd")})=0', 4),
            (f'OR({tr(y["sup"])}="",{c("k")}=0)', 2), (f'{c("q")}<=0', 3), (f'N({c("dd")})<开账', 5), (f'{c("typ")}=0', 6),
            (f'AND(INDEX(批次_cus2,{bi})<>"",INDEX(批次_cus_i,{bi})=0)', 7), (f'{c("neg")}=1', 51),
            (f'AND({c("st")}=0,{mism})', 52), (f'AND({c("typ")}=1,INDEX(批次_cus2,{bi})="")', 53)])
        return {
            'e': f'=IF(AND({y["date"]}="",{y["sup"]}="",{y["qty"]}="",{y["lie"]}=""),0,1)',
            'dv': f'=IF({tr(y["date"])}="","",{datev(y["date"])})',
            'st': f'=IF({c("e")}=0,0,IF({tr(y["lie"])}<>"",1,IF(AND({c("dv")}<>"",{c("dv")}<>{pdd}),1,0)))',
            'b': f'=IF({c("e")}=0,0,{c("st")})' if i == 1 else f'=IF({c("e")}=0,{prev("b")},{prev("b")}+{c("st")})',
            'dd': (f'=IF({c("e")}=0,"",IF({c("dv")}<>"",{c("dv")},""))' if i == 1 else
                   f'=IF({c("e")}=0,{prev("dd")},IF(AND({c("st")}=1,{c("dv")}<>""),{c("dv")},{prev("dd")}))'),
            'hd': f'=IF({c("st")}=1,{i},0)' if i == 1 else f'=IF({c("st")}=1,{i},{prev("hd")})',
            'k': f'=IF({c("e")}=0,0,{idx_of(y["sup"], "供应商名")})',
            'q': f'=IF({c("e")}=0,0,N({y["qty"]}))',
            'typ': f'=IF(OR({c("e")}=0,{bi}=0),0,INDEX(批次_typ,{bi}))',
            'ok': f'=IF(AND({c("e")}=1,{bi}>0,N({c("dd")})>=开账,{c("k")}>0,{c("q")}>0,{c("typ")}>0),1,0)',
            'okd': f'=IF({c("ok")}=1,{c("dd")},{BIG})',
            'sk': f'=IF({c("ok")}=1,{c("dd")}*10000+{i},"")',
            'rk': f'=IF({c("ok")}=1,COUNTIF(ck_sk,"<"&{c("sk")})+1,0)',
            'ccost': f'=IF({c("rk")}=0,0,INDEX(cs_cc,{c("rk")}))',
            'cfrt': f'=IF({c("rk")}=0,0,INDEX(cs_cf,{c("rk")}))',
            'neg': f'=IF({c("rk")}=0,0,INDEX(cs_neg_,{c("rk")}))',
            'pc': f'=IF({c("e")}=0,0,{pcs})',
            'tip': f'=IF({c("pc")}=0,"",{code_text(c("pc"), CK_CODES)})',
        }
    table(ws, 'ck', CK_KEYS, N_CK, rowa, B1, fmts={'dv': '0', 'dd': '0', 'okd': '0', 'sk': '0'}, text_keys=('tip',),
          title_text='出库计算（一行对出库一行；右边是按出库日期排好的移动加权平均）')
    c0 = len(CK_KEYS) + 2
    top = D0

    def rowb(p, rr, c):
        above = lambda k: f'${CL(c0 + CK_SORT.index(k))}${top}:{CL(c0 + CK_SORT.index(k))}{rr - 1}'
        src = c('src')
        z = lambda body: f'=IF({src}=0,0,{body})'
        f = {
            'src': f'=IFERROR(MATCH({p},ck_rk,0),0)',
            'sk_': z(f'INDEX(ck_k,{src})'), 'sd': z(f'INDEX(ck_dd,{src})'), 'sq': z(f'INDEX(ck_q,{src})'),
            'in_q': z(f'INDEX(kc_q0,{c("sk_")})+SUMIFS({RKG},rk_k,{c("sk_")},rk_dk,"<="&{c("sd")})'),
            'in_c': z(f'INDEX(kc_c0,{c("sk_")})+SUMIFS(rk_amt,rk_k,{c("sk_")},rk_dk,"<="&{c("sd")})'),
            'in_f': z(f'INDEX(kc_f0,{c("sk_")})+SUMIFS(rk_fr,rk_k,{c("sk_")},rk_dk,"<="&{c("sd")})'),
            'p_q': '=0' if p == 1 else z(f'SUMIFS({above("sq")},{above("sk_")},{c("sk_")})'),
            'p_c': '=0' if p == 1 else z(f'SUMIFS({above("cc")},{above("sk_")},{c("sk_")})'),
            'p_f': '=0' if p == 1 else z(f'SUMIFS({above("cf")},{above("sk_")},{c("sk_")})'),
            'st_q': f'={c("in_q")}-{c("p_q")}', 'st_c': f'={c("in_c")}-{c("p_c")}', 'st_f': f'={c("in_f")}-{c("p_f")}',
            'uc': z(f'IF({c("st_q")}>0.005,{c("st_c")}/{c("st_q")},IF({c("in_q")}>0.005,{c("in_c")}/{c("in_q")},0))'),
            'uf': z(f'IF({c("st_q")}>0.005,{c("st_f")}/{c("st_q")},IF({c("in_q")}>0.005,{c("in_f")}/{c("in_q")},0))'),
            'cc': z(f'IF(AND({c("st_q")}>0.005,ABS({c("sq")}-{c("st_q")})<=0.005),ROUND({c("st_c")},2),ROUND({c("sq")}*{c("uc")},2))'),
            'cf': z(f'IF(AND({c("st_q")}>0.005,ABS({c("sq")}-{c("st_q")})<=0.005),ROUND({c("st_f")},2),ROUND({c("sq")}*{c("uf")},2))'),
            'neg_': z(f'IF({c("sq")}>{c("st_q")}+0.005,1,0)'),
        }
        return f
    table(ws, 'cs', CK_SORT, N_CK, rowb, B1, c0=c0, fmts={'sd': '0'})


# ===================================================================== 批次计算（一列火车一行）
def build_pcj(ws):
    ws.sheet_state = 'hidden'
    Y = q(CK)
    XG_ = q(XG)
    yc = lambda k, r1: f'INDEX({Y}${CKc[k]}${R0}:${CKc[k]}${CK1},{r1})'
    xv = lambda k, x: f'INDEX({XG_}${XGc[k]}${R0}:${XGc[k]}${XG1},{x})'

    def row(b, rr, c):
        r1, xg_ = c('r1'), c('xg')
        u = c('used')
        above = lambda k: f'${pc_col(k)}${D0}:{pc_col(k)}{rr - 1}'
        shipx = yc('ship', r1)
        cum = lambda f_: f'={c(f_)}' if b == 1 else f'={c(f_)}+{pc_col("c" + f_[2:])}{rr - 1}'
        f = {
            'r1': f'=IFERROR(MATCH({b},ck_b,0),0)',
            'used': f'=IF({r1}=0,0,IF(N(INDEX(ck_dd,{r1}))<开账,0,1))',
            'date': f'=IF({u}=0,0,N(INDEX(ck_dd,{r1})))',
            'ship': f'=IF({u}=0,"",IF({tr(shipx)}="","",IF({datev(shipx)}>0,{datev(shipx)},"")))',
            'cd': f'=IF({u}=0,0,IF(ISNUMBER({c("ship")}),{c("ship")},{c("date")}))',
            'lie': f'=IF({u}=0,"",{tr(yc("lie", r1))})',
            'cus': f'=IF({u}=0,"",{tr(yc("cus", r1))})',
            'ctr': f'=IF({u}=0,"",IF(ISNUMBER({yc("ctr", r1)}),{yc("ctr", r1)},""))',
            'typ': (f'=IF({u}=0,0,IFERROR(MATCH(IF({tr(yc("typ", r1))}="","销售",{tr(yc("typ", r1))}),{CKT},0),0))'),
            'label0': (f'=IF({u}=0,"",IF({c("date")}>0,TEXT({c("date")},"yyyy-mm-dd"),"?")&" "&'
                       f'IF({c("lie")}<>"",{c("lie")},IF({c("cus")}<>"",{c("cus")},"第{b}批")))'),
            'label': (f'=IF({u}=0,"",{c("label0")})' if b == 1 else
                      f'=IF({u}=0,"",{c("label0")}&IF(COUNTIF({above("label0")},{esc(c("label0"))})>0,'
                      f'"（"&(COUNTIF({above("label0")},{esc(c("label0"))})+1)&"）",""))'),
            'xg': f'=IF({u}=0,0,IFERROR(MATCH({esc(c("label"))},{XG_}${XGc["batch"]}${R0}:${XGc["batch"]}${XG1},0),0))',
            'cus2': f'=IF({u}=0,"",IF({xg_}>0,IF({tr(xv("cus", xg_))}<>"",{tr(xv("cus", xg_))},{c("cus")}),{c("cus")}))',
            'cus_i': f'=IF({c("cus2")}="",0,IFERROR(MATCH({esc(c("cus2"))},往来名,0),0))',
            'ctr2': f'=IF({u}=0,"",IF({xg_}>0,IF(ISNUMBER({xv("ctr", xg_)}),{xv("ctr", xg_)},{c("ctr")}),{c("ctr")}))',
            'qty': f'=IF({u}=0,0,SUMIFS(ck_q,ck_b,{b},ck_ok,1))',
            'cc': f'=IF({u}=0,0,SUMIFS(ck_ccost,ck_b,{b},ck_ok,1))',
            'cf': f'=IF({u}=0,0,SUMIFS(ck_cfrt,ck_b,{b},ck_ok,1))',
            'nrow': f'=IF({u}=0,0,COUNTIFS(ck_b,{b},ck_e,1))',
            'nbad': f'=IF({u}=0,0,COUNTIFS(ck_b,{b},ck_e,1,ck_ok,0))',
            'cars': f'=IF({xg_}>0,IF(ISNUMBER({xv("cars", xg_)}),{xv("cars", xg_)},""),"")',
            'rw': f'=IF({xg_}>0,IF(ISNUMBER({xv("rail_w", xg_)}),{xv("rail_w", xg_)},""),"")',
            'tk': f'=IF({xg_}>0,IF(ISNUMBER({xv("ticket", xg_)}),{xv("ticket", xg_)},""),"")',
            'sq': (f'=IF({u}=0,0,IF({xg_}>0,IF(ISNUMBER({xv("sqty", xg_)}),{xv("sqty", xg_)},'
                   f'IF(ISNUMBER({c("rw")}),{c("rw")},IF(ISNUMBER({c("tk")}),{c("tk")},{c("qty")}))),{c("qty")}))'),
            'st': (f'=IF(OR({u}=0,{c("typ")}<>1),0,IF({xg_}>0,IF(OR(ISNUMBER({xv("samt", xg_)}),ISNUMBER({xv("price", xg_)})),1,'
                   f'IF(ISNUMBER({c("ctr2")}),2,3)),IF(ISNUMBER({c("ctr2")}),2,3)))'),
            'rev': (f'=IF({c("st")}=1,IF(ISNUMBER({xv("samt", xg_)}),ROUND({xv("samt", xg_)},2),ROUND({c("sq")}*{xv("price", xg_)},2)),'
                    f'IF({c("st")}=2,ROUND({c("sq")}*{c("ctr2")},2),0))'),
            'rail': f'=IF({xg_}>0,ROUND(N({xv("rail", xg_)}),2),0)',
            'stn': (f'=IF({xg_}>0,IF(ISNUMBER({xv("stn", xg_)}),ROUND({xv("stn", xg_)},2),'
                    f'ROUND(IF(ISNUMBER({c("tk")}),{c("tk")},{c("qty")})*站台单价,2)),0)'),
            'ccf': f'={c("cc")}+{c("cf")}',
            'rs': f'={c("rail")}+{c("stn")}',
            'cost': f'={c("cc")}+{c("cf")}+{c("rail")}+{c("stn")}',
            'gp': f'=IF(OR({c("st")}=1,{c("st")}=2),{c("rev")}-{c("cost")},0)',
            'loss': f'=IF(AND({c("typ")}=1,ISNUMBER({c("rw")})),{c("qty")}-{c("rw")},"")',
            'lossr': f'=IF(AND(ISNUMBER({c("loss")}),{c("qty")}>0),{c("loss")}/{c("qty")},"")',
            'lamt': f'=IF(AND(ISNUMBER({c("loss")}),{c("qty")}>0),ROUND({c("loss")}*({c("cc")}+{c("cf")})/{c("qty")},2),"")',
            'lq': f'=IF(ISNUMBER({c("loss")}),{c("qty")},0)',
            'sdate': f'=IF({xg_}>0,IF(ISNUMBER({xv("sdate", xg_)}),{xv("sdate", xg_)},""),"")',
            'f_sh': f'=IF(AND({u}=1,{c("typ")}=1,N({c("date")})>=汇总起,N({c("date")})<=汇总止),1,0)',
            'f_rb': f'=IF(AND({u}=1,OR(N({c("date")})=汇总止,N({c("ship")})=汇总止)),1,0)',
            'f_ls': f'=IF(AND({u}=1,{c("typ")}=3,N({c("date")})>=汇总起,N({c("date")})<=汇总止),1,0)',
            'cnt': f'=IF({u}=1,{b},0)',
            'skey': f'=IF(AND({u}=1,{c("cd")}>0),IF({c("typ")}=2,{c("date")},{c("cd")})*100000+{b},0)',
            'skey2': f'=IF(AND({u}=1,{c("cd")}>0,{c("rs")}<>0),{c("cd")}*100000+10000+{b},0)',
        }
        for k in ('sh', 'rb', 'ls'):
            f['c_' + k] = f'={c("f_" + k)}' if b == 1 else f'={c("f_" + k)}+{pc_col("c_" + k)}{rr - 1}'
        return f
    table(ws, '批次', PC_KEYS, N_PC, row, B1, text_keys=('lie', 'cus', 'label0', 'label', 'cus2'),
          fmts={'date': '0', 'ship': '0', 'cd': '0', 'sdate': '0', 'skey': '0', 'skey2': '0'}, title_text='批次计算（一列火车一行）')


# ===================================================================== 销售计算（一行对销售管理一行）
def build_xgj(ws):
    ws.sheet_state = 'hidden'
    X = q(XG)

    def row(j, rr, c):
        r = R0 + j - 1
        x = {k: f'{X}${XGc[k]}{r}' for k in XGc}
        bi = c('bi')
        filled = ','.join(f'{x[k]}=""' for k in ('batch', 'cus', 'cars', 'rail_w', 'ticket', 'ctr', 'price', 'samt', 'rail', 'stn',
                                                  'sqty', 'sdate'))
        pcs = codechain([(f'{bi}=0', 1), (f'{c("first")}=0', 2),
                         (f'AND(INDEX(批次_cus2,{bi})<>"",INDEX(批次_cus_i,{bi})=0)', 3),
                         (f'INDEX(批次_st,{bi})=3', 51), (f'INDEX(批次_st,{bi})=2', 52)])
        return {
            'e': f'=IF(AND({filled}),0,1)',
            'lab': f'={tr(x["batch"])}',
            'bi': f'=IF({c("lab")}="",0,IFERROR(MATCH({esc(c("lab"))},批次_label,0),0))',
            'first': f'=IF({c("lab")}="",0,IF(COUNTIF({X}${XGc["batch"]}${R0}:${XGc["batch"]}{r},{esc(c("lab"))})>1,0,1))',
            'pc': f'=IF({c("e")}=0,0,{pcs})',
            'tip': f'=IF({c("pc")}=0,"",{code_text(c("pc"), XG_CODES)})',
        }
    table(ws, 'xgj', XG_KEYS, N_XG, row, B1, text_keys=('lab', 'tip'), title_text='销售计算（一行对销售管理一行）')
