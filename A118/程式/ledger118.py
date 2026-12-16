"""A118 report book, hidden sheets part 1: 列表 (首页选的年月；录入本的设置、红字注意数；各报表选的单位、日期), the mirrors of the entry
book (流水镜像、销售镜像、采购镜像、领料镜像、小表镜像、主档镜像: one row per entry row, a direct cell reference per value) and their local
columns (收支表、往来、维修单、管理费、对账单键、清单)."""
from rbase118 import *

M = {}            # (mirror prefix, key) -> local range
T = CT


def mirror(ws, r, prefix, sheet, cmap, keys, n, start_col=1, row0=R0):
    """one row per entry row (row0 .. row0+n-1) in rows 2..n+1: numeric keys as N(ref), text keys (ending '$') as ref&"";
    'src>name' mirrors entry column src under the name prefix+name"""
    col = start_col
    for key in keys:
        txt = key.endswith('$')
        k = key.rstrip('$')
        src_k, k = k.split('>') if '>' in k else (k, k)
        L_ = CL(col)
        head(ws, 1, L_, f'{prefix}{k}', helper=True)
        src = cmap[src_k]
        for i in range(n):
            ref = r.cell(sheet, src, row0 + i)
            ws.cell(2 + i, col, f'={ref}&""' if txt else f'=N({ref})')
        M[(prefix, k)] = loc(ws.title, L_, 2, n + 1)
        nm(f'{prefix}{k}', M[(prefix, k)])
        col += 1
    return col


def local(ws, prefix, k, col, n, fn, fmt=GEN):
    """a computed column of a mirror sheet: fn(row) -> formula"""
    L_ = CL(col)
    head(ws, 1, L_, f'{prefix}{k}', helper=True)
    for i in range(n):
        c = ws.cell(2 + i, col, fn(2 + i))
        c.number_format = fmt
    M[(prefix, k)] = loc(ws.title, L_, 2, n + 1)
    nm(f'{prefix}{k}', M[(prefix, k)])
    return col + 1


def colof(prefix, k):
    """the column letter of a mirror column"""
    return M[(prefix, k)].split('!$')[1].split('$')[0]


def cum(ws, prefix, k, col, n, flag):
    """running count of a 0/1 column (for lists: the k-th row is MATCH(k, running count, 0))"""
    L_ = CL(col)
    return local(ws, prefix, k, col, n, lambda i: f'={flag(i)}' if i == 2 else f'={L_}{i - 1}+{flag(i)}', INT)


# ===================================================================== 列表
def sheet_lb(ws, r):
    ws.sheet_state = 'hidden'
    ws['A1'] = '首页选的年月，录入本的设置（报表本自己的名称都叫 报…，跟录入本的不一样）；各报表选的单位、日期'
    home = f"'{HOME}'!"
    items = [('报开账日', f'=N({r.hc("开账日")})', DATE),
             ('报最后月序', f'=MAX(1,N({r.hc("最后月序")}))', INT),
             ('报最后日', f'=N({r.hc("最后记录日")})', DATE),
             ('报管理费天数', f'=N({r.hc("管理费天数")})', INT),
             ('报散客序', f'=N({r.hc("散客序")})', INT),
             ('报账套名', f'=IF(TRIM({r.setting("name")}&"")="","汽修厂",TRIM({r.setting("name")}&""))', GEN),
             ('选年', f"=IF(ISNUMBER({home}$B$4),INT({home}$B$4),YEAR(EDATE(报开账日,报最后月序-1)))", INT),
             ('选月', (f"=IF(ISNUMBER({home}$D$4),MAX(1,MIN(12,INT({home}$D$4))),IF(ISNUMBER({home}$B$4),"
                     f"IF(INT({home}$B$4)=YEAR(EDATE(报开账日,报最后月序-1)),MONTH(EDATE(报开账日,报最后月序-1)),12),"
                     f"MONTH(EDATE(报开账日,报最后月序-1))))"), INT),
             ('月末序', f'={mi_of("选年", "选月")}', INT),
             ('年基序', f'={mi_of("选年", "0")}', INT),
             ('年初序', '=MAX(0,年基序)', INT),
             ('年起序', '=MAX(1,年初序+1)', INT),
             ('本月序', f'=IF(AND(月末序>=1,月末序<={N_MON}),月末序,-1)', INT),
             ('末序', f'=MAX(0,MIN({N_MON},月末序))', INT),
             ('上月末序', '=MAX(0,MIN(末序,月末序-1))', INT),
             ('月末日', '=DATE(选年,选月+1,0)', DATE),
             ('月初日', '=DATE(选年,选月,1)', DATE),
             ('年初日', '=DATE(选年,1,1)', DATE),
             ('期间名', '=选年&"年"&选月&"月"', GEN)]
    qc = lambda code: f'SUMIFS(qc_amt,qc_ok,1,qc_it,{code})'
    items.append(('报开账倒算', (f'=ROUND(SUMIFS(ac_open,ac_acc_ok,1)+SUM(wl_h0)+SUM(wl_o0)-SUM(wl_m0)-SUMIFS(yg_w0,yg_ok,1)'
                                f'-SUMIFS(dk_rem0,dk_ok,1,dk_mode_i,2)+{qc(1)}+{qc(2)}+{qc(3)}-{qc(4)}-{qc(5)}-{qc(6)},2)'), MONEY))
    hidden_names(ws, items, 'A', 'B', row0=3)
    for i, s_ in enumerate(COUNT_SHEETS):
        helper(ws, 3 + i, 'D', s_)
        helper(ws, 3 + i, 'E', f'=N({r.cell(JC, HC2, 5 + i)})', INT)
        helper(ws, 3 + i, 'F', f'=N({r.cell(JC, HC2, 5 + len(COUNT_SHEETS) + i)})', INT)
    nm('红字数', loc(ws.title, 'E', 3, 2 + len(COUNT_SHEETS)))
    nm('注意数', loc(ws.title, 'F', 3, 2 + len(COUNT_SHEETS)))
    # 各报表的选择（单位名称 → 序号；日期空着的默认）
    kd, gd, hk, wq = f"'{KD}'!", f"'{GDZ}'!", f"'{HK}'!", f"'{WQ}'!"
    sels = [('客_单位序', f'=IF({tr(kd + "$B$3")}="",报客默认,IFERROR(MATCH({esc(tr(kd + "$B$3"))},dw_name,0),0))', INT),
            ('客_起', f'=IF(ISNUMBER({kd}$D$3),INT({kd}$D$3),月初日)', DATE),
            ('客_止', f'=IF(ISNUMBER({kd}$F$3),INT({kd}$F$3),月末日)', DATE),
            ('供_单位序', f'=IF({tr(gd + "$B$3")}="",报供默认,IFERROR(MATCH({esc(tr(gd + "$B$3"))},dw_name,0),0))', INT),
            ('供_起', f'=IF(ISNUMBER({gd}$D$3),INT({gd}$D$3),月初日)', DATE),
            ('供_止', f'=IF(ISNUMBER({gd}$F$3),INT({gd}$F$3),月末日)', DATE),
            ('回_单位序', f'=IF({tr(hk + "$B$3")}="",0,IFERROR(MATCH({esc(tr(hk + "$B$3"))},dw_name,0),-1))', INT),
            ('回_只看欠', f'=IF(TRIM({hk}$E$3&"")="是",1,0)', INT),
            ('外_员工序', f'=IF({tr(wq + "$B$3")}="",0,IFERROR(MATCH({esc(tr(wq + "$B$3"))},yg_name,0),-1))', INT)]
    hidden_names(ws, sels, 'H', 'I', row0=3)
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 14
    ws.column_dimensions['H'].width = 14


# ===================================================================== mirrors
ZJ_KEYS = ['ok', 'du', 'mi', 'acc_i', 'peer_i', 'net', 'eff', 'ct', 'cat_i', 'plc', 'ln', 'pu>pua', 'e', 'lr', 'intr', 'dsc', 'sk',
           'tsum',
           'inc', 'outp', 'acc_t', 'kk$', 'memo$', 'note$', 'ref$', 'party$', 'cat$', 'acct$']


def order_of(kk, du):
    """the order a receipt with 车牌／单号 kk belongs to: the 单号, else that car's latest order completed on or before the receipt
    (none: its first order after it); 0 = none"""
    d1 = f'_xlfn.MAXIFS(dd_du,dd_pk,{kk},dd_du,"<="&{du})'
    d2 = f'_xlfn.MINIFS(dd_du,dd_pk,{kk},dd_du,">"&{du})'
    return (f'IFERROR(MATCH({kk},dd_dk,0),IF({d1}>0,IFERROR(MATCH({kk}&"|"&{d1},dd_pkd,0),0),'
            f'IF({d2}>0,IFERROR(MATCH({kk}&"|"&{d2},dd_pkd,0),0),0)))')


def sheet_mzj(ws, r):
    ws.sheet_state = 'hidden'
    n = N_ZJ
    col = mirror(ws, r, 'zj_', ZJ, ZJc, ZJ_KEYS, n)
    A = lambda k: colof('zj_', k)
    a = lambda k, i: f'{A(k)}{i}'
    ok = lambda i: f'{a("ok", i)}=1'
    eff = lambda i: a('eff', i)
    # 记给谁：录入本的收钱没填往来单位就记给散客；这里按车牌／单号对上维修单（单号对得上，不然这台车在这一天以前最近一张完工的）
    # 就记给那张单的付款方（自动的），【维修单补充】改了那张单的付款方就记给改的
    kk_ = lambda i: a('kk', i)
    d1 = lambda i: f'_xlfn.MAXIFS(xs_date,xs_pk,{kk_(i)},xs_date,"<="&{a("du", i)})'
    col = local(ws, 'zj_', 'xo', col, n, lambda i: (f'=IF(AND({a("ct", i)}={T["收款"]},TRIM({a("party", i)})="",{kk_(i)}<>""),'
                                                  f'IFERROR(MATCH({kk_(i)},xs_dk,0),IF({d1(i)}>0,IFERROR(MATCH({kk_(i)}&"|"&{d1(i)},xs_dpk,0),0),0)),0)'),
                INT)
    col = local(ws, 'zj_', 'pu0', col, n, lambda i: (f'=IF(AND({a("xo", i)}>0,{a("pua", i)}>0),IF(N(INDEX(xs_pa,{a("xo", i)}))>0,'
                                                   f'INDEX(xs_pa,{a("xo", i)}),{a("pua", i)}),{a("pua", i)})'), INT)
    w_ = lambda i: f'INDEX(xs_wbr,{a("xo", i)})'
    ovr = lambda i: f'N(INDEX(wb_pu,MAX(1,{w_(i)})))'
    col = local(ws, 'zj_', 'pu', col, n, lambda i: (f'=IF(AND({a("xo", i)}>0,{a("pu0", i)}>0),IF(N({w_(i)})>0,IF({ovr(i)}>0,{ovr(i)},'
                                                  f'{a("pu0", i)}),{a("pu0", i)}),{a("pu0", i)})'), INT)
    # 收钱填了车牌／单号、对不上维修单（记给散客）的（首页列出来）
    col = local(ws, 'zj_', 'nx', col, n, lambda i: (f'=IF(AND({ok(i)},{a("ct", i)}={T["收款"]},TRIM({a("party", i)})="",{kk_(i)}<>"",'
                                                  f'{a("xo", i)}=0,{a("pua", i)}>0),1,0)'), INT)
    # 收支明细表：一行的收入、支出（对方账户那边也算：一行记两边的内部调账）
    col = local(ws, 'zj_', 'rin', col, n, lambda i: f'=IF({ok(i)},{a("inc", i)}+IF({a("peer_i", i)}>0,{a("outp", i)},0),0)', MONEY)
    col = local(ws, 'zj_', 'rout', col, n, lambda i: f'=IF({ok(i)},{a("outp", i)}+IF({a("peer_i", i)}>0,{a("inc", i)},0),0)', MONEY)
    # 往来：h −＝ hn（收款、付款，折让也算），其他往来 o −＝ on，管理费 m ＋＝ mn
    col = local(ws, 'zj_', 'hn', col, n, lambda i: (f'=IF({eff(i)}={T["收款"]},{a("net", i)}+{a("dsc", i)},'
                                                  f'IF({eff(i)}={T["付款"]},{a("net", i)}-{a("dsc", i)},0))'), MONEY)
    col = local(ws, 'zj_', 'on', col, n, lambda i: f'=IF({eff(i)}={T["往来款"]},{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'mn', col, n, lambda i: f'=IF({eff(i)}={T["保险管理费"]},{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'wg', col, n, lambda i: f'=IF({eff(i)}={T["发工资"]},-{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'pl', col, n, lambda i: f'=IF({eff(i)}={T["损益"]},{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'lb', col, n, lambda i: f'=IF({eff(i)}={T["借款"]},{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'lp', col, n, lambda i: f'=IF({eff(i)}={T["还贷款"]},-{a("net", i)}-{a("intr", i)},0)', MONEY)
    col = local(ws, 'zj_', 'sh', col, n, lambda i: f'=IF({eff(i)}={T["股东"]},{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'fa', col, n, lambda i: f'=IF({eff(i)}={T["资产购置"]},-{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'tu', col, n, lambda i: f'=IF(AND({eff(i)}={T["内部调账"]},{a("peer_i", i)}=0),{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'dq', col, n, lambda i: f'=IF(AND({ok(i)},{eff(i)}=0),{a("net", i)},0)', MONEY)
    # 维修单回款：收钱算到哪张维修单
    col = local(ws, 'zj_', 'rcv', col, n, lambda i: f'=IF({eff(i)}={T["收款"]},{a("net", i)}+{a("dsc", i)},0)', MONEY)
    col = local(ws, 'zj_', 'oid', col, n, lambda i: (f'=IF(AND({eff(i)}={T["收款"]},{a("kk", i)}<>""),'
                                                   f'{order_of(a("kk", i), a("du", i))},0)'), INT)
    # 保险管理费：同一个保险公司、同一个车牌／编号先进先退
    col = local(ws, 'zj_', 'gk', col, n, lambda i: f'=IF({eff(i)}={T["保险管理费"]},{a("pu", i)}&"|"&{a("kk", i)},"")', GEN)
    col = local(ws, 'zj_', 'gin', col, n, lambda i: f'=IF(AND({eff(i)}={T["保险管理费"]},{a("net", i)}>0),{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'gout', col, n, lambda i: f'=IF(AND({eff(i)}={T["保险管理费"]},{a("net", i)}<0),-{a("net", i)},0)', MONEY)
    GK, GIN, GOUT = colof('zj_', 'gk'), colof('zj_', 'gin'), colof('zj_', 'gout')
    col = local(ws, 'zj_', 'gcin', col, n, lambda i: ('=0' if i == 2 else
                                                    f'=IF({GIN}{i}>0,SUMIFS(${GIN}$2:{GIN}{i - 1},${GK}$2:{GK}{i - 1},{GK}{i}),0)'), MONEY)
    m0part = lambda i: f'IF({a("kk", i)}="",N(INDEX(dw_m0,MAX(1,{a("pu", i)}))),0)'
    gret_k = lambda i: f'SUMIFS(zj_gout,zj_gk,{GK}{i},zj_du,"<="&月末日)'
    col = local(ws, 'zj_', 'gret', col, n, lambda i: (f'=IF(AND({GIN}{i}>0,{a("du", i)}<=月末日),MIN({GIN}{i},MAX(0,{gret_k(i)}'
                                                    f'-{a("gcin" , i)}-{m0part(i)})),0)'), MONEY)
    col = cum(ws, 'zj_', 'glc', col, n, lambda i: (f'IF(AND({GIN}{i}>0,{a("du", i)}<=月末日,OR({GIN}{i}-{a("gret", i)}>0.005,'
                                                  f'{a("mi", i)}>=年起序)),1,0)'))
    # 对不上的退回：一组（保险公司＋车牌／编号）第一笔退回那一行算这一组退多了多少
    first_out = lambda i: ('TRUE' if i == 2 else f'COUNTIFS(${GK}$2:{GK}{i - 1},{GK}{i},${GOUT}$2:{GOUT}{i - 1},">0")=0')
    col = local(ws, 'zj_', 'gx', col, n, lambda i: (f'=IF(AND({GOUT}{i}>0,{first_out(i)}),MAX(0,ROUND({gret_k(i)}'
                                                  f'-SUMIFS(zj_gin,zj_gk,{GK}{i},zj_du,"<="&月末日)-{m0part(i)},2)),0)'), MONEY)
    col = cum(ws, 'zj_', 'gxc', col, n, lambda i: f'IF({A("gx")}{i}>0.005,1,0)')
    # 对账单键（选的单位、日期）
    col = local(ws, 'zj_', 'ks', col, n, lambda i: (f'=IF(AND({a("sk", i)}>0,{a("pu", i)}=客_单位序,{a("du", i)}>=客_起,'
                                                  f'{a("du", i)}<=客_止),{a("sk", i)},0)'), '0')
    col = local(ws, 'zj_', 'gs', col, n, lambda i: (f'=IF(AND({a("sk", i)}>0,{a("pu", i)}=供_单位序,{a("du", i)}>=供_起,'
                                                  f'{a("du", i)}<=供_止),{a("sk", i)},0)'), '0')
    # 收支明细表下面的本月流水
    cum(ws, 'zj_', 'mlc', col, n, lambda i: f'IF(AND({ok(i)},{a("mi", i)}=本月序),1,0)')


XS_KEYS = ['ok', 'mi', 'date', 'amt', 'cnt', 'first', 'pa', 'base', 'oft', 'pk$', 'dk$', 'owner$']


def sheet_mxs(ws, r):
    ws.sheet_state = 'hidden'
    n = XS1 - R0 + 1
    col = mirror(ws, r, 'xs_', XS, XSc, XS_KEYS, n)
    A = lambda k: colof('xs_', k)
    # 本单合计（第一行）：录入本的本单合计显示在最后一行，这里在第一行按首次行加总计入的行
    col = local(ws, 'xs_', 'otot', col, n, lambda i: (f'=IF({A("oft")}{i}=1,SUMIFS(xs_amt,xs_first,{A("first")}{i},xs_cnt,1),0)'),
                MONEY)
    col = local(ws, 'xs_', 'dpk', col, n, lambda i: f'=IF({A("pk")}{i}="","",{A("pk")}{i}&"|"&{A("date")}{i})', GEN)        # 车牌|完工日
    # 付款方、业务类型：录入本只算自动的；【维修单补充】有这张单（有效的第一行）、填了付款方／业务类型的按那边
    col = local(ws, 'xs_', 'wbr', col, n, lambda i: f'=IF({A("dk")}{i}="",0,IFERROR(MATCH({A("dk")}{i},wb_mdocf,0),0))', INT)
    w = lambda i: f'MAX(1,{A("wbr")}{i})'
    col = local(ws, 'xs_', 'pu', col, n, lambda i: (f'=IF(AND({A("wbr")}{i}>0,N(INDEX(wb_pu,{w(i)}))>0),INDEX(wb_pu,{w(i)}),'
                                                  f'{A("pa")}{i})'), INT)
    ins = lambda i: f'AND({A("pu")}{i}>0,N(INDEX(dw_type_i,MAX(1,{A("pu")}{i})))=3)'
    col = local(ws, 'xs_', 'tc', col, n, lambda i: (f'=IF({A("dk")}{i}="",0,IF(AND({A("wbr")}{i}>0,N(INDEX(wb_tu,{w(i)}))>0),'
                                                  f'INDEX(wb_tu,{w(i)}),IF({A("base")}{i}=1,IF({ins(i)},1,2),'
                                                  f'IF({A("base")}{i}=0,4,{A("base")}{i}-1))))'), INT)
    cum(ws, 'xs_', 'ocum', col, n, lambda i: f'IF(AND({A("oft")}{i}=1,{A("ok")}{i}=1),1,0)')


CG_KEYS = ['ok', 'mi', 'date', 'amt', 'first', 'p', 'mode_i', 'oft', 'dkc$', 'item$']


def sheet_mcg(ws, r):
    ws.sheet_state = 'hidden'
    n = CG1 - R0 + 1
    col = mirror(ws, r, 'cg_', CG, CGc, CG_KEYS, n)
    A = lambda k: colof('cg_', k)
    col = local(ws, 'cg_', 'otot', col, n, lambda i: (f'=IF(AND({A("oft")}{i}=1,{A("ok")}{i}=1),SUMIFS(cg_amt,cg_first,{A("first")}{i},'
                                                    f'cg_ok,1),0)'), MONEY)
    for k, u, a, b in (('gs', '供_单位序', '供_起', '供_止'), ('ks', '客_单位序', '客_起', '客_止')):
        col = local(ws, 'cg_', k, col, n, lambda i, u=u, a=a, b=b: (f'=IF(AND({A("oft")}{i}=1,{A("ok")}{i}=1,{A("p")}{i}={u},'
                                                                   f'{A("date")}{i}>={a},{A("date")}{i}<={b}),'
                                                                   f'{A("date")}{i}*100000+{SK_OFF["cg"] + i - 1},0)'), '0')


LL_KEYS = ['ok', 'mi', 'date', 'cost', 'sales', 'pk$']


def sheet_mll(ws, r):
    ws.sheet_state = 'hidden'
    n = LL1 - R0 + 1
    col = mirror(ws, r, 'll_', LL, LLc, LL_KEYS, n)
    A = lambda k: colof('ll_', k)
    d = lambda i: f'_xlfn.MINIFS(dd_du,dd_pk,{A("pk")}{i},dd_du,">="&{A("date")}{i})'
    local(ws, 'll_', 'oid', col, n, lambda i: (f'=IF({A("ok")}{i}<>1,0,IF({d(i)}>0,IFERROR(MATCH({A("pk")}{i}&"|"&{d(i)},dd_pkd,0),0),0))'),
          INT)


XB_BLOCKS = [('ys_', YS, YSc, ['ok', 'du', 'mi', 'kind_i', 'p', 'plc', 'cat_i', 'hamt', 'sk', 'memo$', 'doc$', 'ref$'], N_YS),
             ('bl_', BL, BLc, ['ok', 'du', 'mi', 'kind_i', 'p', 'inv', 'cost', 'ap', 'sk', 'doc$', 'item$'], N_BL),
             ('wb_', WB, WBc, ['ok', 'du', 'fdate', 'pu', 'tu', 'e', 'rate_u', 'amt', 'base', 'reb', 'res', 'perf', 'perfu', 'pmi', 'xr',
                               'mdocf$', 'plate$', 'emp$', 'payer$', 'btype$'], N_WB),
             ('gz_', GZ, GZc, ['ok', 'mi', 'e', 'to_i', 'base', 'perf', 'allow', 'other', 'deduct', 'gross', 'ssp', 'tax', 'net', 'ssc',
                               'cost'], N_GZ),
             ('dk_', DK, DKc, ['ok', 'mode_i', 'rem0', 'principal', 'rate', 'n', 'pay_u', 'id$', 'lender$'], N_DK),
             ('qc_', QC, QCc, ['ok', 'it', 'amt'], N_QC)]


def sheet_mxb(ws, r):
    ws.sheet_state = 'hidden'
    col = 1
    for prefix, sheet, cmap, keys, n in XB_BLOCKS:
        col = mirror(ws, r, prefix, sheet, cmap, keys, n, start_col=col)
        A = lambda k, p=prefix: colof(p, k)
        if prefix == 'ys_':
            col = local(ws, 'ys_', 'ks', col, n, lambda i: (f'=IF(AND({A("sk")}{i}>0,{A("p")}{i}=客_单位序,{A("du")}{i}>=客_起,'
                                                          f'{A("du")}{i}<=客_止),{A("sk")}{i},0)'), '0')
            col = local(ws, 'ys_', 'gs', col, n, lambda i: (f'=IF(AND({A("sk")}{i}>0,{A("p")}{i}=供_单位序,{A("du")}{i}>=供_起,'
                                                          f'{A("du")}{i}<=供_止),{A("sk")}{i},0)'), '0')
        elif prefix == 'bl_':
            col = local(ws, 'bl_', 'gs', col, n, lambda i: (f'=IF(AND({A("sk")}{i}>0,{A("p")}{i}=供_单位序,{A("du")}{i}>=供_起,'
                                                          f'{A("du")}{i}<=供_止),{A("sk")}{i},0)'), '0')
            col = local(ws, 'bl_', 'ks', col, n, lambda i: (f'=IF(AND({A("sk")}{i}>0,{A("p")}{i}=客_单位序,{A("du")}{i}>=客_起,'
                                                          f'{A("du")}{i}<=客_止),{A("sk")}{i},0)'), '0')
        elif prefix == 'gz_':
            col = cum(ws, 'gz_', 'mc', col, n, lambda i: f'IF(AND({A("ok")}{i}=1,{A("mi")}{i}=本月序),1,0)')
        elif prefix == 'dk_':
            col = cum(ws, 'dk_', 'lc', col, n, lambda i: f'IF({A("ok")}{i}=1,1,0)')
        elif prefix == 'wb_':
            col = cum(ws, 'wb_', 'wlc', col, n, lambda i: (f'IF(AND({A("ok")}{i}=1,{A("e")}{i}>0,{A("pmi")}{i}=本月序,'
                                                         f'OR(外_员工序=0,{A("e")}{i}=外_员工序)),1,0)'))
        col += 1


ZD_BLOCKS = [('dw_', DW, DWc, ['name$', 'ok', 'type_i', 'side', 'days_u', 'ar0', 'ap0', 'o0', 'm0'], N_DW, R0),
             ('yg_', YG, YGc, ['name$', 'ok', 'to_i', 'ext_i', 'w0', 'post$'], N_YG, R0),
             ('lb_', LB, LBc, ['name$', 'ok', 'ct', 'plc', 'ln', 'dd'], N_CAT, R0),
             ('ln_', LB, LNc, ['name$', 'ok', 'bc'], N_LN, R0),
             ('ac_', JC, {**ACCc, **JCh}, ['name$', 'acc_ok', 'acc_t', 'open'], N_ACC, ACC0)]


def sheet_mzd(ws, r):
    ws.sheet_state = 'hidden'
    col = 1
    for prefix, sheet, cmap, keys, n, row0 in ZD_BLOCKS:
        col = mirror(ws, r, prefix, sheet, cmap, keys, n, start_col=col, row0=row0)
        A = lambda k, p=prefix: colof(p, k)
        if prefix == 'ln_':
            col = cum(ws, 'ln_', 'cum', col, n, lambda i: f'IF({A("ok")}{i}=1,1,0)')
        elif prefix == 'yg_':
            col = cum(ws, 'yg_', 'cum', col, n, lambda i: f'IF({A("ok")}{i}=1,1,0)')
            col = cum(ws, 'yg_', 'xcum', col, n, lambda i: f'IF(AND({A("ok")}{i}=1,{A("ext_i")}{i}=1),1,0)')
            col = cum(ws, 'yg_', 'wqc', col, n, lambda i: (f'IF(AND({A("ok")}{i}=1,OR({A("ext_i")}{i}=1,'
                                                         f'COUNTIFS(wb_e,{i - 1},wb_pmi,本月序)>0)),1,0)'))
            col = local(ws, 'yg_', 'xl', col, n, lambda i: f'=IFERROR(INDEX(yg_name,MATCH({i - 1},yg_xcum,0))&"","")', GEN)
            helper(ws, n + 3, CL(col - 1), '=MAX(1,MAX(yg_xcum))', INT)
            nm('L_报外勤', f"OFFSET('{ws.title}'!${colof('yg_', 'xl')}$2,0,0,'{ws.title}'!${CL(col - 1)}${n + 3},1)")
        elif prefix == 'lb_':
            col = cum(ws, 'lb_', 'pcum', col, n, lambda i: f'IF(AND({A("ok")}{i}=1,{A("ct")}{i}={T["损益"]}),1,0)')
        col += 1
