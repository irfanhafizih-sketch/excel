"""A118 report book (第二版), hidden sheets part 1: 列表 (首页选的年月；录入本的设置、红字注意数；各报表选的单位、日期), the mirrors of the
entry book — 流水镜像、结算镜像、小表镜像、发票镜像 (轻量版: one row per entry row, read by position INDEX(src_<表>_<栏>, ROW()+2), only when
the entry row's 有内容 flag is 1), 主档镜像 (direct cell references) — and their local columns (收支表、往来、维修单、管理费、对账单键、清单)."""
from rbase118 import *

M = {}            # (mirror prefix, key) -> local range
T = CT


def _reg(ws, prefix, k, L_, n):
    M[(prefix, k)] = loc(ws.title, L_, 2, n + 1)
    nm(f'{prefix}{k}', M[(prefix, k)])


def mirror(ws, r, prefix, sheet, cmap, keys, n, start_col=1, row0=R0, light=False):
    """one row per entry row (row0 .. row0+n-1) in rows 2..n+1: numeric keys as N(…), text keys (ending '$') as …&"";
    'src>name' mirrors entry column src under the name prefix+name.
    light (the trimmed entry sheets): the first column is the entry row's 有内容 flag, every value is read by position through
    INDEX(src_<表>_<栏>, ROW()+2) and only when the flag is 1; else a direct reference to the entry cell."""
    col = start_col
    off = row0 - 2
    F = None
    if light:
        F = CL(col)
        head(ws, 1, F, f'{prefix}flag', helper=True)
        name = r.src(sheet, cmap['flag'])
        for i in range(n):
            ws.cell(2 + i, col, f'=N(INDEX({name},ROW()+{off}))')
        _reg(ws, prefix, 'flag', F, n)
        col += 1
    for key in keys:
        txt = key.endswith('$')
        k = key.rstrip('$')
        src_k, k = k.split('>') if '>' in k else (k, k)
        L_ = CL(col)
        head(ws, 1, L_, f'{prefix}{k}', helper=True)
        src = cmap[src_k]
        name = r.src(sheet, src) if light else None
        for i in range(n):
            if light:
                f = (f'=IF(${F}{2 + i}=0,"",INDEX({name},ROW()+{off})&"")' if txt else
                     f'=IF(${F}{2 + i}=0,0,N(INDEX({name},ROW()+{off})))')
            else:
                ref = r.cell(sheet, src, row0 + i)
                f = f'={ref}&""' if txt else f'=N({ref})'
            ws.cell(2 + i, col, f)
        _reg(ws, prefix, k, L_, n)
        col += 1
    return col


def local(ws, prefix, k, col, n, fn, fmt=GEN):
    """a computed column of a mirror / 底稿 sheet: fn(row) -> formula"""
    L_ = CL(col)
    head(ws, 1, L_, f'{prefix}{k}', helper=True)
    for i in range(n):
        c = ws.cell(2 + i, col, fn(2 + i))
        c.number_format = fmt
    _reg(ws, prefix, k, L_, n)
    return col + 1


def colof(prefix, k):
    """the column letter of a mirror column"""
    return M[(prefix, k)].split('!$')[1].split('$')[0]


def cum(ws, prefix, k, col, n, flag):
    """running count of a 0/1 column (for lists: the k-th row is MATCH(k, running count, 0)); the last cell is the name <col>_n"""
    L_ = CL(col)
    out = local(ws, prefix, k, col, n, lambda i: f'={flag(i)}' if i == 2 else f'={L_}{i - 1}+{flag(i)}', INT)
    nm(f'{prefix}{k}_n', f"'{ws.title}'!${L_}${n + 1}")
    return out


# ===================================================================== 列表
def sheet_lb(ws, r):
    ws.sheet_state = 'hidden'
    ws['A1'] = '首页选的年月，录入本的设置（报表本自己的名称都叫 报…，跟录入本的不一样）；各报表选的单位、日期'
    home = f"'{HOME}'!"
    items = [('报开账日', f'=N({r.hc("开账日")})', DATE),
             ('报最后月序', f'=MAX(1,N({r.hc("最后月序")}))', INT),
             ('报最后日', f'=N({r.hc("最后记录日")})', DATE),
             ('报散客序', f'=N({r.hc("散客序")})', INT),
             ('报管理费基数码', f'=MAX(1,N({r.hc("管理费基数码")}))', INT),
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
    kd, gd, hk, tc, dc, dcm, zr, fp = (f"'{x}'!" for x in (KD, GDZ, HK, TC, DC, DCM, ZR, FP))
    unit = lambda ref, dflt: f'=IF({tr(ref)}="",{dflt},IFERROR(MATCH({esc(tr(ref))},dw_name,0),0))'
    sels = [('客_单位序', unit(kd + '$B$3', '报客默认'), INT),
            ('客_起', f'=IF(ISNUMBER({kd}$D$3),INT({kd}$D$3),月初日)', DATE),
            ('客_止', f'=IF(ISNUMBER({kd}$F$3),INT({kd}$F$3),月末日)', DATE),
            ('供_单位序', unit(gd + '$B$3', '报供默认'), INT),
            ('供_起', f'=IF(ISNUMBER({gd}$D$3),INT({gd}$D$3),月初日)', DATE),
            ('供_止', f'=IF(ISNUMBER({gd}$F$3),INT({gd}$F$3),月末日)', DATE),
            ('回_单位序', f'=IF({tr(hk + "$B$3")}="",0,IFERROR(MATCH({esc(tr(hk + "$B$3"))},dw_name,0),-1))', INT),
            ('回_只看欠', f'=IF(TRIM({hk}$E$3&"")="是",1,0)', INT),
            ('提_员工序', f'=IF({tr(tc + "$B$3")}="",0,IFERROR(MATCH({esc(tr(tc + "$B$3"))},yg_name,0),-1))', INT),
            # 单车利润：期间空着＝选的那年 1 月 1 日（不早于开账）到选的月底；车牌空着＝①的第一辆
            ('车_起', f'=IF(ISNUMBER({dc}$B$3),INT({dc}$B$3),MAX(年初日,报开账日))', DATE),
            ('车_止', f'=IF(ISNUMBER({dc}$D$3),INT({dc}$D$3),月末日)', DATE),
            ('车_车牌键', (f'=IF({tr(dcm + "$B$3")}="",IF(dd_pfc_n>0,INDEX(dd_pk,MATCH(1,dd_pfc,0))&"",""),'
                         f'"#"&{tr(dcm + "$B$3")})'), GEN),
            # 资金日报：日期空着＝最后记账那天（在选的那个月里），不然＝选的那个月的月底
            ('日_日', f'=IF(ISNUMBER({zr}$B$3),INT({zr}$B$3),IF(AND(报最后日>=月初日,报最后日<=月末日),报最后日,月末日))', DATE),
            ('日_月初', '=DATE(YEAR(日_日),MONTH(日_日),1)', DATE),
            # 发票跟踪：单位空着＝①销项的第一家
            ('票_单位序', unit(fp + '$B$3', 'IF(wl_xlc_n>0,MATCH(1,wl_xlc,0),0)'), INT)]
    hidden_names(ws, sels, 'H', 'I', row0=3)
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 14
    ws.column_dimensions['H'].width = 14


# ===================================================================== 流水镜像
ZJ_KEYS = ['ok', 'du', 'mi', 'acc_i', 'peer_i', 'net', 'eff', 'ct', 'cat_i', 'plc', 'ln', 'dd', 'pu>pua', 'e', 'lr', 'intr', 'dsc',
           'dza', 'sk', 'tsum', 'inc', 'outp', 'acc_t', 'bal', 'kk$', 'ik$', 'memo$', 'note$', 'ref$', 'party$', 'emp$', 'cat$', 'acct$',
           'peer$', 'ino$']


def order_of(kk, du):
    """the 维修单 a receipt with 车牌 kk belongs to: that car's latest order on or before the receipt (none: its first order after it);
    0 = none (维修单底稿 row)"""
    d1 = f'_xlfn.MAXIFS(dd_du,dd_pk,{kk},dd_du,"<="&{du})'
    d2 = f'_xlfn.MINIFS(dd_du,dd_pk,{kk},dd_du,">"&{du})'
    return (f'IF({d1}>0,IFERROR(MATCH({kk}&"|"&{d1},dd_pkd,0),0),'
            f'IF({d2}>0,IFERROR(MATCH({kk}&"|"&{d2},dd_pkd,0),0),0))')


def sheet_mzj(ws, r):
    ws.sheet_state = 'hidden'
    n = N_ZJ
    col = mirror(ws, r, 'zj_', ZJ, ZJc, ZJ_KEYS, n, light=True)
    A = lambda k: colof('zj_', k)
    a = lambda k, i: f'{A(k)}{i}'
    ok = lambda i: f'{a("ok", i)}=1'
    eff = lambda i: a('eff', i)
    kk_ = lambda i: a('kk', i)
    # 记给谁：录入本的收钱没填往来单位就记给散客；这里按车牌对上结算单（这台车在这一天以前最近一张计入的）就记给那张单的付款方
    d1 = lambda i: f'_xlfn.MAXIFS(js_rd,js_pkc,{kk_(i)},js_rd,"<="&{a("du", i)})'
    col = local(ws, 'zj_', 'xo', col, n, lambda i: (f'=IF(AND({a("ct", i)}={T["收款"]},TRIM({a("party", i)})="",{kk_(i)}<>""),'
                                                  f'IF({d1(i)}>0,IFERROR(MATCH({kk_(i)}&"|"&{d1(i)},js_pkd,0),0),0),0)'), INT)
    col = local(ws, 'zj_', 'pu', col, n, lambda i: (f'=IF(AND({a("xo", i)}>0,{a("pua", i)}>0),IF(N(INDEX(js_pa,{a("xo", i)}))>0,'
                                                  f'INDEX(js_pa,{a("xo", i)}),{a("pua", i)}),{a("pua", i)})'), INT)
    # 收钱填了车牌、对不上结算单（记给散客）的（首页列出来）
    col = local(ws, 'zj_', 'nx', col, n, lambda i: (f'=IF(AND({ok(i)},{a("ct", i)}={T["收款"]},TRIM({a("party", i)})="",{kk_(i)}<>"",'
                                                  f'{a("xo", i)}=0,{a("pua", i)}>0),1,0)'), INT)
    # 收支明细表：一行的收入、支出（对方账户那边也算：一行记两边的内部调账）
    col = local(ws, 'zj_', 'rin', col, n, lambda i: f'=IF({ok(i)},{a("inc", i)}+IF({a("peer_i", i)}>0,{a("outp", i)},0),0)', MONEY)
    col = local(ws, 'zj_', 'rout', col, n, lambda i: f'=IF({ok(i)},{a("outp", i)}+IF({a("peer_i", i)}>0,{a("inc", i)},0),0)', MONEY)
    # 往来：h −＝ hn（收款、付款，折让也算），其他往来 o −＝ on
    col = local(ws, 'zj_', 'hn', col, n, lambda i: (f'=IF({eff(i)}={T["收款"]},{a("net", i)}+{a("dsc", i)},'
                                                  f'IF({eff(i)}={T["付款"]},{a("net", i)}-{a("dsc", i)},0))'), MONEY)
    col = local(ws, 'zj_', 'on', col, n, lambda i: f'=IF({eff(i)}={T["往来款"]},{a("net", i)},0)', MONEY)
    # 保险管理费：另外转来的（算进那个月要付的）、实际付的
    col = local(ws, 'zj_', 'gin', col, n, lambda i: f'=IF(AND({eff(i)}={T["保险管理费"]},{a("net", i)}>0),{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'gout', col, n, lambda i: f'=IF(AND({eff(i)}={T["保险管理费"]},{a("net", i)}<0),-{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'wg', col, n, lambda i: f'=IF({eff(i)}={T["发工资"]},-{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'pl', col, n, lambda i: f'=IF({eff(i)}={T["损益"]},{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'lb', col, n, lambda i: f'=IF({eff(i)}={T["借款"]},{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'lp', col, n, lambda i: f'=IF({eff(i)}={T["还贷款"]},-{a("net", i)}-{a("intr", i)},0)', MONEY)
    col = local(ws, 'zj_', 'sh', col, n, lambda i: f'=IF({eff(i)}={T["股东"]},{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'fa', col, n, lambda i: f'=IF({eff(i)}={T["资产购置"]},-{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'pj', col, n, lambda i: f'=IF({eff(i)}={T["配件采购"]},-{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'tu', col, n, lambda i: f'=IF(AND({eff(i)}={T["内部调账"]},{a("peer_i", i)}=0),{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'dq', col, n, lambda i: f'=IF(AND({ok(i)},{eff(i)}=0),{a("net", i)},0)', MONEY)
    # 收修车的钱：冲应收的（含优惠）、实际到的（保险管理费按收款计提用）；付给供应商的（发票跟踪：已付）
    col = local(ws, 'zj_', 'rcv', col, n, lambda i: f'=IF({eff(i)}={T["收款"]},{a("net", i)}+{a("dsc", i)},0)', MONEY)
    col = local(ws, 'zj_', 'rcvn', col, n, lambda i: f'=IF({eff(i)}={T["收款"]},{a("net", i)},0)', MONEY)
    col = local(ws, 'zj_', 'pay', col, n, lambda i: (f'=IF({eff(i)}={T["付款"]},-{a("hn", i)},IF(AND({eff(i)}={T["配件采购"]},'
                                                   f'{a("pu", i)}>0),-{a("net", i)},0))'), MONEY)
    # 维修单回款：收钱算到哪张维修单（维修单底稿的行）
    col = local(ws, 'zj_', 'oid', col, n, lambda i: (f'=IF(AND({eff(i)}={T["收款"]},{kk_(i)}<>""),{order_of(kk_(i), a("du", i))},0)'),
                INT)
    # 对账单键（选的单位、日期）
    col = local(ws, 'zj_', 'ks', col, n, lambda i: (f'=IF(AND({a("sk", i)}>0,{a("pu", i)}=客_单位序,{a("du", i)}>=客_起,'
                                                  f'{a("du", i)}<=客_止),{a("sk", i)},0)'), '0')
    col = local(ws, 'zj_', 'gs', col, n, lambda i: (f'=IF(AND({a("sk", i)}>0,{a("pu", i)}=供_单位序,{a("du", i)}>=供_起,'
                                                  f'{a("du", i)}<=供_止),{a("sk", i)},0)'), '0')
    # 发票跟踪：收款填了发票号码、而且那张票贴了的（算开了票）；选的单位每一笔收款（先收的先开）
    col = local(ws, 'zj_', 'tg', col, n, lambda i: (f'=IF(AND({eff(i)}={T["收款"]},{a("ik", i)}<>""),'
                                                  f'IF(COUNTIF(xf_nok,{a("ik", i)})>0,1,0),0)'), INT)
    col = local(ws, 'zj_', 'ru', col, n, lambda i: (f'=IF(AND({eff(i)}={T["收款"]},{a("pu", i)}=票_单位序,{a("mi", i)}>=1,'
                                                  f'{a("mi", i)}<=末序),1,0)'), INT)
    col = local(ws, 'zj_', 'rut', col, n, lambda i: f'=IF(AND({a("ru", i)}=1,{a("tg", i)}=0),{a("rcv", i)},0)', MONEY)
    RUT = colof('zj_', 'rut')
    col = local(ws, 'zj_', 'rpre', col, n, lambda i: ('=0' if i == 2 else
                                                    f'=IF({a("rut", i)}<>0,SUM(${RUT}$2:{RUT}{i - 1}),0)'), MONEY)
    col = cum(ws, 'zj_', 'rlc', col, n, lambda i: a('ru', i))
    # 单车利润③：选的那辆车、期间里的返点、施救费
    col = cum(ws, 'zj_', 'cdl', col, n, lambda i: (f'IF(AND({a("dd", i)}>0,{eff(i)}={T["损益"]},{kk_(i)}=车_车牌键,'
                                                  f'{a("du", i)}>=车_起,{a("du", i)}<=车_止),1,0)'))
    # 员工提成④：选的那个月从提成扣的返点、施救费（选了员工就只看他的）
    col = cum(ws, 'zj_', 'tdc', col, n, lambda i: (f'IF(AND({a("dza", i)}<>0,{a("mi", i)}=本月序,OR(提_员工序=0,{a("e", i)}=提_员工序)),'
                                                  f'1,0)'))
    # 收支明细表下面的本月流水；资金日报那一天的流水
    col = cum(ws, 'zj_', 'mlc', col, n, lambda i: f'IF(AND({ok(i)},{a("mi", i)}=本月序),1,0)')
    cum(ws, 'zj_', 'dlc', col, n, lambda i: f'IF(AND({ok(i)},{a("du", i)}=日_日),1,0)')


# ===================================================================== 结算镜像（汽修_结算单导入）
JS_KEYS = ['ok', 'rd', 'mi', 'amt', 'cost', 'pa', 'tc', 'e1', 'e2', 'c1', 'c2', 'pm', 'baseu', 'sh', 'cnt', 'pkc$', 'pkd$', 'plate$',
           'model$', 'cust$', 'itxt$', 'er$', 'dst$', 'catraw$']


def sheet_mjs(ws, r):
    ws.sheet_state = 'hidden'
    n = N_JS
    col = mirror(ws, r, 'js_', JS, JSc, JS_KEYS, n, light=True)
    A = lambda k: colof('js_', k)
    a = lambda k, i: f'{A(k)}{i}'
    j = lambda i: i - 1             # 对账键的行号＝录入本的行－3（＝镜像的第几行）
    for k, u, lo, hi in (('ks', '客_单位序', '客_起', '客_止'), ('gs', '供_单位序', '供_起', '供_止')):
        col = local(ws, 'js_', k, col, n, lambda i, u=u, lo=lo, hi=hi: (f'=IF(AND({a("ok", i)}=1,{a("pa", i)}={u},{a("rd", i)}>={lo},'
                                                                       f'{a("rd", i)}<={hi}),{a("rd", i)}*100000+{SK_OFF["js"]}+{j(i)},0)'), '0')
    # 员工提成：每张单每个人的计提成产值（两个人分的各一半）；③ 选的那个月有接车人的单（选了员工就只看他的）
    col = local(ws, 'js_', 'bsh', col, n, lambda i: f'=IF({a("ok", i)}=1,{a("baseu", i)}*{a("sh", i)},0)', MONEY)
    col = cum(ws, 'js_', 'tlc', col, n, lambda i: (f'IF(AND({a("ok", i)}=1,{a("pm", i)}=本月序,OR({a("e1", i)}>0,{a("e2", i)}>0),'
                                                  f'OR(提_员工序=0,{a("e1", i)}=提_员工序,{a("e2", i)}=提_员工序)),1,0)'))
    cum(ws, 'js_', 'ocum', col, n, lambda i: f'IF({a("ok", i)}=1,1,0)')


# ===================================================================== 小表镜像（应收应付登记、补录调整、管理费计提、工资表、贷款台账、期初余额）
XB_BLOCKS = [('ys_', YS, YSc, ['ok', 'du', 'mi', 'kind_i', 'p', 'plc', 'cat_i', 'hamt', 'pj', 'dd', 'e', 'dza', 'sk', 'kk$', 'memo$',
                               'doc$', 'ref$'], N_YS, True),
             ('bl_', BL, BLc, ['ok', 'du', 'mi', 'kind_i', 'p', 'inv', 'cost', 'ap', 'sk', 'doc$', 'item$'], N_BL, True),
             ('gf_', GF, GFc, ['ok', 'mi', 'p', 'amt'], N_GF, True),
             ('gz_', GZ, GZc, ['ok', 'mi', 'e', 'to_i', 'base', 'perf', 'allow', 'other', 'deduct', 'gross', 'ssp', 'tax', 'net', 'ssc',
                               'cost'], N_GZ, True),
             ('dk_', DK, DKc, ['ok', 'mode_i', 'rem0', 'principal', 'rate', 'n', 'pay_u', 'id$', 'lender$'], N_DK, False),
             ('qc_', QC, QCc, ['ok', 'it', 'amt'], N_QC, False)]


def sheet_mxb(ws, r):
    ws.sheet_state = 'hidden'
    col = 1
    for prefix, sheet, cmap, keys, n, light in XB_BLOCKS:
        col = mirror(ws, r, prefix, sheet, cmap, keys, n, start_col=col, light=light)
        A = lambda k, p=prefix: colof(p, k)
        if prefix in ('ys_', 'bl_'):
            for k, u, lo, hi in (('ks', '客_单位序', '客_起', '客_止'), ('gs', '供_单位序', '供_起', '供_止')):
                col = local(ws, prefix, k, col, n, lambda i, u=u, lo=lo, hi=hi, A=A: (f'=IF(AND({A("sk")}{i}>0,{A("p")}{i}={u},'
                                                                                     f'{A("du")}{i}>={lo},{A("du")}{i}<={hi}),'
                                                                                     f'{A("sk")}{i},0)'), '0')
            if prefix == 'ys_':
                col = cum(ws, 'ys_', 'cdl', col, n, lambda i: (f'IF(AND({A("ok")}{i}=1,{A("dd")}{i}>0,{A("kk")}{i}=车_车牌键,'
                                                              f'{A("du")}{i}>=车_起,{A("du")}{i}<=车_止),1,0)'))
                col = cum(ws, 'ys_', 'tdc', col, n, lambda i: (f'IF(AND({A("dza")}{i}<>0,{A("mi")}{i}=本月序,'
                                                              f'OR(提_员工序=0,{A("e")}{i}=提_员工序)),1,0)'))
        elif prefix == 'gz_':
            col = cum(ws, 'gz_', 'mc', col, n, lambda i: f'IF(AND({A("ok")}{i}=1,{A("mi")}{i}=本月序),1,0)')
        elif prefix == 'dk_':
            col = cum(ws, 'dk_', 'lc', col, n, lambda i: f'IF({A("ok")}{i}=1,1,0)')
        col += 1


# ===================================================================== 发票镜像（销项、进项）
FP_KEYS = ['use', 'mi', 'party_i', 'date_u', 'total', 'amt', 'tax', 'no$', 'other$']


def sheet_mfp(ws, r):
    ws.sheet_state = 'hidden'
    col = 1
    for prefix, sheet, n in (('xf_', XF, N_XF), ('jf_', JF, N_JF)):
        col = mirror(ws, r, prefix, sheet, FPc, FP_KEYS, n, start_col=col, light=True)
        A = lambda k, p=prefix: colof(p, k)
        col = local(ws, prefix, 'nok', col, n, lambda i, A=A: f'=IF({A("use")}{i}=1,{A("no")}{i},"")', GEN)
        if prefix == 'xf_':
            col = cum(ws, 'xf_', 'ilc', col, n, lambda i, A=A: (f'IF(AND({A("use")}{i}=1,{A("party_i")}{i}=票_单位序,'
                                                               f'{A("mi")}{i}<=末序),1,0)'))
        col += 1


# ===================================================================== 主档镜像（直接参照）
ZD_BLOCKS = [('dw_', DW, DWc, ['name$', 'ok', 'type_i', 'side', 'days_u', 'ar0', 'ap0', 'o0', 'm0', 'iv0', 'mrate_u', 'inv_i'], N_DW, R0),
             ('yg_', YG, YGc, ['name$', 'ok', 'to_i', 'ext_i', 'rate_u', 'w0', 'post$'], N_YG, R0),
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
            # 员工提成①：拿提成的，或者这个月有提成、扣减的
            has = lambda i: (f'COUNTIFS(js_e1,{i - 1},js_pm,本月序)+COUNTIFS(js_e2,{i - 1},js_pm,本月序)'
                             f'+COUNTIFS(zj_e,{i - 1},zj_mi,本月序,zj_dza,"<>0")+COUNTIFS(ys_e,{i - 1},ys_mi,本月序,ys_dza,"<>0")')
            col = cum(ws, 'yg_', 'tcc', col, n, lambda i: f'IF({A("ok")}{i}=1,IF({A("ext_i")}{i}=1,1,IF({has(i)}>0,1,0)),0)')
            col = local(ws, 'yg_', 'xl', col, n, lambda i: f'=IFERROR(INDEX(yg_name,MATCH({i - 1},yg_xcum,0))&"","")', GEN)
            helper(ws, n + 3, CL(col - 1), '=MAX(1,MAX(yg_xcum))', INT)
            nm('L_报提成员工', f"OFFSET('{ws.title}'!${colof('yg_', 'xl')}$2,0,0,'{ws.title}'!${CL(col - 1)}${n + 3},1)")
        elif prefix == 'lb_':
            col = cum(ws, 'lb_', 'pcum', col, n, lambda i: f'IF(AND({A("ok")}{i}=1,{A("ct")}{i}={T["损益"]}),1,0)')
        col += 1
