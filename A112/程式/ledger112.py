"""A112 report book, hidden sheets part 1: 列表 (首页选的年月、范围；录入本的设置、红字注意数), the mirrors of the entry book (拉运镜像、
费用镜像、资金镜像、小表镜像: one row per entry row, a direct cell reference per value) and their local columns (摊销、对账单键、车辆台账键、
日记账清单)."""
from rbase112 import *

M = {}            # (mirror prefix, key) -> local range


def mirror(ws, r, prefix, sheet, cmap, keys, n, start_col=1, row0=R0):
    """one row per entry row (row0 .. row0+n-1) in rows 2..n+1: numeric keys as N(ref), text keys (ending '$') as ref&"" """
    col = start_col
    for key in keys:
        txt = key.endswith('$')
        k = key.rstrip('$')
        L_ = CL(col)
        head(ws, 1, L_, f'{prefix}{k}', helper=True)
        src = cmap[k]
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


# ===================================================================== 列表
def sheet_lb(ws, r):
    ws.sheet_state = 'hidden'
    ws['A1'] = '首页选的年月、范围，录入本的设置（报表本自己的名称都叫 报…，跟录入本的不一样）'
    home = f"'{HOME}'!"
    items = [('报开账日', f'=N({r.hc("开账日")})', DATE),
             ('报提醒日', f'=IF(ISNUMBER({r.setting("remind")}),INT({r.setting("remind")}),TODAY())', DATE),
             ('报提醒天数', f'=N({r.hc("提醒天数")})', INT),
             ('报最后月序', f'=MAX(1,N({r.hc("最后月序")}))', INT),
             ('报最后日', f'=N({r.hc("最后记录日")})', DATE),
             ('报分摊', f'=MAX(1,N({r.hc("分摊方式码")}))', INT),
             ('报开账库存', f'=N({r.hc("开账库存")})', MONEY),
             ('报账套名', f'=IF(TRIM({r.setting("name")}&"")="","宝航公司",TRIM({r.setting("name")}&""))', GEN),
             ('选年', f"=IF(ISNUMBER({home}$B$4),INT({home}$B$4),YEAR(EDATE(报开账日,报最后月序-1)))", INT),
             ('选月', (f"=IF(ISNUMBER({home}$D$4),MAX(1,MIN(12,INT({home}$D$4))),IF(ISNUMBER({home}$B$4),"
                     f"IF(INT({home}$B$4)=YEAR(EDATE(报开账日,报最后月序-1)),MONTH(EDATE(报开账日,报最后月序-1)),12),"
                     f"MONTH(EDATE(报开账日,报最后月序-1))))"), INT),
             ('月末序', f'={mi_of("选年", "选月")}', INT),
             ('年初序', f'=MAX(0,{mi_of("选年", "0")})', INT),
             ('年起序', '=MAX(1,年初序+1)', INT),
             ('本月序', f'=IF(AND(月末序>=1,月末序<={N_MON}),月末序,-1)', INT),
             ('末序', f'=MAX(0,MIN({N_MON},月末序))', INT),
             ('月可算', f'=IF(AND(月末序>=1,月末序<={N_MON}),1,0)', INT),
             ('月末日', '=DATE(选年,选月+1,0)', DATE),
             ('月初日', '=DATE(选年,选月,1)', DATE),
             ('年初日', '=DATE(选年,1,1)', DATE),
             ('范围码', f'=IF(TRIM({home}$F$4&"")="本年",2,IF(TRIM({home}$F$4&"")="开账以来",3,1))', INT),
             ('段起', f'=IF(范围码=1,IF(月末序>=1,月末序,{FAR}),IF(范围码=2,年起序,1))', INT),
             ('段止', '=末序', INT),
             ('段名', '=CHOOSE(范围码,选年&"年"&选月&"月",选年&"年1～"&选月&"月","开账以来（到"&选年&"年"&选月&"月）")', GEN),
             ('段前', '=MAX(0,MIN(段起,末序+1)-1)', INT),                       # 期初＝这个月序月底（段起的上一个月）
             ('段起日', '=MAX(报开账日,EDATE(DATE(YEAR(报开账日),MONTH(报开账日),1),MIN(段起,末序+1)-1))', DATE),
             ('段止日', '=月末日', DATE),
             ('末序止', '=MIN(末序,报最后月序)', INT)]                           # 折旧只算到最后记录那个月
    hidden_names(ws, items, 'A', 'B', row0=3)
    for i, s_ in enumerate(COUNT_SHEETS):
        helper(ws, 3 + i, 'D', s_)
        helper(ws, 3 + i, 'E', f'=N({r.cell(JC, HC2, 5 + i)})', INT)
        helper(ws, 3 + i, 'F', f'=N({r.cell(JC, HC2, 5 + len(COUNT_SHEETS) + i)})', INT)
    nm('红字数', loc(ws.title, 'E', 3, 2 + len(COUNT_SHEETS)))
    nm('注意数', loc(ws.title, 'F', 3, 2 + len(COUNT_SHEETS)))
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 14


def amort(s, e, mamt, last, costf, a, b):
    """amount of an amortized 车辆费用 row inside months a..b"""
    return (f'IF(OR({costf}<>1,{b}<{a},{e}<{a},{s}>{b}),0,{mamt}*(MIN({e},{b})-MAX({s},{a})+1)+IF(AND({e}>={a},{e}<={b}),{last}-{mamt},0))')


def prepaid(s, e, mamt, last, costf, amt, t):
    """待摊 left at the end of month t (registered by then, not amortized yet)"""
    done = f'{mamt}*(MIN({e},{t})-{s}+1)+IF({e}<={t},{last}-{mamt},0)'
    return f'IF(OR({costf}<>1,{s}>{t}),0,ROUND({amt}-({done}),2))'


# ===================================================================== mirrors
LY_KEYS = ['ok', 'du', 'mi', 'v', 'own', 'd', 'p', 'isin', 'fnet', 'cu', 'eu', 'mu', 'ftax', 'mtax', 'q', 'net', 'vol', 'price', 'fee', 'disc',
           'mat', 'efee', 'comm', 'eprice', 'sk', 'ske', 'vk', 'veh$', 'goods$', 'from$', 'to$', 'no$', 'cust$', 'drv$']


def sheet_mly(ws, r):
    ws.sheet_state = 'hidden'
    n = N_LY
    col = mirror(ws, r, 'ly_', LY, LYc, LY_KEYS, n)
    A = lambda k: colof('ly_', k)
    col = local(ws, 'ly_', 'hc', col, n, lambda i: f'=IF(AND({A("ok")}{i}=1,{A("isin")}{i}=0),{A("fnet")}{i}+{A("mu")}{i},0)', MONEY)
    col = local(ws, 'ly_', 'he', col, n, lambda i: f'=-{A("eu")}{i}', MONEY)
    col = local(ws, 'ly_', 'cs', col, n, lambda i: (f'=IF(AND({A("sk")}{i}>0,{A("p")}{i}=对_单位序,{A("du")}{i}>=对_起,{A("du")}{i}<=对_止),'
                                                  f'{A("sk")}{i},0)'), '0')
    col = local(ws, 'ly_', 'es', col, n, lambda i: (f'=IF(AND({A("ske")}{i}>0,{A("q")}{i}=对_单位序,{A("du")}{i}>=对_起,{A("du")}{i}<=对_止),'
                                                  f'{A("ske")}{i},0)'), '0')
    local(ws, 'ly_', 'tk', col, n, lambda i: (f'=IF(AND({A("vk")}{i}>0,{A("v")}{i}=台_车辆序,{A("du")}{i}>=台_起,{A("du")}{i}<=台_止),'
                                            f'{A("vk")}{i},0)'), '0')


FY_KEYS = ['ok', 'du', 'mi', 'v', 'own', 'd', 'p', 'cat_i', 'grp', 'pay_i', 'ded_i', 'q', 'pre', 'n', 's', 'e', 'mamt', 'last', 'costf', 'post',
           'amt', 'qty', 'sk', 'skd', 'vk', 'veh$', 'cat$', 'unit$', 'memo$', 'drv$']


def sheet_mfy(ws, r):
    ws.sheet_state = 'hidden'
    n = N_FY
    col = mirror(ws, r, 'fy_', FY, FYc, FY_KEYS, n)
    A = lambda k: colof('fy_', k)
    ar = lambda i, a, b: amort(f'{A("s")}{i}', f'{A("e")}{i}', f'{A("mamt")}{i}', f'{A("last")}{i}', f'{A("costf")}{i}', a, b)
    pp = lambda i, t: prepaid(f'{A("s")}{i}', f'{A("e")}{i}', f'{A("mamt")}{i}', f'{A("last")}{i}', f'{A("costf")}{i}', f'{A("amt")}{i}', t)
    col = local(ws, 'fy_', 'amr', col, n, lambda i: '=' + ar(i, '段起', '段止'), MONEY)
    col = local(ws, 'fy_', 'amt_t', col, n, lambda i: '=' + ar(i, '台_起序', '台_止序'), MONEY)
    col = local(ws, 'fy_', 'ppy', col, n, lambda i: '=' + pp(i, '年初序'), MONEY)
    col = local(ws, 'fy_', 'ppe', col, n, lambda i: '=' + pp(i, '末序'), MONEY)
    col = local(ws, 'fy_', 'ppo', col, n, lambda i: '=' + pp(i, '0'), MONEY)
    col = local(ws, 'fy_', 'hp', col, n, lambda i: f'=IF(AND({A("post")}{i}=1,{A("pay_i")}{i}=1),-{A("amt")}{i},0)', MONEY)
    col = local(ws, 'fy_', 'hd', col, n, lambda i: f'=IF(AND({A("post")}{i}=1,{A("own")}{i}=2,{A("ded_i")}{i}=1),{A("amt")}{i},0)', MONEY)
    col = local(ws, 'fy_', 'bf', col, n, lambda i: f'=IF(AND({A("post")}{i}=1,{A("pay_i")}{i}=2),-{A("amt")}{i},0)', MONEY)
    col = local(ws, 'fy_', 'cs', col, n, lambda i: (f'=IF(AND({A("sk")}{i}>0,{A("p")}{i}=对_单位序,{A("du")}{i}>=对_起,{A("du")}{i}<=对_止),'
                                                  f'{A("sk")}{i},0)'), '0')
    col = local(ws, 'fy_', 'ds', col, n, lambda i: (f'=IF(AND({A("skd")}{i}>0,{A("q")}{i}=对_单位序,{A("du")}{i}>=对_起,{A("du")}{i}<=对_止),'
                                                  f'{A("skd")}{i},0)'), '0')
    local(ws, 'fy_', 'tk', col, n, lambda i: (f'=IF(AND({A("vk")}{i}>0,{A("v")}{i}=台_车辆序,{A("du")}{i}>=台_起,{A("du")}{i}<=台_止),'
                                            f'{A("vk")}{i},0)'), '0')


ZJ_KEYS = ['ok', 'du', 'mi', 'acc_i', 'peer_i', 'net', 'eff', 'ct', 'cat_i', 'bk_u', 'grp', 'p', 'd', 'v', 'own', 'q', 'ded', 'su', 'sk', 'vk',
           'acc_t', 'memo$', 'party$', 'cat$', 'veh$']


def sheet_mzj(ws, r):
    ws.sheet_state = 'hidden'
    n = N_ZJ
    col = mirror(ws, r, 'zj_', ZJ, ZJc, ZJ_KEYS, n)
    A = lambda k: colof('zj_', k)
    T = CT
    col = local(ws, 'zj_', 'hs', col, n, lambda i: f'=IF({A("su")}{i}>0,-{A("net")}{i},0)', MONEY)
    col = local(ws, 'zj_', 'od', col, n, lambda i: f'=IF({A("eff")}{i}={T["往来款"]},-{A("net")}{i},0)', MONEY)
    col = local(ws, 'zj_', 'bd', col, n, lambda i: f'=IF({A("eff")}{i}={T["司机往来"]},-{A("net")}{i},0)', MONEY)
    col = local(ws, 'zj_', 'wd', col, n, lambda i: f'=IF({A("eff")}{i}={T["发工资"]},{A("net")}{i},0)', MONEY)
    col = local(ws, 'zj_', 'vc', col, n, lambda i: f'=IF(AND({A("eff")}{i}={T["车辆费用"]},{A("ded")}{i}=0),-{A("net")}{i},0)', MONEY)
    col = local(ws, 'zj_', 'cs', col, n, lambda i: (f'=IF(AND({A("sk")}{i}>0,{A("su")}{i}=对_单位序,{A("du")}{i}>=对_起,{A("du")}{i}<=对_止),'
                                                  f'{A("sk")}{i},0)'), '0')
    col = local(ws, 'zj_', 'tk', col, n, lambda i: (f'=IF(AND({A("vk")}{i}>0,{A("v")}{i}=台_车辆序,{A("du")}{i}>=台_起,{A("du")}{i}<=台_止),'
                                                  f'{A("vk")}{i},0)'), '0')
    # 资金日记账：选的账户（0＝全部）、类别（0＝全部）、日期；全部账户时内部转账不列（加起来是 0），选了内部转账类别的照列
    col = local(ws, 'zj_', 'jx', col, n, lambda i: (
        f'=IF(AND({A("ok")}{i}=1,{A("du")}{i}>=日_起,{A("du")}{i}<=日_止,OR(日_类别序=0,{A("cat_i")}{i}=日_类别序),'
        f'OR(AND(日_账户序=0,OR({A("eff")}{i}<>{T["内部转账"]},日_类别序>0)),{A("acc_i")}{i}=日_账户序,'
        f'AND({A("eff")}{i}={T["内部转账"]},{A("peer_i")}{i}=日_账户序))),1,0)'), INT)
    jx = colof('zj_', 'jx')
    col = local(ws, 'zj_', 'jn', col, n, lambda i: (f'=IF({jx}{i}=0,0,IF(日_账户序=0,{A("net")}{i},IF({A("acc_i")}{i}=日_账户序,{A("net")}{i},'
                                                  f'-{A("net")}{i})))'), MONEY)
    local(ws, 'zj_', 'jc', col, n, lambda i: f'={jx}{i}' if i == 2 else f'={CL(col)}{i - 1}+{jx}{i}', INT)


XB_BLOCKS = [('gz_', GZ, GZc, ['ok', 'du', 'mi', 'd', 'v', 'bk', 'total', 'vk'], N_GZ, R0),
             ('cg_', CG, CGc, ['ok', 'du', 'mi', 'p', 'fp_u', 'b', 'amt', 'fee', 'cost', 'net', 'sk', 'fsk', 'goods$', 'veh$'], N_CG, R0),
             ('xs_', XS, XSc, ['ok', 'du', 'mi', 'p', 'amt', 'fee', 'rv', 'tax', 'net', 'price', 'sk', 'goods$', 'veh$', 'inv$'], N_XS, R0),
             ('kc_', KC, KCc, ['ok', 'mi', 'amt'], N_KC, R0),
             ('tz_', TZ, TZc, ['ok', 'du', 'mi', 'typ', 'p', 'd', 'q', 'v', 'bk_u', 'amt', 'sk', 'qsk', 'vk', 'memo$', 'type$'], N_TZ, R0),
             ('fp_', FP, FPc, ['ok', 'mi', 'p', 'dir_i', 'amt'], N_FP, R0),
             ('qc_', QC, QCc, ['ok', 'it', 'amt'], N_QC, R0),
             ('dw_', DW, DWc, ['name$', 'ok', 'type_i', 'ar0', 'ap0', 'o0', 'contact$', 'type$'], N_DW, R0),
             ('ry_', RY, RYc, ['name$', 'ok', 'post_i', 'bk_i', 'base', 'b0', 'w0', 'e1', 'e2', 'phone$', 'state$', 'veh$', 'post$'], N_RY, R0),
             ('cl_', CLV, CLc, ['no$', 'ok', 'own_i', 'kind_i', 'mv', 'q', 'fa', 'cost', 'isnew', 'acq', 'onet', 'base', 'mdep', 's1', 'end',
                                'adjm', 'adj', 'di', 'cumd', 'gain', 'damt', 'drv$', 'phone$', 'owner$', 'settle$', 'e1', 'e2', 'e3', 'e4',
                                'e5', 'e6'], N_CL, R0),
             ('ac_', JC, {**ACCc, **JCh}, ['name$', 'accok', 'acctype', 'open', 'type$'], N_ACC, ACC0),
             ('ca_', JC, {**CATc, **JCh}, ['name$', 'catok', 'cattype', 'catbk', 'catgrp'], N_CAT, CAT0)]


def sheet_mxb(ws, r):
    ws.sheet_state = 'hidden'
    col = 1
    for prefix, sheet, cmap, keys, n, row0 in XB_BLOCKS:
        col = mirror(ws, r, prefix, sheet, cmap, keys, n, start_col=col, row0=row0)
        A = lambda k, p=prefix: colof(p, k)
        if prefix == 'gz_':
            col = local(ws, 'gz_', 'tk', col, n, lambda i: (f'=IF(AND({A("vk")}{i}>0,{A("v")}{i}=台_车辆序,'
                                                          f'INT({A("vk")}{i}/100000)>=台_起,INT({A("vk")}{i}/100000)<=台_止),{A("vk")}{i},0)'), '0')
        elif prefix == 'cg_':
            col = local(ws, 'cg_', 'sa', col, n, lambda i: f'=IF({A("ok")}{i}=1,{A("amt")}{i}+IF({A("fp_u")}{i}={A("p")}{i},{A("fee")}{i},0),0)', MONEY)
            col = local(ws, 'cg_', 'fa', col, n, lambda i: (f'=IF(AND({A("ok")}{i}=1,{A("fee")}{i}<>0,{A("fp_u")}{i}<>{A("p")}{i}),'
                                                          f'{A("fee")}{i},0)'), MONEY)
            col = local(ws, 'cg_', 'gk', col, n, lambda i: f'=IF({A("ok")}{i}=1,TRIM({A("goods")}{i}),"")', GEN)
            # 记到往来单位的（我们欠他的，所以是负的）
            col = local(ws, 'cg_', 'hs', col, n, lambda i: f'=-{A("sa")}{i}', MONEY)
            col = local(ws, 'cg_', 'hf', col, n, lambda i: f'=-{A("fa")}{i}', MONEY)
            col = local(ws, 'cg_', 'cs', col, n, lambda i: (f'=IF(AND({A("sk")}{i}>0,{A("p")}{i}=对_单位序,{A("du")}{i}>=对_起,'
                                                          f'{A("du")}{i}<=对_止),{A("sk")}{i},0)'), '0')
            col = local(ws, 'cg_', 'fs', col, n, lambda i: (f'=IF(AND({A("fsk")}{i}>0,{A("fp_u")}{i}=对_单位序,{A("du")}{i}>=对_起,'
                                                          f'{A("du")}{i}<=对_止),{A("fsk")}{i},0)'), '0')
        elif prefix == 'xs_':
            col = local(ws, 'xs_', 'gk', col, n, lambda i: f'=IF({A("ok")}{i}=1,TRIM({A("goods")}{i}),"")', GEN)
            col = local(ws, 'xs_', 'cs', col, n, lambda i: (f'=IF(AND({A("sk")}{i}>0,{A("p")}{i}=对_单位序,{A("du")}{i}>=对_起,'
                                                          f'{A("du")}{i}<=对_止),{A("sk")}{i},0)'), '0')
        elif prefix == 'tz_':
            col = local(ws, 'tz_', 'dh', col, n, lambda i: (f'=IF({A("ok")}{i}=0,0,CHOOSE(MAX(1,{A("typ")}{i}),-{A("amt")}{i},{A("amt")}{i},'
                                                          f'-{A("amt")}{i},-{A("amt")}{i},{A("amt")}{i},0))'), MONEY)
            col = local(ws, 'tz_', 'dq', col, n, lambda i: f'=IF(AND({A("ok")}{i}=1,{A("typ")}{i}=4),{A("amt")}{i},0)', MONEY)
            col = local(ws, 'tz_', 'cs', col, n, lambda i: (f'=IF(AND({A("sk")}{i}>0,{A("p")}{i}=对_单位序,{A("du")}{i}>=对_起,'
                                                          f'{A("du")}{i}<=对_止),{A("sk")}{i},0)'), '0')
            col = local(ws, 'tz_', 'qs', col, n, lambda i: (f'=IF(AND({A("qsk")}{i}>0,{A("q")}{i}=对_单位序,{A("du")}{i}>=对_起,'
                                                          f'{A("du")}{i}<=对_止),{A("qsk")}{i},0)'), '0')
            col = local(ws, 'tz_', 'tk', col, n, lambda i: (f'=IF(AND({A("vk")}{i}>0,{A("v")}{i}=台_车辆序,{A("du")}{i}>=台_起,'
                                                          f'{A("du")}{i}<=台_止),{A("vk")}{i},0)'), '0')
        col += 1
