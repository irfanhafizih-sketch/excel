"""报表本 hidden sheets: 列表、镜像 (one row per entry row), 订单底稿 (one row per order: contract, delivered, paid, 国补 at the period end
and at the year start, period revenue / cost / expenses), 客户底稿, 月度底稿 (P&L and cash of every month from 开账), 库存底稿 (brand
stock of every month), 资产底稿, 期间底稿 (shop × brand revenue, cost, expenses and their allocation), 往来底稿, 账户底稿."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout_wd import *
from calc_wd import esc, tr
from rbase_wd import *

NB = N_BRAND
NS = N_SHOP
N_DW = CAPS['dw']
N_ZC = CAPS['zc']


def cols_of(keys, start=2):
    return {k: CL(start + i) for i, k in enumerate(keys)}


# ---------------------------------------------------------------- 列表 (master data copied from 基础资料)
LBC = cols_of(['shop', 'brand', 'bopen', 'acc', 'atype', 'aopen', 'afirst', 'cat', 'ctype', 'cpl', 'cfirst', 'blank1', 'cust', 'fyf', 'fyc'])
N_FY = N_CAT + 3                 # 费用汇总 rows: the 收支类别 of type 费用 / 其他收入, then 折旧摊销, 存货盘盈盘亏报损, 赠品


def build_lb(ws, r):
    ws['A1'] = '基础资料的清单（从录入本读）'
    ws['A1'].font = F_NOTE
    for k, c in LBC.items():
        helper(ws, 5, c, k)
    for i in range(max(NS, NB, N_ACC, N_CAT)):
        x = D0 + i
        jr = JC0 + i
        if i < NS:
            ws[f'{LBC["shop"]}{x}'] = f"={r.cell(JC, JC_SHOP['name'], jr)}&\"\""
        if i < NB:
            ws[f'{LBC["brand"]}{x}'] = f"={r.cell(JC, JC_BRAND['name'], jr)}&\"\""
            ws[f'{LBC["bopen"]}{x}'] = f"=N({r.cell(JC, JC_H['brand_open'], jr)})"
        if i < N_ACC:
            ws[f'{LBC["acc"]}{x}'] = f"={r.cell(JC, JC_ACC['name'], jr)}&\"\""
            ws[f'{LBC["atype"]}{x}'] = f"=N({r.cell(JC, JC_H['acc_type'], jr)})"
            ws[f'{LBC["aopen"]}{x}'] = f"=N({r.cell(JC, JC_H['acc_open'], jr)})"
            ws[f'{LBC["afirst"]}{x}'] = f"=N({r.cell(JC, JC_H['acc_first'], jr)})"
        if i < N_CAT:
            ws[f'{LBC["cat"]}{x}'] = f"={r.cell(JC, JC_CAT['name'], jr)}&\"\""
            ws[f'{LBC["ctype"]}{x}'] = f"=N({r.cell(JC, JC_H['cat_type'], jr)})"
            ws[f'{LBC["cpl"]}{x}'] = f"=N({r.cell(JC, JC_H['cat_pl'], jr)})"
            ws[f'{LBC["cfirst"]}{x}'] = f"=N({r.cell(JC, JC_H['cat_first'], jr)})"
    for i in range(N_FY):
        x = D0 + i
        if i < N_CAT:
            ws[f'{LBC["fyf"]}{x}'] = (f'=IF(AND({LBC["cfirst"]}{x}=1,OR({LBC["ctype"]}{x}={T_FY},{LBC["ctype"]}{x}={T_QS})),1,0)')
        else:
            ws[f'{LBC["fyf"]}{x}'] = 1
        ws[f'{LBC["fyc"]}{x}'] = f'=SUM(${LBC["fyf"]}${D0}:{LBC["fyf"]}{x})'
    for k, n in (('shop', NS), ('brand', NB), ('bopen', NB), ('acc', N_ACC), ('atype', N_ACC), ('aopen', N_ACC), ('afirst', N_ACC),
                 ('cat', N_CAT), ('ctype', N_CAT), ('cpl', N_CAT), ('cfirst', N_CAT), ('fyf', N_FY), ('fyc', N_FY)):
        nm(f'lb_{k}', loc(LB, LBC[k], D0, D0 + n - 1))
    ws.sheet_state = 'hidden'


# ---------------------------------------------------------------- mirror specs
def mirror_specs():
    MIRRORS.clear()
    if A:
        spec(XSM, XS, XS_T.c, R0, XS_T.n, 'xs', ['oq', 'first', 'sq', 'bq', 'ms', 'md', 'va', 'vg', 'vc', 'vp', 'vq', 'ok', 'du', 'ddu'],
             ['no', 'cust'])
        spec(CGM, CG, CG_T.c, R0, CG_T.n, 'cg', ['mi', 'uq', 'bq', 'vb', 'vr', 'net', 'ok', 'du'], ['no'])
    else:
        n = lambda s: IMP[s]['cap']
        spec(DOM, DO, IMP_COL[DO], R0, n(DO), 'do', ['oq', 'ofirst', 'sq', 'ms', 'va', 'vg', 'ok', 'du'], ['r_no', 'r_cust'])
        spec(BCM, BC, BC_T.c, R0, BC_T.n, 'bc', ['oq', 'inx', 'ms', 'sq', 'va', 'vg', 'vp', 'vq', 'ok', 'du'], ['no', 'cust'])
        spec(DXM, DX, IMP_COL[DX], R0, n(DX), 'dx', ['oq', 'sq', 'bq', 'md', 'va', 'vc', 'ok', 'du', 'dfirst'], ['dkey', 'r_no'])
        spec(DRM, DR, IMP_COL[DR], R0, n(DR), 'dr', ['uq', 'bq', 'mi', 'va', 'ok', 'du', 'dfirst'], ['dkey'])
        spec(DKM, DK, IMP_COL[DK], R0, n(DK), 'dk', ['bq', 'sm', 'va', 'ok'])
    spec(ZJM, ZJ, ZJ_T.c, R0, ZJ_T.n, 'zj', ['du', 'mi', 'aq', 'tq', 'cq', 'ct', 'pl', 'oq', 'uq', 'sq', 'bq', 'pmi', 'smn', 'net', 'sus',
                                           'ok', 'inc', 'exp'], ['memo', 'no'])
    spec(FYM, FY, FY_T.c, R0, FY_T.n, 'fy', ['du', 'mi', 'cq', 'ct', 'pl', 'uq', 'sq', 'bq', 'oq', 'pmi', 'smn', 'amt', 'ok'], ['memo'])
    spec(KTM, KT, KT_T.c, R0, KT_T.n, 'kt', ['du', 'mi', 'bq', 'sq', 'tc', 'dv', 'pl', 'cost', 'ok'])
    spec(ZCM, ZC, ZC_T.c, R0, ZC_T.n, 'zc', ['du', 'ddu', 'mi', 'sq', 'pl', 'ms', 'me', 'mon', 'tot', 'post', 'ok', 'orig', 'pre',
                                           'price'], ['no', 'name'])
    spec(QCM, QC, QC_T.c, R0, QC_T.n, 'qc', ['iq', 'amt', 'ok'])
    spec(DWM, DW, DW_T.c, R0, DW_T.n, 'dw', ['first', 'tcode', 'h0', 'o0'], ['name'])


# ---------------------------------------------------------------- 订单底稿 columns
OD_KEYS = (['src', 'src2', 'ex', 'no', 'cust', 'sq', 'du', 'ms0', 'cE', 'gcE', 'cB', 'gcB', 'pp', 'pq', 'dE', 'dS', 'dB', 'kE', 'kS',
            'gdE', 'gdB', 'pE', 'pB', 'qsE', 'qsB', 'nE', 'cnE', 'aE', 'nB', 'cnB', 'aB', 'qE', 'qB', 'xE', 'xB', 'arE', 'avE', 'arB',
            'avB', 'gbE', 'gbB', 'tail', 'revP', 'costP', 'gpP', 'expP', 'lastd', 'lastp', 'b1', 'nbr', 'ob', 'st', 'dw', 'dt', 'dg',
            'open', 'copen', 'pf', 'cpf', 'gf', 'cgf', 'ck', 'cf', 'ncust', 'cs', 'csf', 'ksel', 'cksel', 'ratio', 'kdb', 'kdx'])
ODC = cols_of(OD_KEYS)


def od(k, x):
    return f'${ODC[k]}{x}'


def odr(k):
    return f'od_{k}'


def build_od(ws):
    ws['A1'] = '每一张订单一行：合同、已交货、已收、国补（截止期末、年初），本期收入、成本、费用（报表从这里加；别改）'
    ws['A1'].font = F_NOTE
    n = N_ORD
    r1 = D0 + n - 1
    for k, c in ODC.items():
        helper(ws, 5, c, k)
        nm(odr(k), loc(ODD, c, D0, r1))
    helper(ws, 2, 'A', '国补到账没填订单号的（到期末）')
    helper(ws, 2, 'B', f'=SUMIFS(zj_gr0,zj_mi,"<="&末序)', MONEY)
    helper(ws, 3, 'A', '国补到账没填订单号的（到年初）')
    helper(ws, 3, 'B', f'=SUMIFS(zj_gr0,zj_mi,"<="&初序)', MONEY)
    nm('国补池末', f"'{ODD}'!$B$2")
    nm('国补池初', f"'{ODD}'!$B$3")
    helper(ws, 4, 'A', '订单数')
    helper(ws, 4, 'B', f'=SUM({odr("ex")})', INT)
    nm('订单数', f"'{ODD}'!$B$4")
    sumifs = lambda val, crit: f'SUMIFS({val},{crit})'
    for i in range(n):
        x = D0 + i
        k = i + 1
        g = lambda key: od(key, x)
        f = {}
        if A:
            f['src'] = f'=IFERROR(MATCH({k},xs_fk,0),0)'
            f['src2'] = '=0'
            f['ex'] = f'=IF({g("src")}>0,1,0)'
            f['no'] = f'=IF({g("ex")}=0,"",INDEX(xs_no,{g("src")}))'
            f['cust'] = f'=IF({g("ex")}=0,"",TRIM(INDEX(xs_cust,{g("src")})))'
            f['sq'] = f'=IF({g("ex")}=0,0,INDEX(xs_sq,{g("src")}))'
            f['du'] = f'=IF({g("ex")}=0,0,INDEX(xs_du,{g("src")}))'
            cnt = lambda v, t: f'SUMIFS(xs_{v},xs_oq,{k},xs_ms,"<="&{t})'
            f['cE'] = f'=IF({g("ex")}=0,0,{cnt("va", "末序")})'
            f['gcE'] = f'=IF({g("ex")}=0,0,{cnt("vg", "末序")})'
            f['cB'] = f'=IF({g("ex")}=0,0,{cnt("va", "初序")})'
            f['gcB'] = f'=IF({g("ex")}=0,0,{cnt("vg", "初序")})'
            f['pp'] = f'=IF({g("ex")}=0,0,SUMIFS(xs_vp,xs_oq,{k}))'
            f['pq'] = f'=IF({g("ex")}=0,0,SUMIFS(xs_vq,xs_oq,{k}))'
            dl = lambda v, t: f'SUMIFS(xs_{v},xs_oq,{k},xs_md,"<="&{t})'
            for key, v, t in (('dE', 'va', '末序'), ('dS', 'va', '起前序'), ('dB', 'va', '初序'), ('kE', 'vc', '末序'),
                              ('kS', 'vc', '起前序'), ('gdE', 'vg', '末序'), ('gdB', 'vg', '初序')):
                f[key] = f'=IF({g("ex")}=0,0,{dl(v, t)})'
            f['lastd'] = f'=IF({g("ex")}=0,0,_xlfn.MAXIFS(xs_ddu,xs_oq,{k},xs_ok,1,xs_md,"<="&末序))'
            f['b1'] = f'=IF({g("ex")}=0,0,INDEX(xs_bq,{g("src")}))'
            f['nbr'] = f'=IF({g("ex")}=0,0,COUNTIFS(xs_oq,{k},xs_ok,1,xs_bq,"<>"&{g("b1")}))'
        else:
            f['src'] = f'=IFERROR(MATCH({k},do_fk,0),0)'
            f['src2'] = f'=IFERROR(MATCH({k},bc_oq,0),0)'
            newbc = f'AND({g("src2")}>0,INDEX(bc_inx,MAX(1,{g("src2")}))=0)'
            f['ex'] = f'=IF(OR({g("src")}>0,{newbc}),1,0)'
            f['no'] = f'=IF({g("src")}>0,INDEX(do_r_no,{g("src")}),IF({g("src2")}>0,INDEX(bc_no,{g("src2")}),""))'
            fb = f'IF({g("src")}>0,TRIM(INDEX(do_r_cust,{g("src")})),"")'
            f['cust'] = (f'=IF({g("ex")}=0,"",IF({g("src2")}>0,IF(TRIM(INDEX(bc_cust,{g("src2")}))<>"",TRIM(INDEX(bc_cust,{g("src2")})),'
                         f'{fb}),{fb}))')
            f['sq'] = f'=IF({g("ex")}=0,0,IF({g("src")}>0,INDEX(do_sq,{g("src")}),INDEX(bc_sq,{g("src2")})))'
            f['du'] = f'=IF({g("ex")}=0,0,IF({g("src")}>0,INDEX(do_du,{g("src")}),INDEX(bc_du,{g("src2")})))'
            bcadj = lambda v: f'IF({g("ms0")}<=末序,SUMIFS(bc_{v},bc_oq,{k}),0)'
            bcadjB = lambda v: f'IF({g("ms0")}<=初序,SUMIFS(bc_{v},bc_oq,{k}),0)'
            f['cE'] = f'=IF({g("ex")}=0,0,SUMIFS(do_va,do_oq,{k},do_ms,"<="&末序)+{bcadj("va")})'
            f['gcE'] = f'=IF({g("ex")}=0,0,SUMIFS(do_vg,do_oq,{k},do_ms,"<="&末序)+{bcadj("vg")})'
            f['cB'] = f'=IF({g("ex")}=0,0,SUMIFS(do_va,do_oq,{k},do_ms,"<="&初序)+{bcadjB("va")})'
            f['gcB'] = f'=IF({g("ex")}=0,0,SUMIFS(do_vg,do_oq,{k},do_ms,"<="&初序)+{bcadjB("vg")})'
            f['pp'] = f'=IF({g("ex")}=0,0,SUMIFS(bc_vp,bc_oq,{k}))'
            f['pq'] = f'=IF({g("ex")}=0,0,SUMIFS(bc_vq,bc_oq,{k}))'
            dl = lambda v, t: f'SUMIFS(dx_{v},dx_oq,{k},dx_md,"<="&{t})'
            for key, v, t in (('dE', 'va', '末序'), ('dS', 'va', '起前序'), ('dB', 'va', '初序'), ('kE', 'vc', '末序'),
                              ('kS', 'vc', '起前序')):
                f[key] = f'=IF({g("ex")}=0,0,{dl(v, t)})'
            # 国补 of the delivered part = contract 国补 × delivered ÷ contract (all of it once everything is delivered)
            f['gdE'] = f'=IF(ABS({g("cE")})<0.005,0,ROUND({g("gcE")}*MIN(1,MAX(0,{g("dE")}/{g("cE")})),2))'
            f['gdB'] = f'=IF(ABS({g("cB")})<0.005,0,ROUND({g("gcB")}*MIN(1,MAX(0,{g("dB")}/{g("cB")})),2))'
            f['lastd'] = f'=IF({g("ex")}=0,0,_xlfn.MAXIFS(dx_du,dx_oq,{k},dx_ok,1,dx_md,"<="&末序))'
            f['b1'] = f'=IF({g("ex")}=0,0,IFERROR(INDEX(dx_bq,MATCH({k},dx_oq,0)),0))'
            f['nbr'] = f'=IF({g("ex")}=0,0,COUNTIFS(dx_oq,{k},dx_ok,1,dx_bq,"<>"&{g("b1")}))'
        f['ms0'] = f'=IF({g("du")}>0,(YEAR({g("du")})-YEAR(开账日期))*12+MONTH({g("du")})-MONTH(开账日期)+1,0)'
        f['pE'] = f'=IF({g("ex")}=0,0,{g("pp")}+SUMIFS(zj_kr,zj_oq,{k},zj_mi,"<="&末序))'
        f['pB'] = f'=IF({g("ex")}=0,0,{g("pp")}+SUMIFS(zj_kr,zj_oq,{k},zj_mi,"<="&初序))'
        f['qsE'] = f'=IF({g("ex")}=0,0,{g("pq")}+SUMIFS(zj_gr,zj_oq,{k},zj_mi,"<="&末序))'
        f['qsB'] = f'=IF({g("ex")}=0,0,{g("pq")}+SUMIFS(zj_gr,zj_oq,{k},zj_mi,"<="&初序))'
        for t, pool in (('E', '国补池末'), ('B', '国补池初')):
            f['n' + t] = f'=MAX(0,{g("gd" + t)}-{g("qs" + t)})'
            f['cn' + t] = f'={g("n" + t)}' if i == 0 else f'={od("cn" + t, x - 1)}+{g("n" + t)}'
            f['a' + t] = f'=MAX(0,MIN({g("n" + t)},{pool}-({g("cn" + t)}-{g("n" + t)})))'
            f['q' + t] = f'={g("qs" + t)}+{g("a" + t)}'
            f['x' + t] = f'=({g("d" + t)}-{g("gd" + t)})-{g("p" + t)}'
            f['ar' + t] = f'=MAX(0,{g("x" + t)})'
            f['av' + t] = f'=MAX(0,-{g("x" + t)})'
            f['gb' + t] = f'={g("gd" + t)}-{g("q" + t)}'
        f['tail'] = f'=({g("cE")}-{g("gcE")})-{g("pE")}'
        f['revP'] = f'={g("dE")}-{g("dS")}'
        f['costP'] = f'={g("kE")}-{g("kS")}'
        f['gpP'] = f'={g("revP")}-{g("costP")}'
        f['expP'] = f'=IF({g("ex")}=0,0,SUMIFS(zj_pa,zj_oq,{k},zj_op,1)+SUMIFS(fy_pa,fy_oq,{k},fy_op,1))'
        f['lastp'] = f'=IF({g("ex")}=0,0,_xlfn.MAXIFS(zj_du,zj_oq,{k},zj_ct,{T_KS},zj_sus,0,zj_ok,1,zj_mi,"<="&末序))'
        f['ob'] = f'=IF({g("nbr")}=0,{g("b1")},0)'
        full = f'ABS({g("dE")}-{g("cE")})<0.005'
        f['st'] = (f'=IF({g("ex")}=0,"",IF(AND(ABS({g("cE")})<0.005,ABS({g("dE")})<0.005),IF({g("ms0")}>末序,"","全退或没金额"),'
                   f'IF(ABS({g("dE")})<0.005,"未交货",IF({full},IF(AND(ABS({g("xE")})<0.005,ABS({g("gbE")})<0.005),"已结清","已交货"),'
                   f'"部分交货"))))')
        f['dw'] = f'=IF(AND({g("ex")}=1,{g("ms0")}<=末序,{g("cE")}>0.005,{g("dE")}<{g("cE")}-0.005),账龄日-{g("du")},"")'
        f['dt'] = f'=IF(AND({g("arE")}>0.005,{g("lastd")}>0),账龄日-{g("lastd")},"")'
        f['dg'] = f'=IF(AND({g("gbE")}>0.005,{g("lastd")}>0),账龄日-{g("lastd")},"")'
        nz = lambda key: f'ABS({g(key)})>0.005'
        f['open'] = (f'=IF(AND({g("ex")}=1,{g("ms0")}<=末序,OR({nz("arE")},{nz("avE")},{nz("tail")},{nz("gbE")},'
                     f'AND({g("cE")}>0.005,{g("dE")}<{g("cE")}-0.005))),1,0)')
        f['pf'] = f'=IF(AND({g("ex")}=1,OR({nz("revP")},{nz("costP")},{nz("expP")})),1,0)'
        f['gf'] = f'=IF(AND({g("ex")}=1,{g("ms0")}<=末序,OR({nz("gcE")},{nz("qE")})),1,0)'
        for flag, cum in (('open', 'copen'), ('pf', 'cpf'), ('gf', 'cgf')):
            f[cum] = f'={g(flag)}' if i == 0 else f'={od(cum, x - 1)}+{g(flag)}'
        f['ck'] = f'=IF({g("ex")}=0,"",IF({g("cust")}="","（未填客户）",{g("cust")}))'
        prior = '0' if i == 0 else f'IFERROR(MATCH({esc(g("ck"))},${ODC["ck"]}${D0}:{ODC["ck"]}{x - 1},0),0)'
        f['cf'] = f'=IF(AND({g("ck")}<>"",{prior}=0),1,0)'
        f['ncust'] = f'={g("cf")}' if i == 0 else f'={od("ncust", x - 1)}+{g("cf")}'
        f['cs'] = (f'=IF({g("ck")}="",0,IF({g("cf")}=1,{g("ncust")},INDEX(${ODC["cs"]}${D0}:{ODC["cs"]}{max(D0, x - 1)},MAX(1,{prior}))))'
                   if i > 0 else f'=IF({g("ck")}="",0,1)')
        f['csf'] = f'=IF({g("cf")}=1,{g("cs")},0)'
        f['ksel'] = f'=IF(AND({g("ex")}=1,{g("cs")}=选客户序,{g("ms0")}<=末序),1,0)'
        f['cksel'] = f'={g("ksel")}' if i == 0 else f'={od("cksel", x - 1)}+{g("ksel")}'
        f['ratio'] = f'=IF(ABS({g("cE")})<0.005,0,{g("gcE")}/{g("cE")})'
        if A:
            f['kdb'] = f['kdx'] = '=0'
        else:
            # 客户对账单 (b): delivered before 对账起, and the customer's part of it (国补 by the order's share, rounded once per order)
            f['kdb'] = f'=IF({g("ksel")}=0,0,SUMIFS(dx_va,dx_oq,{k},dx_ok,1,dx_du,"<"&对账起))'
            f['kdx'] = f'={g("kdb")}-ROUND({g("ratio")}*{g("kdb")},2)'
        for key, v in f.items():
            fmt = (GEN if key in ('no', 'cust', 'st', 'ck') else DATE if key in ('du', 'lastd', 'lastp') else MONEY
                   if key in ('cE', 'gcE', 'cB', 'gcB', 'pp', 'pq', 'dE', 'dS', 'dB', 'kE', 'kS', 'gdE', 'gdB', 'pE', 'pB', 'qsE', 'qsB',
                              'nE', 'cnE', 'aE', 'nB', 'cnB', 'aB', 'qE', 'qB', 'xE', 'xB', 'arE', 'avE', 'arB', 'avB', 'gbE', 'gbB',
                              'tail', 'revP', 'costP', 'gpP', 'expP') else '0.0000' if key == 'ratio' else INT)
            ws.cell(x, CI(ODC[key]), v).number_format = fmt
        ws.cell(x, 1, k)
    ws.sheet_state = 'hidden'


# ---------------------------------------------------------------- 客户底稿 (one row per customer)
KH_KEYS = ['src', 'name', 'n_open', 'cE', 'gcE', 'pE', 'tail', 'arE', 'avE', 'gbE', 'n_p', 'revP', 'costP', 'gpP', 'expP', 'fo', 'cfo',
           'fp', 'cfp']
KHC = cols_of(KH_KEYS)
KHD = '客户底稿'


def build_kh(ws):
    ws['A1'] = '每一个客户一行（按订单底稿加）'
    ws['A1'].font = F_NOTE
    n = N_ORD
    r1 = D0 + n - 1
    for k, c in KHC.items():
        helper(ws, 5, c, k)
        nm(f'kh_{k}', loc(KHD, c, D0, r1))
    for i in range(n):
        x = D0 + i
        j = i + 1
        g = lambda key: f'${KHC[key]}{x}'
        f = {'src': f'=IFERROR(MATCH({j},od_csf,0),0)'}
        f['name'] = f'=IF({g("src")}=0,"",INDEX(od_ck,{g("src")}))'
        s_open = lambda v: f'IF({g("src")}=0,0,SUMIFS(od_{v},od_cs,{j},od_open,1))'
        s_p = lambda v: f'IF({g("src")}=0,0,SUMIFS(od_{v},od_cs,{j},od_pf,1))'
        f['n_open'] = f'=IF({g("src")}=0,0,COUNTIFS(od_cs,{j},od_open,1))'
        for v in ('cE', 'gcE', 'pE', 'tail', 'arE', 'avE', 'gbE'):
            f[v] = '=' + s_open(v)
        f['n_p'] = f'=IF({g("src")}=0,0,COUNTIFS(od_cs,{j},od_pf,1))'
        for v in ('revP', 'costP', 'gpP', 'expP'):
            f[v] = '=' + s_p(v)
        f['fo'] = f'=IF({g("n_open")}>0,1,0)'
        f['fp'] = f'=IF({g("n_p")}>0,1,0)'
        f['cfo'] = f'={g("fo")}' if i == 0 else f'=${KHC["cfo"]}{x - 1}+{g("fo")}'
        f['cfp'] = f'={g("fp")}' if i == 0 else f'=${KHC["cfp"]}{x - 1}+{g("fp")}'
        for key, v in f.items():
            ws.cell(x, CI(KHC[key]), v).number_format = GEN if key == 'name' else (INT if key in ('src', 'n_open', 'n_p', 'fo', 'cfo',
                                                                                                  'fp', 'cfp') else MONEY)
    ws.sheet_state = 'hidden'


# ---------------------------------------------------------------- mirror extras (after the order table exists)
def zj_extras(ws):
    c = lambda k, x: mc(ZJM, k, x)
    fee = lambda x: f'AND({c("ok", x)}=1,{c("sus", x)}=0,OR({c("ct", x)}={T_FY},{c("ct", x)}={T_QS}))'
    oper = '+'.join(f'({{pl}}={p})' for p in P_OPER)
    specs = [
        ('kr', lambda x: f'=IF(AND({c("ok", x)}=1,{c("sus", x)}=0,{c("ct", x)}={T_KS}),{c("net", x)},0)'),
        ('gr', lambda x: f'=IF(AND({c("ok", x)}=1,{c("sus", x)}=0,{c("ct", x)}={T_GB},{c("oq", x)}>0),{c("net", x)},0)'),
        ('gr0', lambda x: f'=IF(AND({c("ok", x)}=1,{c("sus", x)}=0,{c("ct", x)}={T_GB},{c("oq", x)}=0),{c("net", x)},0)'),
        ('fe', lambda x: f'=IF({fee(x)},1,0)'),
        ('em', lambda x: f'=IF({c("fe", x)}=1,-{c("net", x)}/{c("smn", x)},0)'),
        ('ea', lambda x: f'=IF({c("fe", x)}=1,{c("pmi", x)},0)'),
        ('ez', lambda x: f'=IF({c("fe", x)}=1,{c("pmi", x)}+{c("smn", x)}-1,-1)'),
        ('se', lambda x: f'=IF({c("fe", x)}=1,IF({c("sq", x)}>0,{c("sq", x)},IF({c("oq", x)}>0,INDEX(od_sq,{c("oq", x)}),0)),0)'),
        ('be', lambda x: f'=IF({c("fe", x)}=1,IF({c("bq", x)}>0,{c("bq", x)},IF({c("oq", x)}>0,INDEX(od_ob,{c("oq", x)}),0)),0)'),
        ('op', lambda x: f'=IF(AND({c("fe", x)}=1,({oper.format(pl=c("pl", x))})>0),1,0)'),
        ('pa', lambda x: f'=IF({c("fe", x)}=1,{c("em", x)}*MAX(0,MIN({c("ez", x)},末序)-MAX({c("ea", x)},起序)+1),0)'),
        ('xE', lambda x: f'=IF({c("fe", x)}=1,{c("em", x)}*MAX(0,MIN({c("ez", x)},末序)-{c("ea", x)}+1)'
                         f'-IF({c("mi", x)}<=末序,-{c("net", x)},0),0)'),
        ('xB', lambda x: f'=IF({c("fe", x)}=1,{c("em", x)}*MAX(0,MIN({c("ez", x)},初序)-{c("ea", x)}+1)'
                         f'-IF({c("mi", x)}<=初序,-{c("net", x)},0),0)'),
        ('cc', lambda x: f'=IF({c("oq", x)}>0,INDEX(od_cs,{c("oq", x)}),0)'),
    ]
    extra(ws, ZJM, specs, MONEY)


def fy_extras(ws):
    c = lambda k, x: mc(FYM, k, x)
    oper = '+'.join(f'({{pl}}={p})' for p in P_OPER)
    specs = [
        ('e', lambda x: f'=IF({c("ok", x)}=1,IF({c("ct", x)}={T_FY},{c("amt", x)},-{c("amt", x)}),0)'),
        ('em', lambda x: f'=IF({c("ok", x)}=1,{c("e", x)}/{c("smn", x)},0)'),
        ('ea', lambda x: f'=IF({c("ok", x)}=1,{c("pmi", x)},0)'),
        ('ez', lambda x: f'=IF({c("ok", x)}=1,{c("pmi", x)}+{c("smn", x)}-1,-1)'),
        ('se', lambda x: f'=IF({c("ok", x)}=1,IF({c("sq", x)}>0,{c("sq", x)},IF({c("oq", x)}>0,INDEX(od_sq,{c("oq", x)}),0)),0)'),
        ('be', lambda x: f'=IF({c("ok", x)}=1,IF({c("bq", x)}>0,{c("bq", x)},IF({c("oq", x)}>0,INDEX(od_ob,{c("oq", x)}),0)),0)'),
        ('op', lambda x: f'=IF(AND({c("ok", x)}=1,({oper.format(pl=c("pl", x))})>0),1,0)'),
        ('pa', lambda x: f'=IF({c("ok", x)}=1,{c("em", x)}*MAX(0,MIN({c("ez", x)},末序)-MAX({c("ea", x)},起序)+1),0)'),
        ('xE', lambda x: f'=IF({c("ok", x)}=1,{c("em", x)}*MAX(0,MIN({c("ez", x)},末序)-{c("ea", x)}+1)'
                         f'-IF({c("mi", x)}<=末序,{c("e", x)},0),0)'),
        ('xB', lambda x: f'=IF({c("ok", x)}=1,{c("em", x)}*MAX(0,MIN({c("ez", x)},初序)-{c("ea", x)}+1)'
                         f'-IF({c("mi", x)}<=初序,{c("e", x)},0),0)'),
    ]
    extra(ws, FYM, specs, MONEY)


# ---------------------------------------------------------------- 资产底稿 (one row per 固定资产 row: cumulative depreciation)
ZCD_KEYS = (['ok', 'mi', 'sq', 'pl', 'ms', 'me', 'mon', 'tot', 'pre', 'orig', 'price', 'post', 'cE', 'cS', 'cB', 'depP', 'accE', 'accB',
             'origE', 'origB', 'gain'] + [f'c{m}' for m in range(N_MON + 1)] + [f'd{m}' for m in range(1, N_MON + 1)])
ZDC = cols_of(ZCD_KEYS)


def build_zcd(ws):
    ws['A1'] = '每一项固定资产：到每个月底已提的折旧（开账以后）、处置损益'
    ws['A1'].font = F_NOTE
    n = N_ZC
    r1 = D0 + n - 1
    for k, c in ZDC.items():
        helper(ws, 5, c, k)
        nm(f'zd_{k}', loc(ZCD, c, D0, r1))
    for i in range(n):
        x = D0 + i
        mx = D0 + i
        g = lambda key: f'${ZDC[key]}{x}'
        m_ = lambda key: f'{MIRRORS[ZCM]["prefix"]}_{key}'
        f = {}
        for key in ('ok', 'mi', 'sq', 'pl', 'ms', 'me', 'mon', 'tot', 'pre', 'orig', 'price', 'post'):
            f[key] = f"='{ZCM}'!{mc(ZCM, key, mx)}"
        cum = lambda t: f'IF({g("ok")}=1,MIN({g("tot")},{g("mon")}*MAX(0,MIN({t},{g("me")})-{g("ms")}+1)),0)'
        for m in range(N_MON + 1):
            f[f'c{m}'] = '=' + cum(m)
        for m in range(1, N_MON + 1):
            f[f'd{m}'] = f'={g(f"c{m}")}-{g(f"c{m - 1}")}'
        f['cE'] = '=' + cum('末序')
        f['cS'] = '=' + cum('起前序')
        f['cB'] = '=' + cum('初序')
        f['depP'] = f'={g("cE")}-{g("cS")}'
        inuse = lambda t: f'AND({g("ok")}=1,{g("mi")}<={t},{g("me")}>{t})'
        f['accE'] = f'=IF({inuse("末序")},{g("pre")}+{g("cE")},0)'
        f['accB'] = f'=IF({inuse("初序")},{g("pre")}+{g("cB")},0)'
        f['origE'] = f'=IF({inuse("末序")},{g("orig")},0)'
        f['origB'] = f'=IF({inuse("初序")},{g("orig")},0)'
        last_c = f'IF({g("me")}<={N_MON},INDEX({g("c0")}:{g(f"c{N_MON}")},1,MAX(0,{g("me")})+1),0)'
        f['gain'] = f'=IF(AND({g("ok")}=1,{g("me")}<={N_MON}),{g("price")}-({g("orig")}-{g("pre")}-{last_c}),0)'
        for key, v in f.items():
            ws.cell(x, CI(ZDC[key]), v).number_format = INT if key in ('ok', 'mi', 'sq', 'pl', 'ms', 'me', 'post') else MONEY
    ws.sheet_state = 'hidden'


# ---------------------------------------------------------------- 月度底稿 (one row per month from 开账)
YD_KEYS = (['m', 'rev', 'cogs'] + [f'e{p}' for p in range(1, len(PL_ITEMS) + 1)] +
           ['dep_s', 'dep_a', 'kt_s', 'kt_a', 'gain', 'loss', 'inc', 'cost', 'gp', 'tax', 'sell', 'adm', 'fin', 'oper', 'noi', 'noe',
            'pbt', 'itax', 'np', 'cnp', 'kr', 'grall', 'gf', 'fee', 'jk', 'tr', 'tq', 'zc', 'wl', 'sus', 'cashnet', 'cash', 'newc', 'newg',
            'corr', 'ccorr', 'cdraw'])
YDC = cols_of(YD_KEYS)


def yd(k, x):
    return f'${YDC[k]}{x}'


def build_yd(ws):
    ws['A1'] = '每个月一行（第 1 行＝开账那个月）：利润表、收付款、月底资金（报表从这里取；别改）'
    ws['A1'].font = F_NOTE
    r1 = D0 + N_MON - 1
    for k, c in YDC.items():
        helper(ws, 5, c, k)
        nm(f'yd_{k}', loc(YDD, c, D0, r1))
    for i in range(N_MON):
        x = D0 + i
        m = i + 1
        g = lambda key: yd(key, x)
        f = {'m': m}
        if A:
            f['rev'] = f'=SUMIFS(xs_va,xs_md,{m})'
            f['cogs'] = f'=SUMIFS(xs_vc,xs_md,{m})'
            f['newc'] = f'=SUMIFS(xs_va,xs_ms,{m})'
            f['newg'] = f'=SUMIFS(xs_vg,xs_ms,{m})'
        else:
            f['rev'] = f'=SUMIFS(dx_va,dx_md,{m})'
            f['cogs'] = f'=SUMIFS(dx_vc,dx_md,{m})'
            f['newc'] = f'=SUMIFS(do_va,do_ms,{m})+SUMIFS(bc_va,bc_oms,{m})'
            f['newg'] = f'=SUMIFS(do_vg,do_ms,{m})+SUMIFS(bc_vg,bc_oms,{m})'
        f['dep_s'] = f'=SUMIFS(zd_d{m},zd_pl,{P_SELL})'
        f['dep_a'] = f'=SUMIFS(zd_d{m},zd_pl,{P_ADM})'
        f['kt_s'] = f'=SUMIFS(kt_cost,kt_mi,{m},kt_pl,{P_SELL})'
        f['kt_a'] = f'=SUMIFS(kt_cost,kt_mi,{m},kt_pl,{P_ADM})'
        f['gain'] = f'=SUMIFS(zd_gain,zd_me,{m},zd_gain,">0")'
        f['loss'] = f'=-SUMIFS(zd_gain,zd_me,{m},zd_gain,"<0")'
        for p in range(1, len(PL_ITEMS) + 1):
            f[f'e{p}'] = (f'=SUMIFS(zj_em,zj_pl,{p},zj_ea,"<="&{m},zj_ez,">="&{m})'
                          f'+SUMIFS(fy_em,fy_pl,{p},fy_ea,"<="&{m},fy_ez,">="&{m})')
        f['inc'] = f'={g("rev")}-{g(f"e{P_OREV}")}'
        f['cost'] = f'={g("cogs")}'
        f['gp'] = f'={g("inc")}-{g("cost")}'
        f['tax'] = f'={g(f"e{P_TAX}")}'
        f['sell'] = f'={g(f"e{P_SELL}")}+{g("dep_s")}+{g("kt_s")}'
        f['adm'] = f'={g(f"e{P_ADM}")}+{g("dep_a")}+{g("kt_a")}'
        f['fin'] = f'={g(f"e{P_FIN}")}'
        f['oper'] = f'={g("gp")}-{g("tax")}-{g("sell")}-{g("adm")}-{g("fin")}'
        f['noi'] = f'=-{g(f"e{P_NOI}")}+{g("gain")}'
        f['noe'] = f'={g(f"e{P_NOE}")}+{g("loss")}'
        f['pbt'] = f'={g("oper")}+{g("noi")}-{g("noe")}'
        f['itax'] = f'={g(f"e{P_ITAX}")}'
        f['np'] = f'={g("pbt")}-{g("itax")}'
        f['cnp'] = f'={g("np")}' if i == 0 else f'={yd("cnp", x - 1)}+{g("np")}'
        okc = lambda ct: f'SUMIFS(zj_net,zj_ok,1,zj_sus,0,zj_ct,{ct},zj_mi,{m})'
        f['kr'] = '=' + okc(T_KS)
        f['grall'] = '=' + okc(T_GB)
        f['gf'] = '=' + okc(T_GF)
        f['fee'] = f'={okc(T_FY)}+{okc(T_QS)}'
        f['jk'] = '=' + okc(T_JK)
        f['tr'] = '=' + okc(T_TR)
        f['tq'] = '=' + okc(T_TQ)
        f['zc'] = '=' + okc(T_ZC)
        f['wl'] = '=' + okc(T_WL)
        f['sus'] = f'=SUMIFS(zj_net,zj_ok,1,zj_sus,1,zj_mi,{m})'
        f['cashnet'] = f'=SUMIFS(zj_net,zj_ok,1,zj_mi,{m})-SUMIFS(zj_net,zj_ok,1,zj_mi,{m},zj_tq,">0")'
        f['cash'] = f'=SUM(lb_aopen)+{g("cashnet")}' if i == 0 else f'={yd("cash", x - 1)}+{g("cashnet")}'
        f['corr'] = f'=SUMIFS(kt_dv,kt_mi,{m},kt_pl,0)'
        f['ccorr'] = f'={g("corr")}' if i == 0 else f'={yd("ccorr", x - 1)}+{g("corr")}'
        f['cdraw'] = f'=-{g("tq")}' if i == 0 else f'={yd("cdraw", x - 1)}-{g("tq")}'
        for key, v in f.items():
            ws.cell(x, CI(YDC[key]), v).number_format = INT if key == 'm' else MONEY
    ws.sheet_state = 'hidden'


def ysum(key, upto):
    """sum of a 月度底稿 column over months 1..upto (0 when upto < 1)"""
    return f'SUMIFS(yd_{key},yd_m,"<="&{upto})'


def yrange(key, a, b):
    return f'SUMIFS(yd_{key},yd_m,">="&{a},yd_m,"<="&{b})'


def ycum(key, t):
    """a cumulative 月度底稿 column at month t (0 = 开账那天)"""
    return f'IF({t}<1,0,INDEX(yd_{key},{t}))'


# ---------------------------------------------------------------- 库存底稿 (one row per month 0..N_MON, columns per brand)
KC_KEYS = (['m'] + [f'{k}{b}' for b in range(1, NB + 1) for k in ('buy', 'ret', 'cogs', 'adj', 'end', 'sys')] + ['sysany'])
KCC = cols_of(KC_KEYS)


def build_kc(ws):
    ws['A1'] = '每个月每个品牌的库存（第 1 行＝开账那天）：进货、退货、销售成本、调整、月底'
    ws['A1'].font = F_NOTE
    r1 = D0 + N_MON
    for k, c in KCC.items():
        helper(ws, 5, c, k)
        nm(f'kc_{k}', loc(KCD, c, D0, r1))
    for i in range(N_MON + 1):
        x = D0 + i
        m = i
        ws.cell(x, CI(KCC['m']), m)
        for b in range(1, NB + 1):
            g = lambda key: f'${KCC[key + str(b)]}{x}'
            if m == 0:
                f = {'buy': '=0', 'ret': '=0', 'cogs': '=0', 'adj': '=0', 'end': f'=INDEX(lb_bopen,{b})'}
            else:
                if A:
                    f = {'buy': f'=SUMIFS(cg_vb,cg_bq,{b},cg_mi,{m})', 'ret': f'=SUMIFS(cg_vr,cg_bq,{b},cg_mi,{m})',
                         'cogs': f'=SUMIFS(xs_vc,xs_bq,{b},xs_md,{m})'}
                else:
                    f = {'buy': f'=SUMIFS(dr_va,dr_bq,{b},dr_mi,{m},dr_va,">0")', 'ret': f'=-SUMIFS(dr_va,dr_bq,{b},dr_mi,{m},dr_va,"<0")',
                         'cogs': f'=SUMIFS(dx_vc,dx_bq,{b},dx_md,{m})'}
                f['adj'] = f'=SUMIFS(kt_dv,kt_bq,{b},kt_mi,{m})'
                prev = f'${KCC["end" + str(b)]}{x - 1}'
                f['end'] = f'={prev}+{g("buy")}-{g("ret")}-{g("cogs")}+{g("adj")}'
            f['sys'] = f'=SUMIFS(dk_va,dk_bq,{b},dk_sm,{m},dk_ok,1)' if B else '=0'
            for key, v in f.items():
                ws.cell(x, CI(KCC[key + str(b)]), v).number_format = MONEY
        ws.cell(x, CI(KCC['sysany']), f'=COUNTIFS(dk_sm,{m},dk_ok,1)' if B else '=0').number_format = INT
    ws.sheet_state = 'hidden'


def kc_at(key, b, t):
    """库存底稿 value of brand b at month t (0..N_MON)"""
    return f'INDEX(kc_{key}{b},{t}+1)'


def kc_sum(key, b, a, z):
    """sum of 库存底稿 column over months a..z"""
    return f'SUMIFS(kc_{key}{b},kc_m,">="&{a},kc_m,"<="&{z})'


# ---------------------------------------------------------------- 期间底稿: shop × brand for the selected period
QJ = {}                  # name -> (row, col) helpers


def build_qj(ws):
    """block R (revenue), C (cost), E (expenses, s 0..10 × b 0..10), allocation; rows = shops, columns = brands"""
    ws['A1'] = '所选期间：每个店每个品牌的收入、成本、费用（店铺、品牌都填 / 只填店铺 / 只填品牌 / 都没填），费用怎么分'
    ws['A1'].font = F_NOTE
    blocks = ['R', 'C', 'E', 'AB', 'AC', 'AD', 'P']
    # each block: 12 rows (s = 0..10 → rows base+0..base+10), 11 columns (b = 0..10 → cols B..L)
    base = {}
    row = 6
    for bl in blocks:
        base[bl] = row
        helper(ws, row - 1, 'A', bl)
        for b in range(0, NB + 1):
            helper(ws, row - 1, CL(2 + b), f'b{b}')
        row += NS + 3
    QJ['base'] = base
    cell = lambda bl, s, b: f'${CL(2 + b)}${base[bl] + s}'
    plain_ = lambda bl, s, b: f'{CL(2 + b)}{base[bl] + s}'
    QJ['cell'] = cell
    for s in range(0, NS + 1):
        for b in range(0, NB + 1):
            if A:
                rv = f'SUMIFS(xs_va,xs_sq,{s},xs_bq,{b},xs_md,">="&起序,xs_md,"<="&末序)'
                cv = f'SUMIFS(xs_vc,xs_sq,{s},xs_bq,{b},xs_md,">="&起序,xs_md,"<="&末序)'
            else:
                rv = f'SUMIFS(dx_va,dx_sq,{s},dx_bq,{b},dx_md,">="&起序,dx_md,"<="&末序)'
                cv = f'SUMIFS(dx_vc,dx_sq,{s},dx_bq,{b},dx_md,">="&起序,dx_md,"<="&末序)'
            ws[plain_('R', s, b)] = f'={rv}' if s > 0 and b > 0 else '=0'
            ws[plain_('C', s, b)] = f'={cv}' if s > 0 and b > 0 else '=0'
            e = (f'SUMIFS(zj_pa,zj_se,{s},zj_be,{b},zj_op,1)+SUMIFS(fy_pa,fy_se,{s},fy_be,{b},fy_op,1)'
                 f'+SUMIFS(kt_cost,kt_sq,{s},kt_bq,{b},kt_mi,">="&起序,kt_mi,"<="&末序)')
            if b == 0:
                e += f'+SUMIFS(zd_depP,zd_sq,{s})'
            ws[plain_('E', s, b)] = '=' + e
    # positive revenue totals
    tot_row = base['R'] + NS + 1
    helper(ws, tot_row, 'A', 'R+ 合计')
    for b in range(1, NB + 1):
        ws[f'{CL(2 + b)}{tot_row}'] = f'=SUMPRODUCT((({CL(2 + b)}{base["R"] + 1}:{CL(2 + b)}{base["R"] + NS})>0)*({CL(2 + b)}{base["R"] + 1}:{CL(2 + b)}{base["R"] + NS}))'
    col_tot = 'N'
    helper(ws, base['R'] - 1, col_tot, 'R+ 店合计')
    for s in range(1, NS + 1):
        rr = base['R'] + s
        ws[f'{col_tot}{rr}'] = f'=SUMPRODUCT(((C{rr}:{CL(1 + NB)}{rr})>0)*(C{rr}:{CL(1 + NB)}{rr}))'
    ws[f'{col_tot}{tot_row}'] = f'=SUM({col_tot}{base["R"] + 1}:{col_tot}{base["R"] + NS})'
    QJ['rs'] = lambda s: f'${col_tot}${base["R"] + s}'
    QJ['rb'] = lambda b: f'${CL(2 + b)}${tot_row}'
    QJ['rt'] = f'${col_tot}${tot_row}'
    pos = lambda s, b: f'MAX(0,{cell("R", s, b)})'
    for s in range(1, NS + 1):
        for b in range(1, NB + 1):
            ws[plain_('AB', s, b)] = f'=IF({QJ["rs"](s)}>0,{cell("E", s, 0)}*{pos(s, b)}/{QJ["rs"](s)},0)'
            ws[plain_('AC', s, b)] = f'=IF({QJ["rb"](b)}>0,{cell("E", 0, b)}*{pos(s, b)}/{QJ["rb"](b)},0)'
            ws[plain_('AD', s, b)] = f'=IF(AND(分摊公共=1,{QJ["rt"]}>0),{cell("E", 0, 0)}*{pos(s, b)}/{QJ["rt"]},0)'
            ws[plain_('P', s, b)] = (f'={cell("R", s, b)}-{cell("C", s, b)}-{cell("E", s, b)}-{cell("AB", s, b)}-{cell("AC", s, b)}'
                                   f'-{cell("AD", s, b)}')
        # 未分到品牌 (b = 0 column of P): the shop-only expenses of a shop without revenue
        ws[plain_('P', s, 0)] = f'=-IF({QJ["rs"](s)}>0,0,{cell("E", s, 0)})'
    for b in range(1, NB + 1):
        ws[plain_('P', 0, b)] = f'=-IF({QJ["rb"](b)}>0,0,{cell("E", 0, b)})'
    ws[plain_('P', 0, 0)] = f'=-IF(AND(分摊公共=1,{QJ["rt"]}>0),0,{cell("E", 0, 0)})'
    for bl in blocks:
        for s in range(0, NS + 1):
            for b in range(0, NB + 1):
                c_ = ws[plain_(bl, s, b)]
                if c_.value is None:
                    c_.value = '=0'
                c_.number_format = MONEY
    ws.sheet_state = 'hidden'


def qj(bl, s, b):
    return f"'{QJD}'!{QJ['cell'](bl, s, b)}"


# ---------------------------------------------------------------- 往来底稿 (one row per 往来单位; the last row = 往来单位表里没有的供应商)
WL_KEYS = ['name', 'ex', 'tcode', 'h0', 'o0', 'hE', 'hS', 'hB', 'buyP', 'retP', 'payP', 'refP', 'oE', 'oB', 'oS', 'fl', 'cfl']
WLC = cols_of(WL_KEYS)


def build_wl(ws):
    ws['A1'] = '每个往来单位：货款余额（正＝预付、负＝欠他）、其他往来（正＝他欠我们、负＝我们欠他），期末、期初、年初；最后一行＝往来单位表里没有的供应商'
    ws['A1'].font = F_NOTE
    n = N_DW + 1
    r1 = D0 + n - 1
    for k, c in WLC.items():
        helper(ws, 5, c, k)
        nm(f'wl_{k}', loc(WLD, c, D0, r1))
    for i in range(n):
        x = D0 + i
        u = i + 1
        bucket = i == N_DW
        g = lambda key: f'${WLC[key]}{x}'
        f = {}
        if bucket:
            f['name'] = '="（往来单位表里没有的供应商）"'
            f['ex'] = '=1'
            f['tcode'] = '=1'
            f['h0'] = f['o0'] = '=0'
            uu = 0
        else:
            f['name'] = f"='{DWM}'!{mc(DWM, 'name', x)}"
            f['ex'] = f"=N('{DWM}'!{mc(DWM, 'first', x)})"
            f['tcode'] = f"=N('{DWM}'!{mc(DWM, 'tcode', x)})"
            f['h0'] = f"=N('{DWM}'!{mc(DWM, 'h0', x)})"
            f['o0'] = f"=N('{DWM}'!{mc(DWM, 'o0', x)})"
            uu = u
        if A:
            buy = lambda t: f'SUMIFS(cg_net,cg_uq,{uu},cg_mi,"<="&{t})'
            buyP = f'SUMIFS(cg_vb,cg_uq,{uu},cg_mi,">="&起序,cg_mi,"<="&末序)'
            retP = f'SUMIFS(cg_vr,cg_uq,{uu},cg_mi,">="&起序,cg_mi,"<="&末序)'
        else:
            buy = lambda t: f'SUMIFS(dr_va,dr_uq,{uu},dr_mi,"<="&{t},dr_ok,1)'
            buyP = f'SUMIFS(dr_va,dr_uq,{uu},dr_mi,">="&起序,dr_mi,"<="&末序,dr_ok,1,dr_va,">0")'
            retP = f'-SUMIFS(dr_va,dr_uq,{uu},dr_mi,">="&起序,dr_mi,"<="&末序,dr_ok,1,dr_va,"<0")'
        pay = lambda t: f'SUMIFS(zj_net,zj_uq,{uu},zj_ct,{T_GF},zj_ok,1,zj_sus,0,zj_mi,"<="&{t})'
        oth = lambda t: (f'SUMIFS(zj_net,zj_uq,{uu},zj_ct,{T_WL},zj_ok,1,zj_sus,0,zj_mi,"<="&{t})'
                         f'+SUMIFS(fy_e,fy_uq,{uu},fy_mi,"<="&{t})')
        for t, key in (('末序', 'hE'), ('起前序', 'hS'), ('初序', 'hB')):
            f[key] = f'=IF({g("ex")}=0,0,{g("h0")}-{buy(t)}-{pay(t)})'
        for t, key in (('末序', 'oE'), ('初序', 'oB'), ('起前序', 'oS')):
            f[key] = f'=IF({g("ex")}=0,0,{g("o0")}-({oth(t)}))'
        f['buyP'] = f'=IF({g("ex")}=0,0,{buyP})'
        f['retP'] = f'=IF({g("ex")}=0,0,{retP})'
        f['payP'] = (f'=IF({g("ex")}=0,0,-SUMIFS(zj_net,zj_uq,{uu},zj_ct,{T_GF},zj_ok,1,zj_sus,0,zj_mi,">="&起序,zj_mi,"<="&末序,'
                     f'zj_net,"<0"))')
        f['refP'] = (f'=IF({g("ex")}=0,0,SUMIFS(zj_net,zj_uq,{uu},zj_ct,{T_GF},zj_ok,1,zj_sus,0,zj_mi,">="&起序,zj_mi,"<="&末序,'
                     f'zj_net,">0"))')
        nz = lambda key: f'ABS({g(key)})>0.005'
        f['fl'] = (f'=IF(AND({g("ex")}=1,OR({nz("hE")},{nz("hS")},{nz("buyP")},{nz("retP")},{nz("payP")},{nz("refP")},{nz("oE")},'
                   f'{nz("oS")})),1,0)')
        f['cfl'] = f'={g("fl")}' if i == 0 else f'=${WLC["cfl"]}{x - 1}+{g("fl")}'
        for key, v in f.items():
            ws.cell(x, CI(WLC[key]), v).number_format = GEN if key == 'name' else (INT if key in ('ex', 'tcode', 'fl', 'cfl') else MONEY)
    ws.sheet_state = 'hidden'


# ---------------------------------------------------------------- 账户底稿
ZH_KEYS = ['name', 'type', 'ex', 'open', 'bE', 'bS', 'bB', 'incP', 'expP', 'tinP', 'toutP']
ZHC = cols_of(ZH_KEYS)


def build_zh(ws):
    ws['A1'] = '每个资金账户：期末、期初、年初余额，本期收入、支出、转入、转出'
    ws['A1'].font = F_NOTE
    n = N_ACC
    r1 = D0 + n - 1
    for k, c in ZHC.items():
        helper(ws, 5, c, k)
        nm(f'zh_{k}', loc(ZHD, c, D0, r1))
    per = 'zj_mi,">="&起序,zj_mi,"<="&末序'
    for i in range(n):
        x = D0 + i
        a = i + 1
        g = lambda key: f'${ZHC[key]}{x}'
        f = {'name': f'=INDEX(lb_acc,{a})', 'type': f'=INDEX(lb_atype,{a})', 'ex': f'=INDEX(lb_afirst,{a})', 'open': f'=INDEX(lb_aopen,{a})'}
        bal = lambda t: (f'{g("open")}+SUMIFS(zj_net,zj_aq,{a},zj_ok,1,zj_mi,"<="&{t})'
                         f'-SUMIFS(zj_net,zj_tq,{a},zj_ok,1,zj_mi,"<="&{t})')
        for t, key in (('末序', 'bE'), ('起前序', 'bS'), ('初序', 'bB')):
            f[key] = f'=IF({g("ex")}=0,0,{bal(t)})'
        f['incP'] = f'=SUMIFS(zj_inc,zj_aq,{a},zj_ok,1,zj_tq,0,{per})'
        f['expP'] = f'=SUMIFS(zj_exp,zj_aq,{a},zj_ok,1,zj_tq,0,{per})'
        f['tinP'] = f'=SUMIFS(zj_inc,zj_aq,{a},zj_ok,1,zj_tq,">0",{per})+SUMIFS(zj_exp,zj_tq,{a},zj_ok,1,{per})'
        f['toutP'] = f'=SUMIFS(zj_exp,zj_aq,{a},zj_ok,1,zj_tq,">0",{per})+SUMIFS(zj_inc,zj_tq,{a},zj_ok,1,{per})'
        for key, v in f.items():
            ws.cell(x, CI(ZHC[key]), v).number_format = GEN if key == 'name' else (INT if key in ('type', 'ex') else MONEY)
    ws.sheet_state = 'hidden'


# ---------------------------------------------------------------- build all hidden sheets
def build_ledgers(wb, r):
    mirror_specs()
    ws = {}
    for s in [LB] + list(MIRRORS) + [ODD, KHD, ZCD, YDD, KCD, QJD, WLD, ZHD]:
        ws[s] = wb.create_sheet(s)
    build_lb(ws[LB], r)
    for m_ in MIRRORS:
        mirror(ws[m_], r, m_)
    if A:
        extra(ws[XSM], XSM, [('fk', lambda x: f'=IF({mc(XSM, "first", x)}=1,{mc(XSM, "oq", x)},0)')])
    else:
        extra(ws[DOM], DOM, [('fk', lambda x: f'=IF({mc(DOM, "ofirst", x)}=1,{mc(DOM, "oq", x)},0)')])
    build_od(ws[ODD])
    if B:
        extra(ws[BCM], BCM, [('oms', lambda x: f'=IF({mc(BCM, "oq", x)}>0,INDEX(od_ms0,{mc(BCM, "oq", x)}),0)')])
    zj_extras(ws[ZJM])
    fy_extras(ws[FYM])
    build_kh(ws[KHD])
    build_zcd(ws[ZCD])
    build_yd(ws[YDD])
    build_kc(ws[KCD])
    build_qj(ws[QJD])
    build_wl(ws[WLD])
    build_zh(ws[ZHD])
    return ws


# ---------------------------------------------------------------- statement keys (selection-dependent: 客户对账单, 供应商对账单)
def stmt_extras(ws_by):
    """customer statement: delivery rows and 客户收款 rows of the selected customer; supplier statement: purchase rows and 付供应商货款 rows
    of the selected supplier. key = date × 100000 + (50000 for 资金流水) + mirror row"""
    cs = lambda oq: f'INDEX(od_cs,MAX(1,{oq}))'
    if A:
        c = lambda k, x: mc(XSM, k, x)
        extra(ws_by[XSM], XSM, [
            ('kk', lambda x: f'=IF(AND({c("ok", x)}=1,{c("ddu", x)}>0,{c("oq", x)}>0,{cs(c("oq", x))}=选客户序,{c("ddu", x)}>=对账起,'
                             f'{c("ddu", x)}<=对账止),{c("ddu", x)}*100000+A{x},0)'),
            ('kpre', lambda x: f'=IF(AND({c("ok", x)}=1,{c("ddu", x)}>0,{c("oq", x)}>0,{cs(c("oq", x))}=选客户序,{c("ddu", x)}<对账起),'
                               f'{c("va", x)}-{c("vg", x)},0)')], '0')
        c = lambda k, x: mc(CGM, k, x)
        extra(ws_by[CGM], CGM, [
            ('kg', lambda x: f'=IF(AND({c("ok", x)}=1,{c("uq", x)}=选单位uq,{c("du", x)}>=单位起,{c("du", x)}<=单位止),{c("du", x)}*100000+A{x},0)'),
            ('kgpre', lambda x: f'=IF(AND({c("ok", x)}=1,{c("uq", x)}=选单位uq,{c("du", x)}<单位起),{c("net", x)},0)')], '0')
    else:
        c = lambda k, x: mc(DXM, k, x)
        extra(ws_by[DXM], DXM, [
            ('kk', lambda x: f'=IF(AND({c("ok", x)}=1,{c("oq", x)}>0,{cs(c("oq", x))}=选客户序,{c("du", x)}>=对账起,{c("du", x)}<=对账止),'
                             f'{c("du", x)}*100000+A{x},0)')], '0')
        c = lambda k, x: mc(DRM, k, x)
        extra(ws_by[DRM], DRM, [
            ('kg', lambda x: f'=IF(AND({c("ok", x)}=1,{c("dfirst", x)}=1,{c("uq", x)}=选单位uq,'
                             f'{c("du", x)}>=单位起,{c("du", x)}<=单位止),{c("du", x)}*100000+A{x},0)'),
            ('kgpre', lambda x: f'=IF(AND({c("ok", x)}=1,{c("uq", x)}=选单位uq,{c("du", x)}<单位起),'
                                f'{c("va", x)},0)')], '0')
    c = lambda k, x: mc(ZJM, k, x)
    extra(ws_by[ZJM], ZJM, [
        ('kk', lambda x: f'=IF(AND({c("ok", x)}=1,{c("sus", x)}=0,{c("ct", x)}={T_KS},{c("oq", x)}>0,{c("cc", x)}=选客户序,'
                         f'{c("du", x)}>=对账起,{c("du", x)}<=对账止),{c("du", x)}*100000+50000+A{x},0)'),
        ('kpre', lambda x: f'=IF(AND({c("ok", x)}=1,{c("sus", x)}=0,{c("ct", x)}={T_KS},{c("oq", x)}>0,{c("cc", x)}=选客户序,'
                           f'{c("du", x)}<对账起),{c("net", x)},0)'),
        ('kg', lambda x: f'=IF(AND({c("ok", x)}=1,{c("sus", x)}=0,{c("ct", x)}={T_GF},{c("uq", x)}=选单位uq,{c("du", x)}>=单位起,'
                         f'{c("du", x)}<=单位止),{c("du", x)}*100000+50000+A{x},0)'),
        ('kgpre', lambda x: f'=IF(AND({c("ok", x)}=1,{c("sus", x)}=0,{c("ct", x)}={T_GF},{c("uq", x)}=选单位uq,{c("du", x)}<单位起),'
                            f'{c("net", x)},0)')], '0')
