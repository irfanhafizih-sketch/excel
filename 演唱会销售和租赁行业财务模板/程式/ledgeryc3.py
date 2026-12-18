"""Report book hidden sheet 凭证底稿 (首页选的月份): 会计科目表; 这个月每一类凭证几张（记账凭证＝资金台账的行，转账凭证按类型的顺序编号）;
月底的系统凭证（计提提成、计提折旧、待摊费用摊销、存货尾差、结转损益、12 月年末结转）每一行分录; 这个月每一张凭证一行（凭证列表、记账凭证用）."""
from rbaseyc import *
from ledgeryc import M, YK
from ledgeryc2 import ycol, YROWS, ROWS as _R

# 转账凭证的类型（顺序就是编号的顺序）：(来源镜像, 凭证键栏, 借方合计栏, 贷方合计栏, 名称, 分录位置)
SRC_T = [('xs', 'mk', 'vd', '销售', 'ABCD'), ('zl', 'mk', 'vd', '出租', 'AB'), ('zl', 'mk3', 'vd3', '租赁归还', 'CDEF'),
         ('cg', 'mk', 'vd', '采购入库', 'AB'), ('tz', 'mk', 'vd', '库存调整', 'AB'), ('zc', 'mk', 'vd', '资产增加', 'AB'),
         ('zc', 'mk7', 'vd7', '资产处置', 'CDE'), ('fy', 'mk', 'vd', '费用登记', 'AB'), ('wt', 'mk', 'vd', '往来调整', 'AB'),
         ('gz', 'mk', 'vd', '计提工资', 'ABC'), ('sg', 'mk', None, '手工凭证', None)]
SYS_T = ['计提提成', '计提折旧', '待摊费用摊销', '存货尾差', '结转损益', '年末结转']
N_T = len(SRC_T) + len(SYS_T)               # 17
ZJ_T = ('zj', 'mk', 'vd', '记账', 'AB')
N_VL = 150 if SMALL else 1000               # 凭证列表：一个月最多几张
AUX_T = {'': 0, 'acc': 1, 'unit': 2, 'emp': 3, 'prod': 4, 'cls': 5, 'seg': 6}
COLS = {}


def sys_lines():
    """(系统凭证类型 1..6, 科目键 or None, 金额公式) of every line"""
    out = []
    sel = lambda col_: f'INDEX({col_},(选月+1))'                 # 月度底稿第 选月 个月
    out.append((1, K['sell'] * E4 + 1, 'SUMIFS(ygd_cs,ygd_m,凭月)'))
    out.append((1, K['sell'] * E4 + 2, 'SUMIFS(ygd_cr,ygd_m,凭月)'))
    for e in range(1, N_YG + 1):
        out.append((1, K['pay'] * E4 + e, f'-INDEX(ygd_ct,{(e - 1) * N_MON}+凭月)'))
    for pk in DEP_KM:
        for s in (1, 2, 3):
            key = K[pk] * E4 + s
            out.append((2, key, f'SUMIF(zc_pk,{key},zc_dc_m1)-SUMIF(zc_pk,{key},zc_dc_m0)'))
    for ci in range(1, len(ASSET_CLS) + 1):
        out.append((2, K['acd'] * E4 + ci, f'-(SUMIF(zc_cls_i,{ci},zc_dc_m1)-SUMIF(zc_cls_i,{ci},zc_dc_m0))'))
    for pk in PL_KEYS:
        for s in (1, 2, 3):
            key = K[pk] * E4 + s
            out.append((3, key, f'SUMIF(fy_pk,{key},fy_am_m1)-SUMIF(fy_pk,{key},fy_am_m0)'))
    out.append((3, K['ppd'] * E4, '-(SUM(fy_am_m1)-SUM(fy_am_m0))'))
    out.append((4, K['inv'] * E4, 'SUMIFS(chd_td,chd_m,凭月)'))
    out.append((4, K['cogs'] * E4 + 1, '-SUMIFS(chd_td,chd_m,凭月)'))
    for pk in PL_KEYS:
        for s in (1, 2, 3):
            key = K[pk] * E4 + s
            out.append((5, key, f'-({sel("ydd_" + ycol("b", pk, s))}+{sel("ydd_" + ycol("s", pk, s))})'))
    out.append((5, K['ytd'] * E4, sel('ydd_pl')))
    ynp = "SUMPRODUCT((ydd_r>=1)*ydd_np)"
    ywd = "SUMPRODUCT((ydd_r>=1)*ydd_wd)"
    out.append((6, K['ytd'] * E4, f'IF(选月=12,{ynp},0)'))
    out.append((6, K['re'] * E4, f'IF(选月=12,-{ynp},0)'))
    out.append((6, K['re'] * E4, f'IF(选月=12,{ywd},0)'))
    out.append((6, K['div'] * E4, f'IF(选月=12,-{ywd},0)'))
    return out


def build_pzd(ws):
    ws.sheet_state = 'hidden'
    ws['A1'] = '凭证底稿：会计科目表；首页选的月份每一类凭证几张；月底的系统凭证每一行分录；这个月每一张凭证一行'
    # ---------------------------------------------------------------- 会计科目表
    for i, (k, code, name, aux, side) in enumerate(KM):
        x = 3 + i
        helper(ws, x, 'A', code, GEN)
        helper(ws, x, 'B', name, GEN)
        helper(ws, x, 'C', AUX_T[aux], INT)
    head(ws, 2, 'A', 'kmc_code', helper=True)
    head(ws, 2, 'B', 'kmc_name', helper=True)
    head(ws, 2, 'C', 'kmc_aux', helper=True)
    nm('kmc_code', loc(ws.title, 'A', 3, 2 + N_KM))
    nm('kmc_name', loc(ws.title, 'B', 3, 2 + N_KM))
    nm('kmc_aux', loc(ws.title, 'C', 3, 2 + N_KM))
    # ---------------------------------------------------------------- 每一类几张（第 0 类＝记账凭证）
    head(ws, 2, 'E', 't', helper=True)
    head(ws, 2, 'F', '类型', helper=True)
    head(ws, 2, 'G', '张数', helper=True)
    head(ws, 2, 'H', '累计（转账凭证）', helper=True)
    cnt = lambda mk: f'=IF(凭月=0,0,COUNTIFS({mk},">"&凭月*{E5},{mk},"<"&(凭月+1)*{E5}))'
    helper(ws, 3, 'E', 0, INT)
    helper(ws, 3, 'F', '记账凭证', GEN)
    helper(ws, 3, 'G', cnt('zj_mk'), INT)
    nm('pz_nji', f"'{ws.title}'!$G$3")
    for t in range(1, N_T + 1):
        x = 3 + t
        helper(ws, x, 'E', t, INT)
        if t <= len(SRC_T):
            p, mk, *_r = SRC_T[t - 1]
            helper(ws, x, 'F', SRC_T[t - 1][3], GEN)
            helper(ws, x, 'G', cnt(f'{p}_{mk}'), INT)
        else:
            st = t - len(SRC_T)
            helper(ws, x, 'F', SYS_T[st - 1], GEN)
            helper(ws, x, 'G', f'=IF(凭月=0,0,IF(COUNTIFS(sys_t,{st},sys_nz,1)>0,1,0))', INT)
        helper(ws, x, 'H', f'=G{x}' if t == 1 else f'=H{x - 1}+G{x}', INT)
    nm('pzt_n', loc(ws.title, 'G', 4, 3 + N_T))
    nm('pzt_e', loc(ws.title, 'H', 4, 3 + N_T))
    nm('pz_nzh', f"'{ws.title}'!$H${3 + N_T}")
    # ---------------------------------------------------------------- 系统凭证的分录
    lines = sys_lines()
    c0 = 'J'
    cols = ['t', 'k', 'amt', 'nz', 'ln', 'lk']
    S = {k: CL(CI(c0) + i) for i, k in enumerate(cols)}
    for k in cols:
        head(ws, 2, S[k], f'sys_{k}', helper=True)
    for i, (t, key, f) in enumerate(lines):
        x = 3 + i
        helper(ws, x, S['t'], t, INT)
        helper(ws, x, S['k'], key, '0')
        helper(ws, x, S['amt'], f'=IF(凭月=0,0,ROUND({f},2))', MONEY)
        helper(ws, x, S['nz'], f'=IF(ABS({S["amt"]}{x})>0.005,1,0)', INT)
        prev = '0' if i == 0 or lines[i - 1][0] != t else f'{S["ln"]}{x - 1}'
        helper(ws, x, S['ln'], f'={prev}+{S["nz"]}{x}', INT)
        helper(ws, x, S['lk'], f'=IF({S["nz"]}{x}=1,{t}*1000+{S["ln"]}{x},0)', '0')
    n_sys = len(lines)
    for k in cols:
        nm(f'sys_{k}', loc(ws.title, S[k], 3, 2 + n_sys))
    ROWS['sys_n'] = n_sys
    # ---------------------------------------------------------------- 这个月每一张凭证一行
    hc = ['h', 'act', 'zi', 'T', 'rk', 'j', 'no', 'vno', 'dt', 'dr', 'cr', 'gk']
    H0 = CI(S['lk']) + 2
    Hc = {k: CL(H0 + i) for i, k in enumerate(hc)}
    COLS.update(Hc)
    for k in hc:
        head(ws, 2, Hc[k], f'pzh_{k}', helper=True)
    for h in range(1, N_VL + 1):
        x = 2 + h
        c = lambda k: f'{Hc[k]}{x}'
        helper(ws, x, Hc['h'], h, INT)
        helper(ws, x, Hc['act'], f'=IF({h}<=pz_nji+pz_nzh,1,0)', INT)
        helper(ws, x, Hc['zi'], f'=IF({c("act")}=0,0,IF({h}<=pz_nji,1,2))', INT)
        helper(ws, x, Hc['T'], f'=IF({c("zi")}<>2,0,COUNTIF(pzt_e,"<"&({h}-pz_nji))+1)', INT)
        helper(ws, x, Hc['rk'], (f'=IF({c("zi")}=1,{h},IF({c("zi")}=2,{h}-pz_nji-IF({c("T")}=1,0,INDEX(pzt_e,{c("T")}-1)),0))'), INT)
        jm = lambda p, mk: f'IFERROR(MATCH(凭月*{E5}+{c("rk")},{p}_{mk},0),0)'
        chs = ','.join(jm(p, mk) for p, mk, *_r in SRC_T)
        helper(ws, x, Hc['j'], (f'=IF({c("zi")}=1,{jm("zj", "mk")},IF(AND({c("zi")}=2,{c("T")}<={len(SRC_T)}),CHOOSE({c("T")},{chs}),0))'),
               INT)
        helper(ws, x, Hc['no'], f'=IF({c("zi")}=1,{h},IF({c("zi")}=2,{h}-pz_nji,0))', INT)
        helper(ws, x, Hc['vno'], f'=IF({c("act")}=0,"",IF({c("zi")}=1,"记-","转-")&TEXT({c("no")},"000"))', GEN)
        j, T = c('j'), c('T')
        dts = []
        for p, mk, vd, name, sl in SRC_T:
            if p == 'zl' and mk == 'mk3':
                dts.append(f'INDEX(zl_rdu,{j})')
            elif p == 'zc' and mk == 'mk7' or p == 'gz':
                dts.append('月末日')
            else:
                dts.append(f'INDEX({p}_du,{j})')
        dts += ['月末日'] * len(SYS_T)
        helper(ws, x, Hc['dt'], f'=IF({c("act")}=0,0,IF({c("zi")}=1,INDEX(zj_du,{j}),CHOOSE({T},{",".join(dts)})))', DATE)
        drs, crs = [], []
        for p, mk, vd, name, sl in SRC_T:
            if p == 'sg':
                drs.append(f'SUMIFS(sg_aA,sg_gk,INDEX(sg_gk,MAX(1,{j})),sg_ok,1,sg_aA,">0")')
                crs.append(f'-SUMIFS(sg_aA,sg_gk,INDEX(sg_gk,MAX(1,{j})),sg_ok,1,sg_aA,"<0")')
            else:
                drs.append('+'.join(f'MAX(0,INDEX({p}_a{s_},{j}))' for s_ in sl))
                crs.append('+'.join(f'MAX(0,-INDEX({p}_a{s_},{j}))' for s_ in sl))
        for st in range(1, len(SYS_T) + 1):
            drs.append(f'SUMIFS(sys_amt,sys_t,{st},sys_amt,">0")')
            crs.append(f'-SUMIFS(sys_amt,sys_t,{st},sys_amt,"<0")')
        zj_dr = 'MAX(0,INDEX(zj_aA,{j}))+MAX(0,INDEX(zj_aB,{j}))'.format(j=j)
        zj_cr = 'MAX(0,-INDEX(zj_aA,{j}))+MAX(0,-INDEX(zj_aB,{j}))'.format(j=j)
        helper(ws, x, Hc['dr'], f'=IF({c("act")}=0,0,IF({c("zi")}=1,{zj_dr},CHOOSE({T},{",".join(drs)})))', MONEY)
        helper(ws, x, Hc['cr'], f'=IF({c("act")}=0,0,IF({c("zi")}=1,{zj_cr},CHOOSE({T},{",".join(crs)})))', MONEY)
        helper(ws, x, Hc['gk'], f'=IF(AND({c("zi")}=2,{T}={len(SRC_T)},{j}>0),INDEX(sg_gk,{j}),0)', '0')
    for k in hc:
        nm(f'pzh_{k}', loc(ws.title, Hc[k], 3, 2 + N_VL))
    ROWS['pzh'] = dict(r0=3, r1=2 + N_VL)


def memo_f(T, j, zi):
    """凭证的摘要"""
    nmr = lambda rng, i: f'INDEX({rng},MAX(1,{i}))&""'
    zj = (f'IF(TRIM(INDEX(zj_memo,{j})&"")="",IF(INDEX(zj_cat_i,{j})>0,{nmr("lb_name", f"INDEX(zj_cat_i,{j})")},"待查")'
          f'&IF(INDEX(zj_p,{j})>0," "&{nmr("dw_name", f"INDEX(zj_p,{j})")},""),TRIM(INDEX(zj_memo,{j})&""))')
    prod = lambda p: f'{nmr("sp_name", f"INDEX({p}_g,{j})")}'
    cust = lambda p: f'IF(INDEX({p}_p,{j})>0,"（"&{nmr("dw_name", f"INDEX({p}_p,{j})")}&"）","")'
    qv = lambda p: f'INDEX({p}_qty,{j})'
    qty = lambda p: (f'IF(INT({qv(p)})={qv(p)},TEXT({qv(p)},"0"),TEXT({qv(p)},"0.##"))&'
                     f'{nmr("sp_unit", f"INDEX({p}_g,{j})")}')
    src = [f'"销售 "&{prod("xs")}&" "&{qty("xs")}&{cust("xs")}',
           f'"出租 "&{prod("zl")}&" "&{qty("zl")}&{cust("zl")}',
           (f'"租赁归还 "&{prod("zl")}&IF(INDEX(zl_compu,{j})<>0,"，赔偿","")&IF(INDEX(zl_depu,{j})<>0,"，押金抵扣","")'
            f'&{cust("zl")}'),
           f'"采购入库 "&{prod("cg")}&" "&{qty("cg")}&IF(INDEX(cg_p,{j})>0,"（"&{nmr("dw_name", f"INDEX(cg_p,{j})")}&"）","")',
           f'{chooser(TZ_KINDS, f"MAX(1,INDEX(tz_kind_i,{j}))")}&" "&{prod("tz")}&" "&{qty("tz")}',
           f'"资产增加 "&INDEX(zc_name,{j})&""', f'"资产处置 "&INDEX(zc_name,{j})&""',
           (f'"费用登记 "&{nmr("lb_name", f"INDEX(fy_cat_i,{j})")}&IF(INDEX(fy_p,{j})>0,"（"&{nmr("dw_name", f"INDEX(fy_p,{j})")}'
            f'&"）","")'),
           f'{chooser(WT_KINDS, f"MAX(1,INDEX(wt_kind_i,{j}))")}&IF(INDEX(wt_p,{j})>0," "&{nmr("dw_name", f"INDEX(wt_p,{j})")},"")',
           f'"计提工资 "&{nmr("yg_name", f"INDEX(gz_e,{j})")}&" "&期间名',
           f'TRIM(INDEX(sg_memo,{j})&"")']
    sysm = [f'"{x}"' for x in ('计提本月提成', '计提本月折旧', '待摊费用本月摊销', '存货尾差调整（月末加权平均）', '结转本月损益',
                               '年末结转本年利润、股东取款')]
    return f'IF({zi}=1,{zj},IF({zi}=2,CHOOSE({T},{",".join(src + sysm)}),""))'


def kname(k):
    """科目名称（—辅助项） of a 科目键"""
    ki = f'INT({k}/{E4})'
    a = f'({k}-INT({k}/{E4})*{E4})'
    ax = f'INDEX(kmc_aux,MAX(1,{ki}))'
    aux = (f'CHOOSE({ax}+1,"",INDEX(ac_name,MAX(1,{a}))&"",IF({a}=0,"（没有往来单位）",INDEX(dw_name,{a})&""),'
           f'INDEX(yg_name,MAX(1,{a}))&"",IF({a}=0,"（尾差）",INDEX(sp_name,{a})&""),{chooser(ASSET_CLS, f"MAX(1,{a})")},'
           f'{chooser(SEGS, f"MAX(1,{a})")})')
    return f'IF(N({k})<=0,"",INDEX(kmc_name,{ki})&IF(OR({ax}=0,AND({a}=0,{ax}<>2,{ax}<>4)),"","—"&{aux}))'


def kcode(k):
    return f'IF(N({k})<=0,"",INDEX(kmc_code,INT({k}/{E4}))&"")'
