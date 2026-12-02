"""A098 报表本的计算底稿（都隐藏）：
  销货底稿／进货底稿／调整底稿（右边：往来调整）／资金底稿／主档底稿／资产底稿 — 一格一格读录入本的数字栏（跟录入本同一列），加上这边算的栏；
  动账源 — 进货、销货、库存调整（不含调拨）每一行一个位置，排序键＝商品序×1E11＋(日期－36000)×1E6＋来源×1E5＋位置；
  动账流水 — 用 SMALL 把键排好（按商品、再按日期），一个进出一行：移动加权平均只看上一行（同一个商品）的结存，没有循环参照；
            每一行还累计这个商品的进货、销货、销售额，按「商品＋日期」二分查找（MATCH …,1）就有任何一天的结存和期间的进出（A094）；
  商品底稿 — 每个型号首页那个月的月初、进、出、调整、月末，本年销量，各位置的数量，状态；
  往来底稿 — 每个客户（应收、国补补贴、账龄）、供应商（应付）、收支类别（往来款、借款、股东）、资金账户在三个日子（月末、年初、月初前一天）的余额；
  月度底稿 — 年前（开账到上年底）＋首页那一年 12 个月：利润表每一行；
  对账底稿 — 客户、供应商对账单要列的行（排序键）。"""
from rbase98 import *


def mcols(spec, start=1):
    return {k: CL(start + i) for i, (k, *_r) in enumerate(spec)}


# (key, 录入本栏, 读法)：n 数字、t 文字、s 空着＝-1 的数
XSM_SRC = [('du', 'du', 'n'), ('ci', 'ci', 'n'), ('tc', 'tc', 'n'), ('pi', 'pi', 'n'), ('li', 'li', 'n'), ('q', 'q', 'n'),
           ('a', 'a', 'n'), ('sb', 'sb', 'n'), ('ok', 'ok', 'n')]
XSM_CALC = ['ar', 'cost', 'pci', 'bri', 'kc', 'gf', 'lk']
JHM_SRC = [('du', 'du', 'n'), ('si', 'si', 'n'), ('tc', 'tc', 'n'), ('pi', 'pi', 'n'), ('li', 'li', 'n'), ('q', 'q', 'n'),
           ('a', 'a', 'n'), ('ok', 'ok', 'n')]
JHM_CALC = ['lk']
TZM_SRC = [('du', 'du', 'n'), ('tc', 'tc', 'n'), ('pi', 'pi', 'n'), ('li', 'li', 'n'), ('l2', 'l2', 'n'), ('q', 'q', 'n'),
           ('av', 'av', 'n'), ('ok', 'ok', 'n')]
TZM_CALC = ['lk', 'lk2', 'df', 'dt']
WTM_SRC = [('du', 'du', 'n'), ('tc', 'tc', 'n'), ('ci', 'ci', 'n'), ('si', 'si', 'n'), ('a', 'a', 'n'), ('ok', 'ok', 'n')]
ZJM_SRC = [('du', 'du', 'n'), ('ai', 'ai', 'n'), ('pk', 'pkey', 'n'), ('ci', 'ci', 'n'), ('si', 'si', 'n'), ('cti', 'cti', 'n'),
           ('ct', 'ct', 'n'), ('it', 'it', 'n'), ('net', 'net', 'n'), ('cls', 'cls', 'n'), ('ok', 'ok', 'n'), ('inc', 'inc', 'n'),
           ('out', 'out', 'n')]
SPM_SRC = [('code', 'key', 't'), ('name', 'name', 't'), ('cat', 'cat', 't'), ('brand', 'brand', 't'), ('unit', 'unit', 't'),
           ('cost', 'cost', 'n'), ('warn', 'warn', 's'), ('q1', 'q1', 'n'), ('q2', 'q2', 'n'), ('q3', 'q3', 'n'), ('q4', 'q4', 'n'),
           ('q0', 'q0', 'n'), ('v0', 'v0v', 'n'), ('pci', 'pci', 'n'), ('bri', 'bri', 'n'), ('stop', 'stop', 't'), ('ok', 'ok', 'n')]
KHM_SRC = [('name', 'key', 't'), ('kc', 'kc', 'n'), ('open', 'open', 'n'), ('ok', 'ok', 'n')]
GYM_SRC = [('name', 'key', 't'), ('open', 'open', 'n'), ('ok', 'ok', 'n')]
ACM_SRC = [('name', ACCc['name'], 't'), ('at', JCH['acc_t'], 'n'), ('open', ACCc['open'], 'n'), ('ok', JCH['acc_ok'], 'n')]
CTM_SRC = [('name', CATc['name'], 't'), ('ct', JCH['cat_t'], 'n'), ('it', JCH['cat_i'], 'n'), ('open', CATc['open'], 'n'),
           ('ok', JCH['cat_ok'], 'n')]
LCM_SRC = [('name', LOCc['name'], 't'), ('ok', JCH['loc_ok'], 'n')]
PCM_SRC = [('name', PCc, 't')]
BRM_SRC = [('name', BRc, 't')]
FAM_SRC = [('name', 'name', 't'), ('du', 'du', 'n'), ('cost', 'cost', 'n'), ('ok', 'ok', 'n'), ('cap', 'cap', 'n'), ('p0', 'p0', 'n'),
           ('mdep', 'mdep', 'n'), ('md', 'md', 'n'), ('bm', 'bm', 'n'), ('ms', 'ms', 'n'), ('dd', 'dd_u', 'n')]
FAM_CALC = (['ae', 'ab', 'az', 'he', 'hb', 'ce', 'cb', 'dpe', 'dpb', 'post', 'pe', 'pb', 'dep0'] + [f'dep{k}' for k in range(1, 13)]
            + ['loss0'] + [f'loss{k}' for k in range(1, 13)])

XSMc = mcols(XSM_SRC + [(k,) for k in XSM_CALC])
JHMc = mcols(JHM_SRC + [(k,) for k in JHM_CALC])
TZMc = mcols(TZM_SRC + [(k,) for k in TZM_CALC])
WTMc = mcols(WTM_SRC, start=len(TZM_SRC) + len(TZM_CALC) + 2)
ZJMc = mcols(ZJM_SRC)
_z = 1
SPMc = mcols(SPM_SRC, _z)
_z += len(SPM_SRC) + 1
KHMc = mcols(KHM_SRC, _z)
_z += len(KHM_SRC) + 1
GYMc = mcols(GYM_SRC, _z)
_z += len(GYM_SRC) + 1
ACMc = mcols(ACM_SRC, _z)
_z += len(ACM_SRC) + 1
CTMc = mcols(CTM_SRC, _z)
_z += len(CTM_SRC) + 1
LCMc = mcols(LCM_SRC, _z)
_z += len(LCM_SRC) + 1
PCMc = mcols(PCM_SRC, _z)
_z += len(PCM_SRC) + 1
BRMc = mcols(BRM_SRC, _z)
FAMc = mcols(FAM_SRC + [(k,) for k in FAM_CALC])

LS_COLS = ['S', 'slot', 'src', 'srow', 'p', 'd', 'dq', 'aa', 'rv', 'ba', 'fs', 'qb', 'vb', 'lb', 'uc', 'fb', 'dv', 'cx', 'qa', 'va',
           'la', 'cqi', 'cvi', 'cqo', 'cvo', 'crv']
LSc = {k: CL(i + 1) for i, k in enumerate(LS_COLS)}
L0 = 5                                   # 动账流水：第 4 列表头，第 5 列起
LS1 = L0 + N_LS - 1
DY0 = 5
DY1 = DY0 + N_DY - 1

SPD_COLS = ['ok', 'jm', 'je', 'jy', 'qm', 'vm', 'qe', 've', 'inq', 'inv', 'outq', 'outv', 'rev', 'adjq', 'adjv', 'yq', 'yv', 'yrev',
            'l1', 'l2', 'l3', 'l4', 'st', 'fl', 'fc', 'rk']
SPDc = {k: CL(i + 1) for i, k in enumerate(SPD_COLS)}

WC_COLS = ['ok', 'ae', 'ab', 'am', 'incm', 'rcvm', 'adjm', 'i30', 'i60', 'i90', 'iterm', 'b30', 'b60', 'b90', 'b90p', 'od', 'arp_e',
           'gbp_e', 'arn_e', 'arp_b', 'gbp_b', 'arn_b', 'lastr', 'incy', 'fl', 'fc']
WS_COLS = ['ok', 'pe_', 'pb_', 'pm_', 'inm', 'paym', 'adjm', 'apos_e', 'aneg_e', 'apos_b', 'aneg_b', 'lastp', 'iny', 'fl', 'fc']
WK_COLS = ['ok', 'ct', 'se', 'sb', 'sm', 'bale', 'balb', 'balm', 'incm', 'decm', 'oth_r_e', 'oth_p_e', 'oth_r_b', 'oth_p_b', 'fl', 'fc',
           'cim', 'com', 'ciy', 'coy', 'fl2', 'fc2']
WA_COLS = ['ok', 'at', 'be', 'bb', 'bm', 'inm', 'outm', 'iny', 'outy', 'cash_e', 'cash_b', 'neg_e', 'neg_b', 'fl', 'fc']
WCc = {k: CL(i + 1) for i, k in enumerate(WC_COLS)}
WSc = {k: CL(len(WC_COLS) + 2 + i) for i, k in enumerate(WS_COLS)}
WKc = {k: CL(len(WC_COLS) + len(WS_COLS) + 3 + i) for i, k in enumerate(WK_COLS)}
WAc = {k: CL(len(WC_COLS) + len(WS_COLS) + len(WK_COLS) + 4 + i) for i, k in enumerate(WA_COLS)}
WC1 = R0 + N_CUS - 1                     # 客户（最后一行＝其他客户）
WS1 = R0 + N_SUP - 1

MD_COLS = ['mo', 'st', 'en', 'rev', 'gbs', 'sub', 'zr', 'o7', 'cogs', 'adj', 'cx', 'fl', 'e1', 'e2', 'e3', 'e4', 'e5', 'e6', 'o8', 'o10',
           'dep', 'fal', 'bad', 'inc', 'cost', 'gp', 'tax', 'sell', 'adm', 'fin', 'op', 'nin', 'nout', 'tot', 'itx', 'np', 'pur', 'inv']
MDc = {k: CL(i + 1) for i, k in enumerate(MD_COLS)}
MD0 = 5                                  # 第 5 列＝年前（开账到上年底），第 6～17 列＝1～12 月

DZ0 = 5
DZK1 = DZ0 + N_XS + N_ZJ + N_WT - 1      # 客户对账单的行（销货、收款、往来调整）
DZG1 = DZ0 + N_JH + N_ZJ + N_WT - 1      # 供应商对账单的行（进货、付款、往来调整）
DZ_ZJ, DZ_WT = 20000, 40000              # 排序键＝日期×1E5＋偏移＋行（同一天先货、再钱、再调整）


def m(sheet, cmap, k, r0, r1):
    return loc(sheet, cmap[k], r0, r1)


def xsm(k): return nm(f'xsm_{k}', m(XSM, XSMc, k, R0, XS1))
def jhm(k): return nm(f'jhm_{k}', m(JHM, JHMc, k, R0, JH1))
def tzm(k): return nm(f'tzm_{k}', m(TZM, TZMc, k, R0, TZ1))
def wtm(k): return nm(f'wtm_{k}', m(TZM, WTMc, k, R0, WT1))
def zjm(k): return nm(f'zjm_{k}', m(ZJM, ZJMc, k, R0, ZJ1))
def spm(k): return nm(f'spm_{k}', m(ZDM, SPMc, k, R0, SP1))
def khm(k): return nm(f'khm_{k}', m(ZDM, KHMc, k, R0, KH1))
def gym(k): return nm(f'gym_{k}', m(ZDM, GYMc, k, R0, GY1))
def acm(k): return nm(f'acm_{k}', m(ZDM, ACMc, k, ACC0, ACC1))
def ctm(k): return nm(f'ctm_{k}', m(ZDM, CTMc, k, CAT0, CAT1))
def lcm(k): return nm(f'lcm_{k}', m(ZDM, LCMc, k, LOC0, LOC1))
def pcm(k): return nm(f'pcm_{k}', m(ZDM, PCMc, k, PC0, PC1))
def brm(k): return nm(f'brm_{k}', m(ZDM, BRMc, k, BR0, BR1))
def fam(k): return nm(f'fam_{k}', m(FAM, FAMc, k, R0, FA1))
def dyl(k): return nm(f'dyl_{k}', loc(DYL, LSc[k], L0, LS1))
def spd(k): return nm(f'spd_{k}', loc(SPD, SPDc[k], R0, SP1))
def wc(k): return nm(f'wc_{k}', loc(WLD, WCc[k], R0, WC1))
def wsu(k): return nm(f'ws_{k}', loc(WLD, WSc[k], R0, WS1))
def wk(k): return nm(f'wk_{k}', loc(WLD, WKc[k], CAT0, CAT1))
def wa(k): return nm(f'wa_{k}', loc(WLD, WAc[k], ACC0, ACC1))
def md(k): return nm(f'md_{k}', loc(MD, MDc[k], MD0 + 1, MD0 + 12))
def md0(k): return nm(f'md0_{k}', f"'{MD}'!${MDc[k]}${MD0}")


def read(r, src_sheet, src_cols, kind, key, row):
    cell = r.cell(src_sheet, src_cols[key] if key in src_cols else key, row)
    if kind == 't':
        return f'={cell}&""'
    if kind == 's':
        return f'=IF(ISNUMBER({cell}),{cell},-1)'
    return f'=N({cell})'


def mirror(ws, r, spec, cmap, src_sheet, src_cols, r0, r1):
    for k, *_rest in spec:
        head(ws, 3, cmap[k], k, helper=True)
    for row in range(r0, r1 + 1):
        for k, sk, kind in spec:
            ws[f'{cmap[k]}{row}'] = read(r, src_sheet, src_cols, kind, sk, row)


def ix_at(i, x):
    """row of 动账流水 with the last movement of product i on or before day x (0 = none: the opening)"""
    k = f'{i}*{KEY_P}+({x}-{D_BASE})*{KEY_D}+{KEY_D - 1}'
    return f'IFERROR(IF(INDEX(dyl_p,MATCH({k},dyl_S,1))={i},MATCH({k},dyl_S,1),0),0)'


def qv(kind, i, j):
    base = {'qa': f'INDEX(spm_q0,{i})', 'va': f'INDEX(spm_v0,{i})'}.get(kind, '0')
    return f'IF({j}=0,{base},INDEX(dyl_{kind},{j}))'


def cum(kind, j):
    return f'IF({j}=0,0,INDEX(dyl_{kind},{j}))'


def inv_at(x):
    return f'(SUMIFS(spm_v0,spm_ok,1)+SUMIFS(dyl_dv,dyl_d,"<="&{x},dyl_d,">0"))'


def le(rng_, x):
    return f'{rng_},"<="&{x}'


def btw(rng_, a, b):
    return f'{rng_},">="&{a},{rng_},"<="&{b}'


def ar_at(c, x):
    """应收 of customer c (0 = 其他客户) at the end of day x"""
    return (f'(IF({c}>0,INDEX(khm_open,MAX(1,{c})),0)+SUMIFS(xsm_ar,xsm_ci,{c},xsm_ok,1,{le("xsm_du", x)})'
            f'+IF({c}=报_国补序,SUMIFS(xsm_sb,xsm_ok,1,{le("xsm_du", x)}),0)-SUMIFS(zjm_net,zjm_cls,{CT["收货款"]},zjm_ci,{c},{le("zjm_du", x)})'
            f'-SUMIFS(wtm_a,wtm_ok,1,wtm_ci,{c},wtm_tc,">=3",{le("wtm_du", x)}))')


def ap_at(s, x):
    """应付 of supplier s (0 = 其他供应商) at the end of day x"""
    return (f'(IF({s}>0,INDEX(gym_open,MAX(1,{s})),0)+SUMIFS(jhm_a,jhm_si,{s},jhm_ok,1,{le("jhm_du", x)})'
            f'+SUMIFS(zjm_net,zjm_cls,{CT["付货款"]},zjm_si,{s},{le("zjm_du", x)})'
            f'-SUMIFS(wtm_a,wtm_ok,1,wtm_si,{s},wtm_tc,"<=2",{le("wtm_du", x)}))')


# ===================================================================================== 底稿（读录入本）
def build_mirrors(wb, r):
    ws = wb[XSM]
    ws['A1'] = '销货底稿：一列对录入本【销货登记】同一列'
    mirror(ws, r, XSM_SRC, XSMc, XS, XSc, R0, XS1)
    for k in XSM_CALC:
        head(ws, 3, XSMc[k], k, helper=True)
    ws = wb[JHM]
    ws['A1'] = '进货底稿：一列对录入本【进货登记】同一列'
    mirror(ws, r, JHM_SRC, JHMc, JH, JHc, R0, JH1)
    for k in JHM_CALC:
        head(ws, 3, JHMc[k], k, helper=True)
    ws = wb[TZM]
    ws['A1'] = '调整底稿：左边对录入本【库存调整】、右边对【往来调整】同一列'
    mirror(ws, r, TZM_SRC, TZMc, TZ, TZc, R0, TZ1)
    for k in TZM_CALC:
        head(ws, 3, TZMc[k], k, helper=True)
    mirror(ws, r, WTM_SRC, WTMc, WT, WTc, R0, WT1)
    ws = wb[ZJM]
    ws['A1'] = '资金底稿：一列对录入本【资金台帐】同一列'
    mirror(ws, r, ZJM_SRC, ZJMc, ZJ, ZJc, R0, ZJ1)
    ws = wb[ZDM]
    ws['A1'] = '主档底稿：商品、客户、供应商（跟录入本同一列）、资金账户、收支类别、位置、品类、品牌（跟【基础资料】同一列）'
    mirror(ws, r, SPM_SRC, SPMc, SP, SPc, R0, SP1)
    mirror(ws, r, KHM_SRC, KHMc, KH, KHc, R0, KH1)
    mirror(ws, r, GYM_SRC, GYMc, GY, GYc, R0, GY1)
    mirror(ws, r, ACM_SRC, ACMc, JC, {}, ACC0, ACC1)
    mirror(ws, r, CTM_SRC, CTMc, JC, {}, CAT0, CAT1)
    mirror(ws, r, LCM_SRC, LCMc, JC, {}, LOC0, LOC1)
    mirror(ws, r, PCM_SRC, PCMc, JC, {}, PC0, PC1)
    mirror(ws, r, BRM_SRC, BRMc, JC, {}, BR0, BR1)
    ws = wb[FAM]
    ws['A1'] = '资产底稿：一列对录入本【固定资产】同一列；右边是首页那个月的原值、累计折旧，那一年每个月的折旧和处置损失'
    mirror(ws, r, FAM_SRC, FAMc, FA, FAc, R0, FA1)
    for k in FAM_CALC:
        head(ws, 3, FAMc[k], k, helper=True)
    for fn, spec in ((xsm, XSM_SRC), (jhm, JHM_SRC), (tzm, TZM_SRC), (wtm, WTM_SRC), (zjm, ZJM_SRC), (spm, SPM_SRC), (khm, KHM_SRC),
                     (gym, GYM_SRC), (acm, ACM_SRC), (ctm, CTM_SRC), (lcm, LCM_SRC), (pcm, PCM_SRC), (brm, BRM_SRC), (fam, FAM_SRC)):
        for k, *_x in spec:
            fn(k)
    for k in XSM_CALC:
        xsm(k)
    for k in JHM_CALC:
        jhm(k)
    for k in TZM_CALC:
        tzm(k)
    for k in FAM_CALC:
        fam(k)


def calc_mirrors(wb):
    """the columns worked out on the mirror sheets"""
    ws = wb[XSM]
    C = XSMc
    for row in range(R0, XS1 + 1):
        i = row - R0 + 1
        c = lambda k: f'{C[k]}{row}'
        ws[c('ar')] = f'={c("a")}-{c("sb")}'
        key = f'{c("pi")}*{KEY_P}+({c("du")}-{D_BASE})*{KEY_D}+2*{KEY_S}+{DY_XS + i}'
        ws[c('cost')] = f'=IF(AND({c("ok")}=1,{c("pi")}>0),-INDEX(dyl_dv,MATCH({key},dyl_S,1)),0)'
        ws[c('pci')] = f'=IF({c("pi")}>0,INDEX(spm_pci,{c("pi")}),0)'
        ws[c('bri')] = f'=IF({c("pi")}>0,INDEX(spm_bri,{c("pi")}),0)'
        ws[c('kc')] = f'=IF({c("ci")}>0,INDEX(khm_kc,{c("ci")}),1)'
        ws[c('gf')] = f'=IF({c("sb")}<>0,1,0)'
        ws[c('lk')] = f'=IF(AND({c("ok")}=1,{c("pi")}>0),{c("pi")}*10+{c("li")},0)'
    ws = wb[JHM]
    C = JHMc
    for row in range(R0, JH1 + 1):
        c = lambda k: f'{C[k]}{row}'
        ws[c('lk')] = f'=IF(AND({c("ok")}=1,{c("pi")}>0),{c("pi")}*10+{c("li")},0)'
    ws = wb[TZM]
    C = TZMc
    for row in range(R0, TZ1 + 1):
        c = lambda k: f'{C[k]}{row}'
        ws[c('lk')] = f'=IF(AND({c("ok")}=1,{c("pi")}>0),{c("pi")}*10+{c("li")},0)'
        ws[c('lk2')] = f'=IF(AND({c("ok")}=1,{c("pi")}>0,{c("tc")}=1),{c("pi")}*10+{c("l2")},0)'
        ws[c('df')] = f'=IF({c("tc")}=1,-{c("q")},{c("q")})'
        ws[c('dt')] = f'=IF({c("tc")}=1,{c("q")},0)'


# ===================================================================================== 动账源、动账流水
def build_dy(wb):
    ws = wb[DYS]
    ws['A1'] = ('动账源：进货、销货、库存调整（不含调拨）每一行一个位置（有型号、算的行）；排序键＝商品序×1E11＋(日期－36000)×1E6＋来源×1E5＋位置'
                '（来源 1 进货、2 销货、3 库存调整：同一天先进货、再销货、最后调整）')
    head(ws, 4, 'A', 'key', helper=True)
    rr = DY0
    for src, sheet, C, n, off in ((1, JHM, JHMc, N_JH, DY_JH), (2, XSM, XSMc, N_XS, DY_XS), (3, TZM, TZMc, N_TZ, DY_TZ)):
        for i in range(1, n + 1):
            er = R0 + i - 1
            c = lambda k: f"'{sheet}'!{C[k]}{er}"
            cond = f'AND({c("ok")}=1,{c("pi")}>0)' if src < 3 else f'AND({c("ok")}=1,{c("pi")}>0,{c("tc")}>1)'
            ws[f'A{rr}'] = f'=IF({cond},{c("pi")}*{KEY_P}+({c("du")}-{D_BASE})*{KEY_D}+{src}*{KEY_S}+{off + i},"")'
            rr += 1
    nm('dy_key', loc(DYS, 'A', DY0, DY1))
    ws['C1'] = '动作数'
    ws['D1'] = '=COUNT(dy_key)'
    nm('动账数', f"'{DYS}'!$D$1")


def build_ls(wb):
    ws = wb[DYL]
    ws['A1'] = ('动账流水：按型号、再按日期排好的每一个进出（移动加权平均）。qb/vb＝这一笔以前的结存数量、金额（这个型号的第一笔＝期初），'
                'uc＝出库单价（结存金额÷数量；没有库存按最近的平均价，再没有按参考进价），dv＝这一笔的金额（入库＋、出库－），'
                'cx＝没有库存时的补差价、退款（直接算成本），cqi/cvi/cqo/cvo/crv＝这个型号累计到这一笔的进货数量、金额、销货数量、成本、销售额')
    for k in LS_COLS:
        head(ws, 4, LSc[k], k, helper=True)
    jq, ja, xq, xa, tq, tav = jhm('q'), jhm('a'), xsm('q'), xsm('a'), tzm('q'), tzm('av')
    for t in range(1, N_LS + 1):
        x = L0 + t - 1
        c = lambda k: f'{LSc[k]}{x}'
        pv = lambda k: f'{LSc[k]}{x - 1}'
        f = {}
        f['S'] = f'=IF({t}<=动账数,SMALL(dy_key,{t}),{BIG})'
        f['slot'] = f'=IF({t}<=动账数,{c("S")}-INT({c("S")}/{KEY_S})*{KEY_S},0)'
        f['src'] = f'=IF({c("slot")}=0,0,IF({c("slot")}<={DY_XS},1,IF({c("slot")}<={DY_TZ},2,3)))'
        f['srow'] = f'=IF({c("src")}=1,{c("slot")},IF({c("src")}=2,{c("slot")}-{DY_XS},IF({c("src")}=3,{c("slot")}-{DY_TZ},0)))'
        f['p'] = f'=IF({c("slot")}=0,0,INT({c("S")}/{KEY_P}))'
        f['d'] = f'=IF({c("slot")}=0,0,INT(({c("S")}-{c("p")}*{KEY_P})/{KEY_D})+{D_BASE})'
        sr = f'MAX(1,{c("srow")})'
        f['dq'] = f'=IF({c("src")}=1,INDEX({jq},{sr}),IF({c("src")}=2,-INDEX({xq},{sr}),IF({c("src")}=3,INDEX({tq},{sr}),0)))'
        f['aa'] = f'=IF({c("src")}=1,INDEX({ja},{sr}),IF({c("src")}=3,MAX(0,INDEX({tav},{sr})),0))'
        f['rv'] = f'=IF({c("src")}=2,INDEX({xa},{sr}),0)'
        f['ba'] = f'=IF({c("src")}=1,0,IF({c("src")}=3,IF(INDEX({tav},{sr})>=0,0,1),IF({c("src")}=2,1,0)))'
        f['fs'] = f'=IF({c("slot")}=0,0,1)' if t == 1 else f'=IF({c("slot")}=0,0,IF({c("p")}<>{pv("p")},1,0))'
        pp = f'MAX(1,{c("p")})'
        q0, v0 = f'INDEX(spm_q0,{pp})', f'INDEX(spm_v0,{pp})'
        prev = (lambda k: '0') if t == 1 else pv
        f['qb'] = f'=IF({c("slot")}=0,0,IF({c("fs")}=1,{q0},{prev("qa")}))'
        f['vb'] = f'=IF({c("slot")}=0,0,IF({c("fs")}=1,{v0},{prev("va")}))'
        f['lb'] = f'=IF({c("slot")}=0,0,IF({c("fs")}=1,IF({q0}>{EPS},{v0}/{q0},MAX(0,INDEX(spm_cost,{pp}))),{prev("la")}))'
        good = f'AND({c("qb")}>{EPS},{c("vb")}>=0)'
        f['uc'] = f'=IF({c("slot")}=0,0,IF({good},{c("vb")}/{c("qb")},{c("lb")}))'
        f['fb'] = f'=IF(AND({c("ba")}=1,{c("dq")}<>0,NOT({good})),1,0)'
        f['dv'] = (f'=IF({c("slot")}=0,0,IF({c("ba")}=0,IF(OR({c("src")}<>1,{c("dq")}<>0,{c("qb")}>{EPS}),{c("aa")},0),'
                   f'IF(AND({c("dq")}<0,{c("qb")}>{EPS},ABS({c("qb")}+{c("dq")})<{EPS}),-{c("vb")},ROUND({c("dq")}*{c("uc")},2))))')
        f['cx'] = f'=IF(AND({c("src")}=1,{c("dq")}=0,{c("qb")}<={EPS}),{c("aa")},0)'
        f['qa'] = f'={c("qb")}+{c("dq")}'
        f['va'] = f'={c("vb")}+{c("dv")}'
        f['la'] = f'=IF({c("slot")}=0,0,IF(AND({c("qa")}>{EPS},{c("va")}>=0),{c("va")}/{c("qa")},{c("lb")}))'
        for k, part in (('cqi', f'IF({c("src")}=1,{c("dq")},0)'), ('cvi', f'IF({c("src")}=1,{c("dv")},0)'),
                        ('cqo', f'IF({c("src")}=2,-{c("dq")},0)'), ('cvo', f'IF({c("src")}=2,-{c("dv")},0)'), ('crv', c('rv'))):
            f[k] = f'=IF({c("slot")}=0,0,IF({c("fs")}=1,0,{prev(k)})+{part})'
        for k, v in f.items():
            ws[f'{LSc[k]}{x}'] = v
    for k in LS_COLS:
        dyl(k)


# ===================================================================================== 商品底稿
def build_spd(wb):
    ws = wb[SPD]
    ws['A1'] = ('商品底稿：每个型号（跟录入本【商品资料】同一列）首页那个月的月初、本月进（入库）、出（销售）、调整、月末，本年销量，'
                '各位置月末的数量（位置 1～4），状态（1 低于预警、2 缺货、3 负库存），进销存要列的、本年销售额排行的键')
    for k in SPD_COLS:
        head(ws, 3, SPDc[k], k, helper=True)
    for row in range(R0, SP1 + 1):
        p = row - R0 + 1
        c = lambda k: f'{SPDc[k]}{row}'
        ok = c('ok')
        g = lambda body, z='0': f'=IF({ok}=1,{body},{z})'
        f = {'ok': f"='{ZDM}'!{SPMc['ok']}{row}",
             'jm': g(ix_at(p, '首_月初前')), 'je': g(ix_at(p, '首_月末')), 'jy': g(ix_at(p, '首_年初前')),
             'qm': g(qv('qa', p, c('jm'))), 'vm': g(qv('va', p, c('jm'))), 'qe': g(qv('qa', p, c('je'))), 've': g(qv('va', p, c('je')))}
        for k, kind in (('inq', 'cqi'), ('inv', 'cvi'), ('outq', 'cqo'), ('outv', 'cvo'), ('rev', 'crv')):
            f[k] = g(f'{cum(kind, c("je"))}-{cum(kind, c("jm"))}')
        f['adjq'] = g(f'{c("qe")}-{c("qm")}-{c("inq")}+{c("outq")}')
        f['adjv'] = g(f'{c("ve")}-{c("vm")}-{c("inv")}+{c("outv")}')
        for k, kind in (('yq', 'cqo'), ('yv', 'cvo'), ('yrev', 'crv')):
            f[k] = g(f'{cum(kind, c("je"))}-{cum(kind, c("jy"))}')
        for j in range(1, N_LOC + 1):
            key = f'{p}*10+{j}'
            f[f'l{j}'] = (f'=IF(AND({ok}=1,INDEX(lcm_ok,{j})=1),INDEX(spm_q{j},{p})+SUMIFS(jhm_q,jhm_lk,{key},{le("jhm_du", "首_月末")})'
                          f'-SUMIFS(xsm_q,xsm_lk,{key},{le("xsm_du", "首_月末")})+SUMIFS(tzm_df,tzm_lk,{key},{le("tzm_du", "首_月末")})'
                          f'+SUMIFS(tzm_dt,tzm_lk2,{key},{le("tzm_du", "首_月末")}),"")')
        warn = f'INDEX(spm_warn,{p})'
        act = f'OR({c("qm")}<>0,{c("inq")}<>0,{c("outq")}<>0,{c("yq")}<>0)'
        f['st'] = g(f'IF({c("qe")}<-{EPS},3,IF(AND({c("qe")}<={EPS},{act}),2,IF(AND({warn}>=0,{c("qe")}<={warn}+{EPS}),1,0)))')
        nz = lambda k, e=EPS: f'ABS({c(k)})>{e}'
        f['fl'] = g(f'IF(OR({nz("qm")},{nz("vm", "0.005")},{nz("inq")},{nz("outq")},{nz("qe")},{nz("ve", "0.005")},{nz("inv", "0.005")},'
                    f'{nz("outv", "0.005")},{nz("adjv", "0.005")},{nz("rev", "0.005")}),1,0)')
        f['fc'] = f'={c("fl")}' if row == R0 else f'={SPDc["fc"]}{row - 1}+{c("fl")}'
        f['rk'] = g(f'IF(OR(ABS({c("yrev")})>0.005,{c("yq")}<>0),{c("yrev")}+{N_SP + 1 - p}*0.0000001,"")', '""')
        for k, v in f.items():
            ws[f'{SPDc[k]}{row}'] = v
    for k in SPD_COLS:
        spd(k)


# ===================================================================================== 往来底稿
def build_wld(wb):
    ws = wb[WLD]
    ws['A1'] = ('往来底稿：左起客户（跟【客户】同一列，最后一行＝其他客户）、供应商（最后一行＝其他供应商）、收支类别（跟【基础资料】③ 同一列）、'
                '资金账户（跟【基础资料】② 同一列）；_e＝首页那个月月末、_b＝年初（开账那年＝开账前一天）、_m＝那个月月初前一天')
    E, B, M = '首_月末', '首_年初点', '首_月初前'
    for k in WC_COLS:
        head(ws, 3, WCc[k], k, helper=True)
    for k in WS_COLS:
        head(ws, 3, WSc[k], k, helper=True)
    for k in WK_COLS:
        head(ws, 3, WKc[k], k, helper=True)
    for k in WA_COLS:
        head(ws, 3, WAc[k], k, helper=True)
    # ── 客户
    for row in range(R0, WC1 + 1):
        cnum = row - R0 + 1 if row < WC1 else 0
        c = lambda k: f'{WCc[k]}{row}'
        ok = c('ok')
        g = lambda body, z='0': f'=IF({ok}=1,{body},{z})'
        f = {'ok': f"='{ZDM}'!{KHMc['ok']}{row}" if cnum else '=1'}
        for k, x in (('ae', E), ('ab', B), ('am', M)):
            f[k] = g(ar_at(cnum, x))
        incr = lambda a, b: (f'(SUMIFS(xsm_ar,xsm_ci,{cnum},xsm_ok,1,{btw("xsm_du", a, b)})'
                             f'+IF({cnum}=报_国补序,SUMIFS(xsm_sb,xsm_ok,1,{btw("xsm_du", a, b)}),0))')
        f['incm'] = g(incr('首_月初', E))
        f['incy'] = g(incr('首_年初', E))
        f['rcvm'] = g(f'SUMIFS(zjm_net,zjm_cls,{CT["收货款"]},zjm_ci,{cnum},{btw("zjm_du", "首_月初", E)})')
        f['adjm'] = g(f'SUMIFS(wtm_a,wtm_ok,1,wtm_ci,{cnum},wtm_tc,">=3",{btw("wtm_du", "首_月初", E)})')
        for k, d in (('i30', '30'), ('i60', '60'), ('i90', '90'), ('iterm', '报_账龄天数')):
            f[k] = g(incr(f'{E}-{d}+1', E))
        pos = f'MAX(0,{c("ae")})'
        cc = lambda k: f'MIN({pos},MAX(0,{c(k)}))'
        f['b30'] = g(cc('i30'))
        f['b60'] = g(f'{cc("i60")}-{cc("i30")}')
        f['b90'] = g(f'{cc("i90")}-{cc("i60")}')
        f['b90p'] = g(f'{pos}-{cc("i90")}')
        f['od'] = g(f'{pos}-{cc("iterm")}')
        isgb = f'{cnum}=报_国补序'
        f['arp_e'] = g(f'IF({isgb},0,MAX(0,{c("ae")}))')
        f['gbp_e'] = g(f'IF({isgb},MAX(0,{c("ae")}),0)')
        f['arn_e'] = g(f'MAX(0,-{c("ae")})')
        f['arp_b'] = g(f'IF({isgb},0,MAX(0,{c("ab")}))')
        f['gbp_b'] = g(f'IF({isgb},MAX(0,{c("ab")}),0)')
        f['arn_b'] = g(f'MAX(0,-{c("ab")})')
        f['lastr'] = g(f'IFERROR(_xlfn.MAXIFS(zjm_du,zjm_cls,{CT["收货款"]},zjm_ci,{cnum},{le("zjm_du", E)}),0)')
        nz = lambda k: f'ABS({c(k)})>0.005'
        f['fl'] = g(f'IF(OR({nz("am")},{nz("incm")},{nz("rcvm")},{nz("adjm")},{nz("ae")}),1,0)')
        f['fc'] = f'={c("fl")}' if row == R0 else f'={WCc["fc"]}{row - 1}+{c("fl")}'
        for k, v in f.items():
            ws[f'{WCc[k]}{row}'] = v
    # ── 供应商
    for row in range(R0, WS1 + 1):
        snum = row - R0 + 1 if row < WS1 else 0
        c = lambda k: f'{WSc[k]}{row}'
        ok = c('ok')
        g = lambda body, z='0': f'=IF({ok}=1,{body},{z})'
        f = {'ok': f"='{ZDM}'!{GYMc['ok']}{row}" if snum else '=1'}
        for k, x in (('pe_', E), ('pb_', B), ('pm_', M)):
            f[k] = g(ap_at(snum, x))
        f['inm'] = g(f'SUMIFS(jhm_a,jhm_si,{snum},jhm_ok,1,{btw("jhm_du", "首_月初", E)})')
        f['iny'] = g(f'SUMIFS(jhm_a,jhm_si,{snum},jhm_ok,1,{btw("jhm_du", "首_年初", E)})')
        f['paym'] = g(f'-SUMIFS(zjm_net,zjm_cls,{CT["付货款"]},zjm_si,{snum},{btw("zjm_du", "首_月初", E)})')
        f['adjm'] = g(f'SUMIFS(wtm_a,wtm_ok,1,wtm_si,{snum},wtm_tc,"<=2",{btw("wtm_du", "首_月初", E)})')
        f['apos_e'] = g(f'MAX(0,{c("pe_")})')
        f['aneg_e'] = g(f'MAX(0,-{c("pe_")})')
        f['apos_b'] = g(f'MAX(0,{c("pb_")})')
        f['aneg_b'] = g(f'MAX(0,-{c("pb_")})')
        f['lastp'] = g(f'IFERROR(_xlfn.MAXIFS(zjm_du,zjm_cls,{CT["付货款"]},zjm_si,{snum},{le("zjm_du", E)}),0)')
        nz = lambda k: f'ABS({c(k)})>0.005'
        f['fl'] = g(f'IF(OR({nz("pm_")},{nz("inm")},{nz("paym")},{nz("adjm")},{nz("pe_")}),1,0)')
        f['fc'] = f'={c("fl")}' if row == R0 else f'={WSc["fc"]}{row - 1}+{c("fl")}'
        for k, v in f.items():
            ws[f'{WSc[k]}{row}'] = v
    # ── 收支类别（往来款、借款、股东投入、股东取款的余额）
    for row in range(CAT0, CAT1 + 1):
        kk = row - CAT0 + 1
        c = lambda k: f'{WKc[k]}{row}'
        ok, ct = c('ok'), c('ct')
        g = lambda body, z='0': f'=IF({ok}=1,{body},{z})'
        f = {'ok': f"='{ZDM}'!{CTMc['ok']}{row}", 'ct': f"='{ZDM}'!{CTMc['ct']}{row}"}
        for k, x in (('se', E), ('sb', B), ('sm', M)):
            f[k] = g(f'SUMIFS(zjm_net,zjm_cti,{kk},zjm_cls,{ct},{le("zjm_du", x)})')
        op = f'INDEX(ctm_open,{kk})'
        for k, s in (('bale', 'se'), ('balb', 'sb'), ('balm', 'sm')):
            f[k] = g(f'IF({ct}={CT["往来款"]},{op}-{c(s)},IF(OR({ct}={CT["借款"]},{ct}={CT["股东投入"]}),{op}+{c(s)},'
                     f'IF({ct}={CT["股东取款"]},-{c(s)},0)))')
        inc_ = f'SUMIFS(zjm_inc,zjm_ok,1,zjm_cti,{kk},zjm_cls,{ct},{btw("zjm_du", "首_月初", E)})'
        out_ = f'SUMIFS(zjm_out,zjm_ok,1,zjm_cti,{kk},zjm_cls,{ct},{btw("zjm_du", "首_月初", E)})'
        f['incm'] = g(f'IF({ct}={CT["往来款"]},{out_},{inc_})')       # 往来款：钱出去＝别人欠我们的增加；借款、股东：钱进来＝增加
        f['decm'] = g(f'IF({ct}={CT["往来款"]},{inc_},{out_})')
        w5 = f'{ct}={CT["往来款"]}'
        f['oth_r_e'] = g(f'IF({w5},MAX(0,{c("bale")}),0)')
        f['oth_p_e'] = g(f'IF({w5},MAX(0,-{c("bale")}),0)')
        f['oth_r_b'] = g(f'IF({w5},MAX(0,{c("balb")}),0)')
        f['oth_p_b'] = g(f'IF({w5},MAX(0,-{c("balb")}),0)')
        nz = lambda k: f'ABS({c(k)})>0.005'
        f['fl'] = g(f'IF(AND(OR({ct}={CT["往来款"]},{ct}={CT["借款"]},{ct}={CT["股东投入"]}),OR({nz("balm")},{nz("incm")},'
                    f'{nz("decm")},{nz("bale")})),1,0)')
        f['fc'] = f'={c("fl")}' if row == CAT0 else f'={WKc["fc"]}{row - 1}+{c("fl")}'
        tot = lambda col, a_, b_: f'SUMIFS(zjm_{col},zjm_ok,1,zjm_cti,{kk},{btw("zjm_du", a_, b_)})'
        f['cim'] = g(tot('inc', '首_月初', E))
        f['com'] = g(tot('out', '首_月初', E))
        f['ciy'] = g(tot('inc', '首_年初', E))
        f['coy'] = g(tot('out', '首_年初', E))
        f['fl2'] = g(f'IF(OR(ABS({c("cim")})>0.005,ABS({c("com")})>0.005,ABS({c("ciy")})>0.005,ABS({c("coy")})>0.005),1,0)')
        f['fc2'] = f'={c("fl2")}' if row == CAT0 else f'={WKc["fc2"]}{row - 1}+{c("fl2")}'
        for k, v in f.items():
            ws[f'{WKc[k]}{row}'] = v
    # ── 资金账户
    pc = ACC_TYPES.index('个人卡') + 1
    for row in range(ACC0, ACC1 + 1):
        a = row - ACC0 + 1
        c = lambda k: f'{WAc[k]}{row}'
        ok = c('ok')
        g = lambda body, z='0': f'=IF({ok}=1,{body},{z})'
        f = {'ok': f"='{ZDM}'!{ACMc['ok']}{row}", 'at': f"='{ZDM}'!{ACMc['at']}{row}"}
        for k, x in (('be', E), ('bb', B), ('bm', M)):
            f[k] = g(f'INDEX(acm_open,{a})+SUMIFS(zjm_net,zjm_ai,{a},{le("zjm_du", x)})-SUMIFS(zjm_net,zjm_pk,{a},{le("zjm_du", x)})')
        flow = lambda col1, col2, a_, b_: (f'SUMIFS(zjm_{col1},zjm_ok,1,zjm_ai,{a},{btw("zjm_du", a_, b_)})'
                                           f'+SUMIFS(zjm_{col2},zjm_ok,1,zjm_pk,{a},{btw("zjm_du", a_, b_)})')
        f['inm'] = g(flow('inc', 'out', '首_月初', E))
        f['outm'] = g(flow('out', 'inc', '首_月初', E))
        f['iny'] = g(flow('inc', 'out', '首_年初', E))
        f['outy'] = g(flow('out', 'inc', '首_年初', E))
        f['cash_e'] = g(f'IF({c("at")}={pc},MAX(0,{c("be")}),{c("be")})')
        f['cash_b'] = g(f'IF({c("at")}={pc},MAX(0,{c("bb")}),{c("bb")})')
        f['neg_e'] = g(f'IF({c("at")}={pc},MAX(0,-{c("be")}),0)')
        f['neg_b'] = g(f'IF({c("at")}={pc},MAX(0,-{c("bb")}),0)')
        f['fl'] = f'={ok}'
        f['fc'] = f'={c("fl")}' if row == ACC0 else f'={WAc["fc"]}{row - 1}+{c("fl")}'
        for k, v in f.items():
            ws[f'{WAc[k]}{row}'] = v
    for k in WC_COLS:
        wc(k)
    for k in WS_COLS:
        wsu(k)
    for k in WK_COLS:
        wk(k)
    for k in WA_COLS:
        wa(k)


# ===================================================================================== 资产底稿（算的栏）
def calc_fam(wb):
    ws = wb[FAM]
    C = FAMc
    for row in range(R0, FA1 + 1):
        c = lambda k: f'{C[k]}{row}'
        ok = c('ok')
        acc = lambda x: f'ROUND({accd(f"MIN({x},首_计提止)", ok, c("cap"), c("p0"), c("mdep"), c("md"), c("bm"))},2)'
        held = lambda x: f'AND({ok}=1,{c("du")}<={x},OR({c("dd")}=0,{c("dd")}>{x}))'
        f = {'ae': f'={acc("首_月末")}', 'ab': f'={acc("首_年初点")}', 'az': f'={acc("(首_开账-1)")}',
             'he': f'=IF({held("首_月末")},1,0)', 'hb': f'=IF({held("首_年初点")},1,0)'}
        f['ce'] = f'={c("he")}*{c("cost")}'
        f['cb'] = f'={c("hb")}*{c("cost")}'
        f['dpe'] = f'={c("he")}*{c("ae")}'
        f['dpb'] = f'={c("hb")}*{c("ab")}'
        f['post'] = f'=IF(AND({ok}=1,{c("du")}>=首_开账),1,0)'
        f['pe'] = f'=IF(AND({c("post")}=1,{c("du")}<=首_月末),{c("cost")},0)'
        f['pb'] = f'=IF(AND({c("post")}=1,{c("du")}<=首_年初点),{c("cost")},0)'
        f['dep0'] = f'=IF(首_年初前>=首_开账,{acc("首_年初前")}-{c("az")},0)'
        for k in range(1, 13):
            e_ = f'DATE(首_年,{k + 1},0)'
            b_ = f'DATE(首_年,{k},0)'
            f[f'dep{k}'] = f'={acc(e_)}-{acc(b_)}'
        dd = c('dd')
        nbv = f'({c("cost")}-{acc(dd)})'
        f['loss0'] = f'=IF(AND({ok}=1,{dd}>0,{dd}>=首_开账,{dd}<=首_年初前),{nbv},0)'
        for k in range(1, 13):
            f[f'loss{k}'] = f'=IF(AND({ok}=1,{dd}>0,YEAR({dd})=首_年,MONTH({dd})={k}),{nbv},0)'
        for k, v in f.items():
            ws[f'{C[k]}{row}'] = v


# ===================================================================================== 月度底稿
def build_md(wb):
    ws = wb[MD]
    ws['A1'] = '月度底稿：第 5 列＝年前（开账到上年底），第 6～17 列＝首页那一年的 1～12 月；利润表每一行'
    for k in MD_COLS:
        head(ws, 4, MDc[k], k, helper=True)
    for mm in range(0, 13):
        row = MD0 + mm
        c = lambda k: f'{MDc[k]}{row}'
        st, en = c('st'), c('en')
        f = {'mo': mm, 'st': '=MAX(1,首_开账)' if mm == 0 else f'=DATE(首_年,{mm},1)',
             'en': '=首_年初前' if mm == 0 else f'=EOMONTH({MDc["st"]}{row},0)'}
        xs_ = lambda col, extra='': f'SUMIFS(xsm_{col},xsm_ok,1{extra},{btw("xsm_du", st, en)})'
        jh_ = lambda col, extra='': f'SUMIFS(jhm_{col},jhm_ok,1{extra},{btw("jhm_du", st, en)})'
        wt_ = lambda extra: f'SUMIFS(wtm_a,wtm_ok,1{extra},{btw("wtm_du", st, en)})'
        zj_ = lambda extra: f'SUMIFS(zjm_net{extra},{btw("zjm_du", st, en)})'
        f['rev'] = '=' + xs_('a')
        f['gbs'] = '=' + xs_('a', ',xsm_gf,1')
        f['sub'] = '=' + xs_('sb')
        f['zr'] = '=' + wt_(',wtm_tc,3')
        f['o7'] = '=' + zj_(f',zjm_cls,{CT["其他收入"]},zjm_it,{IT["其他业务收入"]}')
        f['cogs'] = '=' + xs_('cost')
        f['adj'] = f'=-SUMIFS(dyl_dv,dyl_src,3,{btw("dyl_d", st, en)})'
        f['cx'] = f'=SUMIFS(dyl_cx,{btw("dyl_d", st, en)})+{jh_("a", ",jhm_pi,0")}'
        fl_wt = wt_(',wtm_tc,"<=2"')
        fl_zj = zj_(f',zjm_cls,{CT["其他收入"]},zjm_it,{IT["冲减营业成本"]}')
        f['fl'] = f'={fl_wt}+{fl_zj}'
        for j in range(1, 7):
            f[f'e{j}'] = '=-' + zj_(f',zjm_cls,{CT["费用"]},zjm_it,{j}')
        f['o8'] = '=' + zj_(f',zjm_cls,{CT["其他收入"]},zjm_it,{IT["营业外收入"]}')
        f['o10'] = '=' + zj_(f',zjm_cls,{CT["其他收入"]},zjm_it,{IT["冲减财务费用"]}')
        f['dep'] = f'=SUM(fam_dep{mm})'
        f['fal'] = f'=SUM(fam_loss{mm})'
        f['bad'] = '=' + wt_(',wtm_tc,4')
        f['inc'] = f'={c("rev")}-{c("zr")}+{c("o7")}'
        f['cost'] = f'={c("cogs")}+{c("adj")}+{c("cx")}-{c("fl")}'
        f['gp'] = f'={c("inc")}-{c("cost")}'
        f['tax'] = f'={c("e4")}'
        f['sell'] = f'={c("e1")}'
        f['adm'] = f'={c("e2")}+{c("dep")}'
        f['fin'] = f'={c("e3")}-{c("o10")}'
        f['op'] = f'={c("gp")}-{c("tax")}-{c("sell")}-{c("adm")}-{c("fin")}'
        f['nin'] = f'={c("o8")}'
        f['nout'] = f'={c("e5")}+{c("bad")}+{c("fal")}'
        f['tot'] = f'={c("op")}+{c("nin")}-{c("nout")}'
        f['itx'] = f'={c("e6")}'
        f['np'] = f'={c("tot")}-{c("itx")}'
        f['pur'] = '=' + jh_('a')
        f['inv'] = f'={inv_at(en)}' if mm else '=0'
        for k, v in f.items():
            ws[f'{MDc[k]}{row}'] = v
            if k in ('st', 'en'):
                ws[f'{MDc[k]}{row}'].number_format = DATE
    for k in MD_COLS:
        md(k)
        md0(k)


# ===================================================================================== 对账底稿
def build_dz(wb):
    ws = wb[DZM]
    ws['A1'] = (f'对账底稿：A＝客户对账单要列的销货（上面）、收款、往来调整，B＝供应商对账单要列的进货、付款、往来调整；'
                f'键＝日期×1E5＋偏移＋第几行（收付款＋{DZ_ZJ}、往来调整＋{DZ_WT}：同一天先货、再钱、再调整）')
    head(ws, 4, 'A', 'kh', helper=True)
    head(ws, 4, 'B', 'gy', helper=True)
    rr = DZ0
    inw = lambda du, a, b: f'{du}>={a},{du}<={b}'
    for i in range(1, N_XS + 1):
        er = R0 + i - 1
        c = lambda k: f"'{XSM}'!{XSMc[k]}{er}"
        ws[f'A{rr}'] = (f'=IF(AND({c("ok")}=1,{inw(c("du"), "对客_起", "对客_止")},OR({c("ci")}=对客_序,AND(对客_序=报_国补序,{c("sb")}<>0))),'
                        f'{c("du")}*{KEY_S}+{i},"")')
        rr += 1
    for j in range(1, N_ZJ + 1):
        er = R0 + j - 1
        c = lambda k: f"'{ZJM}'!{ZJMc[k]}{er}"
        ws[f'A{rr}'] = (f'=IF(AND({c("cls")}={CT["收货款"]},{c("ci")}=对客_序,{inw(c("du"), "对客_起", "对客_止")}),'
                        f'{c("du")}*{KEY_S}+{DZ_ZJ + j},"")')
        rr += 1
    for k in range(1, N_WT + 1):
        er = R0 + k - 1
        c = lambda kk: f"'{TZM}'!{WTMc[kk]}{er}"
        ws[f'A{rr}'] = (f'=IF(AND({c("ok")}=1,{c("tc")}>=3,{c("ci")}=对客_序,{inw(c("du"), "对客_起", "对客_止")}),'
                        f'{c("du")}*{KEY_S}+{DZ_WT + k},"")')
        rr += 1
    rr = DZ0
    for i in range(1, N_JH + 1):
        er = R0 + i - 1
        c = lambda k: f"'{JHM}'!{JHMc[k]}{er}"
        ws[f'B{rr}'] = f'=IF(AND({c("ok")}=1,{c("si")}=对供_序,{inw(c("du"), "对供_起", "对供_止")}),{c("du")}*{KEY_S}+{i},"")'
        rr += 1
    for j in range(1, N_ZJ + 1):
        er = R0 + j - 1
        c = lambda k: f"'{ZJM}'!{ZJMc[k]}{er}"
        ws[f'B{rr}'] = (f'=IF(AND({c("cls")}={CT["付货款"]},{c("si")}=对供_序,{inw(c("du"), "对供_起", "对供_止")}),'
                        f'{c("du")}*{KEY_S}+{DZ_ZJ + j},"")')
        rr += 1
    for k in range(1, N_WT + 1):
        er = R0 + k - 1
        c = lambda kk: f"'{TZM}'!{WTMc[kk]}{er}"
        ws[f'B{rr}'] = (f'=IF(AND({c("ok")}=1,{c("tc")}<=2,{c("si")}=对供_序,{inw(c("du"), "对供_起", "对供_止")}),'
                        f'{c("du")}*{KEY_S}+{DZ_WT + k},"")')
        rr += 1
    nm('dz_kh', loc(DZM, 'A', DZ0, DZK1))
    nm('dz_gy', loc(DZM, 'B', DZ0, DZG1))


# ===================================================================================== 列表（报表本的下拉清单：不能指到另一本）
def build_lb(wb):
    ws = wb[LB]
    ws['A1'] = '列表：报表本黄格的下拉清单（客户、供应商名称，跟主档底稿一样）'
    for name, col_, r0, r1 in (('报_客户下拉', KHMc['name'], R0, KH1), ('报_供应商下拉', GYMc['name'], R0, GY1)):
        lx = f"LOOKUP(2,1/(LEN('{ZDM}'!${col_}${r0}:${col_}${r1})>0),ROW('{ZDM}'!${col_}${r0}:${col_}${r1}))"
        nm(name, f"OFFSET('{ZDM}'!${col_}${r0},0,0,MAX(1,IFERROR({lx},{r0})-{r0 - 1}),1)")


def build_ledgers(wb, r):
    build_mirrors(wb, r)
    calc_mirrors(wb)
    build_dy(wb)
    build_ls(wb)
    build_spd(wb)
    build_wld(wb)
    calc_fam(wb)
    build_md(wb)
    build_dz(wb)
    build_lb(wb)
    for s in HIDDEN:
        wb[s].sheet_state = 'hidden'
