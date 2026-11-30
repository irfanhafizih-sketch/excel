"""A094 报表本的计算底稿（都隐藏）：
  销货底稿／进货底稿／调整底稿／收付底稿／预订底稿／主档底稿 — 一格一格读录入本的数字栏（跟录入本同一列），加上这边算的栏；
  动账源 — 进货、销货、库存调整每一行一个位置，排序键＝商品序×1E11＋(日期－36000)×1E6＋来源×1E5＋位置（同一天先进货、再销货、最后调整）；
  动账流水 — 用 SMALL 把键排好（按商品、再按日期），一个进出一行：移动加权平均只看上一行（同一个商品）的结存，没有循环参照；
            每一行还累计这个商品的进货、销货、销售额，报表按「商品＋日期」二分查找（MATCH …,1）就有任何一天的结存和期间的进出；
  核销源／核销流水 — 预订（客户＋产品一组）、对上预订的来货和销货按「组、日期」排好，先到先核：来货、销货只核还没核完的数量；
  对账底稿 — 供应商对账单要列的进货和付款（按日期）。"""
from rbase94 import *


def mcols(spec, start=1):
    return {k: CL(start + i) for i, (k, *_r) in enumerate(spec)}


# (key, 录入本栏, 读法)：n 数字、t 文字、s 空着＝-1 的金额
XSM_SRC = [('du', 'du', 'n'), ('cu', 'cu', 't'), ('ci', 'ci', 'n'), ('tc', 'tc', 'n'), ('pi', 'pi', 'n'), ('q', 'q', 'n'),
           ('a', 'a', 'n'), ('rv', 'rv', 'n'), ('ok', 'ok', 'n')]
XSM_CALC = ['net', 'cost', 'g', 'fk']
JHM_SRC = [('du', 'du', 'n'), ('su', 'su', 't'), ('si', 'si', 'n'), ('tc', 'tc', 'n'), ('pi', 'pi', 'n'), ('q', 'q', 'n'),
           ('a', 'a', 'n'), ('pd', 'pd', 'n'), ('ok', 'ok', 'n'), ('tg', 'tg', 't')]
JHM_CALC = ['net', 'g', 'mq', 'fk', 'sm']
TZM_SRC = [('du', 'du', 'n'), ('tc', 'tc', 'n'), ('pi', 'pi', 'n'), ('q', 'q', 'n'), ('av', 'av', 's'), ('ok', 'ok', 'n')]
SKM_SRC = [('du', 'du', 'n'), ('cu', 'cu', 't'), ('ci', 'ci', 'n'), ('amt', 'amt', 'n'), ('ok', 'ok', 'n')]
FKM_SRC = [('du', 'du', 'n'), ('su', 'su', 't'), ('si', 'si', 'n'), ('amt', 'amt', 'n'), ('ok', 'ok', 'n')]
YDM_SRC = [('du', 'du', 'n'), ('cu', 'cu', 't'), ('ci', 'ci', 'n'), ('pi', 'pi', 'n'), ('qty', 'qty', 'n'), ('dp', 'dp', 'n'),
           ('ok', 'ok', 'n'), ('vd', 'vd', 'n'), ('od', 'od', 'n'), ('dd', 'dd', 'n')]
YDM_CALC = ['gk', 'first', 'g', 'gpi', 'pos', 'ak', 'last', 'maf', 'mdf', 'arr', 'dlv', 'adt', 'odt', 'st', 'ov', 'yk']
SPM_SRC = [('code', 'code', 't'), ('name', 'name', 't'), ('spec', 'spec', 't'), ('unit', 'unit', 't'), ('cat', 'cat', 't'),
           ('cost', 'cost', 'n'), ('warn', 'warn', 's'), ('q0', 'q0v', 'n'), ('v0', 'v0v', 'n'), ('stop', 'stop', 't'), ('ok', 'ok', 'n')]
KHM_SRC = [('name', 'key', 't'), ('open', 'open', 'n'), ('ok', 'ok', 'n')]
GYM_SRC = [('name', 'key', 't'), ('open', 'open', 'n'), ('ok', 'ok', 'n')]

XSMc = mcols(XSM_SRC + [(k,) for k in XSM_CALC])
JHMc = mcols(JHM_SRC + [(k,) for k in JHM_CALC])
TZMc = mcols(TZM_SRC)
SKMc = mcols(SKM_SRC)
FKMc = mcols(FKM_SRC, start=len(SKM_SRC) + 2)
FKMc['sm'] = CL(len(SKM_SRC) + 2 + len(FKM_SRC))
YDMc = mcols(YDM_SRC + [(k,) for k in YDM_CALC])
SPMc = mcols(SPM_SRC)
KHMc = mcols(KHM_SRC, start=len(SPM_SRC) + 2)
GYMc = mcols(GYM_SRC, start=len(SPM_SRC) + len(KHM_SRC) + 3)
N_SF = max(N_SK, N_FK)
SF1 = R0 + N_SF - 1

LS_COLS = ['S', 'slot', 'src', 'srow', 'p', 'd', 'dq', 'aa', 'rv', 'ba', 'fs', 'qb', 'vb', 'lb', 'uc', 'fb', 'dv', 'cx', 'qa', 'va',
           'la', 'cqi', 'cvi', 'cqo', 'cvo', 'crv']
LSc = {k: CL(i + 1) for i, k in enumerate(LS_COLS)}
L0 = 5                                   # 动账流水、核销流水：第 4 列表头，第 5 列起
LS1 = L0 + N_LS - 1
HL_COLS = ['S', 'slot', 'src', 'srow', 'g', 'fs', 'd', 'qty', 'oa', 'ma', 'od', 'md', 'cma', 'cmd', 'ak', 'ga', 'gd']
HLc = {k: CL(i + 1) for i, k in enumerate(HL_COLS)}
HL1 = L0 + N_HL - 1
DY0 = 5
DY1 = DY0 + N_DY - 1
HX0 = 5
HX1 = HX0 + N_HX - 1
DZ0 = 5
DZ1 = DZ0 + N_JH + N_FK - 1

GSCALE = 10 ** 6                         # 核销流水 ga/gd＝组×1E6＋累计核掉的（LibreOffice 比较大数字有相对误差，不能用 1E9）
ST_NAMES = ['未订货', '已订货待到货', '部分到货', '已到货待出库', '已完成', '作废']


def m(sheet, cmap, k, r0, r1):
    return loc(sheet, cmap[k], r0, r1)


def xsm(k): return nm(f'xsm_{k}', m(XSM, XSMc, k, R0, XS1))
def jhm(k): return nm(f'jhm_{k}', m(JHM, JHMc, k, R0, JH1))
def tzm(k): return nm(f'tzm_{k}', m(TZM, TZMc, k, R0, TZ1))
def skm(k): return nm(f'skm_{k}', m(SFM, SKMc, k, R0, SK1))
def fkm(k): return nm(f'fkm_{k}', m(SFM, FKMc, k, R0, FK1))
def ydm(k): return nm(f'ydm_{k}', m(YDM, YDMc, k, R0, YD1))
def spm(k): return nm(f'spm_{k}', m(ZDM, SPMc, k, R0, SP1))
def khm(k): return nm(f'khm_{k}', m(ZDM, KHMc, k, R0, KH1))
def gym(k): return nm(f'gym_{k}', m(ZDM, GYMc, k, R0, GY1))
def dyl(k): return nm(f'dyl_{k}', loc(DYL, LSc[k], L0, LS1))
def hxl(k): return nm(f'hxl_{k}', loc(HXL, HLc[k], L0, HL1))


def read(r, src_sheet, src_cols, kind, key, row):
    cell = r.cell(src_sheet, src_cols[key], row)
    if kind == 't':
        return f'={cell}&""'
    if kind == 's':
        return f'=IF(ISNUMBER({cell}),{cell},-1)'
    return f'=N({cell})'


def mirror(ws, r, title_, spec, cmap, src_sheet, src_cols, r1, extra_heads=()):
    ws['A1'] = title_
    ws['A1'].font = F_SECTION
    for k, *_rest in spec:
        head(ws, 3, cmap[k], k, helper=True)
    for k in extra_heads:
        head(ws, 3, cmap[k], k, helper=True)
    for row in range(R0, r1 + 1):
        for k, sk, kind in spec:
            ws[f'{cmap[k]}{row}'] = read(r, src_sheet, src_cols, kind, sk, row)


# ===================================================================================== 底稿（读录入本）
def build_mirrors(wb, r):
    ws = wb[XSM]
    mirror(ws, r, '销货底稿：一列对录入本【销货登记】同一列', XSM_SRC, XSMc, XS, XSc, XS1, XSM_CALC)
    ws = wb[JHM]
    mirror(ws, r, '进货底稿：一列对录入本【进货登记】同一列', JHM_SRC, JHMc, JH, JHc, JH1, JHM_CALC)
    ws = wb[TZM]
    mirror(ws, r, '调整底稿：一列对录入本【库存调整】同一列', TZM_SRC, TZMc, TZ, TZc, TZ1)
    ws = wb[SFM]
    mirror(ws, r, '收付底稿：左边对【收款登记】、右边对【付款登记】同一列', SKM_SRC, SKMc, SK, SKc, SK1)
    for k, sk, kind in FKM_SRC:
        head(ws, 3, FKMc[k], k, helper=True)
        for row in range(R0, FK1 + 1):
            ws[f'{FKMc[k]}{row}'] = read(r, FK, FKc, kind, sk, row)
    head(ws, 3, FKMc['sm'], 'sm', helper=True)
    ws = wb[YDM]
    mirror(ws, r, '预订底稿：一列对录入本【预订登记】同一列', YDM_SRC, YDMc, YD, YDc, YD1, YDM_CALC)
    ws = wb[ZDM]
    mirror(ws, r, '主档底稿：商品（A 起）、客户、供应商（右边）', SPM_SRC, SPMc, SP, SPc, SP1)
    for spec, cmap, sh, sc, r1 in ((KHM_SRC, KHMc, KH, KHc, KH1), (GYM_SRC, GYMc, GY, GYc, GY1)):
        for k, sk, kind in spec:
            head(ws, 3, cmap[k], k, helper=True)
            for row in range(R0, r1 + 1):
                ws[f'{cmap[k]}{row}'] = read(r, sh, sc, kind, sk, row)
    # names of the mirrored columns
    for k, *_x in XSM_SRC:
        xsm(k)
    for k in XSM_CALC:
        xsm(k)
    for k, *_x in JHM_SRC:
        jhm(k)
    for k in JHM_CALC:
        jhm(k)
    for k, *_x in TZM_SRC:
        tzm(k)
    for k, *_x in SKM_SRC:
        skm(k)
    for k, *_x in FKM_SRC:
        fkm(k)
    fkm('sm')
    for k, *_x in YDM_SRC:
        ydm(k)
    for k in YDM_CALC:
        ydm(k)
    for k, *_x in SPM_SRC:
        spm(k)
    for k, *_x in KHM_SRC:
        khm(k)
    for k, *_x in GYM_SRC:
        gym(k)
    # drop-down lists of the report book (local: a drop-down cannot point into another workbook)
    for name, sheet, col_, r0, r1 in (('报_商品下拉', ZDM, SPMc['code'], R0, SP1), ('报_客户下拉', ZDM, KHMc['name'], R0, KH1),
                                      ('报_供应商下拉', ZDM, GYMc['name'], R0, GY1)):
        lx = f"LOOKUP(2,1/(LEN('{sheet}'!${col_}${r0}:${col_}${r1})>0),ROW('{sheet}'!${col_}${r0}:${col_}${r1}))"
        nm(name, f"OFFSET('{sheet}'!${col_}${r0},0,0,MAX(1,IFERROR({lx},{r0})-{r0 - 1}),1)")


def calc_mirrors(wb):
    """the columns worked out on the mirror sheets (they read the sorted tables and the selectors)"""
    # ── 销货底稿
    ws = wb[XSM]
    C = XSMc
    for row in range(R0, XS1 + 1):
        i = row - R0 + 1
        c = lambda k: f'{C[k]}{row}'
        ws[c('net')] = f'={c("a")}-{c("rv")}'
        key = f'{c("pi")}*{KEY_P}+({c("du")}-{D_BASE})*{KEY_D}+2*{KEY_S}+{DY_XS + i}'
        ws[c('cost')] = f'=IF(AND({c("ok")}=1,{c("pi")}>0),-INDEX(dyl_dv,MATCH({key},dyl_S,1)),0)'
        ws[c('g')] = (f'=IF(AND({c("ok")}=1,{c("pi")}>0,{c("q")}>0),IF(COUNTIF(ydm_gpi,{c("pi")})>0,'
                      f'IFERROR(MATCH({esc(c("cu") + '&"|"&' + c("pi"))},ydm_gk,0),0),0),0)')
        ws[c('fk')] = (f'=IF(AND({c("ok")}=1,{c("du")}>=明细_起,{c("du")}<=明细_止,OR(明细_客户="",{c("cu")}=明细_客户),'
                       f'OR(明细_商品=0,{c("pi")}=明细_商品)),{c("du")}*{KEY_S}+{i},"")')
    # ── 进货底稿
    ws = wb[JHM]
    C = JHMc
    for row in range(R0, JH1 + 1):
        i = row - R0 + 1
        c = lambda k: f'{C[k]}{row}'
        ws[c('net')] = f'={c("a")}-{c("pd")}'
        tag = esc(c('tg') + '&"|"&' + c('pi'))
        ws[c('g')] = (f'=IF(AND({c("ok")}=1,{c("pi")}>0,{c("q")}>0),IF({c("tg")}<>"",IFERROR(MATCH({tag},ydm_gk,0),0),'
                      f'IF(COUNTIF(ydm_gpi,{c("pi")})=1,MATCH({c("pi")},ydm_gpi,0),0)),0)')
        hk = f'{c("g")}*{KEY_P}+({c("du")}-{D_BASE})*{KEY_D}+2*{KEY_S}+{HX_JH + i}'
        ws[c('mq')] = f'=IF({c("g")}>0,INDEX(hxl_ma,MATCH({hk},hxl_S,1)),0)'
        ws[c('fk')] = f'=IF(AND({c("mq")}>0,{c("du")}>=返货_起,{c("du")}<=返货_止),{c("du")}*{KEY_S}+{i},"")'
        ws[c('sm')] = f'=IF(AND({c("ok")}=1,{c("su")}=对账_供应商),1,0)'
    # ── 收付底稿（付款的 sm）
    ws = wb[SFM]
    for row in range(R0, FK1 + 1):
        ws[f'{FKMc["sm"]}{row}'] = f'=IF(AND({FKMc["ok"]}{row}=1,{FKMc["su"]}{row}=对账_供应商),1,0)'
    # ── 预订底稿：组、核销结果、状态
    ws = wb[YDM]
    C = YDMc
    for row in range(R0, YD1 + 1):
        i = row - R0 + 1
        c = lambda k: f'{C[k]}{row}'
        ws[c('gk')] = f'=IF({c("ok")}=1,{c("cu")}&"|"&{c("pi")},"")'
        ws[c('first')] = f'=IF({c("gk")}="",0,IF(MATCH({esc(c("gk"))},ydm_gk,0)={i},1,0))'
        ws[c('g')] = f'=IF({c("gk")}="",0,MATCH({esc(c("gk"))},ydm_gk,0))'
        ws[c('gpi')] = f'=IF({c("first")}=1,{c("pi")},0)'
        hk = f'{c("g")}*{KEY_P}+({c("du")}-{D_BASE})*{KEY_D}+1*{KEY_S}+{HX_YD + i}'
        ws[c('pos')] = f'=IF({c("g")}>0,MATCH({hk},hxl_S,1),0)'
        ws[c('ak')] = f'=IF({c("pos")}>0,INDEX(hxl_ak,{c("pos")}),0)'
        ws[c('last')] = f'=IF({c("g")}>0,MATCH(({c("g")}+1)*{KEY_P}-1,hxl_S,1),0)'
        ws[c('maf')] = f'=IF({c("last")}>0,INDEX(hxl_cma,{c("last")}),0)'
        ws[c('mdf')] = f'=IF({c("last")}>0,INDEX(hxl_cmd,{c("last")}),0)'
        q_, ak = c('qty'), c('ak')
        ws[c('arr')] = f'=IF({c("g")}>0,MIN({q_},MAX(0,{c("maf")}-({ak}-{q_}))),0)'
        ws[c('dlv')] = f'=IF({c("g")}>0,MIN({q_},MAX(0,{c("mdf")}-({ak}-{q_}))),0)'
        ws[c('adt')] = (f'=IF(AND({c("g")}>0,{c("arr")}>={q_}-{EPS}),INDEX(hxl_d,MATCH({c("g")}*{GSCALE}+{ak}-0.001,hxl_ga,1)+1),0)')
        ws[c('odt')] = (f'=IF(AND({c("g")}>0,{c("dlv")}>={q_}-{EPS}),INDEX(hxl_d,MATCH({c("g")}*{GSCALE}+{ak}-0.001,hxl_gd,1)+1),0)')
        ws[c('st')] = (f'=IF({c("vd")}=1,6,IF({c("ok")}<>1,0,IF({c("dlv")}>={q_}-{EPS},5,IF({c("arr")}>={q_}-{EPS},4,'
                       f'IF({c("arr")}>{EPS},3,IF({c("od")}>0,2,1))))))')
        ws[c('ov')] = f'=IF(AND({c("st")}>=1,{c("st")}<=4,{c("dd")}>0,{c("dd")}<跟踪_今天),1,0)'
        ws[c('yk')] = (f'=IF(AND({c("st")}>0,OR(跟踪_显示=2,AND(跟踪_显示=1,{c("st")}<=4),跟踪_显示={c("st")}+2,'
                       f'AND(跟踪_显示=9,{c("ov")}=1)),'
                       f'OR(跟踪_客户="",{c("cu")}=跟踪_客户)),{i},"")')


# ===================================================================================== 动账源、动账流水
def build_dy(wb):
    ws = wb[DYS]
    ws['A1'] = ('动账源：进货、销货、库存调整每一行一个位置（有商品编码、算的行）；排序键＝商品序×1E11＋(日期－36000)×1E6＋来源×1E5＋位置'
                '（来源 1 进货、2 销货、3 库存调整：同一天先进货、再销货、最后调整）')
    head(ws, 4, 'A', 'key', helper=True)
    rr = DY0
    for src, sheet, C, n, off in ((1, JHM, JHMc, N_JH, DY_JH), (2, XSM, XSMc, N_XS, DY_XS), (3, TZM, TZMc, N_TZ, DY_TZ)):
        for i in range(1, n + 1):
            er = R0 + i - 1
            c = lambda k: f"'{sheet}'!{C[k]}{er}"
            ws[f'A{rr}'] = (f'=IF(AND({c("ok")}=1,{c("pi")}>0),{c("pi")}*{KEY_P}+({c("du")}-{D_BASE})*{KEY_D}+{src}*{KEY_S}+{off + i},"")')
            rr += 1
    nm('dy_key', loc(DYS, 'A', DY0, DY1))
    ws['C1'] = '动作数'
    ws['D1'] = '=COUNT(dy_key)'
    nm('动账数', f"'{DYS}'!$D$1")


def build_ls(wb):
    ws = wb[DYL]
    ws['A1'] = ('动账流水：按商品、再按日期排好的每一个进出（移动加权平均）。qb/vb＝这一笔以前的结存数量、金额（这个商品的第一笔＝期初），'
                'uc＝出库单价（结存金额÷数量；没有库存按最近的平均价，再没有按参考进价），dv＝这一笔的金额（入库＋、出库－），'
                'cqi/cvi/cqo/cvo/crv＝这个商品累计到这一笔的进货数量、金额、销货数量、成本、销售额')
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
        if t == 1:
            f['fs'] = f'=IF({c("slot")}=0,0,1)'
        else:
            f['fs'] = f'=IF({c("slot")}=0,0,IF({c("p")}<>{pv("p")},1,0))'
        pp = f'MAX(1,{c("p")})'
        q0, v0 = f'INDEX(spm_q0,{pp})', f'INDEX(spm_v0,{pp})'
        prev = (lambda k: '0') if t == 1 else pv
        f['qb'] = f'=IF({c("slot")}=0,0,IF({c("fs")}=1,{q0},{prev("qa")}))'
        f['vb'] = f'=IF({c("slot")}=0,0,IF({c("fs")}=1,{v0},{prev("va")}))'
        f['lb'] = (f'=IF({c("slot")}=0,0,IF({c("fs")}=1,IF({q0}>{EPS},{v0}/{q0},MAX(0,INDEX(spm_cost,{pp}))),{prev("la")}))')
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


# ===================================================================================== 核销源、核销流水
def build_hx(wb):
    ws = wb[HXS]
    ws['A1'] = ('核销源：预订（每一行）、对上预订的来货（进货登记：填了预订客户，或这个产品只有一个客户预订）、卖给预订客户的那个产品（销货登记）'
                '每一行一个位置；键＝组×1E11＋(日期－36000)×1E6＋先后×1E5＋位置（组＝那个客户那个产品第一行预订是第几行；先后 1 预订、2 来货、3 销货）')
    head(ws, 4, 'A', 'key', helper=True)
    rr = HX0
    for src, sheet, C, n, off in ((1, YDM, YDMc, N_YD, HX_YD), (2, JHM, JHMc, N_JH, HX_JH), (3, XSM, XSMc, N_XS, HX_XS)):
        for i in range(1, n + 1):
            er = R0 + i - 1
            c = lambda k: f"'{sheet}'!{C[k]}{er}"
            ws[f'A{rr}'] = f'=IF({c("g")}>0,{c("g")}*{KEY_P}+({c("du")}-{D_BASE})*{KEY_D}+{src}*{KEY_S}+{off + i},"")'
            rr += 1
    nm('hx_key', loc(HXS, 'A', HX0, HX1))
    ws['C1'] = '件数'
    ws['D1'] = '=COUNT(hx_key)'
    nm('核销数', f"'{HXS}'!$D$1")


def build_hl(wb):
    ws = wb[HXL]
    ws['A1'] = ('核销流水：按组（客户＋产品）、再按日期排好；oa/od＝还没到货、还没出库的预订数量，ma/md＝这一行来货、销货核掉的数量，'
                'cma/cmd＝这一组累计核掉的，ak＝这一组累计预订的；ga/gd＝组×1E6＋累计核掉的（找到货、出库日期用）')
    for k in HL_COLS:
        head(ws, 4, HLc[k], k, helper=True)
    yq, jq, xq = ydm('qty'), jhm('q'), xsm('q')
    ydu, jdu, xdu = ydm('du'), jhm('du'), xsm('du')
    for t in range(1, N_HL + 1):
        x = L0 + t - 1
        c = lambda k: f'{HLc[k]}{x}'
        pv = (lambda k: '0') if t == 1 else (lambda k: f'{HLc[k]}{x - 1}')
        f = {}
        f['S'] = f'=IF({t}<=核销数,SMALL(hx_key,{t}),{BIG})'
        f['slot'] = f'=IF({t}<=核销数,{c("S")}-INT({c("S")}/{KEY_S})*{KEY_S},0)'
        f['src'] = f'=IF({c("slot")}=0,0,IF({c("slot")}<={HX_JH},1,IF({c("slot")}<={HX_XS},2,3)))'
        f['srow'] = f'=IF({c("src")}=1,{c("slot")},IF({c("src")}=2,{c("slot")}-{HX_JH},IF({c("src")}=3,{c("slot")}-{HX_XS},0)))'
        f['g'] = f'=IF({c("slot")}=0,0,INT({c("S")}/{KEY_P}))'
        f['fs'] = (f'=IF({c("slot")}=0,0,1)' if t == 1 else f'=IF({c("slot")}=0,0,IF({c("g")}<>{pv("g")},1,0))')
        sr = f'MAX(1,{c("srow")})'
        f['d'] = f'=IF({c("src")}=1,INDEX({ydu},{sr}),IF({c("src")}=2,INDEX({jdu},{sr}),IF({c("src")}=3,INDEX({xdu},{sr}),0)))'
        f['qty'] = f'=IF({c("src")}=1,INDEX({yq},{sr}),IF({c("src")}=2,INDEX({jq},{sr}),IF({c("src")}=3,INDEX({xq},{sr}),0)))'
        oa0 = f'IF({c("fs")}=1,0,{pv("oa")})'
        od0 = f'IF({c("fs")}=1,0,{pv("od")})'
        f['ma'] = f'=IF({c("src")}=2,MIN({c("qty")},{oa0}),0)'
        f['md'] = f'=IF({c("src")}=3,MIN({c("qty")},{od0}),0)'
        f['oa'] = f'=IF({c("slot")}=0,0,{oa0}+IF({c("src")}=1,{c("qty")},0)-{c("ma")})'
        f['od'] = f'=IF({c("slot")}=0,0,{od0}+IF({c("src")}=1,{c("qty")},0)-{c("md")})'
        f['cma'] = f'=IF({c("slot")}=0,0,IF({c("fs")}=1,0,{pv("cma")})+{c("ma")})'
        f['cmd'] = f'=IF({c("slot")}=0,0,IF({c("fs")}=1,0,{pv("cmd")})+{c("md")})'
        f['ak'] = f'=IF({c("slot")}=0,0,IF({c("fs")}=1,0,{pv("ak")})+IF({c("src")}=1,{c("qty")},0))'
        f['ga'] = f'=IF({c("slot")}=0,{BIG},{c("g")}*{GSCALE}+{c("cma")})'
        f['gd'] = f'=IF({c("slot")}=0,{BIG},{c("g")}*{GSCALE}+{c("cmd")})'
        for k, v in f.items():
            ws[f'{HLc[k]}{x}'] = v
    for k in HL_COLS:
        hxl(k)


# ===================================================================================== 对账底稿
def build_dz(wb):
    ws = wb[DZM]
    ws['A1'] = '对账底稿：供应商对账单要列的进货（上面）和付款（下面），键＝日期×1E5＋第几行（付款再＋50000：同一天先进货再付款）'
    head(ws, 4, 'A', 'key', helper=True)
    rr = DZ0
    for i in range(1, N_JH + 1):
        er = R0 + i - 1
        c = lambda k: f"'{JHM}'!{JHMc[k]}{er}"
        ws[f'A{rr}'] = f'=IF(AND({c("sm")}=1,{c("du")}>=对账_起,{c("du")}<=对账_止),{c("du")}*{KEY_S}+{i},"")'
        rr += 1
    for j in range(1, N_FK + 1):
        er = R0 + j - 1
        c = lambda k: f"'{SFM}'!{FKMc[k]}{er}"
        ws[f'A{rr}'] = f'=IF(AND({c("sm")}=1,{c("du")}>=对账_起,{c("du")}<=对账_止),{c("du")}*{KEY_S}+50000+{j},"")'
        rr += 1
    nm('dz_key', loc(DZM, 'A', DZ0, DZ1))


def build_ledgers(wb, r):
    build_mirrors(wb, r)
    calc_mirrors(wb)
    build_dy(wb)
    build_ls(wb)
    build_hx(wb)
    build_hl(wb)
    build_dz(wb)
    for s in HIDDEN:
        wb[s].sheet_state = 'hidden'
