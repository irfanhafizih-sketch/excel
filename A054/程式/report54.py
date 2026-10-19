"""Build A054-2_报表本.xlsx sheets (ext=True: '[1]Sheet' links to the entry book; ext=False: local refs for testing)."""
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout54 import *

HOME, PL, CMP, MCMP, BS, ZJR, WLR, WZR, CUR, AUR, RYR, CBR, CX, SM = (
    '首页', '利润表', '三家对比', '矿区对比', '资产负债表', '资金', '往来', '物资', '铜精矿', '黄金', '人员成本', '成本计算',
    '流水查询', '使用说明')
DG, DWG, ADG, KDG = '底稿', '单位底稿', '资产底稿', '存货底稿'
REPORT_SHEETS = [HOME, PL, CMP, MCMP, BS, ZJR, WLR, WZR, CUR, AUR, RYR, CBR, CX, SM, DG, DWG, ADG, KDG]
HIDDEN = [DG, DWG, ADG, KDG]
NSLOT = 4                                   # company columns (三家公司＋预留一家)
SPECIAL = [CAT_GOLD, CAT_CU, CAT_MSALE, CAT_COGS, CAT_FX, CAT_CNTEST, CAT_DISPOSAL, CAT_STOCKDIFF, CAT_UNSOLD]   # codes 1..9
PL_SLOTS = [('收入', 10), ('井下采矿', 14), ('选厂选矿', 14), ('人员生活', 11), ('管理费用', 16), ('出口销售', 11),
            ('物资销售成本', 2), ('财务费用', 6), ('税费', 5), ('其他支出', 8), ('未售产品调整', 1)]
N_CAT = LB1 - R0 + 1
N_PICK = PICK1 - R0 + 1
N_GD = GD1 - R0 + 1
N_ACC = ACC1 - B0 + 1
N_MINE = MINE1 - B0 + 1
N_TP = TP1 - R0 + 1
N_HJ = HJ1 - R0 + 1
ROWS = {}
NAMES = {}                                  # short defined names for long ranges (filled while building)
TYPE_FLOW = ['费用', '收入', '收货款', '付货款', '物资入库', '资产', '发工资', '往来', '借入款', '归还借款', '股东投入', '利润分配', '内部转账']


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def arr(items):
    return '{' + ','.join(f'"{x}"' for x in items) + '}'


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each one gets a short defined name (zj_tzs, wz_amount, …) so the formulas stay small."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def wz(self, k): return self.n('wz', WZ, WZc, k, R0, WZ1)
    def hj(self, k): return self.n('hj', HJ, HJc, k, R0, HJ1)
    def tp(self, k): return self.n('tp', TP, TPc, k, R0, TP1)
    def th(self, k): return self.n('th', TH, THc, k, R0, TH1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, R0, GZ1)
    def gd(self, k): return self.n('gd', GD, GDc, k, R0, GD1)
    def tz(self, k): return self.n('tz', TZ, TZc, k, R0, TZ1)
    def pd(self, k): return self.n('pd', PD, PDc, k, R0, PD1)
    def qc(self, k): return self.n('qc', QC, QCc, k, Q0, Q1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, B0, ACC1)
    def mine(self, k): return self.n('mine', JC, MINEc, k, B0, MINE1)
    def kw(self, k): return self.n('kw', JC, KWc, k, B0, KW1)
    def lb(self, k): return self.n('lb', LB, LBc, k, R0, LB1)
    def wl(self, k): return self.n('wl', WL, WLc, k, R0, WL1)
    def pick(self): return nm('wl_pick', self.c(WL, WLc['pick'], R0, PICK1))
    def co_list(self): return nm('co_list', self.c(JC, COc['name'], B0, CO1))
    def hl_tab(self): return nm('hl_tab', f"{self.X(HL)}$B${H0}:${L(1 + len(CURS))}${H1}")
    def hl_ym(self): return nm('hl_ym', self.c(HL, HLc['ym'], H0, H1))


def crit(rng, per):
    if per == 'm':
        return f',{rng},本月'
    if per == 'ytd':
        return f',{rng},c_ge,{rng},c_le'
    if per == 'cum':
        return f',{rng},c_le'
    if per == 'lt':
        return f',{rng},c_lt'
    raise ValueError(per)


PERS = ['m', 'ytd', 'cum']


def rate_expr(r, ym, cur):
    return f'IF({cur}="TZS",1,IFERROR(INDEX({r.hl_tab()},MATCH({ym},{r.hl_ym()},0),MATCH({cur},{arr(CURS)},0)),0))'


def qc_item(r, co, item, party=None):
    p = f',{r.qc("party")},{party}' if party else ''
    return f'SUMIFS({r.qc("amt")},{r.qc("co")},{co},{r.qc("item")},"{item}"{p})'


# ===================================================================================== 资产底稿 (fixed assets × selected month)
AD0 = 5
AD1 = AD0 + N_GD - 1
ADc = dict(name='A', co='B', mine='C', cat='D', cost='E', mdep='F', start='G', end='H', disp='I', acc0='J', post='K', buy='L',
           src='M', dep_m='N', dep_ytd='O', dep_cum='P', nbv='Q', disp_amt='R', dispym='S', nbv0='T', post_buy='U', post_cip='V',
           sec='W', owned='X')
NO_DISP = 9999 * 12 + 12
DEP = {'m': 'dep_m', 'ytd': 'dep_ytd', 'cum': 'dep_cum'}


def ad(k):
    return nm(f'ad_{k}', loc(ADG, ADc[k], AD0, AD1))


def seq(x):
    return f'(INT({x}/100)*12+MOD({x},100))'


def _adg(ws, r):
    title(ws, f'{CO} 资产底稿：每件固定资产到首页月份的折旧、净值（隐藏的计算表，别改）', 'X')
    keys = list(ADc)
    labels = ['资产', '公司', '矿区', '折旧归类', '原值', '月折旧', '起提序', '提完序', '处置序', '开账前已提', '开账后买', '购入序', '来源',
              '本月折旧', '本年折旧', '开账以来折旧', '月末净值', '处置损失', '处置年月', '开账时净值', '开账后买(购买)', '在建工程转入', '归属',
              '月末原值']
    for k, t in zip(keys, labels):
        head(ws, 4, ADc[k], t)
    gd = r.gd
    for i in range(1, N_GD + 1):
        row = AD0 + i - 1
        x = {k: f'{v}{row}' for k, v in ADc.items()}
        ix = lambda k: f'INDEX({gd(k)},{i})'
        E = x['cost']
        auto(ws, row, ADc['name'], f'=IFERROR({ix("name")}&"","")')
        auto(ws, row, ADc['co'], f'=IF({x["name"]}="","",{ix("co")}&"")')
        auto(ws, row, ADc['mine'], f'=IF({x["name"]}="","",{ix("mine_u")}&"")')
        auto(ws, row, ADc['cat'], f'=IF({x["name"]}="","",{ix("cat")}&"")')
        auto(ws, row, ADc['cost'], f'=IF(OR({x["name"]}="",COUNTIF({r.co_list()},{x["co"]})=0,NOT(ISNUMBER({ix("buy")}))),0,N({ix("cost")}))', MONEY)
        auto(ws, row, ADc['mdep'], f'=IF({E}=0,0,N({ix("mdep")}))', MONEY)
        auto(ws, row, ADc['start'], f'=IF({E}=0,0,{seq(ix("start"))})', INT)
        auto(ws, row, ADc['end'], f'=IF({E}=0,0,{seq(ix("end"))})', INT)
        auto(ws, row, ADc['disp'], f'=IF({E}=0,0,{seq(ix("dispym"))})', INT)
        auto(ws, row, ADc['post'], f'=IF({E}=0,0,N({ix("post")}))', INT)
        auto(ws, row, ADc['acc0'], f'=IF(OR({E}=0,{x["post"]}=1),0,N({ix("acc0u")}))', MONEY)
        auto(ws, row, ADc['buy'], f'=IF({E}=0,0,{seq(ix("buyym"))})', INT)
        auto(ws, row, ADc['src'], f'=IF({E}=0,"",{ix("src")}&"")')
        F, G, H, I = x['mdep'], x['start'], x['end'], x['disp']
        auto(ws, row, ADc['dep_m'], f'=IF({E}=0,0,IF(AND(月末序>=MAX(开账序,{G}),月末序<=MIN({H},{I})),{F},0))', MONEY)
        auto(ws, row, ADc['dep_ytd'], f'=IF({E}=0,0,{F}*MAX(0,MIN(月末序,{H},{I})-MAX(开账序,{G},年初序)+1))', MONEY)
        auto(ws, row, ADc['dep_cum'], f'=IF({E}=0,0,{F}*MAX(0,MIN(月末序,{H},{I})-MAX(开账序,{G})+1))', MONEY)
        auto(ws, row, ADc['nbv'], f'=IF(AND({E}<>0,{x["buy"]}<=月末序,{I}>月末序),{E}-{x["acc0"]}-{x["dep_cum"]},0)', MONEY)
        auto(ws, row, ADc['disp_amt'], f'=IF(AND({E}<>0,{I}>=开账序,{I}<{NO_DISP}),{E}-{x["acc0"]}-{F}*MAX(0,MIN({I},{H})-MAX(开账序,{G})+1),0)', MONEY)
        auto(ws, row, ADc['dispym'], f'=IF({E}=0,0,N({ix("dispym")}))', INT)
        auto(ws, row, ADc['nbv0'], f'=IF(AND({E}<>0,{x["post"]}=0,{I}>=开账序),{E}-{x["acc0"]},0)', MONEY)
        auto(ws, row, ADc['post_buy'], f'=IF(AND({E}<>0,{x["post"]}=1,{x["src"]}<>"在建工程转入",{x["buy"]}<=月末序),{E},0)', MONEY)
        auto(ws, row, ADc['post_cip'], f'=IF(AND({E}<>0,{x["post"]}=1,{x["src"]}="在建工程转入",{x["buy"]}<=月末序),{E},0)', MONEY)
        auto(ws, row, ADc['sec'], f'=IF({x["cat"]}="","",IFERROR(INDEX({r.lb("sec_u")},MATCH({x["cat"]},{r.lb("name")},0))&"",""))')
        auto(ws, row, ADc['owned'], f'=IF(AND({E}<>0,{x["buy"]}<=月末序,{I}>月末序),{E},0)', MONEY)


# ===================================================================================== 存货底稿 (stock and unsold products per company)
K0 = 5
KDc = dict(name='A', open_stock='B', open_unsold='C', L_t='D', cd_t='E', L_pm='F', cd_pm='G', L_py='H', cd_py='I', U_t='J', U_pm='K',
           U_py='L', mov_t='M', stock_t='N', sd_m='O', sd_ytd='P', sd_cum='Q', ud_m='R', ud_ytd='S', ud_cum='T', snap_t='U')
KD_SD = {'m': 'sd_m', 'ytd': 'sd_ytd', 'cum': 'sd_cum'}
KD_UD = {'m': 'ud_m', 'ytd': 'ud_ytd', 'cum': 'ud_cum'}


def kd_cell(k, j):
    return f"'{KDG}'!${KDc[k]}${K0 + j}"


def kd_sel(k):
    """存货底稿 value of the company chosen on 首页 (合计 row when 合计)."""
    return f"INDEX('{KDG}'!${KDc[k]}${K0}:${KDc[k]}${K0 + NSLOT},IF(选公司序=0,{NSLOT + 1},选公司序))"


def bookmov(r, co, m):
    """book change of the 物资库存 of company co up to month m (purchases in, issues out, borrowed in/out)."""
    zj, tz, wz = r.zj, r.tz, r.wz
    le = f'"<="&{m}'
    w = lambda nat, extra='': f'SUMIFS({wz("cost")},{wz("counted")},1,{wz("nature_u")},"{nat}"{extra},{wz("ym")},{le})'
    mine_co = ',' + wz('co') + ',' + co
    return (f'-SUMIFS({zj("tzs")},{zj("type")},"物资入库",{zj("cou")},{co},{zj("ym")},{le})'
            f'-SUMIFS({tz("eff")},{tz("type")},"物资入库",{tz("co")},{co},{tz("ym")},{le})'
            f'-IF({co}=发货名,{w("自用")}+{w("销售")}+{w("暂借")}-{w("归还")},0)'
            f'+{w("暂借", mine_co)}-{w("归还", mine_co)}')


def _kdg(ws, r):
    title(ws, f'{CO} 存货底稿：物资库存、未售产品（月末盘点）每家公司到首页月份（隐藏的计算表，别改）', 'U')
    keys = list(KDc)
    labels = ['公司', '期初物资库存', '期初未售产品', '本月最近盘点月', '盘点差异累计(本月)', '上月最近盘点月', '盘点差异累计(上月)',
              '上年末最近盘点月', '盘点差异累计(上年末)', '未售产品(本月末)', '未售产品(上月末)', '未售产品(上年末)', '账面变动(到本月)',
              '物资库存(本月末)', '盘点差异(本月)', '盘点差异(本年)', '盘点差异(开账以来)', '未售变动(本月)', '未售变动(本年)',
              '未售变动(开账以来)', '最近盘点金额']
    for k, t in zip(keys, labels):
        head(ws, 4, KDc[k], t)
    pd = r.pd
    for j in range(NSLOT):
        row = K0 + j
        x = {k: f'{v}{row}' for k, v in KDc.items()}
        A = x['name']
        auto(ws, row, 'A', f'=公司{j + 1}')
        auto(ws, row, KDc['open_stock'], f'=IF({A}="",0,{qc_item(r, A, "物资库存")})', MONEY)
        auto(ws, row, KDc['open_unsold'], f'=IF({A}="",0,{qc_item(r, A, "未售产品")})', MONEY)
        last = lambda pt, item_cond: f'SUMPRODUCT(MAX(({pd("co")}={A})*({item_cond})*({pd("ym")}<={pt})*{pd("ym")}))'
        for Lk, ck, pt in (('L_t', 'cd_t', '本月'), ('L_pm', 'cd_pm', '上月'), ('L_py', 'cd_py', '上年末')):
            auto(ws, row, KDc[Lk], f'=IF({A}="",0,{last(pt, pd("item") + "=" + chr(34) + PD_STOCK + chr(34))})', INT)
            Lc = x[Lk]
            auto(ws, row, KDc[ck], f'=IF({Lc}=0,0,{x["open_stock"]}+{bookmov(r, A, Lc)}'
                                   f'-SUMIFS({pd("amt")},{pd("co")},{A},{pd("item")},"{PD_STOCK}",{pd("ym")},{Lc}))', MONEY)
        for Uk, pt in (('U_t', '本月'), ('U_pm', '上月'), ('U_py', '上年末')):
            items = '+'.join(f'SUMIFS({pd("amt")},{pd("co")},{A},{pd("item")},"{it}",{pd("ym")},{last(pt, pd("item") + "=" + chr(34) + it + chr(34))})'
                             for it in PD_PRODUCTS)
            any_ = last(pt, f'({pd("item")}<>"{PD_STOCK}")')
            auto(ws, row, KDc[Uk], f'=IF({A}="",0,IF({any_}=0,{x["open_unsold"]},{items}))', MONEY)
        auto(ws, row, KDc['mov_t'], f'=IF({A}="",0,{bookmov(r, A, "本月")})', MONEY)
        auto(ws, row, KDc['stock_t'], f'={x["open_stock"]}+{x["mov_t"]}-{x["cd_t"]}', MONEY)
        auto(ws, row, KDc['sd_m'], f'={x["cd_t"]}-{x["cd_pm"]}', MONEY)
        auto(ws, row, KDc['sd_ytd'], f'={x["cd_t"]}-{x["cd_py"]}', MONEY)
        auto(ws, row, KDc['sd_cum'], f'={x["cd_t"]}', MONEY)
        auto(ws, row, KDc['ud_m'], f'=-({x["U_t"]}-{x["U_pm"]})', MONEY)
        auto(ws, row, KDc['ud_ytd'], f'=-({x["U_t"]}-{x["U_py"]})', MONEY)
        auto(ws, row, KDc['ud_cum'], f'=-({x["U_t"]}-{x["open_unsold"]})', MONEY)
        auto(ws, row, KDc['snap_t'], f'=IF({x["L_t"]}=0,"",SUMIFS({pd("amt")},{pd("co")},{A},{pd("item")},"{PD_STOCK}",{pd("ym")},{x["L_t"]}))', MONEY)
    row = K0 + NSLOT
    total(ws, row, 'A', '合计')
    for k in keys[1:]:
        if k.startswith('L_') or k == 'snap_t':
            continue
        c = KDc[k]
        total(ws, row, c, f'=SUM({c}{K0}:{c}{row - 1})', MONEY)


# ===================================================================================== 底稿 (category × company × period)
DG0 = 5
DG1 = DG0 + N_CAT - 1
DGc = dict(name='A', type='B', sec='C', who='D', key='E', code='F', wkey='G', wgrp='H')
SEL = NSLOT + 1                             # 底稿 slot index of "the company chosen on 首页"


def dg_col(j, p):
    """column letter in 底稿 of company slot j (0..NSLOT-1; NSLOT = 合计; SEL = 首页选的) and period p (0 本月, 1 本年, 2 开账以来)."""
    return L(9 + j * 3 + p)


def dg_rng(j, p):
    return nm(f'dg_{dg_col(j, p)}', loc(DG, dg_col(j, p), DG0, DG1))


def dg(k):
    return nm(f'dg_{k}', loc(DG, DGc[k], DG0, DG1))


def dg_profit(j, p):
    return f'(SUMIFS({dg_rng(j, p)},{dg("type")},"收入")-SUMIFS({dg_rng(j, p)},{dg("type")},"费用"))'


def plcat(r, cat, code, co, per, mi=None, mine_ok='1', kd=None):
    """natural amount (收入、费用都是正数) of category `cat` for company criterion `co` ("?*" = all) in period `per`.
    mi = 矿区 criterion (None = 不分矿区); mine_ok = 1 when company-level items (物资销售、盘点、未售产品) count; kd = (盘点差异, 未售变动)."""
    zj, tz, wz, gz, hj, tp = r.zj, r.tz, r.wz, r.gz, r.hj, r.tp
    M = (lambda rng: f',{rng},{mi}') if mi else (lambda rng: '')
    t = [f'SUMIFS({zj("pl")},{zj("cou")},{co},{zj("cat")},{cat}{M(zj("mineu"))}{crit(zj("rym"), per)})',
         f'SUMIFS({tz("pl")},{tz("co")},{co},{tz("cat")},{cat}{M(tz("mine_u"))}{crit(tz("rym"), per)})',
         f'SUMIFS({wz("use_amt")},{wz("co")},{co},{wz("cat_u")},{cat}{M(wz("mine"))}{crit(wz("ym"), per)})',
         f'SUMIFS({gz("tzs")},{gz("co")},{co},{gz("cat")},{cat}{M(gz("mine_u"))}{crit(gz("ym"), per)})',
         f'SUMIFS({ad(DEP[per])},{ad("co")},{co},{ad("cat")},{cat}{M(ad("mine"))})']
    issuer = f'AND({mine_ok}=1,OR({co}="?*",{co}=发货名))'
    sales = lambda k: f'SUMIFS({wz(k)},{wz("counted")},1,{wz("nature_u")},"销售"{crit(wz("ym"), per)})'
    sp = [f'SUMIFS({hj("tzs")},{hj("co")},{co}{M(hj("mine_u"))}{crit(hj("ym"), per)})',
          f'SUMIFS({tp("rev_t")},{tp("co")},{co}{M(tp("mine_u"))}{crit(tp("sym"), per)})',
          f'IF({issuer},{sales("amount")},0)',
          f'IF({issuer},{sales("cost")},0)',
          f'-SUMIFS({zj("tzs")},{zj("type")},"内部转账",{zj("cou")},{co}{M(zj("mineu"))}{crit(zj("ym"), per)})'
          f'+SUMIFS({tp("resid")},{tp("co")},{co}{M(tp("mine_u"))}{crit(tp("dym"), per)})'
          f'+SUMIFS({hj("resid")},{hj("co")},{co}{M(hj("mine_u"))}{crit(hj("cym"), per)})',
          f'SUMIFS({tp("fee_t")},{tp("co")},{co}{M(tp("mine_u"))}{crit(tp("sym"), per)})',
          f'SUMIFS({ad("disp_amt")},{ad("co")},{co}{M(ad("mine"))}{crit(ad("dispym"), per)})',
          f'IF({mine_ok}=1,{kd[0]},0)',
          f'IF({mine_ok}=1,{kd[1]},0)']
    return '+'.join(t) + f'+IF({code}=0,0,CHOOSE({code},{",".join(sp)}))'


def _dg(ws, r):
    last = dg_col(SEL, 2)
    title(ws, f'{CO} 底稿：每个收支类别 × 公司（本月、本年累计、开账以来）', last)
    note(ws, '隐藏的计算表：利润表、三家对比、资产负债表、首页都从这里取数。别改。', last, height=20)
    heads(ws, 3, 'A', ['收支类别', '类型', '利润表归属', '人员', '键', '自动码', '人员键', '人员组'])
    for j in range(SEL + 1):
        for p, t in enumerate(['本月', '本年累计', '开账以来']):
            head(ws, 3, dg_col(j, p), t)
            helper(ws, 4, dg_col(j, p), f'=公司{j + 1}' if j < NSLOT else '合计' if j == NSLOT else '首页选的')
    lb = r.lb
    for i in range(N_CAT):
        row = DG0 + i
        A, B, C = f'$A{row}', f'$B{row}', f'$C{row}'
        auto(ws, row, 'A', f'=IFERROR(INDEX({lb("name")},{i + 1})&"","")')
        auto(ws, row, 'B', f'=IF({A}="","",INDEX({lb("type")},{i + 1})&"")')
        auto(ws, row, 'C', f'=IF({A}="","",INDEX({lb("sec_u")},{i + 1})&"")')
        auto(ws, row, 'D', f'=IF({A}="","",INDEX({lb("who")},{i + 1})&"")')
        auto(ws, row, 'E', f'=IF({C}="","",{C}&"#"&COUNTIF($C${DG0}:{C},{C}))')
        auto(ws, row, 'F', f'=IF({A}="",0,IFERROR(MATCH({A},{arr(SPECIAL)},0),0))', INT)
        auto(ws, row, 'H', f'=IF({B}<>"费用","",IF(D{row}<>"",D{row},IF({C}="人员生活","共同","")))')
        auto(ws, row, 'G', f'=IF(H{row}="","",H{row}&"#"&COUNTIF($H${DG0}:H{row},H{row}))')
        for j in range(NSLOT):
            co = f'{dg_col(j, 0)}$4'
            for p, per in enumerate(PERS):
                kd = (kd_cell(KD_SD[per], j), kd_cell(KD_UD[per], j))
                auto(ws, row, dg_col(j, p), f'=IF(OR({A}="",{co}="",AND({B}<>"收入",{B}<>"费用")),0,{plcat(r, A, f"$F{row}", co, per, kd=kd)})', MONEY)
        for p in range(3):
            auto(ws, row, dg_col(NSLOT, p), '=' + '+'.join(f'{dg_col(j, p)}{row}' for j in range(NSLOT)), MONEY)
            auto(ws, row, dg_col(SEL, p), f'=IF(选公司序=0,{dg_col(NSLOT, p)}{row},CHOOSE(选公司序,{",".join(dg_col(j, p) + str(row) for j in range(NSLOT))}))', MONEY)
    ws.freeze_panes = 'I5'


# ===================================================================================== 单位底稿 (party × company)
W0 = 5
W1 = W0 + N_PICK - 1
DWc = dict(name='A', kind='B', ar_sel='O', ap_sel='P', wl_sel='Q', loan='R', equity='S', dist='T', daifu='U', cash_m='V', seq='W',
           shseq='X', gseq='Y')


def dw_slot(kind, j):
    return L(3 + j * 3 + {'ar': 0, 'ap': 1, 'wl': 2}[kind])


def dw(k):
    return nm(f'dw_{k}', loc(DWG, DWc[k], W0, W1))


def dw_s(kind, j):
    return nm(f'dw_{kind}{j + 1}', loc(DWG, dw_slot(kind, j), W0, W1))


def ar_expr(r, co, p=None):
    """应收货款 balance at the end of the 首页 month: positive = the party owes co, negative = 预收."""
    zj, tz, wz, hj, tp = r.zj, r.tz, r.wz, r.hj, r.tp
    P = (lambda rng: f',{rng},{p}') if p else (lambda rng: '')
    le = 'c_le'
    return (f'{qc_item(r, co, "应收货款", p)}'
            f'+SUMIFS({hj("tzs")},{hj("co")},{co}{P(hj("cust"))},{hj("ym")},{le})-SUMIFS({hj("resid")},{hj("co")},{co}{P(hj("cust"))},{hj("cym")},{le})'
            f'+SUMIFS({tp("rev_t")},{tp("co")},{co}{P(tp("cust"))},{tp("sym")},{le})-SUMIFS({tp("fee_t")},{tp("co")},{co}{P(tp("cust"))},{tp("sym")},{le})'
            f'-SUMIFS({tp("resid")},{tp("co")},{co}{P(tp("cust"))},{tp("dym")},{le})'
            f'+IF({co}=发货名,SUMIFS({wz("amount")},{wz("counted")},1,{wz("nature_u")},"销售"{P(wz("co"))},{wz("ym")},{le}),0)'
            f'+SUMIFS({tz("eff")},{tz("kind")},"客户挂账",{tz("co")},{co}{P(tz("party"))},{tz("ym")},{le})'
            f'-SUMIFS({zj("tzs")},{zj("type")},"收货款",{zj("cou")},{co}{P(zj("party"))},{zj("ym")},{le})')


def ap_expr(r, co, p=None):
    """应付货款 balance: positive = co owes the party, negative = 预付."""
    zj, tz, wz = r.zj, r.tz, r.wz
    P = (lambda rng: f',{rng},{p}') if p else (lambda rng: '')
    le = 'c_le'
    wzs = f'SUMIFS({wz("amount")},{wz("counted")},1,{wz("nature_u")},"销售",{wz("co")},{co},{wz("ym")},{le})'
    return (f'{qc_item(r, co, "应付货款", p)}'
            + (f'+IF({p}=发货名,{wzs},0)' if p else f'+{wzs}') +
            f'-SUMIFS({tz("eff")},{tz("kind")},"供应商挂账",{tz("co")},{co}{P(tz("party"))},{tz("ym")},{le})'
            f'+SUMIFS({zj("tzs")},{zj("type")},"付货款",{zj("cou")},{co}{P(zj("party"))},{zj("ym")},{le})')


def wl_expr(r, co, p=None):
    """其他往来 balance: positive = the party owes co (其他应收), negative = co owes the party (其他应付)."""
    zj, tz, wz = r.zj, r.tz, r.wz
    P = (lambda rng: f',{rng},{p}') if p else (lambda rng: '')
    le = 'c_le'
    w = lambda nat, who: f'SUMIFS({wz("cost")},{wz("counted")},1,{wz("nature_u")},"{nat}"{who},{wz("ym")},{le})'
    by_co, by_p = ',' + wz('co') + ',' + co, (',' + wz('co') + ',' + p) if p else ''
    if p:
        trip = (f'+SUMIFS({zj("wamt")},{zj("debtor")},{p},{zj("creditor")},{co},{zj("ym")},{le})'
                f'-SUMIFS({zj("wamt")},{zj("debtor")},{co},{zj("creditor")},{p},{zj("ym")},{le})')
        lend = (f'+IF({co}=发货名,{w("暂借", by_p)}-{w("归还", by_p)},0)'
                f'-IF({p}=发货名,{w("暂借", by_co)}-{w("归还", by_co)},0)')
    else:
        trip = (f'+SUMIFS({zj("wamt")},{zj("creditor")},{co},{zj("ym")},{le})'
                f'-SUMIFS({zj("wamt")},{zj("debtor")},{co},{zj("ym")},{le})')
        lend = (f'+IF({co}=发货名,{w("暂借", "")}-{w("归还", "")},0)'
                f'-({w("暂借", by_co)}-{w("归还", by_co)})')
    return (f'{qc_item(r, co, "其他应收", p)}-{qc_item(r, co, "其他应付", p)}'
            f'-SUMIFS({zj("tzs")},{zj("type")},"往来",{zj("cou")},{co}{P(zj("party"))},{zj("ym")},{le})'
            f'+SUMIFS({tz("eff")},{tz("kind")},"个人报销/代付",{tz("co")},{co}{P(tz("party"))},{tz("ym")},{le})'
            + trip + lend)


def _dwg(ws, r):
    title(ws, f'{CO} 单位底稿：每个往来单位跟每家公司的余额（到首页月份月底；隐藏的计算表，别改）', 'Y')
    head(ws, 3, 'A', '往来单位'); head(ws, 3, 'B', '类型')
    for j in range(NSLOT):
        for kind, t in (('ar', '应收'), ('ap', '应付'), ('wl', '其他往来')):
            c = dw_slot(kind, j)
            head(ws, 3, c, f'{t}·公司{j + 1}')
            helper(ws, 4, c, f'=公司{j + 1}')
    for k, t in (('ar_sel', '应收(选的)'), ('ap_sel', '应付(选的)'), ('wl_sel', '其他往来(选的)'), ('loan', '借款余额'), ('equity', '股东投入'),
                 ('dist', '已分红'), ('daifu', '代付报销累计'), ('cash_m', '本月收付净额'), ('seq', '有余额序号'), ('shseq', '股东序号'),
                 ('gseq', '黄金客户序号')):
        head(ws, 3, DWc[k], t)
    zj, tz, hj = r.zj, r.tz, r.hj
    co = '公司条件'
    for i in range(N_PICK):
        row = W0 + i
        p = f'$A{row}'
        auto(ws, row, 'A', f'=IFERROR(INDEX({r.pick()},{i + 1})&"","")')
        auto(ws, row, 'B', f'=IF({p}="","",IF(COUNTIF({r.co_list()},{p})>0,"公司",IFERROR(INDEX({r.wl("kind")},MATCH({p},{r.wl("name")},0))&"","")))')
        for j in range(NSLOT):
            cj = f'{dw_slot("ar", j)}$4'
            for kind, fn in (('ar', ar_expr), ('ap', ap_expr), ('wl', wl_expr)):
                auto(ws, row, dw_slot(kind, j), f'=IF(OR({p}="",{cj}="",{p}={cj}),0,{fn(r, cj, p)})', MONEY)
        for k, kind in (('ar_sel', 'ar'), ('ap_sel', 'ap'), ('wl_sel', 'wl')):
            cols = [f'{dw_slot(kind, j)}{row}' for j in range(NSLOT)]
            auto(ws, row, DWc[k], f'=IF(选公司序=0,{"+".join(cols)},CHOOSE(选公司序,{",".join(cols)}))', MONEY)
        le = 'c_le'
        auto(ws, row, DWc['loan'], f'=IF({p}="",0,{qc_item(r, co, "借入款", p)}+SUMIFS({zj("tzs")},{zj("type")},"借入款",{zj("cou")},{co},{zj("party")},{p},{zj("ym")},{le})'
                                   f'+SUMIFS({zj("tzs")},{zj("type")},"归还借款",{zj("cou")},{co},{zj("party")},{p},{zj("ym")},{le}))', MONEY)
        auto(ws, row, DWc['equity'], f'=IF({p}="",0,{qc_item(r, co, "股东投入", p)}+SUMIFS({zj("tzs")},{zj("type")},"股东投入",{zj("cou")},{co},{zj("party")},{p},{zj("ym")},{le}))', MONEY)
        auto(ws, row, DWc['dist'], f'=IF({p}="",0,-SUMIFS({zj("tzs")},{zj("type")},"利润分配",{zj("cou")},{co},{zj("party")},{p},{zj("ym")},{le}))', MONEY)
        auto(ws, row, DWc['daifu'], f'=IF({p}="",0,-SUMIFS({tz("eff")},{tz("kind")},"个人报销/代付",{tz("co")},{co},{tz("party")},{p},{tz("ym")},{le}))', MONEY)
        auto(ws, row, DWc['cash_m'], f'=IF({p}="",0,SUMIFS({zj("tzs")},{zj("cou")},{co},{zj("party")},{p},{zj("ym")},本月))', MONEY)
        x = {k: f'{DWc[k]}{row}' for k in DWc}
        nz = ','.join(f'ABS({x[k]})>=0.005' for k in ('ar_sel', 'ap_sel', 'wl_sel', 'loan', 'equity', 'cash_m'))
        auto(ws, row, DWc['seq'], f'=IF({p}="","",IF(OR({nz}),MAX(${DWc["seq"]}$4:{DWc["seq"]}{row - 1})+1,""))', INT)
        nz2 = ','.join(f'ABS({x[k]})>=0.005' for k in ('wl_sel', 'loan', 'equity', 'dist', 'daifu'))
        auto(ws, row, DWc['shseq'], f'=IF(B{row}<>"股东","",IF(OR({nz2}),MAX(${DWc["shseq"]}$4:{DWc["shseq"]}{row - 1})+1,""))', INT)
        auto(ws, row, DWc['gseq'], f'=IF({p}="","",IF(COUNTIFS({hj("cust")},{p},{hj("co")},{co})>0,MAX(${DWc["gseq"]}$4:{DWc["gseq"]}{row - 1})+1,""))', INT)
    ws.freeze_panes = 'C5'


# ===================================================================================== section totals (矿区对比, 首页)
def secof(name):
    return f'IFERROR(INDEX({dg("sec")},MATCH("{name}",{dg("name")},0)),"")'


def secamt(r, sec, co, per, mi, mine_ok, kd):
    """natural amount of a whole 利润表 section (收入 or a cost section) for company co, 矿区 mi."""
    zj, tz, wz, gz, hj, tp = r.zj, r.tz, r.wz, r.gz, r.hj, r.tp
    M = lambda rng: f',{rng},{mi}'
    t = [f'SUMIFS({zj("pl")},{zj("cou")},{co},{zj("sec")},"{sec}"{M(zj("mineu"))}{crit(zj("rym"), per)})',
         f'SUMIFS({tz("pl")},{tz("co")},{co},{tz("sec")},"{sec}"{M(tz("mine_u"))}{crit(tz("rym"), per)})']
    issuer = f'AND({mine_ok}=1,OR({co}="?*",{co}=发货名))'
    sales = lambda k: f'SUMIFS({wz(k)},{wz("counted")},1,{wz("nature_u")},"销售"{crit(wz("ym"), per)})'
    if sec == SEC_INCOME:
        t += [f'SUMIFS({hj("tzs")},{hj("co")},{co}{M(hj("mine_u"))}{crit(hj("ym"), per)})',
              f'SUMIFS({tp("rev_t")},{tp("co")},{co}{M(tp("mine_u"))}{crit(tp("sym"), per)})',
              f'IF({issuer},{sales("amount")},0)']
    else:
        t += [f'SUMIFS({wz("use_amt")},{wz("co")},{co},{wz("sec")},"{sec}"{M(wz("mine"))}{crit(wz("ym"), per)})',
              f'SUMIFS({gz("tzs")},{gz("co")},{co},{gz("sec")},"{sec}"{M(gz("mine_u"))}{crit(gz("ym"), per)})',
              f'SUMIFS({ad(DEP[per])},{ad("co")},{co},{ad("sec")},"{sec}"{M(ad("mine"))})']
        fx = (f'-SUMIFS({zj("tzs")},{zj("type")},"内部转账",{zj("cou")},{co}{M(zj("mineu"))}{crit(zj("ym"), per)})'
              f'+SUMIFS({tp("resid")},{tp("co")},{co}{M(tp("mine_u"))}{crit(tp("dym"), per)})'
              f'+SUMIFS({hj("resid")},{hj("co")},{co}{M(hj("mine_u"))}{crit(hj("cym"), per)})')
        spec = [(CAT_FX, fx),
                (CAT_CNTEST, f'SUMIFS({tp("fee_t")},{tp("co")},{co}{M(tp("mine_u"))}{crit(tp("sym"), per)})'),
                (CAT_DISPOSAL, f'SUMIFS({ad("disp_amt")},{ad("co")},{co}{M(ad("mine"))}{crit(ad("dispym"), per)})'),
                (CAT_COGS, f'IF({issuer},{sales("cost")},0)'),
                (CAT_STOCKDIFF, f'IF({mine_ok}=1,{kd[0]},0)'),
                (CAT_UNSOLD, f'IF({mine_ok}=1,{kd[1]},0)')]
        t += [f'IF({secof(n)}="{sec}",{f},0)' for n, f in spec]
    return '+'.join(t)


# ===================================================================================== build
def build_report(wb, ext):
    NAMES.clear()
    ROWS.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    _home_names(wb, s[HOME], r)
    _adg(s[ADG], r)
    _kdg(s[KDG], r)
    _dg(s[DG], r)
    _dwg(s[DWG], r)
    _pl(s[PL], r)
    _cmp(s[CMP], r)
    _mcmp(s[MCMP], r)
    _bs(s[BS], r)
    _zjr(s[ZJR], r)
    _wlr(s[WLR], r)
    _wzr(s[WZR], r)
    _cbr(s[CBR], r)
    _cur(s[CUR], r)
    _aur(s[AUR], r)
    _ryr(s[RYR], r)
    _cx(s[CX], r)
    _sm(s[SM])
    _home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    for n in REPORT_SHEETS:
        if n not in HIDDEN:
            _fit_money(s[n])
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def _fit_money(ws, minw=19):
    """money columns at least `minw` wide so 9-digit amounts (亿先令) never show as ###."""
    seen = set()
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 400)):
        for c in row:
            if c.number_format == MONEY and c.column_letter not in seen:
                seen.add(c.column_letter)
                d = ws.column_dimensions[c.column_letter]
                if not d.hidden and (d.width or 8) < minw:
                    d.width = minw


# ===================================================================================== 首页 selectors and names
def _home_names(wb, ws, r):
    inp(ws, 4, 'B', '合计'); inp(ws, 4, 'D', '全部'); inp(ws, 4, 'F', 2026, INT); inp(ws, 4, 'H', 9, INT)
    h = lambda row, label, f, fmt=None: (helper(ws, row, 'Y', label), helper(ws, row, 'Z', f, fmt))
    h(2, '本月', '=选年*100+选月', INT)
    h(3, '年初', '=选年*100+1', INT)
    h(4, '月末', '=EOMONTH(DATE(选年,选月,1),0)', DATE)
    h(5, '月初', '=DATE(选年,选月,1)', DATE)
    h(6, '上月', '=YEAR(EDATE(月初,-1))*100+MONTH(EDATE(月初,-1))', INT)
    h(7, '上年末', '=(选年-1)*100+12', INT)
    h(8, '开账日', f'={r.X(QC)}${QC_DATE[0]}${QC_DATE[1:]}', DATE)
    h(9, '开账月', '=YEAR(开账日)*100+MONTH(开账日)', INT)
    h(10, '发货名', f'={r.X(QC)}${QC_ISSUER[0]}${QC_ISSUER[1:]}&""')
    h(11, '公司条件', '=IF(选公司="合计","?*",选公司)')
    h(12, '矿区条件', '=IF(选矿区="全部","?*",选矿区)')
    h(13, '矿区全', '=IF(OR(选矿区="全部",选矿区="公共"),1,0)', INT)
    for j in range(NSLOT):
        h(14 + j, f'公司{j + 1}', f'=IFERROR(INDEX({r.co_list()},{j + 1})&"","")')
    h(18, '公司数', f'=COUNTIF($Z$14:$Z${13 + NSLOT},"?*")', INT)
    h(19, '月末序', '=选年*12+选月', INT)
    h(20, '年初序', '=选年*12+1', INT)
    h(21, '开账序', '=YEAR(开账日)*12+MONTH(开账日)', INT)
    h(22, '选公司序', f'=IFERROR(MATCH(选公司,$Z$14:$Z${13 + NSLOT},0),0)', INT)
    helper(ws, 23, 'Z', '公司下拉'); helper(ws, 23, 'X', '矿区下拉')
    for k in range(1, NSLOT + 2):
        helper(ws, 23 + k, 'Z', f'=IF({k}<=公司数,INDEX($Z$14:$Z${13 + NSLOT},{k}),IF({k}=公司数+1,"合计",""))')
    helper(ws, 24, 'X', '全部'); helper(ws, 25, 'X', '公共')
    for k in range(1, N_MINE + 1):
        helper(ws, 25 + k, 'X', f'=IFERROR(INDEX({r.mine("name")},{k})&"","")')
    for row, label, f in ((2, 'c_lt', '="<"&本月'), (3, 'c_le', '="<="&本月'), (4, 'c_ge', '=">="&年初')):
        helper(ws, row, 'W', label); helper(ws, row, 'X', f)
    names = {'选公司': "'首页'!$B$4", '选矿区': "'首页'!$D$4", '选年': "'首页'!$F$4", '选月': "'首页'!$H$4"}
    for row, n_ in ((2, '本月'), (3, '年初'), (4, '月末'), (5, '月初'), (6, '上月'), (7, '上年末'), (8, '开账日'), (9, '开账月'),
                    (10, '发货名'), (11, '公司条件'), (12, '矿区条件'), (13, '矿区全'), (18, '公司数'), (19, '月末序'), (20, '年初序'),
                    (21, '开账序'), (22, '选公司序')):
        names[n_] = f"'首页'!$Z${row}"
    for j in range(NSLOT):
        names[f'公司{j + 1}'] = f"'首页'!$Z${14 + j}"
    names['L_选公司'] = "OFFSET('首页'!$Z$24,0,0,公司数+1,1)"
    names['L_选矿区'] = f"OFFSET('首页'!$X$24,0,0,2+COUNTIF('首页'!$X$26:$X${25 + N_MINE},\"?*\"),1)"
    for row, n_ in ((2, 'c_lt'), (3, 'c_le'), (4, 'c_ge')):
        names[n_] = f"'首页'!$X${row}"
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    for c in 'WXYZ':
        ws.column_dimensions[c].hidden = True


def sel_line(ws, last, row=3):
    ws.merge_cells(f'A{row}:{last}{row}')
    c = ws.cell(row, 1, '="公司："&选公司&"　　矿区："&选矿区&"　　"&选年&" 年 "&选月&" 月（在首页改）"')
    c.font, c.alignment = F_SECTION, A_VC


# ===================================================================================== 利润表
def _pl(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 利润表（详细；按首页选的公司、矿区、月份）', 'E')
    sel_line(ws, 'E')
    note(ws, '收入、成本按「收支类别」的利润表归属分段。铜精矿收入在最终结算那个月才算（85% 预付款不算收入），那一批的出口费用也等到结算那个月一起算；工资按工资月份；嘉禾仓库领用、三矿六矿从嘉禾买的物资按物资归类；'
             '折旧按固定资产表。「未售产品调整」：月底没卖掉的产品成本先转存货（看月末盘点）。矿区选「全部」才包括公司层面的项目（物资销售、盘点、未售产品）。'
             '公司选「合计」是几家直接相加（嘉禾卖给三矿六矿的物资没抵销，抵销后的看「三家对比」）。', 'E', row=2, height=56)
    widths(ws, {'A': 30, 'B': 19, 'C': 9, 'D': 19, 'E': 9, 'F': 6, 'G': 6})
    heads(ws, 5, 'A', ['项目', '本月', '占收入', '本年累计', '占收入'])
    co, mi, mok = '公司条件', '矿区条件', '矿区全'
    row = 6
    subs = {}
    first_cost = None
    ROWS['pl_lines'] = []
    for sec, n in PL_SLOTS:
        label = '一、收入' if sec == SEC_INCOME else sec
        if sec != SEC_INCOME and first_cost is None:
            first_cost = row
            section(ws, row, '二、成本费用'); row += 1
        section(ws, row, label if sec == SEC_INCOME else f'　{label}')
        row += 1
        r0 = row
        for k in range(1, n + 1):
            key = f'"{sec}#{k}"'
            plain(ws, row, 'A', f'=IFERROR(INDEX({dg("name")},MATCH({key},{dg("key")},0))&"","")')
            ws.cell(row, 1).alignment = Alignment(indent=2)
            helper(ws, row, 'F', f'=IFERROR(INDEX({dg("code")},MATCH({key},{dg("key")},0)),0)', INT)
            for c_, per in (('B', 'm'), ('D', 'ytd')):
                kd = (kd_sel(KD_SD[per]), kd_sel(KD_UD[per]))
                plain(ws, row, c_, f'=IF($A{row}="","",{plcat(r, f"$A{row}", f"$F{row}", co, per, mi, mok, kd)})', MONEY)
            if sec in COST_SECS:
                helper(ws, row, 'G', f'=IF(OR($A{row}="",N(B{row})<=0),"",B{row}+ROW()/1000000000)')
                ROWS['pl_lines'].append(row)
            row += 1
        t = '收入合计' if sec == SEC_INCOME else f'{sec}小计'
        total(ws, row, 'A', t)
        for c_ in ('B', 'D'):
            total(ws, row, c_, f'=SUM({c_}{r0}:{c_}{row - 1})', MONEY)
        subs[sec] = row
        row += 2 if sec == SEC_INCOME else 1
    inc = subs[SEC_INCOME]
    total(ws, row, 'A', '成本费用合计')
    for c_ in ('B', 'D'):
        total(ws, row, c_, '=' + '+'.join(f'{c_}{subs[s_]}' for s_ in SECTIONS), MONEY)
    cost_row = row
    row += 1
    total(ws, row, 'A', '三、利润（收入－成本费用）')
    for c_ in ('B', 'D'):
        c = total(ws, row, c_, f'={c_}{inc}-{c_}{cost_row}', MONEY)
        c.font = F_BIG
    profit_row = row
    for rr in range(6, row + 1):
        for c_, base in (('C', 'B'), ('E', 'D')):
            if ws[f'{base}{rr}'].value is not None and rr != inc:
                ws[f'{c_}{rr}'] = f'=IF(OR({base}{rr}="",N({base}${inc})=0),"",{base}{rr}/{base}${inc})'
                ws[f'{c_}{rr}'].number_format = PCT
                ws[f'{c_}{rr}'].font = F_HELPER
    row += 2
    plain(ws, row, 'A', '核对（矿区选全部时，跟底稿差额应为 0）')
    for c_, p in (('B', 0), ('D', 1)):
        auto(ws, row, c_, f'=IF(选矿区<>"全部","",ROUND({c_}{profit_row}-{dg_profit(SEL, p)},2))', MONEY)
    ROWS['pl'] = dict(inc=inc, cost=cost_row, profit=profit_row, check=row, subs=subs)
    for c_ in 'FG':
        ws.column_dimensions[c_].hidden = True
    ws.freeze_panes = 'B6'


# ===================================================================================== 三家对比
CMP_ROWS = ([('黄金销售收入', 'cat', CAT_GOLD), ('铜精矿销售收入', 'cat', CAT_CU), ('物资销售收入', 'cat', CAT_MSALE),
             ('其他收入', 'other_inc', None), ('收入合计', 'inc', None)]
            + [(s_, 'sec', s_) for s_ in SECTIONS] + [('成本费用合计', 'cost', None), ('利润', 'profit', None)])


def _cmp(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = L(2 + NSLOT + 2)
    title(ws, f'{CO} 三家公司对比（每家独立核算；合计里把嘉禾卖给三矿、六矿的物资抵销掉）', last)
    note(ws, '每家公司的数跟各自的利润表一样（矿区＝全部）。合计＝几家直接相加；「公司间抵销」：嘉禾卖给三矿、六矿的物资，嘉禾记了销售收入、三矿六矿记了成本，合起来看是自己卖给自己，'
             '要把这部分收入去掉，三矿六矿的成本换回嘉禾的进价——「合并后」才是三家公司合起来真正的收入、成本和利润（只给老板看经营，不是正式报表）。', last, height=48)
    widths(ws, {'A': 22})
    for j in range(NSLOT + 3):
        ws.column_dimensions[L(2 + j)].width = 18
    heads(ws, 4, 'A', ['项目'] + [f'=公司{j + 1}' for j in range(NSLOT)] + ['合计', '公司间抵销', '合并后'])
    wz = r.wz
    row = 5
    for per, ptitle in (('m', '="本月（"&选年&" 年 "&选月&" 月）"'), ('ytd', '="本年累计（1～"&选月&" 月）"')):
        p = PERS.index(per)
        section(ws, row, ptitle)
        row += 1
        pos = {}
        for label, kind, arg in CMP_ROWS:
            pos[kind if kind not in ('cat', 'sec') else arg] = row
            is_tot = kind in ('inc', 'cost', 'profit')
            cell = total if is_tot else plain
            cell(ws, row, 'A', label)
            for j in range(NSLOT + 1):
                rng = dg_rng(j, p)
                c_ = L(2 + j)
                if kind == 'cat':
                    f = f'SUMIFS({rng},{dg("name")},"{arg}")'
                elif kind == 'other_inc':
                    f = (f'SUMIFS({rng},{dg("type")},"收入")-SUMIFS({rng},{dg("name")},"{CAT_GOLD}")-SUMIFS({rng},{dg("name")},"{CAT_CU}")'
                         f'-SUMIFS({rng},{dg("name")},"{CAT_MSALE}")')
                elif kind == 'sec':
                    f = f'SUMIFS({rng},{dg("sec")},"{arg}",{dg("type")},"费用")'
                elif kind == 'inc':
                    f = f'SUMIFS({rng},{dg("type")},"收入")'
                elif kind == 'cost':
                    f = f'SUMIFS({rng},{dg("type")},"费用")'
                else:
                    f = dg_profit(j, p)
                v = f'=IF({c_}$4="","",{f})' if j < NSLOT else f'={f}'
                cell(ws, row, c_, v, MONEY)
            # elimination
            ec = L(2 + NSLOT + 1)
            A_ = lambda extra='': f'SUMIFS({wz("amount")},{wz("counted")},1,{wz("nature_u")},"销售"{extra}{crit(wz("ym"), per)})'
            C_ = lambda extra='': f'SUMIFS({wz("cost")},{wz("counted")},1,{wz("nature_u")},"销售"{extra}{crit(wz("ym"), per)})'
            if kind == 'cat' and arg == CAT_MSALE:
                e = f'=-{A_()}'
            elif kind == 'sec':
                bysec = ',' + wz('sec') + ',"' + arg + '"'
                e = f'=-{A_(bysec)}+{C_(bysec)}'
                if arg == CAT_COGS:
                    e += f'-{C_()}'
            elif kind in ('cat', 'other_inc'):
                e = '=0'
            else:
                e = None
            if e is not None:
                cell(ws, row, ec, e, MONEY)
            row += 1
        # totals of the elimination and merged columns
        ec, mc = L(2 + NSLOT + 1), L(2 + NSLOT + 2)
        inc_rows = [pos[k] for k in (CAT_GOLD, CAT_CU, CAT_MSALE, 'other_inc')]
        total(ws, pos['inc'], ec, '=' + '+'.join(f'{ec}{x}' for x in inc_rows), MONEY)
        total(ws, pos['cost'], ec, '=' + '+'.join(f'{ec}{pos[s_]}' for s_ in SECTIONS), MONEY)
        total(ws, pos['profit'], ec, f'={ec}{pos["inc"]}-{ec}{pos["cost"]}', MONEY)
        for rr in range(pos[CAT_GOLD], pos['profit'] + 1):
            is_tot = rr in (pos['inc'], pos['cost'], pos['profit'])
            (total if is_tot else plain)(ws, rr, mc, f'={L(2 + NSLOT)}{rr}+{ec}{rr}', MONEY)
        ROWS[f'cmp_{per}'] = pos
        row += 1
    ws.freeze_panes = 'B5'


# ===================================================================================== 矿区对比
N_MCOL = 5


def _mcmp(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = L(2 + N_MCOL + 1)
    title(ws, f'{CO} 矿区对比（首页选的公司：每个矿区的收入、成本、利润）', last)
    sel_line(ws, last)
    note(ws, '每个矿区＝流水、工资、物资、折旧里选了这个矿区的；「公共」＝没选矿区的（例如公司层面的管理费用、物资销售）。基础资料的矿区填了「公共费用分摊比例」，下面再算分摊公共以后每个矿区的利润。'
             '公司选「合计」时只看公共和合计。', last, row=2, height=44)
    widths(ws, {'A': 26})
    for j in range(N_MCOL + 2):
        ws.column_dimensions[L(2 + j)].width = 18
    head(ws, 5, 'A', '项目')
    mine = r.mine
    for k in range(1, N_MCOL + 1):
        c_ = L(1 + k)
        head(ws, 5, c_, f'=IFERROR(INDEX({mine("name")},MATCH(选公司&"#{k}",{mine("key")},0))&"","")')
    head(ws, 5, L(2 + N_MCOL), '公共'); head(ws, 5, L(3 + N_MCOL), '合计')
    row = 6
    for per, ptitle in (('m', '本月'), ('ytd', '本年累计')):
        section(ws, row, ptitle)
        row += 1
        kd = (kd_sel(KD_SD[per]), kd_sel(KD_UD[per]))
        pos = {}
        for label, sec in [('收入合计', SEC_INCOME)] + [(s_, s_) for s_ in SECTIONS]:
            pos[sec] = row
            (total if sec == SEC_INCOME else plain)(ws, row, 'A', label if sec == SEC_INCOME else f'　{label}')
            for k in range(1, N_MCOL + 3):
                c_ = L(1 + k)
                if k <= N_MCOL:
                    mi, mok = f'{c_}$5', '0'
                elif k == N_MCOL + 1:
                    mi, mok = '"公共"', '1'
                else:
                    mi, mok = '"?*"', '1'
                f = secamt(r, sec, '公司条件', per, mi, mok, kd)
                v = f'=IF({c_}$5="","",{f})' if k <= N_MCOL else f'={f}'
                (total if sec == SEC_INCOME else plain)(ws, row, c_, v, MONEY)
            row += 1
        total(ws, row, 'A', '成本费用合计')
        for k in range(1, N_MCOL + 3):
            c_ = L(1 + k)
            total(ws, row, c_, f'=IF({c_}$5="","",SUM({c_}{pos[SECTIONS[0]]}:{c_}{pos[SECTIONS[-1]]}))', MONEY)
        pos['cost'] = row
        row += 1
        total(ws, row, 'A', '利润')
        for k in range(1, N_MCOL + 3):
            c_ = L(1 + k)
            c = total(ws, row, c_, f'=IF({c_}$5="","",{c_}{pos[SEC_INCOME]}-{c_}{pos["cost"]})', MONEY)
            c.font = F_BIG
        pos['profit'] = row
        row += 1
        plain(ws, row, 'A', '分摊公共以后的利润')
        pub = f'{L(2 + N_MCOL)}{pos["profit"]}'
        for k in range(1, N_MCOL + 1):
            c_ = L(1 + k)
            ratio = f'N(IFERROR(INDEX({mine("ratio")},MATCH({c_}$5,{mine("name")},0)),0))'
            auto(ws, row, c_, f'=IF({c_}$5="","",{c_}{pos["profit"]}+{ratio}*{pub})', MONEY)
        auto(ws, row, L(2 + N_MCOL), f'={pub}*(1-SUM({L(2)}{row + 1}:{L(1 + N_MCOL)}{row + 1}))', MONEY)
        row += 1
        plain(ws, row, 'A', '公共费用分摊比例')
        for k in range(1, N_MCOL + 1):
            c_ = L(1 + k)
            auto(ws, row, c_, f'=IF({c_}$5="",0,N(IFERROR(INDEX({mine("ratio")},MATCH({c_}$5,{mine("name")},0)),0)))', '0%;-0%;""')
        row += 2
    ws.freeze_panes = 'B6'


# ===================================================================================== 资产负债表
def bs_items(r):
    zj, tz, wz, gz = r.zj, r.tz, r.wz, r.gz
    le = 'c_le'

    def dws(kind, j, sign):
        return f'SUMIF({dw_s(kind, j)},"{">" if sign > 0 else "<"}0")'

    def unmatched(kind, j, co):
        fn = {'ar': ar_expr, 'ap': ap_expr, 'wl': wl_expr}[kind]
        return f'(({fn(r, co)})-SUM({dw_s(kind, j)}))'

    def eq(co):
        a = lambda rng_t, rng_co, rng_cat, rng_ym, rng_v, neg: (
            f'{"-" if neg else "+"}SUMIFS({rng_v},{rng_t},"资产",{rng_co},{co},{rng_cat},"<>{CAT_CIP}",{rng_ym},{le})')
        paid = (a(zj('type'), zj('cou'), zj('cat'), zj('ym'), zj('tzs'), True) + a(tz('type'), tz('co'), tz('cat'), tz('ym'), tz('eff'), True)
                + a(wz('cattype'), wz('co'), wz('cat_u'), wz('ym'), wz('use_amt'), False)
                + a(gz('cattype'), gz('co'), gz('cat'), gz('ym'), gz('tzs'), False))
        return f'(SUMIFS({ad("post_buy")},{ad("co")},{co})-({paid}))'

    def deferred(co):
        def one(pl, typ, cco, ym, rym):
            return (f'SUMIFS({pl},{typ},"费用",{cco},{co},{ym},{le},{rym},">"&本月)'
                    f'-SUMIFS({pl},{typ},"收入",{cco},{co},{ym},{le},{rym},">"&本月)')
        return (one(zj('pl'), zj('type'), zj('cou'), zj('ym'), zj('rym')) + '+'
                + one(tz('pl'), tz('type'), tz('co'), tz('ym'), tz('rym')))

    def cip(co):
        return (f'{qc_item(r, co, "在建工程")}-SUMIFS({zj("tzs")},{zj("cat")},"{CAT_CIP}",{zj("type")},"资产",{zj("cou")},{co},{zj("ym")},{le})'
                f'-SUMIFS({tz("eff")},{tz("cat")},"{CAT_CIP}",{tz("type")},"资产",{tz("co")},{co},{tz("ym")},{le})'
                f'+SUMIFS({wz("use_amt")},{wz("cat_u")},"{CAT_CIP}",{wz("co")},{co},{wz("ym")},{le})'
                f'+SUMIFS({gz("tzs")},{gz("cat")},"{CAT_CIP}",{gz("co")},{co},{gz("ym")},{le})'
                f'-SUMIFS({ad("post_cip")},{ad("co")},{co})')

    def susp(co):
        return (f'-SUMIFS({zj("tzs")},{zj("cou")},{co},{zj("type")},"?",{zj("ym")},{le})'
                f'-SUMIFS({zj("tzs")},{zj("cou")},{co},{zj("type")},"",{zj("ym")},{le})')

    def zjt(typ, co):
        return f'SUMIFS({zj("tzs")},{zj("type")},"{typ}",{zj("cou")},{co},{zj("ym")},{le})+SUMIFS({tz("eff")},{tz("type")},"{typ}",{tz("co")},{co},{tz("ym")},{le})'

    def open_net(co):
        q = lambda item: qc_item(r, co, item)
        return (f'SUMIFS({r.acc("open_t")},{r.acc("owner")},{co})+{q("应收货款")}-{q("应付货款")}+{q("其他应收")}-{q("其他应付")}-{q("借入款")}'
                f'-{q("应付工资-中国员工")}-{q("应付工资-外籍员工")}+{q("物资库存")}+{q("未售产品")}+{q("在建工程")}+{q("其他资产")}-{q("其他负债")}'
                f'+SUMIFS({ad("nbv0")},{ad("co")},{co})')

    return [
        ('资产（公司有的）', None, ''),
        ('现在有多少钱（现金、银行）', lambda j, co: f'SUMIFS({r.acc("open_t")},{r.acc("owner")},{co})+SUMIFS({zj("tzs")},{zj("owner")},{co},{zj("ym")},{le})',
         '公司自己账户的账面先令（外币按记账时的汇率；按本月汇率折的看「资金」）'),
        ('别人欠我们的货款（应收）', lambda j, co: f'{dws("ar", j, 1)}+{unmatched("ar", j, co)}', '黄金、铜精矿、嘉禾卖给三矿六矿的物资等，按每个客户的余额'),
        ('其他应收（借支、押金、别的公司欠我们）', lambda j, co: f'{dws("wl", j, 1)}+{unmatched("wl", j, co)}', '员工借支、押金、公司之间、股东欠公司的'),
        ('预付给供应商的货款', lambda j, co: f'-{dws("ap", j, -1)}', '付了钱、货还没到（应付是负数的）'),
        ('预付设备款', lambda j, co: f'MAX(0,-{eq(co)})', '付了设备钱、固定资产表还没登记的'),
        ('物资库存', lambda j, co: kd_cell('stock_t', j), '期初＋采购入库－出库（月末盘点填了进销存库存就按盘点）'),
        ('没卖掉的铜精矿、黄金（按成本）', lambda j, co: kd_cell('U_t', j), '看月末盘点'),
        ('铜精矿批次待结算的费用', lambda j, co: deferred(co), '已付、等批次结算才算成本的出口费用'),
        ('在建工程', lambda j, co: cip(co), ''),
        ('设备还值多少钱（固定资产净值）', lambda j, co: f'SUMIFS({ad("nbv")},{ad("co")},{co})', '原值－累计折旧'),
        ('其他资产', lambda j, co: qc_item(r, co, '其他资产'), '期初'),
        ('待查（流水没选对收支类别的）', lambda j, co: susp(co), '不是 0 要去资金流水改问题提示'),
        ('资产合计', 'sum_a', ''),
        ('负债（我们欠别人的）', None, ''),
        ('欠供应商的货款（应付）', lambda j, co: f'{dws("ap", j, 1)}+{unmatched("ap", j, co)}', '含三矿六矿欠嘉禾的物资款'),
        ('客户预付的货款（预收，含铜精矿 85% 预付款）', lambda j, co: f'-{dws("ar", j, -1)}', '铜精矿结算以后转成收入'),
        ('还没发的工资', lambda j, co: (f'{qc_item(r, co, "应付工资-中国员工")}+{qc_item(r, co, "应付工资-外籍员工")}'
                                    f'+SUMIFS({gz("tzs")},{gz("co")},{co},{gz("ym")},{le})+{zjt("发工资", co)}'), '工资登记－已发'),
        ('其他应付（欠员工、个人、别的公司）', lambda j, co: f'-{dws("wl", j, -1)}', '个人垫付报销、公司之间、押金'),
        ('借款（股东、银行、个人借给公司的）', lambda j, co: f'{qc_item(r, co, "借入款")}+{zjt("借入款", co)}+{zjt("归还借款", co)}', ''),
        ('应付设备款', lambda j, co: f'MAX(0,{eq(co)})', '固定资产表登记了、还没付完的'),
        ('其他负债', lambda j, co: qc_item(r, co, '其他负债'), '期初'),
        ('负债合计', 'sum_l', ''),
        ('净资产（股东的）', None, ''),
        ('股东投入', lambda j, co: f'{qc_item(r, co, "股东投入")}+{zjt("股东投入", co)}', ''),
        ('开账时的累计利润', lambda j, co: f'{open_net(co)}-{qc_item(r, co, "股东投入")}', '开账那天的资产－负债－股东投入（自动倒算）'),
        ('开账以来的利润', lambda j, co: dg_profit(j, 2), '利润表累计'),
        ('已分配的利润', lambda j, co: zjt('利润分配', co), '分红（负数）'),
        ('净资产合计（公司实际有多少）', 'sum_e', ''),
        ('核对：资产－负债－净资产（应该是 0）', 'check', '不是 0：先处理录入本的红色问题提示'),
    ]


def _bs(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = L(2 + NSLOT)
    title(ws, f'{CO} 资产负债表（三家公司各自独立；到首页月份的月底）', last)
    note(ws, '每一列是一家公司自己的资产负债表（不相加）。应收、应付按每个单位的余额分：应收是负数的＝客户预付（预收），应付是负数的＝预付给供应商。'
             '开账时的累计利润＝开账那天的资产－负债－股东投入，自动倒算。最后一行核对应该是 0，不是 0 表示录入本有红色问题提示还没处理。', last, height=48)
    widths(ws, {'A': 40})
    for j in range(NSLOT):
        ws.column_dimensions[L(2 + j)].width = 19
    ws.column_dimensions[last].width = 46
    plain(ws, 3, 'A', '截至'); auto(ws, 3, 'B', '=月末', DATE)
    heads(ws, 4, 'A', ['项目'] + [f'=公司{j + 1}' for j in range(NSLOT)] + ['说明'])
    row = 5
    pos = {}
    sums = {'sum_a': [], 'sum_l': [], 'sum_e': []}
    cur = None
    for label, f, nt in bs_items(r):
        if f is None:
            section(ws, row, label)
            cur = {'资产（公司有的）': 'sum_a', '负债（我们欠别人的）': 'sum_l', '净资产（股东的）': 'sum_e'}[label]
            row += 1
            continue
        pos[label] = row
        if isinstance(f, str):
            total(ws, row, 'A', label)
            for j in range(NSLOT):
                c_ = L(2 + j)
                if f == 'check':
                    v = f'=IF({c_}$4="","",ROUND({c_}{pos["资产合计"]}-{c_}{pos["负债合计"]}-{c_}{pos["净资产合计（公司实际有多少）"]},2))'
                else:
                    v = f'=IF({c_}$4="","",' + '+'.join(f'{c_}{x}' for x in sums[f]) + ')'
                total(ws, row, c_, v, MONEY)
        else:
            plain(ws, row, 'A', label)
            sums[cur].append(row)
            for j in range(NSLOT):
                c_ = L(2 + j)
                plain(ws, row, c_, f'=IF({c_}$4="","",{f(j, f"{c_}$4")})', MONEY)
        plain(ws, row, last, nt)
        row += 1
    cf_bad(ws, f'B{pos["核对：资产－负债－净资产（应该是 0）"]}:{L(1 + NSLOT)}{pos["核对：资产－负债－净资产（应该是 0）"]}',
           f'AND(ISNUMBER(B{pos["核对：资产－负债－净资产（应该是 0）"]}),ABS(B{pos["核对：资产－负债－净资产（应该是 0）"]})>=0.01)')
    ROWS['bs'] = pos
    row += 2
    section(ws, row, '固定资产明细（月底）')
    row += 1
    heads(ws, row, 'A', ['项目'] + [f'=公司{j + 1}' for j in range(NSLOT)] + ['说明'])
    for label, f, nt in (('原值（还在用的）', lambda co: f'SUMIFS({ad("owned")},{ad("co")},{co})', '固定资产表的原值'),
                         ('累计折旧', lambda co: f'SUMIFS({ad("owned")},{ad("co")},{co})-SUMIFS({ad("nbv")},{ad("co")},{co})', '开账前已提＋开账以来提的'),
                         ('净值', lambda co: f'SUMIFS({ad("nbv")},{ad("co")},{co})', '＝上面「设备还值多少钱」'),
                         ('本月折旧', lambda co: f'SUMIFS({ad("dep_m")},{ad("co")},{co})', '算在利润表的折旧类别')):
        row += 1
        plain(ws, row, 'A', label)
        for j in range(NSLOT):
            c_ = L(2 + j)
            plain(ws, row, c_, f'=IF({c_}$4="","",{f(f"{c_}$4")})', MONEY)
        plain(ws, row, last, nt)
    ws.freeze_panes = 'B5'


def bsref(label, j):
    return f"'{BS}'!${L(2 + j)}${ROWS['bs'][label]}"


def bs_sel(label):
    """value of a 资产负债表 line for the company chosen on 首页 (sum of the companies when 合计)."""
    row = ROWS['bs'][label]
    cells = [f"N('{BS}'!${L(2 + j)}${row})" for j in range(NSLOT)]
    return f'IF(选公司序=0,{"+".join(cells)},CHOOSE(选公司序,{",".join(cells)}))'


# ===================================================================================== 资金
A0 = 7


def _zjr(ws, r):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 资金（每个账户的余额、本月收支；首页选的公司按类型、按矿区看）', 'K')
    note(ws, '上表：所有资金账户（原币）：月初余额＋本月收入－本月支出＝月末余额；「账面先令」＝按记账汇率累计的先令（资产负债表用），「按本月汇率折先令」＝月末余额×月度汇率（看现在值多少）。'
             '个人账户（所属是人）替公司收付的不算公司的钱。下表按收支类型、按矿区看首页选的公司（内部转账单独列，不算收入支出）。', 'K', height=48)
    sel_line(ws, 'K', row=3)
    widths(ws, {'A': 18, 'B': 6, 'C': 9, 'D': 15, 'E': 15, 'F': 15, 'G': 15, 'H': 16, 'I': 16, 'J': 10, 'K': 6})
    heads(ws, A0 - 1, 'A', ['账户', '币种', '所属', '月初余额(原币)', '本月收入(原币)', '本月支出(原币)', '月末余额(原币)', '月末账面先令',
                            '按本月汇率折先令', '公司/个人', '选的公司序'])
    zj, acc = r.zj, r.acc
    for i in range(N_ACC):
        row = A0 + i
        a = f'$A{row}'
        ix = lambda k: f'INDEX({acc(k)},{i + 1})'
        plain(ws, row, 'A', f'=IFERROR({ix("name")}&"","")')
        plain(ws, row, 'B', f'=IF({a}="","",{ix("cur")}&"")')
        plain(ws, row, 'C', f'=IF({a}="","",{ix("owner")}&"")')
        plain(ws, row, 'D', f'=IF({a}="","",N({ix("open")})+SUMIFS({zj("inc")},{zj("acct")},{a},{zj("ym")},c_lt)-SUMIFS({zj("out")},{zj("acct")},{a},{zj("ym")},c_lt))', MONEY)
        plain(ws, row, 'E', f'=IF({a}="","",SUMIFS({zj("inc")},{zj("acct")},{a},{zj("ym")},本月))', MONEY)
        plain(ws, row, 'F', f'=IF({a}="","",SUMIFS({zj("out")},{zj("acct")},{a},{zj("ym")},本月))', MONEY)
        total(ws, row, 'G', f'=IF({a}="","",D{row}+E{row}-F{row})', MONEY)
        plain(ws, row, 'H', f'=IF({a}="","",N({ix("open_t")})+SUMIFS({zj("tzs")},{zj("acct")},{a},{zj("ym")},c_le))', MONEY)
        plain(ws, row, 'I', f'=IF({a}="","",ROUND(G{row}*{rate_expr(r, "本月", f"B{row}")},2))', MONEY)
        plain(ws, row, 'J', f'=IF({a}="","",IF(COUNTIF({r.co_list()},C{row})>0,"公司","个人"))')
        helper(ws, row, 'K', f'=IF(AND({a}<>"",OR(C{row}=选公司,AND(选公司="合计",J{row}="公司"))),MAX($K${A0 - 1}:K{row - 1})+1,"")', INT)
    A1 = A0 + N_ACC - 1
    row = A1 + 1
    total(ws, row, 'A', '首页选的公司合计（先令）')
    total(ws, row, 'H', f'=SUMIFS(H{A0}:H{A1},K{A0}:K{A1},">0")', MONEY)
    total(ws, row, 'I', f'=SUMIFS(I{A0}:I{A1},K{A0}:K{A1},">0")', MONEY)
    ROWS['zjr_total'] = row
    ws.column_dimensions['K'].hidden = True
    # -- by type
    row += 2
    section(ws, row, '按收支类型（首页选的公司、矿区；先令）')
    row += 1
    heads(ws, row, 'A', ['类型', '', '', '本月收入', '本月支出', '本年收入', '本年支出'])
    row += 1
    t0 = row
    co, mi = '公司条件', '矿区条件'
    for typ in TYPE_FLOW + ['（类别没选对）']:
        plain(ws, row, 'A', typ)
        tcrit = f'"{typ}"' if typ != '（类别没选对）' else '"?"'
        for c_, per, sign in (('D', 'm', '>'), ('E', 'm', '<'), ('F', 'ytd', '>'), ('G', 'ytd', '<')):
            f = f'SUMIFS({zj("tzs")},{zj("type")},{tcrit},{zj("cou")},{co},{zj("mineu")},{mi},{zj("tzs")},"{sign}0"{crit(zj("ym"), per)})'
            plain(ws, row, c_, f'={"-" if sign == "<" else ""}{f}', MONEY)
        row += 1
    total(ws, row, 'A', '合计（不含内部转账）')
    for c_ in 'DEFG':
        total(ws, row, c_, f'=SUM({c_}{t0}:{c_}{row - 1})-SUMIFS({c_}{t0}:{c_}{row - 1},$A{t0}:$A{row - 1},"内部转账")', MONEY)
    ROWS['zjr_flow'] = (t0, row)
    # -- by mine
    row += 2
    section(ws, row, '资金按矿区归属（首页选的公司的账户：开账以来每个矿区收付的净额，先令；期初余额算公共）')
    row += 1
    head(ws, row, 'A', '账户')
    mine = r.mine
    for k in range(1, N_MCOL + 1):
        head(ws, row, L(1 + k), f'=IFERROR(INDEX({mine("name")},MATCH(选公司&"#{k}",{mine("key")},0))&"","")')
    head(ws, row, L(2 + N_MCOL), '公共'); head(ws, row, L(3 + N_MCOL), '合计')
    hr = row
    row += 1
    for i in range(1, 11):
        a = f'$A{row}'
        plain(ws, row, 'A', f'=IFERROR(INDEX($A${A0}:$A${A1},MATCH({i},$K${A0}:$K${A1},0))&"","")')
        for k in range(1, N_MCOL + 2):
            c_ = L(1 + k)
            m = f'{c_}${hr}'
            extra = f'+SUMIFS({acc("open_t")},{acc("name")},{a})' if k == N_MCOL + 1 else ''
            plain(ws, row, c_, f'=IF(OR({a}="",{m}=""),"",SUMIFS({zj("tzs")},{zj("acct")},{a},{zj("mineu")},{m},{zj("ym")},c_le){extra})', MONEY)
        total(ws, row, L(3 + N_MCOL), f'=IF({a}="","",SUM({L(2)}{row}:{L(2 + N_MCOL)}{row}))', MONEY)
        row += 1
    ws.freeze_panes = 'B7'


# ===================================================================================== 往来
def _wlr(ws, r):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 往来（首页选的公司：谁欠我们、我们欠谁；股东；公司之间对账）', 'I')
    sel_line(ws, 'I')
    note(ws, '金额都是到首页月份月底的余额（先令）。应收：正数＝他欠我们，负数＝他预付给我们（预收）。应付：正数＝我们欠他，负数＝我们预付给他。其他往来：正数＝他欠我们（借支、押金…），'
             '负数＝我们欠他（个人垫付、报销还没还…）。借款＝他借给公司还没还的。下面有股东明细和公司之间对账。', 'I', row=2, height=48)
    widths(ws, {'A': 20, 'B': 8, 'C': 16, 'D': 16, 'E': 16, 'F': 16, 'G': 16, 'H': 16, 'I': 6})
    heads(ws, 5, 'A', ['往来单位', '类型', '应收(+)／预收(-)', '应付(+)／预付(-)', '其他往来(+他欠/-欠他)', '借款余额(公司欠他)', '股东投入',
                       '本月收付净额(+收-付)'], height=36)
    seqr = dw('seq')
    n = 150
    for k in range(1, n + 1):
        row = 5 + k
        p = f'MATCH({k},{seqr},0)'
        plain(ws, row, 'A', f'=IFERROR(INDEX({dw("name")},{p})&"","")')
        plain(ws, row, 'B', f'=IFERROR(INDEX({dw("kind")},{p})&"","")')
        for c_, k_ in (('C', 'ar_sel'), ('D', 'ap_sel'), ('E', 'wl_sel'), ('F', 'loan'), ('G', 'equity'), ('H', 'cash_m')):
            plain(ws, row, c_, f'=IFERROR(INDEX({dw(k_)},{p}),"")', MONEY)
    row = 6 + n
    total(ws, row, 'A', '合计')
    for c_ in 'CDEFGH':
        total(ws, row, c_, f'=SUM({c_}6:{c_}{row - 1})', MONEY)
    c = ws.cell(row + 1, 1, f'=IF(MAX({seqr})>{n},"单位超过 {n} 个，只列前 {n} 个（合计是前 {n} 个的）","")')
    c.font = F_WARN
    # -- shareholders
    row += 3
    section(ws, row, '股东（首页选的公司；累计到月底）')
    row += 1
    heads(ws, row, 'A', ['股东', '', '股东投入', '借给公司(余额)', '替公司付的钱(累计)', '其他往来(+他欠/-欠他)', '已分红', '公司还欠他(借款+往来)'], height=36)
    shs = dw('shseq')
    for k in range(1, 21):
        row += 1
        p = f'MATCH({k},{shs},0)'
        plain(ws, row, 'A', f'=IFERROR(INDEX({dw("name")},{p})&"","")')
        for c_, k_ in (('C', 'equity'), ('D', 'loan'), ('E', 'daifu'), ('F', 'wl_sel'), ('G', 'dist')):
            plain(ws, row, c_, f'=IFERROR(INDEX({dw(k_)},{p}),"")', MONEY)
        plain(ws, row, 'H', f'=IF(A{row}="","",N(D{row})-N(F{row}))', MONEY)
    # -- intercompany
    row += 3
    section(ws, row, '公司之间对账（每两家公司：各自账上记的对方欠多少，两边应该一正一负、加起来是 0）')
    row += 1
    heads(ws, row, 'A', ['公司', '对方公司', '自己账上：对方欠我们', '对方账上：我们欠对方', '差额（应为 0）'], height=32)
    pr = dw('name')
    for a in range(NSLOT):
        for b in range(a + 1, NSLOT):
            row += 1
            plain(ws, row, 'A', f'=公司{a + 1}'); plain(ws, row, 'B', f'=公司{b + 1}')
            ab = lambda x, y: (f'IFERROR(INDEX({dw_s("ar", x)},MATCH(公司{y + 1},{pr},0))-INDEX({dw_s("ap", x)},MATCH(公司{y + 1},{pr},0))'
                               f'+INDEX({dw_s("wl", x)},MATCH(公司{y + 1},{pr},0)),0)')
            plain(ws, row, 'C', f'=IF(OR(A{row}="",B{row}=""),"",{ab(a, b)})', MONEY)
            plain(ws, row, 'D', f'=IF(OR(A{row}="",B{row}=""),"",-{ab(b, a)})', MONEY)
            auto(ws, row, 'E', f'=IF(OR(A{row}="",B{row}=""),"",ROUND(C{row}-D{row},2))', MONEY)
            cf_bad(ws, f'E{row}', f'AND(ISNUMBER(E{row}),ABS(E{row})>=0.01)')
    ROWS['ic_rows'] = (row - NSLOT * (NSLOT - 1) // 2 + 1, row)
    ws.freeze_panes = 'B6'


# ===================================================================================== 物资
def _wzr(ws, r):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 物资（嘉禾卖给三矿六矿、重点物资领用、按人员、库存）', 'N')
    note(ws, '数都来自录入本「物资出库」（进销存出库单粘贴）。卖给别的公司：嘉禾的销售收入、成本、赚多少、收了多少、还欠多少（暂借的单独列）。重点物资：各矿区、各人领了多少（数量按统计单位，'
             '例如炸药按箱）；本月、本年按首页的月份。库存：账面＝期初＋采购入库－出库，月末盘点填了进销存库存就看差异。', 'N', height=48)
    widths(ws, {'A': 14, 'B': 14, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 12, 'K': 12, 'L': 12, 'M': 12, 'N': 12})
    wz = r.wz
    row = 4
    section(ws, row, '="① "&发货名&" 卖给别的公司的物资（先令）"')
    row += 1
    heads(ws, row, 'A', ['买方公司', '本月金额', '本年金额', '开账以来金额', '开账以来成本', '赚了多少', '已收货款(累计)', '还欠(应收余额)', '对方账上欠(应付)',
                         '暂借还没还(成本)'], height=36)
    pr = dw('name')
    for j in range(NSLOT):
        row += 1
        co = f'$A{row}'
        plain(ws, row, 'A', f'=IF(公司{j + 1}=发货名,"",公司{j + 1})')
        s_ = lambda k, per: f'SUMIFS({wz(k)},{wz("counted")},1,{wz("nature_u")},"销售",{wz("co")},{co}{crit(wz("ym"), per)})'
        plain(ws, row, 'B', f'=IF({co}="","",{s_("amount", "m")})', MONEY)
        plain(ws, row, 'C', f'=IF({co}="","",{s_("amount", "ytd")})', MONEY)
        plain(ws, row, 'D', f'=IF({co}="","",{s_("amount", "cum")})', MONEY)
        plain(ws, row, 'E', f'=IF({co}="","",{s_("cost", "cum")})', MONEY)
        plain(ws, row, 'F', f'=IF({co}="","",D{row}-E{row})', MONEY)
        issuer_slot = f'MATCH(发货名,{r.co_list()},0)'
        own = lambda kind: f'INDEX(CHOOSE({issuer_slot},{",".join(dw_s(kind, x) for x in range(NSLOT))}),MATCH({co},{pr},0))'
        plain(ws, row, 'G', f'=IF({co}="","",SUMIFS({r.zj("tzs")},{r.zj("type")},"收货款",{r.zj("cou")},发货名,{r.zj("party")},{co},{r.zj("ym")},c_le))', MONEY)
        plain(ws, row, 'H', f'=IF({co}="","",IFERROR({own("ar")},0))', MONEY)
        plain(ws, row, 'I', f'=IF({co}="","",IFERROR(INDEX(CHOOSE(MATCH({co},{r.co_list()},0),{",".join(dw_s("ap", x) for x in range(NSLOT))}),MATCH(发货名,{pr},0)),0))', MONEY)
        lend = lambda nat: f'SUMIFS({wz("cost")},{wz("counted")},1,{wz("nature_u")},"{nat}",{wz("co")},{co},{wz("ym")},c_le)'
        plain(ws, row, 'J', f'=IF({co}="","",{lend("暂借")}-{lend("归还")})', MONEY)
    # -- key materials by mine
    row += 3
    section(ws, row, '② 重点物资领用（数量；各矿区）')
    row += 1
    kw = r.kw
    head(ws, row, 'A', '物资'); head(ws, row, 'B', '单位')
    for k in range(1, 9):
        head(ws, row, L(2 + k), f'=IFERROR(INDEX({r.mine("name")},{k})&"","")')
    head(ws, row, 'K', '合计')
    hr = row
    # unique 统计名称 list (hidden helper in column P)
    head(ws, hr, 'P', '统计名称序', helper=True)
    for i in range(1, KW1 - B0 + 2):
        hrow = hr + i
        helper(ws, hrow, 'P', f'=IF(INDEX({kw("stat")},{i})="","",IF(MATCH(INDEX({kw("stat")},{i}),{kw("stat")},0)={i},MAX($P${hr}:P{hrow - 1})+1,""))', INT)
    ws.column_dimensions['P'].hidden = True
    kr = loc(WZR, 'P', hr + 1, hr + KW1 - B0 + 1)
    ROWS['wzr_kr'] = kr
    for per, ptitle, val, fmt in (('m', '本月（数量）', 'sqty', QTY), ('ytd', '本年（数量）', 'sqty', QTY), ('ytd', '本年（金额，先令）', 'use_amt', MONEY)):
        row += 1
        section(ws, row, ptitle)
        for k in range(1, 9):
            row += 1
            st = f'$A{row}'
            plain(ws, row, 'A', f'=IFERROR(INDEX({kw("stat")},MATCH({k},{kr},0))&"","")')
            if val == 'sqty':
                plain(ws, row, 'B', f'=IF({st}="","",IFERROR(INDEX({kw("unit")},MATCH({st},{kw("stat")},0))&"",""))')
            else:
                plain(ws, row, 'B', f'=IF({st}="","","先令")')
            for m in range(1, 9):
                c_ = L(2 + m)
                plain(ws, row, c_, f'=IF(OR({st}="",{c_}${hr}=""),"",SUMIFS({wz(val)},{wz("stat")},{st},{wz("mine")},{c_}${hr},{wz("counted")},1{crit(wz("ym"), per)}))', fmt)
            total(ws, row, 'K', f'=IF({st}="","",SUMIFS({wz(val)},{wz("stat")},{st},{wz("counted")},1{crit(wz("ym"), per)}))', fmt)
    # -- by person
    row += 3
    section(ws, row, '③ 按人员（经手人／领用人）领重点物资（数量）')
    row += 1
    head(ws, row, 'A', '人员'); head(ws, row, 'B', '矿区')
    stats = [f'IFERROR(INDEX({kw("stat")},MATCH({k},{kr},0))&"","")' for k in range(1, 6)]
    for k in range(5):
        head(ws, row, L(3 + k), f'="本月 "&{stats[k]}')
        head(ws, row, L(8 + k), f'="本年 "&{stats[k]}')
    hr2 = row
    for i in range(1, 41):
        row += 1
        p = f'$A{row}'
        plain(ws, row, 'A', f'=IFERROR(INDEX({wz("person")},MATCH({i},{wz("pseq")},0))&"","")')
        plain(ws, row, 'B', f'=IFERROR(INDEX({wz("mine")},MATCH({i},{wz("pseq")},0))&"","")')
        for k in range(5):
            for c_, per in ((L(3 + k), 'm'), (L(8 + k), 'ytd')):
                stc = stats[k]
                plain(ws, row, c_, f'=IF({p}="","",IF({stc}="","",SUMIFS({wz("sqty")},{wz("person")},{p},{wz("stat")},{stc},{wz("counted")},1{crit(wz("ym"), per)})))', QTY)
    # -- stock
    row += 3
    section(ws, row, '④ 物资库存（到首页月份月底，先令）')
    row += 1
    heads(ws, row, 'A', ['公司', '期初库存', '账面变动', '盘点差异(累计)', '月末库存', '最近一次盘点月', '盘点金额(进销存)'])
    ROWS['wzr_stock'] = (row + 1, row + NSLOT)
    for j in range(NSLOT):
        row += 1
        plain(ws, row, 'A', f'=公司{j + 1}')
        plain(ws, row, 'B', f'=IF(A{row}="","",{kd_cell("open_stock", j)})', MONEY)
        plain(ws, row, 'C', f'=IF(A{row}="","",{kd_cell("mov_t", j)})', MONEY)
        plain(ws, row, 'D', f'=IF(A{row}="","",{kd_cell("cd_t", j)})', MONEY)
        total(ws, row, 'E', f'=IF(A{row}="","",{kd_cell("stock_t", j)})', MONEY)
        plain(ws, row, 'F', f'=IF(OR(A{row}="",{kd_cell("L_t", j)}=0),"",{kd_cell("L_t", j)})', INT)
        plain(ws, row, 'G', f'=IF(A{row}="","",{kd_cell("snap_t", j)})', MONEY)
        cf_bad(ws, f'E{row}', f'AND(ISNUMBER(E{row}),E{row}<-0.005)')
    ws.freeze_panes = 'A4'


# ===================================================================================== 成本计算
def _cbr(ws, r):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 成本计算（花了多少钱 → 形成多少成本 → 卖掉的对应多少成本 → 还没结转多少；参考单位成本）', 'E')
    sel_line(ws, 'E')
    note(ws, '没有每天的采矿产量，所以按销售量算「参考」单位成本：已销售产品的生产成本按铜精矿、黄金的收入比例分，再除以卖掉的吨数、克数。算不出来的显示「待核实」，不当成 0。'
             '实际花的钱（现金支出）≠本期成本：买物资进库存、买设备、预付款、还工资都要先付钱，成本按领用、折旧、工资月份算；铜精矿批次的费用等结算才算。', 'E', row=2, height=48)
    widths(ws, {'A': 40, 'B': 17, 'C': 17, 'D': 17, 'E': 30})
    heads(ws, 5, 'A', ['项目', '本月', '本年累计', '开账以来', '说明'])
    zj = r.zj
    co = '公司条件'
    row = 6
    pos = {}

    def line(label, fs, nt='', kind=plain, key=None, fmt=MONEY):
        nonlocal row
        kind(ws, row, 'A', label)
        for c_, f in zip('BCD', fs):
            kind(ws, row, c_, f, fmt)
        plain(ws, row, 'E', nt)
        if key:
            pos[key] = row
        row += 1

    section(ws, row, '一、实际花了多少钱（现金支出，先令）'); row += 1
    out = lambda typ, per: f'=-SUMIFS({zj("tzs")},{zj("type")},"{typ}",{zj("cou")},{co},{zj("tzs")},"<0"{crit(zj("ym"), per)})'
    r1 = row
    for typ, label in (('费用', '付费用'), ('发工资', '发工资'), ('物资入库', '买物资进仓库'), ('付货款', '付供应商货款（含预付、三矿六矿付嘉禾）'),
                       ('资产', '买设备、在建工程')):
        line(f'　{label}', [out(typ, p) for p in PERS])
    line('　合计', [f'=SUM({c_}{r1}:{c_}{row - 1})' for c_ in 'BCD'], '经营上花出去的钱（不含还借款、分红、借出去的）', total, 'spend')
    line('　其中：铜精矿批次的费用（先挂着）', [f'=-SUMIFS({zj("tzs")},{zj("type")},"费用",{zj("cou")},{co},{zj("brow")},">0"{crit(zj("ym"), p)})' for p in PERS],
         '等批次结算那个月才算成本')
    row += 1
    section(ws, row, '二、本期形成的成本费用（利润表）'); row += 1
    dsel = lambda sec, p: f'SUMIFS({dg_rng(SEL, p)},{dg("sec")},"{sec}",{dg("type")},"费用")'
    r2 = row
    for sec in PROD_SECS:
        line(f'　{sec}', [f'={dsel(sec, p)}' for p in range(3)])
    line('　生产成本小计', [f'=SUM({c_}{r2}:{c_}{row - 1})' for c_ in 'BCD'], '井下采矿＋选厂选矿＋人员生活', total, 'prod')
    r3 = row
    for sec in [s_ for s_ in COST_SECS if s_ not in PROD_SECS]:
        line(f'　{sec}', [f'={dsel(sec, p)}' for p in range(3)])
    line('　成本费用合计（未扣未售产品）', [f'={c_}{pos["prod"]}+SUM({c_}{r3}:{c_}{row - 1})' for c_ in 'BCD'], '', total, 'allcost')
    row += 1
    section(ws, row, '三、卖掉的产品对应的生产成本'); row += 1
    line('　生产成本', [f'={c_}{pos["prod"]}' for c_ in 'BCD'])
    line('　减：没卖掉的产品增加', [f'=-{kd_sel(KD_UD[p])}' for p in PERS], '月末盘点：未售铜精矿、黄金的变化（增加＝转存货）', key='unsold_inc')
    line('　已销售产品的生产成本', [f'={c_}{row - 2}-{c_}{row - 1}' for c_ in 'BCD'], '', total, 'sold')
    row += 1
    section(ws, row, '四、还没结转的成本（月底）'); row += 1
    line('　没卖掉的铜精矿、黄金', [f'={kd_sel("U_t")}', '', ''], '月末盘点（按成本估）')
    line('　铜精矿批次待结算的费用', [f'={bs_sel("铜精矿批次待结算的费用")}', '', ''], '已付、等结算')
    line('　合计', [f'=B{row - 2}+B{row - 1}', '', ''], '', total)
    row += 1
    section(ws, row, '五、销售数量'); row += 1
    tp, hj = r.tp, r.hj
    line('　铜精矿结算吨数（出口湿重）', [f'=SUMIFS({tp("wet")},{tp("co")},{co}{crit(tp("sym"), p)})' for p in PERS], '最终结算的批次', key='cu_t', fmt='#,##0.000')
    line('　黄金卖了多少克', [f'=SUMIFS({hj("weight")},{hj("co")},{co}{crit(hj("ym"), p)})' for p in PERS], '', key='au_g', fmt='#,##0.00')
    line('　铜精矿收入', [f'=SUMIFS({dg_rng(SEL, p)},{dg("name")},"{CAT_CU}")' for p in range(3)], '', key='cu_rev')
    line('　黄金收入', [f'=SUMIFS({dg_rng(SEL, p)},{dg("name")},"{CAT_GOLD}")' for p in range(3)], '', key='au_rev')
    row += 1
    section(ws, row, '六、参考单位成本（先令）'); row += 1
    share = lambda c_, k: f'IF(({c_}{pos["cu_rev"]}+{c_}{pos["au_rev"]})=0,0,{c_}{pos[k]}/({c_}{pos["cu_rev"]}+{c_}{pos["au_rev"]}))'
    line('　每吨铜精矿生产成本', [f'=IF(OR({c_}{pos["cu_t"]}=0,{c_}{pos["cu_rev"]}=0),"待核实",{c_}{pos["sold"]}*{share(c_, "cu_rev")}/{c_}{pos["cu_t"]})'
                                for c_ in 'BCD'], '已销售生产成本×铜精矿收入占比÷结算吨数', key='cu_unit')
    line('　每克黄金生产成本', [f'=IF(OR({c_}{pos["au_g"]}=0,{c_}{pos["au_rev"]}=0),"待核实",{c_}{pos["sold"]}*{share(c_, "au_rev")}/{c_}{pos["au_g"]})'
                              for c_ in 'BCD'], '已销售生产成本×黄金收入占比÷克数', key='au_unit')
    for k in ('cu_unit', 'au_unit'):
        cf_remind(ws, f'B{pos[k]}:D{pos[k]}', f'B{pos[k]}="待核实"')
    row += 1
    section(ws, row, '七、要核实的地方'); row += 1
    checks = [('外币流水缺汇率（笔）', f'=COUNTIFS({zj("rate_used")},0,{zj("cou")},{co},{zj("ym")},c_le)', '月度汇率表补上这些月份'),
              ('已出口、还没结算的铜精矿批次', f'=COUNTIFS({tp("co")},{co},{tp("eym")},c_le,{tp("sym")},"")', '收入还没确认，费用先挂着'),
              ('本月没填月末盘点（有未售产品时要填）', f'=IF({kd_sel("U_t")}=0,"",IF(COUNTIFS({r.pd("co")},{co},{r.pd("ym")},本月)=0,"本月没填",""))', ''),
              ('黄金缺汇率（笔）', f'=COUNTIFS({hj("co")},{co},{hj("rate_used")},0,{hj("ym")},c_le)', '')]
    for label, f, nt in checks:
        plain(ws, row, 'A', f'　{label}'); auto(ws, row, 'B', f, INT); plain(ws, row, 'E', nt)
        row += 1
    ROWS['cbr'] = pos
    # -- per company: 开账以来每吨铜精矿参考生产成本 (used by 铜精矿)
    row += 1
    section(ws, row, '各公司：开账以来每吨铜精矿参考生产成本（铜精矿表用）'); row += 1
    heads(ws, row, 'A', ['公司', '已销售生产成本', '铜精矿收入占比', '结算吨数', '每吨参考成本'])
    ROWS['cbr_unit0'] = row + 1
    for j in range(NSLOT):
        row += 1
        co_ = f'$A{row}'
        plain(ws, row, 'A', f'=公司{j + 1}')
        prod = '+'.join(f'SUMIFS({dg_rng(j, 2)},{dg("sec")},"{s_}",{dg("type")},"费用")' for s_ in PROD_SECS)
        plain(ws, row, 'B', f'=IF({co_}="","",{prod}+{kd_cell("ud_cum", j)})', MONEY)
        cu = f'SUMIFS({dg_rng(j, 2)},{dg("name")},"{CAT_CU}")'
        au = f'SUMIFS({dg_rng(j, 2)},{dg("name")},"{CAT_GOLD}")'
        plain(ws, row, 'C', f'=IF({co_}="","",IF({cu}+{au}=0,0,{cu}/({cu}+{au})))', PCT)
        plain(ws, row, 'D', f'=IF({co_}="","",SUMIFS({tp("wet")},{tp("co")},{co_},{tp("sym")},c_le))', '#,##0.000')
        plain(ws, row, 'E', f'=IF(OR({co_}="",N(D{row})=0),"",B{row}*C{row}/D{row})', MONEY)
    ROWS['cbr_unit1'] = row


# ===================================================================================== 铜精矿
def _cur(ws, r):
    ws.sheet_properties.tabColor = TAB_ORANGE
    tp, th = r.tp, r.th
    title(ws, f'{CO} 铜精矿（每批进度、货款、费用、利润；每月出口；化验对比）', 'U')
    note(ws, '每批：预计货款（出口前当地化验算的）→ 应收 85% 预付款 → 已收 → 最终结算 → 确认收入（结算那个月）；直接费用＝资金流水、调整登记里填了这个批次号的费用＋国内检测费。'
             '参考生产成本＝结算吨数×开账以来每吨参考生产成本（成本计算表），只是参考。天数从录入本的日期算；目前批次少，平均数只看实际情况，不能当成以后的稳定产能。', 'U', height=48)
    widths(ws, {'A': 9, 'B': 9, 'C': 11, 'D': 6, 'E': 9, 'F': 9, 'G': 13, 'H': 13, 'I': 13, 'J': 13, 'K': 13, 'L': 15, 'M': 15,
                'N': 15, 'O': 15, 'P': 8, 'Q': 8, 'R': 8, 'S': 8, 'T': 8, 'U': 8})
    heads(ws, 4, 'A', ['批次', '进度', '出口日期', '车数', '湿重(吨)', '干重(吨)', '预计货款(美元)', '应收预付款(美元)', '已收(美元)', '最终结算(美元)',
                       '还要收(美元)', '确认收入(先令)', '直接费用(先令)', '参考生产成本(先令)', '利润(先令)', '距上批(天)', '装车→出口',
                       '出口→到港', '出口→检测', '出口→结算', '公司'], height=42)
    u0, u1 = ROWS['cbr_unit0'], ROWS['cbr_unit1']
    for i in range(1, N_TP + 1):
        row = 4 + i
        ix = lambda k: f'INDEX({tp(k)},{i})'
        a = f'$A{row}'
        plain(ws, row, 'A', f'=IFERROR({ix("id")}&"","")')
        for c_, k, fmt in (('B', 'status', None), ('C', 'export', DATE), ('D', 'trucks', INT), ('E', 'wet', '#,##0.000'), ('F', 'dry', '#,##0.000'),
                           ('G', 'est_u', MONEY), ('H', 'adv_due', MONEY), ('I', 'recv_usd', MONEY), ('J', 'final', MONEY), ('K', 'left_usd', MONEY),
                           ('L', 'rev_t', MONEY), ('M', 'cost_t', MONEY), ('P', 'gap', INT), ('Q', 'd_load', INT), ('R', 'd_arrive', INT),
                           ('S', 'd_test', INT), ('T', 'd_settle', INT), ('U', 'co', None)):
            if fmt is None:
                plain(ws, row, c_, f'=IF({a}="","",{ix(k)}&"")')
            else:
                plain(ws, row, c_, f'=IF({a}="","",IF({ix(k)}="","",{ix(k)}))', fmt)
        unit = f"INDEX('{CBR}'!$E${u0}:$E${u1},MATCH(U{row},'{CBR}'!$A${u0}:$A${u1},0))"
        plain(ws, row, 'N', f'=IF(OR({a}="",N(L{row})=0),"",IFERROR(N(E{row})*{unit},""))', MONEY)
        total(ws, row, 'O', f'=IF(OR({a}="",N(L{row})=0),"",L{row}-M{row}-N(N{row}))', MONEY)
    row = 5 + N_TP
    total(ws, row, 'A', '合计')
    for c_ in 'DEFGHIJKLMNO':
        total(ws, row, c_, f'=SUM({c_}5:{c_}{row - 1})', MONEY if c_ not in 'DEF' else '#,##0.000')
    total(ws, row + 1, 'A', '平均')
    for c_ in 'PQRST':
        total(ws, row + 1, c_, f'=IFERROR(ROUND(SUM({c_}5:{c_}{row - 1})/COUNT({c_}5:{c_}{row - 1}),1),"")', '0.0')
    row += 3
    section(ws, row, '="每月出口（"&选年&" 年）"')
    row += 1
    heads(ws, row, 'A', ['月份', '出口批次', '车数', '吨数(湿重)', '预计货款(美元)', '结算批次', '确认收入(先令)'])
    m0 = row + 1
    for mth in range(1, 13):
        row += 1
        ym = f'(选年*100+{mth})'
        plain(ws, row, 'A', f'{mth}月')
        plain(ws, row, 'B', f'=COUNTIFS({tp("eym")},{ym})', INT)
        plain(ws, row, 'C', f'=SUMIFS({tp("trucks")},{tp("eym")},{ym})', INT)
        plain(ws, row, 'D', f'=SUMIFS({tp("wet")},{tp("eym")},{ym})', '#,##0.000')
        plain(ws, row, 'E', f'=SUMIFS({tp("est_u")},{tp("eym")},{ym})', MONEY)
        plain(ws, row, 'F', f'=COUNTIFS({tp("sym")},{ym})', INT)
        plain(ws, row, 'G', f'=SUMIFS({tp("rev_t")},{tp("sym")},{ym})', MONEY)
    row += 1
    total(ws, row, 'A', '全年')
    for c_, fmt in (('B', INT), ('C', INT), ('D', '#,##0.000'), ('E', MONEY), ('F', INT), ('G', MONEY)):
        total(ws, row, c_, f'=SUM({c_}{m0}:{c_}{row - 1})', fmt)
    row += 1
    plain(ws, row, 'A', '有出口的月份平均')
    for c_, src in (('B', 'B'), ('C', 'C'), ('D', 'D')):
        auto(ws, row, c_, f'=IFERROR(SUM({src}{m0}:{src}{row - 2})/COUNTIF($B${m0}:$B${row - 2},">0"),"")', '#,##0.0')
    row += 3
    section(ws, row, '化验对比（干重加权平均；铜 %、金 克/吨、银 克/吨）')
    row += 1
    heads(ws, row, 'A', ['批次', '当地1 铜', '当地1 金', '当地1 银', '当地2 铜', '当地2 金', '当地2 银', '国内 铜', '国内 金', '国内 银',
                         '国内－当地1 铜', '当地1 货值(美元)', '国内测算货值(美元)'], height=32)
    for i in range(1, N_TP + 1):
        row += 1
        b = f'$A{row}'
        plain(ws, row, 'A', f'=IFERROR(INDEX({tp("id")},{i})&"","")')
        for k, place in enumerate(PLACES):
            dry = f'SUMIFS({th("dry")},{th("batch")},{b},{th("place")},"{place}")'
            for m, (q, mult) in enumerate((('cu_t', '100'), ('au_oz', str(OZ)), ('ag_oz', str(OZ)))):
                c_ = L(2 + k * 3 + m)
                plain(ws, row, c_, f'=IF(OR({b}="",{dry}=0),"",SUMIFS({th(q)},{th("batch")},{b},{th("place")},"{place}")*{mult}/{dry})', '0.000')
        auto(ws, row, 'K', f'=IF(OR(H{row}="",B{row}=""),"",H{row}-B{row})', '0.000')
        plain(ws, row, 'L', f'=IF({b}="","",SUMIFS({th("v_sum")},{th("batch")},{b},{th("place")},"当地1"))', MONEY)
        plain(ws, row, 'M', f'=IF({b}="","",SUMIFS({th("v_sum")},{th("batch")},{b},{th("place")},"国内"))', MONEY)
    ws.freeze_panes = 'B5'


# ===================================================================================== 黄金
def _aur(ws, r):
    ws.sheet_properties.tabColor = TAB_ORANGE
    hj = r.hj
    title(ws, f'{CO} 黄金（每月卖了多少；客户；销售明细）', 'L')
    sel_line(ws, 'L')
    note(ws, '首页选的公司（合计＝几家一起）。金额按销售那天的月度汇率折先令；已收、未收按「单号」对资金流水的收货款。', 'L', row=2, height=30)
    widths(ws, {'A': 11, 'B': 8, 'C': 9, 'D': 12, 'E': 12, 'F': 9, 'G': 14, 'H': 9, 'I': 16, 'J': 16, 'K': 16, 'L': 14})
    co = '公司条件'
    heads(ws, 5, 'A', ['月份', '笔数', '重量(克)', '金额(先令)', '每克(先令)'])
    for mth in range(1, 13):
        row = 5 + mth
        ym = f'(选年*100+{mth})'
        plain(ws, row, 'A', f'{mth}月')
        plain(ws, row, 'B', f'=COUNTIFS({hj("co")},{co},{hj("ym")},{ym})', INT)
        plain(ws, row, 'C', f'=SUMIFS({hj("weight")},{hj("co")},{co},{hj("ym")},{ym})', '#,##0.00')
        plain(ws, row, 'D', f'=SUMIFS({hj("tzs")},{hj("co")},{co},{hj("ym")},{ym})', MONEY)
        plain(ws, row, 'E', f'=IF(C{row}=0,"",D{row}/C{row})', MONEY)
    total(ws, 18, 'A', '全年')
    for c_, fmt in (('B', INT), ('C', '#,##0.00'), ('D', MONEY)):
        total(ws, 18, c_, f'=SUM({c_}6:{c_}17)', fmt)
    total(ws, 18, 'E', '=IF(C18=0,"",D18/C18)', MONEY)
    row = 21
    section(ws, row, '客户（应收余额是全部货款，含铜精矿）')
    row += 1
    heads(ws, row, 'A', ['客户', '', '本年重量(克)', '本年金额(先令)', '开账以来金额', '应收余额(先令)'])
    for k in range(1, 21):
        row += 1
        p = f'MATCH({k},{dw("gseq")},0)'
        plain(ws, row, 'A', f'=IFERROR(INDEX({dw("name")},{p})&"","")')
        a = f'$A{row}'
        plain(ws, row, 'C', f'=IF({a}="","",SUMIFS({hj("weight")},{hj("co")},{co},{hj("cust")},{a},{hj("ym")},c_ge,{hj("ym")},c_le))', '#,##0.00')
        plain(ws, row, 'D', f'=IF({a}="","",SUMIFS({hj("tzs")},{hj("co")},{co},{hj("cust")},{a},{hj("ym")},c_ge,{hj("ym")},c_le))', MONEY)
        plain(ws, row, 'E', f'=IF({a}="","",SUMIFS({hj("tzs")},{hj("co")},{co},{hj("cust")},{a},{hj("ym")},c_le))', MONEY)
        plain(ws, row, 'F', f'=IFERROR(INDEX({dw("ar_sel")},{p}),"")', MONEY)
    row += 3
    section(ws, row, '="销售明细（"&选年&" 年）"')
    row += 1
    heads(ws, row, 'A', ['日期', '公司', '矿区', '客户', '重量(克)', '成色(%)', '金额(原币)', '币种', '折先令', '已收(先令)', '未收(先令)', '相关费用'])
    hr = row
    head(ws, hr, 'N', '序', helper=True)
    for i in range(1, N_HJ + 1):
        hrow = hr + i
        y = f'INDEX({hj("ym")},{i})'
        helper(ws, hrow, 'N', f'=IF(AND(ISNUMBER({y}),INT(N({y})/100)=选年,OR(公司条件="?*",INDEX({hj("co")},{i})=选公司)),MAX($N${hr}:N{hrow - 1})+1,"")', INT)
    ws.column_dimensions['N'].hidden = True
    sq = loc(AUR, 'N', hr + 1, hr + N_HJ)
    for k in range(1, 101):
        row = hr + k
        p = f'MATCH({k},{sq},0)'
        for c_, key, fmt in (('A', 'date', DATE), ('B', 'co', None), ('C', 'mine_u', None), ('D', 'cust', None), ('E', 'weight', '#,##0.00'),
                             ('F', 'purity', '0.00'), ('G', 'amount_u', MONEY), ('H', 'cur', None), ('I', 'tzs', MONEY), ('J', 'recv', MONEY),
                             ('K', 'left', MONEY), ('L', 'fees', MONEY)):
            if fmt is None:
                plain(ws, row, c_, f'=IFERROR(INDEX({hj(key)},{p})&"","")')
            else:
                plain(ws, row, c_, f'=IFERROR(INDEX({hj(key)},{p}),"")', fmt)
    ws.freeze_panes = 'A6'


# ===================================================================================== 人员成本
def _ryr(ws, r):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 人员成本（中国员工、外籍员工分开：工资、伙食、生活；医疗、工伤；工资欠多少）', 'E')
    sel_line(ws, 'E')
    note(ws, '首页选的公司（不分矿区）。按收支类别的「人员」分：设成中国员工、外籍员工的类别分别加总；医疗、工伤、福利（人员生活里没设人员的）列在共同。工资按工资月份算成本，发的时候在资金流水记发工资。', 'E',
         row=2, height=36)
    widths(ws, {'A': 26, 'B': 17, 'C': 17, 'D': 17, 'E': 30})
    heads(ws, 5, 'A', ['项目', '本月', '本年累计', '开账以来', '说明'])
    row = 6
    subs = []
    for grp, n in (('中国员工', 10), ('外籍员工', 10), ('共同', 8)):
        section(ws, row, grp if grp != '共同' else '共同（医疗、工伤、福利）')
        row += 1
        r0 = row
        for k in range(1, n + 1):
            key = f'"{grp}#{k}"'
            plain(ws, row, 'A', f'=IFERROR(INDEX({dg("name")},MATCH({key},{dg("wkey")},0))&"","")')
            ws.cell(row, 1).alignment = Alignment(indent=2)
            for c_, p in (('B', 0), ('C', 1), ('D', 2)):
                plain(ws, row, c_, f'=IF($A{row}="","",SUMIFS({dg_rng(SEL, p)},{dg("name")},$A{row}))', MONEY)
            row += 1
        total(ws, row, 'A', f'{grp}合计')
        for c_ in 'BCD':
            total(ws, row, c_, f'=SUM({c_}{r0}:{c_}{row - 1})', MONEY)
        subs.append(row)
        row += 1
    total(ws, row, 'A', '人员成本合计')
    for c_ in 'BCD':
        total(ws, row, c_, '=' + '+'.join(f'{c_}{x}' for x in subs), MONEY)
    row += 3
    section(ws, row, '工资：应发、已发、还欠（先令）')
    row += 1
    heads(ws, row, 'A', ['人员', '本月应发', '本年应发', '本年已发', '月底还欠'])
    gz, zj, tz = r.gz, r.zj, r.tz
    co = '公司条件'
    for who in WHO:
        row += 1
        plain(ws, row, 'A', who)
        plain(ws, row, 'B', f'=SUMIFS({gz("tzs")},{gz("co")},{co},{gz("who")},"{who}",{gz("ym")},本月)', MONEY)
        plain(ws, row, 'C', f'=SUMIFS({gz("tzs")},{gz("co")},{co},{gz("who")},"{who}",{gz("ym")},c_ge,{gz("ym")},c_le)', MONEY)
        def paid(per):
            return (f'-SUMIFS({zj("tzs")},{zj("type")},"发工资",{zj("cou")},{co},{zj("who")},"{who}"{crit(zj("ym"), per)})'
                    f'-SUMIFS({tz("eff")},{tz("type")},"发工资",{tz("co")},{co},{tz("who")},"{who}"{crit(tz("ym"), per)})')
        plain(ws, row, 'D', f'={paid("ytd")}', MONEY)
        total(ws, row, 'E', f'={qc_item(r, co, "应付工资-" + who)}+SUMIFS({gz("tzs")},{gz("co")},{co},{gz("who")},"{who}",{gz("ym")},c_le)'
                            f'-({paid("cum")})', MONEY)
    row += 1
    plain(ws, row, 'A', '本月人数（工资登记）')
    for who, c_ in zip(WHO, 'BC'):
        plain(ws, row, c_, f'=SUMIFS({gz("heads")},{gz("co")},{co},{gz("who")},"{who}",{gz("ym")},本月)', INT)
    plain(ws, row, 'D', '←中国员工、外籍员工')
    ws.freeze_panes = 'B6'


# ===================================================================================== 流水查询
def _cx(ws, r):
    ws.sheet_properties.tabColor = TAB_BLUE
    zj = r.zj
    title(ws, f'{CO} 流水查询（按公司、矿区、账户、类别、往来单位、经办人、批次、关键字、日期查资金流水）', 'M')
    note(ws, '淡黄格是条件，不填＝不限；条件可以只填一个。摘要关键字是「包含」就算。最多列 300 笔，上面有笔数和合计；也可以直接在录入本资金流水用表头筛选。', 'M', height=32)
    widths(ws, {'A': 11, 'B': 14, 'C': 13, 'D': 13, 'E': 14, 'F': 7, 'G': 8, 'H': 12, 'I': 10, 'J': 30, 'K': 10, 'L': 14, 'M': 26})
    labels = [(3, 'A', '公司', 'B', '=L_选公司'), (3, 'C', '矿区', 'D', '=L_选矿区'), (3, 'E', '账户', 'F', None),
              (4, 'A', '收支类别', 'B', None), (4, 'C', '往来单位', 'D', None), (4, 'E', '经办人', 'F', None),
              (5, 'A', '批次/单号', 'B', None), (5, 'C', '摘要关键字', 'D', None), (5, 'E', '日期从', 'F', None), (5, 'G', '到', 'H', None)]
    for row, lc, lab, ic, dv in labels:
        plain(ws, row, lc, lab)
        inp(ws, row, ic, None, DATE if lab in ('日期从', '到') else None)
        if dv:
            dv_list(ws, dv, f'{ic}{row}')
    n = ZJ1 - R0 + 1
    H0_ = 12
    plain(ws, 6, 'A', '笔数'); auto(ws, 6, 'B', f'=MAX($X${H0_}:$X${H0_ + n - 1})', INT)
    plain(ws, 6, 'C', '收入合计'); auto(ws, 6, 'D', f'=SUM($Y${H0_}:$Y${H0_ + n - 1})', MONEY)
    plain(ws, 6, 'E', '支出合计'); auto(ws, 6, 'F', f'=SUM($Z${H0_}:$Z${H0_ + n - 1})', MONEY)
    c = ws.cell(7, 1, '=IF(B6>300,"超过 300 笔，下面只列前 300 笔（笔数、合计是全部的），请加条件缩小范围","")')
    c.font = F_WARN
    for c_, t in (('X', '序'), ('Y', '收入'), ('Z', '支出')):
        head(ws, H0_ - 1, c_, t, helper=True)
        ws.column_dimensions[c_].hidden = True
    for i in range(1, n + 1):
        hr = H0_ + i - 1
        ix = lambda k: f'INDEX({zj(k)},{i})'
        cond = (f'AND(OR(N({ix("inc")})<>0,N({ix("out")})<>0),OR($B$3="",$B$3="合计",{ix("cou")}=$B$3),OR($D$3="",$D$3="全部",{ix("mineu")}=$D$3),'
                f'OR($F$3="",{ix("acct")}=$F$3),OR($B$4="",{ix("cat")}=$B$4),OR($D$4="",{ix("party")}=$D$4),'
                f'OR($F$4="",ISNUMBER(SEARCH($F$4,{ix("handler")}&""))),OR($B$5="",{ix("ref")}&""=$B$5&""),'
                f'OR($D$5="",ISNUMBER(SEARCH($D$5,{ix("memo")}&""))),OR($F$5="",N({ix("date")})>=$F$5),OR($H$5="",N({ix("date")})<=$H$5))')
        helper(ws, hr, 'X', f'=N(X{hr - 1})+{cond}')
        helper(ws, hr, 'Y', f'=IF(X{hr}>N(X{hr - 1}),N({ix("inc")}),0)')
        helper(ws, hr, 'Z', f'=IF(X{hr}>N(X{hr - 1}),N({ix("out")}),0)')
    heads(ws, 8, 'A', ['日期', '账户', '收入', '支出', '收支类别', '公司', '矿区', '往来单位', '批次/单号', '摘要', '经办人', '折先令', '问题提示'])
    fields = [('date', DATE), ('acct', None), ('inc', MONEY), ('out', MONEY), ('cat', None), ('cou', None), ('mineu', None),
              ('party', None), ('ref', None), ('memo', None), ('handler', None), ('tzs', MONEY), ('tip', None)]
    for k in range(1, 301):
        row = 8 + k
        p = f'MATCH({k},$X${H0_}:$X${H0_ + n - 1},0)'
        for j, (f, fmt) in enumerate(fields):
            auto(ws, row, 1 + j, f'=IFERROR(INDEX({zj(f)},{p})&"","")' if fmt is None else f'=IFERROR(INDEX({zj(f)},{p}),"")', fmt)
    ws.freeze_panes = 'A9'


# ===================================================================================== 使用说明
def _sm(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 使用说明', 'B', height=28)
    widths(ws, {'A': 18, 'B': 120})
    from guide54 import BLOCKS
    row = 3
    for head_, lines in BLOCKS:
        section(ws, row, head_)
        row += 1
        for t in lines:
            ws.cell(row, 2, t).alignment = A_WRAP
            ws.cell(row, 2).font = F_PLAIN
            ws.row_dimensions[row].height = max(18, 16 * (1 + len(t) // 70))
            row += 1
        row += 1


# ===================================================================================== 首页
def _home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 嘉禾矿业 · 三矿 · 六矿 财务内账 · 首页（报表本，本位币{BASE}）', 'H', height=28)
    plain(ws, 2, 'A', '录入本连接：')
    ws.merge_cells('B2:H2')
    plain(ws, 2, 'B', f'=IF(ISERROR(COUNTIF({r.X(JC)}$A$5:$A$6,"?*")),"请先打开 {ENTRY_FILE}，再在这本按 F9／更新","录入本已连上（数取自 {ENTRY_FILE}）")')
    cf_bad(ws, 'B2', 'LEFT($B$2,2)="请先"'); cf_good(ws, 'B2', 'LEFT($B$2,2)<>"请先"')
    note(ws, '用法：先开录入本（所有记账都在那本），再开这本看报表。两本放同一个文件夹，文件名别改。下面公司、矿区、年份、月份可以改（淡黄格），后面各张报表都跟着变；'
             '公司选「合计」＝三家加起来（看经营用）；矿区选「全部」＝整个公司。金额都是先令。', 'H', row=3, height=36)
    widths(ws, {'A': 34, 'B': 19, 'C': 8, 'D': 19, 'E': 8, 'F': 18, 'G': 10, 'H': 16})
    for c_, t in (('A', '公司'), ('C', '矿区'), ('E', '年份'), ('G', '月份')):
        plain(ws, 4, c_, t)
        ws[f'{c_}4'].alignment = Alignment(horizontal='right', vertical='center')
    dv_list(ws, '=L_选公司', 'B4'); dv_list(ws, '=L_选矿区', 'D4')
    dv_list(ws, '2026,2027,2028,2029,2030,2031', 'F4')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'H4')
    ws.freeze_panes = 'A5'
    pl = ROWS['pl']
    row = 6
    heads(ws, row, 'A', ['本月一览（首页选的公司、矿区）', '本月', '', '本年累计', '', '说明', '', ''])
    ws.merge_cells(start_row=row, start_column=6, end_row=row, end_column=8)
    zj, wz, hj, tp = r.zj, r.wz, r.hj, r.tp
    co, mi = '公司条件', '矿区条件'
    flow = lambda sign, per: (f'{"-" if sign == "<" else ""}SUMIFS({zj("tzs")},{zj("cou")},{co},{zj("mineu")},{mi},{zj("tzs")},"{sign}0",'
                              f'{zj("type")},"<>内部转账"{crit(zj("ym"), per)})')
    stat = lambda k: f'IFERROR(INDEX({r.kw("stat")},MATCH({k},{ROWS["wzr_kr"]},0))&"","")'
    cm, cy = ROWS['cmp_m'], ROWS['cmp_ytd']
    merged = L(2 + NSLOT + 2)
    cons = lambda pos, k, plc, plr: f"=IF(AND(选公司=\"合计\",选矿区=\"全部\"),'{CMP}'!{merged}{pos[k]},'{PL}'!{plc}{plr})"
    lines = [
        ('赚了多少钱：收入', cons(cm, 'inc', 'B', pl['inc']), cons(cy, 'inc', 'D', pl['inc']), '已确认的收入（铜精矿结算才算；合计已抵销公司之间的物资买卖）'),
        ('　　成本费用', cons(cm, 'cost', 'B', pl['cost']), cons(cy, 'cost', 'D', pl['cost']), '看利润表'),
        ('　　利润', f"='{PL}'!B{pl['profit']}", f"='{PL}'!D{pl['profit']}", ''),
        ('收了多少钱（现金、银行）', '=' + flow('>', 'm'), '=' + flow('>', 'ytd'), '实际收到的，不含内部转账'),
        ('花了多少钱（现金、银行）', '=' + flow('<', 'm'), '=' + flow('<', 'ytd'), '实际付出去的，不含内部转账；花在哪看「资金」'),
        ('黄金卖了多少克', f'=SUMIFS({hj("weight")},{hj("co")},{co},{hj("mine_u")},{mi},{hj("ym")},本月)',
         f'=SUMIFS({hj("weight")},{hj("co")},{co},{hj("mine_u")},{mi},{hj("ym")},c_ge,{hj("ym")},c_le)', ''),
        ('黄金卖了多少钱', f'=SUMIFS({hj("tzs")},{hj("co")},{co},{hj("mine_u")},{mi},{hj("ym")},本月)',
         f'=SUMIFS({hj("tzs")},{hj("co")},{co},{hj("mine_u")},{mi},{hj("ym")},c_ge,{hj("ym")},c_le)', ''),
        ('铜精矿出口：批次', f'=COUNTIFS({tp("co")},{co},{tp("mine_u")},{mi},{tp("eym")},本月)',
         f'=COUNTIFS({tp("co")},{co},{tp("mine_u")},{mi},{tp("eym")},c_ge,{tp("eym")},c_le)', '按出口日期'),
        ('铜精矿出口：车数', f'=SUMIFS({tp("trucks")},{tp("co")},{co},{tp("mine_u")},{mi},{tp("eym")},本月)',
         f'=SUMIFS({tp("trucks")},{tp("co")},{co},{tp("mine_u")},{mi},{tp("eym")},c_ge,{tp("eym")},c_le)', ''),
        ('铜精矿出口：吨数', f'=SUMIFS({tp("wet")},{tp("co")},{co},{tp("mine_u")},{mi},{tp("eym")},本月)',
         f'=SUMIFS({tp("wet")},{tp("co")},{co},{tp("mine_u")},{mi},{tp("eym")},c_ge,{tp("eym")},c_le)', '出口湿重'),
    ]
    for k in range(1, 5):
        s_ = stat(k)
        lines.append((f'=IF({s_}="","","物资用了多少："&{s_}&"（"&IFERROR(INDEX({r.kw("unit")},MATCH({s_},{r.kw("stat")},0))&"","")&"）")',
                      f'=IF({s_}="","",SUMIFS({wz("sqty")},{wz("stat")},{s_},{wz("co")},{co},{wz("mine")},{mi},{wz("counted")},1,{wz("ym")},本月))',
                      f'=IF({s_}="","",SUMIFS({wz("sqty")},{wz("stat")},{s_},{wz("co")},{co},{wz("mine")},{mi},{wz("counted")},1,{wz("ym")},c_ge,{wz("ym")},c_le))',
                      '重点物资（物资出库）' if k == 1 else ''))
    fmts = [MONEY] * 5 + ['#,##0.00', MONEY, INT, INT, '#,##0.000'] + [QTY] * 4
    for (label, fm, fy, nt), fmt in zip(lines, fmts):
        row += 1
        plain(ws, row, 'A', label)
        c1 = plain(ws, row, 'B', fm, fmt); c2 = plain(ws, row, 'D', fy, fmt)
        if '利润' in label:
            c1.font = c2.font = F_BIG
        plain(ws, row, 'F', nt)
    ROWS['home_top'] = row
    row += 2
    heads(ws, row, 'A', ['现在（月底；整个公司）', '金额', '', '说明', '', '', '', ''])
    # 合计: leave out what the group companies owe each other (嘉禾 ↔ 三矿 ↔ 六矿)
    ic = lambda kind, sign: ('+'.join(f'SUMIFS({dw_s(kind, j)},{dw("kind")},"公司",{dw_s(kind, j)},"{">" if sign > 0 else "<"}0")'
                                      for j in range(NSLOT)))
    grp = lambda f: f'IF(选公司="合计",{f},0)'
    bal = [('现在有多少钱', bs_sel('现在有多少钱（现金、银行）'), '各账户的账面先令（外币按本月汇率的看「资金」）'),
           ('别人欠我们多少', f'{bs_sel("别人欠我们的货款（应收）")}+{bs_sel("其他应收（借支、押金、别的公司欠我们）")}'
                         f'-{grp(ic("ar", 1) + "+" + ic("wl", 1))}', '应收货款＋其他应收（合计不含三家公司之间互欠）'),
           ('我们欠别人多少', f'{bs_sel("欠供应商的货款（应付）")}+{bs_sel("其他应付（欠员工、个人、别的公司）")}+{bs_sel("还没发的工资")}'
                         f'+{bs_sel("借款（股东、银行、个人借给公司的）")}+{bs_sel("应付设备款")}-{grp(ic("ap", 1) + "-(" + ic("wl", -1) + ")")}',
            '应付货款＋其他应付＋没发的工资＋借款＋设备款'),
           ('客户提前付的钱（预收）', f'{bs_sel("客户预付的货款（预收，含铜精矿 85% 预付款）")}+{grp(ic("ar", -1))}', '铜精矿 85% 预付款等，结算后才算收入'),
           ('铜精矿待结算（预计货款，美元）', f'SUMIFS({tp("est_u")},{tp("co")},{co},{tp("eym")},c_le,{tp("sym")},"")', '已出口、还没最终结算的批次'),
           ('　其中已收预付款（美元）', f'SUMIFS({tp("recv_usd")},{tp("co")},{co},{tp("eym")},c_le,{tp("sym")},"")', ''),
           ('设备还值多少钱', bs_sel('设备还值多少钱（固定资产净值）'), '固定资产净值'),
           ('股东投入（累计）', bs_sel('股东投入'), '看「往来」股东明细'),
           ('股东、别人借给公司的', bs_sel('借款（股东、银行、个人借给公司的）'), ''),
           ('公司实际有多少（净资产）', bs_sel('净资产合计（公司实际有多少）'), '资产－负债')]
    for label, f, nt in bal:
        row += 1
        plain(ws, row, 'A', label)
        c = plain(ws, row, 'B', '=' + f, MONEY)
        if label.startswith('公司实际'):
            c.font = F_BIG
        plain(ws, row, 'D', nt)
    row += 2
    heads(ws, row, 'A', ['本月花钱最多的（成本费用）', '金额', '', '占成本费用', '', '', '', ''])
    ln = ROWS['pl_lines']
    rk = f"'{PL}'!$G${ln[0]}:$G${ln[-1]}"
    names = f"'{PL}'!$A${ln[0]}:$A${ln[-1]}"
    for k in range(1, 9):
        row += 1
        v = f'LARGE({rk},{k})'
        plain(ws, row, 'A', f'=IFERROR(INDEX({names},MATCH({v},{rk},0))&"","")')
        plain(ws, row, 'B', f'=IFERROR(INT({v}*100+0.5)/100,"")', MONEY)
        plain(ws, row, 'D', f"=IF(OR(B{row}=\"\",N('{PL}'!B{pl['cost']})=0),\"\",B{row}/'{PL}'!B{pl['cost']})", PCT)
    row += 2
    heads(ws, row, 'A', ['三家公司一览'] + [f'=公司{j + 1}' for j in range(NSLOT)] + ['合计', '', ''])
    kp = [('本月收入', lambda j: f'SUMIFS({dg_rng(j, 0)},{dg("type")},"收入")'),
          ('本月利润', lambda j: dg_profit(j, 0)),
          ('本年累计利润', lambda j: dg_profit(j, 1)),
          ('现在有多少钱', lambda j: f'N({bsref("现在有多少钱（现金、银行）", j)})'),
          ('别人欠我们（应收＋其他应收）', lambda j: f'N({bsref("别人欠我们的货款（应收）", j)})+N({bsref("其他应收（借支、押金、别的公司欠我们）", j)})'),
          ('我们欠别人（应付＋其他应付）', lambda j: f'N({bsref("欠供应商的货款（应付）", j)})+N({bsref("其他应付（欠员工、个人、别的公司）", j)})'),
          ('净资产', lambda j: f'N({bsref("净资产合计（公司实际有多少）", j)})')]
    for label, fn in kp:
        row += 1
        plain(ws, row, 'A', label)
        for j in range(NSLOT):
            c_ = L(2 + j)
            plain(ws, row, c_, f'=IF(公司{j + 1}="","",{fn(j)})', MONEY)
        total(ws, row, L(2 + NSLOT), f'=SUM(B{row}:{L(1 + NSLOT)}{row})', MONEY)
    row += 2
    heads(ws, row, 'A', ['数据检查', '数量', '', '说明', '', '', '', ''])
    red = lambda rng: (f'COUNTIF({rng},"?*")-COUNTIF({rng},"注意*")-COUNTIF({rng},"（*")-COUNTIF({rng},"重复*")-COUNTIF({rng},"还有*")')
    nonzero = lambda rng: f'COUNTIF({rng},">=0.01")+COUNTIF({rng},"<=-0.01")'
    X = r.X
    tipcol = lambda sheet, c_, r0, r1: f"{X(sheet)}${c_}${r0}:${c_}${r1}"
    checks = [(f'资金流水：要改的问题提示', red(tipcol(ZJ, ZJc['tip'], R0, ZJ1)), '录入本资金流水「问题提示」红色的'),
              ('物资出库：要改的问题提示', red(tipcol(WZ, WZc['tip'], R0, WZ1)), ''),
              ('黄金、铜精矿：要改的问题提示', f'{red(tipcol(HJ, HJc["tip"], R0, HJ1))}+{red(tipcol(TP, TPc["tip"], R0, TP1))}+{red(tipcol(TH, THc["tip"], R0, TH1))}', ''),
              ('工资、固定资产、调整、盘点：要改的问题提示', f'{red(tipcol(GZ, GZc["tip"], R0, GZ1))}+{red(tipcol(GD, GDc["tip"], R0, GD1))}'
                                                 f'+{red(tipcol(TZ, TZc["tip"], R0, TZ1))}+{red(tipcol(PD, "H", R0, PD1))}', ''),
              ('基础资料、类别、往来单位、期初：要改的问题提示', f'{red(tipcol(JC, ACCc["tip"], B0, ACC1))}+{red(tipcol(LB, LBc["tip"], R0, LB1))}'
                                                     f'+{red(tipcol(WL, WLc["tip"], R0, WL1))}+{red(tipcol(QC, QCc["tip"], Q0, Q1))}', ''),
              ('资产负债表核对不是 0 的公司', nonzero(f"'{BS}'!$B${ROWS['bs']['核对：资产－负债－净资产（应该是 0）']}:${L(1 + NSLOT)}${ROWS['bs']['核对：资产－负债－净资产（应该是 0）']}"), '应该是 0'),
              ('公司之间对账不平的', nonzero(f"'{WLR}'!$E${ROWS['ic_rows'][0]}:$E${ROWS['ic_rows'][1]}"), '看「往来」最下面'),
              ('物资库存是负数的公司', f"COUNTIF('{WZR}'!$E${ROWS['wzr_stock'][0]}:$E${ROWS['wzr_stock'][1]},\"<-0.005\")", '期初库存、采购入库没记全（看「物资」）'),
              ('外币流水缺汇率（笔）', f'COUNTIFS({zj("rate_used")},0,{zj("ym")},c_le,{zj("acct")},"?*")', '月度汇率表补上'),
              ('已出口还没结算的铜精矿批次', f'COUNTIFS({tp("eym")},c_le,{tp("sym")},"")', '提醒：结算后填最终结算金额、日期')]
    for label, f, nt in checks:
        row += 1
        plain(ws, row, 'A', label)
        c = auto(ws, row, 'B', '=' + f, INT)
        plain(ws, row, 'D', nt)
        if not label.startswith('已出口'):
            cf_bad(ws, f'B{row}', f'AND(ISNUMBER(B{row}),B{row}>0)')
            cf_good(ws, f'B{row}', f'AND(ISNUMBER(B{row}),B{row}=0)')
