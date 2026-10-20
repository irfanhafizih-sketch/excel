"""Build A082-2_报表本.xlsx sheets (ext=True: '[1]Sheet' links to the entry book; ext=False: local refs for testing).

How the numbers flow (no vouchers; every report is computed from the entry sheets):
  租赁合同 -> 产值底稿 (each contract × each month of the 首页 year: days on site, 租金, 维保, 进出场费, 附墙; closed form for
  everything before the year) -> 利润表 revenue, 收入汇总, 应收 (往来底稿), 设备收益, 对账单.
  设备台账 -> 设备底稿 (depreciation by month, cost / accumulated depreciation held at 月末 and 年初, disposals).
  资金流水 / 费用登记 / 产值调整 / 借款 / 期初余额 -> 利润表 lines by 收支类别, 资产负债表 balances.
Every money movement has its two sides somewhere in these formulas, so 资产负债表 balances (check row = 0) with 未分配利润 =
开账倒算 + 以前年度利润 + 本年利润 − 分红."""
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout82 import *
import guide82

HOME, LR, BS, SR, CBH, SY, SBZ, YS, YF, DZ, ZY, SM = ('首页', '利润表', '资产负债表', '收入汇总', '成本汇总', '设备收益', '设备状态表',
                                                    '应收账款', '应付及其他往来', '对账单', '资金月报', '使用说明')
DG, SBD, WLD, HZD, CXD = '产值底稿', '设备底稿', '往来底稿', '汇总底稿', '查询底稿'
REPORT_SHEETS = [HOME, LR, BS, SR, CBH, SY, SBZ, YS, YF, DZ, ZY, SM, DG, SBD, WLD, HZD, CXD]
HIDDEN = [DG, SBD, WLD, HZD, CXD]

D0 = 6                                   # first data row of the hidden 底稿 sheets (header on row 5)
N_EQ, N_WL, N_TZ, N_ZJ = SB1 - R0 + 1, WL1 - R0 + 1, TZ1 - R0 + 1, ZJ1 - R0 + 1
N_ACC, N_TYP, N_ENT = ACC1 - ACC0 + 1, TYP1 - TYP0 + 1, ENT1 - ENT0 + 1
COMPS = ['天数', '租金', '维保', '进出场费', '附墙']
MCOLS = [CL(1 + m) for m in range(1, 13)]          # 利润表 months: B..M
N_COST, N_EXP, N_INC = 15, 10, 5                   # 利润表 slots per 收支类别 type (more go to an 其他 line)
N_SHOW_SR, N_SHOW_EQ, N_SHOW_WL = 60, 100, 150
N_DZ_CON, N_DZ_TZ, N_DZ_ZJ = 30, 15, 40
N_TYP_SHOW = 6                                     # 成本汇总 columns by 设备类型
YELLOW = fill('FFFFFF00')
GREEN_SUB = fill('FFC6E0B4')
BLUE_SUM = fill('FFDDEBF7')

NAMES = {}            # short defined names (entry ranges, hidden-sheet columns, 首页 selectors)
ROWS = {}             # row numbers other sheets point at


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each one gets a short defined name (zj_inc, tz_net, …) so the formulas stay small."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def at(self, sheet, ref):
        return self.X(sheet) + ref

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def tz(self, k): return self.n('tz', TZ, TZc, k, R0, TZ1)
    def jk(self, k): return self.n('jk', JK, JKc, k, R0, JK1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def lb(self, k): return self.n('lb', LB, LBc, k, R0, LB1)


class Cols:
    """column letters of a hidden 底稿 sheet, assigned in order; every column also gets a defined name <prefix>_<key>."""
    def __init__(self, sheet, prefix, n_rows):
        self.sheet, self.prefix, self.r1 = sheet, prefix, D0 + n_rows - 1
        self.m, self.i = {}, 1

    def add(self, key):
        self.m[key] = CL(self.i)
        self.i += 1
        return self.m[key]

    def __getitem__(self, k):
        return self.m[k]

    def nm(self, k):
        return nm(f'{self.prefix}_{k}', loc(self.sheet, self.m[k], D0, self.r1))


def hidden_names(ws, items, col_label='Y', col_value='Z', row0=2):
    """small helper cells (label in Y, value in Z, hidden) that get short names."""
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


# ===================================================================================== workbook
def build_report(wb, ext):
    NAMES.clear()
    ROWS.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    home_names(s[HOME], r)
    _dg(s[DG], r)
    _sbd(s[SBD], r)
    _wld(s[WLD], r)
    _zy(s[ZY], r)
    _lr(s[LR], r)
    _hzd(s[HZD], r)
    _sr(s[SR], r)
    _bs(s[BS], r)
    _cbh(s[CBH], r)
    _sy(s[SY], r)
    _sbz(s[SBZ], r)
    _ys(s[YS], r)
    _yf(s[YF], r)
    _cxd(s[CXD], r)
    _dz(s[DZ], r)
    guide82.build_guide(s[SM])
    _home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def home_names(ws, r):
    """首页 selectors (B4 年份, E4 月份) and derived cells (hidden Y/Z) with short names."""
    inp(ws, 4, 'B', 2026, INT)
    inp(ws, 4, 'E', 10, INT)
    dv_list(ws, '2024,2025,2026,2027,2028,2029,2030,2031,2032', 'B4')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'E4')
    nm('选年', f"'{HOME}'!$B$4")
    nm('选月', f"'{HOME}'!$E$4")
    jc = lambda row, c='B': r.at(JC, f'${c}${row}')
    hidden_names(ws, [
        ('本月', '=选年*100+选月', INT), ('年初月', '=选年*100+1', INT), ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=EOMONTH(DATE(选年,选月,1),0)', DATE), ('年初日', '=DATE(选年,1,1)', DATE),
        ('开账日', f'=N({jc(SET["open"])})', DATE), ('开账月', '=IF(开账日>0,YEAR(开账日)*100+MONTH(开账日),0)', INT),
        ('开账月序', f'=N({jc(SET["open"], "C")})', INT), ('本月序', '=选年*12+选月-1', INT), ('年初序', '=选年*12', INT),
        ('c_le', '="<="&本月', None), ('c_lty', '="<"&年初月', None), ('c_gey', '=">="&年初月', None), ('c_ltm', '="<"&本月', None),
        ('公司名称', f'={jc(SET["name"])}&""', None), ('制表', f'={jc(SET["maker"])}&""', None),
        ('按当月', f'=IF({jc(SET["basis"])}="{BASIS[1]}",1,0)', INT),
        ('月份名', '=选年&"年"&选月&"月"', None),
    ])


def net_f(fee, rent, maint, wall, t, k, rr):
    """我方应收（扣税点后）= 进出场费÷(1+税率) + 租金÷(1+税率)×分成 + 维保 + 附墙 − (租金+进出场费)×税点"""
    return f'{fee}/(1+{t})+{rent}*{k}/(1+{t})+{maint}+{wall}-({rent}+{fee})*{rr}'


# ===================================================================================== 产值底稿
DGc = Cols(DG, 'dg', N_CON)
BLK0 = None           # first column index of the monthly blocks


def dg_blk(m, comp):
    return CL(BLK0 + (m - 1) * 5 + COMPS.index(comp))


def _dg(ws, r):
    global BLK0
    C = DGc
    C.m, C.i = {}, 1
    ws['A1'] = '产值底稿（隐藏）：每个合同在首页年份每个月的在场天数、租金、维保、进出场费、附墙（首页月份以后为 0）；年前累计用公式直接算'
    base = [('k', '序号'), ('no', '合同编号'), ('ent', '合同主体'), ('eq', '设备编号'), ('type', '设备类型'), ('payer', '应收对象'),
            ('cust', '客户'), ('proj', '项目'), ('st', '起租(原)'), ('s', '起算日'), ('e', '停租日'), ('rent', '月租金'),
            ('fin', '进场费'), ('fout', '出场费'), ('wall', '附墙费'), ('maint', '维保费'), ('t', '增值税率'), ('kk', '我方分成'),
            ('r', '税点'), ('key', '月末在场'),
            ('e0', '年前止'), ('ok0', '年前有'), ('ms', '起月'), ('me', '止月'), ('ds', '起月天数'), ('de', '止月天数'),
            ('oda', '起月在场'), ('odb', '止月在场'), ('rent0', '年前租金'), ('maint0', '年前维保'), ('fee0', '年前进出场'),
            ('wall0', '年前附墙'), ('net0', '年前应收')]
    for k, h in base:
        head(ws, 5, C.add(k), h, helper=True)
    BLK0 = C.i
    for m in range(1, 13):
        for j, comp in enumerate(COMPS):
            cl = CL(BLK0 + (m - 1) * 5 + j)
            head(ws, 5, cl, comp, helper=True)
            h = head(ws, 4, cl, m, helper=True)
            h.number_format = MONTH_HDR
    C.i = BLK0 + 60
    b0, b1 = CL(BLK0), CL(BLK0 + 59)
    aggs = [('days_y', '本年天数'), ('rent_y', '本年租金'), ('maint_y', '本年维保'), ('fee_y', '本年进出场'), ('wall_y', '本年附墙'),
            ('net_y', '本年应收'), ('gross_y', '本年产值'), ('netM', '累计应收(月末)'),
            ('days_m', '本月天数'), ('rent_m', '本月租金'), ('maint_m', '本月维保'), ('fee_m', '本月进出场'), ('wall_m', '本月附墙'),
            ('net_m', '本月应收'), ('gross_m', '本月产值'),
            ('rent_w', '汇总租金'), ('maint_w', '汇总维保'), ('fee_w', '汇总进出场'), ('wall_w', '汇总附墙'), ('notax_w', '汇总不含税'),
            ('feerev_w', '汇总进出场收入'), ('rentrev_w', '汇总租金收入'), ('tax_w', '汇总税点'),
            ('days_d', '对账天数'), ('rent_d', '对账租金'), ('maint_d', '对账维保'), ('fee_d', '对账进出场'), ('wall_d', '对账附墙'),
            ('gross_d', '对账产值'), ('net_d', '对账应收'),
            ('rent_b', '对账前租金'), ('maint_b', '对账前维保'), ('fee_b', '对账前进出场'), ('wall_b', '对账前附墙'), ('net_b', '对账前应收'),
            ('dz_flag', '对账单'), ('dz_cnt', '对账序')]
    for k, h in aggs:
        head(ws, 5, C.add(k), h, helper=True)
    # month helpers on rows 2-3 of each block: 月初 月末 天数 除数 算不算
    for m in range(1, 13):
        L = [CL(BLK0 + (m - 1) * 5 + j) for j in range(5)]
        helper(ws, 2, L[0], f'=DATE(选年,{m},1)', DATE)
        helper(ws, 2, L[1], f'=EOMONTH(${L[0]}$2,0)', DATE)
        helper(ws, 2, L[2], f'=DAY(${L[1]}$2)', INT)
        helper(ws, 2, L[3], f'=IF(按当月=1,${L[2]}$2,30)', INT)
        helper(ws, 2, L[4], f'=IF({m}<=选月,1,0)', INT)
        for j, t in enumerate(['月初', '月末', '当月天数', '除数', '算']):
            helper(ws, 3, L[j], t)
    RRng = lambda rr: f'${b0}{rr}:${b1}{rr}'
    CR, MR = f'${b0}$5:${b1}$5', f'${b0}$4:${b1}$4'
    for i in range(1, N_CON + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        c = lambda k: f'${C[k]}{rr}'
        ht = lambda col_: r.at(HT, f'{col_}{er}')
        net = lambda fe, re, ma, wa: net_f(c(fe), c(re), c(ma), c(wa), c('t'), c('kk'), c('r'))

        def amt0(a):
            A = c(a)
            return (f'=IF({c("ok0")}=0,0,IF({c("oda")}={c("ds")},{A},ROUND({A}/IF(按当月=1,{c("ds")},30)*{c("oda")},2))'
                    f'+IF({c("ms")}={c("me")},0,IF({c("odb")}={c("de")},{A},ROUND({A}/IF(按当月=1,{c("de")},30)*{c("odb")},2))'
                    f'+({c("me")}-{c("ms")}-1)*{A}))')
        sumc = lambda comp, *crit: f'SUMIFS({RRng(rr)},{CR},"{comp}"' + ''.join(f',{MR},{x}' for x in crit) + ')'
        start_in = lambda lo, hi: f'AND({c("st")}>0,{c("st")}>=开账日,{c("st")}>={lo},{c("st")}<={hi})'
        f = {
            'k': i,
            'no': f'={ht("A")}&""', 'ent': f'={ht(HTc["ent_u"])}&""', 'eq': f'={ht("E")}&""', 'type': f'={ht(HTc["type"])}&""',
            'payer': f'={ht(HTc["payer"])}&""', 'cust': f'={ht("C")}&""', 'proj': f'={ht("D")}&""',
            'st': f'=IF(ISNUMBER({ht("F")}),{ht("F")},0)',
            's': f'=IF({c("st")}=0,{FAR},MAX({c("st")},开账日))',
            'e': f'=IF(ISNUMBER({ht("G")}),{ht("G")},{FAR})',
            'rent': f'=N({ht("H")})', 'fin': f'=N({ht("I")})', 'fout': f'=N({ht("J")})', 'wall': f'=N({ht("K")})',
            'maint': f'=N({ht("L")})', 't': f'=N({ht(HTc["vat"])})', 'kk': f'=N({ht(HTc["share"])})', 'r': f'=N({ht(HTc["pt"])})',
            'key': f'=IF(AND({c("eq")}<>"",{c("s")}<=月末,{c("e")}>=月末),{c("eq")}&"#1","")',
            'e0': f'=MIN({c("e")},年初日-1)',
            'ok0': f'=IF({c("s")}<={c("e0")},1,0)',
            'ms': f'=IF({c("ok0")}=1,YEAR({c("s")})*12+MONTH({c("s")}),0)',
            'me': f'=IF({c("ok0")}=1,YEAR({c("e0")})*12+MONTH({c("e0")}),0)',
            'ds': f'=IF({c("ok0")}=1,DAY(EOMONTH({c("s")},0)),30)',
            'de': f'=IF({c("ok0")}=1,DAY(EOMONTH({c("e0")},0)),30)',
            'oda': f'=IF({c("ok0")}=0,0,IF({c("ms")}={c("me")},{c("e0")}-{c("s")}+1,EOMONTH({c("s")},0)-{c("s")}+1))',
            'odb': f'=IF(OR({c("ok0")}=0,{c("ms")}={c("me")}),0,DAY({c("e0")}))',
            'rent0': amt0('rent'), 'maint0': amt0('maint'),
            'fee0': f'=IF(AND({c("st")}>0,{c("st")}>=开账日,{c("st")}<年初日),{c("fin")},0)'
                    f'+IF(AND({c("e")}>=开账日,{c("e")}<年初日),{c("fout")},0)',
            'wall0': f'=IF(AND({c("st")}>0,{c("st")}>=开账日,{c("st")}<年初日),{c("wall")},0)',
            'net0': '=' + net('fee0', 'rent0', 'maint0', 'wall0'),
        }
        for comp in COMPS:
            key = {'天数': 'days', '租金': 'rent', '维保': 'maint', '进出场费': 'fee', '附墙': 'wall'}[comp]
            f[f'{key}_y'] = '=' + sumc(comp)
            f[f'{key}_m'] = '=' + sumc(comp, '选月')
            if key != 'days':
                f[f'{key}_w'] = '=' + sumc(comp, '">="&汇总起', '"<="&汇总止')
                f[f'{key}_b'] = '=' + sumc(comp, '"<"&对账起')
            f[f'{key}_d'] = '=' + sumc(comp, '">="&对账起', '"<="&对账止')
        f['net_y'] = '=' + net('fee_y', 'rent_y', 'maint_y', 'wall_y')
        f['gross_y'] = f'={c("rent_y")}+{c("maint_y")}+{c("fee_y")}+{c("wall_y")}'
        f['netM'] = f'={c("net0")}+{c("net_y")}'
        f['net_m'] = '=' + net('fee_m', 'rent_m', 'maint_m', 'wall_m')
        f['gross_m'] = f'={c("rent_m")}+{c("maint_m")}+{c("fee_m")}+{c("wall_m")}'
        f['notax_w'] = f'=({c("rent_w")}+{c("fee_w")})/(1+{c("t")})'
        f['feerev_w'] = f'={c("fee_w")}/(1+{c("t")})'
        f['rentrev_w'] = f'={c("rent_w")}*{c("kk")}/(1+{c("t")})'
        f['tax_w'] = f'=({c("rent_w")}+{c("fee_w")})*{c("r")}'
        f['gross_d'] = f'={c("rent_d")}+{c("maint_d")}+{c("fee_d")}+{c("wall_d")}'
        f['net_d'] = '=' + net('fee_d', 'rent_d', 'maint_d', 'wall_d')
        f['net_b'] = '=' + net('fee_b', 'rent_b', 'maint_b', 'wall_b')
        f['dz_flag'] = (f'=IF(AND(对账单位<>"",{c("payer")}=对账单位,OR({c("days_d")}>0,ABS({c("gross_d")})>0.005,'
                        f'ABS({c("net_d")})>0.005)),1,0)')
        f['dz_cnt'] = f'={c("dz_flag")}' if i == 1 else f'=${C["dz_cnt"]}{rr - 1}+{c("dz_flag")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
        for m in range(1, 13):
            L = [CL(BLK0 + (m - 1) * 5 + j) for j in range(5)]
            d = f'{L[0]}{rr}'
            helper(ws, rr, L[0], f'=IF(${L[4]}$2=0,0,MAX(0,MIN({c("e")},${L[1]}$2)-MAX({c("s")},${L[0]}$2)+1))')
            for j, a in ((1, 'rent'), (2, 'maint')):
                helper(ws, rr, L[j], f'=IF({d}=0,0,IF({d}=${L[2]}$2,{c(a)},ROUND({c(a)}/${L[3]}$2*{d},2)))')
            helper(ws, rr, L[3], f'=IF(${L[4]}$2=0,0,IF({start_in(f"${L[0]}$2", f"${L[1]}$2")},{c("fin")},0)'
                                 f'+IF(AND({c("e")}>=开账日,{c("e")}>=${L[0]}$2,{c("e")}<=${L[1]}$2),{c("fout")},0))')
            helper(ws, rr, L[4], f'=IF(${L[4]}$2=0,0,IF({start_in(f"${L[0]}$2", f"${L[1]}$2")},{c("wall")},0))')
    for k in C.m:
        C.nm(k)
    widths(ws, {C['no']: 10, C['ent']: 12, C['payer']: 12, C['proj']: 12})


def dg_month(m, comp):
    """one month's column of 产值底稿 (all contracts)"""
    return loc(DG, dg_blk(m, comp), D0, D0 + N_CON - 1)


# ===================================================================================== 设备底稿
SBc2 = Cols(SBD, 'sb', N_EQ)


def _sbd(ws, r):
    C = SBc2
    C.m, C.i = {}, 1
    zj, fy, tz = r.zj, r.fy, r.tz
    ws['A1'] = '设备底稿（隐藏）：每台设备的折旧（按月）、月末和年初在册的原值、累计折旧、处置，月末在哪个项目，本月、本年在场天数和收益'
    keys = [('k', '序号'), ('no', '设备编号'), ('name', '设备名称'), ('type', '设备类型'), ('model', '型号规格'), ('serial', '出厂编号'),
            ('buy', '购置日期'), ('cost', '原值'), ('salv_rate', '净残值率'), ('salv', '净残值'), ('years', '年限'), ('mdep', '月折旧'),
            ('ydep', '年折旧'), ('use', '投入使用'), ('manual', '手工状态'), ('disp', '处置日期'), ('disp_amt', '处置价款'), ('note', '备注'),
            ('base', '开账已提'), ('s0', '起提序'), ('n', '月数'), ('last', '末月序'), ('adj', '末月差额'), ('end', '止提序'),
            ('di', '处置序'), ('cum_disp', '处置时累计'), ('acq', '购置序'),
            ('act', '计入'), ('cumA', '年初累计'), ('cumM', '月末累计'), ('dep_m', '本月折旧'), ('dep_y', '本年折旧'),
            ('heldM', '月末在册'), ('heldA', '年初在册'), ('costM', '月末原值'), ('accM', '月末累计折旧'), ('costA', '年初原值'),
            ('accA', '年初累计折旧'), ('disp_ym', '处置年月'), ('disp_pl', '处置损益'), ('dispM', '处置款(月末)'), ('dispA', '处置款(年初)'),
            ('newM', '开账后购置(月末)'), ('newA', '开账后购置(年初)'), ('pos', '月末合同行'), ('proj', '所在项目'), ('cust', '客户'),
            ('status', '状态'), ('days_m', '本月天数'), ('days_y', '本年天数'), ('gross_m', '本月产值'), ('gross_y', '本年产值'),
            ('rev_m', '本月收入'), ('rev_y', '本年收入'), ('cost_m', '本月直接成本'), ('cost_y', '本年直接成本'),
            ('avail_m', '本月可用天数'), ('avail_y', '本年可用天数'), ('show', '列出'), ('cnt', '列出序')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    dg = DGc.nm
    for i in range(1, N_EQ + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        c = lambda k: f'${C[k]}{rr}'
        sb = lambda col_: r.at(SB, f'{col_}{er}')
        no = c('no')

        def cumf(X):
            return (f'=IF({c("act")}=0,0,{c("base")}+{c("mdep")}*MAX(0,MIN({X},{c("end")})-{c("s0")}+1)*({c("n")}>0)'
                    f'+IF(AND({c("n")}>0,{c("last")}<={X},{c("last")}<={c("di")}),{c("adj")},0))')
        ycrit = lambda ym_name: f'{ym_name},c_gey,{ym_name},c_le'
        f = {
            'k': i, 'no': f'={sb("A")}&""', 'name': f'={sb("B")}&""', 'type': f'={sb("C")}&""', 'model': f'={sb("D")}&""',
            'serial': f'={sb("E")}&""', 'buy': f'=IF(ISNUMBER({sb("F")}),{sb("F")},"")', 'cost': f'=N({sb("G")})',
            'salv_rate': f'=N({sb("H")})', 'salv': f'=N({sb(SBc["salv"])})', 'years': f'=N({sb("I")})',
            'mdep': f'=N({sb(SBc["mdep"])})', 'ydep': f'=N({sb(SBc["ydep"])})', 'use': f'=IF(ISNUMBER({sb("J")}),{sb("J")},"")',
            'manual': f'={sb("L")}&""', 'disp': f'=IF(ISNUMBER({sb("M")}),{sb("M")},"")', 'disp_amt': f'=N({sb("N")})',
            'note': f'={sb("O")}&""',
        }
        for k, ek in (('base', 'base'), ('s0', 's0'), ('n', 'n'), ('last', 'last'), ('adj', 'last_adj'), ('end', 'end'), ('di', 'disp_i'),
                      ('cum_disp', 'cum_disp'), ('acq', 'acq')):
            f[k] = f'=N({sb(SBc[ek])})'
        f.update({
            'act': f'=IF(AND({no}<>"",{c("cost")}>0,{c("acq")}>0,{c("di")}>=开账月序),1,0)',
            'cumA': cumf('年初序-1'), 'cumM': cumf('本月序'),
            'dep_m': f'=IF({c("act")}=0,0,IF(AND({c("n")}>0,{c("s0")}<=本月序,{c("end")}>=本月序),{c("mdep")},0)'
                     f'+IF(AND({c("n")}>0,{c("last")}=本月序,{c("last")}<={c("di")}),{c("adj")},0))',
            'dep_y': f'={c("cumM")}-{c("cumA")}',
            'heldM': f'=IF(AND({c("act")}=1,{c("acq")}<=本月序,{c("di")}>本月序),1,0)',
            'heldA': f'=IF(AND({c("act")}=1,{c("acq")}<=年初序-1,{c("di")}>年初序-1),1,0)',
            'costM': f'={c("cost")}*{c("heldM")}', 'accM': f'={c("cumM")}*{c("heldM")}',
            'costA': f'={c("cost")}*{c("heldA")}', 'accA': f'={c("cumA")}*{c("heldA")}',
            'disp_ym': f'=IF(AND({c("act")}=1,{c("di")}<{FAR}),INT({c("di")}/12)*100+MOD({c("di")},12)+1,"")',
            'disp_pl': f'=IF({c("disp_ym")}="",0,{c("disp_amt")}-({c("cost")}-{c("cum_disp")}))',
            'dispM': f'=IF(AND({c("act")}=1,{c("di")}<=本月序),{c("disp_amt")},0)',
            'dispA': f'=IF(AND({c("act")}=1,{c("di")}<=年初序-1),{c("disp_amt")},0)',
            'newM': f'=IF(AND({c("act")}=1,{c("acq")}>=开账月序,{c("acq")}<=本月序),{c("cost")},0)',
            'newA': f'=IF(AND({c("act")}=1,{c("acq")}>=开账月序,{c("acq")}<=年初序-1),{c("cost")},0)',
            'pos': f'=IF({no}="",0,IFERROR(MATCH({no}&"#1",{dg("key")},0),0))',
            'proj': f'=IF({c("pos")}=0,"",INDEX({dg("proj")},{c("pos")})&"")',
            'cust': f'=IF({c("pos")}=0,"",INDEX({dg("cust")},{c("pos")})&"")',
            'status': f'=IF({no}="","",IF({c("act")}=0,"（不计）",IF({c("di")}<=本月序,"已处置",IF({c("acq")}>本月序,"未购置",'
                      f'IF({c("manual")}<>"",{c("manual")},IF({c("pos")}>0,"使用中","闲置"))))))',
            'days_m': f'=IF({no}="",0,SUMIFS({dg("days_m")},{dg("eq")},{no}))',
            'days_y': f'=IF({no}="",0,SUMIFS({dg("days_y")},{dg("eq")},{no}))',
            'gross_m': f'=IF({no}="",0,SUMIFS({dg("gross_m")},{dg("eq")},{no})+SUMIFS({tz("amt")},{tz("eq")},{no},{tz("ym")},本月))',
            'gross_y': f'=IF({no}="",0,SUMIFS({dg("gross_y")},{dg("eq")},{no})+SUMIFS({tz("amt")},{tz("eq")},{no},{ycrit(tz("ym"))}))',
            'rev_m': f'=IF({no}="",0,SUMIFS({dg("net_m")},{dg("eq")},{no})+SUMIFS({tz("net")},{tz("eq")},{no},{tz("ym")},本月))',
            'rev_y': f'=IF({no}="",0,SUMIFS({dg("net_y")},{dg("eq")},{no})+SUMIFS({tz("net")},{tz("eq")},{no},{ycrit(tz("ym"))}))',
            'cost_m': f'=IF({no}="",0,SUMIFS({zj("out")},{zj("eq_u")},{no},{zj("type")},"成本",{zj("ym")},本月)'
                      f'-SUMIFS({zj("inc")},{zj("eq_u")},{no},{zj("type")},"成本",{zj("ym")},本月)'
                      f'+SUMIFS({fy("amt")},{fy("eq_u")},{no},{fy("type")},"成本",{fy("ym")},本月))',
            'cost_y': f'=IF({no}="",0,SUMIFS({zj("out")},{zj("eq_u")},{no},{zj("type")},"成本",{ycrit(zj("ym"))})'
                      f'-SUMIFS({zj("inc")},{zj("eq_u")},{no},{zj("type")},"成本",{ycrit(zj("ym"))})'
                      f'+SUMIFS({fy("amt")},{fy("eq_u")},{no},{fy("type")},"成本",{ycrit(fy("ym"))}))',
            'avail_m': f'=IF({c("act")}=0,0,MAX(0,MIN(月末,IF({c("disp")}="",{FAR},{c("disp")}))-MAX(月初,开账日,N({c("buy")}))+1))',
            'avail_y': f'=IF({c("act")}=0,0,MAX(0,MIN(月末,IF({c("disp")}="",{FAR},{c("disp")}))-MAX(年初日,开账日,N({c("buy")}))+1))',
            'show': f'=IF(AND({c("act")}=1,{c("di")}>=年初序,{c("acq")}<=本月序),1,0)',
            'cnt': f'={c("show")}' if i == 1 else f'=${C["cnt"]}{rr - 1}+{c("show")}',
        })
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)


def dep_month(X):
    """depreciation of month index X (all equipment), same rule as 设备台账: 月折旧额 from 起提月 to 止提月, 末月差额 in the last month"""
    s = SBc2.nm
    return (f'SUMPRODUCT({s("act")},{s("mdep")},({s("n")}>0)*({s("s0")}<={X})*({s("end")}>={X}))'
            f'+SUMPRODUCT({s("act")},{s("adj")},({s("n")}>0)*({s("last")}={X})*({s("last")}<={s("di")}))')


# ===================================================================================== 往来底稿
WLc2 = Cols(WLD, 'wl', N_WL)


def _wld(ws, r):
    C = WLc2
    C.m, C.i = {}, 1
    zj, fy, tz = r.zj, r.fy, r.tz
    dg = DGc.nm
    ws['A1'] = '往来底稿（隐藏）：每个往来单位的应收（合同产值扣税点后＋产值调整－收款）、应付（费用登记－付款）、其他往来，年初和月末；名称重复的只算第一个'
    keys = [('k', '序号'), ('name', '名称'), ('kind', '类型'), ('first', '第一个'), ('ar0', '期初应收'), ('ap0', '期初应付'), ('ot0', '期初其他'),
            ('ar_A', '应收年初'), ('ar_M', '应收月末'), ('ar_add_y', '本年应收'), ('ar_rec_y', '本年收款'), ('ar_add_m', '本月应收'),
            ('ar_rec_m', '本月收款'), ('ap_A', '应付年初'), ('ap_M', '应付月末'), ('ap_add_y', '本年应付'), ('ap_pay_y', '本年付款'),
            ('ap_add_m', '本月应付'), ('ap_pay_m', '本月付款'), ('ot_A', '其他年初'), ('ot_M', '其他月末'), ('ot_chg_y', '本年其他'),
            ('ar_show', '应收列出'), ('ar_cnt', '应收序'), ('ap_show', '应付列出'), ('ap_cnt', '应付序')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    yc = lambda ym_name: f'{ym_name},c_gey,{ym_name},c_le'
    for i in range(1, N_WL + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        c = lambda k: f'${C[k]}{rr}'
        wl = lambda col_: r.at(WL, f'{col_}{er}')
        p = c('name')
        g = lambda body: f'IF({c("first")}=0,0,{body})'
        rec = lambda crit: f'SUMIFS({zj("net")},{zj("type")},"收款",{zj("party")},{p},{crit})'
        pay = lambda crit: f'SUMIFS({zj("net")},{zj("type")},"付款",{zj("party")},{p},{crit})'
        oth = lambda crit: f'SUMIFS({zj("net")},{zj("type")},"往来",{zj("party")},{p},{crit})'
        tzn = lambda crit: f'SUMIFS({tz("net")},{tz("payer")},{p},{crit})'
        fya = lambda crit: f'SUMIFS({fy("amt")},{fy("party")},{p},{crit})'
        f = {
            'k': i, 'name': f'={wl("A")}&""', 'kind': f'={wl("B")}&""',
            'first': f'=IF({p}="",0,IF(COUNTIF(${C["name"]}$5:{C["name"]}{rr - 1},{p})=0,1,0))',
            'ar0': f'=N({wl("E")})', 'ap0': f'=N({wl("F")})', 'ot0': f'=N({wl("G")})',
            'ar_A': f'={c("ar0")}+' + g(f'SUMIFS({dg("net0")},{dg("payer")},{p})+{tzn(tz("ym") + ",c_lty")}-{rec(zj("ym") + ",c_lty")}'),
            'ar_M': f'={c("ar0")}+' + g(f'SUMIFS({dg("netM")},{dg("payer")},{p})+{tzn(tz("ym") + ",c_le")}-{rec(zj("ym") + ",c_le")}'),
            'ar_add_y': '=' + g(f'SUMIFS({dg("net_y")},{dg("payer")},{p})+{tzn(yc(tz("ym")))}'),
            'ar_rec_y': '=' + g(rec(yc(zj('ym')))),
            'ar_add_m': '=' + g(f'SUMIFS({dg("net_m")},{dg("payer")},{p})+{tzn(tz("ym") + ",本月")}'),
            'ar_rec_m': '=' + g(rec(zj('ym') + ',本月')),
            'ap_A': f'={c("ap0")}+' + g(f'{fya(fy("ym") + ",c_lty")}+{pay(zj("ym") + ",c_lty")}'),
            'ap_M': f'={c("ap0")}+' + g(f'{fya(fy("ym") + ",c_le")}+{pay(zj("ym") + ",c_le")}'),
            'ap_add_y': '=' + g(fya(yc(fy('ym')))),
            'ap_pay_y': '=-' + g(pay(yc(zj('ym')))),
            'ap_add_m': '=' + g(fya(fy('ym') + ',本月')),
            'ap_pay_m': '=-' + g(pay(zj('ym') + ',本月')),
            'ot_A': f'={c("ot0")}-' + g(oth(zj('ym') + ',c_lty')),
            'ot_M': f'={c("ot0")}-' + g(oth(zj('ym') + ',c_le')),
            'ot_chg_y': '=-' + g(oth(yc(zj('ym')))),
            'ar_show': '=IF(OR(' + ','.join(f'ABS({c(k)})>0.005' for k in ('ar_A', 'ar_M', 'ar_add_y', 'ar_rec_y')) + '),1,0)',
            'ap_show': '=IF(OR(' + ','.join(f'ABS({c(k)})>0.005' for k in ('ap_A', 'ap_M', 'ap_add_y', 'ap_pay_y', 'ot_A', 'ot_M', 'ot_chg_y')) + '),1,0)',
        }
        f['ar_cnt'] = f'={c("ar_show")}' if i == 1 else f'=${C["ar_cnt"]}{rr - 1}+{c("ar_show")}'
        f['ap_cnt'] = f'={c("ap_show")}' if i == 1 else f'=${C["ap_cnt"]}{rr - 1}+{c("ap_show")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)
    # totals of everything (also rows whose 往来单位 is blank or not in the list): the difference is 待查
    w = C.nm
    tot = [
        ('ar_tot_A', f'=SUM({w("ar0")})+SUM({dg("net0")})+SUMIFS({tz("net")},{tz("ym")},c_lty)-SUMIFS({zj("net")},{zj("type")},"收款",{zj("ym")},c_lty)'),
        ('ar_tot_M', f'=SUM({w("ar0")})+SUM({dg("netM")})+SUMIFS({tz("net")},{tz("ym")},c_le)-SUMIFS({zj("net")},{zj("type")},"收款",{zj("ym")},c_le)'),
        ('ar_tot_add_y', f'=SUM({dg("net_y")})+SUMIFS({tz("net")},{yc(tz("ym"))})'),
        ('ar_tot_rec_y', f'=SUMIFS({zj("net")},{zj("type")},"收款",{yc(zj("ym"))})'),
        ('ar_tot_add_m', f'=SUM({dg("net_m")})+SUMIFS({tz("net")},{tz("ym")},本月)'),
        ('ar_tot_rec_m', f'=SUMIFS({zj("net")},{zj("type")},"收款",{zj("ym")},本月)'),
        ('ap_tot_A', f'=SUM({w("ap0")})+SUMIFS({fy("amt")},{fy("ym")},c_lty)+SUMIFS({zj("net")},{zj("type")},"付款",{zj("ym")},c_lty)'),
        ('ap_tot_M', f'=SUM({w("ap0")})+SUMIFS({fy("amt")},{fy("ym")},c_le)+SUMIFS({zj("net")},{zj("type")},"付款",{zj("ym")},c_le)'),
        ('ap_tot_add_y', f'=SUMIFS({fy("amt")},{yc(fy("ym"))})'),
        ('ap_tot_pay_y', f'=-SUMIFS({zj("net")},{zj("type")},"付款",{yc(zj("ym"))})'),
        ('ap_tot_add_m', f'=SUMIFS({fy("amt")},{fy("ym")},本月)'),
        ('ap_tot_pay_m', f'=-SUMIFS({zj("net")},{zj("type")},"付款",{zj("ym")},本月)'),
        ('ot_tot_A', f'=SUM({w("ot0")})-SUMIFS({zj("net")},{zj("type")},"往来",{zj("ym")},c_lty)'),
        ('ot_tot_M', f'=SUM({w("ot0")})-SUMIFS({zj("net")},{zj("type")},"往来",{zj("ym")},c_le)'),
        ('ot_tot_chg_y', f'=-SUMIFS({zj("net")},{zj("type")},"往来",{yc(zj("ym"))})'),
    ]
    for i, (k, fml) in enumerate(tot):
        col_ = CL(C.i + 1 + i)
        helper(ws, 4, col_, k)
        helper(ws, 5, col_, fml, MONEY)
        nm(k, f"'{WLD}'!${col_}$5")
    base = len(tot)
    unas = [('u_ar_A', 'ar_tot_A', 'ar_A'), ('u_ar_M', 'ar_tot_M', 'ar_M'), ('u_ap_A', 'ap_tot_A', 'ap_A'), ('u_ap_M', 'ap_tot_M', 'ap_M'),
            ('u_ot_A', 'ot_tot_A', 'ot_A'), ('u_ot_M', 'ot_tot_M', 'ot_M')]
    for i, (k, t, col_k) in enumerate(unas):
        col_ = CL(C.i + 1 + base + i)
        helper(ws, 4, col_, k)
        helper(ws, 5, col_, f'={t}-SUM({w(col_k)})', MONEY)
        nm(k, f"'{WLD}'!${col_}$5")


# ===================================================================================== 资金月报
ZY0 = 5


def _zy(ws, r):
    zj = r.zj
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 资金月报（每个账户的月初、收支、转账、月末；年份、月份见首页）', 'M')
    note(ws, '数来自资金流水。收入、支出不含内部转账；转入、转出是自己账户之间互转。个人代付账户的余额为负＝公司欠他（资产负债表算其他应付款），为正算其他应收款；'
             '其他账户合计＝资产负债表的货币资金。账户名称重复的，流水只算在第一个。', 'M', height=48)
    widths(ws, {'A': 14, 'B': 9, 'C': 7, 'D': 13, 'E': 13, 'F': 13, 'G': 13, 'H': 12, 'I': 12, 'J': 13, 'K': 13, 'L': 13, 'M': 30})
    ws.freeze_panes = 'B5'
    heads(ws, 4, 'A', ['账户', '类型', '公/私', '年初余额', '月初余额', '本月收入', '本月支出', '本月转入', '本月转出', '月末余额',
                       '本年收入', '本年支出', '备注'], height=30)
    head(ws, 4, 'O', '第一个', helper=True)
    yc = f'{zj("ym")},c_gey,{zj("ym")},c_le'
    for i in range(N_ACC):
        rr = ZY0 + i
        a = f'$A{rr}'
        jc = lambda key: r.at(JC, f'${ACCc[key]}${ACC0 + i}')
        auto(ws, rr, 'A', f'={jc("name")}&""')
        auto(ws, rr, 'B', f'={jc("type")}&""')
        auto(ws, rr, 'C', f'={jc("pub")}&""')
        helper(ws, rr, 'O', f'=IF({a}="",0,IF(COUNTIF($A$4:A{rr - 1},{a})=0,1,0))', INT)
        fo = f'$O{rr}'

        def bal(crit):
            return (f'=N({jc("open")})+{fo}*(SUMIFS({zj("inc")},{zj("acct")},{a},{zj("ym")},{crit})-SUMIFS({zj("out")},{zj("acct")},{a},{zj("ym")},{crit})'
                    f'+SUMIFS({zj("out")},{zj("peer")},{a},{zj("type")},"内部转账",{zj("ym")},{crit})'
                    f'-SUMIFS({zj("inc")},{zj("peer")},{a},{zj("type")},"内部转账",{zj("ym")},{crit}))')
        auto(ws, rr, 'D', bal('c_lty'), MONEY)
        auto(ws, rr, 'E', bal('c_ltm'), MONEY)
        auto(ws, rr, 'F', f'={fo}*SUMIFS({zj("inc")},{zj("acct")},{a},{zj("type")},"<>内部转账",{zj("ym")},本月)', MONEY)
        auto(ws, rr, 'G', f'={fo}*SUMIFS({zj("out")},{zj("acct")},{a},{zj("type")},"<>内部转账",{zj("ym")},本月)', MONEY)
        auto(ws, rr, 'H', f'={fo}*(SUMIFS({zj("inc")},{zj("acct")},{a},{zj("type")},"内部转账",{zj("ym")},本月)'
                          f'+SUMIFS({zj("out")},{zj("peer")},{a},{zj("type")},"内部转账",{zj("ym")},本月))', MONEY)
        auto(ws, rr, 'I', f'={fo}*(SUMIFS({zj("out")},{zj("acct")},{a},{zj("type")},"内部转账",{zj("ym")},本月)'
                          f'+SUMIFS({zj("inc")},{zj("peer")},{a},{zj("type")},"内部转账",{zj("ym")},本月))', MONEY)
        auto(ws, rr, 'J', bal('c_le'), MONEY)
        auto(ws, rr, 'K', f'={fo}*SUMIFS({zj("inc")},{zj("acct")},{a},{zj("type")},"<>内部转账",{yc})', MONEY)
        auto(ws, rr, 'L', f'={fo}*SUMIFS({zj("out")},{zj("acct")},{a},{zj("type")},"<>内部转账",{yc})', MONEY)
        auto(ws, rr, 'M', f'=IF({a}="","",IF({fo}=0,"名称重复了（流水只算在第一个）",IF($B{rr}="个人代付",'
                          f'IF($J{rr}<0,"公司欠他（其他应付款）",IF($J{rr}>0,"他欠公司（其他应收款）","")),IF(AND($J{rr}<0,$B{rr}<>""),"余额为负，请检查",""))))')
    cf_bad(ws, f'M{ZY0}:M{ZY0 + N_ACC - 1}', f'LEFT($M{ZY0},2)="名称"')
    last = ZY0 + N_ACC - 1
    ROWS['zy_total'] = t = last + 1
    total(ws, t, 'A', '合计')
    for c in 'BCM':
        total(ws, t, c)
    for c in 'DEFGHIJKL':
        total(ws, t, c, f'=SUM({c}{ZY0}:{c}{last})', MONEY)
    plain(ws, t + 1, 'A', '其中：货币资金')
    plain(ws, t + 2, 'A', '　　　个人代付')
    for c in 'DEJ':
        auto(ws, t + 1, c, f'=SUMIFS({c}{ZY0}:{c}{last},$B${ZY0}:$B${last},"<>个人代付")', MONEY)
        auto(ws, t + 2, c, f'=SUMIFS({c}{ZY0}:{c}{last},$B${ZY0}:$B${last},"个人代付")', MONEY)
    ws.column_dimensions['O'].hidden = True
    rg = lambda c: f"'{ZY}'!${c}${ZY0}:${c}${last}"
    nm('zy_type', rg('B'))
    nm('zy_A', rg('D'))
    nm('zy_M', rg('J'))
    nm('zy_first', rg('O'))
    nm('zy_name', rg('A'))


# ===================================================================================== 利润表
def _lr(ws, r):
    zj, fy, tz, lb = r.zj, r.fy, r.tz, r.lb
    dg = DGc.nm
    sb = SBc2.nm
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 利润表（损益表，按月；年份、月份见首页）', 'O')
    note(ws, '收入来自租赁合同（每月按在场天数自动算）和产值调整：本公司签的合同产值全部是我方收入；合作方签的，进出场费、租金先除以(1＋增值税率)，租金再乘我方分成，'
             '维保、附墙全额，最后扣应付税点＝(租金＋进出场费)×(基础税点＋多扣点数)。成本：设备折旧（设备台账自动算）＋资金流水、费用登记里类型是「成本」的类别；'
             '期间费用＝类型是「费用」的类别；其他收支＝类型是「收入」的类别、卖设备的处置损益。首页月份以后的月份不显示。', 'O', height=72)
    widths(ws, {'A': 34, 'N': 14, 'O': 9, 'Q': 4})
    for c in MCOLS:
        ws.column_dimensions[c].width = 11.5
    ws.freeze_panes = 'B5'
    head(ws, 4, 'A', '项目')
    for m, c in enumerate(MCOLS, 1):
        h = head(ws, 4, c, m)
        h.number_format = MONTH_HDR
    head(ws, 4, 'N', '本年累计\n(1～选月)')
    head(ws, 4, 'O', '占收入%')
    ws.row_dimensions[4].height = 30
    row = 5
    pct_rows = []

    def sec(text):
        nonlocal row
        c = ws.cell(row, 1, text)
        c.font = F_SECTION
        row += 1

    def line(label, fn, kind='auto', key=None, indent=1, pct=True):
        nonlocal row
        put = total if kind == 'total' else auto
        if kind == 'total':
            total(ws, row, 'A', label)
        else:
            c = auto(ws, row, 'A', label)
            c.alignment = Alignment(indent=indent, vertical='center')
        for m, cl in enumerate(MCOLS, 1):
            put(ws, row, cl, f'=IF({m}>选月,"",{fn(cl, m)})', MONEY)
        put(ws, row, 'N', f'=SUM(B{row}:M{row})', MONEY)
        if pct:
            pct_rows.append((row, put))
        if key:
            ROWS[key] = row
        row += 1
        return row - 1

    ym = lambda m: f'(选年*100+{m})'
    tzi = lambda col_k, item, m: f'SUMIFS({tz(col_k)},{tz("item")},"{item}",{tz("ym")},{ym(m)})'
    sec('一、营业收入')
    r0 = row
    line('进出场费收入', lambda c, m: f'SUMPRODUCT({dg_month(m, "进出场费")}/(1+{dg("t")}))+{tzi("rev", "进出场费", m)}', key='lr_fee')
    line('租金收入（扣增值税、按分成）', lambda c, m: f'SUMPRODUCT({dg_month(m, "租金")}*{dg("kk")}/(1+{dg("t")}))+{tzi("rev", "租金", m)}', key='lr_rent')
    line('维保收入', lambda c, m: f'SUM({dg_month(m, "维保")})+{tzi("rev", "维保", m)}', key='lr_maint')
    line('附墙收入', lambda c, m: f'SUM({dg_month(m, "附墙")})+{tzi("rev", "附墙", m)}', key='lr_wall')
    line('其他额外收入（产值调整）', lambda c, m: f'SUMIFS({tz("oth")},{tz("ym")},{ym(m)})', key='lr_oth')
    line('收入合计', lambda c, m: f'SUM({c}{r0}:{c}{row - 1})', 'total', key='lr_rev')
    line('减：应付税点', lambda c, m: f'SUMPRODUCT(({dg_month(m, "租金")}+{dg_month(m, "进出场费")})*{dg("r")})'
                                     f'+SUMIFS({tz("tax")},{tz("ym")},{ym(m)})', key='lr_tax')
    line('扣除税点后收入合计', lambda c, m: f'{c}{ROWS["lr_rev"]}-{c}{ROWS["lr_tax"]}', 'total', key='lr_net')

    def slots(type_, n, sign, key_prefix):
        rows_ = []
        for k in range(1, n + 1):
            rr = row
            nmref = f'$P{rr}'
            helper(ws, rr, 'P', f'=IFERROR(INDEX({lb("name")},MATCH("{type_}#{k}",{lb("key")},0))&"","")')

            def fn(c, m, rr=rr, nmref=nmref):
                zpart = (f'SUMIFS({zj("out")},{zj("cat")},{nmref},{zj("type")},"{type_}",{zj("ym")},{ym(m)})'
                         f'-SUMIFS({zj("inc")},{zj("cat")},{nmref},{zj("type")},"{type_}",{zj("ym")},{ym(m)})')
                if type_ == '收入':
                    return f'IF({nmref}="",0,-({zpart}))'
                return f'IF({nmref}="",0,{zpart}+SUMIFS({fy("amt")},{fy("cat")},{nmref},{fy("type")},"{type_}",{fy("ym")},{ym(m)}))'
            line(f'=$P{rr}', fn, key=f'{key_prefix}{k}')
            rows_.append(rr)
        return rows_

    def total_type(type_, m):
        zpart = (f'SUMIFS({zj("out")},{zj("type")},"{type_}",{zj("ym")},{ym(m)})'
                 f'-SUMIFS({zj("inc")},{zj("type")},"{type_}",{zj("ym")},{ym(m)})')
        if type_ == '收入':
            return f'-({zpart})'
        return f'{zpart}+SUMIFS({fy("amt")},{fy("type")},"{type_}",{fy("ym")},{ym(m)})'

    sec('二、营业成本')
    r1 = row
    line('设备折旧', lambda c, m: dep_month(f'(选年*12+{m - 1})'), key='lr_dep')
    s_rows = slots('成本', N_COST, 1, 'lr_cost_')
    line('其他成本类别（超出上面的）', lambda c, m: f'{total_type("成本", m)}-SUM({c}{s_rows[0]}:{c}{s_rows[-1]})', key='lr_cost_x')
    line('成本合计', lambda c, m: f'SUM({c}{r1}:{c}{row - 1})', 'total', key='lr_cost')
    line('三、毛利（扣除税点后收入－成本）', lambda c, m: f'{c}{ROWS["lr_net"]}-{c}{ROWS["lr_cost"]}', 'total', key='lr_gross')
    sec('四、期间费用')
    r2 = row
    e_rows = slots('费用', N_EXP, 1, 'lr_exp_')
    line('其他费用类别（超出上面的）', lambda c, m: f'{total_type("费用", m)}-SUM({c}{e_rows[0]}:{c}{e_rows[-1]})', key='lr_exp_x')
    line('期间费用合计', lambda c, m: f'SUM({c}{r2}:{c}{row - 1})', 'total', key='lr_exp')
    sec('五、其他收支（收入为正）')
    r3 = row
    i_rows = slots('收入', N_INC, -1, 'lr_inc_')
    line('其他收入类别（超出上面的）', lambda c, m: f'{total_type("收入", m)}-SUM({c}{i_rows[0]}:{c}{i_rows[-1]})', key='lr_inc_x')
    line('设备处置损益', lambda c, m: f'SUMIFS({sb("disp_pl")},{sb("disp_ym")},{ym(m)})', key='lr_disp')
    line('费用登记类别不对的（请改类别）', lambda c, m: f'-(SUMIFS({fy("amt")},{fy("ym")},{ym(m)})-SUMIFS({fy("amt")},{fy("type")},"成本",{fy("ym")},{ym(m)})'
                                                  f'-SUMIFS({fy("amt")},{fy("type")},"费用",{fy("ym")},{ym(m)}))', key='lr_fybad')
    line('其他收支合计', lambda c, m: f'SUM({c}{r3}:{c}{row - 1})', 'total', key='lr_other')
    line('六、利润（毛利－期间费用＋其他收支）', lambda c, m: f'{c}{ROWS["lr_gross"]}-{c}{ROWS["lr_exp"]}+{c}{ROWS["lr_other"]}', 'total',
         key='lr_profit')
    cf_bad(ws, f'B{ROWS["lr_profit"]}:N{ROWS["lr_profit"]}', f'N(B{ROWS["lr_profit"]})<0')
    row += 1
    sec('参考（不计入上面的利润）')
    line('产值（租金＋进出场费＋维保＋附墙，含税，含产值调整）',
         lambda c, m: '+'.join(f'SUM({dg_month(m, x)})' for x in ('租金', '进出场费', '维保', '附墙')) + f'+SUMIFS({tz("amt")},{tz("ym")},{ym(m)})',
         key='lr_output', pct=False)
    line('不含税产值（(租金＋进出场费)÷(1＋增值税率)）',
         lambda c, m: f'SUMPRODUCT(({dg_month(m, "租金")}+{dg_month(m, "进出场费")})/(1+{dg("t")}))+SUMIFS({tz("notax")},{tz("ym")},{ym(m)})',
         key='lr_notax', pct=False)
    line('设备在场天数合计', lambda c, m: f'SUM({dg_month(m, "天数")})', key='lr_days', pct=False)
    for c in MCOLS + ['N']:
        ws[f'{c}{ROWS["lr_days"]}'].number_format = '#,##0;-#,##0;"-"'
    base = ROWS['lr_net']
    for rr, put in pct_rows:
        put(ws, rr, 'O', f'=IF(N($N${base})=0,"",N{rr}/$N${base})', PCT)
    ws.column_dimensions['P'].hidden = True


# ===================================================================================== 汇总底稿 (rows of 收入汇总)
HZ_VALS = ['进出场费产值', '租金产值', '不含税产值', '进出场费收入', '维保收入', '附墙收入', '不含税产值剩余租金\n（分成后）收入', '其他额外收入',
           '收入合计', '应付税点\n（基础税点＋多扣点数）', '扣除税点后合计']
HZ_V0 = 7            # column G: first value column of 汇总底稿


def _hzd(ws, r):
    tz = r.tz
    dg = DGc.nm
    ws['A1'] = '汇总底稿（隐藏）：收入汇总每一行（设备类型 × 合同主体、小计、合计）的数，有数的才列出来'
    heads(ws, 5, 'A', ['种类', '类型序', '主体序', '设备类型', '合同主体', '主体类型'] + HZ_VALS + ['备注', '列出', '列出序', '序号显示', '类型显示', '主体显示'])
    V = [CL(HZ_V0 + j) for j in range(11)]
    tzw = lambda col_k, *crit: f'SUMIFS({tz(col_k)}' + ''.join(f',{a},{b}' for a, b in crit) + f',{tz("ym")},hz_ge,{tz("ym")},hz_le)'
    nm('hz_ge', f"'{SR}'!$Z$3")
    nm('hz_le', f"'{SR}'!$Z$4")

    def values(rr, dfilter, tfilter, guard):
        """dfilter: SUMIFS criteria pairs on 产值底稿; tfilter: pairs on 产值调整 (both may be empty = everything)"""
        dsum = lambda k: (f'SUMIFS({dg(k)}' + ''.join(f',{a},{b}' for a, b in dfilter) + ')') if dfilter else f'SUM({dg(k)})'
        f = [
            f'{dsum("fee_w")}+{tzw("amt", *tfilter, (tz("item"), chr(34) + "进出场费" + chr(34)))}',
            f'{dsum("rent_w")}+{tzw("amt", *tfilter, (tz("item"), chr(34) + "租金" + chr(34)))}',
            f'{dsum("notax_w")}+{tzw("notax", *tfilter)}',
            f'{dsum("feerev_w")}+{tzw("rev", *tfilter, (tz("item"), chr(34) + "进出场费" + chr(34)))}',
            f'{dsum("maint_w")}+{tzw("rev", *tfilter, (tz("item"), chr(34) + "维保" + chr(34)))}',
            f'{dsum("wall_w")}+{tzw("rev", *tfilter, (tz("item"), chr(34) + "附墙" + chr(34)))}',
            f'{dsum("rentrev_w")}+{tzw("rev", *tfilter, (tz("item"), chr(34) + "租金" + chr(34)))}',
            f'{tzw("oth", *tfilter)}',
            None,
            f'{dsum("tax_w")}+{tzw("tax", *tfilter)}',
            None,
        ]
        for j, fx in enumerate(f):
            if fx is None:
                continue
            helper(ws, rr, V[j], f'=IF({guard},0,{fx})' if guard else '=' + fx, MONEY)
        helper(ws, rr, V[8], f'=SUM({V[3]}{rr}:{V[7]}{rr})', MONEY)
        helper(ws, rr, V[10], f'={V[8]}{rr}-{V[9]}{rr}', MONEY)

    active = lambda rr: f'=IF(SUMPRODUCT(ABS({V[0]}{rr}:{V[10]}{rr}))>0.005,1,0)'
    rr = D0
    sub_rows, pair_rows = [], []
    for ti in range(1, N_TYP + 1):
        bs = rr
        tname = r.at(JC, f'${TYPc["name"]}${TYP0 + ti - 1}')
        for ei in range(1, N_ENT + 1):
            jc = lambda key: r.at(JC, f'${ENTc[key]}${ENT0 + ei - 1}')
            helper(ws, rr, 'A', 1)
            helper(ws, rr, 'B', ti)
            helper(ws, rr, 'C', ei)
            helper(ws, rr, 'D', f'={tname}&""')
            helper(ws, rr, 'E', f'={jc("name")}&""')
            helper(ws, rr, 'F', f'={jc("kind")}&""')
            values(rr, [(dg('type'), f'$D{rr}'), (dg('ent'), f'$E{rr}')], [(tz('type'), f'$D{rr}'), (tz('ent'), f'$E{rr}')],
                   f'OR($D{rr}="",$E{rr}="")')
            helper(ws, rr, 'R', f'=IF($F{rr}="合作方","增值税"&TEXT(N({jc("vat_u")}),"0%")&"，分成"&TEXT(N({jc("share_u")}),"0.0%")'
                                f'&"，税点"&TEXT(N({jc("pt_u")}),"0.0%"),"")')
            helper(ws, rr, 'S', f'=IF(OR($D{rr}="",$E{rr}=""),0,IF(SUMPRODUCT(ABS({V[0]}{rr}:{V[10]}{rr}))>0.005,1,0))', INT)
            first = '1' if rr == bs else f'IF(SUM($S${bs}:$S{rr - 1})=0,1,0)'
            helper(ws, rr, 'V', f'=IF(AND($S{rr}=1,{first}=1),SUMIFS($S${D0}:$S${D0 + N_TYP * (N_ENT + 1) - 1},$A${D0}:$A${D0 + N_TYP * (N_ENT + 1) - 1},2,'
                                f'$B${D0}:$B${D0 + N_TYP * (N_ENT + 1) - 1},"<="&$B{rr}),"")')
            helper(ws, rr, 'W', f'=IF($V{rr}="","",$D{rr})')
            helper(ws, rr, 'X', f'=$E{rr}')
            pair_rows.append(rr)
            rr += 1
        helper(ws, rr, 'A', 2)
        helper(ws, rr, 'B', ti)
        helper(ws, rr, 'D', f'={tname}&""')
        for j in range(11):
            helper(ws, rr, V[j], f'=SUM({V[j]}{bs}:{V[j]}{rr - 1})', MONEY)
        helper(ws, rr, 'S', f'=IF(SUM($S{bs}:$S{rr - 1})>0,1,0)', INT)
        helper(ws, rr, 'X', '小计')
        sub_rows.append(rr)
        rr += 1
    ROWS['hz_other_type'] = ro = rr
    helper(ws, rr, 'A', 3)
    rr += 1
    e_rows = []
    for ei in range(1, N_ENT + 1):
        jc = lambda key: r.at(JC, f'${ENTc[key]}${ENT0 + ei - 1}')
        helper(ws, rr, 'A', 4)
        helper(ws, rr, 'C', ei)
        helper(ws, rr, 'E', f'={jc("name")}&""')
        helper(ws, rr, 'F', f'={jc("kind")}&""')
        values(rr, [(dg('ent'), f'$E{rr}')], [(tz('ent'), f'$E{rr}')], f'$E{rr}=""')
        helper(ws, rr, 'R', f'=IF($F{rr}="合作方","增值税"&TEXT(N({jc("vat_u")}),"0%")&"，分成"&TEXT(N({jc("share_u")}),"0.0%")'
                            f'&"，税点"&TEXT(N({jc("pt_u")}),"0.0%"),"")')
        helper(ws, rr, 'S', f'=IF($E{rr}="",0,IF(SUMPRODUCT(ABS({V[0]}{rr}:{V[10]}{rr}))>0.005,1,0))', INT)
        e_rows.append(rr)
        rr += 1
    ROWS['hz_other_ent'] = re_ = rr
    helper(ws, rr, 'A', 5)
    rr += 1
    ROWS['hz_total'] = rt = rr
    helper(ws, rr, 'A', 6)
    values(rr, [], [], None)
    helper(ws, rr, 'S', 1, INT)
    helper(ws, rr, 'V', '总计')
    helper(ws, rr, 'X', '')
    for j in range(11):          # 其他 rows: whatever the slots above did not catch (总计 − slots)
        helper(ws, ro, V[j], f'={V[j]}{rt}-SUM(' + ','.join(f'{V[j]}{x}' for x in sub_rows) + ')', MONEY)
        helper(ws, re_, V[j], f'={V[j]}{rt}-SUM({V[j]}{e_rows[0]}:{V[j]}{e_rows[-1]})', MONEY)
    helper(ws, ro, 'S', active(ro), INT)
    helper(ws, ro, 'W', '其他')
    helper(ws, ro, 'X', '设备类型不明（合同的设备编号没填或不在设备台账）')
    helper(ws, re_, 'S', active(re_), INT)
    helper(ws, re_, 'X', '合同主体不在基础资料')
    # 合计 rows: label 合计 on the first one that shows
    for x in e_rows + [re_]:
        prev = f'SUM($S${e_rows[0]}:$S{x - 1})' if x > e_rows[0] else '0'
        helper(ws, x, 'V', f'=IF(AND($S{x}=1,{prev}=0),"合计","")')
        if x != re_:
            helper(ws, x, 'X', f'=$E{x}')
    for x in range(D0, rt + 1):
        helper(ws, x, 'T', f'=$S{x}' if x == D0 else f'=$T{x - 1}+$S{x}', INT)
    last = rt
    for k, col_ in (('kind', 'A'), ('cnt', 'T'), ('lab1', 'V'), ('lab2', 'W'), ('lab3', 'X'), ('note', 'R')):
        nm(f'hz_{k}', loc(HZD, col_, D0, last))
    for j in range(11):
        nm(f'hz_v{j + 1}', loc(HZD, V[j], D0, last))


# ===================================================================================== 收入汇总
def _sr(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 收入汇总（按设备类型、合同主体；月份范围在下面选）', 'O')
    note(ws, '跟原来的收入汇总表一样的栏位：进出场费产值、租金产值来自租赁合同（每月按在场天数自动算）和产值调整；不含税产值＝(进出场费产值＋租金产值)÷(1＋增值税率)；'
             '进出场费收入＝进出场费产值÷(1＋增值税率)；剩余租金收入＝租金产值÷(1＋增值税率)×我方分成（合作方默认 3/4，本公司 100%）；维保、附墙全额；'
             '应付税点＝(进出场费产值＋租金产值)×(基础税点＋多扣点数)。本公司签的合同增值税率 0、分成 100%、税点 0，产值就是收入。', 'O', height=72)
    plain(ws, 3, 'A', '起始月')
    inp(ws, 3, 'B', None, INT)
    plain(ws, 3, 'C', '截止月')
    inp(ws, 3, 'D', None, INT)
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'B3')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'D3')
    c = ws.cell(3, 5, '="（空着＝首页月份）现在是 "&选年&"年"&汇总起&"～"&汇总止&"月"&IF(汇总起>汇总止,"：起始月比截止月晚，没有数","")')
    c.font = F_NOTE
    ws.merge_cells('E3:J3')
    plain(ws, 3, 'K', '核对：总计－利润表（应为 0）')
    ws.merge_cells('K3:M3')
    helper(ws, 1, 'Z', '=IF(ISNUMBER(B3),MAX(1,MIN(12,INT(B3))),选月)', INT)
    helper(ws, 2, 'Z', '=IF(ISNUMBER(D3),MAX(1,MIN(选月,INT(D3))),选月)', INT)
    helper(ws, 3, 'Z', '=">="&(选年*100+汇总起)')
    helper(ws, 4, 'Z', '="<="&(选年*100+汇总止)')
    nm('汇总起', f"'{SR}'!$Z$1")
    nm('汇总止', f"'{SR}'!$Z$2")
    lr = lambda key: f"'{LR}'!$B${ROWS[key]}:$M${ROWS[key]}"
    mh = f"'{LR}'!$B$4:$M$4"
    auto(ws, 3, 'N', f'=ROUND(INDEX(hz_v11,{ROWS["hz_total"] - D0 + 1})-SUMIFS({lr("lr_net")},{mh},">="&汇总起,{mh},"<="&汇总止),2)', MONEY)
    cf_bad(ws, 'N3', 'ABS(N3)>=0.01')
    ROWS['sr_check'] = 3
    hdr = ['序号', '设备类型', '合同主体'] + HZ_VALS + ['备注']
    for j, t in enumerate(hdr):
        h = ws.cell(4, 1 + j, t)
        h.font = Font(name=FONT, size=10, bold=True)
        h.fill = YELLOW
        h.alignment = A_HEAD
        h.border = BORDER
    ws.row_dimensions[4].height = 40
    widths(ws, {'A': 6, 'B': 14, 'C': 16, 'O': 30, 'P': 4, 'Q': 4, 'Z': 8})
    for j in range(11):
        ws.column_dimensions[CL(4 + j)].width = 13
    ws.freeze_panes = 'D5'
    S0 = 5
    for k in range(1, N_SHOW_SR + 1):
        rr = S0 + k - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({k},hz_cnt,0),"")', INT)
        helper(ws, rr, 'P', f'=IF($Q{rr}="","",INDEX(hz_kind,$Q{rr}))', INT)
        g = lambda name: f'=IF($Q{rr}="","",INDEX({name},$Q{rr})&"")'
        plain(ws, rr, 'A', g('hz_lab1'))
        plain(ws, rr, 'B', g('hz_lab2'))
        plain(ws, rr, 'C', g('hz_lab3'))
        for j in range(11):
            plain(ws, rr, CL(4 + j), f'=IF($Q{rr}="","",INDEX(hz_v{j + 1},$Q{rr}))', MONEY)
        plain(ws, rr, 'O', g('hz_note'))
        for c_ in 'ABC':
            ws[f'{c_}{rr}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    last = S0 + N_SHOW_SR - 1
    ws.conditional_formatting.add(f'A{S0}:O{last}', FormulaRule(formula=[f'$P{S0}=2'], fill=GREEN_SUB))
    ws.conditional_formatting.add(f'A{S0}:O{last}', FormulaRule(formula=[f'$P{S0}=6'], fill=FILL_TOTAL, font=Font(bold=True)))
    ws.conditional_formatting.add(f'A{S0}:O{last}', FormulaRule(formula=[f'OR($P{S0}=4,$P{S0}=5)'], fill=BLUE_SUM))
    ws.conditional_formatting.add(f'A{S0}:O{last}', FormulaRule(formula=[f'OR($P{S0}=3,$P{S0}=5)'], font=Font(color='FFC00000')))
    for c_ in 'PQZ':
        ws.column_dimensions[c_].hidden = True


# ===================================================================================== 资产负债表
def _bs(ws, r):
    zj, fy, tz, jk, qc = r.zj, r.fy, r.tz, r.jk, r.qc
    dg, sb = DGc.nm, SBc2.nm
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 资产负债表（期末＝首页月份的月末；年初＝上年年末，开账那年＝开账时）', 'H')
    note(ws, '全部按录入本自动算：货币资金＝资金账户余额（个人代付账户除外）；应收、预收按每个往来单位的余额分正负（合同产值扣税点后＋产值调整－收款）；'
             '应付、预付按费用登记－付款；其他应收／应付＝其他往来、个人代付、设备处置款没收完的、待查；固定资产按设备台账（开账后买的设备没付完＝应付设备款）；'
             '未分配利润＝开账倒算＋以前年度利润＋本年利润（利润表）－分红。最下面核对应为 0。', 'H', height=60)
    widths(ws, {'A': 30, 'B': 5, 'C': 15, 'D': 15, 'E': 30, 'F': 5, 'G': 15, 'H': 15, 'J': 34, 'K': 15, 'L': 15})
    ws.freeze_panes = 'A5'
    heads(ws, 4, 'A', ['资产', '行次', '期末余额', '年初余额', '负债和所有者权益', '行次', '期末余额', '年初余额'])
    c = ws.cell(3, 1, '="编制单位："&公司名称&"　　"&选年&"年"&选月&"月"&DAY(月末)&"日　　单位：元"')
    c.font = F_PLAIN
    ws.merge_cells('A3:H3')
    # helper block (J..L): the pieces, visible below the statement too
    H = {}
    hr = [5]

    def hv(key, label, fM, fA):
        rr = hr[0]
        plain(ws, rr, 'J', label)
        auto(ws, rr, 'K', fM, MONEY)
        auto(ws, rr, 'L', fA, MONEY)
        H[key] = rr
        hr[0] += 1

    head(ws, 4, 'K', '期末')
    head(ws, 4, 'L', '年初')
    head(ws, 4, 'J', '计算明细')
    qci = lambda item: f'(SUMIFS({qc("dr")},{qc("item")},"{item}")-SUMIFS({qc("cr")},{qc("item")},"{item}"))'
    zsum = lambda type_, crit: f'SUMIFS({zj("net")},{zj("type")},"{type_}",{zj("ym")},{crit})'
    hv('cash', '货币资金（非个人代付账户）', '=SUMIFS(zy_M,zy_type,"<>个人代付")', '=SUMIFS(zy_A,zy_type,"<>个人代付")')
    hv('df_pos', '个人代付账户：他欠公司', '=SUMIFS(zy_M,zy_type,"个人代付",zy_M,">0")', '=SUMIFS(zy_A,zy_type,"个人代付",zy_A,">0")')
    hv('df_neg', '个人代付账户：公司欠他', '=-SUMIFS(zy_M,zy_type,"个人代付",zy_M,"<0")', '=-SUMIFS(zy_A,zy_type,"个人代付",zy_A,"<0")')
    w = WLc2.nm
    hv('ar_pos', '应收（按单位，正数）', f'=SUMIF({w("ar_M")},">0")', f'=SUMIF({w("ar_A")},">0")')
    hv('ar_neg', '预收（应收为负的单位）', f'=-SUMIF({w("ar_M")},"<0")', f'=-SUMIF({w("ar_A")},"<0")')
    hv('ap_pos', '应付（按单位，正数）', f'=SUMIF({w("ap_M")},">0")', f'=SUMIF({w("ap_A")},">0")')
    hv('ap_neg', '预付（应付为负的单位）', f'=-SUMIF({w("ap_M")},"<0")', f'=-SUMIF({w("ap_A")},"<0")')
    hv('ot_pos', '其他往来：对方欠我们', f'=SUMIF({w("ot_M")},">0")', f'=SUMIF({w("ot_A")},">0")')
    hv('ot_neg', '其他往来：我们欠对方', f'=-SUMIF({w("ot_M")},"<0")', f'=-SUMIF({w("ot_A")},"<0")')
    hv('disp', '设备处置款没收完的（负数＝多收了）', f'=SUM({sb("dispM")})-{zsum("处置收款", "c_le")}', f'=SUM({sb("dispA")})-{zsum("处置收款", "c_lty")}')
    hv('clear', '开账后买的设备：原值－已付（正＝应付，负＝预付）', f'=SUM({sb("newM")})+{zsum("购置设备", "c_le")}', f'=SUM({sb("newA")})+{zsum("购置设备", "c_lty")}')
    hv('dc_cash', '待查：资金流水类别没选或不对', f'=-{zsum("待查", "c_le")}', f'=-{zsum("待查", "c_lty")}')
    hv('dc_tr', '待查：内部转账对方账户没填或不对',
       f'=-SUMIFS({zj("net")},{zj("type")},"内部转账",{zj("peer_ok")},0,{zj("ym")},c_le)',
       f'=-SUMIFS({zj("net")},{zj("type")},"内部转账",{zj("peer_ok")},0,{zj("ym")},c_lty)')
    hv('dc_party', '待查：往来单位没选或不在表里（应收－应付＋其他）', '=u_ar_M-u_ap_M+u_ot_M', '=u_ar_A-u_ap_A+u_ot_A')
    qc_ok = '+'.join(qci(x) for x in QC_ITEMS)
    hv('dc_qc', '待查：期初余额项目不对', f'=SUM({qc("dr")})-SUM({qc("cr")})-({qc_ok})', f'=SUM({qc("dr")})-SUM({qc("cr")})-({qc_ok})')
    hv('dc', '待查合计（正＝其他应收，负＝其他应付）', f'=SUM(K{H["dc_cash"]}:K{H["dc_qc"]})', f'=SUM(L{H["dc_cash"]}:L{H["dc_qc"]})')
    loan = lambda kind_crit, crit: (f'SUMIFS({jk("open")},{jk("kind")},{kind_crit})+SUMIFS({zj("net")},{zj("type")},"借入",{zj("lkind")},{kind_crit},{zj("ym")},{crit})'
                                    f'+SUMIFS({zj("net")},{zj("type")},"还款",{zj("lkind")},{kind_crit},{zj("ym")},{crit})')
    hv('loan_s', '短期借款（借款表类型不是长期的）', '=' + loan('"<>长期借款"', 'c_le'), '=' + loan('"<>长期借款"', 'c_lty'))
    hv('loan_l', '长期借款', '=' + loan('"长期借款"', 'c_le'), '=' + loan('"长期借款"', 'c_lty'))
    hv('cap', '实收资本（期初＋股东投入）', f'=-{qci("实收资本")}+{zsum("股东投入", "c_le")}', f'=-{qci("实收资本")}+{zsum("股东投入", "c_lty")}')
    re_open = r.at(QC, f'$I${QC_RE}')
    hv('re_open', '未分配利润：开账倒算（期初余额表）', f'=N({re_open})', f'=N({re_open})')
    prev = (f'=SUM({dg("net0")})+SUMIFS({tz("net")},{tz("ym")},c_lty)+{zsum("成本", "c_lty")}+{zsum("费用", "c_lty")}+{zsum("收入", "c_lty")}'
            f'-SUMIFS({fy("amt")},{fy("ym")},c_lty)-(SUM({sb("cumA")})-SUMPRODUCT({sb("act")},{sb("base")}))'
            f'+SUMIFS({sb("disp_pl")},{sb("disp_ym")},c_lty)')
    hv('re_prev', '　　　　　　以前年度利润（开账到上年末）', prev, prev)
    hv('re_year', '　　　　　　本年利润（利润表 1～选月）', f"='{LR}'!N{ROWS['lr_profit']}", '=0')
    hv('re_div', '　　　　　　减：分红／股东取款', f'=-{zsum("分红", "c_le")}', f'=-{zsum("分红", "c_lty")}')
    hv('re', '未分配利润', f'=K{H["re_open"]}+K{H["re_prev"]}+K{H["re_year"]}-K{H["re_div"]}',
       f'=L{H["re_open"]}+L{H["re_prev"]}+L{H["re_year"]}-L{H["re_div"]}')
    hv('qc_pre', '期初余额：预付账款', '=' + qci('预付账款'), '=' + qci('预付账款'))
    hv('qc_or', '期初余额：其他应收款（借－贷）', '=' + qci('其他应收款'), '=' + qci('其他应收款'))
    hv('qc_op', '期初余额：其他应付款（贷－借）', '=-' + qci('其他应付款'), '=-' + qci('其他应付款'))
    hv('qc_wage', '期初余额：应付职工薪酬', '=-' + qci('应付职工薪酬'), '=-' + qci('应付职工薪酬'))
    hv('qc_tax', '期初余额：应交税费', '=-' + qci('应交税费'), '=-' + qci('应交税费'))
    # the statement
    left, right = [], []

    def L_(label, key=None, fM=None, fA=None, kind='auto', no=True):
        left.append((label, key, fM, fA, kind, no))

    def R_(label, key=None, fM=None, fA=None, kind='auto', no=True):
        right.append((label, key, fM, fA, kind, no))

    hk = lambda key, col_: f'{col_}{H[key]}'
    both = lambda expr: (expr('K'), expr('L'))
    pos = lambda key: (lambda c: f'MAX(0,{hk(key, c)})')
    neg = lambda key: (lambda c: f'MAX(0,-{hk(key, c)})')
    L_('流动资产：', kind='sec', no=False)
    L_('货币资金', 'cash', *both(lambda c: f'={hk("cash", c)}'))
    L_('应收账款', 'ar', *both(lambda c: f'={hk("ar_pos", c)}'))
    L_('预付账款', 'pre', *both(lambda c: f'={hk("ap_neg", c)}+{hk("qc_pre", c)}'))
    L_('其他应收款', 'or', *both(lambda c: f'={hk("ot_pos", c)}+{hk("df_pos", c)}+{pos("disp")(c)}+{pos("dc")(c)}+{hk("qc_or", c)}'))
    L_('　其中：待查（请处理）', 'or_dc', *both(lambda c: f'={pos("dc")(c)}'), kind='info', no=False)
    L_('流动资产合计', 'ca', kind='total')
    L_('非流动资产：', kind='sec', no=False)
    L_('固定资产原值', 'fa_cost', f'=SUM({sb("costM")})', f'=SUM({sb("costA")})')
    L_('减：累计折旧', 'fa_dep', f'=SUM({sb("accM")})', f'=SUM({sb("accA")})')
    L_('固定资产净值', 'fa_net', kind='total2')
    L_('预付设备款', 'fa_pre', *both(lambda c: f'={neg("clear")(c)}'))
    L_('非流动资产合计', 'nca', kind='total')
    R_('流动负债：', kind='sec', no=False)
    R_('短期借款', 'sl', *both(lambda c: f'={hk("loan_s", c)}'))
    R_('应付账款', 'ap', *both(lambda c: f'={hk("ap_pos", c)}'))
    R_('预收账款', 'adv', *both(lambda c: f'={hk("ar_neg", c)}'))
    R_('应付职工薪酬', 'wage', *both(lambda c: f'={hk("qc_wage", c)}'))
    R_('应交税费', 'tax', *both(lambda c: f'={hk("qc_tax", c)}'))
    R_('其他应付款', 'op', *both(lambda c: f'={hk("ot_neg", c)}+{hk("df_neg", c)}+{neg("disp")(c)}+{neg("dc")(c)}+{hk("qc_op", c)}'))
    R_('　其中：待查（请处理）', 'op_dc', *both(lambda c: f'={neg("dc")(c)}'), kind='info', no=False)
    R_('应付设备款', 'fa_ap', *both(lambda c: f'={pos("clear")(c)}'))
    R_('流动负债合计', 'cl', kind='total')
    R_('非流动负债：', kind='sec', no=False)
    R_('长期借款', 'll', *both(lambda c: f'={hk("loan_l", c)}'))
    R_('非流动负债合计', 'ncl', kind='total')
    R_('负债合计', 'liab', kind='total')
    R_('所有者权益：', kind='sec', no=False)
    R_('实收资本', 'cap', *both(lambda c: f'={hk("cap", c)}'))
    R_('未分配利润', 're', *both(lambda c: f'={hk("re", c)}'))
    R_('所有者权益合计', 'eq', kind='total')
    rows_l, rows_r = {}, {}
    n = max(len(left), len(right)) + 1
    for side, items, rows_, cl, cn, cm, ca in ((0, left, rows_l, 'A', 'B', 'C', 'D'), (1, right, rows_r, 'E', 'F', 'G', 'H')):
        no_ = 1
        for i, (label, key, fM, fA, kind, has_no) in enumerate(items):
            rr = 5 + i
            if key:
                rows_[key] = rr
            if kind == 'sec':
                c = ws.cell(rr, col(cl), label)
                c.font = F_SECTION
                continue
            put = total if kind in ('total', 'total2') else auto
            if kind == 'info':
                c = plain(ws, rr, cl, label)
                c.font = F_NOTE
            else:
                put(ws, rr, cl, label)
            if has_no:
                plain(ws, rr, cn, no_)
                no_ += 1
            if fM:
                put(ws, rr, cm, fM, MONEY)
                put(ws, rr, ca, fA, MONEY)
            if kind == 'info':
                ws[f'{cm}{rr}'].font = F_NOTE
                ws[f'{ca}{rr}'].font = F_NOTE
    for cm in 'CD':
        rl = rows_l
        ws[f'{cm}{rl["ca"]}'] = f'={cm}{rl["cash"]}+{cm}{rl["ar"]}+{cm}{rl["pre"]}+{cm}{rl["or"]}'
        ws[f'{cm}{rl["fa_net"]}'] = f'={cm}{rl["fa_cost"]}-{cm}{rl["fa_dep"]}'
        ws[f'{cm}{rl["nca"]}'] = f'={cm}{rl["fa_net"]}+{cm}{rl["fa_pre"]}'
        for k in ('ca', 'fa_net', 'nca'):
            total(ws, rl[k], cm, None, MONEY)
    for cm in 'GH':
        rg = rows_r
        ws[f'{cm}{rg["cl"]}'] = f'={cm}{rg["sl"]}+{cm}{rg["ap"]}+{cm}{rg["adv"]}+{cm}{rg["wage"]}+{cm}{rg["tax"]}+{cm}{rg["op"]}+{cm}{rg["fa_ap"]}'
        ws[f'{cm}{rg["ncl"]}'] = f'={cm}{rg["ll"]}'
        ws[f'{cm}{rg["liab"]}'] = f'={cm}{rg["cl"]}+{cm}{rg["ncl"]}'
        ws[f'{cm}{rg["eq"]}'] = f'={cm}{rg["cap"]}+{cm}{rg["re"]}'
        for k in ('cl', 'ncl', 'liab', 'eq'):
            total(ws, rg[k], cm, None, MONEY)
    tr = 5 + n
    total(ws, tr, 'A', '资产总计')
    total(ws, tr, 'B')
    total(ws, tr, 'C', f'=C{rows_l["ca"]}+C{rows_l["nca"]}', MONEY)
    total(ws, tr, 'D', f'=D{rows_l["ca"]}+D{rows_l["nca"]}', MONEY)
    total(ws, tr, 'E', '负债和所有者权益总计')
    total(ws, tr, 'F')
    total(ws, tr, 'G', f'=G{rows_r["liab"]}+G{rows_r["eq"]}', MONEY)
    total(ws, tr, 'H', f'=H{rows_r["liab"]}+H{rows_r["eq"]}', MONEY)
    ck = tr + 1
    plain(ws, ck, 'A', '核对：资产－负债和所有者权益（应为 0）')
    ws.merge_cells(f'A{ck}:B{ck}')
    auto(ws, ck, 'C', f'=ROUND(C{tr}-G{tr},2)', MONEY)
    auto(ws, ck, 'D', f'=ROUND(D{tr}-H{tr},2)', MONEY)
    cf_bad(ws, f'C{ck}:D{ck}', f'ABS(C{ck})>=0.01')
    ROWS.update({'bs_total': tr, 'bs_check': ck, 'bs_l': rows_l, 'bs_r': rows_r, 'bs_h': H})
    cf_bad(ws, f'K{H["dc"]}:L{H["dc"]}', f'ABS(K{H["dc"]})>=0.01')


# ===================================================================================== 成本汇总
def _cbh(ws, r):
    zj, fy = r.zj, r.fy
    sb = SBc2.nm
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 月度成本汇总（按费用类别；年份见首页）', 'N')
    note(ws, '上面跟原来的「月度成本汇总（按费用类别）」一样：设备折旧＋各成本类别，按月（数跟利润表一样）；下面是期间费用。最下面是 1～首页月份的成本按设备类型分'
             '（资金流水、费用登记填了设备编号或合同编号的才分得到，没填的在「其他／未分设备」）。', 'N', height=48)
    widths(ws, {'A': 26, 'N': 14, 'O': 4})
    for c in MCOLS:
        ws.column_dimensions[c].width = 11.5
    ws.freeze_panes = 'B5'
    head(ws, 4, 'A', '费用类别')
    for m, c in enumerate(MCOLS, 1):
        h = head(ws, 4, c, m)
        h.number_format = MONTH_HDR
    head(ws, 4, 'N', '本年累计')
    row = 5
    lr_rows = [ROWS['lr_dep']] + [ROWS[f'lr_cost_{k}'] for k in range(1, N_COST + 1)] + [ROWS['lr_cost_x']]
    cost_rows = []
    for x in lr_rows:
        auto(ws, row, 'A', f"='{LR}'!A{x}&\"\"")
        for c in MCOLS + ['N']:
            auto(ws, row, c, f"='{LR}'!{c}{x}", MONEY)
        cost_rows.append(row)
        row += 1
    total(ws, row, 'A', '成本合计')
    for c in MCOLS + ['N']:
        total(ws, row, c, f"='{LR}'!{c}{ROWS['lr_cost']}", MONEY)
    ROWS['cb_cost'] = row
    row += 2
    section(ws, row, '期间费用')
    row += 1
    for x in [ROWS[f'lr_exp_{k}'] for k in range(1, N_EXP + 1)] + [ROWS['lr_exp_x']]:
        auto(ws, row, 'A', f"='{LR}'!A{x}&\"\"")
        for c in MCOLS + ['N']:
            auto(ws, row, c, f"='{LR}'!{c}{x}", MONEY)
        row += 1
    total(ws, row, 'A', '期间费用合计')
    for c in MCOLS + ['N']:
        total(ws, row, c, f"='{LR}'!{c}{ROWS['lr_exp']}", MONEY)
    row += 2
    section(ws, row, '1～首页月份的成本，按设备类型')
    row += 1
    tcols = [CL(2 + j) for j in range(N_TYP_SHOW)]
    oc, tc = CL(2 + N_TYP_SHOW), CL(3 + N_TYP_SHOW)
    head(ws, row, 'A', '费用类别')
    for j, c in enumerate(tcols):
        head(ws, row, c, f'={r.at(JC, "$" + TYPc["name"] + "$" + str(TYP0 + j))}&""')
    head(ws, row, oc, '其他／未分设备')
    head(ws, row, tc, '合计（1～选月）')
    hdr = ROWS['cb_type_hdr'] = row
    row += 1
    ycrit = lambda ym_name: f'{ym_name},c_gey,{ym_name},c_le'
    for i, x in enumerate(cost_rows):
        lrx = lr_rows[i]
        auto(ws, row, 'A', f'=A{x}')
        for c in tcols:
            T = f'{c}${hdr}'
            if i == 0:
                fml = f'=IF({T}="",0,SUMIFS({sb("dep_y")},{sb("type")},{T}))'
            elif i == len(cost_rows) - 1:
                fml = (f'=IF({T}="",0,SUMIFS({zj("out")},{zj("type")},"成本",{zj("eq_type")},{T},{ycrit(zj("ym"))})'
                       f'-SUMIFS({zj("inc")},{zj("type")},"成本",{zj("eq_type")},{T},{ycrit(zj("ym"))})'
                       f'+SUMIFS({fy("amt")},{fy("type")},"成本",{fy("eq_type")},{T},{ycrit(fy("ym"))})-SUM({c}{row - len(cost_rows) + 2}:{c}{row - 1}))')
            else:
                nmref = f"'{LR}'!$P${lrx}"
                fml = (f'=IF(OR({T}="",{nmref}=""),0,SUMIFS({zj("out")},{zj("cat")},{nmref},{zj("type")},"成本",{zj("eq_type")},{T},{ycrit(zj("ym"))})'
                       f'-SUMIFS({zj("inc")},{zj("cat")},{nmref},{zj("type")},"成本",{zj("eq_type")},{T},{ycrit(zj("ym"))})'
                       f'+SUMIFS({fy("amt")},{fy("cat")},{nmref},{fy("type")},"成本",{fy("eq_type")},{T},{ycrit(fy("ym"))}))')
            auto(ws, row, c, fml, MONEY)
        auto(ws, row, tc, f'=N{x}', MONEY)
        auto(ws, row, oc, f'={tc}{row}-SUM({tcols[0]}{row}:{tcols[-1]}{row})', MONEY)
        row += 1
    total(ws, row, 'A', '成本合计')
    for c in tcols + [oc, tc]:
        total(ws, row, c, f'=SUM({c}{hdr + 1}:{c}{row - 1})', MONEY)
    ROWS['cb_type_total'] = row


# ===================================================================================== 设备收益
def _sy(ws, r):
    sb = SBc2.nm
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 设备收益（每台设备本月、本年的在场天数、利用率、产值、收入、直接成本、折旧、毛利）', 'T')
    note(ws, '在场天数、产值、收入（扣税点后，合作方的按分成）来自租赁合同和产值调整；直接成本＝资金流水、费用登记里类型是「成本」并填了设备编号（或合同编号）的；'
             '折旧按设备台账。利用率＝在场天数÷可用天数（购置、开账以后，处置以前）。「其他」行＝没分到设备的收入、成本（没填设备编号的），加上去等于利润表的毛利。', 'T', height=48)
    widths(ws, {'A': 5, 'B': 9, 'C': 12, 'D': 17, 'E': 8, 'F': 16})
    for c in 'GHIJKLMNOPQRST':
        ws.column_dimensions[c].width = 11.5
    for c in 'GN':
        ws.column_dimensions[c].width = 8
    for c in 'HO':
        ws.column_dimensions[c].width = 8
    ws.freeze_panes = 'C6'
    ws.merge_cells('G3:M3')
    ws.merge_cells('N3:T3')
    h = head(ws, 3, 'G', '="本月（"&月份名&"）"')
    head(ws, 3, 'N', '="本年（1～"&选月&"月）"')
    heads(ws, 4, 'A', ['序号', '设备编号', '设备名称', '设备类型', '状态', '所在项目'] + ['在场天数', '利用率', '产值', '收入\n(扣税点后)', '直接成本', '折旧', '毛利'] * 2,
          height=36)
    cols_m = dict(days='G', util='H', gross='I', rev='J', cost='K', dep='L', gp='M')
    cols_y = dict(days='N', util='O', gross='P', rev='Q', cost='R', dep='S', gp='T')
    # summary rows: 合计 (listed) / 其他 / 利润表
    rs, ro, rl = 5, None, None
    lrv = lambda key, period: (f"INDEX('{LR}'!$B${ROWS[key]}:$M${ROWS[key]},选月)" if period == 'm' else f"'{LR}'!$N${ROWS[key]}")
    S0 = 8
    S1 = S0 + N_SHOW_EQ - 1
    total(ws, 5, 'A', '')
    total(ws, 5, 'B', '合计（列出的设备）')
    ws.merge_cells('B5:F5')
    plain(ws, 6, 'B', '其他（没分到设备的）')
    ws.merge_cells('B6:F6')
    plain(ws, 7, 'B', '＝利润表')
    ws.merge_cells('B7:F7')
    for cols_, p in ((cols_m, 'm'), (cols_y, 'y')):
        for k in ('days', 'gross', 'rev', 'cost', 'dep', 'gp'):
            c = cols_[k]
            total(ws, 5, c, f'=SUM({c}{S0}:{c}{S1})', MONEY if k != 'days' else '#,##0;-#,##0;"-"')
        ws[f'{cols_["util"]}5'] = f'=IF(SUMIFS({sb("avail_" + p)},{sb("show")},1)=0,"",{cols_["days"]}5/SUMIFS({sb("avail_" + p)},{sb("show")},1))'
        total(ws, 5, cols_['util'], None, PCT)
        for k, key in (('gross', 'lr_output'), ('rev', 'lr_net'), ('dep', 'lr_dep'), ('gp', 'lr_gross')):
            auto(ws, 7, cols_[k], '=' + lrv(key, p), MONEY)
        auto(ws, 7, cols_['cost'], f'={lrv("lr_cost", p)}-{lrv("lr_dep", p)}', MONEY)
        for k in ('gross', 'rev', 'cost', 'dep', 'gp'):
            c = cols_[k]
            auto(ws, 6, c, f'={c}7-{c}5', MONEY)
    for i in range(1, N_SHOW_EQ + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'V', f'=IFERROR(MATCH({i},{sb("cnt")},0),"")', INT)
        p_ = f'$V{rr}'
        g = lambda k: f'INDEX({sb(k)},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        for c, k in (('B', 'no'), ('C', 'name'), ('D', 'type'), ('E', 'status'), ('F', 'proj')):
            plain(ws, rr, c, f'=IF({p_}="","",{g(k)}&"")')
        for cols_, p in ((cols_m, 'm'), (cols_y, 'y')):
            plain(ws, rr, cols_['days'], f'=IF({p_}="","",{g("days_" + p)})', '#,##0;-#,##0;"-"')
            plain(ws, rr, cols_['util'], f'=IF({p_}="","",IF({g("avail_" + p)}=0,"",{g("days_" + p)}/{g("avail_" + p)}))', PCT)
            plain(ws, rr, cols_['gross'], f'=IF({p_}="","",{g("gross_" + p)})', MONEY)
            plain(ws, rr, cols_['rev'], f'=IF({p_}="","",{g("rev_" + p)})', MONEY)
            plain(ws, rr, cols_['cost'], f'=IF({p_}="","",{g("cost_" + p)})', MONEY)
            plain(ws, rr, cols_['dep'], f'=IF({p_}="","",{g("dep_" + p)})', MONEY)
            plain(ws, rr, cols_['gp'], f'=IF({p_}="","",{cols_["rev"]}{rr}-{cols_["cost"]}{rr}-{cols_["dep"]}{rr})', MONEY)
    cf_bad(ws, f'M{S0}:M{S1}', f'N(M{S0})<0')
    cf_bad(ws, f'T{S0}:T{S1}', f'N(T{S0})<0')
    ws.column_dimensions['V'].hidden = True
    ROWS['sy_first'] = S0


# ===================================================================================== 设备状态表
def _sbz(ws, r):
    sb = SBc2.nm
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 设备状态表（设备台账＋状态、所在项目、折旧；首页月份的月末）', 'T')
    note(ws, '跟原来的设备台账一样的栏位，状态自动算：首页月份的月末有在租合同＝使用中（所在项目、客户来自租赁合同），没有＝闲置；设备台账填了手工状态（维修、停用、报废）的按手工；'
             '处置了＝已处置（累计折旧、净值不再算）。累计折旧、净值的合计＝资产负债表。', 'T', height=48)
    widths(ws, {'A': 9, 'B': 12, 'C': 17, 'D': 14, 'E': 11, 'F': 13, 'G': 8, 'H': 11, 'I': 8, 'J': 11, 'K': 12, 'L': 11, 'M': 8, 'N': 16,
                'O': 14, 'P': 11, 'Q': 12, 'R': 13, 'S': 13, 'T': 24})
    ws.freeze_panes = 'C6'
    heads(ws, 4, 'A', ['设备编号', '设备名称', '设备类型', '型号规格', '购置日期', '原值(元)', '净残值率', '净残值(元)', '折旧年限(年)',
                       '月折旧额(元)', '年折旧额(元)', '投入使用日期', '设备状态', '所在项目', '客户', '本月折旧', '本年折旧', '累计折旧', '净值', '备注'],
          height=36)
    S0 = 6
    S1 = S0 + N_SHOW_EQ - 1
    total(ws, 5, 'A', '合计')
    for c in 'BCDEGILMNOT':
        total(ws, 5, c)
    for c in 'FHJKPQRS':
        total(ws, 5, c, f'=SUM({c}{S0}:{c}{S1})', MONEY)
    for i in range(1, N_SHOW_EQ + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'V', f'=IFERROR(MATCH({i},{sb("cnt")},0),"")', INT)
        p_ = f'$V{rr}'
        g = lambda k: f'INDEX({sb(k)},{p_})'
        txt = lambda c, k: plain(ws, rr, c, f'=IF({p_}="","",{g(k)}&"")')
        num = lambda c, k, fmt: plain(ws, rr, c, f'=IF({p_}="","",{g(k)})', fmt)
        txt('A', 'no'); txt('B', 'name'); txt('C', 'type'); txt('D', 'model')
        num('E', 'buy', DATE); num('F', 'cost', MONEY); num('G', 'salv_rate', '0.0%'); num('H', 'salv', MONEY); num('I', 'years', '0.#')
        num('J', 'mdep', MONEY); num('K', 'ydep', MONEY); num('L', 'use', DATE)
        txt('M', 'status'); txt('N', 'proj'); txt('O', 'cust')
        num('P', 'dep_m', MONEY); num('Q', 'dep_y', MONEY)
        num('R', 'accM', MONEY)
        plain(ws, rr, 'S', f'=IF({p_}="","",{g("costM")}-{g("accM")})', MONEY)
        txt('T', 'note')
    ws.conditional_formatting.add(f'M{S0}:M{S1}', FormulaRule(formula=[f'$M{S0}="使用中"'], fill=GOOD_FILL, font=GOOD_FONT))
    ws.conditional_formatting.add(f'M{S0}:M{S1}', FormulaRule(formula=[f'$M{S0}="闲置"'], fill=FILL_REMIND, font=FONT_REMIND))
    ws.conditional_formatting.add(f'M{S0}:M{S1}', FormulaRule(formula=[f'OR($M{S0}="维修",$M{S0}="停用",$M{S0}="报废")'], fill=BAD_FILL, font=BAD_FONT))
    ws.column_dimensions['V'].hidden = True


# ===================================================================================== 应收账款 / 应付及其他往来
def _ys(ws, r):
    w = WLc2.nm
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 应收账款（每个客户、合作方；年份、月份见首页）', 'K')
    note(ws, '应收＝开账时的期初应收＋合同产值（扣税点后，合作方签的按分成）＋产值调整－收款（资金流水「收租金/收款」）。本公司签的合同向客户收，合作方签的向合作方收。'
             '期末为负＝预收（资产负债表放预收账款）。「往来单位没选或不在表里」的在资产负债表算待查。只列有余额或有发生的单位。', 'K', height=48)
    widths(ws, {'A': 5, 'B': 22, 'C': 8, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 13, 'I': 13, 'J': 8, 'K': 4})
    ws.freeze_panes = 'C5'
    heads(ws, 4, 'A', ['序号', '单位', '类型', '年初余额', '本年应收\n(1～选月)', '本年收款', '期末余额', '本月应收', '本月收款', '状态'], height=36)
    cols = [('D', 'ar_A', 'ar_tot_A'), ('E', 'ar_add_y', 'ar_tot_add_y'), ('F', 'ar_rec_y', 'ar_tot_rec_y'), ('G', 'ar_M', 'ar_tot_M'),
            ('H', 'ar_add_m', 'ar_tot_add_m'), ('I', 'ar_rec_m', 'ar_tot_rec_m')]
    _party_list(ws, cols, 'ar_cnt', status=lambda rr: f'=IF($B{rr}="","",IF(G{rr}>0.005,"欠款",IF(G{rr}<-0.005,"预收","结清")))', status_col='J')


def _yf(ws, r):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 应付及其他往来（供应商、员工、个人；年份、月份见首页）', 'N')
    note(ws, '应付＝期初应付＋费用登记（发生了没付的）－付款（资金流水「付供应商款」）；期末为负＝预付。其他往来＝期初其他往来＋资金流水「其他往来」付出去的－收进来的：'
             '正数＝对方欠我们（押金、借支，资产负债表其他应收款），负数＝我们欠对方（其他应付款）。只列有余额或有发生的单位。', 'N', height=48)
    widths(ws, {'A': 5, 'B': 22, 'C': 8, 'D': 13, 'E': 13, 'F': 13, 'G': 13, 'H': 12, 'I': 12, 'J': 2, 'K': 13, 'L': 13, 'M': 13, 'N': 4})
    ws.freeze_panes = 'C5'
    heads(ws, 4, 'A', ['序号', '单位', '类型', '应付年初', '本年应付\n(费用登记)', '本年已付', '应付期末', '本月应付', '本月已付', '',
                       '其他往来年初', '本年变动\n(付出为正)', '其他往来期末'], height=36)
    ws['J4'].fill = PatternFill(fill_type=None)
    cols = [('D', 'ap_A', 'ap_tot_A'), ('E', 'ap_add_y', 'ap_tot_add_y'), ('F', 'ap_pay_y', 'ap_tot_pay_y'), ('G', 'ap_M', 'ap_tot_M'),
            ('H', 'ap_add_m', 'ap_tot_add_m'), ('I', 'ap_pay_m', 'ap_tot_pay_m'),
            ('K', 'ot_A', 'ot_tot_A'), ('L', 'ot_chg_y', 'ot_tot_chg_y'), ('M', 'ot_M', 'ot_tot_M')]
    _party_list(ws, cols, 'ap_cnt')


def _party_list(ws, cols, cnt_key, status=None, status_col=None):
    w = WLc2.nm
    S0 = 8
    S1 = S0 + N_SHOW_WL - 1
    total(ws, 5, 'B', '合计（往来单位表里的）')
    plain(ws, 6, 'B', '往来单位没选或不在表里（待查）')
    total(ws, 7, 'B', '总计')
    for rr in (5, 6, 7):
        for c in 'AC':
            (total if rr != 6 else plain)(ws, rr, c)
    for c, k, tot in cols:
        total(ws, 5, c, f'=SUM({w(k)})', MONEY)
        auto(ws, 6, c, f'={tot}-{c}5', MONEY)
        total(ws, 7, c, f'={tot}', MONEY)
    cf_bad(ws, f'D6:M6', 'ABS(N(D6))>=0.01')
    for i in range(1, N_SHOW_WL + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'Z', f'=IFERROR(MATCH({i},{w(cnt_key)},0),"")', INT)
        p_ = f'$Z{rr}'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        plain(ws, rr, 'B', f'=IF({p_}="","",INDEX({w("name")},{p_})&"")')
        plain(ws, rr, 'C', f'=IF({p_}="","",INDEX({w("kind")},{p_})&"")')
        for c, k, tot in cols:
            plain(ws, rr, c, f'=IF({p_}="","",INDEX({w(k)},{p_}))', MONEY)
        if status:
            plain(ws, rr, status_col, status(rr))
    if status:
        ws.conditional_formatting.add(f'{status_col}{S0}:{status_col}{S1}', FormulaRule(formula=[f'${status_col}{S0}="预收"'], fill=FILL_REMIND, font=FONT_REMIND))
    ws.column_dimensions['Z'].hidden = True


# ===================================================================================== 查询底稿 + 对账单
def _cxd(ws, r):
    ws['A1'] = '查询底稿（隐藏）：对账单要列的产值调整、收款（按对账单选的单位和月份）'
    heads(ws, 5, 'A', ['调整', '调整序', '', '收款', '收款序'])
    for i in range(1, N_TZ + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        t = lambda col_: r.at(TZ, f'{col_}{er}')
        helper(ws, rr, 'A', f'=IF(AND(对账单位<>"",{t(TZc["payer"])}=对账单位,N({t(TZc["ym"])})>=选年*100+对账起,'
                            f'N({t(TZc["ym"])})<=选年*100+对账止),1,0)', INT)
        helper(ws, rr, 'B', f'=A{rr}' if i == 1 else f'=B{rr - 1}+A{rr}', INT)
    for i in range(1, N_ZJ + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        z = lambda col_: r.at(ZJ, f'{col_}{er}')
        helper(ws, rr, 'D', f'=IF(AND(对账单位<>"",{z(ZJc["type"])}="收款",{z(ZJc["party"])}=对账单位,N({z(ZJc["ym"])})>=选年*100+对账起,'
                            f'N({z(ZJc["ym"])})<=选年*100+对账止),1,0)', INT)
        helper(ws, rr, 'E', f'=D{rr}' if i == 1 else f'=E{rr - 1}+D{rr}', INT)
    nm('cx_tz', loc(CXD, 'B', D0, D0 + N_TZ - 1))
    nm('cx_zj', loc(CXD, 'E', D0, D0 + N_ZJ - 1))


def _dz(ws, r):
    zj, tz = r.zj, r.tz
    dg, w = DGc.nm, WLc2.nm
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 对账单（选单位和月份；给客户或合作方核对用）', 'O')
    note(ws, '在 B3 选单位（往来单位表里的），起始月、截止月不填＝首页年份的 1 月到首页月份。租赁明细列这个单位要付的合同（本公司签的列客户的合同，合作方签的列合作方的合同）：'
             '本期天数、租金、进出场费、维保、附墙＝产值，应收金额＝合作方扣增值税、按分成、扣税点后（本公司签的＝产值）。下面是产值调整和收款明细。', 'O', height=48)
    widths(ws, {'A': 6, 'B': 13, 'C': 18, 'D': 10, 'E': 17, 'F': 11, 'G': 11, 'H': 11, 'I': 8, 'J': 12, 'K': 11, 'L': 11, 'M': 11, 'N': 12, 'O': 13})
    plain(ws, 3, 'A', '单位')
    inp(ws, 3, 'B')
    ws.merge_cells('B3:C3')
    plain(ws, 3, 'D', '起始月')
    inp(ws, 3, 'E', None, INT)
    plain(ws, 3, 'F', '截止月')
    inp(ws, 3, 'G', None, INT)
    dv_list(ws, f"='{WLD}'!$B${D0}:$B${D0 + N_WL - 1}", 'B3')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'E3')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'G3')
    helper(ws, 1, 'Z', '=B3&""')
    helper(ws, 2, 'Z', '=IF(ISNUMBER(E3),MAX(1,MIN(12,INT(E3))),1)', INT)
    helper(ws, 3, 'Z', '=IF(ISNUMBER(G3),MAX(1,MIN(选月,INT(G3))),选月)', INT)
    helper(ws, 4, 'Z', '=">="&(选年*100+对账起)')
    helper(ws, 5, 'Z', '="<="&(选年*100+对账止)')
    helper(ws, 6, 'Z', '="<"&(选年*100+对账起)')
    nm('对账单位', f"'{DZ}'!$Z$1")
    nm('对账起', f"'{DZ}'!$Z$2")
    nm('对账止', f"'{DZ}'!$Z$3")
    nm('dz_ge', f"'{DZ}'!$Z$4")
    nm('dz_le', f"'{DZ}'!$Z$5")
    nm('dz_lt', f"'{DZ}'!$Z$6")
    ws.column_dimensions['Z'].hidden = True
    c = ws.cell(5, 1, '=公司名称&" 对账单　　对方："&对账单位&"　　期间："&选年&"年"&对账起&"月～"&对账止&"月"&IF(对账起>对账止,"（起始月比截止月晚）","")')
    c.font = F_SECTION
    ws.merge_cells('A5:O5')
    heads(ws, 6, 'A', ['', '期初余额', '', '本期合同应收', '', '本期产值调整', '', '本期收款', '', '期末余额'])
    for a, b in (('B6', 'C6'), ('D6', 'E6'), ('F6', 'G6'), ('H6', 'I6'), ('J6', 'K6')):
        ws.merge_cells(f'{a}:{b}')
    g0 = 'IF(对账单位="",0,'
    vals = {
        'B': f'={g0}SUMIFS({w("ar_A")},{w("name")},对账单位)+SUMIFS({dg("net_b")},{dg("payer")},对账单位)'
             f'+SUMIFS({tz("net")},{tz("payer")},对账单位,{tz("ym")},c_gey,{tz("ym")},dz_lt)'
             f'-SUMIFS({zj("net")},{zj("type")},"收款",{zj("party")},对账单位,{zj("ym")},c_gey,{zj("ym")},dz_lt))',
        'D': f'={g0}SUMIFS({dg("net_d")},{dg("payer")},对账单位))',
        'F': f'={g0}SUMIFS({tz("net")},{tz("payer")},对账单位,{tz("ym")},dz_ge,{tz("ym")},dz_le))',
        'H': f'={g0}SUMIFS({zj("net")},{zj("type")},"收款",{zj("party")},对账单位,{zj("ym")},dz_ge,{zj("ym")},dz_le))',
        'J': '=B7+D7+F7-H7',
    }
    for c_, f in vals.items():
        total(ws, 7, c_, f, MONEY)
        ws.merge_cells(f'{c_}7:{CL(col(c_) + 1)}7')
    plain(ws, 7, 'A', '金额')
    plain(ws, 8, 'A', '="核对：期末余额－应收账款表期末＝"&TEXT(IF(对账止=选月,J7-SUMIFS(' + w("ar_M") + ',' + w("name") + ',对账单位),0),"0.00")&"（截止月＝首页月份时应为 0）"')
    ws['A8'].font = F_NOTE
    ws.merge_cells('A8:O8')
    ROWS['dz_sum'] = 7
    row = 10
    section(ws, row, '一、租赁明细')
    row += 1
    heads(ws, row, 'A', ['序号', '合同编号', '项目', '设备编号', '设备类型', '起租日期', '停租日期', '月租金', '本期天数', '租金', '进出场费', '维保',
                         '附墙', '产值合计', '应收金额'], height=30)
    row += 1
    c0 = ROWS['dz_con0'] = row
    for i in range(1, N_DZ_CON + 1):
        rr = row
        helper(ws, rr, 'X', f'=IFERROR(MATCH({i},{dg("dz_cnt")},0),"")', INT)
        p_ = f'$X{rr}'
        g = lambda k: f'INDEX({dg(k)},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        for c_, k in (('B', 'no'), ('C', 'proj'), ('D', 'eq'), ('E', 'type')):
            plain(ws, rr, c_, f'=IF({p_}="","",{g(k)}&"")')
        plain(ws, rr, 'F', f'=IF({p_}="","",IF({g("st")}=0,"",{g("st")}))', DATE)
        plain(ws, rr, 'G', f'=IF({p_}="","",IF({g("e")}={FAR},"",{g("e")}))', DATE)
        plain(ws, rr, 'H', f'=IF({p_}="","",{g("rent")})', MONEY)
        plain(ws, rr, 'I', f'=IF({p_}="","",{g("days_d")})', '0;-0;"-"')
        for c_, k in (('J', 'rent_d'), ('K', 'fee_d'), ('L', 'maint_d'), ('M', 'wall_d'), ('N', 'gross_d'), ('O', 'net_d')):
            plain(ws, rr, c_, f'=IF({p_}="","",{g(k)})', MONEY)
        row += 1
    total(ws, row, 'A', '小计')
    for c_ in 'BCDEFGH':
        total(ws, row, c_)
    for c_ in 'IJKLMNO':
        total(ws, row, c_, f'=SUM({c_}{c0}:{c_}{row - 1})', MONEY if c_ != 'I' else '0;-0;"-"')
    row += 2
    section(ws, row, '二、产值调整')
    row += 1
    heads(ws, row, 'A', ['序号', '日期', '合同编号', '项目', '金额', '说明', '', '', '', '', '', '', '', '', '应收金额'])
    row += 1
    t0 = ROWS['dz_tz0'] = row
    for i in range(1, N_DZ_TZ + 1):
        rr = row
        helper(ws, rr, 'X', f'=IFERROR(MATCH({i},cx_tz,0),"")', INT)
        p_ = f'$X{rr}'
        g = lambda k: f'INDEX({tz(k)},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        plain(ws, rr, 'B', f'=IF({p_}="","",{g("date")})', DATE)
        plain(ws, rr, 'C', f'=IF({p_}="","",{g("no")}&"")')
        plain(ws, rr, 'D', f'=IF({p_}="","",{g("item")}&"")')
        plain(ws, rr, 'E', f'=IF({p_}="","",{g("amt")})', MONEY)
        plain(ws, rr, 'F', f'=IF({p_}="","",{g("note")}&"")')
        ws.merge_cells(f'F{rr}:N{rr}')
        plain(ws, rr, 'O', f'=IF({p_}="","",{g("net")})', MONEY)
        row += 1
    total(ws, row, 'A', '小计')
    total(ws, row, 'E', f'=SUM(E{t0}:E{row - 1})', MONEY)
    total(ws, row, 'O', f'=SUM(O{t0}:O{row - 1})', MONEY)
    row += 2
    section(ws, row, '三、收款明细')
    row += 1
    heads(ws, row, 'A', ['序号', '日期', '账户', '摘要', '', '', '', '', '', '', '', '', '', '凭证号', '收款金额'])
    row += 1
    z0 = ROWS['dz_zj0'] = row
    for i in range(1, N_DZ_ZJ + 1):
        rr = row
        helper(ws, rr, 'X', f'=IFERROR(MATCH({i},cx_zj,0),"")', INT)
        p_ = f'$X{rr}'
        g = lambda k: f'INDEX({zj(k)},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        plain(ws, rr, 'B', f'=IF({p_}="","",{g("date")})', DATE)
        plain(ws, rr, 'C', f'=IF({p_}="","",{g("acct")}&"")')
        plain(ws, rr, 'D', f'=IF({p_}="","",{g("memo")}&"")')
        ws.merge_cells(f'D{rr}:M{rr}')
        plain(ws, rr, 'N', f'=IF({p_}="","",{g("voucher")}&"")')
        plain(ws, rr, 'O', f'=IF({p_}="","",{g("net")})', MONEY)
        row += 1
    total(ws, row, 'A', '小计')
    total(ws, row, 'O', f'=SUM(O{z0}:O{row - 1})', MONEY)
    row += 2
    plain(ws, row, 'A', '对方确认（签字盖章）：')
    ws.merge_cells(f'A{row}:F{row}')
    plain(ws, row, 'J', '="制表："&制表')
    ws.merge_cells(f'J{row}:O{row}')
    ws.column_dimensions['X'].hidden = True


# ===================================================================================== 首页
def _home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, f'{CO} 塔吊、升降机租赁 · 内部帐务报表本（首页）', 'J')
    note(ws, '在 B4 选年份、E4 选月份，所有报表跟着变。数都来自录入本（A082-1_录入本.xlsx，要放在同一个资料夹；打开时选「更新链接」）。'
             '下面是本月、本年的主要数字和要处理的问题（红色＝要改）。各表怎么算见「使用说明」。', 'J', height=48)
    widths(ws, {'A': 30, 'B': 15, 'C': 15, 'D': 3, 'E': 44, 'F': 15, 'G': 3, 'H': 16, 'I': 40, 'J': 3})
    for ref in ('B4', 'E4'):
        ws[ref].alignment = Alignment(horizontal='center', vertical='center')
    plain(ws, 4, 'A', '年份 →')
    c = plain(ws, 4, 'C', '月份 →')
    c.alignment = Alignment(horizontal='right', vertical='center')
    c = ws.cell(3, 1, f'=IFERROR(IF(N({r.at(JC, "$C$" + str(SET["open"]))})>0,"✔ 录入本已连上","✘ 开账日期没填"),"✘ 录入本没连上：先打开录入本，再点「更新链接」")')
    c.font = F_WARN
    ws.merge_cells('A3:E3')
    c = ws.cell(4, 6, '=公司名称')
    c.font = F_SECTION
    ws.merge_cells('F4:I4')
    lr = lambda key, period: (f"INDEX('{LR}'!$B${ROWS[key]}:$M${ROWS[key]},选月)" if period == 'm' else f"'{LR}'!$N${ROWS[key]}")
    heads(ws, 6, 'A', ['利润（利润表）', '本月', '本年累计'])
    kp = [('产值（含税，参考）', 'lr_output'), ('扣除税点后收入', 'lr_net'), ('成本合计（含折旧）', 'lr_cost'), ('毛利', 'lr_gross'),
          ('期间费用', 'lr_exp'), ('其他收支', 'lr_other'), ('利润', 'lr_profit')]
    for i, (lab, key) in enumerate(kp):
        rr = 7 + i
        (total if key == 'lr_profit' else plain)(ws, rr, 'A', lab)
        for c_, p in (('B', 'm'), ('C', 'y')):
            (total if key == 'lr_profit' else auto)(ws, rr, c_, '=' + lr(key, p), MONEY)
    cf_bad(ws, 'B13:C13', 'N(B13)<0')
    heads(ws, 6, 'E', ['资产负债（月末）', '金额'])
    bl, br, bh = ROWS['bs_l'], ROWS['bs_r'], ROWS['bs_h']
    bsv = [('货币资金', f"='{BS}'!C{bl['cash']}"), ('应收账款（减预收）', f"='{BS}'!K{bh['ar_pos']}-'{BS}'!K{bh['ar_neg']}"),
           ('应付账款（减预付）', f"='{BS}'!K{bh['ap_pos']}-'{BS}'!K{bh['ap_neg']}"), ('借款余额', f"='{BS}'!G{br['sl']}+'{BS}'!G{br['ll']}"),
           ('固定资产净值', f"='{BS}'!C{bl['fa_net']}"), ('资产总计', f"='{BS}'!C{ROWS['bs_total']}"), ('负债合计', f"='{BS}'!G{br['liab']}"),
           ('所有者权益', f"='{BS}'!G{br['eq']}")]
    for i, (lab, f) in enumerate(bsv):
        plain(ws, 7 + i, 'E', lab)
        auto(ws, 7 + i, 'F', f, MONEY)
    sb = SBc2.nm
    heads(ws, 16, 'A', ['设备（月末）', '台数', ''])
    eqv = [('在册设备', f'=SUM({sb("heldM")})'), ('使用中', f'=COUNTIFS({sb("status")},"使用中",{sb("heldM")},1)'),
           ('闲置', f'=COUNTIFS({sb("status")},"闲置",{sb("heldM")},1)'),
           ('维修／停用／报废', f'=COUNTIFS({sb("status")},"维修",{sb("heldM")},1)+COUNTIFS({sb("status")},"停用",{sb("heldM")},1)+COUNTIFS({sb("status")},"报废",{sb("heldM")},1)'),
           ('本月利用率（在场天数÷可用天数）', f'=IF(SUM({sb("avail_m")})=0,"",SUM({sb("days_m")})/SUM({sb("avail_m")}))')]
    for i, (lab, f) in enumerate(eqv):
        plain(ws, 17 + i, 'A', lab)
        auto(ws, 17 + i, 'B', f, PCT if '利用率' in lab else INT)
    # checks
    heads(ws, 16, 'E', ['要处理的问题', '数量／金额'])
    X = r.X
    tips = [(JC, ENTc['tip'], ENT0, ENT1, '基础资料（合同主体）'), (LB, LBc['tip'], R0, LB1, '收支类别'), (WL, WLc['tip'], R0, WL1, '往来单位'),
            (SB, SBc['tip'], R0, SB1, '设备台账'), (HT, HTc['tip'], R0, HT1, '租赁合同'), (TZ, TZc['tip'], R0, TZ1, '产值调整'),
            (ZJ, ZJc['tip'], R0, ZJ1, '资金流水'), (FY, FYc['tip'], R0, FY1, '费用登记'), (JK, JKc['tip'], R0, JK1, '借款'),
            (QC, QCc['tip'], R0, QC1, '期初余额')]
    rr = 17
    bsck = ROWS['bs_check']
    checks = [('资产负债表核对（期末）应为 0', f"='{BS}'!C{bsck}", MONEY),
              ('资产负债表核对（年初）应为 0', f"='{BS}'!D{bsck}", MONEY),
              ('待查金额（期末，见资产负债表右边）', f"='{BS}'!K{bh['dc']}", MONEY),
              ('收入汇总核对（应为 0）', f"='{SR}'!N{ROWS['sr_check']}", MONEY),
              ('资金账户名称重复', '=SUMPRODUCT((zy_name<>"")*(zy_first=0))', INT)]
    for t in tips:
        sh, cl, a, b, lab = t
        rg = f'{X(sh)}${cl}${a}:${cl}${b}'
        checks.append((f'{lab}：要改的（红色问题提示）', f'=SUMPRODUCT(({rg}<>"")*(LEFT({rg},2)<>"注意")*(LEFT({rg},1)<>"（"))', INT))
    for lab, f, fmt in checks:
        plain(ws, rr, 'E', lab)
        auto(ws, rr, 'F', f, fmt)
        cf_bad(ws, f'F{rr}', f'ABS(N(F{rr}))>=0.005')
        rr += 1
    plain(ws, rr, 'E', '开账日期')
    auto(ws, rr, 'F', '=IF(开账日=0,"没填",IF(选年<YEAR(开账日),"首页年份早于开账",TEXT(开账日,"yyyy-mm-dd")))')
    cf_bad(ws, f'F{rr}', f'OR(F{rr}="没填",F{rr}="首页年份早于开账")')
    rr += 1
    ROWS['home_last'] = rr
    # sheet list
    heads(ws, 6, 'H', ['报表', '内容'])
    desc = [(LR, '按月的收入、成本、费用、利润（1～首页月份）'), (BS, '期末、年初；核对应为 0'), (SR, '按设备类型、合同主体（跟原来的收入汇总一样）'),
            (CBH, '按费用类别 × 月，按设备类型'), (SY, '每台设备的天数、利用率、收入、成本、折旧、毛利'), (SBZ, '状态、所在项目、累计折旧、净值'),
            (YS, '每个客户、合作方的应收'), (YF, '供应商的应付，押金借支等其他往来'), (DZ, '选单位和月份，打印给对方核对'), (ZY, '每个账户的收支、余额'),
            (SM, '怎么录、怎么算、报表怎么连动')]
    for i, (sh, d) in enumerate(desc):
        c = ws.cell(7 + i, 8, sh)
        c.hyperlink = f"#'{sh}'!A1"
        c.font = F_LINK
        c.border = BORDER
        plain(ws, 7 + i, 'I', d)
    ws.freeze_panes = 'A5'
