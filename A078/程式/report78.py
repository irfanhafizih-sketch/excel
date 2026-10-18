"""Build A078-2_报表本.xlsx sheets (ext=True: '[1]Sheet' links to the entry book; ext=False: local refs for testing)."""
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout78 import *

HOME, BS, PL, ZJR, ARS, APS, DZ, WLR, FYM, QXJ, XYK, WY, ZC, CX, SM, DG, DWG = (
    '首页', '资产负债表', '利润表', '资金收支', '应收汇总', '应付汇总', '单位对账', '往来核对', '费用明细', '汽修经营', '信用卡',
    '物业', '租车', '流水查询', '使用说明', '底稿', '单位底稿')
REPORT_SHEETS = [HOME, BS, PL, ZJR, ARS, APS, DZ, WLR, FYM, QXJ, XYK, WY, ZC, CX, SM, DG, DWG]
NSLOT = 3                                  # company columns (三家公司)
N_ENT = 10                                 # 主体 shown in the 往来 matrix
PL_SECTIONS = [('主营收入', 25), ('其他收入', 10), ('营业成本', 25), ('期间费用', 25), ('财务费用', 8), ('税费', 10), ('其他支出', 8)]
EXP_ATTRS = ['营业成本', '期间费用', '财务费用', '税费', '其他支出']
SPECIAL = [CAT_LABOR, CAT_PARTS, CAT_OTHER_REPAIR, CAT_MATERIAL, CAT_DIRECT, CAT_ADJ, CAT_DEP, CAT_INTEREST, CAT_SDISC,
           CAT_PDISC, CAT_DISPOSAL]           # codes 1..11; 12 = the 本集团修车 category
SF_CATS = sorted({c for _k, a, b in SF_CHARGES for c in (a, b)})
N_PARTY = WL1 - R0 + 1                     # 1500 rows in 单位底稿
N_VEH, N_LOAN, N_UNIT, N_ACC = CL1 - R0 + 1, DK1 - R0 + 1, UNIT1 - B0 + 1, ACC1 - B0 + 1
ROWS = {}
NAMES = {}                                 # short defined names for long ranges (filled while building)


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def arr(items):
    return '{' + ','.join(f'"{x}"' for x in items) + '}'


class R:
    """ranges of the entry book; each one gets a short defined name (zj_amt, xs_total, …) so the formulas stay small."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def ys(self, k): return self.n('ys', YS, YSc, k, R0, YS1)
    def xs(self, k): return self.n('xs', XS, XSc, k, R0, XS1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def ll(self, k): return self.n('ll', LL, LLc, k, R0, LL1)
    def bl(self, k): return self.n('bl', BL, BLc, k, R0, BL1)
    def ht(self, k): return self.n('ht', HT, HTc, k, R0, HT1)
    def sf(self, k): return self.n('sf', SF, SFc, k, R0, SF1)
    def cl(self, k): return self.n('cl', CL, CLc, k, R0, CL1)
    def dk(self, k): return self.n('dk', DK, DKc, k, R0, DK1)
    def nb(self, k): return self.n('nb', NB, NBc, k, R0, NB1)
    def qa(self, k): return self.n('qa', QC, QAc, k, Q0, QA1)
    def qb(self, k): return self.n('qb', QC, QBc, k, Q0, QB1)
    def qo(self, k): return self.n('qo', QC, QOc, k, Q0, QO1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, B0, ACC1)
    def ent(self, k): return self.n('ent', JC, ENTc, k, B0, ENT1)
    def dep(self, k): return self.n('dep', JC, DEPc, k, B0, DEP1)
    def unit(self, k): return self.n('unit', JC, UNITc, k, B0, UNIT1)
    def lb(self, k): return self.n('lb', LB, LBc, k, R0, LB1)
    def wl(self, k): return self.n('wl', WL, WLc, k, R0, WL1)


def L_(sheet):
    return f"'{sheet}'!"


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


def qo_item(r, co, item):
    return f'SUMIFS({r.qo("amt")},{r.qo("co")},{co},{r.qo("item")},"{item}")'


# ===================================================================================== P&L of one category
def crit(rng, per):
    if per[0] == 'm':
        return f',{rng},{per[1]}'
    if per[0] == 'ytd':
        return f',{rng},c_ge,{rng},c_le'
    if per[0] == 'lt':
        return f',{rng},c_lt'
    return f',{rng},c_le'


def plcat(r, cat, code, sff, co, per):
    """amount of category `cat` (natural direction: revenue / cost positive) for company `co` ("?*" = all) in period per."""
    zj, ys, sf, nb, xs, ll, cg, bl, cl = r.zj, r.ys, r.sf, r.nb, r.xs, r.ll, r.cg, r.bl, r.cl
    t = [f'SUMIFS({zj("pl")},{zj("cou")},{co},{zj("cat")},{cat}{crit(zj("ym"), per)})',
         f'SUMIFS({ys("pl")},{ys("co")},{co},{ys("cat")},{cat}{crit(ys("ym"), per)})',
         f'SUMIFS({sf("rent_used")},{sf("co")},{co},{sf("rcat")},{cat}{crit(sf("ym"), per)})']
    sfs = '+'.join(f'SUMIFS({sf(k)},{sf("co")},{co},{sf("dir")},IF({cat}="{a}","出租",IF({cat}="{b}","承租","-")){crit(sf("ym"), per)})'
                   for k, a, b in SF_CHARGES)
    t.append(f'IF({sff}=1,{sfs},0)')
    t.append(f'SUMIFS({nb("amt")},{nb("a")},{co},{nb("cat_a")},{cat},{nb("kind")},"公司间服务"{crit(nb("ym"), per)})'
             f'-SUMIFS({nb("amt")},{nb("a")},{co},{nb("cat_a")},{cat},{nb("kind")},"费用分摊"{crit(nb("ym"), per)})'
             f'+SUMIFS({nb("amt")},{nb("b")},{co},{nb("catb")},{cat}{crit(nb("ym"), per)})')
    qx = f'OR({co}="?*",{co}=汽修名)'
    if per[0] == 'm':
        ym = per[1]
        dep = (f'IF(({ym})>=开账月,SUMIFS({cl("mdep")},{cl("co")},{co},{cl("start")},"<="&({ym}),{cl("end")},">="&({ym}),'
               f'{cl("dispym")},">="&({ym})),0)')
    else:
        dep = f'SUMIFS({veh("dep_ytd" if per[0] == "ytd" else "dep_cum")},{veh("co")},{co})'
    sp = [f'IF({qx},SUMIFS({xs("labor")},{xs("counted")},1{crit(xs("ym"), per)}),0)',
          f'IF({qx},SUMIFS({xs("parts")},{xs("counted")},1{crit(xs("ym"), per)}),0)',
          f'IF({qx},SUMIFS({xs("other")},{xs("counted")},1{crit(xs("ym"), per)}),0)',
          f'IF({qx},SUMIFS({ll("cost")},{ll("counted")},1{crit(ll("ym"), per)})+SUMIFS({cg("amt")},{cg("counted")},1,{cg("mode")},"直接进成本"{crit(cg("ym"), per)}),0)',
          f'IF({qx},SUMIFS({bl("cost")},{bl("kind")},"补录直接领用"{crit(bl("ym"), per)}),0)',
          f'IF({qx},SUMIFS({bl("cost")},{bl("kind")},"<>补录直接领用"{crit(bl("ym"), per)}),0)',
          dep,
          f'SUMIFS({zj("int_used")},{zj("cou")},{co}{crit(zj("ym"), per)})',
          f'-SUMIFS({zj("disc")},{zj("cou")},{co},{zj("nature")},"收回应收"{crit(zj("ym"), per)})',
          f'-SUMIFS({zj("disc")},{zj("cou")},{co},{zj("nature")},"支付应付"{crit(zj("ym"), per)})',
          f'SUMIFS({veh("disp_amt")},{veh("co")},{co}{crit(veh("dispym"), per)})',
          f'SUMIFS({xs("total")},{xs("counted")},1,{xs("inner")},IF({co}="?*","<>-",{co}){crit(xs("ym"), per)})']
    return '+'.join(t) + f'+IF({code}=0,0,CHOOSE({code},{",".join(sp)}))'


# vehicle helper table on 租车 (rows V0..V1) and loan table (rows K0..K1)
V0 = 6
V1 = V0 + N_VEH - 1
VEHc = dict(plate='A', co='B', model='C', buy='D', cost='E', mdep='F', dep_m='G', dep_ytd='H', dep_cum='I', nbv='J',
            inc_m='K', inc_ytd='L', exp_ytd='M', int_ytd='N', profit_ytd='O', unpaid='P', ins='Q', insp='R', tip='S',
            sidx='U', eidx='V', didx='W', pre='X', base='Y', owned='Z', disp_amt='AA', dispym='AB', pay='AC', dloan='AD',
            paypost='AE', payall='AF')
K0 = V1 + 5
K1 = K0 + N_LOAN - 1
LOANc = dict(id='A', co='B', lender='C', plate='D', principal='E', rate='F', n='G', method='H', pay='I', k='J', left='K',
             prin_ytd='L', int_ytd='M', remain='N', next='O', tip='P', base='U', recv='V', prin_cum='W', int_m='X',
             fa_add='Y', post='Z', mode='AA', first='AB', paid0='AC')


def build_report(wb, ext):
    NAMES.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    _home_names(wb, s[HOME], r)
    _zc(s[ZC], r)             # vehicle / loan helpers are used by 底稿 and 资产负债表
    _dg(s[DG], r)
    _dwg(s[DWG], r)
    _zjr(s[ZJR], r)
    _wlr(s[WLR], r)
    _pl(s[PL], r)
    _bs(s[BS], r)
    _ars(s[ARS], r, 'ar')
    _ars(s[APS], r, 'ap')
    _dz(s[DZ], r)
    _fym(s[FYM], r)
    _qxj(s[QXJ], r)
    _xyk(s[XYK], r)
    _wy(s[WY], r)
    _cx(s[CX], r)
    _sm(s[SM])
    _home(s[HOME], r)
    for n in (DG, DWG):
        s[n].sheet_state = 'hidden'
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================================== 首页 selectors and names
def _home_names(wb, ws, r):
    inp(ws, 4, 'B', '汽修'); inp(ws, 4, 'D', 2026, INT); inp(ws, 4, 'F', 11, INT)
    h = lambda row, label, f, fmt=None: (helper(ws, row, 'Y', label), helper(ws, row, 'Z', f, fmt))
    h(2, '本月', '=选年*100+选月', INT)
    h(3, '年初', '=选年*100+1', INT)
    h(4, '月末', '=EOMONTH(DATE(选年,选月,1),0)', DATE)
    h(5, '月初', '=DATE(选年,选月,1)', DATE)
    h(6, '开账日', f'={r.X(QC)}${QC_DATE[0]}${QC_DATE[1:]}', DATE)
    h(7, '开账月', '=YEAR(开账日)*100+MONTH(开账日)', INT)
    h(8, '汽修名', f'={r.X(QC)}${QC_QX[0]}${QC_QX[1:]}&""')
    h(9, '修车类别', f'={r.X(QC)}${QC_INREP[0]}${QC_INREP[1:]}&""')
    h(10, '公司条件', '=IF(选公司="合计","?*",选公司)')
    h(11, '含汽修', '=IF(OR(选公司="合计",选公司=汽修名),1,0)', INT)
    for j in range(NSLOT):
        x = f'IFERROR(INDEX({r.c(JC, COLc, B0, COL1)},{j + 1})&"","")'
        h(12 + j, f'公司{j + 1}', f'=IF({x}="通用","",{x})')
    h(16, '公司数', f'=COUNTIF($Z$12:$Z${11 + NSLOT},"?*")', INT)
    h(17, '月末序', '=选年*12+选月', INT)
    h(18, '年初序', '=选年*12+1', INT)
    h(19, '开账序', '=YEAR(开账日)*12+MONTH(开账日)', INT)
    h(20, '上月末', '=EOMONTH(DATE(选年,选月,1),-1)', DATE)
    for k in range(1, NSLOT + 2):
        helper(ws, 21 + k, 'Z', f'=IF({k}<=公司数,INDEX($Z$12:$Z${11 + NSLOT},{k}),IF({k}=公司数+1,"合计",""))')
    helper(ws, 22, 'Y', '公司下拉')
    for row, label, f in ((2, 'c_lt', '="<"&本月'), (3, 'c_le', '="<="&本月'), (4, 'c_ge', '=">="&年初')):
        helper(ws, row, 'W', label); helper(ws, row, 'X', f)
    names = {'选公司': "'首页'!$B$4", '选年': "'首页'!$D$4", '选月': "'首页'!$F$4"}
    for row, nm in ((2, '本月'), (3, '年初'), (4, '月末'), (5, '月初'), (6, '开账日'), (7, '开账月'), (8, '汽修名'), (9, '修车类别'),
                    (10, '公司条件'), (11, '含汽修'), (16, '公司数'), (17, '月末序'), (18, '年初序'), (19, '开账序'), (20, '上月末')):
        names[nm] = f"'首页'!$Z${row}"
    for j in range(NSLOT):
        names[f'公司{j + 1}'] = f"'首页'!$Z${12 + j}"
    names['L_选公司'] = f"OFFSET('首页'!$Z$22,0,0,公司数+1,1)"
    for row, nm_ in ((2, 'c_lt'), (3, 'c_le'), (4, 'c_ge')):
        names[nm_] = f"'首页'!$X${row}"
    names['L_选单位'] = f"OFFSET('{DWG}'!$A$5,0,0,MAX(1,COUNTIF('{DWG}'!$A$5:$A${4 + N_PARTY},\"?*\")),1)"
    names['L_选账户'] = f"OFFSET('{ZJR}'!$A$6,0,0,MAX(1,COUNTIF('{ZJR}'!$A$6:$A${5 + N_ACC},\"?*\")),1)"
    names['L_选卡'] = f"OFFSET('{XYK}'!$A$6,0,0,MAX(1,COUNTIF('{XYK}'!$A$6:$A$15,\"?*\")),1)"
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    for c in 'WXYZ':
        ws.column_dimensions[c].hidden = True


def slot(j):
    return f'公司{j + 1}'


# ===================================================================================== 底稿 (category × company)
DG0 = 5
DG1 = DG0 + (LB1 - R0)
DGc = dict(name='A', attr='B', sign='C', key='D', sff='E', code='F')


def dg_col(j, per):
    """column letter in 底稿 of company slot j (0..NSLOT, NSLOT = 合计) and period 0=本月 1=本年 2=开账以来."""
    return L(7 + j * 3 + per)


def _dg(ws, r):
    title(ws, f'{CO} 底稿：每个收支类别 × 公司（本月、本年累计、开账以来）', dg_col(NSLOT, 2))
    note(ws, '隐藏的计算表：利润表、资产负债表、首页都从这里取数。别改。', dg_col(NSLOT, 2), height=20)
    heads(ws, 3, 'A', ['收支类别', '属性', '损益方向', '键', '收费账单类别', '自动码'])
    for j in range(NSLOT + 1):
        for p, t in enumerate(['本月', '本年累计', '开账以来']):
            head(ws, 3, dg_col(j, p), t)
            helper(ws, 4, dg_col(j, p), f'={slot(j)}' if j < NSLOT else '合计')
    for i in range(LB1 - R0 + 1):
        row = DG0 + i
        A = f'$A{row}'
        auto(ws, row, 'A', f'=IFERROR(INDEX({r.lb("name")},{i + 1})&"","")')
        auto(ws, row, 'B', f'=IF({A}="","",IFERROR(INDEX({r.lb("attr")},{i + 1})&"",""))')
        auto(ws, row, 'C', f'=IF({A}="",0,IF(OR(B{row}="主营收入",B{row}="其他收入"),1,IF(ISNUMBER(MATCH(B{row},{arr(EXP_ATTRS)},0)),-1,0)))', INT)
        auto(ws, row, 'D', f'=IF(OR({A}="",B{row}=""),"",B{row}&"#"&COUNTIF($B${DG0}:B{row},B{row}))')
        auto(ws, row, 'E', f'=IF({A}="",0,IF(ISNUMBER(MATCH({A},{arr(SF_CATS)},0)),1,0))', INT)
        auto(ws, row, 'F', f'=IF({A}="",0,IFERROR(MATCH({A},{arr(SPECIAL)},0),IF({A}=修车类别,12,0)))', INT)
        for j in range(NSLOT):
            co = f'{dg_col(j, 0)}$4'
            for p, per in enumerate([('m', '本月'), ('ytd',), ('cum',)]):
                auto(ws, row, dg_col(j, p), f'=IF(OR({A}="",{co}=""),0,{plcat(r, A, f"$F{row}", f"$E{row}", co, per)})', MONEY)
        for p in range(3):
            auto(ws, row, dg_col(NSLOT, p), '=' + '+'.join(f'{dg_col(j, p)}{row}' for j in range(NSLOT)), MONEY)
    ws.freeze_panes = 'G5'


def dg_rng(j, per):
    return nm(f'dg_{dg_col(j, per)}', loc(DG, dg_col(j, per), DG0, DG1))


def dg_profit(j, per):
    return f"SUMPRODUCT({nm('dg_sign', loc(DG, 'C', DG0, DG1))},{dg_rng(j, per)})"


def dg_attr(j, per, attrs):
    return '+'.join(f'SUMIFS({dg_rng(j, per)},{nm("dg_attr", loc(DG, "B", DG0, DG1))},"{a}")' for a in attrs)


# ===================================================================================== 单位底稿 (party × company)
W0 = 5
W1 = W0 + N_PARTY - 1
DWc = dict(name='A', type='B', settle='C', days='D',
           ar_open='E', ar_new='F', ar_rec='G', ar_disc='H', ar_end='I', ar_nd='J', ar_od='K', ar_n30='L', ar_n60='M',
           ar_n90='N', ar_b1='O', ar_b2='P', ar_b3='Q', ar_b4='R', ar_seq='S',
           ap_open='T', ap_new='U', ap_rec='V', ap_disc='W', ap_end='X', ap_nd='Y', ap_od='Z', ap_n30='AA', ap_n60='AB',
           ap_n90='AC', ap_b1='AD', ap_b2='AE', ap_b3='AF', ap_b4='AG', ap_seq='AH',
           wl_sel='AU', wl_seq='AV', cutoff='AW')
SLOT_AR, SLOT_AP, SLOT_WL = 'AI', 'AM', 'AQ'     # 4 columns each


def dw(k):
    return nm(f'dw_{k}', loc(DWG, DWc[k], W0, W1))


def ar_parts(r, p, co, qx, kind, per):
    """(charges, receipts, discounts) formulas of party p for company criterion co, 'ar' or 'ap', period per."""
    xs, cg, ys, sf, zj, bl, qa = r.xs, r.cg, r.ys, r.sf, r.zj, r.bl, r.qa
    if kind == 'ar':
        ch = [f'IF({qx},SUMIFS({xs("total")},{xs("cust")},{p},{xs("counted")},1,{xs("inner")},"-"{crit(xs("ym"), per)}),0)',
              f'SUMIFS({ys("amt")},{ys("co")},{co},{ys("party")},{p},{ys("kind")},"应收"{crit(ys("ym"), per)})',
              f'SUMIFS({sf("total")},{sf("co")},{co},{sf("party")},{p},{sf("dir")},"出租"{crit(sf("ym"), per)})']
        nat, a, b = '收回应收', 'inc', 'out'
    else:
        ch = [f'IF({qx},SUMIFS({cg("amt")},{cg("sup")},{p},{cg("counted")},1{crit(cg("ym"), per)})'
              f'+SUMIFS({bl("ap")},{bl("sup")},{p}{crit(bl("ym"), per)}),0)',
              f'SUMIFS({ys("amt")},{ys("co")},{co},{ys("party")},{p},{ys("kind")},"应付"{crit(ys("ym"), per)})',
              f'SUMIFS({sf("total")},{sf("co")},{co},{sf("party")},{p},{sf("dir")},"承租"{crit(sf("ym"), per)})']
        nat, a, b = '支付应付', 'out', 'inc'
    rec = (f'SUMIFS({zj(a)},{zj("cou")},{co},{zj("party")},{p},{zj("nature")},"{nat}"{crit(zj("ym"), per)})'
           f'-SUMIFS({zj(b)},{zj("cou")},{co},{zj("party")},{p},{zj("nature")},"{nat}"{crit(zj("ym"), per)})')
    disc = f'SUMIFS({zj("disc")},{zj("cou")},{co},{zj("party")},{p},{zj("nature")},"{nat}"{crit(zj("ym"), per)})'
    return '+'.join(ch), rec, disc


def opening(r, p, co, kind):
    return f'SUMIFS({r.qa("ar" if kind == "ar" else "ap")},{r.qa("co")},{co},{r.qa("party")},{p})'


def _dwg(ws, r):
    title(ws, f'{CO} 单位底稿：每个往来单位的应收、应付、往来（首页选的公司；资产负债表用各公司的余额）', 'AW')
    note(ws, '隐藏的计算表，别改。', 'AW', height=20)
    for k, t in (('name', '往来单位'), ('type', '类型'), ('settle', '结算'), ('days', '账期'), ('cutoff', '逾期截止日')):
        head(ws, 3, DWc[k], t)
    labels = {'open': '月初余额', 'new': '本月新增', 'rec': '本月收付', 'disc': '本月优惠', 'end': '月末余额', 'nd': '未到期',
              'od': '逾期', 'n30': '近30天', 'n60': '近60天', 'n90': '近90天', 'b1': '0-30天', 'b2': '31-60天', 'b3': '61-90天',
              'b4': '90天以上', 'seq': '序号'}
    for kind, nm in (('ar', '应收'), ('ap', '应付')):
        for k, t in labels.items():
            head(ws, 3, DWc[f'{kind}_{k}'], nm + t)
    for j in range(NSLOT):
        for base, t in ((SLOT_AR, '应收'), (SLOT_AP, '应付'), (SLOT_WL, '往来')):
            c = L(col(base) + j)
            head(ws, 3, c, f'{t}·公司{j + 1}')
            helper(ws, 4, c, f'={slot(j)}')
    head(ws, 3, DWc['wl_sel'], '往来(选的公司)'); head(ws, 3, DWc['wl_seq'], '往来序号')
    co, qx = '公司条件', '(含汽修=1)'
    zj, xs, ys, sf, cg, bl, qa, qb = r.zj, r.xs, r.ys, r.sf, r.cg, r.bl, r.qa, r.qb
    for i in range(N_PARTY):
        row = W0 + i
        p = f'$A{row}'
        g = f'{p}=""'
        auto(ws, row, 'A', f'=IFERROR(INDEX({r.wl("name")},{i + 1})&"","")')
        auto(ws, row, 'B', f'=IF({g},"",INDEX({r.wl("type")},{i + 1})&"")')
        auto(ws, row, 'C', f'=IF({g},"",INDEX({r.wl("settle")},{i + 1})&"")')
        auto(ws, row, 'D', f'=IF({g},0,N(INDEX({r.wl("days")},{i + 1})))', INT)
        auto(ws, row, DWc['cutoff'], f'=IF({g},"",IF($C{row}="月结",EOMONTH(月末-$D{row},-1),月末-$D{row}-1))', DATE)
        cut = f'${DWc["cutoff"]}{row}'
        for kind in ('ar', 'ap'):
            c = lambda k: f'${DWc[kind + "_" + k]}{row}'
            ch_b, rec_b, disc_b = ar_parts(r, p, co, qx, kind, ('lt',))
            ch_m, rec_m, disc_m = ar_parts(r, p, co, qx, kind, ('m', '本月'))
            auto(ws, row, DWc[kind + '_open'], f'=IF({g},0,{opening(r, p, co, kind)}+{ch_b}-({rec_b})-{disc_b})', MONEY)
            auto(ws, row, DWc[kind + '_new'], f'=IF({g},0,{ch_m})', MONEY)
            auto(ws, row, DWc[kind + '_rec'], f'=IF({g},0,{rec_m})', MONEY)
            auto(ws, row, DWc[kind + '_disc'], f'=IF({g},0,{disc_m})', MONEY)
            auto(ws, row, DWc[kind + '_end'], f'={c("open")}+{c("new")}-{c("rec")}-{c("disc")}', MONEY)
            le = 'c_le'
            if kind == 'ar':
                nd = (f'IF({qx},SUMIFS({xs("total")},{xs("cust")},{p},{xs("counted")},1,{xs("inner")},"-",{xs("ym")},{le},{xs("date")},">"&{cut}),0)'
                      f'+SUMIFS({ys("amt")},{ys("co")},{co},{ys("party")},{p},{ys("kind")},"应收",{ys("ym")},{le},{ys("due_used")},">"&月末)'
                      f'+SUMIFS({sf("total")},{sf("co")},{co},{sf("party")},{p},{sf("dir")},"出租",{sf("ym")},{le},{sf("due_used")},">"&月末)')
                newer = lambda d: (f'IF({qx},SUMIFS({xs("total")},{xs("cust")},{p},{xs("counted")},1,{xs("inner")},"-",{xs("ym")},{le},{xs("date")},">"&(月末-{d})),0)'
                                   f'+SUMIFS({ys("amt")},{ys("co")},{co},{ys("party")},{p},{ys("kind")},"应收",{ys("ym")},{le},{ys("date")},">"&(月末-{d}))'
                                   f'+SUMIFS({sf("total")},{sf("co")},{co},{sf("party")},{p},{sf("dir")},"出租",{sf("ym")},{le},{sf("month")},">"&(月末-{d}))'
                                   f'+SUMIFS({qa("ar")},{qa("co")},{co},{qa("party")},{p},{qa("date")},">"&(月末-{d}))')
            else:
                nd = (f'IF({qx},SUMIFS({cg("amt")},{cg("sup")},{p},{cg("counted")},1,{cg("ym")},{le},{cg("date")},">"&{cut})'
                      f'+SUMIFS({bl("ap")},{bl("sup")},{p},{bl("ym")},{le},{bl("date")},">"&{cut}),0)'
                      f'+SUMIFS({ys("amt")},{ys("co")},{co},{ys("party")},{p},{ys("kind")},"应付",{ys("ym")},{le},{ys("due_used")},">"&月末)'
                      f'+SUMIFS({sf("total")},{sf("co")},{co},{sf("party")},{p},{sf("dir")},"承租",{sf("ym")},{le},{sf("due_used")},">"&月末)')
                newer = lambda d: (f'IF({qx},SUMIFS({cg("amt")},{cg("sup")},{p},{cg("counted")},1,{cg("ym")},{le},{cg("date")},">"&(月末-{d}))'
                                   f'+SUMIFS({bl("ap")},{bl("sup")},{p},{bl("ym")},{le},{bl("date")},">"&(月末-{d})),0)'
                                   f'+SUMIFS({ys("amt")},{ys("co")},{co},{ys("party")},{p},{ys("kind")},"应付",{ys("ym")},{le},{ys("date")},">"&(月末-{d}))'
                                   f'+SUMIFS({sf("total")},{sf("co")},{co},{sf("party")},{p},{sf("dir")},"承租",{sf("ym")},{le},{sf("month")},">"&(月末-{d}))'
                                   f'+SUMIFS({qa("ap")},{qa("co")},{co},{qa("party")},{p},{qa("date")},">"&(月末-{d}))')
            B = c('end')
            act = f'OR({c("open")}<>0,{c("new")}<>0,{c("rec")}<>0,{c("disc")}<>0)'
            auto(ws, row, DWc[kind + '_nd'], f'=IF(OR({g},{B}<=0),0,{nd})', MONEY)
            auto(ws, row, DWc[kind + '_od'], f'=IF({B}<=0,0,MAX(0,{B}-{c("nd")}))', MONEY)
            for k, d in (('n30', 30), ('n60', 60), ('n90', 90)):
                auto(ws, row, DWc[f'{kind}_{k}'], f'=IF(OR({g},{B}<=0),0,MIN({B},{newer(d)}))', MONEY)
            auto(ws, row, DWc[kind + '_b1'], f'={c("n30")}', MONEY)
            auto(ws, row, DWc[kind + '_b2'], f'={c("n60")}-{c("n30")}', MONEY)
            auto(ws, row, DWc[kind + '_b3'], f'={c("n90")}-{c("n60")}', MONEY)
            auto(ws, row, DWc[kind + '_b4'], f'=IF({B}<=0,0,{B}-{c("n90")})', MONEY)
            auto(ws, row, DWc[kind + '_seq'], f'=IF(AND(NOT({g}),{act}),MAX(${DWc[kind + "_seq"]}${W0 - 1}:{DWc[kind + "_seq"]}{row - 1})+1,"")', INT)
        # balances at 月末 for every company slot (资产负债表)
        for j in range(NSLOT):
            sc = f'{L(col(SLOT_AR) + j)}$4'
            sqx = f'({sc}=汽修名)'
            for kind, base in (('ar', SLOT_AR), ('ap', SLOT_AP)):
                ch, rec, disc = ar_parts(r, p, sc, sqx, kind, ('cum',))
                auto(ws, row, L(col(base) + j), f'=IF(OR({g},{sc}=""),0,{opening(r, p, sc, kind)}+{ch}-({rec})-{disc})', MONEY)
            auto(ws, row, L(col(SLOT_WL) + j), f'=IF(OR({g},{sc}=""),0,{wl_net(r, p, sc)})', MONEY)
        auto(ws, row, DWc['wl_sel'], f'=IF({g},0,{wl_net(r, p, co)})', MONEY)
        auto(ws, row, DWc['wl_seq'], f'=IF(AND(NOT({g}),ROUND(${DWc["wl_sel"]}{row},2)<>0),MAX(${DWc["wl_seq"]}${W0 - 1}:{DWc["wl_seq"]}{row - 1})+1,"")', INT)
    ws.freeze_panes = 'B5'


def wl_net(r, p, co):
    """external 往来: how much party p owes company co (negative = co owes p), up to 本月."""
    zj, qb = r.zj, r.qb
    le = 'c_le'
    return (f'SUMIFS({qb("amt")},{qb("debtor")},{p},{qb("creditor")},{co})-SUMIFS({qb("amt")},{qb("debtor")},{co},{qb("creditor")},{p})'
            f'+SUMIFS({zj("wamt")},{zj("debtor")},{p},{zj("creditor")},{co},{zj("ym")},{le})'
            f'-SUMIFS({zj("wamt")},{zj("debtor")},{co},{zj("creditor")},{p},{zj("ym")},{le})')


# ===================================================================================== 租车 (vehicles, loans) — built first
def _zc(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 租车：每辆车的收入、费用、折旧、利息、利润；贷款进度', 'S')
    note(ws, '车辆来自录入本「车辆台账」，贷款来自「贷款台账」。收入＝收费账单（出租，对象是这辆车）＋资金流水／应收登记项目填这个车牌的收入；费用＝项目填车牌的成本费用（维修保养、保险、年检、油费…）；'
             '折旧按台账自动算；利息＝这辆车的贷款按月拆出来的利息。本月、本年按首页的年份月份。购车款未付＝开账以后买的车：原值－已付车款（资产购置）－贷款直付卖家。', 'S', height=60)
    widths(ws, {'A': 11, 'B': 7, 'C': 12, 'D': 11, 'E': 12, 'F': 10, 'G': 10, 'H': 11, 'I': 11, 'J': 12, 'K': 11, 'L': 12, 'M': 12,
                'N': 11, 'O': 12, 'P': 12, 'Q': 11, 'R': 11, 'S': 22})
    section(ws, 4, '一、车辆')
    heads(ws, 5, 'A', ['车牌', '所属公司', '车型', '购买日期', '购置原值', '月折旧', '本月折旧', '本年折旧', '开账以来折旧', '月末账面净值',
                       '本月收入', '本年收入', '本年费用\n(不含折旧利息)', '本年利息', '本年利润', '购车款未付\n(负数＝预付)', '保险到期', '年检到期',
                       '提醒'], height=36)
    for k, t in (('sidx', '起序'), ('eidx', '止序'), ('didx', '处置序'), ('pre', '开账前买'), ('base', '开账值'), ('owned', '已买'),
                 ('disp_amt', '处置净值'), ('dispym', '处置年月'), ('pay', '已付车款'), ('dloan', '直付贷款'), ('paypost', '计入车价的付款'),
                 ('payall', '资产购置合计')):
        head(ws, 5, VEHc[k], t, helper=True)
    cl, zj, ys, sf, dk = r.cl, r.zj, r.ys, r.sf, r.dk
    v = lambda k, row: f'${VEHc[k]}{row}'
    for i in range(N_VEH):
        row = V0 + i
        P = v('plate', row)
        g = f'{P}=""'
        ix = lambda k: f'INDEX({cl(k)},{i + 1})'
        auto(ws, row, VEHc['plate'], f'=IFERROR({ix("plate")}&"","")')
        auto(ws, row, VEHc['co'], f'=IF({g},"",{ix("co")}&"")')
        auto(ws, row, VEHc['model'], f'=IF({g},"",{ix("model")}&"")')
        auto(ws, row, VEHc['buy'], f'=IF({g},"",IF(ISNUMBER({ix("buy")}),{ix("buy")},""))', DATE)
        auto(ws, row, VEHc['cost'], f'=IF({g},0,N({ix("cost")}))', MONEY)
        auto(ws, row, VEHc['mdep'], f'=IF({g},0,N({ix("mdep")}))', MONEY)
        idx = lambda e: f'IFERROR(INT({e}/100)*12+MOD({e},100),0)'
        helper(ws, row, VEHc['sidx'], f'=IF({g},0,{idx(ix("start"))})', INT)
        helper(ws, row, VEHc['eidx'], f'=IF({g},0,{idx(ix("end"))})', INT)
        helper(ws, row, VEHc['didx'], f'=IF({g},0,{idx(ix("dispym"))})', INT)
        helper(ws, row, VEHc['dispym'], f'=IF({g},0,N({ix("dispym")}))', INT)
        helper(ws, row, VEHc['pre'], f'=IF(OR({g},NOT(ISNUMBER({v("buy", row)}))),0,IF({v("buy", row)}<开账日,1,0))', INT)
        helper(ws, row, VEHc['base'], f'=IF({g},0,IF({v("pre", row)}=1,{v("cost", row)}-N({ix("acc0u")}),{v("cost", row)}))', MONEY)
        helper(ws, row, VEHc['owned'], f'=IF(OR({g},NOT(ISNUMBER({v("buy", row)}))),0,IF({v("buy", row)}<=月末,1,0))', INT)
        s, e, d, m = v('sidx', row), v('eidx', row), v('didx', row), v('mdep', row)
        span = lambda a, b: f'MAX(0,MIN({b},{e},{d})-MAX({a},{s},开账序)+1)'
        auto(ws, row, VEHc['dep_m'], f'=IF({g},0,{m}*{span("月末序", "月末序")})', MONEY)
        auto(ws, row, VEHc['dep_ytd'], f'=IF({g},0,{m}*{span("年初序", "月末序")})', MONEY)
        auto(ws, row, VEHc['dep_cum'], f'=IF({g},0,{m}*{span("开账序", "月末序")})', MONEY)
        helper(ws, row, VEHc['disp_amt'], f'=IF(OR({g},{d}<开账序,{d}>{e}+600),0,MAX(0,{v("base", row)}-{m}*MAX(0,MIN({d},{e})-MAX({s},开账序)+1)))', MONEY)
        auto(ws, row, VEHc['nbv'], f'=IF(OR({g},{v("owned", row)}=0,{d}<=月末序),0,{v("base", row)}-{v("dep_cum", row)})', MONEY)
        le = 'c_le'
        helper(ws, row, VEHc['payall'], f'=IF({g},0,SUMIFS({zj("out")},{zj("proj")},{P},{zj("nature")},"资产购置",{zj("ym")},{le}))', MONEY)
        helper(ws, row, VEHc['dloan'], f'=IF({g},0,SUMIFS({dk("principal")},{dk("plate")},{P},{dk("mode")},"直付卖家"))', MONEY)
        helper(ws, row, VEHc['pay'], f'={v("payall", row)}', MONEY)
        helper(ws, row, VEHc['paypost'], f'=IF({v("pre", row)}=1,0,{v("payall", row)})', MONEY)
        auto(ws, row, VEHc['unpaid'], f'=IF(OR({g},{v("pre", row)}=1),0,IF({v("owned", row)}=1,{v("cost", row)},0)-{v("payall", row)}-{v("dloan", row)})', MONEY)
        inc = lambda per: (f'SUMIFS({sf("total")},{sf("obj")},{P},{sf("dir")},"出租"{crit(sf("ym"), per)})'
                           + ''.join(f'+SUMIFS({zj("pl")},{zj("proj")},{P},{zj("attr")},"{a}"{crit(zj("ym"), per)})'
                                     f'+SUMIFS({ys("pl")},{ys("proj")},{P},{ys("attr")},"{a}"{crit(ys("ym"), per)})' for a in INCOME_ATTRS))
        auto(ws, row, VEHc['inc_m'], f'=IF({g},0,{inc(("m", "本月"))})', MONEY)
        auto(ws, row, VEHc['inc_ytd'], f'=IF({g},0,{inc(("ytd",))})', MONEY)
        per = ('ytd',)
        exp = (f'SUMIFS({zj("pl")},{zj("proj")},{P}{crit(zj("ym"), per)})+SUMIFS({ys("pl")},{ys("proj")},{P}{crit(ys("ym"), per)})'
               + ''.join(f'-SUMIFS({zj("pl")},{zj("proj")},{P},{zj("attr")},"{a}"{crit(zj("ym"), per)})'
                         f'-SUMIFS({ys("pl")},{ys("proj")},{P},{ys("attr")},"{a}"{crit(ys("ym"), per)})' for a in INCOME_ATTRS)
               + f'+SUMIFS({sf("total")},{sf("obj")},{P},{sf("dir")},"承租"{crit(sf("ym"), per)})'
               + f'+SUMIFS({r.nb("amt")},{r.nb("proj")},{P}{crit(r.nb("ym"), per)})')
        auto(ws, row, VEHc['exp_ytd'], f'=IF({g},0,{exp})', MONEY)
        auto(ws, row, VEHc['int_ytd'], f'=IF({g},0,SUMIFS({loan("int_ytd")},{loan("plate")},{P}))', MONEY)
        auto(ws, row, VEHc['profit_ytd'], f'={v("inc_ytd", row)}-{v("exp_ytd", row)}-{v("dep_ytd", row)}-{v("int_ytd", row)}', MONEY)
        auto(ws, row, VEHc['ins'], f'=IF({g},"",IF(ISNUMBER({ix("ins")}),{ix("ins")},""))', DATE)
        auto(ws, row, VEHc['insp'], f'=IF({g},"",IF(ISNUMBER({ix("insp")}),{ix("insp")},""))', DATE)
        auto(ws, row, VEHc['tip'], f'=IF({g},"",{ix("tip")}&"")')
    for k in ('sidx', 'eidx', 'didx', 'pre', 'base', 'owned', 'disp_amt', 'dispym', 'pay', 'dloan', 'paypost', 'payall'):
        ws.column_dimensions[VEHc[k]].width = 9
    tv = V1 + 1
    total(ws, tv, 'A', '合计')
    for k in ('cost', 'dep_m', 'dep_ytd', 'dep_cum', 'nbv', 'inc_m', 'inc_ytd', 'exp_ytd', 'int_ytd', 'profit_ytd', 'unpaid'):
        c = VEHc[k]
        total(ws, tv, c, f'=SUM({c}{V0}:{c}{V1})', MONEY)
    ROWS['zc_vtotal'] = tv
    cf_remind(ws, f'S{V0}:S{V1}', f'$S{V0}<>""')
    # ---- loans
    section(ws, K0 - 2, '二、贷款')
    heads(ws, K0 - 1, 'A', ['贷款号', '所属公司', '贷款机构', '车牌／用途', '本金', '年利率', '期数', '还款方式', '每期还款', '已还期数\n(到月末)',
                            '剩余期数', '本年已还本金', '本年利息', '月末剩余本金', '下次还款日', '提示'], height=36)
    for k, t in (('base', '借款额'), ('recv', '借款收到'), ('prin_cum', '开账以来还本金'), ('int_m', '本月利息'), ('fa_add', '直付记其他资产'),
                 ('post', '是开账后的车'), ('mode', '放款方式'), ('first', '首期'), ('paid0', '开账前已还')):
        head(ws, K0 - 1, LOANc[k], t, helper=True)
    lo = lambda k, row: f'${LOANc[k]}{row}'
    for i in range(N_LOAN):
        row = K0 + i
        ID = lo('id', row)
        g = f'{ID}=""'
        ix = lambda k: f'INDEX({dk(k)},{i + 1})'
        auto(ws, row, LOANc['id'], f'=IFERROR({ix("id")}&"","")')
        for k in ('co', 'lender', 'plate', 'method', 'mode'):
            (auto if k not in ('mode',) else helper)(ws, row, LOANc[k], f'=IF({g},"",{ix(k)}&"")')
        auto(ws, row, LOANc['principal'], f'=IF({g},0,N({ix("principal")}))', MONEY)
        auto(ws, row, LOANc['rate'], f'=IF({g},"",N({ix("rate")}))', '0.00%')
        auto(ws, row, LOANc['n'], f'=IF({g},0,N({ix("n")}))', INT)
        auto(ws, row, LOANc['pay'], f'=IF({g},0,N({ix("pay")}))', MONEY)
        helper(ws, row, LOANc['first'], f'=IF({g},"",IF(ISNUMBER({ix("first")}),{ix("first")},""))', DATE)
        helper(ws, row, LOANc['paid0'], f'=IF({g},0,N({ix("paid0")}))', INT)
        le = 'c_le'
        auto(ws, row, LOANc['k'], f'=IF({g},0,{lo("paid0", row)}+COUNTIFS({zj("nature")},"还贷款",{zj("proj")},{ID},{zj("ym")},{le}))', INT)
        auto(ws, row, LOANc['left'], f'=IF({g},0,MAX(0,{lo("n", row)}-{lo("k", row)}))', INT)
        helper(ws, row, LOANc['recv'], f'=IF({g},0,SUMIFS({zj("inc")},{zj("nature")},"借款收到",{zj("proj")},{ID},{zj("ym")},{le}))', MONEY)
        helper(ws, row, LOANc['base'], f'=IF({g},0,IF({lo("mode", row)}="期初已有",N({ix("rem0")}),IF({lo("mode", row)}="直付卖家",{lo("principal", row)},{lo("recv", row)})))', MONEY)
        prin = lambda per: (f'SUMIFS({zj("amt")},{zj("nature")},"还贷款",{zj("proj")},{ID}{crit(zj("ym"), per)})'
                            f'-SUMIFS({zj("int_used")},{zj("nature")},"还贷款",{zj("proj")},{ID}{crit(zj("ym"), per)})')
        helper(ws, row, LOANc['prin_cum'], f'=IF({g},0,{prin(("cum",))})', MONEY)
        auto(ws, row, LOANc['prin_ytd'], f'=IF({g},0,{prin(("ytd",))})', MONEY)
        auto(ws, row, LOANc['int_ytd'], f'=IF({g},0,SUMIFS({zj("int_used")},{zj("nature")},"还贷款",{zj("proj")},{ID}{crit(zj("ym"), ("ytd",))}))', MONEY)
        helper(ws, row, LOANc['int_m'], f'=IF({g},0,SUMIFS({zj("int_used")},{zj("nature")},"还贷款",{zj("proj")},{ID},{zj("ym")},本月))', MONEY)
        auto(ws, row, LOANc['remain'], f'=IF({g},0,{lo("base", row)}-{lo("prin_cum", row)})', MONEY)
        auto(ws, row, LOANc['next'], f'=IF(OR({g},NOT(ISNUMBER({lo("first", row)}))),"",IF({lo("k", row)}>={lo("n", row)},"已还完",EDATE({lo("first", row)},{lo("k", row)})))', DATE)
        vrow = f'MATCH({lo("plate", row)},{veh("plate")},0)'
        helper(ws, row, LOANc['post'], f'=IF(OR({g},{lo("plate", row)}=""),0,IFERROR(IF(INDEX({veh("pre")},{vrow})=0,1,0),0))', INT)
        helper(ws, row, LOANc['fa_add'], f'=IF(AND({lo("mode", row)}="直付卖家",{lo("post", row)}=0),{lo("principal", row)},0)', MONEY)
        auto(ws, row, LOANc['tip'], f'=IF({g},"",IF(AND({lo("recv", row)}<>0,{lo("mode", row)}<>"现金到账"),"直付卖家／期初已有的贷款不用记借款收到",'
                                    f'IF(AND({lo("mode", row)}="现金到账",{lo("recv", row)}=0),"现金到账的贷款还没记借款收到",'
                                    f'IF(AND(ISNUMBER({lo("next", row)}),{lo("next", row)}<=月末),"注意：下次还款日在本月以前，是不是还没记还款？",""))))')
    total(ws, K1 + 1, 'A', '合计')
    for k in ('principal', 'prin_ytd', 'int_ytd', 'remain'):
        c = LOANc[k]
        total(ws, K1 + 1, c, f'=SUM({c}{K0}:{c}{K1})', MONEY)
    cf_bad(ws, f'P{K0}:P{K1}', f'AND($P{K0}<>"",LEFT($P{K0},2)<>"注意")')
    ws.freeze_panes = 'B6'


def veh(k):
    return nm(f'veh_{k}', loc(ZC, VEHc[k], V0, V1))


def loan(k):
    return nm(f'loan_{k}', loc(ZC, LOANc[k], K0, K1))


def zc_sum(k, co, cols=VEHc, r0=V0, r1=V1):
    f = veh if cols is VEHc else loan
    return f'SUMIFS({f(k)},{f("co")},{co})'


# ===================================================================================== 资金收支
A0 = 6
A1 = A0 + N_ACC - 1


def _zjr(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 资金收支：每个账户的余额、各公司收付了多少（月份见首页）', 'K')
    note(ws, '一、每个账户：月初余额、本月收入、本月支出、月末余额（信用卡余额是负数＝欠款）。二、三家公司按业务性质分：本月和本年收了多少、付了多少（只算公司自己的账户；老板个人账户替公司收付的在「往来核对」）。'
             '账户互转、信用卡还款是自己账户之间搬钱，收入支出两边都有。', 'K', height=48)
    widths(ws, {'A': 16, 'B': 7, 'C': 9, 'D': 12, 'E': 13, 'F': 13, 'G': 13, 'H': 13, 'I': 13, 'J': 4, 'K': 4})
    section(ws, 4, '一、资金账户')
    heads(ws, 5, 'A', ['账户', '类型', '归属人', '开账期初', '月初余额', '本月收入', '本月支出', '月末余额', '最新余额\n(全部流水)'], height=30)
    zj, acc = r.zj, r.acc
    for i in range(N_ACC):
        row = A0 + i
        a = f'$A{row}'
        g = f'{a}=""'
        auto(ws, row, 'A', f'=IFERROR(INDEX({acc("name")},{i + 1})&"","")')
        auto(ws, row, 'B', f'=IF({g},"",INDEX({acc("type")},{i + 1})&"")')
        auto(ws, row, 'C', f'=IF({g},"",INDEX({acc("owner")},{i + 1})&"")')
        auto(ws, row, 'D', f'=IF({g},0,N(INDEX({acc("open")},{i + 1})))', MONEY)
        auto(ws, row, 'E', f'=IF({g},0,D{row}+SUMIFS({zj("amt")},{zj("to")},{a},{zj("ym")},c_lt)-SUMIFS({zj("amt")},{zj("frm")},{a},{zj("ym")},c_lt))', MONEY)
        auto(ws, row, 'F', f'=IF({g},0,SUMIFS({zj("amt")},{zj("to")},{a},{zj("ym")},本月))', MONEY)
        auto(ws, row, 'G', f'=IF({g},0,SUMIFS({zj("amt")},{zj("frm")},{a},{zj("ym")},本月))', MONEY)
        auto(ws, row, 'H', f'=E{row}+F{row}-G{row}', MONEY)
        auto(ws, row, 'I', f'=IF({g},0,N(INDEX({acc("bal")},{i + 1})))', MONEY)
    cf_bad(ws, f'H{A0}:H{A1}', f'AND($B{A0}<>"信用卡",$H{A0}<0)')
    t = A1 + 1
    ROWS['zjr_total'] = t
    total(ws, t, 'A', '公司账户合计（不含信用卡）'); total(ws, t, 'B'); total(ws, t, 'C')
    for c in 'DEFGHI':
        total(ws, t, c, '=' + '+'.join(f'SUMIFS({c}{A0}:{c}{A1},$C${A0}:$C${A1},{slot(j)},$B${A0}:$B${A1},"<>信用卡")' for j in range(NSLOT)), MONEY)
    # ---- 二、按公司、业务性质
    s0 = t + 3
    section(ws, s0 - 1, '二、各公司按业务性质的收付（只算公司自己的账户）')
    head(ws, s0, 'A', '业务性质')
    for j in range(NSLOT):
        c1, c2 = L(2 + j * 2), L(3 + j * 2)
        ws.merge_cells(f'{c1}{s0}:{c2}{s0}')
        head(ws, s0, c1, f'={slot(j)}'); head(ws, s0, c2, None)
        head(ws, s0 + 1, c1, '收入'); head(ws, s0 + 1, c2, '支出')
    head(ws, s0 + 1, 'A', '')
    for c in 'BCDEFGHI':
        ws.column_dimensions[c].width = 13
    row = s0 + 2
    for per, lab in ((('m', '本月'), '本月'), (('ytd',), '本年累计')):
        section(ws, row, f'【{lab}】')
        row += 1
        first = row
        for n in NATURE_NAMES:
            plain(ws, row, 'A', n)
            for j in range(NSLOT):
                co = slot(j)
                inflow = (f'SUMIFS({zj("inc")},{zj("owner")},{co},{zj("nature")},"{n}"{crit(zj("ym"), per)})'
                          f'+SUMIFS({zj("out")},{zj("powner")},{co},{zj("nature")},"{n}"{crit(zj("ym"), per)})')
                outflow = (f'SUMIFS({zj("out")},{zj("owner")},{co},{zj("nature")},"{n}"{crit(zj("ym"), per)})'
                           f'+SUMIFS({zj("inc")},{zj("powner")},{co},{zj("nature")},"{n}"{crit(zj("ym"), per)})')
                auto(ws, row, L(2 + j * 2), f'=IF({co}="",0,{inflow})', MONEY)
                auto(ws, row, L(3 + j * 2), f'=IF({co}="",0,{outflow})', MONEY)
            row += 1
        total(ws, row, 'A', f'{lab}合计')
        for j in range(NSLOT * 2):
            c = L(2 + j)
            total(ws, row, c, f'=SUM({c}{first}:{c}{row - 1})', MONEY)
        ROWS['zjr_' + per[0]] = row
        row += 2
    ws.freeze_panes = 'B6'


# ===================================================================================== 往来核对
M0 = 6                                     # matrix header row; entities from M0+1


def _wlr(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 往来核对：公司之间、公司跟老板／股东之间谁欠谁（到首页月份的月底）', 'N')
    note(ws, '一、往来矩阵：行欠列（正数＝左边这一行欠上面那一列的钱，负数＝反过来）。来源：资金流水自动记的往来（个人账户替公司收付、公司替公司付、账户互转、往来款）、'
             '期初往来、内部交易、汽修给本集团修车。二、各公司跟外部单位的往来（往来款、借支等，不含应收应付）。三、本月资金流水里自动记的往来明细，对账用。', 'N', height=60)
    widths(ws, {'A': 12})
    for j in range(N_ENT):
        ws.column_dimensions[L(2 + j)].width = 12
    widths(ws, {'L': 13, 'M': 13, 'N': 13})
    section(ws, M0 - 1, '一、往来矩阵（行欠列）')
    head(ws, M0, 'A', '欠钱方＼被欠方')
    ent = lambda k: f'IFERROR(INDEX({r.ent("name")},{k})&"","")'
    for j in range(N_ENT):
        head(ws, M0, L(2 + j), f'={ent(j + 1)}')
    head(ws, M0, 'L', '欠别人合计'); head(ws, M0, 'M', '别人欠合计'); head(ws, M0, 'N', '净额\n(别人欠－欠别人)')
    ws.row_dimensions[M0].height = 32
    zj, qb, nb, xs = r.zj, r.qb, r.nb, r.xs
    le = 'c_le'

    def owed(a, b):
        return (f'SUMIFS({qb("amt")},{qb("debtor")},{a},{qb("creditor")},{b})'
                f'+SUMIFS({zj("wamt")},{zj("debtor")},{a},{zj("creditor")},{b},{zj("ym")},{le})'
                f'+SUMIFS({nb("amt")},{nb("b")},{a},{nb("a")},{b},{nb("ym")},{le})'
                f'+IF({b}=汽修名,SUMIFS({xs("total")},{xs("counted")},1,{xs("inner")},{a},{xs("ym")},{le}),0)')
    for i in range(N_ENT):
        row = M0 + 1 + i
        auto(ws, row, 'A', f'={ent(i + 1)}')
        a = f'$A{row}'
        for j in range(N_ENT):
            c = L(2 + j)
            b = f'{c}${M0}'
            if i == j:
                auto(ws, row, c, '', MONEY)
                continue
            auto(ws, row, c, f'=IF(OR({a}="",{b}=""),0,ROUND({owed(a, b)}-({owed(b, a)}),2))', MONEY)
        rng = f'B{row}:K{row}'
        auto(ws, row, 'L', f'=SUMIF({rng},">0")', MONEY)
        auto(ws, row, 'M', f'=-SUMIF({rng},"<0")', MONEY)
        auto(ws, row, 'N', f'=M{row}-L{row}', MONEY)
    ROWS['wlr_m0'] = M0 + 1
    ROWS['wlr_m1'] = M0 + N_ENT
    cf_bad(ws, f'B{M0 + 1}:K{M0 + N_ENT}', f'B{M0 + 1}>0')
    cf_good(ws, f'B{M0 + 1}:K{M0 + N_ENT}', f'B{M0 + 1}<0')
    # ---- 二、external 往来 of the selected company
    e0 = M0 + N_ENT + 3
    section(ws, e0 - 1, '二、首页选的公司跟外部单位的往来（正数＝对方欠公司）')
    heads(ws, e0, 'A', ['往来单位', '类型', '余额'])
    for k in range(1, 61):
        row = e0 + k
        pos = f'MATCH({k},{dw("wl_seq")},0)'
        auto(ws, row, 'A', f'=IFERROR(INDEX({dw("name")},{pos})&"","")')
        auto(ws, row, 'B', f'=IFERROR(INDEX({dw("type")},{pos})&"","")')
        auto(ws, row, 'C', f'=IFERROR(INDEX({dw("wl_sel")},{pos}),"")', MONEY)
    # ---- 三、this month's automatic 往来 rows
    d0 = e0 + 63
    section(ws, d0 - 1, '三、本月资金流水自动记的往来明细（最多 200 笔）')
    heads(ws, d0, 'A', ['日期', '账户', '业务性质', '所属公司', '欠钱方', '被欠方', '金额', '摘要'])
    n = ZJ1 - R0 + 1
    hc = 'Z'
    head(ws, d0, hc, '序', helper=True)
    for i in range(1, n + 1):
        hr = d0 + i
        ix = lambda k: f'INDEX({zj(k)},{i})'
        helper(ws, hr, hc, f'=N({hc}{hr - 1})+AND({ix("ym")}=本月,{ix("wamt")}<>0)')
    ws.column_dimensions[hc].hidden = True
    hrng = f'${hc}${d0 + 1}:${hc}${d0 + n}'
    for k in range(1, 201):
        row = d0 + k
        p = f'MATCH({k},{hrng},0)'
        for j, (f, fmt) in enumerate([('date', DATE), ('acct', None), ('nature', None), ('cou', None), ('debtor', None),
                                       ('creditor', None), ('wamt', MONEY), ('memo', None)]):
            auto(ws, row, 1 + j, f'=IFERROR(INDEX({zj(f)},{p})&"","")' if fmt is None else f'=IFERROR(INDEX({zj(f)},{p}),"")', fmt)
    ws.freeze_panes = 'B7'


def ent_matrix_row(co):
    """row number expression of company co in the 往来 matrix (entity order)."""
    return f'MATCH({co},{loc(WLR, "A", M0 + 1, M0 + N_ENT)},0)'


# ===================================================================================== 利润表
def _pl(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 利润表（首页选的公司，按月；年份见首页）', 'P')
    note(ws, '收入、成本、费用按「收支类别」汇总：资金流水（营业收入／其他收入／费用支出）、应收应付登记、收费账单、内部交易、汽修三张导入表和补录调整、车辆折旧、贷款利息、收付款时的优惠。'
             '公司选「合计」就是三家加起来（公司之间的内部交易两边都算，看单家公司更准）。本年累计算到首页的月份；新增收支类别会自动多一行。', 'P', height=48)
    widths(ws, {'A': 10, 'B': 16, 'O': 13, 'P': 8})
    for m in range(12):
        ws.column_dimensions[L(3 + m)].width = 11
    plain(ws, 3, 'A', '公司：'); auto(ws, 3, 'B', '=选公司&"（在首页改）"')
    heads(ws, 4, 'A', ['类', '收支类别'])
    for m in range(12):
        c = head(ws, 4, L(3 + m), m + 1)
        c.number_format = MONTH_HDR
    head(ws, 4, 'O', '本年累计'); head(ws, 4, 'P', '占收入%')
    for c, t in (('R', '底稿行'), ('S', '自动码'), ('T', '账单类别')):
        head(ws, 4, c, t, helper=True)
        ws.column_dimensions[c].hidden = True
    ws.freeze_panes = 'C5'
    MONTHS = [L(3 + m) for m in range(12)]
    row = 5
    sub = {}
    for attr, n in PL_SECTIONS:
        section(ws, row, attr)
        row += 1
        first = row
        for k in range(1, n + 1):
            helper(ws, row, 'R', f'=IFERROR(MATCH("{attr}#{k}",{loc(DG, "D", DG0, DG1)},0),0)', INT)
            helper(ws, row, 'S', f'=IF($R{row}=0,0,INDEX({loc(DG, "F", DG0, DG1)},$R{row}))', INT)
            helper(ws, row, 'T', f'=IF($R{row}=0,0,INDEX({loc(DG, "E", DG0, DG1)},$R{row}))', INT)
            plain(ws, row, 'A', '')
            auto(ws, row, 'B', f'=IF($R{row}=0,"",INDEX({loc(DG, "A", DG0, DG1)},$R{row}))')
            for c in MONTHS:
                auto(ws, row, c, f'=IF($B{row}="",0,{plcat(r, f"$B{row}", f"$S{row}", f"$T{row}", "公司条件", ("m", f"选年*100+{c}$4"))})', MONEY)
            auto(ws, row, 'O', f'=SUMIF($C$4:$N$4,"<="&选月,C{row}:N{row})', MONEY)
            row += 1
        total(ws, row, 'A', ''); total(ws, row, 'B', f'{attr}合计')
        for c in MONTHS + ['O']:
            total(ws, row, c, f'=SUM({c}{first}:{c}{row - 1})', MONEY)
        sub[attr] = (first, row)
        row += 1
    row += 1
    lines = [('收入合计', f'+'.join(f'{{c}}{sub[a][1]}' for a in INCOME_ATTRS), 'inc'),
             ('营业成本', f'{{c}}{sub["营业成本"][1]}', 'cost'),
             ('毛利', None, 'gross'),
             ('期间费用＋财务费用＋税费＋其他支出', '+'.join(f'{{c}}{sub[a][1]}' for a in EXP_ATTRS[1:]), 'exp'),
             ('净利润', None, 'net')]
    for lab, f, key in lines:
        total(ws, row, 'A', ''); total(ws, row, 'B', lab)
        ROWS['pl_' + key] = row
        for c in MONTHS + ['O']:
            if key == 'gross':
                ff = f'={c}{ROWS["pl_inc"]}-{c}{ROWS["pl_cost"]}'
            elif key == 'net':
                ff = f'={c}{ROWS["pl_gross"]}-{c}{ROWS["pl_exp"]}'
            else:
                ff = '=' + f.format(c=c)
            total(ws, row, c, ff, MONEY)
        row += 1
    inc = ROWS['pl_inc']
    for rr in range(5, row):
        if ws.cell(rr, 15).value is not None:
            auto(ws, rr, 'P', f'=IF(N($O${inc})=0,"",O{rr}/$O${inc})', PCT) if rr < ROWS['pl_inc'] else total(ws, rr, 'P', f'=IF(N($O${inc})=0,"",O{rr}/$O${inc})', PCT)
    row += 1
    plain(ws, row, 'B', '核对：跟底稿差额')
    plain(ws, row, 'C', '（应为 0）')
    dgsum = 'IF(选公司="合计",' + dg_profit(NSLOT, 1) + ',' + 'CHOOSE(MAX(1,' + f"IFERROR(MATCH(选公司,'首页'!$Z$12:$Z${11 + NSLOT},0),1)" + '),' + ','.join(dg_profit(j, 1) for j in range(NSLOT)) + '))'
    auto(ws, row, 'O', f'=ROUND(O{ROWS["pl_net"]}-({dgsum}),2)', MONEY)
    cf_bad(ws, f'O{row}', f'O{row}<>0')
    ROWS['pl_check'] = row
    cf_bad(ws, f'C{ROWS["pl_net"]}:O{ROWS["pl_net"]}', f'C{ROWS["pl_net"]}<0')


# ===================================================================================== 资产负债表
def _bs(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 资产负债表（各公司，到首页月份的月底）', 'G')
    note(ws, '货币资金＝公司自己的账户（不含老板个人账户）；应收、应付按每个单位的余额分：负数的应收＝预收、负数的应付＝预付。其他应收／应付＝往来（公司之间、跟老板股东、跟外部单位）。'
             '存货＝汽修期初库存＋入库－领料±补录调整。期初未分配利润＝开账那天的资产－负债－实收资本（自动倒算）。最后一行核对＝资产－负债－权益，应该是 0，不是 0 表示有问题提示没处理（看各表的问题提示）。', 'G', height=60)
    widths(ws, {'A': 36})
    for j in range(NSLOT + 1):
        ws.column_dimensions[L(2 + j)].width = 15
    ws.column_dimensions[L(3 + NSLOT)].width = 40
    heads(ws, 4, 'A', ['项目'] + [f'={slot(j)}' for j in range(NSLOT)] + ['合计', '说明'])
    plain(ws, 3, 'A', '截至'); auto(ws, 3, 'B', '=月末', DATE)
    zj, qa, qb, qo, xs, cg, ll, bl = r.zj, r.qa, r.qb, r.qo, r.xs, r.cg, r.ll, r.bl
    le = 'c_le'
    acc_bal = loc(ZJR, 'H', A0, A1); acc_type = loc(ZJR, 'B', A0, A1); acc_own = loc(ZJR, 'C', A0, A1)
    mrow = lambda co: ent_matrix_row(co)
    mtx = f"'{WLR}'!$B${M0 + 1}:$K${M0 + N_ENT}"

    def dws(base, j, sign):
        c = L(col(base) + j)
        return f'SUMIF({loc(DWG, c, W0, W1)},"{">" if sign > 0 else "<"}0")'

    def zjs(nature, side, co):
        return f'SUMIFS({zj(side)},{zj("cou")},{co},{zj("nature")},"{nature}",{zj("ym")},{le})'
    inv = lambda co: (f'IF({co}=汽修名,SUMIFS({cg("amt")},{cg("counted")},1,{cg("mode")},"入库存",{cg("ym")},{le})'
                      f'+SUMIFS({bl("inv")},{bl("ym")},{le})-SUMIFS({ll("cost")},{ll("counted")},1,{ll("ym")},{le}),0)')
    items = [
        ('资产', None, None),
        ('货币资金（银行、现金、微信、支付宝）', lambda j, co: f'SUMIFS({acc_bal},{acc_own},{co},{acc_type},"<>信用卡")', '公司自己的账户月末余额'),
        ('应收账款', lambda j, co: dws(SLOT_AR, j, 1), '客户欠的（汽修维修单、收费账单、应收登记、期初）'),
        ('预付账款', lambda j, co: f'-{dws(SLOT_AP, j, -1)}+SUMIFS({veh("unpaid")},{veh("co")},{co},{veh("unpaid")},"<0")*-1', '多付给供应商的、预付车款'),
        ('其他应收款（往来）', lambda j, co: f'IFERROR(-SUMIF(INDEX({mtx},{mrow(co)},0),"<0"),0)+{dws(SLOT_WL, j, 1)}', '本集团公司、老板、外部单位欠公司的'),
        ('存货（汽修配件）', lambda j, co: f'{qo_item(r, co, "存货")}+{inv(co)}', '期初＋入库－领料±补录调整'),
        ('付出押金', lambda j, co: f'{qo_item(r, co, "付出押金")}+{zjs("付押金", "out", co)}-{zjs("收回押金", "inc", co)}', ''),
        ('车辆（账面净值）', lambda j, co: zc_sum('nbv', co), '车辆台账：原值－折旧'),
        ('其他固定资产', lambda j, co: (f'{qo_item(r, co, "其他固定资产净值")}+{zjs("资产购置", "out", co)}-{zc_sum("paypost", co)}'
                                       f'+SUMIFS({loan("fa_add")},{loan("co")},{co})'), '期初＋买设备等（不提折旧）'),
        ('其他资产', lambda j, co: qo_item(r, co, '其他资产'), '期初'),
        ('资产合计', 'sum_a', None),
        ('负债', None, None),
        ('应付账款', lambda j, co: dws(SLOT_AP, j, 1), '欠供应商、房东的'),
        ('预收账款', lambda j, co: f'-{dws(SLOT_AR, j, -1)}', '客户多付、预付的（例如预收的租金）'),
        ('其他应付款（往来）', lambda j, co: f'IFERROR(SUMIF(INDEX({mtx},{mrow(co)},0),">0"),0)-{dws(SLOT_WL, j, -1)}', '欠本集团公司、老板、外部单位的'),
        ('信用卡欠款（公司的卡）', lambda j, co: f'-SUMIFS({acc_bal},{acc_own},{co},{acc_type},"信用卡")', '个人的卡替公司付的在其他应付款'),
        ('借款（贷款台账）', lambda j, co: zc_sum('remain', co, LOANc, K0, K1), '剩余本金'),
        ('其他借款', lambda j, co: (f'{qo_item(r, co, "其他借款")}+{zjs("借款收到", "inc", co)}-{zc_sum("recv", co, LOANc, K0, K1)}'
                                   f'-{zjs("归还借款", "out", co)}'), '没有贷款台账的借款'),
        ('收取押金', lambda j, co: f'{qo_item(r, co, "收取押金")}+{zjs("收押金", "inc", co)}-{zjs("退押金", "out", co)}', ''),
        ('购车款未付', lambda j, co: f'SUMIFS({veh("unpaid")},{veh("co")},{co},{veh("unpaid")},">0")', ''),
        ('其他负债', lambda j, co: qo_item(r, co, '其他负债'), '期初'),
        ('负债合计', 'sum_l', None),
        ('所有者权益', None, None),
        ('实收资本', lambda j, co: f'{qo_item(r, co, "实收资本")}+SUMIFS({zj("amt")},{zj("cou")},{co},{zj("nature")},"股东投资",{zj("ym")},{le})', '期初＋股东投资'),
        ('期初未分配利润（倒算）', 'open_re', '开账那天的资产－负债－实收资本'),
        ('开账以来利润', lambda j, co: dg_profit(j, 2), '利润表累计'),
        ('利润分配', lambda j, co: f'-SUMIFS({zj("amt")},{zj("cou")},{co},{zj("nature")},"利润分配",{zj("ym")},{le})', '分红'),
        ('所有者权益合计', 'sum_e', None),
        ('负债和所有者权益合计', 'sum_le', None),
        ('核对：资产－负债－权益（应为 0）', 'check', '不是 0：先处理各表的问题提示'),
    ]
    row = 5
    pos = {}
    for lab, fn, desc in items:
        if fn is None:
            section(ws, row, lab)
            row += 1
            continue
        pos[lab] = row
        is_total = isinstance(fn, str)
        (total if is_total else plain)(ws, row, 'A', lab)
        for j in range(NSLOT):
            c = L(2 + j)
            co = f'{c}$4'
            if fn == 'sum_a':
                f = f'=SUM({c}{pos["货币资金（银行、现金、微信、支付宝）"]}:{c}{row - 1})'
            elif fn == 'sum_l':
                f = f'=SUM({c}{pos["应付账款"]}:{c}{row - 1})'
            elif fn == 'sum_e':
                f = f'=SUM({c}{pos["实收资本"]}:{c}{row - 1})'
            elif fn == 'sum_le':
                f = f'={c}{pos["负债合计"]}+{c}{pos["所有者权益合计"]}'
            elif fn == 'check':
                f = f'=ROUND({c}{pos["资产合计"]}-{c}{pos["负债和所有者权益合计"]},2)'
            elif fn == 'open_re':
                f = f'=IF({co}="",0,{open_net(r, co)}-{qo_item(r, co, "实收资本")})'
            else:
                f = f'=IF({co}="",0,{fn(j, co)})'
            (total if is_total else auto)(ws, row, c, f, MONEY)
        tc = L(2 + NSLOT)
        (total if is_total else auto)(ws, row, tc, f'=SUM(B{row}:{L(1 + NSLOT)}{row})', MONEY)
        plain(ws, row, L(3 + NSLOT), desc or '', wrap=True)
        row += 1
    ROWS['bs'] = pos
    ck = pos['核对：资产－负债－权益（应为 0）']
    cf_bad(ws, f'B{ck}:{L(2 + NSLOT)}{ck}', f'B{ck}<>0')
    cf_good(ws, f'B{ck}:{L(2 + NSLOT)}{ck}', f'B{ck}=0')
    ws.freeze_panes = 'B5'


def open_net(r, co):
    """net assets of company co at the opening date (all opening balances)."""
    acc, qa, qb, cl, dk = r.acc, r.qa, r.qb, r.cl, r.dk
    items = [f'SUMIFS({acc("open")},{acc("owner")},{co})',
             f'SUMIFS({qa("ar")},{qa("co")},{co})', f'-SUMIFS({qa("ap")},{qa("co")},{co})',
             f'SUMIFS({qb("amt")},{qb("creditor")},{co})', f'-SUMIFS({qb("amt")},{qb("debtor")},{co})',
             f'+{qo_item(r, co, "存货")}+{qo_item(r, co, "其他固定资产净值")}+{qo_item(r, co, "付出押金")}-{qo_item(r, co, "收取押金")}'
             f'-{qo_item(r, co, "其他借款")}+{qo_item(r, co, "其他资产")}-{qo_item(r, co, "其他负债")}',
             f'SUMIFS({veh("base")},{veh("co")},{co},{veh("pre")},1)',
             f'-SUMIFS({dk("rem0")},{dk("co")},{co},{dk("mode")},"期初已有")']
    return '(' + '+'.join(items).replace('+-', '-').replace('++', '+') + ')'


# ===================================================================================== 应收汇总 / 应付汇总
def _ars(ws, r, kind):
    ws.sheet_properties.tabColor = TAB_GREEN
    nm = '应收' if kind == 'ar' else '应付'
    who = '客户、租户' if kind == 'ar' else '供应商、房东'
    rec = '收款' if kind == 'ar' else '付款'
    title(ws, f'{CO} {nm}汇总（首页选的公司，到首页月份的月底；每个{who}一行）', 'O')
    if kind == 'ar':
        txt = ('本月新增＝汽修维修单（导入）、收费账单（出租）、应收登记；收款＝资金流水「收回应收」（退款冲减）；优惠＝收款时填的优惠/折让。月末余额是累计的（期初＋全部新增－全部收款－优惠）。'
               '逾期：维修单按往来单位的结算方式和账期算到期日（现结＝当天，月结＝月底后几天），收费账单、应收登记按到期日。账龄按单据日期、先开的单先收。负数＝多收／预收。')
    else:
        txt = ('本月新增＝汽修入库单（导入）、补录入库／直接领用（有供应商的）、收费账单（承租）、应付登记；付款＝资金流水「支付应付」；优惠＝付款时填的供应商优惠。月末余额是累计的。'
               '逾期按往来单位的结算方式、账期算。现结的供应商还有欠款，多半是付款还没记。负数＝多付／预付。')
    note(ws, txt, 'O', height=60)
    widths(ws, {'A': 24, 'B': 8, 'C': 6, 'D': 13, 'E': 13, 'F': 13, 'G': 11, 'H': 13, 'I': 12, 'J': 12, 'K': 12, 'L': 12, 'M': 12,
                'N': 10, 'O': 4})
    plain(ws, 3, 'A', '公司：'); auto(ws, 3, 'B', '=选公司&"（在首页改）"')
    heads(ws, 4, 'A', ['单位', '类型', '结算', '月初余额', '本月新增', f'本月{rec}', '本月优惠', '月末余额', '逾期', '0-30天', '31-60天',
                       '61-90天', '90天以上', '状态'], height=30)
    N = 400
    t = 5
    total(ws, t, 'A', '合计'); total(ws, t, 'B'); total(ws, t, 'C'); total(ws, t, 'N')
    cols = ['open', 'new', 'rec', 'disc', 'end', 'od', 'b1', 'b2', 'b3', 'b4']
    for j, k in enumerate(cols):
        c = L(4 + j)
        total(ws, t, c, f'=SUM({dw(kind + "_" + k)})', MONEY)
    for k in range(1, N + 1):
        row = t + k
        pos = f'MATCH({k},{dw(kind + "_seq")},0)'
        auto(ws, row, 'A', f'=IFERROR(INDEX({dw("name")},{pos})&"","")')
        auto(ws, row, 'B', f'=IFERROR(INDEX({dw("type")},{pos})&"","")')
        auto(ws, row, 'C', f'=IFERROR(INDEX({dw("settle")},{pos})&"","")')
        for j, kk in enumerate(cols):
            auto(ws, row, L(4 + j), f'=IFERROR(INDEX({dw(kind + "_" + kk)},{pos}),"")', MONEY)
        auto(ws, row, 'N', f'=IF($A{row}="","",IF(N(I{row})>0.005,"有逾期",IF(N(H{row})<-0.005,"多{"收" if kind == "ar" else "付"}／预{"收" if kind == "ar" else "付"}",IF(N(H{row})>0.005,"未到期",""))))')
    plain(ws, t + N + 1, 'A', f'=IF(COUNT({dw(kind + "_seq")})>{N},"超过 {N} 个单位，这里只列前 {N} 个（合计是全部的）","")')
    cf_bad(ws, f'I{t + 1}:I{t + N}', f'N(I{t + 1})>0')
    ws.auto_filter.ref = f'A4:N{t + N}'
    ws.freeze_panes = 'B6'
    ROWS[kind + '_total'] = t


# ===================================================================================== 单位对账
def _dz(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 单位对账（选一个往来单位，列出期间内的单据和收付款）', 'H')
    note(ws, 'B3 选往来单位（客户、供应商、租户都可以），D3、F3 是期间（默认首页那个月）；公司按首页选的（合计＝三家都算）。'
             '上面是应收、应付余额，下面列出：一、汽修维修单（一张单一行）二、汽修入库单 三、应收应付登记、收费账单 四、收付款。可以直接截图或打印给对方对账。'
             '「未收」按先开的单先收估算。各段最多列 300／300／100／200 笔，超过的缩短期间。', 'H', height=60)
    widths(ws, {'A': 11, 'B': 22, 'C': 13, 'D': 14, 'E': 14, 'F': 13, 'G': 13, 'H': 22})
    plain(ws, 3, 'A', '往来单位：'); inp(ws, 3, 'B', None)
    dv_list(ws, '=L_选单位', 'B3')
    plain(ws, 3, 'C', '期间：从'); inp(ws, 3, 'D', '=月初', DATE)
    plain(ws, 3, 'E', '到'); inp(ws, 3, 'F', '=月末', DATE)
    plain(ws, 4, 'A', '公司：'); auto(ws, 4, 'B', '=选公司')
    sel, d0, d1 = '$B$3', '$D$3', '$F$3'
    co, qx = '公司条件', '(含汽修=1)'
    xs, cg, ys, sf, zj, bl, qa = r.xs, r.cg, r.ys, r.sf, r.zj, r.bl, r.qa
    heads(ws, 6, 'A', ['', '应收（对方欠我们）', '', '应付（我们欠对方）'])
    ws.merge_cells('B6:C6'); ws.merge_cells('D6:E6')

    def part(kind, when):
        """when: ('lt', d) before the date, ('in', d0, d1) within."""
        if when[0] == 'lt':
            dc = lambda rng: f',{rng},"<"&{when[1]}'
        else:
            dc = lambda rng: f',{rng},">="&{when[1]},{rng},"<="&{when[2]}'
        if kind == 'ar':
            ch = (f'IF({qx},SUMIFS({xs("total")},{xs("cust")},{sel},{xs("counted")},1,{xs("inner")},"-"{dc(xs("date"))}),0)'
                  f'+SUMIFS({ys("amt")},{ys("co")},{co},{ys("party")},{sel},{ys("kind")},"应收"{dc(ys("date"))})'
                  f'+SUMIFS({sf("total")},{sf("co")},{co},{sf("party")},{sel},{sf("dir")},"出租"{dc(sf("month"))})')
            nat, a, b = '收回应收', 'inc', 'out'
        else:
            ch = (f'IF({qx},SUMIFS({cg("amt")},{cg("sup")},{sel},{cg("counted")},1{dc(cg("date"))})+SUMIFS({bl("ap")},{bl("sup")},{sel}{dc(bl("date"))}),0)'
                  f'+SUMIFS({ys("amt")},{ys("co")},{co},{ys("party")},{sel},{ys("kind")},"应付"{dc(ys("date"))})'
                  f'+SUMIFS({sf("total")},{sf("co")},{co},{sf("party")},{sel},{sf("dir")},"承租"{dc(sf("month"))})')
            nat, a, b = '支付应付', 'out', 'inc'
        rec = (f'SUMIFS({zj(a)},{zj("cou")},{co},{zj("party")},{sel},{zj("nature")},"{nat}"{dc(zj("date"))})'
               f'-SUMIFS({zj(b)},{zj("cou")},{co},{zj("party")},{sel},{zj("nature")},"{nat}"{dc(zj("date"))})')
        disc = f'SUMIFS({zj("disc")},{zj("cou")},{co},{zj("party")},{sel},{zj("nature")},"{nat}"{dc(zj("date"))})'
        return ch, rec, disc
    for kind, c in (('ar', 'C'), ('ap', 'E')):
        chb, recb, discb = part(kind, ('lt', d0))
        chi, reci, disci = part(kind, ('in', d0, d1))
        lab = '收款' if kind == 'ar' else '付款'
        rows = [('期初余额（开始日前）', f'=IF({sel}="",0,{opening(r, sel, co, kind)}+{chb}-({recb})-{discb})'),
                ('本期新增', f'=IF({sel}="",0,{chi})'), (f'本期{lab}', f'=IF({sel}="",0,{reci})'), ('本期优惠', f'=IF({sel}="",0,{disci})')]
        for i, (la, f) in enumerate(rows):
            plain(ws, 7 + i, chr(ord(c) - 1), la)
            auto(ws, 7 + i, c, f, MONEY)
        total(ws, 11, chr(ord(c) - 1), '期末余额'); total(ws, 11, c, f'={c}7+{c}8-{c}9-{c}10', MONEY)
    # ---- helper running counts (hidden)
    n_xs, n_cg, n_ys, n_sf, n_zj = XS1 - R0 + 1, CG1 - R0 + 1, YS1 - R0 + 1, SF1 - R0 + 1, ZJ1 - R0 + 1
    H0 = 13
    hcols = {'xs': 'X', 'cg': 'Y', 'ys': 'Z', 'sf': 'AA', 'zj': 'AB'}
    for k, c in hcols.items():
        head(ws, H0 - 1, c, k, helper=True)
        ws.column_dimensions[c].hidden = True
    inr = lambda e: f'AND({e}>={d0},{e}<={d1})'
    for i in range(1, max(n_xs, n_cg, n_ys, n_sf, n_zj) + 1):
        hr = H0 + i - 1
        if i <= n_xs:
            ix = lambda k: f'INDEX({xs(k)},{i})'
            helper(ws, hr, 'X', f'=N(X{hr - 1})+AND({sel}<>"",{qx},{ix("last")}=1,{ix("cust")}={sel},{ix("inner")}="-",{inr(ix("date"))})')
        if i <= n_cg:
            ix = lambda k: f'INDEX({cg(k)},{i})'
            helper(ws, hr, 'Y', f'=N(Y{hr - 1})+AND({sel}<>"",{qx},{ix("counted")}=1,{ix("sup")}={sel},{inr(ix("date"))})')
        if i <= n_ys:
            ixy = lambda k: f'INDEX({ys(k)},{i})'
            ixs = lambda k: f'INDEX({sf(k)},{i})'
            helper(ws, hr, 'Z', f'=N(Z{hr - 1})+AND({sel}<>"",{ixy("party")}={sel},OR(选公司="合计",{ixy("co")}=选公司),{inr("N(" + ixy("date") + ")")})')
            helper(ws, hr, 'AA', f'=N(AA{hr - 1})+AND({sel}<>"",{ixs("party")}={sel},OR(选公司="合计",{ixs("co")}=选公司),{inr("N(" + ixs("month") + ")")})')
        if i <= n_zj:
            ix = lambda k: f'INDEX({zj(k)},{i})'
            helper(ws, hr, 'AB', f'=N(AB{hr - 1})+AND({sel}<>"",{ix("party")}={sel},OR(选公司="合计",{ix("cou")}=选公司),{inr("N(" + ix("date") + ")")})')
    hr_ = lambda c, n: f'${c}${H0}:${c}${H0 + n - 1}'

    def listing(r0, title_text, headers, hcol, n_src, n, fields, extra=None):
        section(ws, r0, title_text)
        cnt = f'MAX({hr_(hcol, n_src)})'
        c = ws.cell(r0, 4, f'=IF({sel}="","","共 "&{cnt}&" 笔"&IF({cnt}>{n},"，只列前 {n} 笔，请缩短期间",""))')
        c.font = F_WARN
        heads(ws, r0 + 1, 'A', headers)
        for k in range(1, n + 1):
            row = r0 + 1 + k
            p = f'MATCH({k},{hr_(hcol, n_src)},0)'
            for j, (rng, fmt) in enumerate(fields):
                if rng is None:
                    continue
                f = f'=IFERROR(INDEX({rng},{p})&"","")' if fmt is None else f'=IFERROR(INDEX({rng},{p}),"")'
                auto(ws, row, 1 + j, f, fmt)
            if extra:
                extra(row, r0 + 2, r0 + 1 + n)
        return r0 + 2 + n

    def fifo(row, first, last):
        # 未收: the closing AR is assigned to the latest documents first
        auto(ws, row, 'F', f'=IF(D{row}="","",SUM(D${first}:D{row}))', MONEY)
        auto(ws, row, 'G', f'=IF(D{row}="","",MIN(D{row},MAX(0,$C$11-(SUM(D${first}:D${last})-F{row}))))', MONEY)
    e1 = listing(14, '一、汽修维修单（按单据）', ['日期', '单号', '车牌', '单据金额', '', '累计', '未收(估)'], 'X', n_xs, 300,
                 [(xs('date'), DATE), (xs('doc'), None), (xs('plate'), None), (xs('docamt'), MONEY)], fifo)
    e2 = listing(e1 + 1, '二、汽修入库单（按行）', ['日期', '单号', '商品', '金额', '仓库'], 'Y', n_cg, 300,
                 [(cg('date'), DATE), (cg('doc'), None), (cg('item'), None), (cg('amt'), MONEY), (cg('wh'), None)])
    e3 = listing(e2 + 1, '三、应收应付登记', ['日期', '类型', '收支类别', '金额', '单号', '摘要', '到期日'], 'Z', n_ys, 50,
                 [(ys('date'), DATE), (ys('kind'), None), (ys('cat'), None), (ys('amt'), MONEY), (ys('doc'), None), (ys('memo'), None), (ys('due_used'), DATE)])
    e4 = listing(e3 + 1, '三之二、收费账单', ['月份', '合同号', '对象', '合计', '方向', '摘要', '到期日'], 'AA', n_sf, 50,
                 [(sf('month'), 'yyyy-mm'), (sf('cid'), None), (sf('obj'), None), (sf('total'), MONEY), (sf('dir'), None), (sf('memo'), None), (sf('due_used'), DATE)])
    listing(e4 + 1, '四、收付款（资金流水）', ['日期', '账户', '业务性质', '收入', '支出', '优惠', '摘要'], 'AB', n_zj, 200,
            [(zj('date'), DATE), (zj('acct'), None), (zj('nature'), None), (zj('inc'), MONEY), (zj('out'), MONEY), (zj('disc'), MONEY), (zj('memo'), None)])
    ws.freeze_panes = 'A6'


# ===================================================================================== 费用明细
def _fym(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 费用明细（首页选的公司和月份：钱花在哪里）', 'K')
    note(ws, '一、本月成本费用按类别（取利润表）：本月、上月、本年累计。二、本月资金流水里的成本费用（费用支出），一笔一行，最多 300 笔（汽修的导入成本、折旧、利息不在这里，看利润表、汽修经营）。'
             '更细的到录入本资金流水用表头筛选，或用「流水查询」。', 'K', height=48)
    widths(ws, {'A': 11, 'B': 16, 'C': 12, 'D': 13, 'E': 16, 'F': 9, 'G': 11, 'H': 26, 'I': 12, 'J': 8, 'K': 8})
    plain(ws, 3, 'A', '公司：'); auto(ws, 3, 'B', '=选公司&"（在首页改）"')
    heads(ws, 4, 'A', ['属性', '收支类别', '本月', '上月', '本年累计', '占本年费用%'])
    row = 5
    first = row
    pl_rows = []
    rr = 5
    # the 利润表 has fixed rows: section title + n rows + subtotal for each attr
    for attr, n in PL_SECTIONS:
        rr += 1
        if attr in EXP_ATTRS:
            pl_rows += [(attr, rr + k) for k in range(n)]
        rr += n + 1
    for attr, pr in pl_rows:
        auto(ws, row, 'A', attr)
        auto(ws, row, 'B', f"='{PL}'!B{pr}")
        auto(ws, row, 'C', f"=IF(B{row}=\"\",0,INDEX('{PL}'!C{pr}:N{pr},选月))", MONEY)
        auto(ws, row, 'D', f"=IF(OR(B{row}=\"\",选月=1),0,INDEX('{PL}'!C{pr}:N{pr},MAX(1,选月-1)))", MONEY)
        auto(ws, row, 'E', f"=IF(B{row}=\"\",0,'{PL}'!O{pr})", MONEY)
        row += 1
    last = row - 1
    total(ws, row, 'A', ''); total(ws, row, 'B', '合计')
    for c in 'CDE':
        total(ws, row, c, f'=SUM({c}{first}:{c}{last})', MONEY)
    for k in range(first, last + 1):
        auto(ws, k, 'F', f'=IF(OR(B{k}="",N($E${row})=0),"",E{k}/$E${row})', PCT)
    ROWS['fym_total'] = row
    d0 = row + 3
    section(ws, d0 - 1, '二、本月资金流水里的成本费用（费用支出，退回的是负数）')
    heads(ws, d0, 'A', ['日期', '账户', '所属公司', '收支类别', '往来单位', '部门', '项目', '摘要', '金额', '经办人'])
    zj = r.zj
    n = ZJ1 - R0 + 1
    hc = 'Z'
    for i in range(1, n + 1):
        hr = d0 + i
        ix = lambda k: f'INDEX({zj(k)},{i})'
        helper(ws, hr, hc, f'=N({hc}{hr - 1})+AND({ix("ym")}=本月,{ix("nature")}="费用支出",OR(选公司="合计",{ix("cou")}=选公司))')
    ws.column_dimensions[hc].hidden = True
    hrng = f'${hc}${d0 + 1}:${hc}${d0 + n}'
    c = ws.cell(d0 - 1, 9, f'="共 "&MAX({hrng})&" 笔"&IF(MAX({hrng})>300,"，只列前 300 笔","")')
    c.font = F_WARN
    for k in range(1, 301):
        row = d0 + k
        p = f'MATCH({k},{hrng},0)'
        for j, (f, fmt) in enumerate([('date', DATE), ('acct', None), ('cou', None), ('cat', None), ('party', None), ('dept', None),
                                       ('proj', None), ('memo', None), ('pl', MONEY), ('handler', None)]):
            auto(ws, row, 1 + j, f'=IFERROR(INDEX({zj(f)},{p})&"","")' if fmt is None else f'=IFERROR(INDEX({zj(f)},{p}),"")', fmt)
    ws.freeze_panes = 'A5'


# ===================================================================================== 汽修经营
def _qxj(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 汽修经营：部门利润（公共费用分摊）、配件库存、成本检查', 'N')
    note(ws, '只算汽修公司（录入本期初余额 C4 设的那家）。部门收入＝维修单的工时、配件、其他（按修理组对到部门）＋资金流水／应收登记选了这个部门的收入；配件材料成本＝维修领料成本＋直接进成本仓库的入库；'
             '直接耗材及盘点调整＝补录调整（按责任部门）；部门费用＝选了这个部门的其他成本费用。公共费用＝汽修的利润里没有分到部门的部分（管理、房租、没选部门的费用等），'
             '按各部门收入比例分摊（基础资料「分摊比例」有填就按填的）。各部门利润加起来＝汽修公司利润。', 'N', height=72)
    widths(ws, {'A': 14})
    for c in 'BCDEFGHIJKLM':
        ws.column_dimensions[c].width = 12
    xs, ll, cg, bl, zj, ys, nb = r.xs, r.ll, r.cg, r.bl, r.zj, r.ys, r.nb
    QX = '汽修名'
    hdr = ['部门', '工时收入', '配件收入', '其他维修收入', '其他收入', '收入合计', '配件材料成本', '直接耗材及盘点调整', '其他直接成本',
           '部门费用', '分摊前利润', '分摊公共费用', '部门利润', '毛利率']
    N_D = 12
    slot_j = f"MAX(1,IFERROR(MATCH(汽修名,'首页'!$Z$12:$Z${11 + NSLOT},0),1))"
    row = 4
    for per, lab in ((('m', '本月'), '本月'), (('ytd',), '本年累计')):
        section(ws, row, f'一、部门利润（{lab}）')
        heads(ws, row + 1, 'A', hdr, height=32)
        first = row + 2
        for i in range(N_D + 1):
            rr = first + i
            if i < N_D:
                dname = f'IFERROR(INDEX({r.dep("name")},MATCH({i + 1},{loc(QXJ, "Q", 5, 4 + N_D)},0))&"","")'
                auto(ws, rr, 'A', f'={dname}')
            else:
                auto(ws, rr, 'A', '未分部门')
            d = f'$A{rr}'
            g = f'{d}=""'
            dept_f = lambda rng: f',{rng},{d}'
            auto(ws, rr, 'B', f'=IF({g},0,SUMIFS({xs("labor")},{xs("counted")},1{dept_f(xs("dept"))}{crit(xs("ym"), per)}))', MONEY)
            auto(ws, rr, 'C', f'=IF({g},0,SUMIFS({xs("parts")},{xs("counted")},1{dept_f(xs("dept"))}{crit(xs("ym"), per)}))', MONEY)
            auto(ws, rr, 'D', f'=IF({g},0,SUMIFS({xs("other")},{xs("counted")},1{dept_f(xs("dept"))}{crit(xs("ym"), per)}))', MONEY)
            oth = '+'.join(f'SUMIFS({zj("pl")},{zj("cou")},{QX},{zj("attr")},"{a}"{dept_f(zj("dept"))}{crit(zj("ym"), per)})'
                           f'+SUMIFS({ys("pl")},{ys("co")},{QX},{ys("attr")},"{a}"{dept_f(ys("dept"))}{crit(ys("ym"), per)})'
                           f'+SUMIFS({nb("amt")},{nb("a")},{QX},{nb("kind")},"公司间服务",{nb("attra")},"{a}"{dept_f(nb("dept"))}{crit(nb("ym"), per)})'
                           for a in INCOME_ATTRS)
            auto(ws, rr, 'E', f'=IF({g},0,{oth})', MONEY)
            auto(ws, rr, 'F', f'=SUM(B{rr}:E{rr})', MONEY)
            auto(ws, rr, 'G', f'=IF({g},0,SUMIFS({ll("cost")},{ll("counted")},1{dept_f(ll("dept"))}{crit(ll("ym"), per)})'
                              f'+SUMIFS({cg("amt")},{cg("counted")},1,{cg("mode")},"直接进成本"{dept_f(cg("dept"))}{crit(cg("ym"), per)}))', MONEY)
            bl_dept = dept_f(bl('dept')) if i < N_D else f',{bl("dept")},""'
            auto(ws, rr, 'H', f'=IF({g},0,SUMIFS({bl("cost")}{bl_dept}{crit(bl("ym"), per)}))', MONEY)

            def costs(attrs):
                return '+'.join(f'SUMIFS({zj("pl")},{zj("cou")},{QX},{zj("attr")},"{a}"{dept_f(zj("dept"))}{crit(zj("ym"), per)})'
                                f'+SUMIFS({ys("pl")},{ys("co")},{QX},{ys("attr")},"{a}"{dept_f(ys("dept"))}{crit(ys("ym"), per)})'
                                f'+SUMIFS({nb("amt")},{nb("b")},{QX},{nb("attrb")},"{a}"{dept_f(nb("dept"))}{crit(nb("ym"), per)})'
                                f'-SUMIFS({nb("amt")},{nb("a")},{QX},{nb("kind")},"费用分摊",{nb("attra")},"{a}"{dept_f(nb("dept"))}{crit(nb("ym"), per)})'
                                for a in attrs)
            if i < N_D:
                auto(ws, rr, 'I', f'=IF({g},0,{costs(["营业成本"])})', MONEY)
                auto(ws, rr, 'J', f'=IF({g},0,{costs(EXP_ATTRS[1:])})', MONEY)
            else:
                auto(ws, rr, 'I', 0, MONEY); auto(ws, rr, 'J', 0, MONEY)
            auto(ws, rr, 'K', f'=F{rr}-G{rr}-H{rr}-I{rr}-J{rr}', MONEY)
            auto(ws, rr, 'N', f'=IF(N(F{rr})=0,"",(F{rr}-G{rr}-H{rr})/F{rr})', PCT)
        last = first + N_D
        tr = last + 1
        total(ws, tr, 'A', '合计')
        for c in 'BCDEFGHIJKLM':
            total(ws, tr, c, f'=SUM({c}{first}:{c}{last})', MONEY)
        total(ws, tr, 'N', f'=IF(N(F{tr})=0,"",(F{tr}-G{tr}-H{tr})/F{tr})', PCT)
        pr = tr + 1
        prof = 'CHOOSE(' + slot_j + ',' + ','.join(dg_profit(j, 0 if per[0] == 'm' else 1) for j in range(NSLOT)) + ')'
        plain(ws, pr, 'A', '汽修公司利润')
        auto(ws, pr, 'M', f'={prof}', MONEY)
        plain(ws, pr + 1, 'A', '公共费用（待分摊）')
        auto(ws, pr + 1, 'L', f'=M{pr}-K{tr}', MONEY)
        ratio_tot = f'SUM({loc(QXJ, "R", 5, 4 + N_D)})'
        for i in range(N_D + 1):
            rr = first + i
            share = (f'IF({ratio_tot}>0,IF({i}<{N_D},INDEX({loc(QXJ, "R", 5, 4 + N_D)},{i + 1}),0)/{ratio_tot},'
                     f'IF(N($F${tr})=0,IF(ROW()={first},1,0),F{rr}/$F${tr}))')
            auto(ws, rr, 'L', f'=IF($A{rr}="",0,$L${pr + 1}*{share})', MONEY)
            auto(ws, rr, 'M', f'=K{rr}+L{rr}', MONEY)
        ROWS['qxj_' + per[0]] = (first, last, tr, pr)
        row = pr + 4
    # department list helpers (non-public departments) and ratios
    head(ws, 4, 'Q', '部门序', helper=True); head(ws, 4, 'R', '分摊比例', helper=True)
    for i in range(N_D):
        rr = 5 + i
        helper(ws, rr, 'P', f'=IF(OR(INDEX({r.dep("name")},{i + 1})&""="",INDEX({r.dep("common")},{i + 1})&""="是"),0,1)', INT)
        helper(ws, rr, 'Q', f'=IF(P{rr}=1,SUM($P$5:P{rr}),"")', INT)
        helper(ws, rr, 'R', f'=IFERROR(N(INDEX({r.dep("ratio")},MATCH(INDEX({loc(QXJ, "A", 6, 5 + N_D)},{i + 1}),{r.dep("name")},0))),0)')
    for c in 'PQR':
        ws.column_dimensions[c].hidden = True
    # ---- inventory and checks
    section(ws, row, '二、配件库存（汽修）')
    heads(ws, row + 1, 'A', ['', '期初（开账）', '入库（含补录入库）', '领料成本', '补录调整', '期末库存'])
    le = 'c_le'
    for i, (lab, per) in enumerate((('本月', ('m', '本月')), ('开账以来', ('cum',)))):
        rr = row + 2 + i
        plain(ws, rr, 'A', lab)
        if per[0] == 'm':
            auto(ws, rr, 'B', f"=(SUMIFS({r.qo('amt')},{r.qo('co')},汽修名,{r.qo('item')},\"存货\")"
                              f"+SUMIFS({cg('amt')},{cg('counted')},1,{cg('mode')},\"入库存\",{cg('ym')},\"<\"&本月)+SUMIFS({bl('inv')},{bl('ym')},\"<\"&本月)"
                              f"-SUMIFS({ll('cost')},{ll('counted')},1,{ll('ym')},\"<\"&本月))", MONEY)
        else:
            auto(ws, rr, 'B', f"=SUMIFS({r.qo('amt')},{r.qo('co')},汽修名,{r.qo('item')},\"存货\")", MONEY)
        auto(ws, rr, 'C', f"=SUMIFS({cg('amt')},{cg('counted')},1,{cg('mode')},\"入库存\"{crit(cg('ym'), per)})+SUMIFS({bl('inv')},{bl('kind')},\"补录入库\"{crit(bl('ym'), per)})", MONEY)
        auto(ws, rr, 'D', f"=SUMIFS({ll('cost')},{ll('counted')},1{crit(ll('ym'), per)})", MONEY)
        auto(ws, rr, 'E', f"=SUMIFS({bl('inv')},{bl('kind')},\"<>补录入库\"{crit(bl('ym'), per)})", MONEY)
        auto(ws, rr, 'F', f'=B{rr}+C{rr}-D{rr}+E{rr}', MONEY)
    cf_bad(ws, f'F{row + 2}:F{row + 3}', f'F{row + 2}<0')
    ROWS['qxj_inv'] = row + 3
    c0 = row + 5
    section(ws, c0, '三、成本检查（本月）')
    checks = [
        ('维修领料成本是 0 的行（系统没成本价）', f'=COUNTIFS({ll("counted")},1,{ll("cost")},0,{ll("ym")},本月)',
         f'=SUMIFS({ll("sales")},{ll("counted")},1,{ll("cost")},0,{ll("ym")},本月)', '这些配件的成本没算进去，毛利偏高：去系统补成本价，或在补录调整补记'),
        ('维修单没对上部门（未分部门）', f'=COUNTIFS({xs("counted")},1,{xs("dept")},"未分部门",{xs("ym")},本月)',
         f'=SUMIFS({xs("total")},{xs("counted")},1,{xs("dept")},"未分部门",{xs("ym")},本月)', '基础资料「修理组→部门」加上这些修理组'),
        ('领料没对上部门', f'=COUNTIFS({ll("counted")},1,{ll("dept")},"未分部门",{ll("ym")},本月)',
         f'=SUMIFS({ll("cost")},{ll("counted")},1,{ll("dept")},"未分部门",{ll("ym")},本月)', ''),
        ('系统里的领料毛利（销售金额－领料成本）', f'=COUNTIFS({ll("counted")},1,{ll("ym")},本月)',
         f'=SUMIFS({ll("sales")},{ll("counted")},1,{ll("ym")},本月)-SUMIFS({ll("cost")},{ll("counted")},1,{ll("ym")},本月)', '跟上面部门利润的配件毛利比：差很多就是有漏录或成本价不对'),
        ('散客应收余额（月末）', '', f"=SUMIFS({dw('ar_end')},{dw('name')},\"散客\")", '散客应该当天收清；有余额＝收款漏记或优惠没填（看首页选汽修时）'),
    ]
    heads(ws, c0 + 1, 'A', ['检查项目', '笔数', '金额', '怎么处理'])
    ws.merge_cells(f'D{c0 + 1}:H{c0 + 1}')
    for i, (lab, fb, fc, desc) in enumerate(checks):
        rr = c0 + 2 + i
        plain(ws, rr, 'A', lab, wrap=True)
        auto(ws, rr, 'B', fb or None, INT)
        auto(ws, rr, 'C', fc, MONEY)
        ws.merge_cells(f'D{rr}:H{rr}')
        plain(ws, rr, 'D', desc, wrap=True)
        ws.row_dimensions[rr].height = 30
    ROWS['qxj_checks'] = c0 + 2
    ws.freeze_panes = 'B4'


# ===================================================================================== 信用卡
def _xyk(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 信用卡：每张卡的欠款、账单、还款（按账单日、还款日）', 'N')
    note(ws, '信用卡是录入本资金账户里类型＝信用卡的。刷卡（资金流水用信用卡账户记支出）按账单日算进哪一期账单：刷卡日≤账单日算当月账单，之后算下个月；'
             '还款（业务性质＝信用卡还款，对方账户或账户是这张卡）按先出的账单先还。个人的卡替公司付的钱，公司欠持卡人，在「往来核对」。下面选一张卡看最近 12 期账单。', 'N', height=60)
    widths(ws, {'A': 14, 'B': 11, 'C': 11, 'D': 11, 'E': 11, 'F': 11, 'G': 12, 'H': 12, 'I': 12, 'J': 9, 'K': 12, 'L': 11, 'M': 12, 'N': 24})
    heads(ws, 5, 'A', ['信用卡', '持卡人', '发卡行', '尾号', '账单日', '还款日', '额度', '月末欠款', '可用额度', '本月账单期', '本月账单金额',
                       '本月账单还款日', '本月账单未还', '状态'], height=30)
    acc, zj = r.acc, r.zj
    # compact list of the cards (helper in column Q)
    head(ws, 5, 'Q', '卡序', helper=True)
    ws.column_dimensions['Q'].hidden = True
    for i in range(N_ACC):
        helper(ws, 6 + i, 'Q', f'=IF(INDEX({acc("type")},{i + 1})&""="信用卡",COUNTIF({r.c(JC, ACCc["type"], B0, B0 + i)},"信用卡"),"")', INT)
    qrng = f'$Q$6:$Q${5 + N_ACC}'

    def stmt(card, p, bd, dd):
        """statement amount, cumulative before, due date for card / period p (yyyymm)."""
        amt = (f'(SUMIFS({zj("out")},{zj("acct")},{card},{zj("cardp")},{p})-SUMIFS({zj("inc")},{zj("acct")},{card},{zj("cardp")},{p}))')
        before = (f'(MAX(0,-N(INDEX({acc("open")},MATCH({card},{acc("name")},0))))+SUMIFS({zj("out")},{zj("acct")},{card},{zj("cardp")},"<"&{p})'
                  f'-SUMIFS({zj("inc")},{zj("acct")},{card},{zj("cardp")},"<"&{p}))')
        due = f'IF({dd}>{bd},DATE(INT({p}/100),MOD({p},100),{dd}),DATE(INT({p}/100),MOD({p},100)+1,{dd}))'
        return amt, before, due
    repaid = lambda card: f'SUMIFS({zj("amt")},{zj("to")},{card},{zj("nature")},"信用卡还款")'
    for k in range(1, 11):
        row = 5 + k
        pos = f'MATCH({k},{qrng},0)'
        a = f'$A{row}'
        g = f'{a}=""'
        auto(ws, row, 'A', f'=IFERROR(INDEX({acc("name")},{pos})&"","")')
        for c, f in (('B', 'owner'), ('C', 'bank'), ('D', 'tail')):
            auto(ws, row, c, f'=IF({g},"",INDEX({acc(f)},{pos})&"")')
        auto(ws, row, 'E', f'=IF({g},"",N(INDEX({acc("bill")},{pos})))', INT)
        auto(ws, row, 'F', f'=IF({g},"",N(INDEX({acc("due")},{pos})))', INT)
        auto(ws, row, 'G', f'=IF({g},"",N(INDEX({acc("limit")},{pos})))', MONEY)
        auto(ws, row, 'H', f"=IF({g},0,-SUMIFS({loc(ZJR, 'H', A0, A1)},{loc(ZJR, 'A', A0, A1)},{a}))", MONEY)
        auto(ws, row, 'I', f'=IF(OR({g},N(G{row})=0),"",G{row}-H{row})', MONEY)
        auto(ws, row, 'J', f'=IF({g},"",本月)', INT)
        amt, before, due = stmt(a, f'J{row}', f'MAX(1,N(E{row}))', f'MAX(1,N(F{row}))')
        auto(ws, row, 'K', f'=IF({g},0,{amt})', MONEY)
        auto(ws, row, 'L', f'=IF(OR({g},N(E{row})=0,N(F{row})=0),"",{due})', DATE)
        auto(ws, row, 'M', f'=IF({g},0,K{row}-MIN(K{row},MAX(0,{repaid(a)}-{before})))', MONEY)
        auto(ws, row, 'N', f'=IF({g},"",IF(OR(N(E{row})=0,N(F{row})=0),"请在基础资料填账单日、还款日",IF(M{row}<=0.005,IF(K{row}>0,"已还清",""),'
                            f'IF(L{row}<TODAY(),"已逾期！",IF(L{row}-TODAY()<=7,"快到期："&(L{row}-TODAY())&" 天","待还")))))')
    cf_bad(ws, 'N6:N15', 'OR(LEFT($N6,3)="已逾期",LEFT($N6,3)="快到期")')
    ROWS['xyk_cards'] = (6, 15)
    # ---- one card, 12 statements
    s0 = 18
    section(ws, s0, '二、选一张卡看最近 12 期账单（按账单期，先出的先还）')
    plain(ws, s0 + 1, 'A', '信用卡：'); inp(ws, s0 + 1, 'B', '=A6')
    ws.merge_cells(f'B{s0 + 1}:C{s0 + 1}')
    dv_list(ws, '=L_选卡', f'B{s0 + 1}')
    card = f'$B${s0 + 1}'
    bd0 = f'N(INDEX({acc("bill")},MATCH({card},{acc("name")},0)))'
    dd0 = f'N(INDEX({acc("due")},MATCH({card},{acc("name")},0)))'
    bd, dd = f'MAX(1,{bd0})', f'MAX(1,{dd0})'
    plain(ws, s0 + 1, 'D', '已还合计'); auto(ws, s0 + 1, 'E', f'=IF({card}="",0,{repaid(card)})', MONEY)
    ws.merge_cells(f'E{s0 + 1}:F{s0 + 1}')
    heads(ws, s0 + 2, 'A', ['账单期', '账单日', '还款日', '本期刷卡', '本期退款入账', '账单金额', '已还(先进先出)', '未还', '状态'])
    for i in range(12):
        row = s0 + 3 + i
        off = i - 10
        auto(ws, row, 'A', f'=YEAR(EDATE(月初,{off}))*100+MONTH(EDATE(月初,{off}))', INT)
        p = f'$A{row}'
        auto(ws, row, 'B', f'=IFERROR(DATE(INT({p}/100),MOD({p},100),{bd}),"")', DATE)
        amt, before, due = stmt(card, p, bd, dd)
        auto(ws, row, 'C', f'=IFERROR({due},"")', DATE)
        auto(ws, row, 'D', f'=IF({card}="",0,SUMIFS({zj("out")},{zj("acct")},{card},{zj("cardp")},{p}))', MONEY)
        auto(ws, row, 'E', f'=IF({card}="",0,SUMIFS({zj("inc")},{zj("acct")},{card},{zj("cardp")},{p}))', MONEY)
        auto(ws, row, 'F', f'=D{row}-E{row}', MONEY)
        auto(ws, row, 'G', f'=IF({card}="",0,MIN(MAX(0,F{row}),MAX(0,$E${s0 + 1}-{before})))', MONEY)
        auto(ws, row, 'H', f'=MAX(0,F{row})-G{row}', MONEY)
        auto(ws, row, 'I', f'=IF(F{row}<=0,"",IF(H{row}<=0.005,"已还清",IF(IFERROR({bd0}*{dd0}=0,TRUE),"没填账单日、还款日",'
                            f'IF(B{row}>TODAY(),"未出账",IF(C{row}<TODAY(),"已逾期！","待还")))))')
    cf_bad(ws, f'I{s0 + 3}:I{s0 + 14}', f'LEFT($I{s0 + 3},3)="已逾期"')
    # ---- by holder
    h0 = s0 + 17
    section(ws, h0, '三、按持卡人：卡上欠款、公司欠他多少（往来）')
    heads(ws, h0 + 1, 'A', ['持卡人', '他名下的卡欠款', '公司欠他（往来净额）', '说明'])
    ws.merge_cells(f'D{h0 + 1}:H{h0 + 1}')
    for k in range(1, 9):
        row = h0 + 1 + k
        pos = f'MATCH({k},$R$6:$R${5 + N_ENT},0)'
        auto(ws, row, 'A', f'=IFERROR(INDEX({r.ent("name")},{pos})&"","")')
        auto(ws, row, 'B', f'=IF(A{row}="",0,SUMIFS(H$6:H$15,B$6:B$15,A{row}))', MONEY)
        mcol = f"MATCH(A{row},'{WLR}'!$B${M0}:$K${M0},0)"
        auto(ws, row, 'C', f"=IF(A{row}=\"\",0,IFERROR(SUMIF(INDEX('{WLR}'!$B${M0 + 1}:$K${M0 + N_ENT},0,{mcol}),\">0\")"
                           f"-SUMIF(INDEX('{WLR}'!$B${M0 + 1}:$K${M0 + N_ENT},{ent_matrix_row(f'A{row}')},0),\">0\"),0))", MONEY)
        ws.merge_cells(f'D{row}:H{row}')
        plain(ws, row, 'D', f'=IF(A{row}="","","公司欠他的钱还了，在资金流水记账户互转（公司账户→他的账户／他的卡）")', wrap=True)
    head(ws, 5, 'R', '个人序', helper=True)
    ws.column_dimensions['R'].hidden = True
    for i in range(N_ENT):
        helper(ws, 6 + i, 'R', f'=IF(INDEX({r.ent("type")},{i + 1})&""="个人",COUNTIF({r.c(JC, ENTc["type"], B0, B0 + i)},"个人"),"")', INT)
    ws.freeze_panes = 'B6'


# ===================================================================================== 物业
def _wy(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 物业：每个单元的合同、租金、欠款、收入成本；合同到期提醒', 'P')
    note(ws, '单元来自录入本基础资料「物业单元」，合同来自「合同」（这个月在合同期内、没退租的那份）。本月应收＝收费账单（出租）这个单元这个月的合计；'
             '本年收入＝收费账单（出租）＋资金流水／应收登记项目填这个单元的收入；本年成本＝承租的收费账单（付给房东的）＋项目填这个单元的成本费用。租户欠款＝这个租户在那家公司的应收余额（到月末）。', 'P', height=60)
    widths(ws, {'A': 9, 'B': 7, 'C': 12, 'D': 18, 'E': 11, 'F': 11, 'G': 8, 'H': 12, 'I': 12, 'J': 12, 'K': 12, 'L': 12, 'M': 12,
                'N': 6, 'O': 6, 'P': 6})
    heads(ws, 4, 'A', ['单元', '所属公司', '当前合同', '租户', '月租金', '合同到期', '剩余天数', '本月应收', '本年应收', '本年收入', '本年成本',
                       '本年利润', '租户欠款'], height=30)
    ht, sf, zj, ys, nb = r.ht, r.sf, r.zj, r.ys, r.nb
    # contract helper: key = 对象|在期 (column T..)
    n_ht = HT1 - R0 + 1
    head(ws, 4, 'T', '合同键', helper=True); head(ws, 4, 'U', '到期序', helper=True)
    for c in 'TU':
        ws.column_dimensions[c].hidden = True
    for i in range(n_ht):
        hr = 5 + i
        ix = lambda k: f'INDEX({ht(k)},{i + 1})'
        act = f'AND({ix("id")}&""<>"",N({ix("start")})<=月末,N({ix("end")})>=月初,{ix("status")}&""<>"已退租",{ix("status")}&""<>"已终止")'
        helper(ws, hr, 'T', f'=IF({act},{ix("obj")}&"|1","")')
        due = (f'AND({ix("id")}&""<>"",{ix("status")}&""<>"已退租",{ix("status")}&""<>"已终止",{ix("status")}&""<>"已续签",ISNUMBER({ix("end")}),'
               f'{ix("end")}-TODAY()<=60)')
        helper(ws, hr, 'U', f'=N(U{hr - 1})+{due}', INT)
    keys = f'$T$5:$T${4 + n_ht}'
    n_u = N_UNIT
    for i in range(n_u):
        row = 5 + i
        u = f'$A{row}'
        g = f'{u}=""'
        auto(ws, row, 'A', f'=IFERROR(INDEX({r.unit("name")},{i + 1})&"","")')
        auto(ws, row, 'B', f'=IF({g},"",INDEX({r.unit("co")},{i + 1})&"")')
        hp = f'MATCH({u}&"|1",{keys},0)'
        auto(ws, row, 'C', f'=IF({g},"",IFERROR(INDEX({ht("id")},{hp})&"","（空置）"))')
        auto(ws, row, 'D', f'=IF({g},"",IFERROR(INDEX({ht("party")},{hp})&"",""))')
        auto(ws, row, 'E', f'=IF({g},"",IFERROR(N(INDEX({ht("rent")},{hp})),""))', MONEY)
        auto(ws, row, 'F', f'=IF({g},"",IFERROR(INDEX({ht("end")},{hp}),""))', DATE)
        auto(ws, row, 'G', f'=IF(ISNUMBER(F{row}),F{row}-TODAY(),"")', INT)
        auto(ws, row, 'H', f'=IF({g},0,SUMIFS({sf("total")},{sf("obj")},{u},{sf("dir")},"出租",{sf("ym")},本月))', MONEY)
        auto(ws, row, 'I', f'=IF({g},0,SUMIFS({sf("total")},{sf("obj")},{u},{sf("dir")},"出租"{crit(sf("ym"), ("ytd",))}))', MONEY)
        per = ('ytd',)
        inc = ''.join(f'+SUMIFS({zj("pl")},{zj("proj")},{u},{zj("attr")},"{a}"{crit(zj("ym"), per)})'
                      f'+SUMIFS({ys("pl")},{ys("proj")},{u},{ys("attr")},"{a}"{crit(ys("ym"), per)})' for a in INCOME_ATTRS)
        auto(ws, row, 'J', f'=IF({g},0,I{row}{inc})', MONEY)
        exp = (f'SUMIFS({sf("total")},{sf("obj")},{u},{sf("dir")},"承租"{crit(sf("ym"), per)})'
               f'+SUMIFS({zj("pl")},{zj("proj")},{u}{crit(zj("ym"), per)})+SUMIFS({ys("pl")},{ys("proj")},{u}{crit(ys("ym"), per)})'
               + ''.join(f'-SUMIFS({zj("pl")},{zj("proj")},{u},{zj("attr")},"{a}"{crit(zj("ym"), per)})'
                         f'-SUMIFS({ys("pl")},{ys("proj")},{u},{ys("attr")},"{a}"{crit(ys("ym"), per)})' for a in INCOME_ATTRS)
               + f'+SUMIFS({nb("amt")},{nb("proj")},{u}{crit(nb("ym"), per)})')
        auto(ws, row, 'K', f'=IF({g},0,{exp})', MONEY)
        auto(ws, row, 'L', f'=J{row}-K{row}', MONEY)
        sl = f"MATCH(B{row},'{DWG}'!${SLOT_AR}$4:${L(col(SLOT_AR) + NSLOT - 1)}$4,0)"
        auto(ws, row, 'M', f"=IF(OR({g},D{row}=\"\"),0,IFERROR(INDEX('{DWG}'!${SLOT_AR}${W0}:${L(col(SLOT_AR) + NSLOT - 1)}${W1},MATCH(D{row},{dw('name')},0),{sl}),0))", MONEY)
    tr = 5 + n_u
    total(ws, tr, 'A', '合计')
    for c in 'EHIJKLM':
        total(ws, tr, c, f'=SUM({c}5:{c}{tr - 1})', MONEY)
    cf_remind(ws, f'G5:G{tr - 1}', f'AND(ISNUMBER($G5),$G5<=60)')
    # ---- expiry list
    e0 = tr + 3
    section(ws, e0 - 1, '二、合同到期提醒（60 天内到期、已过期还没处理的）')
    heads(ws, e0, 'A', ['合同号', '所属公司', '方向', '对象', '往来单位', '结束日期', '剩余天数', '月租金', '状态'])
    urng = f'$U$5:$U${4 + n_ht}'
    for k in range(1, 41):
        row = e0 + k
        p = f'MATCH({k},{urng},0)'
        for j, (f, fmt) in enumerate([('id', None), ('co', None), ('dir', None), ('obj', None), ('party', None), ('end', DATE),
                                       ('left', INT), ('rent', MONEY), ('status', None)]):
            auto(ws, row, 1 + j, f'=IFERROR(INDEX({ht(f)},{p})&"","")' if fmt is None else f'=IFERROR(INDEX({ht(f)},{p}),"")', fmt)
    cf_bad(ws, f'G{e0 + 1}:G{e0 + 40}', f'AND(ISNUMBER($G{e0 + 1}),$G{e0 + 1}<0)')
    ROWS['wy_due'] = (e0 + 1, e0 + 40)
    # ---- this month's bills by charge
    b0 = e0 + 43
    section(ws, b0 - 1, '三、本月收费账单汇总')
    heads(ws, b0, 'A', ['方向', '租金', '水费', '电费', '电损费', '管理卫生费', '停车费', '租赁税', '其他', '合计'])
    for i, d in enumerate(('出租', '承租')):
        row = b0 + 1 + i
        plain(ws, row, 'A', d)
        for j, k in enumerate(['rent_used'] + [c[0] for c in SF_CHARGES]):
            auto(ws, row, L(2 + j), f'=SUMIFS({sf(k)},{sf("dir")},"{d}",{sf("ym")},本月)', MONEY)
        auto(ws, row, 'J', f'=SUM(B{row}:I{row})', MONEY)
    ws.freeze_panes = 'B5'


# ===================================================================================== 流水查询
def _cx(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj = r.zj
    title(ws, f'{CO} 流水查询（按公司、账户、业务性质、类别、往来单位、部门、项目、关键字、日期查资金流水）', 'N')
    note(ws, '淡黄格是条件，不填＝不限；条件可以只填一个。摘要关键字是「包含」就算。最多列 500 笔，上面有笔数和合计；也可以直接在录入本资金流水用表头筛选。', 'N', height=32)
    widths(ws, {'A': 11, 'B': 7, 'C': 15, 'D': 11, 'E': 11, 'F': 10, 'G': 8, 'H': 12, 'I': 16, 'J': 9, 'K': 11, 'L': 26, 'M': 12, 'N': 26})
    labels = [(3, 'A', '公司', 'B', None), (3, 'C', '账户', 'D', '=L_选账户'), (3, 'F', '业务性质', 'G', None),
              (4, 'A', '收支类别', 'B', None), (4, 'C', '往来单位', 'D', '=L_选单位'), (4, 'F', '部门', 'G', None),
              (5, 'A', '项目', 'B', None), (5, 'C', '摘要关键字', 'D', None), (5, 'F', '日期从', 'G', None), (5, 'H', '到', 'I', None)]
    for row, lc, lab, ic, dv in labels:
        plain(ws, row, lc, lab)
        inp(ws, row, ic, None, DATE if lab in ('日期从', '到') else None)
        if dv:
            dv_list(ws, dv, f'{ic}{row}')
    dv_list(ws, ','.join(NATURE_NAMES), 'G3')
    dv_list(ws, '=L_选公司', 'B3')
    n = ZJ1 - R0 + 1
    H0 = 12
    plain(ws, 6, 'A', '笔数'); auto(ws, 6, 'B', f'=MAX($X${H0}:$X${H0 + n - 1})', INT)
    plain(ws, 6, 'C', '收入合计'); auto(ws, 6, 'D', f'=SUM($Y${H0}:$Y${H0 + n - 1})', MONEY)
    plain(ws, 6, 'E', '支出合计'); auto(ws, 6, 'F', f'=SUM($Z${H0}:$Z${H0 + n - 1})', MONEY)
    c = ws.cell(7, 1, '=IF(B6>500,"超过 500 笔，下面只列前 500 笔（笔数、合计是全部的），请加条件缩小范围","")')
    c.font = F_WARN
    for c_, t in (('X', '序'), ('Y', '收入'), ('Z', '支出')):
        head(ws, H0 - 1, c_, t, helper=True)
        ws.column_dimensions[c_].hidden = True
    for i in range(1, n + 1):
        hr = H0 + i - 1
        ix = lambda k: f'INDEX({zj(k)},{i})'
        cond = (f'AND({ix("amt")}<>0,OR($B$3="",$B$3="合计",{ix("cou")}=$B$3),OR($D$3="",{ix("acct")}=$D$3,{ix("peer")}=$D$3),'
                f'OR($G$3="",{ix("nature")}=$G$3),OR($B$4="",{ix("cat")}=$B$4),OR($D$4="",{ix("party")}=$D$4),'
                f'OR($G$4="",{ix("dept")}=$G$4),OR($B$5="",{ix("proj")}=$B$5),OR($D$5="",ISNUMBER(SEARCH($D$5,{ix("memo")}&""))),'
                f'OR($G$5="",N({ix("date")})>=$G$5),OR($I$5="",N({ix("date")})<=$I$5))')
        helper(ws, hr, 'X', f'=N(X{hr - 1})+{cond}')
        helper(ws, hr, 'Y', f'=IF(X{hr}>N(X{hr - 1}),N({ix("inc")}),0)')
        helper(ws, hr, 'Z', f'=IF(X{hr}>N(X{hr - 1}),N({ix("out")}),0)')
    heads(ws, 8, 'A', ['日期', '凭证号', '账户', '收入', '支出', '业务性质', '所属公司', '收支类别', '往来单位', '部门', '项目', '摘要', '对方账户', '问题提示'])
    fields = [('date', DATE), ('voucher', None), ('acct', None), ('inc', MONEY), ('out', MONEY), ('nature', None), ('cou', None),
              ('cat', None), ('party', None), ('dept', None), ('proj', None), ('memo', None), ('peer', None), ('tip', None)]
    for k in range(1, 501):
        row = 8 + k
        p = f'MATCH({k},$X${H0}:$X${H0 + n - 1},0)'
        for j, (f, fmt) in enumerate(fields):
            auto(ws, row, 1 + j, f'=IFERROR(INDEX({zj(f)},{p})&"","")' if fmt is None else f'=IFERROR(INDEX({zj(f)},{p}),"")', fmt)
    ws.freeze_panes = 'A9'


# ===================================================================================== 首页
def _home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 三家公司财务内账 · 首页（报表本）', 'G', height=28)
    plain(ws, 2, 'A', '录入本连接：')
    ws.merge_cells('B2:G2')
    plain(ws, 2, 'B', f'=IF(ISERROR(COUNTIF({r.X(JC)}$A$5:$A$6,"?*")),"请先打开 {ENTRY_FILE}，再在这本按 F9／更新","录入本已连上（数取自 {ENTRY_FILE}）")')
    cf_bad(ws, 'B2', 'LEFT($B$2,2)="请先"'); cf_good(ws, 'B2', 'LEFT($B$2,2)<>"请先"')
    note(ws, '用法：先开录入本（所有记账都在那本），再开这本看报表。两本放同一个文件夹，文件名别改。下面公司、年份、月份可以改（淡黄格），各张报表都跟着变；'
             '公司选「合计」＝三家加起来。资产负债表、利润表、应收应付、往来、信用卡、物业、租车、汽修经营都在后面几张表。', 'G', row=3, height=36)
    widths(ws, {'A': 30, 'B': 15, 'C': 15, 'D': 15, 'E': 15, 'F': 44, 'G': 4})
    plain(ws, 4, 'A', '公司（各表用）'); plain(ws, 4, 'C', '年份'); plain(ws, 4, 'E', '月份')
    for c in ('A', 'C', 'E'):
        ws[f'{c}4'].alignment = Alignment(horizontal='right', vertical='center')
    dv_list(ws, '=L_选公司', 'B4')
    dv_list(ws, '2025,2026,2027,2028,2029,2030', 'D4')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'F4')
    ws.freeze_panes = 'A5'
    heads(ws, 6, 'A', ['三家公司一览'] + [f'={slot(j)}' for j in range(NSLOT)] + ['合计', '说明'])
    bs = ROWS['bs']
    bsr = lambda lab, c: f"'{BS}'!{c}{bs[lab]}"
    kp = [('本月收入', lambda j: dg_attr(j, 0, INCOME_ATTRS), '主营收入＋其他收入'),
          ('本月成本费用', lambda j: dg_attr(j, 0, EXP_ATTRS), '营业成本＋期间费用＋财务费用＋税费＋其他支出'),
          ('本月利润', lambda j: dg_profit(j, 0), '收入－成本费用'),
          ('本年累计利润', lambda j: dg_profit(j, 1), '1 月到首页月份'),
          ('货币资金（月末）', lambda j: bsr('货币资金（银行、现金、微信、支付宝）', L(2 + j)), '公司自己的账户'),
          ('应收账款（月末）', lambda j: bsr('应收账款', L(2 + j)), '看「应收汇总」'),
          ('应付账款（月末）', lambda j: bsr('应付账款', L(2 + j)), '看「应付汇总」'),
          ('往来：别人欠公司', lambda j: bsr('其他应收款（往来）', L(2 + j)), '看「往来核对」'),
          ('往来：公司欠别人', lambda j: bsr('其他应付款（往来）', L(2 + j)), '含欠老板的（个人账户、个人卡替公司付的）'),
          ('借款剩余本金', lambda j: f"{bsr('借款（贷款台账）', L(2 + j))}+{bsr('其他借款', L(2 + j))}", '看「租车」贷款'),
          ('资产负债表核对（应为 0）', lambda j: bsr('核对：资产－负债－权益（应为 0）', L(2 + j)), '不是 0：先处理问题提示')]
    for i, (lab, fn, desc) in enumerate(kp):
        row = 7 + i
        plain(ws, row, 'A', lab)
        for j in range(NSLOT):
            auto(ws, row, L(2 + j), f'=IF({slot(j)}="","",{fn(j)})', MONEY, big=(i in (2, 4)))
        auto(ws, row, L(2 + NSLOT), f'=SUM(B{row}:{L(1 + NSLOT)}{row})', MONEY, big=(i in (2, 4)))
        plain(ws, row, L(3 + NSLOT), desc, wrap=True)
    ck = 7 + len(kp) - 1
    cf_bad(ws, f'B{ck}:F{ck}', f'AND(ISNUMBER(B{ck}),B{ck}<>0)')
    a0 = ck + 3
    heads(ws, a0, 'A', ['要处理的', '笔数', '金额'])
    ws.merge_cells(f'D{a0}:G{a0}'); head(ws, a0, 'D', '看哪里／怎么处理')
    for c in 'EFG':
        head(ws, a0, c, None)
    zj, ys, xs, cg, ll, bl, sf, ht, cl, nb = r.zj, r.ys, r.xs, r.cg, r.ll, r.bl, r.sf, r.ht, r.cl, r.nb
    err = lambda rng: f'COUNTIF({rng},"?*")-COUNTIF({rng},"注意*")-COUNTIF({rng},"重复*")-COUNTIF({rng},"（*")-COUNTIF({rng},"还有*")-COUNTIF({rng},"已到期*")'
    q = ROWS['qxj_checks']
    alerts = [
        ('资金流水：问题提示（要改的）', f'={err(zj("tip"))}', None, '录入本资金流水「问题提示」列筛选有字的（红色的）'),
        ('资金流水：注意（可以不改）', f'=COUNTIF({zj("tip")},"注意*")', None, '橙色：例如汽修费用没选部门、余额为负'),
        ('应收应付登记：问题提示', f'={err(ys("tip"))}', None, '录入本应收应付登记'),
        ('汽修三张导入表：问题提示', f'={err(xs("tip"))}+{err(cg("tip"))}+{err(ll("tip"))}', None, '多半是往来单位、修理组还没加到基础资料'),
        ('汽修导入：重复不计的行', f'=COUNTIF({xs("tip")},"重复*")+COUNTIF({cg("tip")},"重复*")+COUNTIF({ll("tip")},"重复*")', None, '重复导入的自动不算，不用处理（单据改过的要删掉旧的）'),
        ('补录调整、收费账单、内部交易：问题提示', f'={err(bl("tip"))}+{err(sf("tip"))}+{err(nb("tip"))}', None, ''),
        ('应收逾期（首页选的公司）', f'=COUNTIF({dw("ar_od")},">0")', f'=SUM({dw("ar_od")})', '看「应收汇总」逾期那列，催收'),
        ('应付逾期（首页选的公司）', f'=COUNTIF({dw("ap_od")},">0")', f'=SUM({dw("ap_od")})', '看「应付汇总」'),
        ('信用卡：快到期、已逾期的账单', f"=COUNTIF('{XYK}'!N6:N15,\"快到期*\")+COUNTIF('{XYK}'!N6:N15,\"已逾期*\")", f"=SUMIFS('{XYK}'!M6:M15,'{XYK}'!N6:N15,\"快到期*\")+SUMIFS('{XYK}'!M6:M15,'{XYK}'!N6:N15,\"已逾期*\")", '看「信用卡」'),
        ('合同：60 天内到期、已过期', f"=COUNTIF('{WY}'!A{ROWS['wy_due'][0]}:A{ROWS['wy_due'][1]},\"?*\")", None, '看「物业」二'),
        ('车辆：保险、年检 30 天内到期', f'=COUNTIF({cl("tip")},"还有*")+COUNTIF({cl("tip")},"已到期*")', None, '录入本车辆台账'),
        ('汽修：领料成本是 0 的行（本月）', f"='{QXJ}'!B{q}", f"='{QXJ}'!C{q}", '看「汽修经营」三'),
        ('汽修：散客应收余额', None, f"='{QXJ}'!C{q + 4}", '散客应该当天收清'),
        ('汽修：配件库存是负数', f"=IF('{QXJ}'!F{ROWS['qxj_inv']}<0,1,0)", f"='{QXJ}'!F{ROWS['qxj_inv']}", '漏导入入库单或漏补录（看「汽修经营」二）'),
    ]
    for i, (lab, fb, fc, desc) in enumerate(alerts):
        row = a0 + 1 + i
        plain(ws, row, 'A', lab, wrap=True)
        auto(ws, row, 'B', fb, INT)
        auto(ws, row, 'C', fc, MONEY)
        ws.merge_cells(f'D{row}:G{row}')
        plain(ws, row, 'D', desc, wrap=True)
    last = a0 + len(alerts)
    cf_bad(ws, f'B{a0 + 1}:C{last}', f'AND(ISNUMBER(B{a0 + 1}),B{a0 + 1}<>0)')
    cap_row = last + 1
    cap = (f'MAX(COUNTIF({zj("date")},">0")/{ZJ1 - R0 + 1},COUNTIF({xs("doc")},"?*")/{XS1 - R0 + 1},COUNTIF({cg("doc")},"?*")/{CG1 - R0 + 1},'
           f'COUNTIF({ll("date")},">0")/{LL1 - R0 + 1},COUNTIF({ys("date")},">0")/{YS1 - R0 + 1},COUNTIF({sf("month")},">0")/{SF1 - R0 + 1})')
    plain(ws, cap_row, 'A', '录入本最满的表用了（行数）', wrap=True)
    auto(ws, cap_row, 'B'); auto(ws, cap_row, 'C', f'={cap}', '0%')
    ws.merge_cells(f'D{cap_row}:G{cap_row}')
    plain(ws, cap_row, 'D', f'=IF({cap}>0.8,"快满了：要另开一本（一年一本）","还够用（资金流水 {ZJ1 - R0 + 1} 行、维修单 {XS1 - R0 + 1} 行）")', wrap=True)
    cf_bad(ws, f'C{cap_row}', f'C{cap_row}>0.8')
    nav = cap_row + 2
    section(ws, nav, '跳转')
    for i, sh in enumerate([BS, PL, ZJR, ARS, APS, DZ, WLR, FYM, QXJ, XYK, WY, ZC, CX, SM]):
        c = ws.cell(nav + 1 + i // 2, 1 + (i % 2) * 2, f'→ {sh}')
        c.font = F_LINK
        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{sh}'!A1")
    c = ws.cell(nav + 1, 5, f'→ 打开录入本 {ENTRY_FILE}（同一文件夹）')
    c.font = F_LINK
    c.hyperlink = ENTRY_FILE


# ===================================================================================== 使用说明
def _sm(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 使用说明', 'B', height=28)
    widths(ws, {'A': 18, 'B': 120})
    from guide78 import BLOCKS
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
