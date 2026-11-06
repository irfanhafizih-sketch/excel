"""Build the entry book (录入本) of the merged 酒源物流＋锦程物流 ledger:
运费明细 (one trip per row, her columns; 客户 in P, 公司 per row; price, 运费重量, 回扣 and the driver's trip wage come from
【基础资料】⑤线路运价 by default), 司机费用 (the drivers' slips: paid from the advance, or 未付 to a repair shop),
资金台帐 (every account mixed, running balance per account, then 收支类别／客户／供应商／司机／车牌／公司／对方账户),
工资子表 (保底工资＋超出趟数补贴, 其他加减 per driver-month), 基础资料, and the hidden 工资计算 grid (driver × month) that the
driver balance (预支 − 报销 − 工资) and the warnings need. Light green = default formula (type over it to change it)."""
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layoutwl import *
from presetswl import *
import guidewl

NUM2 = '#,##0.00;[Red]-#,##0.00;"-"'
W4 = '0.00##;[Red]-0.00##;""'
FILL_CALC = fill('FFE2EFDA')             # formula by default, can be typed over
F_SUB = Font(name=FONT, size=10, bold=True, color='FF1F4E79')


def q(sheet):
    return f"'{sheet}'!"


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def inlist(x, items):
    arr = ','.join('"' + t + '"' for t in items)
    return f'ISNUMBER(MATCH({tr(x)},{{{arr}}},0))'


MSGS = ['']          # code 0 = no message; filled while building, written to the hidden 提示文字 sheet


def code(msg):
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


def codechain(pairs, empty_if=None):
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(msg)},{f})'
    look = f'INDEX(提示,1+{f})&""'
    return f'=IF({empty_if},"",{look})' if empty_if else '=' + look


def tip_rules(ws, colref, r0, r1):
    """red = something to fix; orange = 注意 (look at it); gray text = information (starts with （)."""
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')


def err_flag(tipref):
    return f'=IF(AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（"),1,0)'


def dv(ws, formula1, sqref, warn=True, msg='不在清单里：先到【基础资料】加上，不然报表找不到它'):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if warn:
        d.errorStyle = 'warning'
        d.error = msg
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def calc_cell(ws, r, c, f, fmt=None):
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = F_INPUT, FILL_CALC, BORDER
    if fmt:
        cell.number_format = fmt
    return cell


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def ys(k):
    return rng(YS, YSc[k], R0, YS1)


def fy(k):
    return rng(FY, FYc[k], R0, FY1)


def zj(k):
    return rng(ZJ, ZJc[k], R0, ZJ1)


def gz(k):
    return rng(GZB, GZc[k], R0, GZ1)


GJ1 = GJ0 + (DR1 - DR0 + 1) * NM - 1


def gj(k):
    return rng(GJ, GJc[k], GJ0, GJ1)


def date_tips(d, du):
    """date checks shared by every table (d = the typed cell, du = the date value helper)"""
    return [(f'AND({tr(d)}<>"",NOT(ISNUMBER({d})))', '日期不对（要填日期，例如 2026-10-25）'),
            (f'NOT(ISNUMBER({d}))', '没填日期'),
            (f'{du}<N(开账日)', '（开账日期以前的，不算）')]


def table(ws, spec, cmap, hidden, ttl, tab, freeze, wid, totals, r1):
    """her layout: row 1 title, row 2 totals of the filtered rows (SUBTOTAL), row 3 header, data from row 4"""
    ws.sheet_properties.tabColor = tab
    vis = [k for k, _ in spec if k not in hidden]
    last = cmap[vis[-1]]
    title(ws, ttl, last)
    for k, h in spec:
        head(ws, 3, cmap[k], h, helper=k in hidden)
    ws.row_dimensions[3].height = 42
    ws.row_dimensions[2].height = 20
    widths(ws, {cmap[k]: w for k, w in wid.items()})
    for k in hidden:
        ws.column_dimensions[cmap[k]].width = 8
    c = ws['A2']
    c.value = '合计（筛选后的行）'
    c.font = F_SUB
    ws.merge_cells('A2:C2')
    for k in totals:
        cc = cmap[k]
        total(ws, 2, cc, f'=SUBTOTAL(109,{cc}{R0}:{cc}{r1})', NUM2)
    ws.freeze_panes = freeze
    return last


def finish(ws, cmap, hidden, r1, last):
    tip_rules(ws, cmap['tip'], R0, r1)
    for k in hidden:
        ws.column_dimensions[cmap[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{r1}'


def build_entry():
    MSGS[1:] = []
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    guidewl.entry_guide(s[SM])
    _ys(s[YS])
    _fy(s[FY])
    _zj(s[ZJ])
    _gz(s[GZB])
    _jc(s[JC])
    _gj(s[GJ])
    m = s[MSG]
    m.sheet_state = 'hidden'
    s[GJ].sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 400
    J = lambda c, r0, r1: rng(JC, c, r0, r1)
    st = lambda k: f"{q(JC)}$B${SET[k]}"
    names = {
        '提示': f"{q(MSG)}$A$2:$A$400", '开账日': st('open'), '公司名称': st('name'), '个税起征点': st('taxbase'),
        '所得税率': st('cit'), '默认额度': st('limit'), '预警比例': st('warn'),
        '公司简称': J(GSc['name'], GS0, GS1), '公司全称': J(GSc['full'], GS0, GS1),
        '车牌': J(CLc['plate'], CL0, CL1), '车辆公司': J(CLc['co'], CL0, CL1), '车辆类型': J(CLc['type'], CL0, CL1),
        '车辆司机': J(CLc['driver'], CL0, CL1),
        '驾驶员': J(DRc['name'], DR0, DR1), '驾驶员车辆': J(DRc['plate'], DR0, DR1), '驾驶员计薪': J(DRc['method'], DR0, DR1),
        '驾驶员保底': J(DRc['base'], DR0, DR1), '驾驶员保底趟数': J(DRc['quota'], DR0, DR1),
        '驾驶员超趟补贴': J(DRc['extra'], DR0, DR1), '驾驶员末次预支': J(DRc['last'], DR0, DR1),
        '驾驶员预警': J(DRc['warn'], DR0, DR1),
        '线路有效': J(XLc['ok'], XL0, XL1), '线路客户': J(XLc['cus_t'], XL0, XL1), '线路起点': J(XLc['src'], XL0, XL1),
        '线路终点': J(XLc['dst'], XL0, XL1), '线路运价': J(XLc['price'], XL0, XL1), '线路重量': J(XLc['basis'], XL0, XL1),
        '线路回扣': J(XLc['rbr'], XL0, XL1), '线路工资': J(XLc['wage'], XL0, XL1), '线路起用': J(XLc['start_u'], XL0, XL1),
        '线路序': J(XLc['k'], XL0, XL1),
        '单位': J(DWc['name'], DW0, DW1), '单位类型': J(DWc['type'], DW0, DW1), '单位期初应收': J(DWc['ar0'], DW0, DW1),
        '单位收款': J(DWc['rcv'], DW0, DW1),
        '账户': J(ZHc['name'], ZH0, ZH1), '账户公司': J(ZHc['co'], ZH0, ZH1), '账户期初': J(ZHc['open'], ZH0, ZH1),
        '类别': J(LBc['name'], LB0, LB1), '类别类型': J(LBc['type'], LB0, LB1), '类别利润表': J(LBc['pl'], LB0, LB1),
        '利润表项目': J(JHc['pl_list'], J0, J0 + len(PL) - 1),
        '工资子表键': gz('gk'),
    }

    def compact(c, r0, cnt):
        return f'OFFSET({q(JC)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({
        'L_公司': compact(GSc['name'], GS0, f'COUNTIF({J(GSc["name"], GS0, GS1)},"?*")'),
        'L_车牌': compact(CLc['plate'], CL0, f'COUNTIF({J(CLc["plate"], CL0, CL1)},"?*")'),
        'L_驾驶员': compact(DRc['name'], DR0, f'COUNTIF({J(DRc["name"], DR0, DR1)},"?*")'),
        'L_账户': compact(ZHc['name'], ZH0, f'COUNTIF({J(ZHc["name"], ZH0, ZH1)},"?*")'),
        'L_类别': compact(LBc['name'], LB0, f'COUNTIF({J(LBc["name"], LB0, LB1)},"?*")'),
    })
    names.update(PARTY_NAMES)
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def route_formula(r):
    """第几条线路（0＝没有）：终点、起点含关键词（空＝都算）、客户一样（空＝所有客户）、起用日期到了的，取最下面那一条。
    用 LOOKUP(2,1/(…),线路序)：WPS 在 SUMPRODUCT(MAX(…)) 里面不会把 SEARCH(线路终点,…) 当成一整列算（只取同一行那一格），
    2026-11 她的档里茅台物流去酒庄被带成「到301」的 110 元、回扣 20；LOOKUP 在 WPS、Excel、LibreOffice 都一样。"""
    c = lambda k: f'{YSc[k]}{r}'
    cond = (f'(线路有效=1)*(((线路终点="")+ISNUMBER(SEARCH(线路终点,{tr(c("dst"))})))>0)'
            f'*(((线路起点="")+ISNUMBER(SEARCH(线路起点,{tr(c("src"))})))>0)'
            f'*(((线路客户="")+(线路客户={tr(c("cus"))}))>0)*(线路起用<=N({c("du")}))')
    return f'=IF({c("ok")}=0,0,IFERROR(LOOKUP(2,1/({cond}),线路序),0))'


# ===================================================================== 运费明细
def _ys(ws):
    C = YSc
    last = table(ws, YS_COLS, C, YS_HIDDEN,
                 '运费明细表（运输收入台账）· 一趟一行；淡绿格是自动带的（线路运价、上一趟的司机、车辆的公司），可以直接改',
                 TAB_ORANGE, 'D4',
                 {'seq': 5, 'date': 10, 'plate': 10, 'driver': 8, 'goods': 9, 'sg': 8, 'st': 8, 'sn': 9, 'rg': 8, 'rt': 8, 'rn': 9,
                  'price': 8, 'basis': 8, 'amt': 11, 'wage': 9, 'cus': 22, 'src': 15, 'dst': 13, 'rbr': 8, 'rb': 9, 'co': 9,
                  'note': 14, 'got': 11, 'due': 11, 'tip': 40},
                 ['sn', 'rn', 'amt', 'wage', 'rb', 'got', 'due'], YS1)
    for k in ('sg', 'st', 'sn', 'rg', 'rt', 'rn'):
        ws[f'{C[k]}2'].number_format = '#,##0.00##'
    drvcol = f'${C["driver"]}$1:${C["driver"]}${YS1}'
    for r in range(R0, YS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        above = lambda k: f'${C[k]}${R0}:{C[k]}{r - 1}'
        allc = lambda k: f'${C[k]}${R0}:${C[k]}${YS1}'
        ok, du, ym = c('ok'), c('du'), c('ym')
        for k in YS_INPUT:
            if k not in YS_CALC:
                inp(ws, r, C[k])
        ws.cell(r, CI(C['date'])).number_format = DATE
        for k in ('sg', 'st', 'rg', 'rt'):
            ws.cell(r, CI(C[k])).number_format = W4
        ws.cell(r, CI(C['plate'])).number_format = '@'
        pi, ri, q_ = c('plate_i'), c('route_i'), c('qty')
        main = f'IF({pi}=0,"",INDEX(车辆司机,{pi})&"")'
        if r == R0:
            drv = f'=IF({tr(c("plate"))}="","",{main})'
        else:
            lst = f'_xlfn.MAXIFS({above("rno")},{above("plate")},{tr(c("plate"))},{above("drv_i")},">0")'
            drv = f'=IF({tr(c("plate"))}="","",IF({lst}>0,INDEX({drvcol},{lst})&"",{main}))'
        rt = lambda name: f'IF({ri}=0,"",IF(ISNUMBER(INDEX({name},{ri})),INDEX({name},{ri}),""))'
        calc = {
            'driver': drv,
            'sn': f'=IF(AND(ISNUMBER({c("sg")}),ISNUMBER({c("st")})),ROUND({c("sg")}-{c("st")},4),"")',
            'rn': f'=IF(AND(ISNUMBER({c("rg")}),ISNUMBER({c("rt")})),ROUND({c("rg")}-{c("rt")},4),"")',
            'price': '=' + rt('线路运价'),
            'basis': f'=IF({ri}=0,"",INDEX(线路重量,{ri})&"")',
            'amt': f'=IF(OR({q_}="",NOT(ISNUMBER({c("price")}))),"",ROUND({q_}*{c("price")},2))',
            'wage': f'=IF({c("vt")}<>1,"",{rt("线路工资")})',
            'rbr': '=' + rt('线路回扣'),
            'co': f'=IF({pi}=0,"",INDEX(车辆公司,{pi})&"")',
        }
        fm = {'sn': W4, 'rn': W4, 'price': '0.00##', 'amt': NUM2, 'wage': NUM2, 'rbr': '0.00##'}
        for k, v in calc.items():
            calc_cell(ws, r, C[k], v, fm.get(k))
        amt = c('amt')
        mo = f'(YEAR({du})-YEAR(开账日))*12+MONTH({du})-MONTH(开账日)'
        f = {
            'ok': (f'=IF(OR(ISNUMBER({c("date")}),{tr(c("date"))}<>"",{tr(c("plate"))}<>"",{tr(c("cus"))}<>"",'
                   f'ISNUMBER({c("sn")}),ISNUMBER({c("rn")}),{tr(c("dst"))}<>""),1,0)'),
            'du': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),"")',
            'ym': f'=IF(AND({ok}=1,ISNUMBER({du})),IF({du}>=N(开账日),YEAR({du})*100+MONTH({du}),0),0)',
            'rno': '=ROW()',
            'plate_i': f'=IF({ok}=0,0,{idx(c("plate"), "车牌")})',
            'vt': (f'=IF({pi}=0,0,IFERROR(MATCH(INDEX(车辆类型,{pi})&"",{{"自有车","外协车","公司用车","装卸业务"}},0),0))'),
            'drv_i': f'=IF({ok}=0,0,{idx(c("driver"), "驾驶员")})',
            'cus_i': f'=IF({ok}=0,0,{idx(c("cus"), "单位")})',
            'co_i': f'=IF({ok}=0,0,{idx(c("co"), "公司简称")})',
            'route_i': route_formula(r),
            'qty': (f'=IF(ISNUMBER({c("basis")}),{c("basis")},IF({tr(c("basis"))}="发货量",IF(ISNUMBER({c("sn")}),{c("sn")},""),'
                    f'IF({tr(c("basis"))}="收货量",IF(ISNUMBER({c("rn")}),{c("rn")},""),"")))'),
            'key': f'=IF({ym}>0,{du}*10000+ROW(),"")',
            'prior': (f'=IF(OR({c("cus_i")}=0,{ym}=0,N({amt})<=0),"",SUMIFS({allc("amt")},{allc("cus_i")},{c("cus_i")},'
                      f'{allc("key")},"<"&{c("key")}))'),
            'gm': (f'=IF(OR({c("drv_i")}=0,{ym}=0),0,IF(AND({mo}>=0,{mo}<{NM}),({c("drv_i")}-1)*{NM}+{mo}+1,0))'),
        }
        for k, v in f.items():
            helper(ws, r, C[k], v, INT)
        ws.cell(r, CI(C['qty'])).number_format = W4
        auto(ws, r, C['seq'], f'=IF({ok}=0,"",ROW()-3)', INT)
        auto(ws, r, C['rb'], f'=IF(OR({q_}="",N({c("rbr")})=0),"",ROUND({q_}*{c("rbr")},2))', NUM2)
        auto(ws, r, C['got'], (f'=IF(OR({c("cus_i")}=0,{ym}=0,N({amt})<=0),"",MIN({amt},MAX(0,INDEX(单位收款,{c("cus_i")})'
                               f'-N(INDEX(单位期初应收,{c("cus_i")}))-N({c("prior")}))))'), NUM2)
        auto(ws, r, C['due'], f'=IF(OR({ym}=0,N({amt})=0),"",ROUND({amt}-N({c("got")}),2))', NUM2)
        d = c('date')
        drvm = f'INDEX(驾驶员计薪,MAX(1,{c("drv_i")}))&""'
        auto(ws, r, C['tip'], codechain(date_tips(d, du) + [
            (f'{tr(c("plate"))}=""', '没填车牌号'),
            (f'{pi}=0', '车牌号不在【基础资料】③车辆（写法要一样）'),
            (f'AND({tr(c("driver"))}<>"",{c("drv_i")}=0)', '驾驶员不在【基础资料】④驾驶员'),
            (f'{tr(c("co"))}=""', '没填公司（【基础资料】③车辆没设所属公司）'),
            (f'{c("co_i")}=0', '公司不在【基础资料】②公司'),
            (f'AND({tr(c("cus"))}<>"",{c("cus_i")}=0)', '客户不在【基础资料】⑥往来单位（名称要一字不差）'),
            (f'AND(N({amt})<>0,{tr(c("cus"))}="")', '有运费没填客户（对账单、应收出不来）'),
            (f'AND({tr(c("basis"))}<>"",NOT(ISNUMBER({c("basis")})),NOT({inlist(c("basis"), BASIS)}))',
             '运费重量要选发货量或收货量（或直接填计费吨数）'),
            (f'AND({tr(amt)}<>"",NOT(ISNUMBER({amt})))', '运费要填数字'),
            (f'AND(N({c("wage")})<>0,{tr(c("driver"))}="")', '有司机工资没写驾驶员'),
            (f'AND(NOT(ISNUMBER({amt})),ISNUMBER({c("price")}))', '注意：没算运费（运费重量没选，或选的那个重量没填）'),
            (f'NOT(ISNUMBER({amt}))', '注意：没有运费单价（这条线路的运价可以在【基础资料】⑤线路运价设一次）'),
            (f'AND({c("vt")}=1,{c("drv_i")}>0,N({c("wage")})=0,{drvm}<>"保底+超趟")', '注意：自有车没填这一趟的司机工资'),
        ], empty_if=f'{ok}=0'))
        helper(ws, r, C['err'], err_flag(c('tip')), INT)
    dv(ws, '=L_车牌', f'{C["plate"]}{R0}:{C["plate"]}{YS1}')
    dv(ws, '=L_驾驶员', f'{C["driver"]}{R0}:{C["driver"]}{YS1}')
    dv(ws, ','.join(BASIS), f'{C["basis"]}{R0}:{C["basis"]}{YS1}', msg='选发货量或收货量；要按别的吨数算就直接填数字')
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{YS1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{YS1}', msg=MSG_PARTY)
    finish(ws, C, YS_HIDDEN, YS1, last)


# ===================================================================== 司机费用
def _fy(ws):
    C = FYc
    costs = [k for k, _ in FY_COSTS]
    a, b = C[costs[0]], C[costs[-1]]
    last = table(ws, FY_COLS, C, FY_HIDDEN,
                 '司机费用明细（先预支后报销）· 司机单上的费用一张一行；没付的（指定修理厂月结等）填「其中未付金额」和「未付给谁」；'
                 '公司直接付的费用记在【资金台帐】',
                 TAB_ORANGE, 'E4',
                 {'seq': 5, 'date': 10, 'driver': 8, 'plate': 10, 'summ': 16, 'desc': 16, **{k: 8 for k in costs},
                  'total': 10, 'unpaid': 10, 'payee': 16, 'co': 9, 'note': 16, 'reimb': 11, 'tip': 40},
                 [k for k, _ in FY_COSTS] + ['total', 'unpaid', 'reimb'], FY1)
    for r in range(R0, FY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ok, du, ym = c('ok'), c('du'), c('ym')
        for k in FY_INPUT:
            if k not in FY_CALC:
                inp(ws, r, C[k], fmt=NUM2 if k in costs or k == 'unpaid' else None)
        ws.cell(r, CI(C['date'])).number_format = DATE
        di, pi = c('drv_i'), c('plate_i')
        lst = f'IF(NOT(ISNUMBER({du})),0,_xlfn.MAXIFS({ys("rno")},{ys("drv_i")},{di},{ys("du")},"<="&{du}))'
        calc_cell(ws, r, C['plate'], (f'=IF({di}=0,"",IF({lst}>0,INDEX({q(YS)}${YSc["plate"]}$1:${YSc["plate"]}${YS1},{lst})&"",'
                                      f'INDEX(驾驶员车辆,{di})&""))'))
        calc_cell(ws, r, C['co'], f'=IF({pi}=0,"",INDEX(车辆公司,{pi})&"")')
        ws.cell(r, CI(C['plate'])).number_format = '@'
        tot = c('total')
        auto(ws, r, C['seq'], f'=IF({ok}=0,"",ROW()-3)', INT)
        auto(ws, r, C['total'], f'=IF(COUNT({a}{r}:{b}{r})=0,"",SUM({a}{r}:{b}{r}))', NUM2)
        auto(ws, r, C['reimb'], f'=IF({ok}=0,"",N({tot})-N({c("unpaid")}))', NUM2)
        f = {
            'ok': (f'=IF(OR(ISNUMBER({c("date")}),{tr(c("date"))}<>"",{tr(c("driver"))}<>"",COUNT({a}{r}:{b}{r})>0,'
                   f'ISNUMBER({c("unpaid")}),{tr(c("payee"))}<>""),1,0)'),
            'du': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),"")',
            'ym': f'=IF(AND({ok}=1,ISNUMBER({du})),IF({du}>=N(开账日),YEAR({du})*100+MONTH({du}),0),0)',
            'rno': '=ROW()',
            'drv_i': f'=IF({ok}=0,0,{idx(c("driver"), "驾驶员")})',
            'plate_i': f'=IF({ok}=0,0,{idx(c("plate"), "车牌")})',
            'co_i': f'=IF({ok}=0,0,{idx(c("co"), "公司简称")})',
            'payee_i': f'=IF({ok}=0,0,{idx(c("payee"), "单位")})',
        }
        for k, v in f.items():
            helper(ws, r, C[k], v, INT)
        auto(ws, r, C['tip'], codechain(date_tips(c('date'), du) + [
            (f'AND({tr(c("driver"))}<>"",{di}=0)', '驾驶员不在【基础资料】④驾驶员'),
            (f'AND({tr(c("driver"))}="",N({c("reimb")})<>0)',
             '没写驾驶员：司机垫付的要写是谁；公司直接付的记在【资金台帐】（全部没付的把金额填在「其中未付金额」）'),
            (f'AND({tr(c("plate"))}<>"",{pi}=0)', '车牌号不在【基础资料】③车辆'),
            (f'AND(N({c("unpaid")})<>0,{tr(c("payee"))}="")', '有未付金额，要填未付给谁'),
            (f'AND({tr(c("payee"))}<>"",{c("payee_i")}=0)', '未付给谁不在【基础资料】⑥往来单位（先加上）'),
            (f'ABS(N({c("unpaid")}))>ABS(N({tot}))+0.005', '未付金额不能比费用合计大'),
            (f'AND({tr(c("co"))}<>"",{c("co_i")}=0)', '公司不在【基础资料】②公司'),
            (f'COUNT({a}{r}:{b}{r})=0', '注意：没有金额'),
            (f'{tr(c("plate"))}=""', '注意：没填车牌号（算不到单车利润里）'),
        ], empty_if=f'{ok}=0'))
        helper(ws, r, C['err'], err_flag(c('tip')), INT)
    dv(ws, '=L_驾驶员', f'{C["driver"]}{R0}:{C["driver"]}{FY1}')
    dv(ws, '=L_车牌', f'{C["plate"]}{R0}:{C["plate"]}{FY1}')
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{FY1}')
    dv(ws, '=L_供应商', f'{C["payee"]}{R0}:{C["payee"]}{FY1}', msg=MSG_PARTY)
    finish(ws, C, FY_HIDDEN, FY1, last)


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = table(ws, ZJ_COLS, C, ZJ_HIDDEN,
                 '资金台帐· 所有账户混在一起登记，结余是这个账户记到这一行的余额；收支类别会按后面填的客户／供应商／'
                 '司机自动带（淡绿，可以改）',
                 TAB_BLUE, 'D4',
                 {'seq': 5, 'date': 10, 'summ': 22, 'acct': 13, 'inc': 11, 'exp': 11, 'bal': 12, 'cat': 11, 'cus': 20, 'sup': 16,
                  'drv': 8, 'plate': 10, 'co': 9, 'opp': 13, 'note': 18, 'tip': 40},
                 ['inc', 'exp'], ZJ1)
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        top = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        ok, du, ym = c('ok'), c('du'), c('ym')
        for k in ZJ_INPUT:
            if k not in ZJ_CALC:
                inp(ws, r, C[k], fmt=NUM2 if k in ('inc', 'exp') else None)
        ws.cell(r, CI(C['date'])).number_format = DATE
        ws.cell(r, CI(C['plate'])).number_format = '@'
        calc_cell(ws, r, C['cat'], (f'=IF({ok}=0,"",IF({tr(c("cus"))}<>"",IF(N({c("inc")})>0,"收运费","支付回扣"),'
                                    f'IF({tr(c("sup"))}<>"","付欠款",IF({tr(c("drv"))}<>"",IF(N({c("exp")})>0,"司机预支","司机还款"),'
                                    f'IF({tr(c("opp"))}<>"","内部转账","")))))'))
        pi, ai = c('plate_i'), c('acct_i')
        calc_cell(ws, r, C['co'], (f'=IF({pi}>0,INDEX(车辆公司,{pi})&"",IF({ai}>0,INDEX(账户公司,{ai})&"",""))'))
        typ = c('typ')
        types = ','.join('"' + t + '"' for t in TYPES)
        f = {
            'ok': (f'=IF(OR(ISNUMBER({c("date")}),{tr(c("date"))}<>"",{tr(c("acct"))}<>"",ISNUMBER({c("inc")}),'
                   f'ISNUMBER({c("exp")}),{tr(c("summ"))}<>""),1,0)'),
            'du': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),"")',
            'ym': f'=IF(AND({ok}=1,ISNUMBER({du})),IF({du}>=N(开账日),YEAR({du})*100+MONTH({du}),0),0)',
            'rno': '=ROW()',
            'acct_i': f'=IF({ok}=0,0,{idx(c("acct"), "账户")})',
            'opp_i': f'=IF({ok}=0,0,{idx(c("opp"), "账户")})',
            'cat_i': f'=IF({ok}=0,0,{idx(c("cat"), "类别")})',
            'typ': f'=IF({c("cat_i")}=0,0,IFERROR(MATCH(INDEX(类别类型,{c("cat_i")})&"",{{{types}}},0),0))',
            'pl': (f'=IF({typ}={T_EXP},IFERROR(MATCH(INDEX(类别利润表,{c("cat_i")})&"",利润表项目,0),{len(PL)}),'
                   f'IF({typ}={T_INC},IFERROR(MATCH(INDEX(类别利润表,{c("cat_i")})&"",利润表项目,0),2),0))'),
            'cus_i': f'=IF({ok}=0,0,{idx(c("cus"), "单位")})',
            'sup_i': f'=IF({ok}=0,0,{idx(c("sup"), "单位")})',
            'drv_i': f'=IF({ok}=0,0,{idx(c("drv"), "驾驶员")})',
            'plate_i': f'=IF({ok}=0,0,{idx(c("plate"), "车牌")})',
            'co_i': f'=IF({ok}=0,0,{idx(c("co"), "公司简称")})',
            'net': f'=IF({ok}=0,0,N({c("inc")})-N({c("exp")}))',
            'wg': f'=IF({tr(c("cat"))}="发工资",1,0)',
        }
        for k, v in f.items():
            helper(ws, r, C[k], v, INT)
        auto(ws, r, C['seq'], f'=IF({ok}=0,"",ROW()-3)', INT)
        auto(ws, r, C['bal'], (f'=IF(OR({ai}=0,{ym}=0),"",N(INDEX(账户期初,{ai}))+SUMIFS({top("net")},{top("acct_i")},{ai},'
                               f'{top("ym")},">0")-SUMIFS({top("net")},{top("opp_i")},{ai},{top("ym")},">0"))'), NUM2)
        di = c('drv_i')
        auto(ws, r, C['tip'], codechain(date_tips(c('date'), du) + [
            (f'{tr(c("acct"))}=""', '没填账户'),
            (f'{ai}=0', '账户不在【基础资料】⑦资金账户'),
            (f'OR(AND({tr(c("inc"))}<>"",NOT(ISNUMBER({c("inc")}))),AND({tr(c("exp"))}<>"",NOT(ISNUMBER({c("exp")}))))',
             '金额要填数字'),
            (f'AND(ISNUMBER({c("inc")}),ISNUMBER({c("exp")}))', '收入、支出只填一个'),
            (f'AND(NOT(ISNUMBER({c("inc")})),NOT(ISNUMBER({c("exp")})))', '没有金额'),
            (f'{tr(c("cat"))}=""', '没选收支类别（这一行算「待查」）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】⑧收支类别'),
            (f'{typ}=0', '这个收支类别的类型不对（【基础资料】⑧收支类别）'),
            (f'AND(OR({typ}={T_RCV},{typ}={T_RB}),{tr(c("cus"))}="")', '收运费、支付回扣要填客户'),
            (f'AND({tr(c("cus"))}<>"",{c("cus_i")}=0)', '客户不在【基础资料】⑥往来单位（名称要一字不差）'),
            (f'AND({typ}={T_PAY},{tr(c("sup"))}="")', '付欠款要填付给谁（供应商／收款单位）'),
            (f'AND({typ}={T_WL},{tr(c("cus"))}<>"")', '往来、备用金拨入的单位填在「供应商／收款单位」那一栏'),
            (f'AND({tr(c("sup"))}<>"",{c("sup_i")}=0)', '供应商／收款单位不在【基础资料】⑥往来单位'),
            (f'AND({typ}={T_DRV},{tr(c("drv"))}="")', '司机预支、发工资、司机还款要填司机'),
            (f'AND({tr(c("drv"))}<>"",{di}=0)', '司机不在【基础资料】④驾驶员'),
            (f'AND({typ}={T_TR},OR({c("opp_i")}=0,{c("opp_i")}={ai}))', '内部转账要选对方账户（不能跟账户一样）'),
            (f'AND({typ}<>{T_TR},{tr(c("opp"))}<>"")', '只有内部转账才填对方账户'),
            (f'AND({tr(c("plate"))}<>"",{pi}=0)', '车牌号不在【基础资料】③车辆'),
            (f'AND({tr(c("co"))}<>"",{c("co_i")}=0)', '公司不在【基础资料】②公司'),
            (f'AND({typ}={T_DRV},N({c("exp")})>0,{di}>0,{c("rno")}=N(INDEX(驾驶员末次预支,MAX(1,{di}))),'
             f'INDEX(驾驶员预警,MAX(1,{di}))="超过额度")', '注意：这个司机的欠款已经超过额度（看【基础资料】④驾驶员）'),
            (f'AND({typ}={T_DRV},N({c("exp")})>0,{di}>0,{c("rno")}=N(INDEX(驾驶员末次预支,MAX(1,{di}))),'
             f'INDEX(驾驶员预警,MAX(1,{di}))="接近额度")', '注意：这个司机的欠款接近额度（看【基础资料】④驾驶员）'),
            (f'AND({typ}={T_EXP},{tr(c("plate"))}="",{c("pl")}>={PL.index("燃油费") + 1},{c("pl")}<={PL.index("外协车运费") + 1})',
             '（没填车牌：算公共的车辆费用，不分到车）'),
        ], empty_if=f'{ok}=0'))
        helper(ws, r, C['err'], err_flag(c('tip')), INT)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}')
    dv(ws, '=L_驾驶员', f'{C["drv"]}{R0}:{C["drv"]}{ZJ1}')
    dv(ws, '=L_车牌', f'{C["plate"]}{R0}:{C["plate"]}{ZJ1}')
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{ZJ1}')
    dv(ws, '=L_账户', f'{C["opp"]}{R0}:{C["opp"]}{ZJ1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{ZJ1}', msg=MSG_PARTY)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{ZJ1}', msg=MSG_PARTY)
    zj_balance(ws)
    finish(ws, C, ZJ_HIDDEN, ZJ1, last)


N_ZH_ = ZH1 - ZH0 + 1


def zj_balance(ws):
    """第 2 行：D2 是看得见的账户（筛选后），G2 是它的结余。AH 每一行看不看得见（SUBTOTAL 103，筛掉、隐藏的行是 0）；
    AI～AL 一个账户一行（看得见的行、全部的行、算不算、结余），AM 截止到第几行：只按账户筛选（这个账户的行都看得见）算到最后，
    还筛了别的（日期等，有账户的行被筛掉）算到最后一个看得见的行。没有筛选＝全部账户的余额。"""
    C, A_ = ZJc, ZJ_ACC
    rz = lambda k: f'${C[k]}${R0}:${C[k]}${ZJ1}'
    for r in range(R0, ZJ1 + 1):
        helper(ws, r, C['vis'], f'=SUBTOTAL(103,{C["ok"]}{r})', INT)
    for k, lab in (('nvis', '账户：看得见的行'), ('nall', '账户：全部的行'), ('sel', '算这个账户'), ('bal', '结余（到截止那一行）'),
                   ('misc', '截止')):
        head(ws, 3, A_[k], lab, helper=True)
        ws.column_dimensions[A_[k]].width = 8
        ws.column_dimensions[A_[k]].hidden = True
    M = lambda key: f'${A_["misc"]}${ZJ_MISC[key]}'
    rng_ = lambda k: f'${A_[k]}${R0}:${A_[k]}${R0 + N_ZH_ - 1}'
    helper(ws, ZJ_MISC['lastvis'], A_['misc'], f'=_xlfn.MAXIFS({rz("rno")},{rz("vis")},1,{rz("ok")},1)', INT)
    helper(ws, ZJ_MISC['nofilter'], A_['misc'], f'=IF(COUNTIFS({rz("vis")},1,{rz("ok")},1)=COUNTIF({rz("ok")},1),1,0)', INT)
    helper(ws, ZJ_MISC['mixed'], A_['misc'], f'=IF(SUMPRODUCT(({rng_("nvis")}>0)*({rng_("nvis")}<{rng_("nall")}))>0,1,0)', INT)
    helper(ws, ZJ_MISC['cut'], A_['misc'], f'=IF(OR({M("nofilter")}=1,{M("mixed")}=0),{ZJ1 + 1},{M("lastvis")})', INT)
    upto = f'{rz("ym")},">0",{rz("rno")},"<="&{M("cut")}'
    for k in range(1, N_ZH_ + 1):
        r = R0 + k - 1
        g = lambda key: f'{A_[key]}{r}'
        blank = f'INDEX(账户,{k})&""=""'
        helper(ws, r, A_['nvis'], f'=IF({blank},0,COUNTIFS({rz("acct_i")},{k},{rz("vis")},1))', INT)
        helper(ws, r, A_['nall'], f'=IF({blank},0,COUNTIF({rz("acct_i")},{k}))', INT)
        helper(ws, r, A_['sel'], f'=IF({blank},0,IF({M("nofilter")}=1,1,IF({g("nvis")}>0,1,0)))', INT)
        helper(ws, r, A_['bal'], (f'=IF({g("sel")}=0,0,N(INDEX(账户期初,{k}))+SUMIFS({rz("net")},{rz("acct_i")},{k},{upto})'
                                  f'-SUMIFS({rz("net")},{rz("opp_i")},{k},{upto}))'), NUM2)
    n_sel = f'COUNTIF({rng_("sel")},1)'
    c = ws[f'{C["acct"]}2']
    c.value = (f'=IF({M("nofilter")}=1,"全部账户",IF({n_sel}=0,"",IF({n_sel}=1,INDEX(账户,MATCH(1,{rng_("sel")},0))&"",'
               f'{n_sel}&"个账户")))')
    c.font = F_SUB
    total(ws, 2, C['bal'], f'=IF({n_sel}=0,"",SUM({rng_("bal")}))', NUM2)


# ===================================================================== 工资子表
def _gz(ws):
    C = GZc
    last = table(ws, GZ_COLS, C, GZ_HIDDEN,
                 '工资子表 · 哪个司机哪个月按「保底工资＋超出趟数补贴」算，或者要加减（奖励、扣款），就填一行（一个司机一个月一行）；'
                 '没填的月份按【基础资料】④驾驶员的计薪方式（默认按趟：运费明细每一趟的司机工资加起来）',
                 TAB_GREEN, 'D4',
                 {'seq': 5, 'month': 11, 'drv': 9, 'method': 10, 'base': 10, 'quota': 9, 'extra': 9, 'adj': 11, 'adjnote': 18,
                  'n': 7, 'amt': 11, 'tripw': 11, 'wage': 11, 'tax': 9, 'netw': 11, 'tip': 40},
                 ['adj', 'wage', 'tax', 'netw'], GZ1)
    gridc = lambda k: f"{q(GJ)}${GJc[k]}${GJ0}:${GJc[k]}${GJ1}"
    for r in range(R0, GZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ok = c('ok')
        for k in GZ_INPUT:
            if k not in GZ_CALC:
                inp(ws, r, C[k], fmt=NUM2 if k == 'adj' else None)
        ws.cell(r, CI(C['month'])).number_format = 'yyyy"年"m"月"'
        di = c('drv_i')
        calc_cell(ws, r, C['method'], f'=IF({di}=0,"",IF(INDEX(驾驶员计薪,{di})&""="","按趟",INDEX(驾驶员计薪,{di})&""))')
        for k, nmx in (('base', '驾驶员保底'), ('quota', '驾驶员保底趟数'), ('extra', '驾驶员超趟补贴')):
            calc_cell(ws, r, C[k], f'=IF({di}=0,"",IF(ISNUMBER(INDEX({nmx},{di})),INDEX({nmx},{di}),""))',
                      INT if k == 'quota' else NUM2)
        mu, mk = c('mu'), c('mk')
        mo = f'(YEAR({mu})-YEAR(开账日))*12+MONTH({mu})-MONTH(开账日)'
        prev = f'COUNTIF(${C["gk"]}${R0}:{C["gk"]}{r - 1},{c("gk")})' if r > R0 else '0'
        f = {
            'ok': f'=IF(OR(ISNUMBER({c("month")}),{tr(c("month"))}<>"",{tr(c("drv"))}<>""),1,0)',
            'mu': f'=IF(ISNUMBER({c("month")}),DATE(YEAR({c("month")}),MONTH({c("month")}),1),"")',
            'mk': f'=IF(ISNUMBER({mu}),YEAR({mu})*100+MONTH({mu}),0)',
            'drv_i': f'=IF({ok}=0,0,{idx(c("drv"), "驾驶员")})',
            'gk': f'=IF(AND({di}>0,{mk}>0),{di}*1000000+{mk},"")',
            'first': f'=IF({c("gk")}="",0,IF({prev}=0,1,0))',
            'gm': f'=IF({c("first")}=0,0,IF(AND({mo}>=0,{mo}<{NM}),({di}-1)*{NM}+{mo}+1,0))',
        }
        for k, v in f.items():
            helper(ws, r, C[k], v, INT)
        gm = c('gm')
        auto(ws, r, C['seq'], f'=IF({ok}=0,"",ROW()-3)', INT)
        for k in ('n', 'amt', 'tripw', 'wage', 'tax', 'netw'):
            auto(ws, r, C[k], f'=IF({gm}=0,"",INDEX({gridc(k)},{gm}))', INT if k == 'n' else NUM2)
        auto(ws, r, C['tip'], codechain([
            (f'AND({tr(c("month"))}<>"",NOT(ISNUMBER({c("month")})))', '月份要填日期（那个月任何一天都可以）'),
            (f'NOT(ISNUMBER({c("month")}))', '没填月份'),
            (f'{tr(c("drv"))}=""', '没填驾驶员'),
            (f'{di}=0', '驾驶员不在【基础资料】④驾驶员'),
            (f'{c("first")}=0', '同一个司机同一个月上面已经有一行（只认上面那一行）'),
            (f'{gm}=0', '（月份在开账以前或开账 60 个月以后，不算）'),
            (f'AND({tr(c("method"))}<>"",NOT({inlist(c("method"), METHODS)}))', '计薪方式要选按趟或保底+超趟'),
            (f'AND({tr(c("method"))}="保底+超趟",NOT(ISNUMBER({c("base")})))', '按保底+超趟算要填保底工资'),
            (f'AND({tr(c("method"))}="保底+超趟",N({c("extra")})=0)', '注意：没填超出每趟补贴（超出的趟数不加钱）'),
        ], empty_if=f'{ok}=0'))
        helper(ws, r, C['err'], err_flag(c('tip')), INT)
    dv(ws, '=L_驾驶员', f'{C["drv"]}{R0}:{C["drv"]}{GZ1}')
    dv(ws, ','.join(METHODS), f'{C["method"]}{R0}:{C["method"]}{GZ1}')
    finish(ws, C, GZ_HIDDEN, GZ1, last)


# ===================================================================== 工资计算（隐藏）
def _gj(ws):
    C = GJc
    ws['A1'] = '工资计算（自动，别改）：每个驾驶员 × 开账起 60 个月一行；工资子表有那个月的就按工资子表，没有就按【基础资料】④驾驶员'
    ws['A1'].font = F_HELPER
    for k, h in GJ_COLS:
        head(ws, 3, C[k], h, helper=True)
    tax = f'ROUND(MAX(0,MAX(({{w}}-N(个税起征点))*{{0.03,0.1,0.2,0.25,0.3,0.35,0.45}}-{{0,210,1410,2660,4410,7160,15160}})),2)'
    nd = DR1 - DR0 + 1
    for i in range(1, nd + 1):
        for j in range(NM):
            r = GJ0 + (i - 1) * NM + j
            c = lambda k: f'{C[k]}{r}'
            name, sub, n = c('name'), c('sub'), c('n')
            pick = lambda k, nmx: f'IF({sub}>0,N(INDEX({gz(k)},{sub})),N(INDEX({nmx},{i})))'
            mth = c('method')
            w = c('wage')
            f = {
                'drv_i': i, 'm': j,
                'mu': f'=DATE(YEAR(开账日),MONTH(开账日)+{j},1)',
                'mk': f'=YEAR({c("mu")})*100+MONTH({c("mu")})',
                'name': f'=INDEX(驾驶员,{i})&""',
                'sub': f'=IF({name}="",0,IFERROR(MATCH({i}*1000000+{c("mk")},工资子表键,0),0))',
                'n': f'=IF({name}="",0,COUNTIFS({ys("drv_i")},{i},{ys("ym")},{c("mk")}))',
                'tripw': f'=IF({n}=0,0,SUMIFS({ys("wage")},{ys("drv_i")},{i},{ys("ym")},{c("mk")}))',
                'amt': f'=IF({n}=0,0,SUMIFS({ys("amt")},{ys("drv_i")},{i},{ys("ym")},{c("mk")}))',
                'method': (f'=IF({name}="","",IF({sub}>0,INDEX({gz("method")},{sub})&"",'
                           f'IF(INDEX(驾驶员计薪,{i})&""="","按趟",INDEX(驾驶员计薪,{i})&"")))'),
                'base': '=' + pick('base', '驾驶员保底'),
                'quota': '=' + pick('quota', '驾驶员保底趟数'),
                'extra': '=' + pick('extra', '驾驶员超趟补贴'),
                'adj': f'=IF({sub}>0,N(INDEX({gz("adj")},{sub})),0)',
                'wage': (f'=IF({name}="",0,IF({mth}="保底+超趟",IF(OR({n}>0,{sub}>0),{c("base")}+MAX(0,{n}-{c("quota")})*{c("extra")},0),'
                         f'{c("tripw")})+{c("adj")})'),
                'tax': f'=IF({w}<=N(个税起征点),0,{tax.replace("{w}", w)})',
                'netw': f'={w}-{c("tax")}',
                'share': f'=IF({n}=0,0,IF({mth}="保底+超趟",{w}/{n},{c("adj")}/{n}))',
                'nodrv': f'=IF({n}=0,{w},0)',
            }
            for k, v in f.items():
                cell = ws.cell(r, CI(C[k]), v)
                cell.number_format = DATE if k == 'mu' else ('0' if k in ('drv_i', 'm', 'mk', 'sub', 'n') else '0.00')


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    last = LBc['tip']
    title(ws, '基础资料（设置、公司、车辆、驾驶员、线路运价、往来单位、资金账户、收支类别都在这里设，各表自动带）', last)
    note(ws, '淡黄格手填、灰格自动。②公司：运费结算单的承运方用全称。③车辆：车牌号写法要跟运费明细一样；类型：自有车（算司机工资、单车利润）、'
             '外协车、公司用车（皮卡等）、装卸业务（不是车，例如电梯装卸搬运）。④驾驶员：计薪方式默认按趟（运费明细每一趟的工资）；'
             '按保底的填保底工资、保底含几趟、超出每趟补贴（个别月份不一样的在【工资子表】填）；欠款额度：司机欠公司（预支－报销－工资）'
             '超过额度显示红色「超过额度」，到几成显示「接近额度」（①设置）。⑤线路运价：运费明细的终点（起点）含关键词就用这一行的运价、'
             '运费重量、回扣单价、司机工资；客户空着＝所有客户；越下面的越优先（特定客户写在下面）；改价写一行新的、填起用日期。'
             '⑥往来单位：客户、修理厂等供应商、老板等其他；名称要跟各表写的一字不差。⑦资金账户：个人代付＝老板或别人自己付的（负数＝公司欠他）。'
             '⑧收支类别：类型决定资金台帐这一行怎么记，费用、其他收入要选利润表项目。',
         last, height=80)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 30, 'B': 18, 'C': 2})
    for c, t in [('A', '①设置'), (GSc['name'], '②公司'), (CLc['plate'], '③车辆'), (DRc['name'], '④驾驶员（欠款预警）'),
                 (XLc['name'], '⑤线路运价（运费明细按终点、起点、客户认）'), (DWc['name'], '⑥往来单位（客户、供应商、其他）'),
                 (ZHc['name'], '⑦资金账户'), (LBc['name'], '⑧收支类别')]:
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        v = COMPANY if k == 'name' else SETTINGS.get(k)
        c = inp(ws, row, 'B', v)
        if k == 'open':
            c.number_format = DATE
        if k in ('cit', 'warn'):
            c.number_format = '0%'
        if k == 'limit':
            c.number_format = NUM2
        ws.row_dimensions[row].height = 30
    plain(ws, 12, 'A', '最后一趟的日期', wrap=True)
    auto(ws, 12, 'B', f'=IF(MAX({ys("du")})=0,"",MAX({ys("du")}))', DATE)
    plain(ws, 13, 'A', '最后记录的日期（三张表）', wrap=True)
    auto(ws, 13, 'B', f'=IF(MAX({ys("du")},{fy("du")},{zj("du")})=0,"",MAX({ys("du")},{fy("du")},{zj("du")}))', DATE)
    auto(ws, 15, 'A', codechain([(f'NOT(ISNUMBER(B{SET["open"]}))', '①开账日期要填（工资、余额都从开账日算）')]))
    tip_rules(ws, 'A', 15, 15)
    # hidden list: 利润表项目
    for i, t in enumerate(PL):
        helper(ws, J0 + i, JHc['pl_list'], t)
    helper(ws, 4, JHc['pl_list'], '利润表项目')
    ws.column_dimensions[JHc['pl_list']].hidden = True
    ws.column_dimensions[JHc['misc']].hidden = True
    _jc_companies(ws)
    _jc_vehicles(ws)
    _jc_drivers(ws)
    _jc_routes(ws)
    _jc_parties(ws)
    party_lists(ws)
    _jc_accounts(ws)
    _jc_categories(ws)


def _dup(colref, r0, r1, a):
    return f'COUNTIF(${colref}${r0}:${colref}${r1},{tr(a)})>1'


def _jc_companies(ws):
    C = GSc
    heads(ws, 4, C['name'], ['公司简称（各表选这个）', '公司全称（结算单的承运方）', '备注', '提示'], height=40)
    widths(ws, {C['name']: 11, C['full']: 26, C['note']: 22, C['tip']: 22})
    for i in range(GS0, GS1 + 1):
        pre = COMPANIES[i - GS0] if i - GS0 < len(COMPANIES) else (None,) * 3
        for k, v in zip(['name', 'full', 'note'], pre):
            inp(ws, i, C[k], v)
        a = f'{C["name"]}{i}'
        auto(ws, i, C['tip'], codechain([(_dup(C['name'], GS0, GS1, a), '公司简称重复（只认第一个）'),
                                         (f'{tr(C["full"] + str(i))}=""', '注意：没填全称（结算单承运方会用简称）')],
                                        empty_if=f'{tr(a)}=""'))
    tip_rules(ws, C['tip'], GS0, GS1)


def _jc_vehicles(ws):
    C = CLc
    heads(ws, 4, C['plate'], ['车牌号（写法跟运费明细一样）', '所属公司', '类型', '车型', '默认司机', '投保公司', '保险到期日', '年审到期日',
                              '备注', '提示'], height=40)
    widths(ws, {C['plate']: 12, C['co']: 9, C['type']: 8, C['model']: 6, C['driver']: 8, C['ins']: 10, C['insdue']: 10,
                C['insp']: 10, C['note']: 22, C['tip']: 22})
    for i in range(CL0, CL1 + 1):
        pre = VEHICLES[i - CL0] if i - CL0 < len(VEHICLES) else (None,) * 9
        for k, v in zip(['plate', 'co', 'type', 'model', 'driver', 'ins', 'insdue', 'insp', 'note'], pre):
            c = inp(ws, i, C[k], v)
            if k == 'plate':
                c.number_format = '@'
            if k in ('insdue', 'insp'):
                c.number_format = DATE
        a = f'{C["plate"]}{i}'
        g = lambda k: f'{C[k]}{i}'
        auto(ws, i, C['tip'], codechain([
            (_dup(C['plate'], CL0, CL1, a), '车牌号重复（只认第一个）'),
            (f'{tr(g("co"))}=""', '没填所属公司'),
            (f'ISNA(MATCH({tr(g("co"))},公司简称,0))', '所属公司不在②公司'),
            (f'NOT({inlist(g("type"), CL_TYPES)})', '类型要选自有车、外协车、公司用车或装卸业务'),
            (f'AND({tr(g("driver"))}<>"",ISNA(MATCH({tr(g("driver"))},驾驶员,0)))', '注意：默认司机不在④驾驶员'),
            (f'AND(ISNUMBER({g("insdue")}),{g("insdue")}-TODAY()<=30)', '注意：保险 30 天内到期'),
            (f'AND(ISNUMBER({g("insp")}),{g("insp")}-TODAY()<=30)', '注意：年审 30 天内到期'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, '=L_公司', f'{C["co"]}{CL0}:{C["co"]}{CL1}')
    dv(ws, ','.join(CL_TYPES), f'{C["type"]}{CL0}:{C["type"]}{CL1}', warn=False)
    dv(ws, '=L_驾驶员', f'{C["driver"]}{CL0}:{C["driver"]}{CL1}')
    tip_rules(ws, C['tip'], CL0, CL1)


def _jc_drivers(ws):
    C = DRc
    hdr = {'name': '姓名', 'phone': '手机号码', 'plate': '默认车辆', 'method': '计薪方式', 'base': '保底工资（月）', 'quota': '保底含几趟',
           'extra': '超出每趟补贴', 'open': '期初欠款（开账时司机欠公司，正数）', 'limit': '欠款额度（空＝用①设置的）',
           'state': '状态', 'note': '备注', 'owe': '现在欠公司（预支－报销－工资）', 'warn': '预警', 'tip': '提示',
           'adv': '预支合计', 'reimb': '报销合计', 'netw': '实发工资合计', 'lim': '额度', 'last': '最后一次预支的行', 'err': '错'}
    for k in DR_VIS + DR_HID:
        head(ws, 4, C[k], hdr[k], helper=k in DR_HID)
    ws.row_dimensions[4].height = 54
    widths(ws, {C['name']: 9, C['phone']: 12, C['plate']: 10, C['method']: 9, C['base']: 9, C['quota']: 6, C['extra']: 8,
                C['open']: 11, C['limit']: 10, C['state']: 6, C['note']: 18, C['owe']: 12, C['warn']: 9, C['tip']: 22})
    for i in range(DR0, DR1 + 1):
        k_ = i - DR0 + 1
        pre = DRIVERS[i - DR0] if i - DR0 < len(DRIVERS) else (None,) * 11
        for k, v in zip(['name', 'phone', 'plate', 'method', 'base', 'quota', 'extra', 'open', 'limit', 'state', 'note'], pre):
            c = inp(ws, i, C[k], v)
            if k in ('base', 'extra', 'open', 'limit'):
                c.number_format = NUM2
            if k in ('phone', 'plate'):
                c.number_format = '@'
        g = lambda k: f'{C[k]}{i}'
        nmx = tr(g('name'))
        helper(ws, i, C['adv'], f'=IF({nmx}="",0,-SUMIFS({zj("net")},{zj("drv_i")},{k_},{zj("typ")},{T_DRV},{zj("ym")},">0"))', NUM2)
        helper(ws, i, C['reimb'], f'=IF({nmx}="",0,SUMIFS({fy("reimb")},{fy("drv_i")},{k_},{fy("ym")},">0"))', NUM2)
        helper(ws, i, C['netw'], f'=IF({nmx}="",0,SUMIFS({gj("netw")},{gj("drv_i")},{k_}))', NUM2)
        helper(ws, i, C['lim'], f'=IF(ISNUMBER({g("limit")}),{g("limit")},IF(ISNUMBER(默认额度),默认额度,""))', NUM2)
        helper(ws, i, C['last'], (f'=IF({nmx}="",0,_xlfn.MAXIFS({zj("rno")},{zj("drv_i")},{k_},{zj("typ")},{T_DRV},'
                                  f'{zj("exp")},">0",{zj("ym")},">0"))'), INT)
        auto(ws, i, C['owe'], f'=IF({nmx}="","",N({g("open")})+{g("adv")}-{g("reimb")}-{g("netw")})', NUM2)
        lim = g('lim')
        auto(ws, i, C['warn'], (f'=IF(OR({nmx}="",NOT(ISNUMBER({lim}))),"",IF({g("owe")}>{lim},"超过额度",'
                                f'IF(AND(N(预警比例)>0,{g("owe")}>={lim}*N(预警比例)),"接近额度","")))'))
        auto(ws, i, C['tip'], codechain([
            (_dup(C['name'], DR0, DR1, g('name')), '姓名重复（只认第一个）'),
            (f'AND({tr(g("method"))}<>"",NOT({inlist(g("method"), METHODS)}))', '计薪方式要选按趟或保底+超趟'),
            (f'AND({tr(g("method"))}="保底+超趟",NOT(ISNUMBER({g("base")})))', '按保底+超趟算要填保底工资'),
            (f'AND({tr(g("plate"))}<>"",ISNA(MATCH({tr(g("plate"))},车牌,0)))', '注意：默认车辆不在③车辆'),
            (f'AND({tr(g("state"))}<>"",NOT({inlist(g("state"), DR_STATES)}))', '状态要选在职或离职'),
        ], empty_if=f'{nmx}=""'))
        helper(ws, i, C['err'], err_flag(g('tip')), INT)
    w = f'{C["warn"]}{DR0}:{C["warn"]}{DR1}'
    cf_bad(ws, w, f'${C["warn"]}{DR0}="超过额度"')
    cf_remind(ws, w, f'${C["warn"]}{DR0}="接近额度"')
    dv(ws, '=L_车牌', f'{C["plate"]}{DR0}:{C["plate"]}{DR1}')
    dv(ws, ','.join(METHODS), f'{C["method"]}{DR0}:{C["method"]}{DR1}', warn=False)
    dv(ws, ','.join(DR_STATES), f'{C["state"]}{DR0}:{C["state"]}{DR1}', warn=False)
    tip_rules(ws, C['tip'], DR0, DR1)


def _jc_routes(ws):
    C = XLc
    hdr = {'name': '线路名称（自己看的）', 'cus': '客户（空＝所有客户）', 'src': '起点含（空＝不管起点）', 'dst': '终点含',
           'price': '运价（元/吨）', 'basis': '运费重量', 'rbr': '回扣（元/吨）', 'wage': '司机工资（每趟）',
           'start': '起用日期（空＝一直用）', 'note': '备注', 'tip': '提示', 'ok': '有效', 'start_u': '起用', 'cus_t': '客户',
           'k': '序', 'err': '错'}
    for k in XL_VIS + XL_HID:
        head(ws, 4, C[k], hdr[k], helper=k in XL_HID)
    widths(ws, {C['name']: 11, C['cus']: 20, C['src']: 10, C['dst']: 10, C['price']: 8, C['basis']: 8, C['rbr']: 7, C['wage']: 8,
                C['start']: 10, C['note']: 26, C['tip']: 22})
    for i in range(XL0, XL1 + 1):
        pre = ROUTES[i - XL0] if i - XL0 < len(ROUTES) else (None,) * 10
        for k, v in zip(['name', 'cus', 'src', 'dst', 'price', 'basis', 'rbr', 'wage', 'start', 'note'], pre):
            c = inp(ws, i, C[k], v)
            if k == 'start':
                c.number_format = DATE
        g = lambda k: f'{C[k]}{i}'
        helper(ws, i, C['ok'], (f'=IF(OR({tr(g("name"))}<>"",{tr(g("cus"))}<>"",{tr(g("src"))}<>"",{tr(g("dst"))}<>"",'
                                f'ISNUMBER({g("price")})),1,0)'), INT)
        helper(ws, i, C['start_u'], f'=IF(ISNUMBER({g("start")}),INT({g("start")}),0)', INT)
        helper(ws, i, C['cus_t'], '=' + tr(g('cus')))
        helper(ws, i, C['k'], i - XL0 + 1, INT)
        auto(ws, i, C['tip'], codechain([
            (f'AND({tr(g("price"))}<>"",NOT(ISNUMBER({g("price")})))', '运价要填数字'),
            (f'AND({tr(g("basis"))}<>"",NOT({inlist(g("basis"), BASIS)}))', '运费重量要选发货量或收货量'),
            (f'AND({tr(g("start"))}<>"",NOT(ISNUMBER({g("start")})))', '起用日期要填日期'),
            (f'AND({tr(g("cus"))}<>"",ISNA(MATCH({esc(tr(g("cus")))},单位,0)))', '注意：客户不在⑥往来单位（名称要跟运费明细一样）'),
            (f'AND({tr(g("cus"))}="",{tr(g("src"))}="",{tr(g("dst"))}="")', '注意：客户、起点、终点都没写：所有车次都会用这一行'),
        ], empty_if=f'{g("ok")}=0'))
        helper(ws, i, C['err'], err_flag(g('tip')), INT)
    dv(ws, ','.join(BASIS), f'{C["basis"]}{XL0}:{C["basis"]}{XL1}', warn=False)
    tip_rules(ws, C['tip'], XL0, XL1)


def _jc_parties(ws):
    C = DWc
    hdr = {'name': '名称（各表写的要一字不差）', 'type': '类型', 'ar0': '期初应收运费（开账时客户欠的）', 'ap0': '期初应付（开账时欠供应商的）',
           'rb0': '期初应付回扣', 'ow0': '期初其他往来（正＝对方欠我们）', 'contact': '联系人、电话', 'note': '备注',
           'ar': '现在应收运费', 'ap': '现在应付（欠供应商）', 'rbp': '现在应付回扣', 'ow': '现在其他往来（正＝对方欠我们）', 'tip': '提示',
           'frt': '运费合计', 'rcv': '收运费合计', 'rbs': '回扣合计', 'rbpaid': '已付回扣', 'apin': '挂账合计', 'appaid': '已付欠款',
           'owm': '往来净收', 'err': '错'}
    for k in DW_VIS + DW_HID:
        head(ws, 4, C[k], hdr[k], helper=k in DW_HID)
    widths(ws, {C['name']: 26, C['type']: 7, C['ar0']: 11, C['ap0']: 11, C['rb0']: 9, C['ow0']: 11, C['contact']: 12,
                C['note']: 24, C['ar']: 12, C['ap']: 12, C['rbp']: 11, C['ow']: 12, C['tip']: 22})
    for i in range(DW0, DW1 + 1):
        k_ = i - DW0 + 1
        pre = PARTIES[i - DW0] if i - DW0 < len(PARTIES) else (None,) * 8
        for k, v in zip(['name', 'type', 'ar0', 'ap0', 'rb0', 'ow0', 'contact', 'note'], pre):
            c = inp(ws, i, C[k], v)
            if k in ('ar0', 'ap0', 'rb0', 'ow0'):
                c.number_format = NUM2
        g = lambda k: f'{C[k]}{i}'
        nmx = tr(g('name'))
        hs = {
            'frt': f'SUMIFS({ys("amt")},{ys("cus_i")},{k_},{ys("ym")},">0")',
            'rcv': f'SUMIFS({zj("net")},{zj("cus_i")},{k_},{zj("typ")},{T_RCV},{zj("ym")},">0")',
            'rbs': f'SUMIFS({ys("rb")},{ys("cus_i")},{k_},{ys("ym")},">0")',
            'rbpaid': f'-SUMIFS({zj("net")},{zj("cus_i")},{k_},{zj("typ")},{T_RB},{zj("ym")},">0")',
            'apin': f'SUMIFS({fy("unpaid")},{fy("payee_i")},{k_},{fy("ym")},">0")',
            'appaid': f'-SUMIFS({zj("net")},{zj("sup_i")},{k_},{zj("typ")},{T_PAY},{zj("ym")},">0")',
            'owm': f'SUMIFS({zj("net")},{zj("sup_i")},{k_},{zj("typ")},{T_WL},{zj("ym")},">0")',
        }
        for k, v in hs.items():
            helper(ws, i, C[k], f'=IF({nmx}="",0,{v})', NUM2)
        auto(ws, i, C['ar'], f'=IF({nmx}="","",N({g("ar0")})+{g("frt")}-{g("rcv")})', NUM2)
        auto(ws, i, C['ap'], f'=IF({nmx}="","",N({g("ap0")})+{g("apin")}-{g("appaid")})', NUM2)
        auto(ws, i, C['rbp'], f'=IF({nmx}="","",N({g("rb0")})+{g("rbs")}-{g("rbpaid")})', NUM2)
        auto(ws, i, C['ow'], f'=IF({nmx}="","",N({g("ow0")})-{g("owm")})', NUM2)
        auto(ws, i, C['tip'], codechain([
            (_dup(C['name'], DW0, DW1, g('name')), '名称重复（只认第一个）'),
            (f'AND({tr(g("type"))}<>"",NOT({inlist(g("type"), DW_TYPES)}))', '类型要选客户、供应商或其他'),
        ], empty_if=f'{nmx}=""'))
        helper(ws, i, C['err'], err_flag(g('tip')), INT)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{DW0}:{C["type"]}{DW1}', warn=False)
    tip_rules(ws, C['tip'], DW0, DW1)


MSG_PARTY = '不在清单里：先到【基础资料】⑥往来单位加上（类型选客户、供应商或其他），不然报表找不到它'
PARTY_NAMES = {
    'L_客户': f"OFFSET({q(JC)}${JHc['cus_list']}${DW0},0,0,MAX(1,{q(JC)}${JHc['cus_n']}${DW1}),1)",
    'L_供应商': f"OFFSET({q(JC)}${JHc['sup_list']}${DW0},0,0,MAX(1,{q(JC)}${JHc['sup_n']}${DW1}),1)",
}


def party_lists(ws):
    """基础资料最右边的隐藏栏：客户、非客户（供应商、其他、类型空着的）按⑥往来单位的顺序排好，给下拉清单 L_客户、L_供应商用
    （新加的单位自动出现在下拉里）。"""
    n_, t_ = DWc['name'], DWc['type']
    for key, lab in (('cus_n', '客户累计'), ('cus_list', '客户清单（下拉）'), ('sup_n', '供应商累计'), ('sup_list', '供应商清单（下拉，含其他）')):
        helper(ws, 4, JHc[key], lab)
        ws.column_dimensions[JHc[key]].hidden = True
    for i in range(DW0, DW1 + 1):
        k = i - DW0 + 1
        nm_, ty = tr(f'{n_}{i}'), tr(f'{t_}{i}')
        for key, cond in (('cus_n', f'{ty}="客户"'), ('sup_n', f'{ty}<>"客户"')):
            prev = '' if i == DW0 else f'+{JHc[key]}{i - 1}'
            helper(ws, i, JHc[key], f'=IF(AND({nm_}<>"",{cond}),1,0){prev}', INT)
        for key, cnt in (('cus_list', 'cus_n'), ('sup_list', 'sup_n')):
            helper(ws, i, JHc[key], (f'=IFERROR(INDEX(${n_}${DW0}:${n_}${DW1},MATCH({k},${JHc[cnt]}${DW0}:${JHc[cnt]}${DW1},0))&"",'
                                     f'"")'))


def _jc_accounts(ws):
    C = ZHc
    heads(ws, 4, C['name'], ['账户名称', '所属公司', '类型', '期初余额（开账日）', '备注', '现在余额', '提示'], height=40)
    widths(ws, {C['name']: 16, C['co']: 9, C['type']: 8, C['open']: 11, C['note']: 26, C['now']: 12, C['tip']: 22})
    for i in range(ZH0, ZH1 + 1):
        k_ = i - ZH0 + 1
        pre = ACCOUNTS[i - ZH0] if i - ZH0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'co', 'type', 'open', 'note'], pre):
            c = inp(ws, i, C[k], v)
            if k == 'open':
                c.number_format = NUM2
        g = lambda k: f'{C[k]}{i}'
        nmx = tr(g('name'))
        auto(ws, i, C['now'], (f'=IF({nmx}="","",N({g("open")})+SUMIFS({zj("net")},{zj("acct_i")},{k_},{zj("ym")},">0")'
                               f'-SUMIFS({zj("net")},{zj("opp_i")},{k_},{zj("ym")},">0"))'), NUM2)
        auto(ws, i, C['tip'], codechain([
            (_dup(C['name'], ZH0, ZH1, g('name')), '账户名称重复（只认第一个）'),
            (f'AND({tr(g("co"))}<>"",ISNA(MATCH({tr(g("co"))},公司简称,0)))', '所属公司不在②公司'),
            (f'AND({tr(g("type"))}<>"",NOT({inlist(g("type"), ZH_TYPES)}))', '类型要选银行、微信、现金或个人代付'),
            (f'AND({tr(g("type"))}<>"个人代付",N({g("now")})<0)', '注意：余额是负数（漏记了收入或拨款？）'),
        ], empty_if=f'{nmx}=""'))
    dv(ws, '=L_公司', f'{C["co"]}{ZH0}:{C["co"]}{ZH1}')
    dv(ws, ','.join(ZH_TYPES), f'{C["type"]}{ZH0}:{C["type"]}{ZH1}', warn=False)
    tip_rules(ws, C['tip'], ZH0, ZH1)


def _jc_categories(ws):
    C = LBc
    heads(ws, 4, C['name'], ['类别名称', '类型（决定怎么记）', '利润表项目（费用、其他收入要选）', '备注', '提示'], height=40)
    widths(ws, {C['name']: 12, C['type']: 9, C['pl']: 22, C['note']: 34, C['tip']: 22})
    for i in range(LB0, LB1 + 1):
        pre = CATEGORIES[i - LB0] if i - LB0 < len(CATEGORIES) else (None,) * 4
        for k, v in zip(['name', 'type', 'pl', 'note'], pre):
            inp(ws, i, C[k], v)
        g = lambda k: f'{C[k]}{i}'
        auto(ws, i, C['tip'], codechain([
            (_dup(C['name'], LB0, LB1, g('name')), '类别名称重复（只认第一个）'),
            (f'NOT({inlist(g("type"), TYPES)})', '类型要选清单里的'),
            (f'AND(OR({tr(g("type"))}="费用",{tr(g("type"))}="其他收入"),{tr(g("pl"))}="")', '注意：没选利润表项目（费用算其他管理费用）'),
            (f'AND({tr(g("pl"))}<>"",ISNA(MATCH({tr(g("pl"))},利润表项目,0)))', '利润表项目要选清单里的'),
        ], empty_if=f'{tr(g("name"))}=""'))
    dv(ws, ','.join(TYPES), f'{C["type"]}{LB0}:{C["type"]}{LB1}', warn=False)
    dv(ws, '=利润表项目', f'{C["pl"]}{LB0}:{C["pl"]}{LB1}', warn=False)
    tip_rules(ws, C['tip'], LB0, LB1)
