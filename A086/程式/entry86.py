"""Build A086-1_录入本.xlsx (entry book) for a heavy-truck fleet: 车辆运输统计表 (one trip per row, her columns A～O; the colored
settlement columns P～Z are formulas now; 线路 is recognised from 发货地＋收货地), 每日费用登记 (fuel, tolls, parking, repairs per
truck per day), 实收登记 (every receipt: offline batch, platform waybill or payout), 基础资料 (车辆, 结算方式, 线路, 月度单价 like
monthly exchange rates). Light green = default formula (pick or type another value to change it). The report book (A086-2) adds up."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout86 import *
from presets86 import *
import guide86

NUM2 = '#,##0.00;[Red]-#,##0.00;"-"'
TON = '0.00;[Red]-0.00;"-"'
HER = '_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * "-"??_ ;_ @_ '      # 原表 D～J、U～Y 的会计格式
FILL_CALC = fill('FFE2EFDA')             # formula by default, can be typed over
F_SONG = Font(name='宋体', size=10)
F_SONG_B = Font(name='宋体', size=10, bold=True)
FILL_BLUE = fill('FFBDD7EE')             # 原表标色的结算栏（主题色 4、60%）
FILL_GOLD = fill('FFFFE699')             # 原表 Z 栏
FILL_NEW = fill('FFFCE4D6')              # 新加的栏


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


def nonnum(x):
    return f'AND({x}<>"",NOT(ISNUMBER({x})))'


def inlist(x, items):
    arr = ','.join('"' + t + '"' for t in items)
    return f'ISNUMBER(MATCH({tr(x)},{{{arr}}},0))'


def dnorm(x):
    """helper column: the date text with / - 年 月 日 turned into dots ("" when a real date is typed)"""
    return (f'IF(ISNUMBER({x}),"",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"/","."),"-","."),"年","."),'
            f'"月","."),"日",""))')


def dparse(x, s, month_ok=False):
    """date typed as a real date, or text 26.10.28 / 2026-10-28 (s = the dnorm helper cell) -> serial number, else "".
    month_ok: 2026.10 = the 1st of that month"""
    p1 = f'FIND(".",{s})'
    p2 = f'IFERROR(FIND(".",{s},{p1}+1),0)'
    y = f'VALUE(LEFT({s},{p1}-1))'
    if month_ok:
        m = f'VALUE(MID({s},{p1}+1,IF({p2}>0,{p2}-{p1}-1,9)))'
        d = f'IF({p2}>0,VALUE(MID({s},{p2}+1,9)),1)'
        bad = f'AND({p2}=0,{y}<2000)'
    else:
        m = f'VALUE(MID({s},{p1}+1,{p2}-{p1}-1))'
        d = f'VALUE(MID({s},{p2}+1,9))'
        bad = f'{p2}=0'
    dt = f'DATE(IF({y}<100,2000+{y},{y}),{m},{d})'
    txt = f'IFERROR(IF({bad},"",IF(OR({m}<1,{m}>12,{d}<1,{d}>31,MONTH({dt})<>{m}),"",{dt})),"")'
    return f'IF(ISNUMBER({x}),IF({x}>1000,INT({x}),""),IF({s}="","",{txt}))'


MSGS = ['']          # code 0 = no message; filled while building, written to the hidden 提示文字 sheet
ENTRY_PRINT = {}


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


DV_MSG = '不在清单里：先到【基础资料】加上，不然报表找不到它'


def dv(ws, formula1, sqref, warn=False, prompt=None, msg=DV_MSG):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if warn:
        d.errorStyle = 'warning'
        d.error = msg
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def calc_cell(ws, r, c, f, fmt=None, font=F_INPUT):
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = font, FILL_CALC, BORDER
    if fmt:
        cell.number_format = fmt
    return cell


def put(ws, r, cmap, f, hidden, fmts=None, font=None):
    fmts = fmts or {}
    for k, v in f.items():
        if k in hidden:
            helper(ws, r, cmap[k], v, fmts.get(k, INT))
        else:
            c = auto(ws, r, cmap[k], v, fmts.get(k))
            if font:
                c.font = font


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=60, hdr_h=40, fmts=None,
               calc=()):
    ws.sheet_properties.tabColor = tab
    vis = [k for k, _ in spec if k not in hidden]
    last = cmap[vis[-1]]
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)
    ws.freeze_panes = freeze
    for k, h in spec:
        head(ws, 3, cmap[k], h, helper=k in hidden)
    ws.row_dimensions[3].height = hdr_h
    widths(ws, {cmap[k]: w for k, w in widths_.items()})
    fmts = fmts or {}
    for k in inputs_:
        if k in calc:
            continue
        for r in range(R0, r1 + 1):
            inp(ws, r, cmap[k], None, fmts.get(k))
    return last


def finish(ws, cmap, hidden, tipcol, r0, r1, last, hdr=3):
    tip_rules(ws, tipcol, r0, r1)
    for k in hidden:
        ws.column_dimensions[cmap[k]].hidden = True
    ws.auto_filter.ref = f'A{hdr}:{last}{r1}'


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def ys(k):
    return rng(YS, YSc[k], YS0, YS1)


def fy(k):
    return rng(FY, FYc[k], R0, FY1)


def ss(k):
    return rng(SS, SSc[k], R0, SS1)


def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    guide86.entry_guide(s[SM])
    _ys(s[YS])
    _fy(s[FY])
    _ss(s[SS])
    _jc(s[JC])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 400
    J = lambda c, r0, r1: rng(JC, c, r0, r1)
    st = lambda k: f"{q(JC)}$B${SET[k]}"
    mi = lambda r: f"{q(JC)}${JHc['misc']}${r}"
    names = {'提示': f"{q(MSG)}$A$2:$A$400", '今天': mi(5), '最后运输日': mi(6), '最后收款日': mi(7),
             '公司名称': st('name'), '默认结算方式': st('pay'), '默认计费吨位': st('rule'), '默认允许短少': st('allow'),
             '默认扣款单价': st('price'),
             '车牌': J(CLc['plate'], CL0, CL1), '车辆类型': J(CLc['type'], CL0, CL1), '车辆主驾驶': J(CLc['driver'], CL0, CL1),
             '车辆状态': J(CLc['state'], CL0, CL1),
             '结算方式': J(JSc['name'], JS0, JS1), '结算方式类型': J(JSc['type'], JS0, JS1), '结算周期': J(JSc['days'], JS0, JS1),
             '线路名称': J(XLc['name'], XL0, XL1), '线路键': J(XLc['key'], XL0, XL1), '线路商户': J(XLc['obj'], XL0, XL1),
             '线路结算方式': J(XLc['pay'], XL0, XL1), '线路物料': J(XLc['mat'], XL0, XL1), '线路计费吨位': J(XLc['rule'], XL0, XL1),
             '线路允许短少': J(XLc['allow'], XL0, XL1), '线路扣款单价': J(XLc['price'], XL0, XL1),
             '单价日期': J(DJc['date_u'], DJ0, DJ1), '单价线路序': J(DJc['route_i'], DJ0, DJ1),
             '单价运价': J(DJc['rate'], DJ0, DJ1), '单价工资': J(DJc['wage'], DJ0, DJ1), '单价装车费': J(DJc['load'], DJ0, DJ1),
             '单价卸车费': J(DJc['unload'], DJ0, DJ1), '有运价': J(DJc['h_rate'], DJ0, DJ1), '有工资': J(DJc['h_wage'], DJ0, DJ1),
             '有装车费': J(DJc['h_load'], DJ0, DJ1), '有卸车费': J(DJc['h_unload'], DJ0, DJ1),
             '结算对象': J(JHc['obj'], OB0, OB1), '结算对象类型': J(JHc['obj_type'], OB0, OB1),
             '结算对象已结': J(JHc['obj_done'], OB0, OB1), '结算对象实收': J(JHc['obj_cash'], OB0, OB1)}

    def compact(c, r0, cnt):
        return f'OFFSET({q(JC)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({
        'L_车牌': compact(CLc['plate'], CL0, f'COUNTIF({J(CLc["plate"], CL0, CL1)},"?*")'),
        'L_结算方式': compact(JSc['name'], JS0, f'COUNTIF({J(JSc["name"], JS0, JS1)},"?*")'),
        'L_线路': compact(XLc['lst'], XL0, f'MAX({J(XLc["k"], XL0, XL1)})'),
        'L_结算对象': compact(JHc['obj'], OB0, f'COUNTIF({J(JHc["obj"], OB0, OB1)},"?*")'),
        'L_司机': compact(JHc['drv'], DR0, f'COUNTIF({J(JHc["drv"], DR0, DR1)},"?*")'),
    })
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def L_(name):
    return '=' + name


def price_of(item, route_i, date_u):
    """monthly table: the latest 起用日期 ≤ the trip date for this route that has this item filled"""
    has = {'rate': '有运价', 'wage': '有工资', 'load': '有装车费', 'unload': '有卸车费'}[item]
    val = {'rate': '单价运价', 'wage': '单价工资', 'load': '单价装车费', 'unload': '单价卸车费'}[item]
    k = f'_xlfn.MAXIFS(单价日期,单价线路序,{route_i},{has},1,单价日期,"<="&{date_u})'
    return f'IF({k}=0,"",SUMIFS({val},单价线路序,{route_i},{has},1,单价日期,{k}))'


# ===================================================================== 车辆运输统计表
def _ys(ws):
    C = YSc
    ws.sheet_properties.tabColor = TAB_ORANGE
    ws.freeze_panes = 'B2'
    ws.sheet_view.zoomScale = 110
    drvcol = f'${C["driver"]}$1:${C["driver"]}${YS1}'
    for k, h in YS_COLS:
        c = ws.cell(1, CI(C[k]), h)
        c.border = BORDER
        c.alignment = A_HEAD
        if k in YS_HIDDEN:
            c.font, c.fill = F_HELPER, FILL_HELPER
        else:
            c.font = F_SONG_B
            if k in YS_COLORED:
                c.fill = FILL_GOLD if k == 'gapnote' else FILL_BLUE
            elif k in ('route', 'obj', 'batch', 'duedate', 'dedu', 'wage', 'loadfee', 'unload', 'tip'):
                c.fill = FILL_NEW
    ws.row_dimensions[1].height = 30
    wid = {'seq': 5, 'date': 9, 'plate': 7, 'gross': 7.5, 'tare': 7.5, 'net': 9, 'load': 8.5, 'diff': 7, 'rate': 9, 'amt': 10,
           'driver': 8, 'src': 26, 'dst': 24, 'mat': 7, 'note': 14, 'pay': 12, 'done': 8, 'sdate': 9, 'voucher': 11, 'trips': 5,
           'tons': 9, 'srate': 6, 'due': 10, 'got': 10, 'gap': 9, 'gapnote': 18, 'route': 22, 'obj': 16, 'batch': 11,
           'duedate': 9, 'dedu': 8, 'wage': 8, 'loadfee': 8, 'unload': 7, 'tip': 40}
    widths(ws, {C[k]: w for k, w in wid.items()})
    first = YS0
    for r in range(YS0, YS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        top = lambda k: f'${C[k]}${YS0}:{C[k]}{r}'
        above = lambda k: f'${C[k]}${YS0}:{C[k]}{r - 1}'
        ok, du, ri, pi, oi, bj = c('ok'), c('date_u'), c('route_i'), c('pay_i'), c('obj_i'), c('bj')
        for k in ('date', 'plate', 'gross', 'tare', 'load', 'src', 'dst', 'note', 'batch'):
            cell = ws.cell(r, CI(C[k]))
            cell.font, cell.border = F_SONG, BORDER
        ws.cell(r, CI(C['plate'])).number_format = '@'
        for k in ('gross', 'tare', 'load'):
            ws.cell(r, CI(C[k])).number_format = HER
        rule, allow, price, short = c('rul'), c('alw'), c('prc'), c('sht')
        main_drv = f'IF({c("plate_i")}=0,"",INDEX(车辆主驾驶,MAX(1,{c("plate_i")}))&"")'
        if r == first:
            drv = f'=IF({ok}=0,"",{main_drv})'
        else:
            last = f'_xlfn.MAXIFS({above("rn")},{above("plate")},{tr(c("plate"))})'
            drv = f'=IF({ok}=0,"",IF({tr(c("plate"))}="","",IF({last}>0,INDEX({drvcol},{last})&"",{main_drv})))'
        net, load, due, clr = c('net'), c('load'), c('due'), c('clr')
        calc = {
            'net': f'=IF(AND(ISNUMBER({c("gross")}),ISNUMBER({c("tare")})),ROUND({c("gross")}-{c("tare")},2),"")',
            'rate': f'=IF(OR({ok}=0,{ri}=0,NOT(ISNUMBER({du}))),"",{price_of("rate", ri, du)})',
            'driver': drv,
            'mat': f'=IF(OR({ok}=0,{ri}=0),"",INDEX(线路物料,MAX(1,{ri}))&"")',
            'pay': (f'=IF({ok}=0,"",IF(AND({ri}>0,INDEX(线路结算方式,MAX(1,{ri}))&""<>""),INDEX(线路结算方式,MAX(1,{ri}))&"",'
                    f'默认结算方式&""))'),
            'tons': (f'=IF(OR({ok}=0,NOT(ISNUMBER({net}))),"",IF({rule}="卸货净重",{net},IF({rule}="装货净重",'
                     f'IF(ISNUMBER({load}),{load},{net}),IF(ISNUMBER({load}),MIN({net},{load}),{net}))))'),
            'srate': f'=IF(OR({ok}=0,NOT(ISNUMBER({c("rate")}))),"",{c("rate")})',
            'route': (f'=IF({ok}=0,"",IFERROR(INDEX(线路名称,MATCH({esc(tr(c("src")) + "&" + chr(34) + "|" + chr(34) + "&" + tr(c("dst")))},'
                      f'线路键,0))&"",""))'),
            'obj': (f'=IF({ok}=0,"",IF({c("online")}=1,{tr(c("pay"))},IF(AND({ri}>0,INDEX(线路商户,MAX(1,{ri}))&""<>""),'
                    f'INDEX(线路商户,MAX(1,{ri}))&"",{tr(c("route"))})))'),
            'dedu': f'=IF({ok}=0,"",IF(AND({price}>0,{short}>{allow}+0.0005),ROUND(({short}-{allow})*{price},2),0))',
            'wage': f'=IF(OR({ok}=0,{c("own")}=0,{ri}=0,NOT(ISNUMBER({du}))),"",{price_of("wage", ri, du)})',
            'loadfee': f'=IF(OR({ok}=0,{c("own")}=0,{ri}=0,NOT(ISNUMBER({du}))),"",{price_of("load", ri, du)})',
            'unload': f'=IF(OR({ok}=0,{c("own")}=0,{ri}=0,NOT(ISNUMBER({du}))),"",{price_of("unload", ri, du)})',
        }
        fm = {'net': HER, 'rate': HER, 'tons': HER, 'srate': HER, 'dedu': NUM2, 'wage': NUM2, 'loadfee': NUM2, 'unload': NUM2}
        for k, v in calc.items():
            calc_cell(ws, r, C[k], v, fm.get(k), font=F_SONG)
        pool = f'INDEX(结算对象已结,MAX(1,{oi}))'
        pcash = f'INDEX(结算对象实收,MAX(1,{oi}))'
        bdue, bdone, bcash = (f'INDEX({ss(k)},MAX(1,{bj}))' for k in ('bdue', 'bdone', 'bcash'))
        bc, cc = c('bcum'), c('ccum')
        bq = f'MIN(1,{bdone}/{bdue})'
        f = {
            'ok': f'=IF(OR({tr(c("date"))}<>"",{tr(c("plate"))}<>"",ISNUMBER({c("gross")}),{tr(c("src"))}<>""),1,0)',
            'ds': '=' + dnorm(c('date')),
            'date_u': '=' + dparse(c('date'), c('ds')),
            'ym': f'=IF(ISNUMBER({du}),YEAR({du})*100+MONTH({du}),0)',
            'rn': r,
            'rul': f'=IF(AND({ri}>0,INDEX(线路计费吨位,MAX(1,{ri}))&""<>""),INDEX(线路计费吨位,MAX(1,{ri}))&"",默认计费吨位&"")',
            'alw': f'=IF(AND({ri}>0,ISNUMBER(INDEX(线路允许短少,MAX(1,{ri})))),INDEX(线路允许短少,MAX(1,{ri})),N(默认允许短少))',
            'prc': f'=IF(AND({ri}>0,ISNUMBER(INDEX(线路扣款单价,MAX(1,{ri})))),INDEX(线路扣款单价,MAX(1,{ri})),N(默认扣款单价))',
            'sht': f'=IF(AND(ISNUMBER({c("net")}),ISNUMBER({c("load")})),MAX(0,{c("load")}-{c("net")}),0)',
            'seq': f'=IF({ok}=0,"",{r - YS0 + 1})',
            'plate_i': '=' + idx(c('plate'), '车牌'),
            'own': f'=IF({c("plate_i")}=0,0,IF(INDEX(车辆类型,{c("plate_i")})="外协",0,1))',
            'diff': f'=IF(AND(ISNUMBER({net}),ISNUMBER({load})),ROUND({net}-{load},2),"")',
            'amt': f'=IF(AND(ISNUMBER({net}),ISNUMBER({c("rate")})),ROUND({net}*{c("rate")},2),"")',
            'route_i': '=' + idx(c('route'), '线路名称'),
            'pay_i': '=' + idx(c('pay'), '结算方式'),
            'online': f'=IF({pi}=0,0,IF(INDEX(结算方式类型,{pi})="线上",1,0))',
            'obj_i': '=' + idx(c('obj'), '结算对象'),
            'duedate': f'=IF(OR({ok}=0,NOT(ISNUMBER({du})),{pi}=0),"",{du}+N(INDEX(结算周期,MAX(1,{pi}))))',
            'trips': f'=IF({ok}=0,"",1)',
            'due': (f'=IF(OR({ok}=0,NOT(ISNUMBER({c("tons")})),NOT(ISNUMBER({c("srate")}))),"",'
                    f'ROUND({c("tons")}*{c("srate")},2)-N({c("dedu")}))'),
            # 结算批次：填了就按那一批的收款分（批次里的车次按应收比例分）；没填的同一个结算对象按先后分（先欠先还）
            'bcode': f'=IF({tr(c("batch"))}="","","#"&{tr(c("batch"))})',
            'bj': f'=IF({c("bcode")}="",0,IFERROR(MATCH({esc(c("bcode"))},{ss("code")},0),-1))',
            'bcum': f'=IF({bj}<=0,0,SUMIFS({top("due")},{top("bcode")},{esc(c("bcode"))}))',
            'cum': (f'=IF(OR({oi}=0,{bj}<>0,NOT(ISNUMBER({due}))),0,'
                    f'SUMIFS({top("due")},{top("obj_i")},{oi},{top("bj")},0))'),
            # 批次：按应收比例分（用累计数取整，一批加起来刚好等于收款）；没批次的：同一个结算对象先欠先还
            'clr': (f'=IF(NOT(ISNUMBER({due})),0,IF({due}<=0,0,IF({bj}>0,IF({bdue}<=0,0,ROUND({bc}*{bq},2)-ROUND(({bc}-{due})*{bq},2)),'
                    f'IF(OR({bj}<0,{oi}=0),0,ROUND(MAX(0,MIN({due},{pool}-({c("cum")}-{due}))),2)))))'),
            'ccum': f'=IF(OR({oi}=0,{bj}<>0),0,SUMIFS({top("clr")},{top("obj_i")},{oi},{top("bj")},0))',
            'got': (f'=IF(NOT(ISNUMBER({due})),"",IF({bj}>0,IF(OR({bdue}<=0,{bdone}=0),"",ROUND({bc}*{bcash}/{bdue},2)-'
                    f'ROUND(({bc}-{due})*{bcash}/{bdue},2)),IF(OR({bj}<0,{clr}<=0,{pool}<=0),"",'
                    f'ROUND({cc}*{pcash}/{pool},2)-ROUND(({cc}-{clr})*{pcash}/{pool},2))))'),
            'gap': f'=IF(NOT(ISNUMBER({c("got")})),"",ROUND({due}-{c("got")},2))',
            'opn': f'=IF({ok}=0,0,IF(NOT(ISNUMBER({due})),1,IF({clr}<{due}-0.005,1,0)))',
            'rec': (f'=IF({bj}>0,IF({bdone}<>0,INDEX({ss("blast")},{bj}),0),IF(OR({bj}<0,{clr}<=0.005),0,'
                    f'IF({clr}>={due}-0.005,_xlfn.MINIFS({ss("rn")},{ss("obj_i")},{oi},{ss("pool")},1,{ss("pcum")},">="&({c("cum")}-0.005)),'
                    f'_xlfn.MAXIFS({ss("rn")},{ss("obj_i")},{oi},{ss("pool")},1))))'),
            'done': (f'=IF(NOT(ISNUMBER({due})),"",IF({due}<=0.005,"是",IF({clr}>={due}-0.005,"是",'
                     f'IF({clr}>0.005,"部分",IF(AND(ISNUMBER({c("duedate")}),{c("duedate")}<今天),"逾期未结","未到期")))))'),
            'sdate': f'=IF({c("rec")}>0,INDEX({ss("date_u")},{c("rec")}),"")',
            'voucher': f'=IF({c("rec")}>0,INDEX({ss("voucher")},{c("rec")})&"","")',
            'gapnote': (f'=TRIM(IF(N({c("dedu")})>0,"磅差扣"&TEXT({c("dedu")},"0.00")&"元 ","")&'
                        f'IF({c("rec")}>0,INDEX({ss("note")},{c("rec")})&"",""))'),
            'fv': (f'=IF(OR({ok}=0,{c("own")}=0,NOT(ISNUMBER({du}))),0,1)' if r == first else
                   f'=IF(OR({ok}=0,{c("own")}=0,NOT(ISNUMBER({du}))),0,IF(COUNTIFS({above("plate")},{tr(c("plate"))},'
                   f'{above("date_u")},{du})=0,1,0))'),
            'drv_one': (f'=IF({tr(c("driver"))}="",0,1)' if r == first else
                        f'=IF({tr(c("driver"))}="",0,IF(COUNTIF({above("driver")},{esc(tr(c("driver")))})=0,1,0))'),
            'drv_k': f'={c("drv_one")}' if r == first else f'=N({C["drv_k"]}{r - 1})+{c("drv_one")}',
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({du}))', '日期没填或认不出来（写成 26.10.28 或 2026-10-28）'),
            (f'{tr(c("plate"))}=""', '车牌号没填'),
            (f'NOT(ISNUMBER({net}))', '净重没算出来：毛重、皮重要填数字（或直接填净重）'),
            (f'{net}<=0', '净重不对（毛重比皮重小？）'),
            (nonnum(load), '装货净重要填数字'),
            (f'{ri}=0', '线路认不出来：到【基础资料】④线路加这条（发货地、收货地照这一行写），或在「线路」直接选'),
            (f'NOT(ISNUMBER({c("rate")}))', '运价没有：【基础资料】⑤月度单价没设这条线路（或直接填运价）'),
            (f'{pi}=0', '结算方式不在【基础资料】③结算方式'),
            (f'{oi}=0', '结算对象认不出来（看【基础资料】④线路的商户）'),
            (f'OR({nonnum(c("tons"))},{nonnum(c("srate"))},{nonnum(c("dedu"))},{nonnum(c("wage"))},{nonnum(c("loadfee"))},'
             f'{nonnum(c("unload"))})', '吨位、运价、磅差扣款、司机工资、装车费、卸车费要填数字'),
            (f'{c("plate_i")}=0', '注意：车牌号不在【基础资料】②车辆（每日流水、单车汇总、司机工资不算这一车）'),
            (f'{tr(c("driver"))}=""', '注意：司机没填'),
            (f'AND(ISNUMBER({c("diff")}),ABS(N({c("diff")}))>3)', '注意：磅差超过 3 吨（看一下毛重、皮重、装货净重）'),
            (f'{net}>60', '注意：净重超过 60 吨'),
            (f'AND({allow}>0,{price}=0,{short}>{allow}+0.0005)', '注意：磅差短少超过允许，线路没设扣款单价（没扣）'),
            (f'{bj}<0', '（这个结算批次在【实收登记】还没有收款）'),
            (f'N({c("dedu")})>0', '（磅差短少超过允许，应收已扣磅差扣款）'),
        ], empty_if=f'{ok}=0')
        f['err'] = err_flag(c('tip'))
        fm = {'seq': INT, 'date_u': DATE, 'diff': HER, 'amt': HER, 'duedate': 'yy.m.d', 'due': HER, 'got': HER, 'gap': HER,
              'sdate': 'yy.m.d', 'trips': INT, 'done': None, 'voucher': None, 'gapnote': None, 'tip': None, 'rn': INT,
              'cum': NUM2, 'clr': NUM2, 'bcum': NUM2, 'ccum': NUM2, 'bcode': None, 'ds': None, 'rul': None, 'alw': TON,
              'prc': NUM2, 'sht': TON}
        put(ws, r, C, f, YS_HIDDEN, fm, font=F_SONG)
    dv(ws, '=L_车牌', f'{C["plate"]}{YS0}:{C["plate"]}{YS1}', warn=True)
    dv(ws, '=L_司机', f'{C["driver"]}{YS0}:{C["driver"]}{YS1}', warn=True, msg='新司机：确定名字没打错就选「是」')
    dv(ws, '=L_结算方式', f'{C["pay"]}{YS0}:{C["pay"]}{YS1}')
    dv(ws, '=L_线路', f'{C["route"]}{YS0}:{C["route"]}{YS1}')
    dv(ws, '=L_结算对象', f'{C["obj"]}{YS0}:{C["obj"]}{YS1}')
    finish(ws, C, YS_HIDDEN, C['tip'], YS0, YS1, C['tip'], hdr=1)
    cf_bad(ws, f'{C["done"]}{YS0}:{C["done"]}{YS1}', f'${C["done"]}{YS0}="逾期未结"')
    cf_good(ws, f'{C["done"]}{YS0}:{C["done"]}{YS1}', f'${C["done"]}{YS0}="是"')


# ===================================================================== 每日费用登记
def _fy(ws):
    C = FYc
    last = list_sheet(ws, FY_COLS, C, FY_INPUT, FY_HIDDEN, FY1, f'{CO} · 每日费用登记（每辆车每天的油费、过路费、停车费、维修、罚款、杂费）',
                      '司机工资、装车费、卸车费按趟次在【车辆运输统计表】（按【基础资料】月度单价自动带），这里记的是每辆车每天的其他费用；'
                      '同一辆车同一天可以记好几行（会加起来）。每日流水明细把这些费用放在这辆车这一天的第一趟；这一天没有趟次的，在那一天最后单独一行。'
                      '司机姓名默认＝这辆车这一天第一趟的司机，车辆状态默认「正常」。',
                      {'seq': 5, 'date': 10, 'plate': 8, 'driver': 8, 'fuel': 10, 'toll': 9, 'park': 9, 'repair': 10, 'fine': 9,
                       'misc': 9, 'total': 10, 'km': 8, 'state': 9, 'note': 36, 'tip': 36},
                      'D4', TAB_ORANGE, note_h=46, fmts={k: NUM2 for k in FY_COSTS} | {'km': INT, 'plate': '@'}, calc=FY_CALC)
    for r in range(R0, FY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ok, du = c('ok'), c('date_u')
        trip_row = f'_xlfn.MINIFS({ys("rn")},{ys("date_u")},{du},{ys("plate")},{tr(c("plate"))})'
        main_drv = f'IF({c("plate_i")}=0,"",INDEX(车辆主驾驶,MAX(1,{c("plate_i")}))&"")'
        calc_cell(ws, r, C['driver'], f'=IF({ok}=0,"",IF(AND(ISNUMBER({du}),{trip_row}>0),INDEX({q(YS)}${YSc["driver"]}$1:${YSc["driver"]}${YS1},{trip_row})&"",'
                                       f'{main_drv}))')
        calc_cell(ws, r, C['state'], f'=IF({ok}=0,"","正常")')
        costs = '+'.join(f'N({c(k)})' for k in FY_COSTS)
        f = {
            'ok': f'=IF(OR({tr(c("date"))}<>"",{tr(c("plate"))}<>"",{"," .join(f"{tr(c(k))}<>{chr(34)}{chr(34)}" for k in FY_COSTS)}),1,0)',
            'ds': '=' + dnorm(c('date')),
            'date_u': '=' + dparse(c('date'), c('ds')),
            'ym': f'=IF(ISNUMBER({du}),YEAR({du})*100+MONTH({du}),0)',
            'seq': f'=IF({ok}=0,"",{r - R0 + 1})',
            'plate_i': '=' + idx(c('plate'), '车牌'),
            'total': f'=IF({ok}=0,"",{costs})',
            'trip': f'=IF(OR({ok}=0,NOT(ISNUMBER({du}))),0,IF(COUNTIFS({ys("date_u")},{du},{ys("plate")},{tr(c("plate"))})>0,1,0))',
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({du}))', '日期没填或认不出来（写成 26.10.28 或 2026-10-28）'),
            (f'{tr(c("plate"))}=""', '车辆号牌没填'),
            (f'OR({",".join(nonnum(c(k)) for k in FY_COSTS + ["km"])})', '金额、里程要填数字'),
            (f'AND({tr(c("state"))}<>"",NOT({inlist(c("state"), CL_STATES)}))', '车辆状态要选正常、故障维修、停用'),
            (f'{c("plate_i")}=0', '注意：车辆号牌不在【基础资料】车辆'),
            (f'{c("trip")}=0', '（这辆车这一天没有趟次：每日流水在那一天最后单独一行）'),
        ], empty_if=f'{ok}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FY_HIDDEN, {'seq': INT, 'total': NUM2, 'date_u': DATE, 'tip': None, 'ds': None})
    dv(ws, '=L_车牌', f'{C["plate"]}{R0}:{C["plate"]}{FY1}', warn=True)
    dv(ws, '=L_司机', f'{C["driver"]}{R0}:{C["driver"]}{FY1}', warn=True, msg='新司机：确定名字没打错就选「是」')
    dv(ws, ','.join(CL_STATES), f'{C["state"]}{R0}:{C["state"]}{FY1}')
    finish(ws, C, FY_HIDDEN, C['tip'], R0, FY1, last)


# ===================================================================== 实收登记
def _ss(ws):
    C = SSc
    last = list_sheet(ws, SS_COLS, C, SS_INPUT, SS_HIDDEN, SS1, f'{CO} · 实收登记（实际收到的运费，跟预估收入分开）',
                      '每收到一笔就记一行：线下结算＝商户付的一批（结算对象选商户或线路）；平台＝一张运单或一次结算（结算对象选平台）。'
                      '扣款各栏照平台运单详情填（损耗、货主扣费、平台扣费、抹零），代办费等记「其他扣款」，加价是多给的；'
                      '结算金额默认＝运费金额－扣款＋加价，消费金额（油卡）＋现金实收应该＝结算金额。'
                      '怎么分到车次：「结算批次」在【车辆运输统计表】也填了一样的（例如 10.8永寿-1），这笔就分给那几车（按应收比例）；'
                      '没填批次的，同一个结算对象按行的先后从最早没结的车次分（先欠先还），所以最好按日期往下记。对账、收款的规则以后定了再细调。',
                      {'seq': 5, 'date': 9, 'obj': 18, 'waybill': 14, 'plate': 8, 'tdate': 9, 'trips': 5, 'tons': 9, 'gross': 11,
                       'loss': 9, 'owner': 9, 'platf': 9, 'round': 7, 'other': 10, 'plus': 8, 'settle': 11, 'fuel': 10, 'cash': 11,
                       'acct': 12, 'voucher': 12, 'note': 30, 'tip': 36},
                      'D4', TAB_PURPLE, note_h=76,
                      fmts={**{k: NUM2 for k in ['gross', 'loss', 'owner', 'platf', 'round', 'other', 'plus', 'fuel', 'cash']},
                            'tons': TON, 'trips': INT, 'plate': '@'}, calc=SS_CALC)
    for r in range(R0, SS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        top = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        ok, du, oi, code = c('ok'), c('date_u'), c('obj_i'), c('code')
        j = r - R0 + 1
        ded = '+'.join(f'N({c(k)})' for k in SS_DEDUCT)
        calc_cell(ws, r, C['settle'], f'=IF(OR({ok}=0,NOT(ISNUMBER({c("gross")}))),"",ROUND({c("gross")}-({ded})+N({c("plus")}),2))', NUM2)
        f = {
            'ok': (f'=IF(OR({tr(c("date"))}<>"",{tr(c("obj"))}<>"",ISNUMBER({c("cash")}),ISNUMBER({c("fuel")}),'
                   f'ISNUMBER({c("gross")})),1,0)'),
            'ds': '=' + dnorm(c('date')),
            'date_u': '=' + dparse(c('date'), c('ds')),
            'ym': f'=IF(ISNUMBER({du}),YEAR({du})*100+MONTH({du}),0)',
            'seq': f'=IF({ok}=0,"",{j})',
            'obj_i': '=' + idx(c('obj'), '结算对象'),
            'online': f'=IF({oi}=0,0,IF(INDEX(结算对象类型,{oi})="平台",1,0))',
            'deduct': f'=IF({ok}=0,0,{ded})',
            'done': f'=IF({ok}=0,0,ROUND(N({c("cash")})+N({c("fuel")})+{c("deduct")}-N({c("plus")}),2))',
            'code': f'=IF({tr(c("waybill"))}="","","#"&{tr(c("waybill"))})',
            'bt': f'=IF(OR({ok}=0,{code}=""),0,IF(COUNTIF({ys("bcode")},{esc(code)})>0,1,0))',
            'pool': f'=IF(AND({ok}=1,{c("bt")}=0),1,0)',
            'first': f'=IF({c("bt")}=0,0,IF(MATCH({esc(code)},{ss("code")},0)={j},1,0))',
            'bdue': f'=IF({c("first")}=0,0,SUMIFS({ys("due")},{ys("bcode")},{esc(code)}))',
            'bdone': f'=IF({c("first")}=0,0,SUMIFS({ss("done")},{ss("code")},{esc(code)}))',
            'bcash': (f'=IF({c("first")}=0,0,SUMIFS({ss("cash")},{ss("code")},{esc(code)})+'
                      f'SUMIFS({ss("fuel")},{ss("code")},{esc(code)}))'),
            'blast': f'=IF({c("first")}=0,0,_xlfn.MAXIFS({ss("rn")},{ss("code")},{esc(code)}))',
            'pcum': f'=IF({c("pool")}=0,0,SUMIFS({top("done")},{top("obj_i")},{oi},{top("pool")},1))',
            'rn': j,
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({du}))', '收款日期没填或认不出来（写成 26.10.28 或 2026-10-28）'),
            (f'{tr(c("obj"))}=""', '结算对象没选（平台、商户或线路）'),
            (f'{oi}=0', '结算对象不在清单（平台在【基础资料】③结算方式，商户、线路在④线路）'),
            (f'OR({",".join(nonnum(c(k)) for k in ["trips", "tons", "gross", "loss", "owner", "platf", "round", "other", "plus", "settle", "fuel", "cash"])})',
             '金额、吨位、车次要填数字'),
            (f'AND(N({c("cash")})=0,N({c("fuel")})=0,{c("deduct")}=0)', '注意：现金实收、消费金额、扣款都没填'),
            (f'AND(ISNUMBER({c("settle")}),ABS(N({c("settle")})-N({c("cash")})-N({c("fuel")}))>0.005)',
             '注意：结算金额≠消费金额＋现金实收（提现没提完？）'),
            (f'AND({c("pool")}=1,{oi}>0,ISNUMBER({du}),COUNTIFS({top("obj_i")},{oi},{top("pool")},1,{top("date_u")},">"&{du})>0)',
             '注意：日期比上面同一个结算对象的收款早（没填批次的收款按行的先后分到车次，最好按日期往下记）'),
            (f'AND({code}<>"",{c("bt")}=0)', '（统计表没有填这个结算批次的车次：这笔按先后分到车次）'),
        ], empty_if=f'{ok}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, SS_HIDDEN, {'seq': INT, 'date_u': DATE, 'deduct': NUM2, 'done': NUM2, 'bdue': NUM2, 'bdone': NUM2,
                                      'bcash': NUM2, 'pcum': NUM2, 'code': None, 'tip': None, 'ds': None})
    for k in ('date', 'tdate'):
        for r in range(R0, SS1 + 1):
            ws.cell(r, CI(C[k])).number_format = 'yy.m.d'
    dv(ws, '=L_结算对象', f'{C["obj"]}{R0}:{C["obj"]}{SS1}')
    dv(ws, '=L_车牌', f'{C["plate"]}{R0}:{C["plate"]}{SS1}', warn=True)
    finish(ws, C, SS_HIDDEN, C['tip'], R0, SS1, last)


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    last = DJc['tip']
    title(ws, f'{CO} · 基础资料（录入本：车辆、结算方式、线路、月度单价都在这里设，各表自动带）', last)
    note(ws, '淡黄格手填、灰格自动。①设置：线路没设时用的默认值。②车辆：车牌号照统计表的写法（例如 07322）；外协车不算每日流水、单车汇总。'
             '③结算方式：线下约 3 天、线上 T＋10 天结算（算应结日期、逾期）。④线路：统计表的发货地＋收货地一样就认成这条线路'
             '（同一条线路的不同写法可以写好几行，线路名称写一样，设置按第一行）；商户＝付运费的（空着＝按线路自己对账）；'
             '计费吨位：较小＝净重和装货净重取小的（大多数商户）；磅差短少超过「允许短少」的，超出的吨数×扣款单价从应收里扣。'
             '⑤月度单价：像每月汇率一样，每条线路每个月填一行（起用日期写那个月 1 号；月中改价写改价那天），只填要改的那一项，'
             '没填的沿用前面最近一次；统计表的运价、司机工资、装车费、卸车费按这里带，个别车次不一样就在统计表直接改。',
         last, height=92)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 34, 'B': 16, 'C': 2})
    for c, t in [('A', '①设置'), (CLc['plate'], '②车辆'), (JSc['name'], '③结算方式'), (XLc['name'], '④线路（统计表按发货地＋收货地认）'),
                 (DJc['date'], '⑤月度单价（每月设一次，像每月汇率）')]:
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        v = COMPANY if k == 'name' else SETTINGS.get(k)
        c = inp(ws, row, 'B', v)
        if k == 'today':
            c.number_format = DATE
        ws.row_dimensions[row].height = 30
    dv(ws, '=L_结算方式', f'B{SET["pay"]}')
    dv(ws, ','.join(RULES), f'B{SET["rule"]}')
    m = JHc['misc']
    helper(ws, 4, m, '今天、最后运输日、最后收款日、平台数、商户数、线路数')
    helper(ws, 5, m, f'=IF(ISNUMBER(B{SET["today"]}),INT(B{SET["today"]}),TODAY())', DATE)
    helper(ws, 6, m, f'=MAX({ys("date_u")})', DATE)
    helper(ws, 7, m, f'=MAX({ss("date_u")})', DATE)
    helper(ws, 8, m, f'=MAX({rng(JC, JSc["k"], JS0, JS1)})', INT)
    helper(ws, 9, m, f'=MAX({rng(JC, XLc["km"], XL0, XL1)})', INT)
    helper(ws, 10, m, f'=MAX({rng(JC, XLc["kr"], XL0, XL1)})', INT)
    _jc_vehicles(ws)
    _jc_pays(ws)
    _jc_routes(ws)
    _jc_rates(ws)
    _jc_lists(ws)


def _jc_vehicles(ws):
    C = CLc
    heads(ws, 4, C['plate'], ['车牌号（统计表的写法）', '车牌全称', '类型', '主驾驶', '状态', '所属车队', '备注', '提示'], height=40)
    widths(ws, {C['plate']: 9, C['full']: 11, C['type']: 6, C['driver']: 8, C['state']: 8, C['team']: 10, C['note']: 22, C['tip']: 24})
    for i in range(CL0, CL1 + 1):
        pre = VEHICLES[i - CL0] if i - CL0 < len(VEHICLES) else (None,) * 7
        for k, v in zip(['plate', 'full', 'type', 'driver', 'state', 'team', 'note'], pre):
            c = inp(ws, i, C[k], v or None)
            if k == 'plate':
                c.number_format = '@'
        a = f'{C["plate"]}{i}'
        auto(ws, i, C['tip'], codechain([
            (f'COUNTIF(${C["plate"]}${CL0}:${C["plate"]}${CL1},{tr(a)})>1', '车牌号重复（只认第一个）'),
            (f'AND({tr(C["type"] + str(i))}<>"",NOT({inlist(C["type"] + str(i), CL_TYPES)}))', '类型要选自有或外协'),
            (f'AND({tr(C["state"] + str(i))}<>"",NOT({inlist(C["state"] + str(i), CL_STATES)}))', '状态要选正常、故障维修、停用'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, ','.join(CL_TYPES), f'{C["type"]}{CL0}:{C["type"]}{CL1}')
    dv(ws, ','.join(CL_STATES), f'{C["state"]}{CL0}:{C["state"]}{CL1}')
    tip_rules(ws, C['tip'], CL0, CL1)


def _jc_pays(ws):
    C = JSc
    heads(ws, 4, C['name'], ['结算方式', '线下／线上', '结算周期（天）', '对账方式', '说明', '提示'], height=40)
    head(ws, 4, C['k'], '平台序', helper=True)
    head(ws, 4, C['lst'], '平台下拉', helper=True)
    head(ws, 4, C['err'], '错', helper=True)
    widths(ws, {C['name']: 13, C['type']: 7, C['days']: 8, C['how']: 12, C['note']: 22, C['tip']: 22})
    nm = rng(JC, C['name'], JS0, JS1)
    for i in range(JS0, JS1 + 1):
        pre = PAYS[i - JS0] if i - JS0 < len(PAYS) else (None,) * 5
        for k, v in zip(['name', 'type', 'days', 'how', 'note'], pre):
            inp(ws, i, C[k], v if v not in ('', None) else None, INT if k == 'days' else None)
        a = f'{C["name"]}{i}'
        j = i - JS0 + 1
        prev = f'N({C["k"]}{i - 1})' if i > JS0 else '0'
        helper(ws, i, C['k'], f'=IF(AND({tr(a)}<>"",{tr(C["type"] + str(i))}="线上",COUNTIF(${C["name"]}${JS0}:{C["name"]}{i},{tr(a)})=1),'
                              f'{prev}+1,{prev})', INT)
        helper(ws, i, C['lst'], f'=IFERROR(INDEX({nm},MATCH({j},{rng(JC, C["k"], JS0, JS1)},0))&"","")')
        auto(ws, i, C['tip'], codechain([
            (f'COUNTIF(${C["name"]}${JS0}:${C["name"]}${JS1},{tr(a)})>1', '名称重复'),
            (f'NOT({inlist(C["type"] + str(i), JS_TYPES)})', '要选线下或线上'),
            (nonnum(C['days'] + str(i)), '结算周期要填天数'),
        ], empty_if=f'{tr(a)}=""'))
        helper(ws, i, C['err'], err_flag(C['tip'] + str(i)), INT)
    dv(ws, ','.join(JS_TYPES), f'{C["type"]}{JS0}:{C["type"]}{JS1}')
    tip_rules(ws, C['tip'], JS0, JS1)
    for k in JS_HID:
        ws.column_dimensions[C[k]].hidden = True


def _jc_routes(ws):
    C = XLc
    heads(ws, 4, C['name'], ['线路名称（各表都用这个）', '发货地（照统计表写）', '收货地（照统计表写）', '商户（付运费的；空＝按线路对账）',
                             '默认结算方式', '默认物料', '计费吨位（空＝设置）', '允许短少（吨）', '磅差扣款单价（元/吨）', '备注', '提示'],
          height=52)
    for k, h in [('key', '键'), ('one', '第一个'), ('k', '线路序'), ('lst', '线路下拉'), ('mone', '商户第一个'), ('km', '商户序'),
                 ('mlst', '商户清单'), ('kr', '没商户的线路序'), ('rlst', '没商户的线路'), ('err', '错')]:
        head(ws, 4, C[k], h, helper=True)
    widths(ws, {C['name']: 22, C['src']: 26, C['dst']: 24, C['obj']: 14, C['pay']: 12, C['mat']: 8, C['rule']: 9, C['allow']: 8,
                C['price']: 9, C['note']: 20, C['tip']: 30})
    nm = rng(JC, C['name'], XL0, XL1)
    mm = rng(JC, C['obj'], XL0, XL1)
    for i in range(XL0, XL1 + 1):
        pre = ROUTES[i - XL0] if i - XL0 < len(ROUTES) else (None,) * 10
        for k, v in zip(['name', 'src', 'dst', 'obj', 'pay', 'mat', 'rule', 'allow', 'price', 'note'], pre):
            inp(ws, i, C[k], v if v not in ('', None) else None, TON if k == 'allow' else (NUM2 if k == 'price' else None))
        c = lambda k: f'{C[k]}{i}'
        n = tr(c('name'))
        j = i - XL0 + 1
        prev = lambda k: f'N({C[k]}{i - 1})' if i > XL0 else '0'
        f = {
            'key': f'=IF({n}="","",{tr(c("src"))}&"|"&{tr(c("dst"))})',
            'one': f'=IF({n}="",0,IF(IFERROR(MATCH({esc(n)},{nm},0),0)={j},1,0))',
            'mone': (f'=IF(OR({c("one")}=0,{tr(c("obj"))}=""),0,IF(IFERROR(MATCH({esc(tr(c("obj")))},{mm},0),0)={j},'
                     f'IF(COUNTIF(结算方式,{esc(tr(c("obj")))})>0,0,1),0))'),
            'kr': f'=IF(AND({c("one")}=1,{tr(c("obj"))}=""),{prev("kr")}+1,{prev("kr")})',
        }
        f['k'] = f'={prev("k")}+{c("one")}'
        f['km'] = f'={prev("km")}+{c("mone")}'
        for k, kk, src in (('lst', 'k', nm), ('mlst', 'km', mm), ('rlst', 'kr', nm)):
            f[k] = f'=IFERROR(INDEX({src},MATCH({j},{rng(JC, C[kk], XL0, XL1)},0))&"","")'
        for k, v in f.items():
            helper(ws, i, C[k], v, None if k in ('key', 'lst', 'mlst', 'rlst') else INT)
        auto(ws, i, C['tip'], codechain([
            (f'AND({n}="",OR({tr(c("src"))}<>"",{tr(c("dst"))}<>""))', '线路名称没填'),
            (f'AND({n}<>"",OR({tr(c("src"))}="",{tr(c("dst"))}=""))', '发货地、收货地要填（照统计表的写法）'),
            (f'COUNTIF(${C["key"]}${XL0}:{C["key"]}{i},{esc(c("key"))})>1', '发货地＋收货地跟上面一行一样（只认第一行）'),
            (f'AND({tr(c("pay"))}<>"",COUNTIF(结算方式,{esc(tr(c("pay")))})=0)', '默认结算方式不在③结算方式'),
            (f'AND({tr(c("rule"))}<>"",NOT({inlist(c("rule"), RULES)}))', '计费吨位要选较小、卸货净重或装货净重'),
            (f'OR({nonnum(c("allow"))},{nonnum(c("price"))})', '允许短少、扣款单价要填数字'),
            (f'AND({c("one")}=0,{n}<>"")', '（同一条线路的另一种写法：设置按第一行）'),
        ], empty_if=f'AND({n}="",{tr(c("src"))}="",{tr(c("dst"))}="")'))
        helper(ws, i, C['err'], err_flag(c('tip')), INT)
    dv(ws, '=L_结算方式', f'{C["pay"]}{XL0}:{C["pay"]}{XL1}')
    dv(ws, ','.join(RULES), f'{C["rule"]}{XL0}:{C["rule"]}{XL1}')
    tip_rules(ws, C['tip'], XL0, XL1)
    for k in XL_HID:
        ws.column_dimensions[C[k]].hidden = True


def _jc_rates(ws):
    C = DJc
    heads(ws, 4, C['date'], ['起用日期（每月 1 号；月中改价写那天）', '线路', '运价（元/吨）', '司机工资（元/车）', '装车费（元/车）',
                             '卸车费（元/车）', '备注', '提示'], height=52)
    for k, h in [('date_u', '日期值'), ('route_i', '线路序'), ('h_rate', '有运价'), ('h_wage', '有工资'), ('h_load', '有装车费'),
                 ('h_unload', '有卸车费'), ('err', '错')]:
        head(ws, 4, C[k], h, helper=True)
    widths(ws, {C['date']: 11, C['route']: 22, C['rate']: 9, C['wage']: 9, C['load']: 9, C['unload']: 8, C['note']: 18, C['tip']: 30})
    for i in range(DJ0, DJ1 + 1):
        pre = RATES[i - DJ0] if i - DJ0 < len(RATES) else (None,) * 7
        for k, v in zip(['date', 'route', 'rate', 'wage', 'load', 'unload', 'note'], pre):
            inp(ws, i, C[k], v if v not in ('', None) else None, DATE if k == 'date' else (NUM2 if k in ('rate', 'wage', 'load', 'unload') else None))
        c = lambda k: f'{C[k]}{i}'
        ok = f'OR({tr(c("date"))}<>"",{tr(c("route"))}<>"")'
        f = {'ds': '=' + dnorm(c('date')), 'date_u': '=' + dparse(c('date'), c('ds'), month_ok=True),
             'route_i': '=' + idx(c('route'), '线路名称')}
        for k in ('rate', 'wage', 'load', 'unload'):
            f['h_' + k] = f'=IF(AND({c("route_i")}>0,ISNUMBER({c("date_u")}),ISNUMBER({c(k)})),1,0)'
        for k, v in f.items():
            helper(ws, i, C[k], v, DATE if k == 'date_u' else (None if k == 'ds' else INT))
        auto(ws, i, C['tip'], codechain([
            (f'NOT(ISNUMBER({c("date_u")}))', '起用日期没填或认不出来（写成 2026-10-01）'),
            (f'{tr(c("route"))}=""', '线路没选'),
            (f'{c("route_i")}=0', '线路不在④线路'),
            (f'OR({",".join(nonnum(c(k)) for k in ("rate", "wage", "load", "unload"))})', '运价、工资、装车费、卸车费要填数字'),
            (f'COUNTIFS(${C["route_i"]}${DJ0}:{C["route_i"]}{i},{c("route_i")},${C["date_u"]}${DJ0}:{C["date_u"]}{i},{c("date_u")})>1',
             '同一条线路同一个起用日期写了两行（数会加起来）'),
        ], empty_if=f'NOT({ok})'))
        helper(ws, i, C['err'], err_flag(c('tip')), INT)
    dv(ws, '=L_线路', f'{C["route"]}{DJ0}:{C["route"]}{DJ1}')
    tip_rules(ws, C['tip'], DJ0, DJ1)
    for k in DJ_HID:
        ws.column_dimensions[C[k]].hidden = True


def _jc_lists(ws):
    """结算对象（平台、商户、没有商户的线路）、已结清金额（实收登记）、司机清单"""
    head(ws, 4, JHc['obj'], '结算对象', helper=True)
    head(ws, 4, JHc['obj_type'], '类型', helper=True)
    head(ws, 4, JHc['obj_done'], '按先后分的收款：结清', helper=True)
    head(ws, 4, JHc['obj_cash'], '按先后分的收款：实收', helper=True)
    head(ws, 4, JHc['drv'], '司机', helper=True)
    mi = lambda r: f"${JHc['misc']}${r}"
    n1, n2, n3 = mi(8), mi(9), mi(10)
    pl = rng(JC, JSc['lst'], JS0, JS1)
    ml = rng(JC, XLc['mlst'], XL0, XL1)
    rl = rng(JC, XLc['rlst'], XL0, XL1)
    for i in range(OB0, OB1 + 1):
        j = i - OB0 + 1
        helper(ws, i, JHc['obj'], f'=IF({j}<={n1},INDEX({pl},{j})&"",IF({j}<={n1}+{n2},INDEX({ml},{j}-{n1})&"",'
                                  f'IF({j}<={n1}+{n2}+{n3},INDEX({rl},{j}-{n1}-{n2})&"","")))')
        helper(ws, i, JHc['obj_type'], f'=IF({j}<={n1},"平台",IF({j}<={n1}+{n2},"商户",IF({j}<={n1}+{n2}+{n3},"线路","")))')
        helper(ws, i, JHc['obj_done'], f'=SUMIFS({ss("done")},{ss("obj_i")},{j},{ss("pool")},1)', NUM2)
        helper(ws, i, JHc['obj_cash'], f'=SUMIFS({ss("cash")},{ss("obj_i")},{j},{ss("pool")},1)+'
                                       f'SUMIFS({ss("fuel")},{ss("obj_i")},{j},{ss("pool")},1)', NUM2)
    for i in range(DR0, DR1 + 1):
        j = i - DR0 + 1
        helper(ws, i, JHc['drv'], f'=IFERROR(INDEX({ys("driver")},MATCH({j},{ys("drv_k")},0))&"","")')
    for k in ('obj', 'obj_type', 'obj_done', 'obj_cash', 'drv', 'misc'):
        ws.column_dimensions[JHc[k]].hidden = True
