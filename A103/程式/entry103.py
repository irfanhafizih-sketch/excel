"""Build A103-1_录入本.xlsx (entry book) for a transport company (焦煤、钢材；燃油车、电动车约 1,000 台):
填写说明, 基础资料 (settings, 成本项目的结算单位, 货物＋旺季, 20 fund accounts, 能源价格 by date, 收支类别, 期初), 线路 (km, load,
standard costs per trip, 旺季), 运价调整 (new rates from a date), 车辆 (fixed monthly costs, depreciation), 运输统计 (one row per day or
batch × route × 运力, light-green defaults from the route), 资金台帐 (every account mixed, running balance), 费用登记 (bills owed), 客户,
供应商. The report book (A103-2) adds everything up for the year / month picked on its 首页."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.utils import column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout103 import *
from presets103 import *
from calc103 import esc, tr, idx, ym, chain, pct, norm_months, cumdep, dep_in
import guide103

DATE_CN = 'yyyy"年"m"月"d"日"'
GEN = 'General'
PCT1 = '0.0%'
NUM1 = '#,##0.0;[Red]-#,##0.0;"-"'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over


def q(sheet):
    return f"'{sheet}'!"


MSGS = ['']
ENTRY_PRINT = {}


def code(msg):
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


def codechain(pairs, empty_if=None):
    """nested IF that returns a message number; the text is looked up in 提示 (keeps the big sheets small)."""
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(msg)},{f})'
    look = f'INDEX(提示,1+{f})&""'
    return f'=IF({empty_if},"",{look})' if empty_if else '=' + look


def tip_rules(ws, colref, r0, r1):
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')


def err_flag(tipref):
    return f'=IF(AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（"),1,0)'


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
NUM_MSG = '金额、数量要填数字'


def notnum(*cells):
    return 'OR(' + ','.join(f'AND({tr(x)}<>"",NOT(ISNUMBER({x})))' for x in cells) + ')'


def dv(ws, formula1, sqref, warn=False, stop=True, msg=None):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = msg or '不在清单里：先到【客户】【供应商】【线路】【车辆】【基础资料】加上，不然汇总表找不到它'
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=64, hdr_h=44, fmts=None):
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
        for r in range(R0, r1 + 1):
            inp(ws, r, cmap[k], None, fmts.get(k))
    return last


def calc_cell(ws, r, c, f, fmt):
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = F_INPUT, FILL_CALC, BORDER
    cell.number_format = fmt
    return cell


def put(ws, r, cmap, f, hidden, fmts=None):
    fmts = fmts or {}
    for k, v in f.items():
        if k in hidden:
            helper(ws, r, cmap[k], v, fmts.get(k, INT))
        else:
            auto(ws, r, cmap[k], v, fmts.get(k))


def finish(ws, cmap, hidden, tipcol, r1, last):
    tip_rules(ws, tipcol, R0, r1)
    for k in hidden:
        ws.column_dimensions[cmap[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{r1}'


def print_to_last(ws, used, hc, last, r1):
    """print the header and the rows filled in so far; used = columns that mark a row in use; the last row goes in hc2"""
    t = ws.title
    filled = '&'.join(f'${c}${R0}:${c}${r1}' for c in used)
    helper(ws, 2, hc, f'=MAX({R0},SUMPRODUCT(MAX((LEN({filled})>0)*ROW(${used[0]}${R0}:${used[0]}${r1}))))', INT)
    ENTRY_PRINT[t] = f"'{t}'!$A$3:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${hc}$2)"
    ws.print_title_rows = '3:3'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def datechk(d, du, missing, before=None):
    """checks of a date cell d (du = its helper: the day, 0 when not a date)"""
    out = [(f'AND({tr(d)}<>"",{du}=0)', '日期不对（要填真的日期，例如 2026-10-8）'),
           (f'{du}=0', missing)]
    if before:
        out.append((f'{du}<开账日', before))
    return out


def baddate(d):
    return f'AND({tr(d)}<>"",NOT(ISNUMBER({d})))'


def rate_at(ri, d):
    """运价 of route ri on day d: the latest 运价调整 on or before d, else the route's 起始运价 ("" when none)"""
    k = f'_xlfn.MAXIFS(调价日,调价线路,{ri},调价有效,1,调价日,"<="&{d})'
    base = f'IF(ISNUMBER(INDEX(线路起始运价,{ri})),INDEX(线路起始运价,{ri}),"")'
    return f'IF({k}=0,{base},SUMIFS(调价,调价线路,{ri},调价日,{k},调价首个,1))'


def price_at(t, d):
    """油价 (t=1) / 电价 (t=2) on day d from 【基础资料】能源价格 ("" when none)"""
    has, val = ('有油价', '油价') if t == 1 else ('有电价', '电价')
    k = f'_xlfn.MAXIFS(价日,{has},1,价日,"<="&{d})'
    return f'IF({k}=0,"",SUMIFS({val},价日,{k},{has},1))'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    guide103.entry_guide(s[TX])
    _jc(s[JC])
    _xl(s[XL])
    _yj(s[YJ])
    _cl(s[CL])
    _ys(s[YS])
    _zj(s[ZJ])
    _fy(s[FY])
    _kh(s[KH])
    _gy(s[GY])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    names = {'提示': f"{q(MSG)}$A$2:$A$400"}
    for i, nm_ in enumerate(HSET):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    for k, _, _ in UNIT_ITEMS:
        names[f'U_{k}'] = f"{q(JC)}${UNc['idx']}${UNR[k]}"
        names[f'T_{k}'] = f"{q(JC)}${JT}${UNR[k]}"
    names.update({
        '货物': rng(JC, HWc['name'], HW0, HW1), '货物旺季': rng(JC, HWc['pk'], HW0, HW1),
        '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '价日': rng(JC, EPc['date_u'], EP0, EP1), '有油价': rng(JC, EPc['hf'], EP0, EP1), '有电价': rng(JC, EPc['he'], EP0, EP1),
        '油价': rng(JC, EPc['diesel'], EP0, EP1), '电价': rng(JC, EPc['power'], EP0, EP1),
        '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, CATc['tc'], CAT0, CAT1), '类别损益码': rng(JC, CATc['pc'], CAT0, CAT1),
        '客户': rng(KH, KHc['name'], R0, KH1), '客户账期': rng(KH, KHc['term_u'], R0, KH1),
        '供应商': rng(GY, GYc['name'], R0, GY1),
        '车辆键': rng(CL, CLc['key'], R0, CL1), '车辆池': rng(CL, CLc['pool'], R0, CL1),
        '调价日': rng(YJ, YJc['date_u'], R0, YJ1), '调价线路': rng(YJ, YJc['route_i'], R0, YJ1), '调价': rng(YJ, YJc['rate'], R0, YJ1),
        '调价有效': rng(YJ, YJc['ok'], R0, YJ1), '调价首个': rng(YJ, YJc['first'], R0, YJ1),
    })
    for k, n_ in (('name', '线路'), ('ok', '线路有效'), ('cus', '线路客户'), ('kmt', '线路每趟公里'), ('cf_u', '线路油耗'), ('ce_u', '线路电耗'),
                  ('tollf', '线路燃过路'), ('te_u', '线路电过路'), ('pay', '线路提成'), ('load', '线路装卸'), ('info', '线路信息费'),
                  ('rate', '线路起始运价'), ('pk', '线路旺季'), ('cap', '线路载重'), ('state', '线路状态')):
        names[n_] = rng(XL, XLc[k], R0, XL1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_货物': dyn(JC, HWc['name'], HW0, HW1), 'L_客户': dyn(KH, KHc['name'], R0, KH1),
                  'L_供应商': dyn(GY, GYc['name'], R0, GY1), 'L_线路': dyn(XL, XLc['name'], R0, XL1),
                  'L_车辆': dyn(CL, CLc['plate'], R0, CL1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'U')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐，用月初 1 号）和期初：资金账户的期初余额、【客户】期初应收、【供应商】期初应付'
             '（油卡里还有钱填负数）、【车辆】开账前买的车的原值和开账前已提折旧，再填下面「期初余额」的其他几项，开账未分配利润自动倒算。'
             '成本项目的结算单位：运输统计的油费、电费、过路费、司机提成…和车辆表的保险、底薪…都自动记到这个单位的应付，付钱时资金台帐「供应商」填它。'
             '货物的旺季月份写成 1,2,3,10 这样；油价、电价变了在能源价格加一行（起用日期、新价格）。收支类别的「类型」决定资金台帐怎么算，'
             '费用、其他收入类要选损益表项目。', 'U', height=78)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 52, 'B': 18, 'C': 2, 'D': 14, 'E': 30, 'F': 16, 'G': 34, 'H': 2, 'I': 14, 'J': 11, 'K': 14, 'L': 16, 'M': 24,
                'N': 14, 'O': 30, 'P': 2, 'Q': 13, 'R': 11, 'S': 13, 'T': 46, 'U': 30})
    section(ws, 3, '设置', 'A')
    section(ws, 3, '成本项目的结算单位（自动记应付）', 'D')
    section(ws, 3, '资金账户（最多 20 个）', 'I')
    section(ws, 3, '收支类别（资金台帐、费用登记分类用）', 'Q')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'asof'):
            c.number_format = DATE_CN
        elif k == 'res':
            c.number_format = PCT1
        elif k in ('kmf', 'kme', 'ohv'):
            c.number_format = '#,##0'
        ws.row_dimensions[row].height = 30 if len(SET_LABELS[k]) > 25 else 18
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = OPEN_DATE
    dv(ws, ','.join(ALLOC), f'B{SET["alloc"]}')
    dv(ws, '收入,公里,趟数,吨数', f'B{SET["ohal"]}')
    b = lambda k: f'$B${SET[k]}'
    helpers = [f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))',
               f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())',
               f'={ym(HC + "5")}', f'={ym(HC + "6")}',
               f'=IF(N({b("term")})>0,{b("term")},30)',
               f'={chain(tr(b("alloc")), ALLOC, "1")}',
               f'={chain(tr(b("ohal")), ALLOC, "4")}',
               f'=IF(N({b("kmf")})>0,{b("kmf")},10000)', f'=IF(N({b("kme")})>0,{b("kme")},8000)',
               f'=IF(N({b("consf")})>0,{b("consf")},32)', f'=IF(N({b("conse")})>0,{b("conse")},140)',
               f'={pct(b("res"))}',
               f'=IF(N({b("lifef")})>0,{b("lifef")},48)', f'=IF(N({b("lifee")})>0,{b("lifee")},60)',
               f'=N({b("ohv")})']
    helper(ws, 4, HC, '自动（别改）')
    for i, f in enumerate(helpers):
        helper(ws, 5 + i, HC, f, DATE if i < 2 else (PCT1 if i == 11 else INT))
    # 期初余额（其他）
    section(ws, 20, '期初余额（开账那天；账户、客户、供应商、车辆以外的）', 'A')
    for k, row in OPEN0.items():
        plain(ws, row, 'A', OPEN_LABELS[k], wrap=True)
        if k != 'o_re':
            inp(ws, row, 'B', None, MONEY)
    zz = lambda sh, c, r0, r1: rng(sh, c, r0, r1)
    nbv0 = (f'SUMIFS({zz(CL, CLc["cost"], R0, CL1)},{zz(CL, CLc["aok"], R0, CL1)},1,{zz(CL, CLc["newv"], R0, CL1)},0)'
            f'-SUMIFS({zz(CL, CLc["pu"], R0, CL1)},{zz(CL, CLc["aok"], R0, CL1)},1,{zz(CL, CLc["newv"], R0, CL1)},0)')
    auto(ws, OPEN0['o_re'], 'B', (f'=ROUND(SUM({rng(JC, ACCc["open"], ACC0, ACC1)})+SUM({zz(KH, KHc["open"], R0, KH1)})'
                                 f'-SUM({zz(GY, GYc["open"], R0, GY1)})+{nbv0}+N(B{OPEN0["o_ar"]})-N(B{OPEN0["o_ap"]})'
                                 f'-N(B{OPEN0["o_loan"]})-N(B{OPEN0["o_cap"]}),2)'), MONEY)
    # 成本项目的结算单位
    heads(ws, 4, UNc['item'], ['成本项目', '来自', '结算单位（供应商）', '提示'], height=30)
    helper(ws, 4, UNc['idx'], '单位序')
    helper(ws, 4, JT, '到截止日')
    ys = lambda k: rng(YS, YSc[k], R0, YS1)
    cl = lambda k: rng(CL, CLc[k], R0, CL1)
    for k, label, src in UNIT_ITEMS:
        rr = UNR[k]
        auto(ws, rr, UNc['item'], label)
        auto(ws, rr, UNc['src'], src)
        inp(ws, rr, UNc['unit'], UNITS.get(k))
        u = f'{UNc["unit"]}{rr}'
        helper(ws, rr, UNc['idx'], '=' + idx(u, '供应商'), INT)
        auto(ws, rr, UNc['tip'], codechain([
            (f'{tr(u)}=""', '要选结算单位（这项成本自动记到谁的应付）'),
            (f'{UNc["idx"]}{rr}=0', '结算单位不在【供应商】表'),
        ]))
        if k == 'fuel':
            t = f'=SUMIFS({ys("ecost")},{ys("t")},"<>2",{ys("ok")},1,{ys("date_u")},"<="&截止)'
        elif k == 'elec':
            t = f'=SUMIFS({ys("ecost")},{ys("t")},2,{ys("ok")},1,{ys("date_u")},"<="&截止)'
        elif k in ('toll', 'pay', 'load', 'info'):
            t = f'=SUMIFS({ys(k)},{ys("ok")},1,{ys("date_u")},"<="&截止)'
        elif k in ('base', 'ins', 'gps', 'oth'):
            t = f'=SUMPRODUCT({cl(k)},{cl("fm")})'
        else:
            t = 0
        helper(ws, rr, JT, t, MONEY)
        ws.row_dimensions[rr].height = 18
    dv(ws, '=L_供应商', f'{UNc["unit"]}{UN0}:{UNc["unit"]}{UN0 + len(UNIT_ITEMS) - 1}', warn=True)
    tip_rules(ws, UNc['tip'], UN0, UN0 + len(UNIT_ITEMS) - 1)
    # 货物
    section(ws, HW0 - 2, '货物（最多 10 种）', 'D')
    heads(ws, HW0 - 1, HWc['name'], ['货物', '旺季月份\n（1,2,3,10 这样）', '备注', '提示'], height=36)
    helper(ws, HW0 - 1, HWc['pk'], '旺季(用)')
    for i in range(HW0, HW1 + 1):
        p = CARGOS[i - HW0] if i - HW0 < len(CARGOS) else (None,) * 3
        for k, v in zip(['name', 'peak', 'note'], p):
            c = inp(ws, i, HWc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        a, pk = f'{HWc["name"]}{i}', f'{HWc["pk"]}{i}'
        helper(ws, i, HWc['pk'], '=' + norm_months(f'{HWc["peak"]}{i}'), None)
        ok_m = f'SUMPRODUCT(ISNUMBER(FIND(","&ROW($1:$12)&",",{pk}))*1)=LEN({pk})-LEN(SUBSTITUTE({pk},",",""))-1'
        ws.row_dimensions[i].height = 30
        auto(ws, i, HWc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${HWc["name"]}${HW0}:{HWc["name"]}{i},{esc(a)})>1', '货物重复（只认第一个）'),
            (f'AND({pk}<>"",NOT({ok_m}))', '旺季月份写成 1,2,3,10 这样（1～12，用逗号隔开）'),
            (f'{pk}=""', '注意：没填旺季月份（保本分析的「旺季实际」算不出来）'),
        ], empty_if=f'{a}=""'))
    tip_rules(ws, HWc['tip'], HW0, HW1)
    # 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '类型', '期初余额（开账那天）', '账号', '备注', '当前余额\n（到截止日）', '提示'], height=36)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'type', 'open', 'no', 'note'], p):
            inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("date_u")},"<="&截止)'
                                f'-SUMIFS({zj("net")},{zj("peer_i")},{j},{zj("date_u")},"<="&截止),2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ACCc["name"]}${ACC0}:{ACCc["name"]}{i},{esc(a)})>1', '账户名称重复（台帐只算在第一个）'),
            (notnum(f'{ACCc["open"]}{i}'), '期初余额要填数字'),
            (f'{ACCc["type"]}{i}=""', '注意：类型没选'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 能源价格
    section(ws, EP0 - 2, '能源价格（油价、电价变了就加一行；运输统计按日期取当天的价）', 'I')
    heads(ws, EP0 - 1, EPc['date'], ['起用日期', '柴油\n（元/升）', '电\n（元/度）', '备注', '提示'], height=36)
    for k, h in (('date_u', '日期(用)'), ('hf', '有油价'), ('he', '有电价')):
        helper(ws, EP0 - 1, EPc[k], h)
    for i in range(EP0, EP1 + 1):
        p = ENERGY[i - EP0] if i - EP0 < len(ENERGY) else (None,) * 4
        for k, v in zip(['date', 'diesel', 'power', 'note'], p):
            inp(ws, i, EPc[k], v, DATE_CN if k == 'date' else ('0.00' if k in ('diesel', 'power') else None))
        c = lambda k: f'{EPc[k]}{i}'
        du = c('date_u')
        helper(ws, i, EPc['date_u'], f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)', DATE)
        for hk, vk in (('hf', 'diesel'), ('he', 'power')):
            prev = (f',COUNTIFS(${EPc["date_u"]}${EP0}:{EPc["date_u"]}{i - 1},{du},${EPc[hk]}${EP0}:{EPc[hk]}{i - 1},1)=0'
                    if i > EP0 else '')
            helper(ws, i, EPc[hk], f'=IF(AND({du}>0,ISNUMBER({c(vk)}){prev}),1,0)', INT)
        dup = (f'OR(AND(ISNUMBER({c("diesel")}),{c("hf")}=0),AND(ISNUMBER({c("power")}),{c("he")}=0))')
        auto(ws, i, EPc['tip'], codechain([
            (f'AND({tr(c("date"))}<>"",{du}=0)', '日期不对（要填真的日期，例如 2026-10-8）'),
            (f'{du}=0', '没填起用日期'),
            (notnum(c('diesel'), c('power')), '价格要填数字'),
            (f'AND(NOT(ISNUMBER({c("diesel")})),NOT(ISNUMBER({c("power")})))', '没填价格'),
            (dup, '注意：同一天已经有这个价格了（只认上面那个）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("diesel"))}="",{tr(c("power"))}="")'))
    tip_rules(ws, EPc['tip'], EP0, EP1)
    # 收支类别
    heads(ws, 4, CATc['name'], ['收支类别', '类型', '损益表项目\n（费用、其他收入类）', '说明', '提示'], height=36)
    helper(ws, 4, CATc['tc'], '类型码')
    helper(ws, 4, CATc['pc'], '损益码')
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 4
        for k, v in zip(['name', 'type', 'pl', 'note'], p):
            c = inp(ws, i, CATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        tc, pc = f'{CATc["tc"]}{i}', f'{CATc["pc"]}{i}'
        helper(ws, i, CATc['tc'], f'=IF({a}="",0,{chain(tr(CATc["type"] + str(i)), CAT_TYPES)})', INT)
        helper(ws, i, CATc['pc'], f'={chain(tr(CATc["pl"] + str(i)), PL_ITEMS)}', INT)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${CATc["name"]}${CAT0}:{CATc["name"]}{i},{esc(a)})>1', '类别重复（只认第一个）'),
            (f'{tc}=0', '类型要选（收运费、付供应商款、费用、其他收入、借款、股东投入、分红、内部转账、往来、卖车收款）'),
            (f'AND({tr(CATc["pl"] + str(i))}<>"",{pc}=0)', '损益表项目从下拉选'),
            (f'AND(OR({tc}=3,{tc}=4),{pc}=0)', '费用、其他收入类要选损益表项目'),
            (f'AND({tc}<>3,{tc}<>4,{pc}>0)', '注意：这个类型不算利润，损益表项目不用填'),
        ], empty_if=f'{a}=""'))
        ws.row_dimensions[i].height = 30 if len(p[3] or '') > 24 else 18
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'{CATc["pl"]}{CAT0}:{CATc["pl"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    for c in (HC, UNc['idx'], HWc['pk'], EPc['date_u'], EPc['hf'], EPc['he'], CATc['tc'], CATc['pc'], JT):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 线路
def _xl(ws):
    C = XLc
    last = list_sheet(ws, XL_SPEC, C, XL_INPUT, XL_HIDDEN, XL1, f'{CO} · 线路（一条线路一行）',
                      '一条线路一行（同一个起点、终点、货物）：线路名称（运输统计、运价调整都选它）、货物、默认客户、重载公里（单程）、回程公里（空着＝跟重载一样，'
                      '空车回来也要算）、标准载重、起始运价（元/吨；以后改价在【运价调整】加一行）。每趟的标准成本：百公里油耗、电耗（空着＝【基础资料】默认）、'
                      '燃油车和电动车的过路费、司机提成、装卸费、信息费及其他——运输统计按这些自动带（淡绿，可以按实际改）。旺季月份空着＝按货物；'
                      '旺季每车每月趟数（淡绿）＝【基础资料】每车每月能跑的公里÷每趟公里，按实际改，保本分析用。不跑了状态选「停用」（别删行）。',
                      {'name': 16, 'src': 10, 'dst': 10, 'cargo': 7, 'cus': 12, 'km1': 9, 'km2': 9, 'cap': 9, 'rate': 9, 'consf': 10,
                       'conse': 10, 'tollf': 9, 'tolle': 10, 'pay': 9, 'load': 8, 'info': 9, 'peak': 12, 'tf': 11, 'te': 11, 'state': 7,
                       'note': 14, 'kmt': 9, 'now': 9, 'tip': 40},
                      'B4', TAB_BLUE, note_h=78, hdr_h=58,
                      fmts={'km1': NUM1, 'km2': NUM1, 'cap': NUM1, 'rate': MONEY, 'consf': NUM1, 'conse': NUM1, 'tollf': MONEY,
                            'tolle': MONEY, 'pay': MONEY, 'load': MONEY, 'info': MONEY, 'tf': NUM1, 'te': NUM1})
    for r in range(R0, XL1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = c('name')
        used = f'{tr(n)}<>""'
        calc_cell(ws, r, C['tf'], f'=IF(AND({used},N({c("kmt")})>0),ROUND(月公里燃/{c("kmt")},1),"")', NUM1)
        calc_cell(ws, r, C['te'], f'=IF(AND({used},N({c("kmt")})>0),ROUND(月公里电/{c("kmt")},1),"")', NUM1)
        pk = c('pk')
        ok_m = f'SUMPRODUCT(ISNUMBER(FIND(","&ROW($1:$12)&",",{pk}))*1)=LEN({pk})-LEN(SUBSTITUTE({pk},",",""))-1'
        f = {
            'first': f'=IF({tr(n)}="",0,IF(MATCH({esc(n)},${C["name"]}${R0}:${C["name"]}${XL1},0)={i},1,0))',
            'ok': f'=IF(AND({tr(n)}<>"",{c("first")}=1),1,0)',
            'cargo_i': '=' + idx(c('cargo'), '货物'),
            'cus_i': '=' + idx(c('cus'), '客户'),
            'cf_u': f'=IF(N({c("consf")})>0,{c("consf")},油耗默认)',
            'ce_u': f'=IF(N({c("conse")})>0,{c("conse")},电耗默认)',
            'te_u': f'=IF(ISNUMBER({c("tolle")}),{c("tolle")},N({c("tollf")}))',
            'pk': (f'=IF({tr(c("peak"))}<>"",{norm_months(c("peak"))},IF({c("cargo_i")}>0,INDEX(货物旺季,{c("cargo_i")})&"",""))'),
            'len': f'=LEN({tr(n)})',
            'kmt': f'=IF({used},N({c("km1")})+IF(ISNUMBER({c("km2")}),{c("km2")},N({c("km1")})),"")',
            'now': f'=IF({c("ok")}=0,"",{rate_at(i, "截止")})',
        }
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'{c("first")}=0', '线路名称重复（只认第一个）'),
            (f'{tr(c("cargo"))}=""', '没选货物'),
            (f'{c("cargo_i")}=0', '货物不在【基础资料】的货物表'),
            (notnum(c('km1'), c('km2'), c('cap'), c('rate'), c('consf'), c('conse'), c('tollf'), c('tolle'), c('pay'), c('load'),
                    c('info'), c('tf'), c('te')), NUM_MSG),
            (f'N({c("km1")})<=0', '没填重载公里'),
            (f'NOT(ISNUMBER({c("rate")}))', '没填起始运价（元/吨）'),
            (f'AND({tr(c("cus"))}<>"",{c("cus_i")}=0)', '默认客户不在【客户】表'),
            (f'AND({tr(c("peak"))}<>"",NOT({ok_m}))', '旺季月份写成 1,2,3,10 这样（1～12，用逗号隔开）'),
            (f'AND({tr(c("state"))}<>"",{tr(c("state"))}<>"停用")', '状态只选「停用」或空着'),
            (f'{tr(c("cus"))}=""', '注意：没填默认客户（运输统计要自己填客户）'),
            (f'N({c("cap")})<=0', '注意：没填标准载重（保本分析算不了每趟收入）'),
            (f'{pk}=""', '注意：没有旺季月份（货物表也没填），保本分析的「旺季实际」算不出来'),
        ], empty_if=f'{tr(n)}=""')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, XL_HIDDEN, {'kmt': NUM1, 'now': MONEY, 'pk': None, 'cf_u': NUM1, 'ce_u': NUM1, 'te_u': MONEY})
    finish(ws, C, XL_HIDDEN, C['tip'], XL1, last)
    print_to_last(ws, [C['name']], C['err'], last, XL1)
    dv(ws, '=L_货物', f'{C["cargo"]}{R0}:{C["cargo"]}{XL1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{XL1}', warn=True)
    dv(ws, '停用', f'{C["state"]}{R0}:{C["state"]}{XL1}')


# ===================================================================== 运价调整
def _yj(ws):
    C = YJc
    last = list_sheet(ws, YJ_SPEC, C, YJ_INPUT, YJ_HIDDEN, YJ1, f'{CO} · 运价调整（线路改价）',
                      '线路改运价就加一行：起用日期、线路、新运价（元/吨）。运输统计按日期取当天的运价：这一天以前最近的那次调整，没有调整过就按【线路】的起始运价。'
                      '同一条线路同一天只留一行（多的只认上面那个）。不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'route': 18, 'rate': 12, 'note': 30, 'tip': 40}, 'A4', TAB_BLUE, note_h=48,
                      fmts={'date': DATE_CN, 'rate': MONEY})
    for r in range(R0, YJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        prev = (f'COUNTIFS(${C["route_i"]}${R0}:{C["route_i"]}{r - 1},{c("route_i")},${C["date_u"]}${R0}:{C["date_u"]}{r - 1},'
                f'{c("date_u")},${C["ok"]}${R0}:{C["ok"]}{r - 1},1)=0' if r > R0 else 'TRUE')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'route_i': f'=IF({tr(c("route"))}="",0,IFERROR(MATCH({esc(tr(c("route")))},线路,0),0))',
            'ok': f'=IF(AND({c("date_u")}>0,{c("route_i")}>0,ISNUMBER({c("rate")})),1,0)',
            'first': f'=IF({c("ok")}=0,0,IF({prev},1,0))',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填起用日期') + [
            (f'{tr(c("route"))}=""', '没填线路'),
            (f'{c("route_i")}=0', '线路不在【线路】表'),
            (notnum(c('rate')), NUM_MSG),
            (f'NOT(ISNUMBER({c("rate")}))', '没填新运价'),
            (f'{c("first")}=0', '注意：这条线路这一天已经有运价了（只认上面那个）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("route"))}="",{tr(c("rate"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, YJ_HIDDEN, {'date_u': DATE})
    finish(ws, C, YJ_HIDDEN, C['tip'], YJ1, last)
    print_to_last(ws, [C['date'], C['route']], C['err'], last, YJ1)
    dv(ws, '=L_线路', f'{C["route"]}{R0}:{C["route"]}{YJ1}')


# ===================================================================== 车辆
def _cl(ws):
    C = CLc
    last = list_sheet(ws, CL_SPEC, C, CL_INPUT, CL_HIDDEN, CL1, f'{CO} · 车辆（一台车一行）',
                      '一台车一行：车牌号、能源类型（燃油／电动）、归属（自有、融资租赁、挂靠）。每月的固定费用（保险、融资利息、GPS及管理费、司机底薪、其他）'
                      '从启用那个月（空着＝购置那个月）算到停用（或处置）那个月，自动记到【基础资料】设的结算单位（融资利息记「购车／融资单位」）。'
                      '折旧：原值×(1－残值率)÷折旧月数，从购置的下个月起提，提满为止（最后一个月放尾差）；开账前买的车，开账前已提折旧（淡绿）按月数自动算，'
                      '有实际数就改填。开账以后买的车，原值自动记购车／融资单位的应付（付钱在资金台帐付给它）。卖了、报废填处置日期和处置价款（收钱记「卖车收款」）。'
                      '挂靠车的车主自己出车辆的费用，它的趟次在运输统计记「外协车」。',
                      {'plate': 11, 'et': 9, 'model': 9, 'own': 11, 'team': 8, 'buy': 15, 'start': 15, 'cost': 12, 'res': 7, 'life': 7,
                       'pre': 12, 'ins': 9, 'int': 9, 'gps': 9, 'base': 9, 'oth': 9, 'unit': 12, 'stop': 15, 'disp': 15, 'dprice': 11,
                       'note': 12, 'dep': 10, 'fix': 11, 'cum': 12, 'nbv': 12, 'status': 7, 'tip': 40},
                      'B4', TAB_BLUE, note_h=92, hdr_h=58,
                      fmts={'buy': DATE_CN, 'start': DATE_CN, 'cost': MONEY, 'res': PCT1, 'life': GEN, 'pre': MONEY, 'ins': MONEY,
                            'int': MONEY, 'gps': MONEY, 'base': MONEY, 'oth': MONEY, 'stop': DATE_CN, 'disp': DATE_CN, 'dprice': MONEY})
    for r in range(R0, CL1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        key = c('key')
        calc_cell(ws, r, C['pre'], f'=IF(OR({c("aok")}=0,{c("newv")}=1),"",{c("pa")})', MONEY)
        ymo = lambda x: f'IF(ISNUMBER({c(x)}),{ym(c(x))},0)'
        cd = lambda x: cumdep(x, c('pu'), c('D'), c('s0'), c('last'), c('dm'), c('R'), c('adj'))
        f = {
            'key': f'={tr(c("plate"))}',
            'first': f'=IF({key}="",0,IF(MATCH({esc(key)},${C["key"]}${R0}:${C["key"]}${CL1},0)={i},1,0))',
            't': f'={chain(tr(c("et")), ETYPES)}',
            'o': f'={chain(tr(c("own")), OWNS)}',
            'dm': f'=IF(ISNUMBER({c("disp")}),{ym(c("disp"))},{BIG})',
            'pm': f'={ymo("buy")}',
            'ok': f'=IF(AND({key}<>"",{c("first")}=1,{c("t")}>0,{c("o")}>0,{c("dm")}>=开账月),1,0)',
            'pool': f'=IF({c("ok")}=0,0,IF({c("o")}=3,3,{c("t")}))',
            'vu': f'=IF({tr(c("unit"))}="",U_int,IFERROR(MATCH({esc(tr(c("unit")))},供应商,0),0))',
            'vb': f'=IF({tr(c("unit"))}="",U_veh,IFERROR(MATCH({esc(tr(c("unit")))},供应商,0),0))',
            'sm': f'=IF(ISNUMBER({c("start")}),{ym(c("start"))},IF({c("pm")}>0,{c("pm")},开账月))',
            'em': f'=MIN(IF(ISNUMBER({c("stop")}),{ym(c("stop"))},{BIG}),{c("dm")})',
            'aok': f'=IF(AND({c("ok")}=1,N({c("cost")})>0,{c("pm")}>0),1,0)',
            'newv': f'=IF(AND({c("aok")}=1,{c("pm")}>=开账月),1,0)',
            'bs': f'=IF({c("aok")}=0,0,ROUND(N({c("cost")})*(1-IF(ISNUMBER({c("res")}),{pct(c("res"))},残值率默认)),2))',
            'L': f'=IF(N({c("life")})>0,{c("life")},IF({c("t")}=2,折旧月电,折旧月燃))',
            'D': f'=IF({c("aok")}=0,0,ROUND({c("bs")}/{c("L")},2))',
            'pa': f'=IF(OR({c("aok")}=0,{c("newv")}=1),0,MIN({c("bs")},{c("D")}*MAX(0,开账月-1-{c("pm")})))',
            'pu': f'=IF(OR({c("aok")}=0,{c("newv")}=1),0,N({c("pre")}))',
            's0': f'=IF({c("aok")}=0,{BIG},MAX({c("pm")}+1,开账月))',
            'R': (f'=IF(OR({c("aok")}=0,{c("D")}<=0,{c("bs")}-{c("pu")}<=0.005),0,'
                  f'ROUNDUP(({c("bs")}-{c("pu")})/{c("D")}-0.000001,0))'),
            'last': f'=IF({c("R")}=0,0,{c("s0")}+{c("R")}-1)',
            'adj': f'=IF({c("R")}=0,0,ROUND({c("bs")}-{c("pu")}-{c("D")}*{c("R")},2))',
            'cdisp': f'=IF(OR({c("aok")}=0,{c("dm")}={BIG}),0,{cd(c("dm"))})',
            'fm': f'=IF({c("ok")}=0,0,MAX(0,MIN({c("em")},截止月)-MAX({c("sm")},开账月)+1))',
            'dep': f'=IF({c("aok")}=0,"",{c("D")})',
            'fix': (f'=IF({c("ok")}=0,"",ROUND(IF({c("aok")}=1,{dep_in("截止月", c("D"), c("s0"), c("last"), c("dm"), c("R"), c("adj"))},0)'
                    f'+IF(AND(MAX({c("sm")},开账月)<=截止月,{c("em")}>=截止月),'
                    f'N({c("ins")})+N({c("int")})+N({c("gps")})+N({c("base")})+N({c("oth")}),0),2))'),
            'cum': (f'=IF({c("aok")}=0,"",IF({c("pm")}>截止月,0,IF({c("dm")}<=截止月,{c("cdisp")},ROUND({cd("截止月")},2))))'),
            'nbv': f'=IF({c("aok")}=0,"",IF({c("dm")}<=截止月,0,ROUND(N({c("cost")})-{c("cum")},2)))',
            'status': (f'=IF({c("ok")}=0,"",IF({c("dm")}<=截止月,"已处置",IF(AND(ISNUMBER({c("stop")}),{ymo("stop")}<=截止月),"停用",'
                       f'IF({c("sm")}>截止月,"未启用","在用"))))'),
        }
        f['tip'] = codechain([
            (f'{key}=""', '没填车牌号'),
            (wild(key), WILD_MSG),
            (f'{c("first")}=0', '车牌号重复（只认第一个）'),
            (f'{tr(c("et"))}=""', '没选能源类型（燃油／电动）'),
            (f'{c("t")}=0', '能源类型只选 燃油、电动'),
            (f'{tr(c("own"))}=""', '没选归属（自有／融资租赁／挂靠）'),
            (f'{c("o")}=0', '归属只选 自有、融资租赁、挂靠'),
            (f'OR({baddate(c("buy"))},{baddate(c("start"))},{baddate(c("stop"))},{baddate(c("disp"))})',
             '日期不对（要填真的日期，例如 2026-10-8）'),
            (notnum(c('cost'), c('res'), c('life'), c('pre'), c('ins'), c('int'), c('gps'), c('base'), c('oth'), c('dprice')), NUM_MSG),
            (f'{c("dm")}<开账月', '注意：开账以前就处置了，不用登记（不算）'),
            (f'AND(N({c("cost")})>0,{c("pm")}=0)', '有原值要填购置日期（折旧从购置的下个月起提）'),
            (f'AND({tr(c("unit"))}<>"",IFERROR(MATCH({esc(tr(c("unit")))},供应商,0),0)=0)', '购车／融资单位不在【供应商】表'),
            (f'AND({c("newv")}=1,{c("vb")}=0)', '开账以后买的车要填购车／融资单位（或者【基础资料】设购车款的结算单位）'),
            (f'AND(ISNUMBER({c("dprice")}),NOT(ISNUMBER({c("disp")})))', '填了处置价款要填处置日期'),
            (f'{c("em")}<{c("sm")}', '停用（处置）日期早于启用日期'),
            (f'AND({c("aok")}=1,{c("newv")}=0,{c("pu")}>{c("bs")}+0.005)', '开账前已提折旧比原值×(1－残值率)还多'),
            (f'AND({c("newv")}=1,ISNUMBER({c("pre")}))', '注意：开账以后买的车不用填开账前已提（不算）'),
            (f'AND(ISNUMBER({c("disp")}),NOT(ISNUMBER({c("dprice")})))', '注意：没填处置价款（按 0 算）'),
            (f'AND({c("o")}=3,N({c("cost")})>0)', '注意：挂靠车一般不算公司的资产（原值空着）'),
        ], empty_if=f'AND({key}="",{tr(c("et"))}="",{tr(c("own"))}="",{tr(c("cost"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CL_HIDDEN, {'dep': MONEY, 'fix': MONEY, 'cum': MONEY, 'nbv': MONEY, 'key': None, 'bs': MONEY, 'D': MONEY,
                                    'pa': MONEY, 'pu': MONEY, 'adj': MONEY, 'cdisp': MONEY})
    finish(ws, C, CL_HIDDEN, C['tip'], CL1, last)
    print_to_last(ws, [C['plate']], C['err'], last, CL1)
    dv(ws, ','.join(ETYPES), f'{C["et"]}{R0}:{C["et"]}{CL1}')
    dv(ws, ','.join(OWNS), f'{C["own"]}{R0}:{C["own"]}{CL1}')
    dv(ws, '=L_供应商', f'{C["unit"]}{R0}:{C["unit"]}{CL1}', warn=True)


# ===================================================================== 运输统计
def _ys(ws):
    C = YSc
    last = list_sheet(ws, YS_SPEC, C, YS_INPUT, YS_HIDDEN, YS1, f'{CO} · 运输统计（一天（或一批）× 一条线路 × 一种运力 记一行）',
                      '车多，不一趟一趟记：同一天（或同一批、一周）同一条线路、同一种运力（燃油车、电动车、外协车）的合起来记一行：日期、线路、运力、趟数、吨数。'
                      '淡绿格按【线路】自动带，有实际数就直接改填：客户（线路的默认客户）、运价（当天的运价，看【运价调整】）、运费收入＝吨数×运价、'
                      '公里＝趟数×每趟公里、油耗／电耗＝公里×百公里能耗、油价／电价（【基础资料】能源价格）、油费／电费、过路费、司机提成、装卸费、信息费及其他'
                      '（每趟的标准×趟数）。外协车（外协、挂靠车）填外协运费和外协单位，油费、过路费、提成不用填。这些成本自动记到【基础资料】设的结算单位的应付，'
                      '运费收入记客户的应收。不要在中间插行，在下面空行接着填。',
                      {'date': 15, 'route': 15, 'vt': 11, 'cus': 12, 'trips': 7, 'tons': 10, 'rate': 9, 'rev': 12, 'km': 10, 'qty': 11,
                       'ep': 9, 'ecost': 11, 'toll': 10, 'pay': 10, 'load': 9, 'info': 9, 'outs': 12, 'ou': 12, 'note': 12, 'var': 12,
                       'cm': 12, 'tip': 40},
                      'D4', TAB_ORANGE, note_h=92, hdr_h=44,
                      fmts={'date': DATE_CN, 'trips': GEN, 'tons': QTY, 'outs': MONEY})
    for r in range(R0, YS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ri, t, du = c('route_i'), c('t'), c('date_u')
        trips = c('trips')
        calc_cell(ws, r, C['cus'], f'=IF({ri}=0,"",INDEX(线路客户,{ri})&"")', GEN)
        calc_cell(ws, r, C['rate'], f'=IF(OR({ri}=0,{du}=0),"",{rate_at(ri, du)})', MONEY)
        calc_cell(ws, r, C['rev'], f'=IF(AND(ISNUMBER({c("tons")}),ISNUMBER({c("rate")})),ROUND({c("tons")}*{c("rate")},2),"")', MONEY)
        calc_cell(ws, r, C['km'], f'=IF(OR({ri}=0,NOT(ISNUMBER({trips}))),"",ROUND({trips}*INDEX(线路每趟公里,{ri}),2))', NUM1)
        calc_cell(ws, r, C['qty'], (f'=IF(OR({t}=0,{t}=3,NOT(ISNUMBER({c("km")}))),"",ROUND({c("km")}*IF({t}=1,INDEX(线路油耗,{ri}),'
                                    f'INDEX(线路电耗,{ri}))/100,2))'), NUM1)
        calc_cell(ws, r, C['ep'], f'=IF(OR({t}=0,{t}=3,{du}=0),"",IF({t}=1,{price_at(1, du)},{price_at(2, du)}))', '0.00')
        calc_cell(ws, r, C['ecost'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("ep")})),ROUND({c("qty")}*{c("ep")},2),"")', MONEY)
        per_trip = lambda name: f'IF(OR({ri}=0,NOT(ISNUMBER({trips}))),"",ROUND({trips}*N(INDEX({name},{ri})),2))'
        calc_cell(ws, r, C['toll'], (f'=IF(OR({t}=3,{ri}=0,NOT(ISNUMBER({trips}))),"",ROUND({trips}*N(IF({t}=2,INDEX(线路电过路,{ri}),'
                                     f'INDEX(线路燃过路,{ri}))),2))'), MONEY)
        calc_cell(ws, r, C['pay'], f'=IF({t}=3,"",{per_trip("线路提成")})', MONEY)
        calc_cell(ws, r, C['load'], '=' + per_trip('线路装卸'), MONEY)
        calc_cell(ws, r, C['info'], '=' + per_trip('线路信息费'), MONEY)
        has = f'OR(N({trips})<>0,N({c("tons")})<>0,N({c("rev")})<>0,N({c("outs")})<>0)'
        basis = lambda code_: (f'IF({c("ok")}=0,0,CHOOSE({code_},N({c("km")}),N({trips}),N({c("tons")}),N({c("rev")})))')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'route_i': f'=IF({tr(c("route"))}="",0,IFERROR(MATCH({esc(tr(c("route")))},线路,0),0))',
            't': f'={chain(tr(c("vt")), VTS)}',
            'ok': f'=IF(AND({du}>=开账日,{ri}>0,{t}>0,{has}),1,0)',
            'ym': f'=IF({c("ok")}=0,0,{ym(du)})',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'sup_i': f'=IF({tr(c("ou"))}="",U_outs,IFERROR(MATCH({esc(tr(c("ou")))},供应商,0),0))',
            'pk': f'=IF({c("ok")}=0,0,IF(ISNUMBER(FIND(","&MONTH({du})&",",INDEX(线路旺季,{ri})&"")),1,0))',
            'ab': '=' + basis('分摊码'),
            'ob': '=' + basis('管理分摊码'),
            'rk': f'=IF({c("ok")}=0,0,{ri}*100000+{c("ym")})',
            'rtk': f'=IF({c("ok")}=0,0,({ri}*10+{t})*100000+{c("ym")})',
            'var': f'=IF({c("ok")}=0,"",ROUND({"+".join("N(" + c(k) + ")" for k in YS_COSTS)},2))',
            'cm': f'=IF({c("ok")}=0,"",ROUND(N({c("rev")})-{c("var")},2))',
        }
        cap = f'N(INDEX(线路载重,MAX(1,{ri})))'
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("route"))}=""', '没填线路'),
            (f'{ri}=0', '线路不在【线路】表（新线路先加进去）'),
            (f'{tr(c("vt"))}=""', '没选运力（燃油车／电动车／外协车）'),
            (f'{t}=0', '运力只选 燃油车、电动车、外协车'),
            (notnum(trips, c('tons'), c('rate'), c('rev'), c('km'), c('qty'), c('ep'), c('ecost'), c('toll'), c('pay'), c('load'),
                    c('info'), c('outs')), NUM_MSG),
            (f'{tr(trips)}=""', '没填趟数（补差价的行填 0）'),
            (f'{tr(c("tons"))}=""', '没填吨数'),
            (f'NOT({has})', '趟数、吨数、运费都是 0'),
            (f'NOT(ISNUMBER({c("rate")}))', '没有运价：【线路】填起始运价，或者这里直接填'),
            (f'{tr(c("cus"))}=""', '没填客户（【线路】填默认客户，或者这里直接填）'),
            (f'{c("cus_i")}=0', '客户不在【客户】表（运费记在「客户没对上」）'),
            (f'AND({tr(c("ou"))}<>"",{c("sup_i")}=0)', '外协单位不在【供应商】表'),
            (f'AND({tr(c("ou"))}="",N({c("outs")})<>0,{c("sup_i")}=0)', '外协运费没有结算单位（填外协单位，或者【基础资料】设外协运费的结算单位）'),
            (f'AND(OR({t}=1,{t}=2),NOT(ISNUMBER({c("ep")})))', '注意：没找到当天的油价／电价（【基础资料】能源价格加一行，或者这里直接填）'),
            (f'AND({t}=3,N({c("outs")})=0)', '注意：外协车没填外协运费'),
            (f'AND({t}=3,N({c("ecost")})<>0)', '注意：外协车的油费、电费一般是车主出的'),
            (f'AND({t}<3,N({c("outs")})<>0)', '注意：自己的车填了外协运费'),
            (f'TRIM(INDEX(线路状态,MAX(1,{ri}))&"")="停用"', '注意：这条线路已经停用了'),
            (f'AND(N({trips})>0,{cap}>0,IF(N({trips})>0,N({c("tons")})/N({trips}),0)>{cap}*1.3)', '注意：每趟吨数比标准载重多三成以上，看看吨数、趟数'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("route"))}="",{tr(c("vt"))}="",{tr(trips)}="",{tr(c("tons"))}="",'
                     f'{tr(c("outs"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, YS_HIDDEN, {'date_u': DATE, 'var': MONEY, 'cm': MONEY, 'ab': MONEY, 'ob': MONEY})
    finish(ws, C, YS_HIDDEN, C['tip'], YS1, last)
    print_to_last(ws, [C['date'], C['route'], C['trips']], C['err'], last, YS1)
    dv(ws, '=L_线路', f'{C["route"]}{R0}:{C["route"]}{YS1}')
    dv(ws, ','.join(VTS), f'{C["vt"]}{R0}:{C["vt"]}{YS1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{YS1}', warn=True)
    dv(ws, '=L_供应商', f'{C["ou"]}{R0}:{C["ou"]}{YS1}', warn=True)


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
                      '收运费填「客户」，付钱给油卡、充换电站、ETC、司机工资、维修厂、外协车队、保险、融资租赁公司…填「供应商」（冲应付；油卡充值、预交保费'
                      '会变成预付）。收支类别（淡绿）自动带：填了客户＝收运费、填了供应商＝付供应商款、填了对方账户＝内部转账；别的（管理人员工资、房租、税费、'
                      '直接付的维修费…）从下拉选。车辆的费用填车牌（运力自动带），算到那种车上。账户之间倒钱：转出的账户记一行支出，「对方账户」选转进去的。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 15, 'acct': 12, 'memo': 22, 'inc': 13, 'out': 13, 'bal': 14, 'cus': 13, 'sup': 13, 'cat': 12, 'plate': 10,
                       'vt': 8, 'peer': 11, 'note': 14, 'tip': 40},
                      'D4', TAB_GREEN, note_h=92, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['cat'], f'=IF({tr(c("peer"))}<>"","内部转账",IF({tr(c("cus"))}<>"","收运费",IF({tr(c("sup"))}<>"","付供应商款","")))',
                  GEN)
        calc_cell(ws, r, C['vt'], (f'=IF({c("veh_i")}=0,"",IF(INDEX(车辆池,{c("veh_i")})=0,"",'
                                   f'CHOOSE(INDEX(车辆池,{c("veh_i")}),"燃油车","电动车","外协车")))'), GEN)
        pi = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        ct = c('ct')
        g, h, j = tr(c('cus')), tr(c('sup')), tr(c('peer'))
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户,0),0))',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'pl': f'=IF({c("cat_i")}=0,0,INDEX(类别损益码,{c("cat_i")}))',
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'veh_i': f'=IF({tr(c("plate"))}="",0,IFERROR(MATCH({esc(tr(c("plate")))},车辆键,0),0))',
            'pool': f'={chain(tr(c("vt")), VTS)}',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0)),1,0)',
            'ym': f'=IF({c("ok")}=0,0,{ym(c("date_u"))})',
            'net': f'=IF({c("ok")}=1,N({c("inc")})-N({c("out")}),0)',
            'cls': (f'=IF({c("ok")}=0,0,IF({ct}=0,99,IF(AND({ct}=1,{g}=""),99,IF(AND({ct}=2,{h}=""),99,'
                    f'IF(AND(OR({ct}=3,{ct}=4),{c("pl")}=0),99,IF(AND({ct}=8,{c("peer_i")}=0),99,{ct}))))))'),
            'pe': f'=IF(OR({c("cls")}=3,{c("cls")}=4),-{c("net")},0)',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            (notnum(c('inc'), c('out')), NUM_MSG),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({j}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（管理人员工资、房租、税费…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({ct}=8,{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({c("peer_i")}>0,{ct}<>8)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({ct}=8,OR({g}<>"",{h}<>""))', '内部转账不要填客户、供应商'),
            (f'AND({g}<>"",{h}<>"")', '客户、供应商只填一个'),
            (f'AND({ct}=1,{g}="")', '收运费要填客户'),
            (f'AND({ct}=2,{h}="")', '付供应商款要填供应商（油卡、ETC、司机工资、维修厂…）'),
            (f'AND({g}<>"",{c("cus_i")}=0)', '客户不在【客户】表'),
            (f'AND({h}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表'),
            (f'AND({ct}=1,{h}<>"")', '收运费填了供应商：类别选错了？'),
            (f'AND({ct}=2,{g}<>"")', '付供应商款填了客户：类别选错了？'),
            (f'AND(OR({ct}=3,{ct}=4),{c("pl")}=0)', '这个收支类别没设损益表项目（【基础资料】收支类别）'),
            (f'AND({tr(c("plate"))}<>"",{c("veh_i")}=0)', '车牌不在【车辆】表'),
            (f'AND({tr(c("vt"))}<>"",{c("pool")}=0)', '运力只选 燃油车、电动车、外协车'),
            (f'AND({g}<>"",{ct}<>1)', '注意：只有收运费才冲客户的应收（这一行不冲）'),
            (f'AND({h}<>"",{ct}<>2)', '注意：只有付供应商款才冲应付（这一行不冲）'),
            (f'AND(OR({ct}=3,{ct}=4),OR({c("pl")}=3,{c("pl")}=4),{c("pool")}=0)', '注意：车辆费用没填车牌或运力（跟管理费用一起分到线路）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{c("memo")}="",{tr(c("inc"))}="",{tr(c("out"))}="",{g}="",{h}="",{j}="",'
                     f'{tr(c("plate"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'pe': MONEY})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{ZJ1}', warn=True)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_车辆', f'{C["plate"]}{R0}:{C["plate"]}{ZJ1}', warn=True)
    dv(ws, ','.join(VTS), f'{C["vt"]}{R0}:{C["vt"]}{ZJ1}')
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 费用登记
def _fy(ws):
    C = FYc
    last = list_sheet(ws, FY_SPEC, C, FY_INPUT, FY_HIDDEN, FY1, f'{CO} · 费用登记（发生了还没付的：维修厂月结、轮胎、年检…）',
                      '费用发生了、钱还没付（维修厂、轮胎店月结，年检代办…）记一行：日期、单位（欠谁的，【供应商】表里的）、收支类别（费用或其他收入类）、金额，'
                      '车辆的费用填车牌（运力自动带）。记了就算这个月的费用、记这个单位的应付；付钱时在【资金台帐】付给这个单位（供应商填它），不要再记一次费用。'
                      '对方欠我们的（例如挂靠车主的管理费还没交）选其他收入类。不要在中间插行，在下面空行接着填。',
                      {'date': 15, 'sup': 14, 'cat': 13, 'memo': 24, 'amt': 13, 'plate': 10, 'vt': 8, 'note': 16, 'tip': 40},
                      'C4', TAB_GREEN, note_h=64, fmts={'date': DATE_CN, 'amt': MONEY})
    for r in range(R0, FY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['vt'], (f'=IF({c("veh_i")}=0,"",IF(INDEX(车辆池,{c("veh_i")})=0,"",'
                                   f'CHOOSE(INDEX(车辆池,{c("veh_i")}),"燃油车","电动车","外协车")))'), GEN)
        ct = c('ct')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'pl': f'=IF({c("cat_i")}=0,0,INDEX(类别损益码,{c("cat_i")}))',
            'veh_i': f'=IF({tr(c("plate"))}="",0,IFERROR(MATCH({esc(tr(c("plate")))},车辆键,0),0))',
            'pool': f'={chain(tr(c("vt")), VTS)}',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{tr(c("sup"))}<>"",N({c("amt")})<>0,OR({ct}=3,{ct}=4),{c("pl")}>0),1,0)'),
            'ym': f'=IF({c("ok")}=0,0,{ym(c("date_u"))})',
            'pe': f'=IF({c("ok")}=0,0,IF({ct}=3,N({c("amt")}),-N({c("amt")})))',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天欠的填在【供应商】期初应付）') + [
            (f'{tr(c("sup"))}=""', '没填单位（这笔钱欠谁的）'),
            (f'{c("sup_i")}=0', '单位不在【供应商】表（应付记在「单位没对上」）'),
            (f'{tr(c("cat"))}=""', '没选收支类别'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({ct}<>3,{ct}<>4)', '费用登记只用费用、其他收入类的收支类别'),
            (f'{c("pl")}=0', '这个收支类别没设损益表项目（【基础资料】收支类别）'),
            (notnum(c('amt')), NUM_MSG),
            (f'N({c("amt")})=0', '没填金额'),
            (f'AND({tr(c("plate"))}<>"",{c("veh_i")}=0)', '车牌不在【车辆】表'),
            (f'AND({tr(c("vt"))}<>"",{c("pool")}=0)', '运力只选 燃油车、电动车、外协车'),
            (f'AND(OR({c("pl")}=3,{c("pl")}=4),{c("pool")}=0)', '注意：车辆费用没填车牌或运力（跟管理费用一起分到线路）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("sup"))}="",{tr(c("cat"))}="",{c("memo")}="",{tr(c("amt"))}="",'
                     f'{tr(c("plate"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FY_HIDDEN, {'date_u': DATE, 'pe': MONEY})
    finish(ws, C, FY_HIDDEN, C['tip'], FY1, last)
    print_to_last(ws, [C['date'], C['sup'], C['amt']], C['err'], last, FY1)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{FY1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{FY1}', warn=True)
    dv(ws, '=L_车辆', f'{C["plate"]}{R0}:{C["plate"]}{FY1}', warn=True)
    dv(ws, ','.join(VTS), f'{C["vt"]}{R0}:{C["vt"]}{FY1}')


# ===================================================================== 客户
def _kh(ws):
    C = KHc
    last = list_sheet(ws, KH_SPEC, C, KH_INPUT, KH_HIDDEN, KH1, f'{CO} · 客户（货主：一家一行）',
                      '一家客户一行，名称用平常记账的简称（线路、运输统计、资金台帐都用它）。账期（天）空着＝【基础资料】的默认账期：运输那天＋账期还没收的算逾期。'
                      '期初应收＝开账那天欠我们的（先收了的填负数）。右边灰格是到截止日期的应收、逾期（自动）。',
                      {'name': 16, 'full': 26, 'term': 9, 'open': 14, 'contact': 10, 'phone': 13, 'note': 18, 'bal': 14, 'od': 13, 'tip': 36},
                      'B4', TAB_GRAY, note_h=48, fmts={'term': GEN, 'open': MONEY})
    ys = lambda k: rng(YS, YSc[k], R0, YS1)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    for r in range(R0, KH1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = c('name')
        recv = f'SUMIFS({zj("net")},{zj("cls")},1,{zj("cus_i")},{i},{zj("date_u")},"<="&截止)'
        cut = f'(截止-{c("term_u")}-1)'
        f = {
            'term_u': f'=IF(N({c("term")})>0,{c("term")},默认账期)',
            'len': f'=LEN({tr(n)})',
            'bal': f'=IF({n}="","",ROUND(N({c("open")})+SUMIFS({ys("rev")},{ys("cus_i")},{i},{ys("ok")},1,{ys("date_u")},"<="&截止)-{recv},2))',
            'od': (f'=IF({n}="","",ROUND(MAX(0,IF(开账日-1<={cut},N({c("open")}),0)+SUMIFS({ys("rev")},{ys("cus_i")},{i},{ys("ok")},1,'
                   f'{ys("date_u")},"<="&{cut})-{recv}),2))'),
        }
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF(${C["name"]}${R0}:{C["name"]}{r},{esc(n)})>1', '名称重复（只认第一个）'),
            (notnum(c('term'), c('open')), NUM_MSG),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, KH_HIDDEN, {'bal': MONEY, 'od': MONEY})
    tip_rules(ws, C['tip'], R0, KH1)
    for k in KH_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{KH1}'
    print_to_last(ws, [C['name']], C['len'], last, KH1)


# ===================================================================== 供应商
def _gy(ws):
    C = GYc
    last = list_sheet(ws, GY_SPEC, C, GY_INPUT, GY_HIDDEN, GY1, f'{CO} · 供应商（油卡、充换电、ETC、维修厂、外协车队、保险、员工工资…一家一行）',
                      '要付钱的单位一家一行：油卡、充换电站、ETC、维修厂、外协车队、保险公司、融资租赁公司、卖车的、装卸队、信息平台，还有「司机工资」这种'
                      '记司机提成、底薪的。类型决定资产负债表放哪：员工工资＝应付职工薪酬，融资租赁＝长期应付款，别的＝应付账款（负数＝预付账款，例如油卡、预交的保费）。'
                      '期初应付＝开账那天欠他的（油卡里还有钱填负数）。当前应付（灰格，到截止日）＝期初＋自动记的成本＋费用登记－付的钱。',
                      {'name': 16, 'type': 10, 'open': 16, 'contact': 10, 'phone': 13, 'note': 30, 'bal': 16, 'tip': 36},
                      'B4', TAB_GRAY, note_h=64, fmts={'open': MONEY})
    ys = lambda k: rng(YS, YSc[k], R0, YS1)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    fy = lambda k: rng(FY, FYc[k], R0, FY1)
    cl = lambda k: rng(CL, CLc[k], R0, CL1)
    for i_, (name, typ, note_) in enumerate(SUPPLIERS):
        ws.cell(R0 + i_, CI(C['name']), name)
        ws.cell(R0 + i_, CI(C['type']), typ)
        ws.cell(R0 + i_, CI(C['note']), note_)
    for r in range(R0, GY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = c('name')
        dflt = '+'.join(f'(U_{k}={i})*T_{k}' for k in ('fuel', 'elec', 'toll', 'pay', 'load', 'info', 'base', 'ins', 'gps', 'oth'))
        acc = (f'{dflt}+SUMIFS({ys("outs")},{ys("sup_i")},{i},{ys("ok")},1,{ys("date_u")},"<="&截止)'
               f'+SUMPRODUCT(({cl("vu")}={i})*1,{cl("int")},{cl("fm")})'
               f'+SUMIFS({cl("cost")},{cl("vb")},{i},{cl("newv")},1,{cl("pm")},"<="&截止月)'
               f'+SUMIFS({fy("pe")},{fy("sup_i")},{i},{fy("date_u")},"<="&截止)'
               f'+SUMIFS({zj("net")},{zj("cls")},2,{zj("sup_i")},{i},{zj("date_u")},"<="&截止)')
        f = {
            'type_i': f'={chain(tr(c("type")), GY_TYPES)}',
            'len': f'=LEN({tr(n)})',
            'bal': f'=IF({n}="","",ROUND(N({c("open")})+{acc},2))',
        }
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF(${C["name"]}${R0}:{C["name"]}{r},{esc(n)})>1', '名称重复（只认第一个）'),
            (f'AND({tr(c("type"))}<>"",{c("type_i")}=0)', '类型从下拉选'),
            (notnum(c('open')), NUM_MSG),
            (f'{tr(c("type"))}=""', '注意：没选类型（资产负债表按类型放：员工工资＝应付职工薪酬、融资租赁＝长期应付款）'),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, GY_HIDDEN, {'bal': MONEY})
    tip_rules(ws, C['tip'], R0, GY1)
    for k in GY_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{GY1}'
    print_to_last(ws, [C['name']], C['len'], last, GY1)
    dv(ws, ','.join(GY_TYPES), f'{C["type"]}{R0}:{C["type"]}{GY1}')
