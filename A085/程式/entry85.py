"""Build A085-1_录入本.xlsx (entry book) for a home-decoration / custom-furniture business: sign a contract, collect by stages,
a 项目经理 builds it, material suppliers deliver by project and are paid monthly; revenue and cost are recognised when the
project is finished (完工结算).
基础资料 (settings, 资金账户, 收支类别, 部门, 材料类别, 工费项目, 扣款类型), 往来单位, 项目台账 (one contract per row), 增减项,
材料采购, 项目工费, 供应商扣款, 资金台帐 (every account mixed, running balance), 员工, 工资表, 提成登记, 短期借款, 销项发票,
进项发票. The report book (A085-2) adds everything up."""
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout85 import *
from presets85 import *

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
NUM = '#,##0.####;[Red]-#,##0.####;"-"'
RATE = '0.00%;[Red]-0.00%;"-"'
FILL_CALC = fill('FFE2EFDA')             # formula by default, can be typed over
K = KIND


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


MSGS = ['']          # code 0 = no message; filled while building, written to the hidden 提示文字 sheet
ENTRY_PRINT = {}     # sheet -> print area ending at the last row filled in (a formula; written after saving)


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
    """red = something to fix; orange = 注意 (look at it); gray text = information (starts with （)."""
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')


def err_flag(tipref):
    return f'=IF(AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（"),1,0)'


DV_MSG = '不在清单里：先到【往来单位】【项目台账】【员工】【基础资料】加上，不然报表找不到它'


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


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=60, hdr_h=40, fmts=None,
               calc=()):
    """title, note, header row 3 (hidden helper headers gray), input cells; returns the last visible column letter"""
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


def calc_cell(ws, r, c, f, fmt=None):
    """a cell that starts with a formula but may be typed over (light green)"""
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = F_INPUT, FILL_CALC, BORDER
    if fmt:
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
    """print the header and the rows filled in so far (not the thousands of empty input rows); used = columns that mark a row in use"""
    t = ws.title
    filled = '&'.join(f'${c}${R0}:${c}${r1}' for c in used)
    helper(ws, 2, hc, f'=MAX({R0},SUMPRODUCT(MAX((LEN({filled})>0)*ROW(${used[0]}${R0}:${used[0]}${r1}))))', INT)
    ENTRY_PRINT[t] = f"'{t}'!$A$3:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${hc}$2)"


def datechecks(d, label, before_msg):
    """date typed (a number), and not before 开账"""
    return [(f'NOT(ISNUMBER({d}))', f'{label}没填或不是日期'),
            (f'INT({d})<开账日', before_msg)]


def projcheck(p, pi, what='这一行没算'):
    return (f'AND({tr(p)}<>"",{pi}=0)', f'项目不在【项目台账】（{what}）')


def sd_of(pi):
    return f'IF({pi}=0,0,INDEX(项目确认日,{pi}))'


def rd_of(ok, pi, d):
    """入账日: rows of a project count when it is finished (MAX(date, 确认日)); before that they are 未完工项目成本 (0); no project = d"""
    return f'=IF({ok}=0,0,IF({pi}=0,{d},IF({sd_of(pi)}>0,MAX({d},{sd_of(pi)}),0)))'


def yesno(x):
    return f'AND({tr(x)}<>"",{tr(x)}<>"是",{tr(x)}<>"否")'


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def zj(k):
    return rng(ZJ, ZJc[k], R0, ZJ1)


def cg(k):
    return rng(CG, CGc[k], R0, CG1)


def gf(k):
    return rng(GF, GFc[k], R0, GF1)


def kk(k):
    return rng(KK, KKc[k], R0, KK1)


def zx(k):
    return rng(ZX, ZXc[k], R0, ZX1)


def tc(k):
    return rng(TC, TCc[k], R0, TC1)


def gz(k):
    return rng(GZ, GZc[k], R0, GZ1)


def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC])
    _dw(s[DW])
    _xm(s[XM])
    _zx(s[ZX])
    _cg(s[CG])
    _gf(s[GF])
    _kk(s[KK])
    _zj(s[ZJ])
    _yg(s[YG])
    _gz(s[GZ])
    _tc(s[TC])
    _jk(s[JK])
    _xp(s[XP])
    _jp(s[JP])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 400
    names = {'提示': f"{q(MSG)}$A$2:$A$400", '开账日': f"{q(JC)}${HELPc}$5", '最后日': f"{q(JC)}${HELPc}$6",
             '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
             '账户类型': rng(JC, ACCc['type'], ACC0, ACC1),
             '类别': rng(JC, LBc['name'], LB0, LB1), '类别码': rng(JC, LBh['kind'], LB0, LB1),
             '类别项目码': rng(JC, LBh['pl_i'], LB0, LB1),
             '部门': rng(JC, BMc['name'], BM0, BM1), '部门计入码': rng(JC, BMh['line_i'], BM0, BM1),
             '材料类别': rng(JC, CLc['name'], CL0_, CL1_), '工费项目': rng(JC, GXc['name'], GX0, GX1),
             '扣款类型': rng(JC, KXc['name'], KX0, KX1), '扣款记法码': rng(JC, KXh['how_i'], KX0, KX1),
             '单位': rng(DW, DWc['name'], R0, DW1), '单位类型码': rng(DW, DWc['type_i'], R0, DW1),
             '单位类别': rng(DW, DWc['cat'], R0, DW1), '单位下浮率': rng(DW, DWc['rate'], R0, DW1),
             '单位要票': rng(DW, DWc['inv'], R0, DW1),
             '项目': rng(XM, XMc['name'], R0, XM1), '项目确认日': rng(XM, XMc['sd'], R0, XM1),
             '项目标准产值': rng(XM, XMc['std'], R0, XM1), '项目设计费': rng(XM, XMc['dfee'], R0, XM1),
             '项目增减项': rng(XM, XMc['chg'], R0, XM1), '项目造价': rng(XM, XMc['price'], R0, XM1),
             '项目要票': rng(XM, XMc['inv'], R0, XM1), '项目客户': rng(XM, XMc['cus'], R0, XM1),
             '员工': rng(YG, YGc['name'], R0, YG1), '员工部门': rng(YG, YGc['dept'], R0, YG1),
             '员工部门序': rng(YG, YGc['dept_i'], R0, YG1), '员工基本工资': rng(YG, YGc['base'], R0, YG1),
             '员工绩效': rng(YG, YGc['perf'], R0, YG1), '员工津贴': rng(YG, YGc['allow'], R0, YG1),
             '员工个人社保': rng(YG, YGc['soc_p'], R0, YG1), '员工公司社保': rng(YG, YGc['soc_c'], R0, YG1),
             '借款': rng(JK, JKc['no'], R0, JK1), '借款计提': rng(JK, JKc['mode_i'], R0, JK1)}

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'

    def compact(sh, c, kc, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,MAX({q(sh)}${kc}${r0}:${kc}${r1})),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, LBc['name'], LB0, LB1),
                  'L_部门': dyn(JC, BMc['name'], BM0, BM1), 'L_材料类别': dyn(JC, CLc['name'], CL0_, CL1_),
                  'L_工费项目': dyn(JC, GXc['name'], GX0, GX1), 'L_扣款类型': dyn(JC, KXc['name'], KX0, KX1),
                  'L_单位': compact(DW, DWc['al'], DWc['ka'], R0, DW1), 'L_材料商': compact(DW, DWc['sl'], DWc['ks'], R0, DW1),
                  'L_项目经理': compact(DW, DWc['pl'], DWc['kp'], R0, DW1), 'L_项目': compact(XM, XMc['xl'], XMc['kx'], R0, XM1),
                  'L_员工': compact(YG, YGc['el'], YGc['ke'], R0, YG1), 'L_借款': compact(JK, JKc['ll'], JKc['k'], R0, JK1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'AE')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐），再把每个资金账户开账那天的余额填进「期初余额」；'
             '材料商、项目经理开账时的欠款在【往来单位】填，开账时还没完工的工地在【项目台账】填「开账前已收」「开账前已发生的成本」。'
             '收支类别给【资金台帐】用：类型决定怎么记（客户款要选项目；材料款、工费、质保金、往来要选往来单位；费用、收入进利润表的哪一行看'
             '「利润表项目」），可以自己加。部门的「工资计入」决定这个部门的工资、没分项目的提成算销售费用、管理费用还是营业成本。'
             '扣款类型给【供应商扣款】用：冲减成本（返点、下浮）、其他收入（水电费、进场费、刷卡手续费）、质保金（扣着以后退）。',
         'AE', height=78)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 40, 'B': 30, 'C': 2, 'D': 14, 'E': 7, 'F': 13, 'G': 18, 'H': 26, 'I': 14, 'J': 26, 'K': 2, 'L': 17, 'M': 10,
                'N': 11, 'O': 34, 'P': 26, 'Q': 2, 'R': 10, 'S': 10, 'T': 24, 'U': 2, 'V': 11, 'W': 26, 'X': 2, 'Y': 13, 'Z': 30,
                'AA': 2, 'AB': 11, 'AC': 10, 'AD': 32, 'AE': 24})
    for c, t in (('A', '设置'), (ACCc['name'], '资金账户'), (LBc['name'], '收支类别（资金台帐用）'), (BMc['name'], '部门'),
                 (CLc['name'], '材料类别'), (GXc['name'], '工费项目'), (KXc['name'], '扣款类型（供应商扣款用）')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k == 'open':
            c.number_format = DATE_CN
        elif k in ('cap0', 'wage0', 'wh0'):
            c.number_format = MONEY
        elif k in ('xrate', 'jrate'):
            c.number_format = '0%'
        elif k in ('overdue', 'warn'):
            c.number_format = '0"天"'
        elif k in ('bank', 'stmt_note'):
            c.alignment = A_WRAP
    for k in ('wage0', 'wh0', 'bank', 'stmt_note', 'overdue'):
        ws.row_dimensions[SET[k]].height = 32
    ws[f'B{SET["name"]}'] = COMPANY
    ws[f'B{SET["open"]}'] = OPEN_DATE
    o = f'B{SET["open"]}'
    helper(ws, 4, HELPc, '开账日')
    helper(ws, 5, HELPc, f'=IF(ISNUMBER({o}),INT({o}),DATE(2026,1,1))', DATE)
    helper(ws, 6, HELPc, f'=MAX({HELPc}5,MAX({zj("date_u")}),MAX({cg("date_u")}),MAX({gf("date_u")}))', DATE)
    # 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '类型', '期初余额（开账那天）', '账号／户名', '备注', '当前余额（记到最后）', '提示'], height=36)
    for i in range(ACC0, ACC1 + 1):
        pre = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'type', 'open', 'no', 'note'], pre):
            inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
        ws.cell(i, CI(ACCc['note'])).alignment = A_WRAP
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zj("net")},{zj("acct_i")},{j})'
                                f'+SUMIFS({zj("xfer")},{zj("peer_i")},{j}),2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(a)})>1', '账户名称重复（台帐只算在第一个）'),
            (f'{ACCc["type"]}{i}=""', '注意：类型没选（按公户算）'),
            (f'ISNA(MATCH({ACCc["type"]}{i},{{{",".join(chr(34) + t + chr(34) for t in ACC_TYPES)}}},0))', '注意：类型不在清单里（按公户算）'),
            (nonnum(f'{ACCc["open"]}{i}'), '期初余额要填数字'),
            (f'AND(N({ACCc["bal"]}{i})<0,{ACCc["type"]}{i}<>"私户",{ACCc["type"]}{i}<>"备用金")', '注意：余额是负数（期初没填，或漏记了收入）'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 收支类别 (hidden kind / pl_i / pl_t)
    heads(ws, 4, LBc['name'], ['收支类别', '类型', '利润表项目', '说明', '提示'], height=36)
    for k, h in (('kind', '类型码'), ('pl_i', '项目码'), ('pl_t', '项目(填)')):
        helper(ws, 4, LBh[k], h)
    kinds = ','.join(f'"{t}"' for t in LB_TYPES)
    pls = ','.join(f'"{t}"' for t in PL_ITEMS)
    allowed = {K[k]: [PL[x] for x in v] for k, v in PL_OF_KIND.items()}
    X, Y, Z = LBh['kind'], LBh['pl_i'], LBh['pl_t']
    for i in range(LB0, LB1 + 1):
        pre = CATS[i - LB0] if i - LB0 < len(CATS) else (None,) * 4
        for k, v in zip(['name', 'type', 'pl', 'note'], pre):
            inp(ws, i, LBc[k], v)
        ws.cell(i, CI(LBc['note'])).alignment = A_WRAP
        a, t, p = f'{LBc["name"]}{i}', f'{LBc["type"]}{i}', f'{LBc["pl"]}{i}'
        helper(ws, i, X, f'=IF({tr(a)}="",0,IFERROR(MATCH({tr(t)},{{{kinds}}},0),0))', INT)
        helper(ws, i, Z, f'=IFERROR(MATCH({tr(p)},{{{pls}}},0),0)', INT)
        dflt = f'IF({X}{i}={K["费用"]},{PL[PL_DEFAULT["费用"]]},{PL[PL_DEFAULT["收入"]]})'
        fits = 'OR(' + ','.join(f'AND({X}{i}={kd},OR({",".join(f"{Z}{i}={p_}" for p_ in pl_)}))' for kd, pl_ in allowed.items()) + ')'
        helper(ws, i, Y, f'=IF(OR({X}{i}={K["费用"]},{X}{i}={K["收入"]}),IF({fits},{Z}{i},{dflt}),0)', INT)
        auto(ws, i, LBc['tip'], codechain([
            (f'COUNTIF(${LBc["name"]}${LB0}:${LBc["name"]}${LB1},{esc(a)})>1', '类别重复（台帐只认第一个）'),
            (f'{X}{i}=0', '类型没选（资金台帐选了这个类别的算「待查」）'),
            (f'AND({Y}{i}>0,{tr(p)}="")', '注意：利润表项目没选（费用按管理费用、收入按其他业务收入算）'),
            (f'AND({Y}{i}>0,{Z}{i}=0)', '注意：利润表项目不在清单里（按默认的算）'),
            (f'AND({Y}{i}>0,{Z}{i}<>{Y}{i})', '注意：这个利润表项目跟类型不配（按默认的算）'),
            (f'AND({Y}{i}=0,{tr(p)}<>"")', '注意：只有费用、收入才进利润表的这几行（利润表项目不用填）'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, ','.join(LB_TYPES), f'{LBc["type"]}{LB0}:{LBc["type"]}{LB1}')
    dv(ws, ','.join(PL_ITEMS), f'{LBc["pl"]}{LB0}:{LBc["pl"]}{LB1}')
    tip_rules(ws, LBc['tip'], LB0, LB1)
    # 部门 (hidden line_i)
    heads(ws, 4, BMc['name'], ['部门', '工资计入', '提示'], height=36)
    helper(ws, 4, BMh['line_i'], '计入码')
    lines = ','.join(f'"{t}"' for t in WAGE_LINES)
    for i in range(BM0, BM1 + 1):
        pre = DEPTS[i - BM0] if i - BM0 < len(DEPTS) else (None, None)
        inp(ws, i, BMc['name'], pre[0])
        inp(ws, i, BMc['line'], pre[1])
        a, ln = f'{BMc["name"]}{i}', f'{BMc["line"]}{i}'
        helper(ws, i, BMh['line_i'], f'=IFERROR(MATCH({tr(ln)},{{{lines}}},0),{WAGE_LINES.index("管理费用") + 1})', INT)
        auto(ws, i, BMc['tip'], codechain([
            (f'COUNTIF(${BMc["name"]}${BM0}:${BMc["name"]}${BM1},{esc(a)})>1', '部门重复（只认第一个）'),
            (f'{tr(ln)}=""', '注意：工资计入没选（按管理费用算）'),
            (f'ISNA(MATCH({tr(ln)},{{{lines}}},0))', '注意：工资计入不在清单里（按管理费用算）'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, ','.join(WAGE_LINES), f'{BMc["line"]}{BM0}:{BMc["line"]}{BM1}')
    tip_rules(ws, BMc['tip'], BM0, BM1)
    # 材料类别 / 工费项目
    heads(ws, 4, CLc['name'], ['材料类别', '说明（常用的品牌）'], height=36)
    for i in range(CL0_, CL1_ + 1):
        pre = MAT_CATS[i - CL0_] if i - CL0_ < len(MAT_CATS) else (None, None)
        inp(ws, i, CLc['name'], pre[0])
        inp(ws, i, CLc['note'], pre[1]).alignment = A_WRAP
    heads(ws, 4, GXc['name'], ['工费项目', '说明'], height=36)
    for i in range(GX0, GX1 + 1):
        pre = LABOR_ITEMS[i - GX0] if i - GX0 < len(LABOR_ITEMS) else (None, None)
        inp(ws, i, GXc['name'], pre[0])
        inp(ws, i, GXc['note'], pre[1]).alignment = A_WRAP
    # 扣款类型 (hidden how_i)
    heads(ws, 4, KXc['name'], ['扣款类型', '怎么记', '说明', '提示'], height=36)
    helper(ws, 4, KXh['how_i'], '记法码')
    hows = ','.join(f'"{t}"' for t in KK_HOW)
    for i in range(KX0, KX1 + 1):
        pre = DEDUCT_TYPES[i - KX0] if i - KX0 < len(DEDUCT_TYPES) else (None,) * 3
        for k, v in zip(['name', 'how', 'note'], pre):
            inp(ws, i, KXc[k], v)
        ws.cell(i, CI(KXc['note'])).alignment = A_WRAP
        a, hw = f'{KXc["name"]}{i}', f'{KXc["how"]}{i}'
        helper(ws, i, KXh['how_i'], f'=IF({tr(a)}="",0,IFERROR(MATCH({tr(hw)},{{{hows}}},0),0))', INT)
        auto(ws, i, KXc['tip'], codechain([
            (f'COUNTIF(${KXc["name"]}${KX0}:${KXc["name"]}${KX1},{esc(a)})>1', '扣款类型重复（只认第一个）'),
            (f'{KXh["how_i"]}{i}=0', '怎么记没选（供应商扣款选了这个类型的不算）'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, ','.join(KK_HOW), f'{KXc["how"]}{KX0}:{KXc["how"]}{KX1}')
    tip_rules(ws, KXc['tip'], KX0, KX1)
    for c in (HELPc, LBh['kind'], LBh['pl_i'], LBh['pl_t'], BMh['line_i'], KXh['how_i']):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_COLS, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（材料商、项目经理、关联公司、股东、出借方、个人）',
                      '一个单位一行，名称用平常记账的叫法（材料采购、项目工费、资金台帐、对账单都用它）。类型：材料商＝供材料的（材料类别、'
                      '下浮率、要不要发票是【材料采购】的默认值）；项目经理＝带班施工、拿工费的（工人、施工队也选这个）；关联公司（亮点装饰）、'
                      '股东、出借方、个人＝借支、代收代付的。客户不在这里，在【项目台账】。期初＝开账那天的：期初应付（欠他的货款、工费）、'
                      '期初预付（我们多付的）、期初质保金（扣着他的）、期初其他往来（借支、代垫；正数＝他欠我们）。右边灰格是记到最后的余额。',
                      {'name': 18, 'type': 9, 'cat': 10, 'contact': 9, 'phone': 13, 'bank': 22, 'rate': 8, 'inv': 7, 'ap0': 13,
                       'pre0': 12, 'ret0': 12, 'o0': 14, 'note': 26, 'ap': 14, 'ret': 12, 'o': 13, 'tip': 32},
                      'B4', TAB_GRAY, note_h=72, hdr_h=56,
                      fmts={'rate': '0.0%', 'ap0': MONEY, 'pre0': MONEY, 'ret0': MONEY, 'o0': MONEY})
    for r in range(R0, DW1 + 1):
        p = PARTIES[r - R0] if r - R0 < len(PARTIES) else (None,) * 7
        for k, v in zip(['name', 'type', 'cat', 'contact', 'rate', 'inv', 'note'], p):
            if v is not None:
                ws[f'{C[k]}{r}'] = v
    types = ','.join(f'"{t}"' for t in DW_TYPES)
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = tr(c('name'))
        prev = lambda k: '0' if r == R0 else f'{C[k]}{r - 1}'
        rng_ = lambda k: f'${C[k]}${R0}:${C[k]}${DW1}'
        ap = (f'{c("apo")}+SUMIFS({cg("net_u")},{cg("sup_i")},{i})+SUMIFS({gf("pay_u")},{gf("unit_i")},{i})'
              f'-SUMIFS({kk("amt_u")},{kk("unit_i")},{i})+SUMIFS({zj("gross")},{zj("unit_i")},{i},{zj("kind")},{K["材料款"]})'
              f'+SUMIFS({zj("gross")},{zj("unit_i")},{i},{zj("kind")},{K["工费"]})')
        ret = (f'N({c("ret0")})+SUMIFS({gf("ret_u")},{gf("unit_i")},{i})+SUMIFS({kk("ret_u")},{kk("unit_i")},{i})'
               f'+SUMIFS({zj("gross")},{zj("unit_i")},{i},{zj("kind")},{K["质保金"]})')
        f = {
            'ap': f'=IF({n}="","",ROUND({ap},2))',
            'ret': f'=IF({n}="","",ROUND({ret},2))',
            'o': f'=IF({n}="","",ROUND(N({c("o0")})-SUMIFS({zj("gross")},{zj("unit_i")},{i},{zj("kind")},{K["往来"]}),2))',
            'type_i': f'=IF({n}="",0,IFERROR(MATCH({tr(c("type"))},{{{types}}},0),{DWT["其他"]}))',
            'apo': f'=IF({n}="",0,N({c("ap0")})-N({c("pre0")}))',
            'ks': f'={prev("ks")}+IF(AND({n}<>"",{c("type_i")}={DWT["材料商"]}),1,0)',
            'sl': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("ks")},0))&"","")',
            'kp': f'={prev("kp")}+IF(AND({n}<>"",{c("type_i")}={DWT["项目经理"]}),1,0)',
            'pl': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("kp")},0))&"","")',
            'ka': f'={prev("ka")}+IF({n}<>"",1,0)',
            'al': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("ka")},0))&"","")',
            'one': f'=IF({n}="",0,IF(IFERROR(MATCH({esc(n)},{rng_("name")},0),0)={i},1,0))',
            'tip': codechain([
                (f'COUNTIF({rng_("name")},{esc(n)})>1', '名称重复（只认第一个）'),
                (f'{tr(c("type"))}=""', '注意：类型没选（按「其他」算，材料采购、项目工费的下拉清单里没有它）'),
                (f'ISNA(MATCH({tr(c("type"))},{{{types}}},0))', '注意：类型不在清单里（按「其他」算）'),
                (f'OR({nonnum(c("ap0"))},{nonnum(c("pre0"))},{nonnum(c("ret0"))},{nonnum(c("o0"))})', '期初要填数字'),
                (nonnum(c('rate')), '下浮率要填数字（例如 6%）'),
                (yesno(c('inv')), '需要发票填 是 或 否'),
                (f'AND({tr(c("cat"))}<>"",IFERROR(MATCH({esc(tr(c("cat")))},材料类别,0),0)=0)', '注意：材料类别不在【基础资料】'),
                (f'AND(N({c("ap0")})<>0,N({c("pre0")})<>0)', '注意：期初应付、预付都填了（两个相减算）'),
            ], empty_if=f'{n}=""'),
        }
        put(ws, r, C, f, DW_HIDDEN, {'ap': MONEY, 'ret': MONEY, 'o': MONEY, 'apo': MONEY})
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
    dv(ws, '=L_材料类别', f'{C["cat"]}{R0}:{C["cat"]}{DW1}', warn=True)
    dv(ws, '是,否', f'{C["inv"]}{R0}:{C["inv"]}{DW1}')
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    print_to_last(ws, [C['name']], C['ka'], last, DW1)


# ===================================================================== 项目台账
def _xm(ws):
    C = XMc
    last = list_sheet(ws, XM_COLS, C, XM_INPUT, XM_HIDDEN, XM1, f'{CO} · 项目台账（一个客户一个工地一行＝一份合同）',
                      '签了合同就加一行：合同编号、签单日期、客户、小区、楼栋房号（项目名称自动＝小区＋楼栋，淡绿格，可以改；其他表都选这个）、'
                      '装修方式、设计师、客户经理、项目经理、合同造价（客户要付的签约金额）、另收的设计费、优惠（现金、赠品、额外，只是记下来）、'
                      '标准产值（算提成的基数）。开工了填开工日期，完工填完工日期，跟客户结算了填结算日期：收入和这个项目的成本（材料、工费、'
                      '项目费用、提成）都在结算日期（没填按完工日期）那天确认，之前收的钱是预收、花的成本是未完工项目成本。'
                      '开账时还没完工的工地填开账前已收、开账前已发生的成本；开账前就完工、还欠着钱的也加一行（完工日期填开账以前的）。'
                      '右边灰格：增减项、已收、未收、成本、毛利都记到最后。',
                      {'no': 9, 'sign': 11, 'cus': 10, 'estate': 14, 'unit': 9, 'name': 18, 'tel': 12, 'mode': 9, 'designer': 8,
                       'manager': 8, 'pm': 8, 'price': 12, 'custom': 11, 'd_cash': 10, 'd_gift': 10, 'd_extra': 10, 'd_note': 24,
                       'dfee': 10, 'area': 8, 'std': 11, 'days': 7, 'start': 11, 'done': 11, 'settle': 11, 'inv': 7, 'rec0': 12,
                       'cost0': 12, 'note': 20, 'chg': 11, 'total': 13, 'recv': 13, 'unpaid': 12, 'prog': 8, 'cost': 13, 'gp': 12,
                       'status': 10, 'tip': 34},
                      'G4', TAB_BLUE, note_h=96, hdr_h=56,
                      fmts={'sign': DATE, 'price': MONEY, 'custom': MONEY, 'd_cash': MONEY, 'd_gift': MONEY, 'd_extra': MONEY,
                            'dfee': MONEY, 'area': NUM, 'std': MONEY, 'days': INT, 'start': DATE, 'done': DATE, 'settle': DATE,
                            'rec0': MONEY, 'cost0': MONEY}, calc=XM_CALC)
    for r in range(R0, XM1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = tr(c('name'))
        prev = lambda k: '0' if r == R0 else f'{C[k]}{r - 1}'
        rng_ = lambda k: f'${C[k]}${R0}:${C[k]}${XM1}'
        calc_cell(ws, r, C['name'], f'=IF(AND({tr(c("estate"))}="",{tr(c("unit"))}=""),"",{tr(c("estate"))}&{tr(c("unit"))})')
        sd = c('sd')
        cost = (f'IF(AND({sd}>0,{sd}<开账日),0,N({c("cost0")}))+SUMIFS({cg("net_u")},{cg("proj_i")},{i})'
                f'+SUMIFS({gf("cost_u")},{gf("proj_i")},{i})+SUMIFS({kk("cost_u")},{kk("proj_i")},{i})'
                f'-SUMIFS({zj("gross")},{zj("proj_i")},{i},{zj("kind")},{K["项目费用"]})+SUMIFS({tc("amt_u")},{tc("proj_i")},{i})')
        dates = [('sign', '签单日期'), ('start', '开工日期'), ('done', '完工日期'), ('settle', '结算日期')]
        f = {
            'sd': f'=IF(ISNUMBER({c("settle")}),INT({c("settle")}),IF(ISNUMBER({c("done")}),INT({c("done")}),0))',
            'base': f'=IF({n}="",0,N({c("price")})+N({c("dfee")}))',
            'chg': f'=IF({n}="","",SUMIFS({zx("amt_u")},{zx("proj_i")},{i}))',
            'total': f'=IF({n}="","",{c("base")}+{c("chg")})',
            'recv': f'=IF({n}="","",ROUND(N({c("rec0")})+SUMIFS({zj("gross")},{zj("proj_i")},{i},{zj("kind")},{K["客户款"]}),2))',
            'unpaid': f'=IF({n}="","",ROUND({c("total")}-{c("recv")},2))',
            'prog': f'=IF(OR({n}="",N({c("total")})=0),"",{c("recv")}/{c("total")})',
            'cost': f'=IF({n}="","",ROUND({cost},2))',
            'gp': f'=IF({n}="","",ROUND({c("total")}-{c("cost")},2))',
            'st_i': f'=IF({n}="",0,IF({sd}>0,3,IF(ISNUMBER({c("start")}),2,1)))',
            'status': f'=IF({n}="","",CHOOSE({c("st_i")},{",".join(chr(34) + t + chr(34) for t in STATUS)}))',
            'kx': f'={prev("kx")}+IF({n}<>"",1,0)',
            'xl': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("kx")},0))&"","")',
            'one': f'=IF({n}="",0,IF(IFERROR(MATCH({esc(n)},{rng_("name")},0),0)={i},1,0))',
            'tip': codechain([
                (f'{n}=""', '缺小区、楼栋房号（项目名称）'),
                (f'COUNTIF({rng_("name")},{esc(n)})>1', '项目重复（各表只认第一个；同一个地址两份合同，楼栋房号后面加字区分）'),
                (f'NOT(ISNUMBER({c("price")}))', '合同造价没填'),
            ] + [(nonnum(c(k)), f'{lab}要填日期') for k, lab in dates] + [
                (f'OR({nonnum(c("dfee"))},{nonnum(c("std"))},{nonnum(c("rec0"))},{nonnum(c("cost0"))},{nonnum(c("custom"))},'
                 f'{nonnum(c("d_cash"))},{nonnum(c("d_gift"))},{nonnum(c("d_extra"))})', '金额要填数字'),
                (yesno(c('inv')), '需要发票填 是 或 否'),
                (f'AND(ISNUMBER({c("done")}),ISNUMBER({c("start")}),{c("done")}<{c("start")})', '注意：完工日期比开工日期早'),
                (f'AND(ISNUMBER({c("settle")}),ISNUMBER({c("done")}),{c("settle")}<{c("done")})', '注意：结算日期比完工日期早'),
                (f'AND({sd}>0,{sd}<开账日,N({c("cost0")})<>0)', '注意：开账以前就完工的，开账前成本不用填（不算）'),
                (f'AND({c("st_i")}<3,N({c("recv")})>N({c("total")})+0.005)', '注意：收的钱比应收总额多（多收了，还是漏记增项？）'),
                (f'AND({c("st_i")}=3,N({c("recv")})>N({c("total")})+0.005)', '注意：完工了，收的钱比应收总额多（要退客户，还是漏记增项？）'),
                (f'AND({c("st_i")}=3,N({c("unpaid")})>0.005,最后日-{sd}>N(\'{JC}\'!$B${SET["overdue"]}))',
                 '注意：完工好久了还没收清（逾期天数在【基础资料】改）'),
                (f'NOT(ISNUMBER({c("sign")}))', '注意：签单日期没填'),
            ], empty_if=f'AND({n}="",{tr(c("cus"))}="",{c("price")}="",{tr(c("no"))}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, XM_HIDDEN, {'chg': MONEY, 'total': MONEY, 'recv': MONEY, 'unpaid': MONEY, 'prog': '0%', 'cost': MONEY,
                                     'gp': MONEY, 'sd': DATE, 'base': MONEY})
    finish(ws, C, XM_HIDDEN, C['tip'], XM1, last)
    print_to_last(ws, [C['no'], C['cus'], C['name']], C['err'], last, XM1)
    dv(ws, ','.join(MODES), f'{C["mode"]}{R0}:{C["mode"]}{XM1}', warn=True, msg='不在清单里也可以（只是记下来）')
    for k in ('designer', 'manager'):
        dv(ws, '=L_员工', f'{C[k]}{R0}:{C[k]}{XM1}', warn=True, msg='不在【员工】表也可以（只是记下来）')
    dv(ws, '=L_项目经理', f'{C["pm"]}{R0}:{C["pm"]}{XM1}', warn=True, msg='不在【往来单位】也可以（只是记下来）')
    dv(ws, '是,否', f'{C["inv"]}{R0}:{C["inv"]}{XM1}')
    cf_good(ws, f'{C["status"]}{R0}:{C["status"]}{XM1}', f'${C["status"]}{R0}="已完工"')
    cf_remind(ws, f'{C["unpaid"]}{R0}:{C["unpaid"]}{XM1}', f'AND(${C["st_i"]}{R0}=3,N(${C["unpaid"]}{R0})>0.005)')


# ===================================================================== 增减项
def _zx(ws):
    C = ZXc
    last = list_sheet(ws, ZX_COLS, C, ZX_INPUT, ZX_HIDDEN, ZX1, f'{CO} · 增减项（客户加的、减的项目）',
                      '客户签了增项、减项就记一行：日期、项目、金额（增项正数，减项负数）、内容。加在这个项目的应收总额里，'
                      '完工结算那天跟合同一起确认收入（完工以后才登记的，算登记这天）。增项收的钱在【资金台帐】选「增项款」。',
                      {'date': 12, 'proj': 18, 'amt': 13, 'item': 36, 'note': 24, 'cus': 10, 'tip': 34},
                      'C4', TAB_BLUE, note_h=48, hdr_h=40, fmts={'date': DATE, 'amt': MONEY})
    for r in range(R0, ZX1 + 1):
        c = lambda k: f'{C[k]}{r}'
        pi = c('proj_i')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'proj_i': '=' + idx(c('proj'), '项目'),
            'ok': f'=IF(AND({c("date_u")}>0,{pi}>0,ISNUMBER({c("amt")})),1,0)',
            'amt_u': f'=IF({c("ok")}=1,ROUND({c("amt")},2),0)',
            'rd': f'=IF({c("ok")}=0,0,IF({sd_of(pi)}>0,MAX({c("date_u")},{sd_of(pi)}),0))',
            'cus': f'=IF({pi}=0,"",INDEX(项目客户,{pi})&"")',
            'tip': codechain([
                (f'NOT(ISNUMBER({c("date")}))', '日期没填或不是日期'),
                (f'{tr(c("proj"))}=""', '缺项目'),
                (f'{pi}=0', '项目不在【项目台账】'),
                (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字（减项填负数）'),
                (f'{c("date_u")}<开账日', '（开账以前签的增减项：算在合同里，完工结算那天确认收入）'),
            ], empty_if=f'AND({c("date")}="",{tr(c("proj"))}="",{c("amt")}="",{c("item")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, ZX_HIDDEN, {'date_u': DATE, 'amt_u': MONEY, 'rd': DATE})
    finish(ws, C, ZX_HIDDEN, C['tip'], ZX1, last)
    print_to_last(ws, [C['date'], C['proj'], C['item']], C['err'], last, ZX1)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{ZX1}', warn=True)


# ===================================================================== 材料采购
def _cg(ws):
    C = CGc
    last = list_sheet(ws, CG_COLS, C, CG_INPUT, CG_HIDDEN, CG1, f'{CO} · 材料采购（材料商按项目送的货，记欠他的钱）',
                      '材料商送一次货（或一张送货单）记一行：日期、材料商、项目、品名、采购金额（退货填负数）。材料类别、下浮率、需要发票'
                      '（淡绿）自动带【往来单位】这个材料商的，不一样就直接改；返点、下浮按单算的填在这一行，下浮金额＝采购金额×下浮率。'
                      '净额＝采购金额－返点－下浮，记欠材料商的钱、算这个项目的材料成本（项目完工那天进营业成本，之前是未完工项目成本）。'
                      '按月、按总额扣的返点、水电费、进场费、刷卡手续费、质保金在【供应商扣款】记；付钱在【资金台帐】选「付材料款」。'
                      '项目空着＝公共材料（直接算营业成本）。',
                      {'date': 12, 'sup': 16, 'proj': 18, 'cat': 9, 'item': 18, 'amt': 12, 'rebate': 10, 'rate': 8, 'down': 10, 'net': 12,
                       'inv': 7, 'note': 20, 'tip': 34},
                      'C4', TAB_PURPLE, note_h=84, hdr_h=48, fmts={'date': DATE, 'amt': MONEY, 'rebate': MONEY}, calc=CG_CALC)
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        si, pi = c('sup_i'), c('proj_i')
        calc_cell(ws, r, C['cat'], f'=IF({si}=0,"",INDEX(单位类别,{si})&"")')
        calc_cell(ws, r, C['rate'], f'=IF({si}=0,"",IF(N(INDEX(单位下浮率,{si}))=0,"",INDEX(单位下浮率,{si})))', '0.0%')
        calc_cell(ws, r, C['down'], f'=IF(AND(ISNUMBER({c("amt")}),ISNUMBER({c("rate")})),ROUND({c("amt")}*{c("rate")},2),"")', MONEY)
        calc_cell(ws, r, C['inv'], f'=IF({si}=0,"",IF(INDEX(单位要票,{si})&""="是","是","否"))')
        nums = f'AND(ISNUMBER({c("amt")}),OR({c("rebate")}="",ISNUMBER({c("rebate")})),OR({c("down")}="",ISNUMBER({c("down")})))'
        f = {
            'net': f'=IF(ISNUMBER({c("amt")}),ROUND({c("amt")}-N({c("rebate")})-N({c("down")}),2),"")',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'sup_i': '=' + idx(c('sup'), '单位'),
            'proj_i': '=' + idx(c('proj'), '项目'),
            'cat_i': '=' + idx(c('cat'), '材料类别'),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{si}>0,{nums},OR({tr(c("proj"))}="",{pi}>0)),1,0)',
            'net_u': f'=IF({c("ok")}=1,ROUND({c("amt")}-N({c("rebate")})-N({c("down")}),2),0)',
            'inv_u': f'=IF(AND({c("ok")}=1,{tr(c("inv"))}="是"),1,0)',
            'rd': rd_of(c('ok'), pi, c('date_u')),
            'tip': codechain(datechecks(c('date'), '日期', '（开账以前的不算：开账时欠材料商的填在【往来单位】的期初应付）') + [
                (f'{tr(c("sup"))}=""', '缺材料商'),
                (f'{si}=0', '材料商不在【往来单位】（这一行没算）'),
                projcheck(c('proj'), pi),
                (f'NOT(ISNUMBER({c("amt")}))', '采购金额要填数字（退货填负数）'),
                (nonnum(c('rebate')), '返点要填数字'),
                (nonnum(c('rate')), '下浮率要填数字（例如 6%）'),
                (nonnum(c('down')), '下浮金额要填数字'),
                (yesno(c('inv')), '需要发票填 是 或 否'),
                (f'AND({tr(c("cat"))}<>"",{c("cat_i")}=0)', '注意：材料类别不在【基础资料】'),
                (f'{tr(c("proj"))}=""', '注意：没选项目（算公共材料，直接进营业成本）'),
                (f'INDEX(单位类型码,{si})<>{DWT["材料商"]}', '注意：这个往来单位的类型不是材料商'),
            ], empty_if=f'AND({c("date")}="",{tr(c("sup"))}="",{tr(c("proj"))}="",{c("item")}="",{c("amt")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, CG_HIDDEN, {'net': MONEY, 'date_u': DATE, 'net_u': MONEY, 'rd': DATE})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['sup'], C['item']], C['err'], last, CG1)
    dv(ws, '=L_材料商', f'{C["sup"]}{R0}:{C["sup"]}{CG1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{CG1}', warn=True)
    dv(ws, '=L_材料类别', f'{C["cat"]}{R0}:{C["cat"]}{CG1}', warn=True)
    dv(ws, '是,否', f'{C["inv"]}{R0}:{C["inv"]}{CG1}')


# ===================================================================== 项目工费
def _gf(ws):
    C = GFc
    last = list_sheet(ws, GF_COLS, C, GF_INPUT, GF_HIDDEN, GF1, f'{CO} · 项目工费（项目经理、施工方的人工，记欠他的钱）',
                      '照项目经理的打款明细，一个项目一个工费项目一行：水电 30%、木工、瓦工、油工、主材对接费、搬运费、垃圾清理、开荒保洁、'
                      '防水补贴、增项……；计算说明照原来的写法（例如 6844.1×30%），金额填算出来的数。开工物料、减项填负数（冲成本、少付他）。'
                      '扣下来的质保金单独一行，工费项目选「质保金扣留」、金额填负数（例如 −1000）：不算成本，欠他的钱转成质保金，'
                      '以后退的时候在【资金台帐】选「退质保金」。付工费在【资金台帐】选「付项目经理工费」。项目空着＝公共工费（直接算营业成本）。',
                      {'date': 12, 'pm': 12, 'proj': 18, 'item': 14, 'calc': 26, 'amt': 12, 'note': 24, 'tip': 34},
                      'C4', TAB_PURPLE, note_h=72, hdr_h=40, fmts={'date': DATE, 'amt': MONEY})
    for r in range(R0, GF1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ui, pi = c('unit_i'), c('proj_i')
        a = f'ROUND({c("amt")},2)'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'unit_i': '=' + idx(c('pm'), '单位'),
            'proj_i': '=' + idx(c('proj'), '项目'),
            'item_i': '=' + idx(c('item'), '工费项目'),
            'ret': f'=IF({tr(c("item"))}="{RET_ITEM}",1,0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{ui}>0,ISNUMBER({c("amt")}),OR({tr(c("proj"))}="",{pi}>0)),1,0)',
            'cost_u': f'=IF(AND({c("ok")}=1,{c("ret")}=0),{a},0)',
            'pay_u': f'=IF({c("ok")}=0,0,IF({c("ret")}=1,-ABS({a}),{a}))',
            'ret_u': f'=IF(AND({c("ok")}=1,{c("ret")}=1),ABS({a}),0)',
            'rd': rd_of(c('ok'), pi, c('date_u')),
            'tip': codechain(datechecks(c('date'), '日期', '（开账以前的不算：开账时欠他的填在【往来单位】的期初应付）') + [
                (f'{tr(c("pm"))}=""', '缺项目经理／施工方'),
                (f'{ui}=0', '项目经理不在【往来单位】（这一行没算）'),
                projcheck(c('proj'), pi),
                (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字（扣款、减项填负数）'),
                (f'{tr(c("item"))}=""', '注意：工费项目没选'),
                (f'{c("item_i")}=0', '注意：工费项目不在【基础资料】'),
                (f'AND({c("ret")}=1,{c("amt")}>0)', '注意：质保金扣留按扣下来算（应该填负数）'),
                (f'AND({tr(c("proj"))}="",{c("ret")}=0)', '注意：没选项目（算公共工费，直接进营业成本）'),
                (f'INDEX(单位类型码,{ui})<>{DWT["项目经理"]}', '注意：这个往来单位的类型不是项目经理'),
            ], empty_if=f'AND({c("date")}="",{tr(c("pm"))}="",{tr(c("proj"))}="",{tr(c("item"))}="",{c("amt")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, GF_HIDDEN, {'date_u': DATE, 'cost_u': MONEY, 'pay_u': MONEY, 'ret_u': MONEY, 'rd': DATE})
    finish(ws, C, GF_HIDDEN, C['tip'], GF1, last)
    print_to_last(ws, [C['date'], C['pm'], C['proj']], C['err'], last, GF1)
    dv(ws, '=L_项目经理', f'{C["pm"]}{R0}:{C["pm"]}{GF1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{GF1}', warn=True)
    dv(ws, '=L_工费项目', f'{C["item"]}{R0}:{C["item"]}{GF1}', warn=True)


# ===================================================================== 供应商扣款
def _kk(ws):
    C = KKc
    last = list_sheet(ws, KK_COLS, C, KK_INPUT, KK_HIDDEN, KK1, f'{CO} · 供应商扣款（付款时少付材料商、项目经理的钱）',
                      '照购货合同下面那几栏：返点、下浮（按总额算的）、水电费、进场费、刷卡手续费、罚款、质保金……一项一行，金额填正数'
                      '（少付他多少）。怎么记看【基础资料】的扣款类型：冲减成本（填了项目算那个项目的，空着算当月营业成本）、其他收入'
                      '（利润表「供应商扣款收入」）、质保金（扣着，以后退）。都会减少欠他的钱。',
                      {'date': 12, 'unit': 16, 'proj': 18, 'type': 11, 'amt': 12, 'note': 28, 'how': 10, 'tip': 34},
                      'C4', TAB_PURPLE, note_h=56, hdr_h=40, fmts={'date': DATE, 'amt': MONEY})
    hows = ','.join(f'"{t}"' for t in KK_HOW)
    H = {t: i + 1 for i, t in enumerate(KK_HOW)}
    for r in range(R0, KK1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ui, pi, hi = c('unit_i'), c('proj_i'), c('how_i')
        f = {
            'how': f'=IF({c("type_i")}=0,"",IF({hi}=0,"没设定",CHOOSE({hi},{hows})))',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'unit_i': '=' + idx(c('unit'), '单位'),
            'proj_i': '=' + idx(c('proj'), '项目'),
            'type_i': '=' + idx(c('type'), '扣款类型'),
            'how_i': f'=IF({c("type_i")}=0,0,INDEX(扣款记法码,{c("type_i")}))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{ui}>0,{hi}>0,ISNUMBER({c("amt")}),OR({tr(c("proj"))}="",{pi}>0)),1,0)',
            'amt_u': f'=IF({c("ok")}=1,ROUND({c("amt")},2),0)',
            'cost_u': f'=IF({hi}={H["冲减成本"]},-{c("amt_u")},0)',
            'inc_u': f'=IF({hi}={H["其他收入"]},{c("amt_u")},0)',
            'ret_u': f'=IF({hi}={H["质保金"]},{c("amt_u")},0)',
            'rd': (f'=IF({c("ok")}=0,0,IF(OR({hi}<>{H["冲减成本"]},{pi}=0),{c("date_u")},'
                   f'IF({sd_of(pi)}>0,MAX({c("date_u")},{sd_of(pi)}),0)))'),
            'tip': codechain(datechecks(c('date'), '日期', '（开账以前的不算）') + [
                (f'{tr(c("unit"))}=""', '缺材料商／项目经理'),
                (f'{ui}=0', '不在【往来单位】（这一行没算）'),
                (f'{tr(c("type"))}=""', '缺扣款类型'),
                (f'{c("type_i")}=0', '扣款类型不在【基础资料】（这一行没算）'),
                (f'{hi}=0', '这个扣款类型在【基础资料】没选怎么记（这一行没算）'),
                projcheck(c('proj'), pi),
                (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字（少付他的填正数）'),
                (f'{c("amt")}<0', '注意：金额是负数（多付他？）'),
            ], empty_if=f'AND({c("date")}="",{tr(c("unit"))}="",{tr(c("type"))}="",{c("amt")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, KK_HIDDEN, {'date_u': DATE, 'amt_u': MONEY, 'cost_u': MONEY, 'inc_u': MONEY, 'ret_u': MONEY, 'rd': DATE})
    finish(ws, C, KK_HIDDEN, C['tip'], KK1, last)
    print_to_last(ws, [C['date'], C['unit'], C['type']], C['err'], last, KK1)
    dv(ws, '=L_单位', f'{C["unit"]}{R0}:{C["unit"]}{KK1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{KK1}', warn=True)
    dv(ws, '=L_扣款类型', f'{C["type"]}{R0}:{C["type"]}{KK1}', warn=True)


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_COLS, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔：日期、账户、收支类别、收入或支出（一行只填一边），本账户余额自动接着算（这个账户记到这一行的余额）。'
                      '收客户的钱选定金、首期款……、项目必填；收款时银行、POS 扣的手续费填在「手续费」栏（这一行就记完，不用另起一行）。'
                      '付材料商选「付材料款」、付项目经理选「付项目经理工费」、退质保金选「退质保金」，往来单位必填；直接付钱算工地成本的'
                      '选项目费用类（家具家电、垃圾外运、售后维修……）并选项目；费用、其他收入选对应的类别（进利润表），部门填报销部门。'
                      '发工资、交社保个税冲【工资表】；借款、还款、付利息选借款编号；代收代付、借支选往来类，往来单位必填。'
                      '账户之间倒钱（取现、存现）：在转出的账户记一行支出，类别选「内部转账」、对方账户选转进去的，不用再记一行。'
                      '类别、项目、往来单位没选对的先算「待查」（报表首页有提示）。按日期顺序往下记，不要在中间插行。',
                      {'date': 11, 'acct': 10, 'cat': 13, 'proj': 17, 'unit': 13, 'loan': 9, 'memo': 30, 'inc': 12, 'out': 12, 'fee': 9,
                       'bal': 13, 'peer': 10, 'dept': 8, 'person': 8, 'note': 16, 'tip': 38},
                      'C4', TAB_ORANGE, note_h=96, hdr_h=48, fmts={'date': DATE, 'inc': MONEY, 'out': MONEY, 'fee': MONEY})
    need_unit = f'OR({{k0}}={K["材料款"]},{{k0}}={K["工费"]},{{k0}}={K["质保金"]},{{k0}}={K["往来"]})'
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        k0, pi, ui, li, ai = c('k0'), c('proj_i'), c('unit_i'), c('loan_i'), c('acct_i')
        pp = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        nu = need_unit.replace('{k0}', k0)
        p, u = tr(c('proj')), tr(c('unit'))
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acct_i': '=' + idx(c('acct'), '账户'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'k0': f'=IF({c("cat_i")}=0,0,INDEX(类别码,{c("cat_i")}))',
            'proj_i': '=' + idx(c('proj'), '项目'),
            'unit_i': '=' + idx(c('unit'), '单位'),
            'loan_i': '=' + idx(c('loan'), '借款'),
            'peer_i': f'=IF({k0}<>{K["内部转账"]},0,IF({pp}={ai},0,{pp}))',
            'dept_i': '=' + idx(c('dept'), '部门'),
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{ai}>0,OR(N({c("inc")})<>0,N({c("out")})<>0,N({c("fee")})<>0),'
                   f'OR({c("inc")}="",ISNUMBER({c("inc")})),OR({c("out")}="",ISNUMBER({c("out")})),OR({c("fee")}="",ISNUMBER({c("fee")}))),1,0)'),
            'mi': f'=IF({c("ok")}=0,0,(YEAR({c("date_u")})-YEAR(开账日))*12+MONTH({c("date_u")})-MONTH(开账日)+1)',
            'kind': (f'=IF({c("ok")}=0,0,IF(OR(AND({k0}={K["客户款"]},{pi}=0),AND({k0}={K["项目费用"]},{p}<>"",{pi}=0),AND({nu},{ui}=0),'
                     f'AND({k0}={K["内部转账"]},{c("peer_i")}=0)),0,{k0}))'),
            'pl_i': (f'=IF(OR({c("kind")}={K["费用"]},{c("kind")}={K["收入"]}),INDEX(类别项目码,{c("cat_i")}),'
                     f'IF(AND({c("kind")}={K["借款利息"]},OR({li}=0,N(INDEX(借款计提,MAX(1,{li})))=0)),{PL["财务费用"]},0))'),
            'gross': f'=IF({c("ok")}=1,N({c("inc")})-N({c("out")}),0)',
            'fee_u': f'=IF({c("ok")}=1,N({c("fee")}),0)',
            'net': f'={c("gross")}-{c("fee_u")}',
            'xfer': f'=IF({c("kind")}={K["内部转账"]},-{c("gross")},0)',
            'tbd': f'=IF(AND({c("ok")}=1,{c("kind")}=0),-{c("gross")},0)',
            'rd': (f'=IF({c("kind")}<>{K["项目费用"]},0,IF({pi}=0,{c("date_u")},IF({sd_of(pi)}>0,MAX({c("date_u")},{sd_of(pi)}),0)))'),
            'tip': codechain(datechecks(c('date'), '日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
                (f'{tr(c("acct"))}=""', '缺账户'),
                (f'{ai}=0', '账户不在【基础资料】的账户表'),
                (f'OR({nonnum(c("inc"))},{nonnum(c("out"))},{nonnum(c("fee"))})', '收入、支出、手续费要填数字'),
                (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
                (f'AND(N({c("inc")})=0,N({c("out")})=0,N({c("fee")})=0)', '没填金额'),
                (f'{tr(c("cat"))}=""', '缺收支类别（这笔先算「待查」）'),
                (f'{c("cat_i")}=0', '收支类别不在【基础资料】（先算「待查」）'),
                (f'{k0}=0', '这个收支类别在【基础资料】没选类型（先算「待查」）'),
                (f'AND({k0}={K["客户款"]},{p}="")', '收客户款要选项目（不然算「待查」）'),
                (f'AND(OR({k0}={K["客户款"]},{k0}={K["项目费用"]}),{p}<>"",{pi}=0)', '项目不在【项目台账】（先算「待查」）'),
                (f'AND({nu},{u}="")', '付材料款、工费、质保金、往来要选往来单位（不然算「待查」）'),
                (f'AND({nu},{ui}=0)', '往来单位不在【往来单位】表（先算「待查」）'),
                (f'AND({k0}={K["内部转账"]},{tr(c("peer"))}="")', '内部转账要选对方账户（不然算「待查」）'),
                (f'AND({k0}={K["内部转账"]},{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样；先算「待查」）'),
                (f'AND(OR({k0}={K["借款本金"]},{k0}={K["借款利息"]}),{tr(c("loan"))}<>"",{li}=0)',
                 '借款编号不在【短期借款】（本金算在短期借款里、利息算财务费用，借款汇总没有它）'),
                (f'AND(OR({k0}={K["借款本金"]},{k0}={K["借款利息"]}),{tr(c("loan"))}="")',
                 '注意：借款编号没选（本金算在短期借款里、利息算财务费用，借款汇总没有它）'),
                (f'AND({tr(c("peer"))}<>"",{k0}<>{K["内部转账"]})', '注意：只有内部转账才填对方账户（这一笔没记到对方账户）'),
                (f'AND({k0}={K["项目费用"]},{p}="")', '注意：没选项目（算公共工程费用，直接进营业成本）'),
                (f'AND(OR({k0}={K["费用"]},{k0}={K["收入"]}),{p}<>"")', '注意：费用、收入类不算项目成本（要算这个工地的，类别选项目费用类）'),
                (f'AND({k0}={K["材料款"]},{ui}>0,INDEX(单位类型码,MAX(1,{ui}))<>{DWT["材料商"]})', '注意：付材料款，往来单位的类型不是材料商'),
                (f'AND({k0}={K["工费"]},{ui}>0,INDEX(单位类型码,MAX(1,{ui}))<>{DWT["项目经理"]})', '注意：付工费，往来单位的类型不是项目经理'),
                (f'AND(N({c("bal")})<0,INDEX(账户类型,{ai})<>"私户",INDEX(账户类型,{ai})<>"备用金")', '注意：余额是负数（期初没填，或漏记了收入）'),
            ], empty_if=(f'AND({c("date")}="",{tr(c("acct"))}="",{tr(c("cat"))}="",{p}="",{u}="",{c("memo")}="",N({c("inc")})=0,'
                         f'N({c("out")})=0,N({c("fee")})=0,{tr(c("peer"))}="")')),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'gross': MONEY, 'net': MONEY, 'xfer': MONEY, 'fee_u': MONEY, 'tbd': MONEY,
                                     'rd': DATE})
        auto(ws, r, C['bal'], (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{ai}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{ai})+SUMIFS(${C["xfer"]}${R0}:{C["xfer"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{ai}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['acct'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{ZJ1}', warn=True)
    dv(ws, '=L_单位', f'{C["unit"]}{R0}:{C["unit"]}{ZJ1}', warn=True)
    dv(ws, '=L_借款', f'{C["loan"]}{R0}:{C["loan"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')
    dv(ws, '=L_部门', f'{C["dept"]}{R0}:{C["dept"]}{ZJ1}', warn=True)


# ===================================================================== 员工
def _yg(ws):
    C = YGc
    last = list_sheet(ws, YG_COLS, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} · 员工',
                      '一个员工一行：部门（决定工资算销售费用、管理费用还是营业成本，在【基础资料】的部门设定）、基本工资、每月默认的绩效、'
                      '津贴、个人社保、公司社保（【工资表】自动带，哪个月不一样就在工资表直接改）。离职了改状态、填离职日期，不要删行。',
                      {'name': 9, 'dept': 8, 'title': 11, 'state': 7, 'start': 11, 'end': 11, 'base': 10, 'perf': 10, 'allow': 10,
                       'soc_p': 10, 'soc_c': 10, 'tel': 13, 'bank': 22, 'note': 20, 'tip': 30},
                      'B4', TAB_GRAY, note_h=48, hdr_h=48,
                      fmts={'start': DATE, 'end': DATE, 'base': MONEY, 'perf': MONEY, 'allow': MONEY, 'soc_p': MONEY, 'soc_c': MONEY})
    for r in range(R0, YG1 + 1):
        p = EMPLOYEES[r - R0] if r - R0 < len(EMPLOYEES) else None
        if p:
            for k, v in zip(['name', 'dept', 'title', 'state', 'base', 'note'], p):
                if v is not None:
                    ws[f'{C[k]}{r}'] = v
    for r in range(R0, YG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = tr(c('name'))
        prev = lambda k: '0' if r == R0 else f'{C[k]}{r - 1}'
        rng_ = lambda k: f'${C[k]}${R0}:${C[k]}${YG1}'
        f = {
            'dept_i': '=' + idx(c('dept'), '部门'),
            'ke': f'={prev("ke")}+IF({n}<>"",1,0)',
            'el': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("ke")},0))&"","")',
            'tip': codechain([
                (f'COUNTIF({rng_("name")},{esc(n)})>1', '姓名重复（只认第一个；同名的加字区分）'),
                (f'OR({nonnum(c("base"))},{nonnum(c("perf"))},{nonnum(c("allow"))},{nonnum(c("soc_p"))},{nonnum(c("soc_c"))})', '金额要填数字'),
                (f'OR({nonnum(c("start"))},{nonnum(c("end"))})', '入职、离职日期要填日期'),
                (f'{tr(c("dept"))}=""', '注意：部门没选（工资按管理费用算）'),
                (f'{c("dept_i")}=0', '注意：部门不在【基础资料】（工资按管理费用算）'),
                (f'AND({tr(c("state"))}<>"",{tr(c("state"))}<>"在职",{tr(c("state"))}<>"离职")', '注意：状态填 在职 或 离职'),
                (f'AND(ISNUMBER({c("end")}),{tr(c("state"))}<>"离职")', '注意：填了离职日期，状态还不是离职'),
            ], empty_if=f'{n}=""'),
        }
        put(ws, r, C, f, YG_HIDDEN)
    dv(ws, '=L_部门', f'{C["dept"]}{R0}:{C["dept"]}{YG1}', warn=True)
    dv(ws, '在职,离职', f'{C["state"]}{R0}:{C["state"]}{YG1}')
    finish(ws, C, YG_HIDDEN, C['tip'], YG1, last)
    print_to_last(ws, [C['name']], C['ke'], last, YG1)


# ===================================================================== 工资表
def _gz(ws):
    C = GZc
    last = list_sheet(ws, GZ_COLS, C, GZ_INPUT, GZ_HIDDEN, GZ1, f'{CO} · 工资表（一个人一个月一行）',
                      '每个月每个人一行：工资月份（填那个月任何一天）、姓名；部门、基本工资、绩效、津贴、个人社保、公司社保（淡绿）自动带【员工】的，'
                      '这个月不一样就直接改。提成自动带【提成登记】这个人这个月的。应发＝基本＋绩效＋提成＋津贴－考勤扣款－其他扣款，'
                      '实发＝应发－个人社保－个人公积金－个税。月底记欠员工的实发工资（发的时候在【资金台帐】选「发工资」），'
                      '扣下来的社保、个税和公司交的社保公积金记代扣代缴（交的时候选「缴社保公积金个税」）；工资（不含提成）＋公司社保公积金'
                      '按部门算销售费用、管理费用或营业成本，提成按【提成登记】算（有项目的算项目成本）。',
                      {'month': 10, 'emp': 8, 'dept': 8, 'days': 7, 'act': 7, 'base': 10, 'perf': 10, 'comm': 10, 'allow': 9, 'absent': 9,
                       'other': 9, 'gross': 11, 'soc_p': 9, 'fund_p': 9, 'tax': 8, 'net': 11, 'soc_c': 9, 'fund_c': 9, 'note': 18, 'tip': 32},
                      'C4', TAB_GREEN, note_h=84, hdr_h=48,
                      fmts={'month': MONTH_CN, 'days': NUM, 'act': NUM, 'absent': MONEY, 'other': MONEY, 'fund_p': MONEY, 'tax': MONEY,
                            'fund_c': MONEY}, calc=GZ_CALC)
    for r in range(R0, GZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ei = c('emp_i')
        dflt = lambda name: f'=IF({ei}=0,"",IF(N(INDEX({name},{ei}))=0,"",INDEX({name},{ei})))'
        calc_cell(ws, r, C['dept'], f'=IF({ei}=0,"",INDEX(员工部门,{ei})&"")')
        for k, name in (('base', '员工基本工资'), ('perf', '员工绩效'), ('allow', '员工津贴'), ('soc_p', '员工个人社保'), ('soc_c', '员工公司社保')):
            calc_cell(ws, r, C[k], dflt(name), MONEY)
        above = (f'COUNTIFS(${C["emp_i"]}${R0}:{C["emp_i"]}{r - 1},{ei},${C["mu"]}${R0}:{C["mu"]}{r - 1},{c("mu")})=0' if r > R0 else 'TRUE')
        money = ['base', 'perf', 'allow', 'absent', 'other', 'soc_p', 'fund_p', 'tax', 'soc_c', 'fund_c']
        f = {
            'mu': f'=IF(ISNUMBER({c("month")}),EOMONTH({c("month")},0),0)',
            'emp_i': '=' + idx(c('emp'), '员工'),
            'dept_i': '=' + idx(c('dept'), '部门'),
            'line_i': f'=IF({c("dept_i")}=0,{WAGE_LINES.index("管理费用") + 1},INDEX(部门计入码,{c("dept_i")}))',
            'comm': f'=IF(OR({ei}=0,{c("mu")}=0),"",SUMIFS({tc("amt_u")},{tc("emp_i")},{ei},{tc("mu")},{c("mu")}))',
            'gross': (f'=IF({ei}=0,"",ROUND(N({c("base")})+N({c("perf")})+N({c("comm")})+N({c("allow")})-N({c("absent")})'
                      f'-N({c("other")}),2))'),
            'net': f'=IF({ei}=0,"",ROUND(N({c("gross")})-N({c("soc_p")})-N({c("fund_p")})-N({c("tax")}),2))',
            'ok': f'=IF(AND({c("mu")}>=开账日,{ei}>0,{above}),1,0)',
            'cost': f'=IF({c("ok")}=1,ROUND(N({c("gross")})-N({c("comm")})+N({c("soc_c")})+N({c("fund_c")}),2),0)',
            'wh': f'=IF({c("ok")}=1,ROUND(N({c("soc_p")})+N({c("fund_p")})+N({c("tax")})+N({c("soc_c")})+N({c("fund_c")}),2),0)',
            'tip': codechain([
                (f'NOT(ISNUMBER({c("month")}))', '工资月份没填或不是日期（填那个月任何一天）'),
                (f'{c("mu")}<开账日', '（开账以前月份的不算：开账时还欠的工资填在【基础资料】期初应付职工薪酬）'),
                (f'{tr(c("emp"))}=""', '缺姓名'),
                (f'{ei}=0', '姓名不在【员工】表'),
                (f'NOT({above})', '这个人这个月上面已经有一行（只算上面那行）'),
                ('OR(' + ','.join(nonnum(c(k)) for k in money) + ')', '金额要填数字'),
                (f'OR({nonnum(c("days"))},{nonnum(c("act"))})', '出勤天数要填数字'),
                (f'AND({tr(c("dept"))}<>"",{c("dept_i")}=0)', '注意：部门不在【基础资料】（按管理费用算）'),
                (f'N({c("net")})<0', '注意：实发是负数'),
            ], empty_if=f'AND({c("month")}="",{tr(c("emp"))}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, GZ_HIDDEN, {'comm': MONEY, 'gross': MONEY, 'net': MONEY, 'mu': DATE, 'cost': MONEY, 'wh': MONEY})
    finish(ws, C, GZ_HIDDEN, C['tip'], GZ1, last)
    print_to_last(ws, [C['month'], C['emp']], C['err'], last, GZ1)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{GZ1}', warn=True)
    dv(ws, '=L_部门', f'{C["dept"]}{R0}:{C["dept"]}{GZ1}', warn=True)


# ===================================================================== 提成登记
def _tc(ws):
    C = TCc
    last = list_sheet(ws, TC_COLS, C, TC_INPUT, TC_HIDDEN, TC1, f'{CO} · 提成登记（设计师、客户经理……的提成）',
                      '一笔提成一行：月份（哪个月的工资发，填那个月任何一天）、员工、项目、提成类型。基数（淡绿）自动带项目的标准产值'
                      '（设计费提成＝设计费，增项提成＝增减项合计；标准产值空着用合同造价），金额＝基数×比例，不一样就直接改。'
                      '有项目的算这个项目的成本（项目完工那天进营业成本）；没项目的按员工的部门算费用。【工资表】这个人这个月的「提成」'
                      '自动加这里的；工资表没有他的，提成单独记欠他的钱。',
                      {'month': 10, 'emp': 8, 'proj': 18, 'type': 10, 'base': 12, 'rate': 8, 'amt': 11, 'note': 24, 'tip': 32},
                      'C4', TAB_GREEN, note_h=60, hdr_h=48, fmts={'month': MONTH_CN, 'rate': RATE}, calc=TC_CALC)
    for r in range(R0, TC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ei, pi = c('emp_i'), c('proj_i')
        t = tr(c('type'))
        calc_cell(ws, r, C['base'], (f'=IF({pi}=0,"",IF({t}="设计费提成",N(INDEX(项目设计费,{pi})),IF({t}="增项提成",N(INDEX(项目增减项,{pi})),'
                                     f'IF(N(INDEX(项目标准产值,{pi}))<>0,INDEX(项目标准产值,{pi}),N(INDEX(项目造价,{pi}))))))'), MONEY)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("base")}),ISNUMBER({c("rate")})),ROUND({c("base")}*{c("rate")},2),"")', MONEY)
        f = {
            'mu': f'=IF(ISNUMBER({c("month")}),EOMONTH({c("month")},0),0)',
            'emp_i': '=' + idx(c('emp'), '员工'),
            'proj_i': '=' + idx(c('proj'), '项目'),
            'ok': f'=IF(AND({c("mu")}>=开账日,{ei}>0,ISNUMBER({c("amt")}),OR({tr(c("proj"))}="",{pi}>0)),1,0)',
            'amt_u': f'=IF({c("ok")}=1,ROUND({c("amt")},2),0)',
            'inpay': f'=IF({c("ok")}=0,0,IF(COUNTIFS({gz("emp_i")},{ei},{gz("mu")},{c("mu")},{gz("ok")},1)>0,1,0))',
            'line_i': (f'=IF({ei}=0,{WAGE_LINES.index("管理费用") + 1},IF(INDEX(员工部门序,{ei})=0,{WAGE_LINES.index("管理费用") + 1},'
                       f'INDEX(部门计入码,INDEX(员工部门序,{ei}))))'),
            'rd': rd_of(c('ok'), pi, c('mu')),
            'tip': codechain([
                (f'NOT(ISNUMBER({c("month")}))', '月份没填或不是日期（填那个月任何一天）'),
                (f'{c("mu")}<开账日', '（开账以前月份的不算：开账时还欠的提成填在【基础资料】期初应付职工薪酬）'),
                (f'{tr(c("emp"))}=""', '缺员工'),
                (f'{ei}=0', '员工不在【员工】表（这一行没算）'),
                projcheck(c('proj'), pi),
                (f'OR({nonnum(c("base"))},{nonnum(c("rate"))})', '基数、比例要填数字'),
                (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填基数和比例，或直接填金额）'),
                (f'{t}=""', '注意：提成类型没选'),
                (f'{tr(c("proj"))}=""', '注意：没选项目（按员工的部门算费用，不算项目成本）'),
                (f'{c("inpay")}=0', '（这个月【工资表】没有他：提成单独记欠他的钱）'),
            ], empty_if=f'AND({c("month")}="",{tr(c("emp"))}="",{tr(c("proj"))}="",{c("rate")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, TC_HIDDEN, {'mu': DATE, 'amt_u': MONEY, 'rd': DATE})
    finish(ws, C, TC_HIDDEN, C['tip'], TC1, last)
    print_to_last(ws, [C['month'], C['emp'], C['proj']], C['err'], last, TC1)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{TC1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{TC1}', warn=True)
    dv(ws, ','.join(TC_TYPES), f'{C["type"]}{R0}:{C["type"]}{TC1}', warn=True, msg='不在清单里也可以')


# ===================================================================== 短期借款
def _jk(ws):
    C = JKc
    last = list_sheet(ws, JK_COLS, C, JK_INPUT, JK_HIDDEN, JK1, f'{CO} · 短期借款',
                      '一笔借款一行，借款编号自己编（资金台帐借款、还款、付利息都选它）。开账以前借的填「开账时余额」；开账以后借的不用填，'
                      '借进来的钱在【资金台帐】记「借款」。利息怎么记：付息时记＝付利息那天算财务费用；按月计提＝每月按月末余额×年利率÷12'
                      '算财务费用和应付利息，付利息时冲应付利息。灰格记到最后（最后一笔记录那个月）。',
                      {'no': 10, 'lender': 14, 'bdate': 11, 'amt': 12, 'bal0': 12, 'rate': 8, 'due': 11, 'mode': 10, 'repay': 14,
                       'note': 20, 'lent': 12, 'repaid': 12, 'bal': 12, 'int_paid': 11, 'int_due': 11, 'status': 8, 'tip': 32},
                      'B4', TAB_NAVY, note_h=60, hdr_h=48,
                      fmts={'bdate': DATE, 'amt': MONEY, 'bal0': MONEY, 'rate': RATE, 'due': DATE})
    kk_ = f'((YEAR(最后日)-YEAR(开账日))*12+MONTH(最后日)-MONTH(开账日)+1)'
    for r in range(R0, JK1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = tr(c('no'))
        prev = lambda k: '0' if r == R0 else f'{C[k]}{r - 1}'
        rng_ = lambda k: f'${C[k]}${R0}:${C[k]}${JK1}'
        acc = (f'ROUND(N({c("rate")})/12*(N({c("bal0")})*{kk_}+SUMPRODUCT(({zj("loan_i")}={i})*({zj("kind")}={K["借款本金"]})*{zj("gross")}'
               f'*({kk_}+1-{zj("mi")}))),2)')
        f = {
            'lent': f'=IF({n}="","",SUMIFS({zj("gross")},{zj("loan_i")},{i},{zj("kind")},{K["借款本金"]},{zj("gross")},">0"))',
            'repaid': f'=IF({n}="","",-SUMIFS({zj("gross")},{zj("loan_i")},{i},{zj("kind")},{K["借款本金"]},{zj("gross")},"<0"))',
            'bal': f'=IF({n}="","",ROUND(N({c("bal0")})+{c("lent")}-{c("repaid")},2))',
            'int_paid': f'=IF({n}="","",-SUMIFS({zj("gross")},{zj("loan_i")},{i},{zj("kind")},{K["借款利息"]}))',
            'int_due': f'=IF(OR({n}="",{c("mode_i")}=0),"",ROUND({acc}-{c("int_paid")},2))',
            'status': (f'=IF({n}="","",IF(AND({c("bal")}<=0.005,OR(N({c("bal0")})>0,{c("lent")}>0)),"已还清",'
                       f'IF(NOT(ISNUMBER({c("due")})),"未到期",IF({c("due")}<最后日,"已到期",'
                       f'IF({c("due")}-最后日<=N(\'{JC}\'!$B${SET["warn"]}),"快到期","未到期")))))'),
            'mode_i': f'=IF({tr(c("mode"))}="按月计提",1,0)',
            'k': f'={prev("k")}+IF({n}<>"",1,0)',
            'll': f'=IFERROR(INDEX({rng_("no")},MATCH({i},{rng_("k")},0))&"","")',
            'tip': codechain([
                (f'COUNTIF({rng_("no")},{esc(n)})>1', '借款编号重复（只认第一个）'),
                (f'OR({nonnum(c("amt"))},{nonnum(c("bal0"))})', '金额要填数字'),
                (nonnum(c('rate')), '年利率要填数字（例如 6%）'),
                (f'OR({nonnum(c("bdate"))},{nonnum(c("due"))})', '借款日期、到期日要填日期'),
                (f'AND({tr(c("mode"))}<>"",{tr(c("mode"))}<>"付息时记",{tr(c("mode"))}<>"按月计提")', '利息怎么记填 付息时记 或 按月计提'),
                (f'AND({c("mode_i")}=1,NOT(ISNUMBER({c("rate")})))', '按月计提要填年利率'),
                (f'N({c("bal")})<-0.005', '还的比借的多（看资金台帐有没有选错借款编号）'),
                (f'AND(N({c("bal0")})<>0,ISNUMBER({c("bdate")}),{c("bdate")}>=开账日)', '注意：开账以后借的，开账时余额不用填（借进来的钱在资金台帐记「借款」）'),
                (f'{tr(c("lender"))}=""', '注意：出借方没填'),
                (f'AND({c("status")}="已到期",N({c("bal")})>0.005)', '注意：已经到期还没还清'),
                (f'AND({c("status")}="快到期",N({c("bal")})>0.005)', '注意：快到期了'),
            ], empty_if=f'{n}=""'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, JK_HIDDEN, {'lent': MONEY, 'repaid': MONEY, 'bal': MONEY, 'int_paid': MONEY, 'int_due': MONEY})
    dv(ws, ','.join(JK_MODES), f'{C["mode"]}{R0}:{C["mode"]}{JK1}')
    dv(ws, '=L_单位', f'{C["lender"]}{R0}:{C["lender"]}{JK1}', warn=True, msg='不在【往来单位】也可以（只是记下来）')
    finish(ws, C, JK_HIDDEN, C['tip'], JK1, last)
    print_to_last(ws, [C['no']], C['k'], last, JK1)


# ===================================================================== 销项发票 / 进项发票
def _xp(ws):
    C = XPc
    last = list_sheet(ws, XP_COLS, C, XP_INPUT, XP_HIDDEN, XP1, f'{CO} · 销项发票（开给客户的）',
                      '只记开了票的：开票日期、发票号码、项目、价税合计（红字发票填负数）。税率空着＝【基础资料】的销项默认税率，税额、'
                      '不含税自动算。报表【发票跟踪】按项目看：需要发票的项目已开多少、按收款还要开多少、按合同还要开多少。',
                      {'date': 12, 'no': 14, 'proj': 18, 'kind': 13, 'total': 13, 'rate': 7, 'tax': 11, 'net': 12, 'note': 22, 'cus': 10,
                       'tip': 32},
                      'C4', TAB_NAVY, note_h=48, hdr_h=40, fmts={'date': DATE, 'total': MONEY}, calc=XP_CALC)
    for r in range(R0, XP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        pi = c('proj_i')
        calc_cell(ws, r, C['rate'], f'=IF({c("total")}="","",N(\'{JC}\'!$B${SET["xrate"]}))', '0%')
        f = {
            'tax': f'=IF(AND(ISNUMBER({c("total")}),ISNUMBER({c("rate")})),ROUND({c("total")}/(1+{c("rate")})*{c("rate")},2),"")',
            'net': f'=IF(AND(ISNUMBER({c("total")}),ISNUMBER({c("tax")})),ROUND({c("total")}-{c("tax")},2),"")',
            'cus': f'=IF({pi}=0,"",INDEX(项目客户,{pi})&"")',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'proj_i': '=' + idx(c('proj'), '项目'),
            'ok': f'=IF(AND({c("date_u")}>0,{pi}>0,ISNUMBER({c("total")})),1,0)',
            'amt_u': f'=IF({c("ok")}=1,ROUND({c("total")},2),0)',
            'tip': codechain([
                (f'NOT(ISNUMBER({c("date")}))', '开票日期没填或不是日期'),
                (f'{tr(c("proj"))}=""', '缺项目'),
                (f'{pi}=0', '项目不在【项目台账】'),
                (f'NOT(ISNUMBER({c("total")}))', '价税合计要填数字（红字发票填负数）'),
                (nonnum(c('rate')), '税率要填数字（例如 9%）'),
                (f'INDEX(项目要票,{pi})&""<>"是"', '注意：这个项目在【项目台账】没标「需要发票」'),
                (f'AND({tr(c("no"))}<>"",COUNTIF(${C["no"]}${R0}:${C["no"]}${XP1},{c("no")})>1)', '注意：发票号码重复'),
            ], empty_if=f'AND({c("date")}="",{tr(c("no"))}="",{tr(c("proj"))}="",{c("total")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, XP_HIDDEN, {'tax': MONEY, 'net': MONEY, 'date_u': DATE, 'amt_u': MONEY})
    finish(ws, C, XP_HIDDEN, C['tip'], XP1, last)
    print_to_last(ws, [C['date'], C['no'], C['proj']], C['err'], last, XP1)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{XP1}', warn=True)
    dv(ws, ','.join(INV_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{XP1}', warn=True, msg='不在清单里也可以')


def _jp(ws):
    C = JPc
    last = list_sheet(ws, JP_COLS, C, JP_INPUT, JP_HIDDEN, JP1, f'{CO} · 进项发票（材料商、施工方开来的）',
                      '只记收到的票：开票日期、发票号码、开票单位、项目（可以空）、价税合计。税率空着＝【基础资料】的进项默认税率。'
                      '报表【发票跟踪】按单位看：【材料采购】标了需要发票的净额，收到多少票、还差多少。',
                      {'date': 12, 'no': 14, 'unit': 16, 'proj': 18, 'kind': 13, 'total': 13, 'rate': 7, 'tax': 11, 'net': 12, 'note': 22,
                       'tip': 32},
                      'C4', TAB_NAVY, note_h=48, hdr_h=40, fmts={'date': DATE, 'total': MONEY}, calc=JP_CALC)
    for r in range(R0, JP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ui, pi = c('unit_i'), c('proj_i')
        calc_cell(ws, r, C['rate'], f'=IF({c("total")}="","",N(\'{JC}\'!$B${SET["jrate"]}))', '0%')
        f = {
            'tax': f'=IF(AND(ISNUMBER({c("total")}),ISNUMBER({c("rate")})),ROUND({c("total")}/(1+{c("rate")})*{c("rate")},2),"")',
            'net': f'=IF(AND(ISNUMBER({c("total")}),ISNUMBER({c("tax")})),ROUND({c("total")}-{c("tax")},2),"")',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'unit_i': '=' + idx(c('unit'), '单位'),
            'proj_i': '=' + idx(c('proj'), '项目'),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{ui}>0,ISNUMBER({c("total")}),OR({tr(c("proj"))}="",{pi}>0)),1,0)',
            'amt_u': f'=IF({c("ok")}=1,ROUND({c("total")},2),0)',
            'tip': codechain(datechecks(c('date'), '开票日期', '（开账以前的不算）') + [
                (f'{tr(c("unit"))}=""', '缺开票单位'),
                (f'{ui}=0', '开票单位不在【往来单位】'),
                projcheck(c('proj'), pi),
                (f'NOT(ISNUMBER({c("total")}))', '价税合计要填数字（红字发票填负数）'),
                (nonnum(c('rate')), '税率要填数字（例如 13%）'),
                (f'AND({tr(c("no"))}<>"",COUNTIF(${C["no"]}${R0}:${C["no"]}${JP1},{c("no")})>1)', '注意：发票号码重复'),
            ], empty_if=f'AND({c("date")}="",{tr(c("no"))}="",{tr(c("unit"))}="",{c("total")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, JP_HIDDEN, {'tax': MONEY, 'net': MONEY, 'date_u': DATE, 'amt_u': MONEY})
    finish(ws, C, JP_HIDDEN, C['tip'], JP1, last)
    print_to_last(ws, [C['date'], C['no'], C['unit']], C['err'], last, JP1)
    dv(ws, '=L_单位', f'{C["unit"]}{R0}:{C["unit"]}{JP1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{JP1}', warn=True)
    dv(ws, ','.join(INV_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{JP1}', warn=True, msg='不在清单里也可以')
