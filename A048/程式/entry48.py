"""Build A048-1_录入本.xlsx (entry book) for a construction company (施工项目、挂靠项目、材料／家具销售).
Every preset lives in 基础资料 (资金账户, 往来单位 with their defaults, 成本分类, 业务性质, 费用三级, 业务类型, lists); the entry
sheets fill most classification cells by themselves (light green = default formula, pick another value to change it):
合同台账 (one project per row; projects are only created here), 资金流水, 购销业务明细, 销项／进项发票明细 (电子税务局 export pasted
as is, 项目名称 on the right), 产值确认, 索赔扣款明细, 期初余额. The report book (A048-2) adds everything up."""
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout48 import *
from presets48 import *
import guide48

NUM = '#,##0.####;[Red]-#,##0.####;"-"'
RATE = '0%;[Red]-0%;"-"'
RATE2 = '0.0%;[Red]-0.0%;"-"'
FILL_CALC = fill('FFE2EFDA')             # formula by default, can be typed over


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


def yesno(x):
    return f'AND({tr(x)}<>"",{tr(x)}<>"是",{tr(x)}<>"否")'


def inlist(x, items):
    arr = ','.join('"' + t + '"' for t in items)
    return f'ISNUMBER(MATCH({tr(x)},{{{arr}}},0))'


def wild(x):
    return f'SUMPRODUCT(--ISNUMBER(FIND({{"*","?","~"}},{x})))>0'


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


DV_MSG = '不在清单里：先到【基础资料】（项目到【合同台账】）加上，不然报表找不到它'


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


def put(ws, r, cmap, f, hidden, fmts=None, calc=()):
    fmts = fmts or {}
    for k, v in f.items():
        if k in calc:
            calc_cell(ws, r, cmap[k], v, fmts.get(k))
        elif k in hidden:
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


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def ht(k):
    return rng(HT, HTc[k], R0, HT1)


def zj(k):
    return rng(ZJ, ZJc[k], R0, ZJ1)


def gx(k):
    return rng(GX, GXc[k], R0, GX1)


def qc(k):
    return rng(QC, QCc[k], R0, QC1)


def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    guide48.entry_guide(s[SM])
    _ht(s[HT])
    _zj(s[ZJ])
    _gx(s[GX])
    _fp(s[XX], '销项')
    _fp(s[JX], '进项')
    _cz(s[CZ])
    _sp(s[SP])
    _qc(s[QC])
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
    names = {'提示': f"{q(MSG)}$A$2:$A$400", '开账日': f"{q(JC)}${JHc['misc']}$5", '最后日': f"{q(JC)}${JHc['misc']}$6",
             '公司名称': st('name'), '默认账户': st('acct'), '默认部门': st('dept'), '默认主体': st('subj'),
             '默认合同类型': st('ht_bt'), '默认购销类型': st('gx_bt'), '默认性质': st('nature'), '默认状态': st('status'),
             '收入业务性质': st('inc_biz'), '附加税率': st('add'), '印花税率': st('stamp'), '水利基金率': st('water'),
             '所得税率': st('cit'),
             '账户': J(ACCc['name'], ACC0, ACC1), '账户期初': J(ACCc['open'], ACC0, ACC1),
             '单位': J(DWc['name'], DW0, DW1), '单位类型': J(DWc['type'], DW0, DW1), '单位开票名': J(DWc['inv'], DW0, DW1),
             '单位项目预设': J(DWc['pdef'], DW0, DW1), '单位成本分类': J(DWc['cat'], DW0, DW1), '单位三级': J(DWc['l3'], DW0, DW1),
             '单位部门': J(DWc['dept'], DW0, DW1), '单位有应付': J(DWc['ap'], DW0, DW1), '单位第一': J(DWc['one'], DW0, DW1),
             '成本分类': J(CCc['name'], CC0, CC1), '成本分类业务性质': J(CCc['biz'], CC0, CC1),
             '业务性质': J(BZc['name'], BZ0, BZ1), '业务性质收支': J(BZc['dir'], BZ0, BZ1), '业务性质关联': J(BZc['link'], BZ0, BZ1),
             '业务性质计成本': J(BZc['cost'], BZ0, BZ1), '业务性质发票': J(BZc['inv'], BZ0, BZ1),
             '三级': J(L3c['name'], L30, L31), '三级项目分类': J(L3c['proj'], L30, L31), '三级公司分类': J(L3c['co'], L30, L31),
             '三级报表明细': J(L3c['rep'], L30, L31), '三级业务性质': J(L3c['biz'], L30, L31),
             '业务类型': J(BTc['name'], BT0, BT1), '业务类型用在': J(BTc['use'], BT0, BT1), '业务类型税率': J(BTc['rate'], BT0, BT1),
             '业务类型确认方式': J(BTc['rmode'], BT0, BT1), '业务类型项目类型': J(BTc['ptype'], BT0, BT1),
             '业务类型去向': J(BTc['dest'], BT0, BT1), '业务类型成本分类': J(BTc['cat'], BT0, BT1),
             '业务类型三级': J(BTc['l3'], BT0, BT1), '业务类型收入类别': J(BTc['rev'], BT0, BT1),
             '其他项目': J(LISTc['其他核算项目'], LS0, LS1), '去向清单': J(LISTc['交付/去向'], LS0, LS1),
             '项目': ht('name'), '项目客户': ht('cus'), '项目税率': ht('rate'), '项目合同价': ht('amt'), '项目结算价': ht('final'),
             '项目确认方式': ht('rmode'), '项目性质列': ht('nature')}

    def dyn(c, r0, r1, numeric=False):
        cnt = f'COUNT({q(JC)}${c}${r0}:${c}${r1})' if numeric else f'COUNTIF({q(JC)}${c}${r0}:${c}${r1},"?*")'
        return f'OFFSET({q(JC)}${c}${r0},0,0,MAX(1,{cnt}),1)'

    def compact(c, kc, r0, r1):
        return f'OFFSET({q(JC)}${c}${r0},0,0,MAX(1,MAX({q(JC)}${kc}${r0}:${kc}${r1})),1)'
    names.update({'L_账户': dyn(ACCc['name'], ACC0, ACC1), 'L_成本分类': dyn(CCc['name'], CC0, CC1),
                  'L_业务性质': dyn(BZc['name'], BZ0, BZ1), 'L_三级': dyn(L3c['name'], L30, L31),
                  'L_往来': compact(DWc['la'], DWc['ka'], DW0, DW1), 'L_客户': compact(DWc['lc'], DWc['kc'], DW0, DW1),
                  'L_员工': compact(DWc['le'], DWc['ke'], DW0, DW1),
                  'L_合同类型': compact(JHc['bt_ht'], JHc['bt_ht_k'], BT0, BT1),
                  'L_购销类型': compact(JHc['bt_gx'], JHc['bt_gx_k'], BT0, BT1),
                  'L_项目': f"OFFSET({q(JC)}${JHc['proj']}${HP0},0,0,MAX(1,{q(JC)}${JHc['misc']}$7),1)"})
    for t in LIST_NAMES:
        names['L_' + t.replace('/', '')] = dyn(LISTc[t], LS0, LS1, numeric=(t == '税率'))
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def L_(t):
    """defined name of a simple list in 基础资料"""
    return '=L_' + t.replace('/', '')


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    last = JC_LAST
    title(ws, f'{CO} · 基础资料（录入本：所有预设都在这里，改一次全部的表跟着变）', last)
    note(ws, '淡黄格手填、灰格自动。①设置：各表的默认值和税率参数。②资金账户：期初余额填在【期初余额】（余额类别选「资金账户」）。'
             '③往来单位：客户、供应商、员工、其他都在这一张；「默认项目／成本分类／费用三级／部门」填了，资金流水选这个单位就自动带'
             '（客户在合同台账只有一个项目的，项目自动带）。④成本分类、⑤业务性质、⑥费用三级、⑦业务类型是对照表：'
             '资金流水选了费用三级就自动带成本分类（项目上、公司层面可以不一样），再按成本分类带业务性质，按业务性质带应收应付关联、'
             '是否计入成本、发票情况；购销业务明细按业务类型带税率、交付/去向、成本分类、费用三级。⑧清单：下拉的选项。'
             '报表按名字算：成本分类、业务性质、报表明细的名字不要改（可以加新的）。费用一级（跟成本分类重复）、费用二级、四级、'
             '归类状态、经办人已经拿掉；原来的费用二级变成费用三级的「报表明细」（经营报表、利润表、部门费用的管理费用明细按这个）。',
         last, height=92)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 34, 'B': 22, 'C': 2})
    secs = [('A', '①设置'), (ACCc['name'], '②资金账户'), (DWc['name'], '③往来单位（客户、供应商、员工、其他）'),
            (CCc['name'], '④成本分类'), (BZc['name'], '⑤业务性质（报表按这个分收入、还款、保证金、往来）'),
            (L3c['name'], '⑥费用三级（资金流水、购销选这个，成本分类自动带）'), (BTc['name'], '⑦业务类型（合同台账、购销业务明细）'),
            (LISTc[LIST_NAMES[0]], '⑧清单')]
    for c, t in secs:
        section(ws, 3, t, c)
    # ① 设置
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', COMPANY if k == 'name' else (OPEN_DATE if k == 'open' else SETTINGS.get(k)))
        if k == 'open':
            c.number_format = DATE
        elif k in ('add', 'stamp', 'water', 'cit'):
            c.number_format = '0.00%' if k in ('add', 'cit') else '0.000%'
    dv(ws, '=L_账户', f'B{SET["acct"]}')
    dv(ws, L_('部门'), f'B{SET["dept"]}')
    dv(ws, L_('合同主体'), f'B{SET["subj"]}')
    dv(ws, '=L_合同类型', f'B{SET["ht_bt"]}')
    dv(ws, '=L_购销类型', f'B{SET["gx_bt"]}')
    dv(ws, L_('项目性质'), f'B{SET["nature"]}')
    dv(ws, L_('项目状态'), f'B{SET["status"]}')
    dv(ws, '=L_业务性质', f'B{SET["inc_biz"]}')
    m = JHc['misc']
    o = f'B{SET["open"]}'
    helper(ws, 4, m, '开账日、最后日、项目下拉个数')
    helper(ws, 5, m, f'=IF(ISNUMBER({o}),INT({o}),DATE(2026,1,1))', DATE)
    helper(ws, 6, m, f'=MAX({m}5,MAX({zj("date_u")}))', DATE)
    helper(ws, 7, m, f'=MAX({ht("k")})+COUNTIF({rng(JC, LISTc["其他核算项目"], LS0, LS1)},"?*")', INT)
    # ② 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '备注', '期初余额（【期初余额】表）', '当前余额（记到最后）', '提示'], height=36)
    widths(ws, {ACCc['name']: 14, ACCc['note']: 18, ACCc['open']: 14, ACCc['bal']: 14, ACCc['tip']: 24})
    for i in range(ACC0, ACC1 + 1):
        pre = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None, None)
        inp(ws, i, ACCc['name'], pre[0])
        inp(ws, i, ACCc['note'], pre[1] or None)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['open'], f'=IF({a}="",0,SUMIFS({qc("amt")},{qc("type")},"资金账户",{qc("obj")},{esc(tr(a))},'
                                 f'{qc("cut_u")},"<="&开账日))', MONEY)
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND({ACCc["open"]}{i}+SUMIFS({zj("net")},{zj("acct_i")},{j},'
                                f'{zj("date_u")},">="&开账日),2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(tr(a))})>1', '账户名称重复（流水只算在第一个）'),
            (wild(a), '名称里不要有 * ? ~（报表会认错）'),
            (f'AND({j}>1,COUNTIF(${ACCc["name"]}${ACC0}:{ACCc["name"]}{i - 1},"?*")<{j - 1})', '注意：上面有空行（账户要连着填）'),
        ], empty_if=f'{a}=""'))
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    _jc_units(ws)
    _jc_tables(ws)
    _jc_lists(ws)


def _jc_units(ws):
    C = DWc
    heads(ws, 4, C['name'], ['名称（各表都选这个）', '类型', '开票名称（发票上的全称；空＝跟名称一样）', '默认项目（资金流水选这个单位就带）',
                             '默认成本分类', '默认费用三级', '默认部门', '备注', '提示'], height=52)
    for k, h in [('one', '第一个'), ('ap', '购销有应付'), ('only', '合同台账唯一项目'), ('pdef', '项目预设'), ('kc', '客户序'), ('lc', '客户下拉'),
                 ('ke', '员工序'), ('le', '员工下拉'), ('kn', '应付序'), ('ln', '应付表'), ('ka', '全部序'), ('la', '全部下拉'), ('err', '错')]:
        head(ws, 4, C[k], h, helper=True)
    widths(ws, {C['name']: 26, C['type']: 7, C['inv']: 22, C['proj']: 16, C['cat']: 14, C['l3']: 12, C['dept']: 10, C['note']: 16,
                C['tip']: 30})
    nm = rng(JC, C['name'], DW0, DW1)
    for i in range(DW0, DW1 + 1):
        pre = UNITS[i - DW0] if i - DW0 < len(UNITS) else (None,) * 8
        for k, v in zip(['name', 'type', 'inv', 'proj', 'cat', 'l3', 'dept', 'note'], pre):
            inp(ws, i, C[k], v or None)
        c = lambda k: f'{C[k]}{i}'
        n = tr(c('name'))
        j = i - DW0 + 1
        prev = lambda k: f'N({C[k]}{i - 1})' if i > DW0 else '0'
        f = {
            'one': f'=IF({n}="",0,IF(IFERROR(MATCH({esc(n)},{nm},0),0)={j},1,0))',
            'ap': f'=IF({c("one")}=0,0,IF(COUNTIFS({gx("unit_i")},{j},{gx("ap")},"<>0")>0,1,0))',
            'only': f'=IF({n}="","",IF(COUNTIF({ht("cus")},{esc(n)})=1,INDEX({ht("name")},MATCH({esc(n)},{ht("cus")},0))&"",""))',
            'pdef': f'=IF({tr(c("proj"))}<>"",{tr(c("proj"))},{c("only")})',
            'kc': f'=IF(AND({c("one")}=1,{tr(c("type"))}="客户"),{prev("kc")}+1,{prev("kc")})',
            'ke': f'=IF(AND({c("one")}=1,{tr(c("type"))}="员工"),{prev("ke")}+1,{prev("ke")})',
            'kn': f'=IF(AND({c("one")}=1,{tr(c("type"))}<>"客户",{tr(c("type"))}<>"员工"),{prev("kn")}+1,{prev("kn")})',
            'ka': f'=IF({c("one")}=1,{prev("ka")}+1,{prev("ka")})',
        }
        for k, kk in (('lc', 'kc'), ('le', 'ke'), ('ln', 'kn'), ('la', 'ka')):
            f[k] = f'=IFERROR(INDEX({nm},MATCH({j},{rng(JC, C[kk], DW0, DW1)},0))&"","")'
        for k, v in f.items():
            helper(ws, i, C[k], v, None if k in ('only', 'pdef', 'lc', 'le', 'ln', 'la') else INT)
        auto(ws, i, C['tip'], codechain([
            (f'{c("one")}=0', '名称重复（各表只认第一个）'),
            (wild(c('name')), '名称里不要有 * ? ~（报表会认错）'),
            (f'{tr(c("type"))}=""', '注意：类型没选（按「其他」算，会列在应付账款）'),
            (f'NOT({inlist(c("type"), DW_TYPES)})', '类型要选客户、供应商、员工、其他'),
            (f'AND({tr(c("proj"))}<>"",{idx(c("proj"), "项目")}=0,{idx(c("proj"), "其他项目")}=0)', '默认项目不在【合同台账】'),
            (f'AND({tr(c("cat"))}<>"",{idx(c("cat"), "成本分类")}=0)', '默认成本分类不在④成本分类'),
            (f'AND({tr(c("l3"))}<>"",{idx(c("l3"), "三级")}=0)', '默认费用三级不在⑥费用三级'),
            (f'AND({tr(c("dept"))}<>"",COUNTIF({rng(JC, LISTc["部门"], LS0, LS1)},{esc(tr(c("dept")))})=0)', '默认部门不在⑧部门清单'),
        ], empty_if=f'{n}=""'))
        helper(ws, i, C['err'], err_flag(c('tip')), INT)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{DW0}:{C["type"]}{DW1}')
    dv(ws, '=L_项目', f'{C["proj"]}{DW0}:{C["proj"]}{DW1}')
    dv(ws, '=L_成本分类', f'{C["cat"]}{DW0}:{C["cat"]}{DW1}')
    dv(ws, '=L_三级', f'{C["l3"]}{DW0}:{C["l3"]}{DW1}')
    dv(ws, L_('部门'), f'{C["dept"]}{DW0}:{C["dept"]}{DW1}')
    tip_rules(ws, C['tip'], DW0, DW1)
    for k in DW_HID:
        ws.column_dimensions[C[k]].hidden = True


def _jc_tables(ws):
    # ④ 成本分类
    C = CCc
    heads(ws, 4, C['name'], ['成本分类', '默认业务性质', '说明', '提示'], height=36)
    widths(ws, {C['name']: 18, C['biz']: 12, C['note']: 30, C['tip']: 24})
    for i in range(CC0, CC1 + 1):
        pre = COST_CATS[i - CC0] if i - CC0 < len(COST_CATS) else (None,) * 3
        for k, v in zip(['name', 'biz', 'note'], pre):
            inp(ws, i, C[k], v or None)
        ws.cell(i, CI(C['note'])).alignment = A_WRAP
        a = f'{C["name"]}{i}'
        auto(ws, i, C['tip'], codechain([
            (f'COUNTIF(${C["name"]}${CC0}:${C["name"]}${CC1},{esc(tr(a))})>1', '名称重复'),
            (f'{tr(C["biz"] + str(i))}=""', '默认业务性质没选'),
            (f'{idx(C["biz"] + str(i), "业务性质")}=0', '默认业务性质不在⑤业务性质'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, '=L_业务性质', f'{C["biz"]}{CC0}:{C["biz"]}{CC1}')
    tip_rules(ws, C['tip'], CC0, CC1)
    # ⑤ 业务性质
    C = BZc
    heads(ws, 4, C['name'], ['业务性质', '收支', '默认应收应付关联', '默认是否计入成本', '默认发票情况', '说明（报表哪里用）', '提示'], height=36)
    widths(ws, {C['name']: 13, C['dir']: 6, C['link']: 10, C['cost']: 8, C['inv']: 9, C['note']: 30, C['tip']: 24})
    for i in range(BZ0, BZ1 + 1):
        pre = BIZ[i - BZ0] if i - BZ0 < len(BIZ) else (None,) * 6
        for k, v in zip(['name', 'dir', 'link', 'cost', 'inv', 'note'], pre):
            inp(ws, i, C[k], v or None)
        ws.cell(i, CI(C['note'])).alignment = A_WRAP
        a = f'{C["name"]}{i}'
        auto(ws, i, C['tip'], codechain([
            (f'COUNTIF(${C["name"]}${BZ0}:${C["name"]}${BZ1},{esc(tr(a))})>1', '名称重复'),
            (f'NOT({inlist(C["dir"] + str(i), BZ_DIRS)})', '收支要选收入、支出或收支'),
            (yesno(C['cost'] + str(i)), '是否计入成本要选是或否'),
            (f'AND({inlist(C["dir"] + str(i), ["收入", "收支"])},NOT({inlist(a, INC_BIZ)}))',
             '注意：报表的收入行只有工程款、银行贷款、退回保证金、往来、政策补贴/返还、取现、其他收入（这个收入算不进本月账号汇总）'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, ','.join(BZ_DIRS), f'{C["dir"]}{BZ0}:{C["dir"]}{BZ1}')
    dv(ws, L_('应收应付关联'), f'{C["link"]}{BZ0}:{C["link"]}{BZ1}')
    dv(ws, L_('是否'), f'{C["cost"]}{BZ0}:{C["cost"]}{BZ1}')
    dv(ws, L_('发票情况'), f'{C["inv"]}{BZ0}:{C["inv"]}{BZ1}')
    tip_rules(ws, C['tip'], BZ0, BZ1)
    # ⑥ 费用三级
    C = L3c
    heads(ws, 4, C['name'], ['费用三级', '成本分类（项目上发生的）', '成本分类（公司层面：项目空着或其他核算项目；空＝同左）',
                             '报表明细（原费用二级：管理费用明细按这个）', '业务性质（空＝收入按设置、支出按成本分类）', '说明', '提示'], height=64)
    widths(ws, {C['name']: 14, C['proj']: 16, C['co']: 16, C['rep']: 14, C['biz']: 12, C['note']: 26, C['tip']: 24})
    for i in range(L30, L31 + 1):
        pre = LEVEL3[i - L30] if i - L30 < len(LEVEL3) else (None,) * 6
        for k, v in zip(['name', 'proj', 'co', 'rep', 'biz', 'note'], pre):
            inp(ws, i, C[k], v or None)
        ws.cell(i, CI(C['note'])).alignment = A_WRAP
        a = f'{C["name"]}{i}'
        cell = lambda k: f'{C[k]}{i}'
        auto(ws, i, C['tip'], codechain([
            (f'COUNTIF(${C["name"]}${L30}:${C["name"]}${L31},{esc(tr(a))})>1', '名称重复（只认第一个）'),
            (wild(a), '名称里不要有 * ? ~（报表会认错）'),
            (f'{tr(cell("proj"))}=""', '成本分类（项目上）没选'),
            (f'{idx(cell("proj"), "成本分类")}=0', '成本分类（项目上）不在④成本分类'),
            (f'AND({tr(cell("co"))}<>"",{idx(cell("co"), "成本分类")}=0)', '成本分类（公司层面）不在④成本分类'),
            (f'AND({tr(cell("biz"))}<>"",{idx(cell("biz"), "业务性质")}=0)', '业务性质不在⑤业务性质'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, '=L_成本分类', f'{C["proj"]}{L30}:{C["co"]}{L31}')
    dv(ws, L_('报表明细'), f'{C["rep"]}{L30}:{C["rep"]}{L31}', warn=True,
       msg='报表明细不在⑧清单：经营报表、利润表、部门费用的管理费用明细只认清单里的名字')
    dv(ws, '=L_业务性质', f'{C["biz"]}{L30}:{C["biz"]}{L31}')
    tip_rules(ws, C['tip'], L30, L31)
    # ⑦ 业务类型
    C = BTc
    heads(ws, 4, C['name'], ['业务类型', '用在', '默认税率', '合同：收入确认方式', '合同：项目类型', '购销：交付/去向', '购销：成本分类',
                             '购销：费用三级', '购销：收入类别（销售才填）', '说明', '提示'], height=52)
    widths(ws, {C['name']: 13, C['use']: 9, C['rate']: 7, C['rmode']: 10, C['ptype']: 9, C['dest']: 12, C['cat']: 10, C['l3']: 9,
                C['rev']: 12, C['note']: 34, C['tip']: 22})
    for i in range(BT0, BT1 + 1):
        pre = BTYPES[i - BT0] if i - BT0 < len(BTYPES) else (None,) * 10
        for k, v in zip(['name', 'use', 'rate', 'rmode', 'ptype', 'dest', 'cat', 'l3', 'rev', 'note'], pre):
            inp(ws, i, C[k], v if v not in ('', None) else None, '0%' if k == 'rate' else None)
        ws.cell(i, CI(C['note'])).alignment = A_WRAP
        a = f'{C["name"]}{i}'
        cell = lambda k: f'{C[k]}{i}'
        auto(ws, i, C['tip'], codechain([
            (f'COUNTIF(${C["name"]}${BT0}:${C["name"]}${BT1},{esc(tr(a))})>1', '名称重复'),
            (f'NOT({inlist(cell("use"), BT_USES)})', '用在要选合同、购销或合同+购销'),
            (nonnum(cell('rate')), '默认税率要填数字'),
            (f'AND({tr(cell("dest"))}<>"",COUNTIF(去向清单,{tr(cell("dest"))})=0)', '交付/去向不在⑧清单'),
            (f'AND({tr(cell("cat"))}<>"",{idx(cell("cat"), "成本分类")}=0)', '成本分类不在④成本分类'),
            (f'AND({tr(cell("l3"))}<>"",{idx(cell("l3"), "三级")}=0)', '费用三级不在⑥费用三级'),
        ], empty_if=f'{tr(a)}=""'))
        # 合同、购销的下拉（按「用在」）
        j = i - BT0 + 1
        pk = f'N({JHc["bt_ht_k"]}{i - 1})' if i > BT0 else '0'
        pg = f'N({JHc["bt_gx_k"]}{i - 1})' if i > BT0 else '0'
        helper(ws, i, JHc['bt_ht_k'], f'=IF(AND({tr(a)}<>"",ISNUMBER(SEARCH("合同",{cell("use")}))),{pk}+1,{pk})', INT)
        helper(ws, i, JHc['bt_gx_k'], f'=IF(AND({tr(a)}<>"",ISNUMBER(SEARCH("购销",{cell("use")}))),{pg}+1,{pg})', INT)
        nmr = rng(JC, C['name'], BT0, BT1)
        helper(ws, i, JHc['bt_ht'], f'=IFERROR(INDEX({nmr},MATCH({j},{rng(JC, JHc["bt_ht_k"], BT0, BT1)},0))&"","")')
        helper(ws, i, JHc['bt_gx'], f'=IFERROR(INDEX({nmr},MATCH({j},{rng(JC, JHc["bt_gx_k"], BT0, BT1)},0))&"","")')
    dv(ws, ','.join(BT_USES), f'{C["use"]}{BT0}:{C["use"]}{BT1}')
    dv(ws, L_('税率'), f'{C["rate"]}{BT0}:{C["rate"]}{BT1}')
    dv(ws, L_('收入确认方式'), f'{C["rmode"]}{BT0}:{C["rmode"]}{BT1}')
    dv(ws, L_('项目类型'), f'{C["ptype"]}{BT0}:{C["ptype"]}{BT1}')
    dv(ws, L_('交付/去向'), f'{C["dest"]}{BT0}:{C["dest"]}{BT1}')
    dv(ws, '=L_成本分类', f'{C["cat"]}{BT0}:{C["cat"]}{BT1}')
    dv(ws, '=L_三级', f'{C["l3"]}{BT0}:{C["l3"]}{BT1}')
    tip_rules(ws, C['tip'], BT0, BT1)


def _jc_lists(ws):
    for t in LIST_NAMES:
        c = LISTc[t]
        head(ws, 4, c, t)
        ws.column_dimensions[c].width = 10 if t not in ('报表明细', '其他核算项目', '交付/去向', '应收应付关联') else 14
        vals = LIST_VALUES[t]
        for i in range(LS0, LS1 + 1):
            v = vals[i - LS0] if i - LS0 < len(vals) else None
            inp(ws, i, c, v, '0%' if t == '税率' else None)
    ws.row_dimensions[4].height = 52
    # 项目下拉：合同台账（第一个、启用的）＋其他核算项目
    nh = f'MAX({ht("k")})'
    other = rng(JC, LISTc['其他核算项目'], LS0, LS1)
    head(ws, 4, JHc['proj'], '项目下拉', helper=True)
    for c in ('bt_ht_k', 'bt_ht', 'bt_gx_k', 'bt_gx'):
        head(ws, 4, JHc[c], {'bt_ht_k': '合同类型序', 'bt_ht': '合同类型下拉', 'bt_gx_k': '购销类型序', 'bt_gx': '购销类型下拉'}[c], helper=True)
    for i in range(HP0, HP1 + 1):
        j = i - HP0 + 1
        helper(ws, i, JHc['proj'], f'=IF({j}<={nh},IFERROR(INDEX({ht("name")},MATCH({j},{ht("k")},0))&"",""),'
                                   f'IFERROR(INDEX({other},{j}-{nh})&"",""))')
    for k in ('proj', 'bt_ht_k', 'bt_ht', 'bt_gx_k', 'bt_gx', 'misc'):
        ws.column_dimensions[JHc[k]].hidden = True


def proj_ok(p):
    """项目 typed and found in 合同台账 or 其他核算项目"""
    return f'OR({tr(p)}="",{idx(p, "项目")}>0,{idx(p, "其他项目")}>0)'


# ===================================================================== 合同台账
def _ht(ws):
    C = HTc
    last = list_sheet(ws, HT_COLS, C, HT_INPUT, HT_HIDDEN, HT1, f'{CO} · 合同台账（一个项目一行；项目只在这里建，别的表都选它）',
                      '项目名称写在这里以后，资金流水、购销、发票、产值确认的项目下拉就有它（启用状态选「停用」的不出现在下拉）。'
                      '淡绿格是自动带的预设值（合同主体、业务类型、项目性质、项目状态按【基础资料】①设置；项目类型、税率、收入确认方式按业务类型），'
                      '跟预设不一样就直接选别的。挂靠项目要填管理费比例和项目结算年份（利润表的挂靠费收入按结算年份算）。'
                      '开工/交付日期、预计完工日期、押金已经拿掉；项目一览表的押金那一栏也拿掉了。',
                      {'seq': 5, 'name': 18, 'cus': 14, 'subj': 8, 'owner': 12, 'btype': 11, 'nature': 7, 'ptype': 9, 'status': 8,
                       'sign': 11, 'syear': 7, 'amt': 14, 'final': 14, 'rate': 6, 'net': 13, 'rmode': 10, 'mfee': 7, 'wr': 7, 'wm': 6,
                       'acc': 11, 'wdue': 11, 'c1': 5, 'c2': 5, 'c3': 5, 'mgr': 8, 'note': 26, 'on': 6, 'tip': 36},
                      'C4', TAB_ORANGE, note_h=52,
                      fmts={'sign': DATE, 'acc': DATE, 'amt': MONEY, 'final': MONEY, 'mfee': RATE2, 'wr': RATE2, 'syear': INT, 'wm': INT},
                      calc=HT_CALC)
    nm = ht('name')
    for r in range(R0, HT1 + 1):
        c = lambda k: f'{C[k]}{r}'
        n = tr(c('name'))
        j = r - R0 + 1
        bt = f'IFERROR(MATCH({esc(tr(c("btype")))},业务类型,0),0)'
        prevk = f'N({C["k"]}{r - 1})' if r > R0 else '0'
        calc = {
            'subj': f'=IF({n}="","",默认主体&"")',
            'btype': f'=IF({n}="","",默认合同类型&"")',
            'nature': f'=IF({n}="","",默认性质&"")',
            'ptype': f'=IF({n}="","",IF({bt}=0,"",INDEX(业务类型项目类型,{bt})&""))',
            'status': f'=IF({n}="","",默认状态&"")',
            'syear': f'=IF(OR({n}="",NOT(ISNUMBER({c("acc")}))),"",YEAR({c("acc")}))',
            'rate': f'=IF({n}="","",IF({bt}=0,"",N(INDEX(业务类型税率,{bt}))))',
            'rmode': f'=IF({n}="","",IF({bt}=0,"",INDEX(业务类型确认方式,{bt})&""))',
            'on': f'=IF({n}="","","启用")',
        }
        for k, v in calc.items():
            calc_cell(ws, r, C[k], v, {'rate': RATE, 'syear': INT}.get(k))
        f = {
            'seq': f'=IF({n}="","",{j})',
            'net': f'=IF(OR({n}="",NOT(ISNUMBER({c("amt")}))),"",ROUND({c("amt")}/(1+N({c("rate")})),2))',
            'wdue': f'=IF(OR(NOT(ISNUMBER({c("acc")})),NOT(ISNUMBER({c("wm")}))),"",EDATE({c("acc")},{c("wm")}))',
            'one': f'=IF({n}="",0,IF(IFERROR(MATCH({esc(n)},{nm},0),0)={j},1,0))',
            'k': f'=IF(AND({c("one")}=1,{tr(c("on"))}<>"停用"),{prevk}+1,{prevk})',
        }
        f['tip'] = codechain([
            (f'{c("one")}=0', '项目名称重复（报表只认第一行）'),
            (wild(c('name')), '项目名称里不要有 * ? ~（报表会认错）'),
            (f'{idx(c("name"), "其他项目")}>0', '跟「其他核算项目」重名（在【基础资料】⑧清单）'),
            (f'AND({tr(c("cus"))}<>"",{idx(c("cus"), "单位")}=0)', '注意：客户/业主不在【基础资料】往来单位'),
            (f'{bt}=0', '业务类型没选或不在【基础资料】⑦业务类型'),
            (f'COUNTIF({rng(JC, LISTc["项目性质"], LS0, LS1)},{tr(c("nature"))})=0', '项目性质要选自营或挂靠（挂靠项目表按这个列）'),
            (f'AND({tr(c("status"))}<>"",COUNTIF({rng(JC, LISTc["项目状态"], LS0, LS1)},{tr(c("status"))})=0)', '项目状态不在清单'),
            (nonnum(c('amt')), '合同含税金额要填数字'),
            (nonnum(c('final')), '结算价要填数字'),
            (nonnum(c('rate')), '税率要填数字（9%＝0.09）'),
            (f'AND({c("sign")}<>"",NOT(ISNUMBER({c("sign")})))', '合同签订日期不是日期'),
            (f'AND({c("acc")}<>"",NOT(ISNUMBER({c("acc")})))', '验收/结算日期不是日期'),
            (f'AND({tr(c("nature"))}="挂靠",{tr(c("mfee"))}="")', '注意：挂靠项目要填管理费比例'),
            (f'AND({tr(c("nature"))}="挂靠",NOT(ISNUMBER({c("syear")})))', '注意：挂靠项目没填项目结算年份（利润表的挂靠费收入按结算年份算）'),
            (f'{tr(c("amt"))}=""', '注意：合同含税金额没填'),
        ], empty_if=f'{n}=""')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, HT_HIDDEN, {'seq': INT, 'net': MONEY, 'wdue': DATE, 'tip': None})
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{HT1}', warn=True)
    dv(ws, L_('合同主体'), f'{C["subj"]}{R0}:{C["subj"]}{HT1}', warn=True)
    dv(ws, '=L_合同类型', f'{C["btype"]}{R0}:{C["btype"]}{HT1}')
    dv(ws, L_('项目性质'), f'{C["nature"]}{R0}:{C["nature"]}{HT1}')
    dv(ws, L_('项目类型'), f'{C["ptype"]}{R0}:{C["ptype"]}{HT1}')
    dv(ws, L_('项目状态'), f'{C["status"]}{R0}:{C["status"]}{HT1}')
    dv(ws, L_('税率'), f'{C["rate"]}{R0}:{C["rate"]}{HT1}', warn=True)
    dv(ws, L_('收入确认方式'), f'{C["rmode"]}{R0}:{C["rmode"]}{HT1}')
    dv(ws, '有,无', f'{C["c1"]}{R0}:{C["c3"]}{HT1}')
    dv(ws, '=L_员工', f'{C["mgr"]}{R0}:{C["mgr"]}{HT1}', warn=True)
    dv(ws, L_('启用状态'), f'{C["on"]}{R0}:{C["on"]}{HT1}')
    finish(ws, C, HT_HIDDEN, C['tip'], HT1, last)
    print_to_last(ws, [C['name']], C['k'], last, HT1)


# ===================================================================== 资金流水
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_COLS, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金流水（所有银行、现金收付只记这一张）',
                      '每天照银行流水记：日期、资金账户、收/付款单位、摘要、收入或支出金额（一行只填一个），余额自动算。'
                      '后面淡绿格都是自动带的：资金账户＝【基础资料】默认账户；项目、费用三级、部门＝往来单位填的默认值（客户只有一个项目的自动带）；'
                      '选了费用三级就带成本分类（项目上、公司层面可以不一样）；收入默认业务性质「工程款」，支出按成本分类；'
                      '应收应付关联、是否计入成本、发票情况按业务性质（付给有应付的供应商＝冲应付、不计成本，成本在购销业务明细已经算了）。'
                      '跟实际不一样就直接选别的。问题提示红字要改：成本分类没选、收入的业务性质不是收入类……（本月账号汇总的差异就是这些行）。',
                      {'seq': 5, 'date': 11, 'vno': 6, 'acct': 10, 'unit': 18, 'memo': 30, 'inc': 13, 'out': 13, 'bal': 14, 'proj': 15,
                       'l3': 11, 'cat': 13, 'dept': 9, 'biz': 10, 'dir': 5, 'cost': 6, 'link': 8, 'inv': 7, 'note': 18, 'tip': 40},
                      'F4', TAB_ORANGE, note_h=64, fmts={'date': DATE, 'inc': MONEY, 'out': MONEY}, calc=ZJ_CALC)
    fin = lambda items: ','.join('"' + t + '"' for t in items)
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ok = c('ok')
        top = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        unit_i, l3_i, cat_i, biz_i = c('unit_i'), c('l3_i'), c('cat_i'), c('biz_i')
        isin = c('isin')
        calc = {
            'acct': f'=IF({ok}=0,"",默认账户&"")',
            'proj': f'=IF(OR({ok}=0,{unit_i}=0),"",INDEX(单位项目预设,{unit_i})&"")',
            'l3': f'=IF(OR({ok}=0,{unit_i}=0),"",INDEX(单位三级,{unit_i})&"")',
            'cat': (f'=IF({ok}=0,"",IF({l3_i}>0,IF(AND({c("co")}=1,INDEX(三级公司分类,{l3_i})&""<>""),INDEX(三级公司分类,{l3_i})&"",'
                    f'INDEX(三级项目分类,{l3_i})&""),IF(AND({unit_i}>0,INDEX(单位成本分类,MAX(1,{unit_i}))&""<>""),'
                    f'INDEX(单位成本分类,MAX(1,{unit_i}))&"",IF({isin}=1,"非成本(往来/资金)",""))))'),
            'dept': f'=IF({ok}=0,"",IF(AND({unit_i}>0,INDEX(单位部门,MAX(1,{unit_i}))&""<>""),INDEX(单位部门,MAX(1,{unit_i}))&"",默认部门&""))',
            'biz': (f'=IF({ok}=0,"",IF(AND({l3_i}>0,INDEX(三级业务性质,MAX(1,{l3_i}))&""<>""),INDEX(三级业务性质,MAX(1,{l3_i}))&"",'
                    f'IF({isin}=1,收入业务性质&"",IF({cat_i}>0,INDEX(成本分类业务性质,{cat_i})&"",""))))'),
            'link': (f'=IF(OR({ok}=0,{biz_i}=0),"",IF(AND({isin}=0,{unit_i}>0,INDEX(单位有应付,MAX(1,{unit_i}))=1,'
                     f'INDEX(业务性质计成本,{biz_i})="是"),"冲应付",INDEX(业务性质关联,{biz_i})&""))'),
            'cost': f'=IF({ok}=0,"",IF({tr(c("link"))}="冲应付","否",IF({biz_i}=0,"",INDEX(业务性质计成本,{biz_i})&"")))',
            'inv': f'=IF(OR({ok}=0,{biz_i}=0),"",INDEX(业务性质发票,{biz_i})&"")',
        }
        for k, v in calc.items():
            calc_cell(ws, r, C[k], v)
        f = {
            'ok': f'=IF(OR({c("date")}<>"",{tr(c("inc"))}<>"",{tr(c("out"))}<>""),1,0)',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),"")',
            'seq': f'=IF({ok}=0,"",{r - R0 + 1})',
            'acct_i': '=' + idx(c('acct'), '账户'),
            'unit_i': '=' + idx(c('unit'), '单位'),
            'proj_i': '=' + idx(c('proj'), '项目'),
            'co': f'=IF(OR({tr(c("proj"))}="",{idx(c("proj"), "其他项目")}>0),1,0)',
            'l3_i': '=' + idx(c('l3'), '三级'),
            'cat_i': '=' + idx(c('cat'), '成本分类'),
            'biz_i': '=' + idx(c('biz'), '业务性质'),
            'isin': f'=IF(AND({tr(c("inc"))}<>"",{tr(c("out"))}=""),1,0)',
            'net': f'=IF({ok}=0,0,N({c("inc")})-N({c("out")}))',
            'bal': (f'=IF(OR({ok}=0,{c("acct_i")}=0,NOT(ISNUMBER({c("date_u")}))),"",IF({c("date_u")}<开账日,"",'
                    f'ROUND(INDEX(账户期初,{c("acct_i")})+SUMIFS({top("net")},{top("acct_i")},{c("acct_i")},{top("date_u")},">="&开账日),2)))'),
            'dir': f'=IF({ok}=0,"",IF({isin}=1,"收入",IF({tr(c("out"))}<>"","支出","")))',
            'rep': (f'=IF({l3_i}=0,"",IF(INDEX(三级报表明细,{l3_i})&""="",INDEX(三级,{l3_i})&"",INDEX(三级报表明细,{l3_i})&""))'),
            'cin': f'=IF(OR({ok}=0,{isin}=0),0,ISNUMBER(MATCH({tr(c("biz"))},{{{fin(INC_BIZ)}}},0))*1+({c("rep")}="{INTEREST}")*1)',
            'cout': (f'=IF(OR({ok}=0,{isin}=1,{tr(c("out"))}=""),0,ISNUMBER(MATCH({tr(c("cat"))},{{{fin(EXP_ROWS)}}},0))*1'
                     f'+AND({tr(c("cat"))}="{TAX_CAT}",{tr(c("l3"))}<>"{CIT}")*1+({tr(c("l3"))}="{CIT}")*1'
                     f'+ISNUMBER(MATCH({tr(c("biz"))},{{{fin(OUT_BIZ)}}},0))*1)'),
        }
        f['tip'] = codechain([
            (f'AND({tr(c("inc"))}<>"",{tr(c("out"))}<>"")', '收入、支出只能填一个（分两行记）'),
            (f'OR({nonnum(c("inc"))},{nonnum(c("out"))})', '金额要填数字'),
            (f'AND({tr(c("inc"))}="",{tr(c("out"))}="")', '注意：收入、支出都没填'),
            (f'NOT(ISNUMBER({c("date")}))', '日期没填或不是日期'),
            (f'{c("acct_i")}=0', '资金账户没选或不在【基础资料】②资金账户'),
            (f'NOT({proj_ok(c("proj"))})', '项目不在【合同台账】，也不是「其他核算项目」'),
            (f'AND({tr(c("l3"))}<>"",{l3_i}=0)', '费用三级不在【基础资料】⑥费用三级'),
            (f'{tr(c("cat"))}=""', '成本分类没选（报表归不进去）'),
            (f'{cat_i}=0', '成本分类不在【基础资料】④成本分类'),
            (f'{biz_i}=0', '业务性质没选或不在【基础资料】⑤业务性质'),
            (f'AND({isin}=1,{c("cin")}=0)', '收入的业务性质要选工程款、银行贷款、退回保证金、往来、政策补贴/返还、取现、其他收入'
                                            '（利息收入选费用三级「利息收入」），不然本月账号汇总有差异'),
            (f'AND({isin}=1,{c("cin")}>1)', '利息收入的业务性质不要选收入类（本月账号汇总会算两次）'),
            (f'AND({isin}=0,{c("cout")}=0)', '成本分类、业务性质对不上报表的支出行（本月账号汇总会有差异）：不是成本的支出，'
                                             '业务性质要选还款、保证金或往来'),
            (f'AND({isin}=0,{c("cout")}>1)', '成本费用的支出，业务性质不要选还款、保证金、往来（本月账号汇总会算两次）'),
            (yesno(c('cost')), '是否计入成本要选是或否'),
            (f'AND({tr(c("link"))}<>"",COUNTIF({rng(JC, LISTc["应收应付关联"], LS0, LS1)},{tr(c("link"))})=0)', '应收应付关联不在清单'),
            (f'AND({tr(c("link"))}="冲应付",{tr(c("cost"))}="是")', '冲应付的付款不要再计入成本（成本在购销业务明细已经算了）'),
            (f'AND({tr(c("link"))}="冲应付",{unit_i}=0)', '冲应付要选收/付款单位（应付账款按单位扣）'),
            (f'AND({tr(c("unit"))}<>"",{unit_i}=0)', '注意：收/付款单位不在【基础资料】往来单位'),
            (f'AND({tr(c("biz"))}="工程款",{tr(c("proj"))}="")', '注意：工程款没选项目（项目一览表、应收账款算不到）'),
            (f'AND(ISNUMBER({c("date_u")}),{c("date_u")}<开账日)', '（开账日以前的流水：不算余额）'),
        ], empty_if=f'{ok}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'seq': INT, 'bal': MONEY, 'date_u': DATE, 'net': MONEY, 'rep': None, 'tip': None, 'dir': None})
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_往来', f'{C["unit"]}{R0}:{C["unit"]}{ZJ1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{ZJ1}')
    dv(ws, '=L_三级', f'{C["l3"]}{R0}:{C["l3"]}{ZJ1}')
    dv(ws, '=L_成本分类', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}')
    dv(ws, L_('部门'), f'{C["dept"]}{R0}:{C["dept"]}{ZJ1}')
    dv(ws, '=L_业务性质', f'{C["biz"]}{R0}:{C["biz"]}{ZJ1}')
    dv(ws, L_('是否'), f'{C["cost"]}{R0}:{C["cost"]}{ZJ1}')
    dv(ws, L_('应收应付关联'), f'{C["link"]}{R0}:{C["link"]}{ZJ1}')
    dv(ws, L_('发票情况'), f'{C["inv"]}{R0}:{C["inv"]}{ZJ1}')
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['inc'], C['out']], C['isin'], last, ZJ1)


# ===================================================================== 购销业务明细
def _gx(ws):
    C = GXc
    last = list_sheet(ws, GX_COLS, C, GX_INPUT, GX_HIDDEN, GX1, f'{CO} · 购销业务明细（采购、分包、销售、入库、领用只录一次）',
                      '选业务类型（默认＝【基础资料】①设置），税率、交付/去向、成本分类、费用三级按【基础资料】⑦业务类型自动带（淡绿格，'
                      '不一样就直接选别的）；含税金额默认＝数量×含税单价，一口价直接填金额。交付/去向决定怎么记：采购入库＝先进存货、形成应付、不算成本；'
                      '直送现场＝形成应付、当期算成本；项目领用、销售出库＝从库存出、按加权平均成本算成本；不合格退回供应商＝冲减应付；'
                      '服务/分包、费用采购空着＝形成应付、算成本。同一批材料先入库、后领用要记两行。仓库、部门已经拿掉。',
                      {'seq': 5, 'date': 11, 'btype': 11, 'proj': 15, 'unit': 18, 'goods': 16, 'spec': 10, 'uom': 5, 'qty': 8,
                       'price': 10, 'amt': 12, 'rate': 6, 'net': 12, 'tax': 10, 'dest': 11, 'invno': 10, 'cat': 11, 'l3': 10, 'cost': 6,
                       'note': 18, 'tip': 36},
                      'F4', TAB_ORANGE, note_h=64, fmts={'date': DATE, 'qty': QTY, 'price': MONEY}, calc=GX_CALC)
    for r in range(R0, GX1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ok = c('ok')
        bt = c('bt_i')
        tbl = lambda name: f'INDEX({name},MAX(1,{bt}))&""'
        svc = (f'AND({bt}>0,{tbl("业务类型去向")}="",{tbl("业务类型收入类别")}="",'
               f'ISNUMBER(SEARCH("购销",{tbl("业务类型用在")})))')
        d = tr(c('dest'))
        calc = {
            'btype': f'=IF({ok}=0,"",默认购销类型&"")',
            'amt': f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")',
            'rate': f'=IF(OR({ok}=0,{bt}=0),"",N(INDEX(业务类型税率,{bt})))',
            'dest': f'=IF(OR({ok}=0,{bt}=0),"",INDEX(业务类型去向,{bt})&"")',
            'cat': f'=IF(OR({ok}=0,{bt}=0),"",INDEX(业务类型成本分类,{bt})&"")',
            'l3': f'=IF(OR({ok}=0,{bt}=0),"",INDEX(业务类型三级,{bt})&"")',
        }
        for k, v in calc.items():
            calc_cell(ws, r, C[k], v, {'amt': MONEY, 'rate': RATE}.get(k))
        l3i = idx(c('l3'), '三级')
        f = {
            'ok': (f'=IF(OR({c("date")}<>"",{tr(c("unit"))}<>"",{tr(c("goods"))}<>"",{tr(c("qty"))}<>"",'
                   f'{tr(c("price"))}<>""),1,0)'),
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),"")',
            'seq': f'=IF({ok}=0,"",{r - R0 + 1})',
            'bt_i': '=' + idx(c('btype'), '业务类型'),
            'proj_i': '=' + idx(c('proj'), '项目'),
            'unit_i': '=' + idx(c('unit'), '单位'),
            'net': f'=IF(NOT(ISNUMBER({c("amt")})),"",ROUND({c("amt")}/(1+N({c("rate")})),2))',
            'tax': f'=IF(NOT(ISNUMBER({c("net")})),"",ROUND({c("amt")}-{c("net")},2))',
            'cost': (f'=IF({ok}=0,"",IF(OR({d}="直送现场",{d}="项目领用",{d}="销售出库"),"是",'
                     f'IF(AND({d}="",{svc}),"是","否")))'),
            'ap': (f'=IF({ok}=0,0,IF(OR({d}="采购入库",{d}="直送现场"),N({c("amt")}),IF({d}="不合格退回供应商",-N({c("amt")}),'
                   f'IF(AND({d}="",{svc}),N({c("amt")}),0))))'),
            'rev': (f'=IF({ok}=0,"",IF(AND({bt}>0,{tbl("业务类型收入类别")}<>""),{tbl("业务类型收入类别")},'
                    f'IF({d}="销售出库","材料销售收入","")))'),
            'rep': (f'=IF({l3i}=0,"",IF(INDEX(三级报表明细,{l3i})&""="",INDEX(三级,{l3i})&"",INDEX(三级报表明细,{l3i})&""))'),
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({c("date")}))', '日期没填或不是日期'),
            (f'{bt}=0', '业务类型没选或不在【基础资料】⑦业务类型'),
            (f'NOT({proj_ok(c("proj"))})', '项目不在【合同台账】'),
            (f'OR({nonnum(c("qty"))},{nonnum(c("price"))})', '数量、单价要填数字'),
            (f'AND(NOT(ISNUMBER({c("amt")})),{d}<>"项目领用",{d}<>"盘亏")', '含税金额没算出来：填数量、含税单价，或直接填金额'),
            (nonnum(c('rate')), '税率要填数字（13%＝0.13）'),
            (f'AND({d}<>"",COUNTIF(去向清单,{d})=0)', '交付/去向不在清单'),
            (f'AND({tr(c("cost"))}="是",{tr(c("cat"))}="")', '成本分类没选（算成本要有分类）'),
            (f'AND({tr(c("cat"))}<>"",{idx(c("cat"), "成本分类")}=0)', '成本分类不在【基础资料】④成本分类'),
            (f'AND({tr(c("l3"))}<>"",{l3i}=0)', '费用三级不在【基础资料】⑥费用三级'),
            (f'AND({c("ap")}<>0,{c("unit_i")}=0)', '形成应付要选供应商（应付账款按单位算）'),
            (f'AND({d}="",NOT({svc}))', '注意：交付/去向空着，这一行不算成本也不形成应付'),
            (f'AND({tr(c("unit"))}<>"",{c("unit_i")}=0)', '注意：客户/供应商不在【基础资料】往来单位'),
            (f'AND({c("rev")}<>"",{tr(c("proj"))}="")', '注意：销售没选项目（应收账款按项目算）'),
        ], empty_if=f'{ok}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GX_HIDDEN, {'seq': INT, 'net': MONEY, 'tax': MONEY, 'date_u': DATE, 'ap': MONEY, 'rev': None, 'rep': None,
                                    'cost': None, 'tip': None})
    dv(ws, '=L_购销类型', f'{C["btype"]}{R0}:{C["btype"]}{GX1}')
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{GX1}')
    dv(ws, '=L_往来', f'{C["unit"]}{R0}:{C["unit"]}{GX1}', warn=True)
    dv(ws, L_('税率'), f'{C["rate"]}{R0}:{C["rate"]}{GX1}', warn=True)
    dv(ws, L_('交付/去向'), f'{C["dest"]}{R0}:{C["dest"]}{GX1}')
    dv(ws, '=L_成本分类', f'{C["cat"]}{R0}:{C["cat"]}{GX1}')
    dv(ws, '=L_三级', f'{C["l3"]}{R0}:{C["l3"]}{GX1}')
    finish(ws, C, GX_HIDDEN, C['tip'], GX1, last)
    print_to_last(ws, [C['date'], C['goods']], C['ok'], last, GX1)


# ===================================================================== 销项、进项发票明细（电子税务局导出原样贴）
def num(x):
    return f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥","")),0))'


def datev(x):
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月","-"),"日",""),"/","-")'
    return f'IF(ISNUMBER({x}),INT({x}),IFERROR(DATEVALUE(IFERROR(LEFT({s},FIND(" ",{s})-1),{s})),""))'


def _fp(ws, kind):
    xx = kind == '销项'
    C, spec, r1 = (XXc, XX_COLS, XX1) if xx else (JXc, JX_COLS, JX1)
    other, ours = ('buy', 'sell') if xx else ('sell', 'buy')
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} · {kind}发票明细（电子税务局导出的整张表从 A4 开始贴，右边填项目名称）', C['tip'])
    note(ws, f'电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表，整张复制'
             '（表头一起），贴到这张表 A4；下一次导出接着往下贴（重复贴的同一张票只算一次；「发票基础信息」「发票明细」两种都可以，'
             '同一张票两种都贴了只算基础信息那行）。右边自动认出开票日期、发票类型（专票／普票）、金额、税额、价税合计；'
             f'项目名称按{"购买方" if xx else "销售方"}对到【基础资料】往来单位的默认项目（客户在合同台账只有一个项目的自动带），'
             '对不上或不一样的直接选。' + ('' if xx else '进项按销售方名称对到往来单位（应付账款的累计进项发票），对不上的在「对应供应商」手选；'
                                          '专票默认已认证抵扣（项目税负的进项税额只算专票＋已认证）。') + '作废的票不算，红字发票（负数）照算。',
         C['tip'], height=64)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, '↓ 从这一格开始贴导出的整张表（A～AD，带表头）')
    c3.font = F_NOTE
    for c in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(c)].width = 11
    ws.column_dimensions['AE'].width = 2
    for k, h in spec + FP_HELP:
        head(ws, 3, C[k], h, helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 40
    widths(ws, {C['proj']: 16, C['other']: 22, C['date_u']: 11, C['kind_u']: 13, C['amt_u']: 12, C['tax_u']: 11, C['total']: 12,
                C['use']: 5, C['tip']: 40})
    if not xx:
        widths(ws, {C['ded']: 7, C['pick']: 16, C['party']: 18})
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    lst, nml = '单位', '单位开票名'
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {'is_hdr': f'=IF(AND(COUNTIF({row(r)},"开票日期")>0,COUNTIF({row(r)},"金额")+COUNTIF({row(r)},"价税合计")>0),1,0)'}
        for k in ('date', 'no', 'code', 'no2', 'buy', 'sell', 'amt', 'tax', 'total', 'status', 'kind', 'goods'):
            m = '0'
            for nm_ in reversed(FP_NAMES[k]):
                m = f'IFERROR(MATCH("{nm_}",{row(r)},0),{m})'
            prev = str(FP_DEFAULT[k]) if r == R0 else f'{C["p_" + k]}{r - 1}'
            f['p_' + k] = f'=IF({c("is_hdr")}=1,{m},{prev})'
        v = lambda k: f'IF({c("p_" + k)}=0,"",INDEX({row(r)},1,{c("p_" + k)}))'
        f.update({
            'no': f'=IF({c("is_hdr")}=1,"",TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&"")))',
            'other': f'=IF({c("is_hdr")}=1,"",TRIM({v(other)}&""))',
            'ours': f'=IF({c("is_hdr")}=1,"",TRIM({v(ours)}&""))',
            'amt': f'=IF({c("is_hdr")}=1,0,{num(v("amt"))})',
            'tax': f'=IF({c("is_hdr")}=1,0,{num(v("tax"))})',
            'status': f'=IF({c("is_hdr")}=1,"",TRIM({v("status")}&""))',
            'kind': f'=IF({c("is_hdr")}=1,"",TRIM({v("kind")}&""))',
            'goods': f'=IF({c("is_hdr")}=1,"",TRIM({v("goods")}&""))',
            'fmt': f'=IF({c("p_goods")}>0,"明细","基础")',
            'data': (f'=IF({c("is_hdr")}=1,0,IF(AND({c("no")}<>"",OR({c("amt")}<>0,{c("tax")}<>0,N({v("total")})<>0,'
                     f'{num(v("total"))}<>0)),1,0))'),
            'date_u': f'=IF({c("data")}=0,"",{datev(v("date"))})',
            'key': f'=IF({c("data")}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT({c("amt")},"0.00")&"|"&TEXT({c("tax")},"0.00"))',
        })
        dup = f'COUNTIF(${C["key"]}$3:{C["key"]}{r - 1},{esc(c("key"))})>0'
        basic = (f'AND({c("fmt")}="明细",COUNTIFS(${C["no"]}${R0}:${C["no"]}${r1},{esc(c("no"))},${C["fmt"]}${R0}:${C["fmt"]}${r1},'
                 f'"基础",${C["data"]}${R0}:${C["data"]}${r1},1)>0)')
        void = f'ISNUMBER(FIND("作废",{c("status")}))'
        f['use'] = f'=IF({c("data")}=0,0,IF(NOT(ISNUMBER({c("date_u")})),0,IF({void},0,IF({dup},0,IF({basic},0,1)))))'
        contain = (f'MOD(SUMPRODUCT(MAX(ISNUMBER(SEARCH({lst},{c("other")}))*(LEN({lst})>1)*(LEN({lst})*1000+ROW({lst})-{DW0 - 1}))),1000)')
        auto_i = (f'IF({c("other")}="",0,IFERROR(MATCH({esc(c("other"))},{nml},0),IFERROR(MATCH({esc(c("other"))},{lst},0),'
                  f'{contain})))')
        if xx:
            f['unit_i'] = f'=IF({c("data")}=0,0,{auto_i})'
        else:
            pk = tr(c('pick'))
            f['unit_i'] = f'=IF({c("data")}=0,0,IF({pk}<>"",IFERROR(MATCH({esc(pk)},{lst},0),0),{auto_i}))'
            f['party'] = f'=IF({c("unit_i")}=0,"",INDEX({lst},{c("unit_i")})&"")'
        f['proj_i'] = '=' + idx(c('proj'), '项目')
        f['kind_u'] = (f'=IF({c("data")}=0,"",IF(ISNUMBER(FIND("专用",{c("kind")})),"增值税专用发票",'
                       f'IF(ISNUMBER(FIND("普通",{c("kind")})),"增值税普通发票",{c("kind")})))')
        f['amt_u'] = f'=IF({c("use")}=1,{c("amt")},"")'
        f['tax_u'] = f'=IF({c("use")}=1,{c("tax")},"")'
        f['total'] = f'=IF({c("use")}=1,IF({c("p_total")}>0,{num(v("total"))},{c("amt")}+{c("tax")}),"")'
        calc = {'proj': f'=IF(OR({c("data")}=0,{c("unit_i")}=0),"",INDEX(单位项目预设,{c("unit_i")})&"")'}
        if not xx:
            calc['ded'] = f'=IF({c("use")}=0,"",IF({c("kind_u")}="增值税专用发票","是","否"))'
        for k, val in calc.items():
            calc_cell(ws, r, C[k], val)
        if not xx:
            inp(ws, r, C['pick'])
        pairs = [
            (f'NOT(ISNUMBER({c("date_u")}))', '开票日期认不出来（这行不算）'),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
        ]
        if not xx:
            pairs += [(f'AND({tr(c("pick"))}<>"",{c("unit_i")}=0)', '手选的供应商不在【基础资料】往来单位'),
                      (f'{c("unit_i")}=0', '注意：销售方名称对不上往来单位（应付账款的累计进项发票算不到）：在「对应供应商」手选，'
                                           '或在【基础资料】往来单位填开票名称')]
        pairs += [(f'NOT({proj_ok(c("proj"))})', '项目不在【合同台账】')]
        if xx:
            pairs += [(f'{tr(c("proj"))}=""', '项目名称没填（项目一览表的已开票金额、项目税负按项目算）')]
        else:
            pairs += [(yesno(c('ded')), '是否认证抵扣要选是或否'),
                      (f'{tr(c("proj"))}=""', '注意：没填项目（项目税负算不到这张票）')]
        pairs += [
            (f'AND({tr("公司名称")}<>"",{c("ours")}<>"",ISERROR(SEARCH({tr("公司名称")},{c("ours")})))',
             f'注意：{"销方" if xx else "购方"}不是本公司（是不是贴错了？' + ('进项发票要贴到【进项发票明细】）' if xx else '销项发票要贴到【销项发票明细】）')),
            (f'ABS({c("amt")}+{c("tax")}-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ]
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",{codechain(pairs)[1:]}))'
        f['err'] = err_flag(c('tip'))
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, None if k in ('no', 'ours', 'status', 'kind', 'goods', 'fmt', 'key') else
                       (MONEY if k in ('amt', 'tax') else INT))
            else:
                auto(ws, r, C[k], val, {'date_u': DATE, 'amt_u': MONEY, 'tax_u': MONEY, 'total': MONEY, 'use': INT}.get(k))
    tip_rules(ws, C['tip'], R0, r1)
    for k in FP_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{r1}')
    if not xx:
        dv(ws, L_('是否'), f'{C["ded"]}{R0}:{C["ded"]}{r1}')
        dv(ws, '=L_往来', f'{C["pick"]}{R0}:{C["pick"]}{r1}', warn=True)
    ws.auto_filter.ref = f'{C["proj"]}3:{C["tip"]}{r1}'


# ===================================================================== 产值确认
def _cz(ws):
    C = CZc
    last = list_sheet(ws, CZ_COLS, C, CZ_INPUT, CZ_HIDDEN, CZ1, f'{CO} · 产值确认（施工项目每月确认一次收入）',
                      '权责发生制确认收入的唯一入口（货物销售在购销业务明细「销售出库」自动确认）：确认产值 ≠ 开票 ≠ 收款。'
                      '只填确认日期、项目、本期完成产值（含税），合同价、结算价、税率、收入确认方式、累计产值自动带；'
                      '履约进度默认＝累计确认产值÷结算价（没有结算价按合同价），按监理计量单的不一样就直接填。',
                      {'seq': 5, 'date': 11, 'proj': 16, 'cprice': 13, 'fprice': 13, 'amt': 13, 'rate': 6, 'net': 13, 'tax': 11,
                       'rmode': 10, 'prog': 8, 'cum': 13, 'left': 13, 'basis': 30, 'who': 8, 'note': 30, 'tip': 34},
                      'D4', TAB_ORANGE, note_h=46, fmts={'date': DATE, 'amt': MONEY}, calc=CZ_CALC)
    for r in range(R0, CZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ok, pi = c('ok'), c('proj_i')
        top = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        f = {
            'ok': f'=IF(OR({c("date")}<>"",{tr(c("proj"))}<>"",{tr(c("amt"))}<>""),1,0)',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),"")',
            'seq': f'=IF({ok}=0,"",{r - R0 + 1})',
            'proj_i': '=' + idx(c('proj'), '项目'),
            'cprice': f'=IF({pi}=0,"",N(INDEX(项目合同价,{pi})))',
            'fprice': f'=IF({pi}=0,"",N(INDEX(项目结算价,{pi})))',
            'rate': f'=IF({pi}=0,"",N(INDEX(项目税率,{pi})))',
            'net': f'=IF(NOT(ISNUMBER({c("amt")})),"",ROUND({c("amt")}/(1+N({c("rate")})),2))',
            'tax': f'=IF(NOT(ISNUMBER({c("net")})),"",ROUND({c("amt")}-{c("net")},2))',
            'rmode': f'=IF({pi}=0,"",INDEX(项目确认方式,{pi})&"")',
            'cum': f'=IF({pi}=0,"",SUMIFS({top("amt")},{top("proj_i")},{pi}))',
            'left': f'=IF({pi}=0,"",MAX(IF(N({c("fprice")})>0,{c("fprice")},N({c("cprice")}))-{c("cum")},0))',
        }
        calc_cell(ws, r, C['prog'], f'=IF(OR({ok}=0,{pi}=0),"",IFERROR({c("cum")}/IF(N({c("fprice")})>0,{c("fprice")},'
                                    f'N({c("cprice")})),""))', RATE2)
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({c("date")}))', '确认日期没填或不是日期'),
            (f'{tr(c("proj"))}=""', '项目没选'),
            (f'{pi}=0', '项目不在【合同台账】'),
            (f'NOT(ISNUMBER({c("amt")}))', '本期完成产值没填或不是数字'),
            (nonnum(c('prog')), '履约进度要填数字（52%＝0.52）'),
            (f'AND(N({c("cprice")})+N({c("fprice")})>0,{c("cum")}>IF(N({c("fprice")})>0,{c("fprice")},N({c("cprice")}))+0.005)',
             '注意：累计确认产值超过结算价（合同价）'),
            (f'COUNTIFS({gx("proj_i")},{pi},{gx("rev")},"?*")>0', '注意：这个项目在购销业务明细也有销售（收入会算两次）'),
        ], empty_if=f'{ok}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CZ_HIDDEN, {'seq': INT, 'cprice': MONEY, 'fprice': MONEY, 'rate': RATE, 'net': MONEY, 'tax': MONEY,
                                    'rmode': None, 'cum': MONEY, 'left': MONEY, 'date_u': DATE, 'tip': None})
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{CZ1}')
    dv(ws, '=L_员工', f'{C["who"]}{R0}:{C["who"]}{CZ1}', warn=True)
    finish(ws, C, CZ_HIDDEN, C['tip'], CZ1, last)
    print_to_last(ws, [C['date'], C['proj']], C['ok'], last, CZ1)


# ===================================================================== 索赔扣款明细
def _sp(ws):
    C = SPc
    last = list_sheet(ws, SP_COLS, C, SP_INPUT, SP_HIDDEN, SP1, f'{CO} · 索赔扣款明细（甲方扣的款、罚款；没有就空着）',
                      '甲方（业主）从工程款里扣的钱记在这里：项目一览表的「甲方扣款」、应收账款的「业主罚款」、挂靠项目的「罚款」'
                      '（只算类别＝索赔/罚款）都从这张表算。原来的表把这张删掉了，那几栏都显示错误；现在补回来，没有扣款就空着（显示 0）。'
                      '对方单位默认＝项目的客户/业主。',
                      {'seq': 5, 'date': 11, 'proj': 16, 'no': 13, 'type': 13, 'amt': 12, 'state': 8, 'party': 16, 'note': 30, 'tip': 30},
                      'D4', TAB_ORANGE, note_h=46, fmts={'date': DATE, 'amt': MONEY}, calc=SP_CALC)
    for r in range(R0, SP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ok, pi = c('ok'), c('proj_i')
        f = {
            'ok': f'=IF(OR({c("date")}<>"",{tr(c("proj"))}<>"",{tr(c("amt"))}<>""),1,0)',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),"")',
            'seq': f'=IF({ok}=0,"",{r - R0 + 1})',
            'proj_i': '=' + idx(c('proj'), '项目'),
        }
        calc_cell(ws, r, C['party'], f'=IF(OR({ok}=0,{pi}=0),"",INDEX(项目客户,{pi})&"")')
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({c("date")}))', '日期没填或不是日期'),
            (f'{pi}=0', '项目没选或不在【合同台账】'),
            (f'COUNTIF({rng(JC, LISTc["索赔扣款类别"], LS0, LS1)},{tr(c("type"))})=0', '类别要选清单里的（报表按类别算）'),
            (f'NOT(ISNUMBER({c("amt")}))', '金额没填或不是数字'),
            (f'AND({tr(c("state"))}<>"",COUNTIF({rng(JC, LISTc["索赔状态"], LS0, LS1)},{tr(c("state"))})=0)', '状态不在清单'),
        ], empty_if=f'{ok}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, SP_HIDDEN, {'seq': INT, 'date_u': DATE, 'tip': None})
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{SP1}')
    dv(ws, L_('索赔扣款类别'), f'{C["type"]}{R0}:{C["type"]}{SP1}')
    dv(ws, L_('索赔状态'), f'{C["state"]}{R0}:{C["state"]}{SP1}')
    dv(ws, '=L_往来', f'{C["party"]}{R0}:{C["party"]}{SP1}', warn=True)
    finish(ws, C, SP_HIDDEN, C['tip'], SP1, last)


# ===================================================================== 期初余额
def _qc(ws):
    C = QCc
    last = list_sheet(ws, QC_COLS, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（开始用这套帐时录一次）',
                      '余额类别从下拉选：资金账户的「对象」填账户名（资金流水的余额从【基础资料】开账日期算起）；应收账款要填项目名称；'
                      '应付账款、其他应收款填往来单位名称；存货填存货名称、数量、金额。期初截止日期默认＝开账日期：'
                      '报表只算「期初截止日期 ≤ 首页起始日期」的行（所以首页起始日期要在开账日期以后）。',
                      {'seq': 5, 'type': 10, 'obj': 26, 'proj': 15, 'item': 16, 'qty': 8, 'amt': 13, 'cut': 11, 'note': 40, 'tip': 34},
                      'D4', TAB_ORANGE, note_h=46, fmts={'qty': QTY, 'amt': MONEY}, calc=QC_CALC)
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ok = c('ok')
        t = tr(c('type'))
        calc_cell(ws, r, C['cut'], f'=IF({ok}=0,"",开账日)', DATE)
        f = {
            'ok': f'=IF(OR({t}<>"",{tr(c("obj"))}<>"",{tr(c("amt"))}<>""),1,0)',
            'seq': f'=IF({ok}=0,"",{r - R0 + 1})',
            'cut_u': f'=IF(ISNUMBER({c("cut")}),INT({c("cut")}),"")',
            'unit_i': '=' + idx(c('obj'), '单位'),
        }
        f['tip'] = codechain([
            (f'COUNTIF({rng(JC, LISTc["余额类别"], LS0, LS1)},{t})=0', '余额类别没选或不在清单'),
            (f'AND({t}="资金账户",{idx(c("obj"), "账户")}=0)', '资金账户的对象要填【基础资料】②资金账户里的账户名'),
            (f'AND({t}="应收账款",{tr(c("proj"))}="")', '应收账款要填项目名称（应收账款表按项目算）'),
            (f'AND({tr(c("proj"))}<>"",{idx(c("proj"), "项目")}=0)', '项目不在【合同台账】'),
            (f'AND({t}="存货",{tr(c("item"))}="")', '存货要填存货/明细名称（库存收发按名称算）'),
            (nonnum(c('amt')), '金额要填数字'),
            (nonnum(c('qty')), '数量要填数字'),
            (f'NOT(ISNUMBER({c("cut")}))', '期初截止日期没填或不是日期（报表不算这一行）'),
            (f'AND(OR({t}="应付账款",{t}="其他应收款",{t}="其他应付款"),{c("unit_i")}=0)', '注意：对象不在【基础资料】往来单位'),
            (f'{c("cut_u")}>开账日', '注意：期初截止日期在开账日期以后（首页起始日期到了才算）'),
        ], empty_if=f'{ok}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, QC_HIDDEN, {'seq': INT, 'cut_u': DATE, 'tip': None})
    dv(ws, L_('余额类别'), f'{C["type"]}{R0}:{C["type"]}{QC1}')
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{QC1}')
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
