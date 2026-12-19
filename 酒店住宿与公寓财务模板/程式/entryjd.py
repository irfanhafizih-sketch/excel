"""Build 酒店公寓-1_录入本.xlsx (entry book): 填写说明, 基础资料 (① 设置 ② 资金账户 ③ 资产类别), 收支类别, 房间, 往来单位, 员工,
期初余额 (this file), the light sheets 资金台账, 住宿登记, 公寓租约 (entryjd2), 资产登记, 费用登记, 往来调整, 工资表, 手工凭证 (entryjd3).
The report book (-2) reads the entry book by position and adds everything up for the month picked on its 首页.
Cells the report reads one at a time (settings, counts) are copied to fixed cells of the hidden 提示文字 sheet (column D):
inserting rows in 基础资料 moves them there, so the report still finds them."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebasejd import *
from calcjd import check_name
import presetsjd as P
import guidejd
import entryjd2
import entryjd3

# 提示文字 sheet: column A the message texts, column C/D the export block the report book reads (fixed rows)
EXP = {}             # name -> row in 提示文字 (column D)


def _exp_items():
    items = ['开账日', '账套名称', '分摊方式码', '酒店分摊比例', '默认账期', '最后记录日', '最后月序', '散客序', '看到期日']
    for i in range(1, len(ASSET_CLS) + 1):
        items += [f'类别月数{i}', f'类别残值{i}', f'类别计入{i}', f'类别业态{i}']
    for kind in ('红字', '注意', '没公式', '已用'):
        for sh in COUNT_SHEETS:
            items.append(f'{kind}_{sh}')
    return items


EXP_ITEMS = _exp_items()
for _i, _n in enumerate(EXP_ITEMS):
    EXP[_n] = 2 + _i


# ===================================================================== workbook
def build_entry(sizes=None, demo=False):
    """sizes: {sheet: rows of data} of the light sheets (the rows used; the reserve comes on top)"""
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    PHYS.clear()
    USED.clear()
    sizes = sizes or {}
    for sh in LIGHT:
        USED[sh] = sizes.get(sh, 0)
        PHYS[sh] = phys_last(sh, USED[sh])
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    SHEET_MSGS.clear()
    for sh_, fn in ((GD, lambda: _gd(s[GD], demo)), (JC, lambda: _jc(s[JC])), (LB, lambda: _lb(s[LB])), (FJ, lambda: _fj(s[FJ])),
                    (DW, lambda: _dw(s[DW])), (YG, lambda: _yg(s[YG])), (QC, lambda: _qc(s[QC])),
                    (ZJ, lambda: entryjd2.build_zj(s[ZJ])), (ZS, lambda: entryjd2.build_zs(s[ZS])), (GY, lambda: entryjd2.build_gy(s[GY])),
                    (ZC, lambda: entryjd3.build_zc(s[ZC])), (FY, lambda: entryjd3.build_fy(s[FY])), (WT, lambda: entryjd3.build_wt(s[WT])),
                    (GZ, lambda: entryjd3.build_gz(s[GZ])), (SG, lambda: entryjd3.build_sg(s[SG]))):
        CUR[0] = sh_
        fn()
    CUR[0] = ''
    fit_tips(wb, {LB: LBc, FJ: FJc, DW: DWc, YG: YGc, QC: QCc, **{sh_: SPECS[sh_][1] for sh_ in LIGHT}})
    _msg(s[MSG])
    names = {'提示': f"{q(MSG)}$A$2:$A$900"}
    for i, nm_ in enumerate(HC_ITEMS):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    names.update({
        '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '账户类型码': rng(JC, JCh['acc_t'], ACC0, ACC1), '账户有效': rng(JC, JCh['acc_ok'], ACC0, ACC1),
        '资产类别': rng(JC, CLc['name'], CL0, CL1), '资产月数': rng(JC, CLc['n'], CL0, CL1), '资产残值率': rng(JC, CLc['res'], CL0, CL1),
        '资产计入': rng(JC, JCh['cl_to'], CL0, CL1), '资产业态': rng(JC, JCh['cl_seg'], CL0, CL1),
        '类别': lb_('name'), '类别有效': lb_('ok'), '类别类型码': lb_('ct'), '类别业态码': lb_('seg_i'), '类别利润码': lb_('plc'),
        '类别默认业态': lb_('seg'), '类别现金码': lb_('cfc'),
        '现金流量项目': f"{q(MSG)}$G$2:$G${1 + len(CF_ITEMS)}",
        '房号': fj_('no'), '房间键': fj_('key'), '房间有效': fj_('ok'), '房间业态码': fj_('seg_i'), '房间门市价': fj_('rate'), '房间月租': fj_('rent'),
        '单位': dw_('name'), '单位有效': dw_('ok'), '单位类型码': dw_('type_i'), '单位佣金率': dw_('commu'),
        '员工': yg_('name'), '员工有效': yg_('ok'), '员工基本工资': yg_('base'), '员工社保个人': yg_('ssp'), '员工社保公司': yg_('ssc'),
        '员工业态码': yg_('seg_i'), '员工计入码': yg_('to_i'),
        '手工科目': f"{q(MSG)}$F$2:$F${1 + len(SG_KM)}",
    })
    zc = lambda k: whole(ZJ, ZJc[k])
    names.update({'资金净额': zc('net'), '资金账户序': zc('acc_i'), '资金转入序': zc('pe'), '资金有效': zc('ok')})
    names.update({'订单键': whole(ZS, ZSc['kno']), '订单有效': whole(ZS, ZSc['ok']), '订单单位': whole(ZS, ZSc['p']), '订单业态': whole(ZS, ZSc['seg_i']),
                  '合同键': whole(GY, GYc['kno']), '合同租客': whole(GY, GYc['p']), '合同业态': whole(GY, GYc['seg_i']),
                  '合同起租': whole(GY, GYc['s']), '合同位置': whole(GY, GYc['pos']), '合同号': whole(GY, GYc['no']),
                  '合同房间': whole(GY, GYc['r']), '合同止租': whole(GY, GYc['e'])})

    def dyn(sh, c, r0, r1):
        cnt = f'COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")'
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(LB, LBc['name'], R0, CAT1),
                  'L_房号': dyn(FJ, FJc['no'], R0, FJ1), 'L_单位': dyn(DW, DWc['name'], R0, DW1),
                  'L_员工': dyn(YG, YGc['name'], R0, YG1), 'L_手工科目': f"{q(MSG)}$F$2:$F${1 + len(SG_KM)}"})
    for k, v in names.items():
        check_name(k)
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    _date_widths(wb)
    return wb


def _date_widths(wb):
    """a yyyy年m月d日 date (2026年12月20日) needs a column 16 wide"""
    for ws in wb.worksheets:
        cols = set()
        for row in ws.iter_rows(min_row=1, max_row=R0 + 2):
            for c_ in row:
                if c_.number_format == DATE_CN:
                    cols.add(c_.column_letter)
        for col_ in cols:
            d = ws.column_dimensions[col_]
            if not d.hidden and (d.width or 0) < 16:
                d.width = 16


def _first_above(col_, r, r0, key=None):
    """the name in col_ row r is not in the rows above (duplicates: only the first one counts)"""
    x = key or tr(f'{col_}{r}')
    if r == r0:
        return 'TRUE'
    return f'COUNTIF(${col_}${r0}:{col_}{r - 1},{esc(x)})=0'


# ===================================================================== 提示文字 (messages + the export block)
def _msg(m):
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    assert len(MSGS) < 898, len(MSGS)
    m.column_dimensions['A'].width = 90
    m['C1'] = '报表本按位置读的格子（别改）'
    jc = lambda c, r: f"{q(JC)}${c}${r}"
    b = lambda k: jc('B', SET[k])
    vals = {'开账日': f'=开账日', '账套名称': f'=IF({tr(b("name"))}="","酒店公寓",{tr(b("name"))})',
            '分摊方式码': f'=分摊方式码', '酒店分摊比例': f'=酒店分摊比例', '默认账期': f'=默认账期', '最后记录日': '=最后记录日',
            '最后月序': '=最后月序', '散客序': '=散客序', '看到期日': '=看到期日'}
    for i in range(1, len(ASSET_CLS) + 1):
        r = CL0 + i - 1
        vals[f'类别月数{i}'] = f'=MAX(1,INT(N({jc(CLc["n"], r)})))'
        vals[f'类别残值{i}'] = f'=IF({rate_of(jc(CLc["res"], r))}="",0,{rate_of(jc(CLc["res"], r))})'
        vals[f'类别计入{i}'] = f'={jc(JCh["cl_to"], r)}'
        vals[f'类别业态{i}'] = f'={jc(JCh["cl_seg"], r)}'
    for kind in ('红字', '注意', '没公式', '已用'):
        for sh in COUNT_SHEETS:
            vals[f'{kind}_{sh}'] = _count_f(kind, sh)
    for n_, row in EXP.items():
        m.cell(row, 3, n_)
        c = m.cell(row, 4, vals[n_])
        c.number_format = DATE if n_ in ('开账日', '最后记录日', '看到期日') else GEN
    m.column_dimensions['C'].width = 22
    m.column_dimensions['D'].width = 14
    m['F1'] = '手工凭证的科目'
    for i, (txt, *_x) in enumerate(SG_KM):
        m.cell(2 + i, 6, txt)
    m.column_dimensions['F'].width = 34
    m['G1'] = '现金流量项目'
    for i, t in enumerate(CF_ITEMS):
        m.cell(2 + i, 7, t)
    m.column_dimensions['G'].width = 34


def tip_ranges(sh):
    """the 问题提示 cells of a sheet (首页 counts the red ones and the 注意 ones); the light sheets to row SRC_N (copied rows count)"""
    if sh == JC:
        return [f'{q(JC)}$A${max(SET.values()) + 1}', f'{q(JC)}${ACCc["tip"]}${ACC0}:${ACCc["tip"]}${ACC1}',
                f'{q(JC)}${CLc["tip"]}${CL0}:${CLc["tip"]}${CL1}']
    if sh in LIGHT:
        return [whole(sh, SPECS[sh][1]['tip'])]
    cm, r1 = {LB: (LBc, CAT1), FJ: (FJc, FJ1), DW: (DWc, DW1), YG: (YGc, YG1), QC: (QCc, QC1)}[sh]
    return [rng(sh, cm['tip'], R0, r1)]


def _count_f(kind, sh):
    rngs = tip_ranges(sh)
    if kind == '红字':
        if sh in LIGHT:     # the 红字 column (1/0); the tip column starts at the header row, its text would count
            return f'=COUNTIF({whole(sh, SPECS[sh][1]["err"])},1)'
        return '=' + '+'.join(f'SUMPRODUCT((LEN({x})>0)*(LEFT({x},2)<>"注意")*(LEFT({x},1)<>"（"))' for x in rngs)
    if kind == '注意':
        return '=' + '+'.join(f'COUNTIF({x},"注意*")' for x in rngs)
    if sh not in LIGHT:
        return '=0'
    cm = SPECS[sh][1]
    flag = whole(sh, cm['flag'])
    if kind == '已用':
        return f'=COUNTIF({flag},1)'
    main = {ZC: 'name', GZ: 'month', ZS: 'din', GY: 'tenant'}.get(sh, 'date')
    return f'=SUMPRODUCT((LEN({whole(sh, cm[main])})>0)*(LEN({flag}&"")=0))'


# ===================================================================== 填写说明
def _gd(ws, demo):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    if demo:
        c_ = ws.cell(x, 2, guidejd.DEMO_LINE)
        c_.font = F_WARN
        c_.alignment = A_TOPWRAP
        x += 2
    for head_, body in guidejd.entry_guide(PHYS, USED):
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(18, 15 * (1 + len(line) // 62))
            x += 1
        x += 1


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'Q')
    note(ws, '淡黄格手填、灰格自动、淡绿格是默认值（可以改）。先填开账日期（从这一天开始用这套账，最好是月初 1 号）和账套名称。'
             '② 资金账户：前台现金、银行、微信、支付宝、刷卡、老板个人卡都在这里，开账余额填开账前一天（上个月底）的余额。'
             '③ 资产类别：资产登记的折旧月数、残值率、折旧计入、业态的默认值。'
             '这张表加账户就填在下面的空行，不要在中间插行、删行。', 'Q', height=50)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 46, 'B': 26, 'C': 2, 'D': 16, 'E': 9, 'F': 13, 'G': 40, 'H': 14, 'I': 30, 'J': 2,
                'K': 12, 'L': 10, 'M': 10, 'N': 13, 'O': 9, 'P': 30, 'Q': 2})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k in ('open', 'asof') else RATE if k == 'ratio' else None)
        ws.row_dimensions[row].height = 30
    ws[f'B{SET["open"]}'] = _datetime.date(2027, 1, 1)
    b = lambda k: f'$B${SET[k]}'
    dates = []
    for sh, keys in ((ZJ, ['du']), (ZS, ['d1']), (GY, ['s']), (ZC, ['du']), (FY, ['du']), (WT, ['du']), (GZ, ['du']), (SG, ['du'])):
        cm = SPECS[sh][1]
        for k in keys:
            dates.append(f'_xlfn.MAXIFS({whole(sh, cm[k])},{whole(sh, cm["ok"])},1)')
    dates.append(f'_xlfn.MAXIFS({whole(ZC, ZCc["ddate"])},{whole(ZC, ZCc["ok"])},1,{whole(ZC, ZCc["dmi"])},">0")')
    alc = code_of(b('alloc'), ALLOC_OPTS)
    last_ = f'${HC}${5 + HC_ITEMS.index("最后记录日")}'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2027,1,1))', DATE),
               ('最后记录日', f'=MAX(${HC}$5,{",".join(dates)})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(last_, f"${HC}$5")}))', INT),
               ('散客序', f'=IFERROR(IF(INDEX(单位有效,MATCH("{RETAIL}",单位,0))=1,MATCH("{RETAIL}",单位,0),0),0)', INT),
               ('分摊方式码', f'=IF({alc}<=0,1,{alc})', INT),
               ('酒店分摊比例', f'=IF({rate_of(b("ratio"))}="",0.5,MIN(1,{rate_of(b("ratio"))}))', '0.0000'),
               ('默认账期', f'=IF(ISNUMBER({b("days")}),MAX(0,INT({b("days")})),30)', INT),
               ('开账月初', f'=DATE(YEAR(${HC}$5),MONTH(${HC}$5),1)', DATE),
               ('看到期日', f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),{last_})', DATE)]
    assert [h[0] for h in helpers] == HC_ITEMS
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'{alc}<0', '公共费用分摊只选 ' + '、'.join(ALLOC_OPTS)),
            (f'AND({tr(b("ratio"))}<>"",{rate_of(b("ratio"))}="")', '酒店占的比例要填数字（60% 这样）'),
            (f'AND(ISNUMBER({b("days")})=FALSE,{tr(b("days"))}<>"")', '账期要填数字'),
            (f'AND({tr(b("asof"))}<>"",NOT(ISNUMBER({b("asof")})))', '看欠租、到期的日期要填日期'),
            (f'${HC}${5 + HC_ITEMS.index("散客序")}=0', f'【往来单位】要有「{RETAIL}」（住宿登记渠道空着、资金台账收房费往来单位空着记给它）'),
            (f'AND(ISNUMBER({b("open")}),DAY(N({b("open")}))<>1)', '注意：开账日期最好是月初 1 号（月度报表按整月算）')]
    last_set = max(SET.values())
    c = auto(ws, last_set + 1, 'A', codechain(tips), None)
    c.font = F_WARN
    cf_bad(ws, f'A{last_set + 1}', f'AND(LEN($A${last_set + 1})>0,LEFT($A${last_set + 1},2)<>"注意")')
    cf_remind(ws, f'A{last_set + 1}', f'LEFT($A${last_set + 1},2)="注意"')
    dv(ws, ','.join(ALLOC_OPTS), f'B{SET["alloc"]}')
    _acc(ws)
    _cls(ws)
    for k in JCh.values():
        ws.column_dimensions[k].hidden = True
    ws.column_dimensions[HC].hidden = True


def _acc(ws):
    C = ACCc
    section(ws, 3, '② 资金账户', C['name'])
    heads(ws, 4, C['name'], ['账户名称★', '类型★', '开账余额\n（开账前一天）', '备注', '当前余额\n（记到最后）', '问题提示'], height=36)
    for key, t in (('acc_t', '类型码'), ('acc_ok', '有效'), ('acc_first', '第一个')):
        head(ws, 4, JCh[key], t, helper=True)
    for i, r in enumerate(range(ACC0, ACC1 + 1)):
        nm_ = f'{C["name"]}{r}'
        for key in ('name', 'type', 'open', 'note'):
            inp(ws, r, C[key], None, MONEY if key == 'open' else None)
        tc = code_of(f'{C["type"]}{r}', ACC_TYPES)
        helper(ws, r, JCh['acc_first'], f'=IF({_first_above(C["name"], r, ACC0)},1,0)', INT)
        helper(ws, r, JCh['acc_t'], f'=IF({tc}<=0,0,{tc})', INT)
        ok = (f'AND({tr(nm_)}<>"",{JCh["acc_first"]}{r}=1,{tc}>0,OR({tr(C["open"] + str(r))}="",ISNUMBER({C["open"]}{r})),'
              f'NOT({wild(nm_)}))')
        helper(ws, r, JCh['acc_ok'], f'=IF({ok},1,0)', INT)
        k = i + 1
        auto(ws, r, C['cur'], (f'=IF({JCh["acc_ok"]}{r}=0,"",N({C["open"]}{r})+SUMIFS(资金净额,资金账户序,{k},资金有效,1)'
                               f'-SUMIFS(资金净额,资金转入序,{k},资金有效,1))'), MONEY)
        auto(ws, r, C['tip'], codechain([
            (f'AND({tr(nm_)}="",OR({tr(C["type"] + str(r))}<>"",{tr(C["open"] + str(r))}<>""))', '没填账户名称'),
            (f'{tr(nm_)}=""', ''), (wild(nm_), WILD_MSG), (spaced(nm_), SPACE_MSG),
            (f'{JCh["acc_first"]}{r}=0', '账户名称重复（只认上面那个）'),
            (f'{tc}=0', '类型没选'), (f'{tc}<0', '类型只选 ' + '、'.join(ACC_TYPES)),
            (f'NOT(OR({tr(C["open"] + str(r))}="",ISNUMBER({C["open"]}{r})))', '开账余额要填数字')]))
    tip_rules(ws, C['tip'], ACC0, ACC1)
    dv(ws, ','.join(ACC_TYPES), f'{C["type"]}{ACC0}:{C["type"]}{ACC1}')
    for i, (n_, t_, o_, note_) in enumerate(P.ACCOUNTS):
        r = ACC0 + i
        ws[f'{C["name"]}{r}'] = n_
        ws[f'{C["type"]}{r}'] = t_
        if o_ is not None:
            ws[f'{C["open"]}{r}'] = o_
        if note_:
            ws[f'{C["note"]}{r}'] = note_


def _cls(ws):
    C = CLc
    section(ws, 3, '③ 资产类别（资产登记的默认值）', C['name'])
    heads(ws, 4, C['name'], ['类别', '折旧月数', '残值率', '折旧计入', '业态', '问题提示'], height=36)
    head(ws, 4, JCh['cl_to'], '计入码', helper=True)
    head(ws, 4, JCh['cl_seg'], '业态码', helper=True)
    for i, (name, (n_, res, to, seg)) in enumerate(P.CLASS_DEFAULTS):
        r = CL0 + i
        auto(ws, r, C['name'], name)
        inp(ws, r, C['n'], n_, INT)
        inp(ws, r, C['res'], res, RATE)
        inp(ws, r, C['to'], to)
        inp(ws, r, C['seg'], seg)
        toc = code_of(f'{C["to"]}{r}', DEP_TO)
        sgc = seg_code(f'{C["seg"]}{r}')
        helper(ws, r, JCh['cl_to'], f'=IF({toc}<=0,{DEP_TO.index(to) + 1},{toc})', INT)
        helper(ws, r, JCh['cl_seg'], f'=IF({sgc}<=0,{SEGS.index(seg) + 1},{sgc})', INT)
        auto(ws, r, C['tip'], codechain([
            (f'OR(NOT(ISNUMBER({C["n"]}{r})),N({C["n"]}{r})<1)', '折旧月数要填 1 以上的数字'),
            (f'AND({tr(C["res"] + str(r))}<>"",{rate_of(C["res"] + str(r))}="")', '残值率要填数字（5% 这样）'),
            (f'{toc}<0', '折旧计入只选 ' + '、'.join(DEP_TO)), (f'{sgc}<0', '业态只选 ' + '、'.join(SEGS))]))
    tip_rules(ws, C['tip'], CL0, CL1)
    dv(ws, ','.join(DEP_TO), f'{C["to"]}{CL0}:{C["to"]}{CL1}')
    dv(ws, ','.join(SEGS), f'{C["seg"]}{CL0}:{C["seg"]}{CL1}')


# ===================================================================== 收支类别
def _lb(ws):
    C = LBc
    last = list_sheet(ws, LB_SPEC, C, LB_INPUT, LB_HIDDEN, CAT1, f'{CO} · 收支类别（资金台账、费用登记用）',
                      '「类型」决定资金台账怎么记：收款（收房费、渠道结算款、租金，冲应收）、付款（付供应商，冲应付）、押金（客人、租客的押金，收进来、'
                      '退出去都不算收入）、费用、收入（按「利润表项目」进利润表）、发工资（冲应付工资，员工栏填谁）、社保个税、往来款（员工借支、'
                      '代收代付…）、借款、股东投入、股东取款、资产购置（付装修、家具家电的钱）、内部转账（自己账户之间）。「默认业态」是资金台账'
                      '业态栏的默认值：只属于酒店或公寓的填那个，两边共用的空着（＝公共）。「现金流量项目」空着按类型放。可以在下面接着加，名称别重复。',
                      {'name': 16, 'type': 10, 'seg': 11, 'pl': 13, 'cf': 30, 'note': 44, 'tip': 34}, 'B4', TAB_GRAY, note_h=60, hdr_h=46)
    for i, r in enumerate(range(R0, CAT1 + 1)):
        p = P.CATEGORIES[i] if i < len(P.CATEGORIES) else (None,) * 6
        for key, v in zip(('name', 'type', 'seg', 'pl', 'cf', 'note'), p):
            if v:
                ws[f'{C[key]}{r}'] = v
        c = lambda k: f'{C[k]}{r}'
        nm_ = c('name')
        ct = c('ct')
        plcode = code_of(c('pl'), PL_ITEMS)
        sgc = seg_code(c('seg'))
        cfc = code_of(c('cf'), CF_ITEMS)
        pl_ok_fee = 'OR(' + ','.join(f'{plcode}={x}' for x in PL_FEE) + ')'
        pl_ok_inc = 'OR(' + ','.join(f'{plcode}={x}' for x in PL_INC) + ')'
        f = {'first': f'=IF({_first_above(C["name"], r, R0)},1,0)',
             'ct': '=' + code_of(c('type'), CAT_TYPES),
             'seg_i': f'=IF({sgc}<=0,3,{sgc})',
             'plc': f'=IF(OR({ct}={CT["费用"]},{ct}={CT["收入"]}),{plcode},0)',
             'cfc': f'=IF({cfc}<=0,0,{cfc})',
             'ok': (f'=IF(AND({tr(nm_)}<>"",{c("first")}=1,{ct}>0,OR(AND({ct}={CT["费用"]},{pl_ok_fee}),AND({ct}={CT["收入"]},{pl_ok_inc}),'
                    f'AND({ct}<>{CT["费用"]},{ct}<>{CT["收入"]})),{sgc}>=0,{cfc}>=0,NOT({wild(nm_)})),1,0)')}
        filled = 'OR(' + ','.join(f'{tr(c(k))}<>""' for k in LB_INPUT if k != 'name') + ')'
        f['tip'] = codechain([
            (f'AND({tr(nm_)}="",{filled})', '没填类别名称'), (f'{tr(nm_)}=""', ''),
            (wild(nm_), WILD_MSG), (spaced(nm_), SPACE_MSG),
            (f'{c("first")}=0', '类别名称重复（只认上面那个）'),
            (f'{ct}=0', '类型没选'), (f'{ct}<0', '类型只选 ' + '、'.join(CAT_TYPES)),
            (f'AND({ct}={CT["费用"]},{tr(c("pl"))}="")', '费用类要选利润表项目'),
            (f'AND({ct}={CT["收入"]},{tr(c("pl"))}="")', '收入类要选利润表项目'),
            (f'AND({ct}={CT["费用"]},NOT({pl_ok_fee}))', '费用类的利润表项目只选 ' + '、'.join(PL_ITEMS[x - 1] for x in PL_FEE)),
            (f'AND({ct}={CT["收入"]},NOT({pl_ok_inc}))', '收入类的利润表项目只选 ' + '、'.join(PL_ITEMS[x - 1] for x in PL_INC)),
            (f'{sgc}<0', '默认业态只选 ' + '、'.join(SEGS)),
            (f'{cfc}<0', '现金流量项目不在清单里（从下拉选）'),
            (f'AND(NOT(OR({ct}={CT["费用"]},{ct}={CT["收入"]})),{tr(c("pl"))}<>"")', '注意：只有费用、收入类才用利润表项目（这个不算）')])
        put(ws, r, C, f, LB_HIDDEN)
    finish(ws, C, LB_HIDDEN, C['tip'], CAT1, last)
    dv(ws, ','.join(CAT_TYPES), f'{C["type"]}{R0}:{C["type"]}{CAT1}')
    dv(ws, ','.join(SEGS), f'{C["seg"]}{R0}:{C["seg"]}{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'{C["pl"]}{R0}:{C["pl"]}{CAT1}')
    dv(ws, '=现金流量项目', f'{C["cf"]}{R0}:{C["cf"]}{CAT1}')


# ===================================================================== 房间
def _fj(ws):
    C = FJc
    last = list_sheet(ws, FJ_SPEC, C, FJ_INPUT, FJ_HIDDEN, FJ1, f'{CO} · 房间（酒店的客房、公寓的房间）',
                      '一个房间一行，房号别重复。业态：酒店（按晚卖的客房）或公寓（出租的房间；也可以按天卖）。门市价是住宿登记的默认房价，'
                      '参考月租是公寓租约的默认月租。启用日期：开账以后才开始卖的填（空＝开账就有）；停用日期：装修、不再卖的填（从那天起不算）。'
                      '入住率、出租率的「可售间夜」就是按这张表算的：每个房间每天算一间夜（启用到停用前一天）。',
                      {'no': 10, 'seg': 9, 'type': 12, 'floor': 7, 'rate': 11, 'rent': 11, 'start': 16, 'stop': 16, 'note': 22,
                       'tip': 34}, 'B4', TAB_GRAY, note_h=50, hdr_h=46,
                      fmts={'no': '@', 'rate': MONEY, 'rent': MONEY, 'start': DATE_CN, 'stop': DATE_CN})
    for r in range(R0, FJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        nm_ = c('no')
        sgc = seg_code(c('seg'))
        nums = [c(k) for k in ('rate', 'rent')]
        numok = 'AND(' + ','.join(f'OR({tr(x)}="",ISNUMBER({x}))' for x in nums) + ')'
        d_ok = lambda k: f'OR({tr(c(k))}="",{dday(c(k))}>0)'
        f = {'first': f'=IF({_first_above(C["no"], r, R0)},1,0)',
             'seg_i': f'=IF({sgc}<=0,0,{sgc})',
             'key': f'=IF({tr(nm_)}="","","#"&{tr(nm_)})',
             'ok': (f'=IF(AND({tr(nm_)}<>"",{c("first")}=1,{sgc}>0,{sgc}<=2,{numok},{d_ok("start")},{d_ok("stop")},'
                    f'NOT({wild(nm_)})),1,0)')}
        filled = 'OR(' + ','.join(f'{tr(c(k))}<>""' for k in FJ_INPUT if k != 'no') + ')'
        f['tip'] = codechain([
            (f'AND({tr(nm_)}="",{filled})', '没填房号'), (f'{tr(nm_)}=""', ''),
            (wild(nm_), WILD_MSG), (spaced(nm_), SPACE_MSG),
            (f'{c("first")}=0', '房号重复（只认上面那个）'),
            (f'{sgc}=0', '业态没选（酒店或公寓）'), (f'OR({sgc}<0,{sgc}>2)', '业态只选 酒店、公寓'),
            (f'NOT({numok})', '门市价、月租要填数字'),
            (f'NOT(AND({d_ok("start")},{d_ok("stop")}))', '启用、停用日期要填日期'),
            (f'AND({dday(c("start"))}>0,{dday(c("stop"))}>0,{dday(c("stop"))}<={dday(c("start"))})', '注意：停用日期比启用日期早（这个房间不算可售）')])
        put(ws, r, C, f, FJ_HIDDEN)
    finish(ws, C, FJ_HIDDEN, C['tip'], FJ1, last)
    dv(ws, '酒店,公寓', f'{C["seg"]}{R0}:{C["seg"]}{FJ1}')


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（客户、渠道、租客、供应商、其他）',
                      '一个单位一行，名称别重复。类型：客户（协议单位、团队、散客）、渠道（携程、美团、飞猪…，填佣金率）、租客（公寓的租户）：这三种'
                      '欠我们的是应收，负数＝预收（先收的房费、租金）；供应商（布草洗涤、维修、物业、房东…）：欠他的是应付，正数＝预付；其他：借款、'
                      '往来款的对象。「散客」是前台散客（住宿登记渠道空着、资金台账收房费往来单位空着都记给它），别删。期初填开账那天的：应收、'
                      '应付或预收、押金（他交的还没退的）、其他往来（借支，正＝他欠我们）、借款（我们借他的）。',
                      {'name': 18, 'type': 10, 'comm': 10, 'contact': 9, 'phone': 13, 'days': 10, 'ar0': 12, 'ap0': 12, 'dep0': 12,
                       'o0': 14, 'ln0': 12, 'note': 30, 'tip': 34}, 'B4', TAB_GRAY, note_h=62, hdr_h=58,
                      fmts={'comm': RATE, 'ar0': MONEY, 'ap0': MONEY, 'dep0': MONEY, 'o0': MONEY, 'ln0': MONEY, 'phone': '@'})
    for i, (n_, t_, note_) in enumerate(P.UNITS):
        ws[f'{C["name"]}{R0 + i}'] = n_
        ws[f'{C["type"]}{R0 + i}'] = t_
        ws[f'{C["note"]}{R0 + i}'] = note_
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        nm_ = c('name')
        ti = c('type_i')
        nums = [c(k) for k in ('days', 'ar0', 'ap0', 'dep0', 'o0', 'ln0')]
        numok = 'AND(' + ','.join(f'OR({tr(x)}="",ISNUMBER({x}))' for x in nums) + ')'
        cr = rate_of(c('comm'))
        f = {'first': f'=IF({_first_above(C["name"], r, R0)},1,0)',
             'type_i': '=' + code_of(c('type'), DW_TYPES),
             'kh': f'=IF(AND({ti}>=1,{ti}<=3),{K["ar"]},{K["ap"]})',
             'commu': f'=IF({cr}="",0,{cr})',
             'ok': (f'=IF(AND({tr(nm_)}<>"",{c("first")}=1,{ti}>0,{numok},OR({tr(c("comm"))}="",{cr}<>""),'
                    f'NOT({wild(nm_)})),1,0)')}
        filled = 'OR(' + ','.join(f'{tr(c(k))}<>""' for k in DW_INPUT if k != 'name') + ')'
        f['tip'] = codechain([
            (f'AND({tr(nm_)}="",{filled})', '没填名称'), (f'{tr(nm_)}=""', ''),
            (wild(nm_), WILD_MSG), (spaced(nm_), SPACE_MSG),
            (f'{c("first")}=0', '名称重复（只认上面那个）'),
            (f'{ti}=0', '类型没选'), (f'{ti}<0', '类型只选 ' + '、'.join(DW_TYPES)),
            (f'NOT({numok})', '账期、期初要填数字'),
            (f'AND({tr(c("comm"))}<>"",{cr}="")', '佣金率要填数字（15% 这样）'),
            (f'AND({tr(c("comm"))}<>"",{ti}<>2)', '注意：只有渠道才用佣金率（这个不算）'),
            (f'AND({ti}=2,{tr(c("comm"))}="")', '注意：渠道没填佣金率（住宿登记的佣金默认 0）'),
            (f'AND(N({c("ar0")})<>0,N({c("ap0")})<>0)', '注意：期初应收、应付都填了（会互相抵）')])
        put(ws, r, C, f, DW_HIDDEN, {'commu': '0.0000'})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')


# ===================================================================== 员工
def _yg(ws):
    C = YGc
    last = list_sheet(ws, YG_SPEC, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} · 员工（工资表用）',
                      '一个人一行，名字别重复。业态：工资算在哪个业态（酒店、公寓；前台、管理这种两边都管的选公共）；工资计入：淡绿默认（公共＝管理费用，'
                      '酒店、公寓＝主营业务成本），可以改。基本工资、社保是工资表的默认值。期初欠薪：开账那天还欠他的工资。离职的填离职日期（不用删）。',
                      {'name': 10, 'seg': 9, 'to': 13, 'post': 10, 'base': 11, 'ssp': 10, 'ssc': 10, 'join': 16, 'leave': 16, 'w0': 12,
                       'phone': 13, 'note': 20, 'tip': 34}, 'B4', TAB_GRAY, note_h=50, hdr_h=70,
                      fmts={'base': MONEY, 'ssp': MONEY, 'ssc': MONEY, 'join': DATE_CN, 'leave': DATE_CN, 'w0': MONEY, 'phone': '@'})
    for r in range(R0, YG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        nm_ = c('name')
        sgc = seg_code(c('seg'))
        calc_cell(ws, r, C['to'], f'=IF({tr(nm_)}="","",IF({c("seg_i")}=3,"管理费用","主营业务成本"))', GEN)
        toc = code_of(c('to'), WAGE_TO)
        nums = [c(k) for k in ('base', 'ssp', 'ssc', 'w0')]
        numok = 'AND(' + ','.join(f'OR({tr(x)}="",ISNUMBER({x}))' for x in nums) + ')'
        f = {'first': f'=IF({_first_above(C["name"], r, R0)},1,0)',
             'seg_i': f'=IF({sgc}<=0,3,{sgc})',
             'to_i': f'=IF({toc}<=0,IF({c("seg_i")}=3,3,1),{toc})',
             'ok': f'=IF(AND({tr(nm_)}<>"",{c("first")}=1,{sgc}>=0,{toc}>=0,{numok},NOT({wild(nm_)})),1,0)'}
        filled = 'OR(' + ','.join(f'{tr(c(k))}<>""' for k in YG_INPUT if k != 'name') + ')'
        f['tip'] = codechain([
            (f'AND({tr(nm_)}="",{filled})', '没填姓名'), (f'{tr(nm_)}=""', ''),
            (wild(nm_), WILD_MSG), (spaced(nm_), SPACE_MSG),
            (f'{c("first")}=0', '姓名重复（只认上面那个）'),
            (f'{sgc}<0', '业态只选 ' + '、'.join(SEGS)), (f'{toc}<0', '工资计入只选 ' + '、'.join(WAGE_TO)),
            (f'NOT({numok})', '工资、社保、欠薪要填数字'),
            (f'AND({tr(c("join"))}<>"",NOT(ISNUMBER({c("join")})))', '注意：入职日期不是日期'),
            (f'AND({tr(c("leave"))}<>"",NOT(ISNUMBER({c("leave")})))', '注意：离职日期不是日期')])
        put(ws, r, C, f, YG_HIDDEN)
    finish(ws, C, YG_HIDDEN, C['tip'], YG1, last)
    dv(ws, ','.join(SEGS), f'{C["seg"]}{R0}:{C["seg"]}{YG1}')
    dv(ws, ','.join(WAGE_TO), f'{C["to"]}{R0}:{C["to"]}{YG1}')


# ===================================================================== 期初余额
def _qc(ws):
    C = QCc
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（开账那天，别的表没有的）',
                      '资金账户的开账余额填在【基础资料】②，客人、渠道、租客、供应商的往来和押金填在【往来单位】，欠员工的工资填在【员工】，开账前就有的'
                      '装修、家具家电、布草、设备填在【资产登记】。这里只填这些以外的：实收资本、没交的税、代扣没交的社保个税、已付没摊完的费用'
                      '（房租预付）、没有往来单位的其他应收应付、借款。金额都填正数。开账那天的未分配利润自动倒算（资产－负债－实收资本）。',
                      {'item': 34, 'amt': 14, 'note': 30, 'tip': 30}, 'B4', TAB_GRAY, note_h=50, hdr_h=36, fmts={'amt': MONEY})
    items = [x for x, _ in QC_ITEMS]
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        it = code_of(c('item'), items)
        f = {'it': f'=IF({it}<=0,0,{it})',
             'ok': f'=IF(AND({it}>0,ISNUMBER({c("amt")})),1,0)'}
        f['tip'] = codechain([
            (f'AND({tr(c("item"))}="",{tr(c("amt"))}<>"")', '没选项目'), (f'{tr(c("item"))}=""', ''),
            (f'{it}<0', '项目从下拉选'), (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'),
            (f'N({c("amt")})<0', '注意：金额是负数（方向反过来了）')])
        put(ws, r, C, f, QC_HIDDEN)
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    dv(ws, ','.join(items), f'{C["item"]}{R0}:{C["item"]}{QC1}')
