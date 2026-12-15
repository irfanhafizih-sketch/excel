"""Build A118-1_录入本.xlsx (entry book): 填写说明, 基础资料 (① 设置 ② 资金账户 ③ 修理类别对照 ④ 挂账车辆 ⑤ 仓库 ⑥ 岗位), 收支类别,
往来单位, 员工, 期初余额 (this file), 资金流水, 应收应付登记, 工资表, 贷款台账 (entry118b), 汽修_销售导入, 汽修_采购导入, 汽修_领料导入,
汽修_补录调整, 维修单补充 (entry118c). The report book (-2) adds everything up for the month picked on its 首页.
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金流水: the money still counts in the account, the
row goes to 待查 until it is fixed)."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase118 import *
from calc118 import check_name
from presets118 import *
import guide118
import entry118b
import entry118c


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _gd(s[GD])
    _jc(s[JC])
    _lb(s[LB])
    _dw(s[DW])
    _yg(s[YG])
    _qc(s[QC])
    entry118b.build_zj(s[ZJ])
    entry118b.build_ys(s[YS])
    entry118c.build_xs(s[XS])
    entry118c.build_cg(s[CG])
    entry118c.build_ll(s[LL])
    entry118c.build_bl(s[BL])
    entry118c.build_wb(s[WB])
    entry118b.build_gz(s[GZ])
    entry118b.build_dk(s[DK])
    entry118b.build_cp(wb)
    _counts(s[JC])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 598, len(MSGS)
    names = {'提示': f"{q(MSG)}$A$2:$A$600"}
    for i, nm_ in enumerate(HC_ITEMS):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    names.update(pos_names())
    names.update({
        '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '账户类型码': rng(JC, JCh['acc_t'], ACC0, ACC1), '账户有效': rng(JC, JCh['acc_ok'], ACC0, ACC1),
        '修理类别': rng(JC, MAPc['sys'], MAP0, MAP1), '类别对照码': rng(JC, JCh['map_c'], MAP0, MAP1),
        '挂账车辆键': rng(JC, JCh['car_k'], CAR0, CAR1), '挂账车辆单位序': rng(JC, JCh['car_p'], CAR0, CAR1),
        '仓库': rng(JC, WHc['name'], WH0, WH1), '仓库处理码': rng(JC, JCh['wh_m'], WH0, WH1),
        '岗位': rng(JC, POSTc['name'], POST0, POST1), '岗位计入码': rng(JC, JCh['post_to'], POST0, POST1),
        '岗位外勤': rng(JC, JCh['post_ext'], POST0, POST1), '岗位有效': rng(JC, JCh['post_ok'], POST0, POST1),
        '类别': lb_('name'), '类别有效': lb_('ok'), '类别类型码': lb_('ct'), '类别利润码': lb_('plc'), '类别行序': lb_('ln'),
        '类别扣减码': lb_('dd'),
        '收支表行': ln_('name'), '行有效': ln_('ok'), '行大类码': ln_('bc'),
        '单位': dw_('name'), '单位有效': dw_('ok'), '单位类型码': dw_('type_i'),
        '员工': yg_('name'), '员工有效': yg_('ok'), '员工计入码': yg_('to_i'), '员工外勤': yg_('ext_i'), '员工比例': yg_('rate_u'),
        '员工岗位序': yg_('post_i'), '员工基本工资': yg_('base'), '员工生活补贴': yg_('allow'), '员工社保个人': yg_('ssp'),
        '员工社保公司': yg_('ssc'),
        '资金净额': zj_('net'), '资金账户序': zj_('acc_i'), '资金对方序': zj_('peer_i'), '资金类型': zj_('eff'), '资金贷款行': zj_('lr'),
        # 返点、施救费：资金流水、应收应付登记每一行先找好是【维修单补充】哪一行（扣减键＝那一行×10＋扣减码；接车以前的＝负的车牌行），
        # 维修单补充只按扣减键加总；
        # 车牌、单号都换成在【汽修_销售导入】第几行（数字比文字快）
        '资金扣减额': zj_('dza'), '资金扣减键': zj_('wk'),
        '登记扣减额': ys_('dza'), '登记扣减键': ys_('wk'),
        '补充车牌序': wb_('pid'), '补充销售行': wb_('xrf'), '补充车牌日键': wb_('pdk'),
        # 别的表查【汽修_销售导入】只用那张表每一行自己的栏（不用算出来的计入、本单合计…：那些一贴就整栏重算，会拖慢资金流水、维修单补充）
        '销售单号': xs_('dk'), '销售车牌日期': xs_('dpk'), '销售车牌键': xs_('pk'), '销售完工日': xs_('date'), '销售产值': xs_('amt'),
        '销售自动付款方': xs_('pa'), '销售车主': xs_('owner'), '销售类别本行': xs_('catraw'), '销售类别键': xs_('catk'),
        '销售行号': xs_('rn'), '销售分批行': xs_('br'),
        '补充单号': wb_('mdocf'), '补充付款方序': wb_('pu'), '补充类型码': wb_('tu'), '补充接车日': wb_('du'),
        '补充车牌键': wb_('pkf'), '补充单号全': wb_('mdoc'), '补充绩效': wb_('perfu'), '补充外勤序': wb_('e'), '补充绩效月序': wb_('pmi'),
        '贷款号': dk_('id'), '贷款有效': dk_('ok'), '贷款本金': dk_('principal'), '贷款利率': dk_('rate'), '贷款期数': dk_('n'),
        '贷款方式码': dk_('meth_i'), '贷款已还期数': dk_('paid0'),
    })

    def dyn(sh, c, r0, r1, how='"?*"'):
        cnt = f'COUNTIF({q(sh)}${c}${r0}:${c}${r1},{how})'
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(LB, LBc['name'], R0, CAT1),
                  'L_收支表行': dyn(LB, LNc['name'], R0, LN1), 'L_单位': dyn(DW, DWc['name'], R0, DW1),
                  'L_员工': dyn(YG, YGc['name'], R0, YG1), 'L_外勤': dyn(YG, YGc['el'], R0, YG1),
                  'L_仓库': dyn(JC, WHc['name'], WH0, WH1), 'L_岗位': dyn(JC, POSTc['name'], POST0, POST1),
                  'L_贷款': dyn(DK, DKc['id'], R0, DK1)})
    for k, v in names.items():
        check_name(k)
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    _date_widths(wb)
    return wb


def _date_widths(wb):
    """a yyyy年m月d日 date (2026年12月20日) needs a column 16 wide: widen every visible column that shows one"""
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


def tip_ranges(sh):
    """the 问题提示 cells of a sheet (首页 counts the red ones and the 注意 ones)"""
    if sh == JC:
        return [f'$A${max(SET.values()) + 1}'] + [f'${c["tip"]}${a}:${c["tip"]}${b}' for c, a, b in
                                                 ((ACCc, ACC0, ACC1), (MAPc, MAP0, MAP1), (CARc, CAR0, CAR1), (WHc, WH0, WH1),
                                                  (POSTc, POST0, POST1))]
    if sh == LB:
        return [f"{q(LB)}${LBc['tip']}${R0}:${LBc['tip']}${CAT1}", f"{q(LB)}${LNc['tip']}${R0}:${LNc['tip']}${LN1}"]
    cm, r1 = {DW: (DWc, DW1), YG: (YGc, YG1), QC: (QCc, QC1), ZJ: (ZJc, ZJ1), YS: (YSc, YS1), XS: (XSc, XS1), CG: (CGc, CG1),
              LL: (LLc, LL1), BL: (BLc, BL1), WB: (WBc, WB1), GZ: (GZc, GZ1), DK: (DKc, DK1)}[sh]
    return [f"{q(sh)}${cm['tip']}${R0}:${cm['tip']}${r1}"]


def _counts(ws):
    """红字、注意 counts of every sheet (首页 of the report book reads them): AV5.. 红字, then 注意.
    The tips of the import sheets in brackets （…） are gray notes, not counted."""
    n = len(COUNT_SHEETS)
    helper(ws, 4, HC2, '红字／注意（首页）')
    for i, sh in enumerate(COUNT_SHEETS):
        rngs = tip_ranges(sh)
        red = '+'.join(f'SUMPRODUCT((LEN({x})>0)*(LEFT({x},2)<>"注意")*(LEFT({x},1)<>"（"))' for x in rngs)
        warn = '+'.join(f'COUNTIF({x},"注意*")' for x in rngs)
        helper(ws, 5 + i, HC2, f'={red}', INT)
        helper(ws, 5 + n + i, HC2, f'={warn}', INT)
    ws.column_dimensions[HC2].hidden = True


# ===================================================================== 填写说明
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide118.ENTRY_GUIDE:
        if body is guide118.CONFIRM:
            body = list(guide118.EXTRA) + list(body)
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)      # column B is 120 wide: about 100 units a line in LibreOffice
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 基础资料
def _first_above(col_, r, r0, key=None):
    """the name in col_ row r is not in the rows above (duplicates: only the first one counts)"""
    x = key or tr(f'{col_}{r}')
    if r == r0:
        return 'TRUE'
    return f'COUNTIF(${col_}${r0}:{col_}{r - 1},{esc(x)})=0'


def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'AE')
    note(ws, '淡黄格手填、灰格自动、淡绿格是默认值（可以改）。先填开账日期（从这一天开始用这套账，最好是月初 1 号）和账套名称。② 资金账户：对公账户、'
             '老板个人卡、备用金、现金、微信都在这里，期初余额填开账前一天（上个月底）的余额：备用金是负数的照填（负数＝他垫了钱，公司欠他）。'
             '③ 修理类别对照：汽修系统维修清单里的「修理类别」算哪种业务（事故维修按付款方分保险、自费）。④ 挂账车辆：单位月结的车，车牌对上就记给那个单位。'
             '⑤ 仓库：入库明细的仓库是进库存（领料再算成本）还是直接算成本。⑥ 岗位：工资算营业成本、销售费用还是管理费用，外勤拿外勤绩效。',
         'AE', height=74)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 44, 'B': 16, 'C': 2, 'D': 16, 'E': 8, 'F': 12, 'G': 14, 'H': 20, 'I': 14, 'J': 30, 'K': 2,
                'L': 14, 'M': 16, 'N': 22, 'O': 28, 'P': 2, 'Q': 13, 'R': 16, 'S': 14, 'T': 26, 'U': 2,
                'V': 14, 'W': 11, 'X': 22, 'Y': 22, 'Z': 2, 'AA': 11, 'AB': 10, 'AC': 6, 'AD': 18, 'AE': 22, 'AF': 2})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k == 'open' else RATE if k == 'rate' else None)
        ws.row_dimensions[row].height = 30
    ws[f'B{SET["open"]}'] = _datetime.date(2027, 1, 1)
    b = lambda k: f'$B${SET[k]}'
    zj_last = f'_xlfn.MAXIFS({zj_("du")},{zj_("ok")},1)'
    dates = [f'_xlfn.MAXIFS({rr("du")},{rr("ok")},1)' for rr in (ys_, bl_, gz_)]
    dates += [f'_xlfn.MAXIFS({xs_("date")},{xs_("ok")},1)', f'_xlfn.MAXIFS({cg_("date")},{cg_("ok")},1)',
              f'_xlfn.MAXIFS({ll_("date")},{ll_("ok")},1)', zj_last]
    skp = f'IF({tr(b("skp"))}="","散客",{tr(b("skp"))})'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2027,1,1))', DATE),
               ('外勤比例', f'=IF({rate_of(b("rate"))}="",0.05,{rate_of(b("rate"))})', '0.0000'),
               ('散客序', f'=IFERROR(IF(INDEX(单位有效,MATCH({esc(skp)},单位,0))=1,MATCH({esc(skp)},单位,0),0),0)', INT),
               ('默认账期', f'=IF(ISNUMBER({b("days")}),MAX(0,INT({b("days")})),30)', INT),
               ('管理费天数', f'=IF(ISNUMBER({b("mdays")}),MAX(0,INT({b("mdays")})),60)', INT),
               ('最后记录日', f'=MAX(${HC}$5,{",".join(dates)})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(f"${HC}$10", f"${HC}$5")}))', INT)]
    assert [h[0] for h in helpers] == HC_ITEMS
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'AND({tr(b("rate"))}<>"",{rate_of(b("rate"))}="")', '外勤绩效比例要填数字（5% 这样）'),
            (f'NOT({numok(b("days"), b("mdays"))})', '账期、提醒天数要填数字'),
            (f'${HC}$7=0', f'没挂账的维修单记给谁：这个名称要在【往来单位】（空着＝散客）'),
            (f'AND(ISNUMBER({b("open")}),DAY(N({b("open")}))<>1)', '注意：开账日期最好是月初 1 号（月度报表按整月算）')]
    last_set = max(SET.values())
    c = auto(ws, last_set + 1, 'A', codechain(tips), None)
    c.font = F_WARN
    cf_bad(ws, f'A{last_set + 1}', f'AND(LEN($A${last_set + 1})>0,LEFT($A${last_set + 1},2)<>"注意")')
    cf_remind(ws, f'A{last_set + 1}', f'LEFT($A${last_set + 1},2)="注意"')
    _acc(ws)
    _map(ws)
    _car(ws)
    _wh(ws)
    _post(ws)
    for k in JCh.values():
        ws.column_dimensions[k].hidden = True
    ws.column_dimensions[HC].hidden = True


def _acc(ws):
    A = ACCc
    section(ws, 3, '② 资金账户（最多 20 个）', A['name'])
    heads(ws, 4, A['name'], ['账户名称★', '类型', '保管人／开户行', '期初余额\n（开账前一天）', '备注', '当前余额\n（记到最后）', '提示'], height=36)
    head(ws, 4, JCh['acc_t'], '类型码', helper=True)
    head(ws, 4, JCh['acc_ok'], '有效', helper=True)
    for r in range(ACC0, ACC1 + 1):
        k = r - ACC0 + 1
        for key in ('name', 'type', 'keeper', 'note'):
            inp(ws, r, A[key])
        inp(ws, r, A['open'], None, MONEY)
        nm_ = f'{A["name"]}{r}'
        t = code_of(f'{A["type"]}{r}', ACC_TYPES)
        helper(ws, r, JCh['acc_t'], f'=IF({tr(nm_)}="",0,IF({t}=0,1,{t}))', INT)
        ok = (f'AND({tr(nm_)}<>"",{_first_above(A["name"], r, ACC0)},{JCh["acc_t"]}{r}>0,{numok(A["open"] + str(r))},'
              f'NOT({wild(nm_)}))')
        helper(ws, r, JCh['acc_ok'], f'=IF({ok},1,0)', INT)
        auto(ws, r, A['bal'], f'=IF({JCh["acc_ok"]}{r}<>1,"",ROUND(N({A["open"]}{r})+SUMIFS(资金净额,资金账户序,{k})'
                              f'-SUMIFS(资金净额,资金对方序,{k}),2))', MONEY)
        auto(ws, r, A['tip'], codechain([
            (f'AND({tr(nm_)}="",OR({tr(A["type"] + str(r))}<>"",{tr(A["open"] + str(r))}<>""))', '没填账户名称'),
            (f'{tr(nm_)}=""', ''),
            (wild(nm_), WILD_MSG), (spaced(nm_), SPACE_MSG),
            (f'NOT({_first_above(A["name"], r, ACC0)})', '账户名称重复（只认上面那个）'),
            (f'{JCh["acc_t"]}{r}<0', '类型只选 ' + '、'.join(ACC_TYPES)),
            (f'NOT({numok(A["open"] + str(r))})', '期初余额要填数字'),
            (f'{tr(A["type"] + str(r))}=""', '注意：没选类型（当对公账户算）')]))
    tip_rules(ws, A['tip'], ACC0, ACC1)
    dv(ws, ','.join(ACC_TYPES), f'{A["type"]}{ACC0}:{A["type"]}{ACC1}')


def _map(ws):
    M = MAPc
    section(ws, 3, '③ 修理类别对照', M['sys'])
    heads(ws, 4, M['sys'], ['系统里的修理类别', '业务类型', '备注', '提示'], height=36)
    head(ws, 4, JCh['map_c'], '对照码', helper=True)
    head(ws, 4, JCh['map_ok'], '有效', helper=True)
    for i, r in enumerate(range(MAP0, MAP1 + 1)):
        p = REPAIR_MAP[i] if i < len(REPAIR_MAP) else (None, None, None)
        inp(ws, r, M['sys'], p[0]); inp(ws, r, M['base'], p[1]); inp(ws, r, M['note'], p[2] or None)
        s_ = f'{M["sys"]}{r}'
        cde = code_of(f'{M["base"]}{r}', MAP_TYPES)
        ok = f'AND({tr(s_)}<>"",{_first_above(M["sys"], r, MAP0)},{cde}>0,NOT({wild(s_)}))'
        helper(ws, r, JCh['map_ok'], f'=IF({ok},1,0)', INT)
        helper(ws, r, JCh['map_c'], f'=IF({JCh["map_ok"]}{r}=1,{cde},0)', INT)
        auto(ws, r, M['tip'], codechain([
            (f'AND({tr(s_)}="",{tr(M["base"] + str(r))}<>"")', '没填修理类别'),
            (f'{tr(s_)}=""', ''), (wild(s_), WILD_MSG),
            (f'NOT({_first_above(M["sys"], r, MAP0)})', '修理类别重复（只认上面那个）'),
            (f'{cde}=0', '业务类型没选'), (f'{cde}<0', '业务类型只选 ' + '、'.join(MAP_TYPES))]))
    tip_rules(ws, M['tip'], MAP0, MAP1)
    dv(ws, ','.join(MAP_TYPES), f'{M["base"]}{MAP0}:{M["base"]}{MAP1}')


def _car(ws):
    C = CARc
    section(ws, 3, '④ 挂账车辆（单位月结的车）', C['plate'])
    heads(ws, 4, C['plate'], ['车牌', '付款单位\n（往来单位）', '备注', '提示'], height=36)
    for key, t in (('car_k', '车牌键'), ('car_p', '单位序'), ('car_ok', '有效')):
        head(ws, 4, JCh[key], t, helper=True)
    for r in range(CAR0, CAR1 + 1):
        for key in ('plate', 'unit', 'note'):
            inp(ws, r, C[key], None, TEXT if key == 'plate' else None)
        pl = f'{C["plate"]}{r}'
        p = idx_or_bad(f'{C["unit"]}{r}', '单位')
        k_ = skey(pl)
        dup = 'FALSE' if r == CAR0 else f'COUNTIF(${JCh["car_k"]}${CAR0}:{JCh["car_k"]}{r - 1},{JCh["car_k"]}{r})>0'
        helper(ws, r, JCh['car_k'], f'=IF({tr(pl)}="","",{k_})')
        ok = f'AND({tr(pl)}<>"",NOT({dup}),{pv(p)})'
        helper(ws, r, JCh['car_ok'], f'=IF({ok},1,0)', INT)
        helper(ws, r, JCh['car_p'], f'=IF({JCh["car_ok"]}{r}=1,{p},0)', INT)
        auto(ws, r, C['tip'], codechain([
            (f'AND({tr(pl)}="",{tr(C["unit"] + str(r))}<>"")', '没填车牌'),
            (f'{tr(pl)}=""', ''), (dup, '车牌重复（只认上面那个）'),
            (f'{tr(C["unit"] + str(r))}=""', '没填付款单位'), (f'{p}<0', '付款单位不在【往来单位】'),
            (f'NOT({pv(p)})', '【往来单位】这个单位那一行有问题')]))
    tip_rules(ws, C['tip'], CAR0, CAR1)
    dv(ws, '=L_单位', f'{C["unit"]}{CAR0}:{C["unit"]}{CAR1}', warn=True)


def _wh(ws):
    W = WHc
    section(ws, 3, '⑤ 仓库', W['name'])
    heads(ws, 4, W['name'], ['入库明细的仓库', '处理', '备注', '提示'], height=36)
    head(ws, 4, JCh['wh_m'], '处理码', helper=True)
    head(ws, 4, JCh['wh_ok'], '有效', helper=True)
    for i, r in enumerate(range(WH0, WH1 + 1)):
        p = WAREHOUSES[i] if i < len(WAREHOUSES) else (None, None, None)
        inp(ws, r, W['name'], p[0]); inp(ws, r, W['mode'], p[1]); inp(ws, r, W['note'], p[2] or None)
        nm_ = f'{W["name"]}{r}'
        cde = code_of(f'{W["mode"]}{r}', WH_MODES)
        ok = f'AND({tr(nm_)}<>"",{_first_above(W["name"], r, WH0)},{cde}>=0,NOT({wild(nm_)}))'
        helper(ws, r, JCh['wh_ok'], f'=IF({ok},1,0)', INT)
        helper(ws, r, JCh['wh_m'], f'=IF({JCh["wh_ok"]}{r}=1,MAX(1,{cde}),0)', INT)
        auto(ws, r, W['tip'], codechain([
            (f'AND({tr(nm_)}="",{tr(W["mode"] + str(r))}<>"")', '没填仓库名称'), (f'{tr(nm_)}=""', ''), (wild(nm_), WILD_MSG),
            (f'NOT({_first_above(W["name"], r, WH0)})', '仓库重复（只认上面那个）'),
            (f'{cde}<0', '处理只选 ' + '、'.join(WH_MODES))]))
    tip_rules(ws, W['tip'], WH0, WH1)
    dv(ws, ','.join(WH_MODES), f'{W["mode"]}{WH0}:{W["mode"]}{WH1}')


def _post(ws):
    P = POSTc
    section(ws, 3, '⑥ 岗位', P['name'])
    heads(ws, 4, P['name'], ['岗位', '工资计入', '外勤', '备注', '提示'], height=36)
    for key, t in (('post_to', '计入码'), ('post_ext', '外勤码'), ('post_ok', '有效')):
        head(ws, 4, JCh[key], t, helper=True)
    for i, r in enumerate(range(POST0, POST1 + 1)):
        p = POSTS[i] if i < len(POSTS) else (None, None, None, None)
        inp(ws, r, P['name'], p[0]); inp(ws, r, P['to'], p[1]); inp(ws, r, P['ext'], p[2]); inp(ws, r, P['note'], p[3] or None)
        nm_ = f'{P["name"]}{r}'
        cde = code_of(f'{P["to"]}{r}', WAGE_TO)
        ext = code_of(f'{P["ext"]}{r}', YESNO)
        ok = f'AND({tr(nm_)}<>"",{_first_above(P["name"], r, POST0)},{cde}>=0,{ext}>=0,NOT({wild(nm_)}))'
        helper(ws, r, JCh['post_ok'], f'=IF({ok},1,0)', INT)
        helper(ws, r, JCh['post_to'], f'=IF({JCh["post_ok"]}{r}=1,IF({cde}=0,3,{cde}),0)', INT)
        helper(ws, r, JCh['post_ext'], f'=IF(AND({JCh["post_ok"]}{r}=1,{ext}=1),1,0)', INT)
        auto(ws, r, P['tip'], codechain([
            (f'AND({tr(nm_)}="",OR({tr(P["to"] + str(r))}<>"",{tr(P["ext"] + str(r))}<>""))', '没填岗位名称'),
            (f'{tr(nm_)}=""', ''), (wild(nm_), WILD_MSG),
            (f'NOT({_first_above(P["name"], r, POST0)})', '岗位重复（只认上面那个）'),
            (f'{cde}<0', '工资计入只选 ' + '、'.join(WAGE_TO)), (f'{ext}<0', '外勤只填 是／否'),
            (f'{cde}=0', '注意：工资计入没选（算管理费用）')]))
    tip_rules(ws, P['tip'], POST0, POST1)
    dv(ws, ','.join(WAGE_TO), f'{P["to"]}{POST0}:{P["to"]}{POST1}')
    dv(ws, '是,否', f'{P["ext"]}{POST0}:{P["ext"]}{POST1}')


# ===================================================================== 收支类别
def _lb(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    C, N_ = LBc, LNc
    title(ws, f'{CO} · 收支类别（资金流水、应收应付登记用；右边是收支明细表的行）', N_['tip'])
    note(ws, '① 收支类别：「类型」决定资金流水怎么记——收款（收客户、保险公司、挂账单位的钱，冲应收）、付款（付供应商，冲应付）、损益（按「利润表项目」进利润表）、'
             '发工资（冲应付工资）、保险管理费（保险公司转入、以后退回的，记负债）、往来款、借款、还贷款（按贷款台账拆本金利息）、股东、资产购置、内部调账（自己账户之间）。'
             '「收支明细表的行」＝报表本【收支明细表】放在哪一行（照原来的表，几个类别可以放同一行）。「外勤扣减」：客户返点、施救费，资金流水填了车牌就从那台车的外勤绩效扣。'
             '② 收支明细表的行：报表本【收支明细表】从上到下的顺序和分块（收入、营业外、支出、应付、内部调账）。可以在下面接着加，名称别重复。',
         N_['tip'], height=74)
    ws.freeze_panes = 'B4'
    heads(ws, 3, C['name'], ['类别名称★', '类型★', '收支明细表的行\n（空＝跟名称一样的行）', '利润表项目\n（损益类才填）',
                             '外勤扣减', '备注', '问题提示'], height=46)
    for key, t in (('ok', '有效'), ('ct', '类型码'), ('plc', '利润表码'), ('ln', '行序'), ('dd', '扣减码'), ('first', '第一个')):
        head(ws, 3, C[key], t, helper=True)
    heads(ws, 3, N_['name'], ['收支明细表的行★', '大类', '备注', '问题提示'], height=46)
    for key, t in (('ok', '有效'), ('bc', '大类码'), ('first', '第一个')):
        head(ws, 3, N_[key], t, helper=True)
    widths(ws, {C['name']: 16, C['type']: 11, C['line']: 18, C['pl']: 13, C['ded']: 10, C['note']: 40, C['tip']: 34, 'H': 2,
                N_['name']: 18, N_['block']: 10, N_['note']: 14, N_['tip']: 28, 'U': 2})
    for i, r in enumerate(range(R0, CAT1 + 1)):
        p = CATEGORIES[i] if i < len(CATEGORIES) else (None,) * 6
        for key, v in zip(('name', 'type', 'line', 'pl', 'ded', 'note'), p):
            inp(ws, r, C[key], v or None)
        nm_ = f'{C["name"]}{r}'
        ct, plc = f'{C["ct"]}{r}', f'{C["plc"]}{r}'
        helper(ws, r, C['first'], f'=IF({_first_above(C["name"], r, R0)},1,0)', INT)
        helper(ws, r, C['ct'], '=' + code_of(f'{C["type"]}{r}', CAT_TYPES), INT)
        helper(ws, r, C['plc'], f'=IF({ct}={CT["损益"]},{code_of(C["pl"] + str(r), PL_ITEMS)},0)', INT)
        line = f'{C["line"]}{r}'
        lmatch = lambda x: f'IFERROR(IF(INDEX(行有效,MATCH({esc(x)},收支表行,0))=1,MATCH({esc(x)},收支表行,0),-1),-1)'
        helper(ws, r, C['ln'], f'=IF({tr(nm_)}="",0,IF({tr(line)}="",MAX(0,{lmatch(tr(nm_))}),{lmatch(tr(line))}))', INT)
        helper(ws, r, C['dd'], f'=IF({ct}={CT["损益"]},{code_of(C["ded"] + str(r), DEDS)},0)', INT)
        ok = (f'AND({tr(nm_)}<>"",{C["first"]}{r}=1,{ct}>0,OR({ct}<>{CT["损益"]},{plc}>0),{C["ln"]}{r}>=0,{C["dd"]}{r}>=0,'
              f'NOT({wild(nm_)}))')
        helper(ws, r, C['ok'], f'=IF({ok},1,0)', INT)
        auto(ws, r, C['tip'], codechain([
            (f'AND({tr(nm_)}="",OR({tr(C["type"] + str(r))}<>"",{tr(line)}<>""))', '没填类别名称'),
            (f'{tr(nm_)}=""', ''), (wild(nm_), WILD_MSG), (spaced(nm_), SPACE_MSG),
            (f'{C["first"]}{r}=0', '类别名称重复（只认上面那个）'),
            (f'{ct}=0', '类型没选'), (f'{ct}<0', '类型只选 ' + '、'.join(CAT_TYPES)),
            (f'AND({ct}={CT["损益"]},{tr(C["pl"] + str(r))}="")', '损益类要选利润表项目'),
            (f'{plc}<0', '利润表项目只选 ' + '、'.join(PL_ITEMS)),
            (f'{C["ln"]}{r}<0', '收支明细表的行不在右边 ②（或者那一行有问题）'),
            (f'{C["dd"]}{r}<0', '外勤扣减只选 客户返点、施救费'),
            (f'AND({ct}<>{CT["损益"]},{tr(C["pl"] + str(r))}<>"")', '注意：只有损益类才用利润表项目（这个不算）'),
            (f'AND({ct}<>{CT["损益"]},{tr(C["ded"] + str(r))}<>"")', '注意：只有损益类才用外勤扣减（这个不算）'),
            (f'{C["ln"]}{r}=0', '注意：没选收支明细表的行（报表放在「没分行的类别」）')]))
    for i, r in enumerate(range(R0, LN1 + 1)):
        p = LINES[i] if i < len(LINES) else (None, None)
        inp(ws, r, N_['name'], p[0]); inp(ws, r, N_['block'], p[1]); inp(ws, r, N_['note'])
        nm_ = f'{N_["name"]}{r}'
        bc = code_of(f'{N_["block"]}{r}', LINE_BLOCKS)
        helper(ws, r, N_['first'], f'=IF({_first_above(N_["name"], r, R0)},1,0)', INT)
        helper(ws, r, N_['bc'], f'=IF({bc}=0,6,{bc})', INT)
        helper(ws, r, N_['ok'], f'=IF(AND({tr(nm_)}<>"",{N_["first"]}{r}=1,{bc}>=0,NOT({wild(nm_)})),1,0)', INT)
        auto(ws, r, N_['tip'], codechain([
            (f'AND({tr(nm_)}="",{tr(N_["block"] + str(r))}<>"")', '没填行名称'), (f'{tr(nm_)}=""', ''), (wild(nm_), WILD_MSG),
            (f'{N_["first"]}{r}=0', '行名称重复（只认上面那个）'), (f'{bc}<0', '大类只选 ' + '、'.join(LINE_BLOCKS)),
            (f'{bc}=0', '注意：没选大类（算其他）')]))
    tip_rules(ws, C['tip'], R0, CAT1)
    tip_rules(ws, N_['tip'], R0, LN1)
    for k in LB_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    for k in LN_HIDDEN:
        ws.column_dimensions[N_[k]].hidden = True
    dv(ws, ','.join(CAT_TYPES), f'{C["type"]}{R0}:{C["type"]}{CAT1}')
    dv(ws, '=L_收支表行', f'{C["line"]}{R0}:{C["line"]}{CAT1}', warn=True)
    dv(ws, ','.join(PL_ITEMS), f'{C["pl"]}{R0}:{C["pl"]}{CAT1}')
    dv(ws, ','.join(DEDS), f'{C["ded"]}{R0}:{C["ded"]}{CAT1}')
    dv(ws, ','.join(LINE_BLOCKS), f'{N_["block"]}{R0}:{N_["block"]}{LN1}')


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（客户、挂账单位、保险公司、供应商、外修厂、挂靠修理厂…）',
                      '一个单位一行，名称别重复。类型决定资产负债表怎么放：客户、挂账单位、保险公司、挂靠修理厂欠我们的是应收（负数＝预收），供应商、外修厂、'
                      '股东、其他是应付（正数＝预付）。期初填开账那天的：期初应收（他欠我们）、期初应付（我们欠他）、期初其他往来（押金、借支，正＝他欠我们）、'
                      '保险公司还没退回的管理费。散客（没挂账的维修单都记给它）别删。',
                      {'name': 22, 'type': 10, 'days': 9, 'contact': 9, 'phone': 13, 'full': 22, 'ar0': 13, 'ap0': 13, 'o0': 13, 'm0': 14,
                       'note': 30, 'tip': 34}, 'B4', TAB_GRAY, note_h=54, hdr_h=72,
                      fmts={'ar0': MONEY, 'ap0': MONEY, 'o0': MONEY, 'm0': MONEY, 'phone': TEXT})
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        nm_ = c('name')
        ti = c('type_i')
        f = {'first': f'=IF({_first_above(C["name"], r, R0)},1,0)',
             'type_i': '=' + code_of(c('type'), DW_TYPES),
             'side': f'=IF(OR({ti}=1,{ti}=2,{ti}=3,{ti}=6),1,2)',
             'days_u': f'=IF(ISNUMBER({c("days")}),MAX(0,INT({c("days")})),默认账期)',
             'ok': (f'=IF(AND({tr(nm_)}<>"",{c("first")}=1,{ti}>0,{numok(c("days"), c("ar0"), c("ap0"), c("o0"), c("m0"))},'
                    f'NOT({wild(nm_)})),1,0)')}
        filled = 'OR(' + ','.join(f'{tr(c(k))}<>""' for k in DW_INPUT if k != 'name') + ')'
        f['tip'] = codechain([
            (f'AND({tr(nm_)}="",{filled})', '没填名称'), (f'{tr(nm_)}=""', ''),
            (wild(nm_), WILD_MSG), (spaced(nm_), SPACE_MSG),
            (f'{c("first")}=0', '名称重复（只认上面那个）'),
            (f'{ti}=0', '类型没选'), (f'{ti}<0', '类型只选 ' + '、'.join(DW_TYPES)),
            (f'NOT({numok(c("days"), c("ar0"), c("ap0"), c("o0"), c("m0"))})', '账期、期初要填数字'),
            (f'AND(N({c("m0")})<>0,{ti}<>3)', '注意：期初未退管理费只有保险公司才填'),
            (f'AND(N({c("ar0")})<>0,N({c("ap0")})<>0)', '注意：期初应收、应付都填了（会互相抵）')])
        put(ws, r, C, f, DW_HIDDEN)
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')


# ===================================================================== 员工
def _yg(ws):
    C = YGc
    last = list_sheet(ws, YG_SPEC, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} · 员工（工资表、外勤绩效用）',
                      '一个人一行，名字别重复。岗位从【基础资料】⑥ 选，工资计入（营业成本／销售费用／管理费用）、外勤（是／否）默认跟岗位（淡绿，可以改）。'
                      '外勤绩效比例空着＝【基础资料】的（5%）。月基本工资、生活补贴、社保是工资表的默认值。期初欠薪：开账那天还欠他的工资。离职的填离职日期（不用删）。',
                      {'name': 10, 'post': 10, 'to': 10, 'ext': 7, 'rate': 10, 'base': 11, 'allow': 11, 'ssp': 11, 'ssc': 11, 'join': 16,
                       'leave': 16, 'w0': 12, 'phone': 13, 'note': 20, 'tip': 34}, 'B4', TAB_GRAY, note_h=44, hdr_h=58,
                      fmts={'rate': RATE, 'base': MONEY, 'allow': MONEY, 'ssp': MONEY, 'ssc': MONEY, 'join': DATE_CN, 'leave': DATE_CN,
                            'w0': MONEY, 'phone': TEXT})
    for r in range(R0, YG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        nm_ = c('name')
        pi = c('post_i')
        calc_cell(ws, r, C['to'], f'=IF({tr(nm_)}="","",IF({pi}>0,{chooser(WAGE_TO, f"INDEX(岗位计入码,{pi})")},"管理费用"))', GEN)
        calc_cell(ws, r, C['ext'], f'=IF({tr(nm_)}="","",IF(AND({pi}>0,N(INDEX(岗位外勤,MAX(1,{pi})))=1),"是","否"))', GEN)
        calc_cell(ws, r, C['rate'], f'=IF({tr(nm_)}="","",IF({c("ext_i")}=1,外勤比例,""))', RATE)
        to = code_of(c('to'), WAGE_TO)
        f = {'first': f'=IF({_first_above(C["name"], r, R0)},1,0)',
             'post_i': f'=IF({tr(c("post"))}="",0,IFERROR(IF(INDEX(岗位有效,MATCH({esc(tr(c("post")))},岗位,0))=1,'
                       f'MATCH({esc(tr(c("post")))},岗位,0),-1),-1))',
             'to_i': f'=IF({to}=0,3,{to})',
             'ext_i': f'=IF({tr(c("ext"))}="是",1,0)',
             'rate_u': f'=IF({rate_of(c("rate"))}="",外勤比例,{rate_of(c("rate"))})',
             'ok': (f'=IF(AND({tr(nm_)}<>"",{c("first")}=1,{pi}>=0,{to}>=0,{numok(c("base"), c("allow"), c("ssp"), c("ssc"), c("w0"))},'
                    f'OR({tr(c("rate"))}="",{rate_of(c("rate"))}<>""),NOT({wild(nm_)})),1,0)')}
        f['ecum'] = (f'=IF(AND({c("ok")}=1,{c("ext_i")}=1),1,0)' if r == R0 else
                     f'={C["ecum"]}{r - 1}+IF(AND({c("ok")}=1,{c("ext_i")}=1),1,0)')
        f['el'] = f'=IFERROR(INDEX(${C["name"]}${R0}:${C["name"]}${YG1},MATCH({r - R0 + 1},${C["ecum"]}${R0}:${C["ecum"]}${YG1},0))&"","")'
        filled = 'OR(' + ','.join(f'{tr(c(k))}<>""' for k in YG_INPUT if k != 'name') + ')'
        f['tip'] = codechain([
            (f'AND({tr(nm_)}="",{filled})', '没填姓名'), (f'{tr(nm_)}=""', ''),
            (wild(nm_), WILD_MSG), (spaced(nm_), SPACE_MSG),
            (f'{c("first")}=0', '姓名重复（只认上面那个）'),
            (f'{pi}<0', '岗位不在【基础资料】⑥'),
            (f'{to}<0', '工资计入只选 ' + '、'.join(WAGE_TO)),
            (f'AND({tr(c("rate"))}<>"",{rate_of(c("rate"))}="")', '外勤绩效比例要填数字（5% 这样）'),
            (f'NOT({numok(c("base"), c("allow"), c("ssp"), c("ssc"), c("w0"))})', '工资、社保、欠薪要填数字'),
            (f'AND({tr(c("join"))}<>"",NOT(ISNUMBER({c("join")})))', '注意：入职日期不是日期'),
            (f'AND({tr(c("leave"))}<>"",NOT(ISNUMBER({c("leave")})))', '注意：离职日期不是日期'),
            (f'{tr(c("post"))}=""', '注意：没选岗位（工资算管理费用）')])
        put(ws, r, C, f, YG_HIDDEN, {'rate_u': '0.0000'})
    finish(ws, C, YG_HIDDEN, C['tip'], YG1, last)
    dv(ws, '=L_岗位', f'{C["post"]}{R0}:{C["post"]}{YG1}', warn=True)
    dv(ws, ','.join(WAGE_TO), f'{C["to"]}{R0}:{C["to"]}{YG1}')
    dv(ws, '是,否', f'{C["ext"]}{R0}:{C["ext"]}{YG1}')


# ===================================================================== 期初余额
def _qc(ws):
    C = QCc
    names_ = [n for n, _ in QC_ITEMS]
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（开账那天：账户、往来单位、员工、贷款以外的）',
                      '账户余额填【基础资料】②，各单位欠的填【往来单位】，欠员工的工资填【员工】，开账前就有的贷款填【贷款台账】（放款方式选期初已有）。'
                      '这里填剩下的：配件库存（开账那天仓库里配件的成本）、固定资产净值、没有往来单位的其他应收应付、没有贷款台账的借款、实收资本，金额都填正数。'
                      '开账那天的未分配利润自动倒算。',
                      {'item': 30, 'amt': 15, 'note': 34, 'tip': 32}, 'A4', TAB_GRAY, note_h=44, hdr_h=30, fmts={'amt': MONEY})
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {'it': '=' + code_of(c('item'), names_),
             'ok': f'=IF(AND({c("it")}>0,ISNUMBER({c("amt")})),1,0)'}
        f['tip'] = codechain([
            (f'AND({tr(c("item"))}="",OR({tr(c("amt"))}<>"",{tr(c("note"))}<>""))', '没选项目'), (f'{tr(c("item"))}=""', ''),
            (f'{c("it")}<0', '项目从下拉选'), (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'),
            (f'N({c("amt")})<0', '注意：金额是负数（一般填正数）')])
        put(ws, r, C, f, QC_HIDDEN)
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    dv(ws, ','.join(names_), f'{C["item"]}{R0}:{C["item"]}{QC1}')
