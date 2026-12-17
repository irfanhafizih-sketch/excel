"""Build A118-1_录入本.xlsx (entry book, 第二版): 填写说明, 基础资料 (① 设置 ② 资金账户 ③ 修理类别对照 ④ 挂账车辆 ⑤ 客户来源对照 ⑥ 岗位),
收支类别, 往来单位, 员工, 期初余额 (this file), 资金流水, 应收应付登记, 工资表, 贷款台账 (entry118b), 汽修_结算单导入, 汽修_补录调整,
管理费计提 (entry118c), 销项发票, 进项发票 (entry118d). The report book (-2) adds everything up for the month picked on its 首页.
轻量版 (her 12-17 template): the trimmed sheets (资金流水…) get formulas only down to the rows used + a reserve (sizes: rows used per
sheet); every row's formulas are the same (ROW(), INDEX(…,ROW()±1)), so a blank row copied down adds rows.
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
import entry118d


# ===================================================================== workbook
def build_entry(sizes=None):
    """sizes: {sheet: rows of data} of the trimmed sheets (the rows used; the reserve comes on top)"""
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
    _gd(s[GD])
    _jc(s[JC])
    _lb(s[LB])
    _dw(s[DW])
    _yg(s[YG])
    _qc(s[QC])
    entry118b.build_zj(s[ZJ])
    entry118b.build_ys(s[YS])
    entry118c.build_js(s[JS])
    entry118c.build_bl(s[BL])
    entry118c.build_gf(s[GF])
    entry118b.build_gz(s[GZ])
    entry118b.build_dk(s[DK])
    entry118d.build_fp(s[XF], '销项')
    entry118d.build_fp(s[JF], '进项')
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
        '客户来源': rng(JC, SRCc['src'], SRC0, SRC1), '来源单位序': rng(JC, JCh['src_p'], SRC0, SRC1),
        '岗位': rng(JC, POSTc['name'], POST0, POST1), '岗位计入码': rng(JC, JCh['post_to'], POST0, POST1),
        '岗位提成': rng(JC, JCh['post_ext'], POST0, POST1), '岗位有效': rng(JC, JCh['post_ok'], POST0, POST1),
        '类别': lb_('name'), '类别有效': lb_('ok'), '类别类型码': lb_('ct'), '类别利润码': lb_('plc'), '类别行序': lb_('ln'),
        '类别扣减码': lb_('dd'),
        '收支表行': ln_('name'), '行有效': ln_('ok'), '行大类码': ln_('bc'),
        '单位': dw_('name'), '单位有效': dw_('ok'), '单位类型码': dw_('type_i'), '单位开票名': dw_('full_u'), '单位关键词': dw_('kw_u'),
        '单位要开票': dw_('inv_i'),
        '员工': yg_('name'), '员工别名': yg_('alias_u'), '员工有效': yg_('ok'), '员工计入码': yg_('to_i'), '员工提成': yg_('ext_i'),
        '员工比例': yg_('rate_u'), '员工岗位序': yg_('post_i'), '员工基本工资': yg_('base'), '员工生活补贴': yg_('allow'),
        '员工社保个人': yg_('ssp'), '员工社保公司': yg_('ssc'),
        '资金净额': zj_('net'), '资金账户序': zj_('acc_i'), '资金对方序': zj_('peer_i'), '资金类型': zj_('eff'), '资金贷款行': zj_('lr'),
        # 提成扣减：资金流水、应收应付登记里有外勤扣减的类别、填了员工的（扣他那个月的提成）
        '资金扣减额': zj_('dza'), '资金员工序': zj_('e'), '资金月序': zj_('mi'),
        '登记扣减额': ys_('dza'), '登记员工序': ys_('e'), '登记月序': ys_('mi'),
        # 结算单每一行的应提（两个人分的各一半）、绩效月份
        '结算提成1': js_('c1'), '结算提成2': js_('c2'), '结算员工1': js_('e1'), '结算员工2': js_('e2'), '结算绩效月序': js_('pm'),
        '结算收入日': js_('rd'), '结算有效': js_('ok'),
        '贷款号': dk_('id'), '贷款有效': dk_('ok'), '贷款本金': dk_('principal'), '贷款利率': dk_('rate'), '贷款期数': dk_('n'),
        '贷款方式码': dk_('meth_i'), '贷款已还期数': dk_('paid0'),
    })

    def dyn(sh, c, r0, r1, how='"?*"'):
        cnt = f'COUNTIF({q(sh)}${c}${r0}:${c}${r1},{how})'
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(LB, LBc['name'], R0, CAT1),
                  'L_收支表行': dyn(LB, LNc['name'], R0, LN1), 'L_单位': dyn(DW, DWc['name'], R0, DW1),
                  'L_员工': dyn(YG, YGc['name'], R0, YG1), 'L_提成员工': dyn(YG, YGc['el'], R0, YG1),
                  'L_岗位': dyn(JC, POSTc['name'], POST0, POST1), 'L_贷款': dyn(DK, DKc['id'], R0, DK1)})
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
                                                 ((ACCc, ACC0, ACC1), (MAPc, MAP0, MAP1), (CARc, CAR0, CAR1), (SRCc, SRC0, SRC1),
                                                  (POSTc, POST0, POST1))]
    if sh == LB:
        return [f"{q(LB)}${LBc['tip']}${R0}:${LBc['tip']}${CAT1}", f"{q(LB)}${LNc['tip']}${R0}:${LNc['tip']}${LN1}"]
    cm, r1 = {DW: (DWc, DW1), YG: (YGc, YG1), QC: (QCc, QC1), ZJ: (ZJc, ZJ1), YS: (YSc, YS1), JS: (JSc, JS1), BL: (BLc, BL1),
              GF: (GFc, GF1), GZ: (GZc, GZ1), DK: (DKc, DK1), XF: (FPc, XF1), JF: (FPc, JF1)}[sh]
    return [f"{q(sh)}${cm['tip']}${R0}:${cm['tip']}${r1}"]


def _counts(ws):
    """红字、注意 counts of every sheet (首页 of the report book reads them): AV5.. 红字, then 注意.
    The tips in brackets （…） are gray notes, not counted. The ranges go to the full size (rows copied down are counted too)."""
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
        elif body is guide118.LIGHT:
            body = guide118.light_lines(PHYS, USED)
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
             '③ 修理类别对照：结算单的「修理类别」算哪种业务（事故维修按付款方分保险、自费）。④ 挂账车辆：单位月结的车，车牌对上就记给那个单位。'
             '⑤ 客户来源对照：结算单「客户来源」写的简称记给哪个往来单位（跟往来单位名称一样的不用写）。⑥ 岗位：工资算营业成本还是管理费用，拿不拿提成。',
         'AE', height=74)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 44, 'B': 16, 'C': 2, 'D': 16, 'E': 8, 'F': 12, 'G': 14, 'H': 20, 'I': 14, 'J': 30, 'K': 2,
                'L': 14, 'M': 16, 'N': 22, 'O': 28, 'P': 2, 'Q': 13, 'R': 16, 'S': 14, 'T': 26, 'U': 2,
                'V': 13, 'W': 15, 'X': 20, 'Y': 26, 'Z': 2, 'AA': 11, 'AB': 10, 'AC': 7, 'AD': 18, 'AE': 22, 'AF': 2})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k == 'open' else RATE if k == 'rate' else None)
        ws.row_dimensions[row].height = 30
    ws[f'B{SET["open"]}'] = _datetime.date(2027, 1, 1)
    b = lambda k: f'$B${SET[k]}'
    dates = [f'_xlfn.MAXIFS({rr("du")},{rr("ok")},1)' for rr in (zj_, ys_, bl_, gz_, gf_)]
    dates += [f'_xlfn.MAXIFS({js_("rd")},{js_("ok")},1)']
    skp = f'IF({tr(b("skp"))}="","散客",{tr(b("skp"))})'
    rdc = code_of(b('rdate'), RDATE_OPTS)
    mbc = code_of(b('mbase'), MBASE_OPTS)
    last_ = f'${HC}${5 + HC_ITEMS.index("最后记录日")}'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2027,1,1))', DATE),
               ('提成比例', f'=IF({rate_of(b("rate"))}="",0.05,{rate_of(b("rate"))})', '0.0000'),
               ('散客序', f'=IFERROR(IF(INDEX(单位有效,MATCH({esc(skp)},单位,0))=1,MATCH({esc(skp)},单位,0),0),0)', INT),
               ('默认账期', f'=IF(ISNUMBER({b("days")}),MAX(0,INT({b("days")})),30)', INT),
               ('收入日期码', f'=IF({rdc}<=0,1,{rdc})', INT),
               ('管理费基数码', f'=IF({mbc}<=0,1,{mbc})', INT),
               ('最后记录日', f'=MAX(${HC}$5,{",".join(dates)})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(last_, f"${HC}$5")}))', INT)]
    assert [h[0] for h in helpers] == HC_ITEMS
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'AND({tr(b("rate"))}<>"",{rate_of(b("rate"))}="")', '提成比例要填数字（5% 这样）'),
            (f'NOT({numok(b("days"))})', '账期要填数字'),
            (f'{rdc}<0', '维修收入算在哪一天只选 ' + '、'.join(RDATE_OPTS)),
            (f'{mbc}<0', '保险管理费按什么计提只选 ' + '、'.join(MBASE_OPTS)),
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
    _src(ws)
    _post(ws)
    dv(ws, ','.join(RDATE_OPTS), f'B{SET["rdate"]}')
    dv(ws, ','.join(MBASE_OPTS), f'B{SET["mbase"]}')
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


def _src(ws):
    S = SRCc
    section(ws, 3, '⑤ 客户来源对照（结算单「客户来源」）', S['src'])
    heads(ws, 4, S['src'], ['结算单写的\n客户来源', '付款方\n（往来单位）', '备注', '提示'], height=36)
    head(ws, 4, JCh['src_p'], '单位序', helper=True)
    head(ws, 4, JCh['src_ok'], '有效', helper=True)
    for i, r in enumerate(range(SRC0, SRC1 + 1)):
        p = SOURCES[i] if i < len(SOURCES) else (None, None, None)
        inp(ws, r, S['src'], p[0]); inp(ws, r, S['unit'], p[1]); inp(ws, r, S['note'], p[2] or None)
        s_ = f'{S["src"]}{r}'
        u = idx_or_bad(f'{S["unit"]}{r}', '单位')
        ok = f'AND({tr(s_)}<>"",{_first_above(S["src"], r, SRC0)},{pv(u)},NOT({wild(s_)}))'
        helper(ws, r, JCh['src_ok'], f'=IF({ok},1,0)', INT)
        helper(ws, r, JCh['src_p'], f'=IF({JCh["src_ok"]}{r}=1,{u},0)', INT)
        auto(ws, r, S['tip'], codechain([
            (f'AND({tr(s_)}="",{tr(S["unit"] + str(r))}<>"")', '没填客户来源'), (f'{tr(s_)}=""', ''), (wild(s_), WILD_MSG),
            (f'NOT({_first_above(S["src"], r, SRC0)})', '客户来源重复（只认上面那个）'),
            (f'{tr(S["unit"] + str(r))}=""', '没填付款方'), (f'{u}<0', '付款方不在【往来单位】'),
            (f'NOT({pv(u)})', '【往来单位】这个单位那一行有问题')]))
    tip_rules(ws, S['tip'], SRC0, SRC1)
    dv(ws, '=L_单位', f'{S["unit"]}{SRC0}:{S["unit"]}{SRC1}', warn=True)


def _post(ws):
    P = POSTc
    section(ws, 3, '⑥ 岗位', P['name'])
    heads(ws, 4, P['name'], ['岗位', '工资计入', '拿提成', '备注', '提示'], height=36)
    for key, t in (('post_to', '计入码'), ('post_ext', '提成码'), ('post_ok', '有效')):
        head(ws, 4, JCh[key], t, helper=True)
    for i, r in enumerate(range(POST0, POST1 + 1)):
        p = POSTS[i] if i < len(POSTS) else (None, None, None, None)
        inp(ws, r, P['name'], p[0]); inp(ws, r, P['to'], p[1]); inp(ws, r, P['ext'], p[2]); inp(ws, r, P['note'], p[3] or None)
        nm_ = f'{P["name"]}{r}'
        cde = code_of(f'{P["to"]}{r}', WAGE_TO)
        ext = code_of(f'{P["ext"]}{r}', YESNO)
        ok = f'AND({tr(nm_)}<>"",{_first_above(P["name"], r, POST0)},{cde}>=0,{ext}>=0,NOT({wild(nm_)}))'
        helper(ws, r, JCh['post_ok'], f'=IF({ok},1,0)', INT)
        helper(ws, r, JCh['post_to'], f'=IF({JCh["post_ok"]}{r}=1,IF({cde}=0,2,{cde}),0)', INT)
        helper(ws, r, JCh['post_ext'], f'=IF(AND({JCh["post_ok"]}{r}=1,{ext}=1),1,0)', INT)
        auto(ws, r, P['tip'], codechain([
            (f'AND({tr(nm_)}="",OR({tr(P["to"] + str(r))}<>"",{tr(P["ext"] + str(r))}<>""))', '没填岗位名称'),
            (f'{tr(nm_)}=""', ''), (wild(nm_), WILD_MSG),
            (f'NOT({_first_above(P["name"], r, POST0)})', '岗位重复（只认上面那个）'),
            (f'{cde}<0', '工资计入只选 ' + '、'.join(WAGE_TO)), (f'{ext}<0', '拿提成只填 是／否'),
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
             '配件采购（现买的配件；应收应付登记里是赊的配件）、发工资（冲应付工资）、保险管理费（付保险公司的管理费，冲上个月计提的）、往来款、借款、还贷款'
             '（按贷款台账拆本金利息）、股东、资产购置、内部调账（自己账户之间）。「收支明细表的行」＝报表本【收支明细表】放在哪一行（照原来的表，几个类别可以放同一行）。'
             '「外勤扣减」：客户返点、施救费，资金流水填了员工就从他那个月的提成扣。② 收支明细表的行：报表本【收支明细表】从上到下的顺序和分块。可以在下面接着加，名称别重复。',
         N_['tip'], height=74)
    ws.freeze_panes = 'B4'
    heads(ws, 3, C['name'], ['类别名称★', '类型★', '收支明细表的行\n（空＝跟名称一样的行）', '利润表项目\n（损益类才填）',
                             '外勤扣减', '备注', '问题提示'], height=46)
    for key, t in (('ok', '有效'), ('ct', '类型码'), ('plc', '利润表码'), ('ln', '行序'), ('dd', '扣减码'), ('first', '第一个')):
        head(ws, 3, C[key], t, helper=True)
    heads(ws, 3, N_['name'], ['收支明细表的行★', '大类', '备注', '问题提示'], height=46)
    for key, t in (('ok', '有效'), ('bc', '大类码'), ('first', '第一个')):
        head(ws, 3, N_[key], t, helper=True)
    widths(ws, {C['name']: 18, C['type']: 11, C['line']: 18, C['pl']: 13, C['ded']: 10, C['note']: 40, C['tip']: 19.375, 'H': 2,
                N_['name']: 18, N_['block']: 10, N_['note']: 14, N_['tip']: 15.75, 'U': 2})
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
                      '股东、其他是应付（正数＝预付）。开票名称、开票名称关键词：电子税务局导出的发票按名称对到单位（保险公司各地分公司开的票，关键词填'
                      '「人民财产保险」这种就都算这家）。管理费比例：保险公司每个月按这个比例自动计提管理费（【管理费计提】填了那个月的按那里）。'
                      '期初填开账那天的：期初应收、期初应付、期初其他往来（押金、借支，正＝他欠我们）、期初未付管理费、期初票差。散客（没挂账的维修单都记给它）别删。',
                      {'name': 16, 'type': 10, 'days': 9, 'contact': 9, 'phone': 13, 'full': 24, 'kw': 16, 'inv': 9, 'mrate': 10, 'ar0': 13,
                       'ap0': 13, 'o0': 13, 'm0': 14, 'iv0': 14, 'note': 30, 'tip': 34}, 'B4', TAB_GRAY, note_h=66, hdr_h=72,
                      fmts={'ar0': MONEY, 'ap0': MONEY, 'o0': MONEY, 'm0': MONEY, 'iv0': MONEY, 'mrate': RATE, 'phone': TEXT})
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        nm_ = c('name')
        ti = c('type_i')
        inv = code_of(c('inv'), YESNO)
        mr = rate_of(c('mrate'))
        f = {'first': f'=IF({_first_above(C["name"], r, R0)},1,0)',
             'type_i': '=' + code_of(c('type'), DW_TYPES),
             'side': f'=IF(OR({ti}=1,{ti}=2,{ti}=3,{ti}=6),1,2)',
             'days_u': f'=IF(ISNUMBER({c("days")}),MAX(0,INT({c("days")})),默认账期)',
             'inv_i': f'=IF({inv}=1,1,IF({inv}=2,0,IF(OR({ti}=2,{ti}=3),1,0)))',
             'mrate_u': f'=IF({mr}="",0,{mr})',
             'kw_u': f'=IF(LEN(TRIM({c("kw")}&""))>=2,TRIM({c("kw")}&""),"")',
             'full_u': f'=IF(TRIM({c("full")}&"")="","",TRIM({c("full")}&""))',
             'ok': (f'=IF(AND({tr(nm_)}<>"",{c("first")}=1,{ti}>0,{numok(c("days"), c("ar0"), c("ap0"), c("o0"), c("m0"), c("iv0"))},'
                    f'{inv}>=0,OR({tr(c("mrate"))}="",{mr}<>""),NOT({wild(nm_)})),1,0)')}
        filled = 'OR(' + ','.join(f'{tr(c(k))}<>""' for k in DW_INPUT if k != 'name') + ')'
        f['tip'] = codechain([
            (f'AND({tr(nm_)}="",{filled})', '没填名称'), (f'{tr(nm_)}=""', ''),
            (wild(nm_), WILD_MSG), (spaced(nm_), SPACE_MSG),
            (f'{c("first")}=0', '名称重复（只认上面那个）'),
            (f'{ti}=0', '类型没选'), (f'{ti}<0', '类型只选 ' + '、'.join(DW_TYPES)),
            (f'NOT({numok(c("days"), c("ar0"), c("ap0"), c("o0"), c("m0"), c("iv0"))})', '账期、期初要填数字'),
            (f'{inv}<0', '要开票只填 是／否'),
            (f'AND({tr(c("mrate"))}<>"",{mr}="")', '管理费比例要填数字（35% 这样）'),
            (f'AND(OR(N({c("m0")})<>0,{tr(c("mrate"))}<>""),{ti}<>3)', '注意：管理费比例、期初未付管理费一般只有保险公司才填'),
            (f'AND(LEN(TRIM({c("kw")}&""))=1)', '注意：开票名称关键词至少两个字（一个字不算）'),
            (f'AND(N({c("ar0")})<>0,N({c("ap0")})<>0)', '注意：期初应收、应付都填了（会互相抵）')])
        put(ws, r, C, f, DW_HIDDEN, {'mrate_u': '0.0000', 'kw_u': GEN, 'full_u': GEN})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
    dv(ws, '是,否', f'{C["inv"]}{R0}:{C["inv"]}{DW1}')


# ===================================================================== 员工
def _yg(ws):
    C = YGc
    last = list_sheet(ws, YG_SPEC, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} · 员工（工资表、接车提成用）',
                      '一个人一行，名字别重复。系统里的名字：结算单「接车人」写的跟姓名不一样的（写简称「周」、「周/蒋」两个人分的）填这里。岗位从【基础资料】⑥ 选，'
                      '工资计入（营业成本／管理费用）、拿提成（是／否）默认跟岗位（淡绿，可以改）。提成比例空着＝【基础资料】的（5%）。月基本工资、生活补贴、社保是'
                      '工资表的默认值。期初欠薪：开账那天还欠他的工资。离职的填离职日期（不用删）。',
                      {'name': 10, 'alias': 13, 'post': 10, 'to': 10, 'ext': 8, 'rate': 10, 'base': 11, 'allow': 11, 'ssp': 11, 'ssc': 11,
                       'join': 16, 'leave': 16, 'w0': 12, 'phone': 13, 'note': 20, 'tip': 34}, 'B4', TAB_GRAY, note_h=44, hdr_h=58,
                      fmts={'rate': RATE, 'base': MONEY, 'allow': MONEY, 'ssp': MONEY, 'ssc': MONEY, 'join': DATE_CN, 'leave': DATE_CN,
                            'w0': MONEY, 'phone': TEXT})
    for r in range(R0, YG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        nm_ = c('name')
        pi = c('post_i')
        calc_cell(ws, r, C['to'], f'=IF({tr(nm_)}="","",IF({pi}>0,{chooser(WAGE_TO, f"INDEX(岗位计入码,{pi})")},"管理费用"))', GEN)
        calc_cell(ws, r, C['ext'], f'=IF({tr(nm_)}="","",IF(AND({pi}>0,N(INDEX(岗位提成,MAX(1,{pi})))=1),"是","否"))', GEN)
        calc_cell(ws, r, C['rate'], f'=IF({tr(nm_)}="","",IF({c("ext_i")}=1,提成比例,""))', RATE)
        to = code_of(c('to'), WAGE_TO)
        al = tr(c('alias'))
        al_dup = 'FALSE' if r == R0 else f'COUNTIF(${C["alias"]}${R0}:{C["alias"]}{r - 1},{esc(al)})>0'
        al_name = f'IFERROR(MATCH({esc(al)},${C["name"]}${R0}:${C["name"]}${YG1},0)<>{r - R0 + 1},FALSE)'
        f = {'first': f'=IF({_first_above(C["name"], r, R0)},1,0)',
             'post_i': f'=IF({tr(c("post"))}="",0,IFERROR(IF(INDEX(岗位有效,MATCH({esc(tr(c("post")))},岗位,0))=1,'
                       f'MATCH({esc(tr(c("post")))},岗位,0),-1),-1))',
             'to_i': f'=IF({to}=0,2,{to})',
             'ext_i': f'=IF({tr(c("ext"))}="是",1,0)',
             'rate_u': f'=IF({rate_of(c("rate"))}="",提成比例,{rate_of(c("rate"))})',
             'alias_u': f'=IF(OR({al}="",{al_dup},{al_name}),"",{al})',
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
            (f'AND({tr(c("rate"))}<>"",{rate_of(c("rate"))}="")', '提成比例要填数字（5% 这样）'),
            (f'AND({al}<>"",{al_dup})', '系统里的名字跟上面的人重复（只认上面那个）'),
            (f'AND({al}<>"",{al_name})', '系统里的名字跟别人的姓名一样（不算）'),
            (f'NOT({numok(c("base"), c("allow"), c("ssp"), c("ssc"), c("w0"))})', '工资、社保、欠薪要填数字'),
            (f'AND({tr(c("join"))}<>"",NOT(ISNUMBER({c("join")})))', '注意：入职日期不是日期'),
            (f'AND({tr(c("leave"))}<>"",NOT(ISNUMBER({c("leave")})))', '注意：离职日期不是日期'),
            (f'{tr(c("post"))}=""', '注意：没选岗位（工资算管理费用）')])
        put(ws, r, C, f, YG_HIDDEN, {'rate_u': '0.0000', 'alias_u': GEN})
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
