"""Build A096-1_录入本.xlsx (entry book) of the 宁夏鸿途 重卡充电站: 填写说明, 基础资料 (① 设置, ② 资金账户, ③ 收支类别), 往来单位
(this file), 资金台帐 (entry96b), 售电登记, 平台统计, 购电登记, 电价表 (entry96c), 资产登记, 合同台账, 期初余额 (entry96d). The report book
(-2) adds everything up for the month picked on its 首页.
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金台帐: the money still counts in the account, the row goes to
待查 until it is fixed). The entry book only has formulas that look at their own row and the small master lists (and the 资金台帐 running
balance, which looks up the account's previous row in a 300-row window), so typing a row stays quick."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase96 import *
from calc96 import check_name
from presets96 import *
import guide96
import entry96b
import entry96c
import entry96d


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _gd(s[GD])
    _jc(s[JC])
    _dw(s[DW])
    entry96b.build_zj(s[ZJ])
    entry96c.build_sd(s[SD])
    entry96c.build_pt(s[PT])
    entry96c.build_gj(s[GJ])
    entry96c.build_dj(s[DJ])
    entry96d.build_zc(s[ZC])
    entry96d.build_ht(s[HT])
    entry96d.build_qc(s[QC])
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
    names.update({
        '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '账户类型码': rng(JC, JCh['acctype'], ACC0, ACC1), '账户第一个': rng(JC, JCh['accfirst'], ACC0, ACC1),
        '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, JCh['cattype'], CAT0, CAT1),
        '类别项目码': rng(JC, JCh['catgs'], CAT0, CAT1), '类别分组码': rng(JC, JCh['catcg'], CAT0, CAT1),
        '类别第一个': rng(JC, JCh['catfirst'], CAT0, CAT1), '类别末级': rng(JC, JCh['catlf'], CAT0, CAT1),
        '单位': dw_('name'), '单位有效': dw_('ok'), '单位类型码': dw_('type_i'), '单位账期': dw_('days_u'),
        '资产键': zc_('key'), '资产有效': zc_('ok'), '资产编码': zc_('no'),
        '合同键': ht_('key'),
    })

    def dyn(sh, c, r0, r1, how='"?*"'):
        cnt = f'COUNTIF({q(sh)}${c}${r0}:${c}${r1},{how})' if how != 'A' else f'COUNTA({q(sh)}${c}${r0}:${c}${r1})'
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_单位': dyn(DW, DWc['name'], R0, DW1), 'L_资产': dyn(ZC, ZCc['no'], R0, ZC1, 'A')})
    for k, v in names.items():
        check_name(k)
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    _date_widths(wb)
    return wb


def _date_widths(wb):
    """a yyyy年m月d日 date (2025年12月20日) needs a column 16 wide: widen every visible column that shows one"""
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


# ===================================================================== 填写说明
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 宁夏鸿途充电站 · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide96.ENTRY_GUIDE:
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


def _gs_chain(gtxt):
    chain = '0'
    for code_, name_ in reversed(list(GS_NAMES.items())):
        alts = [name_] + GS_ALIAS.get(code_, [])
        cond = 'OR(' + ','.join(f'{tr(gtxt)}="{x}"' for x in alts) + ')'
        chain = f'IF({cond},{code_},{chain})'
    return chain


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 宁夏鸿途充电站 · 基础资料（录入本）', 'P')
    note(ws, '淡黄格手填、灰格自动、淡绿格是默认值（可以改）。① 先填开账日期（从这一天开始用这套账，最好是月初 1 号）和账套名称；税率、桩数和功率按实际改。'
             '② 资金账户：公户、备用金（现金）、承兑汇票、微信、老板个人卡都在这里，期初余额填开账那天的。③ 收支类别的「类型」决定资金台帐怎么记：收款、付款冲往来单位'
             '（车队预存、欠供应商的），费用、收入按「利润表项目」进利润表，往来款＝押金、代垫、借支，借款＝股东或别人借给公司的，股东投入＝实收资本，内部转账＝账户之间'
             '（取现、存现）。「度电成本分组」是度电成本表里固定成本的分组（人工、运维维修、水电暖、租金、平台软件、其他）。',
         'P', height=86)
    ws.freeze_panes = 'A5'
    need = {}

    def want(row, h):
        need[row] = max(need.get(row, 0), h)
    widths(ws, {'A': 46, 'B': 22, 'C': 2, 'D': 16, 'E': 10, 'F': 15, 'G': 26, 'H': 16, 'I': 30, 'J': 2, 'K': 18, 'L': 10, 'M': 18,
                'N': 12, 'O': 34, 'P': 30, 'Q': 2})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    rates = ('tax_e', 'tax_s', 'tax_p', 'salv', 'loss')
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k == 'open' else RATE if k in rates else None)
        want(row, 32)
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    b = lambda k: f'$B${SET[k]}'
    dates = [f'_xlfn.MAXIFS({zj_("date_u")},{zj_("mi")},">0")', f'_xlfn.MAXIFS({sd_("du")},{sd_("mi")},">0")',
             f'_xlfn.MAXIFS({gj_("du")},{gj_("mi")},">0")', f'_xlfn.MAXIFS({zc_("bdu")},{zc_("bi")},">0",{zc_("ok")},1)',
             f'_xlfn.MAXIFS({zc_("disp")},{zc_("gk")},">0")']
    rate = lambda k, d: f'IF({rate_of(b(k))}="",{d},{rate_of(b(k))})'
    num = lambda k: f'IF(ISNUMBER({b(k)}),{b(k)},0)'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
               ('电费税率', '=' + rate('tax_e', 0.13), '0.0000'),
               ('服务费税率', '=' + rate('tax_s', 0.06), '0.0000'),
               ('购电税率', '=' + rate('tax_p', 0.13), '0.0000'),
               ('固资残值率', '=' + rate('salv', 0.05), '0.0000'),
               ('最后记录日', f'=MAX(${HC}$5,{",".join(dates)})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(f"${HC}$10", f"${HC}$5")}))', INT),
               ('默认账期', f'=IF(ISNUMBER({b("days")}),MAX(0,INT({b("days")})),30)', INT),
               ('总功率', f'={num("nf")}*{num("pf")}+{num("ns")}*{num("ps")}', INT),
               ('电损提醒', '=' + rate('loss', 0.08), '0.0000')]
    assert [h[0] for h in helpers] == HC_ITEMS
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'AND(ISNUMBER({b("open")}),DAY(N({b("open")}))<>1)', '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
            ('OR(' + ','.join(f'AND({tr(b(k))}<>"",{rate_of(b(k))}="")' for k in rates) + ')', '税率、残值率、电损率要填数字（13% 这样）'),
            (f'NOT({numok(b("days"), b("nf"), b("pf"), b("ns"), b("ps"), b("kva"))})', '账期、桩数、功率、容量要填数字')]
    last_set = max(SET.values())
    c = auto(ws, last_set + 1, 'A', codechain(tips), None)
    c.font = F_WARN
    cf_bad(ws, f'A{last_set + 1}', f'LEN($A${last_set + 1})>0')
    # ② 资金账户
    section(ws, 3, '② 资金账户（最多 20 个：公户、备用金、承兑汇票、微信、老板个人卡…）', 'D')
    heads(ws, 4, 'D', ['账户名称★', '类型', '期初余额\n（开账那天）', '备注', '当前余额\n（记到最后）', '提示'], height=36)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 3
        for k, v in zip(('name', 'type', 'note'), p):
            cc = inp(ws, i, ACCc[k], v or None)
            if k == 'note':
                cc.alignment = A_WRAP
        inp(ws, i, ACCc['open'], None, MONEY)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        tyc, opc = f'{ACCc["type"]}{i}', f'{ACCc["open"]}{i}'
        helper(ws, i, JCh['acctype'], f'=IF({tr(a)}="",0,MAX(1,{code_of(tyc, ACC_TYPES)}))', INT)
        helper(ws, i, JCh['accfirst'], f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},0)={j},1,0))', INT)
        auto(ws, i, ACCc['bal'], (f'=IF({tr(a)}="","",ROUND(N({opc})+SUMIFS({zj_("net")},{zj_("acc_i")},{j})'
                                   f'-SUMIFS({zj_("net")},{zj_("peer_i")},{j},{zj_("eff")},{CT["内部转账"]}),2))'), MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'AND({tr(a)}="",OR({tr(tyc)}<>"",{tr(opc)}<>""))', '没填账户名称'),
            (f'AND({tr(a)}<>"",{f"{JCh["accfirst"]}{i}"}=0)', '账户名称重复（只认第一个）'),
            (f'AND({tr(tyc)}<>"",{code_of(tyc, ACC_TYPES)}=0)', '类型只选 ' + '、'.join(ACC_TYPES)),
            (f'AND({tr(opc)}<>"",NOT(ISNUMBER({opc})))', '期初余额要填数字'),
            (f'AND({tr(a)}<>"",{tr(tyc)}="")', '注意：类型没选（按「公户」算）'),
        ]), None)
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    # ③ 收支类别
    section(ws, 3, '③ 收支类别（最多 100 个；类型决定怎么记）', 'K')
    heads(ws, 4, 'K', ['类别名称★', '类型★', '利润表项目\n（费用、收入要选）', '度电成本\n分组（费用）', '说明', '提示'], height=36)
    for i in range(CAT0, CAT1 + 1):
        p = CATEGORIES[i - CAT0] if i - CAT0 < len(CATEGORIES) else (None,) * 5
        for k, v in zip(('name', 'type', 'gs', 'cg', 'note'), p):
            cc = inp(ws, i, CATc[k], v or None)
            if k == 'note':
                cc.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        j = i - CAT0 + 1
        ty, gs, cg = f'{CATc["type"]}{i}', f'{CATc["gs"]}{i}', f'{CATc["cg"]}{i}'
        tyi, gsi = f'{JCh["cattype"]}{i}', f'{JCh["catgs"]}{i}'
        helper(ws, i, JCh['cattype'], f'=IF({tr(a)}="",0,{code_of(ty, CAT_TYPES)})', INT)
        helper(ws, i, JCh['catgs'], f'=IF({tr(a)}="",0,{_gs_chain(gs)})', INT)
        helper(ws, i, JCh['catcg'], f'=IF({tyi}<>{CT["费用"]},0,IF({tr(cg)}="",{N_CG},MAX(1,{code_of(cg, CG_NAMES)})))', INT)
        helper(ws, i, JCh['catfirst'], f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},0)={j},1,0))', INT)
        exp_ok = 'OR(' + ','.join(f'{gsi}={g}' for g in GS_EXP) + ')'
        inc_ok = 'OR(' + ','.join(f'{gsi}={g}' for g in GS_INC) + ')'
        helper(ws, i, JCh['catlf'], (f'=IF(AND({f"{JCh["catfirst"]}{i}"}=1,{tyi}={CT["费用"]},{exp_ok}),{gsi},'
                                     f'IF(AND({f"{JCh["catfirst"]}{i}"}=1,{tyi}={CT["收入"]},{inc_ok}),{gsi},0))'), INT)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'AND({tr(a)}="",OR({tr(ty)}<>"",{tr(gs)}<>""))', '没填类别名称'),
            (f'AND({tr(a)}<>"",{f"{JCh["catfirst"]}{i}"}=0)', '类别名称重复（只认第一个）'),
            (f'AND({tr(a)}<>"",{tyi}=0)', '类型只选 ' + '、'.join(CAT_TYPES)),
            (f'AND({tyi}={CT["费用"]},NOT({exp_ok}))', '费用要选利润表项目：' + '、'.join(GS_NAMES[g] for g in GS_EXP)),
            (f'AND({tyi}={CT["收入"]},NOT({inc_ok}))', '收入要选利润表项目：其他业务收入、其他收益（补贴）、营业外收入、财务费用（利息收入）'),
            (f'AND({tr(cg)}<>"",{code_of(cg, CG_NAMES)}=0)', '度电成本分组只选 ' + '、'.join(CG_NAMES)),
            (f'AND({tyi}<>{CT["费用"]},{tyi}<>{CT["收入"]},{tr(gs)}<>"")', '注意：只有费用、收入才用利润表项目（不算）'),
        ]), None)
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(GS_LIST), f'{CATc["gs"]}{CAT0}:{CATc["gs"]}{CAT1}')
    dv(ws, ','.join(CG_NAMES), f'{CATc["cg"]}{CAT0}:{CATc["cg"]}{CAT1}')
    for k in JCh.values():
        ws.column_dimensions[k].hidden = True
    ws.column_dimensions[HC].hidden = True
    ws.column_dimensions[HC].width = 14
    for row, h in need.items():
        ws.row_dimensions[row].height = h
    ws.print_area = f'A1:P{CAT1}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} 宁夏鸿途充电站 · 往来单位（车队客户、供电局、设备商、施工方、股东、员工…）',
                      '一个单位一行，名称要跟资金台帐、售电登记、购电登记、资产登记、合同台账填的一样。类型决定资产负债表放哪：车队客户、散客渠道（拉卡拉）、其他客户的余额'
                      '正数＝应收、负数＝预收（车队预存）；供电局、设备商、施工方、其他供应商正数＝预付、负数＝应付；股东、员工、其他正数＝其他应收、负数＝其他应付。'
                      '股东填持股比例（股东投入表用）。期初只有开账以前就有往来的才填（开账那天的余额）。',
                      {'name': 30, 'type': 11, 'share': 10, 'days': 9, 'ar0': 14, 'ap0': 14, 'o0': 14, 'l0': 13, 'contact': 10, 'phone': 13,
                       'note': 24, 'tip': 34}, 'B4', TAB_GRAY, note_h=58, hdr_h=86,
                      fmts={'share': RATE, 'ar0': MONEY, 'ap0': MONEY, 'o0': MONEY, 'l0': MONEY, 'phone': TEXT})
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        content = f'OR({tr(a)}<>"",{tr(c("type"))}<>"",{tr(c("ar0"))}<>"",{tr(c("ap0"))}<>"",{tr(c("o0"))}<>"")'
        okc = (f'AND({tr(a)}<>"",{c("first")}=1,{c("type_i")}>0,NOT({wild(a)}),'
               f'{numok(c("days"), c("ar0"), c("ap0"), c("o0"), c("l0"))},OR({tr(c("share"))}="",{rate_of(c("share"))}<>""))')
        f = {
            'type_i': f'=IF({tr(c("type"))}="",0,{code_of(c("type"), DW_TYPES)})',
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${DW1},0)={j},1,0))',
            'ok': f'=IF({okc},1,0)',
            'days_u': f'=IF(ISNUMBER({c("days")}),MAX(0,INT({c("days")})),默认账期)',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{c("ok")}',
        }
        f['tip'] = codechain([
            (wild(a), WILD_MSG),
            (f'{tr(a)}=""', '没填名称'),
            (f'{c("first")}=0', '名称重复（只认第一个）'),
            (f'{tr(c("type"))}=""', '类型没选'),
            (f'{c("type_i")}=0', '类型只选 ' + '、'.join(DW_TYPES)),
            (f'NOT({numok(c("days"), c("ar0"), c("ap0"), c("o0"), c("l0"))})', '账期、期初要填数字'),
            (f'AND({tr(c("share"))}<>"",{rate_of(c("share"))}="")', '持股比例要填数字（51% 这样）'),
            (f'AND({tr(c("share"))}<>"",{c("type_i")}<>{DT["股东"]})', '注意：持股比例只有股东才用（不算）'),
            (f'AND(N({c("ar0")})<>0,N({c("ap0")})<>0)', '注意：期初应收、应付都填了（按差额算）'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, DW_HIDDEN)
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
