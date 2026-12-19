"""Build A114-2_录入本.xlsx (entry book): 填写说明, 基础资料 (① 设置, ② 资金账户, ③ 收支类别), 站点信息 (100 stations), 往来单位
(this file), 资金台帐 (entry114b), 电费账单, 其他售电 (entry114c), 资产登记, 期初余额 (entry114d). The report book (-3) adds everything
up for the month picked on its 首页; the order book (-1) holds the platform's monthly lists.
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金台帐: the money still counts in the account, the row goes to
待查 until it is fixed). The entry book only has formulas that look at their own row and the small master lists (and the 资金台帐 running
balance, which looks up the account's previous row in a 300-row window), so typing a row stays quick."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase114 import *
from calc114 import check_name
from presets114 import *
import guide114
import entry114b
import entry114c
import entry114d
import entry114e


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    USED.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _gd(s[GD])
    for sh, fn in ((JC, _jc), (ZD, _zd), (DW, _dw), (ZJ, entry114b.build_zj), (GJ, entry114c.build_gj), (SD, entry114c.build_sd),
                   (YW, entry114e.build_yw), (ZC, entry114d.build_zc), (QC, entry114d.build_qc)):
        CUR[0] = sh
        fn(s[sh])
    CUR[0] = None
    fit_tips(wb, {(JC, 'acc'): [ACCc['tip']], (JC, 'cat'): [CATc['tip']], ZD: [ZDc['tip']], DW: [DWc['tip']], ZJ: [ZJc['tip']], GJ: [GJc['tip']],
                  SD: [SDc['tip']], YW: [YWc['tip']], ZC: [ZCc['tip']], QC: [QCc['tip']]})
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
        '类别项目码': rng(JC, JCh['catgs'], CAT0, CAT1),
        '类别第一个': rng(JC, JCh['catfirst'], CAT0, CAT1), '类别末级': rng(JC, JCh['catlf'], CAT0, CAT1),
        '单位': dw_('name'), '单位有效': dw_('ok'), '单位类型码': dw_('type_i'), '单位账期': dw_('days_u'),
        '单位房东站点数': dw_('nst'), '单位房东第一站': dw_('st1'),
        '站点': zd_('name'), '站点有效': zd_('ok'), '站点房东序': zd_('own_ok'), '站点电费单位序': zd_('pay_i'),
        '站点合并账单名': zd_('group'), '站点合并组首': zd_('grpf'),
        '资产键': zc_('key'), '资产有效': zc_('ok'), '资产编码': zc_('no'), '资产站点序': zc_('st_i'), '资产原值': zc_('cost'),
        '资金场地费站点': zj_('lk'), '资金净额': zj_('net'),
        '付电费组': zj_('eg'), '付电费金额': zj_('ep'), '付电费指定月': zj_('pm'),
        '账单电费组': gj_('gp'), '账单金额两位': gj_('amt2'), '账单月份': gj_('mu'),
    })

    def dyn(sh, c, r0, r1, how='"?*"'):
        cnt = f'COUNTIF({q(sh)}${c}${r0}:${c}${r1},{how})' if how != 'A' else f'COUNTA({q(sh)}${c}${r0}:${c}${r1})'
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_单位': dyn(DW, DWc['name'], R0, DW1), 'L_资产': dyn(ZC, ZCc['no'], R0, ZC1, 'A'),
                  'L_站点': dyn(ZD, ZDc['name'], R0, ZD1)})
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
    title(ws, f'{CO} 充电站 · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    secs = list(guide114.ENTRY_GUIDE)
    secs[-1] = (secs[-1][0], list(secs[-1][1]) + list(guide114.CONFIRM_EXTRA))
    for head_, body in secs:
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
    title(ws, f'{CO} 充电站 · 基础资料（录入本）', 'O')
    note(ws, '淡黄格手填、灰格自动。① 先填开账日期（从这一天开始用这套账，最好是月初 1 号）和账套名称；平台收入记到的往来单位（默认「平台待结算款」，'
             '平台结算到公户冲它）、场地分成默认按什么算、公共费用要不要分到站点按实际改。② 资金账户：工商银行、赣州银行、现金、微信、老板个人卡都在这里，'
             '期初余额填开账那天的。③ 收支类别的「类型」决定资金台帐怎么记：收款、付款冲往来单位（平台待结算、欠电费、欠房东、欠供应商），费用、收入按'
             '「利润表项目」进利润表，往来款＝备用金、押金、借支，借款＝股东或别人借给公司的，股东投入＝实收资本，内部转账＝账户之间。'
             '① 下面的分时电价比例、各时段每天几小时只用在报表本的分时电量分析、单站趋势（平台没有按时段的金额和时长，用这几个数估算）。',
         'O', height=100)
    ws.freeze_panes = 'A5'
    need = {}

    def want(row, h):
        need[row] = max(need.get(row, 0), h)
    widths(ws, {'A': 46, 'B': 24, 'C': 2, 'D': 16, 'E': 10, 'F': 15, 'G': 26, 'H': 16, 'I': 30, 'J': 2, 'K': 18, 'L': 10, 'M': 20,
                'N': 40, 'O': 30, 'P': 2})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    rates = ('salv', 'loss')
    ratios = ('r1', 'r2', 'r4', 'r5')
    hours = ('h1', 'h2', 'h3', 'h4')
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k == 'open' else RATE if k in rates else '0.00' if k in ratios else
            '0.0' if k in hours else None)
        want(row, 32 if k not in ratios + hours or len(SET_LABELS[k]) > 23 else 18)
    ws[f'B{SET["open"]}'] = _datetime.date(2025, 6, 1)
    b = lambda k: f'$B${SET[k]}'
    dates = [f'_xlfn.MAXIFS({zj_("date_u")},{zj_("mi")},">0")', f'_xlfn.MAXIFS({gj_("du")},{gj_("mi")},">0")',
             f'_xlfn.MAXIFS({sd_("mu")},{sd_("mi")},">0")', f'_xlfn.MAXIFS({zc_("bdu")},{zc_("bi")},">0",{zc_("ok")},1)',
             f'_xlfn.MAXIFS({zc_("disp")},{zc_("gk")},">0")']
    rate = lambda k, d: f'IF({rate_of(b(k))}="",{d},{rate_of(b(k))})'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2025,6,1))', DATE),
               ('固资残值率', '=' + rate('salv', 0.05), '0.0000'),
               ('最后记录日', f'=MAX(${HC}$5,{",".join(dates)})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(f"${HC}$7", f"${HC}$5")}))', INT),
               ('默认账期', f'=IF(ISNUMBER({b("days")}),MAX(0,INT({b("days")})),30)', INT),
               ('平台单位序', '=' + idx(b('plat'), '单位'), INT),
               ('分成基数码', f'=IF({tr(b("sbase"))}="",1,MAX(1,{code_of(b("sbase"), SHARE_BASES)}))', INT),
               ('分摊方式码', f'=IF({tr(b("alloc"))}="",1,MAX(1,{code_of(b("alloc"), ALLOC_WAYS)}))', INT),
               ('电损提醒', '=' + rate('loss', 0.08), '0.0000')]
    helpers += [(f'{t}价比', f'=IF(ISNUMBER({b(k)}),MAX(0,{b(k)}),1)', '0.0000') for t, k in (('尖', 'r1'), ('峰', 'r2'), ('谷', 'r4'), ('深谷', 'r5'))]
    helpers += [(f'{t}时数', f'=IF(ISNUMBER({b(k)}),MAX(0,MIN(24,{b(k)})),0)', '0.00') for t, k in (('尖', 'h1'), ('峰', 'h2'), ('平', 'h3'), ('谷', 'h4'))]
    assert [h[0] for h in helpers] == HC_ITEMS
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'AND(ISNUMBER({b("open")}),DAY(N({b("open")}))<>1)', '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
            ('OR(' + ','.join(f'AND({tr(b(k))}<>"",{rate_of(b(k))}="")' for k in rates) + ')', '残值率、电损率要填数字（5% 这样）'),
            (f'NOT({numok(b("days"))})', '账期要填数字'),
            (f'{tr(b("plat"))}=""', '平台收入记到的往来单位没填（平台的收入记不进往来）'),
            (f'{idx(b("plat"), "单位")}=0', '平台收入的往来单位不在【往来单位】表（先加一行，类型选平台结算）'),
            (f'AND({tr(b("sbase"))}<>"",{code_of(b("sbase"), SHARE_BASES)}=0)', '分成默认只选 ' + '、'.join(SHARE_BASES)),
            (f'AND({tr(b("alloc"))}<>"",{code_of(b("alloc"), ALLOC_WAYS)}=0)', '公共费用分摊只选 ' + '、'.join(ALLOC_WAYS)),
            ('OR(' + ','.join(f'AND({tr(b(k))}<>"",OR(NOT(ISNUMBER({b(k)})),N({b(k)})<0))' for k in ratios) + ')', '分时电价比例要填 0 以上的数字（平段＝1）'),
            ('OR(' + ','.join(f'AND({tr(b(k))}<>"",OR(NOT(ISNUMBER({b(k)})),N({b(k)})<0,N({b(k)})>24))' for k in hours) + ')',
             '各时段每天几小时要填 0～24 的数字'),
            (f'AND(OR({",".join(f"ISNUMBER({b(k)})" for k in hours)}),ABS({"+".join(f"N({b(k)})" for k in hours)}-24)>0.001)',
             '注意：尖峰平谷每天的小时数加起来不是 24')]
    last_set = max(SET.values())
    c = auto(ws, last_set + 1, 'A', codechain(tips), None)
    c.font = F_WARN
    cf_bad(ws, f'A{last_set + 1}', f'AND(LEN($A${last_set + 1})>0,LEFT($A${last_set + 1},2)<>"注意")')
    cf_remind(ws, f'A{last_set + 1}', f'LEFT($A${last_set + 1},2)="注意"')
    dv(ws, ','.join(SHARE_BASES), f'B{SET["sbase"]}')
    dv(ws, ','.join(ALLOC_WAYS), f'B{SET["alloc"]}')
    dv(ws, '=L_单位', f'B{SET["plat"]}', warn=True)
    # ② 资金账户
    section(ws, 3, '② 资金账户（最多 20 个：工商银行、赣州银行、现金、微信、老板个人卡…）', 'D')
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
        CUR[0] = (JC, 'acc')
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
    heads(ws, 4, 'K', ['类别名称★', '类型★', '利润表项目\n（费用、收入要选）', '说明', '提示'], height=36)
    for i in range(CAT0, CAT1 + 1):
        p = CATEGORIES[i - CAT0] if i - CAT0 < len(CATEGORIES) else (None,) * 4
        for k, v in zip(('name', 'type', 'gs', 'note'), p):
            cc = inp(ws, i, CATc[k], v or None)
            if k == 'note':
                cc.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        j = i - CAT0 + 1
        ty, gs = f'{CATc["type"]}{i}', f'{CATc["gs"]}{i}'
        tyi, gsi = f'{JCh["cattype"]}{i}', f'{JCh["catgs"]}{i}'
        helper(ws, i, JCh['cattype'], f'=IF({tr(a)}="",0,{code_of(ty, CAT_TYPES)})', INT)
        helper(ws, i, JCh['catgs'], f'=IF({tr(a)}="",0,{_gs_chain(gs)})', INT)
        helper(ws, i, JCh['catfirst'], f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},0)={j},1,0))', INT)
        exp_ok = 'OR(' + ','.join(f'{gsi}={g}' for g in GS_EXP) + ')'
        inc_ok = 'OR(' + ','.join(f'{gsi}={g}' for g in GS_INC) + ')'
        helper(ws, i, JCh['catlf'], (f'=IF(AND({f"{JCh["catfirst"]}{i}"}=1,{tyi}={CT["费用"]},{exp_ok}),{gsi},'
                                     f'IF(AND({f"{JCh["catfirst"]}{i}"}=1,{tyi}={CT["收入"]},{inc_ok}),{gsi},0))'), INT)
        CUR[0] = (JC, 'cat')
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'AND({tr(a)}="",OR({tr(ty)}<>"",{tr(gs)}<>""))', '没填类别名称'),
            (f'AND({tr(a)}<>"",{f"{JCh["catfirst"]}{i}"}=0)', '类别名称重复（只认第一个）'),
            (f'AND({tr(a)}<>"",{tyi}=0)', '类型只选下拉里的（收款、付款、费用、收入、往来款、借款…）'),
            (f'AND({tyi}={CT["费用"]},NOT({exp_ok}))', '费用要选利润表项目：' + '、'.join(GS_NAMES[g] for g in GS_EXP)),
            (f'AND({tyi}={CT["收入"]},NOT({inc_ok}))', '收入要选利润表项目：其他业务收入、其他收益（补贴）、营业外收入、财务费用（利息收入）'),
            (f'AND({tyi}<>{CT["费用"]},{tyi}<>{CT["收入"]},{tr(gs)}<>"")', '注意：只有费用、收入才用利润表项目（不算）'),
        ]), None)
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(GS_LIST), f'{CATc["gs"]}{CAT0}:{CATc["gs"]}{CAT1}')
    for k in JCh.values():
        ws.column_dimensions[k].hidden = True
    ws.column_dimensions[HC].hidden = True
    ws.column_dimensions[HC].width = 14
    for row, h in need.items():
        ws.row_dimensions[row].height = h
    ws.print_area = f'A1:O{CAT1}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 站点信息
def term_years(x):
    """租期 typed as 10 / "10年" / "10 年" → 10 (0 when blank or not a number)"""
    t = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({tr(x)},"年",""),"期","")," ","")'
    return f'IF(ISNUMBER({x}),MAX(0,{x}),IFERROR(MAX(0,VALUE({t})),0))'


def _zd(ws):
    C = ZDc
    fm = {'mon': MONTH_CN, 'done': DATE_CN, 'rent': MONEY, 'rate': RATE, 'stop': DATE_CN, 'pile': TEXT, 'meter': TEXT, 'piles': GEN,
          'kw': GEN}
    last = list_sheet(ws, ZD_SPEC, C, ZD_INPUT + ZD_CALC, ZD_HIDDEN, ZD1, f'{CO} 充电站 · 站点信息（预留 {N_ST} 个站点，序号固定）',
                      f'一个站点一行，序号是固定的（报表本站点利润表按序号取数），新站点接着往下填，不要插行、不要删行（不用的站点清空就好）。站点名称要跟订单本'
                      f'【平台基础资料】② 站点对照、资金台帐、电费账单、资产登记填的一样。合作方式：租金＝年租金÷12 从起租日期（淡绿＝竣工日期）那个月起每月计提，'
                      f'提到租期满或停用；分成＝每个月按分成比例×服务费（或充电总收入，淡绿＝基础资料的）计提；都记欠房东（房东要在【往来单位】有），付钱在资金台帐记'
                      f'「付场地租金」「付场地分成」选房东。物业代收电费、没有场地费的合作方式空着。投资成本＝【资产登记】这个站点的原值加起来；已付租金＝资金台帐付房东的钱'
                      f'（填了这个站点的）。几个站点共用一张电费账单的，「合并电费账单名」填一样的名字，电费账单的站点填这个名字，按那个月平台电量分。'
                      f'桩数、总功率算利用率用。',
                      {'no': 6, 'pile': 32, 'name': 26, 'meter': 16, 'mon': 12, 'cap': 10, 'dev': 10, 'inv': 13, 'done': 16, 'mode': 11,
                       'rent': 11, 'rate': 9, 'cycle': 9, 'sales': 9, 'addr': 40, 'term': 7, 'owner': 26, 'paid': 12, 'kind': 9, 'piles': 7,
                       'kw': 9, 'start': 16, 'sbase': 11, 'payee': 32, 'group': 34, 'stop': 16, 'note': 24, 'tip': 40},
                      'D4', TAB_GRAY, note_h=100, hdr_h=72, fmts=fm)
    for r in range(R0, ZD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        content = (f'OR({tr(a)}<>"",{tr(c("mode"))}<>"",{tr(c("rent"))}<>"",{tr(c("owner"))}<>"",{tr(c("done"))}<>"",'
                   f'{tr(c("group"))}<>"")')
        auto(ws, r, C['no'], j, INT)
        calc_cell(ws, r, C['start'], f'=IF(NOT({content}),"",IF(ISNUMBER({c("done")}),INT({c("done")}),""))', DATE_CN)
        calc_cell(ws, r, C['sbase'], f'=IF({c("mode_i")}<>2,"",INDEX({{"{SHARE_BASES[0]}","{SHARE_BASES[1]}"}},分成基数码))', GEN)
        mi_, ok = c('mode_i'), c('ok')
        okc = (f'AND({tr(a)}<>"",{c("first")}=1,NOT({wild(a)}),OR({tr(c("mode"))}="",{mi_}>0),'
               f'{numok(c("rent"), c("piles"), c("kw"))},OR({tr(c("rate"))}="",{rate_of(c("rate"))}<>""),'
               f'OR({tr(c("owner"))}="",{pv(c("own_i"))}),OR({tr(c("payee"))}="",{pv(c("pay_i"))}),'
               f'OR({tr(c("done"))}="",ISNUMBER({c("done")})),OR({tr(c("start"))}="",ISNUMBER({c("start")})),'
               f'OR({tr(c("stop"))}="",ISNUMBER({c("stop")})),OR({tr(c("mon"))}="",ISNUMBER({c("mon")})),'
               f'OR({tr(c("term"))}="",{c("term_n")}>0),OR({tr(c("sbase"))}="",{code_of(c("sbase"), SHARE_BASES)}>0),'
               f'OR({tr(c("kind"))}="",{code_of(c("kind"), ST_KINDS)}>0))')
        su = c('start_u')
        f = {
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${ZD1},0)={j},1,0))',
            'mode_i': f'=IF({tr(c("mode"))}="",0,{code_of(c("mode"), MODES)})',
            'ok': f'=IF({okc},1,0)',
            'base_i': f'=IF({tr(c("sbase"))}="",分成基数码,MAX(1,{code_of(c("sbase"), SHARE_BASES)}))',
            'rate_u': f'=IF(AND({ok}=1,{mi_}=2,{rate_of(c("rate"))}<>""),{rate_of(c("rate"))},0)',
            'own_i': '=' + idx(c('owner'), '单位'),
            'own_ok': f'=IF({ok}=1,{c("own_i")},0)',
            'pay_i': '=' + idx(c('payee'), '单位'),
            'done_u': '=' + dval(c('done')),
            'start_u': '=' + dval(c('start')),
            'term_n': '=' + term_years(c('term')),
            's_mi': f'=IF(AND({ok}=1,{su}>0),MAX(1,{mon(su)}),0)',
            'e_mi': (f'=IF({ok}=0,0,MIN(IF(AND({su}>0,{c("term_n")}>0),{mon(su)}+ROUND({c("term_n")}*12,0)-1,{FAR}),'
                     f'IF(ISNUMBER({c("stop")}),{mon(c("stop"))},{FAR})))'),
            'mrent': f'=IF(AND({ok}=1,{mi_}=1,ISNUMBER({c("rent")}),{c("s_mi")}>0),{c("rent")}/12,0)',
            'grpf': (f'=IF(OR({ok}=0,{tr(c("group"))}=""),0,IFERROR(MATCH({esc(tr(c("group")))},${C["group"]}${R0}:${C["group"]}${ZD1},0),0))'),
            'kw_u': f'=IF(ISNUMBER({c("kw")}),{c("kw")},0)',
            'kind_i': f'=IF({tr(c("kind"))}="",1,MAX(1,{code_of(c("kind"), ST_KINDS)}))',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{c("ok")}',
            'inv': f'=IF({tr(a)}="","",SUMIFS(资产原值,资产站点序,{j},资产有效,1))',
            'paid': f'=IF({tr(a)}="","",-SUMIF(资金场地费站点,{j},资金净额))',
        }
        f['tip'] = codechain([
            (wild(a), WILD_MSG),
            (f'{tr(a)}=""', '没填站点名称'),
            (f'{c("first")}=0', '站点名称重复（只认第一个）'),
            (f'AND({tr(c("mode"))}<>"",{mi_}=0)', '合作方式只选 租金、分成（物业代收、没有场地费的空着）'),
            (f'NOT({numok(c("rent"), c("piles"), c("kw"))})', '租金、桩数、总功率要填数字'),
            (f'AND({tr(c("rate"))}<>"",{rate_of(c("rate"))}="")', '分成比例要填数字（30% 这样）'),
            (f'AND({tr(c("owner"))}<>"",{c("own_i")}=0)', '房东不在【往来单位】表（先在往来单位加一行，类型选房东）'),
            (f'AND({tr(c("owner"))}<>"",NOT({pv(c("own_i"))}))', '【往来单位】表这个房东那一行有问题'),
            (f'AND({tr(c("payee"))}<>"",{c("pay_i")}=0)', '电费付给的单位不在【往来单位】表'),
            (f'AND({tr(c("payee"))}<>"",NOT({pv(c("pay_i"))}))', '【往来单位】表电费付给的单位那一行有问题'),
            (f'AND({tr(c("done"))}<>"",NOT(ISNUMBER({c("done")})))', '竣工日期要填日期（2026-10-30 这样）'),
            (f'AND({tr(c("start"))}<>"",NOT(ISNUMBER({c("start")})))', '起租日期要填日期'),
            (f'AND({tr(c("stop"))}<>"",NOT(ISNUMBER({c("stop")})))', '停用日期要填日期'),
            (f'AND({tr(c("mon"))}<>"",NOT(ISNUMBER({c("mon")})))', '出表月份要填日期（那个月哪天都可以）'),
            (f'AND({tr(c("term"))}<>"",{c("term_n")}=0)', '租期要填年数（10 或 10年）'),
            (f'AND({tr(c("sbase"))}<>"",{code_of(c("sbase"), SHARE_BASES)}=0)', '分成按只选 ' + '、'.join(SHARE_BASES)),
            (f'AND({tr(c("kind"))}<>"",{code_of(c("kind"), ST_KINDS)}=0)', '站点类型只选 ' + '、'.join(ST_KINDS)),
            (f'AND({tr(c("group"))}<>"",ISNUMBER(MATCH({esc(tr(c("group")))},${C["name"]}${R0}:${C["name"]}${ZD1},0)))',
             '合并电费账单名不能跟站点名称一样'),
            (f'AND({mi_}=1,NOT(ISNUMBER({c("rent")})))', '注意：合作方式是租金，没填年租金（不计提）'),
            (f'AND({mi_}=2,{rate_of(c("rate"))}="")', '注意：合作方式是分成，没填分成比例（不计提）'),
            (f'AND({mi_}>0,{tr(c("owner"))}="")', '注意：没填房东（场地费记不进往来）'),
            (f'AND({mi_}=1,ISNUMBER({c("rent")}),{su}=0)', '注意：没有起租日期（竣工日期也空着），租金先不计提'),
            (f'AND({tr(c("rent"))}<>"",{mi_}<>1)', '注意：填了租金，合作方式不是租金（不算）'),
            (f'AND({tr(c("rate"))}<>"",{mi_}<>2)', '注意：填了分成比例，合作方式不是分成（不算）'),
            (f'AND(ISNUMBER({c("stop")}),{su}>0,INT(N({c("stop")}))<{su})', '注意：停用日期早于起租日期'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, ZD_HIDDEN, {'rate_u': '0.0000', 'done_u': DATE, 'start_u': DATE, 'mrent': MONEY, 'inv': MONEY, 'paid': MONEY,
                                     'term_n': GEN, 'kw_u': GEN})
    finish(ws, C, ZD_HIDDEN, C['tip'], ZD1, last)
    print_to_last(ws, [C['name']], C['cnt'], last, ZD1)
    dv(ws, ','.join(MODES), f'{C["mode"]}{R0}:{C["mode"]}{ZD1}')
    dv(ws, ','.join(SHARE_BASES), f'{C["sbase"]}{R0}:{C["sbase"]}{ZD1}')
    dv(ws, ','.join(ST_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{ZD1}')
    dv(ws, '按月,按季,按年', f'{C["cycle"]}{R0}:{C["cycle"]}{ZD1}', warn=True)
    dv(ws, '=L_单位', f'{C["owner"]}{R0}:{C["owner"]}{ZD1}', warn=True)
    dv(ws, '=L_单位', f'{C["payee"]}{R0}:{C["payee"]}{ZD1}', warn=True)


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} 充电站 · 往来单位（平台结算、电费单位、房东、设备商、施工方、股东、员工…）',
                      '一个单位一行，名称要跟资金台帐、电费账单、站点信息（房东、电费付给）、资产登记填的一样。类型决定资产负债表放哪：平台结算、其他客户的余额正数＝应收'
                      '（平台还没结算给我们的）、负数＝预收；电费单位、房东、设备商、施工方、其他供应商正数＝预付（先付的电费、租金）、负数＝应付（欠的电费、场地费、设备款）；'
                      '股东、其他正数＝其他应收、负数＝其他应付；员工负数＝应付职工薪酬。股东填持股比例（股东投入表用）。期初只有开账以前就有往来的才填（开账那天的余额）。',
                      {'name': 30, 'type': 11, 'share': 10, 'days': 9, 'ar0': 14, 'ap0': 14, 'o0': 14, 'l0': 13, 'contact': 10, 'phone': 13,
                       'acno': 22, 'note': 44, 'tip': 34}, 'B4', TAB_GRAY, note_h=58, hdr_h=86,
                      fmts={'share': RATE, 'ar0': MONEY, 'ap0': MONEY, 'o0': MONEY, 'l0': MONEY, 'phone': TEXT, 'acno': TEXT})
    for i, (nm_, ty, nt) in enumerate(PARTIES):
        ws.cell(R0 + i, 1).value = nm_
        ws.cell(R0 + i, 2).value = ty
        ws[f'{C["note"]}{R0 + i}'] = nt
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
            'nst': f'=IF({c("ok")}=0,0,COUNTIF(站点房东序,{j}))',
            'st1': f'=IF({c("nst")}=0,0,IFERROR(MATCH({j},站点房东序,0),0))',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{c("ok")}',
        }
        f['tip'] = codechain([
            (wild(a), WILD_MSG),
            (f'{tr(a)}=""', '没填名称'),
            (f'{c("first")}=0', '名称重复（只认第一个）'),
            (f'{tr(c("type"))}=""', '类型没选'),
            (f'{c("type_i")}=0', '类型只选下拉里的（平台结算、电费单位、房东、设备商、股东、员工…）'),
            (f'NOT({numok(c("days"), c("ar0"), c("ap0"), c("o0"), c("l0"))})', '账期、期初要填数字'),
            (f'AND({tr(c("share"))}<>"",{rate_of(c("share"))}="")', '持股比例要填数字（51% 这样）'),
            (f'AND({tr(c("share"))}<>"",{c("type_i")}<>{DT["股东"]})', '注意：持股比例只有股东才用（不算）'),
            (f'AND(N({c("ar0")})<>0,N({c("ap0")})<>0)', '注意：期初应收、应付都填了（按差额算）'),
            (f'AND({c("nst")}>0,{c("type_i")}<>{DT["房东"]})', '注意：是站点信息的房东，类型不是房东'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, DW_HIDDEN)
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
