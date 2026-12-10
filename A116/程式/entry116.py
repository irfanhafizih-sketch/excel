"""Build A116-1_录入本.xlsx (entry book): 填写说明, 基础资料 (① 设置, ② 资金账户, ③ 收支类别, ④ 电商平台), 往来单位, 员工 (this file),
礼品卡订单, 超市卡销售, 超市卡兑换, 采购登记 (entry116b), 资金台帐, 工资表 (entry116c), 往来调整, 月末库存, 期初余额, 销项发票,
进项发票 (entry116d). The report book (-2) adds everything up for the month picked on its 首页.
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金台帐: the money still counts in the account, the row goes to
待查 until it is fixed). The entry book only has formulas that look at their own row, the rows just above (running balances, first-in-
first-out) and the small master lists (往来单位 and 员工 add up each one's money once), so typing a row stays quick."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase116 import *
from calc116 import check_name
from presets116 import *
import guide116
import entry116b
import entry116c
import entry116d


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    USED.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _gd(s[GD])
    for sh, fn in ((JC, _jc), (DW, _dw), (YG, _yg), (LP, entry116b.build_lp), (SK, entry116b.build_sk), (DH, entry116b.build_dh),
                   (CG, entry116b.build_cg), (ZJ, entry116c.build_zj), (GZ, entry116c.build_gz), (TZ, entry116d.build_tz),
                   (KU, entry116d.build_ku), (QC, entry116d.build_qc), (XX, lambda ws: entry116d.build_fp(ws, '销项')),
                   (JX, lambda ws: entry116d.build_fp(ws, '进项'))):
        CUR[0] = sh
        fn(s[sh])
    CUR[0] = None
    fit_tips(wb, {(JC, 'acc'): [ACCc['tip']], (JC, 'cat'): [CATc['tip']], (JC, 'pt'): [PTc['tip']], DW: [DWc['tip']], YG: [YGc['tip']],
                  LP: [LPc['tip']], SK: [SKc['tip']], DH: [DHc['tip']], CG: [CGc['tip']], ZJ: [ZJc['tip']], GZ: [GZc['tip']],
                  TZ: [TZc['tip']], KU: [KUc['tip']], QC: [QCc['tip']], XX: [FPc['tip']], JX: [FPc['tip']]})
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
        '版块清单': rng(JC, SEGL, 5, 7), '业务版块': rng(JC, SEGL, 5, 6),
        '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '账户类型码': rng(JC, JCh['acctype'], ACC0, ACC1), '账户第一个': rng(JC, JCh['accfirst'], ACC0, ACC1),
        '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, JCh['cattype'], CAT0, CAT1),
        '类别项目码': rng(JC, JCh['catgs'], CAT0, CAT1), '类别版块码': rng(JC, JCh['catseg'], CAT0, CAT1),
        '类别第一个': rng(JC, JCh['catfirst'], CAT0, CAT1), '类别末级': rng(JC, JCh['catlf'], CAT0, CAT1),
        '平台': rng(JC, PTc['name'], PT0, PT1), '平台还款日': rng(JC, JCh['ptday'], PT0, PT1),
        '单位': dw_('name'), '单位有效': dw_('ok'), '单位类型码': dw_('type_i'), '单位版块码': dw_('seg_i'), '单位账期': dw_('days_u'),
        '单位要票': dw_('inv_u'), '单位税点率': dw_('rate_u'), '单位开票名': dw_('ikey'), '单位礼品可冲': dw_('gpool'),
        '单位卡可冲': dw_('kpool'), '单位未分兑换': dw_('dpool'),
        '员工': yg_('name'), '员工有效': yg_('ok'), '员工版块码': yg_('seg_i'), '员工基本': yg_('base'), '员工补贴': yg_('allow'),
        '员工社保基数': yg_('ssb'), '员工公积金基数': yg_('hfb'), '员工专项扣除': yg_('sded'), '员工报销可冲': yg_('epool'),
        '订单键': lp_('nkey'), '订单有效': lp_('ok'), '订单交付月序': lp_('dmi'), '订单客户序': lp_('cu'),
        '批次键': sk_('nkey'), '批次有效': sk_('ok'), '批次客户序': sk_('cu'), '批次售卡日': sk_('du'),
    })

    def dyn(sh, c, r0, r1, how='"?*"'):
        cnt = f'COUNTIF({q(sh)}${c}${r0}:${c}${r1},{how})' if how != 'A' else f'COUNTA({q(sh)}${c}${r0}:${c}${r1})'
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_平台': dyn(JC, PTc['name'], PT0, PT1), 'L_单位': dyn(DW, DWc['name'], R0, DW1),
                  'L_员工': dyn(YG, YGc['name'], R0, YG1), 'L_订单号': dyn(LP, LPc['no'], R0, LP1),
                  'L_批次号': dyn(SK, SKc['no'], R0, SK1)})
    for k, v in names.items():
        check_name(k)
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    _date_widths(wb)
    _head_widths(wb)
    return wb


def _head_widths(wb):
    """a header written on a few short lines (版块\n（淡绿＝订单、\n供应商的）) wraps again when one line is wider than the column and the
    row height cuts it off: widen every visible column so that its header's longest line fits (CJK 1.9, other characters 1.0, at most 20)"""
    import math
    import unicodedata
    cw = lambda t: sum(1.9 if unicodedata.east_asian_width(ch) in 'WF' else 1.0 for ch in t)
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible':
            continue
        for row in ws.iter_rows(min_row=1, max_row=R0):
            for c_ in row:
                if not isinstance(c_.value, str) or c_.value.startswith('=') or c_.fill is None or c_.fill.fgColor.rgb != FILL_HEAD.fgColor.rgb:
                    continue
                if any(c_.coordinate in mr for mr in ws.merged_cells.ranges):
                    continue
                d = ws.column_dimensions[c_.column_letter]
                need = min(20, math.ceil(max(cw(line) for line in c_.value.split('\n')) + 1))
                if not d.hidden and (d.width or 8.43) < need:
                    d.width = need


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
    title(ws, f'{CO} {CO_LABEL} · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    secs = list(guide116.ENTRY_GUIDE)
    secs.append((guide116.CONFIRM_HEAD, list(guide116.CONFIRM) + list(guide116.CONFIRM_EXTRA)))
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
    title(ws, f'{CO} {CO_LABEL} · 基础资料（录入本）', 'U')
    note(ws, '淡黄格手填、灰格自动。① 先填开账日期（从这一天开始用这套账，最好是月初 1 号）和账套名称；两个业务版块的名称可以改（报表跟着变）；超市卡收入'
             '默认兑换时才算（没兑换的是预收卡款），也可以选售卡时；先买后用的还款日、社保公积金比例按实际改。② 资金账户：公户、现金、微信、支付宝、老板个人卡'
             '都在这里，期初余额填开账那天的。③ 收支类别的「类型」决定资金台帐怎么记：收款、付款冲往来单位，员工报销冲员工垫付的采购，发工资、缴社保个税冲工资表，'
             '费用、收入按「利润表项目」进利润表、按「默认版块」记版块（空＝公共），往来款＝押金、借支、备用金。④ 电商平台：员工先买后用的平台，'
             '还款日不一样的填在这里。',
         'U', height=86)
    ws.freeze_panes = 'A5'
    need = {}

    def want(row, h):
        need[row] = max(need.get(row, 0), h)
    widths(ws, {'A': 46, 'B': 22, 'C': 2, 'D': 14, 'E': 9, 'F': 14, 'G': 24, 'H': 15, 'I': 30, 'J': 2, 'K': 16, 'L': 10, 'M': 18,
                'N': 9, 'O': 36, 'P': 30, 'Q': 2, 'R': 10, 'S': 10, 'T': 14, 'U': 26, 'V': 2})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k == 'open' else RATE if k in SET_RATES else None)
        want(row, 32)
    ws[f'B{SET["open"]}'] = _datetime.date(*OPEN_DEFAULT)
    b = lambda k: f'$B${SET[k]}'
    dates = [f'_xlfn.MAXIFS({lp_("du")},{lp_("ok")},1)', f'_xlfn.MAXIFS({lp_("dd")},{lp_("ok")},1)', f'_xlfn.MAXIFS({sk_("du")},{sk_("ok")},1)',
             f'_xlfn.MAXIFS({dh_("du")},{dh_("ok")},1)', f'_xlfn.MAXIFS({cg_("du")},{cg_("ok")},1)', f'_xlfn.MAXIFS({zj_("du")},{zj_("ok")},1)',
             f'_xlfn.MAXIFS({tz_("du")},{tz_("ok")},1)']
    rate = lambda k, d: f'IF({rate_of(b(k))}="",{d},{rate_of(b(k))})'
    seg_default = lambda k, d: f'=IF({tr(b(k))}="","{d}",{tr(b(k))})'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE({OPEN_DEFAULT[0]},{OPEN_DEFAULT[1]},{OPEN_DEFAULT[2]}))', DATE),
               ('版块1名', seg_default('seg1', SEGS[0]), None),
               ('版块2名', seg_default('seg2', SEGS[1]), None),
               ('卡收入方式', f'=IF({tr(b("cardrec"))}="{CARD_REC[1]}",2,1)', INT),
               ('卡有效月数', f'=IF(ISNUMBER({b("cardexp")}),MAX(1,INT({b("cardexp")})),12)', INT),
               ('默认还款日', f'=IF(ISNUMBER({b("bnpl")}),MIN(31,MAX(1,INT({b("bnpl")}))),10)', INT),
               ('默认账期', f'=IF(ISNUMBER({b("days")}),MAX(0,INT({b("days")})),30)', INT),
               ('分摊方式码', f'=IF({tr(b("alloc"))}="",1,MAX(1,{code_of(b("alloc"), ALLOC_WAYS)}))', INT),
               ('版块一比例', f'=MIN(1,MAX(0,{rate("ratio", 0.5)}))', '0.0000'),
               ('公司社保率', '=' + rate('ssco', SET_DEFAULTS['ssco']), '0.0000'),
               ('个人社保率', '=' + rate('ssme', SET_DEFAULTS['ssme']), '0.0000'),
               ('公司公积金率', '=' + rate('hfco', SET_DEFAULTS['hfco']), '0.0000'),
               ('个人公积金率', '=' + rate('hfme', SET_DEFAULTS['hfme']), '0.0000'),
               ('个税减除', f'=IF(ISNUMBER({b("taxfree")}),{b("taxfree")},5000)', MONEY),
               ('订单前缀', f'={tr(b("lpre"))}', None),
               ('批次前缀', f'={tr(b("kpre"))}', None),
               ('最后记录日', f'=MAX(${HC}$5,{",".join(dates)})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(f"${HC}${5 + HC_ITEMS.index("最后记录日")}", f"${HC}$5")}))', INT)]
    assert [h[0] for h in helpers] == HC_ITEMS
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    helper(ws, 4, SEGL, '版块清单')
    helper(ws, 5, SEGL, f'=版块1名', None)
    helper(ws, 6, SEGL, f'=版块2名', None)
    helper(ws, 7, SEGL, PUB, None)
    ints = ('cardexp', 'bnpl', 'days', 'taxfree')
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'AND(ISNUMBER({b("open")}),DAY(N({b("open")}))<>1)', '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
            (f'OR({tr(b("seg1"))}="公共",{tr(b("seg2"))}="公共",AND({tr(b("seg1"))}<>"",{tr(b("seg1"))}={tr(b("seg2"))}))',
             '两个版块的名称不能一样，也不能叫「公共」'),
            (f'AND({tr(b("cardrec"))}<>"",{code_of(b("cardrec"), CARD_REC)}=0)', '超市卡收入只选 ' + '、'.join(CARD_REC)),
            ('OR(' + ','.join(f'AND({tr(b(k))}<>"",NOT(ISNUMBER({b(k)})))' for k in ints) + ')', '有效期、还款日、账期、个税减除要填数字'),
            ('OR(' + ','.join(f'AND({tr(b(k))}<>"",{rate_of(b(k))}="")' for k in SET_RATES) + ')', '比例要填数字（5% 这样）'),
            (f'AND({tr(b("alloc"))}<>"",{code_of(b("alloc"), ALLOC_WAYS)}=0)', '公共费用分摊只选 ' + '、'.join(ALLOC_WAYS))]
    last_set = max(SET.values())
    warn_cell(ws, last_set + 1, 'A', codechain(tips))
    cf_bad(ws, f'A{last_set + 1}', f'AND(LEN($A${last_set + 1})>0,LEFT($A${last_set + 1},2)<>"注意")')
    cf_remind(ws, f'A{last_set + 1}', f'LEFT($A${last_set + 1},2)="注意"')
    dv(ws, ','.join(CARD_REC), f'B{SET["cardrec"]}')
    dv(ws, ','.join(ALLOC_WAYS), f'B{SET["alloc"]}')
    # ② 资金账户
    section(ws, 3, '② 资金账户（最多 20 个）', 'D')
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
        auto(ws, i, ACCc['bal'], (f'=IF({tr(a)}="","",ROUND(N({opc})+SUMIFS({zj_("net")},{zj_("acc_i")},{j},{zj_("ok")},1)'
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
    heads(ws, 4, 'K', ['类别名称★', '类型★', '利润表项目\n（费用、收入要选）', '默认版块\n（空＝公共）', '说明', '提示'], height=36)
    for i in range(CAT0, CAT1 + 1):
        p = CATEGORIES[i - CAT0] if i - CAT0 < len(CATEGORIES) else (None,) * 5
        for k, v in zip(('name', 'type', 'gs', 'seg', 'note'), p):
            if k == 'seg':
                cc = inp(ws, i, CATc[k], f'=版块{v}名' if v else None)
                continue
            cc = inp(ws, i, CATc[k], v or None)
            if k == 'note':
                cc.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        j = i - CAT0 + 1
        ty, gs, sg = f'{CATc["type"]}{i}', f'{CATc["gs"]}{i}', f'{CATc["seg"]}{i}'
        tyi, gsi = f'{JCh["cattype"]}{i}', f'{JCh["catgs"]}{i}'
        helper(ws, i, JCh['cattype'], f'=IF({tr(a)}="",0,{code_of(ty, CAT_TYPES)})', INT)
        helper(ws, i, JCh['catgs'], f'=IF({tr(a)}="",0,{_gs_chain(gs)})', INT)
        helper(ws, i, JCh['catseg'], f'=IF({tr(sg)}="",3,{seg_code(sg)})', INT)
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
            (f'AND({tr(a)}<>"",{tyi}=0)', '类型只选下拉里的（收款、付款、员工报销、费用、收入…）'),
            (f'AND({tyi}={CT["费用"]},NOT({exp_ok}))', '费用要选利润表项目：' + '、'.join(GS_NAMES[g] for g in GS_EXP)),
            (f'AND({tyi}={CT["收入"]},NOT({inc_ok}))', '收入要选利润表项目：其他业务收入、其他收益（补贴）、营业外收入、财务费用（利息收入）'),
            (f'AND({tr(sg)}<>"",{f"{JCh["catseg"]}{i}"}<0)', '默认版块只选两个版块的名称或「公共」'),
            (f'AND({tyi}<>{CT["费用"]},{tyi}<>{CT["收入"]},{tr(gs)}<>"")', '注意：只有费用、收入才用利润表项目（不算）'),
        ]), None)
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(GS_LIST), f'{CATc["gs"]}{CAT0}:{CATc["gs"]}{CAT1}')
    dv(ws, '=版块清单', f'{CATc["seg"]}{CAT0}:{CATc["seg"]}{CAT1}')
    # ④ 电商平台
    section(ws, 3, '④ 电商平台（员工先买后用）', 'R')
    heads(ws, 4, 'R', ['平台★', '还款日\n（次月几号；\n空＝①的）', '备注', '提示'], height=48)
    for i in range(PT0, PT1 + 1):
        p = PLATFORMS[i - PT0] if i - PT0 < len(PLATFORMS) else (None,) * 3
        for k, v in zip(('name', 'day', 'note'), p):
            inp(ws, i, PTc[k], v)
        a, dy = f'{PTc["name"]}{i}', f'{PTc["day"]}{i}'
        j = i - PT0 + 1
        helper(ws, i, JCh['ptfirst'], f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${PTc["name"]}${PT0}:${PTc["name"]}${PT1},0)={j},1,0))', INT)
        helper(ws, i, JCh['ptday'], f'=IF(ISNUMBER({dy}),MIN(31,MAX(1,INT({dy}))),默认还款日)', INT)
        CUR[0] = (JC, 'pt')
        auto(ws, i, PTc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'AND({tr(a)}="",{tr(dy)}<>"")', '没填平台名称'),
            (f'AND({tr(a)}<>"",{f"{JCh["ptfirst"]}{i}"}=0)', '平台名称重复（只认第一个）'),
            (f'AND({tr(dy)}<>"",OR(NOT(ISNUMBER({dy})),N({dy})<1,N({dy})>31))', '还款日填 1～31（次月几号）'),
        ]), None)
    tip_rules(ws, PTc['tip'], PT0, PT1)
    for k in JCh.values():
        ws.column_dimensions[k].hidden = True
    for k in (HC, SEGL):
        ws.column_dimensions[k].hidden = True
        ws.column_dimensions[k].width = 14
    for row, h in need.items():
        ws.row_dimensions[row].height = h
    ws.print_area = f'A1:U{CAT1}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 往来单位
def ksum(v, k, lo):
    """SUMIFS of v over the rows whose key k is in [lo, lo + 1000) (one unit / employee and one 版块, every month)"""
    return f'SUMIFS({v},{k},">="&({lo}),{k},"<"&({lo})+1000)'


def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} {CO_LABEL} · 往来单位（客户、供应商、平台店铺…）',
                      '一个单位一行，名称要跟订单、售卡、兑换、采购、资金台帐、发票填的一样。类型：客户的欠款余额正数＝应收、负数＝预收；供应商正数＝预付、负数＝应付；'
                      '客户兼供应商正数＝应收、负数＝应付；其他正数＝其他应收、负数＝其他应付。常用版块＝收付款、发票默认记的版块（两个版块都有的空着，收付款要自己选）。'
                      '开票名称＝发票上的名称（跟名称不一样才填，发票按这个对单位）；默认要票＝订单、售卡、采购的「要票」默认；税点率＝供应商开票加收的税点（采购要票的'
                      '按这个算税点）。欠款余额、超市卡未兑换余额是记到最后的（开账那天的余额填在【期初余额】）。',
                      {'name': 30, 'type': 13, 'seg': 11, 'iname': 30, 'inv': 8, 'rate': 9, 'days': 9, 'contact': 10, 'phone': 13, 'note': 30,
                       'h1': 15, 'h2': 15, 'cardbal': 13, 'tip': 34}, 'B4', TAB_GRAY, note_h=72, hdr_h=72,
                      fmts={'rate': RATE, 'phone': TEXT})
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        content = f'OR({tr(a)}<>"",{tr(c("type"))}<>"",{tr(c("iname"))}<>"",{tr(c("rate"))}<>"")'
        okc = (f'AND({tr(a)}<>"",{c("first")}=1,{c("type_i")}>0,NOT({wild(a)}),{c("seg_i")}>=0,{numok(c("days"))},'
               f'OR({tr(c("rate"))}="",{rate_of(c("rate"))}<>""),OR({tr(c("inv"))}="",{code_of(c("inv"), YESNO)}>0))')
        lo1, lo2 = f'{j * 10 + 1}000', f'{j * 10 + 2}000'
        g = lambda body: f'=IF({c("first")}=0,0,{body})'   # empty / duplicate rows: no key points at them (0 anyway), skip the SUMIFS
        f = {
            'type_i': f'=IF({tr(c("type"))}="",0,{code_of(c("type"), DW_TYPES)})',
            'seg_i': '=' + seg_code(c('seg'), allow_pub=False),
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${DW1},0)={j},1,0))',
            'ok': f'=IF({okc},1,0)',
            'days_u': f'=IF(ISNUMBER({c("days")}),MAX(0,INT({c("days")})),默认账期)',
            'inv_u': f'=IF({tr(c("inv"))}="是",1,0)',
            'rate_u': f'=IF({rate_of(c("rate"))}="",0,{rate_of(c("rate"))})',
            'ikey': f'=IF({tr(c("iname"))}="",{tr(a)},{tr(c("iname"))})',
            'q1': g(ksum(qc_('hv'), qc_('hk'), lo1)), 'q2': g(ksum(qc_('hv'), qc_('hk'), lo2)),
            'c1': g(f'{ksum(zj_("hv"), zj_("hk"), lo1)}+{ksum(tz_("hv"), tz_("hk"), lo1)}'),
            'c2': g(f'{ksum(zj_("hv"), zj_("hk"), lo2)}+{ksum(tz_("hv"), tz_("hk"), lo2)}'),
            's1': g(ksum(lp_('hv'), lp_('hk'), lo1)), 's2': g(ksum(sk_('hv'), sk_('hk'), lo2)),
            'p1': g(ksum(cg_('hv'), cg_('hk'), lo1)), 'p2': g(ksum(cg_('hv'), cg_('hk'), lo2)),
            'f1': g(f'{ksum(qc_("hr"), qc_("hk"), lo1)}+{ksum(zj_("hr"), zj_("hk"), lo1)}+{ksum(tz_("hr"), tz_("hk"), lo1)}'),
            'f2': g(f'{ksum(qc_("hr"), qc_("hk"), lo2)}+{ksum(zj_("hr"), zj_("hk"), lo2)}+{ksum(tz_("hr"), tz_("hk"), lo2)}'),
            'gpool': f'=-{c("f1")}', 'kpool': f'=-{c("f2")}',
            'dpool': g(f'SUMIF({dh_("ucu")},{j},{dh_("amtu")})'),
            'kcap': g(f'SUMIF({sk_("rk")},{j},{sk_("cap")})'),
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{c("ok")}',
            'h1': f'=IF({tr(a)}="","",ROUND({c("q1")}+{c("c1")}+{c("s1")}+{c("p1")},2))',
            'h2': f'=IF({tr(a)}="","",ROUND({c("q2")}+{c("c2")}+{c("s2")}+{c("p2")},2))',
            'cardbal': f'=IF({tr(a)}="","",ROUND(SUMIF({sk_("rk")},{j},{sk_("bal")}),2))',
        }
        f['tip'] = codechain([
            (wild(a), WILD_MSG),
            (f'{tr(a)}=""', '没填名称'),
            (f'{c("first")}=0', '名称重复（只认第一个）'),
            (f'{tr(c("type"))}=""', '类型没选'),
            (f'{c("type_i")}=0', '类型只选 ' + '、'.join(DW_TYPES)),
            (f'{c("seg_i")}<0', '常用版块只选两个业务版块的名称（两个都有的空着）'),
            (f'NOT({numok(c("days"))})', '账期要填天数'),
            (f'AND({tr(c("rate"))}<>"",{rate_of(c("rate"))}="")', '税点率要填数字（3% 这样）'),
            (f'AND({tr(c("inv"))}<>"",{code_of(c("inv"), YESNO)}=0)', '默认要票只选 是、否'),
            (f'{c("dpool")}>{c("kcap")}+0.005', '注意：没填批次的兑换比这家还没兑完的卡多（看【超市卡销售】这家的批次）'),
            (f'AND({c("rate_u")}>0,{c("type_i")}={DT["客户"]})', '注意：税点率是供应商用的（客户不算）'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, DW_HIDDEN, {'h1': MONEY, 'h2': MONEY, 'cardbal': MONEY, 'rate_u': '0.0000', 'ikey': GEN,
                                     **{k: MONEY for k in ('q1', 'q2', 'c1', 'c2', 's1', 's2', 'p1', 'p2', 'f1', 'f2', 'gpool', 'kpool', 'dpool', 'kcap')}})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    print_to_last(ws, [C['name']], C['cnt'], last, DW1)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
    dv(ws, '=业务版块', f'{C["seg"]}{R0}:{C["seg"]}{DW1}')
    dv(ws, ','.join(YESNO), f'{C["inv"]}{R0}:{C["inv"]}{DW1}')


# ===================================================================== 员工
def _yg(ws):
    C = YGc
    last = list_sheet(ws, YG_SPEC, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} {CO_LABEL} · 员工（工资、采购垫付、员工报销都选这里的姓名）',
                      '一个员工一行。版块＝他的工资记到哪个版块（空＝公共）；基本工资、岗位补贴、社保基数、公积金基数、专项附加扣除是工资表的默认（社保公积金按【基础资料】'
                      '的比例算）。垫付合计＝【采购登记】他先付的（员工在电商平台先买后用），已报销＝【资金台帐】「员工报销」付给他的，还欠他＝期初垫付＋垫付合计－已报销'
                      '（每一笔报了没有看采购登记右边，报表本【员工报销跟踪】看逾期）。',
                      {'name': 10, 'dept': 10, 'seg': 10, 'join': 16, 'leave': 16, 'base': 11, 'allow': 11, 'ssb': 11, 'hfb': 11, 'sded': 12,
                       'phone': 13, 'note': 20, 'adv': 13, 'reimb': 13, 'owe': 13, 'tip': 30}, 'B4', TAB_GRAY, note_h=60, hdr_h=58,
                      fmts={'join': DATE_CN, 'leave': DATE_CN, 'base': MONEY, 'allow': MONEY, 'ssb': MONEY, 'hfb': MONEY, 'sded': MONEY,
                            'phone': TEXT})
    for r in range(R0, YG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        content = f'OR({tr(a)}<>"",{tr(c("seg"))}<>"",{tr(c("base"))}<>"")'
        lo, hi = f'{j}0000', f'{j + 1}0000'
        okc = (f'AND({tr(a)}<>"",{c("first")}=1,NOT({wild(a)}),{c("seg_i")}>0,{numok(c("base"), c("allow"), c("ssb"), c("hfb"), c("sded"))},'
               f'OR({tr(c("join"))}="",ISNUMBER({c("join")})),OR({tr(c("leave"))}="",ISNUMBER({c("leave")})))')
        f = {
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${YG1},0)={j},1,0))',
            'seg_i': f'=IF({tr(c("seg"))}="",3,{seg_code(c("seg"))})',
            'ok': f'=IF({okc},1,0)',
            'q': f'=IF({c("first")}=0,0,SUMIFS({qc_("ev")},{qc_("ek")},">="&{lo},{qc_("ek")},"<"&{hi}))',
            'rb': f'=IF({c("first")}=0,0,-SUMIFS({zj_("ev")},{zj_("ek")},">="&{lo},{zj_("ek")},"<"&{hi}))',
            'advt': f'=IF({c("first")}=0,0,SUMIFS({cg_("ev")},{cg_("ek2")},">="&{lo},{cg_("ek2")},"<"&{hi}))',
            'neg': f'=IF({c("first")}=0,0,-SUMIFS({cg_("ev")},{cg_("ek2")},">="&{lo},{cg_("ek2")},"<"&{hi},{cg_("ev")},"<0"))',
            'epool': f'={c("rb")}-{c("q")}+{c("neg")}',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{c("ok")}',
            'adv': f'=IF({tr(a)}="","",{c("advt")})',
            'reimb': f'=IF({tr(a)}="","",{c("rb")})',
            'owe': f'=IF({tr(a)}="","",ROUND({c("q")}+{c("advt")}-{c("rb")},2))',
        }
        f['tip'] = codechain([
            (wild(a), WILD_MSG),
            (f'{tr(a)}=""', '没填姓名'),
            (f'{c("first")}=0', '姓名重复（只认第一个；同名的加个字区分）'),
            (f'{c("seg_i")}<0', '版块只选两个业务版块的名称或「公共」'),
            (f'NOT({numok(c("base"), c("allow"), c("ssb"), c("hfb"), c("sded"))})', '工资、基数、扣除要填数字'),
            (f'OR(AND({tr(c("join"))}<>"",NOT(ISNUMBER({c("join")}))),AND({tr(c("leave"))}<>"",NOT(ISNUMBER({c("leave")}))))', '入职、离职日期要填日期'),
            (f'{c("owe")}<-0.005', '注意：报销给他的比他垫付的多（多付的钱要他还，或者在资金台帐改类别）'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, YG_HIDDEN, {'adv': MONEY, 'reimb': MONEY, 'owe': MONEY, 'q': MONEY, 'rb': MONEY, 'neg': MONEY, 'epool': MONEY, 'advt': MONEY})
    finish(ws, C, YG_HIDDEN, C['tip'], YG1, last)
    print_to_last(ws, [C['name']], C['cnt'], last, YG1)
    dv(ws, '=版块清单', f'{C["seg"]}{R0}:{C["seg"]}{YG1}')
