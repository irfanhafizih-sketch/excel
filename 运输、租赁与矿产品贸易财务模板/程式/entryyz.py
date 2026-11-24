"""Build 运输租赁矿产-1_录入本.xlsx (entry book) for one company with four 版块 (运输车队、装载机租赁、场地租赁、矿产品买卖) and 公共:
填写说明, 基础资料 (① 设置, ② 资金账户, ③ 收支类别, ④ 版块), 往来单位, 项目, 车辆设备, 矿产品 (this file), 收入登记, 销售出库,
采购入库, 库存盘点 (entryyz2), 资金台帐, 费用登记, 往来调整, 承兑汇票台帐, 期初余额 (entryyz3). The report book (-2) adds everything up
for the month picked on its 首页 (利润表、资产负债表、版块利润、项目利润、车辆设备、应收应付、承兑汇票…).
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金台帐: the money still counts in the account, the
row goes to 待查 until it is fixed)."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebaseyz import *
from calcyz import check_name
from presetsyz import *
import guideyz
import entryyz2
import entryyz3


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
    _xm(s[XM])
    _cl(s[CLV])
    _ml(s[ML])
    entryyz2.build_sr(s[SR])
    entryyz2.build_xs(s[XS])
    entryyz2.build_cg(s[CG])
    entryyz2.build_pd(s[PD])
    entryyz3.build_zj(s[ZJ])
    entryyz3.build_fy(s[FY])
    entryyz3.build_tz(s[TZ])
    entryyz3.build_pj(s[PJ])
    entryyz3.build_qc(s[QC])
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
        '账户类型码': rng(JC, JCh['acctype'], ACC0, ACC1), '账户余额': rng(JC, ACCc['bal'], ACC0, ACC1),
        '账户第一个': rng(JC, JCh['accfirst'], ACC0, ACC1),
        '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, JCh['cattype'], CAT0, CAT1),
        '类别项目码': rng(JC, JCh['catgs'], CAT0, CAT1), '类别性质码': rng(JC, JCh['catnat'], CAT0, CAT1),
        '类别版块码': rng(JC, JCh['catbk'], CAT0, CAT1), '类别末级': rng(JC, JCh['catleaf'], CAT0, CAT1),
        '类别第一个': rng(JC, JCh['catfirst'], CAT0, CAT1),
        '版块名': rng(JC, BKc['name'], BK0, BK1), '版块有效': rng(JC, JCh['bkok'], BK0, BK1),
        '版块比例': rng(JC, BKc['ratio'], BK0, BK1),
        '单位': dw_('name'), '单位有效': dw_('ok'), '单位类型码': dw_('type_i'), '单位账期': dw_('days_u'),
        '项目': xm_('name'), '项目有效': xm_('ok'), '项目版块码': xm_('bk_i'), '项目客户序': xm_('cust_i'),
        '项目单位': xm_('unit'), '项目单价': xm_('price'),
        '车辆编号': cl_('no'), '车辆键': cl_('key'), '车辆有效': cl_('ok'), '车辆版块码': cl_('bk_i'),
        '品种': ml_('name'), '品种编码键': ml_('key'), '品种名键': ml_('nk'), '品种有效': ml_('ok'), '品种单位': ml_('unit'),
        '票据键': pj_('key'), '票据有效': pj_('ok'), '票据方向码': pj_('dir_i'),
    })

    def dyn(sh, c, r0, r1, how='"?*"'):
        cnt = f'COUNTIF({q(sh)}${c}${r0}:${c}${r1},{how})' if how != 'A' else f'COUNTA({q(sh)}${c}${r0}:${c}${r1})'
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_单位': dyn(DW, DWc['name'], R0, DW1), 'L_项目': dyn(XM, XMc['name'], R0, XM1),
                  'L_车辆': dyn(CLV, CLc['no'], R0, CL1, 'A'), 'L_品种': dyn(ML, MLc['name'], R0, ML1),
                  'L_版块': rng(JC, BKc['name'], BK0, BK1 + 1), 'L_业务版块': rng(JC, BKc['name'], BK0, BK1)})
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
    title(ws, f'{CO} · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guideyz.ENTRY_GUIDE:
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
    title(ws, f'{CO} · 基础资料（录入本）', 'V')
    note(ws, '淡黄格手填、灰格自动、淡绿格是默认值（可以改）。先填开账日期（从这一天开始用这套账，最好是月初 1 号）和账套名称。② 资金账户：银行、现金、微信、'
             '老板个人卡都在这里，期初余额填开账那天的。③ 收支类别的「类型」决定资金台帐怎么记；「费用」要选利润表项目（营业成本的再选性质：人工、燃油、维修配件、'
             '路桥费、保险、租金、外雇…），「其他收入」要选其他业务收入、其他收益、营业外收入或财务费用（利息收入）；默认版块空着＝按项目、车辆设备的版块，再没有＝公共。'
             '④ 版块：四个业务版块的名称（可以改名）；公共＝管理部门和分不到版块的。公共费用按收入或比例分到版块（① 选）只在版块利润表看，利润表、资产负债表不变。',
         'V', height=86)
    ws.freeze_panes = 'A5'
    need = {}

    def want(row, h):
        need[row] = max(need.get(row, 0), h)
    widths(ws, {'A': 46, 'B': 16, 'C': 2, 'D': 16, 'E': 9, 'F': 15, 'G': 26, 'H': 16, 'I': 30, 'J': 2, 'K': 18, 'L': 10, 'M': 16,
                'N': 14, 'O': 11, 'P': 34, 'Q': 30, 'R': 2, 'S': 14, 'T': 12, 'U': 26, 'V': 30, 'W': 2})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k == 'open' else RATE if k == 'fa_salv' else None)
        want(row, 32)
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(ALLOC_WAYS), f'B{SET["alloc"]}')
    dv(ws, '=L_业务版块', f'B{SET["mbk"]}')
    b = lambda k: f'$B${SET[k]}'
    dates = [f'_xlfn.MAXIFS({rr("date_u")},{rr("mi")},">0")' for rr in (sr_, xs_, cg_, pd_, zj_, tz_)]
    dates += [f'_xlfn.MAXIFS({fy_("date_u")},{fy_("ok")},1,{fy_("ispre")},0)', f'_xlfn.MAXIFS({pj_("got_u")},{pj_("mg")},">0")',
              f'_xlfn.MAXIFS({pj_("outd_u")},{pj_("mo")},">0")']
    mbk = f'IFERROR(MATCH({esc(tr(b("mbk")))},{rng(JC, BKc["name"], BK0, BK1)},0),0)'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
               ('矿产版块码', f'=IF({tr(b("mbk"))}="",{N_BK},IF({mbk}>0,{mbk},{N_BK}))', INT),
               ('分摊方式码', f'=IF({tr(b("alloc"))}="",1,MAX(1,{code_of(b("alloc"), ALLOC_WAYS)}))', INT),
               ('固资残值率', f'=IF({rate_of(b("fa_salv"))}="",0.05,{rate_of(b("fa_salv"))})', '0.0000'),
               ('最后记录日', f'=MAX(${HC}$5,{",".join(dates)})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(f"${HC}$9", f"${HC}$5")}))', INT),
               ('提醒天数', f'=IF(ISNUMBER({b("warn")}),MAX(0,INT({b("warn")})),30)', INT),
               ('默认账期', f'=IF(ISNUMBER({b("days")}),MAX(0,INT({b("days")})),30)', INT)]
    assert [h[0] for h in helpers] == HC_ITEMS
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'AND(ISNUMBER({b("open")}),DAY(N({b("open")}))<>1)', '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
            (f'AND({tr(b("mbk"))}<>"",{mbk}=0)', '矿产品的版块要选 ④ 的一个版块名称'),
            (f'AND({tr(b("alloc"))}<>"",{code_of(b("alloc"), ALLOC_WAYS)}=0)', '公共费用分到版块只选 ' + '、'.join(ALLOC_WAYS)),
            (f'AND({tr(b("fa_salv"))}<>"",{rate_of(b("fa_salv"))}="")', '残值率要填数字（5% 这样）'),
            (f'NOT({numok(b("warn"), b("days"))})', '提醒天数、账期要填数字'),
            (f'AND({code_of(b("alloc"), ALLOC_WAYS)}=3,ABS(SUM({rng(JC, BKc["ratio"], BK0, BK1)})-1)>0.0001,'
             f'ABS(SUM({rng(JC, BKc["ratio"], BK0, BK1)})-100)>0.01)', '注意：按比例分，④ 版块的分摊比例加起来要是 100%')]
    last_set = max(SET.values())
    c = auto(ws, last_set + 1, 'A', codechain(tips), None)
    c.font = F_WARN
    cf_bad(ws, f'A{last_set + 1}', f'LEN($A${last_set + 1})>0')
    # ② 资金账户
    section(ws, 3, '② 资金账户（最多 20 个：银行、现金、微信、支付宝、老板个人卡…）', 'D')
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
            (f'{JCh["accfirst"]}{i}=0', '账户名称重复（只认第一个）'),
            (f'AND({tr(tyc)}<>"",{code_of(tyc, ACC_TYPES)}=0)', '类型只选 ' + '、'.join(ACC_TYPES)),
            (f'AND({tr(opc)}<>"",NOT(ISNUMBER({opc})))', '期初余额要填数字'),
            (f'{tr(tyc)}=""', '注意：类型没选（算公户）'),
        ], empty_if=f'{tr(a)}=""'))
        want(i, 18 if not p[2] or len(p[2]) <= 12 else 30 if len(p[2]) <= 26 else 44)
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # ③ 收支类别
    section(ws, 3, '③ 收支类别（资金台帐、费用登记分类用；类型决定怎么记）', 'K')
    heads(ws, 4, 'K', ['收支类别★', '类型★', '利润表项目\n（费用、其他收入\n才选）', '性质\n（营业成本的\n才选）', '默认版块\n（空＝按项目、\n车辆设备）',
                       '说明', '提示'], height=48)
    for i in range(CAT0, CAT1 + 1):
        p = CATEGORIES[i - CAT0] if i - CAT0 < len(CATEGORIES) else (None,) * 6
        for k, v in zip(('name', 'type', 'gs', 'nat', 'bk', 'note'), p):
            cc = inp(ws, i, CATc[k], v or None)
            if k == 'note':
                cc.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        j = i - CAT0 + 1
        ty, gs, nat = f'{JCh["cattype"]}{i}', f'{JCh["catgs"]}{i}', f'{JCh["catnat"]}{i}'
        gtxt, bkt = f'{CATc["gs"]}{i}', f'{CATc["bk"]}{i}'
        helper(ws, i, JCh['cattype'], f'=IF({tr(a)}="",0,{code_of(CATc["type"] + str(i), CAT_TYPES)})', INT)
        helper(ws, i, JCh['catgs'], f'=IF(OR({ty}={CT["费用"]},{ty}={CT["其他收入"]}),{_gs_chain(gtxt)},0)', INT)
        ncode = code_of(CATc["nat"] + str(i), NATURES, NAT_ALIAS)
        helper(ws, i, JCh['catnat'], f'=IF(AND({ty}={CT["费用"]},{gs}=1),IF({ncode}=0,{N_NAT},{ncode}),0)', INT)
        helper(ws, i, JCh['catbk'], f'=IF(OR({ty}={CT["费用"]},{ty}={CT["其他收入"]}),{bk_code(bkt)},0)', INT)
        helper(ws, i, JCh['catfirst'], f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},0)={j},1,0))', INT)
        leaf = '0'
        for g_, lf_ in reversed(sorted(GS_LEAF.items())):
            leaf = f'IF({gs}={g_},{lf_},{leaf})'
        exp_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_EXP) + ')'
        inc_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_INC) + ')'
        helper(ws, i, JCh['catleaf'], (f'=IF(AND({ty}={CT["费用"]},{exp_ok}),IF({gs}=1,5+{nat},{leaf}),'
                                       f'IF(AND({ty}={CT["其他收入"]},{inc_ok}),{leaf},0))'), INT)
        nat_txt = tr(f'{CATc["nat"]}{i}')
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{JCh["catfirst"]}{i}=0', '类别重复（只认第一个）'),
            (f'{ty}=0', '类型要选（' + '、'.join(CAT_TYPES) + '）'),
            (f'AND({ty}={CT["费用"]},NOT({exp_ok}))', '「费用」要选利润表项目（营业成本、管理费用、销售费用、财务费用、税金及附加、营业外支出、所得税）'),
            (f'AND({ty}={CT["其他收入"]},NOT({inc_ok}))', '「其他收入」要选 其他业务收入、其他收益（补贴）、营业外收入 或 财务费用（利息收入）'),
            (f'AND({ty}={CT["费用"]},{gs}=1,{nat_txt}<>"",{ncode}=0)', '性质只选 ' + '、'.join(NATURES)),
            (f'AND(OR({ty}={CT["费用"]},{ty}={CT["其他收入"]}),{JCh["catbk"]}{i}=-1)', '默认版块要填 ④ 的版块名称或「公共」'),
            (f'AND({ty}<>{CT["费用"]},{ty}<>{CT["其他收入"]},{tr(gtxt)}<>"")', '注意：只有「费用」「其他收入」才用利润表项目（这个不算）'),
            (f'AND({ty}<>{CT["费用"]},{ty}<>{CT["其他收入"]},{tr(bkt)}<>"")', '注意：只有「费用」「其他收入」才用默认版块（这个不算）'),
            (f'AND({ty}={CT["费用"]},{gs}=1,{nat_txt}="")', '注意：性质没选（算「其他」）'),
            (f'AND({ty}={CT["费用"]},{gs}<>1,{nat_txt}<>"")', '注意：只有营业成本才用性质（这个不算）'),
        ], empty_if=f'{tr(a)}=""'))
        want(i, 18 if not p[5] or len(p[5]) <= 16 else 30 if len(p[5]) <= 32 else 44)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(GS_LIST), f'{CATc["gs"]}{CAT0}:{CATc["gs"]}{CAT1}')
    dv(ws, ','.join(NATURES), f'{CATc["nat"]}{CAT0}:{CATc["nat"]}{CAT1}')
    dv(ws, '=L_版块', f'{CATc["bk"]}{CAT0}:{CATc["bk"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    # ④ 版块
    section(ws, 3, '④ 版块（四个业务版块，可以改名；公共不用填）', 'S')
    heads(ws, 4, 'S', ['版块名称★', '分摊比例\n（公共费用按比例\n分的时候用）', '说明', '提示'], height=48)
    notes = ['货车、挂车：运费收入', '装载机、挖掘机：租金收入', '场地、堆场：租金收入', '买卖矿产品：货款收入、销售成本']
    for i in range(BK0, BK1 + 1):
        k_ = i - BK0
        inp(ws, i, BKc['name'], BK_DEFAULT[k_])
        inp(ws, i, BKc['ratio'], None, RATE)
        cc = inp(ws, i, BKc['note'], notes[k_])
        cc.alignment = A_WRAP
        a = f'{BKc["name"]}{i}'
        rc = f'{BKc["ratio"]}{i}'
        helper(ws, i, JCh['bkok'], (f'=IF(AND({tr(a)}<>"",{tr(a)}<>"{PUB_NAME}",NOT({wild(a)}),'
                                    f'MATCH({esc(tr(a))},${BKc["name"]}${BK0}:${BKc["name"]}${BK1},0)={k_ + 1}),1,0)'), INT)
        auto(ws, i, BKc['tip'], codechain([
            (f'{tr(a)}=""', '注意：没填名称（这个版块不用）'),
            (wild(a), WILD_MSG),
            (f'{tr(a)}="{PUB_NAME}"', f'不能叫「{PUB_NAME}」'),
            (f'{JCh["bkok"]}{i}=0', '版块名称重复'),
            (f'AND({tr(rc)}<>"",{rate_of(rc)}="")', '分摊比例要填数字（25% 这样）'),
        ]))
        want(i, 30)
    plain(ws, BK1 + 1, BKc['name'], PUB_NAME)
    plain(ws, BK1 + 1, BKc['note'], '管理部门、分不到版块的（固定，不用改）', wrap=True)
    want(BK1 + 1, 30)
    tip_rules(ws, BKc['tip'], BK0, BK1)
    for row, h in need.items():
        ws.row_dimensions[row].height = h
    for c_ in [HC] + list(JCh.values()):
        ws.column_dimensions[c_].hidden = True


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    fm = {'days': INT, 'ar0': MONEY, 'ap0': MONEY, 'o0': MONEY}
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（客户、供应商、员工、个人…）',
                      '每个单位一行。客户：运费、租金、矿产品货款记应收，资金台帐「收款」冲；供应商（煤矿、加油站、修理厂、外雇车队、房东…）：采购、运费、费用登记记应付，'
                      '「付款」冲；员工：工资在费用登记计提（欠谁选员工），发工资记「付款」（余额负数＝应付职工薪酬）。期初应收、期初应付填开账那天的（预付填在期初应收、'
                      '预收填在期初应付）；押金、借支、保证金填期初其他往来。名称不要有 * ? ~。右边灰格是记到最后的余额（正＝对方欠我们）。',
                      {'name': 24, 'type': 11, 'days': 8, 'ar0': 15, 'ap0': 15, 'o0': 15, 'contact': 10, 'phone': 13, 'note': 20,
                       'h': 16, 'o': 15, 'tip': 34}, 'B4', TAB_BLUE, note_h=58, hdr_h=72, fmts=fm)
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        h = (f'N({c("ar0")})-N({c("ap0")})+SUMIFS({sr_("amt")},{sr_("p_i")},{j},{sr_("ok")},1,{sr_("isin")},0)'
             f'+SUMIFS({xs_("amt")},{xs_("p_i")},{j},{xs_("ok")},1)-SUMIFS({xs_("fee")},{xs_("fp_i")},{j},{xs_("ok")},1)'
             f'-SUMIFS({cg_("amt")},{cg_("p_i")},{j},{cg_("ok")},1)-SUMIFS({cg_("fee")},{cg_("fp_u")},{j},{cg_("ok")},1)'
             f'-SUMIFS({fy_("tot")},{fy_("p_i")},{j},{fy_("ispre")},0)-SUMIFS({zj_("net")},{zj_("hu")},{j},{zj_("eff")},"<=2")'
             f'+SUMIFS({tz_("dh")},{tz_("p_i")},{j})+SUMIFS({tz_("dq")},{tz_("q_i")},{j})'
             f'+SUMIFS({pj_("hg")},{pj_("f_i")},{j})+SUMIFS({pj_("ho")},{pj_("ho_i")},{j})')
        prev = f'${C["cnt"]}${R0}:{C["cnt"]}{r - 1}' if r > R0 else None
        f = {
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${DW1},0)={j},1,0))',
            'type_i': f'=IF({tr(a)}="",0,{code_of(c("type"), DW_TYPES)})',
            'days_u': f'=IF(ISNUMBER({c("days")}),MAX(0,INT({c("days")})),默认账期)',
            'ok': f'=IF(AND({tr(a)}<>"",NOT({wild(a)}),{c("first")}=1,{c("type_i")}>0,{numok(c("days"), c("ar0"), c("ap0"), c("o0"))}),1,0)',
            'cnt': f'=IF({c("ok")}=1,{("MAX(" + prev + ")+1") if prev else "1"},0)',
            'h': f'=IF({c("ok")}=0,"",ROUND({h},2))',
            'o': f'=IF({c("ok")}=0,"",ROUND(N({c("o0")})-SUMIFS({zj_("net")},{zj_("hu")},{j},{zj_("eff")},{CT["往来款"]}),2))',
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '名称重复（只认第一个）'),
                (f'{tr(c("type"))}=""', '类型没选（' + '、'.join(DW_TYPES) + '）'),
                (f'{c("type_i")}=0', '类型只选 ' + '、'.join(DW_TYPES)),
                (f'NOT({numok(c("days"), c("ar0"), c("ap0"), c("o0"))})', '账期、期初金额要填数字'),
                (f'AND(N({c("ar0")})<>0,N({c("ap0")})<>0)', '注意：期初应收、期初应付都填了（按相减的算）'),
            ], empty_if=f'{tr(a)}=""'),
        }
        put(ws, r, C, f, DW_HIDDEN, {'h': MONEY, 'o': MONEY})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')


# ===================================================================== 项目
def _xm(ws):
    C = XMc
    fm = {'price': MONEY, 'cont': MONEY, 'start': DATE_CN, 'end': DATE_CN}
    last = list_sheet(ws, XM_SPEC, C, XM_INPUT, XM_HIDDEN, XM1, f'{CO} · 项目（每个项目属于一个版块；收入、成本、利润按项目汇总）',
                      '一个项目一行：运输合同（给哪个煤矿、哪条线路拉货）、装载机租赁合同（租给哪个工地）、场地租赁（租给谁、哪块场地）、矿产品买卖合同（卖给谁）…'
                      '版块★ 选 ④ 的四个版块之一。客户、计价单位、单价是收入登记的默认值（不一样可以在收入登记改）。项目不想分得那么细，每个版块建一个项目也可以'
                      '（或者收入登记、费用不填项目，只填版块：算「版块未分项目」）。',
                      {'name': 24, 'bk': 12, 'cust': 20, 'unit': 9, 'price': 11, 'cont': 14, 'start': 15, 'end': 15, 'state': 9, 'note': 18,
                       'tip': 34}, 'B4', TAB_BLUE, note_h=58, hdr_h=58, fmts=fm)
    for r in range(R0, XM1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        nums = numok(c('price'), c('cont'))
        bkc = bk_code(c('bk'))
        prev = f'${C["cnt"]}${R0}:{C["cnt"]}{r - 1}' if r > R0 else None
        f = {
            'key': f'=IF({tr(a)}="","",{tr(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${XM1},0)={j},1,0))',
            'bk_i': f'=IF({tr(a)}="",0,{bkc})',
            'cust_i': '=' + idx(c('cust'), '单位'),
            'state_i': f'=IF({tr(c("state"))}="",1,{code_of(c("state"), XM_STATES)})',
            'ok': (f'=IF(AND({c("key")}<>"",NOT({wild(a)}),{c("first")}=1,{c("bk_i")}>=1,{c("bk_i")}<={N_BK},'
                   f'INDEX(版块有效,MAX(1,MIN({N_BK},{c("bk_i")})))=1,OR({tr(c("cust"))}="",{pv(c("cust_i"))}),{nums},{c("state_i")}>0,'
                   f'OR({tr(c("start"))}="",ISNUMBER({c("start")})),OR({tr(c("end"))}="",ISNUMBER({c("end")}))),1,0)'),
            'sk': f'=IF({c("ok")}=1,{c("bk_i")}*1000+{j},0)',
            'cnt': f'=IF({c("ok")}=1,{("MAX(" + prev + ")+1") if prev else "1"},0)',
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '项目名称重复（只认第一个）'),
                (f'{tr(c("bk"))}=""', '版块没选（④ 的四个版块之一）'),
                (f'{c("bk_i")}={PUB}', f'项目要属于一个业务版块（不能选{PUB_NAME}）'),
                (f'OR({c("bk_i")}<1,{c("bk_i")}>{N_BK})', '版块不在【基础资料】④'),
                (f'INDEX(版块有效,MAX(1,MIN({N_BK},{c("bk_i")})))<>1', '【基础资料】④ 这个版块那一行有问题'),
                (f'AND({tr(c("cust"))}<>"",{c("cust_i")}=0)', '客户不在【往来单位】表'),
                (f'AND({tr(c("cust"))}<>"",NOT({pv(c("cust_i"))}))', '【往来单位】表这个客户那一行有问题'),
                (f'NOT({nums})', '单价、合同金额要填数字'),
                (f'{c("state_i")}=0', '状态只选 ' + '、'.join(XM_STATES)),
                (f'OR(AND({tr(c("start"))}<>"",NOT(ISNUMBER({c("start")}))),AND({tr(c("end"))}<>"",NOT(ISNUMBER({c("end")}))))', DATE_BAD),
                (f'AND(ISNUMBER({c("start")}),ISNUMBER({c("end")}),N({c("end")})<N({c("start")}))', '注意：结束日期早于开始日期'),
            ], empty_if=f'AND({tr(a)}="",{tr(c("bk"))}="")'),
        }
        put(ws, r, C, f, XM_HIDDEN)
    finish(ws, C, XM_HIDDEN, C['tip'], XM1, last)
    dv(ws, '=L_业务版块', f'{C["bk"]}{R0}:{C["bk"]}{XM1}')
    dv(ws, '=L_单位', f'{C["cust"]}{R0}:{C["cust"]}{XM1}', warn=True)
    dv(ws, ','.join(XM_STATES), f'{C["state"]}{R0}:{C["state"]}{XM1}')


# ===================================================================== 车辆设备
def _cl(ws):
    C = CLc
    fm = {'cost': MONEY, 'buy': DATE_CN, 'salv': RATE, 'months': INT, 'pre': MONEY, 'disp': DATE_CN, 'damt': MONEY, 'no': TEXT}
    last = list_sheet(ws, CL_SPEC, C, CL_INPUT + CL_CALC, CL_HIDDEN, CL1, f'{CO} · 车辆设备（货车、装载机、场地设施…；自有的填原值就每月自动折旧）',
                      '每台车、每台设备一行（办公设备、场地的地磅、围墙这些固定资产也记这里）：编号／车牌★、类型★，版块淡绿＝按类型（货车、挂车＝第 1 个版块，'
                      '装载机、挖掘机＝第 2 个，场地设施＝第 3 个，办公设备＝公共；可以改）。收入登记、资金台帐、费用登记填了车辆设备的，车辆设备分析算得到这台的收入和费用。'
                      '自有的填原值、购置日期：购置的下个月开始提折旧，提满为止（最后一个月补尾差；业务版块的记营业成本「折旧」，公共的记管理费用）；开账前已提的不填按月数自动算。'
                      '开账以后买的：付款在资金台帐记「买卖车辆设备」填编号（原值－已付＝应付设备款）。卖掉、报废：填处置日期、处置价款，利润表自动算处置损益。',
                      {'no': 12, 'name': 16, 'kind': 9, 'bk': 12, 'own': 7, 'drv': 10, 'cost': 13, 'buy': 15, 'salv': 9, 'months': 10, 'pre': 13,
                       'disp': 15, 'damt': 12, 'note': 14, 'mdep': 11, 'accum': 13, 'tip': 34}, 'C4', TAB_ORANGE, note_h=86, hdr_h=58, fmts=fm)
    for r in range(R0, CL1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('no')
        empty = f'AND({tr(a)}="",{tr(c("name"))}="",{tr(c("kind"))}="")'
        kb = '0'
        for kd, b_ in reversed(list(CL_KIND_BK.items())):
            kb = f'IF({tr(c("kind"))}="{kd}",{b_},{kb})'
        calc_cell(ws, r, C['bk'], f'=IF({empty},"",{bk_name(f"MAX(0,{kb})")})', GEN)
        calc_cell(ws, r, C['salv'], f'=IF(OR({empty},N({c("cost")})<=0),"",固资残值率)', RATE)
        mo = '60'
        for kd, mm in reversed(list(CL_MONTHS.items())):
            mo = f'IF({tr(c("kind"))}="{kd}",{mm},{mo})'
        calc_cell(ws, r, C['months'], f'=IF(OR({empty},N({c("cost")})<=0),"",{mo})', INT)
        rate = f'IF({rate_of(c("salv"))}="",0,{rate_of(c("salv"))})'
        fa = c('fa')
        okb = f'AND({c("key")}<>"",{c("first")}=1,{c("kind_i")}>0,{c("bk_i")}>=1,{c("own_i")}>0,{numok(c("cost"), c("pre"), c("damt"))})'
        prev = f'${C["cnt"]}${R0}:{C["cnt"]}{r - 1}' if r > R0 else None
        f = {
            'key': f'=IF({tr(a)}="","",{skey(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${CL1},0)={j},1,0))',
            'kind_i': f'=IF({tr(c("kind"))}="",0,{code_of(c("kind"), CL_KINDS)})',
            'bk_i': f'=IF({tr(c("bk"))}="",0,{bk_code(c("bk"))})',
            'own_i': f'=IF({tr(c("own"))}="",1,{code_of(c("own"), CL_OWNS)})',
            'fa': f'=IF(N({c("cost")})>0,1,0)',
            'acq': f'=IF(ISNUMBER({c("buy")}),{mon(c("buy"))},0)',
            'di': f'=IF(ISNUMBER({c("disp")}),{mon(c("disp"))},{FAR})',
            'ok': (f'=IF(AND({okb},OR({fa}=0,AND(ISNUMBER({c("buy")}),N({c("months")})>0,N({rate})>=0,N({rate})<1,'
                   f'OR({tr(c("pre"))}="",{c("acq")}<1))),OR({tr(c("disp"))}="",AND(ISNUMBER({c("disp")}),{c("di")}>=1,{c("di")}<={N_MON},'
                   f'OR({fa}=0,N({c("disp")})>=N({c("buy")}))))),1,0)'),
            'cap': f'=IF(OR({c("ok")}=0,{fa}=0),0,MAX(0,ROUND(N({c("cost")})*(1-{rate}),2)))',
            'mdep': f'=IF(OR({c("ok")}=0,{fa}=0,N({c("months")})<=0),"",ROUND({c("cap")}/N({c("months")}),2))',
            'base': (f'=IF(OR({c("ok")}=0,{fa}=0,{c("acq")}>=1),0,MIN({c("cap")},IF({tr(c("pre"))}<>"",N({c("pre")}),'
                     f'MIN(MAX(0,-{c("acq")}),N({c("months")}))*N({c("mdep")}))))'),
            's1': f'=IF(OR({c("ok")}=0,{fa}=0),{FAR},MAX({c("acq")}+1,1))',
            'n': f'=IF(N({c("mdep")})<=0,0,MAX(0,ROUNDUP(ROUND(({c("cap")}-{c("base")})/N({c("mdep")}),6)-0.01,0)))',
            'last': f'=IF({c("n")}=0,0,{c("s1")}+{c("n")}-1)',
            'adj': f'=IF({c("n")}=0,0,ROUND({c("cap")}-{c("base")}-N({c("mdep")})*{c("n")},2))',
            'end': f'=IF({c("n")}=0,0,MIN({c("last")},{c("di")}))',
            'adjm': f'=IF(AND({c("n")}>0,{c("last")}<={c("di")}),{c("last")},0)',
            'cumd': (f'=IF(OR({c("ok")}=0,{c("di")}={FAR}),0,{c("base")}+N({c("mdep")})*MAX(0,{c("end")}-{c("s1")}+1)'
                     f'+IF(AND({c("adjm")}>0,{c("adjm")}<={c("di")}),{c("adj")},0))'),
            'onet': f'=IF(AND({c("ok")}=1,{fa}=1,{c("acq")}<1),N({c("cost")})-{c("base")},0)',
            'isnew': f'=IF(AND({c("ok")}=1,{fa}=1,{c("acq")}>=1),1,0)',
            'lf': f'=IF({c("bk_i")}={PUB},{LF["ea"]},{nat_leaf(6)})',
            'gain': (f'=IF(AND({c("ok")}=1,{c("di")}>=1,{c("di")}<={N_MON}),ROUND(N({c("damt")})-IF({fa}=1,N({c("cost")})-{c("cumd")},0),2),0)'),
            'gk': f'=IF(AND({c("ok")}=1,{c("di")}>=1,{c("di")}<={N_MON}),({c("bk_i")}*100+{LF["o3"]})*100+{c("di")},0)',
            'cnt': f'=IF({c("ok")}=1,{("MAX(" + prev + ")+1") if prev else "1"},0)',
            'accum': (f'=IF(OR({c("ok")}=0,{fa}=0),"",IF({c("di")}<=最后月序,{c("cumd")},{c("base")}+N({c("mdep")})*MAX(0,MIN({c("end")},最后月序)'
                      f'-{c("s1")}+1)+IF(AND({c("adjm")}>0,{c("adjm")}<=最后月序),{c("adj")},0)))'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{tr(a)}=""', '缺编号／车牌'),
                (f'{c("first")}=0', '编号重复（只认第一个）'),
                (f'{tr(c("kind"))}=""', '类型没选'),
                (f'{c("kind_i")}=0', '类型只选 ' + '、'.join(CL_KINDS)),
                (f'{c("bk_i")}=0', '版块没填'),
                (f'{c("bk_i")}<0', '版块要填 ④ 的版块名称或「公共」'),
                (f'{c("own_i")}=0', '归属只选 ' + '、'.join(CL_OWNS)),
                (f'NOT({numok(c("cost"), c("pre"), c("damt"))})', '原值、开账前已提、处置价款要填数字'),
                (f'AND({fa}=1,NOT(ISNUMBER({c("buy")})))', '有原值要填购置日期（要填日期）'),
                (f'AND({fa}=1,N({c("months")})<=0)', '缺折旧月数'),
                (f'AND({fa}=1,OR(N({rate})<0,N({rate})>=1))', '残值率填 0～1 之间（5% 填 5%）'),
                (f'AND({tr(c("disp"))}<>"",NOT(ISNUMBER({c("disp")})))', DATE_BAD),
                (f'AND({fa}=1,ISNUMBER({c("disp")}),N({c("disp")})<N({c("buy")}))', '处置日期早于购置日期'),
                (f'AND({fa}=1,{tr(c("pre"))}<>"",{c("acq")}>=1)', '开账以后买的，开账前已提折旧不用填'),
                (f'AND(ISNUMBER({c("disp")}),{c("di")}>{N_MON})', MON_MSG),
                (f'{c("di")}<1', '（开账前已处置，不计）'),
                (f'AND(N({c("damt")})<>0,NOT(ISNUMBER({c("disp")})))', '注意：填了处置价款，没填处置日期（不算）'),
                (f'AND({fa}=1,{c("own_i")}>1)', '注意：挂靠、租入的一般不填原值（填了会算折旧）'),
                (f'AND({fa}=0,{tr(c("pre"))}<>"")', '注意：没填原值，开账前已提不算'),
            ], empty_if=f'AND({empty},N({c("cost")})=0)'),
        }
        put(ws, r, C, f, CL_HIDDEN, {'mdep': MONEY_Z, 'accum': MONEY, 'cap': MONEY, 'base': MONEY, 'adj': MONEY, 'cumd': MONEY, 'onet': MONEY,
                                    'gain': MONEY, 'gk': '0'})
    finish(ws, C, CL_HIDDEN, C['tip'], CL1, last)
    dv(ws, ','.join(CL_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{CL1}')
    dv(ws, '=L_版块', f'{C["bk"]}{R0}:{C["bk"]}{CL1}')
    dv(ws, ','.join(CL_OWNS), f'{C["own"]}{R0}:{C["own"]}{CL1}')


# ===================================================================== 矿产品
def _ml(ws):
    C = MLc
    fm = {'q0': QTY, 'a0': MONEY, 'ref': MONEY, 'code': TEXT}
    last = list_sheet(ws, ML_SPEC, C, ML_INPUT, ML_HIDDEN, ML1, f'{CO} · 矿产品（品种：原煤、精煤、矿石、砂石…）',
                      '一个品种一行（同一个品种不同热值、品位要分开算成本的，分成两个品种）。期初数量、期初金额填开账那天堆场里的。采购入库、销售出库、库存盘点填编码或名称。'
                      '成本按每个品种每月一次加权平均（报表本算）；参考成本单价＝没有库存、那个月也没进货就出库时用的单价（可以不填）。当前数量＝最后一次盘点的实盘'
                      '（没盘过＝期初）＋以后的入库－出库。',
                      {'code': 10, 'name': 18, 'spec': 18, 'unit': 7, 'q0': 13, 'a0': 15, 'ref': 13, 'note': 18, 'qnow': 13, 'tip': 34},
                      'C4', TAB_ORANGE, note_h=58, hdr_h=58, fmts=fm)
    for r in range(R0, ML1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        nums = numok(c('q0'), c('a0'), c('ref'))
        lc = c('lc')
        prev = f'${C["cnt"]}${R0}:{C["cnt"]}{r - 1}' if r > R0 else None
        f = {
            'key': f'=IF({tr(c("code"))}="","",{skey(c("code"))})',
            'nk': f'=IF({tr(a)}="","",{tr(a)})',
            'first': (f'=IF({c("nk")}="",0,IF(AND(MATCH({esc(c("nk"))},${C["nk"]}${R0}:${C["nk"]}${ML1},0)={j},'
                      f'OR({c("key")}="",MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${ML1},0)={j})),1,0))'),
            'ok': f'=IF(AND({c("nk")}<>"",NOT({wild(a)}),{c("first")}=1,{nums}),1,0)',
            'cnt': f'=IF({c("ok")}=1,{("MAX(" + prev + ")+1") if prev else "1"},0)',
            'lc': f'=IF({c("ok")}=0,0,_xlfn.MAXIFS({pd_("mi")},{pd_("j")},{j},{pd_("ok")},1))',
            'qnow': (f'=IF({c("ok")}=0,"",IF({lc}>0,SUMIFS({pd_("count")},{pd_("j")},{j},{pd_("mi")},{lc},{pd_("ok")},1),N({c("q0")}))'
                     f'+SUMIFS({cg_("qty")},{cg_("j")},{j},{cg_("ok")},1,{cg_("mi")},">"&{lc})'
                     f'-SUMIFS({xs_("qty")},{xs_("j")},{j},{xs_("ok")},1,{xs_("mi")},">"&{lc}))'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'AND({c("nk")}<>"",MATCH({esc(c("nk"))},${C["nk"]}${R0}:${C["nk"]}${ML1},0)<>{j})', '品种名称重复（只认第一个）'),
                (f'{c("first")}=0', '编码重复（只认第一个）'),
                (f'NOT({nums})', '期初数量、金额、参考成本单价要填数字'),
                (f'AND(N({c("q0")})=0,N({c("a0")})<>0)', '注意：期初数量是 0，期初金额不是 0'),
                (f'AND({c("ok")}=1,N({c("qnow")})<-0.0001)', '注意：当前数量是负数（卖的比进的多，查一下采购入库有没有漏记）'),
            ], empty_if=f'AND({tr(a)}="",{tr(c("code"))}="")'),
        }
        put(ws, r, C, f, ML_HIDDEN, {'qnow': QTY})
    finish(ws, C, ML_HIDDEN, C['tip'], ML1, last)
