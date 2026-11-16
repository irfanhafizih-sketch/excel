"""Build 商砼-1_录入本.xlsx (entry book) for a ready-mixed concrete plant (搅拌站：配好砂石水泥外加剂，用罐车卖给工地):
填写说明, 基础资料 (① 设置, ② 资金账户, ③ 收支类别, ④ 泵送方式), 往来单位, 工程项目, 价格表, 原材料, 配合比, 车辆, 员工,
固定资产, 长期待摊 (this file), 发货汇总, 采购入库, 原材料盘点, 车辆月报 (entryst2), 工资表, 资金流水, 费用登记, 应收调整,
期初余额 (entryst3). The report book (商砼-2) adds everything up for the month picked on its 首页 (单方成本、项目毛利、
应收垫资、利润表、资产负债表…).
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金流水: the money still counts in the account, the
row goes to 待查 until it is fixed)."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebasest import *
from presetsst import *
import guidest
import entryst2
import entryst3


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
    _jg(s[JG])
    _ml(s[ML])
    _pb(s[PB])
    _cl(s[CLV])
    _yg(s[YG])
    _gdzc(s[GZC])
    _tx(s[TX])
    entryst2.build_fh(s[FH])
    entryst2.build_cg(s[CG])
    entryst2.build_pd(s[PD])
    entryst2.build_cy(s[CY])
    entryst3.build_gz(s[GZ])
    entryst3.build_zj(s[ZJ])
    entryst3.build_fy(s[FY])
    entryst3.build_tz(s[TZ])
    entryst3.build_qc(s[QC])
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
        '类别归属码': rng(JC, JCh['catgs'], CAT0, CAT1), '类别性质码': rng(JC, JCh['catnat'], CAT0, CAT1),
        '类别第一个': rng(JC, JCh['catfirst'], CAT0, CAT1),
        '泵送方式': rng(JC, PMc['name'], PM0, PM1), '泵送标记': rng(JC, JCh['pmflag'], PM0, PM1),
        '泵送默认价': rng(JC, PMc['price'], PM0, PM1), '泵送第一个': rng(JC, JCh['pmfirst'], PM0, PM1),
        '泵送累计': rng(JC, JCh['pmcnt'], PM0, PM1),
        '单位': rng(DW, DWc['name'], R0, DW1), '单位有效': rng(DW, DWc['ok'], R0, DW1), '单位类型码': rng(DW, DWc['type_i'], R0, DW1),
        '项目': rng(XM, XMc['name'], R0, XM1), '项目有效': rng(XM, XMc['ok'], R0, XM1), '项目客户序': rng(XM, XMc['cust_i'], R0, XM1),
        '项目运距': rng(XM, XMc['km_u'], R0, XM1), '项目超距': rng(XM, XMc['over_u'], R0, XM1), '项目状态码': rng(XM, XMc['state_i'], R0, XM1),
        '价格键': rng(JG, JGc['key'], R0, JG1), '价格单价': rng(JG, JGc['price'], R0, JG1),
        '材料名称': rng(ML, MLc['name'], R0, ML1), '材料编码键': rng(ML, MLc['key'], R0, ML1), '材料名键': rng(ML, MLc['nk'], R0, ML1),
        '材料有效': rng(ML, MLc['ok'], R0, ML1), '材料公斤': rng(ML, MLc['kg'], R0, ML1), '材料换算': rng(ML, MLc['conv_u'], R0, ML1),
        '材料单位': rng(ML, MLc['unit'], R0, ML1), '材料采购单位': rng(ML, MLc['punit'], R0, ML1),
        '产品': rng(PB, PBc['name'], R0, PB1), '产品有效': rng(PB, PBc['ok'], R0, PB1), '产品默认价': rng(PB, PBc['price'], R0, PB1),
        '产品累计': rng(PB, PBc['cnt'], R0, PB1), '产品合计': rng(PB, PBc['tot'], R0, PB1),
        '车号': rng(CLV, CLc['no'], R0, CL1), '车辆键': rng(CLV, CLc['key'], R0, CL1), '车辆有效': rng(CLV, CLc['ok'], R0, CL1),
        '车辆司机序': rng(CLV, CLc['drv_i'], R0, CL1), '车辆类型码': rng(CLV, CLc['kind_i'], R0, CL1),
        '车辆归属码': rng(CLV, CLc['own_i'], R0, CL1),
        '员工': rng(YG, YGc['name'], R0, YG1), '员工有效': rng(YG, YGc['ok'], R0, YG1), '员工归属码': rng(YG, YGc['use_i'], R0, YG1),
        '员工归属': rng(YG, YGc['use'], R0, YG1), '员工基本': rng(YG, YGc['base'], R0, YG1), '员工补贴': rng(YG, YGc['allow'], R0, YG1),
        '员工个人社保': rng(YG, YGc['soc_p'], R0, YG1), '员工公司社保': rng(YG, YGc['soc_c'], R0, YG1),
        '员工计件码': rng(YG, YGc['pm_i'], R0, YG1), '员工计件单价': rng(YG, YGc['prate'], R0, YG1),
        '资产键': rng(GZC, GDc['key'], R0, GZC1), '资产有效': rng(GZC, GDc['ok'], R0, GZC1), '资产新': rng(GZC, GDc['isnew'], R0, GZC1),
        '待摊键': rng(TX, TXc['key'], R0, TX1), '待摊有效': rng(TX, TXc['ok'], R0, TX1), '待摊新': rng(TX, TXc['isnew'], R0, TX1)})

    def dyn(sh, c, r0, r1, how='"?*"'):
        cnt = f'COUNTIF({q(sh)}${c}${r0}:${c}${r1},{how})' if how != 'A' else f'COUNTA({q(sh)}${c}${r0}:${c}${r1})'
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_泵送': dyn(JC, PMc['name'], PM0, PM1), 'L_单位': dyn(DW, DWc['name'], R0, DW1),
                  'L_项目': dyn(XM, XMc['name'], R0, XM1), 'L_材料': dyn(ML, MLc['name'], R0, ML1),
                  'L_产品': dyn(PB, PBc['name'], R0, PB1), 'L_车号': dyn(CLV, CLc['no'], R0, CL1, 'A'),
                  'L_员工': dyn(YG, YGc['name'], R0, YG1),
                  'L_价目': (f"OFFSET({q(JC)}${LISTc}$5,0,0,MAX(1,MAX({rng(PB, PBc['cnt'], R0, PB1)})"
                            f"+MAX({rng(JC, JCh['pmcnt'], PM0, PM1)})),1)")})
    for k, v in names.items():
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
    for head_, body in guidest.ENTRY_GUIDE:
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
        alts = [name_] + (USE_ALIAS.get(code_, []) if code_ <= 3 else []) + (['其他收益'] if code_ == 12 else [])
        cond = 'OR(' + ','.join(f'{tr(gtxt)}="{x}"' for x in alts) + ')'
        chain = f'IF({cond},{code_},{chain})'
    return chain


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'V')
    note(ws, '淡黄格手填、灰格自动、淡绿格是默认值（可以改）。先填开账日期（从这一天开始用这套账，最好是月初 1 号）。① 设置：基础运距和超距加价（工程项目的'
             '超距加价按这个算）、运输成本按方公里还是方量分到项目、运距分析的分段。② 资金账户：银行、现金、微信、承兑汇票、老板个人卡都在这里，期初余额填开账那天的。'
             '③ 收支类别的「类型」决定资金流水怎么记；「费用」要选归属（生产（搅拌站）、运输（罐车）、泵送（泵车）是营业成本，管理费用以下进利润表）和性质'
             '（人工、燃料动力、维修配件、折旧摊销、外雇、其他：单方成本按性质列）。④ 泵送方式：汽车泵、车载泵、地泵…泵送单价（价格表没有的时候用）。',
         'V', height=78)
    ws.freeze_panes = 'A5'
    need = {}

    def want(row, h):
        need[row] = max(need.get(row, 0), h)
    widths(ws, {'A': 46, 'B': 16, 'C': 2, 'D': 16, 'E': 9, 'F': 15, 'G': 26, 'H': 16, 'I': 30, 'J': 2, 'K': 20, 'L': 11, 'M': 16,
                'N': 18, 'O': 38, 'P': 30, 'Q': 2, 'R': 12, 'S': 10, 'T': 12, 'U': 22, 'V': 26, 'W': 2})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k == 'open' else RATE if k == 'fa_salv' else None)
        want(row, 32)
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(TR_BASES), f'B{SET["tr_basis"]}')
    b = lambda k: f'$B${SET[k]}'
    dates = [f'_xlfn.MAXIFS({rr("date_u")},{rr("mi")},">0")' for rr in (fh_, cg_, pd_, zj_, fy_, tz_)]
    dates += [f'_xlfn.MAXIFS({cy_("month")},{cy_("mi")},">0")', f'_xlfn.MAXIFS({gz_("month")},{gz_("mi")},">0")']
    rt = lambda k, d: f'IF({rate_of(b(k))}="",{d},{rate_of(b(k))})'
    band = lambda k, d: f'=IF(ISNUMBER({b(k)}),MAX(0,{b(k)}),{d})'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
               ('基础运距', f'=IF(ISNUMBER({b("base_km")}),MAX(0,{b("base_km")}),0)', '0.##'),
               ('超距单价', f'=IF(ISNUMBER({b("over_rate")}),MAX(0,{b("over_rate")}),0)', '0.##'),
               ('运输依据码', f'=IF({tr(b("tr_basis"))}="方量",2,1)', INT),
               ('固资残值率', '=' + rt('fa_salv', 0.05), '0.0000'),
               ('最后记录日', f'=MAX(${HC}$5,{",".join(dates)})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(f"${HC}$10", f"${HC}$5")}))', INT),
               ('分段1', band('band1', 10), '0.##'), ('分段2', band('band2', 20), '0.##'),
               ('分段3', band('band3', 30), '0.##'), ('分段4', band('band4', 40), '0.##')]
    assert [h[0] for h in helpers] == HC_ITEMS
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    bands = [b(f'band{k}') for k in range(1, 5)]
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'AND(ISNUMBER({b("open")}),DAY(N({b("open")}))<>1)', '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
            (f'NOT({numok(b("base_km"), b("over_rate"), *bands)})', '基础运距、超距加价、运距分段要填数字'),
            (f'AND({tr(b("tr_basis"))}<>"",{code_of(b("tr_basis"), TR_BASES)}=0)', '运输成本分到项目只选 ' + '、'.join(TR_BASES)),
            (f'AND({tr(b("fa_salv"))}<>"",{rate_of(b("fa_salv"))}="")', '固定资产残值率要填数字（5% 这样）'),
            (f'NOT(AND(${HC}$12<${HC}$13,${HC}$13<${HC}$14,${HC}$14<${HC}$15))', '运距分段要从小到大（10、20、30、40 这样）')]
    last_set = max(SET.values())
    c = auto(ws, last_set + 1, 'A', codechain(tips), None)
    c.font = F_WARN
    cf_bad(ws, f'A{last_set + 1}', f'LEN($A${last_set + 1})>0')
    # ② 资金账户
    section(ws, 3, '② 资金账户（最多 20 个：银行、现金、微信、承兑汇票、个人卡…）', 'D')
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
    section(ws, 3, '③ 收支类别（资金流水、费用登记分类用；类型决定怎么记）', 'K')
    heads(ws, 4, 'K', ['收支类别★', '类型★', '归属／利润表项目\n（费用、其他收入才选）', '性质\n（营业成本的才选）', '说明', '提示'], height=36)
    for i in range(CAT0, CAT1 + 1):
        p = CATEGORIES[i - CAT0] if i - CAT0 < len(CATEGORIES) else (None,) * 5
        for k, v in zip(('name', 'type', 'gs', 'nat', 'note'), p):
            cc = inp(ws, i, CATc[k], v or None)
            if k == 'note':
                cc.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        j = i - CAT0 + 1
        ty, gs = f'{JCh["cattype"]}{i}', f'{JCh["catgs"]}{i}'
        gtxt = f'{CATc["gs"]}{i}'
        helper(ws, i, JCh['cattype'], f'=IF({tr(a)}="",0,{code_of(CATc["type"] + str(i), CAT_TYPES)})', INT)
        helper(ws, i, JCh['catgs'], f'=IF(OR({ty}={CT["费用"]},{ty}={CT["其他收入"]}),{_gs_chain(gtxt)},0)', INT)
        ncode = code_of(CATc["nat"] + str(i), NATURES, NAT_ALIAS)
        helper(ws, i, JCh['catnat'], f'=IF({ty}={CT["费用"]},IF({ncode}=0,{N_NAT},{ncode}),0)', INT)
        helper(ws, i, JCh['catfirst'], f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},0)={j},1,0))', INT)
        nat_txt = tr(f'{CATc["nat"]}{i}')
        exp_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_EXP) + ')'
        inc_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_INC) + ')'
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{JCh["catfirst"]}{i}=0', '类别重复（只认第一个）'),
            (f'{ty}=0', '类型要选（' + '、'.join(CAT_TYPES) + '）'),
            (f'AND({ty}={CT["费用"]},NOT({exp_ok}))', '「费用」要选归属（生产、运输、泵送、管理费用、销售费用、财务费用…）'),
            (f'AND({ty}={CT["其他收入"]},NOT({inc_ok}))', '「其他收入」要选 其他收益（补贴）、营业外收入、其他业务收入 或 财务费用（利息收入）'),
            (f'AND({ty}={CT["费用"]},{nat_txt}<>"",{ncode}=0)', '性质只选 ' + '、'.join(NATURES)),
            (f'AND({ty}<>{CT["费用"]},{ty}<>{CT["其他收入"]},{tr(gtxt)}<>"")', '注意：只有「费用」「其他收入」才用归属（这个不算）'),
            (f'AND({ty}={CT["费用"]},{gs}>=1,{gs}<=3,{nat_txt}="")', '注意：性质没选（算「其他」）'),
        ], empty_if=f'{tr(a)}=""'))
        want(i, 18 if not p[4] or len(p[4]) <= 18 else 30 if len(p[4]) <= 36 else 44)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(GS_LIST), f'{CATc["gs"]}{CAT0}:{CATc["gs"]}{CAT1}')
    dv(ws, ','.join(NATURES), f'{CATc["nat"]}{CAT0}:{CATc["nat"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    # ④ 泵送方式
    section(ws, 3, '④ 泵送方式（发货汇总选；泵送单价价格表没有的时候用这里的）', 'R')
    heads(ws, 4, 'R', ['泵送方式★', '泵不泵送\n（空＝泵送）', '默认泵送单价\n（元／方）', '说明', '提示'], height=36)
    for i in range(PM0, PM1 + 1):
        p = PUMPS[i - PM0] if i - PM0 < len(PUMPS) else (None,) * 4
        inp(ws, i, PMc['name'], p[0])
        inp(ws, i, PMc['pumped'], p[1])
        inp(ws, i, PMc['price'], p[2], MONEY)
        cc = inp(ws, i, PMc['note'], p[3] or None)
        cc.alignment = A_WRAP
        a = f'{PMc["name"]}{i}'
        j = i - PM0 + 1
        pf = f'{PMc["pumped"]}{i}'
        helper(ws, i, JCh['pmflag'], f'=IF({tr(a)}="",0,IF({tr(pf)}="不泵送",0,1))', INT)
        helper(ws, i, JCh['pmfirst'], f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${PMc["name"]}${PM0}:${PMc["name"]}${PM1},0)={j},1,0))', INT)
        prev = f'${JCh["pmcnt"]}${PM0}:{JCh["pmcnt"]}{i - 1}' if i > PM0 else None
        helper(ws, i, JCh['pmcnt'], f'=IF(AND({tr(a)}<>"",{JCh["pmfirst"]}{i}=1),{("MAX(" + prev + ")+1") if prev else "1"},0)', INT)
        auto(ws, i, PMc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{JCh["pmfirst"]}{i}=0', '泵送方式重复（只认第一个）'),
            (f'AND({tr(pf)}<>"",{tr(pf)}<>"泵送",{tr(pf)}<>"不泵送")', '泵不泵送只填 泵送 或 不泵送'),
            (f'NOT({numok(f"{PMc["price"]}{i}")})', '默认泵送单价要填数字'),
            (f'AND({tr(a)}<>"",ISNUMBER(MATCH({esc(tr(a))},产品,0)))', '注意：名字跟【配合比】的强度等级一样（价格表会当成强度等级）'),
        ], empty_if=f'{tr(a)}=""'))
        want(i, 18 if not p[3] or len(p[3]) <= 10 else 30)
    dv(ws, '泵送,不泵送', f'{PMc["pumped"]}{PM0}:{PMc["pumped"]}{PM1}')
    tip_rules(ws, PMc['tip'], PM0, PM1)
    # 价格表的下拉（隐藏：配合比的强度等级接着泵送方式）
    helper(ws, 4, LISTc, '价目清单')
    npb = f'MAX({rng(PB, PBc["cnt"], R0, PB1)})'
    for i in range(1, N_PR + N_PM + 1):
        helper(ws, 4 + i, LISTc, (f'=IF({i}<={npb},IFERROR(INDEX(产品,MATCH({i},产品累计,0))&"",""),'
                                  f'IFERROR(INDEX(泵送方式,MATCH({i}-{npb},泵送累计,0))&"",""))'), GEN)
    want(4, 44)
    for row, h in need.items():
        ws.row_dimensions[row].height = h
    for c_ in [HC, LISTc] + list(JCh.values()):
        ws.column_dimensions[c_].hidden = True


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    fm = {'ap0': MONEY, 'o0': MONEY}
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（客户、供应商、员工、个人…）',
                      '每个单位一行。客户（施工单位、开发商）：货款按【工程项目】一个工地一个工地算（期初应收也填在工程项目），这里的货款余额是他所有工地加起来、'
                      '再减没填项目的收款。供应商（水泥厂、砂石料场、外加剂厂、外雇车队、泵车、修理厂…）：采购入库、费用登记记应付，资金流水「付供应商款」冲；期初应付填开账那天欠的'
                      '（预付填负数）。押金、借支这种填期初其他往来。名称不要有 * ? ~。',
                      {'name': 24, 'type': 9, 'ap0': 15, 'o0': 15, 'contact': 10, 'phone': 13, 'note': 20, 'h': 16, 'o': 15,
                       'tip': 34}, 'B4', TAB_BLUE, note_h=58, hdr_h=58, fmts=fm)
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        h = (f'-N({c("ap0")})+SUMIFS({xm_("ar0")},{xm_("cust_i")},{j},{xm_("ok")},1)+SUMIFS({fh_("amt")},{fh_("c")},{j},{fh_("ok")},1)'
             f'-SUMIFS({tz_("ar")},{tz_("c")},{j})+SUMIFS({tz_("ap")},{tz_("p_i")},{j})'
             f'-SUMIFS({zj_("net")},{zj_("hu")},{j},{zj_("eff")},{CT["收客户款"]})-SUMIFS({zj_("net")},{zj_("hu")},{j},{zj_("eff")},{CT["付供应商款"]})'
             f'-SUMIFS({cg_("amt")},{cg_("sp")},{j},{cg_("ok")},1)-SUMIFS({fy_("ae")},{fy_("p_i")},{j},{fy_("ok")},1)')
        f = {
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${DW1},0)={j},1,0))',
            'type_i': f'=IF({tr(a)}="",0,{code_of(c("type"), DW_TYPES)})',
            'ok': f'=IF(AND({tr(a)}<>"",NOT({wild(a)}),{c("first")}=1,{c("type_i")}>0,{numok(c("ap0"), c("o0"))}),1,0)',
            'h': f'=IF({c("ok")}=0,"",ROUND({h},2))',
            'o': f'=IF({c("ok")}=0,"",ROUND(N({c("o0")})-SUMIFS({zj_("net")},{zj_("hu")},{j},{zj_("eff")},{CT["往来款"]}),2))',
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '名称重复（只认第一个）'),
                (f'{tr(c("type"))}=""', '类型没选（客户、供应商、员工、个人、其他）'),
                (f'{c("type_i")}=0', '类型只选 ' + '、'.join(DW_TYPES)),
                (f'NOT({numok(c("ap0"), c("o0"))})', '期初金额要填数字'),
                (f'AND({c("type_i")}=1,N({c("ap0")})<>0)', '注意：客户的期初应收填在【工程项目】（这里的期初应付是欠他的）'),
            ], empty_if=f'{tr(a)}=""'),
        }
        put(ws, r, C, f, DW_HIDDEN, {'h': MONEY, 'o': MONEY})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')


# ===================================================================== 工程项目
def _xm(ws):
    C = XMc
    fm = {'km': '0.##', 'over': MONEY, 'ratio': RATE, 'days': INT, 'limit': MONEY, 'ar0': MONEY, 'pre': MONEY}
    last = list_sheet(ws, XM_SPEC, C, XM_INPUT + XM_CALC, XM_HIDDEN, XM1, f'{CO} · 工程项目（一个工地一行；货款、垫资、回款按项目追）',
                      '每个工地（合同）一行：客户（【往来单位】里的施工单位、开发商）、运距（搅拌站到工地的公里数：发货汇总带出来，超过基础运距的按超距加价收钱；'
                      '运输成本按方公里分到项目）。付款比例＝合同约定每个月付送货额的几成（例如 70%，剩下的完工结算再付），账期＝送货以后几天付；按这个算逾期。'
                      '信用额度＝这个工地最多垫资多少（欠款超过有提示）。开账那天工地已经欠的填期初应收；开账前累计供货金额（可以不填）用来算回款率。'
                      '右边灰格是记到最后的累计数。',
                      {'name': 22, 'cust': 18, 'addr': 16, 'km': 8, 'over': 11, 'ratio': 11, 'days': 9, 'limit': 15, 'ar0': 15, 'pre': 15,
                       'state': 9, 'note': 14, 'vol': 12, 'rev': 16, 'got': 16, 'bal': 16, 'rate': 9, 'tip': 36}, 'B4', TAB_BLUE,
                      note_h=72, hdr_h=72, fmts=fm)
    for r in range(R0, XM1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        calc_cell(ws, r, C['over'], (f'=IF({tr(a)}="","",IF(AND(基础运距>0,N({c("km")})>基础运距),'
                                     f'ROUND((N({c("km")})-基础运距)*超距单价,2),0))'), MONEY)
        nums = numok(c('km'), c('over'), c('days'), c('limit'), c('ar0'), c('pre'))
        rt = rate_of(c('ratio'))
        f = {
            'key': f'=IF({tr(a)}="","",{tr(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${XM1},0)={j},1,0))',
            'cust_i': '=' + idx(c('cust'), '单位'),
            'km_u': f'=MAX(0,N({c("km")}))',
            'over_u': f'=N({c("over")})',
            'ratio_u': f'=IF({tr(c("ratio"))}="",1,IF({rt}="",1,{rt}))',
            'days_u': f'=IF(ISNUMBER({c("days")}),MAX(0,INT({c("days")})),30)',
            'state_i': f'=IF({tr(c("state"))}="",1,{code_of(c("state"), XM_STATES)})',
            'ok': (f'=IF(AND({c("key")}<>"",NOT({wild(a)}),{c("first")}=1,{pv(c("cust_i"))},{nums},'
                   f'OR({tr(c("ratio"))}="",AND({rt}<>"",N({rt})>0,N({rt})<=1)),{c("state_i")}>0),1,0)'),
            'vol': f'=IF({c("ok")}=0,"",SUMIFS({fh_("vol")},{fh_("x")},{j},{fh_("ok")},1))',
            'rev': f'=IF({c("ok")}=0,"",SUMIFS({fh_("amt")},{fh_("x")},{j},{fh_("ok")},1))',
            'adj': f'=IF({c("ok")}=0,0,SUMIFS({tz_("ar")},{tz_("x")},{j}))',
            'got': f'=IF({c("ok")}=0,"",SUMIFS({zj_("net")},{zj_("x")},{j},{zj_("eff")},{CT["收客户款"]}))',
            'bal': f'=IF({c("ok")}=0,"",ROUND(N({c("ar0")})+N({c("rev")})-{c("adj")}-N({c("got")}),2))',
            'rate': (f'=IF({c("ok")}=0,"",IFERROR((IF(N({c("pre")})>0,N({c("pre")})-N({c("ar0")}),0)+N({c("got")}))'
                     f'/(IF(N({c("pre")})>0,N({c("pre")}),N({c("ar0")}))+N({c("rev")})-{c("adj")}),""))'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '项目名称重复（只认第一个）'),
                (f'{tr(c("cust"))}=""', '客户没填（往来单位）'),
                (f'{c("cust_i")}=0', '客户不在【往来单位】表'),
                (f'NOT({pv(c("cust_i"))})', '【往来单位】表这个客户那一行有问题'),
                (f'NOT({nums})', '运距、超距加价、账期、信用额度、期初要填数字'),
                (f'AND({tr(c("ratio"))}<>"",OR({rt}="",N({rt})<=0,N({rt})>1))', '付款比例填 0～100% 之间（70% 这样）'),
                (f'{c("state_i")}=0', '状态只选 ' + '、'.join(XM_STATES)),
                (f'INDEX(单位类型码,MAX(1,{c("cust_i")}))<>1', '注意：这个单位的类型不是客户'),
                (f'AND(N({c("limit")})>0,N({c("bal")})>N({c("limit")}))', '注意：欠款超过信用额度（垫资上限）'),
                (f'AND(N({c("limit")})>0,N({c("bal")})>N({c("limit")})*0.8)', '注意：欠款到了信用额度的八成'),
                (f'AND(N({c("km")})=0,运输依据码=1)', '注意：没填运距（运输成本按方公里分不到这个项目）'),
            ], empty_if=f'AND({tr(a)}="",{tr(c("cust"))}="")'),
        }
        put(ws, r, C, f, XM_HIDDEN, {'vol': VOLF, 'rev': MONEY, 'got': MONEY, 'bal': MONEY, 'rate': PCT, 'km_u': '0.##', 'over_u': MONEY,
                                    'ratio_u': '0.00', 'adj': MONEY})
    finish(ws, C, XM_HIDDEN, C['tip'], XM1, last)
    dv(ws, '=L_单位', f'{C["cust"]}{R0}:{C["cust"]}{XM1}', warn=True)
    dv(ws, ','.join(XM_STATES), f'{C["state"]}{R0}:{C["state"]}{XM1}')


# ===================================================================== 价格表
def _jg(ws):
    C = JGc
    last = list_sheet(ws, JG_SPEC, C, JG_INPUT, JG_HIDDEN, JG1, f'{CO} · 价格表（强度等级、泵送的单价；起用日期以后用这个价）',
                      '每次定价、调价记一行：起用日期、项目（这个工地专用的价；空着＝所有项目）、强度等级或泵送方式、单价（元／方）。发货汇总的单价（淡绿）＝这个项目、'
                      '这一天以前最近的那一行；没有这个项目的就用所有项目的；再没有用【配合比】的默认单价（泵送用【基础资料】④ 的默认泵送单价）。'
                      '同一个项目、同一个等级、同一天两个价只认上面那个。',
                      {'date': 15, 'proj': 22, 'item': 18, 'price': 12, 'note': 22, 'tip': 36}, 'A4', TAB_BLUE, note_h=58, hdr_h=44,
                      fmts={'date': DATE_CN, 'price': MONEY})
    for r in range(R0, JG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        x, o = c('x'), c('o')
        content = f'OR({tr(c("date"))}<>"",{tr(c("proj"))}<>"",{tr(c("item"))}<>"",{tr(c("price"))}<>"")'
        pb_ = f'IF({tr(c("item"))}="",0,IFERROR(MATCH({esc(tr(c("item")))},产品,0),0))'
        pm_ = f'IF({tr(c("item"))}="",0,IFERROR(MATCH({esc(tr(c("item")))},泵送方式,0),0))'
        okc = (f'AND({c("date_u")}>0,{o}>0,OR({tr(c("proj"))}="",{xv(x)}),ISNUMBER({c("price")}),N({c("price")})>=0,'
               f'IF({o}<{JG_PM},{prv(o)},INDEX(泵送第一个,{o}-{JG_PM})=1))')
        prevk = (f'COUNTIF(${C["key"]}${R0}:{C["key"]}{r - 1},{c("key")})' if r > R0 else '0')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'x': f'=IF({tr(c("proj"))}="",0,{idx(c("proj"), "项目")})',
            'o': f'=IF({pb_}>0,{pb_},IF({pm_}>0,{JG_PM}+{pm_},0))',
            'ok': f'=IF({okc},1,0)',
            'key': f'=IF({c("ok")}=1,({x}*1000+{o})*100000+{c("date_u")},0)',
            'dup': f'=IF({c("key")}=0,0,IF({prevk}>0,1,0))',
            'tip': codechain([
                (f'AND({tr(c("date"))}<>"",{c("date_u")}=0)', DATE_BAD),
                (f'{c("date_u")}=0', '没填起用日期'),
                (f'AND({tr(c("proj"))}<>"",{x}=0)', '项目不在【工程项目】表'),
                (f'AND({tr(c("proj"))}<>"",NOT({xv(x)}))', '【工程项目】表这个项目那一行有问题'),
                (f'{tr(c("item"))}=""', '没填强度等级或泵送方式'),
                (f'{o}=0', '强度等级不在【配合比】、泵送方式不在【基础资料】④'),
                (f'IF({o}<{JG_PM},NOT({prv(o)}),FALSE)', '【配合比】这个强度等级那一行有问题'),
                (f'IF({o}>{JG_PM},INDEX(泵送第一个,MAX(1,{o}-{JG_PM}))<>1,FALSE)', '【基础资料】④ 这个泵送方式那一行有问题'),
                (f'NOT(ISNUMBER({c("price")}))', '单价要填数字'),
                (f'N({c("price")})<0', '单价不能是负数'),
                (f'{c("dup")}=1', '注意：同一个项目、同一个等级、同一天上面已经有一个价了（只认上面那个）'),
            ], empty_if=f'NOT({content})'),
        }
        put(ws, r, C, f, JG_HIDDEN, {'date_u': DATE, 'key': '0'})
    finish(ws, C, JG_HIDDEN, C['tip'], JG1, last)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{JG1}', warn=True)
    dv(ws, '=L_价目', f'{C["item"]}{R0}:{C["item"]}{JG1}', warn=True)


# ===================================================================== 原材料
def _ml(ws):
    C = MLc
    fm = {'conv': '0.####', 'kgu': '0.###', 'q0': QTY, 'a0': MONEY}
    last = list_sheet(ws, ML_SPEC, C, ML_INPUT, ML_HIDDEN, ML1, f'{CO} · 原材料（水泥、粉煤灰、矿粉、砂、石子、外加剂…）',
                      '每个品种一行（配合比第 3 行的材料名称要跟这里的名称一样）。库存单位是盘点用的单位（空＝吨）；采购单位不一样的（例如砂石按方买）填采购单位和换算'
                      '（1 采购单位＝几个库存单位；吨、公斤、斤之间自动换）。库存单位不是吨、公斤的（方、车），要填每个库存单位几公斤（配合比是公斤／方，理论消耗要换成库存单位）。'
                      '期初填开账那天料仓里的数量和金额。每个月一次加权平均算单价。',
                      {'code': 10, 'name': 14, 'cat': 9, 'spec': 12, 'unit': 9, 'punit': 10, 'conv': 11, 'kgu': 13, 'q0': 12, 'a0': 13,
                       'note': 18, 'tip': 36}, 'C4', TAB_BLUE, note_h=58, hdr_h=72, fmts=fm)
    for i, p in enumerate(MATERIALS):
        r = R0 + i
        for k, v in zip(('code', 'name', 'cat', 'spec', 'unit'), p):
            if v:
                ws[f'{C[k]}{r}'] = v
    for r in range(R0, ML1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        unit = f'IF({tr(c("unit"))}="","吨",{tr(c("unit"))})'
        f = {
            'key': f'=IF({tr(c("code"))}="","",{skey(c("code"))})',
            'nk': f'=IF({tr(a)}="","",{tr(a)})',
            'first': (f'=IF({tr(a)}="",0,IF(AND(MATCH({esc(tr(a))},${C["nk"]}${R0}:${C["nk"]}${ML1},0)={j},'
                      f'OR({c("key")}="",MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${ML1},0)={j})),1,0))'),
            'cat_i': f'=IF({tr(a)}="",0,{code_of(c("cat"), ML_CATS)})',
            'uf': f'={wfac(unit)}',
            'kg': f'=IF({c("uf")}>0,{c("uf")},N({c("kgu")}))',
            'conv_u': (f'=IF(AND(ISNUMBER({c("conv")}),N({c("conv")})>0),{c("conv")},IF({tr(c("punit"))}="",1,'
                       f'IF(AND({wfac(c("punit"))}>0,{c("uf")}>0),{wfac(c("punit"))}/{c("uf")},0)))'),
            'ok': (f'=IF(AND({tr(a)}<>"",NOT({wild(a)}),{c("first")}=1,{c("cat_i")}>0,{numok(c("conv"), c("kgu"), c("q0"), c("a0"))},'
                   f'{c("kg")}>0),1,0)'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'MATCH({esc(tr(a))},${C["nk"]}${R0}:${C["nk"]}${ML1},0)<>{j}', '名称重复（只认第一个）'),
                (f'AND({c("key")}<>"",MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${ML1},0)<>{j})', '编码重复（只认第一个）'),
                (f'{tr(c("cat"))}=""', '类别没选（' + '、'.join(ML_CATS) + '）'),
                (f'{c("cat_i")}=0', '类别只选 ' + '、'.join(ML_CATS)),
                (f'NOT({numok(c("conv"), c("kgu"), c("q0"), c("a0"))})', '换算、公斤数、期初数量金额要填数字'),
                (f'{c("kg")}<=0', '库存单位不是吨、公斤、斤，要填每个库存单位几公斤（理论消耗要换算）'),
                (f'AND({tr(c("punit"))}<>"",{c("conv_u")}=0)', '注意：填了采购单位要填换算（1 采购单位＝几个库存单位）'),
                (f'AND(N({c("q0")})<>0,N({c("a0")})=0)', '注意：有期初数量没有期初金额'),
            ], empty_if=f'AND({tr(a)}="",{tr(c("code"))}="")'),
        }
        put(ws, r, C, f, ML_HIDDEN, {'uf': '0.###', 'kg': '0.###', 'conv_u': '0.####'})
    finish(ws, C, ML_HIDDEN, C['tip'], ML1, last)
    dv(ws, ','.join(ML_CATS), f'{C["cat"]}{R0}:{C["cat"]}{ML1}')


# ===================================================================== 配合比
def _pb(ws):
    C = PBc
    slots = [f'm{s}' for s in range(1, N_MIX + 1)]
    fm = {'price': MONEY, **{k: '0.##' for k in slots}}
    w = {'name': 16, 'cat': 9, 'price': 12, 'note': 14, 'tot': 12, 'tip': 34, **{k: 10 for k in slots}}
    last = list_sheet(ws, PB_SPEC, C, PB_INPUT, PB_HIDDEN, PB1, f'{CO} · 配合比（一个强度等级一行：默认单价、每方材料用量）',
                      '第 3 行淡黄的「材料1～材料8」填材料名称（跟【原材料】的名称一样，例如 水泥、粉煤灰、矿粉、机制砂、碎石、减水剂；水这种不算成本的也可以写，'
                      '不在【原材料】的不算成本）。下面每个强度等级一行：默认单价（价格表没有的时候用）、每立方米每种材料用多少公斤。发货汇总的发货方量×这里的用量'
                      '＝理论消耗，按当月加权平均单价算原材料成本；月底盘点的差额是损耗（盘亏）。配合比改了，以前月份的理论消耗也跟着改；要保留以前的用量，'
                      '新加一个等级（例如 C30（冬季））。',
                      w, 'B4', TAB_BLUE, note_h=72, hdr_h=44, fmts=fm)
    for s, k in enumerate(slots):
        hc = inp(ws, 3, C[k])
        hc.value = PB_DEFAULT_MATS[s] or None
        hc.font = F_TOTAL
        hc.alignment = A_HEAD
    for i, p in enumerate(PRODUCTS):
        r = R0 + i
        ws[f'{C["name"]}{r}'] = p[0]
        ws[f'{C["cat"]}{r}'] = p[1]
        ws[f'{C["price"]}{r}'] = p[2]
        if p[3]:
            ws[f'{C["note"]}{r}'] = p[3]
        for s, v in enumerate(p[4:]):
            if v:
                ws[f'{C[slots[s]]}{r}'] = v
    # 隐藏行：每个材料栏是【原材料】第几个；下面一行看得见的提示
    tiprow = PB1 + 1
    ws.merge_cells(f'{C["name"]}{tiprow}:{C["note"]}{tiprow}')
    ws[f'{C["name"]}{tiprow}'] = '↑ 第 3 行的材料名称：不在【原材料】表的不算成本（水可以不管）'
    ws[f'{C["name"]}{tiprow}'].font = F_HELPER
    helper(ws, PB_IDX, C['name'], '材料序（别改）')
    for k in slots:
        hdr = f'{C[k]}$3'
        jf = item_one(hdr)
        helper(ws, PB_IDX, C[k], f'=IF({tr(hdr)}="",0,IF(AND({jf}>0,INDEX(材料有效,MAX(1,{jf}))=1),{jf},0))', INT)
        cc = auto(ws, tiprow, C[k], f'=IF({tr(hdr)}="","",IF({C[k]}${PB_IDX}>0,"✓","不在原材料表"))', None)
        cc.alignment = A_HEAD
        cc.font = F_HELPER
    cf_remind(ws, f'{C[slots[0]]}{tiprow}:{C[slots[-1]]}{tiprow}', f'{C[slots[0]]}{tiprow}="不在原材料表"')
    ws.row_dimensions[tiprow].height = 30
    ws.row_dimensions[PB_IDX].hidden = True
    for r in range(R0, PB1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        kgs = [c(k) for k in slots]
        nums = numok(c('price'), *kgs)
        unknown = 'OR(' + ','.join(f'AND(N({c(k)})<>0,{C[k]}${PB_IDX}=0,{tr(C[k] + "$3")}<>"水")' for k in slots) + ')'
        neg = 'OR(' + ','.join(f'N({c(k)})<0' for k in slots) + ')'
        prev = f'${C["cnt"]}${R0}:{C["cnt"]}{r - 1}' if r > R0 else None
        f = {
            'key': f'=IF({tr(a)}="","",{tr(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${PB1},0)={j},1,0))',
            'ok': f'=IF(AND({c("key")}<>"",NOT({wild(a)}),{c("first")}=1,{nums},NOT({neg}),N({c("price")})>=0),1,0)',
            'cnt': f'=IF({c("ok")}=1,{("MAX(" + prev + ")+1") if prev else "1"},0)',
            'tot': f'=IF({tr(a)}="","",SUM({c(slots[0])}:{c(slots[-1])}))',
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '名称重复（只认第一个）'),
                (f'NOT({nums})', '单价、材料用量要填数字'),
                (f'{neg}', '材料用量不能是负数'),
                (f'N({c("price")})<0', '单价不能是负数'),
                (f'N({c("tot")})=0', '注意：没填材料用量（理论材料成本算 0）'),
                (unknown, '注意：有材料不在【原材料】表（第 3 行的名称对不上，那一栏不算成本）'),
                (f'AND({tr(a)}<>"",ISNUMBER(MATCH({esc(tr(a))},泵送方式,0)))', '注意：名字跟泵送方式一样（价格表会当成强度等级）'),
            ], empty_if=f'{tr(a)}=""'),
        }
        put(ws, r, C, f, PB_HIDDEN, {'tot': '#,##0.##'})
    finish(ws, C, PB_HIDDEN, C['tip'], PB1, last)
    dv(ws, ','.join(PB_CATS), f'{C["cat"]}{R0}:{C["cat"]}{PB1}')
    dv(ws, '=L_材料', f'{C[slots[0]]}3:{C[slots[-1]]}3', warn=True)


# ===================================================================== 车辆
def _cl(ws):
    C = CLc
    last = list_sheet(ws, CL_SPEC, C, CL_INPUT, CL_HIDDEN, CL1, f'{CO} · 车辆（罐车、泵车、装载机）',
                      '每台车一行：车号（资金流水、费用登记、车辆月报、固定资产填这个）、类型、归属（自有／外雇）、默认司机（车辆月报带出来）。自有车的原值和折旧在'
                      '【固定资产】登记（车号填这里的）。车辆分析按车号算每台车的油费、维修、保险、折旧、计件工资和单方运输成本。',
                      {'no': 12, 'kind': 9, 'own': 9, 'cap': 9, 'vendor': 18, 'drv': 12, 'note': 20, 'tip': 34}, 'B4', TAB_BLUE,
                      note_h=44, hdr_h=44, fmts={'cap': '0.##'})
    for r in range(R0, CL1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('no')
        f = {
            'key': f'=IF({tr(a)}="","",{skey(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${CL1},0)={j},1,0))',
            'kind_i': f'=IF({tr(a)}="",0,{code_of(c("kind"), CL_KINDS)})',
            'own_i': f'=IF({tr(c("own"))}="",1,{code_of(c("own"), CL_OWNS)})',
            'vendor_i': '=' + idx(c('vendor'), '单位'),
            'drv_i': '=' + idx(c('drv'), '员工'),
            'ok': (f'=IF(AND({c("key")}<>"",NOT({wild(a)}),{c("first")}=1,{c("kind_i")}>0,{c("own_i")}>0,{numok(c("cap"))},'
                   f'OR({tr(c("vendor"))}="",{pv(c("vendor_i"))}),OR({tr(c("drv"))}="",{ev(c("drv_i"))})),1,0)'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '车号重复（只认第一个）'),
                (f'{tr(c("kind"))}=""', '类型没选（' + '、'.join(CL_KINDS) + '）'),
                (f'{c("kind_i")}=0', '类型只选 ' + '、'.join(CL_KINDS)),
                (f'{c("own_i")}=0', '归属只选 自有 或 外雇'),
                (f'NOT({numok(c("cap"))})', '容量要填数字'),
                (f'AND({tr(c("vendor"))}<>"",{c("vendor_i")}=0)', '外雇单位不在【往来单位】表'),
                (f'AND({tr(c("vendor"))}<>"",NOT({pv(c("vendor_i"))}))', '【往来单位】表这个单位那一行有问题'),
                (f'AND({tr(c("drv"))}<>"",{c("drv_i")}=0)', '默认司机不在【员工】表'),
                (f'AND({tr(c("drv"))}<>"",NOT({ev(c("drv_i"))}))', '【员工】表这个人那一行有问题'),
                (f'AND({c("own_i")}=2,{tr(c("vendor"))}="")', '注意：外雇车没填外雇单位'),
            ], empty_if=f'AND({tr(a)}="",{tr(c("kind"))}="")'),
        }
        put(ws, r, C, f, CL_HIDDEN)
    finish(ws, C, CL_HIDDEN, C['tip'], CL1, last)
    dv(ws, ','.join(CL_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{CL1}')
    dv(ws, ','.join(CL_OWNS), f'{C["own"]}{R0}:{C["own"]}{CL1}')
    dv(ws, '=L_单位', f'{C["vendor"]}{R0}:{C["vendor"]}{CL1}', warn=True)
    dv(ws, '=L_员工', f'{C["drv"]}{R0}:{C["drv"]}{CL1}', warn=True)


# ===================================================================== 员工
def _yg(ws):
    C = YGc
    fm = {'start': DATE_CN, 'end': DATE_CN, 'base': MONEY, 'allow': MONEY, 'soc_p': MONEY, 'soc_c': MONEY, 'prate': MONEY}
    last = list_sheet(ws, YG_SPEC, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} · 员工（工资表带出的默认值）',
                      '每个人一行。归属决定工资算到哪里：生产（搅拌站：操作员、铲车司机、试验员、质检）、运输（罐车司机）、泵送（泵车司机、泵工）、管理费用（站长、财务、'
                      '办公室）、销售费用（业务员）。计件方式：罐车司机按趟或按方（计件单价×车辆月报的趟数或方量＝计件工资，工资表自动带出来）。基本工资、补贴、社保在工资表'
                      '自动带出来（每个月可以改）。',
                      {'name': 11, 'post': 11, 'use': 14, 'pmode': 10, 'prate': 11, 'base': 11, 'allow': 10, 'soc_p': 10, 'soc_c': 10,
                       'state': 9, 'start': 15, 'end': 15, 'note': 16, 'tip': 32}, 'B4', TAB_BLUE, note_h=58, hdr_h=58, fmts=fm)
    for r in range(R0, YG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        pmc = code_of(c('pmode'), YG_MODES)
        f = {
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${YG1},0)={j},1,0))',
            'use_i': f'=IF({tr(a)}="",0,{code_of(c("use"), USES, USE_ALIAS)})',
            'pm_i': f'=IF({tr(c("pmode"))}="",0,IF({pmc}=3,0,IF({pmc}=0,-1,{pmc})))',
            'ok': (f'=IF(AND({tr(a)}<>"",NOT({wild(a)}),{c("first")}=1,{c("use_i")}>0,{c("pm_i")}>=0,'
                   f'{numok(c("prate"), c("base"), c("allow"), c("soc_p"), c("soc_c"))}),1,0)'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '姓名重复（只认第一个；同名的加个字区分）'),
                (f'{tr(c("use"))}=""', '归属没选（工资算到哪里）'),
                (f'{c("use_i")}=0', '归属只选 ' + '、'.join(USES)),
                (f'{c("pm_i")}<0', '计件方式只选 ' + '、'.join(YG_MODES)),
                (f'NOT({numok(c("prate"), c("base"), c("allow"), c("soc_p"), c("soc_c"))})', '计件单价、工资、社保要填数字'),
                (f'AND({c("pm_i")}>0,N({c("prate")})=0)', '注意：计件方式选了，没填计件单价'),
                (f'AND({optdate(c("start"))})', '注意：入职日期不是日期'),
            ], empty_if=f'{tr(a)}=""'),
        }
        put(ws, r, C, f, YG_HIDDEN)
    finish(ws, C, YG_HIDDEN, C['tip'], YG1, last)
    dv(ws, ','.join(USES), f'{C["use"]}{R0}:{C["use"]}{YG1}')
    dv(ws, ','.join(YG_MODES), f'{C["pmode"]}{R0}:{C["pmode"]}{YG1}')
    dv(ws, '在职,离职', f'{C["state"]}{R0}:{C["state"]}{YG1}')


# ===================================================================== 固定资产
def _gdzc(ws):
    C = GDc
    fm = {'buy': DATE_CN, 'cost': MONEY, 'salv': RATE, 'months': INT, 'pre': MONEY, 'disp': DATE_CN, 'damt': MONEY}
    last = list_sheet(ws, GD_SPEC, C, GD_INPUT + GD_CALC, GD_HIDDEN, GZC1, f'{CO} · 固定资产（搅拌设备、罐车、泵车、装载机、厂房…；每月自动折旧）',
                      '每项资产一行：归属决定折旧算到哪里（生产、运输、泵送是营业成本；管理费用、销售费用进利润表）；罐车、泵车填车号（车辆分析算得到每台车的折旧）。'
                      '购置的下个月开始提折旧，提满为止（最后一个月补尾差）；开账前已提的不填就按月数自动算。开账以后买的：付款在资金流水记「买设备、车辆、待摊」填资产编号'
                      '（原值－已付＝应付设备款）。卖掉或报废：填处置日期、处置价款（收钱也在资金流水记，填资产编号），利润表自动算处置损益。',
                      {'no': 10, 'name': 18, 'kind': 9, 'use': 14, 'veh': 11, 'buy': 15, 'cost': 13, 'salv': 9, 'months': 10, 'pre': 13,
                       'disp': 15, 'damt': 12, 'note': 14, 'mdep': 11, 'accum': 13, 'tip': 34}, 'C4', TAB_ORANGE, note_h=58, hdr_h=44, fmts=fm)
    for r in range(R0, GZC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('no')
        calc_cell(ws, r, C['salv'], f'=IF(AND({tr(a)}="",{tr(c("name"))}=""),"",固资残值率)', RATE)
        mo = '0'
        for kd, mm in reversed(list(GD_MONTHS.items())):
            mo = f'IF({tr(c("kind"))}="{kd}",{mm},{mo})'
        calc_cell(ws, r, C['months'], f'=IF(AND({tr(a)}="",{tr(c("name"))}=""),"",IF({tr(c("kind"))}="",60,{mo}))', INT)
        rate = f'IF({rate_of(c("salv"))}="",0,{rate_of(c("salv"))})'
        vk = esc(skey(c('veh')))
        f = {
            'key': f'=IF({tr(a)}="","",{skey(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${GZC1},0)={j},1,0))',
            'use_i': f'=IF({tr(c("name"))}="",0,{code_of(c("use"), USES, USE_ALIAS)})',
            'veh_i': f'=IF({tr(c("veh"))}="",0,IFERROR(MATCH({vk},车辆键,0),-1))',
            'acq': f'=IF(ISNUMBER({c("buy")}),{mon(c("buy"))},0)',
            'di': f'=IF(ISNUMBER({c("disp")}),{mon(c("disp"))},{FAR})',
            'ok': (f'=IF(AND({c("key")}<>"",{c("first")}=1,{tr(c("name"))}<>"",{c("use_i")}>0,ISNUMBER({c("buy")}),N({c("cost")})>0,'
                   f'N({c("months")})>0,N({rate})>=0,N({rate})<1,{numok(c("pre"), c("damt"))},{c("di")}>=1,{c("veh_i")}>=0,'
                   f'OR(NOT(ISNUMBER({c("disp")})),{c("disp")}>={c("buy")}),OR({tr(c("pre"))}="",{c("acq")}<1)),1,0)'),
            'cap': f'=IF({c("ok")}=0,0,MAX(0,ROUND(N({c("cost")})*(1-{rate}),2)))',
            'mdep': f'=IF(OR({c("ok")}=0,N({c("months")})<=0),0,ROUND({c("cap")}/N({c("months")}),2))',
            'base': (f'=IF(OR({c("ok")}=0,{c("acq")}>=1),0,MIN({c("cap")},IF({tr(c("pre"))}<>"",N({c("pre")}),'
                     f'MIN(MAX(0,-{c("acq")}),N({c("months")}))*{c("mdep")})))'),
            's1': f'=IF({c("ok")}=0,{FAR},MAX({c("acq")}+1,1))',
            'n': f'=IF({c("mdep")}<=0,0,MAX(0,ROUNDUP(ROUND(({c("cap")}-{c("base")})/{c("mdep")},6)-0.01,0)))',
            'last': f'=IF({c("n")}=0,0,{c("s1")}+{c("n")}-1)',
            'adj': f'=IF({c("n")}=0,0,ROUND({c("cap")}-{c("base")}-{c("mdep")}*{c("n")},2))',
            'end': f'=IF({c("n")}=0,0,MIN({c("last")},{c("di")}))',
            'adjm': f'=IF(AND({c("n")}>0,{c("last")}<={c("di")}),{c("last")},0)',
            'cumd': (f'=IF(OR({c("ok")}=0,{c("di")}={FAR}),0,{c("base")}+{c("mdep")}*MAX(0,{c("end")}-{c("s1")}+1)'
                     f'+IF(AND({c("adjm")}>0,{c("adjm")}<={c("di")}),{c("adj")},0))'),
            'onet': f'=IF(AND({c("ok")}=1,{c("acq")}<1),N({c("cost")})-{c("base")},0)',
            'isnew': f'=IF(AND({c("ok")}=1,{c("acq")}>=1),1,0)',
            'accum': (f'=IF({c("ok")}=0,"",IF({c("di")}<=最后月序,{c("cumd")},{c("base")}+{c("mdep")}*MAX(0,MIN({c("end")},最后月序)'
                      f'-{c("s1")}+1)+IF(AND({c("adjm")}>0,{c("adjm")}<=最后月序),{c("adj")},0)))'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{tr(a)}=""', '缺资产编号（资金流水付款要填它）'),
                (f'{c("first")}=0', '资产编号重复（只认第一个）'),
                (f'{tr(c("name"))}=""', '缺资产名称'),
                (f'{tr(c("use"))}=""', '归属没选（折旧算到哪里）'),
                (f'{c("use_i")}=0', '归属只选 ' + '、'.join(USES)),
                (f'{c("veh_i")}<0', '车号不在【车辆】表'),
                (f'NOT(ISNUMBER({c("buy")}))', '缺购置日期（要填日期）'),
                (f'N({c("cost")})<=0', '缺原值'),
                (f'N({c("months")})<=0', '缺折旧月数'),
                (f'OR(N({rate})<0,N({rate})>=1)', '残值率填 0～1 之间（5% 填 5%）'),
                (f'NOT({numok(c("pre"), c("damt"))})', '开账前已提、处置价款要填数字'),
                (f'AND(ISNUMBER({c("disp")}),{c("disp")}<{c("buy")})', '处置日期早于购置日期'),
                (f'AND({tr(c("pre"))}<>"",{c("acq")}>=1)', '开账以后买的，开账前已提折旧不用填'),
                (f'{c("di")}<1', '（开账前已处置，不计）'),
                (f'AND(N({c("damt")})<>0,NOT(ISNUMBER({c("disp")})))', '注意：填了处置价款，没填处置日期（不算）'),
            ], empty_if=f'AND({tr(a)}="",{tr(c("name"))}="",N({c("cost")})=0)'),
        }
        put(ws, r, C, f, GD_HIDDEN, {'mdep': MONEY_Z, 'accum': MONEY, 'cap': MONEY, 'base': MONEY, 'adj': MONEY, 'cumd': MONEY, 'onet': MONEY})
    finish(ws, C, GD_HIDDEN, C['tip'], GZC1, last)
    dv(ws, ','.join(GD_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{GZC1}')
    dv(ws, ','.join(USES), f'{C["use"]}{R0}:{C["use"]}{GZC1}')
    dv(ws, '=L_车号', f'{C["veh"]}{R0}:{C["veh"]}{GZC1}', warn=True)


# ===================================================================== 长期待摊
def _tx(ws):
    C = TXc
    fm = {'cost': MONEY, 'start': MONTH_CN, 'months': INT, 'pre': MONEY}
    last = list_sheet(ws, TX_SPEC, C, TX_INPUT, TX_HIDDEN, TX1, f'{CO} · 长期待摊（场地租金预付、站区改造、环保设施…分几个月摊）',
                      '每项一行：归属（摊销算到哪里）、金额、开始摊销的月份、摊销月数。开始的那个月就摊，每月摊销额＝金额÷月数，摊完为止（最后一个月补尾差）；'
                      '开账前已摊的不填就按开始月份到开账的月数自动算。开账以后发生的：付款在资金流水记「买设备、车辆、待摊」填这个编号（金额－已付＝应付设备款）。',
                      {'no': 10, 'name': 20, 'use': 14, 'cost': 13, 'start': 13, 'months': 9, 'pre': 13, 'note': 18, 'mamt': 12, 'left': 13,
                       'tip': 34}, 'C4', TAB_ORANGE, note_h=46, hdr_h=44, fmts=fm)
    for r in range(R0, TX1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('no')
        f = {
            'key': f'=IF({tr(a)}="","",{skey(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${TX1},0)={j},1,0))',
            'use_i': f'=IF({tr(c("name"))}="",0,{code_of(c("use"), USES, USE_ALIAS)})',
            'acq': f'=IF(ISNUMBER({c("start")}),{mon(c("start"))},0)',
            'ok': (f'=IF(AND({c("key")}<>"",{c("first")}=1,{tr(c("name"))}<>"",{c("use_i")}>0,ISNUMBER({c("start")}),N({c("cost")})>0,'
                   f'N({c("months")})>0,{numok(c("pre"))},OR({tr(c("pre"))}="",{c("acq")}<1)),1,0)'),
            'mamt': f'=IF({c("ok")}=0,0,ROUND(N({c("cost")})/N({c("months")}),2))',
            'base': (f'=IF(OR({c("ok")}=0,{c("acq")}>=1),0,MIN(N({c("cost")}),IF({tr(c("pre"))}<>"",N({c("pre")}),'
                     f'MIN(MAX(0,1-{c("acq")}),N({c("months")}))*{c("mamt")})))'),
            's1': f'=IF({c("ok")}=0,{FAR},MAX({c("acq")},1))',
            'n': f'=IF({c("mamt")}<=0,0,MAX(0,ROUNDUP(ROUND((N({c("cost")})-{c("base")})/{c("mamt")},6)-0.01,0)))',
            'last': f'=IF({c("n")}=0,0,{c("s1")}+{c("n")}-1)',
            'adj': f'=IF({c("n")}=0,0,ROUND(N({c("cost")})-{c("base")}-{c("mamt")}*{c("n")},2))',
            'onet': f'=IF(AND({c("ok")}=1,{c("acq")}<1),N({c("cost")})-{c("base")},0)',
            'isnew': f'=IF(AND({c("ok")}=1,{c("acq")}>=1),1,0)',
            'left': (f'=IF({c("ok")}=0,"",N({c("cost")})-{c("base")}-{c("mamt")}*MAX(0,MIN({c("last")},最后月序)-{c("s1")}+1)'
                     f'-IF(AND({c("n")}>0,{c("last")}<=最后月序),{c("adj")},0))'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{tr(a)}=""', '缺编号（资金流水付款要填它）'),
                (f'{c("first")}=0', '编号重复（只认第一个）'),
                (f'{tr(c("name"))}=""', '缺项目名称'),
                (f'{tr(c("use"))}=""', '归属没选（摊销算到哪里）'),
                (f'{c("use_i")}=0', '归属只选 ' + '、'.join(USES)),
                (f'N({c("cost")})<=0', '缺金额'),
                (f'NOT(ISNUMBER({c("start")}))', '缺开始摊销月份（填那个月哪天都可以）'),
                (f'N({c("months")})<=0', '缺摊销月数'),
                (f'NOT({numok(c("pre"))})', '开账前已摊要填数字'),
                (f'AND({tr(c("pre"))}<>"",{c("acq")}>=1)', '开账以后开始的，开账前已摊不用填'),
                (f'AND({c("key")}<>"",ISNUMBER(MATCH({esc(c("key"))},资产键,0)))', '注意：编号跟【固定资产】的一样（资金流水付款算固定资产的）'),
            ], empty_if=f'AND({tr(a)}="",{tr(c("name"))}="",N({c("cost")})=0)'),
        }
        put(ws, r, C, f, TX_HIDDEN, {'mamt': MONEY_Z, 'left': MONEY, 'base': MONEY, 'adj': MONEY, 'onet': MONEY})
    finish(ws, C, TX_HIDDEN, C['tip'], TX1, last)
    dv(ws, ','.join(USES), f'{C["use"]}{R0}:{C["use"]}{TX1}')
