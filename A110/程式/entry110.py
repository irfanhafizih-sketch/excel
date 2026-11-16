"""Build A110-1_录入本.xlsx (entry book) for a pig farm (自繁仔猪＋外购仔猪; sells live pigs or slaughters and sells pork):
填写说明, 基础资料 (① 设置, ② 资金账户, ③ 收支类别, ④ 产品), 往来单位, 物料, 员工, 批次, 种猪台账, 固定资产, 长期待摊 (this file),
采购入库 (paste), 销售出库 (paste), 猪只变动, 领用登记, 物料盘点 (entry110b), 工资表, 资金流水, 费用登记, 期初余额 (entry110c).
The report book (A110-2) adds everything up for the month picked on its 首页 (成本核算、分摊、利润表、资产负债表…).
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金流水: the money still counts in the account, the
row goes to 待查 until it is fixed)."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase110 import *
from presets110 import *
import guide110
import entry110b
import entry110c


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
    _ml(s[ML])
    _yg(s[YG])
    _pc(s[PC])
    _zz(s[ZZ])
    _gdzc(s[GZC])
    _tx(s[TX])
    entry110b.build_cg(s[CG])
    entry110b.build_xs(s[XS])
    entry110b.build_bd(s[BD])
    entry110b.build_ly(s[LY])
    entry110b.build_pd(s[PD])
    entry110c.build_gz(s[GZ])
    entry110c.build_zj(s[ZJ])
    entry110c.build_fy(s[FY])
    entry110c.build_qc(s[QC])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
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
        '产品名': rng(JC, PRc['name'], PR0, PR1), '产品类型码': rng(JC, JCh['prtype'], PR0, PR1),
        '用在清单': rng(JC, ULc, UL0, UL0 + 5 + N_PC - 1),
        '单位': rng(DW, DWc['name'], R0, DW1), '单位有效': rng(DW, DWc['ok'], R0, DW1), '单位类型码': rng(DW, DWc['type_i'], R0, DW1),
        '物料名称': rng(ML, MLc['name'], R0, ML1), '物料编码键': rng(ML, MLc['key'], R0, ML1), '物料名键': rng(ML, MLc['nk'], R0, ML1),
        '物料有效': rng(ML, MLc['ok'], R0, ML1), '物料类别码': rng(ML, MLc['cat_i'], R0, ML1), '物料性质码': rng(ML, MLc['nat'], R0, ML1),
        '物料公斤': rng(ML, MLc['kg'], R0, ML1), '物料期初数量': rng(ML, MLc['q0'], R0, ML1), '物料单位公斤': rng(ML, MLc['uf'], R0, ML1), '物料采购公斤': rng(ML, MLc['pf'], R0, ML1),
        '物料单位': rng(ML, MLc['unit'], R0, ML1), '物料采购单位': rng(ML, MLc['punit'], R0, ML1), '物料换算': rng(ML, MLc['conv'], R0, ML1),
        '员工': rng(YG, YGc['name'], R0, YG1), '员工有效': rng(YG, YGc['ok'], R0, YG1), '员工归属码': rng(YG, YGc['use_i'], R0, YG1),
        '员工归属': rng(YG, YGc['use'], R0, YG1), '员工基本': rng(YG, YGc['base'], R0, YG1), '员工补贴': rng(YG, YGc['allow'], R0, YG1),
        '员工个人社保': rng(YG, YGc['soc_p'], R0, YG1), '员工公司社保': rng(YG, YGc['soc_c'], R0, YG1),
        '批次号': rng(PC, PCc['no'], R0, PC1), '批次键': rng(PC, PCc['key'], R0, PC1), '批次有效': rng(PC, PCc['ok'], R0, PC1),
        '批次起始': rng(PC, PCc['s'], R0, PC1), '批次累计': rng(PC, PCc['cnt'], R0, PC1),
        '种猪编号': rng(ZZ, ZZc['no'], R0, ZZ1), '种猪键': rng(ZZ, ZZc['key'], R0, ZZ1), '种猪有效': rng(ZZ, ZZc['ok'], R0, ZZ1),
        '种猪来源码': rng(ZZ, ZZc['src_i'], R0, ZZ1), '种猪每头原值': rng(ZZ, ZZc['ph'], R0, ZZ1), '种猪每头已提': rng(ZZ, ZZc['pa'], R0, ZZ1),
        '种猪每头月折旧': rng(ZZ, ZZc['d'], R0, ZZ1), '种猪起提': rng(ZZ, ZZc['s1'], R0, ZZ1), '种猪止提': rng(ZZ, ZZc['e'], R0, ZZ1),
        '种猪要提月数': rng(ZZ, ZZc['L'], R0, ZZ1),
        '资产键': rng(GZC, GDc['key'], R0, GZC1), '资产有效': rng(GZC, GDc['ok'], R0, GZC1), '资产新': rng(GZC, GDc['isnew'], R0, GZC1),
        '待摊键': rng(TX, TXc['key'], R0, TX1), '待摊有效': rng(TX, TXc['ok'], R0, TX1), '待摊新': rng(TX, TXc['isnew'], R0, TX1)})

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_单位': dyn(DW, DWc['name'], R0, DW1), 'L_物料': dyn(ML, MLc['name'], R0, ML1), 'L_员工': dyn(YG, YGc['name'], R0, YG1),
                  'L_批次': dyn(PC, PCc['no'], R0, PC1), 'L_种猪': dyn(ZZ, ZZc['no'], R0, ZZ1),
                  'L_用在': f"OFFSET({q(JC)}${ULc}${UL0},0,0,5+MAX(0,MAX({rng(PC, PCc['cnt'], R0, PC1)})),1)",
                  'L_产品': dyn(JC, PRc['name'], PR0, PR1)})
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
        for col in cols:
            d = ws.column_dimensions[col]
            if not d.hidden and (d.width or 0) < 16:
                d.width = 16


# ===================================================================== 填写说明
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide110.ENTRY_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)      # column B is 120 wide: about 108 units a line in LibreOffice
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def first_of(keycol, r, r0, r1):
    """1 when this row's key is the first one in the column (later ones are duplicates)"""
    k = f'{keycol}{r}'
    return f'=IF({k}="",0,IF(MATCH({esc(k)},${keycol}${r0}:${keycol}${r1},0)={r - r0 + 1},1,0))'


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'U')
    note(ws, '淡黄格手填、灰格自动、淡绿格是默认值（可以改）。先填开账日期（从这一天开始用这套账）。① 设置：制造费用、商品猪（共同）费用每个月按什么分到'
             '种猪群和批次（头日数＝存栏头数×天数，最常用）。② 资金账户：银行、现金、微信、支付宝、个人卡都在这里，期初余额填开账那天的。③ 收支类别的'
             '「类型」决定资金流水怎么记；「费用」要选归属（种猪群、商品猪（共同）、制造费用是猪的成本，管理费用以下进利润表）和性质（饲料、兽药疫苗、人工、'
             '水电燃料、折旧摊销、其他：成本核算表按性质列）。④ 产品：销售出库的品名是哪一类（商品猪、猪肉、副产品、仔猪、淘汰种猪、其他）。', 'U', height=78)
    ws.freeze_panes = 'A5'
    need = {}

    def want(row, h):
        need[row] = max(need.get(row, 0), h)
    widths(ws, {'A': 46, 'B': 16, 'C': 2, 'D': 16, 'E': 9, 'F': 14, 'G': 22, 'H': 14, 'I': 30, 'J': 2, 'K': 22, 'L': 11, 'M': 20,
                'N': 10, 'O': 40, 'P': 28, 'Q': 2, 'R': 14, 'S': 11, 'T': 20, 'U': 26, 'V': 2, 'W': 14})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k == 'open' else RATE if k in ('sow_salv', 'fa_salv') else None)
        want(row, 32)
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(ALLOC_BASES), f'B{SET["alloc_b"]}')
    dv(ws, ','.join(ALLOC_BASES), f'B{SET["alloc_a"]}')
    dv(ws, ','.join(DEATH_MODES), f'B{SET["death"]}')
    b = lambda k: f'$B${SET[k]}'
    dates = [f'_xlfn.MAXIFS({rr("date_u")},{rr("mi")},">0")' for rr in (bd_, ly_, pd_, zj_, fy_)]
    dates += [f'_xlfn.MAXIFS({rr("date")},{rr("mi")},">0")' for rr in (cg_, xs_)]
    dates += [f'_xlfn.MAXIFS({gz_("month")},{gz_("mi")},">0")']
    rt = lambda k, d: f'IF({rate_of(b(k))}="",{d},{rate_of(b(k))})'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
               ('分摊码B', f'=MAX(1,{code_of(b("alloc_b"), ALLOC_BASES)})', INT),
               ('分摊码A', f'=MAX(1,{code_of(b("alloc_a"), ALLOC_BASES)})', INT),
               ('种猪系数', f'=IF(ISNUMBER({b("sowf")}),MAX(0,{b("sowf")}),1)', '0.00'),
               ('死亡码', f'=IF({tr(b("death"))}="计入损失",2,1)', INT),
               ('种猪残值率', '=' + rt('sow_salv', 0.3), '0.0000'),
               ('种猪月数', f'=IF(ISNUMBER({b("sow_m")}),MAX(1,INT({b("sow_m")})),36)', INT),
               ('固资残值率', '=' + rt('fa_salv', 0.05), '0.0000'),
               ('最后记录日', f'=MAX(${HC}$5,{",".join(dates)})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(f"${HC}$13", f"${HC}$5")}))', INT)]
    assert [h[0] for h in helpers] == HC_ITEMS
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'AND(ISNUMBER({b("open")}),DAY(N({b("open")}))<>1)', '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
            (f'AND({tr(b("alloc_b"))}<>"",{code_of(b("alloc_b"), ALLOC_BASES)}=0)', '制造费用分摊依据只选 ' + '、'.join(ALLOC_BASES)),
            (f'AND({tr(b("alloc_a"))}<>"",{code_of(b("alloc_a"), ALLOC_BASES)}=0)', '商品猪（共同）分摊依据只选 ' + '、'.join(ALLOC_BASES)),
            (f'AND({tr(b("sowf"))}<>"",NOT(ISNUMBER({b("sowf")})))', '种猪头日折算系数要填数字'),
            (f'AND({tr(b("death"))}<>"",{code_of(b("death"), DEATH_MODES)}=0)', '死亡的成本只选 ' + '、'.join(DEATH_MODES)),
            (f'AND({tr(b("sow_salv"))}<>"",{rate_of(b("sow_salv"))}="")', '种猪残值率要填数字（30% 这样）'),
            (f'AND({tr(b("sow_m"))}<>"",NOT(ISNUMBER({b("sow_m")})))', '种猪折旧月数要填数字'),
            (f'AND({tr(b("fa_salv"))}<>"",{rate_of(b("fa_salv"))}="")', '固定资产残值率要填数字')]
    c = auto(ws, SET['fa_salv'] + 1, 'A', codechain(tips), None)
    c.font = F_WARN
    cf_bad(ws, f'A{SET["fa_salv"] + 1}', f'LEN($A${SET["fa_salv"] + 1})>0')
    # ② 资金账户
    section(ws, 3, '② 资金账户（最多 20 个：银行、现金、微信、支付宝、个人卡…）', 'D')
    heads(ws, 4, 'D', ['账户名称★', '类型', '期初余额\n（开账那天）', '备注', '当前余额\n（记到最后）', '提示'], height=36)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 3
        for k, v in zip(('name', 'type', 'note'), p):
            inp(ws, i, ACCc[k], v)
        inp(ws, i, ACCc['open'], None, MONEY)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        tyc, opc = f'{ACCc["type"]}{i}', f'{ACCc["open"]}{i}'
        helper(ws, i, JCh['acctype'], f'=IF({a}="",0,MAX(1,{code_of(tyc, ACC_TYPES)}))', INT)
        helper(ws, i, JCh['accfirst'], f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},0)={j},1,0))', INT)
        auto(ws, i, ACCc['bal'], (f'=IF({a}="","",ROUND(N({opc})+SUMIFS({zj_("net")},{zj_("acc_i")},{j})'
                                   f'-SUMIFS({zj_("net")},{zj_("peer_i")},{j},{zj_("eff")},{CT["内部转账"]}),2))'), MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{JCh["accfirst"]}{i}=0', '账户名称重复（只认第一个）'),
            (f'AND({tr(tyc)}<>"",{code_of(tyc, ACC_TYPES)}=0)', '类型只选 ' + '、'.join(ACC_TYPES)),
            (f'AND({tr(opc)}<>"",NOT(ISNUMBER({opc})))', '期初余额要填数字'),
            (f'{tr(tyc)}=""', '注意：类型没选（算公户）'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # ③ 收支类别
    section(ws, 3, '③ 收支类别（资金流水、费用登记分类用；类型决定怎么记）', 'K')
    heads(ws, 4, 'K', ['收支类别★', '类型★', '归属／利润表项目\n（费用、其他收入才选）', '性质\n（猪的成本才选）', '说明', '提示'], height=36)
    gs_alias = {}
    for i in range(CAT0, CAT1 + 1):
        p = CATEGORIES[i - CAT0] if i - CAT0 < len(CATEGORIES) else (None,) * 5
        for k, v in zip(('name', 'type', 'gs', 'nat', 'note'), p):
            c = inp(ws, i, CATc[k], v or None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        j = i - CAT0 + 1
        ty, gs, na = (f'{JCh[x]}{i}' for x in ('cattype', 'catgs', 'catnat'))
        gtxt = f'{CATc["gs"]}{i}'
        chain = '0'
        for code_, name_ in reversed(list(GS_NAMES.items())):
            alts = [name_] + (USE_ALIAS.get(2, []) if code_ == 2 else []) + (['其他收益'] if code_ == 12 else [])
            cond = 'OR(' + ','.join(f'{tr(gtxt)}="{x}"' for x in alts) + ')'
            chain = f'IF({cond},{code_},{chain})'
        helper(ws, i, JCh['cattype'], f'=IF({a}="",0,{code_of(CATc["type"] + str(i), CAT_TYPES)})', INT)
        helper(ws, i, JCh['catgs'], f'=IF(OR({ty}={CT["费用"]},{ty}={CT["其他收入"]}),{chain},0)', INT)
        ncode = code_of(CATc["nat"] + str(i), NATURES)
        helper(ws, i, JCh['catnat'], f'=IF({ty}={CT["费用"]},IF({ncode}=0,6,{ncode}),0)', INT)
        helper(ws, i, JCh['catfirst'], f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},0)={j},1,0))', INT)
        nat_txt = tr(f'{CATc["nat"]}{i}')
        exp_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_EXP) + ')'
        inc_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_INC) + ')'
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{JCh["catfirst"]}{i}=0', '类别重复（只认第一个）'),
            (f'{ty}=0', '类型要选（' + '、'.join(CAT_TYPES) + '）'),
            (f'AND({ty}={CT["费用"]},NOT({exp_ok}))', '「费用」要选归属（种猪群、商品猪（共同）、制造费用、管理费用、销售费用、财务费用…）'),
            (f'AND({ty}={CT["其他收入"]},NOT({inc_ok}))', '「其他收入」要选 其他收益（补贴）、营业外收入 或 财务费用（利息收入）'),
            (f'AND({ty}={CT["费用"]},{nat_txt}<>"",{code_of(CATc["nat"] + str(i), NATURES)}=0)', '性质只选 ' + '、'.join(NATURES)),
            (f'AND({ty}<>{CT["费用"]},{ty}<>{CT["其他收入"]},{tr(gtxt)}<>"")', '注意：只有「费用」「其他收入」才用归属（这个不算）'),
            (f'AND({ty}={CT["费用"]},OR({gs}=1,{gs}=2,{gs}=3),{nat_txt}="")', '注意：性质没选（算「其他」）'),
        ], empty_if=f'{a}=""'))
        want(i, 18 if not p[4] or len(p[4]) <= 20 else 30 if len(p[4]) <= 40 else 44)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(GS_LIST), f'{CATc["gs"]}{CAT0}:{CATc["gs"]}{CAT1}')
    dv(ws, ','.join(NATURES), f'{CATc["nat"]}{CAT0}:{CATc["nat"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    # ④ 产品
    section(ws, 3, '④ 产品（销售出库的品名是哪一类；不在这里的在销售出库右边选）', 'R')
    heads(ws, 4, 'R', ['品名★', '销售类型★', '说明', '提示'], height=36)
    for i in range(PR0, PR1 + 1):
        p = PRODUCTS[i - PR0] if i - PR0 < len(PRODUCTS) else (None, None)
        inp(ws, i, PRc['name'], p[0])
        inp(ws, i, PRc['type'], p[1])
        inp(ws, i, PRc['note'])
        a = f'{PRc["name"]}{i}'
        j = i - PR0 + 1
        helper(ws, i, JCh['prtype'], f'=IF({a}="",0,{code_of(PRc["type"] + str(i), SALE_TYPES)})', INT)
        auto(ws, i, PRc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'MATCH({esc(tr(a))},${PRc["name"]}${PR0}:${PRc["name"]}${PR1},0)<>{j}', '品名重复（只认第一个）'),
            (f'{JCh["prtype"]}{i}=0', '销售类型只选 ' + '、'.join(SALE_TYPES)),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(SALE_TYPES), f'{PRc["type"]}{PR0}:{PRc["type"]}{PR1}')
    tip_rules(ws, PRc['tip'], PR0, PR1)
    # ⑤ 用在清单（隐藏：下拉用）
    helper(ws, 4, ULc, '用在清单')
    for i, u in enumerate(USES):
        helper(ws, UL0 + i, ULc, u)
    for i in range(1, N_PC + 1):
        helper(ws, UL0 + 4 + i, ULc, f'=IFERROR(INDEX({rng(PC, PCc["no"], R0, PC1)},MATCH({i},{rng(PC, PCc["cnt"], R0, PC1)},0))&"","")')
    for row in (4,):
        want(row, 36)
    for row, h in need.items():
        ws.row_dimensions[row].height = h
    for c in [HC, ULc] + list(JCh.values()):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    fm = {'ar0': MONEY, 'ap0': MONEY, 'o0': MONEY}
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（客户、供应商、员工、个人…）',
                      '每个单位一行。客户：销售出库记应收，资金流水「收客户款」冲；供应商：采购入库、费用登记记应付，资金流水「付供应商款」冲。期初应收、期初应付填开账那天的'
                      '（预收、预付填负数）；押金、借支这种填期初其他往来。名称不要有 * ? ~。',
                      {'name': 22, 'type': 9, 'ar0': 13, 'ap0': 13, 'o0': 13, 'contact': 10, 'phone': 13, 'note': 20, 'h': 14, 'o': 13,
                       'tip': 34}, 'B4', TAB_BLUE, note_h=44, hdr_h=58, fmts=fm)
    for i, p in enumerate(PARTIES):
        ws.cell(R0 + i, 1, p[0])
        ws.cell(R0 + i, 2, p[1])
        ws[f'{C["note"]}{R0 + i}'] = p[2]
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        f = {
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${DW1},0)={j},1,0))',
            'type_i': f'=IF({tr(a)}="",0,{code_of(c("type"), DW_TYPES)})',
            'ok': (f'=IF(AND({tr(a)}<>"",NOT({wild(a)}),{c("first")}=1,{c("type_i")}>0,{numok(c("ar0"), c("ap0"), c("o0"))}),1,0)'),
            'h': (f'=IF({c("ok")}=0,"",ROUND(N({c("ar0")})-N({c("ap0")})+SUMIFS({xs_("amt")},{xs_("cp")},{j},{xs_("ok")},1)'
                  f'-SUMIFS({cg_("amt")},{cg_("sp")},{j},{cg_("ok")},1)-SUMIFS({fy_("ae")},{fy_("p_i")},{j},{fy_("ok")},1)'
                  f'-SUMIFS({zj_("net")},{zj_("p_i")},{j},{zj_("eff")},{CT["收客户款"]})-SUMIFS({zj_("net")},{zj_("p_i")},{j},{zj_("eff")},'
                  f'{CT["付供应商款"]}),2))'),
            'o': f'=IF({c("ok")}=0,"",ROUND(N({c("o0")})-SUMIFS({zj_("net")},{zj_("p_i")},{j},{zj_("eff")},{CT["往来款"]}),2))',
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '名称重复（只认第一个）'),
                (f'{tr(c("type"))}=""', '类型没选（客户、供应商、员工、个人、其他）'),
                (f'{c("type_i")}=0', '类型只选 ' + '、'.join(DW_TYPES)),
                (f'NOT({numok(c("ar0"), c("ap0"), c("o0"))})', '期初金额要填数字'),
            ], empty_if=f'{tr(a)}=""'),
        }
        put(ws, r, C, f, DW_HIDDEN, {'h': MONEY, 'o': MONEY})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')


# ===================================================================== 物料
def _ml(ws):
    C = MLc
    fm = {'conv': '0.####', 'kgu': '0.###', 'q0': QTY, 'a0': MONEY}
    last = list_sheet(ws, ML_SPEC, C, ML_INPUT, ML_HIDDEN, ML1, f'{CO} · 物料（饲料、兽药疫苗、其他物料；外购仔猪、种猪）',
                      '每个品种一行。库存单位是领用、盘点用的单位（空＝公斤）；系统导出的采购单位不一样的（吨、袋、箱），填采购单位和换算（1 采购单位＝几个库存单位；'
                      '公斤、吨、斤之间自动换）。饲料的单位不是重量（袋）的，填每个库存单位几公斤（算料肉比）。仔猪、种猪也建在这里（类别选仔猪、种猪，单位头），'
                      '采购的时候认得出来：仔猪进批次、种猪进种猪台账，不进库存。期初填开账那天的库存。每个月一次加权平均算单价。',
                      {'code': 12, 'name': 18, 'cat': 9, 'spec': 10, 'unit': 9, 'punit': 10, 'conv': 10, 'kgu': 12, 'q0': 12, 'a0': 13,
                       'note': 16, 'qn': 13, 'tip': 34}, 'C4', TAB_BLUE, note_h=58, hdr_h=72, fmts=fm)
    for i, p in enumerate(MATERIALS):
        r = R0 + i
        ws[f'{C["name"]}{r}'] = p[0]
        ws[f'{C["cat"]}{r}'] = p[1]
        ws[f'{C["unit"]}{r}'] = p[2]
        ws[f'{C["note"]}{r}'] = p[3] or None
    for r in range(R0, ML1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        unit = f'IF({tr(c("unit"))}="","公斤",{tr(c("unit"))})'
        f = {
            'key': f'=IF({tr(c("code"))}="","",{skey(c("code"))})',
            'nk': f'=IF({tr(a)}="","",{tr(a)})',
            'first': (f'=IF({tr(a)}="",0,IF(AND(MATCH({esc(tr(a))},${C["nk"]}${R0}:${C["nk"]}${ML1},0)={j},'
                      f'OR({c("key")}="",MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${ML1},0)={j})),1,0))'),
            'cat_i': f'=IF({tr(a)}="",0,{code_of(c("cat"), ML_CATS)})',
            'nat': f'=IF({c("cat_i")}=1,1,IF({c("cat_i")}=2,2,IF({c("cat_i")}=3,6,0)))',
            'uf': f'={wfac(unit)}',
            'pf': f'={wfac(c("punit"))}',
            'kg': f'=IF({c("uf")}>0,{c("uf")},N({c("kgu")}))',
            'ok': (f'=IF(AND({tr(a)}<>"",NOT({wild(a)}),{c("first")}=1,{c("cat_i")}>0,{numok(c("conv"), c("kgu"), c("q0"), c("a0"))},'
                   f'OR({c("cat_i")}<=3,AND(N({c("q0")})=0,N({c("a0")})=0))),1,0)'),
            'qn': (f'=IF(OR({c("ok")}=0,{c("cat_i")}>3),"",N({c("q0")})+SUMIFS({cg_("qty_x")},{cg_("pk")},">="&{j * 100 + 1},{cg_("pk")},'
                   f'"<="&{j * 100 + 99})-SUMIFS({ly_("qty")},{ly_("j")},{j},{ly_("ok")},1)-SUMIFS({pd_("diff")},{pd_("j")},{j},{pd_("ok")},1))'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'MATCH({esc(tr(a))},${C["nk"]}${R0}:${C["nk"]}${ML1},0)<>{j}', '名称重复（只认第一个）'),
                (f'AND({c("key")}<>"",MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${ML1},0)<>{j})', '编码重复（只认第一个）'),
                (f'{tr(c("cat"))}=""', '类别没选（' + '、'.join(ML_CATS) + '）'),
                (f'{c("cat_i")}=0', '类别只选 ' + '、'.join(ML_CATS)),
                (f'NOT({numok(c("conv"), c("kgu"), c("q0"), c("a0"))})', '换算、公斤数、期初数量金额要填数字'),
                (f'AND({c("cat_i")}>3,OR(N({c("q0")})<>0,N({c("a0")})<>0))', '仔猪、种猪不进库存，不填期初（开账时的猪填在【批次】【种猪台账】）'),
                (f'AND({tr(c("punit"))}<>"",N({c("conv")})<=0,OR({c("pf")}=0,{c("uf")}=0))', '注意：填了采购单位要填换算（1 采购单位＝几个库存单位）'),
                (f'AND({c("cat_i")}=1,{c("kg")}=0)', '注意：饲料的单位不是公斤、吨、斤，要填每个库存单位几公斤（不然料肉比算不了）'),
                (f'AND(N({c("q0")})<>0,N({c("a0")})=0)', '注意：有期初数量没有期初金额'),
                (f'AND({c("ok")}=1,{c("cat_i")}<=3,N({c("qn")})<-0.000001)', '注意：库存数量是负数（领用比买的多？）'),
            ], empty_if=f'AND({tr(a)}="",{tr(c("code"))}="")'),
        }
        put(ws, r, C, f, ML_HIDDEN, {'qn': QTY, 'uf': '0.###', 'pf': '0.###', 'kg': '0.###'})
    finish(ws, C, ML_HIDDEN, C['tip'], ML1, last)
    dv(ws, ','.join(ML_CATS), f'{C["cat"]}{R0}:{C["cat"]}{ML1}')


# ===================================================================== 员工
def _yg(ws):
    C = YGc
    fm = {'start': DATE_CN, 'end': DATE_CN, 'base': MONEY, 'allow': MONEY, 'soc_p': MONEY, 'soc_c': MONEY}
    last = list_sheet(ws, YG_SPEC, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} · 员工（工资表带出的默认值）',
                      '每个人一行。归属决定工资算到哪里：种猪群（配种、产房的饲养员）、商品猪（共同）（保育、育肥的饲养员，按分摊依据分到批次）、制造费用（场长、技术员、'
                      '兽医、保安这种全场的）、管理费用、销售费用。基本工资、补贴、社保在工资表自动带出来（每个月可以改）。',
                      {'name': 12, 'use': 15, 'post': 12, 'state': 9, 'start': 15, 'end': 15, 'base': 12, 'allow': 11, 'soc_p': 11,
                       'soc_c': 11, 'note': 18, 'tip': 30}, 'B4', TAB_BLUE, note_h=44, hdr_h=44, fmts=fm)
    for r in range(R0, YG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        f = {
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${YG1},0)={j},1,0))',
            'use_i': f'=IF({tr(a)}="",0,{code_of(c("use"), USES, USE_ALIAS)})',
            'ok': f'=IF(AND({tr(a)}<>"",NOT({wild(a)}),{c("first")}=1,{c("use_i")}>0),1,0)',
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '姓名重复（只认第一个；同名的加个字区分）'),
                (f'{tr(c("use"))}=""', '归属没选（工资算到哪里）'),
                (f'{c("use_i")}=0', '归属只选 ' + '、'.join(USES)),
                (f'NOT({numok(c("base"), c("allow"), c("soc_p"), c("soc_c"))})', '工资、社保要填数字'),
            ], empty_if=f'{tr(a)}=""'),
        }
        put(ws, r, C, f, YG_HIDDEN)
    finish(ws, C, YG_HIDDEN, C['tip'], YG1, last)
    dv(ws, ','.join(USES), f'{C["use"]}{R0}:{C["use"]}{YG1}')
    dv(ws, '在职,离职', f'{C["state"]}{R0}:{C["state"]}{YG1}')


# ===================================================================== 批次
def _pc(ws):
    C = PCc
    fm = {'h0': INT, 'c0': MONEY, 'w0': QTY}
    last = list_sheet(ws, PC_SPEC, C, PC_INPUT, PC_HIDDEN, PC1, f'{CO} · 批次（商品猪：一批一行，从进栏到卖完）',
                      '每一批猪一行：自繁的（断奶转入，在【猪只变动】记）、外购的（采购仔猪，【采购入库】「用在」填批次号）。批次号自己定（例如 2026-01自繁、2026-03外购），'
                      '一批从进栏起最多算 ' + str(N_LIFE) + ' 个月。开账那天还在栏的批次填期初头数、期初成本（期初成本是这批猪到开账为止花的钱）。'
                      '饲料、兽药领用、费用「用在」填批次号就算这一批的；共同的费用按分摊依据每个月分到在栏的批次。卖猪在销售出库填批次号和头数；'
                      '死亡、屠宰、自用、转种猪在【猪只变动】记。批次号不要跟「种猪群」「制造费用」这些名字一样。',
                      {'no': 14, 'barn': 12, 'h0': 11, 'c0': 13, 'w0': 11, 'note': 18, 'src': 12, 'din': 13, 'hin': 12, 'hnow': 11,
                       'state': 10, 'tip': 36}, 'B4', TAB_GREEN, note_h=72, hdr_h=58, fmts=fm)
    fixed = 'OR(' + ','.join(f'{tr("X")}="{u}"' for u in USES + USE_ALIAS[2]) + ')'
    for r in range(R0, PC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('no')
        fixed_r = fixed.replace('TRIM(X&"")', tr(a))
        big = '9E+99'
        mins = [c('dbuy'), c('dwean'), c('dgain')]
        f = {
            'key': f'=IF({tr(a)}="","",{skey(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${PC1},0)={j},1,0))',
            'ok': (f'=IF(AND({c("key")}<>"",NOT({wild(a)}),{c("first")}=1,NOT({fixed_r}),{numok(c("h0"), c("c0"), c("w0"))},'
                   f'N({c("h0")})>=0),1,0)'),
            'dbuy': f'=IF({c("key")}="",0,_xlfn.MINIFS({cg_("date")},{cg_("k")},{j},{cg_("cat_i")},4,{cg_("date")},">0"))',
            'dwean': f'=IF({c("key")}="",0,_xlfn.MINIFS({bd_("date_u")},{bd_("kraw")},{j},{bd_("typ")},1,{bd_("date_u")},">0"))',
            'dgain': f'=IF({c("key")}="",0,_xlfn.MINIFS({bd_("date_u")},{bd_("kraw")},{j},{bd_("typ")},7,{bd_("date_u")},">0"))',
            'dmin': '=IF(MIN(' + ','.join(f'IF({x}>0,{x},{big})' for x in mins) + f')={big},0,MIN(' +
                    ','.join(f'IF({x}>0,{x},{big})' for x in mins) + '))',
            's': (f'=IF({c("key")}="",0,IF(OR(N({c("h0")})>0,N({c("c0")})<>0),1,IF({c("dmin")}=0,0,MAX(1,{mon(c("dmin"))}))))'),
            'hb': f'=SUMIFS({cg_("heads")},{cg_("k")},{j},{cg_("ok")},1,{cg_("cat_i")},4)',
            'hw': f'=SUMIFS({bd_("heads")},{bd_("k")},{j},{bd_("ok")},1,{bd_("typ")},1)',
            'hg': f'=SUMIFS({bd_("heads")},{bd_("k")},{j},{bd_("ok")},1,{bd_("typ")},7)',
            'hs': f'=SUMIFS({xs_("heads")},{xs_("k")},{j},{xs_("ok")},1)',
            'hx': f'=SUMIFS({bd_("heads")},{bd_("k")},{j},{bd_("ok")},1,{bd_("typ")},">=2",{bd_("typ")},"<=6")',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+IF({c("ok")}=1,1,0)',
            'src': (f'=IF({c("ok")}=0,"",IF({c("s")}=0,"还没进栏",SUBSTITUTE(TRIM(IF(N({c("h0")})>0,"期初 ","")&IF({c("hb")}>0,"外购 ","")'
                    f'&IF({c("hw")}>0,"自繁 ",""))," ","＋")))'),
            'din': f'=IF(OR({c("ok")}=0,{c("s")}=0),"",IF(OR(N({c("h0")})>0,N({c("c0")})<>0),开账日,{c("dmin")}))',
            'hin': f'=IF({c("ok")}=0,"",N({c("h0")})+{c("hb")}+{c("hw")}+{c("hg")})',
            'hnow': f'=IF({c("ok")}=0,"",{c("hin")}-{c("hs")}-{c("hx")})',
            'state': (f'=IF({c("ok")}=0,"",IF({c("s")}=0,"还没进栏",IF({c("hnow")}>0,"在栏",IF({c("hnow")}=0,"已清栏","头数是负数"))))'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '批次号重复（只认第一个）'),
                (fixed_r, '批次号不能叫「种猪群」「商品猪（共同）」「制造费用」「管理费用」「销售费用」'),
                (f'NOT({numok(c("h0"), c("c0"), c("w0"))})', '期初头数、成本、重量要填数字'),
                (f'N({c("h0")})<0', '期初头数不能是负数'),
                (f'AND(N({c("c0")})<>0,N({c("h0")})=0)', '有期初成本没有期初头数'),
                (f'AND({c("ok")}=1,{c("s")}=0)', '注意：这一批还没进栏（没有外购、断奶转入、期初）'),
                (f'AND({c("ok")}=1,N({c("hnow")})<0)', '注意：现存头数是负数（卖的、死的比进的多？）'),
                (f'AND({c("ok")}=1,{c("hb")}>0,{c("hw")}>0)', '注意：外购和自繁混在一批（成本照样按一批算）'),
            ], empty_if=f'{tr(a)}=""'),
        }
        put(ws, r, C, f, PC_HIDDEN, {'din': DATE_CN, 'hin': INT, 'hnow': INT, 'dbuy': DATE, 'dwean': DATE, 'dgain': DATE, 'dmin': DATE})
    finish(ws, C, PC_HIDDEN, C['tip'], PC1, last)
    cf_remind(ws, f'{C["state"]}{R0}:{C["state"]}{PC1}', f'${C["state"]}{R0}="头数是负数"')


# ===================================================================== 种猪台账
def _zz(ws):
    C = ZZc
    fm = {'heads': INT, 'din': DATE_CN, 'dprod': DATE_CN, 'cost': MONEY, 'pre': MONEY, 'salv': RATE, 'months': INT}
    last = list_sheet(ws, ZZ_SPEC, C, ZZ_INPUT + ZZ_CALC, ZZ_HIDDEN, ZZ1, f'{CO} · 种猪台账（基础母猪、后备母猪、种公猪：一头或一群一行）',
                      '种猪是生产性生物资产：外购的在【采购入库】填种猪编号（头数、原值、入群日期自动带）；自己留的（从批次选出来的后备猪）在【猪只变动】记「转种猪」、'
                      '填种猪编号和价值；开账那天就有的填来源「期初」、头数、入群（或投产）日期、原值、开账前已提折旧。投产的下个月起每个月提折旧（每头＝原值×(1－残值率)'
                      '÷折旧月数），算种猪群的成本（再进自繁仔猪成本）；后备母猪配上种才填投产日期。淘汰：卖掉的在销售出库填种猪编号和头数，没卖的（自宰、送人）、'
                      '死亡在【猪只变动】记种猪淘汰、种猪死亡，净值转出。饲养种猪（含后备）的饲料、人工都记「种猪群」。',
                      {'no': 12, 'type': 10, 'src': 8, 'heads': 10, 'din': 15, 'dprod': 15, 'cost': 13, 'pre': 13, 'salv': 9, 'months': 9,
                       'note': 16, 'hnow': 10, 'mdep': 12, 'nv': 13, 'state': 10, 'tip': 36}, 'B4', TAB_GREEN, note_h=86, hdr_h=58, fmts=fm)
    for r in range(R0, ZZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('no')
        src, typ = c('src_i'), c('typ_i')
        M = f'MAX(1,N({c("months")}))'
        rate = f'IF({rate_of(c("salv"))}="",0,{rate_of(c("salv"))})'
        calc_cell(ws, r, C['heads'], f'=IF({c("key")}="","",IF({src}=1,IF({c("bh")}>0,{c("bh")},""),IF({src}=2,{c("gh")},"")))', INT)
        calc_cell(ws, r, C['din'], f'=IF({c("key")}="","",IF({src}=1,IF({c("bd")}>0,{c("bd")},""),IF({src}=2,IF({c("gd")}>0,{c("gd")},""),"")))', DATE_CN)
        calc_cell(ws, r, C['dprod'], f'=IF(OR({c("key")}="",{typ}=2),"",IF(ISNUMBER({c("din")}),{c("din")},""))', DATE_CN)
        calc_cell(ws, r, C['cost'], f'=IF({c("key")}="","",IF({src}=1,IF({c("bh")}>0,{c("bc")},""),IF({src}=2,{c("gv")},"")))', MONEY)
        calc_cell(ws, r, C['salv'], f'=IF({c("key")}="","",种猪残值率)', RATE)
        calc_cell(ws, r, C['months'], f'=IF({c("key")}="","",种猪月数)', INT)
        prodm = f'IF(ISNUMBER({c("dprod")}),{mon(c("dprod"))},{FAR})'
        sm = f'({prodm}+1)'
        el = f'IF({prodm}={FAR},0,MAX(0,MIN({M},1-{sm})))'
        f = {
            'key': f'=IF({tr(a)}="","",{skey(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${ZZ1},0)={j},1,0))',
            'typ_i': f'=IF({c("key")}="",0,{code_of(c("type"), ZZ_TYPES)})',
            'src_i': f'=IF({c("key")}="",0,{code_of(c("src"), ZZ_SRC)})',
            'ok': f'=IF(AND({c("key")}<>"",NOT({wild(a)}),{c("first")}=1,{typ}>0,{src}>0),1,0)',
            'bh': f'=SUMIFS({cg_("heads")},{cg_("sw")},{j},{cg_("cat_i")},5,{cg_("ok")},1)',
            'bc': f'=SUMIFS({cg_("amt")},{cg_("sw")},{j},{cg_("cat_i")},5,{cg_("ok")},1)',
            'bd': f'=_xlfn.MINIFS({cg_("date")},{cg_("sw")},{j},{cg_("cat_i")},5,{cg_("ok")},1)',
            'gh': f'=SUMIFS({bd_("heads")},{bd_("sw")},{j},{bd_("typ")},5,{bd_("ok")},1)',
            'gv': f'=SUMIFS({bd_("val")},{bd_("sw")},{j},{bd_("typ")},5,{bd_("ok")},1)',
            'gd': f'=_xlfn.MINIFS({bd_("date_u")},{bd_("sw")},{j},{bd_("typ")},5,{bd_("ok")},1)',
            'h': f'=IF(AND({c("ok")}=1,ISNUMBER({c("heads")})),MAX(0,{c("heads")}),0)',
            'im': f'=IF(OR({c("h")}=0,{src}=3,NOT(ISNUMBER({c("din")}))),0,IF({c("din")}<开账日,0,{mon(c("din"))}))',
            'ph': f'=IF({c("h")}=0,0,N({c("cost")})/{c("h")})',
            'pa': (f'=IF({c("h")}=0,0,IF(AND({src}=3,{tr(c("pre"))}<>""),N({c("pre")})/{c("h")},'
                   f'{c("ph")}*(1-{rate})*{el}/{M}))'),
            'L': f'=IF(OR({c("h")}=0,{prodm}={FAR}),0,{M}-{el})',
            's1': f'=IF({c("L")}<=0,{FAR},MAX({sm},1))',
            'e': f'=IF({c("L")}<=0,0,{c("s1")}+{c("L")}-1)',
            'd': f'=IF({c("L")}<=0,0,MAX(0,{c("ph")}*(1-{rate})-{c("pa")})/{c("L")})',
            'dh': f'={c("d")}*{c("h")}',
            'ch': (f'=SUMIFS({bd_("heads")},{bd_("sw")},{j},{bd_("typ")},">=8",{bd_("ok")},1)'
                   f'+SUMIFS({xs_("heads")},{xs_("sw")},{j},{xs_("ok")},1)'),
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+IF({c("ok")}=1,1,0)',
            'hnow': f'=IF({c("ok")}=0,"",{c("h")}-{c("ch")})',
            'mdep': f'=IF({c("ok")}=0,"",{c("d")})',
            'nv': (f'=IF({c("ok")}=0,"",{c("hnow")}*({c("ph")}-{c("pa")}-{c("d")}*MIN({c("L")},MAX(0,最后月序-{c("s1")}+1))))'),
            'state': (f'=IF({c("ok")}=0,"",IF({c("h")}=0,"",IF({c("hnow")}<=0,"已淘汰",IF({prodm}={FAR},"未投产",'
                      f'IF({c("L")}>0,IF(最后月序>{c("e")},"已提满","在群"),"已提满")))))'),
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{c("first")}=0', '编号重复（只认第一个）'),
                (f'{typ}=0', '类型只选 ' + '、'.join(ZZ_TYPES)),
                (f'{src}=0', '来源只选 ' + '、'.join(ZZ_SRC)),
                (f'NOT({numok(c("heads"), c("cost"), c("pre"), c("months"))})', '头数、原值、折旧月数要填数字'),
                (f'AND(OR({tr(c("din"))}<>"",{tr(c("dprod"))}<>""),OR(AND({tr(c("din"))}<>"",NOT(ISNUMBER({c("din")}))),'
                 f'AND({tr(c("dprod"))}<>"",NOT(ISNUMBER({c("dprod")})))))', DATE_BAD),
                (f'{c("h")}<=0', '没有头数（外购的在采购入库填种猪编号；自留的在猪只变动记转种猪；期初的手填）'),
                (f'N({c("cost")})<0', '原值不能是负数'),
                (f'AND({src}=1,{c("bh")}>0,ABS(N({c("cost")})-{c("bc")})>0.005)', '原值要等于采购入库这个编号的金额（不然应付和原值对不上）'),
                (f'AND({src}=1,{c("bh")}>0,N({c("heads")})<>{c("bh")})', '头数要等于采购入库这个编号的头数'),
                (f'AND({src}=2,ABS(N({c("cost")})-{c("gv")})>0.005)', '原值要等于猪只变动「转种猪」填的价值（不然批次转出和原值对不上）'),
                (f'AND({src}=2,N({c("heads")})<>{c("gh")})', '头数要等于猪只变动「转种猪」的头数'),
                (f'AND({src}<>3,{tr(c("pre"))}<>"")', '开账前已提折旧只有来源「期初」才填'),
                (f'AND({src}=3,ISNUMBER({c("din")}),{c("din")}>=开账日)', '来源「期初」是开账那天就有的，入群日期要在开账以前（开账以后的选外购或自留）'),
                (f'AND({src}<>3,ISNUMBER({c("din")}),{c("din")}<开账日)', '入群日期在开账以前：来源选「期初」'),
                (f'AND({src}=3,{typ}<>2,NOT(ISNUMBER({c("dprod")})),{tr(c("pre"))}="")', '期初的种猪要填投产日期（或开账前已提折旧）'),
                (f'AND(ISNUMBER({c("dprod")}),ISNUMBER({c("din")}),{c("dprod")}<{c("din")})', '投产日期早于入群日期'),
                (f'OR(N({rate})<0,N({rate})>=1)', '残值率填 0～1 之间（30% 填 30%）'),
                (f'AND({c("h")}>0,{c("ch")}>{c("h")})', '淘汰、死亡的头数比这一群的头数多'),
                (f'AND({src}=1,{c("bh")}=0,N({c("cost")})>0)', '注意：没有采购入库：付款在资金流水记「买设备、猪舍、种猪」填这个编号（原值－已付＝应付设备款）'),
                (f'AND({typ}=2,NOT(ISNUMBER({c("dprod")})))', '注意：后备母猪还没投产，不提折旧（配上种以后填投产日期）'),
                (f'AND({c("h")}>0,N({c("cost")})=0)', '注意：原值是 0（不提折旧）'),
            ], empty_if=f'AND({tr(a)}="",{tr(c("type"))}="",{tr(c("src"))}="")'),
        }
        put(ws, r, C, f, ZZ_HIDDEN, {'hnow': INT, 'mdep': MONEY, 'nv': MONEY, 'bc': MONEY, 'gv': MONEY, 'bd': DATE, 'gd': DATE,
                                     'ph': MONEY, 'pa': MONEY, 'd': '0.0000', 'dh': '0.0000'})
    finish(ws, C, ZZ_HIDDEN, C['tip'], ZZ1, last)
    dv(ws, ','.join(ZZ_TYPES), f'{C["type"]}{R0}:{C["type"]}{ZZ1}')
    dv(ws, ','.join(ZZ_SRC), f'{C["src"]}{R0}:{C["src"]}{ZZ1}')


# ===================================================================== 固定资产
def _gdzc(ws):
    C = GDc
    fm = {'buy': DATE_CN, 'cost': MONEY, 'salv': RATE, 'months': INT, 'pre': MONEY, 'disp': DATE_CN, 'damt': MONEY}
    last = list_sheet(ws, GD_SPEC, C, GD_INPUT + GD_CALC, GD_HIDDEN, GZC1, f'{CO} · 固定资产（猪舍、设备、车辆；每月自动折旧）',
                      '每项资产一行：用途决定折旧算到哪里（种猪群、商品猪（共同）、制造费用是猪的成本；管理费用、销售费用进利润表）。购置的下个月开始提折旧，提满为止'
                      '（最后一个月补尾差）；开账前已提的不填就按月数自动算。开账以后买的：付款在资金流水记「买设备、猪舍、种猪」填资产编号（原值－已付＝应付设备款）。'
                      '卖掉或报废：填处置日期、处置价款（收钱也在资金流水记，填资产编号），利润表自动算处置损益。',
                      {'no': 10, 'name': 18, 'kind': 8, 'use': 14, 'buy': 15, 'cost': 13, 'salv': 9, 'months': 10, 'pre': 13, 'disp': 15,
                       'damt': 12, 'note': 16, 'mdep': 11, 'accum': 13, 'tip': 34}, 'C4', TAB_ORANGE, note_h=58, hdr_h=44, fmts=fm)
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
        f = {
            'key': f'=IF({tr(a)}="","",{skey(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${GZC1},0)={j},1,0))',
            'use_i': f'=IF({tr(c("name"))}="",0,{code_of(c("use"), USES, USE_ALIAS)})',
            'acq': f'=IF(ISNUMBER({c("buy")}),{mon(c("buy"))},0)',
            'di': f'=IF(ISNUMBER({c("disp")}),{mon(c("disp"))},{FAR})',
            'ok': (f'=IF(AND({c("key")}<>"",{c("first")}=1,{tr(c("name"))}<>"",{c("use_i")}>0,ISNUMBER({c("buy")}),N({c("cost")})>0,'
                   f'N({c("months")})>0,N({rate})>=0,N({rate})<1,{numok(c("pre"), c("damt"))},{c("di")}>=1,'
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
                (f'{tr(c("use"))}=""', '用途没选（折旧算到哪里）'),
                (f'{c("use_i")}=0', '用途只选 ' + '、'.join(USES)),
                (f'NOT(ISNUMBER({c("buy")}))', '缺购置日期（要填日期）'),
                (f'N({c("cost")})<=0', '缺原值'),
                (f'N({c("months")})<=0', '缺折旧月数'),
                (f'OR(N({rate})<0,N({rate})>=1)', '残值率填 0～1 之间（5% 填 5%）'),
                (f'NOT({numok(c("pre"), c("damt"))})', '开账前已提、处置价款要填数字'),
                (f'AND(ISNUMBER({c("disp")}),{c("disp")}<{c("buy")})', '处置日期早于购置日期'),
                (f'AND({tr(c("pre"))}<>"",{c("acq")}>=1)', '开账以后买的，开账前已提折旧不用填'),
                (f'{c("di")}<1', '（开账前已处置，不计）'),
                (f'AND(N({c("damt")})<>0,NOT(ISNUMBER({c("disp")})))', '注意：填了处置价款，没填处置日期（不算）'),
                (f'AND({c("key")}<>"",ISNUMBER(MATCH({esc(c("key"))},种猪键,0)))', '注意：编号跟【种猪台账】的一样（资金流水付款算这里的）'),
            ], empty_if=f'AND({tr(a)}="",{tr(c("name"))}="",N({c("cost")})=0)'),
        }
        put(ws, r, C, f, GD_HIDDEN, {'mdep': MONEY_Z, 'accum': MONEY, 'cap': MONEY, 'base': MONEY, 'adj': MONEY, 'cumd': MONEY, 'onet': MONEY})
    finish(ws, C, GD_HIDDEN, C['tip'], GZC1, last)
    dv(ws, ','.join(GD_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{GZC1}')
    dv(ws, ','.join(USES), f'{C["use"]}{R0}:{C["use"]}{GZC1}')


# ===================================================================== 长期待摊
def _tx(ws):
    C = TXc
    fm = {'cost': MONEY, 'start': 'yyyy"年"m"月"', 'months': INT, 'pre': MONEY}
    last = list_sheet(ws, TX_SPEC, C, TX_INPUT, TX_HIDDEN, TX1, f'{CO} · 长期待摊（猪舍改造、预付的土地租金…分几个月摊）',
                      '每项一行：用途（摊销算到哪里）、金额、开始摊销的月份、摊销月数。开始的那个月就摊，每月摊销额＝金额÷月数，摊完为止（最后一个月补尾差）；'
                      '开账前已摊的不填就按开始月份到开账的月数自动算。开账以后发生的：付款在资金流水记「买设备、猪舍、种猪」填这个编号（金额－已付＝应付设备款）。',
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
                (f'{tr(c("use"))}=""', '用途没选（摊销算到哪里）'),
                (f'{c("use_i")}=0', '用途只选 ' + '、'.join(USES)),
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
