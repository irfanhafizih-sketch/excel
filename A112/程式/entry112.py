"""Build A112-1_录入本.xlsx (entry book): 填写说明, 基础资料 (① 设置, ② 资金账户, ③ 收支类别), 车辆信息 (证照、保险到期提醒, 折旧),
人员, 往来单位, 线路运价 (this file), 拉运登记, 车辆费用 (entry112b), 资金台帐, 工资表, 商贸进货, 商贸销售, 商贸库存, 往来调整, 发票登记,
期初余额 (entry112c). The report book (-2) adds everything up for the month picked on its 首页.
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金台帐: the money still counts in the account, the
row goes to 待查 until it is fixed)."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from ebase112 import *
from calc112 import check_name
from presets112 import *
import guide112
import entry112b
import entry112c


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _gd(s[GD])
    _jc(s[JC])
    _cl(s[CLV])
    _ry(s[RY])
    _dw(s[DW])
    _xl(s[XL])
    entry112b.build_ly(s[LY])
    entry112b.build_fy(s[FY])
    entry112c.build_zj(s[ZJ])
    entry112c.build_gz(s[GZ])
    entry112c.build_cg(s[CG])
    entry112c.build_xs(s[XS])
    entry112c.build_kc(s[KC])
    entry112c.build_tz(s[TZ])
    entry112c.build_fp(s[FP])
    entry112c.build_qc(s[QC])
    _counts(s[JC])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 798, len(MSGS)
    names = {'提示': f"{q(MSG)}$A$2:$A$800"}
    for i, nm_ in enumerate(HC_ITEMS):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    names.update({
        '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '账户类型码': rng(JC, JCh['acctype'], ACC0, ACC1), '账户第一个': rng(JC, JCh['accfirst'], ACC0, ACC1),
        '账户有效': rng(JC, JCh['accok'], ACC0, ACC1),
        '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, JCh['cattype'], CAT0, CAT1),
        '类别板块码': rng(JC, JCh['catbk'], CAT0, CAT1), '类别组': rng(JC, JCh['catgrp'], CAT0, CAT1),
        '类别月数': rng(JC, JCh['catmon'], CAT0, CAT1), '类别有效': rng(JC, JCh['catok'], CAT0, CAT1),
        '单位': dw_('name'), '单位有效': dw_('ok'), '单位类型码': dw_('type_i'), '单位税点': dw_('rate_u'), '单位运费税点': dw_('frate_u'),
        '人员': ry_('name'), '人员有效': ry_('ok'), '人员岗位码': ry_('post_i'), '人员板块码': ry_('bk_i'), '人员车号': ry_('veh'),
        '人员基本工资': ry_('base'),
        '车辆键': cl_('key'), '车辆有效': cl_('ok'), '车辆主车': cl_('mv'), '车辆类别码': cl_('own_i'), '车辆结算单位': cl_('q'),
        '车辆结算方式码': cl_('mode_i'), '车辆扣减': cl_('cut'), '车辆驾驶员': cl_('drv'),
        '线路名键': xl_('nk'), '线路版本键': xl_('vk'), '线路有效': xl_('ok'), '线路客户': xl_('cust'), '线路客户序': xl_('cust_i'),
        '线路货物': xl_('goods'), '线路起运地': xl_('from'), '线路目的地': xl_('to'), '线路系数': xl_('coef'), '线路计价码': xl_('way_i'),
        '线路运价': xl_('price_u'), '线路外部车运价': xl_('eprice_u'), '线路提成码': xl_('cway_i'), '线路提成单价': xl_('cprice'),
        '线路料计价码': xl_('mway_i'), '线路料单价': xl_('mprice'),
    })

    def dyn(sh, c, r0, r1, how='"?*"'):
        cnt = f'COUNTIF({q(sh)}${c}${r0}:${c}${r1},{how})' if how != 'A' else f'COUNTA({q(sh)}${c}${r0}:${c}${r1})'
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,{cnt}),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_车费类别': dyn(JC, VCL, CAT0, CAT1),
                  'L_单位': dyn(DW, DWc['name'], R0, DW1), 'L_人员': dyn(RY, RYc['name'], R0, RY1),
                  'L_车辆': dyn(CLV, CLc['no'], R0, CL1, 'A'), 'L_线路': dyn(XL, XLc['ul'], R0, XL1),
                  'L_对方': dyn(DW, DWc['name'], R0, DW1)})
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


def _counts(ws):
    """红字、注意 counts of every sheet (首页 of the report book reads them): AE5.. 红字, then 注意"""
    tipcols = {JC: None, CLV: (CLc, CL1), RY: (RYc, RY1), DW: (DWc, DW1), XL: (XLc, XL1), LY: (LYc, LY1), FY: (FYc, FY1),
               ZJ: (ZJc, ZJ1), GZ: (GZc, GZ1), CG: (CGc, CG1), XS: (XSc, XS1), KC: (KCc, KC1), TZ: (TZc, TZ1), FP: (FPc, FP1),
               QC: (QCc, QC1)}
    n = len(COUNT_SHEETS)
    helper(ws, 4, HC2, '红字／注意（首页）')
    for i, sh in enumerate(COUNT_SHEETS):
        if sh == JC:
            rngs = [f'$A${max(SET.values()) + 1}', f'${ACCc["tip"]}${ACC0}:${ACCc["tip"]}${ACC1}',
                    f'${CATc["tip"]}${CAT0}:${CATc["tip"]}${CAT1}']
        else:
            cm, r1 = tipcols[sh]
            rngs = [f"{q(sh)}${cm['tip']}${R0}:${cm['tip']}${r1}"]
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
    for head_, body in guide112.ENTRY_GUIDE:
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
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'Q')
    note(ws, '淡黄格手填、灰格自动、淡绿格是默认值（可以改）。先填开账日期（从这一天开始用这套账，最好是月初 1 号）和账套名称。② 资金账户：对公账户、私卡（许正权建行卡、'
             '李娟卡…替公司收付的个人卡）、现金、微信都在这里，期初余额填开账那天的。③ 收支类别的「类型」决定资金台帐怎么记：收款、付款冲往来单位；车辆费用（加气、修车、'
             '轮胎、信息费、罚款、保险…，也是【车辆费用】的下拉）要选费用组；费用、其他收入选板块（运输、商贸、公共）；司机往来（预支、报销款、还回）进司机的备用金；'
             '发工资冲应付工资；缴税冲应交税费。保险这种一次付一年的，「默认摊销月数」填 12。',
         'Q', height=86)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 46, 'B': 16, 'C': 2, 'D': 18, 'E': 8, 'F': 14, 'G': 34, 'H': 14, 'I': 30, 'J': 2, 'K': 14, 'L': 10, 'M': 8,
                'N': 15, 'O': 10, 'P': 40, 'Q': 30, 'R': 2})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k in ('open', 'remind') else RATE if k in ('rate', 'salv') else
            MONEY if k == 'stock0' else None)
        ws.row_dimensions[row].height = 30
    ws[f'B{SET["open"]}'] = _datetime.date(2027, 1, 1)
    dv(ws, ','.join(ALLOC_WAYS), f'B{SET["alloc"]}')
    b = lambda k: f'$B${SET[k]}'
    dates = [f'_xlfn.MAXIFS({rr("du")},{rr("mi")},">0")' for rr in (ly_, zj_, gz_, cg_, xs_, kc_, tz_, fp_)]
    dates += [f'_xlfn.MAXIFS({fy_("du")},{fy_("mi")},">0",{fy_("pre")},0)']
    # 车辆处置也算一笔记录（处置那个月的折旧要算到，处置收益才对得上）
    dates += [f'_xlfn.MAXIFS({cl_("disp")},{cl_("ok")},1,{cl_("di")},"<="&{N_MON})']
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2027,1,1))', DATE),
               ('提醒日', f'=IF(ISNUMBER({b("remind")}),INT({b("remind")}),TODAY())', DATE),
               ('提醒天数', f'=IF(ISNUMBER({b("days")}),MAX(0,INT({b("days")})),30)', INT),
               ('默认税点', f'=IF({rate_of(b("rate"))}="",0.13,{rate_of(b("rate"))})', '0.0000'),
               ('分摊方式码', f'=IF({tr(b("alloc"))}="",1,MAX(1,{code_of(b("alloc"), ALLOC_WAYS)}))', INT),
               ('残值率', f'=IF({rate_of(b("salv"))}="",0.05,{rate_of(b("salv"))})', '0.0000'),
               ('默认折旧月数', f'=IF(ISNUMBER({b("vmonths")}),MAX(1,INT({b("vmonths")})),48)', INT),
               ('开账库存', f'=N({b("stock0")})', MONEY),
               ('最后记录日', f'=MAX(${HC}$5,{",".join(dates)})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(f"${HC}$13", f"${HC}$5")}))', INT)]
    assert [h[0] for h in helpers] == HC_ITEMS
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    tips = [(f'AND({tr(b("open"))}<>"",NOT(ISNUMBER({b("open")})))', '开账日期要填日期'),
            (f'AND(ISNUMBER({b("open")}),DAY(N({b("open")}))<>1)', '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
            (f'AND({tr(b("remind"))}<>"",NOT(ISNUMBER({b("remind")})))', '提醒日期要填日期（空着＝今天）'),
            (f'NOT({numok(b("days"), b("vmonths"), b("stock0"))})', '提醒天数、折旧月数、库存金额要填数字'),
            (f'AND({tr(b("rate"))}<>"",{rate_of(b("rate"))}="")', '税点要填数字（13% 这样）'),
            (f'AND({tr(b("salv"))}<>"",{rate_of(b("salv"))}="")', '残值率要填数字（5% 这样）'),
            (f'AND({tr(b("alloc"))}<>"",{code_of(b("alloc"), ALLOC_WAYS)}<1)', '公共费用分到板块只选 ' + '、'.join(ALLOC_WAYS))]
    last_set = max(SET.values())
    c = auto(ws, last_set + 1, 'A', codechain(tips), None)
    c.font = F_WARN
    cf_bad(ws, f'A{last_set + 1}', f'AND(LEN($A${last_set + 1})>0,LEFT($A${last_set + 1},2)<>"注意")')
    cf_remind(ws, f'A{last_set + 1}', f'LEFT($A${last_set + 1},2)="注意"')
    # ② 资金账户
    section(ws, 3, '② 资金账户（最多 20 个：对公账户、私卡、现金、微信…）', 'D')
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
        ty = f'IF({tr(tyc)}="",1,{code_of(tyc, ACC_TYPES)})'
        helper(ws, i, JCh['acctype'], f'=IF({tr(a)}="",0,{ty})', INT)
        helper(ws, i, JCh['accfirst'], f'=IF({tr(a)}="",0,IFERROR(IF(MATCH({esc(tr(a))},${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},0)={j},1,0),0))', INT)
        helper(ws, i, JCh['accok'], f'=IF(AND({JCh["accfirst"]}{i}=1,{JCh["acctype"]}{i}>0,{numok(opc)},NOT({wild(a)}),NOT({spaced(a)})),1,0)', INT)
        auto(ws, i, ACCc['bal'], (f'=IF({JCh["accok"]}{i}=0,"",ROUND(N({opc})+SUMIFS({zj_("net")},{zj_("acc_i")},{j})'
                                   f'-SUMIFS({zj_("net")},{zj_("peer_i")},{j},{zj_("eff")},{CT["内部转账"]}),2))'), MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (spaced(a), SPACE_MSG),
            (f'AND({tr(a)}="",OR({tr(tyc)}<>"",{tr(opc)}<>""))', '缺账户名称'),
            (f'AND({tr(a)}<>"",{JCh["accfirst"]}{i}=0)', '账户名称重复（只认第一个）'),
            (f'AND({tr(a)}<>"",{ty}<1)', '类型只选 ' + '、'.join(ACC_TYPES)),
            (f'NOT({numok(opc)})', '期初余额要填数字'),
        ]), None)
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    # ③ 收支类别
    section(ws, 3, '③ 收支类别（资金台帐、车辆费用用；类型决定怎么记）', 'K')
    heads(ws, 4, 'K', ['类别名称★', '类型★', '板块\n（费用、\n其他收入）', '费用组\n（车辆费用）', '默认摊销\n月数', '说明', '提示'], height=44)
    cat_name = rng(JC, CATc['name'], CAT0, CAT1)
    for i in range(CAT0, CAT1 + 1):
        p = CATEGORIES[i - CAT0] if i - CAT0 < len(CATEGORIES) else (None,) * 6
        nm_, ty_, bk_, gp_, mo_, note_ = p
        inp(ws, i, CATc['name'], nm_)
        inp(ws, i, CATc['type'], ty_)
        inp(ws, i, CATc['bk'], bk_ or None)
        inp(ws, i, CATc['grp'], gp_ or None)
        inp(ws, i, CATc['mon'], mo_, INT)
        inp(ws, i, CATc['note'], note_ or None).alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        j = i - CAT0 + 1
        c = lambda k: f'{CATc[k]}{i}'
        h = lambda k: f'{JCh[k]}{i}'
        ty = code_of(c('type'), CAT_TYPES)
        helper(ws, i, JCh['cattype'], f'=IF({tr(a)}="",0,{ty})', INT)
        # 板块: 车辆费用＝运输; 费用、其他收入＝填的（费用没填＝公共，其他收入没填＝公共）; 别的类型不用
        bkc = bk_code(c('bk'))
        helper(ws, i, JCh['catbk'], (f'=IF({h("cattype")}={CT["车辆费用"]},{B_YS},IF(OR({h("cattype")}={CT["费用"]},{h("cattype")}={CT["其他收入"]}),'
                                     f'IF({bkc}=0,{B_GG},{bkc}),0))'), INT)
        helper(ws, i, JCh['catgrp'], f'=IF({h("cattype")}<>{CT["车辆费用"]},0,IF({tr(c("grp"))}="",{N_VG},{code_of(c("grp"), VG)}))', INT)
        helper(ws, i, JCh['catmon'], f'=IF(ISNUMBER({c("mon")}),MAX(1,INT({c("mon")})),1)', INT)
        helper(ws, i, JCh['catfirst'], f'=IF({tr(a)}="",0,IFERROR(IF(MATCH({esc(tr(a))},{cat_name},0)={j},1,0),0))', INT)
        helper(ws, i, JCh['catok'], (f'=IF(AND({h("catfirst")}=1,{h("cattype")}>0,{h("catbk")}>=0,{h("catgrp")}>=0,NOT({wild(a)}),NOT({spaced(a)}),'
                                     f'{numok(c("mon"))}),1,0)'), INT)
        prev = f'{JCh["catvc"]}{i - 1}' if i > CAT0 else '0'
        helper(ws, i, JCh['catvc'], f'={prev}+IF(AND({h("catok")}=1,{h("cattype")}={CT["车辆费用"]}),1,0)', INT)
        helper(ws, i, VCL, (f'=IFERROR(INDEX({cat_name},MATCH({j},${JCh["catvc"]}${CAT0}:${JCh["catvc"]}${CAT1},0))&"","")'), GEN)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (spaced(a), SPACE_MSG),
            (f'AND({tr(a)}="",OR({tr(c("type"))}<>"",{tr(c("bk"))}<>"",{tr(c("grp"))}<>""))', '缺类别名称'),
            (f'AND({tr(a)}<>"",{h("catfirst")}=0)', '类别名称重复（只认第一个）'),
            (f'AND({tr(a)}<>"",{tr(c("type"))}="")', '类型没选'),
            (f'AND({tr(a)}<>"",{h("cattype")}<1)', '类型只选 ' + '、'.join(CAT_TYPES)),
            (f'AND({tr(a)}<>"",{bkc}<0)', '板块只选 运输、商贸、公共'),
            (f'AND({tr(a)}<>"",{h("catgrp")}<0)', '费用组只选 ' + '、'.join(VG)),
            (f'NOT({numok(c("mon"))})', '默认摊销月数要填数字'),
            (f'AND({tr(a)}<>"",{tr(c("bk"))}<>"",{h("cattype")}<>{CT["费用"]},{h("cattype")}<>{CT["其他收入"]},{h("cattype")}<>{CT["车辆费用"]})',
             '注意：只有费用、其他收入才用板块（这个不算）'),
            (f'AND({tr(a)}<>"",{tr(c("grp"))}<>"",{h("cattype")}<>{CT["车辆费用"]})', '注意：只有车辆费用才用费用组（这个不算）'),
        ]), None)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(BKS), f'{CATc["bk"]}{CAT0}:{CATc["bk"]}{CAT1}')
    dv(ws, ','.join(VG), f'{CATc["grp"]}{CAT0}:{CATc["grp"]}{CAT1}')
    for k in list(JCh.values()) + [HC, VCL]:
        ws.column_dimensions[k].hidden = True
    for x in (ACCc['tip'], CATc['tip']):
        r0, r1 = (ACC0, ACC1) if x == ACCc['tip'] else (CAT0, CAT1)
        tip_rules(ws, x, r0, r1)


# ===================================================================== 车辆信息
def _cl(ws):
    C = CLc
    fm = {k: DATE_CN for k in CL_DATES}
    fm.update({k: MONEY for k in ('jq_a', 'tax', 'sy_a', 'yw_a', 'cost', 'pre', 'damt', 'cut')})
    fm.update({'no': TEXT, 'main': TEXT, 'sz': GEN, 'sj': GEN, 'cs': GEN, 'phone': TEXT})
    last = list_sheet(ws, CL_SPEC, C, CL_INPUT + CL_CALC, CL_HIDDEN, CL1, f'{CO} · 车辆信息（自有车、外部车；证照、保险到期自动提醒）',
                      '每台车一行（挂车另起一行，车型填「挂车」、所属主车填它的主车）。类别★：自有、外部。拉运登记、车辆费用填的车号都要在这里。证照、保险的日期到了（比提醒日期早）'
                      '变红，快到了（【基础资料】的提前天数以内）变橙，「到期提醒」写出来是哪几样；行驶证、营运证、加气本只填年月（1 号）＝那个月月底到期。外部车：结算单位＝运费付给谁'
                      '（往来单位，例如车主、车队）；结算方式空着＝扣费用（我们替它付的加气、修车从它的运费里扣），只结运费＝替它付的算我们的成本；运价扣减＝每吨（方、车）比线路的外部车运价'
                      '少多少。自有车填原值、购置日期就按月提折旧（购置的下个月开始，提满为止；开账前已提的不填按月数自动算）。',
                      {'no': 12, 'own': 8, 'kind': 7, 'main': 11, 'owner': 8, 'corp': 9, 'drv': 14, 'phone': 13, 'settle': 13, 'mode': 10,
                       'cut': 14, 'd_xs': 12, 'd_yy': 12, 'd_jq': 12, 'keep': 8, 'ins': 10, 'jq_s': 12, 'jq_e': 12, 'jq_a': 10, 'tax': 8,
                       'sy_s': 12, 'sy_e': 12, 'sy_a': 11, 'yw_s': 12, 'yw_e': 12, 'yw_a': 9, 'prem': 11, 'sz': 6, 'sj': 6, 'cs': 6,
                       'cost': 12, 'buy': 12, 'months': 8, 'pre': 11, 'disp': 12, 'damt': 11, 'note': 14, 'remind': 34, 'next': 12, 'mdep': 10,
                       'tip': 34}, 'B4', TAB_ORANGE, note_h=100, hdr_h=72, fmts=fm)
    for r in range(R0, CL1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('no')
        empty = f'AND({tr(a)}="",{tr(c("own"))}="",{tr(c("owner"))}="",N({c("cost")})=0)'
        calc_cell(ws, r, C['months'], f'=IF(OR({empty},N({c("cost")})<=0),"",默认折旧月数)', INT)
        fa = c('fa')
        rate = '残值率'
        due_cells = [c(k) for k, _ in DUE_ITEMS]
        e = [c(f'e{i}') for i in range(1, 7)]
        mrow = f'IF({tr(c("main"))}="",0,IFERROR(MATCH({esc(skey(c("main")))},${C["key"]}${R0}:${C["key"]}${CL1},0),0))'
        main_ok = f'AND({mrow}>0,INDEX(${C["kind_i"]}${R0}:${C["kind_i"]}${CL1},MAX(1,{mrow}))=1)'
        q_ = c('q')
        okb = (f'AND({c("key")}<>"",{c("first")}=1,{c("own_i")}>0,{c("kind_i")}>0,OR({c("kind_i")}=1,{main_ok}),{q_}>=0,{c("mode_i")}>0,'
               f'{numok(c("cut"), c("cost"), c("pre"), c("damt"), c("jq_a"), c("tax"), c("sy_a"), c("yw_a"))},'
               + ','.join(f'OR({tr(c(k))}="",ISNUMBER({c(k)}))' for k in CL_DATES) + ')')
        prev = f'${C["cnt"]}${R0}:{C["cnt"]}{r - 1}' if r > R0 else None
        f = {
            'key': f'=IF({tr(a)}="","",{skey(a)})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${CL1},0)={j},1,0))',
            'own_i': f'=IF({tr(c("own"))}="",0,MAX(-1,{code_of(c("own"), OWN_TYPES)}))',
            'kind_i': f'=IF({tr(c("kind"))}="",1,{code_of(c("kind"), KIND_TYPES)})',
            'q': f'=IF({tr(c("settle"))}="",0,IFERROR(MATCH({esc(tr(c("settle")))},单位,0),-1))',
            'mode_i': f'=IF({tr(c("mode"))}="",1,{code_of(c("mode"), MODE_TYPES)})',
            'fa': f'=IF(N({c("cost")})>0,1,0)',
            'acq': f'=IF(ISNUMBER({c("buy")}),{mon(c("buy"))},0)',
            'di': f'=IF(ISNUMBER({c("disp")}),{mon(c("disp"))},{FAR})',
            'ok': (f'=IF(AND({okb},OR({fa}=0,AND({c("kind_i")}=1,ISNUMBER({c("buy")}),N({c("months")})>0,OR({tr(c("pre"))}="",{c("acq")}<1))),'
                   f'OR({tr(c("disp"))}="",AND(ISNUMBER({c("disp")}),{c("di")}>=1,{c("di")}<={N_MON},'
                   f'OR({fa}=0,N({c("disp")})>=N({c("buy")}))))),1,0)'),
            'mv': f'=IF({c("ok")}=0,0,IF({c("kind_i")}=2,{mrow},{j}))',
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
            'gain': (f'=IF(AND({c("ok")}=1,{c("di")}>=1,{c("di")}<={N_MON}),ROUND(N({c("damt")})-IF({fa}=1,N({c("cost")})-{c("cumd")},0),2),0)'),
            'cnt': f'=IF({c("ok")}=1,{("MAX(" + prev + ")+1") if prev else "1"},0)',
            'prem': f'=IF(N({c("jq_a")})+N({c("tax")})+N({c("sy_a")})+N({c("yw_a")})=0,"",N({c("jq_a")})+N({c("tax")})+N({c("sy_a")})+N({c("yw_a")}))',
        }
        for i_, (k, lab) in enumerate(DUE_ITEMS, 1):
            f[f'e{i_}'] = '=' + due_of(c(k), k in DUE_MONTHLY)
        f['mind'] = f'=IF(COUNTIF({e[0]}:{e[-1]},">0")=0,0,_xlfn.MINIFS({e[0]}:{e[-1]},{e[0]}:{e[-1]},">0"))'
        parts = []
        for i_, (k, lab) in enumerate(DUE_ITEMS, 1):
            x = e[i_ - 1]
            parts.append(f'IF({x}=0,"",IF({x}<提醒日,"{lab}已过期"&(提醒日-{x})&"天；",IF({x}-提醒日<=提醒天数,"{lab}还有"&({x}-提醒日)&"天；","")))')
        txt = '&'.join(parts)
        f['remind'] = f'=IF({tr(a)}="","",IF(LEN({txt})=0,"",LEFT({txt},LEN({txt})-1)))'
        f['next'] = f'=IF(OR({tr(a)}="",{c("mind")}=0),"",{c("mind")})'
        f['tip'] = codechain([
            (wild(a), WILD_MSG),
            (f'{tr(a)}=""', '缺车号'),
            (f'{c("first")}=0', '车号重复（只认第一个）'),
            (f'{tr(c("own"))}=""', '类别没选（自有、外部）'),
            (f'{c("own_i")}<1', '类别只选 自有、外部'),
            (f'{c("kind_i")}<1', '车型只选 主车、挂车（空＝主车）'),
            (f'AND({c("kind_i")}=2,{tr(c("main"))}="")', '挂车要填所属主车'),
            (f'AND({c("kind_i")}=2,{mrow}=0)', '所属主车不在这张表'),
            (f'AND({c("kind_i")}=2,NOT({main_ok}))', '所属主车要是主车（不能是挂车）'),
            (f'{q_}<0', '结算单位不在【往来单位】表'),
            (f'{c("mode_i")}<1', '结算方式只选 扣费用、只结运费'),
            (f'NOT({numok(c("cut"), c("cost"), c("pre"), c("damt"), c("jq_a"), c("tax"), c("sy_a"), c("yw_a"))})',
             '运价扣减、原值、开账前已提、处置价款、保险金额要填数字'),
            ('NOT(AND(' + ','.join(f'OR({tr(c(k))}="",ISNUMBER({c(k)}))' for k in CL_DATES) + '))', '日期要填真的日期（2026-8-15 这样）'),
            (f'AND({fa}=1,{c("kind_i")}=2)', '挂车的原值填在主车上（挂车不单独算折旧）'),
            (f'AND({fa}=1,NOT(ISNUMBER({c("buy")})))', '有原值要填购置日期'),
            (f'AND({fa}=1,N({c("months")})<=0)', '缺折旧月数'),
            (f'AND({fa}=1,ISNUMBER({c("disp")}),N({c("disp")})<N({c("buy")}))', '处置日期早于购置日期'),
            (f'AND({fa}=1,{tr(c("pre"))}<>"",{c("acq")}>=1)', '开账以后买的，开账前已提折旧不用填'),
            (f'AND(ISNUMBER({c("disp")}),{c("di")}>{N_MON})', MON_MSG),
            (f'AND(ISNUMBER({c("disp")}),{c("di")}<1)', '（开账前已处置，不计）'),
            (f'AND({c("own_i")}=2,{tr(c("settle"))}="",{c("kind_i")}=1)', '注意：外部车没填结算单位（它的运费付不出去）'),
            (f'AND({c("own_i")}=1,OR({tr(c("settle"))}<>"",{tr(c("mode"))}<>"",N({c("cut")})<>0))', '注意：结算单位、结算方式、运价扣减只有外部车用'),
            (f'AND({fa}=1,{c("own_i")}=2)', '注意：外部车一般不填原值（填了会算折旧）'),
            (f'AND(N({c("damt")})<>0,NOT(ISNUMBER({c("disp")})))', '注意：填了处置价款，没填处置日期（不算）'),
        ], empty_if=empty)
        put(ws, r, C, f, CL_HIDDEN, {'mdep': MONEY_Z, 'cap': MONEY, 'base': MONEY, 'adj': MONEY, 'cumd': MONEY, 'onet': MONEY,
                                    'gain': MONEY, 'prem': MONEY_Z, 'next': DATE_CN, 'mind': DATE,
                                    **{f'e{i}': DATE for i in range(1, 7)}})
        ws.cell(r, ws[f'{C["remind"]}{r}'].column).alignment = A_WRAP
    finish(ws, C, CL_HIDDEN, C['tip'], CL1, last)
    # 证照日期：过期红、快到期橙
    for i_, (k, lab) in enumerate(DUE_ITEMS, 1):
        col_ = C[k]
        ek = f'${C[f"e{i_}"]}{R0}'
        ws.conditional_formatting.add(f'{col_}{R0}:{col_}{CL1}', FormulaRule(formula=[f'AND({ek}>0,{ek}<提醒日)'], fill=BAD_FILL, font=BAD_FONT))
        ws.conditional_formatting.add(f'{col_}{R0}:{col_}{CL1}',
                                      FormulaRule(formula=[f'AND({ek}>0,{ek}-提醒日<=提醒天数)'], fill=FILL_REMIND, font=FONT_REMIND))
    rm = f'${C["remind"]}{R0}'
    ws.conditional_formatting.add(f'{C["remind"]}{R0}:{C["next"]}{CL1}',
                                  FormulaRule(formula=[f'ISNUMBER(FIND("已过期",{rm}))'], fill=BAD_FILL, font=BAD_FONT))
    ws.conditional_formatting.add(f'{C["remind"]}{R0}:{C["next"]}{CL1}', FormulaRule(formula=[f'LEN({rm})>0'], fill=FILL_REMIND, font=FONT_REMIND))
    dv(ws, ','.join(OWN_TYPES), f'{C["own"]}{R0}:{C["own"]}{CL1}')
    dv(ws, ','.join(KIND_TYPES), f'{C["kind"]}{R0}:{C["kind"]}{CL1}')
    dv(ws, ','.join(MODE_TYPES), f'{C["mode"]}{R0}:{C["mode"]}{CL1}')
    dv(ws, '=L_单位', f'{C["settle"]}{R0}:{C["settle"]}{CL1}', warn=True)
    dv(ws, '=L_人员', f'{C["drv"]}{R0}:{C["drv"]}{CL1}', stop=False)
    print_to_last(ws, [C['no']], C['cnt'], last, CL1)


# ===================================================================== 人员
def _ry(ws):
    C = RYc
    fm = {'base': MONEY, 'b0': MONEY, 'w0': MONEY, 'lic': DATE_CN, 'qual': DATE_CN, 'join': DATE_CN, 'phone': TEXT, 'idno': TEXT, 'veh': TEXT}
    last = list_sheet(ws, RY_SPEC, C, RY_INPUT + RY_CALC, RY_HIDDEN, RY1, f'{CO} · 人员（驾驶员、管理、商贸）',
                      '每个人一行：姓名★。岗位空着＝驾驶员；板块淡绿＝按岗位（驾驶员＝运输，管理＝公共，商贸＝商贸），工资算到这个板块。常开车号、月基本工资是工资表的默认值'
                      '（只拿提成的基本工资空着）。期初备用金：开账那天他手上还有公司的钱（公司欠他报销的填负数）；期初应付工资：开账那天还欠他的工资。驾驶证、从业资格证到期也会提醒。'
                      '自有车的提成按拉运登记的驾驶员算，所以拉运登记的驾驶员名字要跟这里一样。',
                      {'name': 12, 'post': 8, 'bk': 8, 'veh': 11, 'phone': 13, 'idno': 19, 'base': 11, 'b0': 12, 'w0': 11, 'lic': 12, 'qual': 12,
                       'join': 12, 'state': 7, 'note': 14, 'remind': 26, 'tip': 30}, 'B4', TAB_ORANGE, note_h=72, hdr_h=72, fmts=fm)
    for r in range(R0, RY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        empty = f'AND({tr(a)}="",{tr(c("post"))}="",{tr(c("veh"))}="",N({c("base")})=0,N({c("b0")})=0,N({c("w0")})=0)'
        post = f'IF({tr(c("post"))}="",1,{code_of(c("post"), POSTS)})'
        pb = '0'
        for k_, b_ in sorted(POST_BK.items(), reverse=True):
            pb = f'IF({c("post_i")}={k_},{b_},{pb})'
        calc_cell(ws, r, C['bk'], f'=IF({empty},"",{bk_name(f"MAX(0,{pb})")})', GEN)
        prev = f'${C["cnt"]}${R0}:{C["cnt"]}{r - 1}' if r > R0 else None
        e1, e2 = c('e1'), c('e2')
        f = {
            'first': f'=IF({tr(a)}="",0,IFERROR(IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${RY1},0)={j},1,0),0))',
            'post_i': f'=IF({tr(a)}="",0,{post})',
            'bk_i': f'=IF({tr(c("bk"))}="",0,{bk_code(c("bk"))})',
            'v': '=' + veh_raw(c('veh')),
            'ok': (f'=IF(AND({c("first")}=1,{c("post_i")}>0,{c("bk_i")}>0,NOT({wild(a)}),NOT({spaced(a)}),{numok(c("base"), c("b0"), c("w0"))},'
                   f'{numok(c("lic"), c("qual"), c("join"))}),1,0)'),
            'e1': '=' + due_of(c('lic'), False),
            'e2': '=' + due_of(c('qual'), False),
            'cnt': f'=IF({c("ok")}=1,{("MAX(" + prev + ")+1") if prev else "1"},0)',
        }
        f['mind'] = f'=IF(AND({e1}=0,{e2}=0),0,IF({e1}=0,{e2},IF({e2}=0,{e1},MIN({e1},{e2}))))'
        parts = []
        for x, lab in ((e1, '驾驶证'), (e2, '从业资格证')):
            parts.append(f'IF({x}=0,"",IF({x}<提醒日,"{lab}已过期"&(提醒日-{x})&"天；",IF({x}-提醒日<=提醒天数,"{lab}还有"&({x}-提醒日)&"天；","")))')
        txt = '&'.join(parts)
        f['remind'] = f'=IF(OR({tr(a)}="",{c("state")}="离职"),"",IF(LEN({txt})=0,"",LEFT({txt},LEN({txt})-1)))'
        f['tip'] = codechain([
            (wild(a), WILD_MSG),
            (spaced(a), SPACE_MSG),
            (f'{tr(a)}=""', '缺姓名'),
            (f'{c("first")}=0', '姓名重复（只认第一个；同名的加个字区分）'),
            (f'{c("post_i")}<1', '岗位只选 ' + '、'.join(POSTS)),
            (f'{c("bk_i")}<=0', '板块只选 运输、商贸、公共'),
            (f'NOT({numok(c("base"), c("b0"), c("w0"))})', '基本工资、期初备用金、期初应付工资要填数字'),
            (f'NOT({numok(c("lic"), c("qual"), c("join"))})', '日期要填真的日期'),
            (f'AND({tr(c("state"))}<>"",{code_of(c("state"), STATES)}<1)', '状态只选 在职、离职'),
            (f'{c("v")}<0', '注意：常开车号不在【车辆信息】'),
        ], empty_if=empty)
        put(ws, r, C, f, RY_HIDDEN, {'e1': DATE, 'e2': DATE, 'mind': DATE})
    finish(ws, C, RY_HIDDEN, C['tip'], RY1, last)
    rm = f'${C["remind"]}{R0}'
    for col_, ek in ((C['lic'], f'${C["e1"]}{R0}'), (C['qual'], f'${C["e2"]}{R0}')):
        ws.conditional_formatting.add(f'{col_}{R0}:{col_}{RY1}', FormulaRule(formula=[f'AND({ek}>0,{ek}<提醒日)'], fill=BAD_FILL, font=BAD_FONT))
        ws.conditional_formatting.add(f'{col_}{R0}:{col_}{RY1}',
                                      FormulaRule(formula=[f'AND({ek}>0,{ek}-提醒日<=提醒天数)'], fill=FILL_REMIND, font=FONT_REMIND))
    ws.conditional_formatting.add(f'{C["remind"]}{R0}:{C["remind"]}{RY1}',
                                  FormulaRule(formula=[f'ISNUMBER(FIND("已过期",{rm}))'], fill=BAD_FILL, font=BAD_FONT))
    ws.conditional_formatting.add(f'{C["remind"]}{R0}:{C["remind"]}{RY1}', FormulaRule(formula=[f'LEN({rm})>0'], fill=FILL_REMIND, font=FONT_REMIND))
    dv(ws, ','.join(POSTS), f'{C["post"]}{R0}:{C["post"]}{RY1}')
    dv(ws, ','.join(BKS), f'{C["bk"]}{R0}:{C["bk"]}{RY1}')
    dv(ws, ','.join(STATES), f'{C["state"]}{R0}:{C["state"]}{RY1}')
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{RY1}', stop=False)
    print_to_last(ws, [C['name']], C['cnt'], last, RY1)


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    fm = {'ar0': MONEY, 'ap0': MONEY, 'o0': MONEY, 'rate': RATE, 'frate': RATE, 'phone': TEXT}
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（客户、供应商、外部车主、加气站、修理厂…）',
                      '每个单位一行：名称★、类型★。客户：余额正＝应收、负＝预收；别的类型：正＝预付（例如给加气站预存的）、负＝应付。期初应收／应付填开账那天的（同一个单位两边都有'
                      '就都填）。开票税点：这个客户开票的货款按这个税点算税款（拉运登记的料款、商贸销售默认）；运费税点：运费开票要交的税（空＝不算，交税时在资金台帐记「运费税费」）。'
                      '项目（例如凯祥料场-别跌里四标、乌什县宏顺-煤款）可以分开当几个单位，联系人写同一个人。',
                      {'name': 22, 'type': 9, 'contact': 9, 'phone': 13, 'ar0': 13, 'ap0': 13, 'o0': 12, 'rate': 10, 'frate': 10, 'note': 18,
                       'tip': 30}, 'B4', TAB_ORANGE, note_h=72, hdr_h=72, fmts=fm)
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        empty = f'AND({tr(a)}="",{tr(c("type"))}="",N({c("ar0")})=0,N({c("ap0")})=0,N({c("o0")})=0)'
        prev = f'${C["cnt"]}${R0}:{C["cnt"]}{r - 1}' if r > R0 else None
        f = {
            'first': f'=IF({tr(a)}="",0,IFERROR(IF(MATCH({esc(tr(a))},${C["name"]}${R0}:${C["name"]}${DW1},0)={j},1,0),0))',
            'type_i': f'=IF({tr(a)}="",0,{code_of(c("type"), DW_TYPES)})',
            'ok': (f'=IF(AND({c("first")}=1,{c("type_i")}>0,NOT({wild(a)}),NOT({spaced(a)}),{numok(c("ar0"), c("ap0"), c("o0"))},'
                   f'OR({tr(c("rate"))}="",{rate_of(c("rate"))}<>""),OR({tr(c("frate"))}="",{rate_of(c("frate"))}<>"")),1,0)'),
            'rate_u': f'=IF({rate_of(c("rate"))}="",-1,{rate_of(c("rate"))})',
            'frate_u': f'=IF({rate_of(c("frate"))}="",0,{rate_of(c("frate"))})',
            'cnt': f'=IF({c("ok")}=1,{("MAX(" + prev + ")+1") if prev else "1"},0)',
            'tip': codechain([
                (wild(a), WILD_MSG),
                (spaced(a), SPACE_MSG),
                (f'{tr(a)}=""', '缺名称'),
                (f'{c("first")}=0', '名称重复（只认第一个）'),
                (f'{tr(c("type"))}=""', '类型没选'),
                (f'{c("type_i")}<1', '类型只选 ' + '、'.join(DW_TYPES)),
                (f'NOT({numok(c("ar0"), c("ap0"), c("o0"))})', '期初要填数字'),
                (f'AND({tr(c("rate"))}<>"",{rate_of(c("rate"))}="")', '开票税点要填数字（13% 这样）'),
                (f'AND({tr(c("frate"))}<>"",{rate_of(c("frate"))}="")', '运费税点要填数字（9% 这样）'),
            ], empty_if=empty),
        }
        put(ws, r, C, f, DW_HIDDEN, {'rate_u': '0.0000', 'frate_u': '0.0000'})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
    print_to_last(ws, [C['name']], C['cnt'], last, DW1)


# ===================================================================== 线路运价
def _xl(ws):
    C = XLc
    fm = {'start': DATE_CN, 'dist': GEN, 'coef': GEN, 'price': '#,##0.00##', 'perkm': '#,##0.00##', 'eprice': '#,##0.00##',
          'cprice': '#,##0.00##', 'mprice': '#,##0.00##'}
    last = list_sheet(ws, XL_SPEC, C, XL_INPUT, XL_HIDDEN, XL1, f'{CO} · 线路运价（拉运登记选了线路就带出结账单位、货物、地点、单价）',
                      '一条线路一行：线路名称★（例如「道创 鸿盛达-K1」）、结账单位、起运地、目的地、货物、计价方式（按吨、按方、按车；空＝按吨）、系数（按方的：方数＝净重÷系数）、'
                      '运价（每吨／方／车；空着填运距和每公里单价：运价＝运距×每公里单价）。外部车运价＝外部车按什么价结（空＝跟运价一样）；提成单价＝自有车司机每吨／方／车的提成'
                      '（提成方式空＝跟计价方式一样，例如按方计价、按车给提成就填「按车」）；料单价＝料＋运的（例如四标），每吨（方）卖料的价。调价：同一个线路名称另起一行、填起用日期，'
                      '拉运登记按日期用最近的那一行。路线不固定的，临时的可以不选线路，直接在拉运登记填单价。',
                      {'name': 22, 'start': 12, 'cust': 16, 'from': 12, 'to': 14, 'goods': 9, 'dist': 7, 'way': 8, 'coef': 8, 'price': 10,
                       'perkm': 10, 'eprice': 10, 'cway': 8, 'cprice': 9, 'mway': 8, 'mprice': 9, 'note': 14, 'tip': 30},
                      'B4', TAB_ORANGE, note_h=86, hdr_h=72, fmts=fm)
    for r in range(R0, XL1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        a = c('name')
        empty = f'AND({tr(a)}="",{tr(c("cust"))}="",N({c("price")})=0)'
        prev = f'${C["cnt"]}${R0}:{C["cnt"]}{r - 1}' if r > R0 else None
        st = f'IF(ISNUMBER({c("start")}),INT({c("start")}),0)'
        nums = numok(c('dist'), c('coef'), c('price'), c('perkm'), c('eprice'), c('cprice'), c('mprice'))
        need_coef = f'OR({c("way_i")}=2,{c("cway_i")}=2,{c("mway_i")}=2)'
        okb = (f'AND({c("f")}>0,NOT({wild(a)}),{nums},{c("way_i")}>0,{c("cway_i")}>0,{c("mway_i")}>0,{c("cust_i")}>=0,'
               f'OR({tr(c("start"))}="",ISNUMBER({c("start")})),OR(NOT({need_coef}),N({c("coef")})>0))')
        f = {
            'nk': f'=IF({tr(a)}="","",{tr(a)})',
            'f': f'=IF({c("nk")}="",0,MATCH({esc(c("nk"))},${C["nk"]}${R0}:${C["nk"]}${XL1},0))',
            'way_i': f'=IF({tr(c("way"))}="",1,{code_of(c("way"), WAYS)})',
            'cway_i': f'=IF({tr(c("cway"))}="",{c("way_i")},{code_of(c("cway"), WAYS)})',
            'mway_i': f'=IF({tr(c("mway"))}="",1,{code_of(c("mway"), MWAYS)})',
            'cust_i': f'=IF({tr(c("cust"))}="",0,IFERROR(MATCH({esc(tr(c("cust")))},单位,0),-1))',
            'ok': f'=IF(AND({okb},{c("dup")}=0),1,0)',
            'vk': f'=IF({c("ok")}=1,{c("f")}*100000+{st},0)',
            'dup': (f'=IF({c("f")}=0,0,IF(COUNTIFS(${C["f"]}${R0}:{C["f"]}{r},{c("f")},${C["start"]}${R0}:{C["start"]}{r},'
                    f'IF(ISNUMBER({c("start")}),{c("start")},""))>1,1,0))'),
            'price_u': (f'=IF(ISNUMBER({c("price")}),{c("price")},IF(AND(ISNUMBER({c("dist")}),ISNUMBER({c("perkm")})),'
                        f'ROUND({c("dist")}*{c("perkm")},4),""))'),
            'eprice_u': f'=IF(ISNUMBER({c("eprice")}),{c("eprice")},{c("price_u")})',
            'cnt': f'=IF(AND({c("f")}={j},{c("nk")}<>""),{("MAX(" + prev + ")+1") if prev else "1"},0)',
            'ul': f'=IFERROR(INDEX(${C["nk"]}${R0}:${C["nk"]}${XL1},MATCH({j},${C["cnt"]}${R0}:${C["cnt"]}${XL1},0))&"","")',
            'tip': codechain([
                (wild(a), WILD_MSG),
                (f'{tr(a)}=""', '缺线路名称'),
                (f'AND({tr(c("start"))}<>"",NOT(ISNUMBER({c("start")})))', '起用日期要填日期'),
                (f'{c("dup")}=1', '同一条线路、同一个起用日期有两行（只认上面那行）'),
                (f'{c("cust_i")}<0', '结账单位不在【往来单位】表'),
                (f'NOT({nums})', '运距、系数、单价要填数字'),
                (f'{c("way_i")}<1', '计价方式只选 按吨、按方、按车'),
                (f'{c("cway_i")}<1', '提成方式只选 按吨、按方、按车'),
                (f'{c("mway_i")}<1', '料计价只选 按吨、按方'),
                (f'AND({need_coef},N({c("coef")})<=0)', '按方的要填系数（吨／方，方数＝净重÷系数）'),
                (f'AND({c("price_u")}="",{tr(c("cust"))}<>"")', '注意：没有运价（拉运登记要自己填单价）'),
            ], empty_if=empty),
        }
        put(ws, r, C, f, XL_HIDDEN, {'price_u': '0.0000', 'eprice_u': '0.0000', 'vk': '0', 'ul': GEN, 'nk': GEN})
    finish(ws, C, XL_HIDDEN, C['tip'], XL1, last)
    dv(ws, ','.join(WAYS), f'{C["way"]}{R0}:{C["way"]}{XL1}')
    dv(ws, ','.join(WAYS), f'{C["cway"]}{R0}:{C["cway"]}{XL1}')
    dv(ws, ','.join(MWAYS), f'{C["mway"]}{R0}:{C["mway"]}{XL1}')
    dv(ws, '=L_单位', f'{C["cust"]}{R0}:{C["cust"]}{XL1}', warn=True)
    print_to_last(ws, [C['name']], C['cnt'], last, XL1)
