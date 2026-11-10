"""Build A105-1_录入本.xlsx (entry book) for a pharmaceutical CSO (合同销售组织：给药企做产品推广服务):
基础资料 (settings, tax type and rates, 20 fund accounts, 收支类别, 推广活动类型 and the papers each needs, 区域), 委托方 (药企),
供应商 (推广服务商、个体户、灵活用工平台、会务酒店), 员工, 产品, 服务合同, 费率表 (合同 × 产品 × 区域 × 生效日期: 按数量、按金额比例、
固定月费、按活动), 流向明细 (→ 服务费), 服务费结算 (one contract one month: 计算金额 → 确认金额 → 收入、应收), 推广活动 (合规台账),
成本登记 (欠供应商的), 资金台帐 (every account mixed, running balance), 佣金提成, 工资表, and the two invoice sheets that take
the 电子税务局 export pasted as it is. The report book (A105-2) adds everything up for the month picked on its 首页.
The sheets are built in entry105b.py (流向、结算、活动、成本、提成、工资) and entry105c.py (资金台帐、发票)."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase105 import *
from presets105 import *
from calc105 import esc, tr, key_of, idx, rate_of, yes, code_index, choose
import ebase105


# ===================================================================== workbook
def build_entry():
    import entry105b
    import entry105c
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC])
    _kh(s[KH])
    _gy(s[GY])
    _yg(s[YG])
    _cp(s[CP])
    _ht(s[HT])
    _fl(s[FL])
    entry105b.build_lx(s[LX])
    entry105b.build_js(s[JS])
    entry105b.build_hd(s[HD])
    entry105b.build_cb(s[CB])
    entry105b.build_tc(s[TC])
    entry105b.build_gz(s[GZ])
    entry105c.build_zj(s[ZJ])
    entry105c.build_fp(s[XX], '销项')
    entry105c.build_fp(s[JX], '进项')
    for ws in wb.worksheets:                     # the problem tips: wide enough for the longest message (about 37 characters)
        for c in ws[3]:
            if c.value in ('提示', '问题提示'):
                ws.column_dimensions[c.column_letter].width = 68
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    for k, v in entry_names().items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def entry_names():
    names = {'提示': f"{q(MSG)}$A$2:$A$600"}
    for i, nm_ in enumerate(HELPERS):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    J = lambda c, r0, r1: rng(JC, c, r0, r1)
    names.update({'账户': J(ACCc['name'], ACC0, ACC1), '账户期初': J(ACCc['open'], ACC0, ACC1), '账户类型码': J('AC', ACC0, ACC1),
                  '类别': J(CATc['name'], CAT0, CAT1), '类别类型码': J('AD', CAT0, CAT1), '类别项目码': J('AE', CAT0, CAT1),
                  '活动类型': J(ATc['name'], AT0, AT1), '要签到表': J('AG', AT0, AT1), '要照片': J('AH', AT0, AT1), '要纪要': J('AI', AT0, AT1),
                  '要发票': J('AJ', AT0, AT1), '区域': J(RGc['name'], RG0, RG1)})
    for sh, C, r1, cols in (
            (KH, KHc, KH1, [('name', '委托方'), ('nm_u', '委托方开票名'), ('need_u', '委托方要票'), ('term_u', '委托方账期'),
                            ('ncon', '委托方合同数'), ('con1', '委托方唯一合同')]),
            (GY, GYc, GY1, [('name', '供应商'), ('nm_u', '供应商开票名'), ('need_u', '供应商要票'), ('term_u', '供应商账期')]),
            (YG, YGc, YG1, [('name', '员工'), ('dept', '员工部门'), ('line_i', '员工计入码'), ('base', '员工基本工资')]),
            (CP, CPc, CP1, [('name', '产品'), ('cus_i', '产品委托方序')]),
            (HT, HTc, HT1, [('no', '合同号'), ('key', '合同键'), ('ok', '合同有效'), ('cus_i', '合同委托方序'), ('cus', '合同委托方'),
                            ('S', '合同起'), ('E', '合同止'), ('rate_u', '合同税率'), ('need_u', '合同要票'), ('term_u', '合同账期'),
                            ('ocu', '合同开账未收'), ('oiu', '合同开账未开票'), ('recv', '合同已收'), ('inv', '合同已开票')]),
            (FL, FLc, FL1, [('code', '费率键'), ('mode_i', '费率方式码'), ('price_u', '费率单价'), ('ck', '费率合同序'), ('eff_u', '费率生效'),
                            ('until', '费率到'), ('ok', '费率有效')]),
            (LX, LXc, LX1, [('ck', '流向合同序'), ('mi', '流向月序'), ('fee_u', '流向服务费'), ('ok', '流向有效')]),
            (JS, JSc, JS1, [('key', '结算单号键'), ('ckr', '结算合同行'), ('ck', '结算合同序'), ('mi', '结算月序'), ('ok', '结算有效'),
                            ('amt_u', '结算金额'), ('net_u', '结算不含税'), ('rd', '结算入账日'), ('due', '结算到期'), ('cus_i', '结算委托方序'),
                            ('pend_u', '结算待确认'), ('need_u', '结算要票')]),
            (HD, HDc, HD1, [('key', '活动键'), ('con', '活动合同号'), ('ck', '活动合同序'), ('mi', '活动月序'), ('ok', '活动有效'),
                            ('fee_u', '活动服务费'), ('date_u', '活动日期')]),
            (CB, CBc, CB1, [('ck', '成本合同序'), ('amt_u', '成本金额'), ('date_u', '成本日期'), ('act_i', '成本活动行'),
                            ('sup_i', '成本供应商序'), ('due', '成本到期'), ('need_u', '成本要票')]),
            (ZJ, ZJc, ZJ1, [('date_u', '资金日期'), ('ck', '资金合同序'), ('recv', '资金收款'), ('paid', '资金付款'), ('pl', '资金损益'),
                            ('ct', '资金类型'), ('act_i', '资金活动行'), ('cus_i', '资金委托方序'), ('sup_i', '资金供应商序'), ('net', '资金净额'),
                            ('acct_i', '资金账户序'), ('peer_u', '资金转入'), ('dneed', '资金要票')]),
            (TC, TCc, TC1, [('emp_i', '佣金员工序'), ('mi', '佣金月序'), ('mu', '佣金月末'), ('amt_u', '佣金金额'), ('ck', '佣金合同序')]),
            (GZ, GZc, GZ1, [('emp_i', '工资员工序'), ('mi', '工资月序'), ('ok', '工资有效')])):
        for k, n_ in cols:
            names[n_] = rng(sh, C[k], R0, r1)
    for sh, C, r1, p in ((XX, XXc, XX1, '销项'), (JX, JXc, JX1, '进项')):
        for k, n_ in (('total', '价税'), ('party_i', '单位序'), ('use', '计入'), ('date_u', '日期')):
            names[p + n_] = rng(sh, C[k], R0, r1)
    names['销项合同序'] = rng(XX, XXc['ck'], R0, XX1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_活动类型': dyn(JC, ATc['name'], AT0, AT1), 'L_区域': dyn(JC, RGc['name'], RG0, RG1),
                  'L_委托方': dyn(KH, KHc['name'], R0, KH1), 'L_供应商': dyn(GY, GYc['name'], R0, GY1),
                  'L_员工': dyn(YG, YGc['name'], R0, YG1), 'L_产品': dyn(CP, CPc['name'], R0, CP1),
                  'L_合同': dyn(HT, HTc['no'], R0, HT1)})
    return names


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'AA')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐）和纳税人类型（小规模纳税人服务费按 1%、一般纳税人按 6%，税率可以自己填）；'
             '截止日期空着＝今天（录入本右边的未收、逾期、未开票都算到这一天）。期初的实收资本、应付职工薪酬、代扣代缴、应交税费、其他应收应付、'
             '短期借款＝开账那天的数（资产负债表用）。资金账户最多 20 个，期初余额＝开账那天的余额；资金台帐「账户」空着＝第一个账户。'
             '收支类别的「类型」决定资金台帐怎么算，「报表项目」决定进利润表（或资产负债表）哪一行。活动类型：每种推广活动要留哪些资料'
             '（填「要」），【推广活动】缺了就提醒。区域：服务区域的名称（费率可以按区域定）。', 'AA', height=78)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 46, 'B': 30, 'C': 2, 'D': 14, 'E': 8, 'F': 14, 'G': 22, 'H': 26, 'I': 14, 'J': 30, 'K': 2, 'L': 16, 'M': 11,
                'N': 12, 'O': 34, 'P': 30, 'Q': 2, 'R': 10, 'S': 7, 'T': 7, 'U': 9, 'V': 9, 'W': 36, 'X': 22, 'Y': 2, 'Z': 14, 'AA': 22})
    section(ws, 3, '设置', 'A')
    section(ws, 3, '资金账户（最多 20 个）', 'D')
    section(ws, 3, '收支类别（资金台帐、成本登记分类用）', 'L')
    section(ws, 3, '推广活动类型（要留的资料填「要」）', 'R')
    section(ws, 3, '区域（最多 50 个）', 'Z')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'asof'):
            c.number_format = DATE_CN
        elif k in ('rate', 'sur'):
            c.number_format = RATE2
        elif k in MONEY_SET:
            c.number_format = MONEY
        ws.row_dimensions[row].height = 30 if len(SET_LABELS[k]) > 24 else 16
    for k in ('name', 'contact', 'bank', 'stmt'):
        ws[f'B{SET[k]}'].alignment = A_WRAP
    for k, h in (('contact', 30), ('bank', 30), ('stmt', 48)):    # room for two or three lines of text
        ws.row_dimensions[SET[k]].height = h
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(TAX_TYPES), f'B{SET["ttype"]}')
    b = lambda k: f'$B${SET[k]}'
    helpers = [
        ('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
        ('截止', f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())', DATE),
        ('一般纳税人', f'=IF({tr(b("ttype"))}="一般纳税人",1,0)', INT),
        ('默认税率', f'=IF({rate_of(b("rate"))}<>"",{rate_of(b("rate"))},IF(${HC}$7=1,0.06,0.01))', RATE2),
        ('附加税率', f'=IF({rate_of(b("sur"))}<>"",{rate_of(b("sur"))},IF(${HC}$7=1,0.12,0.06))', RATE2),
        ('默认账期', f'=IF(ISNUMBER({b("term")}),{b("term")},3)', INT),
        ('提醒天数', f'=IF(N({b("warn")})>0,{b("warn")},30)', INT)]
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    # 设置 checks (a small tip next to the settings)
    tipx = f'{SET["stmt"] + 2}'
    plain(ws, int(tipx), 'A', '设置检查').font = F_TOTAL
    auto(ws, int(tipx), 'B', codechain([
        (f'NOT(ISNUMBER({b("open")}))', '开账日期要填（先按 2026-01-01 算）'),
        (f'AND({tr(b("ttype"))}<>"一般纳税人",{tr(b("ttype"))}<>"小规模纳税人")', '纳税人类型只选 一般纳税人 或 小规模纳税人'),
        (f'AND({tr(b("rate"))}<>"",{rate_of(b("rate"))}="")', '服务费税率要填数字（6% 这样）'),
        (f'AND({tr(b("sur"))}<>"",{rate_of(b("sur"))}="")', '附加税费率要填数字（12% 这样）'),
        (f'OR({",".join(nonnum(b(k)) for k in MONEY_SET + ("term", "warn"))})', '期初的数、账期、提醒天数要填数字'),
        (f'AND(ISNUMBER({b("asof")}),{b("asof")}<${HC}$5)', '注意：截止日期早于开账日期'),
    ]))
    tip_rules(ws, 'B', int(tipx), int(tipx))
    # 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '类型', '期初余额（开账那天）', '账号', '备注', '当前余额\n（到截止日）', '提示'], height=36)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'type', 'open', 'no', 'note'], p):
            c = inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS(资金净额,资金账户序,{j},资金日期,"<="&截止)'
                                f'-SUMIFS(资金净额,资金转入,{j},资金日期,"<="&截止),2))', MONEY)
        helper(ws, i, 'AC', f'=IF({a}="",0,{code_index(tr(ACCc["type"] + str(i)), ACC_TYPES)})', INT)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(a)})>1', '账户名称重复（台帐只算在第一个）'),
            (nonnum(f'{ACCc["open"]}{i}'), '期初余额要填数字'),
            (f'{tr(ACCc["type"] + str(i))}=""', '注意：类型没选'),
            (f'AC{i}=0', '类型只选 公户、私户、现金、微信、支付宝、其他'),
        ], empty_if=f'{a}=""'))
        ws.row_dimensions[i].height = max(30, ws.row_dimensions[i].height or 0)
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 收支类别
    heads(ws, 4, CATc['name'], ['收支类别', '类型', '报表项目', '说明', '提示'], height=36)
    for c_, t_ in (('AC', '账户类型码'), ('AD', '类型码'), ('AE', '项目码(用)'), ('AF', '项目码(填)')):
        helper(ws, 4, c_, t_)
    allowed = ' ／'.join(f'{t}：{"、".join(ITEMS[k - 1] for k in v)}' for t, v in
                         (('成本', ITEMS_OF[CT['成本']]), ('费用', ITEMS_OF[CT['费用']]), ('其他收入', ITEMS_OF[CT['其他收入']]),
                          ('往来', ITEMS_OF[CT['往来']])))
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 4
        for k, v in zip(['name', 'type', 'item', 'note'], p):
            c = inp(ws, i, CATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        t_, it = f'AD{i}', f'AF{i}'
        helper(ws, i, 'AD', f'=IF({a}="",0,{code_index(tr(CATc["type"] + str(i)), CAT_TYPES)})', INT)
        helper(ws, i, 'AF', f'=IF({tr(CATc["item"] + str(i))}="",0,{code_index(tr(CATc["item"] + str(i)), ITEMS)})', INT)
        ok_item = (f'OR(AND({t_}=3,{it}>=1,{it}<=3),AND({t_}=4,{it}>=4,{it}<=9),AND({t_}=5,OR({it}=6,{it}=10,{it}=11)),'
                   f'AND({t_}=9,{it}>=12,{it}<=15))')
        helper(ws, i, 'AE', f'=IF({t_}=0,0,IF(AND({it}>0,{ok_item}),{it},IF({t_}=3,3,IF({t_}=4,5,IF({t_}=5,10,0)))))', INT)
        uses = f'OR({t_}=3,{t_}=4,{t_}=5,{t_}=9)'
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},{esc(a)})>1', '类别重复（只认第一个）'),
            (f'{t_}=0', '类型要选（收委托方款、付供应商款、成本、费用、其他收入、发工资、缴社保个税、税费、往来、内部转账）'),
            (f'AND({t_}=9,{it}=0)', '往来要选报表项目：其他应收款、其他应付款、短期借款、实收资本'),
            (f'AND({tr(CATc["item"] + str(i))}<>"",{it}=0)', '报表项目不在清单里（' + allowed + '）'),
            (f'AND({uses},{it}>0,NOT({ok_item}))', '报表项目跟类型对不上（' + allowed + '）'),
            (f'AND(NOT({uses}),{it}>0)', '注意：这个类型不用填报表项目'),
        ], empty_if=f'{a}=""'))
    for i, p in enumerate(CATS, CAT0):          # 说明 that needs more lines than the row has (rows below the 设置 block)
        units = sum(1.8 if ord(ch) > 0x2E80 else 1.0 for ch in (p[3] or ''))
        need = 14 * max(1, -(-int(units) // 32)) + 2
        if (ws.row_dimensions[i].height or 15) < need:
            ws.row_dimensions[i].height = need
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(ITEMS), f'{CATc["item"]}{CAT0}:{CATc["item"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    # 活动类型
    heads(ws, 4, ATc['name'], ['活动类型', '签到表', '照片', '纪要／报告', '费用发票', '说明', '提示'], height=36)
    for c_, t_ in (('AG', '要签到表'), ('AH', '要照片'), ('AI', '要纪要'), ('AJ', '要发票')):
        helper(ws, 4, c_, t_)
    for i in range(AT0, AT1 + 1):
        p = ACTIVITY_TYPES[i - AT0] if i - AT0 < len(ACTIVITY_TYPES) else (None,) * 6
        for k, v in zip(['name', 'e1', 'e2', 'e3', 'e4', 'note'], p):
            c = inp(ws, i, ATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
            elif k != 'name':
                c.alignment = Alignment(horizontal='center', vertical='center')
        a = f'{ATc["name"]}{i}'
        for c_, k in (('AG', 'e1'), ('AH', 'e2'), ('AI', 'e3'), ('AJ', 'e4')):
            t = tr(f'{ATc[k]}{i}')
            helper(ws, i, c_, f'=IF(OR({t}="要",{t}="是",{t}="✓",{t}="√"),1,0)', INT)
        auto(ws, i, ATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ATc["name"]}${AT0}:${ATc["name"]}${AT1},{esc(a)})>1', '活动类型重复（只认第一个）'),
            (f'OR({",".join(f"AND({tr(ATc[k] + str(i))}<>{chr(34)}{chr(34)},{tr(ATc[k] + str(i))}<>{chr(34)}要{chr(34)})" for k in ("e1", "e2", "e3", "e4"))})',
             '注意：要的资料填「要」，不要的空着'),
        ], empty_if=f'{a}=""'))
        ws.row_dimensions[i].height = max(30, ws.row_dimensions[i].height or 0)
    dv(ws, '要', f'{ATc["e1"]}{AT0}:{ATc["e4"]}{AT1}', stop=False)
    tip_rules(ws, ATc['tip'], AT0, AT1)
    # 区域
    heads(ws, 4, RGc['name'], ['区域名称', '说明'], height=36)
    for i in range(RG0, RG1 + 1):
        p = REGIONS[i - RG0] if i - RG0 < len(REGIONS) else (None, None)
        inp(ws, i, RGc['name'], p[0])
        inp(ws, i, RGc['note'], p[1])
    for c_ in (HC, 'AC', 'AD', 'AE', 'AF', 'AG', 'AH', 'AI', 'AJ'):
        ws.column_dimensions[c_].hidden = True


# ===================================================================== 委托方、供应商
def _party(ws, kh):
    C = KHc if kh else GYc
    spec, inputs, hidden, r1 = (KH_SPEC, KH_INPUT, KH_HIDDEN, KH1) if kh else (GY_SPEC, GY_INPUT, GY_HIDDEN, GY1)
    who = '委托方' if kh else '供应商'
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · {who}（录入本）', C['tip'])
    note(ws, (f'一个{who}一行，名称用平常记账的简称（合同、流向、结算、资金台帐都用它）。开票名称＝发票上的全称：贴进来的'
              f'{"销项" if kh else "进项"}发票按{"购方" if kh else "销方"}名称对{who}，先对开票名称、再对简称、再看全称里有没有简称。'
              + ('要发票：空着＝要（药企一般都要发票），不要的选「否」——合同的「要发票」空着就按这里。'
                 if kh else '类型：推广服务商、个体户、灵活用工平台、会务酒店……（推广费的发票是税务检查的重点）。要发票：空着＝要；'
                            '成本登记、资金台帐直接付给他的费用都要收票。')
              + f'账期（月）空着＝【基础资料】的默认账期。期初{"应收" if kh else "应付"}、期初{"未开票" if kh else "未收票"}＝开账那天的数。'
              f'右边灰格是到截止日期的{"应收、逾期、待确认" if kh else "应付、到期没付"}和{"未开票" if kh else "未收票"}（自动）。'),
         C['tip'], height=64)
    ws.freeze_panes = 'B4'
    for k, h in spec:
        head(ws, 3, C[k], h, helper=k in hidden)
    ws.row_dimensions[3].height = 58
    w = {'name': 18, 'inv_name': 30, 'type': 12, 'need': 11, 'term': 12, 'open': 17, 'inv0': 16, 'contact': 10, 'phone': 13, 'note': 18,
         'bal': 14, 'od': 16, 'pend': 16, 'ninv': 16, 'tip': 36}
    widths(ws, {C[k]: v for k, v in w.items() if k in C})
    for r in range(R0, r1 + 1):
        for k in inputs:
            inp(ws, r, C[k], None, MONEY if k in ('open', 'inv0') else None)
    for r in range(R0, r1 + 1):
        n, i = f'{C["name"]}{r}', r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        opd = f'IF(EDATE(开账日-1,{c("term_u")})<=截止,N({c("open")}),0)'
        if kh:
            got = f'SUMIFS(资金收款,资金委托方序,{i},资金日期,"<="&截止)'
            bal = f'N({c("open")})+SUMIFS(结算金额,结算委托方序,{i},结算入账日,"<="&截止)-{got}'
            due = f'{opd}+SUMIFS(结算金额,结算委托方序,{i},结算到期,"<="&截止)-{got}'
            ninv = (f'N({c("inv0")})+SUMIFS(结算金额,结算委托方序,{i},结算要票,1,结算入账日,"<="&截止)'
                    f'-SUMIFS(销项价税,销项单位序,{i},销项计入,1,销项日期,"<="&截止)')
            auto(ws, r, C['pend'], f'=IF({n}="","",SUMIFS(结算待确认,结算委托方序,{i},结算入账日,"<="&截止))', MONEY)
        else:
            got = f'SUMIFS(资金付款,资金供应商序,{i},资金日期,"<="&截止)'
            bal = f'N({c("open")})+SUMIFS(成本金额,成本供应商序,{i},成本日期,"<="&截止)-{got}'
            due = f'{opd}+SUMIFS(成本金额,成本供应商序,{i},成本到期,"<="&截止)-{got}'
            ninv = (f'N({c("inv0")})+SUMIFS(成本金额,成本供应商序,{i},成本要票,1,成本日期,"<="&截止)'
                    f'+SUMIFS(资金要票,资金供应商序,{i},资金日期,"<="&截止)'
                    f'-SUMIFS(进项价税,进项单位序,{i},进项计入,1,进项日期,"<="&截止)')
        auto(ws, r, C['bal'], f'=IF({n}="","",ROUND({bal},2))', MONEY)
        auto(ws, r, C['od'], f'=IF({n}="","",ROUND(MAX(0,{due}),2))', MONEY)
        auto(ws, r, C['ninv'], f'=IF({n}="","",ROUND({ninv},2))', MONEY)
        helper(ws, r, C['nm_u'], f'=IF({n}="","",IF({tr(c("inv_name"))}="",{tr(n)},{tr(c("inv_name"))}))', None)
        helper(ws, r, C['need_u'], f'=IF({tr(c("need"))}="否",0,1)', INT)
        helper(ws, r, C['term_u'], f'=IF(ISNUMBER({c("term")}),{c("term")},默认账期)', INT)
        if kh:
            helper(ws, r, C['ncon'], f'=IF({n}="",0,COUNTIFS(合同委托方序,{i},合同有效,1))', INT)
            helper(ws, r, C['con1'], f'=IF({c("ncon")}<>1,"",LOOKUP(2,1/((合同委托方序={i})*(合同有效=1)),合同号)&"")', None)
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${r1}'
        checks = [
            (wild(n), WILD_MSG),
            (f'COUNTIF({rr("name")},{esc(n)})>1', '名称重复（只认第一个）'),
            (f'AND({c("inv_name")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', f'注意：开票名称跟别的{who}一样（发票只认第一个）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (nonnum(c('term')), '账期填月数（例如 3）'),
            (f'OR({nonnum(c("open"))},{nonnum(c("inv0"))})', '期初要填数字'),
            (f'AND({c("inv_name")}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
        ]
        if kh:
            checks += [
                (f'AND(N({c("open")})=0,SUMIFS(合同开账未收,合同委托方序,{i},合同有效,1)<>0)',
                 '注意：合同填了开账时未收，这里的期初应收却是 0（期初要填总数，含合同上的）'),
                (f'ABS(SUMIFS(合同开账未收,合同委托方序,{i},合同有效,1))>ABS(N({c("open")}))+0.005',
                 '注意：合同的开账时未收加起来比期初应收还多（期初要填总数，含合同上的）'),
            ]
        else:
            checks.append((f'AND({tr(c("type"))}<>"",ISERROR(FIND({tr(c("type"))},"{",".join(GY_TYPES)}")))', '注意：类型不是常用的那几种'))
        auto(ws, r, C['tip'], codechain(checks, empty_if=f'{n}=""'))
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{r1}')
    if not kh:
        dv(ws, ','.join(GY_TYPES), f'{C["type"]}{R0}:{C["type"]}{r1}', stop=False)
    tip_rules(ws, C['tip'], R0, r1)
    for k in hidden:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
    print_to_last(ws, [C['name']], C['term_u'], C['tip'], r1)


def CL_after(col_, n):
    return get_column_letter(column_index_from_string(col_) + n)


def _kh(ws):
    _party(ws, True)


def _gy(ws):
    _party(ws, False)


# ===================================================================== 员工
def _yg(ws):
    C = YGc
    last = list_sheet(ws, YG_SPEC, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} · 员工',
                      '一个员工一行：部门／岗位、工资计入（推广人员、医药代表的工资算营业成本，销售、管理人员的算销售费用、管理费用；空着＝管理费用）、'
                      '基本工资（【工资表】默认带，哪个月不一样在工资表直接改）。离职了填离职日期、状态选离职，不要删行。',
                      {'name': 10, 'dept': 16, 'line': 14, 'state': 8, 'start': 12, 'end': 12, 'base': 12, 'tel': 13, 'note': 20, 'tip': 34},
                      'B4', TAB_GRAY, note_h=48, hdr_h=58, fmts={'start': DATE, 'end': DATE, 'base': MONEY})
    for r in range(R0, YG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        n = tr(c('name'))
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${YG1}'
        ln = tr(c('line'))
        f = {
            'line_i': f'=IF({ln}="",3,IF({code_index(ln, WAGE_LINES)}=0,3,{code_index(ln, WAGE_LINES)}))',
            'tip': codechain([
                (wild(c('name')), WILD_MSG),
                (f'COUNTIF({rr("name")},{esc(n)})>1', '姓名重复（只认第一个；同名的加字区分）'),
                (nonnum(c('base')), '基本工资要填数字'),
                (f'OR({nonnum(c("start"))},{nonnum(c("end"))})', '入职、离职日期要填日期'),
                (f'AND({ln}<>"",{code_index(ln, WAGE_LINES)}=0)', '工资计入只选 营业成本、销售费用、管理费用（现在按管理费用算）'),
                (f'{ln}=""', '注意：工资计入没选（按管理费用算）'),
                (f'AND({tr(c("state"))}<>"",{tr(c("state"))}<>"在职",{tr(c("state"))}<>"离职")', '注意：状态填 在职 或 离职'),
                (f'AND(ISNUMBER({c("end")}),{tr(c("state"))}<>"离职")', '注意：填了离职日期，状态还不是离职'),
            ], empty_if=f'{n}=""'),
        }
        put(ws, r, C, f, YG_HIDDEN)
    dv(ws, ','.join(WAGE_LINES), f'{C["line"]}{R0}:{C["line"]}{YG1}')
    dv(ws, '在职,离职', f'{C["state"]}{R0}:{C["state"]}{YG1}')
    finish(ws, C, YG_HIDDEN, C['tip'], YG1, last)
    print_to_last(ws, [C['name']], C['line_i'], last, YG1)


# ===================================================================== 产品
def _cp(ws):
    C = CPc
    last = list_sheet(ws, CP_SPEC, C, CP_INPUT, CP_HIDDEN, CP1, f'{CO} · 产品（推广的药品）',
                      '推广的每个产品一行：产品名称（流向、费率表都用它；同名不同规格的写成两个名称，例如「XX片 10mg」）、规格、单位、委托方（哪家药企的）。',
                      {'name': 22, 'spec': 14, 'unit': 8, 'cus': 18, 'note': 24, 'tip': 34},
                      'B4', TAB_GRAY, note_h=36, hdr_h=36)
    for r in range(R0, CP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        n = tr(c('name'))
        rr = f'${C["name"]}${R0}:${C["name"]}${CP1}'
        f = {
            'cus_i': '=' + idx(c('cus'), '委托方'),
            'tip': codechain([
                (f'COUNTIF({rr},{esc(n)})>1', '产品名称重复（只认第一个）'),
                (f'AND({tr(c("cus"))}<>"",{c("cus_i")}=0)', '注意：委托方不在【委托方】表'),
            ], empty_if=f'{n}=""'),
        }
        put(ws, r, C, f, CP_HIDDEN)
    dv(ws, '=L_委托方', f'{C["cus"]}{R0}:{C["cus"]}{CP1}', warn=True)
    finish(ws, C, CP_HIDDEN, C['tip'], CP1, last)


# ===================================================================== 服务合同
def _ht(ws):
    C = HTc
    last = list_sheet(ws, HT_SPEC, C, HT_INPUT, HT_HIDDEN, HT1, f'{CO} · 服务合同（跟药企签的推广服务合同，一份一行）',
                      '跟药企签一份推广服务合同登一行：合同号、委托方、服务起始日、终止日（提前终止的改终止日）、服务区域、产品范围、负责人。'
                      '服务费怎么算在【费率表】按合同号定（按数量、按金额比例、固定月费、按活动，可以按产品、区域、生效日期）。'
                      '税率（淡绿）按【基础资料】带出来，可以改；要发票、账期空着按委托方。开账以前开始的合同：开账那天还没收的填「开账时未收」、'
                      '票还没开的填「开账时未开票」（这两个数是委托方期初里属于这份合同的部分，不是另外加的）。'
                      '右边自动（到截止日期）：已结算（【服务费结算】确认金额）、待确认、已收（资金台帐合同号填这个的）、未收、逾期、已开票、未开票、'
                      '活动次数、收入（不含税）、直接成本（成本登记、资金台帐挂这个合同的）、提成佣金、毛利。',
                      {'no': 14, 'cus': 14, 'date': 16, 'start': 16, 'end': 16, 'region': 15, 'prods': 18, 'owner': 9, 'rate': 9, 'need': 10,
                       'term': 10, 'oc': 12, 'oi': 12, 'note': 30, 'settled': 13, 'pend': 12, 'recv': 13, 'bal': 13, 'od': 12, 'inv': 13,
                       'uninv': 12, 'nact': 8, 'rev': 13, 'cost': 15, 'comm': 12, 'gp': 13, 'state': 14, 'tip': 40},
                      'C4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'start': DATE_CN, 'end': DATE_CN, 'term': GEN, 'oc': MONEY,
                                                       'oi': MONEY})
    for r in range(R0, HT1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'{tr(c("no"))}<>""'
        calc_cell(ws, r, C['rate'], f'=IF({used},默认税率,"")', RATE2)
        S_, E_, ok = c('S'), c('E'), c('ok')
        rv = rate_of(c('rate'))
        f = {
            'key': '=' + key_of(c('no')),
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${HT1},0)={i},1,0))',
            'cus_i': '=' + idx(c('cus'), '委托方'),
            'S': f'=IF(ISNUMBER({c("start")}),INT({c("start")}),0)',
            'E': f'=IF(ISNUMBER({c("end")}),INT({c("end")}),0)',
            'rate_u': f'=IF({rv}="",默认税率,{rv})',
            'need_u': f'=IF({c("cus_i")}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX(委托方要票,{c("cus_i")}))))',
            'term_u': f'=IF(ISNUMBER({c("term")}),{c("term")},IF({c("cus_i")}=0,默认账期,INDEX(委托方账期,{c("cus_i")})))',
            'ocu': f'=IF(AND({S_}>0,{S_}<开账日),N({c("oc")}),0)',
            'oiu': f'=IF(AND({S_}>0,{S_}<开账日),N({c("oi")}),0)',
            'ok': f'=IF(AND({c("key")}<>"",{c("first")}=1,{c("cus_i")}>0,{S_}>0,{E_}>={S_}),1,0)',
        }
        g = lambda body: f'=IF({ok}=0,"",{body})'
        recv = f'SUMIFS(资金收款,资金合同序,{i},资金日期,"<="&截止)'
        f.update({
            'settled': g(f'SUMIFS(结算金额,结算合同序,{i},结算入账日,"<="&截止)'),
            'pend': g(f'SUMIFS(结算待确认,结算合同序,{i},结算入账日,"<="&截止)'),
            'recv': g(recv),
            'bal': g(f'ROUND({c("ocu")}+{c("settled")}-{c("recv")},2)'),
            'od': g(f'ROUND(MAX(0,IF(EDATE(开账日-1,{c("term_u")})<=截止,{c("ocu")},0)+SUMIFS(结算金额,结算合同序,{i},结算到期,"<="&截止)'
                    f'-{c("recv")}),2)'),
            'inv': g(f'SUMIFS(销项价税,销项合同序,{i},销项计入,1,销项日期,"<="&截止)'),
            'uninv': g(f'IF({c("need_u")}=0,"不要票",ROUND({c("oiu")}+{c("settled")}-{c("inv")},2))'),
            'nact': g(f'COUNTIFS(活动合同序,{i},活动有效,1,活动日期,"<="&截止)'),
            'rev': g(f'SUMIFS(结算不含税,结算合同序,{i},结算入账日,"<="&截止)'),
            'cost': g(f'ROUND(SUMIFS(成本金额,成本合同序,{i},成本日期,"<="&截止)+SUMIFS(资金损益,资金合同序,{i},资金日期,"<="&截止),2)'),
            'comm': g(f'SUMIFS(佣金金额,佣金合同序,{i},佣金月末,"<="&截止)'),
            'gp': g(f'ROUND({c("rev")}-{c("cost")}-{c("comm")},2)'),
            'state': g(f'IF({S_}>截止,"未开始",IF({E_}<截止,"已到期",IF({E_}-截止<=提醒天数,"快到期（"&({E_}-截止)&"天）","执行中")))'),
        })
        checks = [
            (f'{tr(c("no"))}=""', '没填合同号'),
            (f'{c("first")}=0', '合同号重复（只算第一个）'),
            (f'{tr(c("cus"))}=""', '没填委托方'),
            (f'{c("cus_i")}=0', '委托方不在【委托方】表（新委托方先加进去）'),
            (optdate(c('date')), '签订日期不对'),
            (optdate(c('start')), '服务起始日不对'),
            (f'{S_}=0', '没填服务起始日'),
            (optdate(c('end')), '服务终止日不对'),
            (f'{E_}=0', '没填服务终止日'),
            (f'{E_}<{S_}', '终止日早于起始日'),
            (f'AND({tr(c("rate"))}<>"",{rv}="")', '税率要填数字（6% 这样）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (nonnum(c('term')), '账期填月数（例如 3）'),
            (f'OR({nonnum(c("oc"))},{nonnum(c("oi"))})', '开账时未收、未开票要填数字'),
            (f'AND(OR(N({c("oc")})<>0,N({c("oi")})<>0),{S_}>=开账日)', '开账以后开始的合同不用填开账时的数（不算）'),
            (f'AND({ok}=1,COUNTIFS(费率合同序,{i},费率有效,1)=0)', '注意：【费率表】还没有这个合同的费率（服务费算不出来）'),
            (f'AND({ok}=1,{S_}<开账日)', '（开账以前开始的：开账以前月份的结算不算，已经在委托方的期初应收里）'),
        ]
        f['tip'] = codechain(checks, empty_if=f'AND({tr(c("no"))}="",{tr(c("cus"))}="",{tr(c("start"))}="",{tr(c("end"))}="")')
        f['err'] = err_flag(c('tip'))
        fm2 = {'key': None, 'S': DATE, 'E': DATE, 'rate_u': RATE2, 'ocu': MONEY, 'oiu': MONEY, 'settled': MONEY, 'pend': MONEY,
               'recv': MONEY, 'bal': MONEY, 'od': MONEY, 'inv': MONEY, 'uninv': MONEY, 'nact': GEN, 'rev': MONEY, 'cost': MONEY,
               'comm': MONEY, 'gp': MONEY, 'state': None}
        put(ws, r, C, f, HT_HIDDEN, fm2)
    finish(ws, C, HT_HIDDEN, C['tip'], HT1, last)
    print_to_last(ws, [C['no'], C['cus'], C['start']], C['err'], last, HT1)
    dv(ws, '=L_委托方', f'{C["cus"]}{R0}:{C["cus"]}{HT1}', warn=True)
    dv(ws, '6%,3%,1%,0%', f'{C["rate"]}{R0}:{C["rate"]}{HT1}', stop=False)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{HT1}')
    cf_remind(ws, f'{C["od"]}{R0}:{C["od"]}{HT1}', f'N(${C["od"]}{R0})>0')
    cf_remind(ws, f'{C["state"]}{R0}:{C["state"]}{HT1}', f'OR(LEFT(${C["state"]}{R0},3)="快到期",${C["state"]}{R0}="已到期")')


# ===================================================================== 费率表
def _fl(ws):
    C = FLc
    last = list_sheet(ws, FL_SPEC, C, FL_INPUT, FL_HIDDEN, FL1, f'{CO} · 费率表（每个合同的服务费怎么算）',
                      '一个合同的一种算法登一行：按数量（每卖一个单位给多少钱，单价填元）、按金额比例（销售金额的百分之几，填 15% 这样）、'
                      '固定月费（每个月固定多少钱）、按活动（每做一次某种推广活动给多少钱，要选活动类型）。产品、区域空着＝合同的所有产品、所有区域；'
                      '同一个产品有区域的优先用区域那行。价格变了另登一行、填新的生效日期（空着＝合同起始日），流向按日期用当时的价格。'
                      '固定月费从生效日期那个月起每个月算一次，到下一次调价或合同终止。',
                      {'con': 14, 'prod': 18, 'region': 12, 'mode': 11, 'atype': 11, 'price': 13, 'eff': 16, 'note': 24, 'cus': 14,
                       'until': 16, 'tip': 40},
                      'B4', TAB_BLUE, note_h=64, fmts={'eff': DATE_CN, 'price': '#,##0.####'})
    for r in range(R0, FL1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        ck, pi, ri, mi_, ai = c('ck'), c('pi'), c('ri'), c('mode_i'), c('ai')
        pv = rate_of(c('price'))
        f = {
            'key': '=' + key_of(c('con')),
            'ck': (f'=IF({c("key")}="",0,IFERROR(IF(INDEX(合同有效,MATCH({esc(c("key"))},合同键,0))=1,MATCH({esc(c("key"))},合同键,0),0),0))'),
            'cus': f'=IF({c("key")}="","",IFERROR(INDEX(合同委托方,MATCH({esc(c("key"))},合同键,0))&"",""))',
            'pi': '=' + idx(c('prod'), '产品'),
            'ri': '=' + idx(c('region'), '区域'),
            'mode_i': f'={code_index(tr(c("mode")), FEE_MODES)}',
            'ai': '=' + idx(c('atype'), '活动类型'),
            'eff_u': f'=IF(ISNUMBER({c("eff")}),INT({c("eff")}),IF({ck}>0,INDEX(合同起,{ck}),0))',
            'price_u': f'=IF({mi_}=2,{pv},IF(ISNUMBER({c("price")}),{c("price")},""))',
            'slot': f'=IF({mi_}=3,{SLOT_FIX}+{pi},IF({mi_}=4,{SLOT_ACT}+{ai},IF({mi_}=0,0,{pi})))',
            'pre': f'=IF({ck}=0,0,((({ck})*1000+{c("slot")})*100+{ri})*100000)',
            'raw': (f'=IF(AND({ck}>0,{mi_}>0,{c("eff_u")}>0,ISNUMBER({c("price_u")}),OR({mi_}<>4,{ai}>0),'
                    f'OR({tr(c("prod"))}="",{pi}>0),OR({tr(c("region"))}="",{ri}>0),NOT({optdate(c("eff"))})),{c("pre")}+{c("eff_u")},0)'),
            'first': f'=IF({c("raw")}=0,0,IF(MATCH({c("raw")},${C["raw"]}${R0}:${C["raw"]}${FL1},0)={i},1,0))',
            'ok': f'=IF(AND({c("raw")}>0,{c("first")}=1),1,0)',
            'code': f'=IF({c("ok")}=1,{c("raw")},0)',
            'nxt': (f'=IF({c("ok")}=0,0,_xlfn.MINIFS(${C["code"]}${R0}:${C["code"]}${FL1},${C["code"]}${R0}:${C["code"]}${FL1},">"&{c("code")},'
                    f'${C["code"]}${R0}:${C["code"]}${FL1},"<"&({c("pre")}+100000)))'),
            'until': (f'=IF({c("ok")}=0,"",IF({c("nxt")}>0,MIN({c("nxt")}-{c("pre")}-1,INDEX(合同止,{ck})),INDEX(合同止,{ck})))'),
        }
        ckr = f'IFERROR(MATCH({esc(c("key"))},合同键,0),0)'
        f['tip'] = codechain([
            (f'{tr(c("con"))}=""', '没填合同号'),
            (f'{ckr}=0', '合同号在【服务合同】里找不到'),
            (f'{ck}=0', '合同那一行有问题（看【服务合同】的提示）'),
            (f'{tr(c("mode"))}=""', '没选计费方式'),
            (f'{mi_}=0', '计费方式只选 按数量、按金额比例、固定月费、按活动'),
            (f'AND({tr(c("prod"))}<>"",{pi}=0)', '产品不在【产品】表'),
            (f'AND({tr(c("region"))}<>"",{ri}=0)', '区域不在【基础资料】的区域表'),
            (f'AND({mi_}=4,{tr(c("atype"))}="")', '按活动计费要选活动类型'),
            (f'AND({tr(c("atype"))}<>"",{ai}=0)', '活动类型不在【基础资料】的活动类型表'),
            (f'{tr(c("price"))}=""', '没填单价／比例'),
            (f'NOT(ISNUMBER({c("price_u")}))', '单价／比例要填数字'),
            (optdate(c('eff')), '生效日期不对'),
            (f'{c("first")}=0', '同一个合同、产品、区域、生效日期上面已经有一行（只算上面那行）'),
            (f'AND({mi_}<>4,{tr(c("atype"))}<>"")', '注意：活动类型只有按活动计费才用'),
            (f'AND({mi_}=4,{tr(c("prod"))}<>"")', '注意：按活动计费不分产品（产品不起作用）'),
            (f'AND({c("ok")}=1,{c("eff_u")}<INDEX(合同起,{ck}))', '注意：生效日期早于合同起始日'),
            (f'AND({c("ok")}=1,{c("eff_u")}>INDEX(合同止,{ck}))', '注意：生效日期晚于合同终止日（不会用到）'),
            (f'AND({mi_}=2,N({c("price_u")})>0.5)', '注意：比例超过 50%，对吗？'),
            (f'AND({pi}>0,{ck}>0,INDEX(产品委托方序,MAX(1,{pi}))>0,INDEX(产品委托方序,MAX(1,{pi}))<>INDEX(合同委托方序,{ck}))',
             '注意：产品的委托方跟合同的不一样'),
        ], empty_if=f'AND({tr(c("con"))}="",{tr(c("prod"))}="",{tr(c("mode"))}="",{tr(c("price"))}="")')
        f['err'] = err_flag(c('tip'))
        fm2 = {'key': None, 'cus': None, 'eff_u': DATE, 'price_u': '0.####', 'until': DATE_CN, 'pre': '0', 'raw': '0', 'code': '0',
               'nxt': '0'}
        put(ws, r, C, f, FL_HIDDEN, fm2)
    finish(ws, C, FL_HIDDEN, C['tip'], FL1, last)
    print_to_last(ws, [C['con'], C['prod'], C['mode']], C['err'], last, FL1)
    dv(ws, '=L_合同', f'{C["con"]}{R0}:{C["con"]}{FL1}', warn=True)
    dv(ws, '=L_产品', f'{C["prod"]}{R0}:{C["prod"]}{FL1}', warn=True)
    dv(ws, '=L_区域', f'{C["region"]}{R0}:{C["region"]}{FL1}', warn=True)
    dv(ws, ','.join(FEE_MODES), f'{C["mode"]}{R0}:{C["mode"]}{FL1}')
    dv(ws, '=L_活动类型', f'{C["atype"]}{R0}:{C["atype"]}{FL1}', warn=True)
