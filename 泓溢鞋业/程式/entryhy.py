"""Build 泓溢鞋业-1_录入本.xlsx (entry book) for a women's-shoe exporter (惠州市泓溢鞋业：向国内工厂采购、报关出口、美元收汇、出口退税):
使用说明, 基础资料 (settings, fund accounts in 人民币／美元, 收支类别), 往来单位, 出口明细 (one row per goods line of a customs
declaration: the costing unit is one declaration = one export contract), 资金台帐 (every account mixed, running balance, one row
= one 记账凭证), 按合同分配, 扣款登记, 发票登记, 代垫运费, 员工, 工资表, 手工凭证, 月度汇率, 科目表, 期初余额.
Every posting row carries its voucher lines in hidden columns (+ 借 / − 贷, 人民币); the report book (泓溢鞋业-2) adds them up into
科目余额表, 资产负债表, 利润表, 明细账 and lists the vouchers. The month-end revaluation of the 美元 items is worked out in the report
book. This file: the workbook, 基础资料, 往来单位, 员工, 月度汇率, 科目表, 期初余额; entryhy2 (出口明细、扣款、发票、代垫运费),
entryhy3 (资金台帐、按合同分配、工资表、手工凭证)."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebasehy import *
from presetshy import *
from calchy import esc, tr, key_of, idx, rate_of, pct, ym_of, code_of
import guidehy


def S(k):
    """科目表 row index of a system subject"""
    return SYS[k]


def WR(k): return rng(WL, WLc[k], R0, WL1)
def CR(k): return rng(CK, CKc[k], R0, CK1)
def ZR(k): return rng(ZJ, ZJc[k], R0, ZJ1)
def PR(k): return rng(FP, FPc[k], R0, FP1)
def KR(k): return rng(KK, KKc[k], R0, KK1)
def JR(k): return rng(FPJ, FJc[k], R0, FJ1)
def DR(k): return rng(DD, DDc[k], R0, DD1)
def YR(k): return rng(YG, YGc[k], R0, YG1)
def GR(k): return rng(GZ, GZc[k], R0, GZ1)
def SR(k): return rng(SG, SGc[k], R0, SG1)
def QR(k): return rng(QC, QCc[k], R0, QC1)


# ===================================================================== workbook
def build_entry():
    import entryhy2
    import entryhy3
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _gd(s[GD])
    _jc(s[JC])
    _wl(s[WL])
    entryhy2.build_ck(s[CK])
    entryhy3.build_zj(s[ZJ])
    entryhy3.build_fp(s[FP])
    entryhy2.build_kk(s[KK])
    entryhy2.build_fj(s[FPJ])
    entryhy2.build_dd(s[DD])
    _yg(s[YG])
    entryhy3.build_gz(s[GZ])
    entryhy3.build_sg(s[SG])
    _hl(s[HL])
    _km(s[KM])
    _qc(s[QC])
    for n_ in ENTRY_SHEETS:
        if n_ not in (GD, MSG):
            fit_widths(s[n_], money=13)
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    names = {'提示': f"{q(MSG)}$A$2:$A$600"}
    for n_, row in HROW.items():
        names[n_] = f"{q(JC)}${HC}${row}"
    names.update({
        '账户名': rng(JC, ACCc['name'], ACC0, ACC1), '账户币种码': rng(JC, ACCc['cur_i'], ACC0, ACC1),
        '账户类型码': rng(JC, ACCc['type_i'], ACC0, ACC1), '账户科目序': rng(JC, ACCc['s'], ACC0, ACC1),
        '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '类别名': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, CATc['type_i'], CAT0, CAT1),
        '类别科目序': rng(JC, CATc['s'], CAT0, CAT1), '类别首个': rng(JC, CATc['fr'], CAT0, CAT0 + len(CAT_TYPES) - 1),
        '科目全称': rng(KM, KMc['full'], KM0, KM1), '科目有效': rng(KM, KMc['ok'], KM0, KM1), '科目用途': rng(KM, KMc['use'], KM0, KM1),
        '科目类': rng(KM, KMc['cls'], KM0, KM1), '科目运杂费': rng(KM, KMc['fr'], KM0, KM1), '科目辅助': rng(KM, KMc['aux'], KM0, KM1),
        '项目名': rng(KM, KMc['it_name'], KM0, KM0 + len(ITEMS) - 1), '项目类': rng(KM, KMc['it_cls'], KM0, KM0 + len(ITEMS) - 1),
        '项目方向': rng(KM, KMc['it_dir'], KM0, KM0 + len(ITEMS) - 1),
        '汇率年月': rng(HL, HLc['ym'], HL0, HL1), '记账汇率用': rng(HL, HLc['rate_u'], HL0, HL1),
        '月末汇率用': rng(HL, HLc['eom_u'], HL0, HL1),
        '单位名': WR('name'), '单位类型码': WR('kind_i'), '单位默认类别': WR('cat_i'), '单位代垫单价': WR('cbm'),
        '员工名': YR('name'), '员工基本工资': YR('base'),
        '合同首行键': CR('dkey1'), '合同有效': CR('dok'), '合同客户序': CR('cus_i'), '合同入账日': CR('post_u'), '合同装柜日': CR('e_load'),
        '合同批次码': CR('bcode'), '合同采购': CR('dcost'), '合同退税': CR('dreb'), '内销合同键': CR('skey1'),
    })

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_往来': dyn(WL, WLc['name'], R0, WL1),
                  'L_客户': f'OFFSET({q(WL)}${WLc["lcn"]}${R0},0,0,MAX(1,MAX({WR("lc")})),1)',
                  'L_工厂': f'OFFSET({q(WL)}${WLc["lsn"]}${R0},0,0,MAX(1,MAX({WR("ls")})),1)',
                  'L_员工': dyn(YG, YGc['name'], R0, YG1),
                  'L_科目': f'OFFSET({q(KM)}${KMc["l1"]}${KM0},0,0,MAX(1,MAX({rng(KM, KMc["c1"], KM0, KM1)})),1)',
                  'L_科目全': f'OFFSET({q(KM)}${KMc["l2"]}${KM0},0,0,MAX(1,MAX({rng(KM, KMc["c2"], KM0, KM1)})),1)',
                  'L_项目': rng(KM, KMc['it_name'], KM0, KM0 + len(ITEMS) - 1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 使用说明
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} · 录入本使用说明', 'A')
    ws.column_dimensions['A'].width = 130
    row = 3
    for sec, lines in guidehy.ENTRY_GUIDE:
        section(ws, row, sec)
        row += 1
        for t in lines:
            c = ws.cell(row, 1, t)
            c.font = F_PLAIN
            c.alignment = A_WRAP
            ws.row_dimensions[row].height = max(18, 16 * (len(t) // 64 + 1))
            row += 1
        row += 1
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f'A1:A{row}'


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'R')
    note(ws, '淡黄格手填、灰格自动。左边设置：开账日期（从这一天开始用这套帐）、合同号前缀和日期规则（出口明细自动编合同号用）、退税、分摊；'
             '中间资金账户（最多 ' + str(N_ACC) + ' 个；币种空着＝人民币，类型空着＝公户；期初余额＝开账那天的余额（原币），美元账户的期初汇率空着＝'
             '【月度汇率】开账那个月的记账汇率）；右边收支类别（资金台帐每一行选一个，「类型」决定怎么记账，「科目」是记到哪个科目：运杂费、费用、收入、'
             '税费、往来、借款、股东这几种要选科目）。付款规则写在设置下面（1～15 日装柜的次月月底付，16 日～月底装柜的次次月 15 日付，都要先收到发票）。',
         'R', height=64)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 44, 'B': 16, 'C': 2, 'D': 14, 'E': 8, 'F': 8, 'G': 15, 'H': 11, 'I': 16, 'J': 26, 'K': 15, 'L': 34, 'M': 2,
                'N': 16, 'O': 12, 'P': 26, 'Q': 34, 'R': 34})
    section(ws, 3, '设置', 'A')
    section(ws, 3, f'资金账户（最多 {N_ACC} 个）', 'D')
    section(ws, 3, f'收支类别（资金台帐选，最多 {N_CAT} 个）', 'N')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        if k in ('rule1', 'rule2'):
            auto(ws, row, 'B', SET_DEFAULTS[k]).alignment = A_WRAP
            continue
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'asof'):
            c.number_format = DATE_CN
        elif k in ('vat', 'trate'):
            c.number_format = RATE
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["name"]}'].alignment = A_WRAP           # the full company name takes two lines
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(REBATE_MODES), f'B{SET["rmode"]}')
    dv(ws, ','.join(REBATE_TO), f'B{SET["rto"]}')
    dv(ws, ','.join(ALLOC_BASIS), f'B{SET["basis"]}')
    dv(ws, '=L_客户', f'B{SET["cus"]}', warn=True)
    for row in range(5, 25):
        ws.row_dimensions[row].height = 30
    b = lambda k: f'$B${SET[k]}'
    first_cus = f'IFERROR(MATCH({PK["客户"]},{WR("kind_i")},0),0)'
    helpers = {
        '开账日': (f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
        '截止': (f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())', DATE),
        '前缀': (f'=IF({tr(b("prefix"))}="","HY",{tr(b("prefix"))})', None),
        '合同提前': (f'=IF(ISNUMBER({b("cdays")}),{b("cdays")},85)', INT),
        '内销晚': (f'=IF(ISNUMBER({b("sdays")}),{b("sdays")},5)', INT),
        '增值税率': (f'={pct(b("vat"), 0.13)}', PCT1),
        '默认退税率': (f'={pct(b("trate"), 0.13)}', PCT1),
        '退税估算': (f'=IF({tr(b("rmode"))}="实收",0,1)', INT),
        '退税记入': (f'=IF({tr(b("rto"))}="营业外收入",{S("reb_nx")},{S("reb_oi")})', INT),
        '分摊依据': (f'=MAX(1,{code_of(b("basis"), ALLOC_BASIS)})', INT),
        '默认客户': (f'=IF({tr(b("cus"))}="",{first_cus},IFERROR(MATCH({esc(tr(b("cus")))},{WR("name")},0),0))', INT),
        '开账年月': (f'={ym_of("$" + HC + "$" + str(HROW["开账日"]))}', INT),
        '最后日期': (f'=MAX(开账日,_xlfn.MAXIFS({ZR("date_u")},{ZR("ok")},1),_xlfn.MAXIFS({CR("post_u")},{CR("dp")},1),'
                    f'_xlfn.MAXIFS({KR("date_u")},{KR("ok")},1),_xlfn.MAXIFS({DR("date_u")},{DR("ok")},1),'
                    f'_xlfn.MAXIFS({SR("date_u")},{SR("ok")},1),_xlfn.MAXIFS({JR("date_u")},{JR("ok")},1))', DATE),
        '最后年月': (f'=MAX({ym_of("$" + HC + "$" + str(HROW["最后日期"]))},_xlfn.MAXIFS({GR("ym")},{GR("ok")},1))', INT),
        '开账汇率': (f'=N({q(HL)}${HLc["rate_u"]}${HL0})', FX),
        '待付天数': (f'=IF(ISNUMBER({b("grace")}),{b("grace")},15)', INT),
    }
    helper(ws, 4, HC, '自动（别改）')
    for n_, row in HROW.items():
        f, fm = helpers[n_]
        helper(ws, row, HC, f, fm)
        helper(ws, row, 'Y', n_)
    # ---- 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '币种\n（空＝人民币）', '类型\n（空＝公户）', '期初余额（原币）\n（开账那天）',
                                '期初汇率\n（美元；空＝开账月）', '账号', '备注', '当前余额（原币）\n（到截止日）', '提示'], height=44)
    for k in ACC_HIDDEN:
        head(ws, 4, ACCc[k], k, helper=True)
    for i in range(ACC0, ACC1 + 1):
        j = i - ACC0 + 1
        p = ACCOUNTS[j - 1] if j - 1 < len(ACCOUNTS) else (None,) * 7
        for k, v in zip(['name', 'cur', 'type', 'open', 'orate', 'no', 'note'], p):
            c = inp(ws, i, ACCc[k], v, MONEY if k == 'open' else (FX if k == 'orate' else ('@' if k == 'no' else None)))
            if k == 'note':
                c.alignment = A_WRAP
        A = lambda k: f'{ACCc[k]}{i}'
        a = A('name')
        cur, typ = tr(A('cur')), tr(A('type'))
        f = {
            'cur_i': f'=IF({tr(a)}="",0,IF(OR({cur}="",{cur}="人民币"),1,IF({cur}="美元",2,0)))',
            'type_i': f'=IF({tr(a)}="",0,IF({typ}="",1,{code_of(A("type"), ACC_TYPES)}))',
            's': (f'=IF({A("type_i")}=0,0,CHOOSE({A("type_i")},{S("bank")},{S("private")},{S("cash")}))'),
            'orate_u': f'=IF({A("cur_i")}<>2,1,IF(AND(ISNUMBER({A("orate")}),N({A("orate")})>0),{A("orate")},开账汇率))',
            'open_c': f'=IF({tr(a)}="",0,ROUND(N({A("open")})*{A("orate_u")},2))',
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},账户名,0)={j},1,0))',
        }
        for k, v in f.items():
            helper(ws, i, ACCc[k], v, {'orate_u': FX, 'open_c': MONEY}.get(k, INT))
        auto(ws, i, ACCc['bal'], (f'=IF({tr(a)}="","",ROUND(N({A("open")})+SUMIFS({ZR("oa")},{ZR("acct_i")},{j},{ZR("date_u")},"<="&截止)'
                                  f'+SUMIFS({ZR("ob")},{ZR("peer_i")},{j},{ZR("date_u")},"<="&截止),2))'), MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{A("first")}=0', '账户名称重复（资金台帐只认第一个）'),
            (f'{A("cur_i")}=0', '币种只选 人民币 或 美元'),
            (f'AND({typ}<>"",{A("type_i")}=0)', '类型只选 公户、私户、现金'),
            (notnum(A('open')), '期初余额要填数字'),
            (notnum(A('orate')), '期初汇率要填数字（1 美元换多少人民币）'),
            (f'AND({A("cur_i")}=2,N({A("open")})<>0,{A("orate_u")}=0)', '美元账户没有期初汇率（这一行填，或者【月度汇率】开账那个月填记账汇率）'),
            (f'AND({A("cur_i")}=2,{A("type_i")}<>1)', '注意：美元账户一般是公户'),
            (f'AND({A("cur_i")}=1,{tr(A("orate"))}<>"")', '注意：人民币账户不用填汇率'),
            (f'{A("type_i")}=2', '（私户：余额正数算其他应收款、负数算其他应付款，不算公司的货币资金）'),
        ], empty_if=f'{tr(a)}=""'))
        helper(ws, i, ACCc['err'], err_flag(A('tip')), INT)
    dv(ws, '人民币,美元', f'{ACCc["cur"]}{ACC0}:{ACCc["cur"]}{ACC1}')
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # ---- 收支类别
    heads(ws, 4, CATc['name'], ['收支类别', '类型', '科目（运杂费、费用、收入、税费、\n往来、借款、股东要选）', '说明', '提示'], height=44)
    for k in CAT_HIDDEN:
        head(ws, 4, CATc[k], k, helper=True)
    for i in range(CAT0, CAT1 + 1):
        j = i - CAT0 + 1
        p = CATEGORIES[j - 1] if j - 1 < len(CATEGORIES) else (None,) * 4
        for k, v in zip(['name', 'type', 'subj', 'note'], p):
            c = inp(ws, i, CATc[k], v)
            if k in ('note', 'subj'):
                c.alignment = A_WRAP
        A = lambda k: f'{CATc[k]}{i}'
        a = A('name')
        needs = 'OR(' + ','.join(f'{A("type_i")}={x}' for x in CT_SUBJ) + ')'
        f = {
            'type_i': f'=IF({tr(a)}="",0,{code_of(A("type"), CAT_TYPES)})',
            's': f'=IF({tr(A("subj"))}="",0,IFERROR(MATCH({esc(tr(A("subj")))},科目全称,0),0))',
            'use': f'=IF({A("s")}=0,-1,IF(INDEX(科目有效,{A("s")})=0,-1,INDEX(科目用途,{A("s")})))',
            'first': f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},类别名,0)={j},1,0))',
            # the first category name of each type (row j of this block = type j): the default 收支类别 of the 资金台帐
            'fr': (f'=IFERROR(INDEX(类别名,MATCH({j},类别类型码,0))&"","")' if j <= len(CAT_TYPES) else None),
        }
        for k, v in f.items():
            if v is not None:
                helper(ws, i, CATc[k], v, None if k == 'fr' else INT)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{A("first")}=0', '类别名称重复（只认第一个）'),
            (f'{A("type_i")}=0', '类型没选（从下拉选）'),
            (f'AND({needs},{A("s")}=0)', '这个类型要选科目（从下拉选）'),
            (f'AND({needs},{A("use")}<>{USE_NORMAL})', '这个科目不能在资金台帐用（货币资金、应收应付、收入成本、内部转账、待查是自动的）'),
            (f'AND({A("type_i")}={CT["运杂费"]},INDEX(科目运杂费,MAX(1,{A("s")}))=0)', '注意：运杂费类型的科目，【科目表】「运杂费」要填「是」才算进出口运杂费'),
        ], empty_if=f'{tr(a)}=""'))
        helper(ws, i, CATc['err'], err_flag(A('tip')), INT)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, '=L_科目', f'{CATc["subj"]}{CAT0}:{CATc["subj"]}{CAT1}', warn=True)
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    for c in ['Y', HC] + [ACCc[k] for k in ACC_HIDDEN] + [CATc[k] for k in CAT_HIDDEN]:
        ws.column_dimensions[c].hidden = True


# ===================================================================== 往来单位
def _wl(ws):
    C = WLc
    last = list_sheet(ws, WL_SPEC, C, WL_INPUT, WL_HIDDEN, WL1, f'{CO} · 往来单位（客户、工厂、货代、房东、员工、个人…一家一行）',
                      '名称用平常记账的简称（出口明细、资金台帐、扣款、发票、代垫运费都用它）。类型决定资金台帐的收支类别怎么自动带：客户收钱＝收货款、'
                      '工厂付钱＝付货款、工厂退回来的钱＝收回代垫运费、货代＝运杂费、房东＝房租、员工＝发工资、个人＝借款；「默认收支类别」填了就用它。'
                      '运费方式、每方代垫运费单价（例如 75）是代垫运费用的（【代垫运费】单价空着就用这里的）。期初＝开账那天的数：期初应付、期初未开票（人民币），'
                      '期初代垫运费（他还欠我们的），客户的期初应收（美元）。右边灰格自动（算到【基础资料】的截止日期）。不要在中间插行。',
                      {'name': 14, 'kind': 8, 'full': 24, 'cat': 13, 'frt': 22, 'cbm': 10, 'open_ap': 13, 'open_ni': 12, 'open_adv': 12,
                       'open_ar': 13, 'open_rate': 10, 'note': 20, 'ap': 14, 'adv': 12, 'tip': 44},
                      'B4', TAB_GRAY, note_h=78, hdr_h=56,
                      fmts={'cbm': MONEY, 'open_ap': MONEY, 'open_ni': MONEY, 'open_adv': MONEY, 'open_ar': MONEY, 'open_rate': FX})
    for r in range(R0, WL1 + 1):
        i = r - R0 + 1
        p = PARTIES[i - 1] if i - 1 < len(PARTIES) else None
        if p:
            for k, v in p.items():
                ws[f'{C[k]}{r}'] = v
        c = lambda k: f'{C[k]}{r}'
        n = c('name')
        top = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        kind = c('kind_i')
        sup = f'AND({kind}<>{PK["客户"]},{kind}>0)'
        f = {
            'kind_i': f'=IF({tr(n)}="",0,{code_of(c("kind"), PARTY_KINDS)})',
            'first': f'=IF({tr(n)}="",0,IF(MATCH({esc(tr(n))},单位名,0)={i},1,0))',
            'cat_i': f'=IF({tr(c("cat"))}="",0,IFERROR(MATCH({esc(tr(c("cat")))},类别名,0),0))',
            'rate_u': f'=IF(AND(ISNUMBER({c("open_rate")}),N({c("open_rate")})>0),{c("open_rate")},开账汇率)',
            'open_arc': f'=IF({tr(n)}="",0,ROUND(N({c("open_ar")})*{c("rate_u")},2))',
            'lc': f'=COUNTIFS({top("kind_i")},{PK["客户"]},{top("first")},1)',
            'lcn': f'=IFERROR(INDEX(单位名,MATCH({i},{WR("lc")},0))&"","")',
            'ls': f'=COUNTIFS({top("kind_i")},{PK["工厂"]},{top("first")},1)',
            'lsn': f'=IFERROR(INDEX(单位名,MATCH({i},{WR("ls")},0))&"","")',
        }
        f['ap'] = (f'=IF(OR({tr(n)}="",NOT({sup})),"",ROUND(N({c("open_ap")})+SUMIFS({CR("bamt_u")},{CR("sup_i")},{i},{CR("pst")},1,'
                   f'{CR("post_u")},"<="&截止)-SUMIFS({KR("v3")},{KR("sup_i")},{i},{KR("mode_i")},1,{KR("date_u")},"<="&截止)'
                   f'-SUMIFS({ZR("pay")},{ZR("party_i")},{i},{ZR("date_u")},"<="&截止),2))')
        f['adv'] = (f'=IF(OR({tr(n)}="",NOT({sup})),"",ROUND(N({c("open_adv")})+SUMIFS({DR("amt_u")},{DR("sup_i")},{i},{DR("ok")},1,'
                    f'{DR("date_u")},"<="&截止)+SUMIFS({ZR("v2")},{ZR("party_i")},{i},{ZR("ctype")},{CT["收回代垫运费"]},{ZR("kind")},2,'
                    f'{ZR("date_u")},"<="&截止),2))')
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'{c("first")}=0', '名称重复（只认第一个）'),
            (f'{tr(c("kind"))}=""', '类型没选（客户、工厂、货代、房东、员工、个人、其他）'),
            (f'{kind}=0', '类型只选 客户、工厂、货代、房东、员工、个人、其他'),
            (f'AND({tr(c("cat"))}<>"",{c("cat_i")}=0)', '默认收支类别不在【基础资料】的收支类别里'),
            (f'OR({notnum(c("cbm"))},{notnum(c("open_ap"))},{notnum(c("open_ni"))},{notnum(c("open_adv"))},{notnum(c("open_ar"))},'
             f'{notnum(c("open_rate"))})', '期初、单价要填数字'),
            (f'AND(N({c("open_ar")})<>0,{kind}<>{PK["客户"]})', '期初应收（美元）只有客户才填'),
            (f'AND({kind}={PK["客户"]},OR(N({c("open_ap")})<>0,N({c("open_ni")})<>0,N({c("open_adv")})<>0))', '客户不填期初应付、未开票、代垫运费'),
            (f'AND(N({c("open_ar")})<>0,{c("rate_u")}=0)', '没有期初汇率（这一行填，或者【月度汇率】开账那个月填记账汇率）'),
        ], empty_if=f'{tr(n)}=""')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, WL_HIDDEN, {'rate_u': FX, 'open_arc': MONEY, 'ap': MONEY, 'adv': MONEY, 'lcn': None, 'lsn': None})
    finish(ws, C, WL_HIDDEN, C['tip'], WL1, last)
    print_to_last(ws, [C['name']], C['err'], last, WL1)
    dv(ws, ','.join(PARTY_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{WL1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{WL1}', warn=True)


# ===================================================================== 员工
def _yg(ws):
    C = YGc
    last = list_sheet(ws, YG_SPEC, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} · 员工（工资表的姓名从这里选）',
                      '一个员工一行。基本工资是工资表「基本工资」的默认（工资表那一行可以改）。离职了填离职日期，不要删（以前的工资表还要用）。'
                      '身份证号码、银行卡号按文字填（不会变成科学计数）。',
                      {'name': 10, 'pos': 8, 'idno': 21, 'phone': 14, 'bank': 30, 'join': 14, 'leave': 14, 'base': 11, 'note': 24, 'tip': 36},
                      'B4', TAB_GRAY, note_h=40, fmts={'idno': '@', 'phone': '@', 'bank': '@', 'join': DATE_CN, 'leave': DATE_CN, 'base': MONEY})
    for r in range(R0, YG1 + 1):
        i = r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        n = c('name')
        f = {'first': f'=IF({tr(n)}="",0,IF(MATCH({esc(tr(n))},员工名,0)={i},1,0))'}
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'{c("first")}=0', '姓名重复（只认第一个；同名的加个字区分）'),
            (f'OR({optdate(c("join"))},{optdate(c("leave"))})', '入职、离职日期要填真的日期'),
            (notnum(c('base')), '基本工资要填数字'),
        ], empty_if=f'{tr(n)}=""')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, YG_HIDDEN)
    finish(ws, C, YG_HIDDEN, C['tip'], YG1, last)
    print_to_last(ws, [C['name']], C['err'], last, YG1)


# ===================================================================== 月度汇率
def _hl(ws):
    C = HLc
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 月度汇率（1 美元＝多少人民币）', C['tip'])
    note(ws, '每个月填一次「记账汇率」（一般用当月 1 日人民银行的美元中间价）：这个月报关入账的收入、美元的收付款都按它折人民币（出口明细、资金台帐那一行'
             '填了实际汇率的按那一行）。「月末汇率」用来月末调汇（美元账户、美元应收的余额按月末汇率重新折人民币，差额记财务费用—汇兑损益）：空着＝下个月的'
             '记账汇率，下个月也还没填就用这个月的记账汇率。年月从开账那个月起自动排 60 个月。没填记账汇率的月份按上个月的算（有提示）。', C['tip'], height=64)
    ws.freeze_panes = 'B4'
    heads(ws, 3, 'A', ['年月', '记账汇率\n（当月 1 日中间价）', '月末汇率\n（空＝下月记账汇率）', '记账汇率（用）', '月末汇率（用）', '备注', '提示'],
          height=40)
    head(ws, 3, C['ym'], '年月码', helper=True)
    widths(ws, {'A': 12, 'B': 19, 'C': 21, 'D': 14, 'E': 14, 'F': 24, 'G': 56})
    zr = ZR
    for r in range(HL0, HL1 + 1):
        k = r - HL0
        auto(ws, r, C['month'], f'=DATE(YEAR(开账日),MONTH(开账日)+{k},1)', MONTH_CN)
        inp(ws, r, C['rate'], None, FX)
        inp(ws, r, C['eom'], None, FX)
        inp(ws, r, C['note'], None)
        c = lambda k_: f'{C[k_]}{r}'
        helper(ws, r, C['ym'], f'={ym_of(c("month"))}', INT)
        good = lambda x: f'AND(ISNUMBER({x}),N({x})>0)'
        prev = '0' if r == HL0 else f'{C["rate_u"]}{r - 1}'
        auto(ws, r, C['rate_u'], f'=IF({good(c("rate"))},{c("rate")},{prev})', FX)
        nxt = f'IF({good(C["rate"] + str(r + 1))},{C["rate"]}{r + 1},{c("rate_u")})' if r < HL1 else c('rate_u')
        auto(ws, r, C['eom_u'], f'=IF({good(c("eom"))},{c("eom")},{nxt})', FX)
        bad = lambda x: f'AND({tr(x)}<>"",OR(NOT(ISNUMBER({x})),N({x})<=0))'
        active = f'{c("ym")}<=最后年月'
        usd = (f'COUNTIFS({zr("ym")},{c("ym")},{zr("ok")},1,{zr("cur_i")},2)+COUNTIFS({zr("ym")},{c("ym")},{zr("ok")},1,{zr("curb")},2)'
               f'+COUNTIFS({CR("ym")},{c("ym")},{CR("dline")},1)')
        auto(ws, r, C['tip'], codechain([
            (bad(c('rate')), '汇率填 1 美元换多少人民币（例如 7.1）'),
            (bad(c('eom')), '汇率填 1 美元换多少人民币（例如 7.1）'),
            (f'AND({c("rate_u")}=0,{usd}>0)', '没有汇率：这个月有报关入账或美元收付款，折不了人民币（填这个月的记账汇率）'),
            (f'AND({active},{tr(c("rate"))}="")', '注意：这个月的记账汇率还没填（没填的按上个月的算）'),
            (f'OR(AND(ISNUMBER({c("rate")}),OR(N({c("rate")})<1,N({c("rate")})>20)),AND(ISNUMBER({c("eom")}),OR(N({c("eom")})<1,N({c("eom")})>20)))',
             '注意：汇率看起来不对（1 美元大约换 7 元人民币）'),
            (f'ISNUMBER(FIND("待确认",{c("note")}&""))', '注意：汇率待确认（备注写了待确认）'),
        ]))
    tip_rules(ws, C['tip'], HL0, HL1)
    ws.column_dimensions[C['ym']].hidden = True


# ===================================================================== 科目表
def _km(ws):
    C = KMc
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 科目表（小企业会计准则，内账不记增值税；资金台帐的收支类别、手工凭证从这里选科目）', C['tip'])
    note(ws, '一行一个科目：代码（总账 4 位、明细 6 位）、总账科目、明细科目、报表项目（资产负债表或利润表放在哪一行）。要加明细（例如 管理费用—快递费）就在下面空行'
             '接着填，代码用 6 位（前 4 位跟总账一样），再到【基础资料】的收支类别加一个类别指过来。「运杂费」＝是：算进利润表的「其中：出口运杂费」和报关单利润。'
             '带「系统」的几行是自动凭证要用的（银行存款、应收账款、应付账款、主营业务收入成本、出口退税、代垫运费、预付预提、汇兑损益、未分配利润、内部转账、'
             '待查…）：代码不要改、不要删，名称可以改。不要在中间插行。', C['tip'], height=64)
    ws.freeze_panes = 'C4'
    heads_ = ['代码★', '总账科目★', '明细科目', '报表项目★', '运杂费\n（是＝出口运杂费）', '说明', '科目全称', '提示']
    for i, h in enumerate(heads_):
        head(ws, 3, CI(C['code']) + i, h)
    for k in KM_HIDDEN:
        head(ws, 3, C[k], k, helper=True)
    ws.row_dimensions[3].height = 36
    widths(ws, {'A': 9, 'B': 14, 'C': 14, 'D': 13, 'E': 10, 'F': 50, 'G': 22, 'H': 40})
    for i, (nm_, cls_, dir_) in enumerate(ITEMS):
        rr = KM0 + i
        helper(ws, rr, C['it_name'], nm_, None)
        helper(ws, rr, C['it_cls'], cls_, INT)
        helper(ws, rr, C['it_dir'], dir_, None)
    for r in range(KM0, KM1 + 1):
        i = r - KM0 + 1
        p = SUBJECTS[i - 1] if i - 1 < len(SUBJECTS) else (None,) * 8
        codev, gl, det, item, frt, nt, key, aux = p
        for k, v in zip(['code', 'gl', 'det', 'item', 'frt', 'note'], [codev, gl, det or None, item or None, frt, nt]):
            c = inp(ws, r, C[k], v)
            if k == 'note':
                c.alignment = A_WRAP
            if k == 'code':
                c.number_format = '@'
        c = lambda k: f'{C[k]}{r}'
        use_const = SYS_USE.get(key, USE_NORMAL) if key else USE_NORMAL
        auto(ws, r, C['full'], f'=IF({tr(c("gl"))}="","",IF({tr(c("det"))}="",{tr(c("gl"))},{tr(c("gl"))}&"—"&{tr(c("det"))}))')
        f = {
            'seq': i,
            'glc': f'=IF({tr(c("code"))}="",0,IFERROR(VALUE(LEFT({tr(c("code"))},4)),0))',
            'item_i': f'=IF({tr(c("item"))}="",0,IFERROR(MATCH({tr(c("item"))},项目名,0),0))',
            'cls': f'=IF({c("item_i")}=0,0,INDEX(项目类,{c("item_i")}))',
            'exp': codev if key else None,
            'first': f'=IF({c("full")}="",0,IF(MATCH({esc(c("full"))},科目全称,0)={i},1,0))',
            'use': f'=IF({tr(c("gl"))}="",-1,{use_const})',
            'ok': (f'=IF(AND({c("glc")}>=1000,LEN({tr(c("code"))})>=4,{tr(c("gl"))}<>"",OR({c("item_i")}>0,{c("use")}={USE_TR}),'
                   f'{c("first")}=1),1,0)'),
            'fr': f'=IF(AND({c("ok")}=1,{tr(c("frt"))}="是"),1,0)',
            'dirn': f'=IF({c("item_i")}=0,"",INDEX(项目方向,{c("item_i")})&"")',
            'skey': f'=IF({c("ok")}=0,"",{c("glc")}*10000000+IFERROR(VALUE(MID({tr(c("code"))},5,4)),0)*1000+{i})',
            'f1': f'=IF(AND({c("ok")}=1,{c("use")}={USE_NORMAL}),1,0)',
            'c1': f'=SUM(${C["f1"]}${KM0}:{C["f1"]}{r})',
            'l1': f'=IFERROR(INDEX(科目全称,MATCH({i},${C["c1"]}${KM0}:${C["c1"]}${KM1},0))&"","")',
            'f2': (f'=IF(AND({c("ok")}=1,OR({c("use")}={USE_SYS},{c("use")}={USE_NORMAL},{c("use")}={USE_AR},{c("use")}={USE_AP})),1,0)'),
            'c2': f'=SUM(${C["f2"]}${KM0}:{C["f2"]}{r})',
            'l2': f'=IFERROR(INDEX(科目全称,MATCH({i},${C["c2"]}${KM0}:${C["c2"]}${KM1},0))&"","")',
            'aux': aux if aux is not None else 2,
        }
        rr_ = lambda k: f'${C[k]}${KM0}:${C[k]}${KM1}'
        f['tip'] = codechain([
            (f'AND({c("exp")}<>"",{tr(c("code"))}<>{c("exp")})', '系统科目：代码不要改（自动凭证按这一行记；改回原来的代码）'),
            (f'{tr(c("code"))}=""', '没填代码'),
            (f'OR({c("glc")}<1000,LEN({tr(c("code"))})<4)', '代码要是数字（总账 4 位、明细 6 位，例如 560101）'),
            (f'{tr(c("gl"))}=""', '没填总账科目'),
            (wild(c('full')), WILD_MSG),
            (f'{c("first")}=0', '科目重复（总账＋明细跟上面一行一样，只认第一个）'),
            (f'AND({tr(c("item"))}="",{c("use")}<>{USE_TR})', '报表项目没选（资产负债表、利润表放哪一行）'),
            (f'AND({tr(c("item"))}<>"",{c("item_i")}=0)', '报表项目要从下拉选'),
            (f'AND({tr(c("frt"))}<>"",{tr(c("frt"))}<>"是")', '运杂费只填「是」（空着＝不是出口运杂费）'),
            (f'AND({c("ok")}=1,COUNTIF({rr_("code")},{tr(c("code"))})>1)', '注意：代码跟别的行重复'),
            (f'AND({c("ok")}=1,COUNTIFS({rr_("glc")},{c("glc")},{rr_("gl")},"<>"&{tr(c("gl"))})>0)',
             '注意：同一个总账代码，总账科目的名字不一样（科目余额表用第一行的）'),
            (f'AND({c("fr")}=1,{c("cls")}<>5)', '注意：运杂费一般是销售费用'),
            (f'{c("exp")}<>""', '（系统：自动凭证要用这一行，代码不要改、不要删）'),
        ], empty_if=f'AND({tr(c("code"))}="",{tr(c("gl"))}="",{tr(c("det"))}="",{tr(c("item"))}="")')
        put(ws, r, C, f, KM_HIDDEN, {'exp': None, 'dirn': None, 'l1': None, 'l2': None, 'skey': '0'})
    dv(ws, '=L_项目', f'{C["item"]}{KM0}:{C["item"]}{KM1}')
    dv(ws, '是', f'{C["frt"]}{KM0}:{C["frt"]}{KM1}')
    tip_rules(ws, C['tip'], KM0, KM1)
    for k in KM_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{C["tip"]}{KM1}'


# ===================================================================== 期初余额
def _qc(ws):
    C = QCc
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（其他科目开账那天的余额）',
                      '资金账户的期初在【基础资料】填，客户、供应商的期初应收应付、未开票、代垫运费在【往来单位】填；其他科目（押金、法人借款、固定资产、'
                      '应付职工薪酬、实收资本…）开账那天的余额填在这里：一个科目一行（要分单位的填往来单位），借方余额或贷方余额。未分配利润自动倒算，不用填。',
                      {'subj': 26, 'party': 14, 'dr': 15, 'cr': 15, 'note': 24, 'tip': 44},
                      'B4', TAB_GRAY, note_h=52, fmts={'dr': MONEY, 'cr': MONEY})
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {
            's': '=' + idx(c('subj'), '科目全称'),
            'use': f'=IF({c("s")}=0,-1,IF(INDEX(科目有效,{c("s")})=0,-1,INDEX(科目用途,{c("s")})))',
            'cls': f'=IF({c("s")}=0,0,INDEX(科目类,{c("s")}))',
            'net': f'=ROUND(N({c("dr")})-N({c("cr")}),2)',
            'aux': '=' + idx(c('party'), '单位名'),
            'ok': (f'=IF(AND(OR({c("use")}={USE_NORMAL},{c("use")}={USE_SYS}),{c("cls")}>=1,{c("cls")}<=3,'
                   f'{c("s")}<>{S("re")},NOT(AND(N({c("dr")})<>0,N({c("cr")})<>0)),{c("net")}<>0,'
                   f'OR({tr(c("party"))}="",{c("aux")}>0)),1,0)'),
        }
        f['tip'] = codechain([
            (f'{tr(c("subj"))}=""', '科目没选'),
            (f'{c("s")}=0', '科目不在【科目表】'),
            (f'{c("use")}=-1', '【科目表】这个科目那一行有错'),
            (f'OR({c("use")}={USE_ACC},{c("use")}={USE_AR},{c("use")}={USE_AP})',
             '资金账户的期初在【基础资料】填，客户、供应商的期初在【往来单位】填'),
            (f'{c("s")}={S("re")}', '未分配利润自动倒算，不用填'),
            (f'OR({c("use")}={USE_TR},{c("use")}={USE_PEND})', '内部转账、待查没有期初'),
            (f'OR({c("cls")}=4,{c("cls")}=5)', '损益类科目没有期初（开账以前的利润在未分配利润里）'),
            (f'AND(N({c("dr")})<>0,N({c("cr")})<>0)', '借方、贷方只填一边'),
            (f'OR({notnum(c("dr"))},{notnum(c("cr"))})', '金额要填数字'),
            (f'{c("net")}=0', '没填金额'),
            (f'AND({tr(c("party"))}<>"",{c("aux")}=0)', '往来单位不在【往来单位】'),
            (f'AND({c("s")}={S("adv")},{tr(c("party"))}<>"")', '注意：代垫运费的期初最好填在【往来单位】的期初代垫运费（代垫运费表才看得到）'),
            (f'COUNTIFS(${C["s"]}${R0}:${C["s"]}${QC1},{c("s")},${C["aux"]}${R0}:${C["aux"]}${QC1},{c("aux")},'
             f'${C["ok"]}${R0}:${C["ok"]}${QC1},1)>1', '注意：这个科目（单位）填了好几行（加起来算）'),
        ], empty_if=f'AND({tr(c("subj"))}="",N({c("dr")})=0,N({c("cr")})=0)')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, QC_HIDDEN, {'net': MONEY})
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    print_to_last(ws, [C['subj']], C['err'], last, QC1)
    dv(ws, '=L_科目全', f'{C["subj"]}{R0}:{C["subj"]}{QC1}', warn=True)
    dv(ws, '=L_往来', f'{C["party"]}{R0}:{C["party"]}{QC1}', warn=True)
