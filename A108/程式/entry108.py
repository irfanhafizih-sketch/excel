"""Build A108-1_录入本.xlsx (entry book) for a computer-components wholesaler (实体通路批发；自营买卖＋替客户代购):
基础资料 (settings, 20 资金账户, 50 其他往来单位, 收支类别), 商品 (型号／料号, 期初库存), 客户 (货款、代购余款、往来款 kept apart),
供应商, 采购 (own stock and 代购 purchases), 销售, 代购单, 库存调整, 资金台帐 (every account mixed, running balance), 往来调整
(transfers between a party's 货款 / 代购 / 往来款 and write-offs), and the two invoice sheets that take the 电子税务局 export pasted as
it is. The report book (A108-2) does the moving-average costing and all reports for the dates picked on its 首页."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase108 import *
from calc108 import esc, tr, idx, mkey, pct, rate_of, code_of
from presets108 import *
import entry108b
import entry108c


class CheckedDict(dict):
    """a dict that refuses to overwrite a key (two defined names with the same name would silently clash)"""
    def __setitem__(self, k, v):
        assert k.lower() not in {x.lower() for x in self}, f'name {k} defined twice'
        super().__setitem__(k, v)

    def update(self, other):
        for k, v in other.items():
            self[k] = v


def dyn(sh, c, r0, r1):
    """drop-down list: the column from r0 down to its last filled cell (numbers count too: a 型号 can be 980)"""
    a = f'{q(sh)}${c}${r0}:${c}${r1}'
    return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,SUMPRODUCT(MAX((LEN({a})>0)*ROW({a})))-{r0 - 1}),1)'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC])
    _sp(s[SP])
    _kh(s[KH])
    _gy(s[GY])
    entry108b.build_cg(s[CG])
    entry108b.build_xs(s[XS])
    entry108b.build_dg(s[DG])
    entry108b.build_tz(s[TZ])
    entry108c.build_zj(s[ZJ])
    entry108c.build_wt(s[WT])
    entry108c.build_fp(s[XX], '销项')
    entry108c.build_fp(s[JX], '进项')
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 399, len(MSGS)
    names = CheckedDict({'提示': f"{q(MSG)}$A$2:$A$400"})
    for n_, row in HROW.items():
        names[n_] = f"{q(JC)}${HC}${row}"
    names.update({'账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
                  '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, 'U', CAT0, CAT1), '类别项目码': rng(JC, 'V', CAT0, CAT1),
                  '其他单位': rng(JC, OTc['name'], OT0, OT1)})
    for k, n_ in (('key', '商品键'), ('name', '商品名'), ('pr_u', '商品售价'), ('q0', '商品期初')):
        names[n_] = rng(SP, SPc[k], R0, SP1)
    names['客户'] = rng(KH, KHc['name'], R0, KH1)
    for k, n_ in (('nm_u', '开票名'), ('need_u', '要票'), ('term_u', '账期'), ('pool', '代购可扣')):
        names['客户' + n_] = rng(KH, KHc[k], R0, KH1)
    names['供应商'] = rng(GY, GYc['name'], R0, GY1)
    for k, n_ in (('nm_u', '开票名'), ('need_u', '票种'), ('term_u', '账期')):
        names['供应商' + n_] = rng(GY, GYc[k], R0, GY1)
    for k, n_ in (('key', '代购单键'), ('cus_i', '代购单客户序'), ('bv', '代购单可用'), ('need_u', '代购单要票')):
        names[n_] = rng(DG, DGc[k], R0, DG1)
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_其他单位': dyn(JC, OTc['name'], OT0, OT1), 'L_商品': dyn(SP, SPc['model'], R0, SP1),
                  'L_客户': dyn(KH, KHc['name'], R0, KH1), 'L_供应商': dyn(GY, GYc['name'], R0, GY1),
                  'L_代购单': dyn(DG, DGc['no'], R0, DG1)})
    low = [k.lower() for k in names]
    assert len(low) == len(set(low)), 'duplicate name'
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'P')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐）；截止日期空着＝今天（商品的当前库存、客户供应商的欠款、代购余款、往来款都算到这一天，'
             '要看月底的可以填月底那天，看完清空）。纳税人类型和税率：一般纳税人卖电脑配件 13%，采购专票按票上的税额抵扣、普票无票全额算成本；'
             '小规模纳税人按征收率（现在 1%）、进项不抵扣。代购：默认计费方式（服务费＝按代购采购金额×费率收，差价＝跟客户约定一个总价，'
             '赚差价）、默认服务费率、服务费的税率，每张代购单可以改。开账时的应交税费、短期借款、实收资本填在下面，开账那天的资金、欠款、'
             '代购余款、往来款、库存分别填在资金账户、客户、供应商、其他往来单位、商品表的期初。收支类别的「类型」决定资金台帐怎么算，'
             '「报表项目」决定费用、其他收入进利润表哪一行。', 'P', height=80)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 44, 'B': 24, 'C': 2, 'D': 14, 'E': 10, 'F': 19, 'G': 16, 'H': 26, 'I': 14, 'J': 34, 'K': 2, 'L': 13,
                'M': 11, 'N': 11, 'O': 46, 'P': 30})
    section(ws, 3, '设置', 'A')
    section(ws, 3, '资金账户（最多 20 个）', 'D')
    section(ws, 3, '收支类别（资金台帐分类用）', 'L')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'asof'):
            c.number_format = DATE_CN
        elif k in PCT_KEYS:
            c.number_format = PCT1
        elif k in MONEY_KEYS:
            c.number_format = MONEY
        ws.row_dimensions[row].height = 30 if len(SET_LABELS[k]) > 22 else 16
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(TAX_TYPES), f'B{SET["ttype"]}')
    dv(ws, ','.join(DG_MODES), f'B{SET["dg_mode"]}')
    b = lambda k: f'$B${SET[k]}'
    helpers = [f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))',
               f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())',
               f'=IF({tr(b("ttype"))}="小规模纳税人",0,1)',
               f'=IF(ISNUMBER({b("rate")}),{pct(b("rate"))},0.13)',
               f'=IF(ISNUMBER({b("zsl")}),{pct(b("zsl"))},0.01)',
               f'=IF(AND(ISNUMBER({b("term_c")}),N({b("term_c")})>=0),{b("term_c")},30)',
               f'=IF(AND(ISNUMBER({b("term_s")}),N({b("term_s")})>=0),{b("term_s")},30)',
               f'=IF({tr(b("dg_mode"))}="差价",2,1)',
               f'={pct(b("dg_fee"))}',
               f'=IF(ISNUMBER({b("dg_rate")}),{pct(b("dg_rate"))},0.06)',
               f'=N({b("tax0")})', f'=N({b("loan0")})', f'=N({b("cap0")})']
    fmts = [DATE, DATE, INT, PCT1, PCT1, INT, INT, INT, PCT1, PCT1, MONEY, MONEY, MONEY]
    helper(ws, 4, HC, '自动（别改）')
    for i, (f, fm) in enumerate(zip(helpers, fmts)):
        helper(ws, 5 + i, HC, f, fm)
    plain(ws, 20, 'A', '设置的提示').font = F_TOTAL
    t_, m_ = tr(b('ttype')), tr(b('dg_mode'))
    auto(ws, 21, 'A', codechain([
        (f'NOT(ISNUMBER({b("open")}))', '开账日期没填（先按 2026-01-01 算）'),
        (f'AND({t_}<>"",{t_}<>"一般纳税人",{t_}<>"小规模纳税人")', '纳税人类型只选 一般纳税人、小规模纳税人'),
        (f'OR(AND({b("rate")}<>"",NOT(ISNUMBER({b("rate")}))),AND({b("zsl")}<>"",NOT(ISNUMBER({b("zsl")}))),'
         f'AND({b("dg_fee")}<>"",NOT(ISNUMBER({b("dg_fee")}))),AND({b("dg_rate")}<>"",NOT(ISNUMBER({b("dg_rate")}))))',
         '税率、费率要填数字（13% 这样）'),
        (f'OR(AND(ISNUMBER({b("term_c")}),{b("term_c")}<0),AND(ISNUMBER({b("term_s")}),{b("term_s")}<0))', '账期填天数（0 或正数）'),
        (f'AND({m_}<>"",{m_}<>"服务费",{m_}<>"差价")', '代购默认计费方式只选 服务费、差价'),
        (f'OR(AND({b("tax0")}<>"",NOT(ISNUMBER({b("tax0")}))),AND({b("loan0")}<>"",NOT(ISNUMBER({b("loan0")}))),'
         f'AND({b("cap0")}<>"",NOT(ISNUMBER({b("cap0")}))))', '开账时的金额要填数字'),
    ]))
    ws['A21'].alignment = A_WRAP
    ws.row_dimensions[21].height = 30
    tip_rules(ws, 'A', 21, 21)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    wt = lambda k: rng(WT, WTc[k], R0, WT1)
    # 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '类型', '期初余额（开账那天）', '账号', '备注', '当前余额\n（到截止日）', '提示'], height=36)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'type', 'open', 'no', 'note'], p):
            inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("date_u")},"<="&截止)'
                                f'-SUMIFS({zj("net")},{zj("peer_i")},{j},{zj("date_u")},"<="&截止),2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(a)})>1', '账户名称重复（台帐只算在第一个）'),
            (f'AND({ACCc["open"]}{i}<>"",NOT(ISNUMBER({ACCc["open"]}{i})))', '期初余额要填数字'),
            (f'{ACCc["type"]}{i}=""', '注意：类型没选'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 其他往来单位
    section(ws, OT0 - 2, '其他往来单位（老板、股东、员工、个人等，客户供应商以外的；最多 50 个）', 'D')
    heads(ws, OT0 - 1, OTc['name'], ['名称', '类型', '期初往来款\n（对方欠我们为正）', '联系人', '备注', '当前往来款\n（到截止日）', '提示'],
          height=36)
    for i in range(OT0, OT1 + 1):
        p = OTHERS[i - OT0] if i - OT0 < len(OTHERS) else (None,) * 5
        for k, v in zip(['name', 'kind', 'open', 'contact', 'note'], p):
            inp(ws, i, OTc[k], v, MONEY if k == 'open' else None)
        a = f'{OTc["name"]}{i}'
        j = i - OT0 + 1
        auto(ws, i, OTc['bal'], (f'=IF({a}="","",ROUND(N({OTc["open"]}{i})+SUMIFS({zj("wl")},{zj("pt")},3,{zj("pi")},{j},{zj("date_u")},"<="&截止)'
                                 f'+SUMIFS({wt("d_wl")},{wt("pt")},3,{wt("pi")},{j},{wt("date_u")},"<="&截止),2))'), MONEY)
        auto(ws, i, OTc['tip'], codechain([
            (f'COUNTIF(${OTc["name"]}${OT0}:${OTc["name"]}${OT1},{esc(a)})>1', '名称重复（只认第一个）'),
            (f'AND({OTc["open"]}{i}<>"",NOT(ISNUMBER({OTc["open"]}{i})))', '期初往来款要填数字'),
            (f'COUNTIF(客户,{esc(tr(a))})+COUNTIF(供应商,{esc(tr(a))})>0', '注意：客户或供应商里也有这个名称（资金台帐填在哪一栏就算哪一边）'),
        ], empty_if=f'{a}=""'))
    dv(ws, OT_KINDS, f'{OTc["kind"]}{OT0}:{OTc["kind"]}{OT1}', stop=False)
    tip_rules(ws, OTc['tip'], OT0, OT1)
    # 收支类别
    heads(ws, 4, CATc['name'], ['收支类别', '类型', '报表项目', '说明', '提示'], height=36)
    helper(ws, 4, 'U', '类型码')
    helper(ws, 4, 'V', '项目码')
    item_names = list(ITEMS)
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 4
        for k, v in zip(['name', 'type', 'item', 'note'], p):
            c = inp(ws, i, CATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        helper(ws, i, 'U', f'=IF({a}="",0,{code_of(CATc["type"] + str(i), CAT_TYPES)})', INT)
        it = tr(CATc['item'] + str(i))
        chain = '0'
        for n_, v in reversed(list(ITEMS.items())):
            chain = f'IF({it}="{n_}",{v},{chain})'
        u = f'U{i}'
        fits = lambda t: 'OR(' + ','.join(f'{chain}={v}' for v in ITEM_OK[t]) + ')'
        helper(ws, i, 'V', (f'=IF({u}=7,IF({fits(7)},{chain},{ITEM_DEFAULT[7]}),IF({u}=8,IF({fits(8)},{chain},{ITEM_DEFAULT[8]}),0))'), INT)
        auto(ws, i, CATc['tip'], codechain([
            (f'COUNTIF(${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},{esc(a)})>1', '类别重复（只认第一个）'),
            (f'{u}=0', '类型要选（收货款、付货款、代购款、往来款、借款、股东投入、费用、其他收入、缴增值税、内部转账）'),
            (f'AND({u}=7,{it}<>"",NOT({fits(7)}))', '费用的报表项目只选 销售费用、管理费用、财务费用、税金及附加、营业外支出、所得税费用'),
            (f'AND({u}=8,{it}<>"",NOT({fits(8)}))', '其他收入的报表项目只选 其他收益、营业外收入、财务费用（利息收入）'),
            (f'AND({u}=7,{it}="")', '注意：报表项目没选，算管理费用'),
            (f'AND({u}=8,{it}="")', '注意：报表项目没选，算其他收益'),
            (f'AND({u}<>7,{u}<>8,{it}<>"")', '注意：只有费用、其他收入用得到报表项目'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(item_names), f'{CATc["item"]}{CAT0}:{CATc["item"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    for c in (HC, 'U', 'V'):
        ws.column_dimensions[c].hidden = True
    # the 设置 and 收支类别 tables share rows: each row high enough for the longest wrapped text in it (说明 ≈ 22 characters a line)
    lines = {}
    for k, row in SET.items():
        lines[row] = max(lines.get(row, 1), -(-len(SET_LABELS[k]) // 21))
    for i, p in enumerate(CATS):
        if p[3]:
            lines[CAT0 + i] = max(lines.get(CAT0 + i, 1), -(-len(p[3]) // 22))
    for row, n in lines.items():
        ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 16 if n <= 1 else 15 * n + 2)


# ===================================================================== 商品
def _sp(ws):
    C = SPc
    last = list_sheet(ws, SP_SPEC, C, SP_INPUT, SP_HIDDEN, SP1, f'{CO} · 商品（一个型号一行）',
                      '自营进货、卖的每个型号（料号）一行，型号要唯一，采购、销售、库存调整都按型号选。品名、类别、品牌、单位方便看；参考售价填了，'
                      '销售的单价自动带（可以改）。参考成本：库存是 0 还卖出去时，成本按这个算（空着＝按平均进价）。期初＝开账那天的库存数量和成本金额。'
                      '右边灰格是到截止日期的库存数量和最近一次的进价。替客户代购的东西不用登在这里（【采购】填代购单号就行，型号随便写）。'
                      '型号可以是数字（例如 980），也可以有 * 号（例如 16G*2）。',
                      {'model': 18, 'name': 22, 'cat': 9, 'brand': 9, 'unit': 6, 'price': 11, 'cost': 12, 'q0': 9, 'v0': 13, 'note': 22,
                       'stock': 13, 'lastp': 12, 'tip': 40},
                      'B4', TAB_GRAY, note_h=64, hdr_h=44,
                      fmts={'model': '@', 'price': NUM4, 'cost': NUM4, 'q0': QTY3, 'v0': MONEY})
    cg = lambda k: rng(CG, CGc[k], R0, CG1)
    xs = lambda k: rng(XS, XSc[k], R0, XS1)
    tz = lambda k: rng(TZ, TZc[k], R0, TZ1)
    for r in range(R0, SP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        key, i = c('key'), r - R0 + 1
        f = {
            'key': '=' + mkey(c('model')),
            'len': f'=LEN({tr(c("model"))})',
            'pr_u': f'=IF(AND(ISNUMBER({c("price")}),{key}<>""),{c("price")},"")',
        }
        mvp = lambda sh: (f'{sh("prod_i")},{i},{sh("mv")},1,{sh("date_u")},"<="&截止')
        f['stock'] = (f'=IF({key}="","",ROUND(N({c("q0")})+SUMIFS({cg("qty")},{mvp(cg)})-SUMIFS({xs("qty")},{mvp(xs)})'
                      f'+SUMIFS({tz("dq")},{tz("prod_i")},{i},{tz("ok")},1,{tz("date_u")},"<="&截止),4))')
        lk = f'_xlfn.MAXIFS({cg("key")},{cg("prod_i")},{i},{cg("mv")},1,{cg("qty")},">0",{cg("date_u")},"<="&截止)'
        f['lastp'] = (f'=IF({key}="","",IF({lk}=0,"",ROUND(SUMIFS({cg("amt_u")},{cg("key")},{lk})/SUMIFS({cg("qty")},{cg("key")},{lk}),4)))')
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${SP1}'
        f['tip'] = codechain([
            (f'COUNTIF({rr("key")},{esc(key)})>1', '型号重复（只认第一个）'),
            (f'AND({c("price")}<>"",NOT(ISNUMBER({c("price")})))', '参考售价要填数字'),
            (f'AND({c("cost")}<>"",NOT(ISNUMBER({c("cost")})))', '参考成本要填数字'),
            (f'AND({c("q0")}<>"",NOT(ISNUMBER({c("q0")})))', '期初数量要填数字'),
            (f'AND({c("v0")}<>"",NOT(ISNUMBER({c("v0")})))', '期初金额要填数字'),
            (f'AND(N({c("q0")})<>0,{c("v0")}="")', '注意：有期初数量没填期初金额（成本按 0 算）'),
            (f'AND(N({c("q0")})=0,N({c("v0")})<>0)', '注意：期初数量是 0 却有期初金额'),
            (f'AND(ISNUMBER({c("stock")}),N({c("stock")})<-0.00005)', '注意：当前库存是负数（卖的比买的多：采购漏记了？）'),
            (f'{tr(c("name"))}=""', '注意：品名没填'),
        ], empty_if=f'{key}=""')
        put(ws, r, C, f, SP_HIDDEN, {'key': None, 'pr_u': GEN, 'stock': QTY3, 'lastp': NUM4})
    finish(ws, C, SP_HIDDEN, C['tip'], SP1, last)
    print_to_last(ws, [C['model']], C['len'], last, SP1)
    dv(ws, PROD_CATS, f'{C["cat"]}{R0}:{C["cat"]}{SP1}', stop=False)
    dv(ws, UNITS, f'{C["unit"]}{R0}:{C["unit"]}{SP1}', stop=False)


# ===================================================================== 客户
def _kh(ws):
    C = KHc
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 客户（录入本）', C['tip'])
    note(ws, '一个客户（公司）一行，名称用平常记账的简称（销售、代购单、资金台帐都用它）。每个客户的账分三块，互相不混：① 货款（卖给他的货和收的货款，'
             '账期按天）；② 代购（他先付给我们、委托我们替他买东西的钱：代购余款＝他付的－替他买的－代购收益＋退还和调整，正数＝钱还在我们这里，'
             '负数＝他要补）；③ 往来款（借款、押金等，正数＝他欠我们）。开票名称＝发票上的全称：贴进来的销项发票按购方名称对客户。'
             '要发票：不要的选「否」（空着＝要）——销售、代购单的「要发票」空着就按这里。期初＝开账那天的数。右边灰格是到截止日期的（自动）。',
         C['tip'], height=78)
    ws.freeze_panes = 'B4'
    for k, h in KH_SPEC:
        head(ws, 3, C[k], h, helper=k in KH_HIDDEN)
    ws.row_dimensions[3].height = 60
    widths(ws, {'A': 19, 'B': 26, 'C': 10, 'D': 13, 'E': 14, 'F': 16, 'G': 13, 'H': 12, 'I': 9, 'J': 13, 'K': 18, 'L': 14, 'M': 12,
                'N': 14, 'O': 14, 'P': 15, 'Q': 36})
    for r in range(R0, KH1 + 1):
        for k in KH_INPUT:
            inp(ws, r, C[k], None, MONEY if k in ('open', 'dg0', 'wl0', 'inv0') else None)
    for i_, row_ in enumerate(CUSTOMERS):
        for k, v in zip(KH_INPUT, row_):
            if v is not None:
                ws[f'{C[k]}{R0 + i_}'] = v
    xs = lambda k: rng(XS, XSc[k], R0, XS1)
    cg = lambda k: rng(CG, CGc[k], R0, CG1)
    dg = lambda k: rng(DG, DGc[k], R0, DG1)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    wt = lambda k: rng(WT, WTc[k], R0, WT1)
    xx = lambda k: rng(XX, FPc[k], R0, XX1)
    upto = lambda rg: f'{rg},"<="&截止'
    for r in range(R0, KH1 + 1):
        n, i = f'{C["name"]}{r}', r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        bill = lambda d: f'SUMIFS({xs("amt_u")},{xs("cus_i")},{i},{xs("ok")},1,{xs("date_u")},"<="&{d})'
        cash = f'SUMIFS({zj("recv")},{zj("cus_i")},{i},{upto(zj("date_u"))})'
        adj = f'SUMIFS({wt("d_ar")},{wt("pt")},1,{wt("pi")},{i},{upto(wt("date_u"))})'
        f = {
            'nm_u': f'=IF({n}="","",IF({tr(c("inv_name"))}="",{tr(n)},{tr(c("inv_name"))}))',
            'need_u': f'=IF({tr(c("need"))}="否",0,1)',
            'term_u': f'=IF(AND(ISNUMBER({c("term")}),N({c("term")})>=0),{c("term")},客户默认账期)',
            'len': f'=LEN({tr(n)})',
            'pool': (f'=IF({n}="",0,ROUND(N({c("dg0")})+SUMIFS({zj("dgk")},{zj("cus_i")},{i},{upto(zj("date_u"))})'
                     f'+SUMIFS({wt("d_dg")},{wt("pt")},1,{wt("pi")},{i},{upto(wt("date_u"))}),2))'),
            'bal': f'=IF({n}="","",ROUND(N({c("open")})+{bill("截止")}-{cash}+{adj},2))',
            'od': (f'=IF({n}="","",ROUND(MAX(0,IF(开账日-1+{c("term_u")}<=截止,N({c("open")}),0)+{bill("(截止-" + c("term_u") + ")")}'
                   f'-({cash}-{adj})),2))'),
            'dg': (f'=IF({n}="","",ROUND({c("pool")}-SUMIFS({cg("amt_u")},{cg("dcus")},{i},{cg("ok")},1,{upto(cg("date_u"))})'
                   f'-SUMIFS({dg("incf")},{dg("cus_i")},{i},{dg("d_u")},">0",{upto(dg("d_u"))}),2))'),
            'wl': (f'=IF({n}="","",ROUND(N({c("wl0")})+SUMIFS({zj("wl")},{zj("pt")},1,{zj("pi")},{i},{upto(zj("date_u"))})'
                   f'+SUMIFS({wt("d_wl")},{wt("pt")},1,{wt("pi")},{i},{upto(wt("date_u"))}),2))'),
            'ninv': (f'=IF({n}="","",ROUND(N({c("inv0")})+SUMIFS({xs("amt_u")},{xs("cus_i")},{i},{xs("ok")},1,{xs("need_u")},1,'
                     f'{upto(xs("date_u"))})+SUMIFS({cg("amt_u")},{cg("dcus")},{i},{cg("dneed")},1,{upto(cg("date_u"))})'
                     f'+SUMIFS({dg("incf")},{dg("cus_i")},{i},{dg("need_u")},1,{dg("d_u")},">0",{upto(dg("d_u"))})'
                     f'-SUMIFS({xx("total")},{xx("party_i")},{i},{xx("use")},1,{upto(xx("date_u"))}),2))'),
        }
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${KH1}'
        nd = tr(c('need'))
        f['tip'] = codechain([
            (f'COUNTIF({rr("name")},{esc(tr(n))})>1', '名称重复（只认第一个）'),
            (f'AND({nd}<>"",{nd}<>"是",{nd}<>"否")', '要发票填 是 或 否（空着＝要）'),
            (f'AND({tr(c("term"))}<>"",OR(NOT(ISNUMBER({c("term")})),N({c("term")})<0))', '账期填天数（例如 30）'),
            (f'OR(AND({c("open")}<>"",NOT(ISNUMBER({c("open")}))),AND({c("dg0")}<>"",NOT(ISNUMBER({c("dg0")}))),'
             f'AND({c("wl0")}<>"",NOT(ISNUMBER({c("wl0")}))),AND({c("inv0")}<>"",NOT(ISNUMBER({c("inv0")}))))', '期初要填数字'),
            (wild(n), WILD_NOTE),
            (f'AND({c("inv_name")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', '注意：开票名称跟别的客户一样（发票只认第一个）'),
            (f'AND({c("inv_name")}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, KH_HIDDEN, {'nm_u': None, 'pool': MONEY, 'bal': MONEY, 'od': MONEY, 'dg': MONEY, 'wl': MONEY, 'ninv': MONEY})
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{KH1}')
    tip_rules(ws, C['tip'], R0, KH1)
    for k in KH_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{C["tip"]}{KH1}'
    print_to_last(ws, [C['name']], C['len'], C['tip'], KH1)
    cf_remind(ws, f'{C["od"]}{R0}:{C["od"]}{KH1}', f'N(${C["od"]}{R0})>0')
    cf_bad(ws, f'{C["dg"]}{R0}:{C["dg"]}{KH1}', f'N(${C["dg"]}{R0})<-0.005')


# ===================================================================== 供应商
def _gy(ws):
    C = GYc
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 供应商（录入本）', C['tip'])
    note(ws, '一个供应商一行（分销商、代理商、电脑城同行……），名称用平常记账的简称。开票名称＝发票上的全称：贴进来的进项发票按销方名称对供应商。'
             '默认发票：专票、普票、无票（空着＝专票）——采购的发票按这里带，决定成本和进项税怎么算；无票的不算未收票。账期（天）空着＝默认账期'
             '（当场付钱的填 0）。期初应付＝开账那天欠他的（预付填负数），期初往来款＝押金、借款等（他欠我们为正）。代购采购也算在这个供应商的货款里'
             '（我们欠他的钱一样要付）。右边灰格是到截止日期的应付、到期没付、往来款、未收票（自动）。', C['tip'], height=64)
    ws.freeze_panes = 'B4'
    for k, h in GY_SPEC:
        head(ws, 3, C[k], h, helper=k in GY_HIDDEN)
    ws.row_dimensions[3].height = 60
    widths(ws, {'A': 19, 'B': 26, 'C': 12, 'D': 13, 'E': 14, 'F': 13, 'G': 12, 'H': 9, 'I': 13, 'J': 18, 'K': 14, 'L': 12, 'M': 14,
                'N': 15, 'O': 36})
    for r in range(R0, GY1 + 1):
        for k in GY_INPUT:
            inp(ws, r, C[k], None, MONEY if k in ('open', 'wl0', 'inv0') else None)
    for i_, row_ in enumerate(SUPPLIERS):
        for k, v in zip(GY_INPUT, row_):
            if v is not None:
                ws[f'{C[k]}{R0 + i_}'] = v
    cg = lambda k: rng(CG, CGc[k], R0, CG1)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    wt = lambda k: rng(WT, WTc[k], R0, WT1)
    jx = lambda k: rng(JX, FPc[k], R0, JX1)
    upto = lambda rg: f'{rg},"<="&截止'
    for r in range(R0, GY1 + 1):
        n, i = f'{C["name"]}{r}', r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        bill = lambda d: f'SUMIFS({cg("amt_u")},{cg("sup_i")},{i},{cg("ok")},1,{cg("date_u")},"<="&{d})'
        cash = f'SUMIFS({zj("paid")},{zj("sup_i")},{i},{upto(zj("date_u"))})'
        adj = f'SUMIFS({wt("d_ap")},{wt("pt")},2,{wt("pi")},{i},{upto(wt("date_u"))})'
        f = {
            'nm_u': f'=IF({n}="","",IF({tr(c("inv_name"))}="",{tr(n)},{tr(c("inv_name"))}))',
            'need_u': f'=IF({tr(c("need"))}="","专票",{tr(c("need"))})',
            'term_u': f'=IF(AND(ISNUMBER({c("term")}),N({c("term")})>=0),{c("term")},供应商默认账期)',
            'len': f'=LEN({tr(n)})',
            'bal': f'=IF({n}="","",ROUND(N({c("open")})+{bill("截止")}-{cash}+{adj},2))',
            'od': (f'=IF({n}="","",ROUND(MAX(0,IF(开账日-1+{c("term_u")}<=截止,N({c("open")}),0)+{bill("(截止-" + c("term_u") + ")")}'
                   f'-({cash}-{adj})),2))'),
            'wl': (f'=IF({n}="","",ROUND(N({c("wl0")})+SUMIFS({zj("wl")},{zj("pt")},2,{zj("pi")},{i},{upto(zj("date_u"))})'
                   f'+SUMIFS({wt("d_wl")},{wt("pt")},2,{wt("pi")},{i},{upto(wt("date_u"))}),2))'),
            'ninv': (f'=IF({n}="","",ROUND(N({c("inv0")})+SUMIFS({cg("amt_u")},{cg("sup_i")},{i},{cg("ok")},1,{cg("need")},1,'
                     f'{upto(cg("date_u"))})-SUMIFS({jx("total")},{jx("party_i")},{i},{jx("use")},1,{upto(jx("date_u"))}),2))'),
        }
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${GY1}'
        nd = tr(c('need'))
        f['tip'] = codechain([
            (f'COUNTIF({rr("name")},{esc(tr(n))})>1', '名称重复（只认第一个）'),
            (f'AND({nd}<>"",{code_of(c("need"), KINDS)}=0)', '默认发票只选 专票、普票、无票（空着＝专票）'),
            (f'AND({tr(c("term"))}<>"",OR(NOT(ISNUMBER({c("term")})),N({c("term")})<0))', '账期填天数（例如 30）'),
            (f'OR(AND({c("open")}<>"",NOT(ISNUMBER({c("open")}))),AND({c("wl0")}<>"",NOT(ISNUMBER({c("wl0")}))),'
             f'AND({c("inv0")}<>"",NOT(ISNUMBER({c("inv0")}))))', '期初要填数字'),
            (wild(n), WILD_NOTE),
            (f'AND({c("inv_name")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', '注意：开票名称跟别的供应商一样（发票只认第一个）'),
            (f'AND({c("inv_name")}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, GY_HIDDEN, {'nm_u': None, 'need_u': None, 'bal': MONEY, 'od': MONEY, 'wl': MONEY, 'ninv': MONEY})
    dv(ws, KIND_TXT, f'{C["need"]}{R0}:{C["need"]}{GY1}')
    tip_rules(ws, C['tip'], R0, GY1)
    for k in GY_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{C["tip"]}{GY1}'
    print_to_last(ws, [C['name']], C['len'], C['tip'], GY1)
    cf_remind(ws, f'{C["od"]}{R0}:{C["od"]}{GY1}', f'N(${C["od"]}{R0})>0')
