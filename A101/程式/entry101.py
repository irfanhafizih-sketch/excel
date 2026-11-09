"""Build A101-1_录入本.xlsx (entry book) for a grain and edible-oil trader (米粮、食用油；批发、零售，有库存):
基础资料 (settings, 仓库, 20 资金账户, 收支类别), 商品 (units and conversions, 期初库存), 客户, 供应商, 采购入库 (称重、扣水扣杂、
发票类型、运杂费), 销售出库, 库存调整 (盘点、损耗、调拨、其他出入库), 资金台帐 (every account mixed, running balance), 固定资产, and the two
invoice sheets that take the 电子税务局 export pasted as it is. The report book (A101-2) does the moving-average costing and all
reports for the dates picked on its 首页."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase101 import *
from calc101 import esc, tr, idx, kgw, pct, rate_of
from presets101 import *
import entry101b
import entry101c


class CheckedDict(dict):
    """a dict that refuses to overwrite a key (two defined names with the same name would silently clash)"""
    def __setitem__(self, k, v):
        assert k.lower() not in {x.lower() for x in self}, f'name {k} defined twice'
        super().__setitem__(k, v)

    def update(self, other):
        for k, v in other.items():
            self[k] = v


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC])
    _sp(s[SP])
    _pt(s[KH], 'kh')
    _pt(s[GY], 'gy')
    entry101b.build_cg(s[CG])
    entry101b.build_xs(s[XS])
    entry101b.build_tz(s[TZ])
    entry101c.build_zj(s[ZJ])
    entry101c.build_gd(s[GD])
    entry101c.build_fp(s[XX], '销项')
    entry101c.build_fp(s[JX], '进项')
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
    names.update({'仓库': rng(JC, WHc['name'], WH0, WH1), '账户': rng(JC, ACCc['name'], ACC0, ACC1),
                  '账户期初': rng(JC, ACCc['open'], ACC0, ACC1), '类别': rng(JC, CATc['name'], CAT0, CAT1),
                  '类别类型码': rng(JC, 'U', CAT0, CAT1), '类别项目码': rng(JC, 'V', CAT0, CAT1)})
    for k, n_ in (('name', '商品'), ('unit', '商品单位'), ('u2', '商品单位2'), ('u3', '商品单位3'), ('f2u', '商品换算2'),
                  ('f3u', '商品换算3'), ('kgb', '商品公斤'), ('rate_u', '商品税率'), ('pr_u', '商品售价'), ('wh0_i', '商品期初仓库'),
                  ('q0', '商品期初')):
        names[n_] = rng(SP, SPc[k], R0, SP1)
    for sh, p, r1 in ((KH, '客户', KH1), (GY, '供应商', GY1)):
        names[p] = rng(sh, PTc['name'], R0, r1)
        for k, n_ in (('nm_u', '开票名'), ('need_u', '要票'), ('term_u', '账期')):
            names[p + n_] = rng(sh, PTc[k], R0, r1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_仓库': dyn(JC, WHc['name'], WH0, WH1), 'L_商品': dyn(SP, SPc['name'], R0, SP1),
                  'L_客户': dyn(KH, PTc['name'], R0, KH1), 'L_供应商': dyn(GY, PTc['name'], R0, GY1)})
    low = [k.lower() for k in names]
    assert len(low) == len(set(low)), 'duplicate name'
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'P')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐）；截止日期空着＝今天（商品的当前库存、客户供应商的欠款和逾期算到这一天，'
             '要看月底的可以填月底那天，看完清空）。纳税人类型和税率：一般纳税人卖粮食、食用植物油 9%，买粮按发票类型抵扣（专票按票上的税额，'
             '农产品收购发票按买价×扣除率 9%）；小规模纳税人按征收率（现在 1%）、进项不抵扣。开账时的其他余额（应交税费、其他应收应付、借款、实收资本）'
             '填在下面，开账那天的资金、欠款、库存分别填在资金账户、客户、供应商、商品表的期初。仓库最多 10 个（只有一个就只填一个），'
             '资金账户最多 20 个。收支类别的「类型」决定资金台帐怎么算，「报表项目」决定进利润表哪一行（往来款进资产负债表哪一行）。', 'P', height=80)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 44, 'B': 18, 'C': 2, 'D': 14, 'E': 30, 'F': 14, 'G': 14, 'H': 22, 'I': 14, 'J': 30, 'K': 2, 'L': 13,
                'M': 11, 'N': 11, 'O': 34, 'P': 30})
    section(ws, 3, '设置', 'A')
    section(ws, 3, '仓库（最多 10 个）', 'D')
    section(ws, 16, '资金账户（最多 20 个）', 'D')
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
    b = lambda k: f'$B${SET[k]}'
    helpers = [f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))',
               f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())',
               f'=IF({tr(b("ttype"))}="小规模纳税人",0,1)',
               f'=IF(ISNUMBER({b("rate")}),{pct(b("rate"))},0.09)',
               f'=IF(ISNUMBER({b("zsl")}),{pct(b("zsl"))},0.01)',
               f'=IF(ISNUMBER({b("kcl")}),{pct(b("kcl"))},0.09)',
               f'=IF(ISNUMBER({b("term_c")}),{b("term_c")},30)',
               f'=IF(ISNUMBER({b("term_s")}),{b("term_s")},30)',
               f'=IF(AND(ISNUMBER({b("life")}),{b("life")}>0),{b("life")},60)',
               f'=IF(ISNUMBER({b("salv")}),{pct(b("salv"))},0.05)',
               f'=N({b("tax0")})', f'=N({b("orec0")})', f'=N({b("opay0")})', f'=N({b("loan0")})', f'=N({b("cap0")})']
    fmts = [DATE, DATE, INT, PCT1, PCT1, PCT1, INT, INT, INT, PCT1, MONEY, MONEY, MONEY, MONEY, MONEY]
    helper(ws, 4, HC, '自动（别改）')
    for i, (f, fm) in enumerate(zip(helpers, fmts)):
        helper(ws, 5 + i, HC, f, fm)
    plain(ws, 22, 'A', '设置的提示').font = F_TOTAL
    t_ = tr(b('ttype'))
    auto(ws, 23, 'A', codechain([
        (f'NOT(ISNUMBER({b("open")}))', '开账日期没填（先按 2026-01-01 算）'),
        (f'AND({t_}<>"",{t_}<>"一般纳税人",{t_}<>"小规模纳税人")', '纳税人类型只选 一般纳税人、小规模纳税人'),
        (f'OR(AND({b("rate")}<>"",NOT(ISNUMBER({b("rate")}))),AND({b("zsl")}<>"",NOT(ISNUMBER({b("zsl")}))),'
         f'AND({b("kcl")}<>"",NOT(ISNUMBER({b("kcl")}))))', '税率要填数字（9% 这样）'),
        (f'OR(AND(ISNUMBER({b("term_c")}),{b("term_c")}<0),AND(ISNUMBER({b("term_s")}),{b("term_s")}<0))', '账期填天数（0 或正数）'),
    ]))
    ws['A23'].alignment = A_WRAP
    tip_rules(ws, 'A', 23, 23)
    # 仓库
    heads(ws, 4, WHc['name'], ['仓库名称', '备注', '提示'], height=30)
    for i in range(WH0, WH1 + 1):
        p = WAREHOUSES[i - WH0] if i - WH0 < len(WAREHOUSES) else (None, None)
        inp(ws, i, WHc['name'], p[0])
        inp(ws, i, WHc['note'], p[1]).alignment = A_WRAP
        a = f'{WHc["name"]}{i}'
        auto(ws, i, WHc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${WHc["name"]}${WH0}:${WHc["name"]}${WH1},{esc(a)})>1', '仓库重复（只认第一个）'),
        ], empty_if=f'{a}=""'))
    tip_rules(ws, WHc['tip'], WH0, WH1)
    # 资金账户
    heads(ws, 17, ACCc['name'], ['账户名称', '类型', '期初余额（开账那天）', '账号', '备注', '当前余额\n（到截止日）', '提示'], height=36)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'type', 'open', 'no', 'note'], p):
            inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("date_u")},"<="&截止)'
                                f'-SUMIFS({zj("net")},{zj("peer_i")},{j},{zj("date_u")},"<="&截止),2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(a)})>1', '账户名称重复（台帐只算在第一个）'),
            (f'AND({ACCc["open"]}{i}<>"",NOT(ISNUMBER({ACCc["open"]}{i})))', '期初余额要填数字'),
            (f'{ACCc["type"]}{i}=""', '注意：类型没选'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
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
        # item code used: the typed one when it fits the type, otherwise the default of the type
        fits = lambda t: 'OR(' + ','.join(f'{chain}={v}' for v in ITEM_OK[t]) + ')'
        helper(ws, i, 'V', (f'=IF({u}=3,IF({fits(3)},{chain},{ITEM_DEFAULT[3]}),IF({u}=4,IF({fits(4)},{chain},{ITEM_DEFAULT[4]}),'
                            f'IF({u}=7,IF({fits(7)},{chain},{ITEM_DEFAULT[7]}),0)))'), INT)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},{esc(a)})>1', '类别重复（只认第一个）'),
            (f'{u}=0', '类型要选（收客户款、付供应商款、费用、其他收入、缴增值税、内部转账、往来款、购置资产）'),
            (f'AND({u}=3,{it}<>"",NOT({fits(3)}))', '费用的报表项目只选 销售费用、管理费用、财务费用、税金及附加、营业外支出、所得税费用'),
            (f'AND({u}=4,{it}<>"",NOT({fits(4)}))', '其他收入的报表项目只选 其他收入、营业外收入、财务费用（利息收入）'),
            (f'AND({u}=7,{it}<>"",NOT({fits(7)}))', '往来款的报表项目只选 其他应收款、其他应付款、借款、实收资本'),
            (f'AND({u}=3,{it}="")', '注意：报表项目没选，算管理费用'),
            (f'AND({u}=4,{it}="")', '注意：报表项目没选，算其他收入'),
            (f'AND({u}=7,{it}="")', '注意：报表项目没选，算其他应付款'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(item_names), f'{CATc["item"]}{CAT0}:{CATc["item"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    for c in (HC, 'U', 'V'):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 商品
def _sp(ws):
    C = SPc
    last = list_sheet(ws, SP_SPEC, C, SP_INPUT, SP_HIDDEN, SP1, f'{CO} · 商品（一个商品一行）',
                      '每个商品（不同品种、等级、规格分开）一行，名称要唯一，采购、销售、调整都选它。基本单位＝库存按什么算（散装的用公斤或斤，'
                      '袋装、桶装的用袋、桶）；别的单位填单位2、单位3和换算（例如基本单位「袋」、单位2「吨」、1 吨＝40 袋）。斤、公斤、吨之间不用填换算，'
                      '自动换（基本单位是重量单位时）。销售税率空着＝【基础资料】的默认税率（粮油 9%，小规模按征收率）。参考售价填了，销售出库的单价自动带'
                      '（按那一行的单位换算，可以改）。参考成本：库存是 0 还卖出去时，成本按这个算（空着＝按平均进价）。期初＝开账那天的库存数量（基本单位）'
                      '和成本金额，放在期初仓库（空着＝第一个仓库；在几个仓库的先放一个，开账那天做调拨）。右边灰格是到截止日期的库存数量和最近进价。'
                      '名称里不要有 * ? ~（可以用 × 代替 *）。',
                      {'code': 9, 'name': 20, 'cat': 8, 'spec': 12, 'unit': 11, 'u2': 7, 'f2': 10, 'u3': 7, 'f3': 10, 'rate': 8,
                       'price': 11, 'cost': 11, 'wh0': 10, 'q0': 12, 'v0': 13, 'note': 16, 'stock': 13, 'lastp': 12, 'tip': 40},
                      'C4', TAB_GRAY, note_h=80, hdr_h=60,
                      fmts={'f2': GEN, 'f3': GEN, 'rate': RATE, 'price': NUM4, 'cost': NUM4, 'q0': QTY3, 'v0': MONEY})
    cg = lambda k: rng(CG, CGc[k], R0, CG1)
    xs = lambda k: rng(XS, XSc[k], R0, XS1)
    tz = lambda k: rng(TZ, TZc[k], R0, TZ1)
    for r in range(R0, SP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        n, i = c('name'), r - R0 + 1
        f = {
            'len': f'=LEN({tr(n)})',
            'rate_u': f'=IF({tr(c("rate"))}="",IF(一般纳税人=1,默认税率,征收率),IF(ISNUMBER({rate_of(c("rate"))}),{rate_of(c("rate"))},0))',
            'kgb': f'={kgw(c("unit"))}',
            'wh0_i': f'=IF({tr(c("wh0"))}="",IF(INDEX(仓库,1)<>"",1,0),{idx(c("wh0"), "仓库")})',
            'f2u': f'=IF(AND({tr(c("u2"))}<>"",ISNUMBER({c("f2")})),IF({c("f2")}>0,{c("f2")},0),0)',
            'f3u': f'=IF(AND({tr(c("u3"))}<>"",ISNUMBER({c("f3")})),IF({c("f3")}>0,{c("f3")},0),0)',
            'pr_u': f'=IF(AND(ISNUMBER({c("price")}),{n}<>""),{c("price")},"")',
        }
        mvp = lambda sh: (f'{sh("prod_i")},{i},{sh("mv")},1,{sh("date_u")},"<="&截止')
        f['stock'] = (f'=IF({n}="","",ROUND(N({c("q0")})+SUMIFS({cg("bq")},{mvp(cg)})-SUMIFS({xs("bq")},{mvp(xs)})'
                      f'+SUMIFS({tz("dq")},{tz("prod_i")},{i},{tz("ok")},1,{tz("date_u")},"<="&截止),4))')
        lk = f'_xlfn.MAXIFS({cg("key")},{cg("prod_i")},{i},{cg("mv")},1,{cg("bq")},">0",{cg("date_u")},"<="&截止)'
        f['lastp'] = (f'=IF({n}="","",IF({lk}=0,"",ROUND(SUMIFS({cg("amt_u")},{cg("key")},{lk})/SUMIFS({cg("bq")},{cg("key")},{lk}),4)))')
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${SP1}'
        unit_t, u2t, u3t = tr(c('unit')), tr(c('u2')), tr(c('u3'))
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF({rr("name")},{esc(n)})>1', '商品名称重复（只认第一个）'),
            (f'{unit_t}=""', '基本单位没填（库存按什么单位算）'),
            (f'AND({u2t}<>"",NOT(AND(ISNUMBER({c("f2")}),N({c("f2")})>0)))', '单位2要填换算（1 单位2＝几个基本单位）'),
            (f'AND({u3t}<>"",NOT(AND(ISNUMBER({c("f3")}),N({c("f3")})>0)))', '单位3要填换算（1 单位3＝几个基本单位）'),
            (f'OR(AND({u2t}<>"",{u2t}={unit_t}),AND({u3t}<>"",OR({u3t}={unit_t},{u3t}={u2t})))', '单位重复了'),
            (f'AND({tr(c("rate"))}<>"",NOT(ISNUMBER({rate_of(c("rate"))})))', '销售税率要填数字（9% 这样）'),
            (f'AND({tr(c("wh0"))}<>"",{c("wh0_i")}=0)', '期初仓库不在【基础资料】的仓库表'),
            (f'AND({c("q0")}<>"",NOT(ISNUMBER({c("q0")})))', '期初数量要填数字'),
            (f'AND({c("v0")}<>"",NOT(ISNUMBER({c("v0")})))', '期初金额要填数字'),
            (f'AND(N({c("q0")})<>0,{c("v0")}="")', '注意：有期初数量没填期初金额（成本按 0 算）'),
            (f'AND(N({c("q0")})=0,N({c("v0")})<>0)', '注意：期初数量是 0 却有期初金额'),
            (f'AND(ISNUMBER({c("stock")}),N({c("stock")})<-0.00005)', '注意：当前库存是负数（卖的比买的多：采购漏记了，或者单位填错了）'),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, SP_HIDDEN, {'rate_u': RATE, 'stock': QTY3, 'lastp': NUM4, 'kgb': GEN, 'f2u': GEN, 'f3u': GEN, 'pr_u': GEN})
    finish(ws, C, SP_HIDDEN, C['tip'], SP1, last)
    print_to_last(ws, [C['name']], C['len'], last, SP1)
    dv(ws, PROD_CATS, f'{C["cat"]}{R0}:{C["cat"]}{SP1}', stop=False)
    for k in ('unit', 'u2', 'u3'):
        dv(ws, UNITS, f'{C[k]}{R0}:{C[k]}{SP1}', stop=False)
    dv(ws, '=L_仓库', f'{C["wh0"]}{R0}:{C["wh0"]}{SP1}')
    dv(ws, '9%,13%,6%,1%,0%', f'{C["rate"]}{R0}:{C["rate"]}{SP1}', stop=False)


# ===================================================================== 客户、供应商
def _pt(ws, kind):
    kh = kind == 'kh'
    C = PTc
    r1 = KH1 if kh else GY1
    who = '客户' if kh else '供应商'
    heads_ = dict(PT_SPEC)
    heads_.update({'name': f'{who}名称（简称）★',
                   'need': '要发票\n（是；空＝不要）' if kh else '默认发票类型\n（空＝无票）',
                   'open': '期初应收\n（开账时欠我们的）' if kh else '期初应付\n（开账时我们欠他的）',
                   'inv0': '期初未开票\n（开账前的、票还没开）' if kh else '期初未收票\n（开账前的、票还没来）',
                   'bal': '当前应收\n（到截止日；负数＝预收）' if kh else '当前应付\n（到截止日；负数＝预付）',
                   'od': '其中逾期\n（过了账期没收）' if kh else '其中到期没付\n（过了账期）',
                   'ninv': '未开票\n（负数＝多开了）' if kh else '未收票\n（负数＝多收了）'})
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · {who}（录入本）', C['tip'])
    if kh:
        txt = ('一个客户一行，名称用平常记账的简称（销售出库、资金台帐都用它）。开票名称＝发票上的全称：贴进来的销项发票按购方名称对客户，'
               '先对开票名称、再对简称、再看全称里有没有简称。要发票：要开票的选「是」（空着＝不要）——销售出库的「要发票」空着就按这里，'
               '不要的不算未开票。账期（天）空着＝【基础资料】的客户默认账期。期初应收、期初未开票＝开账那天的数（预收填负数）。'
               '右边灰格是到截止日期的应收、逾期、未开票（自动）。')
    else:
        txt = ('一个供应商一行（农户、合作社、米面厂、油厂、物流……），名称用平常记账的简称。开票名称＝发票上的全称（农产品收购发票上是农户的姓名）：'
               '贴进来的进项发票按销方名称对供应商。默认发票类型：专票、农产品收购发票、普票、无票（空着＝无票）——采购入库的发票类型按这里带，'
               '决定成本和进项税怎么算；无票的不算未收票。账期（天）空着＝【基础资料】的供应商默认账期（当场付钱的填 0）。'
               '期初应付、期初未收票＝开账那天的数（预付填负数）。右边灰格是到截止日期的应付、到期没付、未收票（自动）。')
    note(ws, txt, C['tip'], height=64)
    ws.freeze_panes = 'B4'
    for k, h in PT_SPEC:
        head(ws, 3, C[k], heads_[k], helper=k in PT_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {'A': 16, 'B': 8, 'C': 28, 'D': 12, 'E': 9, 'F': 14, 'G': 14, 'H': 10, 'I': 13, 'J': 18, 'K': 14, 'L': 14, 'M': 14,
                'N': 36})
    for r in range(R0, r1 + 1):
        for k in PT_INPUT:
            inp(ws, r, C[k], None, MONEY if k in ('open', 'inv0') else None)
    pre = PRE_CUS if kh else PRE_SUP
    for i_, row_ in enumerate(pre):
        for k, v in zip(PT_INPUT, row_):
            if v is not None:
                ws[f'{C[k]}{R0 + i_}'] = v
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    zj = lambda k: S(ZJ, ZJc, k, ZJ1)
    for r in range(R0, r1 + 1):
        n, i = f'{C["name"]}{r}', r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        if kh:
            x = lambda k: S(XS, XSc, k, XS1)
            bill = lambda d: f'SUMIFS({x("amt_u")},{x("cus_i")},{i},{x("ok")},1,{x("date_u")},"<="&{d})'
            need = f'SUMIFS({x("amt_u")},{x("cus_i")},{i},{x("ok")},1,{x("need_u")},1,{x("date_u")},"<="&截止)'
            cash = f'SUMIFS({zj("recv")},{zj("cus_i")},{i},{zj("date_u")},"<="&截止)'
            F, F1 = XX, XX1
        else:
            x = lambda k: S(CG, CGc, k, CG1)
            bill = lambda d: (f'(SUMIFS({x("own")},{x("sup_i")},{i},{x("date_u")},"<="&{d})'
                              f'+SUMIFS({x("oth")},{x("fpu")},{i},{x("date_u")},"<="&{d}))')
            need = f'SUMIFS({x("amt_u")},{x("sup_i")},{i},{x("need")},1,{x("date_u")},"<="&截止)'
            cash = f'SUMIFS({zj("paid")},{zj("sup_i")},{i},{zj("date_u")},"<="&截止)'
            F, F1 = JX, JX1
        inv = f'SUMIFS({S(F, FPc, "total", F1)},{S(F, FPc, "party_i", F1)},{i},{S(F, FPc, "use", F1)},1,{S(F, FPc, "date_u", F1)},"<="&截止)'
        auto(ws, r, C['bal'], f'=IF({n}="","",ROUND(N({c("open")})+{bill("截止")}-{cash},2))', MONEY)
        due = f'(截止-{c("term_u")})'
        auto(ws, r, C['od'], (f'=IF({n}="","",ROUND(MAX(0,IF(开账日-1+{c("term_u")}<=截止,N({c("open")}),0)+{bill(due)}'
                              f'-{cash}),2))'), MONEY)
        auto(ws, r, C['ninv'], f'=IF({n}="","",ROUND(N({c("inv0")})+{need}-{inv},2))', MONEY)
        helper(ws, r, C['nm_u'], f'=IF({n}="","",IF({tr(c("inv_name"))}="",{tr(n)},{tr(c("inv_name"))}))', None)
        if kh:
            helper(ws, r, C['need_u'], f'=IF({tr(c("need"))}="是",1,0)', INT)
        else:
            helper(ws, r, C['need_u'], f'=IF({tr(c("need"))}="","无票",{tr(c("need"))})', None)
        helper(ws, r, C['term_u'], f'=IF(AND(ISNUMBER({c("term")}),N({c("term")})>=0),{c("term")},{"客户默认账期" if kh else "供应商默认账期"})', INT)
        helper(ws, r, C['len'], f'=LEN({tr(n)})', INT)
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${r1}'
        nd = tr(c('need'))
        need_chk = ((f'AND({nd}<>"",{nd}<>"是",{nd}<>"否")', '要发票选「是」（空着＝不要）') if kh else
                    (f'AND({nd}<>"",{code_of(c("need"), KINDS)}=0)', '默认发票类型只选 专票、农产品收购发票、普票、无票'))
        auto(ws, r, C['tip'], codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF({rr("name")},{esc(n)})>1', '名称重复（只认第一个）'),
            need_chk,
            (f'AND({tr(c("term"))}<>"",OR(NOT(ISNUMBER({c("term")})),N({c("term")})<0))', '账期填天数（例如 30）'),
            (f'AND({c("open")}<>"",NOT(ISNUMBER({c("open")})))', '期初要填数字'),
            (f'AND({c("inv_name")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', f'注意：开票名称跟别的{who}一样（发票只认第一个）'),
            (f'AND({c("inv_name")}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
        ], empty_if=f'{n}=""'))
    if kh:
        dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{r1}')
        dv(ws, CUS_KINDS, f'{C["kind"]}{R0}:{C["kind"]}{r1}', stop=False)
    else:
        dv(ws, KIND_TXT, f'{C["need"]}{R0}:{C["need"]}{r1}')
        dv(ws, SUP_KINDS, f'{C["kind"]}{R0}:{C["kind"]}{r1}', stop=False)
    tip_rules(ws, C['tip'], R0, r1)
    for k in PT_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
    print_to_last(ws, [C['name']], C['len'], C['tip'], r1)


PRE_CUS = CUSTOMERS
PRE_SUP = SUPPLIERS
