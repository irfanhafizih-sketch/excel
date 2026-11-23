"""Build the A089 entry book (录入本): input tables, drop-down lists and the presets. Only a few formulas (2026-11-23, she asked for
them): 销售／购进 金额 (light green default = 数量 × 单价, 单价 blank = the price list, same rule as the report book) and the 资金台帐
余额 (each account's balance after the row; the last earlier row of the account is looked for in the ZJ_WIN rows above first, so
typing a row costs a few hundred comparisons). Everything else is worked out in the report book (报表本)."""
from openpyxl import Workbook
from ebase89 import *
import presets89 as P
import guide89

W_DATE = 12
W_DATE_CN = 16


def build_entry(presets=True):
    wb = Workbook()
    wb.remove(wb.active)
    sheets = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _lists(wb)
    _guide(sheets[GD])
    _base(sheets[JC], presets)
    _biz(sheets[SY], presets)
    _prod(sheets[SP], presets)
    _price(sheets[JG])
    _cus(sheets[KH])
    _person(sheets[RY], presets)
    _party(sheets[WL], presets)
    _qa(sheets[QA])
    _qk(sheets[QK])
    _qy(sheets[QY])
    _gj(sheets[GJ])
    _xs(sheets[XS])
    _zj(sheets[ZJ])
    _inv(sheets[JX], JX_SPEC, JXc, JX1, '进项发票', '每个商业收到的进项发票（厂家开给商业的），一张一行；报表本【发票汇总】按商业按月算进项、销项、上月留抵、剩余。')
    _inv(sheets[XX], XX_SPEC, XXc, XX1, '销项发票', '每个商业开出去的销项发票（商业开给客户的），一张一行。')
    _gz(sheets[GZ])
    _hb(sheets[HB])
    _tz(sheets[TZ])
    _fy(sheets[FY])
    _pd(sheets[PD])
    _rw(sheets[RW])
    _ls(sheets[LS])
    for ws in wb.worksheets:
        fit_widths(ws)
    return wb


def _lists(wb):
    add_list(wb, 'L_账户', JC, ACCc['name'], JR0, ACC1)
    add_list(wb, 'L_类别', JC, CATc['name'], JR0, CAT1)
    add_list(wb, 'L_事业部', JC, DEPTc['name'], JR0, DEPT1)
    add_list(wb, 'L_区域', JC, REGc['name'], JR0, REG1)
    add_list(wb, 'L_商业', SY, SYc['name'], R0, SY1)
    add_list(wb, 'L_商品', SP, SPc['name'], R0, SP1)
    add_list(wb, 'L_客户', KH, KHc['name'], R0, KH1)
    add_list(wb, 'L_人员', RY, RYc['name'], R0, RY1)
    add_list(wb, 'L_往来', WL, WLc['name'], R0, WL1)


def _guide(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, f'{CO} 药品代理商财务帐套 — 录入本使用说明', 'H')
    widths(ws, {'A': 4, 'B': 120})
    r = 3
    for kind, text in guide89.ENTRY_GUIDE:
        if kind == 'h':
            r += 1
            section(ws, r, text, 'A')
        else:
            c = ws.cell(r, 2, text)
            c.font, c.alignment = F_PLAIN, A_WRAP
            ws.row_dimensions[r].height = max(16, 16 * (len(text) // 70 + 1))
        r += 1


def _block_head(ws, col0, texts, row=4, sec=None):
    from openpyxl.utils import column_index_from_string as CI
    c0 = CI(col0)
    for i, t in enumerate(texts):
        head(ws, row, c0 + i, t)
    if sec:
        section(ws, 3, sec, col0)


def _base(ws, presets):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '基础资料', 'S')
    note(ws, '① 设置（开账日期一定要填）；② 资金账户（期初＝开账那天的余额）；③ 收支类别（类型决定资金台帐这一行记到哪里，见右边的说明）；'
             '④ 事业部（业务员归哪个事业部，提成比例＝区域提成）；⑤ 区域（客户在哪里，区域销售用）。下拉清单都从这里取，中间不要留空行。', 'S',
         height=44)
    ws.row_dimensions[4].height = 40
    _block_head(ws, 'A', ['项目', '设置'], sec='① 设置')
    for k in SET_KEYS:
        r = SET[k]
        plain(ws, r, 'A', SET_LABELS[k], wrap=True)
        ws.row_dimensions[r].height = 30
        fmt = DATE if k in ('open', 'asof') else (GEN if k == 'name' else '0')
        inp(ws, r, 'B', SET_DEFAULTS.get(k), fmt)
    if presets:
        ws[f'B{SET["name"]}'] = '天津市江明生物科技有限公司'
    _block_head(ws, 'D', ['账户名称★', '类型', '期初余额\n（开账那天）', '备注'], sec='② 资金账户')
    _block_head(ws, 'I', ['类别名称★', '类型★', '利润表项目\n（费用、其他收入填）', '备注'], sec='③ 收支类别')
    _block_head(ws, 'N', ['事业部★', '提成比例', '备注'], sec='④ 事业部')
    _block_head(ws, 'R', ['区域★', '备注'], sec='⑤ 区域')
    for r in range(JR0, ACC1 + 1):
        inp(ws, r, ACCc['name']); inp(ws, r, ACCc['type']); inp(ws, r, ACCc['open'], None, MONEY0); inp(ws, r, ACCc['note'])
    for r in range(JR0, CAT1 + 1):
        for k in ('name', 'type', 'item', 'note'):
            inp(ws, r, CATc[k])
    for r in range(JR0, DEPT1 + 1):
        inp(ws, r, DEPTc['name']); inp(ws, r, DEPTc['tc'], None, RATE); inp(ws, r, DEPTc['note'])
    for r in range(JR0, REG1 + 1):
        inp(ws, r, REGc['name']); inp(ws, r, REGc['note'])
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{JR0}:{ACCc["type"]}{ACC1}')
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{JR0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'{CATc["item"]}{JR0}:{CATc["item"]}{CAT1}')
    if presets:
        for i, (n, t, nt) in enumerate(P.ACCOUNTS):
            ws[f'{ACCc["name"]}{JR0 + i}'] = n; ws[f'{ACCc["type"]}{JR0 + i}'] = t
            if nt:
                ws[f'{ACCc["note"]}{JR0 + i}'] = nt
        for i, (n, t, it, nt) in enumerate(P.CATS):
            r = JR0 + i
            ws[f'{CATc["name"]}{r}'] = n; ws[f'{CATc["type"]}{r}'] = t
            if it:
                ws[f'{CATc["item"]}{r}'] = it
            if nt:
                ws[f'{CATc["note"]}{r}'] = nt
        for i, (n, tc, nt) in enumerate(P.DEPTS):
            r = JR0 + i
            ws[f'{DEPTc["name"]}{r}'] = n
            if tc is not None:
                ws[f'{DEPTc["tc"]}{r}'] = tc
            if nt:
                ws[f'{DEPTc["note"]}{r}'] = nt
        for i, n in enumerate(P.REGIONS):
            ws[f'{REGc["name"]}{JR0 + i}'] = n
    widths(ws, {'A': 46, 'B': 22, 'C': 2, 'D': 14, 'E': 10, 'F': 14, 'G': 20, 'H': 2, 'I': 16, 'J': 12, 'K': 14, 'L': 34,
                'M': 2, 'N': 10, 'O': 9, 'P': 22, 'Q': 2, 'R': 10, 'S': 16})
    # 类型 explanations under ①
    r0 = SET['safe'] + 3
    section(ws, r0, '收支类别的类型怎么记（资金台帐那一行）', 'A')
    for i, (t, s) in enumerate(guide89.CAT_TYPE_HELP):
        c = ws.cell(r0 + 1 + i, 1, f'{t}：{s}')
        c.font, c.alignment = F_NOTE, A_WRAP
        ws.merge_cells(start_row=r0 + 1 + i, start_column=1, end_row=r0 + 1 + i, end_column=2)
        ws.row_dimensions[r0 + 1 + i].height = 30
    ws.freeze_panes = 'A5'


def _biz(ws, presets):
    fm = {k: RATE for k in ('r1', 'r2', 'r3a', 'r3b', 'r4', 's_dj', 's_inv', 's_noinv', 'e_half')}
    fm.update(t3=MONEY0, paper=MONEY0, e_hi=MONEY0, e_mid=MONEY0)
    list_sheet(ws, SY_SPEC, SYc, SY1, '商业（过票公司、厂家直发、自营）',
               '过票商业：开单、开票、配送、代收货款，收过票费（她说明的收费方式先填好了，跟商业的费用单对不上就改费率；每月的实际费用单可以填在【商业费用】）。'
               '厂家直发：厂家直接发客户、客户回款给厂家、厂家把返利打回来（不进库存）。自营：自己公司的库存。业务员承担的比例用来算业务员的高开扣点。',
               {'name': 12, 'full': 26, 'type': 10, 'sup': 12, 'region': 8, 'r1': 8, 'b1': 12, 'r2': 8, 'b3': 16, 'r3a': 9,
                't3': 10, 'r3b': 9, 'r4': 9, 'paper': 9, 's_dj': 10, 's_inv': 10, 's_noinv': 10, 's_exp': 14, 'e_hi': 11,
                'e_mid': 11, 'e_half': 10, 'note': 50}, TAB_NAVY, fm, hdr_h=58)
    dv(ws, ','.join(SY_TYPES), f'{SYc["type"]}{R0}:{SYc["type"]}{SY1}')
    dv(ws, '=L_往来', f'{SYc["sup"]}{R0}:{SYc["sup"]}{SY1}', warn=True)
    dv(ws, '=L_区域', f'{SYc["region"]}{R0}:{SYc["region"]}{SY1}', warn=True)
    dv(ws, ','.join(B1_BASES), f'{SYc["b1"]}{R0}:{SYc["b1"]}{SY1}')
    dv(ws, ','.join(B3_BASES), f'{SYc["b3"]}{R0}:{SYc["b3"]}{SY1}')
    dv(ws, ','.join(EXP_RULES), f'{SYc["s_exp"]}{R0}:{SYc["s_exp"]}{SY1}')
    if presets:
        put_rows(ws, SYc, P.BIZ)


def _prod(ws, presets):
    fm = dict(cost=PRICE, dj=PRICE, gh=PRICE, retail=PRICE, pack=QTY0, safe=QTY0, code=TEXT)
    list_sheet(ws, SP_SPEC, SPc, SP1, '商品（价格表）',
               '进货价＝成本价，底价＝给业务员的结算价（底价以上是业务员的高开），供货价＝给客户的（销售单价空着就用它），零售价＝药店对外的。'
               '价格改了到【价格调整】加一行（起用日期以后用新价，以前的单子不变）。商品简称不能重复，各表都填简称。',
               {'code': 6, 'name': 24, 'gname': 24, 'spec': 22, 'unit': 6, 'pack': 7, 'maker': 22, 'sup': 12, 'cat': 7, 'cost': 9,
                'dj': 9, 'gh': 9, 'retail': 9, 'tc': 8, 'safe': 9, 'state': 8, 'note': 36}, TAB_NAVY, fm)
    dv(ws, '=L_往来', f'{SPc["sup"]}{R0}:{SPc["sup"]}{SP1}', warn=True)
    dv(ws, ','.join(SP_CATS), f'{SPc["cat"]}{R0}:{SPc["cat"]}{SP1}')
    dv(ws, ','.join(YESNO), f'{SPc["tc"]}{R0}:{SPc["tc"]}{SP1}')
    dv(ws, '在售,停售', f'{SPc["state"]}{R0}:{SPc["state"]}{SP1}')
    if presets:
        put_rows(ws, SPc, P.PRODUCTS)


def _price(ws):
    list_sheet(ws, JG_SPEC, JGc, JG1, '价格调整',
               '某个商品从哪天起换价：只填要改的价（空着的不变）。销售、购进按单子的日期取那天有效的价（起用日期 ≤ 那天、最近的一行）。',
               {'date': W_DATE, 'prod': 24, 'cost': 10, 'dj': 10, 'gh': 10, 'note': 40}, TAB_NAVY,
               dict(date=DATE, cost=PRICE, dj=PRICE, gh=PRICE))
    dv(ws, '=L_商品', f'{JGc["prod"]}{R0}:{JGc["prod"]}{JG1}', warn=True)


def _cus(ws):
    list_sheet(ws, KH_SPEC, KHc, KH1, '客户（开户）',
               '每天开户的客户加在这里（名称跟随货同行单一样，不能重复）。业务员＝这个客户归哪个业务员（销售没填业务员就用它）；默认结算：'
               '客户付款＝客户回款后才发业务员的高开，代收货款＝商业代收（当月发高开）。账期天数用来算超期没回款的。',
               {'name': 34, 'region': 8, 'sp': 10, 'biz': 10, 'settle': 11, 'ktype': 10, 'terms': 12, 'days': 8, 'odate': W_DATE,
                'contact': 16, 'addr': 26, 'note': 30}, TAB_GREEN, dict(odate=DATE, days='0'))
    dv(ws, '=L_区域', f'{KHc["region"]}{R0}:{KHc["region"]}{KH1}', warn=True)
    dv(ws, '=L_人员', f'{KHc["sp"]}{R0}:{KHc["sp"]}{KH1}', warn=True)
    dv(ws, '=L_商业', f'{KHc["biz"]}{R0}:{KHc["biz"]}{KH1}', warn=True)
    dv(ws, '客户付款,代收货款', f'{KHc["settle"]}{R0}:{KHc["settle"]}{KH1}')
    dv(ws, ','.join(KH_TYPES), f'{KHc["ktype"]}{R0}:{KHc["ktype"]}{KH1}', warn=True)


def _person(ws, presets):
    fm = dict(tc=RATE, base=MONEY0, sen=MONEY0, ins1=MONEY0, ins2=MONEY0, ins3=MONEY0, ins4=MONEY0, code=TEXT)
    list_sheet(ws, RY_SPEC, RYc, RY1, '人员（业务员、后勤、公司）',
               '业务员：高开返点＝公司代收货款，按底价结算后把高开（扣掉开票、快递的扣点）发给他；底价结算＝他自己收钱，交底价和过票费（承德）。'
               '类型“公司”＝公司开货、直营连锁（没有高开）。后勤的工资项目填在右边，【后勤工资】空着就用这些。编号或姓名都可以在销售里填。',
               {'code': 6, 'name': 10, 'dept': 8, 'rtype': 8, 'mode': 10, 'tc': 9, 'state': 7, 'post': 8, 'base': 10, 'sen': 9,
                'ins1': 9, 'ins2': 9, 'ins3': 9, 'ins4': 9, 'phone': 14, 'note': 34}, TAB_GREEN, fm)
    dv(ws, '=L_事业部', f'{RYc["dept"]}{R0}:{RYc["dept"]}{RY1}', warn=True)
    dv(ws, ','.join(RY_TYPES), f'{RYc["rtype"]}{R0}:{RYc["rtype"]}{RY1}')
    dv(ws, ','.join(SP_MODES), f'{RYc["mode"]}{R0}:{RYc["mode"]}{RY1}')
    dv(ws, '在职,离职', f'{RYc["state"]}{R0}:{RYc["state"]}{RY1}')
    if presets:
        put_rows(ws, RYc, P.PERSONS)


def _party(ws, presets):
    list_sheet(ws, WL_SPEC, WLc, WL1, '往来单位（厂家、代理、个人、借款方、股东）',
               '客户、商业、人员以外的往来对象：厂家（供应商）、交保证金的代理、个人、借款方（贷款、车贷）、股东。资金台帐的“对象”按 客户→商业→人员→往来单位 的顺序找名字，四张表的名字不要重复。',
               {'name': 16, 'wtype': 10, 'full': 34, 'contact': 18, 'note': 40}, TAB_GREEN)
    dv(ws, ','.join(WL_TYPES), f'{WLc["wtype"]}{R0}:{WLc["wtype"]}{WL1}')
    if presets:
        put_rows(ws, WLc, [dict(name=n, wtype=t, full=f, note=nt) for n, t, f, nt in P.SUPPLIERS])


def _qa(ws):
    list_sheet(ws, QA_SPEC, QAc, QA1, '期初应收（开账那天还没回款的）',
               '一笔一行（像销售一样填）。有业务员和商品数量的会算出底价、高开：这些高开算开账时欠业务员的（暂扣），回款那个月补发，'
               '所以【期初余额】的“应付高开提成”不要再填这一部分。只知道总数的填金额、欠款对象（例如商业）就可以。',
               {'date': W_DATE, 'doc': 10, 'biz': 10, 'obj': 30, 'sp': 9, 'prod': 22, 'qty': 8, 'price': 9, 'amt': 12, 'inv': 7,
                'settle': 10, 'dj': 8, 'note': 34}, TAB_PURPLE,
               dict(date=DATE, qty=QTY0, price=PRICE, amt=MONEY0, dj=PRICE))
    _sale_dv(ws, QAc, QA1, cus_key='obj')


def _qk(ws):
    list_sheet(ws, QK_SPEC, QKc, QK1, '期初库存（开账那天每个商业每个商品的数量）',
               '每个商业仓库的库存一行一个商品；单价空着按进货价。只知道金额、不知道数量的（例如自营的杂货）填在【期初余额】“库存商品（无数量）”。',
               {'biz': 12, 'prod': 26, 'qty': 10, 'price': 10, 'amt': 12, 'note': 40}, TAB_PURPLE,
               dict(qty=QTY0, price=PRICE, amt=MONEY0))
    dv(ws, '=L_商业', f'{QKc["biz"]}{R0}:{QKc["biz"]}{QK1}', warn=True)
    dv(ws, '=L_商品', f'{QKc["prod"]}{R0}:{QKc["prod"]}{QK1}', warn=True)


def _qy(ws):
    list_sheet(ws, QY_SPEC, QYc, QY1, '期初余额（应收账款、库存以外的）',
               '开账那天的余额，金额都填正数：预付货款、应收保证金、其他应收＝人家欠我们；应付货款、应付保证金、其他应付、借款、应付商业费用、'
               '应付高开提成、应付工资、应返红包＝我们欠人家。账户的期初填在基础资料，应收账款填在期初应收，库存填在期初库存。'
               '应付高开提成只填跟没回款的单子无关的（期初应收里有业务员的单子，高开自动算暂扣）。',
               {'item': 18, 'obj': 24, 'amt': 14, 'note': 60}, TAB_PURPLE, dict(amt=MONEY0))
    dv(ws, ','.join(QY_ITEMS), f'{QYc["item"]}{R0}:{QYc["item"]}{QY1}')


def _sale_dv(ws, cm, r1, cus_key):
    dv(ws, '=L_商业', f'{cm["biz"]}{R0}:{cm["biz"]}{r1}', warn=True)
    dv(ws, '=L_客户', f'{cm[cus_key]}{R0}:{cm[cus_key]}{r1}', warn=True)
    dv(ws, '=L_人员', f'{cm["sp"]}{R0}:{cm["sp"]}{r1}', warn=True)
    dv(ws, '=L_商品', f'{cm["prod"]}{R0}:{cm["prod"]}{r1}', warn=True)
    dv(ws, ','.join(YESNO), f'{cm["inv"]}{R0}:{cm["inv"]}{r1}')
    dv(ws, ','.join(SETTLES), f'{cm["settle"]}{R0}:{cm["settle"]}{r1}')


def _gj(ws):
    list_sheet(ws, GJ_SPEC, GJc, GJ1, '购进（厂家发到商业的货）',
               '一个商品一行：日期＝到货入库那天，入库商业＝货进了哪个商业的仓库（自己公司的填自营）。进货价空着按价格表（那天的进货价）；'
               '金额（淡绿）自动＝数量×进货价，跟实际不一样可以直接改。'
               '厂家直接发客户的（厂家直发）记在【销售】（商业选“张恒春直发”这种），这里不用记。开账以前的只算供应商进货统计。',
               {'date': W_DATE, 'doc': 10, 'sup': 12, 'prod': 24, 'qty': 9, 'price': 9, 'amt': 12, 'biz': 10, 'region': 8,
                'terms': 9, 'inv': 7, 'note': 34}, TAB_ORANGE,
               dict(date=DATE, qty=QTY0, price=PRICE, amt=MONEY0))
    dv(ws, '=L_往来', f'{GJc["sup"]}{R0}:{GJc["sup"]}{GJ1}', warn=True)
    dv(ws, '=L_商品', f'{GJc["prod"]}{R0}:{GJc["prod"]}{GJ1}', warn=True)
    dv(ws, '=L_商业', f'{GJc["biz"]}{R0}:{GJc["biz"]}{GJ1}', warn=True)
    dv(ws, '=L_区域', f'{GJc["region"]}{R0}:{GJc["region"]}{GJ1}', warn=True)
    dv(ws, '预付款,账期,现款,压批', f'{GJc["terms"]}{R0}:{GJc["terms"]}{GJ1}', warn=True)
    dv(ws, '已开,未开', f'{GJc["inv"]}{R0}:{GJc["inv"]}{GJ1}')
    for r in range(R0, GJ1 + 1):
        c = lambda k: f'{GJc[k]}{r}'
        dflt(ws, r, GJc['amt'], f'=IF(OR({c("qty")}&""="",{c("prod")}&""=""),"",IFERROR(ROUND({c("qty")}*IF(ISNUMBER({c("price")}),'
                                f'{c("price")},{price_expr("cost", c("prod"), c("date"))}),2),""))', MONEY0)


def _xs(ws):
    list_sheet(ws, XS_SPEC, XSc, XS1, '销售（随货同行单，一个商品一行）',
               '照随货同行单填：商业、客户、商品、数量、单价（空着按供货价）；金额（淡绿）自动＝数量×单价，跟单据不一样可以直接改。'
               '业务员空着用客户的；开票空着＝开票；结算空着：底价结算的业务员＝业务员结算，'
               '否则按客户的默认结算。快递费填在单据的任一行（按单据底价金额分担）。退货数量填负数；赠送、样品、调拨金额算 0；调拨填调入商业。',
               {'date': W_DATE, 'doc': 12, 'biz': 10, 'cus': 30, 'sp': 9, 'prod': 24, 'qty': 8, 'price': 9, 'amt': 11, 'inv': 6,
                'settle': 10, 'exp': 8, 'dj': 8, 'xtype': 7, 'tobiz': 10, 'note': 30}, TAB_ORANGE,
               dict(date=DATE, qty=QTY0, price=PRICE, amt=MONEY0, exp=MONEY0, dj=PRICE), note_h=64)
    _sale_dv(ws, XSc, XS1, cus_key='cus')
    dv(ws, ','.join(XS_TYPES), f'{XSc["xtype"]}{R0}:{XSc["xtype"]}{XS1}')
    dv(ws, '=L_商业', f'{XSc["tobiz"]}{R0}:{XSc["tobiz"]}{XS1}', warn=True)
    for r in range(R0, XS1 + 1):
        c = lambda k: f'{XSc[k]}{r}'
        free = ','.join(f'TRIM({c("xtype")})="{t}"' for t in ('赠送', '样品', '调拨'))
        dflt(ws, r, XSc['amt'], f'=IF(OR({c("qty")}&""="",{c("prod")}&""=""),"",IF(OR({free}),0,IFERROR(ROUND({c("qty")}*'
                                f'IF(ISNUMBER({c("price")}),{c("price")},{price_expr("gh", c("prod"), c("date"))}),2),"")))', MONEY0)


def _zj(ws):
    list_sheet(ws, ZJ_SPEC, ZJc, ZJ1, '资金台帐（所有账户收支混合登记，一笔一行）',
               '收入、支出填一边（退款记在同一个类别的另一边）。收支类别的类型决定记到哪里（基础资料右边有说明）：收货款、付货款、付商业费用、'
               '发高开提成、发工资、付返利红包、保证金、借款、往来款要填对象；内部转账填对方账户。K 列余额＝这个账户记到这一行的余额'
               '（期初＋到这一行为止的收入－支出，内部转账两边都算；开账以前的、有红字的行不算，空着）；按日期排的在报表本【资金日记账】。',
               {'date': W_DATE, 'acct': 11, 'memo': 40, 'inc': 12, 'out': 12, 'cat': 12, 'obj': 26, 'dept': 8, 'peer': 11, 'note': 24},
               TAB_ORANGE, dict(date=DATE, inc=MONEY0, out=MONEY0))
    dv(ws, '=L_账户', f'{ZJc["acct"]}{R0}:{ZJc["acct"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{ZJc["cat"]}{R0}:{ZJc["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_事业部', f'{ZJc["dept"]}{R0}:{ZJc["dept"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{ZJc["peer"]}{R0}:{ZJc["peer"]}{ZJ1}', warn=True)
    _zj_balance(ws)


def _zj_balance(ws):
    """K 余额 and the hidden helpers L..P (layout89.ZJB): every row only looks up the last earlier row of its account"""
    B = ZJB
    acc_names, acc_open = rng(JC, ACCc['name'], JR0, ACC1), rng(JC, ACCc['open'], JR0, ACC1)
    cat_names, cat_types = rng(JC, CATc['name'], JR0, CAT1), rng(JC, CATc['type'], JR0, CAT1)
    op = f"'{JC}'!$B${SET['open']}"
    openv = f'IF(ISNUMBER({op}),INT({op}),DATE(2026,1,1))'
    head(ws, 3, B['bal'], '余额\n（这个账户记到这一行）')
    for k, t in (('key', '账户键'), ('pkey', '对方键'), ('prow', '上一笔·本账户'), ('pprow', '上一笔·对方'), ('pbal', '对方余额')):
        head(ws, 3, B[k], t, helper=True)
        ws.column_dimensions[B[k]].hidden = True
    ws.column_dimensions[B['bal']].width = 14
    tx = lambda x: f'TRIM({x}&"")'
    isacc = lambda x: f'ISNUMBER(MATCH({esc(tx(x))},{acc_names},0))'
    L_, M_, K_, P_ = B['key'], B['pkey'], B['bal'], B['pbal']

    def prev_row(key, r):
        if r == R0:
            return '0'
        a = max(R0, r - ZJ_WIN)
        if a == R0:
            return f'IFERROR(LOOKUP(2,1/((${L_}${R0}:{L_}{r - 1}={key})+(${M_}${R0}:{M_}{r - 1}={key})),ROW(${L_}${R0}:{L_}{r - 1})),0)'
        win = f'LOOKUP(2,1/(({L_}{a}:{L_}{r - 1}={key})+({M_}{a}:{M_}{r - 1}={key})),ROW({L_}{a}:{L_}{r - 1}))'
        full = f'LOOKUP(2,1/((${L_}${R0}:{L_}{a - 1}={key})+(${M_}${R0}:{M_}{a - 1}={key})),ROW(${L_}${R0}:{L_}{a - 1}))'
        return f'IFERROR({win},IFERROR({full},0))'

    def prev_bal(key, prow, r):
        opening = f'N(IFERROR(INDEX({acc_open},MATCH({esc(key)},{acc_names},0)),0))'
        if r == R0:
            return opening
        i = f'{prow}-{R0 - 1}'
        return (f'IF({prow}=0,{opening},IF(INDEX(${L_}${R0}:{L_}{r - 1},{i})={key},INDEX(${K_}${R0}:{K_}{r - 1},{i}),'
                f'INDEX(${P_}${R0}:{P_}{r - 1},{i})))')

    for r in range(R0, ZJ1 + 1):
        z = lambda k: f'{ZJc[k]}{r}'
        d, a, inc, out, cat, peer = z('date'), z('acct'), z('inc'), z('out'), z('cat'), z('peer')
        key, pkey, prow, pprow = f'{L_}{r}', f'{M_}{r}', f'{B["prow"]}{r}', f'{B["pprow"]}{r}'
        ok = (f'AND(ISNUMBER({d}),INT(N({d}))>={openv},{isacc(a)},OR({inc}&""<>"",{out}&""<>""),OR({inc}&""="",{out}&""=""),'
              f'OR({inc}&""="",ISNUMBER({inc})),OR({out}&""="",ISNUMBER({out})))')
        helper(ws, r, L_, f'=IF({ok},{tx(a)},"")')
        ctype = f'IFERROR(TRIM(INDEX({cat_types},MATCH({esc(tx(cat))},{cat_names},0))&""),"")'
        helper(ws, r, M_, f'=IF({key}="","",IF(AND({ctype}="内部转账",{isacc(peer)},{tx(peer)}<>{key}),{tx(peer)},""))')
        helper(ws, r, B['prow'], f'=IF({key}="",0,{prev_row(key, r)})', '0')
        helper(ws, r, B['pprow'], f'=IF({pkey}="",0,{prev_row(pkey, r)})', '0')
        auto(ws, r, K_, f'=IF({key}="","",{prev_bal(key, prow, r)}+N({inc})-N({out}))', MONEY0)
        helper(ws, r, P_, f'=IF({pkey}="","",{prev_bal(pkey, pprow, r)}-N({inc})+N({out}))', MONEY0)
    ws.auto_filter.ref = f'A3:{K_}{ZJ1}'


def _inv(ws, spec, cm, r1, ttl, nt):
    list_sheet(ws, spec, cm, r1, ttl, nt, {'biz': 10, 'date': W_DATE, 'party': 30, 'no': 24, 'amt': 12, 'tax': 10, 'note': 30},
               TAB_ORANGE, dict(date=DATE, amt=MONEY0, tax=MONEY0, no=TEXT))
    dv(ws, '=L_商业', f'{cm["biz"]}{R0}:{cm["biz"]}{r1}', warn=True)


def _gz(ws):
    fm = {k: MONEY0 for k in ('base', 'sen', 'bonus', 'travel', 'oadd', 'ins1', 'ins2', 'ins3', 'ins4', 'adv', 'oded')}
    fm.update(month=TEXT, days='0.#')
    list_sheet(ws, GZ_SPEC, GZc, GZ1, '后勤工资（一人一月一行）',
               '月份写 2026-11；基本工资、工龄工资、养老、医疗、失业、大额医疗空着用【人员】的。实付＝应发－个人社保－扣预支－其他扣款（报表本算）；'
               '扣预支冲掉资金台帐里他借支的钱；发工资在资金台帐记“发工资”。业务员的高开返点、提成不在这里，报表本按销售自动算。',
               {'month': 9, 'name': 9, 'days': 7, 'base': 10, 'sen': 9, 'bonus': 11, 'travel': 9, 'oadd': 9, 'ins1': 8, 'ins2': 8,
                'ins3': 8, 'ins4': 8, 'adv': 9, 'oded': 9, 'note': 28}, TAB_ORANGE, fm)
    dv(ws, '=L_人员', f'{GZc["name"]}{R0}:{GZc["name"]}{GZ1}', warn=True)


def _hb(ws):
    list_sheet(ws, HB_SPEC, HBc, HB1, '返利红包（每月每个连锁应返的晒单红包）',
               '照微信群的红包截图：每月每个连锁一行（或一个商品一行），金额空着＝数量×红包单价。发红包在资金台帐记“发返利红包”（对象填这个客户），'
               '报表本【返利红包】算应返、已发、还没发。',
               {'month': 9, 'cus': 28, 'prod': 22, 'qty': 9, 'unit': 9, 'amt': 11, 'who': 10, 'policy': 40, 'note': 24}, TAB_ORANGE,
               dict(month=TEXT, qty=QTY0, unit=PRICE, amt=MONEY0))
    dv(ws, '=L_客户', f'{HBc["cus"]}{R0}:{HBc["cus"]}{HB1}', warn=True)
    dv(ws, '=L_商品', f'{HBc["prod"]}{R0}:{HBc["prod"]}{HB1}', warn=True)


def _tz(ws):
    list_sheet(ws, TZ_SPEC, TZc, TZ1, '往来调整（不经过账户的）',
               '客户折让（票折、让价：冲应收、减收入）；坏账核销（冲应收、记坏账损失）；业务员扣款／补发（少发／多发他的高开，例如客户不回款扣他的底价和费用）；'
               '商业费用调整（商业实际收的跟测算的差额，正数＝多收）；厂家返利（厂家欠我们的返利，冲货款、记营业返利）。金额填正数。',
               {'date': W_DATE, 'obj': 28, 'atype': 12, 'amt': 12, 'memo': 50}, TAB_ORANGE, dict(date=DATE, amt=MONEY0))
    dv(ws, ','.join(TZ_TYPES), f'{TZc["atype"]}{R0}:{TZc["atype"]}{TZ1}')


def _fy(ws):
    fm = {k: MONEY0 for k in FY_FEES}
    fm['month'] = TEXT
    list_sheet(ws, FY_SPEC, FYc, FY1, '商业费用（商业每月的费用单）',
               '每个商业每月一行，照商业的费用单填；有登记的月份按登记，没登记的月份按【商业】的费率测算（报表本【过票费用】两个都列，可以对）。',
               {'month': 9, 'biz': 10, 'f1': 11, 'f2': 10, 'f3': 10, 'f4': 10, 'f5': 10, 'f6': 10, 'f7': 10, 'note': 40}, TAB_ORANGE, fm)
    dv(ws, '=L_商业', f'{FYc["biz"]}{R0}:{FYc["biz"]}{FY1}', warn=True)


def _pd(ws):
    list_sheet(ws, PD_SPEC, PDc, PD1, '库存盘点（跟商业要的流向和库存）',
               '每月跟过票商业要的库存，一个商品一行；报表本【进销存】把帐上的库存跟这个比，有差就是销售、购进漏记或记错了。',
               {'date': W_DATE, 'biz': 10, 'prod': 26, 'qty': 10, 'note': 40}, TAB_ORANGE, dict(date=DATE, qty=QTY0))
    dv(ws, '=L_商业', f'{PDc["biz"]}{R0}:{PDc["biz"]}{PD1}', warn=True)
    dv(ws, '=L_商品', f'{PDc["prod"]}{R0}:{PDc["prod"]}{PD1}', warn=True)


def _rw(ws):
    list_sheet(ws, RW_SPEC, RWc, RW1, '任务目标（厂家任务、客户和业务员的任务、年计划）',
               '对象类型：公司（年计划：销售额、毛利、费用、利润）、厂家（进货额或数量，可以按区域）、事业部、业务员、客户、区域、商品（销售额或数量）。'
               '开账前已达成＝开账以前已经完成的（开账以后的报表本按销售、购进自动算）。',
               {'year': 7, 'otype': 9, 'obj': 26, 'region': 8, 'prod': 22, 'metric': 9, 'target': 13, 'pre': 13, 'policy': 40,
                'note': 20}, TAB_ORANGE, dict(year='0', target=MONEY0, pre=MONEY0))
    dv(ws, ','.join(RW_OTYPES), f'{RWc["otype"]}{R0}:{RWc["otype"]}{RW1}')
    dv(ws, ','.join(RW_METRICS), f'{RWc["metric"]}{R0}:{RWc["metric"]}{RW1}')
    dv(ws, '=L_区域', f'{RWc["region"]}{R0}:{RWc["region"]}{RW1}', warn=True)
    dv(ws, '=L_商品', f'{RWc["prod"]}{R0}:{RWc["prod"]}{RW1}', warn=True)


def _ls(ws):
    import plitems89 as RI
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '历史数据（开账以前的月份）', 'N')
    note(ws, '① 月度汇总：开账以前每个月的销售额、毛利、费用、利润（年度目标表用）。② 利润表开账前本年累计：开账那一年开账以前的合计（营业利润表的本年累计加上它）。'
             '③ 客户月度销售：开账以前每个客户每月的销售额（客户销售月报用）。开账以后的都按录入的算，不用填。', 'N', height=44)
    section(ws, 3, '① 月度汇总', 'A')
    section(ws, 3, '② 利润表开账前本年累计', 'H')
    section(ws, 3, '③ 客户月度销售', 'K')
    for i, t in enumerate(['年月★\n（2026-01）', '销售额', '毛利', '费用', '利润', '备注']):
        head(ws, 4, 1 + i, t)
    head(ws, 4, 'H', '项目'); head(ws, 4, 'I', '开账前本年累计')
    for i, t in enumerate(['客户★', '年月★', '销售额★', '备注']):
        head(ws, 4, 11 + i, t)
    ws.row_dimensions[4].height = 32
    for r in range(LS_M0, LS_M1 + 1):
        inp(ws, r, 'A', None, TEXT)
        for c in 'BCDE':
            inp(ws, r, c, None, MONEY0)
        inp(ws, r, 'F')
    for i, (key, label) in enumerate(RI.PL_HIST):
        r = LS_P0 + i
        plain(ws, r, 'H', label)
        inp(ws, r, 'I', None, MONEY0)
    for r in range(LS_K0, LS_K1 + 1):
        inp(ws, r, 'K'); inp(ws, r, 'L', None, TEXT); inp(ws, r, 'M', None, MONEY0); inp(ws, r, 'N')
    dv(ws, '=L_客户', f'K{LS_K0}:K{LS_K1}', warn=True)
    widths(ws, {'A': 10, 'B': 13, 'C': 13, 'D': 13, 'E': 13, 'F': 20, 'G': 2, 'H': 16, 'I': 14, 'J': 2, 'K': 30, 'L': 9, 'M': 13,
                'N': 20})
    ws.freeze_panes = 'A5'
