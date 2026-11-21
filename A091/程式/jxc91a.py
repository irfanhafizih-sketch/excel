"""A091 book 1 (进销存): the input sheets — 使用说明 is written by guide91 — 基础资料, 供应商, 往来单位, 期初库存, 入库明细, 供应商发货,
出库, 销售管理. No formulas in them except the grey reference columns of 出库 and 销售管理 (they read 出库计算 / 批次计算 row by row)."""
from base91 import *
import presets91 as P

B1 = 1


def R(sheet, key, cmap, r1):
    return loc(sheet, cmap[key], R0, r1)


def rk(key):
    return R(RK, key, RKc, RK1)


def ck(key):
    return R(CK, key, CKc, CK1)


def xg(key):
    return R(XG, key, XGc, XG1)


# ===================================================================== 基础资料
def build_jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '基础资料（开始用以前填好；煤种、运输平台以后可以随时加）', 'N')
    note(ws, '①设置：公司名称、发站、开账日期、税率、站台服务费单价、平台默认服务费率、火车运费和站台服务费付给谁。②煤种：入库、出库、'
             '库存日报按这个分（以后有别的煤种直接往下加）。③运输平台：入库明细「运输平台」选这里的名字；服务费率是平台收的（7.3% 只是'
             '卡一车的，别的平台填自己的）；结算单位是付运费、开运费发票的往来单位（空＝同名）。④结算单价类别是固定的四种。', 'N', height=60)
    for col_, t in (('A', '① 设置'), ('D', '② 煤种'), ('G', '③ 运输平台'), ('L', '④ 结算单价类别（固定）')):
        section(ws, 3, t, col_)
    heads_at(ws, 4, [('A', '项目'), ('B', '内容'), ('D', '煤种名称'), ('E', '备注'), ('G', '平台名称'), ('H', '服务费率'),
                     ('I', '结算单位\n（往来单位；空＝同名）'), ('J', '备注'), ('L', '类别'), ('M', '单价含不含税'), ('N', '含不含运费')],
             height=34)
    fm = {'date': DATE_CN, 'pct': RATEF, 'money': '#,##0.00'}
    for k in SET_KEYS:
        r = SET[k]
        plain(ws, r, 'A', SET_LABELS[k], wrap=True)
        v = P.SETTINGS.get(k)
        inp(ws, r, 'B', v, fm.get(SET_FMT.get(k)))
        ws.row_dimensions[r].height = 30
    nm('公司名', f"'{JC}'!$B${SET['name']}", B1)
    nm('发站', f"'{JC}'!$B${SET['station']}", B1)
    nm('开账日', f"'{JC}'!$B${SET['open']}", B1)
    nm('税率', f"'{JC}'!$B${SET['vat']}", B1)
    nm('站台单价', f"'{JC}'!$B${SET['stfee']}", B1)
    nm('默认费率', f"'{JC}'!$B${SET['rate']}", B1)
    nm('铁路单位', f"'{JC}'!$B${SET['railto']}", B1)
    nm('站台单位', f"'{JC}'!$B${SET['stto']}", B1)
    nm('损耗提醒', f"'{JC}'!$B${SET['lossw']}", B1)
    for i in range(N_MZ):
        r = JR0 + i
        inp(ws, r, 'D', P.KINDS[i][0] if i < len(P.KINDS) else None)
        inp(ws, r, 'E', P.KINDS[i][1] if i < len(P.KINDS) and P.KINDS[i][1] else None)
    for i in range(N_PT):
        r = JR0 + i
        pl = P.PLATFORMS[i] if i < len(P.PLATFORMS) else (None, None, None, None)
        inp(ws, r, 'G', pl[0])
        inp(ws, r, 'H', pl[1], RATEF)
        inp(ws, r, 'I', pl[2] or None)
        inp(ws, r, 'J', pl[3] or None)
    desc = {'含税': ('含税', '不含运费（汽运运费另付）'), '含税到场': ('含税', '含运费（送到站台的价）'),
            '不含税': ('不含税（×1＋税率）', '不含运费'), '不含税到场': ('不含税（×1＋税率）', '含运费')}
    for i, t in enumerate(CT_TYPES):
        r = JR0 + i
        plain(ws, r, 'L', t)
        plain(ws, r, 'M', desc[t][0])
        plain(ws, r, 'N', desc[t][1])
    nm('煤种名', loc(JC, 'D', JR0, MZ1), B1)
    nm('平台名', loc(JC, 'G', JR0, PT1), B1)
    widths(ws, {'A': 46, 'B': 26, 'C': 2, 'D': 12, 'E': 16, 'F': 2, 'G': 12, 'H': 10, 'I': 16, 'J': 26, 'K': 2, 'L': 12, 'M': 18,
                'N': 22})
    ws.freeze_panes = 'A5'
    dv(ws, '=L_往来', f'B{SET["railto"]}:B{SET["stto"]}', warn=True)
    dv(ws, '=L_往来', f'I{JR0}:I{PT1}', warn=True)


# ===================================================================== 供应商（煤源 = 库存品种）
def build_gy(ws):
    list_sheet(ws, GY_SPEC, GYc, GY1, '供应商（煤源）：入库明细、出库填的供应商名字，库存、成本、进销存汇总都按这个分',
               '一个煤源一行（例：赵石畔华恒、景川白家海则），名字要跟入库明细的「供应商」一样。结算单位＝付煤款、对账、开发票的往来单位'
               '（空＝同名；几个煤源是同一家的，结算单位填那一家，比如都填「华恒」，往来单位表要有那一家）。结算单价类别、结算数量按：入库明细'
               '那一行空着就用这里的（结算数量默认按矿发净重）。热卡、硫、灰：入库、出库没填的时候显示这个。',
               {'name': 18, 'kind': 9, 'party': 16, 'place': 14, 'ct': 12, 'rule': 14, 'heat': 8, 's': 7, 'ash': 7, 'state': 8,
                'note': 30}, TAB_BLUE)
    dv(ws, '=L_煤种', f'{GYc["kind"]}{R0}:{GYc["kind"]}{GY1}', warn=True)
    dv(ws, '=L_往来', f'{GYc["party"]}{R0}:{GYc["party"]}{GY1}', warn=True)
    dv(ws, ','.join(CT_TYPES), f'{GYc["ct"]}{R0}:{GYc["ct"]}{GY1}')
    dv(ws, ','.join(QTY_RULES), f'{GYc["rule"]}{R0}:{GYc["rule"]}{GY1}')
    dv(ws, '在用,停用', f'{GYc["state"]}{R0}:{GYc["state"]}{GY1}')
    nm('供应商名', R(GY, 'name', GYc, GY1), B1)


# ===================================================================== 往来单位
def build_wl(ws):
    list_sheet(ws, WL_SPEC, WLc, WL1, '往来单位：客户（收货单位）、供应商的结算单位、运输平台、铁路、站台…都在这里',
               '一个单位一行，名字各表都填这个（资金台帐的往来单位下拉清单也是这张表）。类型：客户＝收货单位（应收），其他的按应付、预付算。'
               '开票名称：发票上的全称（电子税务局导出的销方、购方名称按这个认；空＝按名称认）。账期：客户的应收超过几天算超期。',
               {'name': 20, 'wtype': 14, 'inv': 32, 'days': 9, 'contact': 18, 'note': 34}, TAB_BLUE)
    dv(ws, ','.join(WL_TYPES), f'{WLc["wtype"]}{R0}:{WLc["wtype"]}{WL1}')
    put_rows(ws, WLc, [dict(zip(['name', 'wtype', 'inv', 'days', 'contact', 'note'], p)) for p in P.PARTIES])
    nm('往来名', R(WL, 'name', WLc, WL1), B1)


# ===================================================================== 期初库存
def build_qk(ws):
    list_sheet(ws, QK_SPEC, QKc, QK1, '期初库存：开账那天站台上每个供应商的煤（含税）',
               '开账日期那天还在站台上的煤，一个供应商一行：数量、含税单价（或含税金额）、运费（汽运运费，含税）。以后的库存、成本就从这里接着算。',
               {'name': 18, 'qty': 12, 'price': 11, 'amt': 14, 'fprice': 11, 'famt': 13, 'heat': 8, 's': 7, 'ash': 7, 'note': 34},
               TAB_BLUE, fmts={'qty': QTYIN, 'price': QTYIN, 'amt': MONEY0, 'fprice': QTYIN, 'famt': MONEY0})
    dv(ws, '=L_供应商', f'{QKc["name"]}{R0}:{QKc["name"]}{QK1}', warn=True)


# ===================================================================== 入库明细（一车一行）
def build_rk(ws):
    # the big table: header styled, data cells left plain (24,000 rows × 25 columns of styled empty cells would make the book heavy);
    # borders and problem colours come from conditional formatting
    ws.sheet_properties.tabColor = TAB_ORANGE
    last = RKc['place']
    title(ws, '入库明细：一车一行（照「2026-11月份」的栏位；平台、系统导出的可以整块贴）', last)
    note(ws, '每天把系统导出的到场数据贴在下面（运单编号～过毛时间），再填（或一起贴）硫、发热量、结算单价类别、结算单价、运费单价、运输平台、'
             '含税总运费。空着的格子自动算：到场日期＝过毛时间那天；结算数量＝矿发净重（供应商表可以改成站收）；结算金额＝结算单价×结算数量'
             '（不含税的×1.13）；含税总运费空着＝运费单价×吨×(1＋平台服务费率) 估算。库存按站收净重算。一行出问题会标颜色：红＝这一车不算'
             '（问题清单列出来），橙＝注意，灰字＝开账以前（只算供应商对账）。这张表不放公式，录入不会卡。', last, height=62)
    ws.freeze_panes = 'C4'
    for k, h in RK_SPEC:
        head(ws, 3, RKc[k], h)
    ws.row_dimensions[3].height = 46
    widths(ws, {RKc['no']: 19, RKc['sup']: 15, RKc['recv']: 8, RKc['kind']: 8, RKc['plate']: 10, RKc['fw']: 9, RKc['gw']: 9,
                RKc['diff']: 8, RKc['time']: 19, RKc['date']: 12, RKc['s']: 6, RKc['heat']: 8, RKc['ct']: 10, RKc['price']: 9,
                RKc['sq']: 10, RKc['amt']: 12, RKc['fprice']: 8, RKc['plat']: 9, RKc['frt']: 11, RKc['note']: 16, RKc['ash']: 6,
                RKc['rate']: 9, RKc['fstate']: 16, RKc['fdate']: 11, RKc['place']: 12})
    ws.auto_filter.ref = f'A3:{last}{RK1}'
    for k in ('date', 'fdate'):
        ws.column_dimensions[RKc[k]].number_format = 'yyyy-mm-dd'
    dv(ws, '=L_供应商', f'{RKc["sup"]}{R0}:{RKc["sup"]}{RK1}', warn=True)
    dv(ws, '=L_煤种', f'{RKc["kind"]}{R0}:{RKc["kind"]}{RK1}', warn=True)
    dv(ws, ','.join(CT_TYPES), f'{RKc["ct"]}{R0}:{RKc["ct"]}{RK1}')
    dv(ws, '=L_平台', f'{RKc["plat"]}{R0}:{RKc["plat"]}{RK1}', warn=True)
    nm('入库区', f"'{RK}'!$A${R0}:${last}${RK1}", B1)


def rk_marks(ws):
    """colours of the 入库明细 rows from 入库计算 (pc): red = not counted, orange = 注意, grey = 开账以前"""
    last = RKc['place']
    pcref = f"'{RKJ}'!$I{D0}"
    s = Side(style='thin', color='FFBFBFBF')
    rng_ = f'A{R0}:{last}{RK1}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'AND({pcref}>0,{pcref}<50)'], fill=BAD_FILL, font=BAD_FONT,
                                                    border=Border(left=s, right=s, top=s, bottom=s), stopIfTrue=True))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{pcref}>=50'], fill=FILL_REMIND, font=FONT_REMIND,
                                                    border=Border(left=s, right=s, top=s, bottom=s), stopIfTrue=True))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{pcref}=-1'], font=Font(color='FF808080'),
                                                    border=Border(left=s, right=s, top=s, bottom=s), stopIfTrue=True))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'COUNTA($A{R0}:${last}{R0})>0'],
                                                    border=Border(left=s, right=s, top=s, bottom=s)))


# ===================================================================== 供应商发货
def build_fh(ws):
    list_sheet(ws, FH_SPEC, FHc, FH1, '供应商发货：供应商报的每天发了几车（拿来跟到场的核对，可以不填）',
               '供应商每天报的发货车数、吨数（按发货日期）。【供应商对账】②按发货日期列出：报的车数、当天到、第二天到、第三天以后到、还没到的。'
               '到场的车按运单编号里的日期（或入库明细「发货日期」）算是哪天发的。',
               {'date': 13, 'sup': 18, 'cars': 8, 'tons': 11, 'note': 36}, TAB_ORANGE,
               fmts={'date': DATE_CN, 'tons': QTYIN})
    dv(ws, '=L_供应商', f'{FHc["sup"]}{R0}:{FHc["sup"]}{FH1}', warn=True)


# ===================================================================== 出库（照她的出库格式）
def build_ck(ws, ctx):
    last = CKc['tip']
    list_sheet(ws, CK_SPEC, CKc, CK1, '出库：照「杨虎台站台出库汇总表」的格式，一列火车（或一批拉走的）一块',
               '一列火车一块：第一行填出库日期（铺煤）、发运日期、收货单位、到站／列次、销售合同单价（含税），下面几行只填供应商、数量（跟原来合并'
               '储存格一样，空着＝同一列）。换一列火车：填新的到站／列次（或换一个出库日期）。单价、金额、运费是自动的：每个供应商按移动加权平均算'
               '含税单位成本（入库单价已经含税，运费按平台收的含税总运费）。出库类型：空＝销售；调出＝按成本记给收货单位；损耗＝成本记库存损耗'
               '（盘亏、前期已用）。结算（轨道衡、结算单价）填在【销售管理】。', {}, TAB_ORANGE,
               fmts={'date': DATE_CN, 'ship': DATE_CN, 'qty': QTYIN, 'ctr': QTYIN}, auto_keys=CK_AUTO, note_h=66)
    widths(ws, {CKc['date']: 15, CKc['ship']: 14, CKc['sup']: 15, CKc['kind']: 7, CKc['cus']: 12, CKc['lie']: 14, CKc['qty']: 10,
                CKc['price']: 9, CKc['amt']: 13, CKc['fprice']: 9, CKc['famt']: 11, CKc['heat']: 7, CKc['s']: 6, CKc['ash']: 6,
                CKc['ucost']: 10, CKc['cost']: 13, CKc['note']: 16, CKc['ctr']: 10, CKc['typ']: 9, CKc['batch']: 22, CKc['tip']: 40})
    ws.freeze_panes = 'D4'
    X = q(CKJ)
    for r in range(R0, CK1 + 1):
        i = r - R0 + 1
        rr = D0 + i - 1
        okc, qc, ccc, cfc = (f'{X}$' + ck_col(k) + f'${rr}' for k in ('ok', 'q', 'ccost', 'cfrt'))
        auto(ws, r, CKc['price'], f'=IF({okc}=1,{ccc}/{qc},"")', PRICEF)
        auto(ws, r, CKc['amt'], f'=IF({okc}=1,{ccc},"")', MONEYF)
        auto(ws, r, CKc['fprice'], f'=IF({okc}=1,{cfc}/{qc},"")', PRICEF)
        auto(ws, r, CKc['famt'], f'=IF({okc}=1,{cfc},"")', MONEYF)
        auto(ws, r, CKc['ucost'], f'=IF({okc}=1,({ccc}+{cfc})/{qc},"")', PRICEF)
        auto(ws, r, CKc['cost'], f'=IF({okc}=1,{ccc}+{cfc},"")', MONEYF)
        bref = f'{X}$' + ck_col('b') + f'${rr}'
        eref = f'{X}$' + ck_col('e') + f'${rr}'
        auto(ws, r, CKc['batch'], f'=IF(AND({eref}=1,{bref}>0),INDEX(批次_label,{bref}),"")')
        auto(ws, r, CKc['tip'], f'={X}$' + ck_col('tip') + f'${rr}')
    dv(ws, '=L_供应商', f'{CKc["sup"]}{R0}:{CKc["sup"]}{CK1}', warn=True)
    dv(ws, '=L_往来', f'{CKc["cus"]}{R0}:{CKc["cus"]}{CK1}', warn=True)
    dv(ws, '=L_煤种', f'{CKc["kind"]}{R0}:{CKc["kind"]}{CK1}', warn=True)
    dv(ws, ','.join(CK_TYPES), f'{CKc["typ"]}{R0}:{CKc["typ"]}{CK1}')
    tipc = CKc['tip']
    cf_bad(ws, f'{tipc}{R0}:{tipc}{CK1}', f'AND({tipc}{R0}<>"",LEFT({tipc}{R0},2)<>"注意")')
    cf_remind(ws, f'{tipc}{R0}:{tipc}{CK1}', f'LEFT({tipc}{R0},2)="注意"')
    # the first row of every 列次: a line on top
    s = Side(style='medium', color='FF2F75B5')
    ws.conditional_formatting.add(f'A{R0}:{last}{CK1}', FormulaRule(formula=[f"{X}$" + ck_col('st') + f"{D0}=1"],
                                                                    border=Border(top=s)))


# the column letters of 出库计算 / 批次计算 / 销售计算 keys are fixed by their key lists (jxc91b)
CK_KEYS = ['e', 'dv', 'st', 'b', 'dd', 'hd', 'k', 'q', 'typ', 'ok', 'okd', 'sk', 'rk', 'ccost', 'cfrt', 'neg', 'pc', 'tip']
CK_SORT = ['src', 'sk_', 'sd', 'sq', 'in_q', 'in_c', 'in_f', 'p_q', 'p_c', 'p_f', 'st_q', 'st_c', 'st_f', 'uc', 'uf', 'cc', 'cf',
           'neg_']
PC_KEYS = ['r1', 'used', 'date', 'ship', 'cd', 'lie', 'cus', 'ctr', 'typ', 'label0', 'label', 'xg', 'cus2', 'cus_i', 'ctr2',
           'qty', 'cc', 'cf', 'nrow', 'nbad', 'cars', 'rw', 'tk', 'sq', 'st', 'rev', 'rail', 'stn', 'ccf', 'rs', 'cost', 'gp', 'loss', 'lossr',
           'lamt', 'lq', 'sdate', 'f_sh', 'c_sh', 'f_rb', 'c_rb', 'f_ls', 'c_ls', 'cnt', 'skey', 'skey2']
XG_KEYS = ['e', 'lab', 'bi', 'first', 'pc', 'tip']


def ck_col(key):
    from openpyxl.utils import get_column_letter
    if key in CK_KEYS:
        return get_column_letter(1 + CK_KEYS.index(key))
    return get_column_letter(1 + len(CK_KEYS) + 1 + CK_SORT.index(key))


def pc_col(key):
    from openpyxl.utils import get_column_letter
    return get_column_letter(1 + PC_KEYS.index(key))


def xg_col(key):
    from openpyxl.utils import get_column_letter
    return get_column_letter(1 + XG_KEYS.index(key))


# ===================================================================== 销售管理（一列一行）
def build_xg(ws, ctx):
    last = XGc['tip']
    list_sheet(ws, XG_SPEC, XGc, XG1, '销售管理：一列火车一行（照原来的销售管理，全部按含税）',
               '批次从下拉选（出库日期＋到站列次，出库表里有的才有）。客户收到货以后填轨道衡（客户实收）、起票吨位、结算单价或结算金额；还没结算的'
               '先按合同单价暂估（合同单价空着＝出库表填的）。站台服务费空着＝起票吨位（没填按出库吨位）×基础资料的单价。灰色的是自动的：出库吨位、煤炭单位采购成本'
               '（含税，含汽运运费，移动加权平均）、成本合计（煤炭＋汽运运费＋火车运费＋站台服务费）、毛利润。没有单价的列次是「未定价」：成本先'
               '挂发出商品，不算进利润表。', {}, TAB_ORANGE,
               fmts={'cars': '0', 'rail_w': QTYIN, 'ticket': QTYIN, 'ctr': QTYIN, 'price': QTYIN, 'samt': MONEY0, 'rail': MONEY0,
                     'stn': MONEY0, 'sqty': QTYIN, 'sdate': DATE_CN}, auto_keys=XG_AUTO, note_h=66)
    widths(ws, {XGc['batch']: 24, XGc['ship']: 12, XGc['station']: 8, XGc['lie']: 13, XGc['cus']: 13, XGc['cars']: 6,
                XGc['oqty']: 11, XGc['rail_w']: 10, XGc['ticket']: 10, XGc['ctr']: 10, XGc['price']: 10, XGc['samt']: 14,
                XGc['rail']: 12, XGc['stn']: 11, XGc['ucost']: 11, XGc['ccost']: 14, XGc['tcost']: 14, XGc['gp']: 13, XGc['sqty']: 10,
                XGc['sdate']: 15, XGc['status']: 8, XGc['gpt']: 9, XGc['note']: 24, XGc['tip']: 36})
    ws.freeze_panes = 'B4'
    X = q(XGJ)
    P_ = lambda key, bi: f'INDEX(批次_{key},{bi})'
    for r in range(R0, XG1 + 1):
        rr = D0 + r - R0
        bi = f'{X}$' + xg_col('bi') + f'${rr}'
        auto(ws, r, XGc['ship'], f'=IF({bi}=0,"",IF(ISNUMBER({P_("ship", bi)}),{P_("ship", bi)},""))', DATE_CN)
        auto(ws, r, XGc['station'], f'=IF({bi}=0,"",发站&"")')
        auto(ws, r, XGc['lie'], f'=IF({bi}=0,"",{P_("lie", bi)})')
        auto(ws, r, XGc['oqty'], f'=IF({bi}=0,"",{P_("qty", bi)})', QTYF)
        auto(ws, r, XGc['ucost'], f'=IF({bi}=0,"",IF({P_("qty", bi)}=0,"",({P_("cc", bi)}+{P_("cf", bi)})/{P_("qty", bi)}))', PRICEF)
        auto(ws, r, XGc['ccost'], f'=IF({bi}=0,"",{P_("cc", bi)}+{P_("cf", bi)})', MONEYF)
        auto(ws, r, XGc['tcost'], f'=IF({bi}=0,"",{P_("cost", bi)})', MONEYF)
        auto(ws, r, XGc['gp'], f'=IF({bi}=0,"",IF({P_("st", bi)}=3,"",{P_("gp", bi)}))', MONEYF)
        auto(ws, r, XGc['status'], f'=IF({bi}=0,"",CHOOSE({P_("st", bi)}+1,"","已结算","暂估","未定价"))')
        auto(ws, r, XGc['gpt'], f'=IF({bi}=0,"",IF(OR({P_("st", bi)}=3,{P_("qty", bi)}=0),"",{P_("gp", bi)}/{P_("qty", bi)}))', PRICEF)
        auto(ws, r, XGc['tip'], f'={X}$' + xg_col('tip') + f'${rr}')
    dv(ws, '=L_批次', f'{XGc["batch"]}{R0}:{XGc["batch"]}{XG1}', warn=True,
       err='不是出库表里的批次：先在【出库】填好这一列（出库日期、到站／列次），再从下拉选')
    dv(ws, '=L_往来', f'{XGc["cus"]}{R0}:{XGc["cus"]}{XG1}', warn=True)
    tipc = XGc['tip']
    cf_bad(ws, f'{tipc}{R0}:{tipc}{XG1}', f'AND({tipc}{R0}<>"",LEFT({tipc}{R0},2)<>"注意",LEFT({tipc}{R0},2)<>"暂估")')
    cf_remind(ws, f'{tipc}{R0}:{tipc}{XG1}', f'OR(LEFT({tipc}{R0},2)="注意",LEFT({tipc}{R0},2)="暂估")')
    st = XGc['status']
    cf_remind(ws, f'{st}{R0}:{st}{XG1}', f'{st}{R0}="未定价"')
