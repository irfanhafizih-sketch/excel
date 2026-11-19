"""Build A013门窗-1_录入本.xlsx (entry book) for a small door / window factory (铝合金门窗加工安装，转卖木门、防盗门): 使用说明, 基础资料
(settings, 资金账户, 收支类别, 人员, 项目), 往来单位, 投资登记 (出资人 + 前期投资), 销售登记 / 进货登记 (赊的), 资金台帐 (every account
mixed, running balance), 固定资产, 月末库存, 期初余额. The report book (A013门窗-2) reads it through an external link."""
import datetime as _dt
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebasemc import *
from calcmc import esc, tr, idx, code_of, pct, mi
from presetsmc import ACCOUNTS, CATS, PERSONS, PROJECTS, COMPANY, OPEN_DATE
import guidemc


class CheckedDict(dict):
    """a dict that refuses to overwrite a key (two defined names with the same name would silently clash)"""
    def __setitem__(self, k, v):
        assert k.lower() not in {x.lower() for x in self}, f'name {k} defined twice'
        super().__setitem__(k, v)

    def update(self, other):
        for k, v in other.items():
            self[k] = v


def dyn(sh, c, r0, r1):
    """drop-down list: the column from r0 down to its last filled cell"""
    a = f'{q(sh)}${c}${r0}:${c}${r1}'
    return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,IFERROR(LOOKUP(2,1/(LEN({a})>0),ROW({a})),0)-{r0 - 1}),1)'


def compact(sh, c, r0, count):
    """drop-down list of a column that holds a compacted list (no gaps): its first `count` cells"""
    return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,{count}),1)'


def names_of():
    """the defined names of the entry book (also used by the formulas while the sheets are built)"""
    n = CheckedDict({'提示': f"{q(MSG)}$A$2:$A$400"})
    for k, row in HROW.items():
        n[k] = f"{q(JC)}${HC}${row}"
    a = lambda k, c: rng(JC, c, ACC0, ACC1)
    n.update({'账户': a('name', ACCc['name']), '账户期初': rng(JC, ACC_H['open_u'], ACC0, ACC1),
              '账户类型码': rng(JC, ACC_H['type_i'], ACC0, ACC1), '账户首个': rng(JC, ACC_H['first'], ACC0, ACC1),
              '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, CAT_H['type_i'], CAT0, CAT1),
              '类别项目码': rng(JC, CAT_H['item_i'], CAT0, CAT1), '类别归类码': rng(JC, CAT_H['db_i'], CAT0, CAT1),
              '人员': rng(JC, RYc['name'], RY0, RY1), '项目': rng(JC, XMc['name'], XM0, XM1), '项目序': rng(JC, XM_H['seq'], XM0, XM1)})
    w = lambda k: rng(WL, WLc[k], R0, WL1)
    n.update({'单位': w('name'), '单位类型码': w('type_i'), '单位首个': w('first'), '单位项目': w('proj'), '单位累计': w('lk'),
              '单位销售池': w('spool'), '单位进货池': w('ppool')})
    n['出资人'] = rng(TZ, INVc['name'], INV0, INV1)
    n['出资人累计'] = rng(TZ, INV_X['lk'], INV0, INV1)
    n['出资人首个'] = rng(TZ, INV_X['first'], INV0, INV1)
    n['资产键'] = rng(GZ, GDc['key'], R0, GZ1)
    n['资产来源码'] = rng(GZ, GDc['src_i'], R0, GZ1)
    n['资产累计'] = rng(GZ, GDc['lk'], R0, GZ1)
    n['单位数'] = f"{q(WL)}${WLc['lk']}${WL1}"
    n['出资人数'] = f"{q(TZ)}${INV_X['lk']}${INV1}"
    n['项目数'] = f"{q(JC)}${XM_H['first']}${XM1 + 1}"
    n.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
              'L_人员': dyn(JC, RYc['name'], RY0, RY1), 'L_项目': dyn(JC, XMc['name'], XM0, XM1),
              'L_单位': compact(WL, WLc['all'], R0, '单位数'), 'L_单位和出资人': compact(WL, WLc['all'], R0, '单位数+出资人数'),
              'L_出资人': dyn(TZ, INVc['name'], INV0, INV1), 'L_资产': dyn(GZ, GDc['no'], R0, GZ1)})
    return n


# ===================================================================== workbook
def build_entry():
    import entrymc2
    import entrymc3
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _gd(s[GD])
    _jc(s[JC])
    _wl(s[WL])
    entrymc2.build_tz(s[TZ])
    entrymc2.build_xs(s[XS])
    entrymc2.build_jh(s[JH])
    entrymc3.build_zj(s[ZJ])
    entrymc2.build_gz(s[GZ])
    entrymc2.build_kc(s[KC])
    entrymc2.build_qc(s[QC])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 399, len(MSGS)
    names = names_of()
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    for ws in wb.worksheets:
        if ws.title not in (GD, MSG):
            fit_widths(ws, money=13)
    return wb


# ===================================================================== 使用说明
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} · 使用说明（录入本）', 'A')
    ws.column_dimensions['A'].width = 130
    row = 3
    for sec, lines in guidemc.ENTRY_GUIDE:
        section(ws, row, sec)
        row += 1
        for t in lines:
            c = ws.cell(row, 1, t)
            c.font = F_PLAIN
            c.alignment = A_WRAP
            ws.row_dimensions[row].height = max(18, 16 * (len(t) // 62 + 1))
            row += 1
        row += 1
    ws.print_area = f'A1:A{row}'
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', XMc['tip'])
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐，开账那天的钱、欠款、固定资产、库存都填期初）；截止日期空着＝今天（往来单位、账户、'
             '固定资产右边的当前数都算到这一天）。资金账户：管钱人（资金保管）＝接手以前全部的钱放在他那里统一收付（个人保管：余额正数算资金，负数＝他自己'
             '垫了钱）；代垫报销人＝每天先垫钱付费用、再找管钱人报销（个人垫付：负数＝待报销，正数＝他手上的备用金）；两个名称都可以改。收支类别的「类型」'
             '决定资金台帐那一行怎么算，「利润表项目」决定费用进利润表哪一行，「收支对比归类」决定报表本【收支对比】算在哪一边（空着按类型）。人员、项目是'
             '下拉清单用的：项目填小区名（麒龙、瀚林…），销售登记、资金台帐的项目只要写到小区名就能归到项目。', XMc['tip'], height=80)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 40, 'B': 18, 'C': 2, 'D': 20, 'E': 11, 'F': 11, 'G': 14, 'H': 26, 'I': 14, 'J': 34, 'K': 2, 'L': 12, 'M': 11,
                'N': 13, 'O': 10, 'P': 40, 'Q': 34, 'R': 2, 'S': 13, 'T': 11, 'U': 13, 'V': 18, 'W': 22, 'X': 2, 'Y': 14, 'Z': 22,
                'AA': 24})
    section(ws, 3, '① 设置', 'A')
    section(ws, 3, f'② 资金账户（最多 {N_ACC} 个）', 'D')
    section(ws, 3, f'③ 收支类别（资金台帐分类用，最多 {N_CAT} 个）', 'L')
    section(ws, 3, f'④ 人员（最多 {N_RY} 个）', 'S')
    section(ws, 3, f'⑤ 项目（小区，最多 {N_XM} 个）', 'Y')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'asof'):
            c.number_format = DATE_CN
        elif k == 'dep_r':
            c.number_format = PCT1
        elif k == 'stock0':
            c.number_format = MONEY
        elif k in ('dep_m', 'follow'):
            c.number_format = GEN
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = _dt.date(*OPEN_DATE)
    dv(ws, '付款,原值', f'B{SET["cmp_fa"]}')
    dv(ws, '单独列,算进收入', f'B{SET["cmp_oi"]}')
    b = lambda k: f'$B${SET[k]}'
    acc = lambda k: rng(JC, ACC_H[k] if k in ACC_H else ACCc[k], ACC0, ACC1)
    wl = lambda k: rng(WL, WLc[k], R0, WL1)
    gz = lambda k: rng(GZ, GDc[k], R0, GZ1)
    qc = lambda k: rng(QC, QCc[k], R0, QC1)
    tz = lambda k: rng(TZ, TZc[k], TZ0, TZ1)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    xs = lambda k: rng(XS, XSc[k], R0, XS1)
    jh = lambda k: rng(JH, JHc[k], R0, JH1)
    od = OPEN_DATE
    cash_like = f'SUMIFS({acc("open_u")},{acc("type_i")},"<>2",{acc("type_i")},"<>3")'
    pers = lambda t, s: f'SUMIFS({acc("open_u")},{acc("type_i")},{t},{acc("open_u")},"{s}0")'
    fa_open = f'SUMIFS({gz("cost_u")},{gz("src_i")},"<>2")-SUMIFS({gz("pu")},{gz("src_i")},"<>2")'
    helpers = {
        '开账日': f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE({od[0]},{od[1]},{od[2]}))',
        '截止': f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())',
        '默认折旧月数': f'=IF(AND(ISNUMBER({b("dep_m")}),N({b("dep_m")})>=1),INT({b("dep_m")}),60)',
        '默认残值率': '=' + pct(b('dep_r'), '0.05'),
        '期初库存': f'=N({b("stock0")})',
        '跟进天数': f'=IF(AND(ISNUMBER({b("follow")}),N({b("follow")})>=0),{b("follow")},30)',
        '设备按原值': f'=IF({tr(b("cmp_fa"))}="原值",1,0)',
        '其他收入算进': f'=IF({tr(b("cmp_oi"))}="算进收入",1,0)',
        '开账月序': f'={mi(f"{HC}{HROW["开账日"]}")}',
        '最后日期': (f'=MAX(_xlfn.MAXIFS({zj("date_u")},{zj("ok")},1),_xlfn.MAXIFS({xs("date_u")},{xs("ok")},1),'
                   f'_xlfn.MAXIFS({jh("date_u")},{jh("ok")},1))'),
        '最后年月': (f'=IF({HC}{HROW["最后日期"]}>0,YEAR({HC}{HROW["最后日期"]})*100+MONTH({HC}{HROW["最后日期"]}),'
                   f'YEAR({HC}{HROW["开账日"]})*100+MONTH({HC}{HROW["开账日"]}))'),
        '开账资产': (f'=ROUND({cash_like}+{pers(2, ">")}+{pers(3, ">")}+SUMIF({wl("h0")},">0")+SUMIF({wl("o0")},">0")-SUMIF({wl("l0")},"<0")'
                 f'+MAX(0,{HC}{HROW["未指定往来期初"]})+MAX(0,-{HC}{HROW["未指定借款期初"]})+{fa_open}-SUMIF({gz("due0")},"<0")'
                 f'+{HC}{HROW["期初库存"]},2)'),
        '开账负债': (f'=ROUND(-{pers(2, "<")}-{pers(3, "<")}-SUMIF({wl("h0")},"<0")-SUMIF({wl("o0")},"<0")+SUMIF({wl("l0")},">0")'
                 f'+MAX(0,-{HC}{HROW["未指定往来期初"]})+MAX(0,{HC}{HROW["未指定借款期初"]})+SUMIF({gz("due0")},">0"),2)'),
        '开账实收资本': f'=ROUND(SUMIFS({tz("paid_u")},{tz("ok")},1),2)',
        '开账倒算': f'=ROUND({HC}{HROW["开账资产"]}-{HC}{HROW["开账负债"]}-{HC}{HROW["开账实收资本"]},2)',
        '未指定往来期初': f'=ROUND(SUMIFS({qc("o")},{qc("party_i")},0,{qc("ok")},1),2)',
        '未指定借款期初': f'=ROUND(SUMIFS({qc("l")},{qc("party_i")},0,{qc("ok")},1),2)',
    }
    fmts = {'开账日': DATE, '截止': DATE, '默认残值率': PCT1, '期初库存': MONEY, '最后日期': DATE, '开账资产': MONEY, '开账负债': MONEY,
            '开账实收资本': MONEY, '开账倒算': MONEY, '未指定往来期初': MONEY, '未指定借款期初': MONEY}
    helper(ws, 4, 'AC', '自动（别改）')
    for n_, row in HROW.items():
        helper(ws, row, 'AC', n_)
        helper(ws, row, HC, helpers[n_], fmts.get(n_, INT))
    # 开账时（自动）
    r0 = SET['cmp_oi'] + 2
    section(ws, r0, '开账那天（自动，用来核对期初）', 'A')
    rows_ = [('开账时的资产（资金、应收预付、固定资产净值、库存…）', '开账资产'), ('开账时的负债（应付、预收订金、借款、还欠的设备款…）', '开账负债'),
             ('开账时的实收资本（【投资登记】的实缴）', '开账实收资本'), ('倒算的未分配利润（资产－负债－实收资本；负数＝以前亏的、钱的去向没对上）', '开账倒算')]
    for k, (lab, n_) in enumerate(rows_):
        plain(ws, r0 + 1 + k, 'A', lab, wrap=True)
        auto(ws, r0 + 1 + k, 'B', f'={HC}{HROW[n_]}', MONEY)
        ws.row_dimensions[r0 + 1 + k].height = 30
    tip_row = r0 + 6
    plain(ws, tip_row, 'A', '设置的提示').font = F_TOTAL
    o_, a_, f_, m_, r_ = b('open'), b('asof'), b('follow'), b('dep_m'), b('dep_r')
    auto(ws, tip_row + 1, 'A', codechain([
        (f'NOT(ISNUMBER({o_}))', f'开账日期没填（先按 {od[0]}-{od[1]:02d}-{od[2]:02d} 算）'),
        (f'AND({tr(a_)}<>"",NOT(ISNUMBER({a_})))', '截止日期要填日期（空着＝今天）'),
        (f'AND(ISNUMBER({a_}),N({a_})<N({o_}))', '截止日期比开账日期早'),
        (f'OR(AND({tr(m_)}<>"",OR(NOT(ISNUMBER({m_})),N({m_})<1)),AND({tr(r_)}<>"",NOT(ISNUMBER({r_}))))', '默认折旧月数、残值率要填数字'),
        (f'AND({tr(b("stock0"))}<>"",NOT(ISNUMBER({b("stock0")})))', '开账时的库存金额要填数字'),
        (f'AND({tr(f_)}<>"",OR(NOT(ISNUMBER({f_})),N({f_})<0))', '跟进天数填天数（例如 30）'),
        (f'AND({tr(b("cmp_fa"))}<>"",{tr(b("cmp_fa"))}<>"付款",{tr(b("cmp_fa"))}<>"原值")', '购置设备只选 付款、原值'),
        (f'AND({tr(b("cmp_oi"))}<>"",{tr(b("cmp_oi"))}<>"单独列",{tr(b("cmp_oi"))}<>"算进收入")', '其他收入只选 单独列、算进收入'),
    ]))
    ws[f'A{tip_row + 1}'].alignment = A_WRAP
    tip_rules(ws, 'A', tip_row + 1, tip_row + 1)
    zjr = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    # ② 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '类型', '保管人', '期初余额\n（开账那天）', '备注', '当前余额\n（到截止日）', '提示'], height=36)
    for k, col_ in ACC_H.items():
        helper(ws, 4, col_, k)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'type', 'holder', 'open', 'note'], p):
            c = inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        t = f'{ACC_H["type_i"]}{i}'
        helper(ws, i, ACC_H['type_i'], f'=IF({a}="",0,{code_of(ACCc["type"] + str(i), ACC_TYPES)})', INT)
        helper(ws, i, ACC_H['first'], f'=IF({tr(a)}="",0,IFERROR(IF(MATCH({esc(tr(a))},账户,0)={j},1,0),0))', INT)
        helper(ws, i, ACC_H['open_u'], f'=IF({ACC_H["first"]}{i}=1,N({ACCc["open"]}{i}),0)', MONEY)
        auto(ws, i, ACCc['bal'], (f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zjr("net")},{zjr("acct_i")},{j},{zjr("date_u")},"<="&截止)'
                                  f'-SUMIFS({zjr("net")},{zjr("peer_t")},{j},{zjr("date_u")},"<="&截止),2))'), MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{ACC_H["first"]}{i}=0', '账户名称重复（台帐只算在第一个）'),
            (f'{tr(ACCc["type"] + str(i))}=""', '类型要选（公司账户、个人保管、个人垫付、现金、微信支付宝）'),
            (f'{t}=0', '类型只选 公司账户、个人保管、个人垫付、现金、微信支付宝'),
            (f'AND({ACCc["open"]}{i}<>"",NOT(ISNUMBER({ACCc["open"]}{i})))', '期初余额要填数字'),
            (f'AND(OR({t}=2,{t}=3),{tr(ACCc["holder"] + str(i))}="")', '注意：保管人没填（往来跟进里看不到是谁的钱）'),
            (f'{t}=2', '（个人保管：余额正数算货币资金；负数＝保管人自己垫了钱，算其他应付）'),
            (f'{t}=3', '（个人垫付：负数＝待报销，算其他应付；正数＝他手上的备用金，算其他应收）'),
        ], empty_if=f'{a}=""'))
        helper(ws, i, ACC_H['err'], err_flag(f'{ACCc["tip"]}{i}'), INT)
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    dv(ws, '=L_人员', f'{ACCc["holder"]}{ACC0}:{ACCc["holder"]}{ACC1}', warn=True)
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # ③ 收支类别
    heads(ws, 4, CATc['name'], ['收支类别', '类型', '利润表项目', '收支对比归类\n（空＝按类型）', '说明', '提示'], height=36)
    for k, col_ in CAT_H.items():
        helper(ws, 4, col_, k)
    exp_names = [PL_ITEMS[k - 1][0] for k in PL_EXP]
    inc_names = [PL_ITEMS[k - 1][0] for k in PL_INC]
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 5
        for k, v in zip(['name', 'type', 'item', 'db', 'note'], p):
            c = inp(ws, i, CATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        j = i - CAT0 + 1
        u = f'{CAT_H["type_i"]}{i}'
        it = f'{CATc["item"]}{i}'
        dbc = f'{CATc["db"]}{i}'
        item_code = code_of(it, [n for n, _g in PL_ITEMS])
        fits_e = 'OR(' + ','.join(f'{item_code}={v}' for v in PL_EXP) + ')'
        fits_i = 'OR(' + ','.join(f'{item_code}={v}' for v in PL_INC) + ')'
        helper(ws, i, CAT_H['type_i'], f'=IF({a}="",0,{code_of(CATc["type"] + str(i), CAT_TYPES)})', INT)
        helper(ws, i, CAT_H['item_i'], (f'=IF({u}={CT["费用"]},IF({fits_e},{item_code},{PL_DEF[CT["费用"]]}),'
                                        f'IF({u}={CT["其他收入"]},IF({fits_i},{item_code},{PL_DEF[CT["其他收入"]]}),0))'), INT)
        free = 'OR(' + ','.join(f'{u}={t}' for t in DB_FREE) + ')'
        dflt = '0'
        for t, v in DB_DEF.items():
            dflt = f'IF({u}={t},{v},{dflt})'
        dbcode = code_of(dbc, DB_KINDS)
        helper(ws, i, CAT_H['db_i'], f'=IF({free},IF({dbcode}>0,{dbcode},{dflt}),0)', INT)
        helper(ws, i, CAT_H['first'], f'=IF({tr(a)}="",0,IFERROR(IF(MATCH({esc(tr(a))},类别,0)={j},1,0),0))', INT)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{CAT_H["first"]}{i}=0', '类别重复（只认第一个）'),
            (f'{tr(CATc["type"] + str(i))}=""', '类型要选（收客户款、现款销售、费用、内部转账……）'),
            (f'{u}=0', '类型不在清单里（从下拉选）'),
            (f'AND({u}={CT["费用"]},{tr(it)}<>"",NOT({fits_e}))', '费用的利润表项目只选 人工、安装外包、其他成本、运费物流……（从下拉选）'),
            (f'AND({u}={CT["其他收入"]},{tr(it)}<>"",NOT({fits_i}))', '其他收入的利润表项目只选 卖废料、其他收入、财务费用（利息收入）'),
            (f'AND({tr(dbc)}<>"",{dbcode}=0)', '收支对比归类只选 进货、支出、设备、其他收入、不计入'),
            (f'AND({u}={CT["费用"]},{tr(it)}="")', '注意：利润表项目没选，算其他管理费用'),
            (f'AND({u}={CT["其他收入"]},{tr(it)}="")', '注意：利润表项目没选，算其他收入'),
            (f'AND({u}<>{CT["费用"]},{u}<>{CT["其他收入"]},{tr(it)}<>"")', '注意：只有费用、其他收入用得到利润表项目（填的不算）'),
            (f'AND({tr(dbc)}<>"",NOT({free}))', '注意：这个类型在收支对比里是固定的（填的归类不算）'),
        ], empty_if=f'{a}=""'))
        helper(ws, i, CAT_H['err'], err_flag(f'{CATc["tip"]}{i}'), INT)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(n for n, _g in PL_ITEMS), f'{CATc["item"]}{CAT0}:{CATc["item"]}{CAT1}')
    dv(ws, ','.join(DB_KINDS), f'{CATc["db"]}{CAT0}:{CATc["db"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    # ④ 人员
    heads(ws, 4, RYc['name'], ['姓名', '角色', '电话', '备注', '提示'], height=36)
    for k, col_ in RY_H.items():
        helper(ws, 4, col_, k)
    for i in range(RY0, RY1 + 1):
        p = PERSONS[i - RY0] if i - RY0 < len(PERSONS) else (None,) * 4
        for k, v in zip(['name', 'role', 'phone', 'note'], p):
            inp(ws, i, RYc[k], v)
        a = f'{RYc["name"]}{i}'
        j = i - RY0 + 1
        helper(ws, i, RY_H['first'], f'=IF({tr(a)}="",0,IFERROR(IF(MATCH({esc(tr(a))},人员,0)={j},1,0),0))', INT)
        rl = tr(f'{RYc["role"]}{i}')
        auto(ws, i, RYc['tip'], codechain([
            (f'{RY_H["first"]}{i}=0', '姓名重复'),
            (f'AND({rl}<>"",{code_of(RYc["role"] + str(i), ROLES)}=0)', '注意：角色不在清单里（出资人、管钱人、代垫报销人、员工、安装工、其他）'),
        ], empty_if=f'{a}=""'))
        helper(ws, i, RY_H['err'], err_flag(f'{RYc["tip"]}{i}'), INT)
    dv(ws, ','.join(ROLES), f'{RYc["role"]}{RY0}:{RYc["role"]}{RY1}', stop=False)
    tip_rules(ws, RYc['tip'], RY0, RY1)
    # ⑤ 项目
    heads(ws, 4, XMc['name'], ['项目名称\n（小区名）', '说明', '提示'], height=36)
    for k, col_ in XM_H.items():
        helper(ws, 4, col_, k)
    for i in range(XM0, XM1 + 1):
        p = PROJECTS[i - XM0] if i - XM0 < len(PROJECTS) else (None,) * 2
        for k, v in zip(['name', 'note'], p):
            inp(ws, i, XMc[k], v)
        a = f'{XMc["name"]}{i}'
        j = i - XM0 + 1
        helper(ws, i, XM_H['first'], f'=IF({tr(a)}="",0,IFERROR(IF(MATCH({esc(tr(a))},项目,0)={j},1,0),0))', INT)
        helper(ws, i, XM_H['seq'], j, INT)
        auto(ws, i, XMc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{XM_H["first"]}{i}=0', '项目重复（只认第一个）'),
            (f'LEN({tr(a)})<2', '注意：名称太短（按名称找项目时容易找错）'),
        ], empty_if=f'{a}=""'))
        helper(ws, i, XM_H['err'], err_flag(f'{XMc["tip"]}{i}'), INT)
    helper(ws, XM1 + 1, XM_H['first'], f'=SUM({XM_H["first"]}{XM0}:{XM_H["first"]}{XM1})', INT)
    tip_rules(ws, XMc['tip'], XM0, XM1)
    for c in ['AC', HC] + list(ACC_H.values()) + list(CAT_H.values()) + list(RY_H.values()) + list(XM_H.values()):
        ws.column_dimensions[c].hidden = True
    # the 设置 and the lists share rows: each row high enough for the longest wrapped text in it
    lines = {}
    for k, row in SET.items():
        lines[row] = max(lines.get(row, 1), -(-len(SET_LABELS[k]) // 19))
    for i, p in enumerate(CATS):
        if p[4]:
            lines[CAT0 + i] = max(lines.get(CAT0 + i, 1), -(-len(p[4]) // 20))
    for i, p in enumerate(ACCOUNTS):
        if p[4]:
            lines[ACC0 + i] = max(lines.get(ACC0 + i, 1), -(-len(p[4]) // 12))
    for row, n in lines.items():
        ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 16 if n <= 1 else 15 * n + 2)


# ===================================================================== 往来单位
def _wl(ws):
    C = WLc
    last = list_sheet(ws, WL_SPEC, C, WL_INPUT, WL_HIDDEN, WL1, f'{CO} · 往来单位（客户、供应商、个人；最多 {N_WL} 个）',
                      '每个客户、供应商、借钱的人一行，名称用平常记账的叫法（销售登记、进货登记、资金台帐都按这个名称找）。类型：客户、供应商、个人、员工、其他。'
                      '项目／地址：销售登记的项目空着就用这里的。期初＝开账那天的数：期初应收（他欠我们的货款）、期初应付（我们欠他的货款）、期初预收订金（收了他的订金'
                      '还没交货）、期初预付（预付给他、还没到货）。借款、押金等别的期初填在【期初余额】。右边灰格到截止日期：货款余额正数＝他欠我们（客户＝应收，'
                      '供应商＝预付），负数＝我们欠他（客户＝预收订金，供应商＝应付）；状态：已结清、未收清、要跟进（最早一笔超过跟进天数）、预收订金、未付清、预付。',
                      {'name': 16, 'type': 8, 'proj': 18, 'contact': 16, 'o_ar': 13, 'o_ap': 13, 'o_dep': 13, 'o_pre': 13, 'note': 22,
                       'h': 15, 'o': 13, 'ln': 13, 'status': 22, 'tip': 40},
                      'B4', TAB_GRAY, note_h=78, hdr_h=58,
                      fmts={'o_ar': MONEY, 'o_ap': MONEY, 'o_dep': MONEY, 'o_pre': MONEY})
    xs = lambda k: rng(XS, XSc[k], R0, XS1)
    jh = lambda k: rng(JH, JHc[k], R0, JH1)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    qc = lambda k: rng(QC, QCc[k], R0, QC1)
    upto = lambda rg: f'{rg},"<="&截止'
    for r in range(R0, WL1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = tr(c('name'))
        prev = lambda k: '0' if r == R0 else f'{C[k]}{r - 1}'
        first = c('first')
        h = c('h')
        f = {
            'type_i': '=' + code_of(c('type'), PARTY_TYPES),
            'first': f'=IF({n}="",0,IFERROR(IF(MATCH({esc(n)},单位,0)={i},1,0),0))',
            'h0': f'=IF({first}=1,N({c("o_ar")})+N({c("o_pre")})-N({c("o_ap")})-N({c("o_dep")}),0)',
            'o0': f'=IF({first}=1,SUMIFS({qc("o")},{qc("party_i")},{i},{qc("ok")},1),0)',
            'l0': f'=IF({first}=1,SUMIFS({qc("l")},{qc("party_i")},{i},{qc("ok")},1),0)',
            'spos': f'=IF({first}=1,SUMIFS({xs("pos")},{xs("cus_i")},{i},{upto(xs("date_u"))}),0)',
            'ppos': f'=IF({first}=1,SUMIFS({jh("pos")},{jh("sup_i")},{i},{upto(jh("date_u"))}),0)',
            'h': (f'=IF({n}="","",ROUND({c("h0")}+SUMIFS({xs("amt_u")},{xs("cus_i")},{i},{upto(xs("date_u"))})'
                  f'-SUMIFS({jh("amt_u")},{jh("sup_i")},{i},{upto(jh("date_u"))})+SUMIFS({zj("hf")},{zj("pid")},{i},{upto(zj("date_u"))}),2))'),
            'o': f'=IF({n}="","",ROUND({c("o0")}+SUMIFS({zj("of")},{zj("pid")},{i},{upto(zj("date_u"))}),2))',
            'ln': f'=IF({n}="","",ROUND({c("l0")}+SUMIFS({zj("lf")},{zj("pid")},{i},{upto(zj("date_u"))}),2))',
            'spool': f'=ROUND({c("spos")}-N({h}),2)',
            'ppool': f'=ROUND({c("ppos")}+N({h}),2)',
            'act': (f'=IF({first}=0,0,IF(OR({c("h0")}<>0,{c("o0")}<>0,{c("l0")}<>0,COUNTIFS({xs("cus_i")},{i},{xs("ok")},1)>0,'
                    f'COUNTIFS({jh("sup_i")},{i},{jh("ok")},1)>0,COUNTIFS({zj("party_i")},{i},{zj("ok")},1)>0),1,0))'),
            'old': (f'=IF(OR({first}=0,{c("type_i")}={PT["供应商"]},N({h})<=0.005),0,IF({c("spool")}<-0.005,开账日,'
                    f'_xlfn.MINIFS({xs("date_u")},{xs("cus_i")},{i},{xs("left")},">0.005")))'),
            'len': f'=LEN({n})',
            'lk': f'={prev("lk")}+{first}',
        }
        days = f'(截止-{c("old")})'
        f['status'] = (f'=IF({first}=0,"",IF({c("type_i")}={PT["供应商"]},IF(N({h})<-0.005,"未付清",IF(N({h})>0.005,"预付",'
                       f'IF({c("act")}=1,"已结清",""))),IF(N({h})>0.005,IF(AND({c("old")}>0,{days}>跟进天数),"要跟进（最早一笔 "&{days}&" 天）",'
                       f'"未收清"),IF(N({h})<-0.005,"预收订金",IF({c("act")}=1,"已结清","")))))')
        oo = lambda k: c(k)
        f['tip'] = codechain([
            (wild(c('name')), WILD_MSG),
            (f'{first}=0', '名称重复（只认第一个）'),
            (f'{tr(c("type"))}=""', '类型要选（客户、供应商、个人、员工、其他）'),
            (f'{c("type_i")}=0', '类型只选 客户、供应商、个人、员工、其他'),
            (f'OR({notnum(oo("o_ar"))},{notnum(oo("o_ap"))},{notnum(oo("o_dep"))},{notnum(oo("o_pre"))})', '期初要填数字'),
            (f'AND(N({c("o_ar")})<>0,N({c("o_dep")})<>0)', '注意：期初应收、预收订金都填了（两个相减算）'),
            (f'AND(N({c("o_ap")})<>0,N({c("o_pre")})<>0)', '注意：期初应付、预付都填了（两个相减算）'),
            (f'AND({c("type_i")}={PT["客户"]},OR(N({c("o_ap")})<>0,N({c("o_pre")})<>0))', '注意：客户填了期初应付或预付'),
            (f'AND({c("type_i")}={PT["供应商"]},OR(N({c("o_ar")})<>0,N({c("o_dep")})<>0))', '注意：供应商填了期初应收或预收订金'),
            (f'ISNUMBER(MATCH({esc(n)},出资人,0))', '注意：出资人里也有这个名字（股东投入、取款按出资人算，别的按往来单位算）'),
        ], empty_if=f'{n}=""')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, WL_HIDDEN, {'h': MONEY, 'o': MONEY, 'ln': MONEY, 'h0': MONEY, 'o0': MONEY, 'l0': MONEY, 'spos': MONEY,
                                    'ppos': MONEY, 'spool': MONEY, 'ppool': MONEY, 'old': DATE})
    # the compacted list of names (往来单位, then 出资人) for the drop-downs; it runs past the last party row
    for k in range(1, N_WL + N_INV + 1):
        rr = R0 + k - 1
        helper(ws, rr, C['all'], (f'=IF({k}<=单位数,INDEX(单位,MATCH({k},单位累计,0))&"",IF({k}-单位数<=出资人数,'
                                  f'INDEX(出资人,MATCH({k}-单位数,出资人累计,0))&"",""))'))
    dv(ws, ','.join(PARTY_TYPES), f'{C["type"]}{R0}:{C["type"]}{WL1}')
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{WL1}', stop=False)
    finish(ws, C, WL_HIDDEN, C['tip'], WL1, last)
    print_to_last(ws, [C['name']], C['len'], last, WL1)
    cf_remind(ws, f'{C["status"]}{R0}:{C["status"]}{WL1}', f'LEFT(${C["status"]}{R0},3)="要跟进"')
