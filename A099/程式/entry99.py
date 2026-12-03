"""A099 entry book, part 1: 基础资料 (设置、店铺／渠道、资金账户、收支类别、平台流水归类、提成阶梯), 往来单位, 员工, 期初余额,
填写说明, 提示文字, names, build_entry."""
import datetime as dt
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase99 import *
import presets99 as P
import guide99


def arr(items):
    return '{' + ','.join('"' + t + '"' for t in items) + '}'


def code_of(x, items):
    """position of x in a fixed list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({tr(x)},{arr(items)},0),0))'


def dup_later(col, r, r0):
    """this name was already used in a row above"""
    if r == r0:
        return 'FALSE'
    return f'COUNTIF(${col}${r0}:${col}{r - 1},{esc(tr(col + str(r)))})>0'


# ===================================================================== 基础资料
def sheet_jc(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '基础资料（设置、店铺／渠道、资金账户、收支类别、平台流水归类、提成阶梯）', KWc['tip'])
    note(ws, '黄格填写，灰格自动。店铺分平台（抖店、视频号、淘宝、其他线上：要填结算账户＝平台钱包，贴的平台流水记在这个账户）和线下、经销商；'
             '资金账户就是【资金台帐】下拉的账户（银行、现金、微信、个人卡…，平台钱包也在这里，余额＝期初＋平台流水）；收支类别的「类型」决定'
             '资金台帐那一行怎么记（见下面每一块的说明）；平台流水按关键词归类（场景里有这几个字；对上好几个取最下面那一行，所以通用的放上面、'
             '具体的放下面）。名称不能重复，也不能有 * ? ~。', KWc['tip'], height=66)
    widths(ws, {'A': 34, 'B': 16, 'C': 2, STc['name']: 12, STc['type']: 9, STc['acct']: 13, STc['bname']: 15, STc['r0']: 13,
                STc['state']: 7, STc['note']: 24, STc['tip']: 28, 'L': 2, ACCc['name']: 13, ACCc['type']: 9, ACCc['open']: 13,
                ACCc['note']: 26, ACCc['bal']: 14, ACCc['tip']: 24, 'S': 2, CATc['name']: 17, CATc['type']: 10, CATc['item']: 22,
                CATc['note']: 10, CATc['tip']: 26, 'Y': 2, KWc['kw']: 10, KWc['plat']: 8, KWc['cls']: 10, KWc['note']: 10, KWc['tip']: 24})
    ws.freeze_panes = 'A5'
    # ① 设置
    section(ws, 3, '① 设置')
    head(ws, 4, 'A', '项目')
    head(ws, 4, 'B', '内容')
    for k, r in SET.items():
        plain(ws, r, 'A', SET_LABELS[k], wrap=True)
        fmt = DATE if k in ('open', 'cut') else (INT if k in ('pend', 'unpaid') else None)
        inp(ws, r, 'B', SET_DEFAULTS.get(k, P.NAME if k == 'name' else (dt.datetime(2026, 1, 1) if k == 'open' else None)), fmt)
        ws.row_dimensions[r].height = 46 if k == 'skip' else 30
    # ⑥ 提成阶梯
    section(ws, TIER0 - 2, '⑥ 提成阶梯（员工表「零售按阶梯」选「是」的人用）')
    head(ws, TIER0 - 1, 'A', '零售业绩到（含，空＝以上都按这一档）')
    head(ws, TIER0 - 1, 'B', '这一段的提成比例')
    for i, (up, rt) in enumerate(P.TIERS):
        r = TIER0 + i
        inp(ws, r, 'A', up, '#,##0')
        inp(ws, r, 'B', rt, RATE)
    plain(ws, TIER1 + 1, 'A', '分段累进：例如 0～10 万按 1%、10～20 万按 2%…；最后一档（上限空着）以上都按它。', wrap=True)
    ws.row_dimensions[TIER1 + 1].height = 46
    # ② 店铺
    section(ws, 3, '② 店铺／渠道', STc['name'])
    for k, h in (('name', '店铺名称★'), ('type', '类型★'), ('acct', '结算账户\n（平台店铺才填：\n平台钱包）'), ('bname', '后台店铺名称\n（导出里写的，\n认店用，可空）'),
                 ('r0', '期初待结算\n（开账时已发货、\n还没收的）'), ('state', '状态\n（空＝在用）'), ('note', '备注'), ('tip', '提示')):
        head(ws, 4, STc[k], h, helper=(k == 'tip'))
    # ③ 资金账户
    section(ws, 3, '③ 资金账户', ACCc['name'])
    for k, h in (('name', '账户名称★'), ('type', '类型★'), ('open', '期初余额\n（开账那天）'), ('note', '备注'),
                 ('bal', '当前余额\n（记到最后）'), ('tip', '提示')):
        head(ws, 4, ACCc[k], h, helper=(k == 'tip'))
    # ④ 收支类别
    section(ws, 3, '④ 收支类别（资金台帐、应付登记用）', CATc['name'])
    for k, h in (('name', '名称★'), ('type', '类型★'), ('item', '利润表项目\n（现付成本、费用、\n其他收入、税费类）'), ('note', '备注'), ('tip', '提示')):
        head(ws, 4, CATc[k], h, helper=(k == 'tip'))
    # ⑤ 流水归类
    section(ws, 3, '⑤ 平台流水归类（关键词）', KWc['kw'])
    for k, h in (('kw', '关键词★\n（场景里有\n这几个字）'), ('plat', '平台\n（空＝所有）'), ('cls', '归类★'), ('note', '备注'), ('tip', '提示')):
        head(ws, 4, KWc[k], h, helper=(k == 'tip'))
    ws.row_dimensions[4].height = 58
    for k, h in (('sttype', '店铺类型码'), ('stacc', '店铺账户序'), ('stok', '店铺有效'), ('acctype', '账户类型码'), ('accok', '账户有效'),
                 ('cattype', '类别类型码'), ('catitem', '类别项目码'), ('catok', '类别有效'), ('kwplat', '关键词平台码'),
                 ('kwcls', '关键词归类码'), ('kwok', '关键词有效'), ('tierok', '阶梯有效'), ('stdd', '店铺后台行数')):
        head(ws, 4, JCh[k], h, helper=True)
        ws.column_dimensions[JCh[k]].hidden = True
    head(ws, 4, HC, '设置(用)', helper=True)
    ws.column_dimensions[HC].hidden = True

    c = STc
    for i in range(N_ST):
        r = ST0 + i
        for k in ('name', 'type', 'acct', 'bname', 'r0', 'state', 'note'):
            inp(ws, r, c[k], None, MONEY0 if k == 'r0' else None)
        g = lambda k: f'{c[k]}{r}'
        name, typ = tr(g('name')), g('type')
        helper(ws, r, JCh['sttype'], f'={code_of(typ, ST_TYPES)}', INT)
        tcode = f'{JCh["sttype"]}{r}'
        plat = f'AND({tcode}>=1,{tcode}<=4)'
        apos = f'IFERROR(MATCH({esc(tr(g("acct")))},账户,0),0)'
        helper(ws, r, JCh['stacc'], f'=IF(NOT({plat}),0,IF({tr(g("acct"))}="",0,IF({apos}=0,-1,IF(INDEX(账户有效,MAX(1,{apos}))=1,{apos},-1))))',
               INT)
        acc = f'{JCh["stacc"]}{r}'
        filled = f'COUNTA({c["name"]}{r}:{c["note"]}{r})>0'
        pairs = [(f'{name}=""', '没填店铺名称'), (wild(name), WILD_MSG), (dup_later(c['name'], r, ST0), '店铺名称重复（只认上面那个）'),
                 (f'{tcode}=0', '类型要从下拉选：抖店、视频号、淘宝、其他线上、线下、经销商'),
                 (f'AND({plat},{acc}=0)', '平台店铺要填结算账户（平台钱包：先在③资金账户加）'),
                 (f'{acc}=-1', '结算账户不在③资金账户里（或那一行有红字）'),
                 (f'NOT({numok(g("r0"))})', '期初待结算要填数字'),
                 (f'AND({acc}>0,IFERROR(INDEX(账户类型码,MAX(1,{acc})),0)<>5)', '注意：结算账户不是「平台钱包」类型（照样算）'),
                 (f'AND(NOT({plat}),{tr(g("acct"))}<>"")', '注意：线下、经销商不用填结算账户（不算）'),
                 (f'AND({tr(g("state"))}<>"",{tr(g("state"))}<>"停用")', '注意：状态只认「停用」或空着')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'NOT({filled})'), GEN)
        helper(ws, r, JCh['stok'], f'=IF(AND({name}<>"",OR({c["tip"]}{r}="",LEFT({c["tip"]}{r},2)="注意")),1,0)', INT)
        # 【平台订单】里这家店有几行（开单的「没找到这个订单号」提示用；只在贴平台订单时重算）
        helper(ws, r, JCh['stdd'], f'=COUNTIF({dd_("st")},{r - ST0 + 1})', INT)
    dv(ws, ','.join(ST_TYPES), f'{c["type"]}{ST0}:{c["type"]}{ST1}')
    dv(ws, '=L_账户', f'{c["acct"]}{ST0}:{c["acct"]}{ST1}', warn=True)
    dv(ws, '停用', f'{c["state"]}{ST0}:{c["state"]}{ST1}')
    tip_rules(ws, c['tip'], ST0, ST1)

    c = ACCc
    for i in range(N_ACC):
        r = ACC0 + i
        for k in ('name', 'type', 'open', 'note'):
            inp(ws, r, c[k], None, MONEY0 if k == 'open' else None)
        g = lambda k: f'{c[k]}{r}'
        name = tr(g('name'))
        helper(ws, r, JCh['acctype'], f'={code_of(g("type"), ACC_TYPES)}', INT)
        tcode = f'{JCh["acctype"]}{r}'
        filled = f'COUNTA({c["name"]}{r}:{c["note"]}{r})>0'
        pairs = [(f'{name}=""', '没填账户名称'), (wild(name), WILD_MSG), (dup_later(c['name'], r, ACC0), '账户名称重复（只认上面那个）'),
                 (f'{tcode}=0', '类型要从下拉选：银行、现金、微信、支付宝、平台钱包、个人卡、其他'),
                 (f'NOT({numok(g("open"))})', '期初余额要填数字')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'NOT({filled})'), GEN)
        helper(ws, r, JCh['accok'], f'=IF(AND({name}<>"",{c["tip"]}{r}=""),1,0)', INT)
        a = r - ACC0 + 1
        auto(ws, r, c['bal'], (f'=IF({JCh["accok"]}{r}<>1,"",N({g("open")})+SUMIFS({zj_("net")},{zj_("acc_i")},{a})'
                               f'-SUMIFS({zj_("net")},{zj_("peer_i")},{a})+SUMIFS({ls_("wv")},{ls_("acc_i")},{a}))'), MONEY0)
    dv(ws, ','.join(ACC_TYPES), f'{c["type"]}{ACC0}:{c["type"]}{ACC1}')
    tip_rules(ws, c['tip'], ACC0, ACC1)

    c = CATc
    need_item = f'OR(t={CT["现付成本"]},t={CT["费用"]},t={CT["其他收入"]},t={CT["税费"]})'
    for i in range(N_CAT):
        r = CAT0 + i
        for k in ('name', 'type', 'item', 'note'):
            inp(ws, r, c[k], None)
        g = lambda k: f'{c[k]}{r}'
        name = tr(g('name'))
        helper(ws, r, JCh['cattype'], f'={code_of(g("type"), CAT_TYPES)}', INT)
        t, it = f'{JCh["cattype"]}{r}', f'{JCh["catitem"]}{r}'
        ni = need_item.replace('t=', f'{t}=')
        helper(ws, r, JCh['catitem'], f'=IF({ni},{code_of(g("item"), PL_ITEMS)},0)', INT)   # 只有这四类的项目才算
        inc = f'OR({it}={INCOME_ITEMS[0]},{it}={INCOME_ITEMS[1]})'
        filled = f'COUNTA({c["name"]}{r}:{c["note"]}{r})>0'
        pairs = [(f'{name}=""', '没填类别名称'), (wild(name), WILD_MSG), (dup_later(c['name'], r, CAT0), '类别名称重复（只认上面那个）'),
                 (f'{t}=0', '类型要从下拉选'),
                 (f'AND({ni},{tr(g("item"))}="")', '这个类型要选利润表项目'),
                 (f'AND({ni},{it}=0)', '利润表项目要从下拉选'),
                 (f'AND({t}={CT["其他收入"]},NOT({inc}))', '其他收入类要选「其他收入（待确认）」或「营业外收入」'),
                 (f'AND({t}<>{CT["其他收入"]},{ni},{inc})', '费用、成本、税费类不能选收入的项目'),
                 (f'AND(NOT({ni}),{tr(g("item"))}<>"")', '注意：这个类型不用选利润表项目（不算）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'NOT({filled})'), GEN)
        helper(ws, r, JCh['catok'], f'=IF(AND({name}<>"",OR({c["tip"]}{r}="",LEFT({c["tip"]}{r},2)="注意")),1,0)', INT)
    dv(ws, ','.join(CAT_TYPES), f'{c["type"]}{CAT0}:{c["type"]}{CAT1}')
    dv(ws, '=项目清单', f'{c["item"]}{CAT0}:{c["item"]}{CAT1}')
    tip_rules(ws, c['tip'], CAT0, CAT1)

    c = KWc
    for i in range(N_KW):
        r = KW0 + i
        for k in ('kw', 'plat', 'cls', 'note'):
            inp(ws, r, c[k], None)
        g = lambda k: f'{c[k]}{r}'
        helper(ws, r, JCh['kwplat'], f'={code_of(g("plat"), KW_PLATS)}', INT)
        helper(ws, r, JCh['kwcls'], f'={code_of(g("cls"), LS_CLS)}', INT)
        filled = f'COUNTA({c["kw"]}{r}:{c["note"]}{r})>0'
        pairs = [(f'{tr(g("kw"))}=""', '没填关键词'),
                 (f'AND({tr(g("plat"))}<>"",{JCh["kwplat"]}{r}=0)', '平台要从下拉选：抖店、视频号、淘宝（空＝所有平台）'),
                 (f'{JCh["kwcls"]}{r}=0', '归类要从下拉选')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'NOT({filled})'), GEN)
        helper(ws, r, JCh['kwok'], f'=IF(AND({tr(g("kw"))}<>"",{c["tip"]}{r}=""),1,0)', INT)
    dv(ws, ','.join(KW_PLATS), f'{c["plat"]}{KW0}:{c["plat"]}{KW1}')
    dv(ws, ','.join(LS_CLS), f'{c["cls"]}{KW0}:{c["cls"]}{KW1}')
    tip_rules(ws, c['tip'], KW0, KW1)
    for i in range(N_TIER):
        r = TIER0 + i
        helper(ws, r, JCh['tierok'], f'=IF(AND(ISNUMBER(B{r}),OR(ISNUMBER(A{r}),A{r}&""="")),1,0)', INT)

    # settings helpers
    vals = {'开账日': f'=IF(ISNUMBER(B{SET["open"]}),DATE(YEAR(B{SET["open"]}),MONTH(B{SET["open"]}),1),DATE(2026,1,1))',
            '截止日': f'=IF(ISNUMBER(B{SET["cut"]}),INT(B{SET["cut"]}),0)',   # 空着＝0（报表本当今天；录入本不用 TODAY，录一笔才不会整本重算）
            '开账年': f'=YEAR({HC}5)', '开账月': f'=MONTH({HC}5)',
            '待结天': f'=IF(ISNUMBER(B{SET["pend"]}),B{SET["pend"]},20)', '未收天': f'=IF(ISNUMBER(B{SET["unpaid"]}),B{SET["unpaid"]},30)',
            '单号前缀': f'=IF(TRIM(B{SET["prefix"]}&"")="","XS",TRIM(B{SET["prefix"]}&""))',
            '最后记录日': (f'=MAX(MAX({kd_("du")}),MAX({kd_("sd")}),MAX({zj_("du")}),MAX({yf_("du")}),MAX({gj_("du")}),MAX({ls_("du")}),'
                       f'MAX({tk_("du")}))'),
            '最后月序': f'=IF({HC}12=0,0,{mon(HC + "12", HC + "5")})',
            '不开单词': f'=TRIM(B{SET["skip"]}&"")'}
    for i, k in enumerate(HC_ITEMS):
        helper(ws, 5 + i, HC, vals[k], DATE if k in ('开账日', '截止日', '最后记录日') else GEN)
        nm(k, hc(k))


def fill_jc(wb, name=None, open_date=None, stores=None, accounts=None, cats=None, kws=None, tiers=None, cut=None, settings=None):
    """write the 基础资料 lists (presets by default)"""
    ws = wb[JC]
    if name is not None:
        ws.cell(SET['name'], 2, name)
    if open_date is not None:
        ws.cell(SET['open'], 2, open_date)
    if cut is not None:
        ws.cell(SET['cut'], 2, cut)
    for k, v in (settings or {}).items():
        ws.cell(SET[k], 2, v)
    for rows, r0, cols, keys in ((stores if stores is not None else [(s[0], s[1], s[2], s[3]) for s in P.STORES], ST0, STc,
                                  ('name', 'type', 'acct', 'bname', 'r0', 'state', 'note')),
                                 (accounts if accounts is not None else P.ACCOUNTS, ACC0, ACCc, ('name', 'type', 'open', 'note')),
                                 (cats if cats is not None else P.CATEGORIES, CAT0, CATc, ('name', 'type', 'item', 'note')),
                                 (kws if kws is not None else P.KEYWORDS, KW0, KWc, ('kw', 'plat', 'cls', 'note'))):
        for i, row in enumerate(rows):
            for k, v in zip(keys, row):
                if v is not None and v != '':
                    ws[f'{cols[k]}{r0 + i}'] = v
    if tiers is not None:
        for i in range(N_TIER):
            up, rt = tiers[i] if i < len(tiers) else (None, None)
            ws.cell(TIER0 + i, 1, up)
            ws.cell(TIER0 + i, 2, rt)


# ===================================================================== 往来单位
def sheet_dw(ws):
    c = DWc
    last = list_sheet(ws, DW_SPEC, c, DW_HIDDEN, DW1, '往来单位（工厂、外购供应商、物流、房东、个人…）',
                      '开单的「发货方」、资金台帐和应付登记的「往来单位」从这里选。工厂、外购供应商的应付＝期初应付－期初预付＋发货订单的成本'
                      '（对账成本优先，没有按预估成本）＋应付登记－资金台帐付货款；负数＝预付。员工不用在这里加（在【员工】）。名称不能重复，也不能有 * ? ~。',
                      {'name': 16, 'type': 10, 'ap0': 13, 'pp0': 13, 'contact': 10, 'phone': 13, 'note': 14, 'ap': 14, 'nrec': 12, 'tip': 30,
                       **{k: 7 for k in DW_HIDDEN}}, 'B4', TAB_BLUE, note_h=50)
    for r in range(R0, DW1 + 1):
        for k in DW_INPUT:
            inp(ws, r, c[k], None, MONEY0 if k in ('ap0', 'pp0') else None)
        g = lambda k: f'{c[k]}{r}'
        name = tr(g('name'))
        k_ = r - R0 + 1
        helper(ws, r, c['type_i'], f'={code_of(g("type"), DW_TYPES)}', INT)
        filled = f'COUNTA({c["name"]}{r}:{c["note"]}{r})>0'
        pairs = [(f'{name}=""', '没填名称'), (wild(name), WILD_MSG), (dup_later(c['name'], r, R0), '名称重复（只认上面那个）'),
                 (f'{g("type_i")}=0', '类型要从下拉选：工厂、外购供应商、物流、房东、个人、其他'),
                 (f'NOT({numok(g("ap0"), g("pp0"))})', '期初应付、期初预付要填数字'),
                 (f'IFERROR(MATCH({esc(name)},员工,0),0)>0', '注意：员工里也有这个名字（往来对象先认往来单位）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'NOT({filled})'), GEN)
        helper(ws, r, c['ok'], f'=IF(AND({name}<>"",OR({g("tip")}="",LEFT({g("tip")},2)="注意")),1,0)', INT)
        auto(ws, r, c['ap'], (f'=IF({g("ok")}<>1,"",N({g("ap0")})-N({g("pp0")})+SUMIFS({kd_("cu")},{kd_("mk_i")},{k_},{kd_("shp")},1)'
                              f'+SUMIFS({yf_("amt")},{yf_("p_i")},{k_},{yf_("ok")},1)+SUMIFS({zj_("net")},{zj_("p_i")},{k_},{zj_("eff")},{CT["付货款"]}))'),
             MONEY0)
        auto(ws, r, c['nrec'], f'=IF({g("ok")}<>1,"",COUNTIFS({kd_("mk_i")},{k_},{kd_("f_ur")},1))', INT)
    dv(ws, ','.join(DW_TYPES), f'{c["type"]}{R0}:{c["type"]}{DW1}')
    finish(ws, c, DW_HIDDEN, c['tip'], DW1, last)
    nm('单位', dw_('name'))
    nm('单位有效', dw_('ok'))
    nm('单位类型码', dw_('type_i'))


# ===================================================================== 员工
def sheet_yg(ws):
    c = YGc
    last = list_sheet(ws, YG_SPEC, c, YG_HIDDEN, YG1, '员工（工资的基础资料）',
                      '一人一行：部门、工资计入（销售费用／管理费用）、基本工资、月休天数、全勤奖、提成率（零售、经销商、回购按「销售员」的开单，'
                      '主播按「主播」的开单；比例填 3% 或 0.03 都可以）。零售按阶梯填「是」＝零售业绩按【基础资料】⑥ 分段累进。【工资表】每个月从这里带，'
                      '可以在工资表直接改。离职的填离职日期（工资表不再提醒）。',
                      {'name': 10, 'dept': 9, 'to': 9, 'base': 10, 'rest': 8, 'full': 8, 'r_rt': 8, 'r_dl': 8, 'r_rb': 8, 'r_an': 8, 'tier': 8,
                       'ind': 11, 'outd': 11, 'note': 12, 'adv': 12, 'tip': 30, **{k: 7 for k in YG_HIDDEN}}, 'B4', TAB_BLUE, note_h=52)
    for r in range(R0, YG1 + 1):
        for k in YG_INPUT:
            fmt = MONEY0 if k in ('base', 'full') else (RATE if k.startswith('r_') else (DATE if k in ('ind', 'outd') else None))
            inp(ws, r, c[k], None, fmt)
        g = lambda k: f'{c[k]}{r}'
        name = tr(g('name'))
        e = r - R0 + 1
        helper(ws, r, c['to_i'], f'=IF({tr(g("to"))}="",1,{code_of(g("to"), WAGE_TO)})', INT)
        helper(ws, r, c['rest_u'], f'=IF(ISNUMBER({g("rest")}),{g("rest")},3)', GEN)
        helper(ws, r, c['full_u'], f'=N({g("full")})', GEN)
        helper(ws, r, c['tier_u'], f'=IF({tr(g("tier"))}="是",1,0)', INT)
        rates = ','.join(f'OR({tr(g(k))}="",ISNUMBER({rate_of(g(k))}))' for k in ('r_rt', 'r_dl', 'r_rb', 'r_an'))
        filled = f'COUNTA({c["name"]}{r}:{c["note"]}{r})>0'
        pairs = [(f'{name}=""', '没填姓名'), (wild(name), WILD_MSG), (dup_later(c['name'], r, R0), '姓名重复（只认上面那个）'),
                 (f'{g("to_i")}=0', '工资计入要从下拉选：销售费用、管理费用'),
                 (f'NOT({numok(g("base"), g("rest"), g("full"))})', '基本工资、月休天数、全勤奖要填数字'),
                 (f'NOT(AND({rates}))', '提成率要填数字（3% 或 0.03）'),
                 (f'AND({tr(g("tier"))}<>"",{tr(g("tier"))}<>"是")', '零售按阶梯只认「是」或空着'),
                 (f'OR(AND({tr(g("ind"))}<>"",NOT(ISNUMBER({g("ind")}))),AND({tr(g("outd"))}<>"",NOT(ISNUMBER({g("outd")}))))', DATE_BAD)]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'NOT({filled})'), GEN)
        helper(ws, r, c['ok'], f'=IF(AND({name}<>"",{g("tip")}=""),1,0)', INT)
        p = PARTY_EMP_OFF + e
        auto(ws, r, c['adv'], (f'=IF({g("ok")}<>1,"",-SUMIFS({zj_("net")},{zj_("p_i")},{p},{zj_("eff")},{CT["预支借支"]})'
                               f'-SUMIFS({gz_("adv")},{gz_("e_i")},{e},{gz_("ok")},1))'), MONEY0)
    dv(ws, ','.join(WAGE_TO), f'{c["to"]}{R0}:{c["to"]}{YG1}')
    dv(ws, '是', f'{c["tier"]}{R0}:{c["tier"]}{YG1}')
    finish(ws, c, YG_HIDDEN, c['tip'], YG1, last)
    nm('员工', yg_('name'))
    nm('员工有效', yg_('ok'))


def fill_rows(ws, cols, rows, keys, r0=R0):
    for i, row in enumerate(rows):
        for k in keys:
            v = row.get(k)
            if v is not None and v != '':
                ws[f'{cols[k]}{r0 + i}'] = v


# ===================================================================== 期初余额
def sheet_qc(ws):
    c = QCc
    last = list_sheet(ws, QC_SPEC, c, QC_HIDDEN, QC1, '期初余额（开账那天：其他应收应付、存货、待摊、应付工资、实收资本…）',
                      '账户的期初在【基础资料】③，店铺的期初待结算在【基础资料】②，工厂、供应商的期初应付预付在【往来单位】；其他的在这里一项一行，'
                      '金额填正数。其他应收（借支、个人开支、押金保证金…）、其他应付要填往来单位或员工（以后资金台帐同一个对象的往来接着算）。'
                      '开账那天的未分配利潤自动倒算（资产－负债－实收资本）。',
                      {'item': 12, 'party': 16, 'amt': 14, 'note': 30, 'tip': 30, **{k: 7 for k in QC_HIDDEN}}, 'A4', TAB_BLUE, note_h=52)
    for r in range(R0, QC1 + 1):
        for k in QC_INPUT:
            inp(ws, r, c[k], None, MONEY0 if k == 'amt' else None)
        g = lambda k: f'{c[k]}{r}'
        helper(ws, r, c['it'], f'={code_of(g("item"), QC_ITEMS)}', INT)
        helper(ws, r, c['p_i'], f'={party_pos(tr(g("party")))}', INT)
        filled = f'COUNTA({c["item"]}{r}:{c["note"]}{r})>0'
        pairs = [(f'{g("it")}=0', '项目要从下拉选'), (f'NOT(ISNUMBER({g("amt")}))', '金额要填数字'),
                 (f'{g("p_i")}=-1', '往来单位／员工不在表里（或那一行有红字）'),
                 (f'AND(OR({g("it")}=1,{g("it")}=2),{g("p_i")}=0)', '注意：没填往来单位（算在「未指定」）'),
                 (f'AND({g("it")}>2,{g("p_i")}<>0)', '注意：这个项目不用填往来单位（不算）'),
                 (f'N({g("amt")})<0', '注意：金额一般填正数（负数照样算）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'NOT({filled})'), GEN)
        helper(ws, r, c['ok'], f'=IF(AND({filled},OR({g("tip")}="",LEFT({g("tip")},2)="注意")),1,0)', INT)
    dv(ws, ','.join(QC_ITEMS), f'{c["item"]}{R0}:{c["item"]}{QC1}')
    dv(ws, '=L_单位', f'{c["party"]}{R0}:{c["party"]}{QC1}', warn=True)
    finish(ws, c, QC_HIDDEN, c['tip'], QC1, last)


# ===================================================================== 填写说明
def sheet_gd(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide99.ENTRY_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(15, 15 * (1 + int(text_width(line) // 118)))
            x += 1
        x += 1


def sheet_msg(ws):
    ws.sheet_state = 'hidden'
    for i, m in enumerate(MSGS, 1):
        ws.cell(i, 1, m)
    ws.column_dimensions['A'].width = 90
    nm('提示', f"'{MSG}'!$A$1:$A${len(MSGS) + 5}")


def common_names():
    nm('店铺', rng(JC, STc['name'], ST0, ST1))
    nm('店铺类型码', rng(JC, JCh['sttype'], ST0, ST1))
    nm('店铺账户序', rng(JC, JCh['stacc'], ST0, ST1))
    nm('店铺有效', rng(JC, JCh['stok'], ST0, ST1))
    nm('店铺后台行数', rng(JC, JCh['stdd'], ST0, ST1))
    nm('店铺后台名', rng(JC, STc['bname'], ST0, ST1))
    nm('店铺期初', rng(JC, STc['r0'], ST0, ST1))
    nm('账户', rng(JC, ACCc['name'], ACC0, ACC1))
    nm('账户类型码', rng(JC, JCh['acctype'], ACC0, ACC1))
    nm('账户有效', rng(JC, JCh['accok'], ACC0, ACC1))
    nm('账户期初', rng(JC, ACCc['open'], ACC0, ACC1))
    nm('类别', rng(JC, CATc['name'], CAT0, CAT1))
    nm('类别类型码', rng(JC, JCh['cattype'], CAT0, CAT1))
    nm('类别项目码', rng(JC, JCh['catitem'], CAT0, CAT1))
    nm('类别有效', rng(JC, JCh['catok'], CAT0, CAT1))
    nm('关键词', rng(JC, KWc['kw'], KW0, KW1))
    nm('关键词平台码', rng(JC, JCh['kwplat'], KW0, KW1))
    nm('关键词归类码', rng(JC, JCh['kwcls'], KW0, KW1))
    nm('关键词有效', rng(JC, JCh['kwok'], KW0, KW1))
    nm('阶梯上限', rng(JC, 'A', TIER0, TIER1))
    nm('阶梯比例', rng(JC, 'B', TIER0, TIER1))
    nm('阶梯有效', rng(JC, JCh['tierok'], TIER0, TIER1))
    nm('项目清单', f"'{MSG}'!$C$1:$C${len(PL_ITEMS)}")

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    nm('L_店铺', dyn(JC, STc['name'], ST0, ST1))
    nm('L_账户', dyn(JC, ACCc['name'], ACC0, ACC1))
    nm('L_类别', dyn(JC, CATc['name'], CAT0, CAT1))
    nm('L_单位', dyn(DW, DWc['name'], R0, DW1))
    nm('L_员工', dyn(YG, YGc['name'], R0, YG1))


def build_entry():
    import entry99b
    import entry99c
    import entry99d
    MSGS[1:] = []
    NAMES.clear()
    ENTRY_PRINT.clear()
    USED.clear()
    wb = Workbook()
    wb.remove(wb.active)
    for s in ENTRY_SHEETS:
        wb.create_sheet(s)
    common_names()
    sheet_gd(wb[GD])
    sheet_jc(wb[JC])
    fit_tips(wb[JC], hdr_row=4)
    for s, fn in ((DW, sheet_dw), (YG, sheet_yg), (KD, entry99b.sheet_kd), (GJ, entry99b.sheet_gj), (ZJ, entry99c.sheet_zj),
                  (YF, entry99b.sheet_yf), (DD, entry99d.sheet_dd), (LS, entry99d.sheet_ls), (TK, entry99d.sheet_tk),
                  (KQ, entry99c.sheet_kq), (GZ, entry99c.sheet_gz), (QC, sheet_qc)):
        fn(wb[s])
        fit_tips(wb[s])
    counts(wb[JC])
    m = wb[MSG]
    sheet_msg(m)
    for i, t in enumerate(PL_ITEMS, 1):
        m.cell(i, 3, t)
    for i, t in enumerate(LS_CLS, 1):
        m.cell(i, 4, t)
    nm('归类名', f"'{MSG}'!$D$1:$D${len(LS_CLS)}")
    for i, t in enumerate(CAT_TYPES, 1):
        m.cell(i, 5, t)
    nm('类型名', f"'{MSG}'!$E$1:$E${len(CAT_TYPES)}")
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    wb.active = wb.sheetnames.index(KD)
    return wb


def counts(ws):
    """hidden counts for 首页: red rows and 注意 rows of every entry sheet (AU5.. red, then 注意)"""
    tips = {'基础资料': [rng(JC, STc['tip'], ST0, ST1), rng(JC, ACCc['tip'], ACC0, ACC1), rng(JC, CATc['tip'], CAT0, CAT1),
                     rng(JC, KWc['tip'], KW0, KW1)],
            '往来单位': [dw_('tip')], '员工': [yg_('tip')], '销售开单': [kd_('tip')], '改价登记': [gj_('tip')], '资金台帐': [zj_('tip')],
            '应付登记': [yf_('tip')], '平台订单': [dd_('tip')], '平台流水': [ls_('tip')], '平台退款': [tk_('tip')], '考勤': [kq_('tip')],
            '工资表': [gz_('tip')], '期初余额': [qc_('tip')]}
    head(ws, 4, HC2, '红字／注意几行', helper=True)
    ws.column_dimensions[HC2].hidden = True
    n = len(COUNT_SHEETS)
    for i, s_ in enumerate(COUNT_SHEETS):
        red = '+'.join(f'SUMPRODUCT(({t}<>"")*(LEFT({t},2)<>"注意")*(LEFT({t},1)<>"（"))' for t in tips[s_])
        att = '+'.join(f'SUMPRODUCT((LEFT({t},2)="注意")*1)' for t in tips[s_])
        helper(ws, 5 + i, HC2, f'={red}', INT)
        helper(ws, 5 + n + i, HC2, f'={att}', INT)


def fill_presets(wb):
    fill_jc(wb)
