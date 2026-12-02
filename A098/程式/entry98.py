"""A098 录入本（一）：基础资料、商品资料、客户、供应商（主档），和别的表要用的名称。
问题提示公式只算编号，文字在隐藏的「提示文字」；红＝要改（这一行不算）、橙「注意」＝看一下、灰＝说明；淡绿＝自动带的预设值，可以直接改。"""
from openpyxl.styles import Alignment
from ebase98 import *
from presets98 import SETTINGS, ACCOUNTS, CATEGORIES, LOCATIONS, PROD_CATS, BRANDS, UNITS, CUSTOMERS, RETAIL

MID = Alignment(vertical='center')


def dyn_list(name, sheet, col_, r0, r1):
    """a drop-down list that stops at the last filled cell (OFFSET is only used by the drop-down, never by a formula)"""
    lx = f"LOOKUP(2,1/(LEN('{sheet}'!${col_}${r0}:${col_}${r1})>0),ROW('{sheet}'!${col_}${r0}:${col_}${r1}))"
    nm(name, f"OFFSET('{sheet}'!${col_}${r0},0,0,MAX(1,IFERROR({lx},{r0})-{r0 - 1}),1)")


def jc_(c, r0, r1):
    return rng(JC, c, r0, r1)


# ───────────────────────────── 基础资料
def sheet_jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '基础资料', 'Y')
    note(ws, '① 设置：开账日期以前的单据不算（账户、商品、客户、供应商、往来款的期初＝开账那天开始时的数）；国补的比例、单件上限、国补补贴记在哪个客户；'
             '进货、销货位置空着按默认位置。② 资金账户：资金台帐的账户，期初余额＝开账那天账上的钱，可以往下加。③ 收支类别：资金台帐的分类，「类型」决定怎么记'
             '（收货款、付货款冲应收应付；费用、其他收入按「利润表项目」进利润表；往来款、借款、股东投入各算一个余额，期初填在「期初余额」）。'
             '④ 位置（门店、仓库）、⑤ 品类、⑥ 品牌、⑦ 单位是下拉清单的选项，可以加、可以改。名称都不能重复。', 'Y', height=58)
    for c, t in (('A', '① 设置'), ('D', '② 资金账户'), ('K', '③ 收支类别'), ('R', '④ 位置'), ('U', '⑤ 品类'), ('W', '⑥ 品牌'),
                 ('Y', '⑦ 单位')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'], height=34)
    heads(ws, 4, 'D', ['账户名称', '类型', '期初余额\n（开账那天）', '账号', '备注', '这一行的问题'], height=34)
    heads(ws, 4, 'K', ['类别名称', '类型', '利润表项目\n（费用、其他收入才选）', '期初余额\n（往来款、借款、\n股东投入才填）', '说明', '这一行的问题'],
          height=46)
    heads(ws, 4, 'R', ['位置', '备注'])
    head(ws, 4, 'U', '品类')
    head(ws, 4, 'W', '品牌')
    head(ws, 4, 'Y', '单位')
    ws.row_dimensions[4].height = 46                   # 几块共用第 4 列表头，取最高的（③ 收支类别的表头三行）
    for k, r in SET.items():
        plain(ws, r, 'A', SET_LABELS[k], wrap=True)
        fmt = DATE if k == 'open' else ('0%' if k in PCT_KEYS else ('#,##0' if k in ('gb_cap', 'life', 'term') else None))
        c = inp(ws, r, 'B', SETTINGS.get(k), fmt)
        c.alignment = A_WRAP
    # ② 资金账户
    for i in range(N_ACC):
        r = ACC0 + i
        row = ACCOUNTS[i] if i < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(('name', 'type', 'open', 'no', 'note'), row):
            inp(ws, r, ACCc[k], v, {'open': MONEY0, 'no': TEXT}.get(k)).alignment = MID
        n, t, o = (f'{ACCc[k]}{r}' for k in ('name', 'type', 'open'))
        nk = tr(n)
        first = f'IFERROR(MATCH({esc(nk)},{jc_(ACCc["name"], ACC0, ACC1)},0),0)={i + 1}'
        helper(ws, r, JCH['acc_t'], f'=IF({tr(t)}="",{len(ACC_TYPES)},IFERROR(MATCH({tr(t)},{jc_(TYPES_COL["at"], 5, 4 + len(ACC_TYPES))},0),'
                                    f'{len(ACC_TYPES)}))', INT)
        tip = f'{ACCc["tip"]}{r}'
        helper(ws, r, JCH['acc_ok'], f'=IF(AND({nk}<>"",{first},NOT({red_of(tip)})),1,0)', INT)
        pairs = [(f'{nk}=""', '没填账户名称（这一行别的栏有内容）'),
                 (f'NOT({first})', '账户名称跟上面的重复了（只认上面那一行）'),
                 (wild(nk), '名称里不要有 * ? ~（会对错）'),
                 (f'NOT({numok(o)})', '期初余额要填数字'),
                 (f'AND({tr(t)}<>"",ISNA(MATCH({tr(t)},{jc_(TYPES_COL["at"], 5, 4 + len(ACC_TYPES))},0)))', '注意：类型不在清单里（按「其他」）')]
        auto(ws, r, ACCc['tip'], codechain(pairs, empty_if=f'LEN({n}&{t}&{o}&{ACCc["no"]}{r}&{ACCc["note"]}{r})=0'))
    # ③ 收支类别
    nt = len(CAT_TYPES)
    ct_list = jc_(TYPES_COL['ct'], 5, 4 + nt)
    it_list = jc_(TYPES_COL['it'], 5, 4 + len(ITEMS))
    for i in range(N_CAT):
        r = CAT0 + i
        row = CATEGORIES[i] if i < len(CATEGORIES) else (None,) * 5
        for k, v in zip(('name', 'type', 'item', 'open', 'note'), row):
            inp(ws, r, CATc[k], v, {'open': MONEY0}.get(k)).alignment = A_WRAP if k == 'note' else MID
        n, t, it, o = (f'{CATc[k]}{r}' for k in ('name', 'type', 'item', 'open'))
        nk = tr(n)
        first = f'IFERROR(MATCH({esc(nk)},{jc_(CATc["name"], CAT0, CAT1)},0),0)={i + 1}'
        tc = f'{JCH["cat_t"]}{r}'
        helper(ws, r, JCH['cat_t'], f'=IF({tr(t)}="",0,IFERROR(MATCH({tr(t)},{ct_list},0),0))', INT)
        raw = f'IFERROR(MATCH({tr(it)},{it_list},0),0)'
        okf = lambda typ: ' OR(' + ','.join(f'{raw}={x}' for x in ITEM_OK[typ]) + ')'
        helper(ws, r, JCH['cat_i'], f'=IF({tc}={CT["费用"]},IF({okf(CT["费用"])},{raw},{ITEM_DEFAULT[CT["费用"]]}),'
                                    f'IF({tc}={CT["其他收入"]},IF({okf(CT["其他收入"])},{raw},{ITEM_DEFAULT[CT["其他收入"]]}),0))', INT)
        tip = f'{CATc["tip"]}{r}'
        helper(ws, r, JCH['cat_ok'], f'=IF(AND({nk}<>"",{first},{tc}>0,NOT({red_of(tip)})),1,0)', INT)
        bal_t = f'OR({tc}={CT["往来款"]},{tc}={CT["借款"]},{tc}={CT["股东投入"]})'
        pairs = [(f'{nk}=""', '没填类别名称（这一行别的栏有内容）'),
                 (f'NOT({first})', '类别名称跟上面的重复了（只认上面那一行）'),
                 (wild(nk), '名称里不要有 * ? ~（会对错）'),
                 (f'{tc}=0', '类型不认得（从下拉选：收货款、付货款、费用、其他收入、往来款、借款、股东投入、股东取款、购置资产、内部转账）'),
                 (f'NOT({numok(o)})', '期初余额要填数字'),
                 (f'AND(N({o})<>0,NOT({bal_t}))', '期初余额只有往来款、借款、股东投入才填（别的不算）'),
                 (f'AND({tc}={CT["费用"]},{tr(it)}<>"",NOT({okf(CT["费用"])}))',
                  '利润表项目不对（费用选销售费用、管理费用、财务费用、税金及附加、营业外支出、所得税费用）'),
                 (f'AND({tc}={CT["其他收入"]},{tr(it)}<>"",NOT({okf(CT["其他收入"])}))',
                  '利润表项目不对（其他收入选其他业务收入、营业外收入、冲减营业成本、冲减财务费用）'),
                 (f'AND({tc}={CT["费用"]},{tr(it)}="")', '注意：没选利润表项目（按管理费用）'),
                 (f'AND({tc}={CT["其他收入"]},{tr(it)}="")', '注意：没选利润表项目（按营业外收入）'),
                 (f'AND({tr(it)}<>"",{tc}<>{CT["费用"]},{tc}<>{CT["其他收入"]})', '注意：只有费用、其他收入才看利润表项目（这一行不用选）')]
        auto(ws, r, CATc['tip'], codechain(pairs, empty_if=f'LEN({n}&{t}&{it}&{o})=0'))
    # ④ 位置 ⑤ 品类 ⑥ 品牌 ⑦ 单位
    for i in range(N_LOC):
        r = LOC0 + i
        row = LOCATIONS[i] if i < len(LOCATIONS) else (None, None)
        inp(ws, r, LOCc['name'], row[0]).alignment = MID
        inp(ws, r, LOCc['note'], row[1]).alignment = MID
        nk = tr(f'{LOCc["name"]}{r}')
        helper(ws, r, JCH['loc_ok'], f'=IF(AND({nk}<>"",IFERROR(MATCH({esc(nk)},{jc_(LOCc["name"], LOC0, LOC1)},0),0)={i + 1}),1,0)', INT)
    for c0, n_, r0, vals in ((PCc, N_PC, PC0, PROD_CATS), (BRc, N_BR, BR0, BRANDS), (UNc, N_UN, UN0, UNITS)):
        for i in range(n_):
            inp(ws, r0 + i, c0, vals[i] if i < len(vals) else None).alignment = MID
    for r in range(5, max(ACC1, CAT1) + 1):
        ws.row_dimensions[r].height = 30 if r <= SET[SET_KEYS[-1]] else 18
    widths(ws, {'A': 34, 'B': 22, 'C': 2, 'D': 16, 'E': 8, 'F': 12, 'G': 14, 'H': 18, 'I': 30, 'J': 2, 'K': 12, 'L': 9, 'M': 16,
                'N': 14, 'O': 60, 'P': 34, 'Q': 2, 'R': 8, 'S': 12, 'T': 2, 'U': 9, 'V': 2, 'W': 9, 'X': 2, 'Y': 7})
    ws.freeze_panes = 'A5'
    # 隐藏的类型清单（下拉用）
    for key, vals, label_ in (('xs', XS_TYPES, '销货类型'), ('jh', JH_TYPES, '进货类型'), ('tz', TZ_TYPES, '调整类型'),
                              ('wt', WT_TYPES, '往来调整类型'), ('ct', CAT_TYPES, '类别类型'), ('it', ITEMS, '利润表项目'),
                              ('at', ACC_TYPES, '账户类型'), ('ck', CUS_KINDS, '客户类型'), ('yes', [YES], '是')):
        c = TYPES_COL[key]
        helper(ws, 4, c, label_)
        for i, t in enumerate(vals):
            helper(ws, 5 + i, c, t)
        nm(label_ + '清单', f"'{JC}'!${c}$5:${c}${4 + len(vals)}")
    for c in list(JCH.values()) + list(TYPES_COL.values()):
        ws.column_dimensions[c].hidden = True
    nm('账户', jc_(ACCc['name'], ACC0, ACC1))
    nm('账户期初', jc_(ACCc['open'], ACC0, ACC1))
    nm('账户类型码', jc_(JCH['acc_t'], ACC0, ACC1))
    nm('账户有效', jc_(JCH['acc_ok'], ACC0, ACC1))
    nm('类别', jc_(CATc['name'], CAT0, CAT1))
    nm('类别期初', jc_(CATc['open'], CAT0, CAT1))
    nm('类别类型码', jc_(JCH['cat_t'], CAT0, CAT1))
    nm('类别项目码', jc_(JCH['cat_i'], CAT0, CAT1))
    nm('类别有效', jc_(JCH['cat_ok'], CAT0, CAT1))
    nm('位置', jc_(LOCc['name'], LOC0, LOC1))
    nm('位置有效', jc_(JCH['loc_ok'], LOC0, LOC1))
    nm('品类', jc_(PCc, PC0, PC1))
    nm('品牌', jc_(BRc, BR0, BR1))
    for name_, c0, r0, r1 in (('账户下拉', ACCc['name'], ACC0, ACC1), ('类别下拉', CATc['name'], CAT0, CAT1),
                              ('位置下拉', LOCc['name'], LOC0, LOC1), ('品类下拉', PCc, PC0, PC1), ('品牌下拉', BRc, BR0, BR1),
                              ('单位下拉', UNc, UN0, UN1)):
        dyn_list(name_, JC, c0, r0, r1)
    dv(ws, '=账户类型清单', f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}', warn=True)
    dv(ws, '=类别类型清单', f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, '=利润表项目清单', f'{CATc["item"]}{CAT0}:{CATc["item"]}{CAT1}')
    dv(ws, '=位置下拉', f'B{SET["loc_jh"]}:B{SET["loc_xs"]}')
    dv(ws, '=客户下拉', f'B{SET["gb_party"]}', warn=True)
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    nm('前缀_销', setting('pre_xs'))
    nm('前缀_进', setting('pre_jh'))


def sheet_jc_helpers(ws):
    """hidden cells the other sheets and the report book read (needs every table's columns, so it runs last)"""
    loc_pos = lambda k: f'IFERROR(MATCH({esc(tr(setting(k)))},位置,0),1)'
    mx = lambda f: f'IFERROR(_xlfn.MAXIFS({f("du")},{f("ok")},1),0)'
    mn = lambda f: f'IFERROR(_xlfn.MINIFS({f("du")},{f("ok")},1),0)'
    tabs = (xs_, jh_, zj_, tz_, wt_)
    red = lambda f: f'SUM({f("err")})'
    warn = lambda f: f'COUNTIF({f("tip")},"注意*")'
    mins = ','.join(f'IF({mn(f)}>0,{mn(f)},99999)' for f in tabs)
    redtips = lambda r_: f'COUNTIF({r_},"?*")-COUNTIF({r_},"注意*")-COUNTIF({r_},"（*")'
    gb = tr(setting('gb_party'))
    vals = {'开账日': '=' + dateval(setting('open')),
            '零售客户序': f'=MAX(0,{lookup_pos("客户键", "客户有效", f'"{RETAIL}"')})',
            '国补单位序': f'=IF({gb}="",0,MAX(0,{lookup_pos("客户键", "客户有效", gb)}))',
            '国补比例': f'=IF({tr(setting("gb_rate"))}="",0.15,{pct(setting("gb_rate"))})',
            '国补上限': f'=IF(ISNUMBER({setting("gb_cap")}),MAX(0,{setting("gb_cap")}),0)',
            '进货位置序': '=' + loc_pos('loc_jh'), '销货位置序': '=' + loc_pos('loc_xs'),
            '默认月数': f'=IF(AND(ISNUMBER({setting("life")}),N({setting("life")})>0),INT({setting("life")}),60)',
            '默认残值率': f'=IF(ISNUMBER({setting("salv")}),{pct(setting("salv"))},0.05)',
            '账龄天数': f'=IF(AND(ISNUMBER({setting("term")}),N({setting("term")})>0),{setting("term")},30)',
            '最后记录日': '=MAX(' + ','.join(mx(f) for f in tabs) + ')',
            '最早记录日': f'=IF(MIN({mins})=99999,0,MIN({mins}))',
            '销货红字': '=' + red(xs_), '销货注意': '=' + warn(xs_), '进货红字': '=' + red(jh_), '进货注意': '=' + warn(jh_),
            '资金红字': '=' + red(zj_), '资金注意': '=' + warn(zj_), '调整红字': '=' + red(tz_), '往来调整红字': '=' + red(wt_),
            '商品红字': '=' + redtips(sp_('tip')), '商品注意': f'=COUNTIF({sp_("tip")},"注意*")',
            '客户红字': '=' + redtips(kh_('tip')), '供应商红字': '=' + redtips(gy_('tip')), '资产红字': '=' + red(fa_),
            '基础资料红字': (f'={redtips(jc_(ACCc["tip"], ACC0, ACC1))}+{redtips(jc_(CATc["tip"], CAT0, CAT1))}'
                       f'+IF({dateval(setting("open"))}=0,1,0)+IF(AND({gb}<>"",{lookup_pos("客户键", "客户有效", gb)}<=0),1,0)'
                       f'+IF(COUNTIF(账户有效,1)=0,1,0)'),
            '商品个数': f'=COUNTIF({sp_("ok")},1)', '客户个数': f'=COUNTIF({kh_("ok")},1)', '供应商个数': f'=COUNTIF({gy_("ok")},1)'}
    fmts = {'开账日': DATE, '最后记录日': DATE, '最早记录日': DATE, '国补比例': '0%', '默认残值率': '0%'}
    for i, k in enumerate(HC_ITEMS):
        r = 5 + i
        helper(ws, r, HC_LABEL, k)
        helper(ws, r, HC, vals[k], fmts.get(k, INT))
        nm(k, hc(k))
    for c in (HC_LABEL, HC):
        ws.column_dimensions[c].hidden = True
    # 设置的问题（红字算进「基础资料红字」）
    from openpyxl.formatting.rule import FormulaRule
    cf_bad(ws, f'B{SET["open"]}', f'{dateval(setting("open"))}=0')
    cf_bad(ws, f'B{SET["gb_party"]}', f'AND({gb}<>"",{lookup_pos("客户键", "客户有效", gb)}<=0)')


def master_common(ws, c, r, r1, keycol='name'):
    """seq, key, first for a master list row"""
    k = f'{c["key"]}{r}'
    auto(ws, r, c['seq'], f'=IF({tr(c[keycol] + str(r))}="","",ROW()-{R0 - 1})', INT)
    helper(ws, r, c['key'], f'={tr(c[keycol] + str(r))}')
    helper(ws, r, c['first'], f'=IF({k}="",0,IF(IFERROR(MATCH({esc(k)},${c["key"]}${R0}:${c["key"]}${r1},0),0)=ROW()-{R0 - 1},1,0))')
    return k


# ───────────────────────────── 商品资料
def sheet_sp(ws):
    c = SPc
    last = list_sheet(ws, SP_SPEC, c, SP_HIDDEN, SP1, '商品资料',
                      '一个型号一行。★ 型号不能重复（进货、销货、库存调整都用型号找商品）；品名、品类、品牌会带到进货、销货登记。'
                      '参考进价＝进货单价的预设（没有库存时的成本也用它），参考售价＝销货单价的预设。国补比例空着＝【基础资料】的默认（15%）。'
                      '预警值：门店＋仓库的结存少到这个数（含）报表本就提醒。期初＝开账那天开始时各位置的库存数量（位置 1～4 照【基础资料】④ 的顺序）；'
                      '淡绿的期初单价＝参考进价、期初金额＝数量合计×单价，可以直接改。不卖的型号选「停用」（以前的帐照样算），不要删掉。',
                      {'seq': 6, 'code': 20, 'name': 16, 'cat': 8, 'brand': 8, 'unit': 6, 'cost': 11, 'price': 11, 'gb': 8, 'warn': 8,
                       'q1': 9, 'q2': 9, 'q3': 9, 'q4': 9, 'c0': 11, 'v0': 12, 'stop': 6, 'note': 18, 'tip': 40,
                       **{k: 8 for k in SP_HIDDEN}},
                      'C4', TAB_BLUE, note_h=58, hdr_h=78)
    for j, k in enumerate(SP_Q):
        cell = ws[f'{c[k]}3']
        cell.value = f'="期初数量"&CHAR(10)&IF(TRIM(\'{JC}\'!${LOCc["name"]}${LOC0 + j}&"")="","位置{j + 1}",TRIM(\'{JC}\'!${LOCc["name"]}${LOC0 + j}&""))'
    B = lambda k, r: f'{c[k]}{r}'
    fm = {'code': TEXT, 'cost': PRICE, 'price': PRICE, 'gb': '0%', 'warn': NUM, **{k: NUM for k in SP_Q}}
    for r in range(R0, SP1 + 1):
        for k in SP_INPUT:
            inp(ws, r, c[k], None, fm.get(k))
        k_ = master_common(ws, c, r, SP1, 'code')
        cost, c0, v0 = B('cost', r), B('c0', r), B('v0', r)
        qs = [B(k, r) for k in SP_Q]
        q0 = B('q0', r)
        helper(ws, r, c['q0'], '=' + '+'.join(f'N({x})' for x in qs), NUM)
        calc_cell(ws, r, c['c0'], f'=IF(ISNUMBER({cost}),{cost},"")', PRICE)
        calc_cell(ws, r, c['v0'], f'=IF(AND({q0}<>0,ISNUMBER({c0})),ROUND({q0}*{c0},2),"")', MONEY0)
        tip = B('tip', r)
        helper(ws, r, c['ok'], f'=IF(AND({k_}<>"",{B("first", r)}=1,NOT({red_of(tip)})),1,0)', INT)
        helper(ws, r, c['v0v'], f'=IF(AND({B("ok", r)}=1,ISNUMBER({v0})),{v0},0)', MONEY0)
        cat_, br_ = tr(B('cat', r)), tr(B('brand', r))
        helper(ws, r, c['pci'], f'=IF({cat_}="",0,IFERROR(MATCH({esc(cat_)},品类,0),0))', INT)
        helper(ws, r, c['bri'], f'=IF({br_}="",0,IFERROR(MATCH({esc(br_)},品牌,0),0))', INT)
        gbv = rate_of(B('gb', r))
        helper(ws, r, c['gbr'], f'=IF({tr(B("gb", r))}="",国补比例,IF(ISNUMBER({gbv}),{gbv},国补比例))', '0%')
        blank = 'LEN(' + '&'.join(B(k, r) for k in SP_INPUT) + ')=0'
        locname = lambda j: f'TRIM(\'{JC}\'!${LOCc["name"]}${LOC0 + j}&"")'
        pairs = [(f'{k_}=""', '没填型号（这一行别的栏有内容）'),
                 (f'{B("first", r)}=0', '型号跟上面的重复了（只认上面那一行）'),
                 (wild(k_), '型号里不要有 * ? ~（会对错）'),
                 (f'NOT({numok(cost, B("price", r), B("warn", r), c0, v0, *qs)})', '进价、售价、预警值、期初要填数字'),
                 (f'AND({tr(B("gb", r))}<>"",NOT(AND(ISNUMBER({gbv}),N({gbv})>=0,N({gbv})<=1)))', '国补比例填 0%～100%（例如 15%）'),
                 (f'AND({q0}<>0,NOT(ISNUMBER({v0})))', '注意：有期初数量，没有期初金额（成本先按 0 算；填参考进价或期初单价）'),
                 ('OR(' + ','.join(f'N({qs[j]})<0' for j in range(4)) + ')', '注意：期初数量是负数'),
                 ('OR(' + ','.join(f'AND(N({qs[j]})<>0,{locname(j)}="")' for j in range(4)) + ')',
                  '注意：有期初数量的位置在【基础资料】④ 没有名称（数量照算，位置那栏是空的）'),
                 (f'AND({cat_}<>"",{B("pci", r)}=0)', '注意：品类不在【基础资料】⑤ 的清单里（销售分析算在「其他」）'),
                 (f'AND({br_}<>"",{B("bri", r)}=0)', '注意：品牌不在【基础资料】⑥ 的清单里（销售分析算在「其他」）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=blank))
    dv(ws, '=单位下拉', f'{c["unit"]}{R0}:{c["unit"]}{SP1}', warn=True, error='不在【基础资料】⑦ 的单位清单里（照样可以用）')
    dv(ws, '=品类下拉', f'{c["cat"]}{R0}:{c["cat"]}{SP1}', warn=True, error='不在【基础资料】⑤ 的品类清单里（照样可以用）')
    dv(ws, '=品牌下拉', f'{c["brand"]}{R0}:{c["brand"]}{SP1}', warn=True, error='不在【基础资料】⑥ 的品牌清单里（照样可以用）')
    dv(ws, '=是清单', f'{c["stop"]}{R0}:{c["stop"]}{SP1}')
    finish(ws, c, SP_HIDDEN, c['tip'], SP1, last)
    print_to_last(ws, [c['code'], c['name']], 'AZ', last, SP1)
    for k, n_ in (('key', '商品键'), ('ok', '商品有效'), ('name', '商品品名'), ('cat', '商品品类'), ('brand', '商品品牌'),
                  ('unit', '商品单位'), ('cost', '商品进价'), ('price', '商品售价'), ('stop', '商品停用'), ('gbr', '商品国补比例')):
        nm(n_, sp_(k))
    dyn_list('商品下拉', SP, c['code'], R0, SP1)


# ───────────────────────────── 客户、供应商
def sheet_party(ws, kind):
    kh = kind == 'kh'
    c = KHc if kh else GYc
    spec = KH_SPEC if kh else GY_SPEC
    hidden = KH_HIDDEN if kh else GY_HIDDEN
    inputs = KH_INPUT if kh else GY_INPUT
    r1 = KH1 if kh else GY1
    if kh:
        txt = (f'一个客户一行。名称要跟【销货登记】【资金台帐】填的一模一样（不能重复）。类型：零售（不记名的散客都记「{RETAIL}」，销货登记客户空着就是它）、'
               '批发（固定的批发客户）、国补（政府的国补补贴，记在「国补补贴」）、其他。期初应收＝开账那天他欠我们的（预收的定金、多付的填负数）。'
               '填了不在这里的客户也照样算，应收汇总算在「其他客户」。')
        w = {'seq': 6, 'name': 24, 'kind': 10, 'phone': 15, 'addr': 30, 'open': 13, 'note': 30, 'tip': 36, **{k: 8 for k in hidden}}
    else:
        txt = ('一个供应商（厂家、代理商）一行。名称要跟【进货登记】【资金台帐】填的一模一样（不能重复）。期初应付＝开账那天我们欠他的'
               '（预付给他的填负数）。填了不在这里的供应商也照样算，应付汇总算在「其他供应商」。')
        w = {'seq': 6, 'name': 26, 'contact': 10, 'phone': 15, 'open': 13, 'note': 30, 'tip': 36, **{k: 8 for k in hidden}}
    last = list_sheet(ws, spec, c, hidden, r1, '客户' if kh else '供应商', txt, w, 'C4', TAB_BLUE, note_h=46, hdr_h=58)
    B = lambda k, r: f'{c[k]}{r}'
    for r in range(R0, r1 + 1):
        for k in inputs:
            inp(ws, r, c[k], None, {'phone': TEXT, 'open': MONEY0}.get(k))
        k_ = master_common(ws, c, r, r1)
        tip = B('tip', r)
        helper(ws, r, c['ok'], f'=IF(AND({k_}<>"",{B("first", r)}=1,NOT({red_of(tip)})),1,0)', INT)
        blank = 'LEN(' + '&'.join(B(k, r) for k in inputs) + ')=0'
        who = '客户' if kh else '供应商'
        pairs = [(f'{k_}=""', f'没填{who}名称（这一行别的栏有内容）'),
                 (f'{B("first", r)}=0', '名称跟上面的重复了（只认上面那一行）'),
                 (wild(k_), '名称里不要有 * ? ~（会对错）'),
                 (f'NOT({numok(B("open", r))})', '期初要填数字')]
        if kh:
            kc = B('kc', r)
            helper(ws, r, c['kc'], f'=IF({tr(B("kind", r))}="",1,IFERROR(MATCH({tr(B("kind", r))},客户类型清单,0),4))', INT)
            pairs.append((f'AND({tr(B("kind", r))}<>"",ISNA(MATCH({tr(B("kind", r))},客户类型清单,0)))', '注意：类型不在清单里（按「其他」）'))
        auto(ws, r, c['tip'], codechain(pairs, empty_if=blank))
    finish(ws, c, hidden, c['tip'], r1, last)
    print_to_last(ws, [c['name']], 'Z', last, r1)
    if kh:
        for i, row in enumerate(CUSTOMERS):
            for k, v in zip(['name', 'kind', 'phone', 'addr', 'open', 'note'], row):
                if v is not None:
                    ws[f'{c[k]}{R0 + i}'] = v
        dv(ws, '=客户类型清单', f'{c["kind"]}{R0}:{c["kind"]}{r1}', warn=True)
        for k, n_ in (('key', '客户键'), ('ok', '客户有效'), ('kc', '客户类型码')):
            nm(n_, kh_(k))
        dyn_list('客户下拉', KH, c['name'], R0, KH1)
    else:
        for k, n_ in (('key', '供应商键'), ('ok', '供应商有效')):
            nm(n_, gy_(k))
        dyn_list('供应商下拉', GY, c['name'], R0, GY1)
