"""录入本: 填写说明、基础资料、往来单位、期初余额、提示文字, and build_entry() that puts every sheet together."""
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout_wd import *
from calc_wd import esc, tr, idx, rate_of, mon, numok, chooser, code_of, wild, dval
from ebase_wd import *
import presets_wd as PR


def q(sheet):
    return f"'{sheet}'!"


def jc_rng(col_, r0, r1):
    return f"'{JC}'!${col_}${r0}:${col_}${r1}"


# ---------------------------------------------------------------- 基础资料
def build_jc(ws, data):
    CUR[0] = JC
    ws.sheet_properties.tabColor = TAB_NAVY
    last = JC_CAT['tip']
    title(ws, f'{VER_NAME} · 基础资料（店铺、品牌、资金账户、收支类别）', last)
    note(ws, '先填①：账套名称、开账日期（从这一天起记账）。②店铺、③品牌各留了 10 个位置，用到几个填几个（顺序就是报表的顺序，'
             '记了账以后不要再改名字或换顺序）；③的「期初库存」填开账那天每个品牌的库存金额（两个仓库合计，按成本）'
             + ('；「默认成本率」：销售订单没填销售成本时，成本＝成交金额×成本率（只是参考，知道实际成本就填实际的）。'
                if A else '；「系统里的名称」：系统导出的门店、品牌名字跟这里不一样才填（例如编号、全称）；「默认成本率」：导出的出库表'
                          '没有成本、导入-商品也没有参考成本时，成本＝销售金额×成本率。')
             + '④资金账户、⑤收支类别可以加、可以改名（还没用过的时候）；收支类别的「类型」决定资金流水那一行怎么记。', last,
         height=60)
    ws.freeze_panes = 'A5'
    section(ws, 3, '① 设置', 1)
    heads(ws, 4, 'A', ['项目', '填在这里', '说明', '问题'], height=30)
    explain = dict(name='报表的标题用这个名称', open='开账那天的余额（账户、库存、往来、开账前已收）都按这一天填；报表从这一天算起',
                   other_brand='要跟③里的一个品牌名称一样（预设「其他杂牌」）',
                   d_tail='客户应收预收表、首页的提醒用', d_gb='国补跟踪、首页的提醒用', d_wait='客户应收预收表、首页的提醒用')
    for k, lab in SET_ITEMS:
        r = SET[k]
        plain(ws, r, 'A', lab, wrap=True)
        v = data['settings'].get(k)
        fmt = {'open': DATE_CN, 'd_tail': '0"天"', 'd_gb': '0"天"', 'd_wait': '0"天"'}.get(k)
        inp(ws, r, 'B', v, fmt)
        plain(ws, r, 'C', explain.get(k, ''), wrap=True)
        ws.row_dimensions[r].height = 30
    b = lambda k: f'$B${SET[k]}'
    checks = {'name': [(f'TRIM({b("name")}&"")=""', '没填账套名称')],
              'open': [(f'NOT(ISNUMBER({b("open")}))', '开账日期要填真的日期'),
                       (f'DAY({b("open")})<>1', '注意：开账日期最好是某个月的 1 号')],
              'd_tail': [(f'NOT(ISNUMBER({b("d_tail")}))', '要填天数')],
              'd_gb': [(f'NOT(ISNUMBER({b("d_gb")}))', '要填天数')],
              'd_wait': [(f'NOT(ISNUMBER({b("d_wait")}))', '要填天数')]}
    if B:
        checks['other_brand'] = [(f'TRIM({b("other_brand")}&"")=""', '注意：空着的话，认不出品牌的行都是红字（不算）'),
                                 (f'ISNA(MATCH(TRIM({b("other_brand")}&""),{jc_rng(JC_H["brand_key"], JC0, BRAND1)},0))',
                                  '不是③里的品牌')]
    for k, pairs in checks.items():
        auto(ws, SET[k], 'D', codechain(pairs))
    tip_rules(ws, 'D', JC0, SET_LAST)
    r = SET_LAST
    plain(ws, r, 'A', '最后记录日期（自动）')
    dates = [f"MAX({XS_T.rng('du')})", f"MAX({XS_T.rng('ddu')})", f"MAX({CG_T.rng('du')})"] if A else \
        [f"MAX('{s}'!${IMP_COL[s]['du']}${R0}:${IMP_COL[s]['du']}${R0 + IMP[s]['cap'] - 1})" for s in (DO, DX, DR)] + \
        [f"MAX({BC_T.rng('du')})"]
    dates += [f"MAX({ZJ_T.rng('du')})", f"MAX({FY_T.rng('du')})", f"MAX({KT_T.rng('du')})", f"MAX({ZC_T.rng('du')})",
              f"MAX({ZC_T.rng('ddu')})"]
    auto(ws, r, 'B', f'=MAX(N({b("open")}),{",".join(dates)})', DATE_CN)
    plain(ws, r, 'C', '所有录入表最后一笔的日期（报表首页空着时看这个月）', wrap=True)
    ws.row_dimensions[r].height = 30
    widths(ws, {'A': 30, 'B': 16, 'C': 40, 'D': 30, 'E': 2})

    # ② 店铺
    S = JC_SHOP
    section(ws, 3, f'② 店铺（{N_SHOP} 个位置）', CI(S['name']))
    hs = [('name', '店铺名称')] + ([('a1', '系统里的名称 1'), ('a2', '系统里的名称 2')] if B else []) + [('note', '备注'), ('tip', '问题')]
    for k, h in hs:
        head(ws, 4, S[k], h)
    H = JC_H
    for i in range(N_SHOP):
        r = JC0 + i
        row = data['shops'][i] if i < len(data['shops']) else ('', '', '', '')
        inp(ws, r, S['name'], row[0] or None)
        if B:
            inp(ws, r, S['a1'], row[1] or None)
            inp(ws, r, S['a2'], row[2] or None)
        inp(ws, r, S['note'], row[3] or None)
        helper(ws, r, H['shop_key'], f'=TRIM({S["name"]}{r}&"")', GEN)
        helper(ws, r, H['shop_a1'], f'=TRIM({S["a1"]}{r}&"")' if B else '=""', GEN)
        helper(ws, r, H['shop_a2'], f'=TRIM({S["a2"]}{r}&"")' if B else '=""', GEN)
        key = f'${H["shop_key"]}{r}'
        helper(ws, r, H['shop_first'], f'=IF({key}="",0,IF(MATCH({esc(key)},${H["shop_key"]}${JC0}:${H["shop_key"]}${SHOP1},0)={i + 1},1,0))',
               INT)
        pairs = [(wild(f'{S["name"]}{r}'), WILD_MSG), (f'AND({key}<>"",${H["shop_first"]}{r}=0)', '店铺名称跟上面重复')]
        if B:
            a1 = f'${H["shop_a1"]}{r}'
            dup = '+'.join(f'COUNTIF(${H[k]}${JC0}:${H[k]}${SHOP1},{esc(a1)})' for k in ('shop_key', 'shop_a1', 'shop_a2'))
            pairs += [(f'AND({key}="",COUNTA({S["a1"]}{r}:{S["a2"]}{r})>0)', '没填店铺名称'),
                      (f'AND({a1}<>"",{dup}>1)', '注意：系统里的名称 1 跟别的名称重复（只认上面那个）')]
        auto(ws, r, S['tip'], codechain(pairs))
    tip_rules(ws, S['tip'], JC0, SHOP1)
    nm('店铺键', jc_rng(H['shop_key'], JC0, SHOP1))
    nm('店铺别名1', jc_rng(H['shop_a1'], JC0, SHOP1))
    nm('店铺别名2', jc_rng(H['shop_a2'], JC0, SHOP1))
    nm('店铺名单', jc_rng(S['name'], JC0, SHOP1))
    widths(ws, {S['name']: 14, S['note']: 18, S['tip']: 22})
    if B:
        widths(ws, {S['a1']: 14, S['a2']: 14})

    # ③ 品牌
    P = JC_BRAND
    section(ws, 3, f'③ 品牌（{N_BRAND} 个位置）', CI(P['name']))
    hp = [('name', '品牌名称')] + ([('a1', '系统里的名称 1'), ('a2', '系统里的名称 2')] if B else []) + \
        [('open', '期初库存（开账那天，元）'), ('rate', '默认成本率'), ('note', '备注'), ('tip', '问题')]
    for k, h in hp:
        head(ws, 4, P[k], h)
    for i in range(N_BRAND):
        r = JC0 + i
        row = data['brands'][i] if i < len(data['brands']) else ('', '', '', None, None, '')
        inp(ws, r, P['name'], row[0] or None)
        if B:
            inp(ws, r, P['a1'], row[1] or None)
            inp(ws, r, P['a2'], row[2] or None)
        inp(ws, r, P['open'], row[3], MONEY)
        inp(ws, r, P['rate'], row[4], '0.0%')
        inp(ws, r, P['note'], row[5] or None)
        helper(ws, r, H['brand_key'], f'=TRIM({P["name"]}{r}&"")', GEN)
        helper(ws, r, H['brand_a1'], f'=TRIM({P["a1"]}{r}&"")' if B else '=""', GEN)
        helper(ws, r, H['brand_a2'], f'=TRIM({P["a2"]}{r}&"")' if B else '=""', GEN)
        key = f'${H["brand_key"]}{r}'
        helper(ws, r, H['brand_first'],
               f'=IF({key}="",0,IF(MATCH({esc(key)},${H["brand_key"]}${JC0}:${H["brand_key"]}${BRAND1},0)={i + 1},1,0))', INT)
        helper(ws, r, H['brand_open'], f'=IF(${H["brand_first"]}{r}=1,N({P["open"]}{r}),0)', MONEY)
        helper(ws, r, H['brand_rate'], f'=N({rate_of(P["rate"] + str(r))})', '0.0000')
        pairs = [(wild(f'{P["name"]}{r}'), WILD_MSG), (f'AND({key}<>"",${H["brand_first"]}{r}=0)', '品牌名称跟上面重复'),
                 (f'AND({key}="",COUNT({P["open"]}{r}:{P["rate"]}{r})>0)', '没填品牌名称'),
                 (f'NOT({numok(P["open"] + str(r))})', '期初库存要填数字'),
                 (f'AND(TRIM({P["rate"]}{r}&"")<>"",{rate_of(P["rate"] + str(r))}="")', '成本率要填数字（例如 60%）'),
                 (f'N({P["open"]}{r})<0', '注意：期初库存是负数')]
        auto(ws, r, P['tip'], codechain(pairs))
    tip_rules(ws, P['tip'], JC0, BRAND1)
    nm('品牌键', jc_rng(H['brand_key'], JC0, BRAND1))
    nm('品牌别名1', jc_rng(H['brand_a1'], JC0, BRAND1))
    nm('品牌别名2', jc_rng(H['brand_a2'], JC0, BRAND1))
    nm('品牌名单', jc_rng(P['name'], JC0, BRAND1))
    nm('品牌期初', jc_rng(H['brand_open'], JC0, BRAND1))
    nm('品牌成本率', jc_rng(H['brand_rate'], JC0, BRAND1))
    widths(ws, {P['name']: 12, P['open']: 14, P['rate']: 9, P['note']: 18, P['tip']: 22})
    if B:
        widths(ws, {P['a1']: 14, P['a2']: 14})

    # ④ 资金账户
    C = JC_ACC
    section(ws, 3, f'④ 资金账户（{N_ACC} 个）', CI(C['name']))
    for k, h in [('name', '账户名称'), ('type', '类型'), ('shop', '所属店铺（可空）'), ('open', '期初余额（开账那天）'), ('note', '备注'),
                 ('tip', '问题')]:
        head(ws, 4, C[k], h)
    for i in range(N_ACC):
        r = JC0 + i
        row = data['accounts'][i] if i < len(data['accounts']) else ('', '', '', None, '')
        inp(ws, r, C['name'], row[0] or None)
        inp(ws, r, C['type'], row[1] or None)
        inp(ws, r, C['shop'], row[2] or None)
        inp(ws, r, C['open'], row[3], MONEY)
        inp(ws, r, C['note'], row[4] or None)
        helper(ws, r, H['acc_key'], f'=TRIM({C["name"]}{r}&"")', GEN)
        key = f'${H["acc_key"]}{r}'
        helper(ws, r, H['acc_first'], f'=IF({key}="",0,IF(MATCH({esc(key)},${H["acc_key"]}${JC0}:${H["acc_key"]}${ACC1},0)={i + 1},1,0))',
               INT)
        helper(ws, r, H['acc_type'], f'={code_of(C["type"] + str(r), ACC_TYPES)}', INT)
        helper(ws, r, H['acc_shop'], f'={shop_of(C["shop"] + str(r))}', INT)
        helper(ws, r, H['acc_open'], f'=IF(${H["acc_first"]}{r}=1,N({C["open"]}{r}),0)', MONEY)
        pairs = [(wild(f'{C["name"]}{r}'), WILD_MSG), (f'AND({key}<>"",${H["acc_first"]}{r}=0)', '账户名称跟上面重复'),
                 (f'AND({key}="",COUNTA({C["type"]}{r}:{C["open"]}{r})>0)', '没填账户名称'),
                 (f'AND({key}<>"",${H["acc_type"]}{r}<=0)', '类型要从下拉选'),
                 (f'${H["acc_shop"]}{r}<0', '所属店铺不在②里'),
                 (f'NOT({numok(C["open"] + str(r))})', '期初余额要填数字'),
                 (f'AND(N({C["open"]}{r})<0,${H["acc_type"]}{r}<>{ACC_TYPES.index("个人卡") + 1})', '注意：期初余额是负数')]
        auto(ws, r, C['tip'], codechain(pairs))
    dv(ws, ','.join(ACC_TYPES), f'{C["type"]}{JC0}:{C["type"]}{ACC1}')
    dv(ws, '=店铺名单', f'{C["shop"]}{JC0}:{C["shop"]}{ACC1}')
    tip_rules(ws, C['tip'], JC0, ACC1)
    nm('账户键', jc_rng(H['acc_key'], JC0, ACC1))
    nm('账户名单', jc_rng(C['name'], JC0, ACC1))
    nm('账户类型码', jc_rng(H['acc_type'], JC0, ACC1))
    widths(ws, {C['name']: 14, C['type']: 10, C['shop']: 10, C['open']: 14, C['note']: 16, C['tip']: 22})

    # ⑤ 收支类别
    K = JC_CAT
    section(ws, 3, f'⑤ 收支类别（{N_CAT} 个；类型决定资金流水怎么记）', CI(K['name']))
    for k, h in [('name', '类别名称'), ('type', '类型'), ('pl', '利润表项目（费用、其他收入要选）'), ('note', '说明'), ('tip', '问题')]:
        head(ws, 4, K[k], h)
    exp_codes = ','.join(str(PL_ITEMS.index(x) + 1) for x in PL_EXP)
    for i in range(N_CAT):
        r = JC0 + i
        row = data['categories'][i] if i < len(data['categories']) else ('', '', '', '')
        inp(ws, r, K['name'], row[0] or None)
        inp(ws, r, K['type'], row[1] or None)
        inp(ws, r, K['pl'], row[2] or None)
        inp(ws, r, K['note'], row[3] or None)
        helper(ws, r, H['cat_key'], f'=TRIM({K["name"]}{r}&"")', GEN)
        key = f'${H["cat_key"]}{r}'
        helper(ws, r, H['cat_first'], f'=IF({key}="",0,IF(MATCH({esc(key)},${H["cat_key"]}${JC0}:${H["cat_key"]}${CAT1},0)={i + 1},1,0))',
               INT)
        helper(ws, r, H['cat_type'], f'={code_of(K["type"] + str(r), CAT_TYPES)}', INT)
        helper(ws, r, H['cat_pl'], f'={code_of(K["pl"] + str(r), PL_ITEMS)}', INT)
        ty, pl = f'${H["cat_type"]}{r}', f'${H["cat_pl"]}{r}'
        okexp = 'OR(' + ','.join(f'{pl}={PL_ITEMS.index(x) + 1}' for x in PL_EXP) + ')'
        okinc = 'OR(' + ','.join(f'{pl}={PL_ITEMS.index(x) + 1}' for x in PL_INC) + ')'
        pairs = [(wild(f'{K["name"]}{r}'), WILD_MSG), (f'AND({key}<>"",${H["cat_first"]}{r}=0)', '类别名称跟上面重复'),
                 (f'AND({key}="",COUNTA({K["type"]}{r}:{K["pl"]}{r})>0)', '没填类别名称'),
                 (f'AND({key}<>"",{ty}<=0)', '类型要从下拉选'),
                 (f'AND({ty}={T_FY},NOT({okexp}))', '费用要选利润表项目（税金及附加、销售费用、管理费用…）'),
                 (f'AND({ty}={T_QS},NOT({okinc}))', '其他收入要选：其他业务收入、营业外收入或财务费用'),
                 (f'AND({ty}<>{T_FY},{ty}<>{T_QS},TRIM({K["pl"]}{r}&"")<>"")', '注意：这个类型不用选利润表项目（不会用到）')]
        auto(ws, r, K['tip'], codechain(pairs))
    dv(ws, ','.join(CAT_TYPES), f'{K["type"]}{JC0}:{K["type"]}{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'{K["pl"]}{JC0}:{K["pl"]}{CAT1}')
    tip_rules(ws, K['tip'], JC0, CAT1)
    nm('类别键', jc_rng(H['cat_key'], JC0, CAT1))
    nm('类别名单', jc_rng(K['name'], JC0, CAT1))
    nm('类别类型码', jc_rng(H['cat_type'], JC0, CAT1))
    nm('类别利润表码', jc_rng(H['cat_pl'], JC0, CAT1))
    widths(ws, {K['name']: 14, K['type']: 10, K['pl']: 12, K['note']: 34, K['tip']: 30})
    for k in JC_H.values():
        ws.column_dimensions[k].hidden = True
    for c in (CL(CI(S['tip']) + 1), CL(CI(P['tip']) + 1), CL(CI(C['tip']) + 1), CL(CI(K['tip']) + 1)):
        ws.column_dimensions[c].width = 2
    ws.row_dimensions[4].height = 44
    for k, _ in SET_ITEMS:
        pass
    nm('开账日', f"'{JC}'!$B${SET['open']}")
    nm('账套名称', f"'{JC}'!$B${SET['name']}")
    nm('最后记录日', f"'{JC}'!$B${SET_LAST}")
    nm('提醒尾款天数', f"'{JC}'!$B${SET['d_tail']}")
    nm('提醒国补天数', f"'{JC}'!$B${SET['d_gb']}")
    nm('提醒交付天数', f"'{JC}'!$B${SET['d_wait']}")
    if B:
        nm('认不出品牌记到', f"'{JC}'!$B${SET['other_brand']}")
    landscape_print(ws)
    tips = [f'$D${JC0}:$D${SET_LAST}'] + [f'${blk["tip"]}${JC0}:${blk["tip"]}${r1_}' for blk, r1_ in
                                          ((S, SHOP1), (P, BRAND1), (C, ACC1), (K, CAT1))]
    red = '+'.join(f'COUNTIF({x},"?*")-COUNTIF({x},"注意*")-COUNTIF({x},"（*")' for x in tips)
    helper(ws, 1, JC_H['misc'], f'={red}', INT)
    helper(ws, 2, JC_H['misc'], '=' + '+'.join(f'COUNTIF({x},"注意*")' for x in tips), INT)
    if B:
        helper(ws, JC0, JC_H['misc'], f'=IFERROR(MATCH(TRIM({b("other_brand")}&""),品牌键,0),0)', INT)
        nm('其他品牌序', f"'{JC}'!${JC_H['misc']}${JC0}")


# ---------------------------------------------------------------- 往来单位
def build_dw(ws, data):
    t = DW_T
    C = t.c
    CUR[0] = DW
    inputs = ['name', 'type', 'brand', 'ap0', 'pre0', 'or0', 'op0', 'contact', 'note'] + (['alias'] if B else [])
    list_sheet(t, ws, f'{VER_NAME} · 往来单位（供应商、员工、其他；顾客不用填，按订单记）',
               '供应商：进货记欠他的，付货款冲掉；「开账时欠他的货款」「开账时预付给他的货款」填开账那天的余额。员工、个人、其他：押金、借支、'
               '计提的工资（费用登记记欠谁）、开账时欠的税…填「其他应收／其他应付」。名称不要重复；记了账以后不要改名。'
               + ('「系统里的名称」：导入的入库表里的供应商名跟这里不一样才填。' if B else ''),
               dict(name=18, type=9, brand=12, alias=20, ap0=13, pre0=13, or0=14, op0=14, contact=16, note=24, tip=30),
               inputs, 'B4', TAB_NAVY, note_h=54, hdr_h=58,
               fmts=dict(ap0=MONEY, pre0=MONEY, or0=MONEY, op0=MONEY))
    for i, row in enumerate(data['units']):
        r = t.r0 + i
        for k, v in zip(['name', 'type', 'brand', 'alias', 'ap0', 'pre0', 'or0', 'op0', 'contact', 'note'], row):
            if k in C and v not in (None, ''):
                ws[f'{C[k]}{r}'] = v
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['key'] = f'=TRIM({g("name")}&"")'
        f['first'] = f'=IF({g("key")}="",0,IF(IFERROR(MATCH({esc(g("key"))},${C["key"]}${t.r0}:{C["key"]}{r},0),0)={r - t.r0 + 1},1,0))'
        f['tcode'] = f'={code_of(g("type"), UNIT_TYPES)}'
        f['bq'] = f'={brand_raw(g("brand"))}'
        f['akey'] = f'=TRIM({g("alias")}&"")' if B else '=""'
        f['h0'] = f'=IF({g("first")}=1,N({g("pre0")})-N({g("ap0")}),0)'
        f['o0'] = f'=IF({g("first")}=1,N({g("or0")})-N({g("op0")}),0)'
        put(ws, t, r, f, fmts=dict(key=GEN, akey=GEN, h0=MONEY, o0=MONEY))
        nums = numok(g('ap0'), g('pre0'), g('or0'), g('op0'))
        chain = [(wild(g('name')), WILD_MSG),
                 (f'AND({g("key")}<>"",{g("first")}=0)', '往来单位名称跟上面重复'),
                 (f'AND({g("key")}="",COUNTA({g("type")}:{g("op0")})>0)', '没填往来单位名称'),
                 (f'AND({g("key")}<>"",{g("tcode")}<=0)', '类型要从下拉选（供应商、员工、个人、其他）'),
                 (f'{g("bq")}<0', '主营品牌不在【基础资料】③里'),
                 (f'NOT({nums})', '期初金额要填数字'),
                 (f'AND(N({g("ap0")})<>0,N({g("pre0")})<>0)', '注意：开账时欠他的和预付的都填了（会互相抵掉）')]
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, ','.join(UNIT_TYPES), f'{C["type"]}{t.r0}:{C["type"]}{t.r1}')
    dv(ws, '=品牌名单', f'{C["brand"]}{t.r0}:{C["brand"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['name'])
    nm('单位键', t.rng('key'))
    nm('单位名单', t.rng('name'))
    nm('单位类型码', t.rng('tcode'))
    nm('单位品牌序', t.rng('bq'))
    nm('单位品牌', t.rng('brand'))
    if B:
        nm('单位系统名', t.rng('akey'))


# ---------------------------------------------------------------- 期初余额
def build_qc(ws, data):
    t = QC_T
    C = t.c
    CUR[0] = QC
    list_sheet(t, ws, f'{VER_NAME} · 期初余额（开账那天，别的表没有的余额）',
               '账户、库存（品牌）、往来单位、固定资产、订单（开账前已收）的期初各自在那张表填；这里只填：短期借款（借的钱还欠多少）、实收资本、'
               '应付设备款（开账前买的设备还欠的）、其他资产、其他负债。金额都填正数。开账那天的未分配利润自动倒算（资产－负债－实收资本）。',
               dict(item=16, amt=16, note=40, tip=30), ['item', 'amt', 'note'], 'A4', TAB_NAVY, note_h=48, fmts=dict(amt=MONEY))
    for i, row in enumerate(data.get('opening', [])):
        r = t.r0 + i
        ws[f'{C["item"]}{r}'], ws[f'{C["amt"]}{r}'] = row[0], row[1]
        if len(row) > 2 and row[2]:
            ws[f'{C["note"]}{r}'] = row[2]
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {'iq': f'={code_of(g("item"), QC_ITEMS)}',
             'ok': f'=IF(AND({g("iq")}>0,ISNUMBER({g("amt")})),1,0)'}
        put(ws, t, r, f)
        chain = [(f'AND({tr(g("item"))}="",{tr(g("amt"))}<>"")', '没选项目'),
                 (f'{g("iq")}<0', '项目要从下拉选'),
                 (f'AND({g("iq")}>0,NOT(ISNUMBER({g("amt")})))', '金额要填数字'),
                 (f'N({g("amt")})<0', '注意：金额是负数')]
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, ','.join(QC_ITEMS), f'{C["item"]}{t.r0}:{C["item"]}{t.r1}')
    finish(ws, t)


# ---------------------------------------------------------------- 提示文字, names, build
def build_msg(ws):
    for i, m in enumerate(MSGS, 1):
        ws.cell(i, 1, m)
    nm('提示', f"'{MSG}'!$A$1:$A${len(MSGS)}")
    ws.sheet_state = 'hidden'


def preset_data():
    return dict(settings=dict(PR.SETTINGS), shops=list(PR.SHOPS), brands=list(PR.BRANDS), accounts=list(PR.ACCOUNTS),
                categories=list(PR.CATEGORIES), units=list(PR.UNITS), opening=[])


def build_entry(data=None):
    """the entry book with the master data of `data` (preset_data() when None); the list tables stay empty (fill them after)"""
    import guide_wd as G
    import entry_sale as ES
    import entry_cash as EC
    MSGS[:] = ['']
    ENTRY_PRINT.clear()
    USED.clear()
    NAMES.clear()
    data = data or preset_data()
    wb = Workbook()
    wb.remove(wb.active)
    sheets = {s: wb.create_sheet(s) for s in ENTRY_SHEETS}
    G.build_guide(sheets[GD])
    build_jc(sheets[JC], data)
    build_dw(sheets[DW], data)
    if A:
        ES.build_xs(sheets[XS])
        ES.build_cg(sheets[CG])
        ES.build_spj(sheets[SPJ])
        ES.build_tc(sheets[TC])
    else:
        import entry_imp as EI
        EI.build_dz(sheets[DZ])
        for s in (DS, DO, DX, DR, DK):
            EI.build_paste(sheets[s], s)
        EI.build_bc(sheets[BC])
    EC.build_zj(sheets[ZJ])
    EC.build_fy(sheets[FY])
    EC.build_kt(sheets[KT])
    EC.build_zc(sheets[ZC])
    build_qc(sheets[QC], data)
    build_msg(sheets[MSG])
    for name, ref in NAMES.items():
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    tips = {XS: [XS_T.c['tip']], CG: [CG_T.c['tip']], ZJ: [ZJ_T.c['tip']], FY: [FY_T.c['tip']], KT: [KT_T.c['tip']],
            ZC: [ZC_T.c['tip']], QC: [QC_T.c['tip']], DW: [DW_T.c['tip']], BC: [BC_T.c['tip']]}
    tips.update({s: [IMP_COL[s]['tip']] for s in IMP_SHEETS})
    fit_tips(wb, {s: c for s, c in tips.items() if s in wb.sheetnames})
    wb.active = 0
    return wb
