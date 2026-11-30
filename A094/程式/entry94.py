"""A094 录入本（一）：基础资料、商品资料、客户、供应商（主档），和别的表要用的名称。
问题提示公式只算编号，文字在隐藏的「提示文字」；红＝要改（这一行不算）、橙「注意」＝看一下、灰＝说明；淡绿＝自动带的预设值，可以直接改。"""
from openpyxl.styles import Alignment
from ebase94 import *
from presets94 import SETTINGS, WAYS, UNITS, CATS, CUSTOMERS


def dyn_list(name, sheet, col_, r0, r1):
    """a drop-down list that stops at the last filled cell (OFFSET is only used by the drop-down, never by a formula)"""
    lx = f"LOOKUP(2,1/(LEN('{sheet}'!${col_}${r0}:${col_}${r1})>0),ROW('{sheet}'!${col_}${r0}:${col_}${r1}))"
    nm(name, f"OFFSET('{sheet}'!${col_}${r0},0,0,MAX(1,IFERROR({lx},{r0})-{r0 - 1}),1)")


# ───────────────────────────── 基础资料
def sheet_jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '基础资料', 'H')
    note(ws, '① 设置：店名、销售单标题、地址、电话、收款账户印在销售单上；开账日期以前的单据不算（商品、客户、供应商的期初＝开账那天开始时的数）。'
             '② 结算方式、③ 单位、④ 商品分类是下拉清单的选项，可以加、可以改；清单里没有的也可以直接打。', 'H', height=40)
    for c, t in (('A', '① 设置'), ('D', '② 结算方式'), ('F', '③ 单位'), ('H', '④ 商品分类')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    head(ws, 4, 'D', '结算方式')
    head(ws, 4, 'F', '单位')
    head(ws, 4, 'H', '分类')
    ws.row_dimensions[4].height = 22
    for k, r in SET.items():
        plain(ws, r, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, r, 'B', SETTINGS.get(k), DATE if k == 'open' else None)
        c.alignment = A_WRAP
        ws.row_dimensions[r].height = 30
    from openpyxl.styles import Alignment
    mid = Alignment(vertical='center')    # 跟左边的设置同一列（列比较高），字放中间
    for i in range(N_WAY):
        inp(ws, WAY0 + i, 'D', WAYS[i] if i < len(WAYS) else None).alignment = mid
    for i in range(N_UNIT):
        inp(ws, UNIT0 + i, 'F', UNITS[i] if i < len(UNITS) else None).alignment = mid
    for i in range(N_CAT):
        inp(ws, CAT0 + i, 'H', CATS[i] if i < len(CATS) else None).alignment = mid
    widths(ws, {'A': 34, 'B': 40, 'C': 2, 'D': 12, 'E': 2, 'F': 10, 'G': 2, 'H': 14})
    ws.freeze_panes = 'A5'
    nm('开账日', setting('open'))
    for k, nmv in (('pre_xs', '前缀_销'), ('pre_jh', '前缀_进'), ('pre_yd', '前缀_订')):
        nm(nmv, setting(k))
    # 隐藏的类型清单（下拉用）
    for key, types, nmv in (('xs', XS_TYPES, '销货类型'), ('jh', JH_TYPES, '进货类型'), ('tz', TZ_TYPES, '调整类型')):
        c = TYPES_COL[key]
        helper(ws, 4, c, nmv)
        for i, t in enumerate(types):
            helper(ws, 5 + i, c, t)
        nm(nmv, f"'{JC}'!${c}$5:${c}${4 + len(types)}")
        ws.column_dimensions[c].hidden = True
    helper(ws, 4, 'Q', '作废')
    helper(ws, 5, 'Q', VOID)
    helper(ws, 4, 'R', '停用')
    helper(ws, 5, 'R', '是')
    for c in ('Q', 'R'):
        ws.column_dimensions[c].hidden = True
    dyn_list('结算方式下拉', JC, 'D', WAY0, WAY1)
    dyn_list('单位下拉', JC, 'F', UNIT0, UNIT1)
    dyn_list('分类下拉', JC, 'H', CAT0, CAT1)


def sheet_jc_helpers(ws):
    """hidden cells the report book reads (needs every table's columns, so it runs last)"""
    mx = lambda f: f'IFERROR(_xlfn.MAXIFS({f("du")},{f("ok")},1),0)'
    mn = lambda f: f'IFERROR(_xlfn.MINIFS({f("du")},{f("ok")},1),0)'
    tabs = (xs_, jh_, sk_, fk_, tz_, yd_)
    red = lambda f: f'SUM({f("err")})'
    warn = lambda f: f'COUNTIF({f("tip")},"注意*")'
    mins = ','.join(f'IF({mn(f)}>0,{mn(f)},99999)' for f in tabs)
    vals = {'最后记录日': '=MAX(' + ','.join(mx(f) for f in tabs) + ')',
            '最早记录日': f'=IF(MIN({mins})=99999,0,MIN({mins}))',
            '销货红字': '=' + red(xs_), '销货注意': '=' + warn(xs_), '进货红字': '=' + red(jh_), '进货注意': '=' + warn(jh_),
            '收款红字': '=' + red(sk_), '付款红字': '=' + red(fk_), '调整红字': '=' + red(tz_), '预订红字': '=' + red(yd_),
            '预订注意': '=' + warn(yd_),
            '商品红字': f'=COUNTIF({sp_("tip")},"?*")-COUNTIF({sp_("tip")},"注意*")',
            '客户红字': f'=COUNTIF({kh_("tip")},"?*")-COUNTIF({kh_("tip")},"注意*")',
            '供应商红字': f'=COUNTIF({gy_("tip")},"?*")-COUNTIF({gy_("tip")},"注意*")',
            '商品个数': f'=COUNTIF({sp_("ok")},1)', '客户个数': f'=COUNTIF({kh_("ok")},1)', '供应商个数': f'=COUNTIF({gy_("ok")},1)'}
    for i, k in enumerate(HC_ITEMS):
        r = 5 + i
        helper(ws, r, HC_LABEL, k)
        helper(ws, r, HC, vals[k], DATE if '日' in k else INT)
    for c in (HC_LABEL, HC):
        ws.column_dimensions[c].hidden = True


def master_common(ws, c, r, keycol='name'):
    """seq, key, first for a master list row"""
    k = f'{c["key"]}{r}'
    auto(ws, r, c['seq'], f'=IF({tr(c[keycol] + str(r))}="","",ROW()-{R0 - 1})', INT)
    helper(ws, r, c['key'], f'={tr(c[keycol] + str(r))}')
    r1 = {SP: SP1, KH: KH1, GY: GY1}[ws.title]
    helper(ws, r, c['first'], f'=IF({k}="",0,IF(IFERROR(MATCH({esc(k)},${c["key"]}${R0}:${c["key"]}${r1},0),0)=ROW()-{R0 - 1},1,0))')
    return k


# ───────────────────────────── 商品资料
def sheet_sp(ws):
    c = SPc
    last = list_sheet(ws, SP_SPEC, c, SP_HIDDEN, SP1, '商品资料',
                      '一个商品一行。★ 产品编码不能重复（进货、销货、库存调整、预订都用编码找商品）；品名、规格、单位会带到进货、销货登记。'
                      '参考进价＝进货单价的预设（没有库存时的成本也用它），参考售价＝销货单价的预设。预警值：结存数量少到这个数（含）报表本就提醒。'
                      '期初＝开账那天开始时的库存（数量、金额；淡绿的期初单价＝参考进价、期初金额＝数量×单价，可以直接改）。'
                      '不卖的商品选「停用」（以前的帐照样算），不要删掉。',
                      {'seq': 6, 'code': 14, 'name': 24, 'spec': 16, 'unit': 7, 'ppu': 10, 'cat': 10, 'sup': 18, 'cost': 11, 'price': 11,
                       'warn': 9, 'q0': 12, 'c0': 10, 'v0': 12, 'stop': 6, 'note': 20, 'tip': 40, 'key': 10, 'first': 6, 'ok': 6,
                       'q0v': 8, 'v0v': 10},
                      'D4', TAB_BLUE, note_h=58, hdr_h=78)
    B = lambda k, r: f'{c[k]}{r}'
    fm = {'code': TEXT, 'ppu': NUM, 'cost': PRICE, 'price': PRICE, 'warn': NUM, 'q0': NUM}
    for r in range(R0, SP1 + 1):
        for k in SP_INPUT:
            inp(ws, r, c[k], None, fm.get(k))
        k_ = master_common(ws, c, r, 'code')
        cost, q0, c0, v0 = B('cost', r), B('q0', r), B('c0', r), B('v0', r)
        calc_cell(ws, r, c['c0'], f'=IF(ISNUMBER({cost}),{cost},"")', PRICE)
        calc_cell(ws, r, c['v0'], f'=IF(AND(ISNUMBER({q0}),ISNUMBER({c0})),ROUND({q0}*{c0},2),"")', MONEY0)
        tip = B('tip', r)
        helper(ws, r, c['ok'], f'=IF(AND({k_}<>"",{B("first", r)}=1,NOT({red_of(tip)})),1,0)', INT)
        helper(ws, r, c['q0v'], f'=IF(AND({B("ok", r)}=1,ISNUMBER({q0})),{q0},0)', NUM)
        helper(ws, r, c['v0v'], f'=IF(AND({B("ok", r)}=1,ISNUMBER({q0}),ISNUMBER({v0})),{v0},0)', MONEY0)
        sup = tr(B('sup', r))
        blank = 'LEN(' + '&'.join(B(k, r) for k in SP_INPUT) + ')=0'
        pairs = [(f'{k_}=""', '没填产品编码（这一行别的栏有内容）'),
                 (f'{B("first", r)}=0', '产品编码跟上面的重复了（只认上面那一行）'),
                 (f'{tr(B("name", r))}=""', '没填品名'),
                 (f'NOT({numok(B("ppu", r), cost, B("price", r), B("warn", r), q0, c0, v0)})',
                  '件数、进价、售价、预警值、期初要填数字'),
                 (f'AND(ISNUMBER({q0}),{q0}<>0,NOT(ISNUMBER({v0})))', '有期初数量，没有期初金额（填期初单价或金额）'),
                 (f'AND(N({q0})<0)', '注意：期初数量是负数'),
                 (f'AND({sup}<>"",COUNTIF(供应商键,{esc(sup)})=0)', '注意：默认供应商不在【供应商】表里')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=blank))
    dv(ws, '=单位下拉', f'{c["unit"]}{R0}:{c["unit"]}{SP1}', warn=True, error='不在【基础资料】③ 的单位清单里（照样可以用）')
    dv(ws, '=分类下拉', f'{c["cat"]}{R0}:{c["cat"]}{SP1}', warn=True, error='不在【基础资料】④ 的分类清单里（照样可以用）')
    dv(ws, '=供应商下拉', f'{c["sup"]}{R0}:{c["sup"]}{SP1}', warn=True, error='不在【供应商】表里（照样可以用）')
    dv(ws, f"='{JC}'!$R$5", f'{c["stop"]}{R0}:{c["stop"]}{SP1}')
    finish(ws, c, SP_HIDDEN, c['tip'], SP1, last)
    print_to_last(ws, [c['code'], c['name']], 'AA', last, SP1)
    for k, n_ in (('key', '商品键'), ('ok', '商品有效'), ('name', '商品品名'), ('spec', '商品规格'), ('unit', '商品单位'),
                  ('ppu', '商品件数'), ('cost', '商品进价'), ('price', '商品售价'), ('stop', '商品停用'), ('sup', '商品供应商')):
        nm(n_, sp_(k))
    dyn_list('商品下拉', SP, c['code'], R0, SP1)


# ───────────────────────────── 客户、供应商
def sheet_party(ws, kind):
    c = KHc if kind == 'kh' else GYc
    spec = KH_SPEC if kind == 'kh' else GY_SPEC
    hidden = KH_HIDDEN if kind == 'kh' else GY_HIDDEN
    inputs = KH_INPUT if kind == 'kh' else GY_INPUT
    r1 = KH1 if kind == 'kh' else GY1
    if kind == 'kh':
        txt = ('一个客户一行。名称要跟【销货登记】填的一模一样（不能重复）；地址、电话会带到销货登记和销售单。期初应收＝开账那天他欠我们的'
               '（预收的定金、多付的填负数）。零售不记名的可以都记「茗博客户」（散客）。销货登记填了不在这里的客户也照样算，'
               '应收汇总算在「其他客户」。')
        w = {'seq': 6, 'name': 26, 'addr': 34, 'phone': 16, 'contact': 10, 'open': 13, 'note': 24, 'tip': 36, 'key': 10, 'first': 6, 'ok': 6}
    else:
        txt = ('一个供应商（厂家）一行。名称要跟【进货登记】填的一模一样（不能重复）。期初应付＝开账那天我们欠他的（预付给他的填负数）。'
               '进货登记填了不在这里的供应商也照样算，应付汇总算在「其他供应商」。')
        w = {'seq': 6, 'name': 26, 'contact': 10, 'phone': 16, 'addr': 34, 'open': 13, 'note': 24, 'tip': 36, 'key': 10, 'first': 6, 'ok': 6}
    last = list_sheet(ws, spec, c, hidden, r1, '客户' if kind == 'kh' else '供应商', txt, w, 'C4', TAB_BLUE, note_h=44, hdr_h=58)
    B = lambda k, r: f'{c[k]}{r}'
    for r in range(R0, r1 + 1):
        for k in inputs:
            inp(ws, r, c[k], None, {'phone': TEXT, 'open': MONEY0}.get(k))
        k_ = master_common(ws, c, r)
        tip = B('tip', r)
        helper(ws, r, c['ok'], f'=IF(AND({k_}<>"",{B("first", r)}=1,NOT({red_of(tip)})),1,0)', INT)
        blank = 'LEN(' + '&'.join(B(k, r) for k in inputs) + ')=0'
        who = '客户' if kind == 'kh' else '供应商'
        pairs = [(f'{k_}=""', f'没填{who}名称（这一行别的栏有内容）'),
                 (f'{B("first", r)}=0', '名称跟上面的重复了（只认上面那一行）'),
                 (f'NOT({numok(B("open", r))})', '期初要填数字')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=blank))
    finish(ws, c, hidden, c['tip'], r1, last)
    print_to_last(ws, [c['name']], 'Z', last, r1)
    if kind == 'kh':
        for i, row in enumerate(CUSTOMERS):
            for k, v in zip(['name', 'addr', 'phone', 'contact', 'open', 'note'], row):
                if v is not None:
                    ws[f'{c[k]}{R0 + i}'] = v
        for k, n_ in (('key', '客户键'), ('ok', '客户有效'), ('addr', '客户地址'), ('phone', '客户电话')):
            nm(n_, kh_(k))
        dyn_list('客户下拉', KH, c['name'], R0, KH1)
    else:
        for k, n_ in (('key', '供应商键'), ('ok', '供应商有效')):
            nm(n_, gy_(k))
        dyn_list('供应商下拉', GY, c['name'], R0, GY1)
