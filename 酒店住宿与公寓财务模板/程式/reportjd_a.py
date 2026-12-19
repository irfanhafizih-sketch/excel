"""Report book, part A (酒店公寓): 首页, 利润表, 业态利润, 资产负债表, 现金流量表."""
from openpyxl.styles import Alignment
from rbasejd import *
from ledgerjd import PREFIX
from ledgerjd2 import ycol


# ===================================================================== 月度底稿的值
def ydv(col_, which):
    """月度底稿一栏：which＝'m' 本月、'y' 本年累计（1 月到选的月份）、k（1..12）第 k 个月"""
    if which == 'm':
        return f'INDEX(ydd_{col_},选月+1)'
    if which == 'y':
        return f'SUMPRODUCT((ydd_r>=1)*(ydd_r<=选月)*ydd_{col_})'
    return f'INDEX(ydd_{col_},{which}+1)'


def yv(pk, s, which):
    return f'{ydv(ycol("b", pk, s), which)}+{ydv(ycol("s", pk, s), which)}'


def item(pks, segs, which, sign=1):
    body = '+'.join(yv(pk, s, which) for pk in pks for s in segs)
    return f'{"-" if sign < 0 else ""}({body})'


def cols(keys, which):
    return '(' + '+'.join(ydv(k, which) for k in keys) + ')'


ALL = (1, 2, 3)
ROOM_KEYS = ['fee1', 'fee2', 'rent1', 'rent2']
# 利润表的行：(项目, 行次, 种类, 公式 fn(which) 或 汇总的行次)
PL_LINES = [
    ('一、营业收入', 1, 'sum', [2, 3, 4, 5]),
    ('    客房收入—酒店（房费，按晚分到月份）', 2, 'v', lambda w: cols(['fee1'], w)),
    ('    客房收入—公寓（按天住的房费）', 3, 'v', lambda w: cols(['fee2'], w)),
    ('    公寓租金（长租，按天分到月份）', 4, 'v', lambda w: cols(['rent1', 'rent2'], w)),
    ('    其他收入（其他消费、没收的押金等；折让是负数）', 5, 'v', lambda w: f'{item(["rev", "orev"], ALL, w, -1)}-{cols(ROOM_KEYS, w)}'),
    ('减：营业成本', 6, 'v', lambda w: item(['cogs', 'ocost'], ALL, w)),
    ('    税金及附加', 7, 'v', lambda w: item(['taxs'], ALL, w)),
    ('    销售费用', 8, 'v', lambda w: item(['sell'], ALL, w)),
    ('      其中：渠道佣金（住宿登记的，离店月份）', 9, 'v', lambda w: cols(['comm1', 'comm2'], w)),
    ('    管理费用', 10, 'v', lambda w: item(['adm'], ALL, w)),
    ('    财务费用', 11, 'v', lambda w: item(['fin'], ALL, w)),
    ('二、营业利润', 12, 'calc', '{1}-{6}-{7}-{8}-{10}-{11}'),
    ('加：营业外收入', 13, 'v', lambda w: item(['nrev'], ALL, w, -1)),
    ('减：营业外支出', 14, 'v', lambda w: item(['nexp'], ALL, w)),
    ('三、利润总额', 15, 'calc', '{12}+{13}-{14}'),
    ('减：所得税费用', 16, 'v', lambda w: item(['itax'], ALL, w)),
    ('四、净利润', 17, 'calc', '{15}-{16}'),
]
NP = 17


def _pl_rows(ws, r0, cols_which, fmt=MONEY):
    """write the P&L lines from row r0; cols_which = [(column, which)]; returns {行次: row}"""
    rowof = {no: r0 + i for i, (_lab, no, _k, _f) in enumerate(PL_LINES)}
    for i, (lab, no, kind, f) in enumerate(PL_LINES):
        x = r0 + i
        bold = kind in ('sum', 'calc')
        c = ws.cell(x, 1, lab)
        c.font = F_TOTAL if bold else F_PLAIN
        c.border = BORDER
        c2 = ws.cell(x, 2, no)
        c2.border, c2.font, c2.alignment = BORDER, F_PLAIN, Alignment(horizontal='center')
        for col_, w in cols_which:
            if kind == 'v':
                v = f'=ROUND({f(w)},2)'
            elif kind == 'sum':
                v = '=' + '+'.join(f'{col_}{rowof[k]}' for k in f)
            else:
                expr = f
                for k in sorted(rowof, key=lambda z: -z):
                    expr = expr.replace('{' + str(k) + '}', f'{col_}{rowof[k]}')
                v = '=' + expr
            (total if bold else auto)(ws, x, col_, v, fmt)
    return rowof


# ===================================================================== 利润表
def build_lr(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = 'P'
    top(ws, '利润表', last, '首页选的年、月：本月、本年累计（1 月到选的月份），右边是这一年每个月。内账口径：收入、成本含税；房费按住的晚上分到月份，'
                         '公寓租金按天分到月份，其他消费和渠道佣金算在离店那个月（都在每个月底自动确认）；营业成本是客房、公寓的直接成本'
                         '（布草洗涤、消耗品、水电、维修、房租、一线员工工资、折旧…）。', note_h=44)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    heads(ws, 4, 'A', ['项目', '行次', '本月金额', '本年累计金额'] + [f'{k}月' for k in range(1, 13)], height=30)
    rowof = _pl_rows(ws, 5, [('C', 'm'), ('D', 'y')] + [(CL(4 + k), k) for k in range(1, 13)])
    widths(ws, {'A': 44, 'B': 6, 'C': 15, 'D': 16, **{CL(4 + k): 13 for k in range(1, 13)}})
    ws.freeze_panes = 'C5'
    ROWS['lr'] = rowof
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:${last}${5 + len(PL_LINES) - 1}")


# ===================================================================== 业态利润
YT_LINES = [('营业收入', 'rev'), ('  其中：房费（按晚）', 'fee'), ('        公寓租金（长租）', 'rent'), ('营业成本', 'cost'),
            ('毛利', 'gp'), ('毛利率', 'gpr'), ('税金及附加', 'taxs'), ('销售费用', 'sell'), ('  其中：渠道佣金', 'comm'),
            ('管理费用', 'adm'), ('财务费用', 'fin'), ('营业外收支净额', 'nonop'), ('业态利润（分摊前）', 'sp'), ('分摊公共费用', 'al'),
            ('业态利润（分摊后）', 'spa'), ('所得税费用', 'itx'), ('净利润', 'np'),
            ('经营指标', None),
            ('可售间夜（房间数×天数）', 'av'), ('已售间夜（按天住的，钟点房不算）', 'sn'), ('租约在租的天数（公寓长租）', 'ld'),
            ('入住率（酒店）／出租率（公寓）', 'occ'), ('平均房价（房费÷已售间夜）', 'adr'), ('每间可售房收入（(房费＋租金)÷可售间夜）', 'revpar'),
            ('平均日租金（租金÷在租天数）', 'adrl'), ('订单数（这个月入住的）', 'oc')]
YT_KPI = {'av', 'sn', 'ld', 'occ', 'adr', 'revpar', 'adrl', 'oc'}


def build_yt(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = 'I'
    top(ws, '业态利润（酒店、公寓分开核算）', last,
        '每个业态的收入、成本、费用、利润。业态在录入的时候选：只属于酒店或公寓的直接计入；两边共用的选公共（前台、管理人员工资、物业、'
        '整栋楼的水电、办公…）。【录入本】基础资料①选分摊方法：不分摊（单独列公共）、按收入（那个月两边的收入比例）、按房间数（那个月两边的'
        '可售间夜）、按比例，公共的利润（一般是负数）每个月分到酒店、公寓，分摊后公共那一栏是 0（那个月分不出去的还留在公共）。'
        '所得税算公司的。合计＝利润表。下面是经营指标（口径见【使用说明】）。', note_h=64)
    ws['A3'] = ('=报账套名&"　"&期间名&"　公共费用："&CHOOSE(报分摊码,"不分摊","按收入分摊","按房间数分摊","按比例分摊（酒店 "'
                '&TEXT(报酒店比例,"0%")&"）")')
    ws['A3'].font = F_TOTAL
    ws.merge_cells('B4:E4')
    ws.merge_cells('F4:I4')
    head(ws, 4, 'A', '项目')
    head(ws, 4, 'B', '本月')
    head(ws, 4, 'F', '本年累计')
    for c_ in 'CDEGHI':
        head(ws, 4, c_, None)
    heads(ws, 5, 'B', ['酒店', '公寓', '公共', '合计', '酒店', '公寓', '公共', '合计'], height=22)
    head(ws, 5, 'A', None)
    r0 = 6
    row = {k: r0 + i for i, (_l, k) in enumerate(YT_LINES) if k}
    for i, (lab, k) in enumerate(YT_LINES):
        x = r0 + i
        if k is None:
            section(ws, x, lab)
            continue
        bold = k in ('gp', 'sp', 'spa', 'np')
        c = ws.cell(x, 1, lab)
        c.font = F_TOTAL if bold else F_PLAIN
        c.border = BORDER
        for w, cols_ in (('m', 'BCDE'), ('y', 'FGHI')):
            for si, col_ in enumerate(cols_):
                s = si + 1
                segs = ALL if s == 4 else [s]
                tot = s == 4
                fmt = PCTZ if k in ('gpr', 'occ') else (CNT if k in ('av', 'ld', 'oc') else QTYZ if k == 'sn' else MONEY)
                cc = lambda kk: f'{col_}{row[kk]}'
                if k in YT_KPI and s == 3:
                    v = '=""'
                elif k == 'rev':
                    v = f'=ROUND({item(["rev", "orev"], segs, w, -1)},2)'
                elif k in ('fee', 'rent', 'comm', 'av', 'sn', 'ld', 'oc'):
                    base = {'fee': 'fee', 'rent': 'rent', 'comm': 'comm', 'av': 'av', 'sn': 'sn', 'ld': 'ld', 'oc': 'oc'}[k]
                    ss = [1, 2] if tot else ([s] if s in (1, 2) else [])
                    v = f'=ROUND({cols([f"{base}{z}" for z in ss], w)},2)' if ss else '=0'
                elif k == 'cost':
                    v = f'=ROUND({item(["cogs", "ocost"], segs, w)},2)'
                elif k == 'gp':
                    v = f'={cc("rev")}-{cc("cost")}'
                elif k == 'gpr':
                    v = f'={div(cc("gp"), cc("rev"))}'
                elif k in ('taxs', 'sell', 'adm', 'fin'):
                    v = f'=ROUND({item([k], segs, w)},2)'
                elif k == 'nonop':
                    v = f'=ROUND({item(["nrev"], segs, w, -1)}-({item(["nexp"], segs, w)}),2)'
                elif k == 'sp':
                    v = f'={cc("gp")}-{cc("taxs")}-{cc("sell")}-{cc("adm")}-{cc("fin")}+{cc("nonop")}'
                elif k == 'al':
                    if s in (1, 2):
                        a = f'ydd_a{s}'
                        v = f'=INDEX({a},选月+1)' if w == 'm' else f'=SUMPRODUCT((ydd_r>=1)*(ydd_r<=选月)*{a})'
                    elif s == 3:
                        v = f'=-({cols_[0]}{x}+{cols_[1]}{x})'
                    else:
                        v = '=0'
                elif k == 'spa':
                    v = f'={cc("sp")}+{cc("al")}'
                elif k == 'itx':
                    v = f'=ROUND({item(["itax"], ALL, w)},2)' if tot else '=""'
                elif k == 'np':
                    v = f'={cc("spa")}-{cc("itx")}' if tot else '=""'
                elif k == 'occ':
                    # 酒店：已售间夜÷可售间夜；公寓（和合计）：(已售间夜＋在租天数)÷可售间夜
                    num = cc('sn') if s == 1 else f'{cc("sn")}+{cc("ld")}'
                    v = f'={div(num, cc("av"))}'
                elif k == 'adr':
                    v = f'={div(cc("fee"), cc("sn"))}'
                elif k == 'revpar':
                    num = cc('fee') + '+' + cc('rent')
                    v = f'={div(num, cc("av"))}'
                elif k == 'adrl':
                    v = f'={div(cc("rent"), cc("ld"))}'
                else:
                    v = '=0'
                (total if bold else auto)(ws, x, col_, v, fmt)
    x = r0 + len(YT_LINES)
    ws.cell(x, 1, '核对（合计净利润－利润表净利润，0 才对）').font = F_PLAIN
    lr = ROWS['lr'][NP]
    auto(ws, x, 'E', f"=ROUND(E{row['np']}-'{LR}'!C{lr},2)", MONEY)
    auto(ws, x, 'I', f"=ROUND(I{row['np']}-'{LR}'!D{lr},2)", MONEY)
    ROWS['yt'] = row
    ROWS['yt_chk'] = x
    widths(ws, {'A': 40, **{c_: 13 for c_ in 'BCDEFGHI'}})
    ws.freeze_panes = 'B6'
    page(ws, True, None, f"'{ws.title}'!$A$1:${last}${x}")


# ===================================================================== 资产负债表
def kb(key, pt):
    return f"INDEX(kmd_b_{pt},{K[key]})"


def bs_value(code, pt):
    """资产负债表每一行的公式（pt: y0 年初、m0 月初、m1 月末）"""
    personal = f'SUMPRODUCT((ac_t=5)*(zh_b_{pt}<0)*(-zh_b_{pt}))'
    cash = f'({kb("cash", pt)}+{kb("bank", pt)}+{kb("ocash", pt)}+{personal})'
    d = {
        'cash': cash,
        'ar': f'SUM(wl_ar_{pt})',
        'pre': f'SUM(wl_pre_{pt})',
        'orec': (f'SUMPRODUCT((wl_o_{pt}>0)*wl_o_{pt})+SUMPRODUCT((wl_d_{pt}>0)*wl_d_{pt})+SUMPRODUCT((wl_l_{pt}>0)*wl_l_{pt})'
                 f'+MAX(0,{kb("susp", pt)})+MAX(0,{kb("wh", pt)})+MAX(0,{kb("tax", pt)})'),
        'ppd': kb('ppd', pt),
        'fa': kb('fa', pt),
        'acd': f'-{kb("acd", pt)}',
        'loan': f'SUMPRODUCT((wl_l_{pt}<0)*(-wl_l_{pt}))',
        'ap': f'SUM(wl_ap_{pt})',
        'adv': f'SUM(wl_adv_{pt})',
        'pay': f'-{kb("pay", pt)}',
        'tax': f'MAX(0,-{kb("tax", pt)})',
        'opay': (f'SUMPRODUCT((wl_o_{pt}<0)*(-wl_o_{pt}))+SUMPRODUCT((wl_d_{pt}<0)*(-wl_d_{pt}))+MAX(0,-{kb("susp", pt)})'
                 f'+MAX(0,-{kb("wh", pt)})+{personal}'),
        'dep': f'SUMPRODUCT((wl_d_{pt}<0)*(-wl_d_{pt}))',
        'cap': f'-{kb("cap", pt)}',
        're': f'-({kb("ytd", pt)}+{kb("re", pt)}+{kb("div", pt)})',
    }
    return d[code]


BS_LEFT = [('流动资产：', None), ('货币资金', 'cash'), ('应收账款（客人、渠道、协议单位、租客）', 'ar'), ('预付账款', 'pre'),
           ('其他应收款', 'orec'), ('待摊费用', 'ppd'), ('流动资产合计', 'ca'), ('非流动资产：', None),
           ('固定资产原价（装修、家具家电、布草、设备）', 'fa'), ('减：累计折旧', 'acd'), ('固定资产净值', 'nfa'), ('非流动资产合计', 'nca'),
           ('资产总计', 'ta')]
BS_RIGHT = [('流动负债：', None), ('短期借款', 'loan'), ('应付账款（供应商、欠渠道的佣金）', 'ap'), ('预收账款（预付的房费、预交的租金）', 'adv'),
            ('应付职工薪酬', 'pay'), ('应交税费', 'tax'), ('其他应付款', 'opay'), ('  其中：押金（客人、租客交的）', 'dep'),
            ('流动负债合计', 'cl'), ('负债合计', 'tl'), ('所有者权益：', None), ('实收资本', 'cap'), ('未分配利润', 're'),
            ('所有者权益合计', 'te'), ('负债和所有者权益总计', 'tle')]


def build_bs(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = 'F'
    top(ws, '资产负债表', last, '期末＝首页选的月份月底，年初＝那一年年初（开账那一年＝开账那天）。应收、预收按每个客人、渠道、租客分正负（渠道是负数'
                               '＝欠渠道的佣金，算应付），应付、预付按每个供应商分正负；押金按每个单位；老板个人卡是负数的算其他应付；待查（资金台账'
                               '分不了类的钱）正数算其他应收、负数算其他应付。未分配利润＝开账倒算＋开账以来的利润－股东取款。最后一行核对要是 0。',
        note_h=58)
    ws['A3'] = '=报账套名&"　"&TEXT(月末日,"yyyy年m月d日")'
    ws['A3'].font = F_TOTAL
    heads(ws, 4, 'A', ['资产', '期末余额', '年初余额', '负债和所有者权益', '期末余额', '年初余额'], height=22)
    r0 = 5
    rows_l = {k: r0 + i for i, (_l, k) in enumerate(BS_LEFT)}
    rows_r = {k: r0 + i for i, (_l, k) in enumerate(BS_RIGHT)}
    hid = {'m1': ('B', 'E'), 'y0': ('C', 'F'), 'm0': ('H', 'I')}         # H、I 隐藏：月初
    for side, lines, rows, lab_col in (('L', BS_LEFT, rows_l, 'A'), ('R', BS_RIGHT, rows_r, 'D')):
        for i, (lab, k) in enumerate(lines):
            x = r0 + i
            c = ws.cell(x, CI(lab_col), lab)
            bold = k in ('ca', 'nca', 'ta', 'nfa', 'cl', 'tl', 'te', 'tle')
            c.font = F_TOTAL if (bold or k is None) else F_PLAIN
            c.border = BORDER
            if k is None:
                continue
            for pt, (cl_, cr_) in hid.items():
                col_ = cl_ if side == 'L' else cr_
                rr = rows
                if k == 'ca':
                    f = '=' + '+'.join(f'{col_}{rr[z]}' for z in ('cash', 'ar', 'pre', 'orec', 'ppd'))
                elif k == 'nfa':
                    f = f'={col_}{rr["fa"]}-{col_}{rr["acd"]}'
                elif k == 'nca':
                    f = f'={col_}{rr["nfa"]}'
                elif k == 'ta':
                    f = f'={col_}{rr["ca"]}+{col_}{rr["nca"]}'
                elif k == 'cl':
                    f = '=' + '+'.join(f'{col_}{rr[z]}' for z in ('loan', 'ap', 'adv', 'pay', 'tax', 'opay'))
                elif k == 'tl':
                    f = f'={col_}{rr["cl"]}'
                elif k == 'te':
                    f = f'={col_}{rr["cap"]}+{col_}{rr["re"]}'
                elif k == 'tle':
                    f = f'={col_}{rr["tl"]}+{col_}{rr["te"]}'
                else:
                    f = f'=ROUND({bs_value(k, pt)},2)'
                if pt == 'm0':
                    helper(ws, x, col_, f, MONEY)
                else:
                    (total if bold else auto)(ws, x, col_, f, MONEY)
    x = r0 + max(len(BS_LEFT), len(BS_RIGHT)) + 1
    ws.cell(x, 1, '核对（资产－负债－权益＝0）').font = F_TOTAL
    for col_, cr_ in (('B', 'E'), ('C', 'F'), ('H', 'I')):
        f = f'=ROUND({col_}{rows_l["ta"]}-{cr_}{rows_r["tle"]},2)'
        if col_ == 'H':
            helper(ws, x, col_, f, MONEY)
        else:
            total(ws, x, col_, f, MONEY)
    ROWS['bs_l'], ROWS['bs_r'], ROWS['bs_chk'] = rows_l, rows_r, x
    head(ws, 4, 'H', '月初（资产）', helper=True)
    head(ws, 4, 'I', '月初（负债权益）', helper=True)
    ws.column_dimensions['G'].width = 2
    ws.column_dimensions['H'].hidden = True
    ws.column_dimensions['I'].hidden = True
    widths(ws, {'A': 40, 'B': 16, 'C': 16, 'D': 36, 'E': 16, 'F': 16})
    page(ws, False, None, f"'{ws.title}'!$A$1:${last}${x}")


def bsc(k, pt='m1'):
    """资产负债表那一格：k＝项目，pt＝m1 期末、y0 年初、m0 月初（隐藏栏）"""
    if k in ROWS['bs_l']:
        return f"'{BS}'!{dict(m1='B', y0='C', m0='H')[pt]}{ROWS['bs_l'][k]}"
    return f"'{BS}'!{dict(m1='E', y0='F', m0='I')[pt]}{ROWS['bs_r'][k]}"


# ===================================================================== 现金流量表
CF_LINES = [('一、经营活动产生的现金流量', None), ('销售商品、提供劳务收到的现金', 1), ('收到其他与经营活动有关的现金', 2), ('经营活动现金流入小计', 'in1'),
            ('购买商品、接受劳务支付的现金', 3), ('支付的职工薪酬', 4), ('支付的税费', 5), ('支付其他与经营活动有关的现金', 6),
            ('经营活动现金流出小计', 'out1'), ('经营活动产生的现金流量净额', 'net1'),
            ('二、投资活动产生的现金流量', None), ('处置固定资产收回的现金净额', 7), ('购建固定资产支付的现金', 8), ('投资活动产生的现金流量净额', 'net2'),
            ('三、筹资活动产生的现金流量', None), ('取得借款收到的现金', 9), ('吸收投资者投资收到的现金', 10), ('偿还借款本金支付的现金', 11),
            ('偿还借款利息、分配利润支付的现金', 12), ('筹资活动产生的现金流量净额', 'net3'),
            ('四、现金净增加额', 'net'), ('加：期初现金余额', 'beg'), ('五、期末现金余额', 'end'),
            ('    其中：老板个人卡月末负数（列其他应付款）', 'card'),
            ('    资产负债表的货币资金（期末现金减上一行）', 'bsc'), ('核对（期末－资金账户月末余额合计，0 才对）', 'chk')]
CF_OUT = {3, 4, 5, 6, 8, 11, 12}


def build_xl(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = 'C'
    top(ws, '现金流量表（直接法）', last, '按资金台账每一笔的收支类别归到现金流量项目（类别可以另选项目，空着按类型）：收房费、渠道结算款、租金'
                                       '＝销售商品提供劳务收到的现金；押金收退、往来款＝收到（支付）其他。内部转账不算；分不了类的（待查）收入算收到其他、'
                                       '支出算支付其他。现金＝所有资金账户（含老板个人卡），期末要等于资金汇总的账户合计；老板个人卡月末是负数的（公司欠老板的）'
                                       '资产负债表列在其他应付款，所以资产负债表的货币资金＝期末现金减掉这个负数。', note_h=72)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    heads(ws, 4, 'A', ['项目', '本月金额', '本年累计金额'], height=22)
    r0 = 5
    row = {}
    for i, (lab, k) in enumerate(CF_LINES):
        row[k if k is not None else f'h{i}'] = r0 + i
    for i, (lab, k) in enumerate(CF_LINES):
        x = r0 + i
        c = ws.cell(x, 1, lab)
        bold = (isinstance(k, str) and k not in ('card', 'bsc')) or k is None
        c.font = F_TOTAL if bold else F_PLAIN
        c.border = BORDER
        if k is None:
            continue
        for col_, per in (('B', 'm'), ('C', 'y')):
            crit = 'zj_mi,凭月' if per == 'm' else 'zj_mi,">="&年起序,zj_mi,"<="&末序'
            guard = '凭月=0' if per == 'm' else '末序<1'
            if isinstance(k, int):
                sign = '-' if k in CF_OUT else ''
                f = f'=IF({guard},0,ROUND({sign}SUMIFS(zj_net,zj_cf,{k},{crit}),2))'
            elif k == 'in1':
                f = f'={col_}{row[1]}+{col_}{row[2]}'
            elif k == 'out1':
                f = '=' + '+'.join(f'{col_}{row[z]}' for z in (3, 4, 5, 6))
            elif k == 'net1':
                f = f'={col_}{row["in1"]}-{col_}{row["out1"]}'
            elif k == 'net2':
                f = f'={col_}{row[7]}-{col_}{row[8]}'
            elif k == 'net3':
                f = f'={col_}{row[9]}+{col_}{row[10]}-{col_}{row[11]}-{col_}{row[12]}'
            elif k == 'net':
                f = f'={col_}{row["net1"]}+{col_}{row["net2"]}+{col_}{row["net3"]}'
            elif k == 'beg':
                f = f'=ROUND(SUM(zh_b_{"m0" if per == "m" else "y0"}),2)'
            elif k == 'end':
                f = f'={col_}{row["net"]}+{col_}{row["beg"]}'
            elif k == 'card':
                f = '=ROUND(SUMPRODUCT((ac_t=5)*(zh_b_m1<0)*zh_b_m1),2)'
            elif k == 'bsc':
                f = f'={col_}{row["end"]}-{col_}{row["card"]}'
            else:
                f = f'=ROUND({col_}{row["end"]}-SUM(zh_b_m1),2)'
            (total if bold else auto)(ws, x, col_, f, MONEY)
    ROWS['xl'] = row
    widths(ws, {'A': 44, 'B': 16, 'C': 16})
    page(ws, False, None, f"'{ws.title}'!$A$1:${last}${r0 + len(CF_LINES) - 1}")


# ===================================================================== 首页
def build_home(ws, r, demo):
    ws.sheet_properties.tabColor = 'C00000'
    last = 'H'
    title(ws, f'{CO} · 首页（报表本）', last)
    ws['A2'] = '=报账套名'
    ws['A2'].font = F_TOTAL
    if demo:
        from guidejd import DEMO_LINE
        ws['C2'] = DEMO_LINE
        ws['C2'].font = F_WARN
    label(ws, 'A4', '年份')
    sel(ws, 'B4', INT)
    label(ws, 'C4', '月份')
    sel(ws, 'D4', INT)
    ws['E4'] = '=" 看："&期间名&"（空着＝最后记账的那个月）"'
    ws['E4'].font = F_PLAIN
    x = 6
    section(ws, x, '① 本月经营')
    x += 1
    heads(ws, x, 'A', ['项目', '本月', '本年累计', '', '项目', '月末'], height=22)
    lr, yt = ROWS['lr'], ROWS['yt']
    bsr = lambda k: '=' + bsc(k)
    kpis = [('营业收入', f"='{LR}'!C{lr[1]}", f"='{LR}'!D{lr[1]}"),
            ('  客房收入—酒店', f"='{LR}'!C{lr[2]}", f"='{LR}'!D{lr[2]}"),
            ('  公寓收入（按天住的＋长租租金）', f"='{LR}'!C{lr[3]}+'{LR}'!C{lr[4]}", f"='{LR}'!D{lr[3]}+'{LR}'!D{lr[4]}"),
            ('毛利（营业收入－营业成本）', f"='{YT}'!E{yt['gp']}", f"='{YT}'!I{yt['gp']}"),
            ('渠道佣金', f"='{LR}'!C{lr[9]}", f"='{LR}'!D{lr[9]}"),
            ('净利润', f"='{LR}'!C{lr[NP]}", f"='{LR}'!D{lr[NP]}")]
    right = [('货币资金', bsr('cash')), ('应收账款', bsr('ar')), ('预收账款（预付的房费、租金）', bsr('adv')),
             ('押金（客人、租客交的）', bsr('dep')), ('应付账款', bsr('ap')), ('未分配利润', bsr('re'))]
    for i in range(6):
        y = x + 1 + i
        plain(ws, y, 'A', kpis[i][0])
        auto(ws, y, 'B', kpis[i][1], MONEY)
        auto(ws, y, 'C', kpis[i][2], MONEY)
        plain(ws, y, 'E', right[i][0])
        auto(ws, y, 'F', right[i][1], MONEY)
    ROWS['home_kpi'] = x + 1
    x += 8
    section(ws, x, '② 经营指标（本月；口径见【使用说明】）')
    x += 1
    heads(ws, x, 'A', ['指标', '酒店', '公寓', '合计'], height=22)
    kp = [('可售间夜', 'av', CNT), ('已售间夜（按天住的）', 'sn', QTYZ), ('租约在租的天数', 'ld', CNT), ('入住率／出租率', 'occ', PCTZ),
          ('平均房价（ADR）', 'adr', MONEY), ('每间可售房收入（RevPAR）', 'revpar', MONEY)]
    for i, (lab, k, fmt) in enumerate(kp):
        y = x + 1 + i
        plain(ws, y, 'A', lab)
        for col_, src in (('B', 'B'), ('C', 'C'), ('D', 'E')):
            auto(ws, y, col_, f"='{YT}'!{src}{yt[k]}", fmt)
    ROWS['home_kp'] = x + 1
    x += len(kp) + 2
    section(ws, x, '③ 要处理的（录入本的红字行没算进报表）')
    x += 1
    heads(ws, x, 'A', ['录入本的表', '红字', '注意', '没公式的行', '超过取数上限', '说明'], height=30)
    rows_chk = []
    for sh in COUNT_SHEETS:
        x += 1
        plain(ws, x, 'A', sh)
        auto(ws, x, 'B', f'=N({r.exp("红字_" + sh)})', CNT)
        auto(ws, x, 'C', f'=N({r.exp("注意_" + sh)})', CNT)
        if sh in LIGHT:
            auto(ws, x, 'D', f'=N({r.exp("没公式_" + sh)})', CNT)
            pre = PREFIX[sh]
            auto(ws, x, 'E', f'=MAX(0,N({r.exp("已用_" + sh)})-SUM({pre}_flag))', CNT)
            auto(ws, x, 'F', (f'=IF(E{x}>0,"录入本有 "&E{x}&" 行报表本读不到：照使用说明把「{MIRROR[sh]}」加长",'
                              f'IF(D{x}>0,"有 "&D{x}&" 行没公式（插行时没复制整行），没算进去",""))'), GEN)
        else:
            auto(ws, x, 'D', '=0', CNT)
            auto(ws, x, 'E', '=0', CNT)
            auto(ws, x, 'F', '=""', GEN)
        rows_chk.append(x)
    r_a, r_b = rows_chk[0], rows_chk[-1]
    ROWS['home_chk'] = (r_a, r_b)
    cf_bad(ws, f'B{r_a}:B{r_b}', f'B{r_a}>0')
    cf_remind(ws, f'C{r_a}:C{r_b}', f'C{r_a}>0')
    cf_bad(ws, f'D{r_a}:E{r_b}', f'D{r_a}>0')
    x += 2
    section(ws, x, '④ 提醒（按【录入本】基础资料①「看欠租、到期的日期」，空＝最后记账那天）')
    x += 1
    A = '报看到期日'
    rem = [('公寓欠租合计（到那天该收没收的）', '=ROUND(SUM(gy_owe),2)', MONEY),
           ('公寓欠租的合同份数', '=COUNTIF(gy_owe,">0.005")', CNT),
           (f'{SOON} 天内到期的合同份数', f'=COUNTIFS(gy_lf,1,gy_e,">="&{A},gy_e,"<"&({A}+{SOON}))', CNT),
           ('已经离店、押金还没退的订单数', f'=COUNTIFS(zs_df,1,zs_dep,">0.005",zs_d2,"<="&{A})', CNT),
           ('离店超过账期还没收清的订单数', '=SUM(zs_od)', CNT),
           ('离店超过账期还没收清的金额', '=ROUND(SUMIFS(zs_unpaid,zs_od,1),2)', MONEY)]
    for lab, f, fmt in rem:
        x += 1
        plain(ws, x, 'A', lab)
        auto(ws, x, 'B', f, fmt)
    ROWS['home_rem'] = (x - len(rem) + 1, x)
    cf_remind(ws, f'B{x - len(rem) + 1}:B{x}', f'N(B{x - len(rem) + 1})>0.005')
    x += 2
    section(ws, x, '⑤ 核对（都要是 0）')
    x += 1
    checks = [('资产负债表核对（资产－负债－权益）', f"='{BS}'!B{ROWS['bs_chk']}"),
              ('科目余额表：借方合计－贷方合计（期末）', f"={ROWS['kmb_chk']}"),
              ('凭证列表：本月借贷不平的凭证张数', f"={ROWS['pzl_bad']}"),
              ('现金流量表：期末现金－资金账户余额', f"='{XL}'!B{ROWS['xl']['chk']}"),
              ('业态利润合计－利润表净利润', f"='{YT}'!E{ROWS['yt_chk']}"),
              ('待查（资金台账分不了类的钱，月末余额）', f'=ROUND(INDEX(kmd_b_m1,{K["susp"]}),2)')]
    for lab, f in checks:
        x += 1
        plain(ws, x, 'A', lab)
        auto(ws, x, 'B', f, CNT if '张数' in lab else MONEY)
    ROWS['home_checks'] = (x - len(checks) + 1, x)
    cf_bad(ws, f'B{x - len(checks) + 1}:B{x}', f'ABS(N(B{x - len(checks) + 1}))>0.005')
    x += 2
    section(ws, x, '⑥ 报表目录')
    toc = [(LR, '本月、本年、每个月的利润'), (YT, '酒店、公寓、公共分开的利润（公共可以分摊）和经营指标'), (BS, '月末、年初'),
           (XL, '直接法，本月、本年'), (JY, '每个月的收入、利润、入住率（两张图），渠道、房型'), (FS, '每个房间的可售天数、入住率、房费、租金'),
           (QD, '每个渠道、协议单位的订单、间夜、房费、佣金、应收'), (DD, '这个月住的每一个订单：房费、已收、未收、押金'),
           (GYZ, '每份公寓合同：本月租金、该收、已收、欠租、预收、下次收租日'), (YJT, '每个单位的押金，没退的订单、合同'),
           (WL, '每个往来单位的应收应付、预收预付、押金、其他往来'), (ZJH, '每个账户月初、收、支、月末，选一个账户看每一笔'),
           (FYM, '每个收支类别每个月'), (GZH, '每个人这个月的工资、实发、还欠的'), (KMB, '每个科目期初、发生额、期末'),
           (PZL, '这个月的每一张凭证'), (PZ, '选一张凭证看分录'), (SM, '怎么看、口径、怎么扩展')]
    for i, (sh, desc) in enumerate(toc):
        y = x + 1 + i
        jump(ws, y, 'A', sh, f"'{sh}'!A1")
        plain(ws, y, 'B', desc)
        ws.merge_cells(f'B{y}:F{y}')
    widths(ws, {'A': 36, 'B': 15, 'C': 15, 'D': 12, 'E': 28, 'F': 16, 'G': 2, 'H': 2})
    ws.column_dimensions['F'].width = 46
    page(ws, False, None, f"'{ws.title}'!$A$1:$F${x + len(toc)}")
