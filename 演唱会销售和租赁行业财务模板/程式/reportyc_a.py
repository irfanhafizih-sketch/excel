"""Report book, part A: 首页, 利润表, 板块利润, 资产负债表, 现金流量表, 财务比率."""
from openpyxl.styles import Alignment
from rbaseyc import *
from ledgeryc import PREFIX
from ledgeryc2 import ycol

# ===================================================================== 月度底稿的值
def yv(pk, s, which):
    cols = [f'ydd_{ycol("b", pk, s)}', f'ydd_{ycol("s", pk, s)}']
    if which == 'm':
        return '+'.join(f'INDEX({c},选月+1)' for c in cols)
    if which == 'y':
        return '+'.join(f'SUMPRODUCT((ydd_r>=1)*(ydd_r<=选月)*{c})' for c in cols)
    return '+'.join(f'INDEX({c},{which}+1)' for c in cols)


def item(pks, segs, which, sign=1):
    body = '+'.join(yv(pk, s, which) for pk in pks for s in segs)
    return f'{"-" if sign < 0 else ""}({body})'


def comm_total(which, s=None):
    cols = ['ygd_cs', 'ygd_cr'] if s is None else [['ygd_cs', 'ygd_cr'][s - 1]]
    if which == 'm':
        return '(' + '+'.join(f'SUMIFS({c},ygd_m,凭月)' for c in cols) + ')'
    if which == 'y':
        return '(' + '+'.join(f'SUMIFS({c},ygd_m,">="&年起序,ygd_m,"<="&末序)' for c in cols) + ')'
    return '(' + '+'.join(f'SUMIFS({c},ygd_m,年基序+{which})' for c in cols) + ')'


ALL = (1, 2, 3)
# 利润表的行：(项目, 行次, 种类, 公式 fn(which) 或 汇总的行次)
PL_LINES = [
    ('一、营业收入', 1, 'sum', [2, 3, 4]),
    ('    主营业务收入—销售', 2, 'v', lambda w: item(['rev'], [1], w, -1)),
    ('    主营业务收入—租赁', 3, 'v', lambda w: item(['rev'], [2], w, -1)),
    ('    其他业务收入（租赁赔偿等）', 4, 'v', lambda w: f'{item(["orev"], ALL, w, -1)}+{item(["rev"], [3], w, -1)}'),
    ('减：营业成本', 5, 'sum', [6, 7, 8]),
    ('    主营业务成本—销售', 6, 'v', lambda w: item(['cogs'], [1], w)),
    ('    主营业务成本—租赁（含租赁用品折旧）', 7, 'v', lambda w: item(['cogs'], [2], w)),
    ('    其他（公共的成本、其他业务成本）', 8, 'v', lambda w: f'{item(["cogs"], [3], w)}+{item(["ocost"], ALL, w)}'),
    ('    税金及附加', 9, 'v', lambda w: item(['taxs'], ALL, w)),
    ('    销售费用', 10, 'v', lambda w: item(['sell'], ALL, w)),
    ('      其中：提成', 11, 'v', lambda w: comm_total(w)),
    ('    管理费用', 12, 'v', lambda w: item(['adm'], ALL, w)),
    ('    财务费用', 13, 'v', lambda w: item(['fin'], ALL, w)),
    ('二、营业利润', 14, 'calc', '{1}-{5}-{9}-{10}-{12}-{13}'),
    ('加：营业外收入', 15, 'v', lambda w: item(['nrev'], ALL, w, -1)),
    ('减：营业外支出', 16, 'v', lambda w: item(['nexp'], ALL, w)),
    ('三、利润总额', 17, 'calc', '{14}+{15}-{16}'),
    ('减：所得税费用', 18, 'v', lambda w: item(['itax'], ALL, w)),
    ('四、净利润', 19, 'calc', '{17}-{18}'),
]


def _pl_rows(ws, r0, cols_which, fmt=MONEY):
    """write the P&L lines from row r0; cols_which = [(column, which)]; returns {行次: row}"""
    rowof = {}
    for i, (lab, no, kind, f) in enumerate(PL_LINES):
        x = r0 + i
        rowof[no] = x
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
            cell = total(ws, x, col_, v, fmt) if bold else auto(ws, x, col_, v, fmt)
    return rowof


# ===================================================================== 利润表
def build_lr(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = 'P'
    top(ws, '利润表', last, '首页选的年、月：本月、本年累计（1 月到选的月份），右边是这一年每个月。内账口径：收入、成本含税；销售成本按每个商品当月一次加权平均，'
                         '租赁成本是租赁用品的折旧和租赁的直接费用；销售费用里的提成按业绩每月自动计提。', note_h=36)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    heads(ws, 4, 'A', ['项目', '行次', '本月金额', '本年累计金额'] + [f'{k}月' for k in range(1, 13)], height=30)
    rowof = _pl_rows(ws, 5, [('C', 'm'), ('D', 'y')] + [(CL(4 + k), k) for k in range(1, 13)])
    widths(ws, {'A': 34, 'B': 6, 'C': 15, 'D': 16, **{CL(4 + k): 13 for k in range(1, 13)}})
    ws.freeze_panes = 'C5'
    ROWS['lr'] = rowof
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:${last}${5 + len(PL_LINES)}")


# ===================================================================== 板块利润
BK_LINES = [('营业收入', 'rev'), ('营业成本', 'cost'), ('毛利', 'gp'), ('毛利率', 'gpr'), ('税金及附加', 'taxs'), ('销售费用', 'sell'),
            ('  其中：提成', 'comm'), ('管理费用', 'adm'), ('财务费用', 'fin'), ('营业外收支净额', 'nonop'),
            ('板块利润（分摊前）', 'sp'), ('分摊公共费用', 'al'), ('板块利润（分摊后）', 'spa'), ('所得税费用', 'itx'), ('净利润', 'np')]


def build_bk(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = 'I'
    top(ws, '板块利润（销售、租赁分开核算）', last,
        '每个板块的收入、成本、费用、利润。公共＝两个板块共同的（房租、办公、管理人员工资…）；【录入本】基础资料①选「按收入分摊」或「按比例分摊」，'
        '公共的利润（一般是负数）每个月按那个月两个板块的收入比例（或固定比例）分到销售、租赁，分摊后公共那一栏是 0（那个月没有收入的分不出去，'
        '还留在公共）。所得税算公司的，不分板块。合计＝利润表。', note_h=50)
    ws['A3'] = '=报账套名&"　"&期间名&"　公共费用："&CHOOSE(报分摊码,"不分摊","按收入分摊","按比例分摊（销售 "&TEXT(报销售比例,"0%")&"）")'
    ws['A3'].font = F_TOTAL
    ws.merge_cells('B4:E4')
    ws.merge_cells('F4:I4')
    head(ws, 4, 'A', '项目')
    head(ws, 4, 'B', '本月')
    head(ws, 4, 'F', '本年累计')
    for c_ in 'CDEGHI':
        head(ws, 4, c_, None)
    heads(ws, 5, 'B', ['销售', '租赁', '公共', '合计', '销售', '租赁', '公共', '合计'], height=22)
    head(ws, 5, 'A', None)
    r0 = 6
    row = {k: r0 + i for i, (_l, k) in enumerate(BK_LINES)}
    for i, (lab, k) in enumerate(BK_LINES):
        x = r0 + i
        bold = k in ('gp', 'sp', 'spa', 'np')
        c = ws.cell(x, 1, lab)
        c.font = F_TOTAL if bold else F_PLAIN
        c.border = BORDER
        for blk, (w, cols) in enumerate((('m', 'BCDE'), ('y', 'FGHI'))):
            for si, col_ in enumerate(cols):
                s = si + 1
                segs = ALL if s == 4 else [s]
                fmt = PCTZ if k == 'gpr' else MONEY
                tot = s == 4
                if k == 'rev':
                    v = f'=ROUND({item(["rev", "orev"], segs, w, -1)},2)'
                elif k == 'cost':
                    v = f'=ROUND({item(["cogs", "ocost"], segs, w)},2)'
                elif k == 'gp':
                    v = f'={col_}{row["rev"]}-{col_}{row["cost"]}'
                elif k == 'gpr':
                    v = f'={div(f"{col_}{row["gp"]}", f"{col_}{row["rev"]}")}'
                elif k in ('taxs', 'sell', 'adm', 'fin'):
                    v = f'=ROUND({item([k], segs, w)},2)'
                elif k == 'comm':
                    v = (f'=ROUND({comm_total(w)},2)' if tot else f'=ROUND({comm_total(w, s)},2)' if s in (1, 2) else '=0')
                elif k == 'nonop':
                    v = f'=ROUND({item(["nrev"], segs, w, -1)}-({item(["nexp"], segs, w)}),2)'
                elif k == 'sp':
                    v = f'={col_}{row["gp"]}-{col_}{row["taxs"]}-{col_}{row["sell"]}-{col_}{row["adm"]}-{col_}{row["fin"]}+{col_}{row["nonop"]}'
                elif k == 'al':
                    if s in (1, 2):
                        a = f'ydd_a{s}'
                        v = (f'=INDEX({a},选月+1)' if w == 'm' else f'=SUMPRODUCT((ydd_r>=1)*(ydd_r<=选月)*{a})')
                    elif s == 3:
                        v = f'=-({cols[0]}{x}+{cols[1]}{x})'
                    else:
                        v = '=0'
                elif k == 'spa':
                    v = f'={col_}{row["sp"]}+{col_}{row["al"]}'
                elif k == 'itx':
                    v = f'=ROUND({item(["itax"], ALL, w)},2)' if tot else '=""'
                else:   # np
                    v = f'={col_}{row["spa"]}-{col_}{row["itx"]}' if tot else '=""'
                cell = total(ws, x, col_, v, fmt) if bold else auto(ws, x, col_, v, fmt)
    x = r0 + len(BK_LINES)
    ws.cell(x, 1, '核对（合计净利润－利润表净利润，0 才对）').font = F_PLAIN
    lr = ROWS['lr'][19]
    auto(ws, x, 'E', f"=ROUND(E{row['np']}-'{LR}'!C{lr},2)", MONEY)
    auto(ws, x, 'I', f"=ROUND(I{row['np']}-'{LR}'!D{lr},2)", MONEY)
    ROWS['bk'] = row
    ROWS['bk_chk'] = x
    widths(ws, {'A': 26, **{c_: 13 for c_ in 'BCDEFGHI'}})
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
        'inv': kb('inv', pt),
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


BS_LEFT = [('流动资产：', None), ('货币资金', 'cash'), ('应收账款', 'ar'), ('预付账款', 'pre'), ('其他应收款', 'orec'), ('存货', 'inv'),
           ('待摊费用', 'ppd'), ('流动资产合计', 'ca'), ('非流动资产：', None), ('固定资产原价（含租赁用品）', 'fa'), ('减：累计折旧', 'acd'),
           ('固定资产净值', 'nfa'), ('非流动资产合计', 'nca'), ('资产总计', 'ta')]
BS_RIGHT = [('流动负债：', None), ('短期借款', 'loan'), ('应付账款', 'ap'), ('预收账款', 'adv'), ('应付职工薪酬', 'pay'), ('应交税费', 'tax'),
            ('其他应付款', 'opay'), ('  其中：租赁押金', 'dep'), ('流动负债合计', 'cl'), ('负债合计', 'tl'), ('所有者权益：', None),
            ('实收资本', 'cap'), ('未分配利润', 're'), ('所有者权益合计', 'te'), ('负债和所有者权益总计', 'tle')]


def build_bs(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = 'F'
    top(ws, '资产负债表', last, '期末＝首页选的月份月底，年初＝那一年年初（开账那一年＝开账那天）。应收、预收按每个客户分正负，应付、预付按每个供应商分正负；'
                               '老板个人卡是负数的算其他应付；待查（资金台账分不了类的钱）正数算其他应收、负数算其他应付。未分配利润＝开账倒算＋开账以来的利润'
                               '－股东取款。最后一行核对要是 0。', note_h=50)
    ws['A3'] = '=报账套名&"　"&TEXT(月末日,"yyyy年m月d日")'
    ws['A3'].font = F_TOTAL
    heads(ws, 4, 'A', ['资产', '期末余额', '年初余额', '负债和所有者权益', '期末余额', '年初余额'], height=22)
    r0 = 5
    rows_l = {k: r0 + i for i, (_l, k) in enumerate(BS_LEFT)}
    rows_r = {k: r0 + i for i, (_l, k) in enumerate(BS_RIGHT)}
    hid = {'m1': ('B', 'E'), 'y0': ('C', 'F'), 'm0': ('H', 'I')}         # H、I 隐藏：月初（财务比率用）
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
                    f = '=' + '+'.join(f'{col_}{rr[z]}' for z in ('cash', 'ar', 'pre', 'orec', 'inv', 'ppd'))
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
    widths(ws, {'A': 26, 'B': 16, 'C': 16, 'D': 22, 'E': 16, 'F': 16})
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
    top(ws, '现金流量表（直接法）', last, '按资金台账每一笔的收支类别归到现金流量项目（类别可以另选项目，空着按类型）。内部转账不算；分不了类的（待查）'
                                       '收入算收到其他、支出算支付其他。现金＝所有资金账户（含老板个人卡），期末要等于资金汇总的账户合计；老板个人卡月末是负数的'
                                       '（公司欠老板的）资产负债表列在其他应付款，所以资产负债表的货币资金＝期末现金减掉这个负数。', note_h=58)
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
    widths(ws, {'A': 40, 'B': 16, 'C': 16})
    page(ws, False, None, f"'{ws.title}'!$A$1:${last}${r0 + len(CF_LINES) - 1}")


# ===================================================================== 财务比率
def build_bl(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    last = 'E'
    top(ws, '财务比率', last, '每个指标的计算口径、期间和数据来源写在右边。时点指标看月末、年初；期间指标看本月、本年累计（1 月到选的月份），'
                            '周转率不年化。分母是 0（没有收入、没有存货的月份）显示「—」。', note_h=40)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    bs, br = ROWS['bs_l'], ROWS['bs_r']
    lr = ROWS['lr']
    B = lambda col_, k, side='L': bsc(k, {'B': 'm1', 'C': 'y0', 'H': 'm0'}[col_])
    L_ = lambda col_, no: f"'{LR}'!{col_}{lr[no]}"
    bk = ROWS['bk']
    K_ = lambda col_, k: f"'{BK}'!{col_}{bk[k]}"
    dash = lambda a, b: f'=IF(ABS({b})<0.005,"—",({a})/({b}))'
    x = 4
    out = {}

    def sec(title_, cols):
        nonlocal x
        section(ws, x, title_)
        x += 1
        heads(ws, x, 'A', ['指标'] + cols + ['计算口径', '数据来源'], height=22)
        x += 1

    def line(name, v1, v2, rule, src, key, fmt=PCTZ):
        nonlocal x
        plain(ws, x, 'A', name)
        auto(ws, x, 'B', v1, fmt)
        auto(ws, x, 'C', v2, fmt)
        plain(ws, x, 'D', rule, wrap=True)
        plain(ws, x, 'E', src, wrap=True)
        ws.row_dimensions[x].height = 30
        out[key] = x
        x += 1
    sec('一、偿债能力（时点）', ['月末', '年初'])
    line('资产负债率', dash(B('B', 'tl', 'R'), B('B', 'ta')), dash(B('C', 'tl', 'R'), B('C', 'ta')), '负债合计÷资产总计',
         '资产负债表', 'dr')
    line('流动比率', dash(B('B', 'ca'), B('B', 'cl', 'R')), dash(B('C', 'ca'), B('C', 'cl', 'R')), '流动资产合计÷流动负债合计',
         '资产负债表', 'cr', '0.00;[Red]-0.00')
    line('速动比率', dash(f'{B("B", "ca")}-{B("B", "inv")}', B('B', 'cl', 'R')), dash(f'{B("C", "ca")}-{B("C", "inv")}', B('C', 'cl', 'R')),
         '(流动资产合计－存货)÷流动负债合计', '资产负债表', 'qr', '0.00;[Red]-0.00')
    x += 1
    sec('二、盈利能力（期间）', ['本月', '本年累计'])
    line('毛利率（公司）', dash(f'{L_("C", 1)}-{L_("C", 5)}', L_('C', 1)), dash(f'{L_("D", 1)}-{L_("D", 5)}', L_('D', 1)),
         '(营业收入－营业成本)÷营业收入', '利润表', 'gm')
    line('毛利率（销售板块）', dash(K_('B', 'gp'), K_('B', 'rev')), dash(K_('F', 'gp'), K_('F', 'rev')), '销售板块毛利÷销售板块营业收入',
         '板块利润', 'gms')
    line('毛利率（租赁板块）', dash(K_('C', 'gp'), K_('C', 'rev')), dash(K_('G', 'gp'), K_('G', 'rev')), '租赁板块毛利÷租赁板块营业收入',
         '板块利润', 'gmr')
    line('营业利润率', dash(L_('C', 14), L_('C', 1)), dash(L_('D', 14), L_('D', 1)), '营业利润÷营业收入', '利润表', 'opm')
    line('净利率', dash(L_('C', 19), L_('C', 1)), dash(L_('D', 19), L_('D', 1)), '净利润÷营业收入', '利润表', 'npm')
    line('成本费用利润率', dash(L_('C', 17), f'{L_("C", 5)}+{L_("C", 9)}+{L_("C", 10)}+{L_("C", 12)}+{L_("C", 13)}'),
         dash(L_('D', 17), f'{L_("D", 5)}+{L_("D", 9)}+{L_("D", 10)}+{L_("D", 12)}+{L_("D", 13)}'),
         '利润总额÷(营业成本＋税金及附加＋销售费用＋管理费用＋财务费用)', '利润表', 'cpm')
    x += 1
    sec('三、营运能力（期间，不年化）', ['本月', '本年累计'])
    avg = lambda k, side='L': (f"(({bsc(k, 'm0')}+{bsc(k)})/2)", f"(({bsc(k, 'y0')}+{bsc(k)})/2)")
    am, ay = avg('inv')
    line('存货周转率（次）', dash(L_('C', 5), am), dash(L_('D', 5), ay), '营业成本÷平均存货（(期初＋期末)÷2；本月的期初＝月初，本年的＝年初）',
         '利润表、资产负债表', 'it', '0.00;[Red]-0.00')
    line('存货周转天数', f'=IF(ISNUMBER(B{x - 1}),IF(B{x - 1}=0,"—",月天数/B{x - 1}),"—")',
         f'=IF(ISNUMBER(C{x - 1}),IF(C{x - 1}=0,"—",年天数/C{x - 1}),"—")', '期间天数÷存货周转率（期间天数从开账日、月初或年初算到月底）',
         '同上', 'itd', '0.0;[Red]-0.0')
    am, ay = avg('ar')
    line('应收账款周转率（次）', dash(L_('C', 1), am), dash(L_('D', 1), ay), '营业收入÷平均应收账款', '利润表、资产负债表', 'rt',
         '0.00;[Red]-0.00')
    line('应收账款周转天数', f'=IF(ISNUMBER(B{x - 1}),IF(B{x - 1}=0,"—",月天数/B{x - 1}),"—")',
         f'=IF(ISNUMBER(C{x - 1}),IF(C{x - 1}=0,"—",年天数/C{x - 1}),"—")', '期间天数÷应收账款周转率', '同上', 'rtd', '0.0;[Red]-0.0')
    am, ay = avg('ta')
    line('总资产周转率（次）', dash(L_('C', 1), am), dash(L_('D', 1), ay), '营业收入÷平均资产总计', '利润表、资产负债表', 'tat',
         '0.00;[Red]-0.00')
    ROWS['bl'] = out
    widths(ws, {'A': 22, 'B': 12, 'C': 12, 'D': 52, 'E': 20})
    page(ws, True, None, f"'{ws.title}'!$A$1:$E${x}")


# ===================================================================== 首页
def build_home(ws, r, demo):
    ws.sheet_properties.tabColor = 'C00000'
    last = 'H'
    title(ws, f'{CO}周边销售和租赁 · 首页（报表本）', last)
    ws['A2'] = '=报账套名'
    ws['A2'].font = F_TOTAL
    if demo:
        from guideyc import DEMO_LINE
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
    lr, bk = ROWS['lr'], ROWS['bk']
    bsr = lambda k, side='L': '=' + bsc(k)
    kpis = [('营业收入', f"='{LR}'!C{lr[1]}", f"='{LR}'!D{lr[1]}"),
            ('  销售板块收入', f"='{BK}'!B{bk['rev']}", f"='{BK}'!F{bk['rev']}"),
            ('  租赁板块收入', f"='{BK}'!C{bk['rev']}", f"='{BK}'!G{bk['rev']}"),
            ('毛利', f"='{BK}'!E{bk['gp']}", f"='{BK}'!I{bk['gp']}"),
            ('提成', f"='{LR}'!C{lr[11]}", f"='{LR}'!D{lr[11]}"),
            ('净利润', f"='{LR}'!C{lr[19]}", f"='{LR}'!D{lr[19]}")]
    right = [('货币资金', bsr('cash')), ('应收账款', bsr('ar')), ('存货', bsr('inv')), ('应付账款', bsr('ap', 'R')),
             ('租赁押金（欠客户的）', bsr('dep', 'R')), ('资产负债率', f"='{BL}'!B{ROWS['bl']['dr']}")]
    for i in range(6):
        y = x + 1 + i
        plain(ws, y, 'A', kpis[i][0])
        auto(ws, y, 'B', kpis[i][1], MONEY)
        auto(ws, y, 'C', kpis[i][2], MONEY)
        plain(ws, y, 'E', right[i][0])
        auto(ws, y, 'F', right[i][1], PCTZ if i == 5 else MONEY)
    ROWS['home_kpi'] = x + 1
    x += 8
    section(ws, x, '② 要处理的（录入本的红字行没算进报表）')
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
    section(ws, x, '③ 核对（都要是 0 或 ✓）')
    x += 1
    checks = [('资产负债表核对（资产－负债－权益）', f"='{BS}'!B{ROWS['bs_chk']}"),
              ('科目余额表：借方合计－贷方合计（期末）', f"={ROWS['kmb_chk']}"),
              ('凭证列表：本月借贷不平的凭证张数', f"={ROWS['pzl_bad']}"),
              ('现金流量表：期末现金－资金账户余额', f"='{XL}'!B{ROWS['xl']['chk']}"),
              ('板块利润合计－利润表净利润', f"='{BK}'!E{ROWS['bk_chk']}"),
              ('待查（资金台账分不了类的钱，月末余额）', f'=ROUND(INDEX(kmd_b_m1,{K["susp"]}),2)'),
              ('租出去还没还的件数（月末）', '=SUM(zl_out)')]
    for lab, f in checks:
        x += 1
        plain(ws, x, 'A', lab)
        auto(ws, x, 'B', f, MONEY if '件数' not in lab and '张数' not in lab else CNT)
    ROWS['home_checks'] = (x - len(checks) + 1, x)
    cf_bad(ws, f'B{x - len(checks) + 1}:B{x - 1}', f'ABS(N(B{x - len(checks) + 1}))>0.005')
    x += 2
    section(ws, x, '④ 报表目录')
    toc = [(LR, '本月、本年、每个月的利润'), (BK, '销售、租赁、公共分开的利润（公共可以分摊）'), (BS, '月末、年初'),
           (XL, '直接法，本月、本年'), (BL, '负债率、利润率、周转率（口径写在表上）'), (JY, '每个月的趋势、商品、客户、员工排名'),
           (YJ, '每个业务员的业绩、提成，选一个人看每一笔'), (GZH, '每个人这个月的工资、提成、实发、还欠的'),
           (JXC, '每个商品月初、进、出、月末（加权平均）'), (ZLH, '租赁用品数量、出租、未还、赔偿'),
           (WL, '每个往来单位的应收应付、押金、其他往来'), (ZJH, '每个账户月初、收、支、月末'), (FYM, '每个收支类别每个月'),
           (KMB, '每个科目期初、发生额、期末'), (PZL, '这个月的每一张凭证'), (PZ, '选一张凭证看分录'), (SM, '怎么看、口径、怎么扩展')]
    for i, (sh, desc) in enumerate(toc):
        y = x + 1 + i
        jump(ws, y, 'A', sh, f"'{sh}'!A1")
        plain(ws, y, 'B', desc)
        ws.merge_cells(f'B{y}:F{y}')
    widths(ws, {'A': 36, 'B': 15, 'C': 15, 'D': 12, 'E': 22, 'F': 16, 'G': 2, 'H': 2})
    ws.column_dimensions['F'].width = 46
    page(ws, False, None, f"'{ws.title}'!$A$1:$F${x + len(toc)}")
