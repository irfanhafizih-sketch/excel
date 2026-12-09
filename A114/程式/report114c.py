"""Report book, part C: 往来账龄, 资金汇总, 费用明细, 折旧摊销, 股东投入, 使用说明."""
from rbase114 import *
from report114 import top, mon_hdr, lined, table
import guide114

N_LIST = 30 if SMALL else 80
TNAME = lambda i: f'CHOOSE(MAX(1,INDEX(wlg_t,{i})),{",".join(chr(34) + x + chr(34) for x in DW_TYPES)})'


def _aging_cols(sign):
    """columns of an aging block: balance = sign × h at 月末; aN = what the party added in the last N months (先发生的先收、先付)"""
    W = lambda k: lambda i: f'INDEX(wlg_{k},{i})'
    bal = lambda i: f'{sign}*INDEX(wlg_he,{i})'
    mn = lambda i, d: f'MIN({bal(i)},INDEX(wlg_a{d},{i}))'
    return [('A', '单位', W('name'), None, False), ('B', '类型', TNAME, None, False), ('C', '余额', bal, MONEY, True),
            ('D', '本月新欠的', lambda i: mn(i, 1), MONEY, True),
            ('E', '1～3 个月', lambda i: f'{mn(i, 3)}-{mn(i, 1)}', MONEY, True),
            ('F', '3～6 个月', lambda i: f'{mn(i, 6)}-{mn(i, 3)}', MONEY, True),
            ('G', '6～12 个月', lambda i: f'{mn(i, 12)}-{mn(i, 6)}', MONEY, True),
            ('H', '12 个月以上', lambda i: f'{bal(i)}-{mn(i, 12)}', MONEY, True),
            ('I', '账期（天）', W('days'), INT, False),
            ('J', '超过账期的', lambda i: f'MAX(0,{bal(i)}-INDEX(wlg_aterm,{i}))', MONEY, True)]


# ===================================================================== 往来账龄
def build_zl(ws, r):
    last = 'J'
    top(ws, '往来账龄（应收、应付）', last,
        '月末的余额按发生的先后分账龄（先发生的先收、先付）：应收＝平台还没结算的（按订单本每个月的收入）、客户欠的（其他售电）；应付＝欠电费单位（电费账单的用电月份）、'
        '房东（每月计提的租金、分成）、设备商和施工方（资产登记的入账日期）。账期在往来单位填（空＝基础资料的默认账期），超过账期的按月算。下面是押金、备用金、借支、'
        '借款、股东和员工的其他往来余额。', note_h=58)
    widths(ws, {'A': 30, 'B': 10, 'C': 15, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 11, 'J': 14})
    section(ws, 3, '① 应收账款（平台、客户欠我们的）', 'A')
    f1, e1 = table(ws, 4, _aging_cols('1'), N_LIST, 'wlg_arc', 'L')
    x = e1 + 2
    section(ws, x, '② 应付账款（我们欠的：电费、场地费、设备款、工程款）', 'A')
    f2, e2 = table(ws, x + 1, _aging_cols('-1'), N_LIST, 'wlg_apc', 'M')
    y = e2 + 2
    section(ws, y, '③ 其他往来、借款（正＝对方欠我们，负＝我们欠对方；借款正＝我们借的）', 'A')
    W = lambda k: lambda i: f'INDEX(wlg_{k},{i})'
    cols = [('A', '单位', W('name'), None, False), ('B', '类型', TNAME, None, False),
            ('C', '其他往来\n（押金、备用金、借支）', W('oe'), MONEY, True), ('D', '借款余额', W('le'), MONEY, True),
            ('E', '货款余额\n（股东、员工、其他）', lambda i: f'IF(INDEX(wlg_t,{i})>=8,INDEX(wlg_he,{i}),0)', MONEY, True)]
    f3, e3 = table(ws, y + 1, cols, N_LIST, 'wlg_oc', 'N')
    ws.row_dimensions[y + 1].height = 48                   # 表头三行字
    ROWS.update(zl_ar=f1, zl_ap=f2, zl_o=f3)
    ws.freeze_panes = 'C5'
    landscape(ws)
    ws.print_area = f'A1:{last}{e3}'


# ===================================================================== 资金汇总
def build_zjh(ws, r):
    last = 'I'
    top(ws, '资金汇总（每个账户）', last, '每个资金账户：年初、月初、本月收入、本月支出、月末，本年收入、支出（内部转账两边都算：工商银行调拨到赣州银行＝工行支出、赣州银行收入）。',
        note_h=30)
    widths(ws, {'A': 22, 'B': 10, 'C': 15, 'D': 15, 'E': 15, 'F': 15, 'G': 15, 'H': 15, 'I': 15})
    A = lambda k: lambda i: f'INDEX(zhd_{k},{i})'
    cols = [('A', '账户', A('name'), None, False), ('B', '类型', A('tname'), None, False), ('C', '年初', A('bs'), MONEY, True),
            ('D', '月初', A('bb'), MONEY, True), ('E', '本月收入', A('inm'), MONEY, True), ('F', '本月支出', A('outm'), MONEY, True),
            ('G', '月末', A('be'), MONEY, True), ('H', '本年收入', A('iny'), MONEY, True), ('I', '本年支出', A('outy'), MONEY, True)]
    f1, e1 = table(ws, 4, cols, N_ACC, 'zhd_kk', 'K')
    ROWS['zjh_first'] = f1
    landscape(ws)
    ws.print_area = f'A1:{last}{e1}'


# ===================================================================== 费用明细
def build_fym(ws, r):
    last = 'P'
    top(ws, '费用明细（每个收支类别每个月，按归属月份）', last,
        '上面是电费、场地费、折旧摊销这些自动算的，下面是资金台帐每个费用、收入类别（按归属月份）。费用正数＝花的钱，退回的是负数；收入正数＝收到的；利息收入是负的财务费用。',
        note_h=44)
    widths(ws, {'A': 30, 'B': 16, 'C': 14, 'D': 15})
    for i in range(12):
        ws.column_dimensions[CL(5 + i)].width = 12
    heads(ws, 4, 'A', ['项目', '利润表项目', '本月', '本年'], height=30)
    mon_hdr(ws, 4, 5)
    auto_rows = [('电费（电费账单）', '营业成本', 'ce'), ('场地租金（计提）', '营业成本', 'rent'), ('场地分成（计提）', '营业成本', 'shr'),
                 ('折旧摊销（计入营业成本）', '营业成本', 'd1'), ('折旧摊销（计入管理费用）', '管理费用', 'd2'),
                 ('折旧摊销（计入销售费用）', '销售费用', 'd3'), ('资产处置收益（损失为负）', '资产处置收益', 'gain')]
    for i, (lab, gname, k) in enumerate(auto_rows):
        rr = 5 + i
        plain(ws, rr, 'A', lab)
        plain(ws, rr, 'B', gname)
        auto(ws, rr, 'C', '=' + at_now(f'ydd_{k}'), MONEY)
        auto(ws, rr, 'D', '=' + year_sum(f'ydd_{k}'), MONEY)
        for j in range(12):
            auto(ws, rr, CL(5 + j), '=' + at_m(f'ydd_{k}', j + 1), MONEY)
    x = 5 + len(auto_rows) + 1
    section(ws, x, '资金台帐的费用、收入（按类别）', 'A')
    L_ = lambda k: lambda i: f'INDEX(lbd_{k},{i})'
    cols = [('A', '收支类别', L_('name'), None, False), ('B', '利润表项目', L_('gname'), None, False),
            ('C', '本月', L_('cm'), MONEY, False), ('D', '本年', L_('cy'), MONEY, False)]
    cols += [(CL(5 + j), f'{j + 1}月', L_(f'm{j + 1}'), MONEY, False) for j in range(12)]
    first = x + 2
    for col_, h, fn, fmt, sm in cols:
        head(ws, x + 1, col_, h)
    n = 30 if SMALL else N_CAT
    listing(ws, first, n, 'lbd_kk', 'S', [(col_, fn, fmt) for col_, h, fn, fmt, sm in cols])
    lined(ws, f'A{first}:{last}{first + n - 1}', f'$S{first}>0')
    ROWS['fym_first'] = first
    ws.freeze_panes = 'C5'
    landscape(ws)
    ws.print_area = f'A1:{last}{first + n - 1}'


# ===================================================================== 折旧摊销
def build_zjm(ws, r):
    last = 'M'
    top(ws, '折旧摊销（固定资产、无形资产、长期待摊费用、待摊费用）', last,
        '资产登记的每一项：本月、本年折旧（摊销），月末的累计和净值。固定资产入账次月起提，无形资产、长期待摊、待摊开始月份起摊，提满为止（最后一个月补尾差）；'
        '只算到最后记账的那个月。', note_h=30)
    widths(ws, {'A': 10, 'B': 40, 'C': 17, 'D': 24, 'E': 15, 'F': 7, 'G': 12, 'H': 13, 'I': 14, 'J': 15, 'K': 15, 'L': 9, 'M': 10})
    Z = lambda k: lambda i: f'INDEX(zcd_{k},{i})'
    cols = [('A', '编码', Z('no'), None, False), ('B', '资产名称', Z('name'), None, False), ('C', '类别', Z('kind'), None, False),
            ('D', '站点', lambda i: f'IF(INDEX(zcd_st,{i})=0,"公共",INDEX(zdd_name,INDEX(zcd_st,{i})))', None, False),
            ('E', '原值／金额', Z('cost'), MONEY, True), ('F', '月数', Z('n'), INT, False), ('G', '每月', Z('mdep'), MONEY, False),
            ('H', '本月', Z('depm'), MONEY, True), ('I', '本年', Z('depy'), MONEY, True), ('J', '月末累计', Z('acce'), MONEY, True),
            ('K', '月末净值', lambda i: f'IF(INDEX(zcd_ine,{i})=1,INDEX(zcd_cost,{i})-INDEX(zcd_acce,{i}),0)', MONEY, True),
            ('L', '状态', Z('state'), None, False),
            ('M', '计入', lambda i: f'CHOOSE(MAX(1,INDEX(zcd_pl,{i})),{",".join(chr(34) + x + chr(34) for x in ZC_PL)})', None, False)]
    f1, e1 = table(ws, 4, cols, 40 if SMALL else 150, 'zcd_kk', 'O')
    ROWS['zjm_first'] = f1
    ws.freeze_panes = f'C{f1}'
    landscape(ws)
    ws.print_area = f'A1:{last}{e1}'


# ===================================================================== 股东投入
def build_gd(ws, r):
    last = 'J'
    top(ws, '股东投入（实收资本、股东借款）', last,
        '往来单位类型是「股东」的：实收资本＝资金台帐「股东投资款」，股东借款＝「股东借款」借入减归还。合计投入＝实收资本＋借款余额；按持股比例应投＝全部股东的合计投入'
        '×持股比例，差额正数＝多投了（往来单位没填持股比例的不算）。', note_h=44)
    widths(ws, {'A': 30, 'B': 10, 'C': 15, 'D': 15, 'E': 15, 'F': 11, 'G': 15, 'H': 15, 'I': 15, 'J': 15})
    W = lambda k: lambda i: f'INDEX(wlg_{k},{i})'
    tot = lambda i: f'(INDEX(wlg_ce,{i})+INDEX(wlg_le,{i}))'
    allt = 'SUMPRODUCT((wlg_fs=1)*(wlg_ce+wlg_le))'
    cols = [('A', '股东', W('name'), None, False), ('B', '持股比例', W('share'), RATE, True),
            ('C', '实收资本\n（月末）', W('ce'), MONEY, True), ('D', '股东借款余额\n（月末）', W('le'), MONEY, True),
            ('E', '合计投入', tot, MONEY, True), ('F', '投入占比', lambda i: div(tot(i), allt), RATE, True),
            ('G', '按持股比例应投', lambda i: f'IF(INDEX(wlg_share,{i})=0,"",{allt}*INDEX(wlg_share,{i}))', MONEY, True),
            ('H', '差额（正＝多投）', lambda i: f'IF(INDEX(wlg_share,{i})=0,"",{tot(i)}-{allt}*INDEX(wlg_share,{i}))', MONEY, True),
            ('I', '本年新投入\n（实收资本）', lambda i: f'INDEX(wlg_ce,{i})-INDEX(wlg_cs,{i})', MONEY, True),
            ('J', '本年借款增减', lambda i: f'INDEX(wlg_le,{i})-INDEX(wlg_ls,{i})', MONEY, True)]
    f1, e1 = table(ws, 4, cols, 10 if SMALL else 20, 'wlg_sc', 'L')
    ROWS['gd_first'] = f1
    landscape(ws)
    ws.print_area = f'A1:{last}{e1}'


# ===================================================================== 使用说明
def build_sm(ws, r):
    title(ws, '=公司名&" · 使用说明（报表本）"', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide114.REPORT_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
