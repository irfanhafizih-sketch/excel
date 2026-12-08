"""Report book, part C: 往来账龄, 资金预测, 股东投入, 合同汇总, 费用明细, 资金汇总, 折旧摊销, 使用说明."""
from rbase115 import *
from report115 import top, mon_hdr, lined, table
import guide115

N_LIST = 30 if SMALL else 80
TNAME = lambda i: f'CHOOSE(MAX(1,INDEX(wlg_t,{i})),{",".join(chr(34) + x + chr(34) for x in DW_TYPES)})'


def _aging_cols(sign):
    """columns of an aging block: balance = sign × h at 月末; S(d) = what the party added in the last d days"""
    W = lambda k: lambda i: f'INDEX(wlg_{k},{i})'
    bal = lambda i: f'{sign}*INDEX(wlg_he,{i})'
    mn = lambda i, d: f'MIN({bal(i)},INDEX(wlg_a{d},{i}))'
    return [('A', '单位', W('name'), None, False), ('B', '类型', TNAME, None, False), ('C', '余额', bal, MONEY, True),
            ('D', '30 天以内', lambda i: mn(i, 30), MONEY, True),
            ('E', '31～90 天', lambda i: f'{mn(i, 90)}-{mn(i, 30)}', MONEY, True),
            ('F', '91～180 天', lambda i: f'{mn(i, 180)}-{mn(i, 90)}', MONEY, True),
            ('G', '181～365 天', lambda i: f'{mn(i, 365)}-{mn(i, 180)}', MONEY, True),
            ('H', '365 天以上', lambda i: f'{bal(i)}-{mn(i, 365)}', MONEY, True),
            ('I', '账期（天）', W('days'), INT, False),
            ('J', '超过账期的', lambda i: f'MAX(0,{bal(i)}-INDEX(wlg_aterm,{i}))', MONEY, True)]


# ===================================================================== 往来账龄
def build_zl(ws, r):
    last = 'J'
    top(ws, '往来账龄（应收、应付）', last,
        '月末的余额按发生的先后分账龄（先发生的先收、先付）：应收＝客户欠我们的（平台订单按月底、售电登记按截止日期；微信小程序是财付通还没转到公户的钱）；'
        '应付＝我们欠供应商的，按电费账单（账单周期止）和资产登记（入账日期）。授信客户都是预存的，一般没有应收。下面是押金、代垫、借款、股东和员工的其他往来余额。', note_h=58)
    widths(ws, {'A': 30, 'B': 10, 'C': 15, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 11, 'J': 14})
    section(ws, 3, '① 应收账款（客户欠我们的）', 'A')
    f1, e1 = table(ws, 4, _aging_cols('1'), N_LIST, 'wlg_arc', 'L')
    x = e1 + 2
    section(ws, x, '② 应付账款（我们欠供应商的：设备款、工程款、电费）', 'A')
    f2, e2 = table(ws, x + 1, _aging_cols('-1'), N_LIST, 'wlg_apc', 'M')
    y = e2 + 2
    section(ws, y, '③ 其他往来、借款（正＝对方欠我们，负＝我们欠对方；借款正＝我们借的）', 'A')
    W = lambda k: lambda i: f'INDEX(wlg_{k},{i})'
    cols = [('A', '单位', W('name'), None, False), ('B', '类型', TNAME, None, False),
            ('C', '其他往来\n（押金、代垫）', W('oe'), MONEY, True), ('D', '借款余额', W('le'), MONEY, True),
            ('E', '货款余额\n（股东、员工、其他）', lambda i: f'IF(INDEX(wlg_t,{i})>=8,INDEX(wlg_he,{i}),0)', MONEY, True)]
    f3, e3 = table(ws, y + 1, cols, N_LIST, 'wlg_oc', 'N')
    ROWS.update(zl_ar=f1, zl_ap=f2, zl_o=f3)
    ws.freeze_panes = 'C5'
    landscape(ws)
    ws.print_area = f'A1:{last}{e3}'


# ===================================================================== 资金预测
def build_yc(ws, r):
    last = 'H'
    top(ws, '资金预测（以后 6 个月）', last,
        '从选的月份的月末资金往后推 6 个月。淡绿格是默认（按选的月份的售电量、售价、购电成本和最近 3 个月的费用），可以直接改填；设备款、工程款、股东投入、'
        '借款、其他收支是黄格（手填，参考下面的应付余额）。售电收款按卖多少收多少（车队预存）算，购电付款＝售电量÷(1－电损率)×每度购电价（含税）。', note_h=72)
    widths(ws, {'A': 38, 'B': 15, 'C': 15, 'D': 15, 'E': 15, 'F': 15, 'G': 15, 'H': 30})
    heads(ws, 4, 'A', ['项目'] + [None] * 6 + ['说明'], height=30)
    for i in range(6):
        auto(ws, 4, CL(2 + i), f'=TEXT(EDATE(月初,{i + 1}),"yyyy年m月")', None)
        ws.cell(4, 2 + i).font = F_HEAD
        ws.cell(4, 2 + i).fill = FILL_HEAD
    M = lambda k: at_now(f'ydd_{k}')
    avg3 = lambda k: (f'IF(末序<1,0,(INDEX({k},末序)+IF(末序>=2,INDEX({k},末序-1),0)+IF(末序>=3,INDEX({k},末序-2),0))'
                      f'/MIN(3,末序))')
    zb = lambda k: f"'{ZCB}'!$B${ROWS['zc_' + k]}"
    from ebase115 import FILL_CALC
    rows = [('kwh', '预计售电量（度）', 'calc', f'={M("kout")}', KWH, '默认＝选的月份'),
            ('price', '预计售价（含税，元/度）', 'calc', f'={div(M("order"), M("kout"))}', UPRICE, '默认＝售电收入÷售电量（平台订单＋售电登记）'),
            ('rcv', '售电收款', 'f', None, MONEY, '＝售电量×售价'),
            ('loss', '电损率', 'calc', f'={div(M("kbuy") + "-" + M("kout"), M("kbuy"))}', RATE, '默认＝选的月份'),
            ('bprice', '每度购电价（含税）', 'calc', f'={div(M("bill"), M("kbuy"))}', UPRICE, '默认＝账单合计÷本期电量'),
            ('buy', '购电付款', 'f', None, MONEY, '＝售电量÷(1－电损率)×每度购电价'),
            ('fixed', '日常费用付款（工资、办公、运维…）', 'calc', f'={avg3("ydd_zexp")}', MONEY, '默认＝最近 3 个月资金台帐费用的平均'),
            ('rent', '租金、暖气等大额', 'in', None, MONEY, '一次付一年的租金、暖气费'),
            ('eqp', '设备款、工程款付款', 'in', None, MONEY, '月末应付见下面'),
            ('cap', '股东投入、借款（＋）、还借款（－）', 'in', None, MONEY, ''),
            ('oth', '其他收支（收＋、支－）', 'in', None, MONEY, ''),
            ('net', '本月净流入', 'f', None, MONEY, ''),
            ('beg', '月初资金', 'f', None, MONEY, ''),
            ('end', '月末资金', 'f', None, MONEY, '负数＝资金缺口')]
    rowof = {k: 5 + i for i, (k, *_) in enumerate(rows)}
    for k, lab, kind, f, fmt, txt in rows:
        rr = rowof[k]
        (total if k in ('net', 'end') else plain)(ws, rr, 'A', lab)
        plain(ws, rr, 'H', txt)
        for i in range(6):
            col_ = CL(2 + i)
            prev = CL(1 + i)
            if kind == 'calc':
                cell = auto(ws, rr, col_, f if i == 0 else f'={prev}{rr}', fmt)
                cell.fill = FILL_CALC
                cell.font = F_INPUT
            elif kind == 'in':
                inp(ws, rr, col_, None, fmt)
            else:
                g = {'rcv': f'=ROUND(N({col_}{rowof["kwh"]})*N({col_}{rowof["price"]}),2)',
                     'buy': f'=IF(N({col_}{rowof["loss"]})>=1,0,ROUND(N({col_}{rowof["kwh"]})/(1-N({col_}{rowof["loss"]}))*N({col_}{rowof["bprice"]}),2))',
                     'net': (f'={col_}{rowof["rcv"]}-{col_}{rowof["buy"]}-N({col_}{rowof["fixed"]})-N({col_}{rowof["rent"]})'
                             f'-N({col_}{rowof["eqp"]})+N({col_}{rowof["cap"]})+N({col_}{rowof["oth"]})'),
                     'beg': f'={zb("cash")}' if i == 0 else f'={prev}{rowof["end"]}',
                     'end': f'={col_}{rowof["beg"]}+{col_}{rowof["net"]}'}[k]
                (total if k in ('net', 'end') else auto)(ws, rr, col_, g, fmt)
    cf_bad(ws, f'B{rowof["end"]}:G{rowof["end"]}', f'B{rowof["end"]}<0')
    ROWS['yc_rows'] = rowof
    x = rowof['end'] + 2
    section(ws, x, '参考：选的月份月末', 'A')
    ref = [('货币资金', zb('cash')), ('车队预存（预收账款）', zb('adv')), ('应付账款（设备款、工程款、电费）', zb('ap')),
           ('预付账款（预付电费等）', zb('pre')), ('借款（短期＋股东＋长期）', f"{zb('loan_s')}+{zb('loan_h')}+{zb('loan_l')}"),
           ('应付利息', zb('int'))]
    for i, (lab, f) in enumerate(ref):
        plain(ws, x + 1 + i, 'A', lab)
        auto(ws, x + 1 + i, 'B', '=' + f, MONEY)
    landscape(ws)
    ws.print_area = f'A1:{last}{x + len(ref)}'


# ===================================================================== 股东投入
def build_gd(ws, r):
    last = 'J'
    top(ws, '股东投入（实收资本、股东借款）', last,
        '往来单位类型是「股东」的：实收资本＝资金台帐「股东投资款」，股东借款＝「股东借款」借入减归还（承兑汇票借给公司的也算）。合计投入＝实收资本＋借款余额；'
        '按持股比例应投＝全部股东的合计投入×持股比例，差额正数＝多投了。', note_h=58)
    widths(ws, {'A': 30, 'B': 10, 'C': 15, 'D': 15, 'E': 15, 'F': 11, 'G': 15, 'H': 15, 'I': 15, 'J': 15})
    W = lambda k: lambda i: f'INDEX(wlg_{k},{i})'
    tot = lambda i: f'(INDEX(wlg_ce,{i})+INDEX(wlg_le,{i}))'
    allt = 'SUMPRODUCT((wlg_fs=1)*(wlg_ce+wlg_le))'
    cols = [('A', '股东', W('name'), None, False), ('B', '持股比例', W('share'), RATE, True),
            ('C', '实收资本\n（月末）', W('ce'), MONEY, True), ('D', '股东借款余额\n（月末）', W('le'), MONEY, True),
            ('E', '合计投入', tot, MONEY, True), ('F', '投入占比', lambda i: div(tot(i), allt), RATE, True),
            ('G', '按持股比例应投', lambda i: f'{allt}*INDEX(wlg_share,{i})', MONEY, True),
            ('H', '差额（正＝多投）', lambda i: f'{tot(i)}-{allt}*INDEX(wlg_share,{i})', MONEY, True),
            ('I', '本年新投入\n（实收资本）', lambda i: f'INDEX(wlg_ce,{i})-INDEX(wlg_cs,{i})', MONEY, True),
            ('J', '本年借款增减', lambda i: f'INDEX(wlg_le,{i})-INDEX(wlg_ls,{i})', MONEY, True)]
    f1, e1 = table(ws, 4, cols, 10 if SMALL else 20, 'wlg_sc', 'L')
    ROWS['gd_first'] = f1
    landscape(ws)
    ws.print_area = f'A1:{last}{e1}'


# ===================================================================== 合同汇总
def build_htr(ws, r):
    last = 'M'
    top(ws, '合同汇总（采购合同已付、销售合同已收）', last,
        '合同台账的每一份合同：已付（采购）、已收（销售）按资金台帐算（到选的月份月末）：填了合同编码的算那份合同；没填的，这家单位只有一份同类合同就算它'
        '（采购合同算付款、费用、购置资产的行，销售合同算收款、收入的行）。'
        '未开票＝已付（已收）－开票金额；未付（未收）＝合同金额－已付（已收）。', note_h=58)
    widths(ws, {'A': 16, 'B': 13, 'C': 40, 'D': 8, 'E': 15, 'F': 34, 'G': 15, 'H': 14, 'I': 14, 'J': 15, 'K': 10, 'L': 20, 'M': 26})
    pi = lambda i: f'INDEX({r.ht("p_i")},{i})'
    sgn = lambda i: f'IF(INDEX({r.ht("type_i")},{i})=1,-1,1)'
    mm = f'{r.zj("mi")},">0",{r.zj("mi")},"<="&末序'
    by_party = lambda i, e: f'SUMIFS({r.zj("net")},{r.zj("p_i")},{pi(i)},{r.zj("htk")},0,{r.zj("eff")},{e},{mm})'
    buy = lambda i: '+'.join(by_party(i, CT[t]) for t in ('付款', '费用', '购置资产'))
    sell = lambda i: '+'.join(by_party(i, CT[t]) for t in ('收款', '收入'))
    paid = lambda i: (f'{sgn(i)}*(SUMIFS({r.zj("net")},{r.zj("htk")},{i},{mm})'
                      f'+IF(AND(INDEX({r.ht("one")},{i})=1,{pi(i)}>0),IF(INDEX({r.ht("type_i")},{i})=1,{buy(i)},{sell(i)}),0))')
    row = lambda i: i.lstrip('$').lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ')
    cols = [('A', '合同编码', lambda i: f'INDEX({r.ht("no")},{i})&""', None, False),
            ('B', '签订日期', lambda i: f'IF(ISNUMBER(INDEX({r.ht("date")},{i})),INDEX({r.ht("date")},{i}),"")', DATE, False),
            ('C', '合同名称', lambda i: f'INDEX({r.ht("name")},{i})&""', None, False),
            ('D', '类型', lambda i: f'INDEX({r.ht("type")},{i})&""', None, False),
            ('E', '合同金额', lambda i: f'N(INDEX({r.ht("amt")},{i}))', MONEY, True),
            ('F', '对方单位', lambda i: f'INDEX({r.ht("party")},{i})&""', None, False),
            ('G', '已付／已收', paid, MONEY, True),
            ('H', '开票金额', lambda i: f'N(INDEX({r.ht("invoiced")},{i}))', MONEY, True),
            ('I', '未开票', lambda i: f'G{row(i)}-H{row(i)}', MONEY, True),
            ('J', '未付／未收', lambda i: f'IF(E{row(i)}=0,"",E{row(i)}-G{row(i)})', MONEY, True),
            ('K', '履行情况', lambda i: f'INDEX({r.ht("state")},{i})&""', None, False),
            ('L', '合同期限', lambda i: f'INDEX({r.ht("term")},{i})&""', None, False),
            ('M', '备注', lambda i: f'INDEX({r.ht("note")},{i})&""', None, False)]
    f1, e1 = table(ws, 4, cols, 40 if SMALL else 150, r.ht('cnt'), 'O')
    ROWS['htr_first'] = f1
    ws.freeze_panes = f'D{f1}'
    landscape(ws)
    ws.print_area = f'A1:{last}{e1}'


# ===================================================================== 费用明细
def build_fym(ws, r):
    last = 'Q'
    top(ws, '费用明细（每个收支类别每个月，按归属月份）', last,
        '上面是购电、折旧摊销、计提利息这些自动算的，下面是资金台帐和手工凭证每个费用、收入类别（按归属月份）。费用正数＝花的钱，退回的是负数；收入正数＝收到的；'
        '利息收入是负的财务费用。', note_h=44)
    widths(ws, {'A': 30, 'B': 16, 'C': 14, 'D': 15})
    for i in range(12):
        ws.column_dimensions[CL(5 + i)].width = 12
    heads(ws, 4, 'A', ['项目', '利润表项目', '本月', '本年'], height=30)
    mon_hdr(ws, 4, 5)
    auto_rows = [('购电—电度电费（含税）', '营业成本', 'ce'), ('购电—基本电费（含税）', '营业成本', 'cb'),
                 ('折旧（计入营业成本）', '营业成本', 'd11'), ('折旧（计入管理费用）', '管理费用', 'd12'), ('折旧（计入销售费用）', '销售费用', 'd13'),
                 ('长期待摊摊销（营业成本）', '营业成本', 'd21'), ('长期待摊摊销（管理费用）', '管理费用', 'd22'), ('长期待摊摊销（销售费用）', '销售费用', 'd23'),
                 ('待摊摊销（营业成本）', '营业成本', 'd31'), ('待摊摊销（管理费用）', '管理费用', 'd32'), ('待摊摊销（销售费用）', '销售费用', 'd33'),
                 ('资产处置收益（损失为负）', '资产处置收益', 'gain'), ('借款利息（按月计提）', '财务费用', 'intx')]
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


# ===================================================================== 资金汇总
def build_zjh(ws, r):
    last = 'I'
    top(ws, '资金汇总（每个账户）', last, '每个资金账户：月初、本月收入、本月支出、月末，本年收入、支出（内部转账两边都算：取现＝公户支出、备用金收入）。', note_h=30)
    widths(ws, {'A': 22, 'B': 10, 'C': 15, 'D': 15, 'E': 15, 'F': 15, 'G': 15, 'H': 15, 'I': 15})
    A = lambda k: lambda i: f'INDEX(zhd_{k},{i})'
    cols = [('A', '账户', A('name'), None, False), ('B', '类型', A('tname'), None, False), ('C', '年初', A('bs'), MONEY, True),
            ('D', '月初', A('bb'), MONEY, True), ('E', '本月收入', A('inm'), MONEY, True), ('F', '本月支出', A('outm'), MONEY, True),
            ('G', '月末', A('be'), MONEY, True), ('H', '本年收入', A('iny'), MONEY, True), ('I', '本年支出', A('outy'), MONEY, True)]
    f1, e1 = table(ws, 4, cols, N_ACC, 'zhd_kk', 'K')
    ROWS['zjh_first'] = f1
    landscape(ws)
    ws.print_area = f'A1:{last}{e1}'


# ===================================================================== 折旧摊销
def build_zjm(ws, r):
    last = 'L'
    top(ws, '折旧摊销（固定资产、长期待摊费用、待摊费用）', last,
        '资产登记的每一项：本月、本年折旧（摊销），月末的累计和净值。固定资产入账次月起提，长期待摊、待摊开始月份起摊，提满为止（最后一个月补尾差）。', note_h=30)
    widths(ws, {'A': 10, 'B': 42, 'C': 12, 'D': 15, 'E': 8, 'F': 13, 'G': 13, 'H': 14, 'I': 15, 'J': 15, 'K': 10, 'L': 10})
    Z = lambda k: lambda i: f'INDEX(zcd_{k},{i})'
    cols = [('A', '编码', Z('no'), None, False), ('B', '资产名称', Z('name'), None, False), ('C', '类别', Z('kind'), None, False),
            ('D', '原值／金额', Z('cost'), MONEY, True), ('E', '月数', Z('n'), INT, False), ('F', '每月', Z('mdep'), MONEY, False),
            ('G', '本月', Z('depm'), MONEY, True), ('H', '本年', Z('depy'), MONEY, True), ('I', '月末累计', Z('acce'), MONEY, True),
            ('J', '月末净值', lambda i: f'IF(INDEX(zcd_ine,{i})=1,INDEX(zcd_cost,{i})-INDEX(zcd_acce,{i}),0)', MONEY, True),
            ('K', '状态', Z('state'), None, False),
            ('L', '计入', lambda i: f'CHOOSE(MAX(1,INDEX(zcd_pl,{i})),{",".join(chr(34) + x + chr(34) for x in ZC_PL)})', None, False)]
    f1, e1 = table(ws, 4, cols, 40 if SMALL else 150, 'zcd_kk', 'N')
    ROWS['zjm_first'] = f1
    ws.freeze_panes = f'C{f1}'
    landscape(ws)
    ws.print_area = f'A1:{last}{e1}'


# ===================================================================== 使用说明
def build_sm(ws, r):
    title(ws, '=公司名&" · 使用说明（报表本）"', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide115.REPORT_GUIDE:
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
