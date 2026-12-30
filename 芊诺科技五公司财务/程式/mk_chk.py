"""芊诺科技-待确认和对数.xlsx：要老板确认的事＋来源资料跟账上逐项对。python3 -I mk_chk.py n夹 录入本 报表本 输出"""
import sys, json, collections as C, openpyxl, warnings; warnings.filterwarnings('ignore')
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
sys.path.insert(0, __file__.rsplit('/', 1)[0]); import check
N, F1, F2, OUT = sys.argv[1:5]; J = lambda f: json.load(open(f'{N}/{f}.json')); E, D, BK, SA, WG, INV = (J(x) for x in ('entry', 'data', 'bank', 'sales', 'wage', 'inv'))
rp = check.from_file(F2); ew = check.Book(F1); FN = {'芊诺': '芊诺科技', '千依': '千依文化', '千依文化': '千依文化', '知依': '知依科技', '芊壹': '芊壹科技', '之壹': '之壹科技'}; CO = D['co']; full = lambda c: FN.get(c, c)
F = 'Microsoft YaHei'; side = Side(style='thin', color='FFBFBFBF'); BD = Border(left=side, right=side, top=side, bottom=side); NF = '#,##0.00;[Red]-#,##0.00;"-"'
fill = lambda c: PatternFill('solid', fgColor=c); HD, YE, OK_, NO = fill('FF2E75B6'), fill('FFFFF7E0'), fill('FFE2EFDA'), fill('FFFCE4D6')
wb = openpyxl.Workbook(); wb.remove(wb.active)


def sheet(name, title, note, W):
    ws = wb.create_sheet(name); ws.sheet_view.showGridLines = False
    for i, w in enumerate(W, 1): ws.column_dimensions[L(i)].width = w
    ws['A1'] = title; ws['A1'].font = Font(name=F, sz=14, b=True, color='FFFFFFFF'); ws['A2'] = note; ws['A2'].font = Font(name=F, sz=10, color='FF7F6000'); ws['A2'].alignment = Alignment(wrap_text=True, vertical='center'); ws.merge_cells(start_row=2, end_row=2, start_column=1, end_column=len(W))
    for i in range(1, len(W) + 1): ws.cell(1, i).fill = fill('FF1F4E78')
    ws.row_dimensions[1].height = 26; ws.row_dimensions[2].height = 36; ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True); return ws
def head(ws, r, H):
    for c, h in enumerate(H, 1):
        x = ws.cell(r, c, h); x.font = Font(name=F, sz=10, b=True, color='FFFFFFFF'); x.fill = HD; x.border = BD; x.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[r].height = 30
def row(ws, r, V, bold=False, fl=None):
    for c, v in enumerate(V, 1):
        x = ws.cell(r, c, v); x.font = Font(name=F, sz=10, b=bold); x.border = BD; x.alignment = Alignment(vertical='center', wrap_text=isinstance(v, str) and not v.startswith('='))
        if isinstance(v, (int, float)) or isinstance(v, str) and v.startswith('=') : x.number_format = NF if not (c == 1) else '0'
        if fl: x.fill = fl

m = check.Model(F1, 2026, 12); bk = m.b
SM = lambda L_: round(sum(L_), 2)
# ── ② 对数
ws = sheet('②对数', '② 你给的资料 和 账上 逐项对', '左边是直接从你给的原始表加出来的，右边是录入本里的。差额 0＝全部搬进来了；不是 0 的，原因写在最后一栏。', [24, 26, 17, 17, 14, 62]); r = 4
def block(t, H, rows):
    global r
    ws.cell(r, 1, t).font = Font(name=F, sz=11, b=True, color='FF1F4E78'); head(ws, r + 1, H); r += 2
    for x in rows: row(ws, r, [x[0], x[1], x[2], x[3], f'=ROUND(D{r}-C{r},2)', x[4]]); ws.cell(r, 5).fill = OK_ if abs(round(x[3] - x[2], 2)) < .005 else NO; r += 1
    r += 1
H = ['公司、账户', '项目', '你给的资料', '账上（录入本）', '差额', '说明']
fy = [(x[8], check.num(x[9]), check.num(x[10]), x[12], x[3]) for x in bk.g('资金台账', 14) if x[0]]; A = {c: a for a, c in bk.acc.items() if c}; R = []
for c in CO:
    s = [x for x in BK if full(x['co']) == c]; a = A[c]; bk_ = -SM(min(0, x['out'] or 0) for x in s); i = SM([x['inn'] or 0 for x in s] + [bk_]); o = SM([x['out'] or 0 for x in s] + [bk_])
    bi = SM([v[1] for v in fy if v[0] == a] + [v[2] for v in fy if v[3] == a]); bo = SM([v[2] for v in fy if v[0] == a]); R += [(a, '全年收入合计（1～11 月流水）', i, bi, '含公司之间、跟李三元的互转' + (f'；付出去又退回来的 {bk_:,.2f}，流水里是负数支出，这里两边都当收入算' if bk_ else '')), (a, '全年支出合计', o, bo, '')]
    last = s[-1]['bal']; op = D['PRE'].get(c) if isinstance(D['PRE'], dict) else None
    b0 = next((check.num(x[4]) for x in ew.wb['基础资料'].iter_rows(min_row=5, max_row=24, min_col=4, max_col=8, values_only=True) if x[0] == a), 0)
    R.append((a, '11 月 30 日银行余额', round(last, 2), round(bi - bo + b0, 2), f'账上余额 {bi - bo:,.2f}＋建账前就有的 {b0:,.2f}（你说没有期初，所以没进账，只写在【基础资料】）'))
block('一、银行流水', H, R)
R = []; xs = [('销售单', x) for x in bk.g('销售单', 11)] + [('租赁单', x) for x in bk.g('租赁单', 17)]
amt = lambda x: check.num(x[9]) if not check.F(x[9]) and x[9] is not None else check.r2(check.num(x[7]) * check.num(x[8]))
can = [x for x in SA if '取消' in str(x['note'] if 'note' in x else '') + str(x['amt_raw']) + str(x.get('paytxt'))]
for c in CO + [None]:
    s = SM(x['amt_raw'] if isinstance(x['amt_raw'], (int, float)) else 0 for x in SA if (full(x['co']) if x['co'] else None) == c or (c is None and x['co'] and full(x['co']) not in CO)); b = SM(amt(x) for _, x in xs if x[0] and (check.t(x[2]) == c or c is None and check.t(x[2]) not in CO))
    R.append((c or '没分公司（紫色字）', '销售表金额合计', s, b, '差的是取消的订单，原金额写在备注里，没算收入' if abs(s - b) > .005 else '' if c else '李昊香港定制，紫色字体不在你说的五种颜色里，先放「共用」'))
block('二、销售表（按字体颜色分公司）', H, R)
R = []; gz = [x for x in bk.g('工资表', 15) if x[0]]
for c in CO:
    s = [x for x in WG if full(x['co']) == c]; b = [x for x in gz if check.t(x[2]) == c]
    if s or b: R += [(c, '实发工资', SM((x['net'] or 0) for x in s), SM(sum(check.num(x[k]) for k in (4, 5, 6, 7)) - sum(check.num(x[k]) for k in (8, 10, 11)) for x in b), '')]
block('三、工资表', H, R)
R = []
for c in CO:
    for io, nm in (('进', '收到的发票'), ('出', '开出的发票')):
        s = SM(x['v'][11] or 0 for x in INV if full(x['co']) == c and x['io'] == io); k = '收' if io == '进' else '开'; R.append((c, nm + '价税合计', s, SM(v for (o, q, cc), v in m.IV.items() if o == k and cc == c), '有几张放错文件夹：放在之壹那份里、购买方写的是千依或知依，账上按购买方算，三家加起来一样' if abs(s - SM(v for (o, q, cc), v in m.IV.items() if o == k and cc == c)) > .005 else ''))
block('四、进项、销项发票', H, R)
ap = J('ap'); fr = [x for x in D['FY']]; g = lambda k: [f for f in fr if f.get('src') == k]
R = [('五家合计', '应付账款表：各月账单', SM(a['due'] or 0 for a in ap), SM(f['amt'] for f in g('应付')), '一家一个月一笔，记在【费用登记】'), ('五家合计', '差旅、提成结算表', SM(f['amt'] for f in E['FY'] if f['src'] == '结算'), SM(f['amt'] for f in g('结算')), '每人每个项目的差旅费、项目提成，记在【费用登记】')]
block('五、应付账款、每月结算', H, R)

# ── ③ 供应商
ws = sheet('③供应商逐家对', '③ 应付账款表 和 银行付款 逐家对', '应付表写「已付」比银行实际付的多，说明是别的方式付的、或者表记错了。没有账单、银行却付了钱的，我按付款金额补了一笔账单（不然会变成预付），拿到对账单后在【费用登记】改。', [38, 15, 15, 15, 15, 15, 15, 40]); head(ws, 4, ['供应商', '应付表：账单', '应付表：已付', '应付表：没付', '银行实际付款', '我补记的账单', '账上还欠', '说明']); r = 5
bu = C.defaultdict(float)
for f in g('补记'): bu[f['u']] += f['amt']
pay = C.defaultdict(float)
for x in bk.g('资金台账', 14):
    if x[0] and x[3] == '付供应商货款': pay[check.t(x[4])] += check.num(x[10]) - check.num(x[9])
sup = {k: v for k, v in E['SUP'].items()}; al = {k: v for k, v in ((u, x[1]) for u, x in bk.unit.items()) if v}; names = sorted(set(al.get(k, k) for k in sup) | set(bu) | set(pay), key=lambda k: -(pay.get(k, 0)))
S2 = C.defaultdict(lambda: C.defaultdict(float))
for k, v in sup.items():
    for q in ('bill', 'paid', 'open'): S2[al.get(k, k)][q] += v[q] or 0
for n in names:
    s = S2.get(n, {}); own = round(-m.U.get(n, 0), 2) + 0.0; d = round(s.get('paid', 0) - pay.get(n, 0), 2); note = f'应付表写已付，银行少 {d:,.2f}：用别的方式付的吗？' if d > .5 else ('付的比账单多，是预付' if own < -.5 else '')
    row(ws, r, [n, round(s.get('bill', 0), 2), round(s.get('paid', 0), 2), round(s.get('open', 0), 2), round(pay.get(n, 0), 2), round(bu.get(n, 0), 2), round(own, 2), note], fl=NO if note else None); r += 1
row(ws, r, ['合计'] + [f'=SUM({L(c)}5:{L(c)}{r - 1})' for c in range(2, 8)] + [''], True); ws.freeze_panes = 'B5'

# ── ④ 客户
ws = sheet('④客户逐家对', '④ 订单金额 和 收到的钱 逐家对（只列有余额的）', '订单＝销售表的金额，收款＝银行流水里这个客户的钱。余额是正数＝他还欠；负数＝多收了，可能是 2025 年的货款或下一单的定金。', [40, 16, 16, 16, 16, 50]); head(ws, 4, ['客户', '2026 年订单', '收到的钱', '算到建账前（2025 年）的', '余额', '说明']); r = 5
o = C.defaultdict(float); g2 = C.defaultdict(float); pre = C.defaultdict(float)
for _, x in xs:
    if x[0]: o[check.t(x[3])] += amt(x)
for x in bk.g('资金台账', 14):
    if x[0] and x[3] in ('收租金', '收销售货款'): g2[check.t(x[4])] += check.num(x[9]) - check.num(x[10])
for s in D['SG']:
    if not s['u'].startswith('建账前'): pre[s['u']] += (s['dr'] or 0) - (s['cr'] or 0)
for n in sorted(set(o) | set(g2), key=lambda k: -abs(o[k] - g2[k] + pre[k])):
    b = round(o[n] - g2[n] + pre[n], 2)
    if abs(b) < .005: continue
    row(ws, r, [n, round(o[n], 2), round(g2[n], 2), round(pre[n], 2), b, '销售表没写客户公司名、银行里也没找到收款，补上客户名后再冲' if n.startswith('待补客户') else '多收了：2025 年的货款，还是下一单的定金？' if b < 0 else ''], fl=NO if b < 0 or n.startswith('待补') else None); r += 1
row(ws, r, ['合计'] + [f'=SUM({L(c)}5:{L(c)}{r - 1})' for c in range(2, 6)] + [''], True); ws.freeze_panes = 'B5'

# ── ① 待确认
bal = lambda n: round(m.U.get(n, 0), 2); nt = E['NOTE']; loan = SM(v for u, v in m.U.items() if u.endswith('（往来）') and v > 0); ls = [x for x in nt['银行转李三元但个人明细没写']]; W = -SM(x[1] for x in fy if 0)
wages = SM(sum(check.num(x[k]) for k in (4, 5, 6, 7)) - sum(check.num(x[k]) for k in (8, 10, 11)) for x in gz); wp = SM(v[2] - v[1] for v in fy if v[4] == '发工资'); p5 = sum(D['PRE_'].values()) if 'PRE_' in D else SM(check.num(x[4]) for x in ew.wb['基础资料'].iter_rows(min_row=5, max_row=24, min_col=4, max_col=8, values_only=True))
P25 = SM(x[1] for x in D['PRE']); dep = SM(E['dep'].values()); no = [x for x in nt['订单没有数量金额']]
Q = [
 ('公司', '紫色字的订单「李昊 香港定制」不在你说的五种颜色里', '放在「共用」，算进合并利润表，不属于任何一家', SM(x['amt_raw'] for x in SA if not x['co'] or full(x['co']) not in CO), '是哪家公司的？在【销售单】把公司改过去就行'),
 ('公司', '材料、加工、运费、房租、报销这些费用分不清是哪家的', '算「共用」，每个月按五家公司的收入比例分到分公司利润表', None, '这样分可以吗？不想分的话，【基础资料】第 22 行改成「不分摊」，就单独列一栏'),
 ('成本', f'有 {len(g("补记"))} 笔供应商付款，应付表里没有账单', '按付款金额补记了账单，算进付款当月的成本', SM(f['amt'] for f in g('补记')), '看【③供应商逐家对】，有对账单的话改成实际的月份和金额'),
 ('成本', '博奥光电、博奥创新技术、博奥创新科技当成同一家', '付给后两家的钱，都冲博奥光电的账单', SM(pay[k] for k in pay if '博奥' in k), '是同一家吗？'),
 ('成本', '博罗县石湾镇文昊电子的付款，当成付给石排文昊电子加工厂', '冲石排文昊的账单', None, '是同一家吗？'),
 ('成本', '应付表写已付、银行里却没有这么多：博奥、锐芯微、嘉能汇、中振', '按银行实际付的算，差的还挂在应付', -SM(x[3] for x in nt['应付表已付比银行多']), '是用别的卡或现金付的吗？告诉我从哪里付的'),
 ('收入', '取消的订单（金额写在备注里）', '没算收入', SM(x['amt_raw'] for x in SA if isinstance(x['amt_raw'], (int, float))) - SM(amt(x) for _, x in xs if x[0]), '已经收的钱要退，还是转到别的订单？'),
 ('收入', '没写数量、金额的订单：' + '、'.join(x[1] for x in no), '金额先按 0', 0, '要不要收钱？要收的话补上金额'),
 ('收入', '收到的钱找不到 2026 年的订单', '当成 2025 年的货款，记在「建账前（2025年）往来」，不算今年的收入', P25, '对吗？看【④客户逐家对】第四栏。是今年的订单漏了的话要补'),
 ('收入', '2026 年的订单，2025 年 12 月已经收了定金', '冲掉了这些客户的应收', dep, '对吗？'),
 ('余额', '五个银行账户 2025 年底本来就有钱', '你说没有期初，所以没进账。芊诺、知依的账户余额因此是负数，不是银行真的透支', p5, '要不要补进期初？补了，资金台账的余额就跟银行一样'),
 ('余额', '李三元个人卡', '公司转给他的钱当内部转账，他花的钱按明细记费用。剩下的就是他手上还有的', round(m.B.get('李三元备用金卡', 0), 2), '他手上真的还有这么多吗？'),
 ('余额', f'银行转给李三元（或他转回来）{len(ls)} 笔，他的明细没写', '按银行流水记', SM(abs(x[2]) for x in ls), '请他补上明细'),
 ('往来', '员工借支、备用金（李喜元等人）还没报销的', '挂在其他应收，不算费用', loan, '有报销单的话，记进【费用登记】就会冲掉。没记的话利润会偏高'),
 ('往来', '工资表的实发，比银行实际发的多', '差额挂在应付职工薪酬。银行代发只有总数，记在「银行批量代发」这个名字下面', round(wages - wp, 2), '是还没发，还是用现金、别的卡发的？'),
 ('资料', '12 月的银行流水、费用还没给', '12 月只有订单收入和 1 笔账单，所以首页先选 11 月，12 月的利润先别看', None, '给我 12 月的流水，或自己接着往【资金台账】录'),
 ('资料', '销售表 2 月的合计漏加第 45 行，7 月的合计漏加第 140～142 行', '按每一行加起来算，没有用表上的合计', 5000 + 6797.5, '你手上用的合计数要改'),
]
ws = sheet('①待确认', '① 要你确认的事', '数字都已经按「现在怎么算的」入账，可以先用。红底的影响比较大，先看。确认后写在最后一栏发给我，或者自己在录入本改。', [6, 8, 44, 48, 17, 46, 26]); head(ws, 4, ['序号', '分类', '什么事', '现在怎么算的', '金额', '请你确认', '你的回复']); BIG = {1, 3, 6, 9, 14, 15, 16}
for i, q in enumerate(Q, 1): row(ws, 4 + i, [i, *q, None], fl=NO if i in BIG else None); ws.cell(4 + i, 7).fill = YE; ws.row_dimensions[4 + i].height = 46
wb.move_sheet('①待确认', -(len(wb.sheetnames) - 1)); wb.active = 0
for w_ in wb: w_.sheet_view.tabSelected = w_.title == '①待确认'
ws.freeze_panes = 'A5'; wb.save(OUT)
for w_ in wb:
    print('##', w_.title)
    for x in w_.iter_rows(min_row=5, max_row=70 if w_.title[0] in '①②' else 18, values_only=True):
        if any(x): print('|'.join(('' if v is None else f'{v:,.2f}' if isinstance(v, float) else str(v))[:34] for v in x))
