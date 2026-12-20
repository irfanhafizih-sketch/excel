"""Copy her 12-20 books (原版/2026-12-20/A089-1_录入本(1).xlsx, the 第三版 layout she has been using) into the 第四版 entry book.

load(entry, report=None) reads every typed cell (formulas are her defaults: the 第四版 book has its own), her merged invoice groups
of 采购录入, and the cached values (to check the defaults); sizes(book) gives the rows in use of the light sheets; apply(book, wb)
writes them; fill_report(book, wb) sets the 首页 selections; verify(src, book) prints the checks.

What changes on the way (requirements 2026-12-20): 销售录入 drops 发票号码 and 逾期天数 (her L, R) and gets 3.5点／16.5点 (P, Q);
采购录入 drops 发票号码 (her K); 收支类别 类型 发高开返点／发提成／发高开提成 → 高开返点, her three red ones (收业务员高开税金款、
收业务员快递款、收业务员罚息款) → 收费用; 人员登记 F 高开返点 = 不发 for the 底价结算 people; 商品登记 M 大类 for the groups her
finance sheet uses, N 赠品计入 for 玻璃杯; 客户登记 结算方式 P 回款走快递代收 = 是 for 代收货款. No cell comments (CLAUDE.md)."""
import datetime as dt
import sys
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from layout89 import *
import guide89

NO_FA = ['崔志', '刘强', '周鑫', '魏建永', '唐学星', '赵明磊', '于海明']      # 底价结算 (人员登记 E: 底价收款／底价降5个点预付款结算)
RED_TO_FEE = ['收业务员高开税金款', '收业务员快递款', '收业务员罚息款']       # her red 类型 in 基础资料 H7:H9
GROUPS = [(range(1, 32), '道材丸剂'), ((32, 33, 34), '肝精补血素口服液'), ((36, 37), '金砂消食口服液'),
          ((41, 42, 43, 44, 45, 46), '复方营养混悬剂'), ((49, 50), '达格列净片')]       # 商品编码 → 大类 (her finance sheet)
GIFT = {'玻璃杯': '复方营养混悬剂'}

# her columns → mine (only typed cells are copied; None = dropped)
XS_MAP = {**{c: c for c in 'ABCDEFGHIJK'}, 'L': None, 'M': 'L', 'N': 'M', 'O': 'N', 'P': 'O', 'Q': 'R', 'R': None}
GJ_MAP = {**{c: c for c in 'ABCDEFGHIJ'}, 'K': None, 'L': 'K', 'M': 'L', 'N': 'M'}


def _spec_cols(spec, start=1):
    return [CL(start + i) for i in range(len(spec))]


SAME = {  # sheet: (first data row, last row read, columns copied as they are)
    SY: (SY_R0, SY1, _spec_cols(SY_SPEC)),
    KH: (KH_R0, KH1, _spec_cols(KH_SPEC)),
    RY: (RY_R0, RY1, _spec_cols(RY_SPEC)[:5]),
    SP: (SP_R0, SP1, _spec_cols(SP_SPEC)[:12]),
    RW: (RW_R0, RW1, _spec_cols(RWL_SPEC) + _spec_cols(RWR_SPEC, 7)),
    JG: (JG_R0, JG1, _spec_cols(JG_SPEC)),
    QY: (QY_R0, QY1, _spec_cols(QY_SPEC)[:4]),
    BZ: (BZ_R0, BZ1, _spec_cols(BZL_SPEC) + _spec_cols(BZR_SPEC, 7)),
    FY: (FY_R0, FY1, _spec_cols(FY_SPEC)),
}
LIGHT_SRC = {  # light sheet: (first data row, her columns → mine)
    XS: (XS_R0, XS_MAP), GJ: (GJ_R0, GJ_MAP), ZJ: (ZJ_R0, {c: c for c in 'ABCDEFGHIJ'}),
    HB: (HB_R0, {c: c for c in 'ABCDEFGHI'}), GZ: (GZ_R0, {c: c for c in 'ABCDEFGHIJKLM'}), TZ: (TZ_R0, {c: c for c in 'ABCDE'}),
}
FLAG_COLS = {XS: 'ACEF', GJ: 'ACEF', ZJ: 'ABDE', HB: 'ABF', GZ: 'AB', TZ: 'ABD'}   # her row counts when one of these is typed


def _typed(v):
    return v is not None and v != '' and not (isinstance(v, str) and v.startswith('='))


def load(entry_path, report_path=None):
    wb = load_workbook(entry_path, data_only=False)
    wv = load_workbook(entry_path, data_only=True, read_only=True)
    book = {'cells': {}, 'merges': {}, 'cached': {}, 'notes': []}
    cells = book['cells']

    def put(sheet, r, c, v):
        cells.setdefault(sheet, {})[(r, c)] = v

    # ---- 基础资料
    ws = wb[JC]
    put(JC, SET['name'], 'B', ws['B4'].value)
    put(JC, SET['open'], 'B', ws['B5'].value)
    if _typed(ws['B6'].value):
        put(JC, SET['asof'], 'B', ws['B6'].value)
    for r in range(JR0, JR0 + N_ACC):
        for c in ('D', 'E'):
            if _typed(ws[f'{c}{r}'].value):
                put(JC, r, c, ws[f'{c}{r}'].value)
    fixed = []
    for r in range(JR0, JR0 + N_CAT):
        name, typ = ws[f'G{r}'].value, ws[f'H{r}'].value
        for c in 'GHIJ':
            if _typed(ws[f'{c}{r}'].value):
                put(JC, r, c, ws[f'{c}{r}'].value)
        if name in RED_TO_FEE:
            put(JC, r, 'H', '收费用')
            fixed.append((name, typ, '收费用'))
        elif typ in OLD_TYPES:
            put(JC, r, 'H', OLD_TYPES[typ])
            fixed.append((name, typ, OLD_TYPES[typ]))
    book['cat_fixed'] = fixed
    # ---- the lists that keep their columns
    for sheet, (r0, r1, cols) in SAME.items():
        ws = wb[sheet]
        for r in range(r0, r1 + 1):
            for c in cols:
                v = ws[f'{c}{r}'].value
                if _typed(v):
                    put(sheet, r, c, v)
    # 客户登记 结算方式 table (K..O; P new: 回款走快递代收)
    ws = wb[KH]
    for r in range(JS_R0, JS1 + 1):
        for c in 'KLMNO':
            if _typed(ws[f'{c}{r}'].value):
                put(KH, r, c, ws[f'{c}{r}'].value)
        if (ws[f'K{r}'].value or '').strip() == '代收货款':
            put(KH, r, JSc['fast'], '是')
    # 人员登记 F (new): 不发 for the 底价结算 people
    ws = wb[RY]
    for r in range(RY_R0, RY1 + 1):
        if (ws[f'B{r}'].value or '').strip() in NO_FA:
            put(RY, r, RYc['fa'], '不发')
    # 商品登记 M 大类, N 赠品计入 (new)
    ws = wb[SP]
    for r in range(SP_R0, SP1 + 1):
        code, name = ws[f'A{r}'].value, (ws[f'B{r}'].value or '').strip()
        try:
            n = int(str(code).strip())
        except (TypeError, ValueError):
            n = None
        for nums, g in GROUPS:
            if n in nums:
                put(SP, r, SPc['cat'], g)
        if name in GIFT:
            put(SP, r, SPc['gift'], GIFT[name])
    # 实时自动库存 (4 blocks: header cell = the block's 商业; rows: 序号 商业 产品 期初 … 安全库存 盘点情况)
    ws = wb[KC]
    for b in range(1, N_KCB + 1):
        C = kc_cols(b)
        if _typed(ws[f'{C["biz"]}{KC_HR}'].value):
            put(KC, KC_HR, C['biz'], ws[f'{C["biz"]}{KC_HR}'].value)
        for r in range(KC_R0, KC1 + 1):
            for k in ('no', 'biz', 'prod', 'q0', 'safe', 'count'):
                v = ws[f'{C[k]}{r}'].value
                if _typed(v):
                    put(KC, r, C[k], v)
    # 期初余额 E (new 核销状态) stays empty
    # ---- the light sheets: her rows in use (contiguous from the first data row), typed cells
    book['used'] = {}
    for sheet, (r0, cmap) in LIGHT_SRC.items():
        ws = wb[sheet]
        last = r0 - 1
        for r in range(r0, ws.max_row + 1):
            if any(_typed(ws[f'{c}{r}'].value) for c in FLAG_COLS[sheet]):
                last = r
        book['used'][sheet] = last - r0 + 1
        if sheet == ZJ:
            _fix_zj(ws, r0, last, book)
        for r in range(r0, last + 1):
            for hc, mc in cmap.items():
                if mc is None:
                    continue
                v = ws[f'{hc}{r}'].value
                if sheet == XS and hc == 'Q' and (v == 0 or v == '0'):
                    v = None
                if _typed(v):
                    put(sheet, r, mc, v)
        # merged cells in the data rows (her invoice groups of 采购录入: 折算、发票金额、发票情况)
        ms = []
        for m in ws.merged_cells.ranges:
            if m.min_row >= r0:
                hc = CL(m.min_col)
                if m.min_col != m.max_col or hc not in cmap or cmap[hc] is None:
                    continue
                ms.append(f'{cmap[hc]}{m.min_row}:{cmap[hc]}{m.max_row}')
        book['merges'][sheet] = ms
    # ---- cached values of her defaults (销售录入 B D G H J, 资金录入 balance, 采购 D G H)
    cached = book['cached']
    for sheet, cols in ((XS, 'ABCDEFGHIKQ'), (GJ, 'ACDEFGHIN'), (ZJ, 'ABDEFG')):
        r0 = LIGHT_SRC[sheet][0]
        last = r0 + book['used'][sheet] - 1
        wsv = wv[sheet]
        for r, row in enumerate(wsv.iter_rows(min_row=r0, max_row=last, max_col=CI('R'), values_only=True), r0):
            for c in cols:
                cached[(sheet, r, c)] = row[CI(c) - 1]
    wsv = wv[ZJ]
    for r, row in enumerate(wsv.iter_rows(min_row=3, max_row=9, min_col=CI('F'), max_col=CI('J'), values_only=True), 3):
        cached[(ZJ, 'dash', r)] = row
    wv.close()
    if report_path:
        book['report'] = _her_report(report_path)
    book['notes'] = _notes(book)
    guide89.CONFIRM_EXTRA[:] = book['notes']          # the 使用说明 of both books list them (build_entry runs after load)
    return book


ZJ_FIX = [  # (date, 摘要 starts with, her 收支类别, 收入, new 收支类别)
    (dt.date(2026, 12, 10), '收京东电商11月1-26号代收货款', '付快递费用', 47638.7, CAT_FAST)]


def _fix_zj(ws, r0, last, book):
    """资金录入 rows whose 收支类别 contradicts the 摘要 (the courier's 代收货款 coming back recorded as a 快递 expense)"""
    done = []
    for d0, memo0, cat0, inc0, cat1 in ZJ_FIX:
        hit = [r for r in range(r0, last + 1)
               if hasattr(ws[f'A{r}'].value, 'date') and ws[f'A{r}'].value.date() == d0
               and str(ws[f'C{r}'].value or '').startswith(memo0)]
        assert len(hit) == 1, (memo0, hit)
        r = hit[0]
        assert ws[f'G{r}'].value == cat0 and abs((ws[f'D{r}'].value or 0) - inc0) < 0.005, (r, ws[f'G{r}'].value)
        ws[f'G{r}'].value = cat1
        done.append((r, d0, memo0, cat0, cat1, inc0))
    book['zj_fixed'] = done


def _her_report(path):
    """her report book's cached numbers (利润分析表 1..12 月, 首页 selections)"""
    wb = load_workbook(path, data_only=True, read_only=True)
    out = {}
    ws = wb['首页']
    rows = list(ws.iter_rows(min_row=1, max_row=12, max_col=10, values_only=True))
    out['home'] = {'B4': rows[3][1], 'D4': rows[3][3], 'F4': rows[3][5], 'H4': rows[3][7]}
    ws = wb['利润分析表']
    pl = {}
    for row in ws.iter_rows(min_row=5, max_row=30, max_col=18, values_only=True):
        if row[0]:
            pl[str(row[0]).strip()] = row
    out['pl'] = pl
    wb.close()
    return out


def sizes(book):
    return {s: book['used'].get(s, 0) for s in LIGHT}


def apply(book, wb):
    for sheet, cells in book['cells'].items():
        ws = wb[sheet]
        for (r, c), v in cells.items():
            ws[f'{c}{r}'].value = v
    for sheet, ms in book['merges'].items():
        ws = wb[sheet]
        for m in ms:
            top = m.split(':')[0]
            v = ws[top].value
            ws.merge_cells(m)
            ws[top].value = v
    return wb


def fill_report(book, wb):
    home = book.get('report', {}).get('home', {})
    ws = wb['首页']
    for a in ('B4', 'D4'):
        v = home.get(a)
        if isinstance(v, (int, float)) and v:
            ws[a].value = int(v)


def _notes(book):
    c = book['cells']
    out = []
    fixed = book.get('cat_fixed', [])
    if fixed:
        out.append('收支类别改了类型：' + '；'.join(f'{n}（{a}→{b}）' for n, a, b in fixed) + '。收费用的利润表项目空着＝其他收入；'
                   '要冲减配送成本（快递款）的，在【基础资料】③ I 列选配送成本。')
    for r, d0, memo0, cat0, cat1, inc0 in book.get('zj_fixed', []):
        out.append(f'资金录入第 {r} 行（{d0:%m-%d} {memo0}… 收入 {inc0:,.2f}）原来选的是“{cat0}”，摘要是京东转回的代收货款，'
                   f'改成“{cat1}”（只减快递待转款，不进利润表）；京东扣的快递费、手续费那一行（同一天支出 3,275.70）照原来记付快递费用。')
    out.append('资金录入有 7 行收支类别写的是“收业务员高开税金费用”，基础资料里叫“收业务员高开税金款”，现在算待查（资产负债表“资金录入没分类的”）；'
               '其中 11-13“唐山马骏王爱华10月高开返点”支出 24,305.59 是发高开返点，应该选“付业务高开返点”。12-15 两行“付提成”（384.18）'
               '基础资料没有这个类别，也算待查：要进利润表就加一个类别（类型选费用、利润表项目选返点成本），要冲应付高开就选高开返点类型。')
    out.append('资金录入发高开返点、付商业费用的“对象”都空着：资产负债表的应付高开返点、应付商业费用按人（商业）列的是还没扣付款的，'
               '付款合在“没填对象的”那一行；对象填业务员（商业）的名字就按人扣。')
    out.append('人员登记“林存江”有两行（后勤、业务员）：录入本按第一行（后勤）算，他名下的销售不算底价和高开（跟原来一样）。'
               '要按业务员算，把第二行的名字改成跟第一行不一样（销售录入 D 列跟着改）。')
    out.append('付车贷费用、付贷款费用记的是费用（进利润表）；期初余额里有应付贷款、应付车贷：还本金的话，这两个类别的类型要改成“借款”。')
    out.append('商品大类按财务的单品表先分了五组（道材丸剂 31 个丸剂、复方营养混悬剂、肝精补血素口服液、金砂消食口服液、达格列净片），'
               '其他的空着（自己一类）。财务单品表的“裕景康”是兰沙燕木糖醇燕窝和两种人绒毛膜促性腺激素（HCG）卡型、笔型'
               '（11 月 12,832.20），要合成一类就在 M 列给它们填一样的大类。')
    out.append('11 月跟财务的成本分析汇总表对（首页选 2026 年 11 月、本月）：销售 497,643.64 一样；毛利新的 59,615.74（产品三块、'
               '客户利润分析表的合计一样），财务 62,038.95。差的：①成本新的 371,891.53（杯子 128 另算），财务 372,094.40：新的按每月加权平均'
               '（月初库存＋本月进货），复方营养混悬剂、双草、二甲双胍、达格列净、体虚 5 样一样，其他几样跟财务的单价不一样；②返点新的 41,931.22（实发高开 31,971.40＋承德自留 9,959.82），'
               '财务 50,107.43：财务的高开没扣 3.5 点、16.5 点（3,499.20），另有直营返点 5,553.51；③配送新的 23,192.15'
               '（商业费用 17,199.40：【商业费用】登的帐单，冀德沧州医药没登按费率算 522；加资金录入付的快递 5,992.75），财务 13,018.68；④提成财务 384.18'
               '（石家庄、承德两个事业部底价的 1%），新的没算（12-15 付的 384.18 是待查）；⑤红包 885、杯子 128 财务表没有这两栏。')
    out.append('事业部（产品利润分析③）跟财务分得不一样的：林存江财务算天津业务员（销售 13,169、高开 1,626），【人员登记】他第一行是后勤，'
               '所以新的算在“公司”、没有底价和高开；石家庄回青堂、石家庄好药师辅仁、石家庄新正、石家庄极正医药药材四家'
               '（销售 54,903、高开 2,394）财务算直营，新的按销售录入的业务员（侯丹丹、崔志）算石家庄；天津另有 320.50（高开 108）财务算直营。'
               '这几处要照财务的分法，就改【人员登记】和这几家的业务员。财务直营的返点 5,553.51 减掉上面移过去的高开 2,502，'
               '还有 3,051.51 不知道是什么（11 月直营红包登了 885）。')
    out.append('采购录入第 9～19 行那张票的折算 1566 记在第一行的商品上（六味地黄丸）；要分到这张票的每个商品，就把折算拆开填在各行。')
    # red packets of the months before 开账, paid after it (直营红包费用 has only the months from 开账)
    import re
    jc = c.get(JC, {})
    cat_t = {jc.get((r, CATc['name'])): jc.get((r, CATc['type'])) for r in range(JR0, JR0 + N_CAT)}
    op = jc.get((SET['open'], 'B'))
    zj = c.get(ZJ, {})
    pre = []
    for (r, col_), v in sorted(zj.items()):
        if col_ != ZJc['cat'] or cat_t.get(v) != '付返利红包':
            continue
        d, memo, out_ = zj.get((r, ZJc['date'])), str(zj.get((r, ZJc['memo'])) or ''), zj.get((r, ZJc['out']))
        months = [int(x) for x in re.findall(r'(?<![0-9])(1[0-2]|[1-9])月', memo)]
        if isinstance(op, dt.datetime) and isinstance(d, dt.datetime) and months and isinstance(out_, (int, float)) and \
                all(dt.datetime(op.year if m_ <= op.month else op.year - 1, m_, 1) < op for m_ in months):
            pre.append((d, memo, out_))
    if pre:
        tot = sum(x[2] for x in pre)
        out.append('资金录入付的开账以前的红包：' + '；'.join(f'{d:%m-%d}“{m[:14]}…”{o:,.2f}' for d, m, o in pre) +
                   f'，合计 {tot:,.2f}。直营红包费用只登了开账以后的，期初余额也没有填应返红包，所以资产负债表的应返红包是负数；'
                   f'在【期初余额】补一行“应返红包 {tot:,.2f}”就对上了。')
    return out


# ---------------------------------------------------------------- checks after the build (src = the merged copy, data_only)
def verify(src, book):
    xs, gj, zj = src[XS], src[GJ], src[ZJ]
    cached = book['cached']
    n_xs = book['used'][XS]
    bad = {}
    for r in range(XS_R0, XS_R0 + n_xs):
        for hc, mc in (('B', 'B'), ('D', 'D'), ('G', 'G'), ('H', 'H')):
            a, b = cached.get((XS, r, hc)), xs[f'{mc}{r}'].value
            if (a or '') != (b or '') and not (isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) < 0.005):
                bad.setdefault(hc, []).append((r, a, b))
    print('销售录入 her defaults vs mine (B 商业, D 业务员, G 单价, H 金额):', {k: len(v) for k, v in bad.items()},
          {k: v[:3] for k, v in bad.items()})
    tot_her = sum(v for (s, r, c), v in cached.items() if s == XS and c == 'H' and isinstance(v, (int, float)))
    tot_me = sum(xs[f'H{r}'].value or 0 for r in range(XS_R0, XS_R0 + n_xs) if isinstance(xs[f'H{r}'].value, (int, float)))
    print('销售金额合计 her / mine:', round(tot_her, 2), round(tot_me, 2))
    # 资金录入 balances: her dashboard 期末余额 per account
    for r in range(3, 10):
        row = cached.get((ZJ, 'dash', r))
        if row and row[0]:
            print('  her account', row[0], 'end balance', row[4])
    print('red rows per sheet (mirror pc 1..99) are in 首页; see 数据检查')


def write_presets(book, path):
    """presets89.py for the 空白范本: her base data (company, 开账日, accounts without balances, 收支类别, 商业, 结算方式, 人员, 商品),
    no customers and no 录入"""
    c = book['cells']
    jc = c.get(JC, {})
    cats = []
    for r in range(JR0, JR0 + N_CAT):
        row = tuple(jc.get((r, k)) for k in 'GHIJ')
        if row[0]:
            cats.append(tuple(v if v is not None else '' for v in row))
    accs = [(jc[(r, 'D')], None) for r in range(JR0, JR0 + N_ACC) if jc.get((r, 'D'))]

    def rows_of(sheet, r0, r1, spec_cols):
        out = []
        sc = c.get(sheet, {})
        for r in range(r0, r1 + 1):
            d = {k: sc.get((r, L_)) for k, L_ in spec_cols.items() if sc.get((r, L_)) not in (None, '')}
            if d.get('name'):
                out.append(d)
        return out
    biz = rows_of(SY, SY_R0, SY1, SYc)
    persons = rows_of(RY, RY_R0, RY1, RYc)
    products = rows_of(SP, SP_R0, SP1, SPc)
    kh = c.get(KH, {})
    settles = []
    for r in range(JS_R0, JS1 + 1):
        row = tuple(kh.get((r, JSc[k])) for k in ('name', 'who', 'gkr', 'days', 'note', 'fast'))
        if row[0]:
            settles.append(row)
    lines = ['"""A089 空白范本的基础资料（2026-12-20 从她传来的录入本抄的：公司、开账日、账户（期初空着）、收支类别、商业、结算方式、人员、'
             '商品；没有客户、没有录入）。migrate89.write_presets 产生，不要手改。"""', 'import datetime', '',
             f'CO_NAME = {jc.get((SET["name"], "B"))!r}', f'OPEN = {jc.get((SET["open"], "B"))!r}',
             f'ACCOUNTS = {accs!r}', 'CATS = [']
    lines += [f'    {t!r},' for t in cats] + [']', 'BIZ = [']
    lines += [f'    {d!r},' for d in biz] + [']', 'SETTLES = [']
    lines += [f'    {t!r},' for t in settles] + [']', 'PERSONS = [']
    lines += [f'    {d!r},' for d in persons] + [']', 'PRODUCTS = [']
    lines += [f'    {d!r},' for d in products] + [']', 'CUSTOMERS = []', '']
    open(path, 'w', encoding='utf-8').write('\n'.join(lines))
