"""Copy the data of the entry book she sent on 2026-12-01 (原版/2026-12-01/A089-1_录入本.xlsx) into the 第三版 entry book (entry89).

Her book IS the layout of 第三版, so this is a cell-by-cell copy: every typed value of every input column goes to the same field
of the same row (销售录入: her rows 7.. → 9.., the dashboard got two more rows; everything else keeps its row), her merged invoice
groups of 采购录入 (I..N over the rows of one invoice) are merged again, and a typed value in a light-green column stays (it beats
the default formula, as she asked: “可以手工修改”). Her formula cells (the old 金额 formulas with #REF!) are not copied: the new
formulas are there. What is changed, each with a comment on the cell (原文), is listed in FIXES / NOTES and returned by apply():
- 资金录入 账户 “银行卡” → “招商银行卡” (the account in 基础资料 ②; her journal writes 银行卡);
- product names that are another spelling of a 商品登记 item (采购录入, 实时自动库存: PROD_FIX);
- 实时自动库存 期初数量 typed as text → number; a 4th block for 天津市裕景康 (自营: her purchases of 燕窝 go there);
- 客户登记: the customers 销售录入 uses that are not registered are added at the bottom (业务员、商业 = the ones on their sales);
- 人员登记: 于海明 (承德业务员: in 销售录入 and 资金录入, not registered) is added;
- 客户登记 结算方式 table: her six methods + the two old names her 销售录入 still uses (业务员结算 = 业务结算, 客户付款);
- 任务登记 right table: her typed 已完成 (全年, it includes the months before 开账) is kept as 开账前已完成 = 她的数 − 录入本 11 月起算的,
  so the formula 已完成 shows her number now and grows with what is recorded from now on.
Only for that upload (her rows, names and amounts are asserted)."""
import datetime as dt
import collections
from openpyxl import load_workbook
from openpyxl.comments import Comment
from layout89 import *

OLD_XS_R0, OLD_XS_HR = 7, 6           # her 销售录入: header row 6, data from row 7

PROD_FIX = {  # her spelling → 商品登记
    '牡蛎碳酸钙泡腾片30片3瓶': '牡蛎碳酸钙泡腾片',
    '牡蛎碳酸钙泡腾片效期': '牡蛎碳酸钙泡腾片',
    '肝精补血素口服液（无糖）': '肝精补血素口服液10支',
    '复方大蒜胶囊60粒': '复方大蒜油胶囊60粒',
    '早早孕（笔型）医时雨': '人绒毛膜促性腺激素(HCG)笔型',
    '早早孕（卡型）医时雨': '人绒毛膜促性腺激素(HCG)卡型',
    '二甲双胍格列本脲胶囊（I)': '二甲双胍格列本脲胶囊（Ⅰ）',
    '达格列净（10ml）': '达格列净片10mg',
}
ACCT_FIX = {'银行卡': '招商银行卡'}
SETTLES = [  # (结算方式, 应收记谁, 高开返点怎么发, 默认帐期天数, 说明)
    ('代收货款', '商业', '当月发', 30, '商业代收客户的货款再打给我们（应收记出库商业）；业务员的高开返点开单当月就算'),
    ('业务结算', '业务员', '不发', 30, '业务员收客户的钱，按底价交公司（底价＋他要承担的高开扣点）；高开留在他手上，公司不另发'),
    ('预付款', '客户', '按回款', 0, '客户先付款再发货（应收记客户）；业务员的高开返点按客户回款发'),
    ('货到付款', '客户', '按回款', 0, '货到客户付款'),
    ('业务帐期', '客户', '按回款', 30, '客户按账期付款，业务员负责催收'),
    ('直营帐期', '客户', '按回款', 30, '直营连锁按账期付款'),
    ('业务员结算', '业务员', '不发', 30, '以前的写法＝业务结算（11 月的销售用这个）'),
    ('客户付款', '客户', '按回款', 30, '以前的写法：客户付款（11 月的销售用这个；以后选预付款、货到付款、业务帐期、直营帐期）'),
]
NEW_PERSONS = [dict(code='30', name='于海明', dept='承德', rtype='业务员',
                    rule='底价收款+(开发票高开票面价-底价13%)+不开发票不收（12-01 补登：销售录入、资金录入有他，人员登记没有）')]
YJK = '天津市裕景康'


def _T(v):
    return str(v).strip() if v is not None else ''


def _comment(c, text):
    c.comment = Comment(text, 'A089')
    c.comment.width, c.comment.height = 260, 90


def _rows(ws, r0, ncol, r1=None):
    out = []
    for r in range(r0, (r1 or ws.max_row) + 1):
        out.append([ws.cell(r, c).value for c in range(1, ncol + 1)])
    return out


def load(src):
    """her book (values; her formulas are not used)"""
    wb = load_workbook(src)
    return wb


def _copy_rows(old, new, cmap, keys, r_old0, r_new0, n, skip_formula=True, fix=None):
    """copy typed values of `keys` from old rows r_old0.. to new rows r_new0.. (n rows); fix(key, value) may change a value"""
    out = 0
    letters = {k: cmap[k] for k in keys}
    from openpyxl.utils import column_index_from_string as CI
    for i in range(n):
        ro, rn = r_old0 + i, r_new0 + i
        for k, L_ in letters.items():
            v = old.cell(ro, CI(L_)).value
            if v is None or (isinstance(v, str) and v.strip() == ''):
                continue
            if hasattr(v, 'text') or (isinstance(v, str) and v.startswith('=')):
                continue
            if fix:
                v = fix(k, v, new.cell(rn, CI(L_)))
            new.cell(rn, CI(L_)).value = v
            out += 1
    return out


def apply(src, wb):
    """write her data into wb (the entry book entry89.build_entry() made); returns notes (list of str)"""
    from openpyxl.utils import column_index_from_string as CI
    old = load(src)
    notes = []
    cnt = collections.Counter()
    # ---------------------------------------------------------------- 基础资料
    o, n = old[JC], wb[JC]
    assert o['A4'].value == '公司名称（报表抬头）' and o['D3'].value == '账户名称★' and o['G3'].value == '类别名称★'
    for k in SET_KEYS:
        v = o.cell(SET[k], 2).value
        if v not in (None, ''):
            n.cell(SET[k], 2).value = v
    for r in range(JR0, ACC1 + 1):
        for c in (4, 5):
            v = o.cell(r, c).value
            if v not in (None, ''):
                n.cell(r, c).value = v
    for r in range(JR0, CAT1 + 1):
        for c in (7, 8, 9, 10):
            v = o.cell(r, c).value
            if v not in (None, ''):
                n.cell(r, c).value = v
    accts = [_T(o.cell(r, 4).value) for r in range(JR0, ACC1 + 1) if _T(o.cell(r, 4).value)]
    assert accts == ['微信', '招商银行卡', '康誉达个体户', '裕景康公户'], accts
    # ---------------------------------------------------------------- 商业登记 (her A..S; T is new)
    o, n = old[SY], wb[SY]
    assert o['B2'].value.startswith('商业名称') and o['S2'].value == '备注' and o['M2'].value.startswith('（不开发票）')
    cnt['商业'] = _copy_rows(o, n, SYc, [k for k, _ in SY_SPEC if k != 'b3'], SY_R0, SY_R0, N_SY)
    for r in range(SY_R0, SY1 + 1):
        if _T(n.cell(r, 2).value) == '承德润华医药':
            n[f'{SYc["b3"]}{r}'] = '开票减底价'
            _comment(n[f'{SYc["b3"]}{r}'], '12-01 补的：承德润华的高开费按“底价和开票价之间的高开”收 13%（她 11-20 的说明）；'
                                            '沧县、冀德按开票减进货价（她的例子：开票 198、成本 57）')
    # ---------------------------------------------------------------- 客户登记 + 结算方式
    o, n = old[KH], wb[KH]
    assert [o.cell(2, c).value for c in range(1, 10)] == [h for _, h in KH_SPEC]
    last = max(r for r in range(KH_R0, o.max_row + 1) if _T(o.cell(r, 2).value))
    cnt['客户'] = _copy_rows(o, n, KHc, [k for k, _ in KH_SPEC], KH_R0, KH_R0, last - KH_R0 + 1)
    for i, row in enumerate(SETTLES):
        for k, v in zip(('name', 'who', 'gkr', 'days', 'note'), row):
            n[f'{JSc[k]}{JS_R0 + i}'] = v
    registered = {_T(o.cell(r, 2).value) for r in range(KH_R0, last + 1)}
    # ---------------------------------------------------------------- 人员登记
    o, n = old[RY], wb[RY]
    assert [o.cell(2, c).value for c in range(1, 6)] == [h for _, h in RY_SPEC]
    lastp = max(r for r in range(RY_R0, o.max_row + 1) if _T(o.cell(r, 2).value))
    cnt['人员'] = _copy_rows(o, n, RYc, [k for k, _ in RY_SPEC], RY_R0, RY_R0, lastp - RY_R0 + 1)
    persons = {_T(o.cell(r, 2).value) for r in range(RY_R0, lastp + 1)}
    for j, p in enumerate(NEW_PERSONS):
        rr = lastp + 1 + j
        assert p['name'] not in persons
        for k, v in p.items():
            n[f'{RYc[k]}{rr}'] = v
        _comment(n[f'{RYc["name"]}{rr}'], '12-01 补登：销售录入有他 10 行、资金录入“收承德于海明…”，人员登记没有')
        notes.append(f'人员登记加了 {p["name"]}（{p["dept"]}、{p["rtype"]}）：销售录入、资金录入有他，人员登记没有')
    # ---------------------------------------------------------------- 商品登记
    o, n = old[SP], wb[SP]
    assert [o.cell(2, c).value for c in range(1, 13)] == [h for _, h in SP_SPEC]
    cnt['商品'] = _copy_rows(o, n, SPc, [k for k, _ in SP_SPEC], SP_R0, SP_R0, N_SP)
    prods = {_T(n.cell(r, 2).value) for r in range(SP_R0, SP1 + 1) if _T(n.cell(r, 2).value)}
    for a, b in PROD_FIX.items():
        assert b in prods, b
    # ---------------------------------------------------------------- 任务登记 (right 已完成 → 开账前已完成 later)
    o, n = old[RW], wb[RW]
    assert o['A2'].value == '日期★' and o['L2'].value == '已完成' and o['N2'].value == '奖励'
    cnt['任务'] = _copy_rows(o, n, RWLc, ['ym', 'sp', 'target', 'done'], RW_R0, RW_R0, N_RW)
    cnt['任务'] += _copy_rows(o, n, RWRc, ['y', 'obj', 'prod', 'metric', 'target', 'award'], RW_R0, RW_R0, N_RW)
    task_done = {}
    for i in range(N_RW):
        v = o.cell(RW_R0 + i, 12).value
        if isinstance(v, (int, float)):
            task_done[RW_R0 + i] = v
    # ---------------------------------------------------------------- 价格调整、期初余额、往来调整 (empty in hers: copy anyway)
    for sh_, spec, cmap, r0, n_ in ((JG, JG_SPEC, JGc, JG_R0, N_JG), (QY, QY_SPEC, QYc, QY_R0, N_QY), (TZ, TZ_SPEC, TZc, TZ_R0, N_TZ)):
        o, n = old[sh_], wb[sh_]
        hs = [(o.cell(r0 - 1, c).value or '').split('\n')[0] for c in range(1, len(spec) + 1)]
        assert hs == [h.split('\n')[0] for _, h in spec], (sh_, hs)
        cnt[sh_] = _copy_rows(o, n, cmap, [k for k, _ in spec], r0, r0, n_)
    # ---------------------------------------------------------------- 保证金登记
    o, n = old[BZ], wb[BZ]
    assert o['B2'].value == '厂家' and o['H2'].value == '代理'
    cnt['保证金'] = _copy_rows(o, n, BZLc, [k for k, _ in BZL_SPEC], BZ_R0, BZ_R0, N_BZ)
    cnt['保证金'] += _copy_rows(o, n, BZRc, [k for k, _ in BZR_SPEC], BZ_R0, BZ_R0, N_BZ)
    # ---------------------------------------------------------------- 资金录入
    o, n = old[ZJ], wb[ZJ]
    assert [o.cell(10, c).value for c in range(1, 11)][:6] == ['日期★', '账户★', '摘要', '收入', '支出', '余额']
    nfix = collections.Counter()

    def zfix(k, v, c):
        if k == 'acct' and _T(v) in ACCT_FIX:
            nfix[_T(v)] += 1
            return ACCT_FIX[_T(v)]
        return v
    lastz = max(r for r in range(ZJ_R0, o.max_row + 1) if o.cell(r, 1).value is not None)
    cnt['资金'] = _copy_rows(o, n, ZJc, ['date', 'acct', 'memo', 'inc', 'out', 'cat', 'peer', 'obj', 'note'], ZJ_R0, ZJ_R0,
                           lastz - ZJ_R0 + 1, fix=zfix)
    for a, k in nfix.items():
        notes.append(f'资金录入的账户“{a}”改成“{ACCT_FIX[a]}”（{k} 行，基础资料②里叫{ACCT_FIX[a]}）')
    # ---------------------------------------------------------------- 采购录入 (keys + her merged invoice groups)
    o, n = old[GJ], wb[GJ]
    assert [o.cell(8, c).value for c in range(1, 15)] == [h for _, h in GJ_SPEC]
    lastg = max(r for r in range(GJ_R0, o.max_row + 1) if o.cell(r, 1).value is not None)
    pf = []

    def gfix(k, v, c):
        if k == 'prod' and _T(v) in PROD_FIX:
            pf.append((c.coordinate, _T(v)))
            _comment(c, f'原文：{_T(v)}（12-01 改成商品登记里的名字）')
            return PROD_FIX[_T(v)]
        return v
    cnt['采购'] = _copy_rows(o, n, GJc, [k for k, _ in GJ_SPEC if k != 'amt'], GJ_R0, GJ_R0, lastg - GJ_R0 + 1, fix=gfix)
    for m in list(o.merged_cells.ranges):
        if m.min_row >= GJ_R0:
            # cells under the top-left one: no default formula there (Excel keeps only the top-left cell of a merge)
            for rr in range(m.min_row, m.max_row + 1):
                for cc in range(m.min_col, m.max_col + 1):
                    if (rr, cc) != (m.min_row, m.min_col):
                        n.cell(rr, cc).value = None
            n.merge_cells(m.coord)
            cnt['采购合并'] += 1
    for coord, t in pf:
        notes.append(f'采购录入 {coord} 商品“{t}”改成“{PROD_FIX[t]}”')
    # ---------------------------------------------------------------- 销售录入 (her rows 7.. → 9..)
    o, n = old[XS], wb[XS]
    assert [o.cell(OLD_XS_HR, c).value for c in range(1, 19)] == [h for _, h in XS_SPEC]
    lastx = max(r for r in range(OLD_XS_R0, o.max_row + 1) if o.cell(r, 1).value is not None)
    cnt['销售'] = _copy_rows(o, n, XSc, [k for k, _ in XS_SPEC if k not in ('amt', 'djamt', 'od')], OLD_XS_R0, XS_R0,
                           lastx - OLD_XS_R0 + 1)
    for m in list(o.merged_cells.ranges):
        if m.min_row >= OLD_XS_R0:
            # her merged 核销状态 over the rows of one 单据: the status she typed holds for every row of it
            assert m.min_col == m.max_col == 17, m.coord
            v = o.cell(m.min_row, 17).value
            for rr in range(m.min_row, m.max_row + 1):
                n.cell(rr - OLD_XS_R0 + XS_R0, 17).value = v
            notes.append(f'销售录入她合并的核销状态 {m.coord}（“{v}”）每一行都填上（不合并，每一行自己显示）')
    sales = []
    for r in range(XS_R0, XS_R0 + lastx - OLD_XS_R0 + 1):
        sales.append({k: n[f'{XSc[k]}{r}'].value for k, _ in XS_SPEC})
    # customers that 销售录入 uses and 客户登记 does not have: add them (业务员、商业 from their sales)
    miss = collections.OrderedDict()
    for s in sales:
        c = _T(s['cus'])
        if c and c not in registered:
            miss.setdefault(c, []).append(s)
    ry_dept = {_T(wb[RY].cell(r, 2).value): _T(wb[RY].cell(r, 3).value) for r in range(RY_R0, RY1 + 1) if _T(wb[RY].cell(r, 2).value)}
    kn = wb[KH]
    r = last + 1
    for c, rows in miss.items():
        sp = collections.Counter(_T(x['sp']) for x in rows).most_common(1)[0][0]
        bz = collections.Counter(_T(x['biz']) for x in rows).most_common(1)[0][0]
        kn[f'{KHc["code"]}{r}'] = f'{r - KH_R0 + 1:02d}'
        kn[f'{KHc["name"]}{r}'] = c
        if ry_dept.get(sp) and ry_dept[sp] not in ('公司', '代理'):
            kn[f'{KHc["region"]}{r}'] = ry_dept[sp]
        kn[f'{KHc["sp"]}{r}'] = sp
        kn[f'{KHc["biz"]}{r}'] = bz
        kn[f'{KHc["note"]}{r}'] = '12-01 补登（销售录入有、客户登记没有）'
        r += 1
    if miss:
        notes.append(f'客户登记加了 {len(miss)} 个客户（销售录入有、客户登记没有，在第 {last + 1}～{r - 1} 行；业务员、商业照他们的销售，'
                     '区域照业务员的事业部）：' + '、'.join(miss))
    # ---------------------------------------------------------------- 实时自动库存 (her 3 blocks + 天津市裕景康)
    o, n = old[KC], wb[KC]
    assert o['B2'].value == '沧县医药药材' and o['M2'].value == '承德润华医药' and o['X2'].value == '冀德沧州医药'
    for b, c0 in ((1, 1), (2, 12), (3, 23)):
        C = kc_cols(b)
        assert col_letter(c0) == C['no']
        n[f'{C["biz"]}{KC_HR}'] = o.cell(KC_HR, c0 + 1).value
        for i in range(N_KC):
            ro = KC_R0 + i
            for j, k in enumerate(('no', 'biz', 'prod', 'q0')):
                v = o.cell(ro, c0 + j).value
                if v in (None, ''):
                    continue
                cc = n[f'{C[k]}{ro}']
                if k == 'prod' and _T(v) in PROD_FIX:
                    _comment(cc, f'原文：{_T(v)}（12-01 改成商品登记里的名字）')
                    notes.append(f'实时自动库存 {cc.coordinate} 商品“{_T(v)}”改成“{PROD_FIX[_T(v)]}”')
                    v = PROD_FIX[_T(v)]
                if k == 'q0' and isinstance(v, str):
                    _comment(cc, f'原文是文字“{v}”（12-01 改成数字）')
                    notes.append(f'实时自动库存 {cc.coordinate} 期初数量“{v}”是文字，改成数字')
                    v = float(v) if '.' in v else int(v)
                cc.value = v
            for k, off in (('safe', 7), ('count', 9)):
                v = o.cell(ro, c0 + off).value
                if v not in (None, ''):
                    n[f'{C[k]}{ro}'] = v
    # block 4: 天津市裕景康 (自营): the products bought into it
    C = kc_cols(4)
    n[f'{C["biz"]}{KC_HR}'] = YJK
    g = wb[GJ]
    yp = []
    for rr in range(GJ_R0, GJ_R0 + lastg - GJ_R0 + 1):
        if _T(g[f'{GJc["biz"]}{rr}'].value) == YJK and _T(g[f'{GJc["prod"]}{rr}'].value) not in yp:
            yp.append(_T(g[f'{GJc["prod"]}{rr}'].value))
    for i, p in enumerate(yp):
        n[f'{C["no"]}{KC_R0 + i}'] = str(i + 1)
        n[f'{C["biz"]}{KC_R0 + i}'] = YJK
        n[f'{C["prod"]}{KC_R0 + i}'] = p
    notes.append(f'实时自动库存加了第 4 块“{YJK}”（自营：采购录入进到它的 {"、".join(yp)}；期初数量空着，要补）')
    # ---------------------------------------------------------------- 直营红包费用、商业费用、后勤工资费用
    for sh_, spec, cmap, r0, n_, keys in (
            (HB, HB_SPEC, HBc, HB_R0, N_HB, ['month', 'cus', 'prod', 'qty', 'unit', 'amt', 'policy', 'note']),
            (FY, FY_SPEC, FYc, FY_R0, N_FY, ['month', 'biz'] + FY_FEES + ['note']),
            (GZ, GZ_SPEC, GZc, GZ_R0, N_GZ, [k for k, _ in GZ_SPEC if k != 'pay'])):
        o, n = old[sh_], wb[sh_]
        hs = [o.cell(HROW[sh_], c).value for c in range(1, len(spec) + 1)]
        assert [h or '' for h in hs] == [h for _, h in spec], (sh_, hs)
        cnt[sh_] = _copy_rows(o, n, cmap, keys, r0, r0, n_)
    return dict(notes=notes, counts=dict(cnt), task_done=task_done, sales=sales, last_sale_row=XS_R0 + lastx - OLD_XS_R0,
                missing_customers=list(miss))


def col_letter(i):
    from openpyxl.utils import get_column_letter
    return get_column_letter(i)


def task_pre(wb, task_done):
    """her right-hand 任务 rows: the 已完成 she typed are the numbers before 开账 (1–10 月: the same as 开账前已达成 of the 11-23 book —
    王爱华 3,200、马骏 2,688、祝君康 672 and 7,020、今增／越人 354,642). They go to 开账前已完成 (O), and 已完成 (L, the formula) =
    that + what the entry book counts from 开账."""
    ws = wb[RW]
    out = {}
    for r, typed in task_done.items():
        c = ws[f'{RWRc["pre"]}{r}']
        c.value = typed
        c.comment = Comment(f'12-01：她原来填在“已完成”的 {typed:,.2f}（开账以前的，11-23 版叫开账前已达成）搬到这里；'
                            '已完成＝这个数＋开账起录入本算的', 'A089')
        c.comment.width, c.comment.height = 260, 80
        out[r] = typed
    return out


def fill_report(wb):
    """her report book's selections: 首页 2026年11月, 产品利润分析 本月"""
    from rbase89 import HOME, CB
    wb[HOME]['B4'] = 2026
    wb[HOME]['D4'] = 11
    wb[CB]['B3'] = '本月'


def verify(src, res):
    """print the checks on the merged recalculated workbook (values): rows moved, account balances, the report totals, the problems"""
    from rbase89 import HOME, PLS, ZK, SJJ, NAMES
    import report89a as RA
    print('==== 搬资料')
    for k, v in res.get('counts', {}).items():
        print(f'  {k}: {v} 格')
    for t in res.get('notes', []):
        print('  -', t)
    print('==== 资金录入 每个账户最后的余额（录入本 F 栏）')
    z = src[ZJ]
    last = {}
    for r in range(ZJ_R0, ZJ1 + 1):
        a = z[f'{ZJc["acct"]}{r}'].value
        b = z[f'{ZJc["bal"]}{r}'].value
        if a not in (None, '') and isinstance(b, (int, float)):
            last[str(a).strip()] = (r, b)
    for a, (r, b) in last.items():
        print(f'  {a}: 第 {r} 行 {b:,.2f}')
    h, p, k = src[HOME], src[PLS], src[ZK]
    print('==== 报表本（首页', h['B5'].value, '）')
    for rr in range(9, 13):
        print(f'  {h.cell(rr, 1).value}: 本月 {h.cell(rr, 2).value}  本年 {h.cell(rr, 3).value}    '
              f'{h.cell(rr, 5).value}: {h.cell(rr, 6).value}')
    for key in ('sales', 'rebate', 'oinc', 'mat', 'dist', 'rpt', 'profit'):
        rr = RA.PL_ROW[key]
        print(f'  利润分析表 {p.cell(rr, 1).value.strip()}: 本月 {p.cell(rr, 4).value}')
    print('==== 录入检查（首页）')
    rr = 16
    while h.cell(rr, 1).value not in (None, '合计'):
        b, c = h.cell(rr, 2).value, h.cell(rr, 3).value
        if b or c:
            print(f'  {h.cell(rr, 1).value}: 红字 {b}  注意 {c}')
        rr += 1
    print(f'  合计: 红字 {h.cell(rr, 2).value}  注意 {h.cell(rr, 3).value}')
    s = src[SJJ]
    from collections import Counter
    cnt = Counter()
    for r in range(5, s.max_row + 1):
        if s.cell(r, 1).value:
            cnt[(s.cell(r, 1).value, s.cell(r, 4).value)] += 1
    for (t, m), n in cnt.most_common(40):
        print(f'  {t}: {m} × {n}')
