"""泓溢鞋业 2026-11-18 revision: her two books (saved in WPS, uploaded 2026-11-18) and her freight sheet → the new structure.
The books are generated again by the program (new columns 实际金额（人民币）、开票数量, 扣款登记 多开票差额, the report changes) and every
value she typed (inputs, and the light-green defaults she typed over) is copied cell by cell from her entry book, by column key
(layout1112hy = the columns of her book), with the comments. Then the changes asked for:
  ① 出口明细 开票数量: HY2643 展辉 (528 / 4332 双开票, 实际 360 / 4500), HY2630 欣楷楷 (900 双开票, 实际 828);
  ② 扣款登记: HY2630 欣楷楷 2,980 → 类型 多开票差额; new row 2026-11-04 HY2643 展辉 918.96 多开票差额 (退私账);
     资金台帐: new row 2026-11-04 私账 收回供应商退款 918.96 (展辉);
  ③ 收支类别 收回供应商扣款 → 收回供应商退款, 科目 122103 明细 供应商扣款 → 供应商退款;
  ④ 运杂费: the 出口合同号 she put in column M of 泓溢2026年柜运费明细 (and the 柜号、装柜日期 she corrected) go into 资金台帐
     (one contract: 出口合同号; several: 按合同分配, every 柜 the same share) — this also fixes HY2609～HY2613;
  ⑤ 出口明细 r23: the text she typed in an empty column (原合同号为：HY251207) goes into 备注.
Only for that upload: the rows, values and texts touched are asserted first.
usage: python3 -I rev1118hy.py <her 录入本> <her 报表本> <泓溢2026年柜运费明细.xlsx> <输出资料夹> <recalc.py> [--merged <合并验算档>]"""
import datetime as dt
import os
import re
import sys
from collections import OrderedDict

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
import openpyxl
from openpyxl.comments import Comment
import layout1112hy as OL
from layouthy import *
from presetshy import SUBJECTS, CATEGORIES

AUTHOR = '2026-11-18 修改'
NEW_CAT = '收回供应商退款'
OLD_CAT = '收回供应商扣款'


# ===================================================================================== reading her books
ACC_T, CAT_T = '基础资料·账户', '基础资料·收支类别'


def _tables():
    """(table id, sheet, old column map, new column map, keys copied, first row, last row)"""
    return [
        (WL, WL, OL.WLc, WLc, WL_INPUT, R0, WL1),
        (CK, CK, OL.CKc, CKc, CK_INPUT + CK_CALC, R0, CK1),
        (ZJ, ZJ, OL.ZJc, ZJc, ZJ_INPUT + ZJ_CALC, R0, ZJ1),
        (FP, FP, OL.FPc, FPc, FP_INPUT, R0, FP1),
        (KK, KK, OL.KKc, KKc, KK_INPUT + KK_CALC, R0, KK1),
        (FPJ, FPJ, OL.FJc, FJc, FJ_INPUT, R0, FJ1),
        (DD, DD, OL.DDc, DDc, DD_INPUT + DD_CALC, R0, DD1),
        (YG, YG, OL.YGc, YGc, YG_INPUT, R0, YG1),
        (GZ, GZ, OL.GZc, GZc, GZ_INPUT + GZ_CALC, R0, GZ1),
        (SG, SG, OL.SGc, SGc, SG_INPUT, R0, SG1),
        (QC, QC, OL.QCc, QCc, QC_INPUT, R0, QC1),
        (HL, HL, OL.HLc, HLc, ['rate', 'eom', 'note'], HL0, HL1),
        (KM, KM, OL.KMc, KMc, ['code', 'gl', 'det', 'item', 'frt', 'note'], KM0, KM1),
        (ACC_T, JC, OL.ACCc, ACCc, ['name', 'cur', 'type', 'open', 'orate', 'no', 'note'], ACC0, ACC1),
        (CAT_T, JC, OL.CATc, CATc, ['name', 'type', 'subj', 'note'], CAT0, CAT1),
    ]


NEW_COLS = {t[0]: t[3] for t in _tables()}


class Her:
    """her typed values {(sheet, row, key): value} and comments {(sheet, row, key): (text, author)}; formulas are left out"""

    def __init__(self, entry_path, report_path, freight_path):
        wb = openpyxl.load_workbook(entry_path, data_only=False)
        self.vals, self.comments, self.rows = {}, {}, {}
        for tid, sheet, oc, _nc, keys, r0, r1 in _tables():
            ws = wb[sheet]
            for k in keys:
                if k not in oc:                   # a new column (开票数量): nothing in her book
                    continue
                col_ = oc[k]
                for r in range(r0, r1 + 1):
                    cell = ws[f'{col_}{r}']
                    v = cell.value
                    if cell.comment is not None:
                        self.comments[(tid, r, k)] = (cell.comment.text, cell.comment.author)
                    if v is None or (isinstance(v, str) and (v.startswith('=') or v == '')):
                        continue
                    self.vals[(tid, r, k)] = v
                    self.rows[tid] = max(self.rows.get(tid, 0), r)
        ws = wb[JC]
        self.settings = {}
        for k in SET_KEYS:
            v = ws[f'B{SET[k]}'].value
            if v is not None and not (isinstance(v, str) and v.startswith('=')):
                self.settings[k] = v
        self.sheets = wb.sheetnames
        self.ck_cz23 = wb[CK]['CZ23'].value
        rb = openpyxl.load_workbook(report_path)
        sel = {'首页': ['B4', 'D4'], '单张报关单': ['B3'], '供应商明细': ['B3', 'D3', 'F3'], '供应商对账单': ['B3', 'D3', 'F3', 'H3'],
               '付款计划': ['B3'], '明细账': ['B3', 'D3', 'F3', 'H3', 'J3']}
        self.report_sel = {sh: {ref: rb[sh][ref].value for ref in refs if rb[sh][ref].value is not None} for sh, refs in sel.items()}
        import extracthy_read as XR
        books = XR.load_xlsx(freight_path)
        assert len(books) == 1, list(books)
        self.fs = next(iter(books.values()))
        assert self.fs.t(3, 13) == '出口合同号', self.fs.t(3, 13)
        self.freight = XR.read_freight(self.fs)

    def get(self, sheet, r, k):
        return self.vals.get((sheet, r, k))


# ===================================================================================== the changes of 2026-11-18
def clean_box(v):
    s = re.sub(r'^泓溢', '', str(v or '').strip())
    return re.sub(r'[（(]\d+[)）]$', '', s).strip()


def d_of(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)):
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    return None


def split_amounts(total, n):
    out, acc = [], 0.0
    for k in range(n):
        v = round(total - acc, 2) if k == n - 1 else round(total / n, 2)
        out.append(v)
        acc = round(acc + v, 2)
    return out


def plan(h):
    """the rows to change: {(sheet, row, key): new value (None = clear)}, new rows and comments, the 按合同分配 rows, a log"""
    put, notes, log = {}, {}, []
    # ---- ③ 收支类别 and 科目 122103
    cat_rows = [r for r in range(CAT0, CAT1 + 1) if h.get(CAT_T, r, 'name') == OLD_CAT]
    assert len(cat_rows) == 1, cat_rows
    new_cat = next(c for c in CATEGORIES if c[0] == NEW_CAT)
    r = cat_rows[0]
    assert h.get(CAT_T, r, 'type') == OLD_CAT and h.get(CAT_T, r, 'subj') == '其他应收款—供应商扣款', r
    put[(CAT_T, r, 'name')], put[(CAT_T, r, 'type')], put[(CAT_T, r, 'subj')], put[(CAT_T, r, 'note')] = new_cat
    log.append(f'基础资料 收支类别第 {r} 行「{OLD_CAT}」改名「{NEW_CAT}」（供应商多开票、扣款退回私账的钱都记这个）')
    km = [r for r in range(KM0, KM1 + 1) if h.get(KM, r, 'code') == '122103']
    assert len(km) == 1 and h.get(KM, km[0], 'det') == '供应商扣款', km
    new_km = next(s for s in SUBJECTS if s[0] == '122103')
    put[(KM, km[0], 'det')], put[(KM, km[0], 'note')] = new_km[2], new_km[5]
    km2 = [r for r in range(KM0, KM1 + 1) if h.get(KM, r, 'code') == '5401']
    assert len(km2) == 1
    put[(KM, km2[0], 'note')] = next(s for s in SUBJECTS if s[0] == '5401')[5]
    for r in range(R0, ZJ1 + 1):
        if h.get(ZJ, r, 'cat') == OLD_CAT:
            put[(ZJ, r, 'cat')] = NEW_CAT
            log.append(f'资金台帐第 {r} 行收支类别「{OLD_CAT}」→「{NEW_CAT}」')
    for r in range(R0, WL1 + 1):
        if h.get(WL, r, 'cat') == OLD_CAT:
            put[(WL, r, 'cat')] = NEW_CAT
    # ---- ① 开票数量
    def ck_row(r, cno, item, sup, qty, aqty):
        assert (h.get(CK, r, 'item'), h.get(CK, r, 'qty'), h.get(CK, r, 'aqty')) == (item, qty, aqty), (r, h.get(CK, r, 'item'))
        assert h.get(CK, r, 'iqty') is None
    ck_row(118, 'HY2630', 'CELLO-5', '欣楷楷', 900, 828)
    assert h.get(CK, 118, 'bamt') == 37350 and h.get(CK, 118, 'bprice') == 41.5
    put[(CK, 118, 'iqty')] = 900
    put[(CK, 118, 'bamt')] = None             # the formula gives 900 × 41.5 = 37,350 again
    notes[(CK, 118, 'iqty')] = ('2026-11-18：欣楷楷按 900 双开票（37,350），实际只出 828 双；差额退回私账，扣款登记记「多开票差额」。'
                                '采购金额改回公式（开票数量×采购单价）。')
    ck_row(158, 'HY2643', 'MARTHA-7', '展辉', 528, 360)
    ck_row(160, 'HY2643', 'BRAZIL-72WC', '展辉', 4332, 4500)
    assert h.get(CK, 158, 'bamt') == 29749.8 and h.get(CK, 160, 'bamt') is None
    put[(CK, 158, 'iqty')] = 528
    put[(CK, 160, 'iqty')] = 4332
    for r_ in (158, 160):
        notes[(CK, r_, 'iqty')] = ('2026-11-18：展辉 7/1 柜实际出 360、4,500 双，发票是 528、4,332 双；应付、发票按开票数量，'
                                   '差额 918.96 在扣款登记记「多开票差额」（11/4 公账付清、私账收到退款）。')
    log.append('出口明细 HY2643 展辉（第 158、160 行）开票数量 528、4,332；HY2630 欣楷楷（第 118 行）开票数量 900，采购金额改回公式')
    # ---- ⑤ the text typed in an empty column
    assert h.ck_cz23 == '原合同号为：HY251207' and h.get(CK, 23, 'note') is None and h.get(CK, 23, 'sno') == 'HY251209'
    put[(CK, 23, 'note')] = '原合同号为：HY251207'
    log.append('出口明细第 23 行：她写在右边空栏（CZ23）的「原合同号为：HY251207」搬到备注')
    # ---- ② 扣款登记
    assert (h.get(KK, 6, 'type'), h.get(KK, 6, 'cno'), h.get(KK, 6, 'sup'), h.get(KK, 6, 'scny'), h.get(KK, 6, 'mode')) == \
        ('其他扣款', 'HY2630', '欣楷楷', 2980, '退私账')
    put[(KK, 6, 'type')] = '多开票差额'
    notes[(KK, 6, 'type')] = ('2026-11-18：原来是「其他扣款」。欣楷楷按 900 双开票、公账按发票付，实际 828 双，差额退回私账，就是多开票差额。'
                              '72 双×41.5＝2,988，这里照她填的 2,980（实际退回多少请确认）。')
    nk = h.rows[KK] + 1
    assert all(h.get(KK, nk, k) is None for k in KK_INPUT)
    new_kk = dict(date=dt.date(2026, 11, 4), type='多开票差额', cno='HY2643', sup='展辉', scny=918.96,
                  note='7/1 柜实际 360、4,500 双，按 528、4,332 双开票：多开 918.96，11/4 公账付清、私账收到退款')
    for k, v in new_kk.items():
        put[(KK, nk, k)] = v
    nz = h.rows[ZJ] + 1
    assert all(h.get(ZJ, nz, k) is None for k in ZJ_INPUT)
    new_zj = dict(date=dt.date(2026, 11, 4), acct='私账', memo='展辉退回 HY2643 多开票差额（7/1 柜）', inc=918.96, cat=NEW_CAT,
                  party='展辉', cno='HY2643', note='11/4 公账付清 7 月上那一批（918.96），展辉把多开票的差额退回私账')
    for k, v in new_zj.items():
        put[(ZJ, nz, k)] = v
    log.append(f'扣款登记第 6 行 HY2630 欣楷楷 2,980 类型改「多开票差额」；加第 {nk} 行 2026-11-04 HY2643 展辉多开票差额 918.96（退私账）')
    log.append(f'资金台帐加第 {nz} 行 2026-11-04 私账收回供应商退款 918.96（展辉）')
    # ---- ④ 运杂费
    fp_rows, flog = freight(h, put, notes)
    log += flog
    return put, notes, fp_rows, log, (nk, nz)


FREIGHT_CATS = ('海运费', '国内运费', '订舱费', '报关费', '港杂费', '其他运杂费', '运杂费退款')


def freight(h, put, notes):
    """资金台帐 运杂费 rows → the 出口合同号 of her freight sheet (column M) and the 柜号、装柜日期 she corrected"""
    fs, F = h.fs, h.freight
    items = {it['row']: it for it in F['items']}
    log, fp_new = [], []
    refs_used = OrderedDict()
    # the 资金台帐 rows and their source row (the comment written by the first migration)
    src_re = re.compile(r'柜运费明细\D{0,12}?r(\d+)')
    zrows = []
    for r in range(R0, h.rows[ZJ] + 1):
        cat = h.get(ZJ, r, 'cat')
        com = h.comments.get((ZJ, r, 'note'), ('', ''))[0]
        m = src_re.search(com or '')
        if cat in FREIGHT_CATS or m:
            zrows.append((r, int(m.group(1)) if m else None))
    refund_src = {'DIDU4130495': 116, 'CSNU6950783': 117}       # 茂林 refunds point at r118 (the note); the payments are r116, r117
    n_cno = n_ref = 0
    old_refs = {}
    for r, src in zrows:
        if src is None:
            assert h.get(ZJ, r, 'cno') == 'HY2688' and r == h.rows[ZJ], r      # her own row of 2026-11-15
            continue
        if (h.get(ZJ, r, 'inc') or 0) > 0:                       # 茂林 refunds (the comment points at the note on r118)
            src = refund_src[str(h.get(ZJ, r, 'box'))]
        it = items[src]
        amt = h.get(ZJ, r, 'out') or -(h.get(ZJ, r, 'inc') or 0)
        assert abs(abs(amt) - abs(it['amount'])) < 0.005, (r, amt, it['amount'])
        conts = it['containers']
        cnos = [fs.t(c['row'], 13) for c in conts]
        boxes = [clean_box(fs.v(c['row'], 6)) for c in conts]
        loads = [c['load'] for c in conts]
        if not any(cnos):
            continue                                              # 月结 (所属月份 stays)
        assert all(cnos), (r, src, cnos)
        old = {k: h.get(ZJ, r, k) for k in ('cno', 'ref', 'box', 'load', 'bm')}
        bx = '/'.join(dict.fromkeys(b for b in boxes if b)) or None
        if len(set(cnos)) == 1:
            n_cno += 1
            new = dict(cno=cnos[0], ref=None, box=bx, load=d_of(loads[0]) if loads[0] else old['load'], bm=None)
        else:
            n_ref += 1
            ref = old['ref'] or f'YF-{len(refs_used) + 17:02d}'
            refs_used[ref] = r
            new = dict(cno=None, ref=ref, box=bx, load=None, bm=None)
            parts = OrderedDict()
            for cn, bxx, share in zip(cnos, boxes, split_amounts(abs(amt), len(cnos))):
                parts.setdefault(cn, [0.0, []])
                parts[cn][0] = round(parts[cn][0] + share, 2)
                parts[cn][1].append(bxx)
            for cn, (v, bl) in parts.items():
                fp_new.append(dict(ref=ref, cno=cn, amt=v, note='柜 ' + '/'.join(dict.fromkeys(b for b in bl if b)),
                                   why=f'2026-11-18：照柜运费明细第 {src} 行起的出口合同号（她新加的 M 栏），每个柜平均分'))
        if old['ref'] and old['ref'] != new['ref']:
            old_refs[old['ref']] = r
        ch = []
        for k, v in new.items():
            ov = old[k]
            if isinstance(ov, dt.datetime):
                ov = ov.date()
            if isinstance(ov, (int, float)) and k == 'load':
                ov = d_of(ov)
            if (ov or None) != (v or None):
                put[(ZJ, r, k)] = v
                ch.append(f'{k}: {ov} → {v}')
        if ch:
            notes[(ZJ, r, 'cno')] = (f'2026-11-18：照柜运费明细第 {src} 行（她加的出口合同号、改的柜号、装柜日期）：' + '；'.join(ch))
    log.append(f'运杂费：{n_cno} 笔填出口合同号、{n_ref} 笔按合同分配（每个柜平均分），柜号、装柜日期照她改过的柜运费明细；'
               f'原来的按合同分配 {len(set(old_refs) | set(refs_used))} 个单号重新分')
    return fp_new, log


# ===================================================================================== writing into the generated books
def comment(cell, text, author=AUTHOR):
    c = Comment(text, author)
    c.width = 360
    c.height = 40 + 18 * (len(text) // 22 + 1)
    cell.comment = c


def apply(wb, h, P):
    put, notes, fp_new, log, _ = P
    for tid, sheet, _oc, nc, keys, r0, r1 in _tables():
        if tid == FP:
            continue
        ws = wb[sheet]
        for k in keys:
            col_ = nc[k]
            for r in range(r0, r1 + 1):
                key = (tid, r, k)
                v = put[key] if key in put else h.get(tid, r, k)
                if v is not None:                 # None: the generated cell stays (empty input, or the default formula)
                    ws[f'{col_}{r}'] = v
                cm = h.comments.get(key)
                if cm:
                    comment(ws[f'{col_}{r}'], cm[0], cm[1] or '搬资料')
    for (sheet, r, k), text in notes.items():
        col_ = {CK: CKc, ZJ: ZJc, KK: KKc}[sheet][k]
        old = wb[sheet][f'{col_}{r}'].comment
        comment(wb[sheet][f'{col_}{r}'], (old.text + '\n' if old else '') + text)
    ws = wb[JC]
    for k, v in h.settings.items():
        ws[f'B{SET[k]}'] = v
    # 按合同分配: the new 运杂费 rows, then her other rows (收汇) as they were
    ws = wb[FP]
    keep = []
    for r in range(R0, FP1 + 1):
        ref = h.get(FP, r, 'ref')
        if ref is None and all(h.get(FP, r, k) is None for k in FP_INPUT):
            continue
        if str(ref).startswith('YF-'):
            continue
        keep.append(r)
    rows = [dict(f, src=None) for f in fp_new] + [dict({k: h.get(FP, r, k) for k in FP_INPUT}, src=r) for r in keep]
    for n, f in enumerate(rows):
        r = R0 + n
        for k in FP_INPUT:
            ws[f'{FPc[k]}{r}'] = f.get(k)
        if f['src']:
            for k in FP_INPUT:
                cm = h.comments.get((FP, f['src'], k))
                if cm:
                    comment(ws[f'{FPc[k]}{r}'], cm[0], cm[1] or '搬资料')
        elif f.get('why'):
            comment(ws[f'{FPc["note"]}{r}'], f['why'])
    return wb


def fill_report(h):
    def f(wb):
        for sh, cells in h.report_sel.items():
            for ref, v in cells.items():
                wb[sh][ref] = v
    return f


# ===================================================================================== checks after the recalculation
def verify(src, h, P):
    from rbasehy import BG, PC, PL, BS
    import ledgerhy2 as L2
    out = []

    def chk(name, got, exp, tol=0.006):
        ok = got is not None and exp is not None and abs(float(got or 0) - float(exp)) <= tol
        out.append(ok)
        print(('  ✓ ' if ok else '  ✗ ') + f'{name}: {got} （应为 {exp}）')
    bg = src[BG]
    C = L2.BGc
    by_cno = {}
    for r in range(8, 8 + 1000):
        c = bg[f'{C["cno"]}{r}'].value
        if not c:
            continue
        by_cno[c] = {k: bg[f'{C[k]}{r}'].value for k in ('fa', 'fm', 'sd1', 'sd2', 'reb', 'rbk', 'cost', 'gp')}
    print('== 运杂费（指定合同＋按合同分配＋同柜号＋同一天）')
    for cno, exp in (('HY2606', 2105.7), ('HY2608', 2127), ('HY2609', 2127), ('HY2610', 2103.6), ('HY2611', 2103.6), ('HY2612', 2103.6),
                     ('HY2613', 2127)):
        chk(f'{cno} 直接运杂费', by_cno.get(cno, {}).get('fa'), exp)
    print('== 多开票差额、扣款')
    chk('HY2643 供应商退回（多开票差额 918.96）', by_cno['HY2643']['sd2'], 918.96)
    chk('HY2630 供应商退回（多开票差额 2,980）', by_cno['HY2630']['sd2'], 2980)
    chk('HY2658 抵货款扣款 136,000', by_cno['HY2658']['sd1'], 136000)
    print('   HY2658 抵货款少算的退税', by_cno['HY2658']['rbk'], '预计退税', by_cno['HY2658']['reb'])
    pc = src[PC]
    Cp = L2.PCc
    for r in range(8, 8 + 1500):
        if pc[f'{Cp["sname"]}{r}'].value == '展辉' and pc[f'{Cp["label"]}{r}'].value == '2026-07上':
            chk('展辉 2026-07上 未付（月末）', pc[f'{Cp["left1"]}{r}'].value, 0)
            print('   应付', pc[f'{Cp["ap1"]}{r}'].value, '已付', pc[f'{Cp["paid1"]}{r}'].value, '最近付款日', pc[f'{Cp["lastp"]}{r}'].value)
    return all(out)


def main():
    args = sys.argv[1:]
    merged = None
    if '--merged' in args:
        k = args.index('--merged')
        merged = args[k + 1]
        del args[k:k + 2]
    entry, report, frt, outdir, recalc = args[:5]
    h = Her(entry, report, frt)
    assert '搬资料说明' not in h.sheets               # she deleted it: it stays deleted
    P = plan(h)
    for line in P[3]:
        print('·', line)
    import buildhy
    info = buildhy.main(outdir, recalc, fill=lambda wb: apply(wb, h, P), fill_report=fill_report(h), merged_path=merged)
    ok = verify(info['src'], h, P)
    print('verify', 'ok' if ok else 'NOT ok')


if __name__ == '__main__':
    main()
