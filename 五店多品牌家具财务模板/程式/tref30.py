"""The 30 example orders of the reference workbook through the new template (merged book, LibreOffice): every order's revenue, gross
profit, 欠款, 预收 and the 首页、资金、供应商、品牌库存、店铺、品牌、交叉、月度 numbers must be the reference's.
WD_VER=a|b python3 -B tref30.py <reference.xlsx> <recalc.py> <work folder>"""
import os
import sys
import json
import subprocess
import openpyxl
from openpyxl.utils import column_index_from_string as CI
import layout_wd as LW
from layout_wd import *
import entry_wd as EW
import ebase_wd as EB
import fill_wd as FW
import ref30_wd as REF
import report_wd as RW
import rbase_wd as RB
import ledger_wd as LD


def recalc(path, recalc_py, timeout=1800):
    out = subprocess.run([sys.executable, recalc_py, path, str(timeout)], capture_output=True, text=True, timeout=timeout + 120)
    try:
        res = json.loads(out.stdout)
    except Exception:
        raise RuntimeError(out.stdout + out.stderr)
    return res


def build_merged(book, path, home=None):
    wb = EW.build_entry(FW.master(book))
    FW.fill(wb, book)
    RW.build_report(wb, ext=False, entry_names=list(EB.NAMES))
    for k, v in (home or {}).items():
        wb[RB.HOME][k] = v
    wb.save(path)
    return wb


class Book:
    """values of a recalculated book"""
    def __init__(self, path):
        self.wb = openpyxl.load_workbook(path, data_only=True)

    def v(self, sheet, ref):
        x = self.wb[sheet][ref].value
        return 0 if x in (None, '') else x

    def col(self, sheet, col_, r0, r1):
        ws = self.wb[sheet]
        c = CI(col_)
        return [ws.cell(r, c).value for r in range(r0, r1 + 1)]


def check_ref(bv, ex, tag, log):
    bad = []

    def eq(what, got, want, tol=0.005):
        g = 0 if got in (None, '') else got
        w = 0 if want in (None, '') else want
        if isinstance(g, str) or abs(g - w) > tol:
            bad.append((what, got, want))
        log[0] += 1
    od = RB.MIRRORS  # noqa
    C = LD.ODC
    n = LW.N_ORD
    nos = bv.col(RB.ODD, C['no'], RB.D0, RB.D0 + n - 1)
    rows = {no: RB.D0 + i for i, no in enumerate(nos) if no}
    for no, e in ex['orders'].items():
        x = rows[no]
        eq(f'{no} 收入', bv.v(RB.ODD, f'{C["revP"]}{x}'), e['rev'])
        eq(f'{no} 毛利', bv.v(RB.ODD, f'{C["gpP"]}{x}'), e['gp'])
        eq(f'{no} 欠款', bv.v(RB.ODD, f'{C["arE"]}{x}'), e['ar'])
        eq(f'{no} 预收', bv.v(RB.ODD, f'{C["avE"]}{x}'), e['av'])
    L = RB.ROWS['lr']
    eq('销售收入', bv.v(RB.LR, f'B{L["rev"]}'), ex['home']['rev'])
    eq('销售成本', bv.v(RB.LR, f'B{L["cost"]}'), ex['home']['cost'])
    eq('毛利', bv.v(RB.LR, f'B{L["gp"]}'), ex['home']['gp'])
    exp = sum(bv.v(RB.LR, f'B{L[k]}') for k in ('tax', 'sell', 'adm', 'fin'))
    eq('经营费用', exp, ex['home']['exp'])
    eq('营业利润', bv.v(RB.LR, f'B{L["oper"]}'), ex['home']['oper'])
    for i in range(1, 13):
        col_ = chr(ord('C') + i)
        eq(f'{i}月 收入', bv.v(RB.LR, f'{col_}{L["rev"]}'), ex['month'][i]['rev'])
        eq(f'{i}月 毛利', bv.v(RB.LR, f'{col_}{L["gp"]}'), ex['month'][i]['gp'])
        eq(f'{i}月 营业利润', bv.v(RB.LR, f'{col_}{L["oper"]}'), ex['month'][i]['oper'])
    B_ = RB.ROWS['bs']['rows']
    eq('资金余额', bv.v(RB.ZCB, f'B{B_["货币资金（各账户）"]}'), ex['bal']['cash'])
    eq('库存', bv.v(RB.ZCB, f'B{B_["存货（各品牌库存）"]}'), ex['bal']['stock'])
    eq('客户还欠', bv.v(RB.ZCB, f'B{B_["应收账款—客户（交了货还没收的）"]}'), ex['bal']['ar'])
    eq('预收', bv.v(RB.ZCB, f'B{B_["预收账款—客户（订金、付了还没交货的）"]}'), ex['bal']['av'])
    eq('欠供应商', bv.v(RB.ZCB, f'B{B_["应付账款（欠供应商的货款）"]}'), ex['bal']['ap'])
    eq('预付', bv.v(RB.ZCB, f'B{B_["预付账款（预付给供应商的）"]}'), ex['bal']['pre'])
    eq('资产负债表核对 期末', bv.v(RB.ZCB, f'B{RB.ROWS["bs"]["chk"]}'), 0)
    eq('资产负债表核对 年初', bv.v(RB.ZCB, f'C{RB.ROWS["bs"]["chk"]}'), 0)
    # 未交货金额、订单未收款 (首页 of the reference): from the order sheet
    tail = sum(bv.v(RB.ODD, f'{C["tail"]}{x}') for x in rows.values() if bv.v(RB.ODD, f'{C["tail"]}{x}') > 0)
    eq('订单未收款（尾款）', tail, ex['bal']['unpaid'])
    und = sum(bv.v(RB.ODD, f'{C["cE"]}{x}') - bv.v(RB.ODD, f'{C["dE"]}{x}') for x in rows.values())
    eq('未交货金额', und, ex['bal']['undeliv'])
    # accounts
    zr = {bv.v(RB.ZJH, f'A{r}'): r for r in range(RB.ROWS['zjh']['first'], RB.ROWS['zjh']['total'])}
    for a, want in ex['acc'].items():
        eq(f'账户 {a}', bv.v(RB.ZJH, f'H{zr[a]}'), want)
    eq('资金合计', bv.v(RB.ZJH, f'H{RB.ROWS["zjh"]["total"]}'), ex['bal']['cash'])
    # suppliers: 期末欠款
    gr = {}
    for r in range(RB.ROWS['gyw']['first'], RB.ROWS['gyw']['first'] + 40):
        nm_ = bv.v(RB.GYW, f'A{r}')
        if nm_:
            gr[nm_] = r
    for u, want in ex['sup'].items():
        eq(f'供应商 {u}', bv.v(RB.GYW, f'H{gr[u]}'), want)
    # brand stock
    for b in range(1, LD.NB + 1):
        nm_ = bv.v(RB.KCZ, f'A{4 + b}')
        if nm_ in ex['stock']:
            eq(f'库存 {nm_}', bv.v(RB.KCZ, f'H{4 + b}'), ex['stock'][nm_])
    # shops: revenue, gross, direct expenses
    for s in range(1, LD.NS + 1):
        nm_ = bv.v(RB.DPL, f'A{4 + s}')
        if nm_ in ex['shop']:
            e = ex['shop'][nm_]
            eq(f'{nm_} 收入', bv.v(RB.DPL, f'B{4 + s}'), e['rev'])
            eq(f'{nm_} 毛利', bv.v(RB.DPL, f'D{4 + s}'), e['gp'])
            eq(f'{nm_} 本店费用', bv.v(RB.DPL, f'F{4 + s}'), e['exp'])
    for b in range(1, LD.NB + 1):
        nm_ = bv.v(RB.PPL, f'A{4 + b}')
        if nm_ in ex['brand']:
            e = ex['brand'][nm_]
            eq(f'{nm_} 收入', bv.v(RB.PPL, f'B{4 + b}'), e['rev'])
            eq(f'{nm_} 毛利', bv.v(RB.PPL, f'D{4 + b}'), e['gp'])
    r0 = RB.ROWS['jcl']['pos']['GP'][0]
    shops = {bv.v(RB.JCL, f'{chr(ord("B") + s - 1)}{r0 - 1}'): chr(ord('B') + s - 1) for s in range(1, LD.NS + 1)}
    for (shop, brand), want in ex['cross_gp'].items():
        rr = next(r0 + b - 1 for b in range(1, LD.NB + 1) if bv.v(RB.JCL, f'A{r0 + b - 1}') == brand)
        eq(f'交叉毛利 {shop}×{brand}', bv.v(RB.JCL, f'{shops[shop]}{rr}'), want)
    # every check on the 首页 and the profit tie-outs
    for k in ('dpl', 'ppl'):
        eq(f'{k} 核对', bv.v(RB.DPL if k == 'dpl' else RB.PPL, f'I{RB.ROWS[k]["chk"]}'), 0)
    from openpyxl.utils import get_column_letter as CL
    eq('交叉 核对', bv.v(RB.JCL, f'{CL(3 + LD.NS)}{RB.ROWS["jcl"]["chk"]}'), 0)
    return bad


def main():
    ref, recalc_py, work = sys.argv[1:4]
    os.makedirs(work, exist_ok=True)
    book, ex = REF.load(ref)
    path = os.path.join(work, f'ref30_{LW.VER}.xlsx')
    build_merged(book, path, home={'B4': 2026, 'D4': 1, 'F4': 12})
    res = recalc(path, recalc_py)
    print('recalc', res.get('status'), 'errors', res.get('total_errors'), 'formulas', res.get('total_formulas'))
    if res.get('total_errors'):
        print(json.dumps(res.get('error_summary'), ensure_ascii=False)[:3000])
    bv = Book(path)
    n = [0]
    bad = check_ref(bv, ex, LW.VER, n)
    for b in bad[:80]:
        print('  不对', b)
    print(f'{LW.VER_NAME}: {n[0]} 项，不对 {len(bad)} 项')
    return 1 if bad or res.get('total_errors') else 0


if __name__ == '__main__':
    sys.exit(main())
