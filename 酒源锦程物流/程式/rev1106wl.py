"""rev1106wl.py <她的录入本> <她的报表本> <输出资料夹> <xlsx skill 的 recalc.py>
2026-11-06 那次修改（只适用那次上传：行号、文字、下拉清单都有 assert 检查）。录入本直接改她传来的那一本（她的资料、格式、筛选、
批注都保留）；报表本用程式重新产生（选项照她的：首页公司、运费结算单的日期和客户、应付对账单的日期；应付对账单的单位改选贵州零悟贸易有限公司）。
  1. 运费结算单照她原来的格式（表头、表尾）；托运方只显示客户名称，车牌、公司、开票金额和提示搬到右边（不印出来）。
  2. 司机工资年度汇总（新的一张）：1～12 月在同一页。
  3. 资金台帐第 2 行：看得见的账户和它的结余。
  4. 下拉清单：运费明细「客户」、资金台帐「客户」→ 客户；司机费用「未付给谁」、资金台帐「供应商／收款单位」→ 供应商和其他
     （从【基础资料】⑥往来单位排出来，新加的自动出现）。
  5. 司机费用「未付给谁」13 格是「贵州零悟贸易有限公司，」（她自己设的下拉清单多了一个全形逗号，跟⑥往来单位对不上）→ 去掉逗号，
     应付对账单就列得出来。
  另外：运费明细「线路行」的公式在 WPS 算错（SUMPRODUCT(MAX(…)) 里的 SEARCH 只取同一行那一格），改成 LOOKUP(2,1/(…),线路序)。
合并验算：她的录入本（改过的）＋报表本（本地参照）一起用 LibreOffice 算，0 个公式错误；录入本每个算出来的数跟她上传时 WPS 算的比，
只有贵州零悟那 13 行和⑥往来单位、首页里跟它有关的数不一样。"""
import datetime
import os
import sys
import time
import warnings

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
warnings.filterwarnings('ignore')
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.external_link.external import ExternalLink, ExternalBook, ExternalSheetNames
from openpyxl.packaging.relationship import Relationship
from openpyxl.utils import column_index_from_string as CI
import entrywl
import guidewl
from common import head
from layoutwl import *
from reportwl import build_report
from rbasewl import REPORT_SHEETS, PRINT, HOME, JSD, YFD
from buildwl import run_recalc, write_print_areas, calc_settings
from inject import inject
from shared import share

PAYEE = '贵州零悟贸易有限公司'
COMMA_ROWS = [97, 98, 99, 100, 101, 102, 117, 152, 153, 154, 161, 163, 164]
# 她的报表本里选的（2026-11-06 上传）；应付对账单改选贵州零悟（她说选它没有明细）
SELECT = {HOME: {'F4': '锦程物流'},
          JSD: {'H2': '泸州济垄'},
          YFD: {'B2': PAYEE}}
GUIDE_OLD = {
    17: '⑥往来单位：客户、修理厂等供应商、老板等其他。名称要跟各表写的一字不差，不然红字。右边自动算应收、应付、回扣未付。',
    29: '所有账户的收付混在一起记，一行一笔：日期、摘要、账户、收入或支出；「结余」是这个账户记到这一行的余额。',
    42: ('首页（选年份、月份、公司）、运费结算单（原来的格式，最多 150 条，合计和签字跟在最后一条下面）、运费结算表（每个客户）、应付对账单（修理厂等）、'
         '月度汇总表、单车月度汇总表（锦程两台车：首页公司选锦程物流）、司机工资汇总、月度利润表、年度利润表。'),
}
GUIDE_NEW = {17: guidewl.G_PARTY, 29: guidewl.G_ZJ1, 42: guidewl.G_REPORTS}


def old_route(r):
    c = lambda k: f'{YSc[k]}{r}'
    return (f'=IF({c("ok")}=0,0,SUMPRODUCT(MAX((线路有效=1)*(((线路终点="")+ISNUMBER(SEARCH(线路终点,TRIM({c("dst")}&""))))>0)'
            f'*(((线路起点="")+ISNUMBER(SEARCH(线路起点,TRIM({c("src")}&""))))>0)'
            f'*(((线路客户="")+(线路客户=TRIM({c("cus")}&"")))>0)*(线路起用<=N({c("du")}))*线路序)))')


def fix_entry(wb):
    ys_, fy, zj, jc, sm = wb[YS], wb[FY], wb[ZJ], wb[JC], wb[SM]
    # 0. 线路运价的公式：WPS 算 SUMPRODUCT(MAX(…SEARCH(线路终点,…)…)) 跟 Excel、LibreOffice 不一样，改成 LOOKUP(2,1/(…),线路序)
    col_r = YSc['route_i']
    for r in range(R0, YS1 + 1):
        f = ys_[f'{col_r}{r}'].value
        assert f == old_route(r), (r, f)
        ys_[f'{col_r}{r}'].value = entrywl.route_formula(r)
    # 5. 「贵州零悟贸易有限公司，」→ 去掉全形逗号
    col = FYc['payee']
    found = [r for r in range(R0, FY1 + 1) if isinstance(fy[f'{col}{r}'].value, str) and fy[f'{col}{r}'].value.strip().endswith('，')]
    assert found == COMMA_ROWS, found
    for r in found:
        assert fy[f'{col}{r}'].value == PAYEE + '，', fy[f'{col}{r}'].value
        fy[f'{col}{r}'].value = PAYEE
    assert jc[f'{DWc["name"]}16'].value == PAYEE and jc[f'{DWc["type"]}16'].value == '供应商'

    # 4. 下拉清单：她设的两个换成从⑥往来单位排出来的；资金台帐的客户、供应商也加上
    def drop(ws, sqref, f1):
        dvs = [d for d in ws.data_validations.dataValidation if str(d.sqref) == sqref]
        assert len(dvs) == 1 and dvs[0].formula1 == f1, [(str(d.sqref), d.formula1) for d in ws.data_validations.dataValidation]
        ws.data_validations.dataValidation.remove(dvs[0])
    drop(ys_, f'{YSc["cus"]}4:{YSc["cus"]}1048576', '基础资料!$BF$5:$BF$56')
    drop(fy, f'{col}4:{col}1048576', f'"{PAYEE}，"')
    for ws, c in ((ys_, YSc['cus']), (fy, col), (zj, ZJc['cus']), (zj, ZJc['sup'])):
        ci = CI(c)
        assert not any(rg.min_col <= ci <= rg.max_col for d in ws.data_validations.dataValidation for rg in d.sqref.ranges), (ws.title, c)
    entrywl.dv(ys_, '=L_客户', f'{YSc["cus"]}{R0}:{YSc["cus"]}{YS1}', msg=entrywl.MSG_PARTY)
    entrywl.dv(fy, '=L_供应商', f'{col}{R0}:{col}{FY1}', msg=entrywl.MSG_PARTY)
    entrywl.dv(zj, '=L_客户', f'{ZJc["cus"]}{R0}:{ZJc["cus"]}{ZJ1}', msg=entrywl.MSG_PARTY)
    entrywl.dv(zj, '=L_供应商', f'{ZJc["sup"]}{R0}:{ZJc["sup"]}{ZJ1}', msg=entrywl.MSG_PARTY)
    for k in ('cus_n', 'cus_list', 'sup_n', 'sup_list'):
        assert all(jc[f'{JHc[k]}{r}'].value is None for r in range(1, DW1 + 1)), k
    entrywl.party_lists(jc)
    for k, v in entrywl.PARTY_NAMES.items():
        assert k not in wb.defined_names, k
        wb.defined_names[k] = DefinedName(k, attr_text=v)

    # 3. 资金台帐第 2 行的结余
    assert zj.max_column == CI(ZJc['err']), zj.max_column
    assert zj[f'{ZJc["acct"]}2'].value is None and zj[f'{ZJc["bal"]}2'].value is None
    assert [zj[f'{c}2'].value for c in 'EF'] == ['=SUBTOTAL(109,E4:E5003)', '=SUBTOTAL(109,F4:F5003)']
    head(zj, 3, ZJc['vis'], '看得见（筛选）', helper=True)
    zj.column_dimensions[ZJc['vis']].width = 8
    zj.column_dimensions[ZJc['vis']].hidden = True
    entrywl.zj_balance(zj)

    # 使用说明（她改过的几行不动，只改这三行）
    for r, old in GUIDE_OLD.items():
        assert sm[f'B{r}'].value == old, (r, sm[f'B{r}'].value)
        sm[f'B{r}'].value = GUIDE_NEW[r]
        sm.row_dimensions[r].height = 15 * max(1, (len(GUIDE_NEW[r]) + 69) // 70)


def her_selections(report_path):
    """the selector cells of her report book (首页, 运费结算单, 应付对账单)"""
    wb = load_workbook(report_path)
    sel = {HOME: {c: wb[HOME][c].value for c in ('B4', 'D4', 'F4')},
           JSD: {c: wb[JSD][c].value for c in ('B2', 'E2', 'H2', 'B3', 'E3', 'H3', 'J3')},
           YFD: {c: wb[YFD][c].value for c in ('B2', 'E2', 'G2')}}
    return sel


def fill_report_from(sel):
    """her selections on the new layout: 运费结算单 车牌 B3→Q3, 公司 E3→Q4, 上期开票 H3→Q5, 本期开票 J3→Q6"""
    moved = {'B3': 'Q3', 'E3': 'Q4', 'H3': 'Q5', 'J3': 'Q6'}

    def f(wb):
        for sh, cells in sel.items():
            for c, v in cells.items():
                if v is None:
                    continue
                c2 = moved.get(c, c) if sh == JSD else c
                wb[sh][c2] = v
        for sh, cells in SELECT.items():
            for c, v in cells.items():
                wb[sh][c] = v
    return f


def cached(path):
    """values WPS computed when she saved (formula cells only), per entry sheet"""
    wbf = load_workbook(path, read_only=True)
    wbv = load_workbook(path, read_only=True, data_only=True)
    out = {}
    for sh in (YS, FY, ZJ, GZB, JC):
        d = {}
        for rf, rv in zip(wbf[sh].iter_rows(), wbv[sh].iter_rows()):
            for cf, cv in zip(rf, rv):
                if isinstance(cf.value, str) and cf.value.startswith('='):
                    d[cf.coordinate] = cv.value
        out[sh] = d
    return out


def _norm(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, bool):
        return int(v)
    return '' if v is None else v


def same(a, b):
    a, b = _norm(a), _norm(b)
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 0.005
    if isinstance(a, datetime.date) and isinstance(b, (int, float)) or isinstance(b, datetime.date) and isinstance(a, (int, float)):
        d, n = (a, b) if isinstance(a, datetime.date) else (b, a)
        return (d - datetime.date(1899, 12, 30)).days == int(n)
    return a == b


def main(her_entry, her_report, outdir, recalc):
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    sel = her_selections(her_report)
    print('她的选项：', sel)
    fill_report = fill_report_from(sel)
    before = cached(her_entry)
    print('读了她的录入本', round(time.time() - t0), 's')

    # ---- merged copy: her (fixed) entry sheets + report sheets with local refs, recalculated in LibreOffice
    merged = os.path.join(outdir, '_merged_recalc.xlsx')
    wb = load_workbook(her_entry)
    fix_entry(wb)
    build_report(wb, ext=False)
    fill_report(wb)
    for ws in wb.worksheets:
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    wb.save(merged)
    print('合并档存好', round(time.time() - t0), 's')
    info = run_recalc(merged, recalc)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'))
    src = load_workbook(merged, data_only=True)

    # ---- the entry book's numbers against what WPS had (only the 贵州零悟 rows and what follows from them may change)
    diff = {}
    for sh, d in before.items():
        ws = src[sh]
        for ref, v in d.items():
            w = ws[ref].value
            if not same(v, w):
                diff.setdefault(sh, []).append((ref, v, w))
    for sh, lst in diff.items():
        print(f'  跟她上传时算的不一样 {sh}: {len(lst)} 格', lst[:12])
    # the trips whose default price / rebate changed (WPS had matched the wrong 线路运价)
    ws = src[YS]
    keys = ('price', 'basis', 'wage', 'rbr', 'amt', 'rb')
    changed = sorted({int(ref[len(YSc[k]):]) for ref, v, w in diff.get(YS, []) for k in keys
                      if ref[:len(YSc[k])] == YSc[k] and ref[len(YSc[k]):].isdigit() and int(ref[len(YSc[k]):]) >= R0})
    print(f'  运费明细：WPS 带错线路运价的 {len(changed)} 趟（左边是她档里 WPS 算的，右边是改好的）')
    for r in changed:
        cell = lambda k: ws[f'{YSc[k]}{r}'].value
        old = {k: before[YS][f'{YSc[k]}{r}'] for k in keys if f'{YSc[k]}{r}' in before[YS]}      # only the default (formula) cells
        print(f'    第{r}行', cell('date'), cell('cus'), cell('src'), '→', cell('dst'), {k: (old[k], cell(k)) for k in old if not same(old[k], cell(k))})

    # ---- deliverables
    from layoutwl import ENTRY_FILE, REPORT_FILE
    entry_path = os.path.join(outdir, ENTRY_FILE)
    wb = load_workbook(her_entry)
    fix_entry(wb)
    calc_settings(wb)
    wb.save(entry_path)
    print('entry injected:', inject(entry_path, src, [n for n in wb.sheetnames]))
    share(entry_path)

    report_path = os.path.join(outdir, REPORT_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    build_report(wb, ext=True)
    fill_report(wb)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=ENTRY_FILE, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calc_settings(wb)
    wb.save(report_path)
    write_print_areas(report_path, PRINT)
    print('report injected:', inject(report_path, src, REPORT_SHEETS))
    share(report_path)
    print('sizes:', {os.path.basename(p): round(os.path.getsize(p) / 1e6, 1) for p in (entry_path, report_path)}, 'MB')
    print('done', round(time.time() - t0), 's')
    return info, src, diff


if __name__ == '__main__':
    main(*sys.argv[1:5])
