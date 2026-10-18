"""Real-data demo of the A078 books, taken from the uploaded samples:
  汽修 — the three system exports of October 2026 pasted as they are (维修清单汇总表, 入库明细表, 维修领料统计表)
         plus the one receipt of the 维修结算收款 export that belongs to an imported document;
  租车 — the December 2025 cash journal (现金, 信用卡 昆华夏1205, 工商, 农行 个人支付, 建行对公), loans, prepaid rent.
The pair gets an extra 示范核对 sheet comparing the totals of the original sheets with the new books.
usage: demo78.py <folder with the three uploads> <outdir> <recalc.py>"""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from common import *
from layout78 import *
from build78 import recalc_merged, write_pair
import report78 as RP

D = dt.date
QX_FILE, ZC_FILE = '汽修系统导出', '物业租金表_租车日记账'
DEMO_ENTRY, DEMO_REPORT = 'A078-1_录入本_示范.xlsx', 'A078-2_报表本_示范.xlsx'
HOME = {'B4': '汽修', 'D4': 2026, 'F4': 10}


def find(folder, key):
    for f in sorted(os.listdir(folder)):
        if f.endswith('.xlsx'):
            wb = load_workbook(os.path.join(folder, f), read_only=True)
            names = wb.sheetnames
            wb.close()
            if key == QX_FILE and '维修清单汇总表' in names:
                return os.path.join(folder, f)
            if key == ZC_FILE and any('租车' in n for n in names):
                return os.path.join(folder, f)
    raise FileNotFoundError(key)


def read_rows(path, sheet):
    wb = load_workbook(path, read_only=True, data_only=True)
    rows = [list(r[:26]) for r in wb[sheet].iter_rows(values_only=True)]
    wb.close()
    while rows and not any(v is not None for v in rows[-1]):
        rows.pop()
    return rows


def as_date(v):
    return v.date() if isinstance(v, dt.datetime) else v


class Sample:
    def __init__(self, folder):
        qx = find(folder, QX_FILE)
        self.xs = read_rows(qx, '维修清单汇总表')
        self.cg = read_rows(qx, '入库明细表')
        self.ll = read_rows(qx, '维修领料统计表')
        self.receipts = read_rows(qx, '维修结算收款')
        zc = find(folder, ZC_FILE)
        wb = load_workbook(zc, read_only=True, data_only=True)
        sheet = [n for n in wb.sheetnames if '租车' in n][0]
        self.zc = [list(r[:14]) for r in wb[sheet].iter_rows(values_only=True)]
        wb.close()
        # figures of the original sheets
        tot = [r for r in self.xs if r[0] == '合计:'][0]
        self.xs_total, self.xs_labor, self.xs_parts = tot[23], tot[11], tot[18]
        det = [r for r in self.xs if isinstance(r[3], str) and r[3].startswith('A') and r[3] != '单号']
        self.docs = {r[3] for r in det}
        unfinished = [r for r in det if r[2] is None]
        self.unf_docs = sorted({r[3] for r in unfinished})
        self.unf_total = round(sum(r[23] or 0 for r in unfinished), 2)
        self.unf_labor = round(sum(r[11] or 0 for r in unfinished), 2)
        self.unf_parts = round(sum(r[18] or 0 for r in unfinished), 2)
        self.cg_total = round(sum((r[19] or 0) + (r[21] or 0) for r in self.cg if isinstance(r[2], dt.datetime) and r[0]), 2)
        llt = [r for r in self.ll if r[1] == '合计:'][0]
        self.ll_total = llt[14]
        self.ll_zero = sum(1 for r in self.ll if isinstance(r[1], dt.datetime) and not r[14])
        hdr = [r for r in self.zc if r[2] == '序号'][0]
        self.zc_rows = [r for r in self.zc if isinstance(r[2], int)]
        self.zc_in = round(sum(r[6] or 0 for r in self.zc_rows), 2)
        self.zc_out = round(sum(r[7] or 0 for r in self.zc_rows), 2)


CUST = '帝豪租车客户'
ACCOUNT_MAP = {'现金': '租车现金', '信用卡': '昆华夏1205', '工商': '工商银行', '农行': '农行', '建行对公': '租车建行对公'}


def journal_rows(sm):
    """map the 租车 日记账 to the new journal (date, account, inc, out, nature, co, cat, party, proj, memo, note)."""
    out = []
    for r in sm.zc_rows:
        _a, _b, seq, d, voucher, memo, inc, outv, bal, acct, party, ok, note = r[:13]
        d = as_date(d)
        acc = ACCOUNT_MAP[acct]
        row = dict(date=d, acct=acc, inc=inc, out=outv, co='租车', memo=memo, note=note, voucher=voucher)
        if '收到物业' in memo:
            # 物业 hands cash to 租车: a transfer between the two companies' accounts keeps both companies' books balanced
            row.update(nature='账户互转', peer='物业现金', note=f'原表对方单位「{party}」；物业那边从哪个账户出的请按实际改')
        elif '车险' in memo:
            plate = memo[memo.index('粤'):memo.index('粤') + 7]
            row.update(nature='费用支出', cat='车辆保险', party='人保财险', proj=plate)
        elif '埃安车贷' in memo:
            row.update(nature='还贷款', proj='埃安车贷')
        elif '小鹏车贷' in memo:
            if d.year == 2026 and d.month == 12:
                row['note'] = f'原表日期 {d}，前后都是 2025-12，应是 2025-12-15；{note or ""}'
                d = D(2025, 12, 15)
                row['date'] = d
            row.update(nature='还贷款', proj='小鹏车贷')
        elif '租车款' in memo:
            row.update(nature='收回应收', party=CUST, proj='粤A8461')
        elif '工资' in memo:
            row.update(nature='费用支出', cat='工资')
        else:
            raise ValueError(memo)
        out.append(row)
    return out


def fill_factory(sm):
    def fill(wb):
        q = wb[QC]
        q[QC_DATE] = D(2025, 12, 1)
        q['F3'] = '示范：租车日记账从 2025-12 开始，汽修样本是 2026-10'
        # opening 往来: 日记账写「收到物业：还款」 → 开账时物业欠租车（示范假设）
        amt = round(sum(r[6] or 0 for r in sm.zc_rows if '收到物业' in (r[5] or '')), 2)
        q[f'I{Q0}'], q[f'J{Q0}'], q[f'K{Q0}'] = '物业', '租车', amt
        q[f'L{Q0}'] = '示范假设：日记账写「收到物业：还款」，所以开账时物业欠租车这么多'
        # parties
        wl = wb[WL]
        last = next(r for r in range(R0, WL1 + 1) if wl[f'A{r}'].value is None)
        for i, (n, t, co, st, nt) in enumerate([(CUST, '租车客户', '租车', '现结', '租车日记账：帝豪A8461 的租车客户，原表名字打码「***公司」（* 是通配符，不能用在名称里）')]):
            for c, v in zip('ABCDI', (n, t, co, st, nt)):
                if v is not None:
                    wl[f'{c}{last + i}'] = v
        # 汽修 imports: whole sheets as they are, one 批次 label
        for sheet, rows in ((XS, sm.xs), (CG, sm.cg), (LL, sm.ll)):
            ws = wb[sheet]
            for i, row in enumerate(rows):
                for j, v in enumerate(row):
                    if v is not None:
                        ws.cell(R0 + i, 1 + j, v)
            ws[f'AA{R0}'] = '2026-10样本'
        # journal
        zj = wb[ZJ]
        rows = journal_rows(sm)
        r0 = R0
        for i, x in enumerate(rows):
            r = r0 + i
            for k in ('date', 'acct', 'inc', 'out', 'nature', 'co', 'cat', 'party', 'proj', 'peer', 'memo', 'note', 'voucher'):
                if x.get(k) is not None:
                    zj[f'{ZJc[k]}{r}'] = x[k]
        r = r0 + len(rows)
        # the one 维修结算收款 receipt that belongs to an imported repair document
        for rec in sm.receipts:
            if rec[10] in sm.docs:
                zj[f'A{r}'] = as_date(rec[4]); zj[f'C{r}'] = '财务手机微信'; zj[f'D{r}'] = rec[15]
                zj[f'F{r}'] = '收回应收'; zj[f'G{r}'] = '汽修'; zj[f'I{r}'] = '散客'
                if rec[14]:
                    zj[f'P{r}'] = rec[14]
                zj[f'M{r}'] = f'维修结算收款 {rec[1]}（结算单 {rec[10]}，车牌 {rec[3]}）'
                zj[f'N{r}'] = rec[8]
                r += 1
        # vehicles (purchase date / cost unknown → mom fills)
        cl = wb[CL]
        for i, (plate, model) in enumerate([('粤U8124', None), ('粤A8461', '帝豪'), ('粤V8384', None)]):
            cl[f'A{R0 + i}'], cl[f'C{R0 + i}'] = plate, '租车'
            if model:
                cl[f'B{R0 + i}'] = model
            cl[f'N{R0 + i}'] = '租车日记账出现的车；购买日期、原值、保险年检到期请补'
        # loans: principal / rate unknown → 0 interest, principal = 36 installments (示范估算)
        dk = wb[DK]
        loans = [('埃安车贷', 1820.75, 36, D(2025, 3, 13), 9), ('小鹏车贷', 1475, 36, D(2024, 1, 15), 23)]
        for i, (lid, pay, n, first, paid0) in enumerate(loans):
            r = R0 + i
            for c, v in zip('ABCEGHIJKM', (lid, '租车', '金融机构（车贷）', round(pay * n, 2), n, first, '等额本息', pay, '期初已有', paid0)):
                dk[f'{c}{r}'] = v
            dk[f'N{r}'] = f'示范估算：日记账第 {paid0 + 1}/{n} 期每期 {pay}；本金、年利率、首期日期请按贷款合同改'
        # 帝豪A8461 rented to ***公司 2026-01..03, paid 6000 in advance (日记账「26-1月至3月份」)
        ht = wb[HT]
        for c, v in zip('ABCDEFGHIN', ('ZC-帝豪-2601', '租车', '出租', '粤A8461', CUST, D(2026, 1, 1), D(2026, 3, 31), 2000, '季',
                                       '按日记账「帝豪A8461租车款（26-1月至3月份）6000」推算：每月 2000')):
            ht[f'{c}{R0}'] = v
        sf = wb[SF]
        for i, m in enumerate((1, 2, 3)):
            sf[f'A{R0 + i}'] = D(2026, m, 1); sf[f'B{R0 + i}'] = 'ZC-帝豪-2601'; sf[f'K{R0 + i}'] = '月租（2025-12 已预收）'
    return fill


def extra_factory(sm):
    def extra(wb, ext):
        r = RP.R(ext)
        ws = wb.create_sheet('示范核对', 1)
        ws.sheet_properties.tabColor = TAB_ORANGE
        title(ws, f'{CO} 示范核对：样本原表的合计 vs 新帐套算出来的', 'E')
        note(ws, '汽修：三张系统导出原样粘进录入本的导入表（标题、表头、合计行一起粘）。租车：2025 年 12 月资金日记账 10 笔按业务性质记进资金流水。'
                 '「原表」是样本表上的合计，「新帐套」是两本连动算出来的，差额都有原因（看说明）。', 'E', height=48)
        widths(ws, {'A': 40, 'B': 14, 'C': 14, 'D': 12, 'E': 70})
        heads(ws, 4, 'A', ['项目', '原表', '新帐套', '差额', '说明'])
        xs = lambda k: r.c(XS, XSc[k], R0, XS1)
        cg = lambda k: r.c(CG, CGc[k], R0, CG1)
        ll = lambda k: r.c(LL, LLc[k], R0, LL1)
        zj = lambda k: r.c(ZJ, ZJc[k], R0, ZJ1)
        sf = lambda k: r.c(SF, SFc[k], R0, SF1)
        qb = lambda k: r.c(QC, QBc[k], Q0, QB1)
        unf = '、'.join(sm.unf_docs)
        wl = lambda a, b: (f'SUMIFS({zj("wamt")},{zj("debtor")},"{a}",{zj("creditor")},"{b}")'
                           f'-SUMIFS({zj("wamt")},{zj("debtor")},"{b}",{zj("creditor")},"{a}")')
        rows = [
            ('汽修 维修清单汇总表 合计金额', sm.xs_total, f'=SUMIFS({xs("total")},{xs("counted")},1)',
             f'差额＝还没完工的单 {unf}（没有完工日期）{sm.unf_total:,.2f}：先不算，完工后再导入会自动算进去'),
            ('　其中 工时费（折后）', sm.xs_labor, f'=SUMIFS({xs("labor")},{xs("counted")},1)', f'未完工单的工时 {sm.unf_labor:,.2f}'),
            ('　其中 配件费', sm.xs_parts, f'=SUMIFS({xs("parts")},{xs("counted")},1)', f'未完工单的配件 {sm.unf_parts:,.2f}'),
            ('汽修 入库明细表 含税金额＋运费', sm.cg_total, f'=SUMIFS({cg("amt")},{cg("counted")},1)', '全部记应付（供应商现结的，付款时记支付应付就清了）'),
            ('汽修 维修领料统计表 总成本', sm.ll_total, f'=SUMIFS({ll("cost")},{ll("counted")},1)',
             f'其中 {sm.ll_zero} 行成本是 0（系统没成本价，例如旧电池回收、编程），这些的毛利偏高'),
            ('租车 日记账 总收入', sm.zc_in, f'=SUMIFS({zj("inc")},{zj("cou")},"租车")', ''),
            ('租车 日记账 总支出', sm.zc_out, f'=SUMIFS({zj("out")},{zj("cou")},"租车")', ''),
            ('租车 日记账 结余', round(sm.zc_in - sm.zc_out, 2), '=C10-C11', '原表把现金、信用卡、工商、农行（老板个人卡）、建行对公混成一个余额；新帐套每个账户分开（看资金收支）'),
            ('信用卡 昆华夏1205 欠款（替租车付三台车车险）', 11666.83,
             f'=SUMIFS({zj("out")},{zj("acct")},"昆华夏1205")-SUMIFS({zj("inc")},{zj("acct")},"昆华夏1205")', '持卡人「昆」的卡，所以也是租车欠昆'),
            ('往来：租车欠昆', 11666.83, f'={wl("租车", "昆")}', '资金流水自动记（个人信用卡替公司付）'),
            ('往来：租车欠老板A（农行 个人支付/未报销）', 1475, f'={wl("租车", "老板A")}', '「农行」归属人是老板A（请改成真实姓名），自动记成租车欠他'),
            ('往来：物业欠租车', 0, f'=SUMIFS({qb("amt")},{qb("debtor")},"物业",{qb("creditor")},"租车")+{wl("物业", "租车")}',
             '示范假设开账时物业欠租车 11,666.83；三笔「收到物业还款」记成物业现金→租车现金的账户互转，还完是 0（物业现金没有期初，所以显示负数）'),
            ('帝豪A8461 预收租车款（2025-12 月底）', 6000,
             f'=SUMIFS({zj("inc")},{zj("party")},"帝豪租车客户",{zj("nature")},"收回应收",{zj("ym")},"<="&202512)-SUMIFS({sf("total")},{sf("party")},"帝豪租车客户",{sf("ym")},"<="&202512)',
             '12 月收的是 1～3 月的租金：资产负债表显示成预收账款'),
            ('帝豪A8461 预收租车款（2026-03 月底）', 0,
             f'=SUMIFS({zj("inc")},{zj("party")},"帝豪租车客户",{zj("nature")},"收回应收",{zj("ym")},"<="&202603)-SUMIFS({sf("total")},{sf("party")},"帝豪租车客户",{sf("ym")},"<="&202603)',
             '1～3 月每月收费账单 2000，冲完就是 0'),
        ]
        bsr = RP.ROWS['bs']['核对：资产－负债－权益（应为 0）']
        for j in range(RP.NSLOT):
            rows.append((f'资产负债表核对（{["汽修", "物业", "租车"][j]}，首页月份）', 0, f"='{RP.BS}'!{L(2 + j)}{bsr}", '应为 0'))
        for i, (lab, old, f, desc) in enumerate(rows):
            row = 5 + i
            plain(ws, row, 'A', lab)
            plain(ws, row, 'B', old, MONEY)
            auto(ws, row, 'C', f, MONEY)
            auto(ws, row, 'D', f'=ROUND(B{row}-C{row},2)', MONEY)
            plain(ws, row, 'E', desc, wrap=True)
        cf_bad(ws, f'D5:D{4 + len(rows)}', 'D5<>0')
        return ['示范核对']
    return extra


def main(folder, outdir, recalc):
    os.makedirs(outdir, exist_ok=True)
    sm = Sample(folder)
    t0 = time.time()
    merged = os.path.join(outdir, '_merged_demo.xlsx')
    fill, extra = fill_factory(sm), extra_factory(sm)
    info = recalc_merged(merged, recalc, fill=fill, home=HOME, extra=extra)
    print('recalc', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary'), round(time.time() - t0), 's')
    src = load_workbook(merged, data_only=True)
    ws = src['示范核对']
    for row in ws.iter_rows(min_row=5, max_row=ws.max_row, max_col=5, values_only=True):
        if row[0]:
            print(f'  {row[0]}: 原表 {row[1]} | 新帐套 {row[2]} | 差 {row[3]}')
    zj = src[ZJ]
    for r in range(R0, R0 + 15):
        if zj[f'{ZJc["tip"]}{r}'].value:
            print('  journal tip', r, zj[f'{ZJc["tip"]}{r}'].value)
    for sheet, c in ((XS, XSc), (CG, CGc), (LL, LLc)):
        ws = src[sheet]
        tips = {}
        for r in range(R0, R0 + 200):
            t = ws[f'{c["tip"]}{r}'].value
            if t:
                tips[t] = tips.get(t, 0) + 1
        print(' ', sheet, ws['AB1'].value, tips)
    e, rp, st, st2 = write_pair(outdir, src, fill=fill, home=HOME, entry_name=DEMO_ENTRY, report_name=DEMO_REPORT, extra=extra)
    print('written', os.path.getsize(e), os.path.getsize(rp), round(time.time() - t0), 's')


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2], sys.argv[3])
