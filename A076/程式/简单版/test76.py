"""python3 test76.py <输出文件夹> big [账务行数 管家婆行数 博远行数] | edit <成品> | old <她的第二版录入本> <资料夹>"""
import datetime as dt, os, shutil, sys, time
from build76s import *
from check76 import compare
import build76s


def show(tag, p):
    n, bad, _ = compare(p); print(tag, f'{n:,} 项，不一样 {len(bad)}', bad[:6], flush=True); return not bad


def big(out, *size):
    from data76 import big as gen
    d = gen(*map(int, size)); print({k: len(v) for k, v in d.items()}, flush=True); os.makedirs(out + '/tmp', exist_ok=True); p = out + '/big.xlsx'
    make(p, d); finish(p, out + '/tmp'); show('大量资料', p)


def old(out, book, folder):
    d = read_data(folder); wb = load_workbook(book, read_only=True, data_only=True); os.makedirs(out + '/tmp', exist_ok=True)
    d[ZW] += [tuple(r[:7]) + ('炫舞数码',) for r in wb['粘贴_账务明细'].iter_rows(min_row=4, max_col=7, values_only=True) if r[1]]
    d[YX] += [r for r in wb['粘贴_营销活动'].iter_rows(min_row=4, max_col=12, values_only=True) if r[0]]; d[FW] += [r for r in wb['粘贴_服务费返还'].iter_rows(min_row=4, max_col=12, values_only=True) if r[0]]
    p = out + '/old.xlsx'; make(p, d); finish(p, out + '/tmp'); show('加上旧账 8～9 月', p)


def edit(out, src, part):
    from linktest import Office, _pv
    import uno
    os.makedirs(out, exist_ok=True); o = Office(); ok = True
    b = o.open(src); S = lambda n: b.Sheets.getByName(n); C = lambda n, a: S(n).getCellRangeByName(a)
    DT = lambda y, m, d: (dt.date(y, m, d) - dt.date(1899, 12, 30)).days + .5

    def rows(sh, at, data):
        ins = S(sh); w = len(data[0]); g = ins.getCellRangeByPosition(0, at - 1, w - 1, at - 2 + len(data)); g.setDataArray(tuple(tuple('' if v is None else v for v in r) for r in data))

    def blank(sh, k):       # 最后一行的下一行
        a = S(sh); r = 4
        cur = a.createCursor(); 
        vals = a.getCellRangeByName(f'{k}4:{k}{60000}').getDataArray()
        while vals[r - 4][0] != '': r += 1
        return r

    def save(tag):
        nonlocal ok
        b.calculate(); p = f'{out}/{part}_{tag}.xlsx'; b.storeToURL(uno.systemPathToFileUrl(p), (_pv('FilterName', 'Calc MS Excel 2007 XML'),)); ok &= show(tag, p)
    chk = lambda i: C(SZ, f'B{R_CHK+i}').String
    try:
        if part == 'rows':
            S(ZW).Rows.insertByIndex(9, 3); rows(ZW, 10, [('261201-111111111111111', DT(2026, 12, 9), 5000.0, 0.0, '交易收入', '-', '0010002|交易收入-订单收入', '聚星环'), ('', DT(2026, 12, 9), 0.0, -88.0, '其他', '-', '0040001|售后费用-小额打款', '炫舞数码'), ('', DT(2026, 11, 9), 66.0, 0.0, '其他', '-', '0130005|其他收入-申诉补回', '聚星环')])
            S(ZW).Rows.removeByIndex(3, 2); S(ZW).Rows.removeByIndex(400, 30)
            S(GJ).Rows.removeByIndex(3, 1); S(GJ).Rows.removeByIndex(100, 5); S(BY).Rows.removeByIndex(3, 4); S(YX).Rows.removeByIndex(5, 10); S(FW).Rows.removeByIndex(3, 1)
            S(GJ).Rows.insertByIndex(49, 1); rows(GJ, 50, [(1.0, '聚星环平台店铺', '2026-12-08 10:00:00', '销售-销售出库单', 'X1', '261201-111111111111111', '仓', '测试', 'S', 1.0, '台', 5000.0, 5000.0, 4800.0, 200.0)])
            b.calculate(); w = chk(4); a_ = chk(1); print('插行后没拉公式 →', w, '｜', a_); ok &= '没有核对公式' in w and '没有核对公式' in a_
            S(ZW).getCellRangeByName('I7:L10').fillAuto(uno.Enum('com.sun.star.sheet.FillDirection', 'TO_BOTTOM'), 1)
            S(GJ).getCellRangeByName('P49:P50').fillAuto(uno.Enum('com.sun.star.sheet.FillDirection', 'TO_BOTTOM'), 1)
            b.calculate(); print('拉好公式 →', chk(4), chk(1)); ok &= '✔' in chk(4) and '✔' in chk(1); save('插行删行')
            C(DZ, 'C4').String = '聚星环'; C(DZ, 'G4').Value = 12; C(DZ, 'I4').String = '已到账'; C(FD, 'C3').String = '全年'; save('选聚星环12月已到账_全年')
        elif part == 'paste':
            r = blank(ZW, 'G')
            rows(ZW, r, [('#支出合计：2笔-10元', '', '', '', '', '', '', ''), ('商户订单号', '发生时间', '收入金额（+元）', '支出金额（-元）', '账务类型', '备注', '业务描述', '')]); S(ZW).getCellRangeByName(f'G{r+1}').String = ''
            rows(ZW, r + 2, [('261230-222222222222222', DT(2027, 1, 5), 2000.0, 0.0, '交易收入', '-', '0010002|交易收入-订单收入', '新店A'), ('261230-222222222222222', DT(2027, 1, 5), 0.0, -12.0, '技术服务费', '-', '0030002|技术服务费-基础技术服务费', '新店A'),
                             ('', DT(2027, 1, 31) + .49, 0.0, -300.0, '其他', '-', '0060001|推广-新扣费', '新店A'), ('', DT(2027, 2, 1) - .5, 0.0, -7.0, '其他', '-', '0040002|售后费用-售后补偿消费者', '炫舞数码')])
            g = blank(GJ, 'B'); rows(GJ, g, [(1.0, '新店A平台店铺', '2026-12-30 10:00:00', '销售-销售出库单', 'X1', '261230-222222222222222', '仓', '测试', 'S', 1.0, '台', 2000.0, 2000.0, 1900.0, 100.0), (2.0, '新店A平台店铺', '2027-01-08 10:00:00', '销售-销售出库单', 'X2', '270108-333333333333333', '仓', '测试', 'S', 1.0, '台', 2500.0, 2500.0, 2400.0, 100.0),
                             (3.0, '线下客户', '2027-01-09 10:00:00', '销售-销售出库单', 'X3', '', '仓', '测试', 'S', 1.0, '台', 800.0, 800.0, 700.0, 100.0), ('合计：', '', '', '', '', '', '', '', '', 4.0, '', '', 5300.0, 5000.0, 300.0)])
            y = blank(BY, 'I'); rows(BY, y, [(1.0, 'S', '测试', '2027-01-10', 1.0, 3000.0, 3000.0, '总仓', '御飞电子999', '1', 'g', '2027-01-01', '', '2900', '270110-444444444444444', 'u', '', '2027-01-10 10:00:00'), ('', '合计: 1', '', '', '1', '', '3000.00', '', '', '', '', '', '', '2900.00', '', '', '', '')])
            b.calculate(); a, d, e = chk(1), chk(4), chk(6); print('没设店铺 →', a, '｜', d, '｜', e); ok &= '不在下面的店铺表' in a and '客户不在店铺表' in d and '没列出' in e
            C(SZ, f'A{S0+6}').String = '新店A'; C(SZ, f'B{S0+6}').String = '新店A平台店铺'; b.calculate(); print('设好店铺 →', chk(1), '｜', chk(4)); ok &= '✔' in chk(1) and '✔' in chk(4); save('新店_新扣费没设')
            C(SZ, f'A{C0+6}').String = '0060001'; C(SZ, f'B{C0+6}').String = '推广-新扣费'; b.calculate(); print('设好扣费 →', chk(6)); ok &= '✔' in chk(6)
            for sh, y_, m in ((XS, 'B3', None), (FD, 'B3', 'C3')): C(sh, y_).Value = 2027; m and setattr(C(sh, m), 'Value', 1)
            C(DZ, 'E4').Value = 2027; C(DZ, 'I4').String = '全部'
            for a_, v in (('N16', 5000), ('N18', 12000), ('M20', 300), ('N35', 800), ('D30', 45.5)): C(ZL, a_).Value = v
            save('跨到2027年')
            b.Sheets.copyByName(ZL, ZL + '2026', len(b.Sheets.ElementNames)); C(ZL, 'B3').Value = 2027
            for a_ in ('C16:N32', 'C35:N38'): C(ZL, a_).clearContents(1 | 2 | 4)
            C(ZL, 'C16').Value = 999; b.calculate(); v = C(ZL + '2026', 'O41').Value, C(ZL, 'O41').Value; print('副本 2026／2027 总利润', v); C(DZ, 'E4').String = ''; save('总利润表换年')
        elif part == 'bad':
            C(ZW, 'B10').String = '2026-12-20 10:00:00'; C(ZW, 'C12').String = '12.00'; C(ZW, 'H15').String = ''; b.calculate(); print('时间是文字 →', chk(1)); ok &= '时间是文字' in chk(1)
            C(ZW, 'B10').Value = DT(2026, 12, 20); b.calculate(); print('金额是文字 →', chk(1)); ok &= '金额是文字' in chk(1)
            C(ZW, 'C12').Value = 12; b.calculate(); print('没选店铺 →', chk(1)); ok &= '没选店铺' in chk(1); C(ZW, 'H15').String = '聚星环'
            a = C(ZW, 'A13').String; C(ZW, 'A13').String = '261215-227247418902423 '; b.calculate(); print('订单号带空格 →', chk(1)); ok &= '看不见的字符' in chk(1); C(ZW, 'A13').String = a
            C(YX, 'H8').String = '999'; C(FW, 'I5').String = 'BO999999999999999'; b.calculate(); print('营销、服务费改错 →', chk(2), '｜', chk(3)); ok &= '没对上' in chk(2) and '没对上' in chk(3)
            C(GJ, 'C9').String = '坏日期'; b.calculate(); print('日期看不懂 →', chk(4)); ok &= '日期看不懂' in chk(4); C(GJ, 'C9').String = '2026-12-01 14:00:00'
            C(DZ, 'C4').String = '电科数码'; C(DZ, 'I4').String = '没写订单号'; C(FD, 'C3').Value = 11; save('改错再改对')
        b.close(True)
    finally: o.close()
    print(part, '全部对' if ok else '有问题'); return ok


if __name__ == '__main__':
    out, what, *a = sys.argv[1:]
    {'big': big, 'old': old, 'edit': edit}[what](out, *a)
