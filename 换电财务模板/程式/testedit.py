"""插行、删行、复制扩展、跨年、搬文件夹、超过上限再扩充：真的两个文件分开开，每张报表跟 check.Model 比。
python3 testedit.py <暂存夹>（要有 uno 的 python3，不能加 -I；同时开两个 LibreOffice）"""
import sys
from ekit import *
import build, check, demo, test

WATCH = ('首页', '科目余额表', '记账凭证', '矿山分析', '资产负债表', '资金汇总', '平台对账', '经营分析', '站点分析')


def after(dat):
    T = dat['表']; p, h, y, z, j, g, f, l = (T[s] for s in (PT, HD, FY, ZJ, JH, GZ, GD, FL)); wk = lambda d, n, s: [d + dt.timedelta(s * q) for q in range(n)]; CO, PA, PB, HB = demo.CO, demo.PA, demo.PB, demo.HB
    d0 = next(q for q in h if q.get('客户') and q['计费'] == '按度' and q.get('公司') == CO[1] and q.get('度数', 0) > 100); c0 = next(q for q in h if q.get('账户') and q['计费'] == '按度' and q.get('站点')); el = next(q for q in y if q.get('类别') == '电费' and q.get('单位') and q.get('度数', 0) > 0); fx = next(q for q in y if q.get('类别') == '办公室房租、水电'); pay = next(q for q in z if q.get('类别') == '付电费、货款、场地费等欠款' and q.get('单位') == demo.ELEC); get = next(q for q in z if q.get('类别') == '收平台、客户的钱' and q.get('单位') == PA); buy = next(q for q in j if q.get('类型') == '采购入库' and q.get('单位') == demo.PART)
    k0 = dict(p3='换电', p4=demo.ZD[0][0], p5=30, p6=33.3, p7=135.5, p9=13.55); hd = lambda d, q: dict(k0, p1=f'{d:%Y-%m-%d} 08:00:00', p2=f'N{q}', p7=135.5 + q); more = [dict(公司=CO[0], 平台=PA, **{f'p{i}': x for i, x in enumerate(SAMPLE_HEAD, 1)})] + [hd(d, q) for q, d in enumerate(wk(D(2027, 3, 1), 22, 13))] + [dict(公司=CO[0], 平台=PB, **{f'p{i}': x for i, x in enumerate(HB, 1)})] + [dict(p1=f'M{q}', p2=d, p3=['月套餐', '单次换电', '年套餐'][q % 3], p4=demo.ZD[q % 6][0], p6=249 + q, p8=234.0) for q, d in enumerate(wk(D(2027, 3, 3), 22, 14))]
    ops = {PT: [('ins', 1, [hd(D(2026, 11, 2), 900), None]), ('ins', 60, [hd(D(2026, 12, 6), 901)]), ('del', 20), ('del', 3), ('add', more)],
           HD: [('ins', 0, [dict(c0, 日期=D(2026, 11, 2), 度数=40)]), ('ins', 90, [None, dict(d0, 日期=D(2026, 12, 8), 度数=321.5)]), ('del', 40), ('del', 3), ('add', [dict([d0, c0][q % 2], 日期=d, 度数=100.5 + q) for q, d in enumerate(wk(D(2027, 3, 2), 40, 8))])],
           FY: [('ins', 0, [dict(fx, 日期=D(2026, 11, 3), 金额=77.7)]), ('ins', 20, [dict(el, 日期=D(2026, 12, 9), 金额=88.8, 度数=120), None]), ('del', 30), ('del', 2), ('add', [dict([el, fx][q % 2], 日期=d, 金额=200.0 + q, **({} if q % 2 else {'度数': 300 + q})) for q, d in enumerate(wk(D(2027, 3, 31), 32, 10))])],
           ZJ: [('ins', 0, [dict(日期=D(2026, 11, 2), 账户=f'{CO[0]}-微信', 类别='办公费', 支出=11.11)]), ('ins', 25, [dict(pay, 日期=D(2026, 12, 1), 支出=22.22), None]), ('del', 33), ('del', 1), ('add', [dict([pay, get][q % 2], 日期=d, **({'收入': 100.0 + q} if q % 2 else {'支出': 100.0 + q})) for q, d in enumerate(wk(D(2027, 3, 1), 33, 9))] + [dict(日期=D(2028, 1, 3), 账户=f'{CO[0]}-基本户', 类别='内部转账', 支出=3000.0, 对方=f'{CO[2]}-基本户')])],
           JH: [('ins', 0, [dict(buy, 日期=D(2026, 11, 3), 数量=2)]), ('ins', 8, [None]), ('del', 5), ('add', [dict(buy, 日期=d, 数量=1 + q % 4) if q % 3 else dict(日期=d, 公司=buy['公司'], 类型='领用', 货品=buy['货品'], 数量=1, 站点=demo.ZD[1][0]) for q, d in enumerate(wk(D(2027, 3, 4), 30, 10))])],
           GZ: [('ins', 2, [None]), ('del', 4), ('add', [dict(月份=mo, 姓名=n, 个社=100, 公社=300) for mo in (202703, 202712, 202801) for n in ('小马', '老陈', '会计小孙')])],
           GD: [('ins', 1, [dict(公司=CO[1], 名称='插入的机器', 类别=list(ASSET)[0], 日期=D(2026, 12, 8), 原值=3729, 残值=.05, 月数=36, 用途='换电设备', 供应商=demo.BAT, 站点=demo.ZD[6][0])]), ('del', 0), ('add', [dict(公司=CO[2], 名称='新机器', 类别=list(ASSET)[0], 日期=D(2027, 6, 30), 原值=50000, 残值=.05, 月数=60, 用途='管理', 供应商=demo.BAT)])],
           FL: [('ins', 1, [dict(l[2], 日期=D(2026, 12, 9), 金额=12.34)]), ('del', 0), ('add', [dict(l[2], 日期=d, 金额=100.0 + q) for q, d in enumerate(wk(D(2027, 3, 31), 9, 30))])]}
    return ops, dict(dat, 表=edit(ops, T))


def sel(dat, v):
    co = [q[0] for q in dat['公司']]; nm = lambda i: '合计' if i is None else co[i]; one = {s: nm(v[i][0] if isinstance(v[i], tuple) else v[i]) for s, i in (('利润表', 2), ('资产负债表', 3), ('经营分析', 4), ('站点分析', 5), ('平台对账', 6), ('工资汇总', 9), ('资产折旧', 13))}; sd = lambda i: ('应收', '应付')[i - 1]; z = v[8]
    return {('首页', 'C4'): v[0], ('首页', 'C5'): v[1], **{(s, 'B3'): x for s, x in one.items()}, ('站点分析', 'D3'): v[5][1], ('平台对账', 'D3'): v[6][1], ('平台对账', 'B28'): v[6][2], ('应收应付', 'B3'): co[v[7][0]], ('应收应付', 'D3'): sd(v[7][1]),
            ('对账单', 'B3'): co[z[0]], ('对账单', 'E3'): z[1], ('对账单', 'H3'): sd(z[2]), ('对账单', 'J3'): z[3], ('对账单', 'J4'): z[4], ('进销存', 'B3'): co[v[10][0]], ('进销存', 'E3'): v[10][1], ('资金汇总', 'B3'): v[11][0], ('资金汇总', 'D3'): nm(v[11][1]), ('账户明细', 'B3'): dat['账户'][v[12][0]][1], ('账户明细', 'E3'): v[12][1], ('账户明细', 'F3'): v[12][2], **test.test2.picks(v[14], co, dat)}


def cmp(say, t, r, dat, m, v, bk):
    pick(r, sel(dat, v)); c = test.check_view(Live(r), dat, m, v, t, bk); er = errors(r); say(f'{t}：{c.n:,} 项跟独立算法一样，没有错误值', not c.bad and not er, (len(c.bad), [x[1:] for x in c.bad[:7]], er))


def part1(tmp, dat, bk):
    say, W, o = start(tmp, '搬过来 的文件夹'); m = check.Model(dat)
    try:
        r = o.open(W + REPORT_FILE); settle(o, r, WATCH); cmp(say, '换文件夹、录入本没开，单独打开报表本更新链接', r, dat, m, test.VIEWS_[0], bk); cmp(say, '切换到 2026 年 12 月', r, dat, m, test.VIEWS_[1], bk)
        n = shift_links(r.Sheets.getByName('取_换电'), HD, 19); r.calculateAll(); q = home(r)['取数对不对得上'][4]; say(f'报表本开着时插行（{n:,} 格引用错位一行）：首页变红', n > 100 and q.startswith('※'), (n, q)); r.close(True)
        e = o.open(W + ENTRY_FILE, False); ws = e.Sheets.getByName(HD); end = end_row(ws, CI(C[HD]['有']) - 1)                  # 没复制公式，直接在下面打字
        put(ws, end + 1, HD, dat['表'][HD][8]); e.calculateAll(); t = ws.getCellRangeByName('A3').String; say('录入本：没有公式的行，第 3 行提醒', '没有公式' in t, t); save(e, W + ENTRY_FILE); e.close(True)
        r = o.open(W + REPORT_FILE); settle(o, r, WATCH); q = home(r)['录入本有没有要改的行'][4]; say('报表本：没有公式的行，首页变红', '行没公式' in q, q); r.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


def part2(tmp, dat, bk):
    say, W, o = start(tmp, '另一台电脑'); ops, new = after(dat); m = check.Model(new)
    try:
        e = o.open(W + ENTRY_FILE, False); act(e, ops, dat['表']); say('录入本 8 张表改完没有错误值', not errors(e), errors(e)); g = Live(e)
        say('录入本：没有「有资料但没公式」的行', all(g[LK][f'G{5 + k}'].value == 0 for k in range(len(LEDGERS))), [g[LK][f'{q}{5 + k}'].value for k in range(len(LEDGERS)) for q in 'ABCG'])
        c = test.Cmp(g, '改过的录入本'); test.entry(c, m, new); say(f'录入本自动算的 {c.n:,} 格跟独立算法一样', not c.bad, (len(c.bad), [x[1:] for x in c.bad[:7]])); save(e, W + ENTRY_FILE); e.close(True)
        r = o.open(W + REPORT_FILE); settle(o, r, WATCH); pick(r, {('首页', 'C4'): None, ('首页', 'C5'): None}); h = home(r); short = [s for s in LEDGERS if h[s][4] < 0]
        say(f'超过上限的 {len(short)} 张：首页提醒', len(short) >= 4 and all(h[s][5].startswith('※ 超过了') for s in short) and h['取数对不对得上'][4].startswith('※'), {s: h[s][:6] for s in LEDGERS})
        for s in list(bk.mir.values()) + ['_库存']:                                      # 照说明：最后一整行往下复制
            ws = r.Sheets.getByName(s); end = end_row(ws, 1); copy_row(ws, end, end + 1, 150 if s == '_库存' else 60)
        settle(o, r, WATCH)
        A, B_, C_ = test.VIEWS_
        for y, mo, v in ((None, None, A), (2027, 12, B_), (2027, 3, C_), (2026, 12, B_)):
            cmp(say, f'插行、删行、扩展、跨年以后，看 {y or "最近"} 年 {mo or ""} 月', r, new, m, (y, mo) + v[2:], bk)
        r.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


if __name__ == '__main__':
    tmp = os.path.abspath(sys.argv[1]); t = time.time(); dat = demo.make(hard=True); T = dat['表']; n = {k: len(T[k]) + 6 for k in LEDGERS}; caps = {k: v + 4 for k, v in n.items()}; caps['库'] = 3 * len(T[JH]) + 60
    if '--reuse' in sys.argv:
        [shutil.rmtree(f'{tmp}/{x}', ignore_errors=True) for x in ('搬过来 的文件夹', '另一台电脑')]
    else:
        shutil.rmtree(tmp, ignore_errors=True); os.makedirs(tmp); build.build(tmp + '/pair', lambda wb: demo.write(wb, dat), None, n, caps, tmp + '/t'); print('两本做好', round(time.time() - t), '秒', flush=True)
    build.report(False, None); bk = build.report.bk; build.together((part1, tmp, dat, bk), (part2, tmp, dat, bk)); print('全部对；', round(time.time() - t), '秒')
