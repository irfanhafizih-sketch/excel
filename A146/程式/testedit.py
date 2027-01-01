"""插行、删行、复制扩展、跨年、搬文件夹、超过上限再扩充：真的两个文件分开开，每张报表跟 check.Model 比。
python3 testedit.py <暂存夹> [--reuse]（要有 uno 的 python3，不能加 -I；同时开两个 LibreOffice）"""
import sys
from ekit import *
import build, check, demo, test
from dat import write
from lay import *

WATCH = ('首页', '科目余额表', '记账凭证', '工单毛利', '资产负债表', '资金汇总', '配件核对', '经营分析', '代收代付')
V = test.VIEWS_


def after(dat):
    """照使用者会做的改：中间插、删、往下加到 2028 年 1 月"""
    T = dat['表']; w, b, z, f, g, a, l, x, j, k = (T[s] for s in (WX, CG, ZJ, FY, GZ, GD, FL, XP, JP, DZ)); wk = lambda d, n, s: [d + dt.timedelta(s * q) for q in range(n)]; CO = demo.CO; A = [q[1] for q in dat['账户']]
    od = lambda q, no, d, **m: dict(w[q], p2=no, p5=f'{d:%Y-%m-%d} 10:20:30', **m); big = next(i for i, q in enumerate(w) if q.get('p19') and q['p19'].count('；') > 2 and i < 19); hd = {c: v for c, v in w[0].items()}; new = []
    for i, c in ((0, CO[0]), (20, CO[1])):                                   # 两家各贴一批新的，一直到 2028 年 1 月
        new += [dict(w[i - (i == 20)], 公司=c)] + [dict(w[1 + i + q % 9], p1=demo.ORG[i > 0], p2=f'N{i}{q:03d}', p5=f'{d:%Y-%m-%d} 09:00:00', 师傅=('王师傅', '张师傅、刘师傅')[i > 0]) for q, d in enumerate(wk(D(2027, 3, 3), 23, 14))]
    buy = [dict(b[0], 公司=CO[1], 账户=A[4])] + [dict(b[1 + q % 12], p2=f'{d:%Y-%m-%d}', p7=1 + q % 3, p8=100.5 + q) for q, d in enumerate(wk(D(2027, 3, 4), 40, 8))]
    pay = next(q for q in z if q.get('类别') == '收维修款' and q.get('单位') and not q.get('归属')); out = next(q for q in z if q.get('类别') == '付配件货款' and q.get('单位')); mv = next(q for q in z if q.get('类别') == '内部转账' and q.get('对方')); fx = next(q for q in f if q['公司'] == CO[2] and q.get('单位'))
    iv = [dict(x[0], 公司=CO[1])] + [dict(x[1], p2=f'2899000000000000{q:04d}', p3=f'{d:%Y-%m-%d}', p5=1000.0 + q, p6=10.0, p7=1010.0 + q) for q, d in enumerate(wk(D(2027, 3, 31), 9, 33))]
    ops = {WX: [('ins', 4, [od(big, 'INS1', D(2026, 11, 20)), None, od(3, 'INS2', D(2026, 12, 1), 手成=77.7)]), ('ins', 60, [od(5, 'INS3', D(2026, 12, 8))]), ('del', 9), ('del', 2), ('add', new)],
           CG: [('ins', 5, [dict(b[2], p2='2026-11-21', p7=3, p8=333.3), None]), ('ins', 90, [dict(b[3], p2='2026-12-9', p8=44.4)]), ('del', 20), ('del', 3), ('add', buy)],
           DZ: [('ins', 2, [dict(单名='密封胶', 进名='轮胎螺栓10.9级', 换=2), None]), ('del', 6), ('add', [dict(单名=f'新配件{q}', 参价=12.5 + q) for q in range(8)])],
           ZJ: [('ins', 0, [dict(日期=D(2026, 11, 16), 账户=A[2], 类别='办公费', 支出=11.11)]), ('ins', 25, [dict(out, 日期=D(2026, 12, 1), 支出=22.22), None]), ('del', 33), ('del', 1), ('add', [dict([pay, out, mv][q % 3], 日期=d, **({'收入': 300.0 + q} if q % 3 == 0 else {'支出': 200.0 + q})) for q, d in enumerate(wk(D(2027, 3, 2), 36, 9))])],
           FY: [('ins', 0, [dict(fx, 日期=D(2026, 11, 17), 金额=77.7)]), ('ins', 12, [None]), ('del', 15), ('del', 2), ('add', [dict(fx, 日期=d, 金额=900.0 + q, 公司=CO[q % 3]) for q, d in enumerate(wk(D(2027, 3, 1), 12, 28))])],
           GZ: [('ins', 2, [None]), ('del', 4), ('add', [dict(月份=mo, 姓名=n, 补贴=50) for mo in (202703, 202712, 202801) for n in ('王师傅', '张师傅', '会计小周')])],
           GD: [('ins', 1, [dict(公司=CO[1], 名称='插入的机器', 类别=list(ASSET)[0], 日期=D(2026, 12, 8), 原值=3729, 残值=.05, 月数=36, 用途='设备', 供应商='设备商F')]), ('del', 0), ('add', [dict(公司=CO[q % 2], 名称=f'新设备{q}', 类别=list(ASSET)[q % 2], 日期=d, 原值=5000 + 100 * q, 月数=24, 供应商='设备商F') for q, d in enumerate(wk(D(2027, 3, 15), 6, 50))])],
           FL: [('ins', 1, [dict(l[0], 日期=D(2026, 12, 9), 金额=12.34)]), ('del', 0), ('add', [dict(l[0], 日期=d, 金额=100.0 + q) for q, d in enumerate(wk(D(2027, 3, 31), 9, 30))])],
           XP: [('ins', 1, [dict(x[1], p2='28990000000000009999', p7=555.5)]), ('del', 3), ('add', iv)], JP: [('ins', 1, [None]), ('del', 2), ('add', [dict(j[0], 公司=CO[0])] + [dict(j[1], p2=f'2799000000000000{q:04d}', p3=f'{d:%Y-%m-%d}', p7=500.0 + q) for q, d in enumerate(wk(D(2027, 3, 30), 7, 40))])]}
    return ops, dict(dat, 表=edit(ops, T))


def cmp(say, t, r, dat, m, v, bk):
    pick(r, test.picks(dat, v, m)[0]); c = test.check_view(Live(r), dat, m, v, t, bk); er = errors(r); say(f'{t}：{c.n:,} 项跟独立算法一样，没有错误值', not c.bad and not er, (len(c.bad), [x[1:] for x in c.bad[:7]], er))


def part1(tmp, dat, bk):
    say, W, o = start(tmp, '搬过来 的文件夹'); m = check.Model(dat)
    try:
        r = o.open(W + REPORT_FILE); settle(o, r, WATCH); cmp(say, '换文件夹、录入本没开，单独打开报表本更新链接', r, dat, m, V[0], bk); cmp(say, '切换到 2026 年 12 月', r, dat, m, V[1], bk)
        n = shift_links(r.Sheets.getByName(bk.mir[WX]), WX, 19); r.calculateAll(); q = home(r)['取数对不对得上'][4]; say(f'报表本开着时插行（{n:,} 格引用错位一行）：首页变红', n > 100 and q.startswith('※'), q); r.close(True)
        e = o.open(W + ENTRY_FILE, False); ws = e.Sheets.getByName(WX); end = end_row(ws, CI(C[WX]['有']) - 1)                  # 没复制公式，直接在下面打字
        put(ws, end + 1, WX, dat['表'][WX][8]); e.calculateAll(); t = ws.getCellRangeByName('A3').String; say('录入本：没有公式的行，第 3 行提醒', '没有公式' in t or '没公式' in t, t); save(e, W + ENTRY_FILE); e.close(True)
        r = o.open(W + REPORT_FILE); settle(o, r, WATCH); q = home(r)['录入本有没有要改的行'][4]; say('报表本：没有公式的行，首页变红', '行没公式' in q, q); r.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


def part2(tmp, dat, bk):
    say, W, o = start(tmp, '另一台电脑'); ops, new = after(dat); m = check.Model(new)
    try:
        e = o.open(W + ENTRY_FILE, False); act(e, ops, dat['表']); say(f'录入本 {len(LEDGERS)} 张表改完没有错误值', not errors(e), errors(e)); g = Live(e)
        say('录入本：没有「有资料但没公式」的行', all(g[LK][f'G{5 + k}'].value == 0 for k in range(len(LEDGERS))), [g[LK][f'{q}{5 + k}'].value for k in range(len(LEDGERS)) for q in 'ABCG'])
        c = test.Cmp(g, '改过的录入本'); test.entry(c, m, new); say(f'录入本自动算的 {c.n:,} 格跟独立算法一样', not c.bad, (len(c.bad), [x[1:] for x in c.bad[:7]])); save(e, W + ENTRY_FILE); e.close(True)
        r = o.open(W + REPORT_FILE); settle(o, r, WATCH); pick(r, {('首页', 'C4'): None, ('首页', 'C5'): None}); h = home(r); short = [s for s in LEDGERS if h[s][4] < 0]
        say(f'超过上限的 {len(short)} 张：首页提醒', len(short) >= 4 and all(h[s][5].startswith('※ 超过了') for s in short) and h['取数对不对得上'][4].startswith('※'), {s: h[s][:6] for s in LEDGERS})
        say('超过上限的时候只提醒，没有错误值', not errors(r), errors(r))
        def more(s, n):                                                     # 照说明：最后一整行往下复制
            ws = r.Sheets.getByName(s); end = end_row(ws, 1); copy_row(ws, end, end + 1, n)
        [more(s, 80) for s in bk.mir.values()]; r.calculateAll(); settle(o, r, WATCH); h = home(r); q = h['维修单拆出来的配件']; say('维修单扩了、拆配件那张没扩：也提醒，没有错误值', q[5].startswith('※ 超过了') and not errors(r), (q[:6], errors(r))); more('_用料', 260)
        settle(o, r, WATCH)
        for y, mo, v in ((None, None, V[0]), (2026, 12, V[1]), (2027, 12, V[2]), (2027, 3, V[3])):
            cmp(say, f'插行、删行、扩展、跨年以后，看 {y or "最近"} 年 {mo or ""} 月', r, new, m, dict(v, y=y, mo=mo), bk)
        r.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


if __name__ == '__main__':
    tmp = os.path.abspath(sys.argv[1]); t = time.time(); dat = demo.hard(); T = dat['表']; n = {k: len(T[k]) + 6 for k in LEDGERS}; caps = {k: v + 4 for k, v in n.items()}; caps['用'] = len(check.Model(dat).L) + 30
    if '--dry' in sys.argv:
        ops, new = after(dat); m = check.Model(new); print({k: (len(T[k]), len(new['表'][k])) for k in LEDGERS}, len(m.L), caps); sys.exit()
    if '--reuse' in sys.argv:
        [shutil.rmtree(f'{tmp}/{x}', ignore_errors=True) for x in ('搬过来 的文件夹', '另一台电脑')]
    else:
        shutil.rmtree(tmp, ignore_errors=True); os.makedirs(tmp); build.build(tmp + '/pair', lambda wb: write(wb, dat), None, n, caps, tmp + '/t'); print('两本做好', round(time.time() - t), '秒', flush=True)
    build.report(False, None); bk = build.report.bk; build.together((part1, tmp, dat, bk), (part2, tmp, dat, bk)); print('全部对；', round(time.time() - t), '秒')
