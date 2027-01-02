"""插行、删行、复制扩展、跨年、搬文件夹、超过上限再扩充：真的两个文件分开开，每张报表跟 model.Model 比。
python3 testedit.py <暂存夹> [--reuse] [1|2]（要有 uno 的 python3，不能加 -I；同时开两个 LibreOffice）"""
import sys
from ekit import *
import build, demo, test
from dat import write
from lay import *
from model import Model
WATCH = (HOME, RB, FL, SZ, YS, YF, XF, JF, DK, GX)
V = test.VS
CELLS = list(test.CELLS.values()) + [(x[0], c) for x in test.TRI.values() for c in x[1:]]


def after(dat):
    """照使用者会做的改：中间插、删、往下加到 2028 年 1 月"""
    T = dat['表']; k, g, x, c, z, a, b, s = (T[q] for q in LEDGERS); wk = lambda d, n, w: [d + dt.timedelta(w * q) for q in range(n)]; gone = next(i for i, q in enumerate(g) if q.get('名') == '从没来往'); big = D(2027, 3, 2)
    sell = [dict(x[1 + q % 15] if x[1 + q % 15].get('品名') else x[1], 日期=d, 单号=f'NEW{q:03d}', 单位名=('恒盛玩具', '顺达五金', '新客户甲', '永顺电器')[q % 4], 数量=100 + q, 单价=1.25, 金额=None, 票=(None, '开票', '不开票')[q % 3]) for q, d in enumerate(wk(big, 45, 7))]
    buy = [dict(c[2], 日期=d, 单号=f'CNEW{q:03d}', 单位名=('华源塑料', '彩虹色母', '利民机电')[q % 3], 品名='ABS 原料', 规格='757 本色', 单位='kg', 数量=25 * (1 + q % 9), 单价=11.9, 金额=None, 票=None) for q, d in enumerate(wk(big, 40, 8))]
    rc = [dict(日期=d, 账户='工行', 类别='销售回款', 摘要=f'收款{q}', 收入=300.0 + q, 客户=('恒盛玩具', '新客户甲')[q % 2]) if q % 4 == 0 else dict(日期=d, 账户='建行', 类别='供应商货款', 摘要=f'付款{q}', 支出=200.0 + q, 供应商='华源塑料') if q % 4 == 1 else
          dict(日期=d, 账户='工行', 类别='内部转账', 摘要='调拨', 支出=50, 对方='建行') if q % 4 == 2 else dict(日期=d, 账户='建行', 类别='内部转账', 摘要='调拨', 收入=50, 对方='工行') for q, d in enumerate([y for w in wk(big, 24, 14) for y in (w, w)])]
    iv = [dict(日期=d, 号=f'2899000000000000{q:04d}', 单位名=('恒盛玩具', '新客户甲')[q % 2], 合计=500.5 + q, 税额=57.58) for q, d in enumerate(wk(D(2027, 3, 31), 10, 33))]; jv = [dict(日期=d, 号=f'2799000000000000{q:04d}', 单位名=('华源塑料', None)[q % 2], 合计=100.25 + q, 税额=11.5) for q, d in enumerate(wk(D(2027, 3, 31), 10, 33))]
    O = '硬测（东莞）塑胶厂'; more = demo.paste(demo.invoice_rows([(d, f'2999000000000000{q:04d}', '恒盛玩具有限公司', 1000.0 + q, 130.0, '正常', None) for q, d in enumerate(wk(D(2027, 4, 5), 9, 33))], 1))
    for r in more[1:]:
        r['p6'] = O
    ops = {JC: 3, KH: [('ins', 0, [dict(名='最前面的客户', 期初=6.5)]), ('ins', 3, [dict(名='新客户甲', 票名='新客户甲有限公司', 账期=30, 默票='开票', 期初=1234.5), None]), ('add', [dict(名='新客户乙', 默票='不开票')])], GY: [('del', gone), ('ins', 1, [dict(名='新供应商', 默票='收票', 期初=-88.8)])],
           XS: [('ins', 4, [dict(x[1], 日期=D(2026, 12, 2), 单位名='新客户甲', 数量=33, 单价=3.3, 金额=None, 单号='INS1'), None, dict(x[2], 日期=D(2027, 1, 15), 单号='INS2')]), ('ins', 60, [dict(x[3], 日期=D(2027, 2, 3), 数量=-5)]), ('del', 20), ('del', 2), ('add', sell)],
           CG: [('ins', 0, [dict(c[1], 日期=D(2026, 11, 16), 单位名='新供应商', 数量=7, 单价=77.7, 金额=None)]), ('ins', 50, [None, dict(c[3], 日期=D(2027, 1, 31), 单号='INS3')]), ('del', 33), ('del', 0), ('add', buy)],
           ZJ: [('ins', 0, [dict(日期=D(2026, 11, 16), 账户='现金', 类别='办公费', 摘要='插在最上面', 支出=11.11)]), ('ins', 25, [dict(日期=D(2026, 12, 3), 账户='工行', 类别='销售回款', 收入=888.88, 客户='新客户甲'), None]), ('del', 40), ('del', 1), ('add', rc)],
           XP: [('ins', 1, [dict(日期=D(2027, 1, 20), 号='28990000000000009999', 单位名='新客户甲', 合计=555.5, 税额=63.9), None]), ('del', 3), ('add', iv)], JP: [('ins', 0, [None]), ('del', 2), ('add', jv)], SJ: [('ins', 3, [None]), ('del', 1), ('add', more)]}
    lists = {n: dat[n][:3] + [(None,) * w] + dat[n][3:] for n, w in (('账户', 4), ('类别', 3), ('其他', 4))}; return ops, dict(dat, 表=edit(ops, T), **lists)


def cmp(say, t, r, m, v, bk):
    pick(r, test.picks(v), CELLS); c = test.check_all(Live(r), m, v, t); er = errors(r); say(f'{t}：{c.n:,} 项跟独立算法一样，没有错误值', not c.bad and not er, (len(c.bad), [x[1:] for x in c.bad[:7]], er))


def part1(tmp, dat, bk):
    say, W, o = start(tmp, '搬过来 的文件夹'); m = Model(dat)
    try:
        r = o.open(W + REPORT_FILE); settle(o, r, WATCH); cmp(say, '换文件夹、录入本没开，单独打开报表本更新链接', r, m, V[0], bk); cmp(say, '切换年度、日期、单位', r, m, V[1], bk); cmp(say, '再切换回来', r, m, V[0], bk)
        n = shift_links(r.Sheets.getByName(build.MIR[XS]), XS, 17); r.calculateAll(); q = home(r)['取数对不对得上'][4]; say(f'报表本开着时插行（{n:,} 格引用错位一行）：首页变红', n > 100 and q.startswith('※'), q); r.close(True)
        e = o.open(W + ENTRY_FILE, False); ws = e.Sheets.getByName(XS); end = end_row(ws, CI(C[XS]['有']) - 1)                  # 没复制公式，直接在下面打字
        put(ws, end + 1, XS, next(x for x in dat['表'][XS] if x.get('品名'))); e.calculateAll(); t = ws.getCellRangeByName('A3').String; say('录入本：没有公式的行，第 3 行提醒', '没有公式' in t, t); save(e, W + ENTRY_FILE); e.close(True)
        r = o.open(W + REPORT_FILE); settle(o, r, WATCH); q = home(r)['录入本有没有要改的行'][4]; say('报表本：没有公式的行，首页变红', '行没有公式' in q, q); r.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


def part2(tmp, dat, bk):
    say, W, o = start(tmp, '另一台电脑'); ops, new = after(dat); m = Model(new); TIGHT = [s for s in LEDGERS if s not in (KH, GY)]
    try:
        e = o.open(W + ENTRY_FILE, False); act(e, ops, dat['表']); say(f'录入本 {len(LEDGERS)} 张表改完没有错误值', not errors(e), errors(e)); g = Live(e)
        nm = lambda n: e.NamedRanges.getByName(n).Content; rg = e.Sheets.getByName(KH).getCellRangeByName(f'{C[KH]["核对"]}5').String; say('录入本：最前面插的客户，下拉名单从表头下面第一行算起', '$4:' in nm('录_客户') and not rg.startswith('※'), (nm('录_客户'), rg))
        say('录入本：没有「有资料但没公式」的行', all(g[LK][f'G{5 + k}'].value == 0 for k in range(len(LEDGERS))), [g[LK][f'{q}{5 + k}'].value for k in range(len(LEDGERS)) for q in 'ABCG'])
        c = test.Cmp(g, '改过的录入本'); test.entry(c, m); say(f'录入本自动算的 {c.n:,} 格跟独立算法一样', not c.bad, (len(c.bad), [x[1:] for x in c.bad[:7]])); save(e, W + ENTRY_FILE); e.close(True)
        r = o.open(W + REPORT_FILE); settle(o, r, WATCH); pick(r, {}, CELLS); h = home(r)
        say(f'超过上限的 {len(TIGHT)} 张：首页提醒', all(h[s][4] < 0 and h[s][5].startswith('※ 超过了') for s in TIGHT) and h['取数对不对得上'][4].startswith('※'), {s: h[s][:6] for s in LEDGERS}); say('超过上限的时候只提醒，没有错误值', not errors(r), errors(r))
        for s in TIGHT:                                                      # 照说明：最后一整行往下复制
            ws = r.Sheets.getByName(build.MIR[s]); end = end_row(ws, 1); copy_row(ws, end, end + 1, 80)
        r.calculateAll(); settle(o, r, WATCH)
        for t, v in (('看最近', V[0]), ('看 2026 年', V[1]), ('看 2027 年 1～2 月', V[2]), ('看 2028 年', V[3]), ('看 2027 全年', dict(y=2027, rb=(D(2027, 12, 1), D(2027, 12, 31)), rd=D(2027, 11, 9), dk=('新客户甲', D(2026, 11, 15), D(2028, 1, 31)), dg=('华源塑料', D(2027, 6, 1), D(2027, 12, 31))))):
            cmp(say, f'插行、删行、扩展、跨年以后，{t}', r, m, v, bk)
        r.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


if __name__ == '__main__':
    tmp = os.path.abspath(sys.argv[1]); t = time.time(); dat = demo.hard(); T = dat['表']; n = {k: len(T[k]) + 6 for k in LEDGERS}; caps = {k: v + 4 for k, v in n.items()}; caps[KH] = caps[GY] = 40; caps[JP], caps[SJ] = n[JP], n[SJ]; test.CAPS.update(caps); build.MIR = __import__('raw').MIR
    if '--dry' in sys.argv:
        ops, new = after(dat); m = Model(new); print({k: (len(T[k]), len(new['表'][k])) for k in LEDGERS}, m.last, caps); sys.exit()
    if '--reuse' in sys.argv:
        [shutil.rmtree(f'{tmp}/{x}', ignore_errors=True) for x in ('搬过来 的文件夹', '另一台电脑')]
    else:
        shutil.rmtree(tmp, ignore_errors=True); os.makedirs(tmp); build.build(tmp + '/pair', lambda wb: write(wb, dat), None, n, caps, tmp + '/t'); print('两本做好', round(time.time() - t), '秒', flush=True)
    jobs = [(part1, tmp, dat, None), (part2, tmp, dat, None)]; only = [int(x) for x in sys.argv[2:] if x.isdigit()]; build.together(*(jobs[i - 1] for i in only or (1, 2))); print('全部对；', round(time.time() - t), '秒')
