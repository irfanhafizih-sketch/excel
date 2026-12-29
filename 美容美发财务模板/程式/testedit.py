"""插行、删行、复制扩展、跨年、搬文件夹、超过上限再扩充：真的两个文件分开开，每张报表跟 check.Model 比。
python3 testedit.py <暂存夹>（要有 uno 的 python3，不能加 -I；同时开两个 LibreOffice）"""
import sys
from ekit import *
import build, check, demo, test

WATCH = ('首页', '资产负债表', '资金汇总', '会员余额', '经营分析')


def after(dat):
    T = dat['表']; h, k, x, z, j, g, f, l = (T[s] for s in (HY, KK, XF, ZJ, JH, GZ, GD, FL)); wk = lambda d, n, s: [d + dt.timedelta(s * q) for q in range(n)]
    v0 = next(q for q in k if q['类型'] == '储值' and q.get('实收') and q.get('赠送') and q.get('公司') == '美容店'); c0 = next(q for q in k if q['类型'] == '次卡' and q.get('项目') and q.get('次数')); e0 = next(q for q in x if q['方式'] == '扣储值' and q['会员'] == v0['会员']); s0 = next(q for q in x if q['方式'] == '收款' and q.get('人1') and q.get('账户')); t0 = next(q for q in x if q['方式'] == '扣次卡')
    fee = next(q for q in z if q.get('支出') and q.get('类别') == '房租、物业费') if any(q.get('类别') == '房租、物业费' for q in z) else next(q for q in z if q.get('支出') and not q.get('单位') and not q.get('对方')); pay = next(q for q in z if q.get('类别') == '付供应商货款' and q.get('单位')); buy = next(q for q in j if q['类型'] == '采购入库' and q.get('单位'))
    new = [dict(会员=f'新会员{q}', 公司=['美容店', '美发店'][q % 2]) for q in range(6)]; who = [q['会员'] for q in new]
    ops = {HY: [('ins', 0, [dict(会员='最上面的会员', 公司='美发店')]), ('ins', 5, [None]), ('del', 9), ('add', new)],
           KK: [('ins', 0, [dict(v0, 日期=D(2026, 11, 2), 会员='最上面的会员', 实收=600, 赠送=66)]), ('ins', 12, [dict(c0, 日期=D(2026, 12, 3)), None]), ('del', 20), ('del', 1), ('add', [dict(v0, 日期=d, 会员=who[q % 6], 实收=500 + q, 赠送=50, 单号=f'K{q}') for q, d in enumerate(wk(D(2027, 3, 1), 34, 9))])],
           XF: [('ins', 0, [dict(e0, 日期=D(2026, 11, 5), 会员='最上面的会员', 单号='插1'), dict(s0, 日期=D(2026, 11, 5), 单号='插1')]), ('ins', 300, [None, dict(t0, 日期=D(2026, 12, 8), 单号='插2')]), ('del', 40), ('del', 3), ('add', [dict([e0, s0, e0][q % 3], 日期=d, 单号=f'新{q}', **({} if q % 3 == 1 else {'会员': who[q % 6]})) for q, d in enumerate(wk(D(2027, 3, 2), 45, 7))])],
           ZJ: [('ins', 0, [dict(fee, 日期=D(2026, 11, 2), 支出=11.11)]), ('ins', 25, [dict(pay, 日期=D(2026, 12, 1), 支出=22.22), None]), ('del', 33), ('del', 1), ('add', [dict(fee, 日期=d, 支出=100.0 + q) for q, d in enumerate(wk(D(2027, 3, 1), 33, 9))] + [dict(日期=D(2028, 1, 3), 账户='美容店-基本户', 类别='内部转账', 支出=3000.0, 对方='美发店-基本户')])],
           JH: [('ins', 0, [dict(buy, 日期=D(2026, 11, 3), 数量=2)]), ('ins', 8, [None]), ('del', 5), ('add', [dict(buy, 日期=d, 数量=1 + q % 4) for q, d in enumerate(wk(D(2027, 3, 4), 30, 10))])],
           GZ: [('ins', 2, [None]), ('del', 4), ('add', [dict(月份=mo, 姓名=n, 个社=100, 公社=300) for mo in (202703, 202712, 202801) for n in ('林美容', '阿杰', '周店长')])],
           GD: [('ins', 1, [dict(公司='美发店', 名称='插入的机器', 类别='设备家具', 日期=D(2026, 12, 8), 原值=3729, 残值=.05, 月数=36, 用途='服务')]), ('del', 0), ('add', [dict(公司='美容店', 名称='新机器', 类别='设备家具', 日期=D(2027, 6, 30), 原值=50000, 残值=.05, 月数=60, 用途='管理')])],
           FL: [('ins', 1, [dict(l[0], 日期=D(2026, 12, 9), 金额=12.34)]), ('del', 0), ('add', [dict(l[1], 日期=d, 金额=100.0 + q) for q, d in enumerate(wk(D(2027, 3, 31), 9, 30))])]}
    return ops, dict(dat, 表=edit(ops, T))


def sel(dat, v):
    co = [q[0] for q in dat['公司']]; nm = lambda i: '合计' if i is None else co[i]; T = dat['表']; one = {s: nm(v[i][0] if isinstance(v[i], tuple) else v[i]) for s, i in (('利润表', 2), ('资产负债表', 3), ('经营分析', 4), ('会员余额', 5), ('工资汇总', 9), ('资产折旧', 14), ('员工业绩', 7), ('项目分析', 8))}
    return {('首页', 'C4'): v[0], ('首页', 'C5'): v[1], **{(s, 'B3'): x for s, x in one.items()},
            ('会员对账单', 'B3'): T[HY][v[6][0]]['会员'], ('会员对账单', 'E3'): v[6][1], ('员工业绩', 'D3'): v[7][1], ('项目分析', 'D3'): v[8][1], ('进销存', 'B3'): co[v[10][0]], ('进销存', 'E3'): v[10][1], ('供应商往来', 'B3'): co[v[11]], ('资金汇总', 'B3'): v[12][0], ('资金汇总', 'D3'): nm(v[12][1]), ('账户明细', 'B3'): dat['账户'][v[13][0]][1], ('账户明细', 'E3'): v[13][1], ('账户明细', 'F3'): v[13][2]}


def cmp(say, t, r, dat, m, v, bk):
    pick(r, sel(dat, v)); c = test.check_view(Live(r), dat, m, v, t, bk); er = errors(r); say(f'{t}：{c.n:,} 项跟独立算法一样，没有错误值', not c.bad and not er, (len(c.bad), [x[1:] for x in c.bad[:7]], er))


def part1(tmp, dat, bk):
    say, W, o = start(tmp, '搬过来 的文件夹'); m = check.Model(dat)
    try:
        r = o.open(W + REPORT_FILE); settle(o, r, WATCH); cmp(say, '换文件夹、录入本没开，单独打开报表本更新链接', r, dat, m, test.VIEWS_[0], bk); cmp(say, '切换到 2026 年 12 月', r, dat, m, test.VIEWS_[1], bk)
        n = shift_links(r.Sheets.getByName('取_消费'), XF, 19); r.calculateAll(); q = home(r)['取数对不对得上'][4]; say(f'报表本开着时插行（{n:,} 格引用错位一行）：首页变红', n > 100 and q.startswith('※'), (n, q)); r.close(True)
        e = o.open(W + ENTRY_FILE, False); ws = e.Sheets.getByName(XF); end = end_row(ws, CI(C[XF]['有']) - 1)                  # 没复制公式，直接在下面打字
        put(ws, end + 1, XF, dat['表'][XF][0]); e.calculateAll(); t = ws.getCellRangeByName('A3').String; say('录入本：没有公式的行，第 3 行提醒', '没有公式' in t, t); save(e, W + ENTRY_FILE); e.close(True)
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
        for s in list(bk.mir.values()) + ['_会员', '_库存']:                                      # 照说明：最后一整行往下复制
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
    tmp = os.path.abspath(sys.argv[1]); t = time.time(); dat = demo.make(hard=True); T = dat['表']; n = {k: len(T[k]) + 6 for k in LEDGERS}; caps = {k: v + 4 for k, v in n.items()}; caps['库'] = len(T[XF]) + 3 * len(T[JH]) + 60
    if '--reuse' in sys.argv:
        [shutil.rmtree(f'{tmp}/{x}', ignore_errors=True) for x in ('搬过来 的文件夹', '另一台电脑')]
    else:
        shutil.rmtree(tmp, ignore_errors=True); os.makedirs(tmp); build.build(tmp + '/pair', lambda wb: demo.write(wb, dat), None, n, caps, tmp + '/t'); print('两本做好', round(time.time() - t), '秒', flush=True)
    build.report(False, None); bk = build.report.bk; build.together((part1, tmp, dat, bk), (part2, tmp, dat, bk)); print('全部对；', round(time.time() - t), '秒')
