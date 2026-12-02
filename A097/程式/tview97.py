"""A097: compare the recalculated merged copy (all three books) with the independent model (tmodel97): the entry books' worked-out
columns and messages, the report book's hidden tables and every report, cell by cell."""
import datetime as dt

from layout97 import *
from ledger97 import YD_R0, YD_H, YDL, YD_LINES, BD_LINES, BDL, bd_col, D0 as LD0
from tmodel97 import serial, N, trim
from report97a import PL_ROWS, BS_ROWS, CF_GROUPS


class Check:
    def __init__(self):
        self.ok = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.006):
        g, w = norm(got), norm(want)
        same = False
        if isinstance(g, (int, float)) and isinstance(w, (int, float)):
            same = abs(g - w) <= max(tol, abs(w) * 1e-9)
        else:
            if isinstance(g, (int, float)) and w == '' and g == 0:
                same = False
            same = same or g == w
        if same:
            self.ok += 1
        else:
            self.bad.append((what, got, want))


def norm(v):
    if v is None:
        return ''
    if isinstance(v, bool):
        return 1 if v else 0
    if isinstance(v, (dt.datetime, dt.date)):
        return serial(v)
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    if isinstance(v, str):
        return v.strip()
    return v


def compare(wb, M):
    ck = Check()
    entry(wb, M, ck)
    ledgers(wb, M, ck)
    reports(wb, M, ck)
    return ck


# ===================================================================== entry books
def entry(wb, M, ck):
    ws = wb[CS]
    for i, t in enumerate(M.co_tips):
        ck.eq(f'公司设置 {i + 1} 提示', ws[f'{COc["tip"]}{CO0 + i}'].value, t)
    ws = wb[UN]
    for i, t in enumerate(M.un_tips):
        r = UN0 + i
        ck.eq(f'往来单位 {r} 提示', ws[f'{UNc["tip"]}{r}'].value, t)
        ck.eq(f'往来单位 {r} 对应公司序', ws[f'{UNc["oi"]}{r}'].value, M.un_oi[i])
    ws = wb[PJ]
    for i, t in enumerate(M.pj_tips):
        r = PJ0 + i
        ck.eq(f'项目档案 {r} 提示', ws[f'{PJc["tip"]}{r}'].value, t)
        ck.eq(f'项目档案 {r} 公司序', ws[f'{PJc["ci"]}{r}'].value, M.pj_ci[i])
        if trim(M.pj_name[i]):
            ck.eq(f'项目档案 {r} 合同数', ws[f'{PJc["nh"]}{r}'].value, sum(1 for h in M.ht if h['ok'] and h['pi'] == i + 1))
    ws = wb[HT]
    for i, h in enumerate(M.ht):
        r = HT0 + i
        for k, want in (('pi', h['pi']), ('ui', h['ui']), ('ci', h['ci']), ('ok', h['ok']), ('key', h['key']), ('pk', h['pk']),
                        ('pv', h['pv']), ('cu', h['cu']), ('fb', h['fb']), ('bc', h['bc']), ('co', h['co_v']), ('rate', h['rate_v']),
                        ('basis', h['basis_v']), ('qamt', h['qamt_v']), ('tip', h['tip'])):
            ck.eq(f'合同台账 {r} {k}', ws[f'{HTc[k]}{r}'].value, want)
    ws = wb[CZ]
    for i, x in enumerate(M.cz):
        r = CZ0 + i
        for k in ('pi', 'ui', 'hi', 'mo', 'ci', 'ok', 'kv', 'rk', 'tip'):
            ck.eq(f'产值确认 {r} {k}', ws[f'{CZc[k]}{r}'].value, x[k])
    ws = wb[CB]
    for i, x in enumerate(M.cb):
        r = CB0 + i
        for k in ('ci', 'pi', 'ui', 'cci', 'mo', 'ok', 'kp', 'kd', 'kcr', 'tip'):
            ck.eq(f'成本登记 {r} {k}', ws[f'{CBc[k]}{r}'].value, x[k])
        ck.eq(f'成本登记 {r} co', ws[f'{CBc["co"]}{r}'].value, x['co_v'])
    ws = wb[TZ]
    for i, x in enumerate(M.tz):
        r = TZ0 + i
        for k in ('ki', 'ci', 'hi', 'pi', 'ui', 'ti', 'mo', 'ok', 'kd', 'kcr', 'kp', 'rk', 'tip'):
            ck.eq(f'往来调整 {r} {k}', ws[f'{TZc[k]}{r}'].value, x[k])
        ck.eq(f'往来调整 {r} co', ws[f'{TZc["co"]}{r}'].value, x['co_v'])
    for sheet, rows, r0, xx in ((XX, M.xx, XX0, True), (JX, M.jx, JX0, False)):
        ws = wb[sheet]
        for i, x in enumerate(rows):
            r = r0 + i
            keys = ['use', 'ui', 'ci', 'pi', 'mo', 'kt', 'kpj', 'data', 'party', 'co', 'pj', 'tip', 'err', 'no', 'other', 'ours', 'fmt']
            keys += ['hi', 'kh', 'rk'] if xx else ['ded']
            if x['data']:
                keys += ['amt', 'tax', 'total', 'date_u', 'dkey']
            for k in keys:
                ck.eq(f'{sheet} {r} {k}', ws[f'{FPc[k]}{r}'].value, x[k])
    # book 1
    ws = wb[FS]
    for i, a in enumerate(M.acc):
        r = ACC0 + i
        ck.eq(f'账户设置 {r} 公司序', ws[f'{ACCc["ci"]}{r}'].value, a['ci'])
        ck.eq(f'账户设置 {r} 类型码', ws[f'{ACCc["tc"]}{r}'].value, a['tc'])
        ck.eq(f'账户设置 {r} 提示', ws[f'{ACCc["tip"]}{r}'].value, a['tip'])
    for i, c in enumerate(M.cat):
        r = CAT0 + i
        ck.eq(f'收支类别 {r} 类型码', ws[f'{CATc["tc"]}{r}'].value, c['tc'])
        ck.eq(f'收支类别 {r} 项目码', ws[f'{CATc["lc"]}{r}'].value, c['lc'])
    ws = wb[FJ]
    for i, x in enumerate(M.fj):
        r = FJ0 + i
        for k in ('ai', 'ci', 'ki', 'ty', 'pi', 'ui', 'hi', 'amt', 'mo', 'ok', 'ka', 'kc', 'kp', 'kf', 'kr'):
            ck.eq(f'资金台帐 {r} {k}', ws[f'{FJh[k]}{r}'].value, x[k])
        ck.eq(f'资金台帐 {r} 余额', ws[f'{FJc["bal"]}{r}'].value, x['bal'] if x['bal'] is not None else '')
        ck.eq(f'资金台帐 {r} 公司', ws[f'{FJc["co"]}{r}'].value, x['co'])
        ck.eq(f'资金台帐 {r} 提示', ws[f'{FJc["tip"]}{r}'].value, x['tip'])


# ===================================================================== hidden tables
def col_of(ws, row, name):
    for c in range(1, ws.max_column + 1):
        if ws.cell(row, c).value == name:
            return c
    raise KeyError((ws.title, name))


def table_cols(ws, keys, row=LD0 - 1):
    out = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row, c).value
        if v in keys and v not in out:
            out[v] = c
    return out


def ledgers(wb, M, ck):
    ws = wb[ZD]
    keys = ['name', 'ci', 'tc', 'open', 'y0', 'pm', 'me', 'min', 'mout', 'yin', 'yout', 'show']
    C = table_cols(ws, keys)
    for i, z in enumerate(M.ZD):
        r = LD0 + i
        for k in keys:
            ck.eq(f'账户底稿 {i + 1} {k}', ws.cell(r, C[k]).value, z[k])
    ws = wb[HD]
    keys = ['no', 'pj', 'party', 'co', 'state', 'pi', 'ui', 'ci', 'ok', 'bc', 'amt', 'settle', 'qamt', 'qdue', 'ov', 'oi', 'orc', 'oc',
            'ar_open', 'show', 'ps'] + [p + t for t in '012' for p in ('v', 'i', 'c', 'r', 'ar')]
    C = table_cols(ws, keys)
    for i, h in enumerate(M.HD):
        r = LD0 + i
        for k in keys:
            ck.eq(f'合同底稿 {i + 1} {k}', ws.cell(r, C[k]).value, h[k])
    ws = wb[XD]
    keys = (['name', 'ci', 'co', 'nh', 'amt', 'settle', 'qamt', 'oc', 'v2', 'i2', 'c2', 'r2', 'r0', 'ar2', 'cost', 'ycost', 'yrev', 'gp',
             'ygp', 'gpr', 'est', 'xtax', 'xamt', 'jtax', 'show'] + [f'k{k}' for k in range(1, N_CC + 2)] + [f'y{k}' for k in range(1, N_CC + 2)])
    C = table_cols(ws, keys)
    for i, x in enumerate(M.XD):
        r = LD0 + i
        for k in keys:
            ck.eq(f'项目底稿 {i + 1} {k}', ws.cell(r, C[k]).value, x[k])
    ws = wb[WD]
    keys = (['name', 'oi'] + [f'{t}_{j}' for t in ('ap2', 'ap0', 'wl2', 'wl0') for j in range(1, N_CO + 1)] +
            ['ap2s', 'ap0s', 'wl2s', 'wl0s', 'apadd', 'appay', 'wlout', 'wlin', 'show_ap', 'show_wl'])
    C = table_cols(ws, keys)
    for i, x in enumerate(M.WD):
        r = LD0 + i
        for k in keys:
            ck.eq(f'往来底稿 {i + 1} {k}', ws.cell(r, C[k]).value, x[k])
    agg0 = LD0 + N_UN + 3
    labels = ['应付账款', '预付账款', '其他应收', '其他应付', '内部往来应收', '内部往来应付', '内部转账未达']
    rr = agg0
    for t in ('2', '0'):
        for label in labels:
            for j in range(1, N_CO + 1):
                ck.eq(f'往来底稿 {label}{t} 公司{j}', ws.cell(rr, 1 + j).value, M.WAGG[(label, t, j)])
            rr += 1
    ws = wb[SD]
    keys = ['c', 'm', 'xamt', 'xtax', 'jamt', 'jtax', 'prev', 'base', 'vat', 'carry', 'fj', 'yh', 'est', 'p1', 'p2', 'p3']
    C = table_cols(ws, keys)
    i = 0
    for ci in range(1, N_CO + 1):
        for m in range(1, TAXM + 1):
            r = LD0 + i
            i += 1
            row = M.SD[(ci, m)]
            if ci > 4 and m > 3:
                continue
            for k in keys[2:]:
                ck.eq(f'税费底稿 公司{ci} 月{m} {k}', ws.cell(r, C[k]).value, row[k])
    ws = wb[YD]
    for c in range(1, N_CO + 2):
        if 4 < c <= N_CO:
            continue
        for line in YD_LINES:
            r = YD_R0 + (c - 1) * YD_H + YDL[line]
            vals = M.YD[(c, line)]
            for s in range(14):
                ck.eq(f'月度底稿 {"合计" if c > N_CO else c} {line} {"年前" if s == 0 else ("本年" if s == 13 else str(s) + "月")}',
                      ws.cell(r, 2 + s).value, vals[s])
    ws = wb[BD]
    for t in ('2', '0'):
        for c in list(range(1, 5)) + [N_CO + 1]:
            for line in BD_LINES:
                ck.eq(f'资产负债底稿 {t} 公司{c} {line}', ws[f'{bd_col(t, c)}{BDL[line]}'].value, M.BD[(t, c, line)])


# ===================================================================== reports
def yd(M, line, colidx):
    """yd_pick: colidx 1 = 年前, 2..13 = month, 14 = 本年"""
    return M.YD[(M.block, line)][colidx - 1]


def heads(ws, row=4):
    out = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row, c).value
        if isinstance(v, str) and v.strip():
            out.setdefault(v.strip(), c)
    return out


def reports(wb, M, ck):
    me_col = 1 + M.month
    # 利润表
    ws = wb[PL]
    for i, (label, line, bold) in enumerate(PL_ROWS):
        r = 5 + i
        for k in range(14):
            colidx = me_col if k == 0 else (14 if k == 1 else k)
            if line is None:
                rev = yd(M, '营业收入', colidx)
                want = '' if rev == 0 else yd(M, '毛利', colidx) / rev
            elif line == 'MGT':
                want = yd(M, '管理费用-职工薪酬', colidx) + yd(M, '管理费用-其他', colidx)
            else:
                want = yd(M, line, colidx)
            ck.eq(f'利润表 {label.strip()} 第{k + 2}栏', ws.cell(r, 2 + k).value, want)
    # 资产负债表
    ws = wb[BS]
    for i, (label, line) in enumerate(BS_ROWS):
        if line is None:
            continue
        r = 5 + i
        ck.eq(f'资产负债表 {label} 月末', ws.cell(r, 2).value, M.BD[('2', M.block, line)])
        ck.eq(f'资产负债表 {label} 年初', ws.cell(r, 3).value, M.BD[('0', M.block, line)])
    # 现金流量表
    ws = wb[CFS]
    r = 5
    subs = []
    for gname, items in CF_GROUPS:
        r += 1
        first = r
        for k in items:
            for kk in range(14):
                colidx = me_col if kk == 0 else (14 if kk == 1 else kk)
                ck.eq(f'现金流量表 {CF_ITEMS[k - 1]} 第{kk + 2}栏', ws.cell(r, 2 + kk).value, yd(M, '现金-' + CF_ITEMS[k - 1], colidx))
            r += 1
        subs.append(r)
        r += 2
    net = r
    b = M.block
    ck.eq('现金流量表 期初资金 本月', ws.cell(net + 1, 2).value, M.BD[('cash1', b)])
    ck.eq('现金流量表 期初资金 本年', ws.cell(net + 1, 3).value, M.BD[('cash0', b)])
    ck.eq('现金流量表 期末资金', ws.cell(net + 2, 2).value, M.BD[('cash2', b)])
    ck.eq('现金流量表 核对 本月', ws.cell(net + 3, 2).value, 0)
    ck.eq('现金流量表 核对 本年', ws.cell(net + 3, 3).value, 0)
    # 公司汇总
    ws = wb[COS]
    spec = [('本月收入', ('yd', '营业收入', me_col)), ('本年收入', ('yd', '营业收入', 14)), ('本年毛利', ('yd', '毛利', 14)),
            ('本年净利润', ('yd', '净利润', 14)), ('月末货币资金', ('bd', '货币资金')), ('应收账款', ('bd', '应收账款')),
            ('预收账款', ('bd', '预收账款')), ('应付账款', ('bd', '应付账款')), ('资产合计', ('bd', '资产合计')),
            ('负债合计', ('bd', '负债合计')), ('所有者权益', ('bd', '所有者权益合计')), ('核对', ('bd', '核对'))]
    H = heads(ws)
    for c in range(1, N_CO + 2):
        r = 4 + c
        for h, s in spec:
            want = M.YD[(c, s[1])][s[2] - 1] if s[0] == 'yd' else M.BD[('2', c, s[1])]
            ck.eq(f'公司汇总 {c} {h}', ws.cell(r, H[h]).value, want)
    # 首页
    ws = wb[HOME]
    for i, line in enumerate(['营业收入', '营业成本合计', '毛利', '净利润']):
        ck.eq(f'首页 {line} 本月', ws.cell(8 + i, 2).value, yd(M, line, me_col))
        ck.eq(f'首页 {line} 本年', ws.cell(8 + i, 4).value, yd(M, line, 14))
    for i, line in enumerate(['货币资金', '应收账款', '预收账款', '应付账款', '资产合计', '核对']):
        ck.eq(f'首页 {line}', ws.cell(14 + i, 2).value, M.BD[('2', M.block, line)])
    ck.eq('首页 资金台帐红字行', ws.cell(22, 4).value,
          sum(1 for x in M.fj if x['tip'] and not x['tip'].startswith('注意') and not x['tip'].startswith('（')))
    ck.eq('首页 待查的钱', ws.cell(23, 4).value, M.BD[('2', N_CO + 1, '待查')])
    ck.eq('首页 内部转账没对平', ws.cell(24, 4).value, M.BD[('2', N_CO + 1, '内部转账未达')])
    ck.eq('首页 账户设置红字', ws.cell(27, 4).value, sum(1 for a in M.acc if a['tip'] and not a['tip'].startswith('注意')))
    reds = lambda rows: sum(1 for x in rows if x['tip'] and not x['tip'].startswith('注意') and not x['tip'].startswith('（'))
    ck.eq('首页 合同台账红字', ws.cell(28, 4).value, reds(M.ht))
    ck.eq('首页 产值确认红字', ws.cell(29, 4).value, reds(M.cz))
    ck.eq('首页 成本登记红字', ws.cell(30, 4).value, reds(M.cb))
    ck.eq('首页 往来调整红字', ws.cell(31, 4).value, reds(M.tz))
    ck.eq('首页 销项发票红字', ws.cell(32, 4).value, sum(x['err'] for x in M.xx))
    ck.eq('首页 进项发票红字', ws.cell(33, 4).value, sum(x['err'] for x in M.jx))
    lists(wb, M, ck)
    taxes(wb, M, ck)


def shown(rows, flag='show'):
    return [i for i, x in enumerate(rows) if x[flag]]


def check_list(ck, ws, name, rows, idxs, fields, r0, totals=None):
    H = heads(ws)
    for k, i in enumerate(idxs):
        r = r0 + k
        x = rows[i]
        for h, fn in fields:
            ck.eq(f'{name} 第{k + 1}行 {h}', ws.cell(r, H[h]).value, fn(x))
    r = r0 + len(idxs)
    ck.eq(f'{name} 列完以后是空的', ws.cell(r, 2).value, '')
    if totals:
        for h in totals:
            fn = dict(fields)[h]
            ck.eq(f'{name} 合计 {h}', ws.cell(r0 - 1, H[h]).value, sum(N(fn(rows[i])) for i in idxs))


def lists(wb, M, ck):
    co = lambda ci: M.co_short[ci - 1] if ci >= 1 else ''
    # 工程利润
    f = [('项目名称', lambda x: x['name']), ('公司', lambda x: x['co']), ('合同数', lambda x: x['nh']), ('合同金额', lambda x: x['amt']),
         ('结算金额', lambda x: x['settle']), ('累计产值', lambda x: x['v2']), ('累计开票', lambda x: x['i2']), ('累计收款', lambda x: x['c2']),
         ('应收（＋）\n预收（－）', lambda x: x['ar2']), ('未开票\n（产值－开票）', lambda x: x['v2'] - x['i2']), ('质保金', lambda x: x['qamt']),
         ('累计收入', lambda x: x['r2']), ('累计成本', lambda x: x['cost']), ('累计毛利', lambda x: x['gp']), ('毛利率', lambda x: x['gpr']),
         ('本年收入', lambda x: x['yrev']), ('本年成本', lambda x: x['ycost']), ('本年毛利', lambda x: x['ygp']),
         ('预计税费\n（原算法）', lambda x: x['est'])]
    f += [(cc, (lambda k: lambda x: x[f'k{k}'])(k)) for k, cc in enumerate(COST_CLASSES, 1)]
    f += [('期间费用\n（挂项目的）', lambda x: x[f'k{N_CC + 1}']), ('开账前成本', lambda x: x['oc'])]
    check_list(ck, wb[GCL], '工程利润', M.XD, shown(M.XD), f, 6, totals=['合同金额', '累计收入', '累计成本', '累计毛利'])
    # 应收账款
    bname = lambda x: BASES[max(1, x['bc']) - 1]
    f = [('合同编号', lambda x: x['no']), ('项目', lambda x: x['pj']), ('合同方', lambda x: x['party']), ('公司', lambda x: x['co']),
         ('口径', bname), ('合同金额', lambda x: x['amt']), ('结算金额', lambda x: x['settle']), ('累计产值', lambda x: x['v2']),
         ('累计开票', lambda x: x['i2']), ('累计收款', lambda x: x['c2']), ('累计确认收入', lambda x: x['r2']),
         ('应收（＋）\n预收（－）', lambda x: x['ar2']), ('未开票\n（产值－开票）', lambda x: x['v2'] - x['i2']), ('质保金', lambda x: x['qamt']),
         ('质保到期', lambda x: x['qdue']), ('本月收款', lambda x: x['c2'] - x['c1']), ('本年收款', lambda x: x['c2'] - x['c0']),
         ('状态', lambda x: x['state'])]
    check_list(ck, wb[ARP], '应收账款', M.HD, shown(M.HD), f, 6, totals=['合同金额', '累计确认收入', '应收（＋）\n预收（－）'])
    # 应付账款
    f = [('单位', lambda x: x['name']), ('年初余额', lambda x: x['ap0s']), ('本年新增应付\n（成本登记）', lambda x: x['apadd']),
         ('本年付款\n（资金台帐）', lambda x: x['appay']),
         ('本年其他\n（抵账、调整）', lambda x: x['ap2s'] - x['ap0s'] - x['apadd'] + x['appay']), ('月末余额', lambda x: x['ap2s']),
         ('状态', lambda x: '应付' if x['ap2s'] >= 0 else '预付')]
    check_list(ck, wb[APP], '应付账款', M.WD, shown(M.WD, 'show_ap'), f, 6, totals=['月末余额'])
    f = [('单位', lambda x: x['name']), ('对应公司', lambda x: co(x['oi'])), ('年初余额\n（他欠我们＋）', lambda x: x['wl0s']),
         ('本年付出\n（借出、还款）', lambda x: x['wlout']), ('本年收到', lambda x: x['wlin']),
         ('本年调整', lambda x: x['wl2s'] - x['wl0s'] - x['wlout'] + x['wlin']), ('月末余额', lambda x: x['wl2s'])]
    check_list(ck, wb[WLR], '往来余额', M.WD, shown(M.WD, 'show_wl'), f, 6, totals=['月末余额'])
    # 资金汇总
    f = [('账户', lambda x: x['name']), ('公司', lambda x: co(x['ci'])), ('类型', lambda x: ACC_TYPES[x['tc'] - 1]),
         ('年初余额', lambda x: x['y0']), ('本月收入', lambda x: x['min']), ('本月支出', lambda x: x['mout']), ('月末余额', lambda x: x['me']),
         ('本年收入', lambda x: x['yin']), ('本年支出', lambda x: x['yout']), ('状态', lambda x: x['state'])]
    check_list(ck, wb[ZJH], '资金汇总', M.ZD, shown(M.ZD), f, 6, totals=['年初余额', '月末余额'])
    # 项目明细
    ws = wb[XMM]
    if M.sel_pj:
        x = M.XD[M.sel_pj - 1]
        for j, (h, k) in enumerate([('公司', 'co'), ('负责人', 'mgr'), ('状态', 'state'), ('合同数', 'nh'), ('合同金额', 'amt'),
                                    ('累计产值', 'v2'), ('累计开票', 'i2'), ('累计收款', 'c2'), ('应收', 'ar2'), ('累计成本', 'cost'),
                                    ('累计毛利', 'gp'), ('预计税费', 'est')]):
            ck.eq(f'项目明细 {h}', ws.cell(6, 1 + j).value, x[k])
        hs = [i for i, h in enumerate(M.HD) if h['ps']]
        for k, i in enumerate(hs):
            h = M.HD[i]
            for j, (lab, val) in enumerate([('合同编号', h['no']), ('合同方', h['party']), ('公司', h['co']), ('口径', bname(h)),
                                            ('合同金额', h['amt']), ('结算金额', h['settle']), ('累计产值', h['v2']), ('累计开票', h['i2']),
                                            ('累计收款', h['c2']), ('累计收入', h['r2']), ('应收', h['ar2']), ('质保金', h['qamt']),
                                            ('质保到期', h['qdue']), ('状态', h['state'])]):
                ck.eq(f'项目明细 合同{k + 1} {lab}', ws.cell(10 + k, 1 + j).value, val)
        p = M.sel_pj
        slots = [(1, M.yb)] + [(M.yb + j, M.yb + j) for j in range(1, 13)]
        rows = [('产值', [sum(N(c['amt']) for c in M.cz if c['kv'] and c['hi'] and M.ht[c['hi'] - 1]['pi'] == p and lo <= c['mo'] <= hi)
                         for lo, hi in slots]),
                ('开票', [sum(N(f_['total']) for f_ in M.xx if f_['kpj'] and f_['pi'] == p and lo <= f_['mo'] <= hi) for lo, hi in slots])]
        for k in range(1, N_CC + 2):
            k0 = (p * 100 + k) * KM
            rows.append((f'成本{k}', [sum(v for kk, v in M.ps if k0 + lo <= kk <= k0 + hi) for lo, hi in slots]))
        for i, (lab, vals) in enumerate(rows):
            for s in range(13):
                ck.eq(f'项目明细 {lab} 第{s + 2}栏', ws.cell(34 + i, 2 + s).value, vals[s])
            ck.eq(f'项目明细 {lab} 本年', ws.cell(34 + i, 15).value, sum(vals[1:]))


def taxes(wb, M, ck):
    ws = wb[TAXC]
    tax_rows = ['销项金额', '销项税额', '进项金额', '进项税额', '估算增值税', '估算附加', '估算印花', '估算税金合计', '估算所得税', '实缴增值税及附加',
                '实缴企业所得税', '实缴其他税费']
    for i, line in enumerate(tax_rows):
        for k in range(14):
            ck.eq(f'税费计算 {line} 第{k + 2}栏', ws.cell(5 + i, 2 + k).value, yd(M, line, k + 1))
    carry = -sum(M.SD[(c, M.me)]['carry'] for c in range(1, N_CO + 1) if M.sel_co in (0, c)) if 1 <= M.me <= TAXM else 0
    ck.eq('税费计算 留抵', ws.cell(5 + len(tax_rows) + 3, 2).value, carry)
    ws = wb[FPH]
    for c in range(1, N_CO + 2):
        for j, line in enumerate(['销项金额', '销项税额', '进项金额', '进项税额']):
            ck.eq(f'发票汇总 {c} 本月 {line}', ws.cell(4 + c, 2 + j).value, M.YD[(c, line)][M.month])
            ck.eq(f'发票汇总 {c} 本年 {line}', ws.cell(4 + c, 6 + j).value, M.YD[(c, line)][13])
    ws = wb[TAXA]
    H = heads(ws)
    for c in range(1, N_CO + 2):
        r = 4 + c
        Y = lambda line: M.YD[(c, line)][13]
        rev, xamt, vat = Y('营业收入'), Y('销项金额'), Y('估算增值税')
        paid = Y('实缴增值税及附加') + Y('实缴企业所得税') + Y('实缴其他税费')
        if c > N_CO:
            ov = 0
        else:
            ov = sum(N(x['amt']) for x in M.cz if x['ok'] and M.ht[x['hi'] - 1]['ci'] == c and M.yb + 1 <= x['mo'] <= M.me)
        if c > N_CO:
            ov = sum(sum(N(x['amt']) for x in M.cz if x['ok'] and M.ht[x['hi'] - 1]['ci'] == cc and M.yb + 1 <= x['mo'] <= M.me)
                     for cc in range(1, N_CO + 1))
        vt, vr = 0.13, 0.2
        v = ov
        vat0 = v / (1 + vt) * vt * vr
        est = 0 if v == 0 else vat0 + vat0 * 0.1 * 0.5 + v / (1 + vt) * 0.0006 * 0.9 + v * 0.0003 * 0.5 + v / (1 + vt) * 0.1 * 0.05
        want = {'营业收入\n（含税）': rev, '销项金额\n（不含税）': xamt, '销项税额': Y('销项税额'), '可抵扣\n进项税额': Y('进项税额'),
                '应交增值税\n（估算）': vat, '增值税\n税负率': '' if xamt == 0 else vat / xamt, '实缴税费\n合计': paid,
                '综合税负率\n（实缴÷收入）': '' if rev == 0 else paid / rev, '本年产值': ov, '预计税费\n（原算法）': est,
                '预计税负率': '' if ov == 0 else est / ov}
        for h, w in want.items():
            ck.eq(f'税负分析 {c} {h.replace(chr(10), "")}', ws.cell(r, H[h]).value, w)
