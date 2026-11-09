"""A103 report book, hidden 底稿 sheets (everything follows the 首页 year / month: 年初序 … 本月序).
车辆底稿 (VD): one row per vehicle slot: the entry book's per-vehicle numbers, fixed months and depreciation to the year start / month
  end, held 原值 and 累计折旧, 本月 / 本年 amounts, repairs by plate, disposal gain, the list flag.
月度底稿 (MD): one row per measure, columns C = 年前 (开账月 … 年初序−1), D..O = the 12 months of the selected year, P = 本年
  (1..选月), Q = 到上月 (1..选月−1): 运输统计 by 运力, vehicle fixed costs by 运力池, 费用 by 损益表项目, then the P&L lines and the
  allocation ratios (车辆固定成本 per basis unit of each 运力, 管理费用 per basis unit).
线路底稿 (LD): rows 1..900 = route i × 运力 t: monthly basis and profit, 本月 / 本年 / 旺季 totals, the standard break-even;
  rows 901..1200 = route totals for the visible lists.
往来底稿 (WD): customers 0..300 (0 = 客户没对上), suppliers 0..300 (0 = 单位没对上), 往来 categories: balances at the year start
  (年初点), the month end (本月序) and the end of last month, flows, aging.
对账底稿 (DZ): one row per 运输统计 row and per 资金台帐 row: the sort key of the lines the 客户对账单 lists."""
from rbase103 import *
from calc103 import cumdep, dep_in


class Spec:
    def __init__(self, sheet, prefix, keys, start=1):
        self.sheet, self.prefix = sheet, prefix
        self.keys = keys
        self.c = cols_of(keys, start)

    def __getitem__(self, k):
        return self.c[k]

    def head(self, ws, row=5):
        for k, h in self.keys:
            head(ws, row, self.c[k], h, helper=True)

    def names(self, r0, r1):
        for k, _ in self.keys:
            nm(f'{self.prefix}_{k}', loc(self.sheet, self.c[k], r0, r1))


def md_col(m):
    """column letter of month m (1..12) on 月度底稿"""
    return 'DEFGHIJKLMNO'[m - 1]


# ===================================================================================== 车辆底稿
VDS = Spec(VD, 'vd', [('i', '序'), ('ok', '有效'), ('pool', '运力池'), ('plate', '车牌'), ('team', '车队'), ('t', '能源'), ('o', '归属'),
                      ('aok', '算资产'), ('newv', '开账后买'), ('cost', '原值'), ('buy', '购置日期'), ('pm', '购置月'), ('sm', '起月'),
                      ('em', '止月'), ('dm', '处置月'), ('vu', '利息单位'), ('vb', '购车单位'), ('D', '月折旧'), ('s0', '起提月'),
                      ('last', '末月'), ('adj', '末月差额'), ('R', '剩余月数'), ('pu', '开账前已提'), ('cdisp', '处置时累计'),
                      ('dprice', '处置价款'), ('ins', '保险'), ('int', '融资利息'), ('gps', 'GPS'), ('base', '底薪'), ('oth', '其他固定'),
                      ('sx', '固定起月'), ('nA', '年前月数'), ('nM', '到月末月数'), ('nM1', '到上月月数'), ('inM', '本月在用'),
                      ('fixs', '月固定(不含折旧)'), ('fixM', '本月固定'), ('fixY', '本年固定'), ('depA', '年前折旧'), ('depM', '本月折旧'),
                      ('depY', '本年折旧'), ('heldA', '年初在账'), ('heldM', '月末在账'), ('cumA', '年初累计折旧'), ('cumM', '月末累计折旧'),
                      ('costA', '年初原值'), ('costM', '月末原值'), ('dg', '处置损益'), ('dpr', '处置价款(算)'), ('repM', '本月车辆费用'),
                      ('repY', '本年车辆费用'), ('status', '状态'), ('show', '列出'), ('k', '累计')])
VD_TEXT = {'plate', 'team', 'status'}


def build_vd(ws, r):
    C = VDS
    ws['A1'] = '车辆底稿（隐藏）：每台车一行（录入本【车辆】的顺序），按首页的年、月算'
    C.head(ws)
    for v in range(1, N_CL + 1):
        rr = D0 + v - 1
        er = R0 + v - 1
        c = lambda k: f'{C[k]}{rr}'
        e = lambda k: r.at(CL, CLc[k], er)
        f = {'i': v, 'ok': f'=N({e("ok")})', 'pool': f'=N({e("pool")})', 'plate': f'=IF({c("ok")}=0,"",{e("key")}&"")',
             'team': f'=IF({c("ok")}=0,"",TRIM({e("team")}&""))', 'buy': f'=IF({c("ok")}=0,"",IF(ISNUMBER({e("buy")}),{e("buy")},""))',
             'cost': f'=IF({c("aok")}=0,0,N({e("cost")}))', 'dprice': f'=IF(AND({c("ok")}=1,{c("dm")}<{BIG}),N({e("dprice")}),0)'}
        for k in ('t', 'o', 'aok', 'newv', 'pm', 'sm', 'em', 'dm', 'vu', 'vb', 'D', 's0', 'last', 'adj', 'R', 'pu', 'cdisp'):
            f[k] = f'=N({e(k)})'
        for k in FIX_ITEMS + []:
            f[k] = f'=IF({c("ok")}=0,0,N({e(k)}))'
        cd = lambda x: cumdep(x, c('pu'), c('D'), c('s0'), c('last'), c('dm'), c('R'), c('adj'))
        held = lambda x: f'IF(AND({c("aok")}=1,{c("pm")}<={x},{c("dm")}>{x}),1,0)'
        months = lambda x: f'IF({c("ok")}=0,0,MAX(0,MIN({c("em")},{x})-{c("sx")}+1))'
        def rep(which):
            out = []
            for g in (r.zj, r.fy):
                crit = (f'{g("ym")},本月序' if which == 'M' else f'{g("ym")},">="&年初序,{g("ym")},"<="&本月序')
                out.append(f'SUMIFS({g("pe")},{g("veh_i")},{v},{g("pl")},">=3",{g("pl")},"<=4",{crit})')
            return '+'.join(out)
        f.update({
            'sx': f'=MAX({c("sm")},开账月序)',
            'nA': '=' + months('年初序-1'), 'nM': '=' + months('本月序'), 'nM1': '=' + months('本月序-1'),
            'inM': f'=IF(AND({c("ok")}=1,{c("sx")}<=本月序,{c("em")}>=本月序),1,0)',
            'fixs': f'={c("ins")}+{c("int")}+{c("gps")}+{c("base")}+{c("oth")}',
            'fixM': f'={c("inM")}*{c("fixs")}',
            'fixY': f'={c("fixs")}*({c("nM")}-{c("nA")})',
            'depA': f'=IF({c("aok")}=0,0,{cd("(年初序-1)")}-{c("pu")})',
            'depM': f'=IF({c("aok")}=0,0,{dep_in("本月序", c("D"), c("s0"), c("last"), c("dm"), c("R"), c("adj"))})',
            'depY': f'=IF({c("aok")}=0,0,{cd("本月序")}-{cd("(年初序-1)")})',
            'heldA': '=' + held('年初点'), 'heldM': '=' + held('本月序'),
            'cumA': f'=IF({c("heldA")}=0,0,{cd("年初点")})', 'cumM': f'=IF({c("heldM")}=0,0,{cd("本月序")})',
            'costA': f'={c("heldA")}*{c("cost")}', 'costM': f'={c("heldM")}*{c("cost")}',
            'dg': f'=IF(AND({c("ok")}=1,{c("dm")}<{BIG}),{c("dprice")}-IF({c("aok")}=1,{c("cost")}-{c("cdisp")},0),0)',
            'dpr': f'={c("dprice")}',
            'repM': f'=IF({c("ok")}=0,0,{rep("M")})',
            'repY': f'=IF({c("ok")}=0,0,{rep("Y")})',
            'status': (f'=IF({c("ok")}=0,"",IF({c("dm")}<=本月序,"已处置",IF({c("em")}<=本月序,"停用",'
                       f'IF({c("sm")}>本月序,"未启用","在用"))))'),
            'show': (f'=IF(AND({c("ok")}=1,OR({c("nM")}-{c("nA")}>0,{c("heldM")}=1,{c("repY")}<>0,'
                     f'AND({c("dm")}>=年初序,{c("dm")}<=本月序))),1,0)'),
            'k': f'={c("show")}' if v == 1 else f'={C["k"]}{rr - 1}+{c("show")}',
        })
        for k, val in f.items():
            helper(ws, rr, C[k], val, None if k in VD_TEXT else (DATE if k == 'buy' else INT))
    C.names(D0, D0 + N_CL - 1)


# ===================================================================================== 月度底稿
MDR = {}            # key -> row


def build_md(ws, r):
    ws['A1'] = '月度底稿（隐藏）：C＝年前（开账～上年末），D～O＝选的年份 1～12 月，P＝本年（1～选月），Q＝到上月'
    helper(ws, 2, 'C', '月号')
    for m in range(1, 13):
        helper(ws, 2, md_col(m), m, INT)
        helper(ws, 3, md_col(m), f'=年初序+{m - 1}', INT)
    for col_, h in zip('ABCDEFGHIJKLMNOPQ', ['项目', '说明', '年前'] + [f'{m}月' for m in range(1, 13)] + ['本年', '到上月']):
        head(ws, 4, col_, h, helper=True)
    rows = []
    T = lambda t: VTS[t - 1]
    ysk = ['trips', 'tons', 'km', 'qty', 'rev', 'ecost', 'toll', 'pay', 'load', 'info', 'outs', 'ab', 'ob']
    for t in (1, 2, 3):
        for k in ysk:
            rows.append((f'{k}{t}', f'运输统计 {k} {T(t)}', ('ys', k, t)))
    for p in (1, 2, 3):
        rows.append((f'veh{p}', f'在用车数 {T(p)}', ('veh', p)))
        rows.append((f'dep{p}', f'折旧 {T(p)}', ('dep', p)))
        for k in FIX_ITEMS:
            rows.append((f'{k}{p}', f'{k} {T(p)}', ('fix', k, p)))
    for k in (1, 2, 5, 6, 7, 8, 9, 10):
        rows.append((f'pl{k}', PL_ITEMS[k - 1] + '（费用为正）', ('pl', k, None)))
    for k in (3, 4):
        for p in (0, 1, 2, 3):
            rows.append((f'pl{k}_{p}', f'{PL_ITEMS[k - 1]} 池{p}', ('pl', k, p)))
    rows.append(('dg', '卖车损益', ('dg',)))
    sub = lambda keys: '+'.join(f'{{{k}}}' for k in keys)
    derived = [
        ('rev', '运费收入', sub(['rev1', 'rev2', 'rev3'])),
        ('oinc', '其他业务收入', '-{pl1}'),
        ('inc', '营业收入', '{rev}+{oinc}'),
        ('fuel', '燃油费', '{ecost1}+{ecost3}'), ('elec', '电费', '{ecost2}'),
        ('toll', '过路费', sub(['toll1', 'toll2', 'toll3'])), ('pay', '司机提成', sub(['pay1', 'pay2', 'pay3'])),
        ('load', '装卸费', sub(['load1', 'load2', 'load3'])), ('info', '信息费及其他', sub(['info1', 'info2', 'info3'])),
        ('outs', '外协运费', sub(['outs1', 'outs2', 'outs3'])),
        ('var', '变动成本', sub(['fuel', 'elec', 'toll', 'pay', 'load', 'info', 'outs'])),
        ('cm', '边际贡献', '{inc}-{var}'),
        ('dep', '折旧', sub(['dep1', 'dep2', 'dep3'])),
    ]
    for k in FIX_ITEMS:
        derived.append((k, k, sub([f'{k}1', f'{k}2', f'{k}3'])))
    derived += [
        ('rep', '维修保养', sub([f'pl3_{p}' for p in range(4)])), ('vo', '车辆其他费用', sub([f'pl4_{p}' for p in range(4)])),
        ('fix', '车辆固定成本', sub(['dep'] + FIX_ITEMS + ['rep', 'vo'])),
        ('vp', '车辆利润', '{cm}-{fix}'),
        ('adm', '管理费用', '{pl5}'), ('sell', '销售费用', '{pl6}'), ('fin', '财务费用', '{pl7}'), ('tax', '税金及附加', '{pl8}'),
        ('per', '期间费用', sub(['adm', 'sell', 'fin', 'tax'])),
        ('op', '营业利润', '{vp}-{per}'),
        ('nin', '营业外收入', '-{pl2}'), ('nout', '营业外支出', '{pl9}'),
        ('pbt', '利润总额', '{op}+{nin}-{nout}+{dg}'),
        ('itax', '所得税', '{pl10}'),
        ('np', '净利润', '{pbt}-{itax}'),
        ('trips', '趟数', sub(['trips1', 'trips2', 'trips3'])), ('tons', '吨数', sub(['tons1', 'tons2', 'tons3'])),
        ('km', '公里', sub(['km1', 'km2', 'km3'])),
    ]
    for t in (1, 2, 3):
        derived += [
            (f'var{t}', f'变动成本 {T(t)}', sub([f'ecost{t}', f'toll{t}', f'pay{t}', f'load{t}', f'info{t}', f'outs{t}'])),
            (f'cm{t}', f'边际贡献 {T(t)}', f'{{rev{t}}}-{{var{t}}}'),
            (f'pool{t}', f'车辆固定成本池 {T(t)}', sub([f'dep{t}'] + [f'{k}{t}' for k in FIX_ITEMS] + [f'pl3_{t}', f'pl4_{t}'])),
        ]
    derived += [('oh', '管理费用等（要分到线路的）', sub(['adm', 'sell', 'fin', 'tax', 'pl3_0', 'pl4_0'])),
                ('obt', '管理费分摊基数', sub(['ob1', 'ob2', 'ob3']))]
    rr = 5
    for key, label, src in rows:
        MDR[key] = rr
        rr += 1
    for key, label, _ in derived:
        MDR[key] = rr
        rr += 1
    ratio_rows = []
    for t in (1, 2, 3):
        ratio_rows += [(f'ratio{t}', f'每单位分摊基数的车辆固定成本 {T(t)}'), (f'idle{t}', f'没分出去的车辆固定成本 {T(t)}')]
    ratio_rows += [('ohr', '每单位分摊基数的管理费用'), ('idleoh', '没分出去的管理费用')]
    for key, _ in ratio_rows:
        MDR[key] = rr
        rr += 1
    last = rr - 1
    ys, cl = r.ys, None

    def cellf(src, col_):
        """formula of a source row in column col_ (C = 年前, D..O = month)"""
        before = col_ == 'C'
        m = None if before else f'{col_}$3'
        if src[0] == 'ys':
            _, k, t = src
            crit = (f'{ys("ym")},">="&开账月序,{ys("ym")},"<"&年初序' if before else f'{ys("ym")},{m}')
            return f'=SUMIFS({ys(k)},{ys("t")},{t},{crit})'
        if src[0] == 'veh':
            p = src[1]
            if before:
                return f'=SUMIFS(vd_nA,vd_pool,{p})'
            return f'=IF({m}<开账月序,0,COUNTIFS(vd_pool,{p},vd_sx,"<="&{m},vd_em,">="&{m}))'
        if src[0] == 'dep':
            p = src[1]
            if before:
                return f'=SUMIFS(vd_depA,vd_pool,{p})'
            return (f'=SUMIFS(vd_D,vd_pool,{p},vd_s0,"<="&{m},vd_last,">="&{m},vd_dm,">="&{m})'
                    f'+SUMIFS(vd_adj,vd_pool,{p},vd_last,{m},vd_dm,">="&{m})')
        if src[0] == 'fix':
            _, k, p = src
            if before:
                return f'=SUMPRODUCT((vd_pool={p})*vd_{k}*vd_nA)'
            return f'=IF({m}<开账月序,0,SUMIFS(vd_{k},vd_pool,{p},vd_sx,"<="&{m},vd_em,">="&{m}))'
        if src[0] == 'pl':
            _, k, p = src
            out = []
            for s_ in ('zj', 'fy'):
                g = r.zj if s_ == 'zj' else r.fy
                crit = (f'{g("ym")},">="&开账月序,{g("ym")},"<"&年初序' if before else f'{g("ym")},{m}')
                pool = f',{g("pool")},{p}' if p is not None else ''
                out.append(f'SUMIFS({g("pe")},{g("pl")},{k}{pool},{crit})')
            return '=' + '+'.join(out)
        if src[0] == 'dg':
            if before:
                return '=SUMIFS(vd_dg,vd_dm,">="&开账月序,vd_dm,"<"&年初序)'
            return f'=SUMIFS(vd_dg,vd_dm,{m})'
        raise ValueError(src)

    for key, label, src in rows:
        x = MDR[key]
        helper(ws, x, 'A', key)
        helper(ws, x, 'B', label)
        for col_ in 'CDEFGHIJKLMNO':
            helper(ws, x, col_, cellf(src, col_), MONEY)
    for key, label, expr in derived:
        x = MDR[key]
        helper(ws, x, 'A', key)
        helper(ws, x, 'B', label)
        for col_ in 'CDEFGHIJKLMNO':
            body = expr.format(**{k_: f'{col_}{MDR[k_]}' for k_ in MDR})
            helper(ws, x, col_, '=' + body, MONEY)
    for t in (1, 2, 3):
        for col_ in 'CDEFGHIJKLMNO':
            ab, pool = f'{col_}{MDR[f"ab{t}"]}', f'{col_}{MDR[f"pool{t}"]}'
            helper(ws, MDR[f'ratio{t}'], col_, f'=IF({ab}=0,0,{pool}/{ab})', '0.000000')
            helper(ws, MDR[f'idle{t}'], col_, f'=IF({ab}=0,{pool},0)', MONEY)
    for col_ in 'CDEFGHIJKLMNO':
        obt, oh = f'{col_}{MDR["obt"]}', f'{col_}{MDR["oh"]}'
        helper(ws, MDR['ohr'], col_, f'=IF({obt}=0,0,{oh}/{obt})', '0.000000')
        helper(ws, MDR['idleoh'], col_, f'=IF({obt}=0,{oh},0)', MONEY)
    for key, label in ratio_rows:
        helper(ws, MDR[key], 'A', key)
        helper(ws, MDR[key], 'B', label)
    for x in range(5, last + 1):
        helper(ws, x, 'P', f'=SUMIF($D$2:$O$2,"<="&选月,D{x}:O{x})', MONEY)
        helper(ws, x, 'Q', f'=SUMIF($D$2:$O$2,"<="&(选月-1),D{x}:O{x})', MONEY)
    # prices at the month end (for the standard break-even)
    for i, (nm_, has, val) in enumerate((('油价月末', 'hf', 'diesel'), ('电价月末', 'he', 'power'))):
        x = last + 2 + i
        k = f'_xlfn.MAXIFS({r.ep("date_u")},{r.ep(has)},1,{r.ep("date_u")},"<="&月末日)'
        helper(ws, x, 'A', nm_)
        helper(ws, x, 'C', f'=IF({k}=0,0,SUMIFS({r.ep(val)},{r.ep("date_u")},{k},{r.ep(has)},1))', '0.00')
        nm(nm_, f"'{MD}'!$C${x}")
    for t in (1, 2):
        x = last + 4 + t
        helper(ws, x, 'A', f'stdfix{t}')
        helper(ws, x, 'B', f'每车每月固定成本（本月，{VTS[t - 1]}）＋每车管理费用')
        helper(ws, x, 'C', (f'=IF(INDEX(md_veh{t},选月)=0,0,INDEX(md_pool{t},选月)/INDEX(md_veh{t},选月))+每车管理费用'), MONEY)
        nm(f'stdfix{t}', f"'{MD}'!$C${x}")
    for key in MDR:
        nm(f'md_{key}', f"'{MD}'!$D${MDR[key]}:$O${MDR[key]}")
    ROWS['md_last'] = last


def md(key, col_):
    """one cell of 月度底稿: col_ C (年前), D..O (month), P (本年), Q (到上月)"""
    return f"'{MD}'!${col_}${MDR[key]}"


def md_m(key, which='M'):
    """本月 (M) / 本年 (Y) / 年前 (A) / 到上月 (P) value of a 月度底稿 row"""
    if which == 'M':
        return f'INDEX(md_{key},选月)'
    return md(key, {'Y': 'P', 'A': 'C', 'P': 'Q'}[which])


# ===================================================================================== 线路底稿
LDS = Spec(LD, 'ld', [('i', '线路'), ('t', '运力'), ('key0', '键'), ('act', '本年有'), ('pk', '旺季')] +
           [(f'a{m}', f'基数{m}') for m in range(1, 13)] + [(f'o{m}', f'管理基数{m}') for m in range(1, 13)] +
           [(f'p{m}', f'利润{m}') for m in range(1, 13)] +
           [('trM', '本月趟数'), ('tnM', '本月吨数'), ('kmM', '本月公里'), ('rvM', '本月收入'), ('vrM', '本月变动'), ('faM', '本月分固定'),
            ('oaM', '本月分管理'), ('trY', '本年趟数'), ('tnY', '本年吨数'), ('kmY', '本年公里'), ('rvY', '本年收入'), ('vrY', '本年变动'),
            ('faY', '本年分固定'), ('oaY', '本年分管理'), ('trP', '旺季趟数'), ('tnP', '旺季吨数'), ('kmP', '旺季公里'),
            ('rvP', '旺季收入'), ('vrP', '旺季变动'), ('faP', '旺季分固定'), ('oaP', '旺季分管理'), ('vmP', '旺季车月'),
            ('poolP', '旺季固定池'), ('trtP', '旺季运力趟数'), ('nP', '旺季月数'), ('listP', '列实际'), ('kP', '累计实际'),
            # standard break-even (t = 1, 2)
            ('use', '在用'), ('kmt', '每趟公里'), ('cap', '载重'), ('rate', '运价'), ('etrip', '每趟能源'), ('toll', '每趟过路'),
            ('pay', '每趟提成'), ('load', '每趟装卸'), ('info', '每趟信息'), ('vtrip', '每趟变动'), ('rtrip', '每趟收入'),
            ('ctrip', '每趟边际'), ('F', '每车每月固定'), ('n', '每车每月趟数'), ('ftrip', '每趟固定'), ('ptrip', '每趟利润'),
            ('ben', '保本趟数'), ('ber', '保本运价'), ('bel', '保本载重'), ('mar', '安全边际'), ('listS', '列标准'), ('kS', '累计标准')])
LD_N = N_XL * 3                 # route × 运力 rows
LR0 = D0 + LD_N + 2             # route totals block starts here
LRS = Spec(LD, 'lr', [('ri', '线路序'), ('name', '线路'), ('cargo', '货物'), ('cargo_i', '货物序'), ('ok', '有效'), ('actM', '本月有'),
                      ('actY', '本年有'), ('trM', '本月趟数'), ('tnM', '本月吨数'), ('kmM', '本月公里'), ('rvM', '本月收入'),
                      ('vrM', '本月变动'), ('faM', '本月分固定'), ('oaM', '本月分管理'), ('trY', '本年趟数'), ('tnY', '本年吨数'),
                      ('kmY', '本年公里'), ('rvY', '本年收入'), ('vrY', '本年变动'), ('faY', '本年分固定'), ('oaY', '本年分管理')] +
           [(f'p{m}', f'利润{m}') for m in range(1, 13)] + [('kM', '累计本月'), ('kY', '累计本年')])


def build_ld(ws, r):
    C = LDS
    ws['A1'] = '线路底稿（隐藏）：上面每条线路×运力一行（燃油车、电动车、外协车），下面每条线路一行（合计）'
    C.head(ws)
    ys = r.ys
    mo = lambda m: f'(年初序+{m - 1})'
    for i in range(1, N_XL + 1):
        er = R0 + i - 1
        e = lambda k: r.at(XL, XLc[k], er)
        for t in (1, 2, 3):
            rr = D0 + (i - 1) * 3 + t - 1
            c = lambda k: f'{C[k]}{rr}'
            act = c('act')
            a_rng = f'{C["a1"]}{rr}:{C["a12"]}{rr}'
            o_rng = f'{C["o1"]}{rr}:{C["o12"]}{rr}'
            months_le = f"('{MD}'!$D$2:$O$2<=选月)"
            peak = f"ISNUMBER(FIND(\",\"&'{MD}'!$D$2:$O$2&\",\",{c('pk')}))"
            rng_y = f'{ys("rtk")},">="&({c("key0")}+年初序),{ys("rtk")},"<="&({c("key0")}+本月序)'
            f = {'i': i, 't': t, 'key0': (i * 10 + t) * 100000,
                 'act': (f'=IF(COUNTIFS({ys("rtk")},">="&({c("key0")}+年初序),{ys("rtk")},"<="&({c("key0")}+年初序+11))>0,1,0)'),
                 'pk': f'=IF(N({e("ok")})=0,"",{e("pk")}&"")'}
            for m in range(1, 13):
                key = f'({c("key0")}+{mo(m)})'
                f[f'a{m}'] = f'=IF({act}=0,0,SUMIF({ys("rtk")},{key},{ys("ab")}))'
                f[f'o{m}'] = f'=IF({act}=0,0,SUMIF({ys("rtk")},{key},{ys("ob")}))'
                f[f'p{m}'] = (f"=IF({act}=0,0,SUMIF({ys('rtk')},{key},{ys('cm')})-'{MD}'!{md_col(m)}${MDR[f'ratio{t}']}*{c(f'a{m}')}"
                              f"-'{MD}'!{md_col(m)}${MDR['ohr']}*{c(f'o{m}')})")
            for k, col_ in (('tr', 'trips'), ('tn', 'tons'), ('km', 'km'), ('rv', 'rev'), ('vr', 'var')):
                f[k + 'M'] = f'=IF({act}=0,0,SUMIF({ys("rtk")},{c("key0")}+本月序,{ys(col_)}))'
                f[k + 'Y'] = f'=IF({act}=0,0,SUMIFS({ys(col_)},{rng_y}))'
                f[k + 'P'] = f'=IF({act}=0,0,SUMIFS({ys(col_)},{rng_y},{ys("pk")},1))'
            ratio_row = f"'{MD}'!$D${MDR[f'ratio{t}']}:$O${MDR[f'ratio{t}']}"
            ohr_row = f"'{MD}'!$D${MDR['ohr']}:$O${MDR['ohr']}"
            f.update({
                'faM': f'=IF({act}=0,0,INDEX({ratio_row},选月)*INDEX({a_rng},选月))',
                'oaM': f'=IF({act}=0,0,INDEX({ohr_row},选月)*INDEX({o_rng},选月))',
                'faY': f'=IF({act}=0,0,SUMPRODUCT({months_le}*{a_rng}*{ratio_row}))',
                'oaY': f'=IF({act}=0,0,SUMPRODUCT({months_le}*{o_rng}*{ohr_row}))',
                'faP': f'=IF(OR({act}=0,{c("pk")}=""),0,SUMPRODUCT({peak}*{months_le}*{a_rng}*{ratio_row}))',
                'oaP': f'=IF(OR({act}=0,{c("pk")}=""),0,SUMPRODUCT({peak}*{months_le}*{o_rng}*{ohr_row}))',
                'vmP': (f"=IF(OR({act}=0,{c('pk')}=\"\"),0,SUMPRODUCT({peak}*{months_le}*'{MD}'!$D${MDR[f'veh{t}']}:$O${MDR[f'veh{t}']}))"),
                'poolP': (f"=IF(OR({act}=0,{c('pk')}=\"\"),0,SUMPRODUCT({peak}*{months_le}*"
                          f"'{MD}'!$D${MDR[f'pool{t}']}:$O${MDR[f'pool{t}']}))"),
                'trtP': (f"=IF(OR({act}=0,{c('pk')}=\"\"),0,SUMPRODUCT({peak}*{months_le}*"
                         f"'{MD}'!$D${MDR[f'trips{t}']}:$O${MDR[f'trips{t}']}))"),
                'nP': f"=IF({c('pk')}=\"\",0,SUMPRODUCT({peak}*{months_le}))",
                'listP': f'=IF(AND({t}<3,{c("trP")}>0),1,0)',
            })
            f['kP'] = f'={c("listP")}' if rr == D0 else f'={C["kP"]}{rr - 1}+{c("listP")}'
            # standard break-even (按线路设定、月末的运价和能源价格)
            if t < 3:
                cons = e('cf_u') if t == 1 else e('ce_u')
                price = '油价月末' if t == 1 else '电价月末'
                toll = e('tollf') if t == 1 else e('te_u')
                tpm = e('tf') if t == 1 else e('te')
                k = f'_xlfn.MAXIFS({r.yj("date_u")},{r.yj("route_i")},{i},{r.yj("ok")},1,{r.yj("date_u")},"<="&月末日)'
                base_rate = f'IF(ISNUMBER({e("rate")}),{e("rate")},0)'
                use = c('use')
                f.update({
                    'use': f'=IF(AND(N({e("ok")})=1,TRIM({e("state")}&"")<>"停用"),1,0)',
                    'kmt': f'=IF({use}=0,0,N({e("kmt")}))',
                    'cap': f'=IF({use}=0,0,N({e("cap")}))',
                    'rate': f'=IF({use}=0,0,IF({k}=0,{base_rate},SUMIFS({r.yj("rate")},{r.yj("route_i")},{i},{r.yj("date_u")},{k},{r.yj("first")},1)))',
                    'etrip': f'=IF({use}=0,0,{c("kmt")}*N({cons})/100*{price})',
                    'toll': f'=IF({use}=0,0,N({toll}))',
                    'pay': f'=IF({use}=0,0,N({e("pay")}))',
                    'load': f'=IF({use}=0,0,N({e("load")}))',
                    'info': f'=IF({use}=0,0,N({e("info")}))',
                    'vtrip': f'={c("etrip")}+{c("toll")}+{c("pay")}+{c("load")}+{c("info")}',
                    'rtrip': f'={c("cap")}*{c("rate")}',
                    'ctrip': f'={c("rtrip")}-{c("vtrip")}',
                    'F': f'=IF({use}=0,0,{f"stdfix{t}"})',
                    'n': f'=IF({use}=0,0,N({tpm}))',
                    'ftrip': f'=IF({c("n")}>0,{c("F")}/{c("n")},0)',
                    'ptrip': f'={c("ctrip")}-{c("ftrip")}',
                    'ben': f'=IF({c("ctrip")}>0,{c("F")}/{c("ctrip")},-1)',
                    'ber': f'=IF({c("cap")}>0,({c("vtrip")}+{c("ftrip")})/{c("cap")},0)',
                    'bel': f'=IF({c("rate")}>0,({c("vtrip")}+{c("ftrip")})/{c("rate")},0)',
                    'mar': f'=IF({c("rate")}>0,({c("rate")}-{c("ber")})/{c("rate")},0)',
                    'listS': f'={use}',
                })
            else:
                for k in ('use', 'kmt', 'cap', 'rate', 'etrip', 'toll', 'pay', 'load', 'info', 'vtrip', 'rtrip', 'ctrip', 'F', 'n', 'ftrip',
                          'ptrip', 'ben', 'ber', 'bel', 'mar', 'listS'):
                    f[k] = 0
            f['kS'] = f'={c("listS")}' if rr == D0 else f'={C["kS"]}{rr - 1}+{c("listS")}'
            for k, val in f.items():
                helper(ws, rr, C[k], val, None if k == 'pk' else MONEY)
    C.names(D0, D0 + LD_N - 1)
    # route totals
    L = LRS
    for k, h in L.keys:
        head(ws, LR0 - 1, L[k], h, helper=True)
    for i in range(1, N_XL + 1):
        rr = LR0 + i - 1
        er = R0 + i - 1
        e = lambda k: r.at(XL, XLc[k], er)
        c = lambda k: f'{L[k]}{rr}'
        r1, r3 = D0 + (i - 1) * 3, D0 + (i - 1) * 3 + 2
        s3 = lambda k: f'SUM({C[k]}{r1}:{C[k]}{r3})'
        f = {'ri': i, 'ok': f'=N({e("ok")})', 'name': f'=IF({c("ok")}=0,"",{e("name")}&"")',
             'cargo_i': f'=IF({c("ok")}=0,0,N({e("cargo_i")}))',
             'cargo': f'=IF({c("cargo_i")}=0,"",INDEX({r.hw("name")},{c("cargo_i")})&"")',
             'actY': f'=IF(SUM({C["act"]}{r1}:{C["act"]}{r3})>0,1,0)',
             'actM': f'=IF(AND({c("actY")}=1,OR({s3("trM")}<>0,{s3("rvM")}<>0,{s3("vrM")}<>0)),1,0)'}
        for k in ('trM', 'tnM', 'kmM', 'rvM', 'vrM', 'faM', 'oaM', 'trY', 'tnY', 'kmY', 'rvY', 'vrY', 'faY', 'oaY'):
            f[k] = '=' + s3(k)
        for m in range(1, 13):
            f[f'p{m}'] = '=' + s3(f'p{m}')
        f['kM'] = f'={c("actM")}' if i == 1 else f'={L["kM"]}{rr - 1}+{c("actM")}'
        f['kY'] = f'={c("actY")}' if i == 1 else f'={L["kY"]}{rr - 1}+{c("actY")}'
        for k, val in f.items():
            helper(ws, rr, L[k], val, None if k in ('name', 'cargo') else MONEY)
    L.names(LR0, LR0 + N_XL - 1)
    ROWS['lr0'] = LR0


# ===================================================================================== 往来底稿
KDS = Spec(WD, 'kd', [('j', '序'), ('name', '客户'), ('open', '期初'), ('term', '账期'), ('revA', '运费到年初'), ('revM', '运费到月末'),
                      ('revP', '运费到上月'), ('recA', '收款到年初'), ('recM', '收款到月末'), ('recP', '收款到上月'), ('balA', '年初余额'),
                      ('balM', '月末余额'), ('yrRev', '本年运费'), ('yrRec', '本年收款'), ('mRev', '本月运费'), ('mRec', '本月收款'),
                      ('u0', '逾期'), ('u30', '逾期30'), ('u90', '逾期90'), ('u180', '逾期180'), ('nd', '未到期'), ('last', '最近收款'),
                      ('trM', '本月趟数'), ('tnM', '本月吨数'), ('trY', '本年趟数'), ('tnY', '本年吨数'), ('act', '列应收'), ('k', '累计应收'),
                      ('act2', '列运输'), ('k2', '累计运输')])
GDS = Spec(WD, 'gd', [('j', '序'), ('name', '单位'), ('type_i', '类型码'), ('kind', '报表类'), ('open', '期初')] +
           [(f'{a}{x}', f'{a}{x}') for x in ('A', 'M', 'P') for a in ('dflt', 'outs', 'int', 'veh', 'fy', 'pay')] +
           [('accA', '应付到年初'), ('accM', '应付到月末'), ('accP', '应付到上月'), ('balA', '年初余额'), ('balM', '月末余额'),
            ('yrAcc', '本年应付'), ('yrPay', '本年付款'), ('mAcc', '本月应付'), ('mPay', '本月付款'), ('last', '最近付款'),
            ('act', '列'), ('k', '累计')], start=40)
CGS = Spec(WD, 'cg', [('c', '类别序'), ('orA', '年初'), ('orM', '月末')], start=95)
UNIT_DEFAULT = ['fuel', 'elec', 'toll', 'pay', 'load', 'info', 'base', 'ins', 'gps', 'oth']


def build_wd(ws, r):
    ws['A1'] = '往来底稿（隐藏）：客户（第 0 行＝客户没对上）、供应商（第 0 行＝单位没对上）、往来类收支类别，余额按首页的年初、月末'
    K = KDS
    K.head(ws)
    ys, zj, fy = r.ys, r.zj, r.fy
    dates = {'A': '年初点', 'M': '本月序', 'P': '(本月序-1)'}
    for j in range(0, N_KH + 1):
        rr = D0 + j
        c = lambda k: f'{K[k]}{rr}'
        e = lambda k: r.at(KH, KHc[k], R0 + j - 1)
        f = {'j': j,
             'name': '="（客户没对上）"' if j == 0 else f'=TRIM({e("name")}&"")',
             'open': 0 if j == 0 else f'=N({e("open")})',
             'term': f'=N({r.hset("默认账期")})' if j == 0 else f'=N({e("term_u")})'}
        for x, d in dates.items():
            f['rev' + x] = f'=SUMIFS({ys("rev")},{ys("cus_i")},{j},{ys("ym")},">0",{ys("ym")},"<="&{d})'
            f['rec' + x] = f'=SUMIFS({zj("net")},{zj("cls")},1,{zj("cus_i")},{j},{zj("ym")},"<="&{d})'
        f.update({
            'balA': f'=ROUND({c("open")}+{c("revA")}-{c("recA")},2)',
            'balM': f'=ROUND({c("open")}+{c("revM")}-{c("recM")},2)',
            'yrRev': f'=ROUND({c("revM")}-{c("revA")},2)', 'yrRec': f'=ROUND({c("recM")}-{c("recA")},2)',
            'mRev': f'=ROUND({c("revM")}-{c("revP")},2)', 'mRec': f'=ROUND({c("recM")}-{c("recP")},2)',
        })
        for k in (0, 30, 90, 180):
            cut = f'(月末日-{c("term")}-{k + 1})'
            f[f'u{k}'] = (f'=ROUND(MAX(0,IF(开账日期-1<={cut},{c("open")},0)+SUMIFS({ys("rev")},{ys("cus_i")},{j},{ys("ok")},1,'
                          f'{ys("date_u")},"<="&{cut})-{c("recM")}),2)')
        f.update({
            'nd': f'=ROUND(MAX(0,{c("balM")}-{c("u0")}),2)',
            'last': f'=_xlfn.MAXIFS({zj("date_u")},{zj("cls")},1,{zj("cus_i")},{j},{zj("ym")},"<="&本月序)',
            'trM': f'=SUMIFS({ys("trips")},{ys("cus_i")},{j},{ys("ym")},本月序)',
            'tnM': f'=SUMIFS({ys("tons")},{ys("cus_i")},{j},{ys("ym")},本月序)',
            'trY': f'=SUMIFS({ys("trips")},{ys("cus_i")},{j},{ys("ym")},">="&年初序,{ys("ym")},"<="&本月序)',
            'tnY': f'=SUMIFS({ys("tons")},{ys("cus_i")},{j},{ys("ym")},">="&年初序,{ys("ym")},"<="&本月序)',
            'act': (f'=IF(AND({c("name")}<>"",OR(ABS({c("balA")})>0.005,ABS({c("yrRev")})>0.005,ABS({c("yrRec")})>0.005,'
                    f'ABS({c("balM")})>0.005)),1,0)'),
            'act2': f'=IF(AND({c("name")}<>"",OR({c("trY")}<>0,{c("tnY")}<>0,ABS({c("yrRev")})>0.005)),1,0)',
        })
        f['k'] = f'={c("act")}' if j == 0 else f'={K["k"]}{rr - 1}+{c("act")}'
        f['k2'] = f'={c("act2")}' if j == 0 else f'={K["k2"]}{rr - 1}+{c("act2")}'
        for k, val in f.items():
            helper(ws, rr, K[k], val, None if k == 'name' else (DATE if k == 'last' else MONEY))
    K.names(D0, D0 + N_KH)
    # suppliers
    G = GDS
    G.head(ws)
    cum = lambda key, x: {'A': md(key, 'C'), 'M': f'({md(key, "C")}+{md(key, "P")})', 'P': f'({md(key, "C")}+{md(key, "Q")})'}[x]
    vdn = {'A': 'vd_nA', 'M': 'vd_nM', 'P': 'vd_nM1'}
    for j in range(0, N_GY + 1):
        rr = D0 + j
        c = lambda k: f'{G[k]}{rr}'
        e = lambda k: r.at(GY, GYc[k], R0 + j - 1)
        f = {'j': j,
             'name': '="（单位没对上）"' if j == 0 else f'=TRIM({e("name")}&"")',
             'type_i': 0 if j == 0 else f'=N({e("type_i")})',
             'open': 0 if j == 0 else f'=N({e("open")})'}
        f['kind'] = f'=IF({c("type_i")}={GY_WAGE},2,IF({c("type_i")}={GY_LEASE},3,1))'
        for x, d in dates.items():
            f['dflt' + x] = '=' + '+'.join(f'(结算_{k}={j})*{cum(k, x)}' for k in UNIT_DEFAULT)
            f['outs' + x] = f'=SUMIFS({ys("outs")},{ys("sup_i")},{j},{ys("ym")},">0",{ys("ym")},"<="&{d})'
            f['int' + x] = f'=SUMPRODUCT((vd_vu={j})*vd_int*{vdn[x]})'
            f['veh' + x] = f'=SUMIFS(vd_cost,vd_vb,{j},vd_newv,1,vd_pm,"<="&{d})'
            f['fy' + x] = f'=SUMIFS({fy("pe")},{fy("sup_i")},{j},{fy("ym")},">0",{fy("ym")},"<="&{d})'
            f['pay' + x] = f'=SUMIFS({zj("net")},{zj("cls")},2,{zj("sup_i")},{j},{zj("ym")},"<="&{d})'
            f['acc' + x] = f'={c("dflt" + x)}+{c("outs" + x)}+{c("int" + x)}+{c("veh" + x)}+{c("fy" + x)}'
        f.update({
            'balA': f'=ROUND({c("open")}+{c("accA")}+{c("payA")},2)',
            'balM': f'=ROUND({c("open")}+{c("accM")}+{c("payM")},2)',
            'yrAcc': f'=ROUND({c("accM")}-{c("accA")},2)', 'yrPay': f'=ROUND({c("payA")}-{c("payM")},2)',
            'mAcc': f'=ROUND({c("accM")}-{c("accP")},2)', 'mPay': f'=ROUND({c("payP")}-{c("payM")},2)',
            'last': f'=_xlfn.MAXIFS({zj("date_u")},{zj("cls")},2,{zj("sup_i")},{j},{zj("ym")},"<="&本月序)',
            'act': (f'=IF(AND({c("name")}<>"",OR(ABS({c("balA")})>0.005,ABS({c("yrAcc")})>0.005,ABS({c("yrPay")})>0.005,'
                    f'ABS({c("balM")})>0.005)),1,0)'),
        })
        f['k'] = f'={c("act")}' if j == 0 else f'={G["k"]}{rr - 1}+{c("act")}'
        for k, val in f.items():
            helper(ws, rr, G[k], val, None if k == 'name' else (DATE if k == 'last' else MONEY))
    G.names(D0, D0 + N_GY)
    # 往来 categories
    Q = CGS
    Q.head(ws)
    for cidx in range(1, N_CAT + 1):
        rr = D0 + cidx - 1
        helper(ws, rr, Q['c'], cidx, INT)
        for k, d in (('orA', '年初点'), ('orM', '本月序')):
            helper(ws, rr, Q[k], f'=-SUMIFS({zj("net")},{zj("cls")},9,{zj("cat_i")},{cidx},{zj("ym")},"<="&{d})', MONEY)
    Q.names(D0, D0 + N_CAT - 1)


# ===================================================================================== 对账底稿
def build_dz(ws, r):
    ws['A1'] = '对账底稿（隐藏）：A＝运输统计每一行、B＝资金台帐每一行，选的客户、日期里要列的，排序键＝日期×100000＋行号（收款＋50000）'
    head(ws, 5, 'A', '运输统计', helper=True)
    head(ws, 5, 'B', '资金台帐', helper=True)
    sel, d0, d1 = '对账客户序', '对账起日', '对账止日'
    for n in range(1, N_YS + 1):
        er = R0 + n - 1
        ok, cus, du = (r.at(YS, YSc[k], er) for k in ('ok', 'cus_i', 'date_u'))
        helper(ws, D0 + n - 1, 'A', f'=IF(AND({ok}=1,{cus}={sel},{du}>={d0},{du}<={d1}),{du}*100000+{n},"")', INT)
    for n in range(1, N_ZJ + 1):
        er = R0 + n - 1
        cls, cus, du = (r.at(ZJ, ZJc[k], er) for k in ('cls', 'cus_i', 'date_u'))
        helper(ws, D0 + n - 1, 'B', f'=IF(AND({cls}=1,{cus}={sel},{du}>={d0},{du}<={d1}),{du}*100000+50000+{n},"")', INT)
    nm('dz_ys', loc(DZ, 'A', D0, D0 + N_YS - 1))
    nm('dz_zj', loc(DZ, 'B', D0, D0 + N_ZJ - 1))
