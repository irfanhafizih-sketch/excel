"""Report book hidden sheets, part 2 (底稿): 存货底稿 (每个商品每个月一次加权平均), 员工底稿 (每个员工每个月的业绩、提成), 月度底稿 (选的那一年
每个月和年前：利润表每个科目每个板块), 往来底稿 (每个往来单位的货款、押金、其他往来、借款), 账户底稿 (资金账户), 科目底稿 (科目余额)."""
from rbaseyc import *
from ledgeryc import M, mname, slot_sum, YK, acck

PL_SLOTS = [('zj', 'B', 'mi'), ('xs', 'B', 'mi'), ('xs', 'C', 'mi'), ('zl', 'B', 'mi'), ('zl', 'D', 'mr'), ('tz', 'B', 'mi'),
            ('zc', 'D', 'dmo'), ('fy', 'A', 'mi'), ('wt', 'A', 'mi'), ('wt', 'B', 'mi'), ('gz', 'A', 'mi'), ('sg', 'A', 'mi')]
H_SLOTS = [('zj', 'B', 'mi'), ('xs', 'A', 'mi'), ('zl', 'A', 'mi'), ('zl', 'C', 'mr'), ('zl', 'F', 'mr'), ('cg', 'B', 'mi'),
           ('zc', 'B', 'mi'), ('fy', 'B', 'mi'), ('wt', 'A', 'mi'), ('wt', 'B', 'mi'), ('sg', 'A', 'mi')]
D_SLOTS = [('zj', 'B', 'mi'), ('zl', 'E', 'mr'), ('wt', 'A', 'mi')]
O_SLOTS = [('zj', 'B', 'mi'), ('sg', 'A', 'mi')]
CASH_SLOTS = [('zj', 'A', 'mi'), ('zj', 'B', 'mi')]


class Table:
    """a 底稿 with a fixed number of rows (2..n+1); columns registered as names <prefix>_<key>"""
    def __init__(self, ws, prefix, n, note_text):
        self.ws, self.prefix, self.n = ws, prefix, n
        self.col = 1
        ws.sheet_state = 'hidden'
        self.cols = {}
        ws.cell(n + 3, 1, note_text).font = F_HELPER

    def reserve(self, keys):
        """give columns to keys in this order now (a column can refer to a later one)"""
        for k in keys:
            if k not in self.cols:
                self.cols[k] = CL(self.col)
                self.col += 1

    def add(self, key, fn, fmt=GEN, name=True):
        if key not in self.cols:
            self.cols[key] = CL(self.col)
            self.col += 1
        L_ = self.cols[key]
        ci = CI(L_)
        head(self.ws, 1, L_, f'{self.prefix}_{key}', helper=True)
        for i in range(self.n):
            x = 2 + i
            c = self.ws.cell(x, ci, fn(x, i))
            if fmt != GEN:
                c.number_format = fmt
        if name:
            nm(f'{self.prefix}_{key}', loc(self.ws.title, L_, 2, self.n + 1))
        return L_

    def c(self, key, x):
        return f'{self.cols[key]}{x}'


# ===================================================================== 存货底稿
def build_chd(ws):
    t = Table(ws, 'chd', N_SP * N_MON, '存货底稿：每个商品开账起每个月一行（月初、进货、出库、调整、加权平均单价、月末），存货尾差＝按月算的出库成本－每一行加起来的')
    c = t.c
    t.reserve(['g', 'm', 'key', 'act', 'pq', 'pv', 'sq', 'qU', 'qT', 'vT', 'zq', 'oq', 'ov', 'u', 'sva', 'tva', 'zv', 'cq', 'cv'])
    g_ = lambda i: i // N_MON + 1
    m_ = lambda i: i % N_MON + 1
    t.add('g', lambda x, i: g_(i), INT)
    t.add('m', lambda x, i: m_(i), INT)
    t.add('key', lambda x, i: g_(i) * 1000 + m_(i), '0')
    t.add('act', lambda x, i: f'=IF(AND(INDEX(sp_ok,{g_(i)})=1,{m_(i)}<=报最后月序),1,0)', INT)
    s = lambda rng, val: lambda x, i: f'=IF({c("act", x)}=0,0,SUMIF({rng},{c("key", x)},{val}))'
    t.add('pq', s('cg_gm', 'cg_qty'), QTYZ)
    t.add('pv', s('cg_gm', 'cg_amtu'), MONEY)
    t.add('sq', s('xs_gm', 'xs_qty'), QTYZ)
    t.add('qU', s('tz_gm', 'tz_qU'), QTYZ)
    t.add('qT', s('tz_gm', 'tz_qT'), QTYZ)
    t.add('vT', s('tz_gm', 'tz_vT'), MONEY)
    t.add('zq', s('zc_gq0', 'zc_gq'), QTYZ)
    t.add('oq', lambda x, i: f'=IF(INDEX(sp_ok,{g_(i)})=1,N(INDEX(sp_q0,{g_(i)})),0)' if m_(i) == 1 else f'={c("cq", x - 1)}', QTYZ)
    t.add('ov', lambda x, i: f'=IF(INDEX(sp_ok,{g_(i)})=1,N(INDEX(sp_v0,{g_(i)})),0)' if m_(i) == 1 else f'={c("cv", x - 1)}', MONEY)

    def u(x, i):
        g = g_(i)
        rc = (f'IF(N(INDEX(sp_rcost,{g}))>0,N(INDEX(sp_rcost,{g})),IF(AND(N(INDEX(sp_q0,{g}))>0,N(INDEX(sp_v0,{g}))>0),'
              f'N(INDEX(sp_v0,{g}))/N(INDEX(sp_q0,{g})),0))')
        prev = rc if m_(i) == 1 else f'IF({c("u", x - 1)}>0,{c("u", x - 1)},{rc})'
        return f'=IF(ROUND({c("oq", x)}+{c("pq", x)},6)>0,({c("ov", x)}+{c("pv", x)})/({c("oq", x)}+{c("pq", x)}),{prev})'
    t.add('u', u, '0.000000')
    t.add('sva', lambda x, i: f'=ROUND({c("sq", x)}*{c("u", x)},2)', MONEY)
    t.add('tva', lambda x, i: f'=ROUND({c("qU", x)}*{c("u", x)},2)', MONEY)
    t.add('zv', lambda x, i: f'=ROUND({c("zq", x)}*{c("u", x)},2)', MONEY)
    t.add('cq', lambda x, i: f'={c("oq", x)}+{c("pq", x)}-{c("sq", x)}+{c("qU", x)}+{c("qT", x)}-{c("zq", x)}', QTYZ)
    t.add('cv', lambda x, i: f'={c("ov", x)}+{c("pv", x)}-{c("sva", x)}+{c("tva", x)}+{c("vT", x)}-{c("zv", x)}', MONEY)
    # 存货尾差（每一行的成本四舍五入加起来，跟按月算的差几分）：这几栏没有别的格子用来算单价，不会循环
    t.add('rc', s('xs_gm', 'xs_cost'), MONEY)
    t.add('rv', s('tz_gm', 'tz_vU'), MONEY)
    t.add('rz', s('zc_gq0', 'zc_costu'), MONEY)
    t.add('td', lambda x, i: f'=ROUND(({c("rc", x)}-{c("sva", x)})+({c("tva", x)}-{c("rv", x)})+({c("rz", x)}-{c("zv", x)}),2)', MONEY)


# ===================================================================== 员工底稿
def comm(B, s_, ov):
    """提成：员工另填了比例（ov≥0）就按固定比例；不然按基础资料③的规则（固定比例、全额阶梯、超额累进；业绩是负数按阶梯1的比例扣）"""
    t_ = lambda i: f'报起点{s_}{i}'
    r_ = lambda i: f'报阶比{s_}{i}'
    full = '0'
    for i in range(1, N_TIER + 1):
        full = f'IF(AND({t_(i)}>=0,{B}>={t_(i)}),{r_(i)},{full})'
    prog = '+'.join(f'IF({t_(i)}<0,0,{r_(i)}*MAX(0,MIN({B},' + (f'IF({t_(i + 1)}<0,{B},{t_(i + 1)})' if i < N_TIER else B) +
                    f')-{t_(i)}))' for i in range(1, N_TIER + 1))
    return (f'IF({ov}>=0,ROUND({B}*{ov},2),CHOOSE(报方式{s_},ROUND({B}*报比例{s_},2),IF({B}<=0,ROUND({B}*{r_(1)},2),ROUND({B}*{full},2)),'
            f'IF({B}<=0,ROUND({B}*{r_(1)},2),ROUND({prog},2))))')


def build_ygd(ws):
    t = Table(ws, 'ygd', N_YG * N_MON, '员工底稿：每个员工开账起每个月一行：销售额、销售提成基数、租金、提成（月底计提）')
    c = t.c
    e_ = lambda i: i // N_MON + 1
    m_ = lambda i: i % N_MON + 1
    t.add('e', lambda x, i: e_(i), INT)
    t.add('m', lambda x, i: m_(i), INT)
    t.add('key', lambda x, i: e_(i) * 1000 + m_(i), '0')
    t.add('act', lambda x, i: f'=IF(AND(INDEX(yg_ok,{e_(i)})=1,{m_(i)}<=报最后月序),1,0)', INT)
    t.add('sp', lambda x, i: f'=IF({c("act", x)}=0,0,SUMIF(xs_ek,{c("key", x)},xs_amtu))', MONEY)
    t.add('sb', lambda x, i: f'=IF({c("act", x)}=0,0,SUMIF(xs_ek,{c("key", x)},xs_cb))', MONEY)
    t.add('rp', lambda x, i: f'=IF({c("act", x)}=0,0,SUMIF(zl_ek,{c("key", x)},zl_amtu))', MONEY)
    t.add('cs', lambda x, i: f'=IF({c("act", x)}=0,0,{comm(c("sb", x), "s", f"INDEX(yg_rs_u,{e_(i)})")})', MONEY)
    t.add('cr', lambda x, i: f'=IF({c("act", x)}=0,0,{comm(c("rp", x), "r", f"INDEX(yg_rr_u,{e_(i)})")})', MONEY)
    t.add('ct', lambda x, i: f'={c("cs", x)}+{c("cr", x)}', MONEY)


# ===================================================================== 月度底稿
YROWS = 13                     # 第 0 行＝开账到年初前（年前），1～12＝选的那一年每个月


def ycol(kind, pk, s):
    return f'{kind}_{pk}{s}'


def build_ydd(ws):
    t = Table(ws, 'ydd', YROWS, '月度底稿：第 0 行＝开账到上一年年底，1～12 行＝选的那一年每个月：每个损益科目每个板块的发生额（借正贷负；b＝录入的业务，'
                               's＝月底的系统凭证：提成、折旧、摊销、存货尾差）')
    c = t.c
    t.add('r', lambda x, i: i, INT)
    t.add('lo', lambda x, i: '=1' if i == 0 else f'=年基序+{i}', INT)
    t.add('hi', lambda x, i: '=年初序' if i == 0 else f'=年基序+{i}', INT)
    t.add('v', lambda x, i: f'=IF(AND({c("lo", x)}>=1,{c("hi", x)}>={c("lo", x)},{c("lo", x)}<={N_MON}),1,0)', INT)
    mon = lambda x: [f'">="&{c("lo", x)}', f'"<="&{c("hi", x)}']
    for pk in PL_KEYS:
        for s in (1, 2, 3):
            key = K[pk] * E4 + s
            t.add(ycol('b', pk, s), lambda x, i, key=key: f'=IF({c("v", x)}=0,0,{slot_sum([str(key)], mon(x), slots=PL_SLOTS)})', MONEY)
    for pk in PL_KEYS:
        for s in (1, 2, 3):
            key = K[pk] * E4 + s
            def f(x, i, pk=pk, s=s, key=key):
                out = []
                if pk == 'sell' and s in (1, 2):
                    col_ = 'ygd_cs' if s == 1 else 'ygd_cr'
                    out.append(f'SUMIFS({col_},ygd_m,">="&{c("lo", x)},ygd_m,"<="&{c("hi", x)})')
                if pk in DEP_KM:
                    out.append(f'SUMIF(zc_pk,{key},{"zc_dc_y0" if i == 0 else f"zc_dp{i}"})')
                out.append(f'SUMIF(fy_pk,{key},{"fy_am_y0" if i == 0 else f"fy_am{i}"})')
                if pk == 'cogs' and s == 1:
                    out.append(f'-SUMIFS(chd_td,chd_m,">="&{c("lo", x)},chd_m,"<="&{c("hi", x)})')
                return f'=IF({c("v", x)}=0,0,ROUND({"+".join(out)},2))'
            t.add(ycol('s', pk, s), f, MONEY)
    allk = [ycol(kd, pk, s) for kd in ('b', 's') for pk in PL_KEYS for s in (1, 2, 3)]
    t.add('pl', lambda x, i: '=' + '+'.join(c(k, x) for k in allk), MONEY)
    t.add('np', lambda x, i: f'=-{c("pl", x)}', MONEY)
    for s in (1, 2, 3):
        ks = [ycol(kd, pk, s) for kd in ('b', 's') for pk in PL_KEYS if pk != 'itax']
        t.add(f'sp{s}', lambda x, i, ks=ks: '=-(' + '+'.join(c(k, x) for k in ks) + ')', MONEY)       # 板块利润（不含所得税）
        t.add(f'rv{s}', lambda x, i, s=s: '=-(' + '+'.join(c(ycol(kd, pk, s), x) for kd in ('b', 's') for pk in ('rev', 'orev')) + ')',
              MONEY)
    t.add('itx', lambda x, i: '=' + '+'.join(c(ycol(kd, 'itax', s), x) for kd in ('b', 's') for s in (1, 2, 3)), MONEY)
    # 公共分到两个板块（只在板块利润表用）：按收入（那个月两个板块的收入比例）或按比例；年前那一行不分
    t.add('sh1', lambda x, i: ('=0' if i == 0 else
                               f'=IF(报分摊码=3,报销售比例,IF(AND(报分摊码=2,{c("rv1", x)}+{c("rv2", x)}>0.005),'
                               f'MAX(0,{c("rv1", x)})/(MAX(0,{c("rv1", x)})+MAX(0,{c("rv2", x)})),0))'), '0.0000')
    t.add('al', lambda x, i: '=0' if i == 0 else f'=IF(OR(报分摊码=3,AND(报分摊码=2,{c("rv1", x)}+{c("rv2", x)}>0.005)),1,0)', INT)
    t.add('a1', lambda x, i: f'=ROUND({c("sp3", x)}*{c("al", x)}*{c("sh1", x)},2)', MONEY)
    t.add('a2', lambda x, i: f'=ROUND({c("sp3", x)}*{c("al", x)},2)-{c("a1", x)}', MONEY)
    t.add('wd', lambda x, i: f'=IF({c("v", x)}=0,0,SUMIFS(zj_aB,zj_kB,{K["div"] * E4},zj_mi,">="&{c("lo", x)},zj_mi,"<="&{c("hi", x)}))', MONEY)
    t.add('td', lambda x, i: f'=IF({c("v", x)}=0,0,SUMIFS(chd_td,chd_m,">="&{c("lo", x)},chd_m,"<="&{c("hi", x)}))', MONEY)
    ROWS['ydd'] = t.cols


# ===================================================================== 往来底稿（第 0 行＝没有往来单位的：应付设备款、没单位的其他往来、借款）
PT = [('y0', '年初序'), ('m0', '月初序'), ('m1', '末序')]


def build_wld(ws):
    t = Table(ws, 'wl', N_DW + 1, '往来底稿：第 1 行＝没有往来单位的（应付设备款、期初余额表的其他往来、借款），下面每个往来单位一行：'
                                  '货款 h、押金 d、其他往来 o、借款 l（借正贷负）在年初、月初、月末的余额')
    c = t.c
    t.add('p', lambda x, i: i, INT)
    t.add('ok', lambda x, i: 1 if i == 0 else f'=INDEX(dw_ok,{i})', INT)
    t.add('ti', lambda x, i: 0 if i == 0 else f'=INDEX(dw_type_i,{i})', INT)
    t.add('kh', lambda x, i: K['ap'] if i == 0 else f'=INDEX(dw_kh,{i})', INT)
    qc = lambda code: f'SUMIFS(qc_amt,qc_it,{code},qc_ok,1)'
    h0 = lambda i: '0' if i == 0 else f'(N(INDEX(dw_ar0,{i}))-N(INDEX(dw_ap0,{i})))'
    d0 = lambda i: '0' if i == 0 else f'-N(INDEX(dw_dep0,{i}))'
    o0 = lambda i: f'({qc(5)}-{qc(6)})' if i == 0 else f'N(INDEX(dw_o0,{i}))'
    l0 = lambda i: f'-{qc(7)}' if i == 0 else f'-N(INDEX(dw_ln0,{i}))'
    for kind, open_f, key_f, slots in (('h', h0, lambda x, i: f'{c("kh", x)}*{E4}+{i}', H_SLOTS),
                                       ('d', d0, lambda x, i: f'{K["dep"] * E4 + i}', D_SLOTS),
                                       ('o', o0, lambda x, i: f'{K["oth"] * E4 + i}', O_SLOTS),
                                       ('l', l0, lambda x, i: f'{K["loan"] * E4 + i}', O_SLOTS)):
        t.add(f'{kind}0', lambda x, i, open_f=open_f: f'=IF({c("ok", x)}=0,0,{open_f(i)})', MONEY)
        for pt, tt in PT:
            t.add(f'{kind}_{pt}', lambda x, i, kind=kind, key_f=key_f, slots=slots, tt=tt: (
                f'=IF({c("ok", x)}=0,0,{c(kind + "0", x)}+{slot_sum([key_f(x, i)], ['">=1"', f'"<="&{tt}'], slots=slots)})'), MONEY)
    # 选的这个月：销售、租金、赔偿（给客户的），收付的钱
    t.add('sm', lambda x, i: f'=IF(OR({i}=0,{c("ok", x)}=0),0,SUMIF(xs_pm,{i}*1000+凭月,xs_amtu))', MONEY)
    t.add('rm', lambda x, i: (f'=IF(OR({i}=0,{c("ok", x)}=0),0,SUMIF(zl_pm,{i}*1000+凭月,zl_amtu)+SUMIF(zl_pmr,{i}*1000+凭月,zl_compu))'),
          MONEY)
    t.add('cm', lambda x, i: f'=IF({c("ok", x)}=0,0,SUMIFS(zj_aB,zj_kB,{c("kh", x)}*{E4}+{i},zj_mi,凭月))', MONEY)
    t.add('sy', lambda x, i: f'=IF(OR({i}=0,{c("ok", x)}=0),0,SUMIFS(xs_amtu,xs_p,{i},xs_mi,">="&年起序,xs_mi,"<="&末序,xs_ok,1))', MONEY)
    t.add('ry', lambda x, i: (f'=IF(OR({i}=0,{c("ok", x)}=0),0,SUMIFS(zl_amtu,zl_p,{i},zl_mi,">="&年起序,zl_mi,"<="&末序,zl_ok,1)'
                              f'+SUMIFS(zl_compu,zl_p,{i},zl_mr,">="&年起序,zl_mr,"<="&末序,zl_ok,1))'), MONEY)
    # 资产负债表按每个单位分正负：客户的货款正＝应收、负＝预收；别的正＝预付、负＝应付
    for pt, _tt in PT:
        h = lambda x, pt=pt: c(f'h_{pt}', x)
        cust = lambda x: f'{c("ti", x)}=1'
        t.add(f'ar_{pt}', lambda x, i, h=h, cust=cust: f'=IF({cust(x)},MAX(0,{h(x)}),0)', MONEY)
        t.add(f'adv_{pt}', lambda x, i, h=h, cust=cust: f'=IF({cust(x)},MAX(0,-{h(x)}),0)', MONEY)
        t.add(f'pre_{pt}', lambda x, i, h=h, cust=cust: f'=IF({cust(x)},0,MAX(0,{h(x)}))', MONEY)
        t.add(f'ap_{pt}', lambda x, i, h=h, cust=cust: f'=IF({cust(x)},0,MAX(0,-{h(x)}))', MONEY)


# ===================================================================== 账户底稿
def build_zhd(ws):
    t = Table(ws, 'zh', N_ACC, '账户底稿：每个资金账户开账余额、年初、月初、月末余额，本月、本年的收入、支出（内部转账算进去）')
    c = t.c
    t.add('a', lambda x, i: i + 1, INT)
    t.add('ok', lambda x, i: f'=INDEX(ac_ok,{i + 1})', INT)
    t.add('k', lambda x, i: f'=IF({c("ok", x)}=0,0,{acck(f"INDEX(ac_t,{i + 1})")}*{E4}+{i + 1})', '0')
    t.add('open', lambda x, i: f'=IF({c("ok", x)}=0,0,N(INDEX(ac_open,{i + 1})))', MONEY)
    for pt, tt in PT:
        t.add(f'b_{pt}', lambda x, i, tt=tt: (f'=IF({c("ok", x)}=0,0,{c("open", x)}+'
                                              f'{slot_sum([c("k", x)], ['">=1"', f'"<="&{tt}'], slots=CASH_SLOTS)})'), MONEY)
    mm = ['凭月']
    yy = ['">="&年起序', '"<="&末序']
    t.add('im', lambda x, i: f'=IF(OR({c("ok", x)}=0,凭月=0),0,{slot_sum([c("k", x)], mm, ">0", CASH_SLOTS)})', MONEY)
    t.add('om', lambda x, i: f'=IF(OR({c("ok", x)}=0,凭月=0),0,-{slot_sum([c("k", x)], mm, "<0", CASH_SLOTS)})', MONEY)
    t.add('iy', lambda x, i: f'=IF(OR({c("ok", x)}=0,末序<1),0,{slot_sum([c("k", x)], yy, ">0", CASH_SLOTS)})', MONEY)
    t.add('oy', lambda x, i: f'=IF(OR({c("ok", x)}=0,末序<1),0,-{slot_sum([c("k", x)], yy, "<0", CASH_SLOTS)})', MONEY)


# ===================================================================== 科目底稿（每个一级科目：开账、年初、月初、月末余额，本月、本年借方贷方发生额）
def build_kmd(ws):
    t = Table(ws, 'kmd', N_KM, '科目底稿：每个科目开账、年初、月初、月末的余额（借正贷负），本月、本年的借方、贷方发生额（含月底的系统凭证和结转损益）')
    c = t.c
    qc = lambda code: f'SUMIFS(qc_amt,qc_it,{code},qc_ok,1)'
    keys = [k for k, *_x in KM]
    t.add('i', lambda x, i: i + 1, INT)
    t.add('code', lambda x, i: KM[i][1], GEN)
    t.add('name', lambda x, i: KM[i][2], GEN)
    acc_types = {'cash': [1], 'bank': [2], 'ocash': [3, 4, 5, 6]}

    def op(x, i):
        k = keys[i]
        if k in acc_types:
            return '=' + '+'.join(f'SUMIFS(ac_open,ac_ok,1,ac_t,{t_})' for t_ in acc_types[k])
        f = {'ar': 'SUMIFS(dw_ar0,dw_ok,1,dw_type_i,1)-SUMIFS(dw_ap0,dw_ok,1,dw_type_i,1)',
             'ap': 'SUMIFS(dw_ar0,dw_ok,1,dw_type_i,"<>1")-SUMIFS(dw_ap0,dw_ok,1,dw_type_i,"<>1")',
             'dep': '-SUMIFS(dw_dep0,dw_ok,1)', 'oth': f'SUMIFS(dw_o0,dw_ok,1)+{qc(5)}-{qc(6)}',
             'loan': f'-SUMIFS(dw_ln0,dw_ok,1)-{qc(7)}', 'inv': 'SUMIFS(sp_v0,sp_ok,1)',
             'fa': 'SUMIFS(zc_costu,zc_op,1,zc_ok,1)', 'acd': '-SUMIFS(zc_preu,zc_op,1,zc_ok,1)', 'pay': '-SUMIFS(yg_w0,yg_ok,1)',
             'ppd': qc(4), 'tax': f'-{qc(2)}', 'wh': f'-{qc(3)}', 'cap': f'-{qc(1)}'}.get(k)
        if k == 're':
            others = [f'{t.cols["op"]}{2 + j}' for j, kk in enumerate(keys) if kk != 're' and j < i]
            later = [j for j, kk in enumerate(keys) if kk != 're' and j > i]
            assert not later or all(keys[j] in PL_KEYS + ['div', 'ytd'] for j in later), 're must come after the balance accounts'
            return '=-(' + '+'.join(others) + ')'
        return '=' + (f or '0')
    t.add('op', op, MONEY)
    krange = lambda i: [f'">="&{(i + 1) * E4}', f'"<"&{(i + 2) * E4}']
    upto_ = lambda tt: ['">=1"', f'"<="&{tt}']
    ymon = ['">="&年起序', '"<="&末序']
    is_pl = lambda i: keys[i] in PL_KEYS

    # 系统凭证（月底自动的）的累计：存货尾差、累计折旧、待摊摊销、提成
    def sys_cum(i, pt):
        k = keys[i]
        tt = dict(PT)[pt]
        return {'inv': f'SUMIFS(chd_td,chd_m,">=1",chd_m,"<="&{tt})', 'acd': f'-SUM(zc_dc_{pt})', 'ppd': f'-SUM(fy_am_{pt})',
                'pay': f'-SUMIFS(ygd_ct,ygd_m,">=1",ygd_m,"<="&{tt})'}.get(k, '0')

    for pt, tt in PT:
        def bal(x, i, pt=pt, tt=tt):
            k = keys[i]
            if is_pl(i):
                return '=0'
            if k in ('ytd', 're', 'div'):
                return f'={ANALYTIC[k](pt)}'
            return f'={c("op", x)}+IF({tt}<1,0,{slot_sum(krange(i), upto_(tt))})+IF({tt}<1,0,{sys_cum(i, pt)})'
        t.add(f'b_{pt}', bal, MONEY)

    # 本月、本年的借方、贷方
    yd = ROWS['ydd']
    ydr = lambda col_: f"'{YDD}'!${col_}$3:${col_}${2 + YROWS - 1}"          # 月度底稿 1～12 行
    in_year = f"('{YDD}'!$A$3:$A${2 + YROWS - 1}<=选月)"

    def sysm(i, sign):
        """系统凭证、结转损益在选的这个月的借方（sign=1）或贷方（sign=-1）"""
        k = keys[i]
        pos = (lambda v: f'MAX(0,{v})') if sign > 0 else (lambda v: f'MAX(0,-({v}))')
        if is_pl(i):
            ydv = lambda kd, s: f"INDEX({ydr(yd[ycol(kd, k, s)])},选月)"
            parts = [pos(ydv('s', s)) for s in (1, 2, 3)]
            parts += [pos(f'-({ydv("b", s)}+{ydv("s", s)})') for s in (1, 2, 3)]          # 结转损益
            return '+'.join(parts)
        if k == 'inv':
            return pos(f'SUMIFS(chd_td,chd_m,凭月)')
        if k == 'acd':
            return pos('-(SUM(zc_dc_m1)-SUM(zc_dc_m0))')
        if k == 'ppd':
            return pos('-(SUM(fy_am_m1)-SUM(fy_am_m0))')
        if k == 'pay':
            return f'SUMIFS(ygd_ct,ygd_m,凭月,ygd_ct,"{"<0" if sign > 0 else ">0"}")*{-1 if sign > 0 else 1}'
        if k in ('ytd', 're', 'div'):
            return ANALYTIC_M[k](sign)
        return '0'

    def sysy(i, sign):
        """系统凭证、结转损益在本年（1 月到选的月份）的借方或贷方"""
        k = keys[i]
        if is_pl(i):
            parts = []
            for s in (1, 2, 3):
                sv = ydr(yd[ycol('s', k, s)])
                bv = ydr(yd[ycol('b', k, s)])
                if sign > 0:
                    parts.append(f'SUMPRODUCT({in_year}*({sv}>0)*{sv})')
                    parts.append(f'SUMPRODUCT({in_year}*(({bv}+{sv})<0)*(-({bv}+{sv})))')
                else:
                    parts.append(f'SUMPRODUCT({in_year}*({sv}<0)*(-{sv}))')
                    parts.append(f'SUMPRODUCT({in_year}*(({bv}+{sv})>0)*({bv}+{sv}))')
            return '+'.join(parts)
        if k == 'inv':
            tdr = ydr(yd['td'])
            return (f'SUMPRODUCT({in_year}*({tdr}>0)*{tdr})' if sign > 0 else f'SUMPRODUCT({in_year}*({tdr}<0)*(-{tdr}))')
        if k == 'acd':
            return '0' if sign > 0 else '(SUM(zc_dc_m1)-SUM(zc_dc_y0))'
        if k == 'ppd':
            return '0' if sign > 0 else '(SUM(fy_am_m1)-SUM(fy_am_y0))'
        if k == 'pay':
            op_ = '"<0"' if sign > 0 else '">0"'
            return f'{-1 if sign > 0 else 1}*SUMIFS(ygd_ct,ygd_m,">="&年起序,ygd_m,"<="&末序,ygd_ct,{op_})'
        if k in ('ytd', 're', 'div'):
            return ANALYTIC_Y[k](sign)
        return '0'

    t.add('dm', lambda x, i: f'=IF(凭月=0,0,{slot_sum(krange(i), ["凭月"], ">0")}+{sysm(i, 1)})', MONEY)
    t.add('cm', lambda x, i: f'=IF(凭月=0,0,-{slot_sum(krange(i), ["凭月"], "<0")}+{sysm(i, -1)})', MONEY)
    t.add('dy', lambda x, i: f'=IF(末序<1,0,{slot_sum(krange(i), ymon, ">0")}+{sysy(i, 1)})', MONEY)
    t.add('cy', lambda x, i: f'=IF(末序<1,0,-{slot_sum(krange(i), ymon, "<0")}+{sysy(i, -1)})', MONEY)
    ROWS['kmd'] = t.cols


# ---------------------------------------------------------------- 本年利润、利润分配（月底结转损益，12 月把本年利润、股东取款转未分配利润）
def _ynp(upto_row):
    """本年 1 月到第 upto_row 个月的净利润（月度底稿）"""
    return f"SUMPRODUCT(('{YDD}'!$A$3:$A$14<={upto_row})*'{YDD}'!${ROWS['ydd']['np']}$3:${ROWS['ydd']['np']}$14)"


def _ywd(upto_row):
    return f"SUMPRODUCT(('{YDD}'!$A$3:$A$14<={upto_row})*'{YDD}'!${ROWS['ydd']['wd']}$3:${ROWS['ydd']['wd']}$14)"


def _y0np():
    return f"INDEX('{YDD}'!${ROWS['ydd']['np']}$2:${ROWS['ydd']['np']}$2,1)"


def _y0wd():
    return f"INDEX('{YDD}'!${ROWS['ydd']['wd']}$2:${ROWS['ydd']['wd']}$2,1)"


def _re_open():
    return f"INDEX(kmd_op,{K['re']})"


def _analytic(k, pt):
    """余额（借正贷负）：本年利润＝本年到这个月的净利润（12 月底已经转走＝0）；股东取款＝本年取的（12 月底转走）；
    未分配利润＝开账倒算＋以前年度的净利润－以前年度的取款（12 月底再加本年的）"""
    upto_row = {'y0': '0', 'm0': '(选月-1)', 'm1': '选月'}[pt]
    dec = {'y0': 'TRUE', 'm0': 'FALSE', 'm1': '(选月=12)'}[pt]
    tt = dict(PT)[pt]
    if k == 'ytd':
        return f'IF(OR({tt}<1,{dec}),0,-{_ynp(upto_row)})'
    if k == 'div':
        return f'IF(OR({tt}<1,{dec}),0,{_ywd(upto_row)})'
    # re
    return f'{_re_open()}-IF({tt}<1,0,{_y0np()}-{_y0wd()}+IF({dec},{_ynp(upto_row)}-{_ywd(upto_row)},0))'


ANALYTIC = {k: (lambda pt, k=k: _analytic(k, pt)) for k in ('ytd', 're', 'div')}


def _ana_m(k, sign):
    """本月的借方（sign=1）、贷方（-1）：结转损益（本年利润）、12 月的年末结转"""
    np_ = f"INDEX('{YDD}'!${ROWS['ydd']['np']}$3:${ROWS['ydd']['np']}$14,选月)"
    pos = (lambda v: f'MAX(0,{v})') if sign > 0 else (lambda v: f'MAX(0,-({v}))')
    dec = '(选月=12)'
    if k == 'ytd':           # 结转：贷 净利润；12 月：借 本年净利润
        return f'{pos("-" + np_)}+IF({dec},{pos(_ynp("12"))},0)'
    if k == 're':            # 12 月：贷 本年净利润、借 本年取款
        return f'IF({dec},{pos("-" + _ynp("12"))}+{pos(_ywd("12"))},0)'
    return f'IF({dec},{pos("-" + _ywd("12"))},0)'       # div：12 月贷 本年取款（取款的借方在业务分录里）


def _ana_y(k, sign):
    """本年（1 月到选的月份）"""
    npr = f"'{YDD}'!${ROWS['ydd']['np']}$3:${ROWS['ydd']['np']}$14"
    rows_ = f"('{YDD}'!$A$3:$A$14<=选月)"
    dec = '(选月=12)'
    if k == 'ytd':
        close = (f'SUMPRODUCT({rows_}*({npr}<0)*(-{npr}))' if sign > 0 else f'SUMPRODUCT({rows_}*({npr}>0)*{npr})')
        ye = f'IF({dec},MAX(0,{"" if sign > 0 else "-"}({_ynp("12")})),0)'
        return f'{close}+{ye}'
    return _ana_m(k, sign)


ANALYTIC_M = {k: (lambda sign, k=k: _ana_m(k, sign)) for k in ('ytd', 're', 'div')}
ANALYTIC_Y = {k: (lambda sign, k=k: _ana_y(k, sign)) for k in ('ytd', 're', 'div')}
