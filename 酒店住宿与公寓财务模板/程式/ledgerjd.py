"""Report book hidden sheets, part 1 (酒店公寓): 列表 (首页选的年月、录入本的设置), 主档镜像 (the entry lists read by position) and the mirrors of the
light entry sheets: one row per entry row (row 2 = entry row R0), read by position INDEX(src_<表>_<栏>, ROW()+2) only when the row's
有内容 flag is 1, then each row's voucher lines (slots A, B, …: 科目键 k, 金额 a (借正贷负), month) and the keys the 底稿 add up.
Every mirror ends with a ▲ row; every name of a mirror column includes it (rows inserted above it make the mirror longer).
Every formula of a mirror row refers to its own row only (or $X$2:X<row>), so a copied row works anywhere."""
from rbasejd import *

M = {}               # (prefix, key) -> column letter
MROWS = {}           # prefix -> (first data row, last data row, sentinel row)
PREFIX = {ZJ: 'zj', ZS: 'zs', GY: 'gy', ZC: 'zc', FY: 'fy', WT: 'wt', GZ: 'gz', SG: 'sg'}
OFF = R0 - 2         # mirror row x reads entry row x + OFF


def mname(prefix, key):
    return f'{prefix}_{key}'


def mcol(prefix, key):
    return M[(prefix, key)]


def _reg(ws, prefix, key, col_, r0, r1):
    M[(prefix, key)] = col_
    nm(mname(prefix, key), loc(ws.title, col_, r0, r1))


class Mirror:
    """a mirror sheet: rows 2..cap+1 data, cap+2 the ▲ row"""
    def __init__(self, ws, r, sheet, prefix, cap):
        self.ws, self.r, self.sheet, self.prefix, self.cap = ws, r, sheet, prefix, cap
        self.r1 = cap + 1
        self.rs = cap + 2
        self.col = 1
        MROWS[prefix] = (2, self.r1, self.rs)
        ws.sheet_state = 'hidden'
        ws.cell(self.rs, 1, SENT).font = F_WARN
        self.cmap = SPECS[sheet][1]

    def _new(self, key, header=None):
        L_ = CL(self.col)
        head(self.ws, 1, L_, header or f'{self.prefix}_{key}', helper=True)
        _reg(self.ws, self.prefix, key, L_, 2, self.rs)
        self.col += 1
        return L_

    def read(self, keys):
        """the first key must be 'flag'; keys ending '$' are text"""
        assert keys[0] == 'flag'
        F = self._new('flag')
        name = self.r.src(self.sheet, self.cmap['flag'])
        for x in range(2, self.r1 + 1):
            self.ws.cell(x, CI(F), f'=N(INDEX({name},ROW()+{OFF}))')
        for key in keys[1:]:
            txt = key.endswith('$')
            k = key.rstrip('$')
            L_ = self._new(k)
            name = self.r.src(self.sheet, self.cmap[k])
            for x in range(2, self.r1 + 1):
                f = (f'=IF(${F}{x}=0,"",INDEX({name},ROW()+{OFF})&"")' if txt else
                     f'=IF(${F}{x}=0,0,N(INDEX({name},ROW()+{OFF})))')
                self.ws.cell(x, CI(L_), f)

    def local(self, key, fn, fmt=GEN):
        """a computed column: fn(x) -> formula of row x (refer to same-row cells through c(key))"""
        L_ = self._new(key)
        for x in range(2, self.r1 + 1):
            c = self.ws.cell(x, CI(L_), fn(x))
            if fmt != GEN:
                c.number_format = fmt
        return L_

    def c(self, key, x):
        return f'{M[(self.prefix, key)]}{x}'

    def run(self, key, x):
        """$X$2:X<x> (from the first mirror row down to this row)"""
        L_ = M[(self.prefix, key)]
        return f'${L_}$2:{L_}{x}'

    def rank(self, vm_key, vr_key, mk_key):
        """the voucher's number among this source's vouchers of its month (row order), and the key 月序×E5＋第几张"""
        self.local(vr_key, lambda x: f'=IF({self.c(vm_key, x)}=0,0,COUNTIF({self.run(vm_key, x)},{self.c(vm_key, x)}))', INT)
        self.local(mk_key, lambda x: f'=IF({self.c(vm_key, x)}=0,0,{self.c(vm_key, x)}*{E5}+{self.c(vr_key, x)})', '0')


def kh(p):
    """the 往来单位 p's 货款 科目序 (客户 1122, the others 2202); 0 → 应付账款 (no unit: 应付设备款)"""
    return f'IF({p}>0,INDEX(dw_kh,{p}),{K["ap"]})'


def plk(code):
    """利润表项目码 (PL_ITEMS 1..11) → 科目序"""
    return f'CHOOSE({code},{",".join(str(K[PL_ITEM_KM[i]]) for i in range(1, 12))})'


def acck(t):
    """资金账户类型码 → 科目序"""
    return f'CHOOSE(MAX(1,{t}),{",".join(str(K[ACC_KM[i]]) for i in range(1, len(ACC_TYPES) + 1))})'


NPT = 13              # 选的那一年的 13 个点：k＝0（年初，上一年年底）、1～12（每个月月底）
PTS = list(range(NPT))
YK = list(range(1, 13))


# ===================================================================== 列表
def sheet_lb(ws, r):
    ws.sheet_state = 'hidden'
    ws['A1'] = '首页选的年月，录入本的设置（报表本自己的名称都叫 报…，跟录入本的不一样）；点月 k、点日 k＝选的那一年第 k 个月底（0＝年初），最多算到最后记账那个月'
    home = f"'{HOME}'!"
    e = r.exp
    items = [('报开账日', f'=N({e("开账日")})', DATE),
             ('报账套名', f'={e("账套名称")}&""', GEN),
             ('报分摊码', f'=MAX(1,N({e("分摊方式码")}))', INT),
             ('报酒店比例', f'=N({e("酒店分摊比例")})', '0.0000'),
             ('报默认账期', f'=N({e("默认账期")})', INT),
             ('报最后日', f'=N({e("最后记录日")})', DATE),
             ('报最后月序', f'=MAX(1,N({e("最后月序")}))', INT),
             ('报散客序', f'=N({e("散客序")})', INT),
             ('报看到期日', f'=N({e("看到期日")})', DATE)]
    last_d = 'EDATE(报开账日,报最后月序-1)'
    items += [('选年', f"=IF(ISNUMBER({home}$B$4),INT({home}$B$4),YEAR({last_d}))", INT),
              ('选月', (f"=IF(ISNUMBER({home}$D$4),MAX(1,MIN(12,INT({home}$D$4))),IF(ISNUMBER({home}$B$4),"
                       f"IF(INT({home}$B$4)=YEAR({last_d}),MONTH({last_d}),12),MONTH({last_d})))"), INT),
              ('月末序', f'={mi_of("选年", "选月")}', INT),
              ('年基序', f'={mi_of("选年", "0")}', INT),
              ('年初序', f'=MAX(0,MIN({N_MON},年基序))', INT),
              ('年起序', '=MAX(1,年基序+1)', INT),
              ('本月序', f'=IF(AND(月末序>=1,月末序<={N_MON}),月末序,-1)', INT),
              ('末序', f'=MAX(0,MIN({N_MON},月末序))', INT),
              ('月初序', '=MAX(0,MIN(末序,月末序-1))', INT),
              ('月末日', '=DATE(选年,选月+1,0)', DATE),
              ('月初日', '=DATE(选年,选月,1)', DATE),
              ('年初日', '=DATE(选年,1,1)', DATE),
              ('期间名', '=选年&"年"&选月&"月"', GEN),
              ('月天数', '=IF(本月序<1,0,月末日-MAX(月初日,报开账日)+1)', INT),
              ('年天数', '=IF(末序<1,0,月末日-MAX(年初日,报开账日)+1)', INT),
              ('凭月', '=IF(本月序>=1,本月序,0)', INT)]
    for k in PTS:
        items.append((f'点月{k}', f'=MIN(年基序+{k},报最后月序,{N_MON})', INT))
    for k in PTS:
        items.append((f'点日{k}', f'=IF(点月{k}<1,0,EOMONTH(报开账日,点月{k}-1))', DATE))
    hidden_names(ws, items, 'A', 'B', row0=3)
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 14


# ===================================================================== 主档镜像
MZD_BLOCKS = [
    ('ac', JC, ACC0, N_ACC, [('name$', ACCc['name']), ('t', JCh['acc_t']), ('ok', JCh['acc_ok']), ('open', ACCc['open'])]),
    ('lb', LB, R0, N_CAT, [('name$', LBc['name']), ('ct', LBc['ct']), ('plc', LBc['plc']), ('cfc', LBc['cfc']), ('ok', LBc['ok'])]),
    ('fj', FJ, R0, N_FJ, [('no$', FJc['no']), ('seg_i', FJc['seg_i']), ('ok', FJc['ok']), ('type$', FJc['type']), ('start', FJc['start']),
                          ('stop', FJc['stop'])]),
    ('dw', DW, R0, N_DW, [('name$', DWc['name']), ('type_i', DWc['type_i']), ('kh', DWc['kh']), ('ok', DWc['ok']), ('days', DWc['days']),
                          ('ar0', DWc['ar0']), ('ap0', DWc['ap0']), ('dep0', DWc['dep0']), ('o0', DWc['o0']), ('ln0', DWc['ln0']),
                          ('commu', DWc['commu'])]),
    ('yg', YG, R0, N_YG, [('name$', YGc['name']), ('ok', YGc['ok']), ('seg_i', YGc['seg_i']), ('to_i', YGc['to_i']), ('w0', YGc['w0'])]),
    ('qc', QC, R0, N_QC, [('it', QCc['it']), ('amt', QCc['amt']), ('ok', QCc['ok'])]),
]


def sheet_mzd(ws, r):
    ws.sheet_state = 'hidden'
    col = 1
    for prefix, sheet, row0, n, cols in MZD_BLOCKS:
        off = row0 - 2
        for key, ecol in cols:
            txt = key.endswith('$')
            k = key.rstrip('$')
            L_ = CL(col)
            head(ws, 1, L_, f'{prefix}_{k}', helper=True)
            name = r.src(sheet, ecol)
            for x in range(2, n + 2):
                ws.cell(x, col, f'=INDEX({name},ROW()+{off})&""' if txt else f'=N(INDEX({name},ROW()+{off}))')
            nm(f'{prefix}_{k}', loc(ws.title, L_, 2, n + 1))
            col += 1
        col += 1
    ROWS['mzd'] = True


# ===================================================================== the light-sheet mirrors
def slot(m, X, key_f, amt_f):
    """voucher line X: 科目键 k<X> and 金额 a<X> (借正贷负)"""
    m.local(f'k{X}', key_f, '0')
    m.local(f'a{X}', amt_f, MONEY)


def debit_total(m, key, slots):
    m.local(key, lambda x: '=' + '+'.join(f'MAX(0,{m.c("a" + s_, x)})' for s_ in slots), MONEY)


def choose_pts(m, prefix, x, sel='选月+1', upto=NPT):
    """CHOOSE(sel, <prefix>0, <prefix>1, …) of a row"""
    return f'CHOOSE({sel},{",".join(m.c(f"{prefix}{k}", x) for k in range(upto))})'


def sheet_zj(ws, r):
    m = Mirror(ws, r, ZJ, 'zj', CAP[ZJ])
    m.read(['flag', 'ok', 'du', 'mi', 'acc_i', 'acc_t', 'peer_i', 'cat_i', 'ct', 'seg_i', 'plc', 'cfc', 'p', 'e', 'net', 'bad', 'pe',
            'zsr', 'gyr', 'memo$', 'ref$'])
    c = m.c
    slot(m, 'A', lambda x: f'=IF({c("ok", x)}=0,0,{acck(c("acc_t", x))}*{E4}+{c("acc_i", x)})',
         lambda x: f'=IF({c("ok", x)}=0,0,{c("net", x)})')
    T = CT

    def kb(x):
        ct, p, e = c('ct', x), c('p', x), c('e', x)
        peer_t = f'INDEX(ac_t,MAX(1,{c("peer_i", x)}))'
        ch = [f'{kh(p)}*{E4}+{p}', f'{kh(p)}*{E4}+{p}', f'{K["dep"]}*{E4}+{p}',
              f'{plk(c("plc", x))}*{E4}+{c("seg_i", x)}', f'{plk(c("plc", x))}*{E4}+{c("seg_i", x)}',
              f'{K["pay"]}*{E4}+{e}', f'{K["wh"]}*{E4}', f'{K["oth"]}*{E4}+{p}', f'{K["loan"]}*{E4}+{p}', f'{K["cap"]}*{E4}',
              f'{K["div"]}*{E4}', f'{kh(p)}*{E4}+MAX(0,{p})', f'{acck(peer_t)}*{E4}+{c("peer_i", x)}']
        return (f'=IF({c("ok", x)}=0,0,IF({c("bad", x)}=1,{K["susp"]}*{E4},CHOOSE({ct},{",".join(ch)})))')
    slot(m, 'B', kb, lambda x: f'=-{c("aA", x)}')
    m.local('vm', lambda x: f'=IF({c("ok", x)}=1,{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    debit_total(m, 'vd', 'AB')

    def cf(x):
        ok, ct, net, bad = c('ok', x), c('ct', x), c('net', x), c('bad', x)
        ins = ','.join(str(CF_BY_TYPE[t][0]) for t in range(1, len(CAT_TYPES) + 1))
        outs = ','.join(str(CF_BY_TYPE[t][1]) for t in range(1, len(CAT_TYPES) + 1))
        return (f'=IF({ok}=0,0,IF({bad}=1,IF({net}>0,2,6),IF({ct}={T["内部转账"]},0,IF({c("cfc", x)}>0,{c("cfc", x)},'
                f'IF({net}>0,CHOOSE({ct},{ins}),CHOOSE({ct},{outs}))))))')
    m.local('cf', cf, INT)
    # 费用明细：费用、收入类别（按付款月份）
    m.local('fk', lambda x: (f'=IF(AND({c("ok", x)}=1,{c("bad", x)}=0,OR({c("ct", x)}={T["费用"]},{c("ct", x)}={T["收入"]})),'
                             f'{c("cat_i", x)}*1000+{c("mi", x)},0)'), '0')
    m.local('fa', lambda x: f'=-{c("net", x)}', MONEY)
    # 冲往来单位货款的钱（收款＋、付款－）、押金（收＋、退－）：订单、合同的已收按这个分
    good = lambda x: f'AND({c("ok", x)}=1,{c("bad", x)}=0)'
    m.local('cr', lambda x: (f'=IF(AND({good(x)},OR({c("ct", x)}={T["收款"]},{c("ct", x)}={T["付款"]}),{c("p", x)}>0),'
                             f'{c("net", x)},0)'), MONEY)
    m.local('dep', lambda x: f'=IF(AND({good(x)},{c("ct", x)}={T["押金"]},{c("p", x)}>0),{c("net", x)},0)', MONEY)
    m.local('rn', lambda x: '=ROW()', INT)


def nights_upto(c, x, D):
    """nights of the stay through day D (the night of D counts); 钟点房 (n=0): 1 once D ≥ 入住"""
    return f'IF({c("n", x)}=0,IF({c("d1", x)}<={D},1,0),MAX(0,MIN({D}+1,{c("d2", x)})-{c("d1", x)}))'


def sheet_zs(ws, r):
    m = Mirror(ws, r, ZS, 'zs', CAP[ZS])
    m.read(['flag', 'ok', 'd1', 'd2', 'mi1', 'mi2', 'r', 'seg_i', 'p', 'q', 'n', 'feeu', 'othu', 'commu', 'no$', 'guest$'])
    c = m.c
    ok = lambda x: c('ok', x)
    m.local('nn', lambda x: f'=MAX(1,{c("n", x)})', INT)
    m.local('pre', lambda x: f'=IF(OR({ok(x)}=0,{c("n", x)}=0),0,MAX(0,MIN(报开账日,{c("d2", x)})-{c("d1", x)}))', INT)
    m.local('base', lambda x: f'=IF({ok(x)}=0,0,ROUND({c("feeu", x)}*{c("pre", x)}/{c("nn", x)},2))', MONEY)
    for k in PTS:
        m.local(f'c{k}', lambda x, k=k: (f'=IF(OR({ok(x)}=0,点月{k}<1),0,ROUND({c("feeu", x)}*{nights_upto(c, x, f"点日{k}")}/{c("nn", x)},2)'
                                         f'-{c("base", x)})'), MONEY)
    for k in PTS:
        m.local(f'g{k}', lambda x, k=k: (f'=IF(OR({ok(x)}=0,{c("n", x)}=0,点月{k}<1),0,{c("q", x)}*MAX(0,MIN(点日{k}+1,{c("d2", x)})'
                                         f'-MAX({c("d1", x)},报开账日)))'), QTYZ)
    m.local('mo', lambda x: f'=IF(AND({ok(x)}=1,{c("mi2", x)}>=1,{c("mi2", x)}<=MIN(报最后月序,{N_MON})),{c("mi2", x)},0)', INT)
    m.local('cm1', lambda x: '=' + choose_pts(m, 'c', x), MONEY)
    m.local('cm0', lambda x: '=' + choose_pts(m, 'c', x, '选月', 12), MONEY)
    m.local('gm1', lambda x: '=' + choose_pts(m, 'g', x), QTYZ)
    m.local('gm0', lambda x: '=' + choose_pts(m, 'g', x, '选月', 12), QTYZ)
    m.local('rvm', lambda x: f'={c("cm1", x)}-{c("cm0", x)}', MONEY)
    m.local('rvy', lambda x: f'={c("cm1", x)}-{c("c0", x)}', MONEY)
    m.local('ntm', lambda x: f'={c("gm1", x)}-{c("gm0", x)}', QTYZ)
    m.local('nty', lambda x: f'={c("gm1", x)}-{c("g0", x)}', QTYZ)
    mo = lambda x: c('mo', x)
    m.local('othm', lambda x: f'=IF(AND({mo(x)}>0,{mo(x)}=凭月),{c("othu", x)},0)', MONEY)
    m.local('commm', lambda x: f'=IF(AND({mo(x)}>0,{mo(x)}=凭月),{c("commu", x)},0)', MONEY)
    m.local('othy', lambda x: f'=IF(AND({mo(x)}>=年起序,{mo(x)}<=末序,{mo(x)}>0),{c("othu", x)},0)', MONEY)
    m.local('commy', lambda x: f'=IF(AND({mo(x)}>=年起序,{mo(x)}<=末序,{mo(x)}>0),{c("commu", x)},0)', MONEY)
    oc = lambda x, t: f'IF(AND({mo(x)}>=1,{mo(x)}<={t}),{c("othu", x)}-{c("commu", x)},0)'
    m.local('ar_y0', lambda x: f'={c("c0", x)}+{oc(x, "年初序")}', MONEY)
    m.local('ar_m0', lambda x: f'={c("cm0", x)}+{oc(x, "月初序")}', MONEY)
    m.local('ar_m1', lambda x: f'={c("cm1", x)}+{oc(x, "末序")}', MONEY)
    # 现在的状态：这一单收了多少（先算指定了订单号的，剩下的按这个单位登记的先后分）、押金余额
    m.local('due', lambda x: f'=IF({ok(x)}=0,0,{c("feeu", x)}+{c("othu", x)}-{c("commu", x)})', MONEY)
    m.local('L', lambda x: f'=IF({ok(x)}=0,0,SUMIF(zj_zsr,ROW(),zj_cr)+SUMIF(wt_zsr,ROW(),wt_cr))', MONEY)
    m.local('lu', lambda x: f'=MIN(MAX(0,{c("due", x)}),MAX(0,{c("L", x)}))', MONEY)
    m.local('rem', lambda x: f'=MAX(0,{c("due", x)}-MAX(0,{c("L", x)}))', MONEY)
    # 没指定订单号的钱按离店日期的先后分（同一天离店的按登记的先后）：排序键＝离店日×100000＋行
    m.local('sk', lambda x: f'=IF({ok(x)}=1,{c("d2", x)}*100000+ROW(),0)', '0')
    m.local('crem', lambda x: f'=IF({ok(x)}=0,0,SUMIFS(zs_rem,zs_p,{c("p", x)},zs_sk,"<"&{c("sk", x)}))', MONEY)
    m.local('alloc', lambda x: (f'=IF({ok(x)}=0,0,MAX(0,MIN({c("rem", x)},INDEX(wl_pool,{c("p", x)}+1)-{c("crem", x)})))'), MONEY)
    m.local('paid', lambda x: f'={c("lu", x)}+{c("alloc", x)}', MONEY)
    m.local('unpaid', lambda x: f'={c("due", x)}-{c("paid", x)}', MONEY)
    # 离店超过账期（往来单位的账期，空＝基础资料的默认账期）还没收清的
    days = lambda x: f'IF(N(INDEX(dw_days,MAX(1,{c("p", x)})))>0,N(INDEX(dw_days,MAX(1,{c("p", x)}))),报默认账期)'
    m.local('od', lambda x: (f'=IF(AND({ok(x)}=1,{c("unpaid", x)}>0.005),IF({c("d2", x)}+{days(x)}<报看到期日,1,0),0)'), INT)
    m.local('dep', lambda x: f'=IF({ok(x)}=0,0,SUMIF(zj_zsr,ROW(),zj_dep)-SUMIF(wt_zsr,ROW(),wt_dep))', MONEY)
    # 住宿订单：住的晚上跟首页选的月份重叠的
    m.local('ml', lambda x: (f'=IF({ok(x)}=0,0,IF({c("n", x)}=0,{c("mi1", x)},(YEAR({c("d2", x)}-1)-YEAR(报开账日))*12'
                             f'+MONTH({c("d2", x)}-1)-MONTH(报开账日)+1))'), INT)
    m.local('lf', lambda x: f'=IF(AND({ok(x)}=1,本月序>=1,{c("mi1", x)}<=本月序,{c("ml", x)}>=本月序),1,0)', INT)
    m.local('lc', lambda x: f'={c("lf", x)}' if x == 2 else f'={c("lc", x - 1)}+{c("lf", x)}', INT)
    # 押金台账：押金余额不是 0 的订单
    m.local('df', lambda x: f'=IF(AND({ok(x)}=1,ABS({c("dep", x)})>0.005),1,0)', INT)
    m.local('dc', lambda x: f'={c("df", x)}' if x == 2 else f'={c("dc", x - 1)}+{c("df", x)}', INT)
    m.local('rn', lambda x: '=ROW()', INT)


def frac(c, x, D):
    """months of the lease covered from 起租 through day D (D ≥ 起租): 整月＝1，头尾不足一个月＝天数÷当月天数"""
    s = c('s', x)
    dim = lambda d: f'DAY(EOMONTH({d},0))'
    return (f'IF({D}<{s},0,IF(AND(YEAR({D})=YEAR({s}),MONTH({D})=MONTH({s})),({D}-{s}+1)/{dim(s)},'
            f'(EOMONTH({s},0)-{s}+1)/{dim(s)}+((YEAR({D})-YEAR({s}))*12+MONTH({D})-MONTH({s})-1)+DAY({D})/{dim(D)}))')


def sheet_gy(ws, r):
    m = Mirror(ws, r, GY, 'gy', CAP[GY])
    m.read(['flag', 'ok', 's', 't', 'o', 'e', 'mis', 'mie', 'r', 'seg_i', 'p', 'rentu', 'k', 'depo', 'no$'])
    c = m.c
    ok = lambda x: c('ok', x)
    R_ = lambda x: c('rentu', x)
    m.local('base', lambda x: f'=IF({ok(x)}=0,0,ROUND({R_(x)}*{frac(c, x, f"MIN(报开账日-1,{c(chr(101), x)})")},2))', MONEY)
    for k in PTS:
        m.local(f'c{k}', lambda x, k=k: (f'=IF(OR({ok(x)}=0,点月{k}<1),0,ROUND({R_(x)}*{frac(c, x, f"MIN(点日{k},{c(chr(101), x)})")},2)'
                                         f'-{c("base", x)})'), MONEY)
    for k in PTS:
        m.local(f'g{k}', lambda x, k=k: (f'=IF(OR({ok(x)}=0,点月{k}<1),0,MAX(0,MIN(点日{k},{c("e", x)})-MAX({c("s", x)},报开账日)+1))'),
                INT)
    m.local('cm1', lambda x: '=' + choose_pts(m, 'c', x), MONEY)
    m.local('cm0', lambda x: '=' + choose_pts(m, 'c', x, '选月', 12), MONEY)
    m.local('gm1', lambda x: '=' + choose_pts(m, 'g', x), INT)
    m.local('gm0', lambda x: '=' + choose_pts(m, 'g', x, '选月', 12), INT)
    m.local('rvm', lambda x: f'={c("cm1", x)}-{c("cm0", x)}', MONEY)
    m.local('rvy', lambda x: f'={c("cm1", x)}-{c("c0", x)}', MONEY)
    m.local('ldm', lambda x: f'={c("gm1", x)}-{c("gm0", x)}', INT)
    m.local('ldy', lambda x: f'={c("gm1", x)}-{c("g0", x)}', INT)
    m.local('ar_y0', lambda x: f'={c("c0", x)}', MONEY)
    m.local('ar_m0', lambda x: f'={c("cm0", x)}', MONEY)
    m.local('ar_m1', lambda x: f'={c("cm1", x)}', MONEY)
    # 现在（看到期日）的状态：已确认、按付款周期该收的、已收（先算指定了合同号的，剩下的按登记的先后，最后一份合同拿剩下的）、欠款、预收
    A = '报看到期日'
    m.local('rec', lambda x: (f'=IF(OR({ok(x)}=0,{A}<报开账日),0,ROUND({R_(x)}*{frac(c, x, f"MIN({A},{c(chr(101), x)})")},2)'
                              f'-{c("base", x)})'), MONEY)
    m.local('tot', lambda x: f'=IF({ok(x)}=0,0,ROUND({R_(x)}*{frac(c, x, c("e", x))},2))', MONEY)
    k0 = lambda x: f'((YEAR({A})-YEAR({c("s", x)}))*12+MONTH({A})-MONTH({c("s", x)}))'
    m.local('mb', lambda x: (f'=IF(OR({ok(x)}=0,{A}<{c("s", x)}),-1,{k0(x)}-IF(EDATE({c("s", x)},{k0(x)})>{A},1,0))'), INT)
    m.local('np', lambda x: f'=IF({c("mb", x)}<0,0,INT({c("mb", x)}/{c("k", x)})+1)', INT)
    m.local('due', lambda x: (f'=IF({ok(x)}=0,0,MAX(0,MIN({c("tot", x)},{R_(x)}*{c("k", x)}*{c("np", x)})-{c("base", x)}))'), MONEY)
    m.local('nx', lambda x: (f'=IF({ok(x)}=0,0,IF({A}<{c("s", x)},{c("s", x)},IF(EDATE({c("s", x)},{c("k", x)}*{c("np", x)})>{c("e", x)},0,'
                             f'EDATE({c("s", x)},{c("k", x)}*{c("np", x)}))))'), DATE)
    m.local('L', lambda x: f'=IF({ok(x)}=0,0,SUMIF(zj_gyr,ROW(),zj_cr)+SUMIF(wt_gyr,ROW(),wt_cr))', MONEY)
    m.local('lu', lambda x: f'=MIN(MAX(0,{c("due", x)}),MAX(0,{c("L", x)}))', MONEY)
    m.local('rem', lambda x: f'=MAX(0,{c("due", x)}-MAX(0,{c("L", x)}))', MONEY)
    m.local('crem', lambda x: '=0' if x == 2 else f'=IF({ok(x)}=0,0,SUMIF({m.run("p", x - 1)},{c("p", x)},{m.run("rem", x - 1)}))', MONEY)
    m.local('last', lambda x: f'=IF({ok(x)}=0,0,IF(ROW()=INDEX(wl_lastgy,{c("p", x)}+1),1,0))', INT)
    m.local('alloc', lambda x: (f'=IF({ok(x)}=0,0,IF({c("last", x)}=1,MAX(0,INDEX(wl_pool2,{c("p", x)}+1)-{c("crem", x)}),'
                                f'MAX(0,MIN({c("rem", x)},INDEX(wl_pool2,{c("p", x)}+1)-{c("crem", x)}))))'), MONEY)
    m.local('paid', lambda x: f'={c("lu", x)}+{c("alloc", x)}', MONEY)
    m.local('owe', lambda x: f'=MAX(0,{c("due", x)}-{c("paid", x)})', MONEY)
    m.local('adv', lambda x: f'=MAX(0,{c("paid", x)}-{c("rec", x)})', MONEY)
    # 押金：开账时这个租客交的押金（往来单位期初押金）分到开账以前起租的合同（按登记的先后，每份最多到约定押金，最后一份拿剩下的），
    # 再加指定了合同号的（资金台账收、退押金，往来调整押金抵租金、没收）
    m.local('pre0', lambda x: f'=IF(AND({ok(x)}=1,{c("s", x)}<报开账日),1,0)', INT)
    m.local('dcap', lambda x: f'=IF({c("pre0", x)}=0,0,MAX(0,{c("depo", x)}))', MONEY)
    m.local('dcum', lambda x: ('=0' if x == 2 else
                               f'=IF({c("pre0", x)}=0,0,SUMIF({m.run("p", x - 1)},{c("p", x)},{m.run("dcap", x - 1)}))'), MONEY)
    m.local('dlast', lambda x: f'=IF({c("pre0", x)}=0,0,IF(ROW()=_xlfn.MAXIFS(gy_rn,gy_p,{c("p", x)},gy_pre0,1),1,0))', INT)
    d0 = lambda x: f'IF(INDEX(dw_ok,MAX(1,{c("p", x)}))=1,MAX(0,N(INDEX(dw_dep0,MAX(1,{c("p", x)})))),0)'
    m.local('d0a', lambda x: (f'=IF({c("pre0", x)}=0,0,IF({c("dlast", x)}=1,MAX(0,{d0(x)}-{c("dcum", x)}),'
                              f'MAX(0,MIN({c("dcap", x)},{d0(x)}-{c("dcum", x)}))))'), MONEY)
    m.local('dep', lambda x: f'=IF({ok(x)}=0,0,{c("d0a", x)}+SUMIF(zj_gyr,ROW(),zj_dep)-SUMIF(wt_gyr,ROW(),wt_dep))', MONEY)
    # 公寓租金：每一份有效的合同；押金台账：押金余额不是 0 的合同
    m.local('lf', lambda x: f'=IF({ok(x)}=1,1,0)', INT)
    m.local('lc', lambda x: f'={c("lf", x)}' if x == 2 else f'={c("lc", x - 1)}+{c("lf", x)}', INT)
    m.local('df', lambda x: f'=IF(AND({ok(x)}=1,ABS({c("dep", x)})>0.005),1,0)', INT)
    m.local('dc', lambda x: f'={c("df", x)}' if x == 2 else f'={c("dc", x - 1)}+{c("df", x)}', INT)
    m.local('rn', lambda x: '=ROW()', INT)


# ---------------------------------------------------------------- 资产：折旧（每一行自己算：开账后提到第 t 个月的累计 C(t)）
def sheet_zc(ws, r):
    m = Mirror(ws, r, ZC, 'zc', CAP[ZC])
    m.read(['flag', 'ok', 'du', 'mi', 'op', 'cls_i', 'seg_i', 'p', 'qu', 'cost', 'nu', 'resu', 'to_i', 'preu', 'dmi', 'dfrac', 'no$', 'name$'])
    c = m.c
    ok = lambda x: c('ok', x)
    m.local('costu', lambda x: f'=IF({ok(x)}=0,0,{c("cost", x)})', MONEY)
    m.local('base', lambda x: f'=ROUND({c("costu", x)}*(1-{c("resu", x)}),2)', MONEY)
    m.local('mdep', lambda x: f'=IF({c("nu", x)}<1,0,ROUND({c("base", x)}/{c("nu", x)},2))', MONEY)
    m.local('s', lambda x: f'=IF({c("op", x)}=1,1,{c("mi", x)}+1)', INT)
    m.local('rem', lambda x: f'=MAX(0,{c("base", x)}-{c("preu", x)})', MONEY)

    def Cf(x, t):
        """开账以后提到第 t 个月的折旧（只算到最后记账那个月：以后的月份不预估）"""
        tt = f'MIN({t},报最后月序)'
        return f'IF({ok(x)}=0,0,IF({tt}<{c("s", x)},0,MIN({c("rem", x)},{c("mdep", x)}*({tt}-{c("s", x)}+1))))'
    m.local('dmo', lambda x: f'=IF({ok(x)}=1,{c("dmi", x)},0)', INT)                     # 处置月序（有效的行）
    d, f = (lambda x: c('dmo', x)), (lambda x: c('dfrac', x))
    m.local('cd', lambda x: f'=IF({d(x)}=0,0,{Cf(x, d(x))})', MONEY)                      # C(处置月)
    m.local('da', lambda x: (f'=IF({d(x)}=0,0,{c("preu", x)}+{c("cd", x)}-ROUND((1-{f(x)})*({c("preu", x)}+{c("cd", x)}),2))'), MONEY)
    m.local('dg', lambda x: f'=IF({d(x)}=0,0,ROUND({f(x)}*{c("costu", x)},2))', MONEY)
    m.local('loss', lambda x: f'={c("dg", x)}-{c("da", x)}', MONEY)

    def acc(x, t):
        """累计折旧余额（含开账前已提），第 t 个月月底"""
        return (f'IF({ok(x)}=0,0,IF(AND({d(x)}>0,{t}>={d(x)}),ROUND((1-{f(x)})*({c("preu", x)}+{Cf(x, t)}),2),'
                f'IF(OR({c("op", x)}=1,{t}>={c("mi", x)}),{c("preu", x)}+{Cf(x, t)},0)))')

    def gross(x, t):
        return (f'IF({ok(x)}=0,0,IF(OR({c("op", x)}=1,{t}>={c("mi", x)}),{c("costu", x)},0)'
                f'-IF(AND({d(x)}>0,{t}>={d(x)}),{c("dg", x)},0))')

    def depcum(x, t):
        """开账以后计提的折旧（到第 t 个月）"""
        return f'({acc(x, t)}-IF({ok(x)}=0,0,IF(OR({c("op", x)}=1,{t}>={c("mi", x)}),{c("preu", x)},0))+IF(AND({d(x)}>0,{d(x)}<={t}),{c("da", x)},0))'
    for key, t in (('y0', '年初序'), ('m0', '月初序'), ('m1', '末序')):
        m.local(f'acc_{key}', lambda x, t=t: '=' + acc(x, t), MONEY)
        m.local(f'gr_{key}', lambda x, t=t: '=' + gross(x, t), MONEY)
        m.local(f'dc_{key}', lambda x, t=t: '=' + depcum(x, t), MONEY)
    for k in YK:
        t = f'(年基序+{k})'
        tp = f'(年基序+{k - 1})'
        m.local(f'dp{k}', lambda x, t=t, tp=tp: (f'=IF(OR({t}<1,{t}>{N_MON}),0,{depcum(x, t)}-IF({tp}<1,0,{depcum(x, tp)}))'), MONEY)
    m.local('pk', lambda x: f'=IF({ok(x)}=0,0,{"CHOOSE({},{})".format(c("to_i", x), ",".join(str(K[k]) for k in DEP_KM))}*{E4}+{c("seg_i", x)})',
            '0')
    # 资产增加（开账以后的）、处置
    slot(m, 'A', lambda x: f'=IF(OR({ok(x)}=0,{c("op", x)}=1),0,{K["fa"]}*{E4}+{c("cls_i", x)})',
         lambda x: f'=IF(OR({ok(x)}=0,{c("op", x)}=1),0,{c("costu", x)})')
    slot(m, 'B', lambda x: f'=IF(OR({ok(x)}=0,{c("op", x)}=1),0,{kh(c("p", x))}*{E4}+MAX(0,{c("p", x)}))', lambda x: f'=-{c("aA", x)}')
    slot(m, 'C', lambda x: f'=IF({d(x)}=0,0,{K["acd"]}*{E4}+{c("cls_i", x)})', lambda x: f'={c("da", x)}')
    slot(m, 'D', lambda x: f'=IF({d(x)}=0,0,{K["nexp"]}*{E4}+{c("seg_i", x)})', lambda x: f'={c("loss", x)}')
    slot(m, 'E', lambda x: f'=IF({d(x)}=0,0,{K["fa"]}*{E4}+{c("cls_i", x)})', lambda x: f'=-{c("dg", x)}')
    m.local('vm', lambda x: f'=IF(AND({ok(x)}=1,{c("op", x)}=0),{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    m.local('vm7', lambda x: f'=IF({ok(x)}=1,{d(x)},0)', INT)
    m.rank('vm7', 'vr7', 'mk7')
    debit_total(m, 'vd', 'AB')
    debit_total(m, 'vd7', 'CDE')


def sheet_fy(ws, r):
    m = Mirror(ws, r, FY, 'fy', CAP[FY])
    m.read(['flag', 'ok', 'du', 'mi', 'p', 'cat_i', 'plc', 'seg_i', 'nu', 'amt'])
    c = m.c
    ok = lambda x: c('ok', x)
    m.local('pk', lambda x: f'=IF({ok(x)}=0,0,{plk(c("plc", x))}*{E4}+{c("seg_i", x)})', '0')
    slot(m, 'A', lambda x: f'=IF({ok(x)}=0,0,IF({c("nu", x)}=1,{c("pk", x)},{K["ppd"] * E4}))', lambda x: f'=IF({ok(x)}=0,0,{c("amt", x)})')
    slot(m, 'B', lambda x: f'=IF({ok(x)}=0,0,{kh(c("p", x))}*{E4}+{c("p", x)})', lambda x: f'=-{c("aA", x)}')
    m.local('vm', lambda x: f'=IF({ok(x)}=1,{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    debit_total(m, 'vd', 'AB')

    def am(x, t):
        """摊到第 t 个月的累计（分摊的才有；只算到最后记账那个月）"""
        mi, nu, a = c('mi', x), c('nu', x), c('amt', x)
        t = f'MIN({t},报最后月序)'
        return (f'IF(OR({ok(x)}=0,{nu}=1),0,IF({t}<{mi},0,IF({t}>={mi}+{nu}-1,{a},ROUND({a}/{nu},2)*({t}-{mi}+1))))')
    for key, t in (('y0', '年初序'), ('m0', '月初序'), ('m1', '末序')):
        m.local(f'am_{key}', lambda x, t=t: '=' + am(x, t), MONEY)
    for k in YK:
        t = f'(年基序+{k})'
        tp = f'(年基序+{k - 1})'
        m.local(f'am{k}', lambda x, t=t, tp=tp: f'=IF(OR({t}<1,{t}>{N_MON}),0,{am(x, t)}-IF({tp}<1,0,{am(x, tp)}))', MONEY)
    m.local('nm1', lambda x: f'=IF(AND({ok(x)}=1,{c("nu", x)}=1),{c("cat_i", x)}*1000+{c("mi", x)},0)', '0')


def sheet_wt(ws, r):
    m = Mirror(ws, r, WT, 'wt', CAP[WT])
    m.read(['flag', 'ok', 'du', 'mi', 'p', 'kind_i', 'seg_i', 'amt', 'zsr', 'gyr'])
    c = m.c
    ok = lambda x: c('ok', x)
    h = lambda x: f'{kh(c("p", x))}*{E4}+{c("p", x)}'
    sg = lambda x: c('seg_i', x)
    dep = lambda x: f'{K["dep"]}*{E4}+{c("p", x)}'
    ka = lambda x: [dep(x), dep(x), f'{K["rev"]}*{E4}+{sg(x)}', f'{K["adm"]}*{E4}+{sg(x)}', h(x), h(x)]
    kb = lambda x: [h(x), f'{K["orev"]}*{E4}+{sg(x)}', h(x), h(x), f'{K["cogs"]}*{E4}+{sg(x)}', f'{K["nrev"]}*{E4}+{sg(x)}']
    slot(m, 'A', lambda x: f'=IF({ok(x)}=0,0,CHOOSE({c("kind_i", x)},{",".join(ka(x))}))', lambda x: f'=IF({ok(x)}=0,0,{c("amt", x)})')
    slot(m, 'B', lambda x: f'=IF({ok(x)}=0,0,CHOOSE({c("kind_i", x)},{",".join(kb(x))}))', lambda x: f'=-{c("aA", x)}')
    m.local('vm', lambda x: f'=IF({ok(x)}=1,{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    debit_total(m, 'vd', 'AB')
    # 冲客人、渠道、租客的货款（押金抵、折让、坏账＋；供应商折让、应付核销－），押金（押金抵、没收）
    m.local('cr', lambda x: (f'=IF({ok(x)}=0,0,{c("amt", x)}*CHOOSE({c("kind_i", x)},1,0,1,1,-1,-1))'), MONEY)
    m.local('dep', lambda x: f'=IF({ok(x)}=0,0,IF({c("kind_i", x)}<=2,{c("amt", x)},0))', MONEY)


def sheet_gz(ws, r):
    m = Mirror(ws, r, GZ, 'gz', CAP[GZ])
    m.read(['flag', 'ok', 'du', 'mi', 'e', 'seg_i', 'to_i', 'base', 'allow', 'bonus', 'ded', 'gross', 'ssp', 'tax', 'net', 'ssc'])
    c = m.c
    ok = lambda x: c('ok', x)
    wk = ','.join(str(K[k]) for k in WAGE_KM)
    slot(m, 'A', lambda x: f'=IF({ok(x)}=0,0,CHOOSE({c("to_i", x)},{wk})*{E4}+{c("seg_i", x)})',
         lambda x: f'=IF({ok(x)}=0,0,{c("gross", x)}+{c("ssc", x)})')
    slot(m, 'B', lambda x: f'=IF({ok(x)}=0,0,{K["pay"]}*{E4}+{c("e", x)})',
         lambda x: f'=IF({ok(x)}=0,0,-({c("gross", x)}-{c("ssp", x)}-{c("tax", x)}))')
    slot(m, 'C', lambda x: f'=IF({ok(x)}=0,0,{K["wh"] * E4})', lambda x: f'=IF({ok(x)}=0,0,-({c("ssp", x)}+{c("tax", x)}+{c("ssc", x)}))')
    m.local('vm', lambda x: f'=IF({ok(x)}=1,{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    debit_total(m, 'vd', 'ABC')
    m.local('ek', lambda x: f'=IF({ok(x)}=1,{c("e", x)}*1000+{c("mi", x)},0)', '0')


def sheet_sg(ws, r):
    m = Mirror(ws, r, SG, 'sg', CAP[SG])
    m.read(['flag', 'ok', 'du', 'mi', 'ko', 'p', 'seg_i', 'amt', 'gk', 'ln', 'vno', 'memo$'])
    c = m.c
    ok = lambda x: c('ok', x)

    def ka(x):
        p, sg = c('p', x), c('seg_i', x)
        ch = []
        for _t, key, aux in SG_KM:
            if key == 'h':
                ch.append(f'{kh(p)}*{E4}+{p}')
            elif aux in ('unit', 'unit0'):
                ch.append(f'{K[key]}*{E4}+MAX(0,{p})')
            elif aux == 'seg':
                ch.append(f'{K[key]}*{E4}+{sg}')
            else:
                ch.append(f'{K[key] * E4}')
        return f'=IF({ok(x)}=0,0,CHOOSE({c("ko", x)},{",".join(ch)}))'
    slot(m, 'A', ka, lambda x: f'=IF({ok(x)}=0,0,{c("amt", x)})')
    m.local('vm', lambda x: f'=IF(AND({ok(x)}=1,{c("ln", x)}=1),{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    m.local('lk', lambda x: f'=IF({ok(x)}=1,{c("gk", x)}*100+{c("ln", x)},0)', '0')


MIRROR_BUILD = {ZJ: sheet_zj, ZS: sheet_zs, GY: sheet_gy, ZC: sheet_zc, FY: sheet_fy, WT: sheet_wt, GZ: sheet_gz, SG: sheet_sg}

# every voucher line of a row (slot X of mirror prefix) and the month column it falls in
SLOTS = [('zj', 'A', 'mi'), ('zj', 'B', 'mi'), ('zc', 'A', 'mi'), ('zc', 'B', 'mi'), ('zc', 'C', 'dmo'), ('zc', 'D', 'dmo'),
         ('zc', 'E', 'dmo'), ('fy', 'A', 'mi'), ('fy', 'B', 'mi'), ('wt', 'A', 'mi'), ('wt', 'B', 'mi'),
         ('gz', 'A', 'mi'), ('gz', 'B', 'mi'), ('gz', 'C', 'mi'), ('sg', 'A', 'mi')]


def slot_sum(key_crit, mon_crit, sign=None, slots=None):
    """Σ over the voucher lines (all mirrors) of the amounts whose 科目键 matches key_crit (a list of criteria strings for the key
    range, e.g. ['">="&x', '"<"&y'] or ['x']) and month mon_crit (list of criteria for the month range); sign '>0' / '<0'"""
    out = []
    for p, X, mcol_ in (slots or SLOTS):
        a, k, mo = f'{p}_a{X}', f'{p}_k{X}', f'{p}_{mcol_}'
        parts = [a] + [f'{k},{kc}' for kc in key_crit] + [f'{mo},{mc}' for mc in mon_crit]
        if sign:
            parts.append(f'{a},"{sign}"')
        out.append(f'SUMIFS({",".join(parts)})')
    return '(' + '+'.join(out) + ')'
