"""Report book hidden sheets, part 1: 列表 (首页选的年月、录入本的设置), 主档镜像 (the entry lists read by position) and the mirrors of the
light entry sheets: one row per entry row (row 2 = entry row R0), read by position INDEX(src_<表>_<栏>, ROW()+2) only when the row's
有内容 flag is 1, then each row's voucher lines (slots A, B, …: 科目键 k, 金额 a (借正贷负), month) and the keys the 底稿 add up.
Every mirror ends with a ▲ row; every name of a mirror column includes it (rows inserted above it make the mirror longer).
Every formula of a mirror row refers to its own row only (or $X$2:X<row>), so a copied row works anywhere."""
from rbaseyc import *

M = {}               # (prefix, key) -> column letter
MROWS = {}           # prefix -> (first data row, last data row, sentinel row)
PREFIX = {ZJ: 'zj', XS: 'xs', ZL: 'zl', CG: 'cg', TZ: 'tz', ZC: 'zc', FY: 'fy', WT: 'wt', GZ: 'gz', SG: 'sg'}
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


def ucost(g, m):
    """this product's unit cost of month m (存货底稿)"""
    return f'INDEX(chd_u,({g}-1)*{N_MON}+{m})'


# ===================================================================== 列表
def sheet_lb(ws, r):
    ws.sheet_state = 'hidden'
    ws['A1'] = '首页选的年月，录入本的设置（报表本自己的名称都叫 报…，跟录入本的不一样）'
    home = f"'{HOME}'!"
    e = r.exp
    items = [('报开账日', f'=N({e("开账日")})', DATE),
             ('报账套名', f'={e("账套名称")}&""', GEN),
             ('报分摊码', f'=MAX(1,N({e("分摊方式码")}))', INT),
             ('报销售比例', f'=N({e("销售分摊比例")})', '0.0000'),
             ('报默认账期', f'=N({e("默认账期")})', INT),
             ('报最后日', f'=N({e("最后记录日")})', DATE),
             ('报最后月序', f'=MAX(1,N({e("最后月序")}))', INT),
             ('报零售序', f'=N({e("零售客户序")})', INT)]
    for s_ in ('s', 'r'):
        items += [(f'报基数{s_}', f'=MAX(1,N({e(f"提成基数{s_}")}))', INT), (f'报方式{s_}', f'=MAX(1,N({e(f"提成方式{s_}")}))', INT),
                  (f'报比例{s_}', f'=N({e(f"提成比例{s_}")})', '0.0000')]
        for i in range(1, N_TIER + 1):
            items += [(f'报起点{s_}{i}', f'=N({e(f"阶梯起点{s_}{i}")})', MONEY), (f'报阶比{s_}{i}', f'=N({e(f"阶梯比例{s_}{i}")})', '0.0000')]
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
    hidden_names(ws, items, 'A', 'B', row0=3)
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 14


# ===================================================================== 主档镜像
MZD_BLOCKS = [
    ('ac', JC, ACC0, N_ACC, [('name$', ACCc['name']), ('t', JCh['acc_t']), ('ok', JCh['acc_ok']), ('open', ACCc['open'])]),
    ('lb', LB, R0, N_CAT, [('name$', LBc['name']), ('ct', LBc['ct']), ('plc', LBc['plc']), ('cfc', LBc['cfc']), ('ok', LBc['ok'])]),
    ('sp', SP, R0, N_SP, [('name$', SPc['name']), ('unit$', SPc['unit']), ('cat$', SPc['cat']), ('ok', SPc['ok']), ('q0', SPc['q0']),
                          ('v0', SPc['v0']), ('rcost', SPc['rcost']), ('c0', SPc['c0'])]),
    ('dw', DW, R0, N_DW, [('name$', DWc['name']), ('type_i', DWc['type_i']), ('kh', DWc['kh']), ('ok', DWc['ok']), ('days', DWc['days']),
                          ('ar0', DWc['ar0']), ('ap0', DWc['ap0']), ('dep0', DWc['dep0']), ('o0', DWc['o0']), ('ln0', DWc['ln0'])]),
    ('yg', YG, R0, N_YG, [('name$', YGc['name']), ('ok', YGc['ok']), ('seg_i', YGc['seg_i']), ('to_i', YGc['to_i']), ('rs_u', YGc['rs_u']),
                          ('rr_u', YGc['rr_u']), ('w0', YGc['w0'])]),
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


def sheet_zj(ws, r):
    m = Mirror(ws, r, ZJ, 'zj', CAP[ZJ])
    m.read(['flag', 'ok', 'du', 'mi', 'acc_i', 'acc_t', 'peer_i', 'cat_i', 'ct', 'seg_i', 'plc', 'cfc', 'p', 'e', 'net', 'bad', 'pe',
            'memo$'])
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
    m.local('rn', lambda x: '=ROW()', INT)


def sheet_xs(ws, r):
    m = Mirror(ws, r, XS, 'xs', CAP[XS])
    m.read(['flag', 'ok', 'du', 'mi', 'p', 'e', 'g', 'qty', 'amtu', 'no$', 'event$'])
    c = m.c
    m.local('u', lambda x: f'=IF({c("ok", x)}=0,0,{ucost(c("g", x), c("mi", x))})', '0.000000')
    m.local('cost', lambda x: f'=IF({c("ok", x)}=0,0,ROUND({c("qty", x)}*{c("u", x)},2))', MONEY)
    m.local('gp', lambda x: f'={c("amtu", x)}-{c("cost", x)}', MONEY)
    ok = lambda x: c('ok', x)
    slot(m, 'A', lambda x: f'=IF({ok(x)}=0,0,{kh(c("p", x))}*{E4}+{c("p", x)})', lambda x: f'=IF({ok(x)}=0,0,{c("amtu", x)})')
    slot(m, 'B', lambda x: f'=IF({ok(x)}=0,0,{K["rev"] * E4 + 1})', lambda x: f'=-{c("aA", x)}')
    slot(m, 'C', lambda x: f'=IF({ok(x)}=0,0,{K["cogs"] * E4 + 1})', lambda x: f'={c("cost", x)}')
    slot(m, 'D', lambda x: f'=IF({ok(x)}=0,0,{K["inv"]}*{E4}+{c("g", x)})', lambda x: f'=-{c("cost", x)}')
    m.local('vm', lambda x: f'=IF({ok(x)}=1,{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    debit_total(m, 'vd', 'ABCD')
    m.local('ek', lambda x: f'=IF(AND({ok(x)}=1,{c("e", x)}>0),{c("e", x)}*1000+{c("mi", x)},0)', '0')
    m.local('gm', lambda x: f'=IF({ok(x)}=1,{c("g", x)}*1000+{c("mi", x)},0)', '0')
    m.local('pm', lambda x: f'=IF({ok(x)}=1,{c("p", x)}*1000+{c("mi", x)},0)', '0')
    m.local('cb', lambda x: f'=IF(报基数s=2,{c("gp", x)},{c("amtu", x)})', MONEY)
    m.local('rn', lambda x: '=ROW()', INT)


def sheet_zl(ws, r):
    m = Mirror(ws, r, ZL, 'zl', CAP[ZL])
    m.read(['flag', 'ok', 'du', 'mi', 'rdu', 'mr', 'p', 'e', 'g', 'qty', 'amtu', 'rq', 'lq', 'compu', 'depu', 'no$', 'event$'])
    c = m.c
    ok = lambda x: c('ok', x)
    ar = lambda x: f'IF({ok(x)}=0,0,{kh(c("p", x))}*{E4}+{c("p", x)})'
    slot(m, 'A', lambda x: '=' + ar(x), lambda x: f'=IF({ok(x)}=0,0,{c("amtu", x)})')
    slot(m, 'B', lambda x: f'=IF({ok(x)}=0,0,{K["rev"] * E4 + 2})', lambda x: f'=-{c("aA", x)}')
    slot(m, 'C', lambda x: '=' + ar(x), lambda x: f'=IF({ok(x)}=0,0,{c("compu", x)})')
    slot(m, 'D', lambda x: f'=IF({ok(x)}=0,0,{K["orev"] * E4 + 2})', lambda x: f'=-{c("aC", x)}')
    slot(m, 'E', lambda x: f'=IF({ok(x)}=0,0,{K["dep"]}*{E4}+{c("p", x)})', lambda x: f'=IF({ok(x)}=0,0,{c("depu", x)})')
    slot(m, 'F', lambda x: '=' + ar(x), lambda x: f'=-{c("aE", x)}')
    m.local('vm', lambda x: f'=IF({ok(x)}=1,{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    m.local('vm3', lambda x: f'=IF(AND({ok(x)}=1,OR({c("compu", x)}<>0,{c("depu", x)}<>0)),{c("mr", x)},0)', INT)
    m.rank('vm3', 'vr3', 'mk3')
    debit_total(m, 'vd', 'AB')
    debit_total(m, 'vd3', 'CDEF')
    m.local('ek', lambda x: f'=IF(AND({ok(x)}=1,{c("e", x)}>0),{c("e", x)}*1000+{c("mi", x)},0)', '0')
    m.local('gm', lambda x: f'=IF({ok(x)}=1,{c("g", x)}*1000+{c("mi", x)},0)', '0')
    m.local('gmr', lambda x: f'=IF(AND({ok(x)}=1,{c("mr", x)}>0),{c("g", x)}*1000+{c("mr", x)},0)', '0')
    m.local('pm', lambda x: f'=IF({ok(x)}=1,{c("p", x)}*1000+{c("mi", x)},0)', '0')
    m.local('pmr', lambda x: f'=IF(AND({ok(x)}=1,{c("mr", x)}>0),{c("p", x)}*1000+{c("mr", x)},0)', '0')
    # 月末还没还的件数：出租在月末以前、归还日期空着或在月末以后（租赁汇总用）
    m.local('out', lambda x: (f'=IF(AND({ok(x)}=1,{c("mi", x)}<=末序,OR({c("mr", x)}=0,{c("mr", x)}>末序)),'
                              f'{c("qty", x)},0)'), QTYZ)
    m.local('rn', lambda x: '=ROW()', INT)


def sheet_cg(ws, r):
    m = Mirror(ws, r, CG, 'cg', CAP[CG])
    m.read(['flag', 'ok', 'du', 'mi', 'p', 'g', 'qty', 'amtu'])
    c = m.c
    ok = lambda x: c('ok', x)
    slot(m, 'A', lambda x: f'=IF({ok(x)}=0,0,{K["inv"]}*{E4}+{c("g", x)})', lambda x: f'=IF({ok(x)}=0,0,{c("amtu", x)})')
    slot(m, 'B', lambda x: f'=IF({ok(x)}=0,0,{kh(c("p", x))}*{E4}+{c("p", x)})', lambda x: f'=-{c("aA", x)}')
    m.local('vm', lambda x: f'=IF({ok(x)}=1,{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    debit_total(m, 'vd', 'AB')
    m.local('gm', lambda x: f'=IF({ok(x)}=1,{c("g", x)}*1000+{c("mi", x)},0)', '0')


def sheet_tz(ws, r):
    m = Mirror(ws, r, TZ, 'tz', CAP[TZ])
    m.read(['flag', 'ok', 'du', 'mi', 'g', 'kind_i', 'seg_i', 'qty', 'amt', 'amtx'])
    c = m.c
    ok = lambda x: c('ok', x)
    m.local('sign', lambda x: f'=IF({ok(x)}=0,0,{"CHOOSE({},{})".format(c("kind_i", x), ",".join(str(s) for s in TZ_SIGN))})', INT)
    m.local('u', lambda x: f'=IF({ok(x)}=0,0,{ucost(c("g", x), c("mi", x))})', '0.000000')
    m.local('v', lambda x: f'=IF({ok(x)}=0,0,IF({c("amtx", x)}=1,{c("amt", x)},ROUND({c("qty", x)}*{c("u", x)},2)))', MONEY)
    kinds = ','.join(str(K[k]) for k in TZ_KM)
    slot(m, 'A', lambda x: f'=IF({ok(x)}=0,0,{K["inv"]}*{E4}+{c("g", x)})', lambda x: f'={c("sign", x)}*{c("v", x)}')
    slot(m, 'B', lambda x: f'=IF({ok(x)}=0,0,CHOOSE({c("kind_i", x)},{kinds})*{E4}+{c("seg_i", x)})', lambda x: f'=-{c("aA", x)}')
    m.local('vm', lambda x: f'=IF({ok(x)}=1,{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    debit_total(m, 'vd', 'AB')
    m.local('gm', lambda x: f'=IF({ok(x)}=1,{c("g", x)}*1000+{c("mi", x)},0)', '0')
    m.local('qU', lambda x: f'=IF({c("amtx", x)}=0,{c("sign", x)}*{c("qty", x)},0)', QTYZ)
    m.local('qT', lambda x: f'=IF({c("amtx", x)}=1,{c("sign", x)}*{c("qty", x)},0)', QTYZ)
    m.local('vT', lambda x: f'=IF({c("amtx", x)}=1,{c("sign", x)}*{c("v", x)},0)', MONEY)
    m.local('vU', lambda x: f'=IF({c("amtx", x)}=0,{c("sign", x)}*{c("v", x)},0)', MONEY)


# ---------------------------------------------------------------- 资产：折旧（每一行自己算：开账后提到第 t 个月的累计 C(t)）
YK = list(range(1, 13))               # 选的那一年的 12 个月（年基序＋k）


def sheet_zc(ws, r):
    m = Mirror(ws, r, ZC, 'zc', CAP[ZC])
    m.read(['flag', 'ok', 'du', 'mi', 'op', 'g', 'cls_i', 'seg_i', 'src_i', 'p', 'qu', 'cost', 'nu', 'resu', 'to_i', 'preu', 'dmi',
            'dfrac', 'no$', 'name$'])
    c = m.c
    ok = lambda x: c('ok', x)
    m.local('u', lambda x: f'=IF(AND({ok(x)}=1,{c("src_i", x)}=2),{ucost(c("g", x), c("mi", x))},0)', '0.000000')
    m.local('costu', lambda x: f'=IF({ok(x)}=0,0,IF({c("src_i", x)}=2,ROUND({c("qu", x)}*{c("u", x)},2),{c("cost", x)}))', MONEY)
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
    slot(m, 'B', lambda x: (f'=IF(OR({ok(x)}=0,{c("op", x)}=1),0,IF({c("src_i", x)}=2,{K["inv"]}*{E4}+{c("g", x)},'
                            f'{kh(c("p", x))}*{E4}+MAX(0,{c("p", x)})))'), lambda x: f'=-{c("aA", x)}')
    slot(m, 'C', lambda x: f'=IF({d(x)}=0,0,{K["acd"]}*{E4}+{c("cls_i", x)})', lambda x: f'={c("da", x)}')
    slot(m, 'D', lambda x: f'=IF({d(x)}=0,0,{K["nexp"]}*{E4}+{c("seg_i", x)})', lambda x: f'={c("loss", x)}')
    slot(m, 'E', lambda x: f'=IF({d(x)}=0,0,{K["fa"]}*{E4}+{c("cls_i", x)})', lambda x: f'=-{c("dg", x)}')
    m.local('vm', lambda x: f'=IF(AND({ok(x)}=1,{c("op", x)}=0),{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    m.local('vm7', lambda x: f'=IF({ok(x)}=1,{d(x)},0)', INT)
    m.rank('vm7', 'vr7', 'mk7')
    debit_total(m, 'vd', 'AB')
    debit_total(m, 'vd7', 'CDE')
    m.local('gq0', lambda x: f'=IF(AND({ok(x)}=1,{c("src_i", x)}=2),{c("g", x)}*1000+{c("mi", x)},0)', '0')
    m.local('gq', lambda x: f'=IF({c("gq0", x)}=0,0,{c("qu", x)})', QTYZ)
    # 租赁用品：月末还在的数量（租赁汇总）
    m.local('pool', lambda x: (f'=IF(AND({ok(x)}=1,{c("cls_i", x)}=1,{c("g", x)}>0,OR({c("op", x)}=1,末序>={c("mi", x)})),'
                               f'{c("qu", x)}*(1-IF(AND({d(x)}>0,末序>={d(x)}),{f(x)},0)),0)'), QTYZ)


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
    m.read(['flag', 'ok', 'du', 'mi', 'p', 'kind_i', 'seg_i', 'amt'])
    c = m.c
    ok = lambda x: c('ok', x)
    h = lambda x: f'{kh(c("p", x))}*{E4}+{c("p", x)}'
    sg = lambda x: c('seg_i', x)
    ka = lambda x: [f'{K["dep"]}*{E4}+{c("p", x)}', f'{K["rev"]}*{E4}+{sg(x)}', f'{K["adm"]}*{E4}+{sg(x)}', h(x), h(x),
                    f'{K["dep"]}*{E4}+{c("p", x)}']
    kb = lambda x: [h(x), h(x), h(x), f'{K["cogs"]}*{E4}+{sg(x)}', f'{K["nrev"]}*{E4}+{sg(x)}', f'{K["orev"]}*{E4}+{sg(x)}']
    slot(m, 'A', lambda x: f'=IF({ok(x)}=0,0,CHOOSE({c("kind_i", x)},{",".join(ka(x))}))', lambda x: f'=IF({ok(x)}=0,0,{c("amt", x)})')
    slot(m, 'B', lambda x: f'=IF({ok(x)}=0,0,CHOOSE({c("kind_i", x)},{",".join(kb(x))}))', lambda x: f'=-{c("aA", x)}')
    m.local('vm', lambda x: f'=IF({ok(x)}=1,{c("mi", x)},0)', INT)
    m.rank('vm', 'vr', 'mk')
    debit_total(m, 'vd', 'AB')


def sheet_gz(ws, r):
    m = Mirror(ws, r, GZ, 'gz', CAP[GZ])
    m.read(['flag', 'ok', 'du', 'mi', 'e', 'seg_i', 'to_i', 'base', 'allow', 'bonus', 'cadj', 'ded', 'gross', 'ssp', 'tax', 'net', 'ssc'])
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


MIRROR_BUILD = {ZJ: sheet_zj, XS: sheet_xs, ZL: sheet_zl, CG: sheet_cg, TZ: sheet_tz, ZC: sheet_zc, FY: sheet_fy, WT: sheet_wt,
                GZ: sheet_gz, SG: sheet_sg}

# every voucher line of a row (slot X of mirror prefix) and the month column it falls in
SLOTS = [('zj', 'A', 'mi'), ('zj', 'B', 'mi'), ('xs', 'A', 'mi'), ('xs', 'B', 'mi'), ('xs', 'C', 'mi'), ('xs', 'D', 'mi'),
         ('zl', 'A', 'mi'), ('zl', 'B', 'mi'), ('zl', 'C', 'mr'), ('zl', 'D', 'mr'), ('zl', 'E', 'mr'), ('zl', 'F', 'mr'),
         ('cg', 'A', 'mi'), ('cg', 'B', 'mi'), ('tz', 'A', 'mi'), ('tz', 'B', 'mi'),
         ('zc', 'A', 'mi'), ('zc', 'B', 'mi'), ('zc', 'C', 'dmo'), ('zc', 'D', 'dmo'), ('zc', 'E', 'dmo'),
         ('fy', 'A', 'mi'), ('fy', 'B', 'mi'), ('wt', 'A', 'mi'), ('wt', 'B', 'mi'),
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
