"""Report book, hidden 底稿 sheets (part 3): 凭证底稿 and 明细底稿.

凭证底稿:
  ① 月表：开账起每个月几张凭证（记账凭证＝资金台帐的行；转账凭证按顺序：售电、购电、资产入账、资产处置、跨月费用、手工凭证、
     计提折旧摊销、计提利息、结转损益、年末结转），每一类转账凭证从第几号接着编（明细账算凭证号用）。
  ② 本月凭证：首页选的月份每一张凭证一行（按凭证号排）：哪一类、来源第几行、凭证号、日期、摘要、几行分录（借方在前）、前面有几行。
  ③ 系统凭证的分录：计提折旧摊销、计提利息、结转损益（每个损益科目＋辅助项一行，再本年利润）、年末结转，每一行的科目和金额。
明细底稿: 明细账选的科目（含明细科目）、辅助项、起止日期；资金台帐、售电、购电、资产、手工凭证每一行的每一个分录位置一格：
  是选的科目就写 日期×100000＋序号（排序、按日期筛选用），不是就空着；每个月末的系统分录（折旧摊销、计提利息、结转损益、年末结转）；
  期初底稿每一行是不是选的科目。"""
from rbase115 import *
from ledger115 import guard

E5 = 100000
# 来源分录的序号（同一天：售电、购电、资产，再资金台帐、手工凭证，最后月末的系统分录 90000＋类型）
SEQ = {}
_off = 0
for _s, _n, _rows in (('sd', 3, N_SDD), ('gj', 3, N_GJ), ('zc', 6, N_ZC), ('zj', 4, N_ZJ), ('sg', 1, N_SG)):
    SEQ[_s] = (_off, _n)
    _off += _n * _rows
assert _off < 90000
VT_N = 5          # 月末系统分录：1 折旧摊销 2 计提利息 3 结转损益 4 年末结转本年利润 5 年末结转股东取款分红
VT_MEMO = ['计提折旧、摊销', '计提借款利息', '结转本年利润', '年末结转本年利润', '年末结转股东取款分红']

# 本月凭证每一类最多几张
HDR = [(1, 'zj', 40 if SMALL else 400), (2, 'sd', 40 if SMALL else 150), (3, 'gj', 5 if SMALL else 10), (4, 'za', 10 if SMALL else 40),
       (5, 'zd', 5 if SMALL else 20), (6, 'zx', 10 if SMALL else 60), (7, 'sg', 10 if SMALL else 60),
       (8, 'dep', 1), (9, 'int', 1), (10, 'cl', 1), (11, 'ye', 1)]
N_HDR = sum(n for _, _, n in HDR)
T_NAME = {1: '资金台帐', 2: '售电登记', 3: '购电登记', 4: '资产入账', 5: '资产处置', 6: '跨月费用', 7: '手工凭证', 8: '计提折旧摊销',
          9: '计提利息', 10: '结转损益', 11: '年末结转'}
VK = {'zj': 'zj_vk', 'sd': 'sd_vk', 'gj': 'gj_vk', 'za': 'zc_vkA', 'zd': 'zc_vkC', 'zx': 'zj_vkC', 'sg': 'sg_vk'}

# ---------------------------------------------------------------- ① 月表
MKEYS = ['m', 'me', 'nzj', 'nsd', 'ngj', 'nza', 'nzd', 'nzx', 'nsg', 'fdep', 'fint', 'fcl', 'fye',
         'bgj', 'bza', 'bzd', 'bzx', 'bsg', 'bsys', 'nzh']
MC = cols_of([(k, k) for k in MKEYS])
# ---------------------------------------------------------------- ② 本月凭证
HKEYS = ['t', 'k', 'act', 'key', 'j', 'nn', 'b7', 'zi', 'no', 'zk', 'a1', 'a2', 'a3', 'a4', 'nd', 'p1', 'p2', 'p3', 'p4', 'nl', 'L0',
         'dt', 'memo', 'vno', 'cum', 'lst']
HC_ = cols_of([(k, k) for k in HKEYS], start=len(MKEYS) + 3)
# ---------------------------------------------------------------- ③ 系统凭证的分录
SKEYS = ['sec', 'k', 'v', 'nz', 'cnt', 'gk', 'memo']
SC_ = cols_of([(k, k) for k in SKEYS], start=len(MKEYS) + len(HKEYS) + 5)
DEP_PLK = [('cogs', 1, '营业成本'), ('adm', 2, '管理费用'), ('sell', 3, '销售费用')]
DEP_G = [(1, 5, '折旧'), (2, 6, '长期待摊摊销'), (3, 7, '待摊费用摊销')]


def sys_rows():
    """(sec, kind, payload) of every row of ③, in order"""
    out = []
    for pl, plk, pln in DEP_PLK:
        for g, aux, gn in DEP_G:
            out.append((1, 'dep_dr', (pl, plk, g, aux, f'计提{gn}（{pln}）')))
    for k in ZC_FA:
        out.append((1, 'accd', k))
    out.append((1, 'lt', None))
    out.append((1, 'ppd', None))
    out.append((2, 'int_dr', None))
    for li in range(1, N_LN + 1):
        out.append((2, 'int_cr', li))
    n_kmd3 = D0 + N_KM + N_ACC                         # 科目底稿第 3 块（损益科目的系统辅助项）的第一行
    from ledger115b import C3_PAIRS
    for i in range(len(C3_PAIRS)):
        out.append((3, 'cl_det', n_kmd3 + i))
    n_kmd4 = n_kmd3 + len(C3_PAIRS)                     # 第 4 块（收支类别）
    for i in range(N_CAT):
        out.append((3, 'cl_det', n_kmd4 + i))
    for key in PL_SYS:
        out.append((3, 'cl_rem', key))
    out.append((3, 'cl_ytd', None))
    out += [(4, 'ye_ytd', None), (4, 'ye_re1', None), (4, 'ye_re2', None), (4, 'ye_div', None)]
    return out


def build_pzd(ws, r):
    ws['A1'] = ('凭证底稿（隐藏）：① 开账起每个月几张凭证、转账凭证每一类从第几号接着编；② 首页选的月份每一张凭证（凭证列表、记账凭证用）；'
                '③ 系统凭证（计提折旧摊销、计提利息、结转损益、年末结转）的分录')
    for k in MKEYS:
        head(ws, 5, MC[k], k, helper=True)
    for k in HKEYS:
        head(ws, 5, HC_[k], k, helper=True)
    for k in SKEYS:
        head(ws, 5, SC_[k], k, helper=True)
    for fn, k in ((r.zj, 'vk'), (r.sd, 'vk'), (r.gj, 'vk'), (r.zc, 'vkA'), (r.zc, 'vkC'), (r.zj, 'vkC'), (r.sg, 'vk'), (r.sg, 'vl'),
                  (r.sg, 'memo'), (r.km, 'ax')):
        fn(k)                                            # the short names VK / vline / kname use
    # ---------------------------------------------------------------- ① 月表
    for m in range(1, N_MON + 1):
        rr = D0 + m - 1
        Y = lambda k: f'{MC[k]}{rr}'
        cnt = lambda rng_: f'COUNTIFS({rng_},">"&{m * E5},{rng_},"<"&{(m + 1) * E5})'
        f = {'m': m, 'me': f'=EOMONTH(INDEX(ydd_md,{m}),0)',
             'nzj': f'=COUNTIF({r.zj("mi")},{m})', 'nsd': f'=COUNTIF({r.sd("mi")},{m})', 'ngj': f'=COUNTIF({r.gj("mi")},{m})',
             'nza': '=' + cnt(r.zc('vkA')), 'nzd': '=' + cnt(r.zc('vkC')), 'nzx': '=' + cnt(r.zj('vkC')), 'nsg': '=' + cnt(r.sg('vk')),
             'fdep': f'=IF(INDEX(ydd_dep,{m})+INDEX(ydd_amo,{m})+INDEX(ydd_ppd,{m})>0.005,1,0)',
             'fint': f'=IF(ABS(INDEX(ydd_intx,{m}))>0.005,1,0)',
             'fcl': f'=IF(INDEX(ydd_pld,{m})+INDEX(ydd_plc,{m})>0.005,1,0)',
             'fye': f'=IF(OR(ABS(INDEX(ydd_yt,{m}))>0.005,ABS(INDEX(ydd_yd,{m}))>0.005),1,0)'}
        f['bgj'] = f'={Y("nsd")}'
        f['bza'] = f'={Y("bgj")}+{Y("ngj")}'
        f['bzd'] = f'={Y("bza")}+{Y("nza")}'
        f['bzx'] = f'={Y("bzd")}+{Y("nzd")}'
        f['bsg'] = f'={Y("bzx")}+{Y("nzx")}'
        f['bsys'] = f'={Y("bsg")}+{Y("nsg")}'
        f['nzh'] = f'={Y("bsys")}+{Y("fdep")}+{Y("fint")}+{Y("fcl")}+{Y("fye")}'
        assert set(f) == set(MKEYS)
        for k, v in f.items():
            helper(ws, rr, MC[k], v, DATE if k == 'me' else INT)
    for k in MKEYS:
        nm(f'pzm_{k}', loc(ws.title, MC[k], D0, D0 + N_MON - 1))
    # ---------------------------------------------------------------- 本月的数（首页选的月份；开账以前、超过的＝没有凭证）
    items = [('凭月', '=IF(本月序>=1,本月序,0)', INT)]
    for t, s_, n in HDR:
        if t <= 7:
            items.append((f'vc_{s_}', f'=IF(凭月=0,0,INDEX(pzm_n{s_},凭月))', INT))
            items.append((f'vb_{s_}', f'=IF(凭月=0,0,COUNTIF({VK[s_]},"<="&凭月*{E5}))', INT))
        else:
            items.append((f'vc_{s_}', f'=IF(凭月=0,0,INDEX(pzm_f{s_},凭月))', INT))
    for k in ('bgj', 'bza', 'bzd', 'bzx', 'bsg', 'bsys', 'fdep', 'fint', 'fcl'):
        items.append((f'v_{k}', f'=IF(凭月=0,0,INDEX(pzm_{k},凭月))', INT))
    items.append(('凭月末', '=IF(凭月=0,0,INDEX(pzm_me,凭月))', DATE))
    hidden_names(ws, items, 'A', 'B', row0=2 + N_MON + 5)
    # ---------------------------------------------------------------- ③ 系统凭证的分录（先写，② 要数行数）
    rows = sys_rows()
    s0 = D0
    me = '凭月末'
    for n_, (sec, kind, pl) in enumerate(rows):
        rr = s0 + n_
        c = lambda k: f'{SC_[k]}{rr}'
        at = lambda col: f'IF(凭月=0,0,INDEX(ydd_{col},凭月))'
        if kind == 'dep_dr':
            key, plk, g, aux, memo = pl
            kk, vv = SYS[key] * 1000 + aux, at(f'd{g}{plk}')
        elif kind == 'accd':
            kk, vv, memo = SYS['accd'] * 1000 + pl, f'-{at("dk" + str(pl))}', f'累计折旧—{ZC_KINDS[pl - 1]}'
        elif kind == 'lt':
            kk, vv, memo = SYS['lt'] * 1000, f'-{at("amo")}', '长期待摊费用摊销'
        elif kind == 'ppd':
            kk, vv, memo = SYS['ppd'] * 1000, f'-{at("ppd")}', '待摊费用摊销'
        elif kind == 'int_dr':
            kk, vv, memo = SYS['fin'] * 1000 + 8, at('intx'), '计提借款利息（财务费用）'
        elif kind == 'int_cr':
            kk, vv = SYS['int'] * 1000 + pl, f'IF(凭月=0,0,-INDEX(dkd_am,{pl}))'
            memo = f'="应付利息—"&INDEX(dkd_no,{pl})'
        elif kind == 'cl_det':
            K = lambda col: f"'{KMD}'!${col}${pl}"
            from ledger115b import KC
            kk = f'=IF(N({K(KC["act"])})=1,N({K(KC["lo"])}),0)'
            vv = f'IF(凭月=0,0,-N({K(KC["net"])}))'
            memo = '结转本年利润'
        elif kind == 'cl_rem':
            j = SYS[pl]
            kk = j * 1000
            vv = f'IF(凭月=0,0,-(INDEX(kmd_net,{j})-SUMIFS(kmd_net,kmd_j,{j},kmd_typ,">1",kmd_pl,1)))'
            memo = '结转本年利润'
        elif kind == 'cl_ytd':
            kk, vv, memo = SYS['ytd'] * 1000, at('plnet'), '本月损益转入本年利润'
        elif kind == 'ye_ytd':
            kk, vv, memo = SYS['ytd'] * 1000, f'-{at("yt")}', '本年利润转入未分配利润'
        elif kind == 'ye_re1':
            kk, vv, memo = SYS['re'] * 1000, at('yt'), '本年利润转入未分配利润'
        elif kind == 'ye_re2':
            kk, vv, memo = SYS['re'] * 1000, at('yd'), '股东取款分红转入未分配利润'
        else:
            kk, vv, memo = SYS['div'] * 1000, f'-{at("yd")}', '股东取款分红转入未分配利润'
        prev = '0' if n_ == 0 or rows[n_ - 1][0] != sec else f'{SC_["cnt"]}{rr - 1}'
        helper(ws, rr, SC_['sec'], sec, INT)
        helper(ws, rr, SC_['k'], kk if isinstance(kk, str) else kk, INT)
        helper(ws, rr, SC_['v'], f'=ROUND({vv},2)', MONEY)
        helper(ws, rr, SC_['nz'], f'=IF(ABS({c("v")})>0.005,1,0)', INT)
        helper(ws, rr, SC_['cnt'], f'={prev}+{c("nz")}', INT)
        helper(ws, rr, SC_['gk'], f'=IF({c("nz")}=1,{sec}*1000+{c("cnt")},0)', INT)
        helper(ws, rr, SC_['memo'], memo, None)
    n_sys = len(rows)
    for k in SKEYS:
        nm(f'pzs_{k}', loc(ws.title, SC_[k], s0, s0 + n_sys - 1))
    ROWS['pzs_n'] = n_sys
    # ---------------------------------------------------------------- ② 本月凭证
    rr = D0
    row_of = {}
    for t, s_, n in HDR:
        for k in range(1, n + 1):
            c = lambda kk: f'{HC_[kk]}{rr}'
            act, key, j, nn = c('act'), c('key'), c('j'), c('nn')
            f = {'t': t, 'k': k}
            if t <= 7:
                f['act'] = f'=IF(AND(凭月>0,{k}<=vc_{s_}),1,0)'
                f['key'] = f'=IF({act}=0,0,SMALL({VK[s_]},vb_{s_}+{k}))'
                if t == 7:
                    f['nn'] = f'=IF({act}=0,0,{key}-凭月*{E5})'
                    f['j'] = f'=IF({act}=0,0,IFERROR(MATCH({key},{VK[s_]},0),0))'
                    f['b7'] = f'=IF({act}=0,0,COUNTIF({r.sg("vl")},"<"&(凭月*1000+{nn})*10000))'
                else:
                    f['nn'] = '=0'
                    f['j'] = f'=IF({act}=0,0,{key}-凭月*{E5})'
                    f['b7'] = '=0'
            else:
                f['act'] = f'=IF(vc_{s_}=1,1,0)'
                f['key'] = f['nn'] = f['j'] = f['b7'] = '=0'
            f['zi'] = 1 if t == 1 else 2
            base = {1: '0', 2: '0', 3: 'v_bgj', 4: 'v_bza', 5: 'v_bzd', 6: 'v_bzx', 7: 'v_bsg', 8: 'v_bsys',
                    9: 'v_bsys+v_fdep', 10: 'v_bsys+v_fdep+v_fint', 11: 'v_bsys+v_fdep+v_fint+v_fcl'}[t]
            f['no'] = f'=IF({act}=0,0,{base}+{k if t <= 7 else 1})'
            f['zk'] = f'=IF({act}=0,0,{c("zi")}*10000+{c("no")})'
            src = {1: ('vz_zj', 1), 2: ('vz_sd', 1), 3: ('vz_gj', 1), 4: ('vz_zc', 1), 5: ('vz_zc', 3), 6: ('vz_zj', 3)}
            nslot = {1: 2, 2: 3, 3: 3, 4: 2, 5: 4, 6: 2}
            for qq in range(1, 5):
                if t <= 6 and qq <= nslot[t]:
                    blk, c0 = src[t]
                    f[f'a{qq}'] = f'=IF({act}=0,0,N(INDEX({blk},{j},{c0 + qq - 1})))'
                else:
                    f[f'a{qq}'] = '=0'
            A = [c(f'a{qq}') for qq in range(1, 5)]
            f['nd'] = '=' + '+'.join(f'({a}>0.005)' for a in A)
            for qq in range(1, 5):
                dr_before = '+'.join(f'({A[x]}>0.005)' for x in range(qq - 1)) or '0'
                cr_before = '+'.join(f'({A[x]}<-0.005)' for x in range(qq - 1)) or '0'
                f[f'p{qq}'] = f'=IF({A[qq - 1]}>0.005,{dr_before}+1,IF({A[qq - 1]}<-0.005,{c("nd")}+{cr_before}+1,0))'
            if t <= 6:
                f['nl'] = f'=IF({act}=0,0,' + '+'.join(f'(ABS({a})>0.005)' for a in A) + ')'
            elif t == 7:
                f['nl'] = f'=IF({act}=0,0,N(INDEX({r.sg("gn")},{j})))'
            else:
                f['nl'] = f'=IF({act}=0,0,COUNTIFS(pzs_sec,{t - 7},pzs_nz,1))'
            f['L0'] = '=0' if rr == D0 else f'={HC_["L0"]}{rr - 1}+{HC_["nl"]}{rr - 1}'
            dt = {1: f'INDEX({r.zj("date_u")},{j})', 2: f'INDEX({r.sd("du")},{j})', 3: f'INDEX({r.gj("du")},{j})',
                  4: f'INDEX({r.zc("bdu")},{j})', 5: f'INDEX({r.zc("dd")},{j})', 6: '凭月末', 7: f'INDEX({r.sg("du")},{j})'}.get(t, '凭月末')
            f['dt'] = f'=IF({act}=0,0,{dt})'
            zjmemo = (f'IF(TRIM(INDEX({r.zj("memo")},{j})&"")="",TRIM(INDEX({r.zj("cat")},{j})&"")&" "&TRIM(INDEX({r.zj("party")},{j})&""),'
                      f'TRIM(INDEX({r.zj("memo")},{j})&""))')
            memo = {1: zjmemo,
                    2: f'TRIM(INDEX({r.sd("memo")},{j})&"")',
                    3: f'"购电 "&TEXT(INDEX({r.gj("mu")},{j}),"yyyy年m月")&"电费"',
                    4: f'"资产入账 "&TRIM(INDEX({r.zc("no")},{j})&"")&" "&TRIM(INDEX({r.zc("name")},{j})&"")',
                    5: f'"资产处置 "&TRIM(INDEX({r.zc("no")},{j})&"")&" "&TRIM(INDEX({r.zc("name")},{j})&"")',
                    6: f'"跨月费用转入本月："&{zjmemo}',
                    7: f'TRIM(INDEX({r.sg("memo")},{j})&"")',
                    8: '"计提本月折旧、摊销"', 9: '"计提本月借款利息"', 10: '"结转本月损益"', 11: '"年末结转本年利润、股东取款分红"'}[t]
            f['memo'] = f'=IF({act}=0,"",{memo})'
            f['vno'] = f'=IF({act}=0,"",IF({c("zi")}=1,"记-","转-")&TEXT({c("no")},"000"))'
            f['cum'] = f'={"0" if rr == D0 else HC_["cum"] + str(rr - 1)}+{act}'
            assert set(f) == set(HKEYS) - {'lst'}, set(HKEYS) ^ set(f)
            for kk, v in f.items():
                helper(ws, rr, HC_[kk], v, None if kk in ('memo', 'vno') else DATE if kk == 'dt' else
                       MONEY if kk[0] == 'a' else '0' if kk in ('key', 'zk') else INT)
            row_of[(t, k)] = rr
            rr += 1
    h1 = rr - 1
    assert h1 == D0 + N_HDR - 1
    for x in range(D0, h1 + 1):                          # 凭证号清单（记账凭证的下拉）
        helper(ws, x, HC_['lst'], f'=IFERROR(INDEX(${HC_["vno"]}${D0}:${HC_["vno"]}${h1},MATCH({x - D0 + 1},'
                                  f'${HC_["cum"]}${D0}:${HC_["cum"]}${h1},0))&"","")', None)
    for k in HKEYS:
        nm(f'pzh_{k}', loc(ws.title, HC_[k], D0, h1))
    nm('pzh_a', f"'{ws.title}'!${HC_['a1']}${D0}:${HC_['a4']}${h1}")
    nm('pz_lines', f"'{ws.title}'!${HC_['L0']}${h1}")      # 最后一行的 L0；加上它的 nl 才是全部行数（凭证列表算）
    ROWS['pzh'] = dict(r0=D0, r1=h1, n=N_HDR)
    for t, s_, n in HDR:
        ROWS[f'pzh_t{t}'] = row_of[(t, 1)]


def vline(c, s_, l_):
    """formulas of one voucher line: s_ = slot number in ② (1…), l_ = line number in the voucher; c(k) = cell of helper k.
    t 1..6: the source row's up to 4 分录位置 in display order (debits first); 7: the l-th row of the 手工凭证; 8..11: the l-th
    non-zero row of ③."""
    f = {}
    f['t'] = f'=IF(OR(N({s_})<1,N({l_})<1),0,IF({l_}>INDEX(pzh_nl,{s_}),0,INDEX(pzh_t,{s_})))'
    t = c('t')
    f['j'] = f'=IF({t}=0,0,INDEX(pzh_j,{s_}))'
    j = c('j')
    f['q'] = (f'=IF(OR({t}=0,{t}>6),0,IF(INDEX(pzh_p1,{s_})={l_},1,IF(INDEX(pzh_p2,{s_})={l_},2,'
              f'IF(INDEX(pzh_p3,{s_})={l_},3,IF(INDEX(pzh_p4,{s_})={l_},4,0)))))')
    q = c('q')
    f['col'] = f'=IF({q}=0,0,{q}+IF(OR({t}=5,{t}=6),2,0))'
    f['row'] = (f'=IF({t}=7,IFERROR(SMALL({R_SG_VL},INDEX(pzh_b7,{s_})+{l_})-(凭月*1000+INDEX(pzh_nn,{s_}))*10000,0),'
                f'IF({t}>=8,IFERROR(MATCH(({t}-7)*1000+{l_},pzs_gk,0),0),0))')
    rw, col = c('row'), c('col')
    f['kk'] = (f'=IF({t}=0,0,IF(AND({t}<=6,OR({j}<1,{col}<1)),0,IF(AND({t}>=7,{rw}<1),0,IFERROR(CHOOSE({t},INDEX(kz_zj,{j},{col}),'
               f'INDEX(kz_sd,{j},{col}),INDEX(kz_gj,{j},{col}),INDEX(kz_zc,{j},{col}),INDEX(kz_zc,{j},{col}),INDEX(kz_zj,{j},{col}),'
               f'INDEX(kz_sg,{rw}),INDEX(pzs_k,{rw}),INDEX(pzs_k,{rw}),INDEX(pzs_k,{rw}),INDEX(pzs_k,{rw})),0))))')
    f['vv'] = (f'=IF({t}=0,0,IF(AND({t}<=6,{q}<1),0,IF(AND({t}>=7,{rw}<1),0,IFERROR(IF({t}<=6,INDEX(pzh_a,{s_},{q}),'
               f'IF({t}=7,INDEX(vz_sg,{rw}),INDEX(pzs_v,{rw}))),0))))')
    f['memo'] = (f'=IF({t}=0,"",IF(AND({t}=7,{rw}>0),TRIM(INDEX({R_SG_MEMO},{rw})&""),IF(AND({t}>=8,{rw}>0),INDEX(pzs_memo,{rw})&"",'
                 f'INDEX(pzh_memo,{s_})&"")))')
    return f


R_SG_VL, R_SG_MEMO = 'sg_vl', 'sg_memo'
VL_KEYS = ['t', 'j', 'q', 'col', 'row', 'kk', 'vv', 'memo']


def kcode(k):
    """科目代码 of a 科目键"""
    return f'IF(N({k})<=0,"",INDEX(kmc_code,INT({k}/1000))&"")'


def kname(k):
    """科目名称（—辅助项） of a 科目键"""
    ki = f'INT({k}/1000)'
    a = f'({k}-INT({k}/1000)*1000)'
    ax = f'N(INDEX(km_ax,{ki}))'
    plaux = [PL_AUX[i] for i in range(1, AUX_CAT0)]
    aux = (f'CHOOSE({ax}+1,"",INDEX(wlg_name,{a})&"",INDEX(zhd_name,{a})&"",{chooser(ZC_KINDS, a)},'
           f'INDEX(zcd_no,{a})&" "&INDEX(zcd_name,{a}),INDEX(dkd_no,{a})&"",'
           f'IF({a}<{AUX_CAT0},{chooser(plaux, a)},INDEX(lbd_name,{a}-{AUX_CAT0})&""))')
    return f'IF(N({k})<=0,"",INDEX(kmc_name,{ki})&IF({a}>0,"—"&IFERROR({aux},""),""))'


# ===================================================================== 明细底稿
MX_SRC = [('zj', ZJ, ZJc, ZJ_SLOTS, N_ZJ), ('sd', SDD, SDDc, SD_SLOTS, N_SDD), ('gj', GJ, GJc, GJ_SLOTS, N_GJ),
          ('zc', ZC, ZCc, ZC_SLOTS, N_ZC), ('sg', SG, SGc, [None], N_SG)]
MX_R0 = {'sd': D0}                                       # 售电底稿是报表本自己的表（第 6 行起）；其他是录入本（第 4 行起）
MX_NR = max(N_ZJ, N_SDD, N_GJ, N_ZC, N_SG, N_MON)
MX_C0 = 2                                                # 第一个来源从 B 栏起
_c = MX_C0
MX_COL = {}
for _s, _sh, _cols, _slots, _n in MX_SRC:
    MX_COL[_s] = _c
    _c += len(_slots)
MX_COL['vt'] = _c
_c += VT_N
MX_C1 = _c - 1                                           # 最后一个来源栏
MVK = ['me', 'srcm', 'v1', 'v2', 'v3', 'v4', 'v5']        # 每个月：月末、损益科目这个月的分录合计、5 种系统分录的金额
MV_ = cols_of([(k, k) for k in MVK], start=MX_C1 + 2)
MQ_COL = CL(MX_C1 + 2 + len(MVK) + 1)                    # 期初底稿每一行是不是选的科目
MS_COL = CL(MX_C1 + 2 + len(MVK) + 2)                    # 会计科目：是不是选的科目（含明细）
MK_COL = CL(MX_C1 + 2 + len(MVK) + 3)                    # 资产类别、损益科目系统辅助项的名称（辅助项要对的）
ML_ = cols_of([(k, k) for k in ('lf', 'lc', 'll', 'af', 'ac', 'al')], start=MX_C1 + 2 + len(MVK) + 4)   # 科目下拉、辅助项下拉
N_AUXL = max(N_DW, N_ACC, len(ZC_KINDS), N_ZC, N_LN, AUX_CAT0 - 1 + N_CAT)


def build_mxd(ws, r):
    ws['A1'] = ('明细底稿（隐藏）：明细账选的科目（含下面的明细科目）、辅助项、起止日期；每一个来源分录一格（选中的＝日期×100000＋序号）；'
                '每个月末的系统分录；期初底稿每一行是不是选的科目；科目、辅助项的下拉清单')
    sel = f"'{MXZ}'!"
    me_ = lambda k: f'{MV_[k]}'
    # ---------------------------------------------------------------- 选的东西（名称）
    kinds_rng = f"'{ws.title}'!${MK_COL}${D0}:${MK_COL}${D0 + len(ZC_KINDS) - 1}"
    plaux_rng = f"'{ws.title}'!${MK_COL}${D0 + len(ZC_KINDS)}:${MK_COL}${D0 + len(ZC_KINDS) + AUX_CAT0 - 2}"
    for i, t in enumerate(ZC_KINDS):
        helper(ws, D0 + i, MK_COL, t, None)
    for i in range(1, AUX_CAT0):
        helper(ws, D0 + len(ZC_KINDS) + i - 1, MK_COL, PL_AUX[i], None)
    t = f'TRIM({sel}$B$3&"")'
    lead = f'LEFT({t},FIND(" ",{t}&" ")-1)'
    cn = f'IF(AND(ISNUMBER(--{lead}),OR(LEN({lead})=4,LEN({lead})=6)),--{lead}*IF(LEN({lead})=4,100,1),-1)'
    d = f'TRIM({sel}$D$3&"")'
    ax = 'mx_ax'
    find = lambda rng_: f'MATCH({esc(d)},{rng_},0)'
    aux_f = (f'IF({d}="",0,IFERROR(CHOOSE({ax}+1,-1,{find("wlg_name")},{find("zhd_name")},{find(kinds_rng)},'
             f'IFERROR({find("zcd_no")},{find("zcd_name")}),{find("dkd_no")},IFERROR({find(plaux_rng)},{find("lbd_name")}+{AUX_CAT0})),-1))')
    items = [
        ('mx_km', f'=IF({t}="",0,IFERROR(MATCH({cn},kmc_cn,0),IFERROR(MATCH({esc(t)},kmc_name,0),-1)))', INT),
        ('mx_ax', f'=IF(mx_km>0,N(INDEX(km_ax,mx_km)),0)', INT),
        ('mx_aux', '=' + aux_f, INT),
        ('mx_pl', f'=IF(AND(mx_km>={SYS["rev"]},mx_km<={SYS["itax"]}),1,0)', INT),
        ('mx_s', f'=IF(ISNUMBER({sel}$F$3),INT({sel}$F$3),MAX(开账日期,年初))', DATE),
        ('mx_e', f'=IF(ISNUMBER({sel}$H$3),INT({sel}$H$3),月末)', DATE),
        ('mx_ok', '=IF(AND(mx_km>0,mx_aux>=0,mx_s<=mx_e),1,0)', INT),
        ('mx_ms', '=(YEAR(mx_s)-YEAR(开账日期))*12+MONTH(mx_s)-MONTH(开账日期)+1', INT),
        ('mx_me', '=(YEAR(mx_e)-YEAR(开账日期))*12+MONTH(mx_e)-MONTH(开账日期)+1', INT),
        ('mx_mst', '=DATE(YEAR(mx_s),MONTH(mx_s),1)', DATE),
    ]
    lab_col, val_col = 'A', CL(MX_C1 + 2 + len(MVK) + 10)
    for i, (name, f, fmt) in enumerate(items):
        helper(ws, 2 + i, lab_col, name)
        helper(ws, 2 + i, val_col, f, fmt)
        nm(name, f"'{ws.title}'!${val_col}${2 + i}")
    # ---------------------------------------------------------------- 会计科目：是不是选的科目（含明细）
    for i in range(1, N_KM + 1):
        helper(ws, D0 + i - 1, MS_COL, f'=IF(mx_ok=0,0,IF(AND(INDEX(kmc_act,{i})=1,OR({i}=mx_km,INDEX(kmc_par,{i})=mx_km)),1,0))', INT)
    nm('mx_set', loc(ws.title, MS_COL, D0, D0 + N_KM - 1))
    sk = lambda k: f'INDEX(mx_set,{SYS[k]})'
    # ---------------------------------------------------------------- 每一个来源分录一格
    match = lambda k: (f'AND(INDEX(mx_set,INT({k}/1000))=1,OR(mx_aux=0,{k}-INT({k}/1000)*1000=mx_aux))')
    for s_, sheet, cols, slots, n in MX_SRC:
        off, ns = SEQ[s_]
        c0 = MX_COL[s_]
        for i in range(1, n + 1):
            er = MX_R0.get(s_, R0) + i - 1
            rr = D0 + i - 1
            for q, slot in enumerate(slots, 1):
                if s_ == 'sg':
                    k, v, dt = r.cell(SG, SGc['lk'], er), r.cell(SG, SGc['val'], er), r.cell(SG, SGc['du'], er)
                else:
                    k, v = r.cell(sheet, cols[f'k{slot}'], er), r.cell(sheet, cols[f'v{slot}'], er)
                    if s_ == 'zj':
                        dt = r.cell(ZJ, ZJc['date_u'], er) if q <= 2 else f'INDEX(pzm_me,{r.cell(ZJ, ZJc["m" + slot], er)})'
                    elif s_ == 'zc':
                        dt = r.cell(ZC, ZCc['bdu'], er) if q <= 2 else r.cell(ZC, ZCc['dd'], er)
                    else:
                        dt = r.cell(sheet, cols['du'], er)
                seq = off + (i - 1) * ns + (q - 1)
                f = (f'=IF(mx_ok=0,"",IF(OR(N({k})<=0,ABS(N({v}))<0.005),"",IF({match("N(" + k + ")")},'
                     f'INT(N({dt}))*{E5}+{seq},"")))')
                helper(ws, rr, CL(c0 + q - 1), f, '0')
        nm(f'mxd_{s_}', f"'{ws.title}'!${CL(c0)}${D0}:${CL(c0 + len(slots) - 1)}${D0 + n - 1}")
    nm('mxd_all', f"'{ws.title}'!${CL(MX_C0)}${D0}:${CL(MX_C1)}${D0 + MX_NR - 1}")
    # ---------------------------------------------------------------- 每个月末的系统分录
    dkm = lambda m, x: f'INDEX(ydd_{x},{m})'
    for m in range(1, N_MON + 1):
        rr = D0 + m - 1
        c = lambda k: f'{MV_[k]}{rr}'
        in_rng = f'AND({m}>=mx_ms,{m}<=mx_me)'
        srcm = '+'.join(f'SUMIFS(vz_{s_},mxd_{s_},">0",mz_{s_},{m})' for s_, *_x in MX_SRC)
        helper(ws, rr, MV_['me'], f'=INDEX(pzm_me,{m})', DATE)
        helper(ws, rr, MV_['srcm'], f'=IF(OR(mx_ok=0,mx_pl=0),0,IF({in_rng},{srcm},0))', MONEY)
        aux = 'mx_aux'
        dep = (f'IF({sk("accd")}=1,-IF({aux}=0,{dkm(m, "dep")},IF(AND({aux}>=1,{aux}<={len(ZC_FA)}),'
               f'CHOOSE({aux},{",".join(dkm(m, "dk" + str(k)) for k in ZC_FA)}),0)),0)'
               f'+IF({sk("lt")}=1,IF({aux}=0,-{dkm(m, "amo")},0),0)+IF({sk("ppd")}=1,IF({aux}=0,-{dkm(m, "ppd")},0),0)')
        for key, plk, _n in DEP_PLK:
            d1, d2, d3 = (dkm(m, f'd{g}{plk}') for g in (1, 2, 3))
            dep += (f'+IF({sk(key)}=1,IF({aux}=0,{d1}+{d2}+{d3},IF({aux}=5,{d1},IF({aux}=6,{d2},IF({aux}=7,{d3},0)))),0)')
        intr = (f'IF({sk("fin")}=1,IF(OR({aux}=0,{aux}=8),{dkm(m, "intx")},0),0)'
                f'+IF({sk("int")}=1,-IF({aux}=0,{dkm(m, "intx")},IF({aux}>=1,IFERROR(INDEX(dkd_ablk,{aux},{m}),0),0)),0)')
        helper(ws, rr, MV_['v1'], f'=IF(mx_ok=0,0,ROUND({dep},2))', MONEY)
        helper(ws, rr, MV_['v2'], f'=IF(mx_ok=0,0,ROUND({intr},2))', MONEY)
        helper(ws, rr, MV_['v3'], (f'=IF(mx_ok=0,0,IF(mx_pl=1,IF({in_rng},-ROUND({c("srcm")}+{c("v1")}+{c("v2")},2),0),0)'
                                   f'+IF({sk("ytd")}=1,{dkm(m, "plnet")},0))'), MONEY)
        helper(ws, rr, MV_['v4'], f'=IF(mx_ok=0,0,IF({sk("ytd")}=1,-{dkm(m, "yt")},0)+IF({sk("re")}=1,{dkm(m, "yt")},0))', MONEY)
        helper(ws, rr, MV_['v5'], (f'=IF(mx_ok=0,0,IF({sk("re")}=1,{dkm(m, "yd")},0)'
                                   f'+IF({sk("div")}=1,IF({aux}=0,-{dkm(m, "yd")},0),0))'), MONEY)
        for vt in range(1, VT_N + 1):
            helper(ws, rr, CL(MX_COL['vt'] + vt - 1), f'=IF(ABS({c("v" + str(vt))})>0.005,{c("me")}*{E5}+{90000 + vt},"")', '0')
    nm('mxv_key', f"'{ws.title}'!${CL(MX_COL['vt'])}${D0}:${CL(MX_COL['vt'] + VT_N - 1)}${D0 + N_MON - 1}")
    nm('mxv_amt', f"'{ws.title}'!${MV_['v1']}${D0}:${MV_['v5']}${D0 + N_MON - 1}")
    # ---------------------------------------------------------------- 期初底稿：是不是选的科目
    from ledger115b import QC_, N_QCD
    for i in range(1, N_QCD + 1):
        qk, qv = f"'{QCD}'!${QC_['k']}${D0 + i - 1}", f"'{QCD}'!${QC_['v']}${D0 + i - 1}"
        helper(ws, D0 + i - 1, MQ_COL, f'=IF(mx_ok=0,0,IF(N({qk})<=0,0,IF({match("N(" + qk + ")")},N({qv}),0)))', MONEY)
    nm('mxq_v', loc(ws.title, MQ_COL, D0, D0 + N_QCD - 1))
    # ---------------------------------------------------------------- 科目、辅助项的下拉
    for i in range(1, N_KM + 1):
        rr = D0 + i - 1
        c = lambda k: f'{ML_[k]}{rr}'
        helper(ws, rr, ML_['lf'], f'=IF(INDEX(kmc_act,{i})=1,1,0)', INT)
        helper(ws, rr, ML_['lc'], f'={"0" if i == 1 else ML_["lc"] + str(rr - 1)}+{c("lf")}', INT)
        helper(ws, rr, ML_['ll'], (f'=IFERROR(INDEX(kmc_code,MATCH({i},${ML_["lc"]}${D0}:${ML_["lc"]}${D0 + N_KM - 1},0))&" "&'
                                   f'INDEX(kmc_name,MATCH({i},${ML_["lc"]}${D0}:${ML_["lc"]}${D0 + N_KM - 1},0)),"")'), None)
    nm('mx_kmlist', loc(ws.title, ML_['ll'], D0, D0 + N_KM - 1))
    nmx = lambda rng_, i: f'IFERROR(INDEX({rng_},{i})&"","")'
    nc = CL(MX_C1 + 2 + len(MVK) + 11)                   # 第 i 个辅助项的名称（按科目的辅助核算）
    for i in range(1, N_AUXL + 1):
        rr = D0 + i - 1
        catn = f'IF({i}<{AUX_CAT0},{nmx(plaux_rng, i)},{nmx("lbd_name", f"{i}-{AUX_CAT0 - 1}")})'
        helper(ws, rr, nc, (f'=IFERROR(CHOOSE(mx_ax+1,"",{nmx("wlg_name", i)},{nmx("zhd_name", i)},{nmx(kinds_rng, i)},'
                            f'{nmx("zcd_no", i)},{nmx("dkd_no", i)},{catn}),"")'), None)
        helper(ws, rr, ML_['af'], f'=IF({nc}{rr}="",0,1)', INT)
        helper(ws, rr, ML_['ac'], f'={"0" if i == 1 else ML_["ac"] + str(rr - 1)}+{ML_["af"]}{rr}', INT)
        helper(ws, rr, ML_['al'], (f'=IFERROR(INDEX(${nc}${D0}:${nc}${D0 + N_AUXL - 1},MATCH({i},${ML_["ac"]}${D0}:${ML_["ac"]}'
                                   f'${D0 + N_AUXL - 1},0))&"","")'), None)
    nm('mx_auxlist', loc(ws.title, ML_['al'], D0, D0 + N_AUXL - 1))
    ROWS['mxd'] = dict(nr=MX_NR)
