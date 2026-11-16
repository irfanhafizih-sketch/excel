"""A110 report book, hidden 底稿 sheets (part 1).
物料底稿: A 区＝每个物料一行：期初、年初、月初、月末的数量金额，本月、本年的采购、领用、盘点差额；
  C 区＝每个物料开账起 N_MON 个月的月度一次加权平均：单价＝(月初金额＋本月采购金额)÷(月初数量＋本月采购数量)（数量 ≤ 0 按本月采购单价，
  再没有沿用上个月的），领用、盘点差额的成本＝数量×单价（不四捨五入，加起来正好等于库存减少），月末接下个月。
领用底稿、盘点底稿: 一行对一行：成本＝数量×那个物料那个月的单价，带着录入本算好的键（批次、对象、性质、月份）。
销售底稿: 销售出库一行对一行：填了批次的，成本＝头数×那一批那个月的单位成本。
批次底稿: A 区＝每个批次一行：选的月份的成本（按性质）、月末结存、开账以来（到选的月份）的合计、料肉比；
  C 区＝每个批次进栏起 N_LIFE 个月一行（月序＝起始月序＋第几个月－1）：月初＋转入（外购、断奶×仔猪单位成本）＋直接费用（6 个性质）
  ＋分摊（商品猪共同、制造费用，按分摊依据）＝合计，单位成本＝(合计－转种猪价值)÷(月初＋转入－死亡盘亏（存活猪负担时）－转种猪)，
  出售、屠宰、自用（和计入损失的死亡）按单位成本转出；卖完了（或者第 N_LIFE 个月）还剩的成本记清栏差额。"""
from rbase110 import *

MB_SPEC = [('j', '物料'), ('ok', '有效'), ('name', '名称'), ('unit', '单位'), ('cat_i', '类别'), ('oq', '期初数量'), ('oa', '期初金额'),
           ('qs', '年初数量'), ('as', '年初金额'), ('qb', '月初数量'), ('ab', '月初金额'), ('qe', '月末数量'), ('ae', '月末金额'),
           ('pq', '本月采购数量'), ('pa', '本月采购金额'), ('lq', '本月领用数量'), ('lc', '本月领用成本'), ('dq', '本月盘点差额'), ('dc', '本月差额成本'),
           ('pqy', '本年采购数量'), ('pay', '本年采购金额'), ('lqy', '本年领用数量'), ('lcy', '本年领用成本'), ('dqy', '本年盘点差额'),
           ('dcy', '本年差额成本'), ('ue', '月末单价'), ('nc', '没单价的月'), ('act', '列'), ('kk', '累计')]
MB = cols_of(MB_SPEC)
MR_SPEC = [('rj', '物料'), ('rm', '月序'), ('pk', '键'), ('g', '要算'), ('q0', '月初数量'), ('a0', '月初金额'), ('qp', '采购数量'),
           ('ap', '采购金额'), ('ql', '领用数量'), ('qd', '盘点差额'), ('u', '加权单价'), ('cl', '领用成本'), ('cd', '差额成本'),
           ('q1', '月末数量'), ('a1', '月末金额'), ('nc', '没单价')]
MR = cols_of(MR_SPEC, start=len(MB_SPEC) + 2)
MR_N = N_ML * N_MON


def mr_row(j, m):
    return D0 + (j - 1) * N_MON + (m - 1)


def build_wld(ws, r):
    ws['A1'] = (f'物料底稿（隐藏）：A 区＝每个物料一行（期初、年初、月初、月末，本月、本年的采购、领用、盘点差额）；C 区＝每个物料开账起 {N_MON} 个月的'
                '月度一次加权平均')
    for k, h in MB_SPEC:
        head(ws, 5, MB[k], h, helper=True)
    for k, h in MR_SPEC:
        head(ws, 5, MR[k], h, helper=True)
    rf = lambda k: loc(ws.title, MR[k], D0, D0 + MR_N - 1)
    for j in range(1, N_ML + 1):
        rr = D0 + j - 1
        c = lambda x: f'{MB[x]}{rr}'
        ok = c('ok')
        at = lambda col_, X: f'IF({ok}=0,0,IF({X}=0,{c("o" + col_)},INDEX({rf(col_ + "1")},{(j - 1) * N_MON}+{X})))'
        mon_ = lambda col_: f'IF(OR({ok}=0,本月序<1),0,INDEX({rf(col_)},{(j - 1) * N_MON}+本月序))'
        yr = lambda col_: f'IF({ok}=0,0,SUMIFS({rf(col_)},{rf("rj")},{j},{mrange(rf("rm"), "年起序", "末序")}))'
        f = {
            'j': j,
            'ok': f'=IF(AND(N(INDEX({r.ml("ok")},{j}))=1,N(INDEX({r.ml("cat_i")},{j}))<=3),1,0)',
            'name': f'=IF({ok}=0,"",INDEX({r.ml("name")},{j})&"")',
            'unit': f'=IF({ok}=0,"",IF(TRIM(INDEX({r.ml("unit")},{j})&"")="","公斤",TRIM(INDEX({r.ml("unit")},{j})&"")))',
            'cat_i': f'=IF({ok}=0,0,N(INDEX({r.ml("cat_i")},{j})))',
            'oq': f'=IF({ok}=0,0,N(INDEX({r.ml("q0")},{j})))',
            'oa': f'=IF({ok}=0,0,N(INDEX({r.ml("a0")},{j})))',
            'qs': '=' + at('q', '初序'), 'as': '=' + at('a', '初序'),
            'qb': '=' + at('q', '月初序'), 'ab': '=' + at('a', '月初序'),
            'qe': '=' + at('q', '末序'), 'ae': '=' + at('a', '末序'),
            'pq': '=' + mon_('qp'), 'pa': '=' + mon_('ap'), 'lq': '=' + mon_('ql'), 'lc': '=' + mon_('cl'),
            'dq': '=' + mon_('qd'), 'dc': '=' + mon_('cd'),
            'pqy': '=' + yr('qp'), 'pay': '=' + yr('ap'), 'lqy': '=' + yr('ql'), 'lcy': '=' + yr('cl'), 'dqy': '=' + yr('qd'),
            'dcy': '=' + yr('cd'),
            'ue': f'=IF(ABS({c("qe")})<0.000001,"",{c("ae")}/{c("qe")})',
            'nc': f'=IF({ok}=0,0,SUMIFS({rf("nc")},{rf("rj")},{j},{rf("rm")},"<="&末序))',
        }
        f['act'] = (f'=IF(AND({ok}=1,OR(ABS({c("qs")})>0.000001,ABS({c("as")})>0.005,ABS({c("qe")})>0.000001,ABS({c("ae")})>0.005,'
                    f'ABS({c("pqy")})>0.000001,ABS({c("pay")})>0.005,ABS({c("lqy")})>0.000001,ABS({c("dqy")})>0.000001)),1,0)')
        f['kk'] = f'={"0" if j == 1 else MB["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, MB[k], v, None if k in ('name', 'unit') else INT if k in ('j', 'ok', 'cat_i', 'act', 'kk', 'nc') else
                   '#,##0.0000' if k == 'ue' else MONEY)
    for k, _ in MB_SPEC:
        nm(f'wld_{k}', loc(ws.title, MB[k], D0, D0 + N_ML - 1))
    F = MR
    for j in range(1, N_ML + 1):
        brow = D0 + j - 1
        for m in range(1, N_MON + 1):
            rr = mr_row(j, m)
            c = lambda x: f'{F[x]}{rr}'
            up = lambda x: f'{F[x]}{rr - 1}'
            pk = c('pk')
            sm = lambda rng_, key_rng: f'IF({c("g")}=0,0,SUMIF({key_rng},{pk},{rng_}))'
            prev_u = (f'IF(${MB["oq"]}${brow}>0.000001,${MB["oa"]}${brow}/${MB["oq"]}${brow},0)' if m == 1 else up('u'))
            f = {
                'rj': j, 'rm': m, 'pk': j * 100 + m,
                'g': f'=IF(OR(${MB["ok"]}${brow}=0,{m}>最后月序号),0,1)',
                'q0': f'=${MB["oq"]}${brow}' if m == 1 else f'={up("q1")}',
                'a0': f'=${MB["oa"]}${brow}' if m == 1 else f'={up("a1")}',
                'qp': '=' + sm(r.cg('qty_x'), r.cg('pk')),
                'ap': '=' + sm(r.cg('a'), r.cg('pk')),
                'ql': '=' + sm(r.ly('qty'), r.ly('pk')),
                'qd': '=' + sm(r.pd('diff'), r.pd('pk')),
                'u': (f'=IF({c("q0")}+{c("qp")}>0.000001,({c("a0")}+{c("ap")})/({c("q0")}+{c("qp")}),IF({c("qp")}>0.000001,{c("ap")}/{c("qp")},'
                      f'{prev_u}))'),
                'cl': f'={c("ql")}*{c("u")}',
                'cd': f'={c("qd")}*{c("u")}',
                'q1': f'={c("q0")}+{c("qp")}-{c("ql")}-{c("qd")}',
                'a1': f'={c("a0")}+{c("ap")}-{c("cl")}-{c("cd")}',
                'nc': f'=IF(AND({c("g")}=1,{c("u")}=0,OR({c("ql")}<>0,{c("qd")}<>0)),1,0)',
            }
            for k, v in f.items():
                helper(ws, rr, F[k], v, INT if k in ('rj', 'rm', 'pk', 'g', 'nc') else '#,##0.0000' if k == 'u' else MONEY)
    for k in ('u', 'q1', 'a1'):
        nm(f'wld_r{k}', rf(k))


# ===================================================================== 领用底稿、盘点底稿
LY_D = [('i', '行'), ('j', '物料'), ('m', '月序'), ('q', '数量'), ('u', '单价'), ('cost', '成本'), ('ut', '用在码'), ('nat', '性质'),
        ('bk', '批次键'), ('bkn', '批次性质键'), ('bn', '批次性质'), ('onk', '对象性质键'), ('gk', '对象键')]
LYD_C = cols_of(LY_D)


def _cost_rows(ws, r, sheet, cmap, n_rows, qty_key, prefix):
    for k, h in LY_D:
        head(ws, 5, LYD_C[k], h, helper=True)
    X = lambda k, row: r.cell(sheet, cmap[k], row)
    for i in range(n_rows):
        rr = D0 + i
        er = R0 + i
        c = lambda k: f'{LYD_C[k]}{rr}'
        f = {
            'i': i + 1,
            'j': f'=N({X("j", er)})',
            'm': f'=N({X("mi", er)})',
            'q': f'=IF({c("m")}>0,N({X(qty_key, er)}),0)',
            'u': f'=IF(AND({c("m")}>0,{c("j")}>0),INDEX(wld_ru,({c("j")}-1)*{N_MON}+{c("m")}),0)',
            'cost': f'={c("q")}*{c("u")}',
            'ut': f'=N({X("ut", er)})', 'nat': f'=N({X("nat", er)})',
            'bk': f'=N({X("bk", er)})', 'bkn': f'=N({X("bkn", er)})', 'bn': f'=N({X("bn", er)})',
            'onk': f'=N({X("onk", er)})', 'gk': f'=N({X("gk", er)})',
        }
        for k, v in f.items():
            helper(ws, rr, LYD_C[k], v, MONEY if k == 'cost' else '#,##0.0000' if k == 'u' else GEN)
    for k, _ in LY_D:
        nm(f'{prefix}_{k}', loc(ws.title, LYD_C[k], D0, D0 + n_rows - 1))


def build_lyd(ws, r):
    ws['A1'] = '领用底稿（隐藏）：【领用登记】一行对一行，成本＝数量×那个物料那个月的加权单价'
    _cost_rows(ws, r, LY, LYc, N_LY, 'qty', 'lyd')


def build_pdd(ws, r):
    ws['A1'] = '盘点底稿（隐藏）：【物料盘点】一行对一行，差额成本＝(账面－实盘)×那个物料那个月的加权单价'
    _cost_rows(ws, r, PD, PDc, N_PD, 'diff', 'pdd')


# ===================================================================== 销售底稿
XS_D = [('i', '行'), ('k', '批次'), ('m', '月序'), ('typ', '类型'), ('h', '头数'), ('kg', '公斤'), ('amt', '金额'), ('cp', '客户'),
        ('t', '第几个月'), ('u', '单位成本'), ('cost', '成本'), ('tk', '类型键'), ('ck', '客户月键'), ('nv', '淘汰净值'), ('sw', '种猪')]
XSD_C = cols_of(XS_D)


def build_xsd(ws, r):
    ws['A1'] = '销售底稿（隐藏）：【销售出库】一行对一行，填了批次的成本＝头数×那一批那个月的单位成本'
    for k, h in XS_D:
        head(ws, 5, XSD_C[k], h, helper=True)
    X = lambda k, row: r.cell(XS, XSc[k], row)
    for i in range(N_XS):
        rr = D0 + i
        er = R0 + i
        c = lambda k: f'{XSD_C[k]}{rr}'
        s = f'INDEX(pcd_s,MAX(1,{c("k")}))'
        f = {
            'i': i + 1,
            'm': f'=N({X("mi", er)})',
            'k': f'=IF({c("m")}>0,N({X("k", er)}),0)',
            'typ': f'=IF({c("m")}>0,N({X("typ", er)}),0)',
            'h': f'=IF({c("m")}>0,N({X("heads", er)}),0)',
            'kg': f'=IF({c("m")}>0,N({X("kg", er)}),0)',
            'amt': f'=IF({c("m")}>0,N({X("amt", er)}),0)',
            'cp': f'=IF({c("m")}>0,N({X("cp", er)}),0)',
            'sw': f'=IF({c("m")}>0,N({X("sw", er)}),0)',
            'nv': f'=IF({c("m")}>0,N({X("nv", er)}),0)',
            't': f'=IF({c("k")}>0,{c("m")}-{s}+1,0)',
            'u': f'=IF(AND({c("k")}>0,{c("t")}>=1,{c("t")}<={N_LIFE}),INDEX(pcd_ru,({c("k")}-1)*{N_LIFE}+{c("t")}),0)',
            'cost': f'={c("h")}*{c("u")}',
            'tk': f'=IF({c("m")}>0,{c("typ")}*100+{c("m")},0)',
            'ck': f'=IF({c("m")}>0,{c("cp")}*100+{c("m")},0)',
        }
        for k, v in f.items():
            helper(ws, rr, XSD_C[k], v, MONEY if k in ('cost', 'amt', 'nv') else '#,##0.0000' if k == 'u' else GEN)
    for k, _ in XS_D:
        nm(f'xsd_{k}', loc(ws.title, XSD_C[k], D0, D0 + N_XS - 1))


# ===================================================================== 批次底稿
NATK = [f'n{x}' for x in range(1, N_NAT + 1)]
PB_SPEC = ([('k', '批次'), ('ok', '有效'), ('no', '批次号'), ('src', '来源'), ('barn', '猪舍'), ('s', '起始月序'), ('h0', '期初头数'),
            ('c0', '期初成本'), ('w0', '期初重量'), ('ti', '本月第几个月'), ('tv', '本月在期间'), ('H0m', '月初头数'), ('C0m', '月初成本'),
            ('bhm', '外购头数'), ('bcm', '外购成本'), ('whm', '断奶头数'), ('wcm', '断奶成本'), ('ghm', '盘盈头数')]
           + [(f'{x}m', f'本月{n_}') for x, n_ in zip(NATK, NATURES)]
           + [('dirm', '本月直接费用'), ('allocm', '本月分摊'), ('Tm', '本月合计'), ('deadm', '死亡'), ('lossm', '盘亏'), ('soldm', '出售'),
              ('slm', '屠宰'), ('selfm', '自用'), ('giltm', '转种猪'), ('gvm', '转种猪价值'), ('outcm', '转出成本'), ('clrm', '清栏差额'),
              ('H1m', '月末头数'), ('C1m', '月末成本'), ('um', '单位成本'), ('hdm', '头日数'), ('bAm', '分摊依据A'), ('bBm', '分摊依据B'),
              ('te', '月末第几个月'), ('H1e', '月末头数(选的月)'), ('C1e', '月末成本(选的月)'), ('ts', '年初第几个月'),
              ('H1s', '年初头数'), ('C1s', '年初成本'),
              ('Lbh', '累计外购头数'), ('Lbc', '累计外购成本'), ('Lwh', '累计断奶头数'), ('Lwc', '累计断奶成本'), ('Lgh', '累计盘盈')]
           + [(f'L{x}', f'累计{n_}') for x, n_ in zip(NATK, NATURES)]
           + [('Ldead', '累计死亡'), ('Lloss', '累计盘亏'), ('Lsold', '累计出售'), ('Lsl', '累计屠宰'), ('Lself', '累计自用'), ('Lgilt', '累计转种猪'),
              ('Lgv', '累计转种猪价值'), ('Loutc', '累计转出成本'), ('Lclr', '累计清栏差额'), ('Linkg', '累计进栏公斤'), ('Loutkg', '累计出栏公斤'),
              ('Ldkg', '累计死亡公斤'), ('Lfeed', '累计饲料公斤'), ('Lrev', '累计销售收入'), ('Lhd', '累计头日'), ('Lalloc', '累计分摊'),
              ('am', '本月列'), ('km', '本月累计'), ('al', '全程列'), ('kl', '全程累计')])
PB = cols_of(PB_SPEC)
PR_SPEC = ([('ck', '批次'), ('cj', '第几个月'), ('cm', '月序'), ('act', '要算'), ('key', '键'), ('H0', '月初头数'), ('C0', '月初成本'),
            ('bh', '外购头数'), ('bc', '外购成本'), ('wh', '断奶头数'), ('wc', '断奶成本'), ('gh', '盘盈头数'), ('ih', '转入头数'),
            ('ic', '转入成本')]
           + [(f'd{x}', f'直接{n_}') for x, n_ in zip(range(1, N_NAT + 1), NATURES)]
           + [('dir', '直接费用'), ('hd', '头日数'), ('bA', '依据A'), ('bB', '依据B'), ('sA', '份额A'), ('sB', '份额B')]
           + [(f'a{x}', f'分摊{n_}') for x, n_ in zip(range(1, N_NAT + 1), NATURES)]
           + [('alloc', '分摊合计'), ('T', '合计'), ('dead', '死亡'), ('loss', '盘亏'), ('sold', '出售'), ('sl', '屠宰'), ('self', '自用'),
              ('gilt', '转种猪'), ('gv', '转种猪价值'), ('den', '分母'), ('u', '单位成本'), ('soldc', '出售成本'), ('slc', '屠宰成本'),
              ('selfc', '自用成本'), ('deadc', '死亡损失'), ('H1', '月末头数'), ('rem', '剩下'), ('clr', '清栏差额'), ('C1', '月末成本'),
              ('inkg', '进栏公斤'), ('outkg', '出栏公斤'), ('dkg', '死亡公斤'), ('fkg', '饲料公斤')])
PRC = cols_of(PR_SPEC, start=len(PB_SPEC) + 2)
PR_N = N_PC * N_LIFE


def pr_row(k, j):
    return D0 + (k - 1) * N_LIFE + (j - 1)


SRCS = [('lyd_bkn', 'lyd_cost'), ('pdd_bkn', 'pdd_cost')]


def build_pcd(ws, r):
    ws['A1'] = (f'批次底稿（隐藏）：A 区＝每个批次一行（选的月份、月末结存、开账以来的合计）；C 区＝每个批次进栏起 {N_LIFE} 个月一行，'
                '每个月一次加权（月初＋转入＋直接费用＋分摊）')
    for k, h in PB_SPEC:
        head(ws, 5, PB[k], h, helper=True)
    for k, h in PR_SPEC:
        head(ws, 5, PRC[k], h, helper=True)
    rf = lambda k: loc(ws.title, PRC[k], D0, D0 + PR_N - 1)
    # ---------------- A
    for k in range(1, N_PC + 1):
        rr = D0 + k - 1
        c = lambda x: f'{PB[x]}{rr}'
        base = (k - 1) * N_LIFE
        ok = c('ok')
        atm = lambda col_: f'IF({c("tv")}=0,0,INDEX({rf(col_)},{base}+{c("ti")}))'
        life = lambda col_: f'IF({ok}=0,0,SUMIFS({rf(col_)},{rf("ck")},{k},{rf("cm")},"<="&末序))'
        f = {
            'k': k,
            'ok': f'=N(INDEX({r.pc("ok")},{k}))',
            'no': f'=IF({ok}=0,"",INDEX({r.pc("no")},{k})&"")',
            'src': f'=IF({ok}=0,"",INDEX({r.pc("src")},{k})&"")',
            'barn': f'=IF({ok}=0,"",INDEX({r.pc("barn")},{k})&"")',
            's': f'=IF({ok}=0,0,N(INDEX({r.pc("s")},{k})))',
            'h0': f'=IF({ok}=0,0,N(INDEX({r.pc("h0")},{k})))',
            'c0': f'=IF({ok}=0,0,N(INDEX({r.pc("c0")},{k})))',
            'w0': f'=IF({ok}=0,0,N(INDEX({r.pc("w0")},{k})))',
            'ti': f'=IF({c("s")}=0,0,本月序-{c("s")}+1)',
            'tv': f'=IF(AND({ok}=1,{c("s")}>0,本月序>=1,{c("ti")}>=1,{c("ti")}<={N_LIFE}),1,0)',
            'H0m': '=' + atm('H0'), 'C0m': '=' + atm('C0'), 'bhm': '=' + atm('bh'), 'bcm': '=' + atm('bc'),
            'whm': '=' + atm('wh'), 'wcm': '=' + atm('wc'), 'ghm': '=' + atm('gh'),
            'dirm': '=' + atm('dir'), 'allocm': '=' + atm('alloc'), 'Tm': '=' + atm('T'),
            'deadm': '=' + atm('dead'), 'lossm': '=' + atm('loss'), 'soldm': '=' + atm('sold'), 'slm': '=' + atm('sl'),
            'selfm': '=' + atm('self'), 'giltm': '=' + atm('gilt'), 'gvm': '=' + atm('gv'),
            'clrm': '=' + atm('clr'), 'H1m': '=' + atm('H1'), 'C1m': '=' + atm('C1'), 'um': '=' + atm('u'), 'hdm': '=' + atm('hd'),
            'bAm': '=' + atm('bA'), 'bBm': '=' + atm('bB'),
            'te': f'=IF({c("s")}=0,0,末序-{c("s")}+1)',
            'H1e': (f'=IF(OR({ok}=0,{c("s")}=0),0,IF({c("te")}<1,IF(AND({c("s")}=1,末序=0),{c("h0")},0),'
                    f'INDEX({rf("H1")},{base}+MIN({N_LIFE},{c("te")}))))'),
            'C1e': (f'=IF(OR({ok}=0,{c("s")}=0),0,IF({c("te")}<1,IF(AND({c("s")}=1,末序=0),{c("c0")},0),'
                    f'INDEX({rf("C1")},{base}+MIN({N_LIFE},{c("te")}))))'),
            'ts': f'=IF({c("s")}=0,0,初序-{c("s")}+1)',
            'H1s': (f'=IF(OR({ok}=0,{c("s")}=0),0,IF({c("ts")}<1,IF(AND({c("s")}=1,初序=0),{c("h0")},0),'
                    f'INDEX({rf("H1")},{base}+MIN({N_LIFE},{c("ts")}))))'),
            'C1s': (f'=IF(OR({ok}=0,{c("s")}=0),0,IF({c("ts")}<1,IF(AND({c("s")}=1,初序=0),{c("c0")},0),'
                    f'INDEX({rf("C1")},{base}+MIN({N_LIFE},{c("ts")}))))'),
            'Lbh': '=' + life('bh'), 'Lbc': '=' + life('bc'), 'Lwh': '=' + life('wh'), 'Lwc': '=' + life('wc'), 'Lgh': '=' + life('gh'),
            'Ldead': '=' + life('dead'), 'Lloss': '=' + life('loss'), 'Lsold': '=' + life('sold'), 'Lsl': '=' + life('sl'),
            'Lself': '=' + life('self'), 'Lgilt': '=' + life('gilt'), 'Lgv': '=' + life('gv'),
            'Loutc': '=' + '+'.join(life(x) for x in ('soldc', 'slc', 'selfc', 'deadc')),
            'Lclr': '=' + life('clr'), 'Linkg': f'={life("inkg")}+{c("w0")}', 'Loutkg': '=' + life('outkg'), 'Ldkg': '=' + life('dkg'),
            'Lfeed': '=' + life('fkg'), 'Lhd': '=' + life('hd'), 'Lalloc': '=' + life('alloc'),
            'Lrev': f'=IF({ok}=0,0,SUMIFS({r.xs("amt")},{r.xs("k")},{k},{upto(r.xs("mi"), "末序")}))',
        }
        for x in range(1, N_NAT + 1):
            f[f'n{x}m'] = f'=IF({c("tv")}=0,0,INDEX({rf(f"d{x}")},{base}+{c("ti")})+INDEX({rf(f"a{x}")},{base}+{c("ti")}))'
            f[f'Ln{x}'] = f'={life(f"d{x}")}+{life(f"a{x}")}'
        f['outcm'] = f'=IF({c("tv")}=0,0,' + '+'.join(f'INDEX({rf(x)},{base}+{c("ti")})' for x in ('soldc', 'slc', 'selfc', 'deadc')) + ')'
        f['am'] = (f'=IF(AND({c("tv")}=1,OR({c("H0m")}<>0,{c("bhm")}+{c("whm")}+{c("ghm")}<>0,ABS({c("Tm")})>0.005,'
                   f'{c("deadm")}+{c("lossm")}+{c("soldm")}+{c("slm")}+{c("selfm")}+{c("giltm")}<>0)),1,0)')
        f['km'] = f'={"0" if k == 1 else PB["km"] + str(rr - 1)}+{c("am")}'
        f['al'] = f'=IF(AND({ok}=1,{c("s")}>0,{c("s")}<=末序),1,0)'
        f['kl'] = f'={"0" if k == 1 else PB["kl"] + str(rr - 1)}+{c("al")}'
        for kk, v in f.items():
            helper(ws, rr, PB[kk], v, None if kk in ('no', 'src', 'barn') else INT if kk in ('k', 'ok', 's', 'ti', 'tv', 'te', 'ts', 'am', 'km',
                                                                                              'al', 'kl') else MONEY)
    for kk, _ in PB_SPEC:
        nm(f'pcd_{kk}', loc(ws.title, PB[kk], D0, D0 + N_PC - 1))
    # ---------------- C
    F = PRC
    tk = lambda key, t: f'{key}*10+{t}'
    for k in range(1, N_PC + 1):
        arow = D0 + k - 1
        A = lambda x: f'${PB[x]}${arow}'
        for j in range(1, N_LIFE + 1):
            rr = pr_row(k, j)
            c = lambda x: f'{F[x]}{rr}'
            up = lambda x: f'{F[x]}{rr - 1}'
            key, act, m = c('key'), c('act'), c('cm')
            g = lambda body: f'=IF({act}=0,0,{body})'
            f = {
                'ck': k, 'cj': j,
                'cm': f'=IF({A("s")}=0,0,{A("s")}+{j - 1})',
                'act': f'=IF(AND({A("ok")}=1,{A("s")}>0,{m}>=1,{m}<={N_MON},{m}<=最后月序号),1,0)',
                'key': f'=IF({act}=1,{k}*100+{m},-1)',
                'H0': f'={A("h0")}' if j == 1 else f'={up("H1")}',
                'C0': f'={A("c0")}' if j == 1 else f'={up("C1")}',
                'bh': g(f'SUMIFS({r.cg("heads")},{r.cg("bk")},{key},{r.cg("cat_i")},4)'),
                'bc': g(f'SUMIFS({r.cg("a")},{r.cg("bk")},{key},{r.cg("cat_i")},4)'),
                'wh': g(f'SUMIF({r.bd("tk")},{tk(key, 1)},{r.bd("heads")})'),
                'wc': g(f'{c("wh")}*INDEX(ydd_unit,{m})'),
                'gh': g(f'SUMIF({r.bd("tk")},{tk(key, 7)},{r.bd("heads")})'),
                'ih': f'={c("bh")}+{c("wh")}+{c("gh")}',
                'ic': f'={c("bc")}+{c("wc")}',
            }
            for x in range(1, N_NAT + 1):
                kx = f'{key}*10+{x}'
                f[f'd{x}'] = g('+'.join([f'SUMIF(lyd_bkn,{kx},lyd_cost)', f'SUMIF(pdd_bkn,{kx},pdd_cost)',
                                         f'SUMIF({r.cg("bkn")},{kx},{r.cg("dm")})', f'SUMIF({r.zj("bkn")},{kx},{r.zj("amt")})',
                                         f'SUMIF({r.fy("bkn")},{kx},{r.fy("ae")})']))
            f['dir'] = '=' + '+'.join(c(f'd{x}') for x in range(1, N_NAT + 1))
            hd = (f'MAX(0,{c("H0")}*INDEX(ydd_days,{m})+SUMIF({r.cg("bk")},{key},{r.cg("hd")})+SUMIF({r.bd("bk")},{key},{r.bd("hd")})'
                  f'+SUMIF({r.xs("bk")},{key},{r.xs("hd")}))')
            f['hd'] = g(hd)
            base_of = lambda code: f'CHOOSE({code},{c("hd")},{c("d1")},{c("dir")})'
            f['bA'] = g(base_of('报_分摊码A'))
            f['bB'] = g(base_of('报_分摊码B'))
            f['sA'] = g(f'IF(INDEX(ydd_sumA,{m})>0,{c("bA")}/INDEX(ydd_sumA,{m}),0)')
            f['sB'] = g(f'IF(INDEX(ydd_sumB,{m})>0,{c("bB")}/INDEX(ydd_sumB,{m}),0)')
            for x in range(1, N_NAT + 1):
                f[f'a{x}'] = g(f'{c("sA")}*INDEX(ydd_A{x},{m})+{c("sB")}*INDEX(ydd_B{x},{m})')
            f['alloc'] = '=' + '+'.join(c(f'a{x}') for x in range(1, N_NAT + 1))
            f['T'] = f'={c("C0")}+{c("ic")}+{c("dir")}+{c("alloc")}'
            for kx, t in (('dead', 2), ('sl', 3), ('self', 4), ('gilt', 5), ('loss', 6)):
                f[kx] = g(f'SUMIF({r.bd("tk")},{tk(key, t)},{r.bd("heads")})')
            f['gv'] = g(f'SUMIF({r.bd("tk")},{tk(key, 5)},{r.bd("val")})')
            f['sold'] = g(f'SUMIF({r.xs("bk")},{key},{r.xs("heads")})')
            f['den'] = f'={c("H0")}+{c("ih")}-IF(报_死亡码=1,{c("dead")}+{c("loss")},0)-{c("gilt")}'
            f['u'] = f'=IF({c("den")}>0.000001,({c("T")}-{c("gv")})/{c("den")},0)'
            f['soldc'] = f'={c("sold")}*{c("u")}'
            f['slc'] = f'={c("sl")}*{c("u")}'
            f['selfc'] = f'={c("self")}*{c("u")}'
            f['deadc'] = f'=IF(报_死亡码=2,({c("dead")}+{c("loss")})*{c("u")},0)'
            f['H1'] = f'={c("H0")}+{c("ih")}-{c("dead")}-{c("loss")}-{c("sold")}-{c("sl")}-{c("self")}-{c("gilt")}'
            f['rem'] = f'={c("T")}-{c("gv")}-{c("soldc")}-{c("slc")}-{c("selfc")}-{c("deadc")}'
            last_m = f'{act}=1' if j == N_LIFE else 'FALSE'
            f['clr'] = f'=IF(AND({A("ok")}=1,{A("s")}>0,OR({c("H1")}<=0.000001,{last_m})),{c("rem")},0)'
            f['C1'] = f'={c("rem")}-{c("clr")}'
            f['inkg'] = g(f'SUMIFS({r.cg("kg")},{r.cg("bk")},{key},{r.cg("cat_i")},4)+SUMIF({r.bd("tk")},{tk(key, 1)},{r.bd("wt")})')
            f['outkg'] = g(f'SUMIF({r.xs("bk")},{key},{r.xs("kg")})+SUMIF({r.bd("tk")},{tk(key, 3)},{r.bd("wt")})'
                           f'+SUMIF({r.bd("tk")},{tk(key, 4)},{r.bd("wt")})')
            f['dkg'] = g(f'SUMIF({r.bd("tk")},{tk(key, 2)},{r.bd("wt")})')
            f['fkg'] = g(f'SUMIF({r.ly("bk")},{key},{r.ly("kg")})+SUMIF({r.pd("bk")},{key},{r.pd("kg")})'
                         f'+SUMIFS({r.cg("kg")},{r.cg("bk")},{key},{r.cg("nat")},1)'
                         f'+{c("sA")}*INDEX(ydd_AK,{m})+{c("sB")}*INDEX(ydd_BK,{m})')
            for kk, v in f.items():
                helper(ws, rr, F[kk], v, INT if kk in ('ck', 'cj', 'cm', 'act', 'key') else '0.000000' if kk in ('sA', 'sB') else
                       '#,##0.0000' if kk == 'u' else MONEY)
    for kk, _ in PR_SPEC:
        nm(f'pcd_r{kk}', rf(kk))
