"""Report book, hidden 底稿 sheets (part 2): 期初底稿 (every opening balance of 开账那天 as a line: 科目键, 金额, 往来键) and 科目底稿
(one row per 会计科目 and per 辅助项 shown in the 科目余额表: 资金账户, 损益科目的系统项和收支类别, 资产类别, 贷款; opening, month and year
debits / credits, closing balance; depreciation, interest accrual, the monthly closing into 本年利润 and the year-end closing are added from
月度底稿 / 贷款底稿)."""
from rbase115 import *
from ledger115 import guard, DKC

# ===================================================================== 期初底稿
QKEYS = ['src', 'i', 'k', 'v', 'pk']
QC_ = cols_of([(k, k) for k in QKEYS])
Q_BLOCKS = [('acc', N_ACC), ('dwh', N_DW), ('dwo', N_DW), ('zca', N_ZC), ('zcb', N_ZC), ('lnp', N_LN), ('lni', N_LN), ('qc', N_QC), ('bal', 1)]
N_QCD = sum(n for _, n in Q_BLOCKS)


def build_qcd(ws, r):
    ws['A1'] = ('期初底稿（隐藏）：开账那天的余额，一个一行：资金账户、往来单位（期初应收应付、其他往来）、开账以前入账的资产（原值、已提折旧）、贷款'
                '（期初本金、应付利息）、期初余额表，最后一行是倒算的未分配利润（让借贷平）')
    for k in QKEYS:
        head(ws, 5, QC_[k], k, helper=True)
    row = D0
    for b, (name, n) in enumerate(Q_BLOCKS, 1):
        for i in range(1, n + 1):
            c = lambda k: f'{QC_[k]}{row}'
            er = R0 + i - 1
            if name == 'acc':
                X = lambda k: f'INDEX({r.acc(k)},{i})'
                ok = f'AND(TRIM({X("name")}&"")<>"",N({X("first")})=1)'
                k_ = f'IF({ok},N({X("km")})*1000+{i},0)'
                v_ = f'IF({ok},N({X("open")}),0)'
                pk_ = '0'
            elif name in ('dwh', 'dwo'):
                X = lambda k: r.cell(DW, DWc[k], er)
                ok = f'N({X("ok")})=1'
                if name == 'dwh':
                    k_ = f'IF({ok},N({X("km_i")})*1000+{i},0)'
                    v_ = f'IF({ok},ROUND(N({X("ar0")})-N({X("ap0")}),2),0)'
                    pk_ = f'IF({ok},N({X("kgrp")})*1000+{i},0)'
                else:
                    k_ = f'IF({ok},{SYS["oar"] * 1000 + i},0)'
                    v_ = f'IF({ok},ROUND(N({X("o0")}),2),0)'
                    pk_ = f'IF({ok},{2000 + i},0)'
            elif name in ('zca', 'zcb'):
                X = lambda k: r.cell(ZC, ZCc[k], er)
                in0 = f'AND(N({X("ok")})=1,N({X("bi")})<=0,N({X("di")})>0)'
                if name == 'zca':
                    k_ = f'IF({in0},N({X("akm")}),0)'
                    v_ = f'IF({in0},ROUND(N({X("cost")})-IF(N({X("grp")})=1,0,N({X("base")})),2),0)'
                else:
                    fa0 = f'AND({in0},N({X("grp")})=1)'
                    k_ = f'IF({fa0},{SYS["accd"] * 1000}+N({X("kind_i")}),0)'
                    v_ = f'IF({fa0},-ROUND(N({X("base")}),2),0)'
                pk_ = '0'
            elif name in ('lnp', 'lni'):
                X = lambda k: r.cell(LN, LNc[k], er)
                ok = f'N({X("ok")})=1'
                if name == 'lnp':
                    k_ = f'IF({ok},N({X("km_i")})*1000+{i},0)'
                    v_ = f'IF({ok},-ROUND(N({X("p0")}),2),0)'
                else:
                    k_ = f'IF({ok},{SYS["int"] * 1000 + i},0)'
                    v_ = f'IF({ok},-ROUND(N({X("i0")}),2),0)'
                pk_ = '0'
            elif name == 'qc':
                X = lambda k: r.cell(QC, QCc[k], er)
                ok = f'N({X("ok")})=1'
                k_ = f'IF({ok},N({X("lk")}),0)'
                v_ = f'IF({ok},N({X("v")}),0)'
                pk_ = f'IF({ok},N({X("pk")}),0)'
            else:
                k_ = str(SYS['re'] * 1000)
                v_ = f'-ROUND(SUM({QC_["v"]}{D0}:{QC_["v"]}{row - 1}),2)'
                pk_ = '0'
            helper(ws, row, QC_['src'], b, INT)
            helper(ws, row, QC_['i'], i, INT)
            helper(ws, row, QC_['k'], '=' + k_, INT)
            helper(ws, row, QC_['v'], '=' + v_, MONEY)
            helper(ws, row, QC_['pk'], '=' + pk_, INT)
            row += 1
    assert row == D0 + N_QCD
    for k in ('k', 'v', 'pk'):
        nm(f'qcd_{k}', loc(ws.title, QC_[k], D0, D0 + N_QCD - 1))
    nm('开账未分配', f"'{ws.title}'!${QC_['v']}${D0 + N_QCD - 1}")


# ===================================================================== 科目底稿
C3_PAIRS = [('rev', 1), ('rev', 2), ('cogs', 3), ('cogs', 4), ('cogs', 5), ('cogs', 6), ('cogs', 7), ('adm', 5), ('adm', 6), ('adm', 7),
            ('sell', 5), ('sell', 6), ('sell', 7), ('fin', 8), ('gain', 9)]
K_BLOCKS = [(1, N_KM), (2, N_ACC), (3, len(C3_PAIRS)), (4, N_CAT), (5, 2 * len(ZC_FA)), (6, 2 * N_LN)]
N_KMD = sum(n for _, n in K_BLOCKS)
KKEYS = ['typ', 'n', 'j', 'a', 'act', 'lo', 'hi', 'cn', 'code', 'name', 'lvl', 'par', 'dr', 'bsi', 'sys', 'grp', 'pl', 'sk',
         'o0', 'os', 'ob', 'odm', 'ocm', 'ody', 'ocy', 'oe', 't0', 'ts', 'tb', 'tdm', 'tcm', 'tdy', 'tcy', 'te', 'net', 'mxm', 'mxy',
         'xdm', 'xcm', 'xdy', 'xcy', 'shw', 'ks']
KC = cols_of([(k, k) for k in KKEYS])
# 折旧摊销的损益科目（计入 1 营业成本 2 管理费用 3 销售费用）× 大类（1 折旧 2 长期待摊 3 待摊）→ 辅助 5 6 7
DEP_PL = {'cogs': 1, 'adm': 2, 'sell': 3}


def build_kmd(ws, r, blocks):
    ws['A1'] = ('科目底稿（隐藏）：每个会计科目一行（总账，含明细），再每个辅助项一行（资金账户、损益科目的系统项和收支类别、资产类别、贷款）：'
                '开账、年初、月初的余额，本月、本年借方贷方，月末余额（借为正）；折旧摊销、计提利息、结转损益、年末结转从月度底稿、贷款底稿加进来')
    for k in KKEYS:
        head(ws, 5, KC[k], k, helper=True)
    c1_end = D0 + N_KM - 1
    c1 = lambda k: f'${KC[k]}${D0}:${KC[k]}${c1_end}'
    km = lambda k, j: f'INDEX({r.km(k)},{j})'
    row = D0
    for typ, n in K_BLOCKS:
        for i in range(1, n + 1):
            c = lambda k: f'{KC[k]}{row}'
            j_c, a_c, act = c('j'), c('a'), c('act')
            sys_key = None            # the system 科目 of this row (Python side: decides the extra lines)
            if typ == 1:
                j_f, a_f = str(i), '-1'
                act_f = f'N({km("ok", i)})'
                code_f = f'IF({act}=1,{km("code", i)}&"","")'
                name_f = f'IF({act}=1,{km("name", i)}&"","")'
                lvl_f, par_f = f'N({km("lvl", i)})', f'N({km("par", i)})'
                lo_f, hi_f = f'{i}*1000', f'{i}*1000+999'
                order = '0'
                sys_key = SYS_KM[i - 1][0] if i <= N_SYS else None
            elif typ == 2:
                X = lambda k: f'INDEX({r.acc(k)},{i})'
                j_f, a_f = f'N({X("km")})', str(i)
                act_f = f'IF(AND(TRIM({X("name")}&"")<>"",N({X("first")})=1),1,0)'
                code_f = '""'
                name_f = f'IF({act}=1,"　"&{X("name")}&"","")'
                lvl_f, par_f, order = '3', '0', str(i)
            elif typ == 3:
                key, aux = C3_PAIRS[i - 1]
                sys_key = (key, aux)
                j_f, a_f = str(SYS[key]), str(aux)
                act_f = f'N({km("ok", SYS[key])})'
                code_f = '""'
                name_f = f'"　{PL_AUX[aux]}"'
                lvl_f, par_f, order = '3', '0', str(aux)
            elif typ == 4:
                X = lambda k: f'INDEX({r.cat(k)},{i})'
                j_f, a_f = f'N({X("pl")})', str(AUX_CAT0 + i)
                act_f = f'IF(N({X("pl")})>0,1,0)'
                code_f = '""'
                name_f = f'IF({act}=1,"　"&{X("name")}&"","")'
                lvl_f, par_f, order = '3', '0', str(AUX_CAT0 + i)
            elif typ == 5:
                kind = (i - 1) % len(ZC_FA) + 1
                key = 'fa' if i <= len(ZC_FA) else 'accd'
                sys_key = (key, kind)
                j_f, a_f = str(SYS[key]), str(kind)
                act_f = f'N({km("ok", SYS[key])})'
                code_f = '""'
                name_f = f'"　{ZC_KINDS[kind - 1]}"'
                lvl_f, par_f, order = '3', '0', str(kind)
            else:
                li = (i - 1) % N_LN + 1
                is_int = i > N_LN
                sys_key = ('int', li) if is_int else ('loan', li)
                j_f = str(SYS['int']) if is_int else f'N(INDEX(dkd_km,{li}))'
                a_f = str(li)
                act_f = f'N(INDEX(dkd_ok,{li}))'
                code_f = '""'
                name_f = f'IF({act}=1,"　"&INDEX(dkd_no,{li})&" "&INDEX({r.dw("name")},MAX(1,INDEX(dkd_p,{li})))&"","")'
                lvl_f, par_f, order = '3', '0', str(li)
            f = {'typ': typ, 'n': i, 'j': '=' + j_f, 'a': '=' + a_f, 'act': f'=IF({j_c}<1,0,IF(N({act_f})=1,1,0))'}
            if typ != 1:
                lo_f = hi_f = f'{j_c}*1000+{a_c}'
            f['lo'] = f'={lo_f}'
            f['hi'] = f'={hi_f}'
            jj = j_c
            f['cn'] = f'=IF({act}=0,0,N({km("cn", f"MAX(1,{jj})")}))'
            f['code'] = '=' + code_f
            f['name'] = '=' + name_f
            f['lvl'] = '=' + lvl_f
            f['par'] = '=' + par_f
            f['dr'] = f'=IF({act}=0,0,N({km("dr", f"MAX(1,{jj})")}))'
            f['bsi'] = f'=IF({act}=0,0,N({km("bsi", f"MAX(1,{jj})")}))'
            f['sys'] = f'=IF({act}=0,0,N({km("sys", f"MAX(1,{jj})")}))'
            f['grp'] = f'=IF({act}=0,0,N({km("grp", f"MAX(1,{jj})")}))'
            f['pl'] = f'=IF(AND({jj}>={SYS["rev"]},{jj}<={SYS["itax"]}),1,0)'
            f['sk'] = f'=IF({act}=0,0,{c("cn")}*1000+{order})'
            lo, hi = c('lo'), c('hi')
            pl_row = (typ in (3, 4)) or (typ == 1 and sys_key in PL_SYS)
            src_ok = not (typ == 1 and sys_key == 'ytd')      # 本年利润: only the closing lines from 月度底稿

            # ---- extra lines from 月度底稿 / 贷款底稿: (cumulative column name or callable(point) for the balance, month debit, month credit)
            def at_pt(colname, n):
                return '0' if n == '0' else f'IF({n}<1,0,INDEX(ydd_{colname},{n}))'
            bal_x, dm_x, cm_x, dy_x, cy_x = [], [], [], [], []
            if sys_key == 'accd':
                bal_x.append(lambda n: f'-{at_pt("cdep", n)}')
                cm_x.append(at_now('ydd_dep'))
                cy_x.append(year_sum('ydd_dep'))
            elif sys_key == 'lt':
                bal_x.append(lambda n: f'-{at_pt("camo", n)}')
                cm_x.append(at_now('ydd_amo'))
                cy_x.append(year_sum('ydd_amo'))
            elif sys_key == 'ppd':
                bal_x.append(lambda n: f'-{at_pt("cppd", n)}')
                cm_x.append(at_now('ydd_ppd'))
                cy_x.append(year_sum('ydd_ppd'))
            elif sys_key == 'int':
                pts = {'0': '0', '初序': 'SUM(dkd_cs)', '月初序': 'SUM(dkd_cb)', '末序': 'SUM(dkd_ce)'}
                bal_x.append(lambda n: f'-{pts[n]}')
                cm_x.append('SUM(dkd_am)')
                cy_x.append('SUM(dkd_ay)')
            elif sys_key == 'ytd':
                bal_x.append(lambda n: at_pt('b3103', n))
                dm_x.append(at_now('ydd_d3103'))
                cm_x.append(at_now('ydd_c3103'))
                dy_x.append(year_sum('ydd_d3103'))
                cy_x.append(year_sum('ydd_c3103'))
            elif sys_key == 're':           # 年末两笔：本年利润转入（yt）、股东取款分红转入（yd）
                bal_x.append(lambda n: at_pt('c3101', n))
                dm_x.append(f'MAX(0,{at_now("ydd_yt")})+MAX(0,{at_now("ydd_yd")})')
                cm_x.append(f'MAX(0,-{at_now("ydd_yt")})+MAX(0,-{at_now("ydd_yd")})')
                dy_x.append(f'MAX(0,{year_sum("ydd_yt")})+MAX(0,{year_sum("ydd_yd")})')
                cy_x.append(f'MAX(0,-{year_sum("ydd_yt")})+MAX(0,-{year_sum("ydd_yd")})')
            elif sys_key == 'div':
                bal_x.append(lambda n: at_pt('c3102', n))
                dm_x.append(f'MAX(0,-{at_now("ydd_yd")})')
                cm_x.append(f'MAX(0,{at_now("ydd_yd")})')
                dy_x.append(f'MAX(0,-{year_sum("ydd_yd")})')
                cy_x.append(f'MAX(0,{year_sum("ydd_yd")})')
            elif sys_key in DEP_PL:
                pl = DEP_PL[sys_key]
                cols_ = [f'ydd_d{g}{pl}' for g in (1, 2, 3)]
                dm_x.append('+'.join(at_now(x) for x in cols_))
                dy_x.append('+'.join(year_sum(x) for x in cols_))
            elif sys_key == 'fin':
                dm_x.append(at_now('ydd_intx'))
                dy_x.append(year_sum('ydd_intx'))
            elif isinstance(sys_key, tuple):
                key, aux = sys_key
                if key in DEP_PL and aux in (5, 6, 7):
                    x = f'ydd_d{aux - 4}{DEP_PL[key]}'
                    dm_x.append(at_now(x))
                    dy_x.append(year_sum(x))
                elif key == 'fin' and aux == 8:
                    dm_x.append(at_now('ydd_intx'))
                    dy_x.append(year_sum('ydd_intx'))
                elif key == 'accd':
                    bal_x.append(lambda n, aux=aux: f'-{at_pt("cdk" + str(aux), n)}')
                    cm_x.append(at_now(f'ydd_dk{aux}'))
                    cy_x.append(year_sum(f'ydd_dk{aux}'))
                elif key == 'int':
                    pts = {'0': '0', '初序': f'INDEX(dkd_cs,{aux})', '月初序': f'INDEX(dkd_cb,{aux})', '末序': f'INDEX(dkd_ce,{aux})'}
                    bal_x.append(lambda n, pts=pts: f'-{pts[n]}')
                    cm_x.append(f'INDEX(dkd_am,{aux})')
                    cy_x.append(f'INDEX(dkd_ay,{aux})')
            opening = f'SUMIFS(qcd_v,qcd_k,">="&{lo},qcd_k,"<="&{hi})'
            plus = lambda xs: ''.join(f'+{x}' for x in xs)

            def bal(n):
                if pl_row:
                    return '0'
                parts = opening
                if src_ok and n != '0':
                    parts += '+' + lsum(blocks, lo, hi, f'"<="&{n}')
                parts += ''.join(f'+({fn(n)})' for fn in bal_x)
                return guard(act, f'ROUND({parts},2)')

            def flow(m_crit, sign, xs):
                src = lsum(blocks, lo, hi, m_crit, sign) if src_ok else '0'
                if sign == '<0' and src_ok:
                    src = f'-({src})'
                return guard(act, f'ROUND({src}{plus(xs)},2)')
            yr = ['">="&年起序', '"<="&末序']
            f['o0'] = '=' + bal('0')
            f['os'] = '=' + bal('初序')
            f['ob'] = '=' + bal('月初序')
            f['odm'] = '=' + flow('本月序', '>0', dm_x)
            f['ocm'] = '=' + flow('本月序', '<0', cm_x)
            f['ody'] = '=' + flow(yr, '>0', dy_x)
            f['ocy'] = '=' + flow(yr, '<0', cy_x)
            f['oe'] = '=0' if pl_row else f'=ROUND({c("ob")}+{c("odm")}-{c("ocm")},2)'
            for o, t in (('o0', 't0'), ('os', 'ts'), ('ob', 'tb'), ('odm', 'tdm'), ('ocm', 'tcm'), ('ody', 'tdy'), ('ocy', 'tcy'), ('oe', 'te')):
                if typ == 1:
                    f[t] = f'={c(o)}+SUMIF({c1("par")},{i},{c1(o)})'
                else:
                    f[t] = f'={c(o)}'
            # 损益科目：每月末按「科目＋辅助项」结转本年利润，所以本月（本年）借方＝贷方＝每一组 MAX(借方, 贷方)；
            # 科目那一行＝下面明细行的加起来＋没有明细行的那一部分（手工凭证没选收支类别的…）
            f['net'] = f'=IF({c("pl")}=0,0,ROUND({c("odm")}-{c("ocm")},2))'
            if pl_row and typ != 1:
                f['mxm'] = f'=MAX({c("odm")},{c("ocm")})'
                f['mxy'] = f'=MAX({c("ody")},{c("ocy")})'
            else:
                f['mxm'] = f['mxy'] = '=0'
            if pl_row and typ == 1:
                det = lambda col: f'SUMIFS(kmd_{col},kmd_j,{i},kmd_typ,">1",kmd_pl,1)'
                xm = f'ROUND({det("mxm")}+MAX({c("odm")}-{det("odm")},{c("ocm")}-{det("ocm")}),2)'
                xy = f'ROUND({det("mxy")}+MAX({c("ody")}-{det("ody")},{c("ocy")}-{det("ocy")}),2)'
                f['xdm'] = f['xcm'] = '=' + guard(act, xm)
                f['xdy'] = f['xcy'] = '=' + guard(act, xy)
            elif pl_row:
                f['xdm'] = f['xcm'] = f'={c("mxm")}'
                f['xdy'] = f['xcy'] = f'={c("mxy")}'
            else:
                for x, t in (('xdm', 'tdm'), ('xcm', 'tcm'), ('xdy', 'tdy'), ('xcy', 'tcy')):
                    f[x] = f'={c(t)}'
            vals = [c(x) for x in ('tb', 'xdm', 'xcm', 'xdy', 'xcy', 'te')]
            f['shw'] = f'=IF(AND({act}=1,OR({",".join(f"ABS({v})>0.005" for v in vals)})),1,0)'
            f['ks'] = f'=IF({c("shw")}=1,{c("sk")},"")'
            assert set(f) == set(KKEYS), set(KKEYS) ^ set(f)
            for k, v in f.items():
                fmt = (None if k in ('code', 'name') else '0' if k in ('sk', 'ks', 'lo', 'hi') else
                       MONEY if (k[0] in 'otx' and k != 'typ') or k in ('net', 'mxm', 'mxy') else INT)
                helper(ws, row, KC[k], v, fmt)
            row += 1
    assert row == D0 + N_KMD
    for k in KKEYS:
        nm(f'kmd_{k}', loc(ws.title, KC[k], D0, D0 + N_KMD - 1))
    for k in ('cn', 'code', 'name', 'par', 'act'):                 # 前 N_KM 行＝会计科目表一行对一行
        nm(f'kmc_{k}', loc(ws.title, KC[k], D0, c1_end))
    ROWS['kmd'] = dict(c1_end=c1_end, n=N_KMD)


def kmd_total(key, point):
    """balance (借为正) of a system 科目 including its 明细 at a point ('0' 开账, 's' 年初, 'e' 月末)"""
    col = {'0': 't0', 's': 'ts', 'e': 'te'}[point]
    return f'INDEX(kmd_{col},{SYS[key]})'


def kmd_bs(bsi, point):
    """sum of the 一级科目 rows (not the 往来组 ones: those go through 往来底稿 by party) whose 资产负债表项目 is bsi, at a point
    ('0' 开账, 's' 年初, 'e' 月末); balances are 借为正"""
    col = {'0': 't0', 's': 'ts', 'e': 'te'}[point]
    return f'SUMPRODUCT((kmd_typ=1)*(kmd_lvl=1)*(kmd_act=1)*(kmd_bsi={bsi})*(kmd_grp=0)*kmd_{col})'
