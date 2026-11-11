"""A088 entry book: 资金台帐 (every account mixed, the 挂靠单位 too; running balance; 淡绿 site / contract / category / cost type),
应付登记 (what suppliers and 班组 ask for), 产值确认 (the owner's progress certificates with the retentions) and 往来调整 (no money moves:
业主代付, 挂靠费税调整, 借款抵扣, 往来抵账, 坏账核销, 保证金释放). The hidden columns give the report book everything per row."""
from ebase088 import *
from calc088 import esc, tr, idx, mkey, midx, pct, rate_of, code_of

CAT_T = lambda t: f'INDEX(类型首个类别,{t})&""'           # the first 收支类别 of type t (the default of a row)


def acct_idx(x):
    """own accounts 1..NA, 挂靠单位 NA+1..NA+NH (0 when blank or unknown)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},全部账户,0),0))'


def site_name(si):
    return f'INDEX(工地,{si})&""'


def uniq_contract(u, h):
    """the contract of owner u (and 挂靠单位 h when h>0) when there is exactly one, else "" """
    oh = f'{u}*100+{h}'
    with_h = f'IF(COUNTIF(合同业主挂靠键,{oh})=1,INDEX(合同简称,MATCH({oh},合同业主挂靠键,0))&"","")'
    any_h = f'IF(COUNTIFS(合同业主序,{u},合同首个,1)=1,INDEX(合同简称,MATCH({u},合同业主序,0))&"","")'
    return f'IF({h}>0,{with_h},{any_h})'


# ===================================================================== 资金台帐
def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行；挂靠单位也是账户）',
                      '每一笔钱记一行：日期、账户、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。账户可以选自己的账户，也可以选挂靠单位：'
                      '业主付给挂靠单位的工程款＝账户选挂靠单位、记收入；挂靠单位替我们付供应商＝账户选挂靠单位、记支出；我们打钱给挂靠单位、挂靠单位转回给我们＝'
                      '内部转账（账户选转出去的、对方账户选转进去的，一行记两边）；挂靠单位扣的管理费税费＝账户选挂靠单位、类别「挂靠单位扣管理费税费」。'
                      '往来单位填对方（业主、供应商、班组、个人）；工地、合同、收支类别、成本分类（淡绿）会自动带：业主＋收入＝收工程款、供应商班组＝付供应商款、'
                      '个人＝借出款（收入＝收回借款）、填了对方账户＝内部转账，不对就从下拉改。红字的行要改：类别、单位没对上的钱先算「待查」。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 15, 'no': 9, 'acct': 15, 'memo': 26, 'inc': 13, 'out': 13, 'bal': 14, 'unit': 15, 'site': 12, 'ht': 13,
                       'peer': 14, 'cat': 19, 'cost': 13, 'loan': 10, 'note': 14, 'tip': 40},
                      'D4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'loan': '@'})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        a, p_, ut, ci, ct, cls = c('acct_i'), c('peer_i'), c('ut'), c('c_i'), c('ct'), c('cls')
        rh = f'IF({a}>{HOFF},{a}-{HOFF},IF({p_}>{HOFF},{p_}-{HOFF},0))'           # the 挂靠单位 of the row (account, else peer)
        calc_cell(ws, r, C['ht'], f'=IF({ut}=1,{uniq_contract(c("u_i"), rh)},"")', '@')
        hs = f'INDEX(挂靠唯一工地,MAX(1,{rh}))'
        calc_cell(ws, r, C['site'], (f'=IF({ci}>0,IF(INDEX(合同工地序,{ci})>0,{site_name("INDEX(合同工地序," + ci + ")")},""),'
                                     f'IF(AND({c("u_i")}>0,INDEX(往来单位默认工地序,MAX(1,{c("u_i")}))>0),{site_name("INDEX(往来单位默认工地序," + c("u_i") + ")")},'
                                     f'IF(AND({rh}>0,{hs}>0),{site_name(hs)},"")))'), GEN)
        calc_cell(ws, r, C['cat'], (f'=IF({tr(c("peer"))}<>"",{CAT_T(6)},IF({ut}=1,IF(N({c("inc")})>0,{CAT_T(1)},""),'
                                    f'IF(OR({ut}=2,{ut}=3),{CAT_T(2)},IF({ut}=4,IF(N({c("out")})>0,{CAT_T(7)},{CAT_T(8)}),IF({ut}=5,{CAT_T(11)},'
                                    f'IF(AND({tr(c("site"))}<>"",{a}>0,{a}<={HOFF}),{CAT_T(3)},""))))))'), GEN)
        ud = f'INDEX(往来单位默认成本分类序,MAX(1,{c("u_i")}))'
        cd = f'INDEX(类别成本分类序,MAX(1,{c("cat_i")}))'
        calc_cell(ws, r, C['cost'], (f'=IF(OR({ct}=3,{ct}=4),IF(AND({c("u_i")}>0,{ud}>0),INDEX(成本分类,{ud})&"",'
                                     f'IF(AND({c("cat_i")}>0,{cd}>0),INDEX(成本分类,{cd})&"","")),"")'), GEN)
        lm = f'MATCH({esc(mkey(c("loan")))},借款键,0)'
        lt = f'INDEX(借款类型码,{lm})'
        f = {
            'date_u': date_u(c('date')),
            'acct_i': '=' + acct_idx(c('acct')),
            'peer_i': f'=IF({acct_idx(c("peer"))}={a},0,{acct_idx(c("peer"))})',
            'u_i': '=' + idx(c('unit'), '往来单位'),
            'ut': f'=IF({c("u_i")}>0,INDEX(往来单位类型码,{c("u_i")}),0)',
            's_i': f'=IF({ci}>0,INDEX(合同工地序,{ci}),{idx(c("site"), "工地")})',
            'c_i': '=' + midx(c('ht'), '合同键'),
            'ch': f'=IF({ci}>0,INDEX(合同挂靠序,{ci}),0)',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}>0,INDEX(类别类型码,{c("cat_i")}),0)',
            'k_i': '=' + idx(c('cost'), '成本分类'),
            'kk': f'=IF({c("k_i")}>0,INDEX(成本分类类型码,{c("k_i")}),0)',
            'l_i': (f'=IF({tr(c("loan"))}="",0,IFERROR(IF(AND(INDEX(借款单位序,{lm})={c("u_i")},'
                    f'OR(AND({lt}=1,OR({ct}=7,{ct}=8)),AND({lt}=2,OR({ct}=9,{ct}=10)))),{lm},0),0))'),
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{a}>0,OR(N({c("inc")})<>0,N({c("out")})<>0),OR(N({c("inc")})=0,N({c("out")})=0),'
                   f'OR({c("inc")}="",ISNUMBER({c("inc")})),OR({c("out")}="",ISNUMBER({c("out")}))),1,0)'),
            'net': f'=IF({c("ok")}=1,N({c("inc")})-N({c("out")}),0)',
        }
        gh_raw = f'IF({a}>{HOFF},{a}-{HOFF},{c("ch")})'
        f['cls'] = (f'=IF({c("ok")}=0,0,IF({p_}>0,6,IF(AND({ct}=1,{ci}>0),1,IF(AND({ct}=2,{c("u_i")}>0),2,'
                    f'IF(AND({ct}=3,{c("s_i")}>0,{c("k_i")}>0),3,IF(AND({ct}=4,{c("k_i")}>0),4,IF(AND({ct}=5,{gh_raw}>0),5,'
                    f'IF(AND({ct}>=7,{ct}<=11,{c("u_i")}>0),{ct},IF({ct}>=12,{ct},0)))))))))')
        f['gh'] = f'=IF({cls}=5,{gh_raw},0)'
        f['dz'] = (f'=IF({a}>{HOFF},IF({cls}=2,1,IF({cls}=3,IF({c("kk")}=2,2,1),IF(OR({cls}=4,{cls}=7,{cls}=10,{cls}=11,{cls}=0),3,0))),0)')
        f['hx'] = (f'=IF({cls}<>6,0,IF(AND({a}>{HOFF},{p_}<={HOFF}),{c("net")},IF(AND({a}<={HOFF},{p_}>{HOFF}),-{c("net")},0)))')
        f['hh'] = (f'=IF({cls}<>6,0,IF(AND({a}>{HOFF},{p_}<={HOFF}),{a}-{HOFF},IF(AND({a}<={HOFF},{p_}>{HOFF}),{p_}-{HOFF},0)))')
        f['zkey'] = f'=IF({c("ok")}=1,{c("date_u")}*{SKM}+{OFF_ZJ + i},0)'
        un, st, ht_, pe, ca, co, lo = (tr(c(k)) for k in ('unit', 'site', 'ht', 'peer', 'cat', 'cost', 'loan'))
        inc, out = c('inc'), c('out')
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在账户、挂靠单位的期初余额）') + [
            (f'{tr(c("acct"))}=""', '账户没选（自己的账户或者挂靠单位）'),
            (f'{a}=0', '账户不在【基础资料】的账户表、也不是【挂靠单位】'),
            (f'OR(AND({inc}<>"",NOT(ISNUMBER({inc}))),AND({out}<>"",NOT(ISNUMBER({out}))))', '金额要填数字'),
            (f'AND(N({inc})<>0,N({out})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({inc})=0,N({out})=0)', '没填金额'),
            (f'AND({pe}<>"",{p_}=0)', '对方账户不对（不在账户表、挂靠单位，或者跟本账户一样）'),
            (f'{ca}=""', '收支类别没选'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({un}<>"",{c("u_i")}=0)', '往来单位不在【往来单位】表'),
            (f'AND({st}<>"",{c("s_i")}=0)', '工地不在【工地】表'),
            (f'AND({ht_}<>"",{ci}=0)', '合同不在【合同台账】'),
            (f'AND({co}<>"",{c("k_i")}=0)', '成本分类不在【基础资料】的成本分类表'),
            (f'AND({lo}<>"",{c("l_i")}=0)', '借款编号不对（【借款】里没有，或者对方、借出借入对不上）'),
            (f'AND({ct}=6,{p_}=0)', '内部转账要选对方账户'),
            (f'AND({p_}>0,{ct}<>6)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({ct}=1,{ci}=0)', '收工程款要填合同'),
            (f'AND({ct}=2,{c("u_i")}=0)', '付供应商款要填往来单位'),
            (f'AND({ct}=3,{c("s_i")}=0)', '工地费用要填工地'),
            (f'AND(OR({ct}=3,{ct}=4),{c("k_i")}=0)', '要选成本分类'),
            (f'AND({ct}=5,{gh_raw}=0)', '挂靠单位扣的管理费税费：账户选那个挂靠单位（或者填合同）'),
            (f'AND({ct}>=7,{ct}<=11,{c("u_i")}=0)', '借款、往来款要填往来单位'),
            (f'AND({ci}>0,{st}<>"",{idx(c("site"), "工地")}<>{c("s_i")})', '注意：工地跟合同的工地不一样（按合同的工地算）'),
            (f'AND({ct}=1,{a}>{HOFF},{c("ch")}>0,{a}-{HOFF}<>{c("ch")})', '注意：收款的挂靠单位跟合同的挂靠单位不一样'),
            (f'AND({ct}=1,N({out})>0)', '注意：收工程款记在支出（退给业主的？）'),
            (f'AND({ct}=2,{ut}=1)', '注意：付给业主的钱一般不是付供应商款'),
            (f'AND({ct}=2,{c("s_i")}=0)', '注意：没填工地（应付照样冲，工地的应付对不上）'),
            (f'AND({ct}=3,{c("kk")}=3)', '注意：成本分类是公司费用，记在工地上'),
            (f'AND({ct}=4,{c("s_i")}>0)', '注意：公司费用不算工地成本（工地不用填）'),
            (f'AND({ct}=5,{c("s_i")}=0)', '注意：没填工地（扣的管理费税费算在没分工地）'),
            (f'AND({ct}=5,N({inc})>0)', '注意：扣管理费税费记在收入（退回来的？）'),
            (f'AND(OR({ct}=7,{ct}=10),N({inc})>0)', '注意：借出款、归还借款一般记支出'),
            (f'AND(OR({ct}=8,{ct}=9),N({out})>0)', '注意：收回借款、借入款一般记收入'),
            (f'AND({p_}>0,{a}>{HOFF},{p_}>{HOFF})', '注意：两个挂靠单位之间转钱（不算我方转入、转回）'),
            (f'AND({p_}>0,OR({a}>{HOFF},{p_}>{HOFF}),{c("s_i")}=0)', '注意：跟挂靠单位转钱没填工地（工地表里算在没分工地）'),
            (f'AND({a}>{HOFF},OR({ct}=13,{ct}=14))', '注意：股东的钱一般不经过挂靠单位'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("acct"))}="",{tr(c("memo"))}="",{inc}="",{out}="",{un}="",{pe}="",{lo}="",'
                     f'{tr(c("no"))}="",{tr(c("note"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'hx': MONEY, 'zkey': GEN})
        auto(ws, r, C['bal'], (f'=IF({c("ok")}=0,"",ROUND(INDEX(全部账户期初,{a})+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}', warn=True)
    dv(ws, '=L_往来单位', f'{C["unit"]}{R0}:{C["unit"]}{ZJ1}', warn=True)
    dv(ws, '=L_工地', f'{C["site"]}{R0}:{C["site"]}{ZJ1}', warn=True)
    dv(ws, '=L_合同', f'{C["ht"]}{R0}:{C["ht"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_成本分类', f'{C["cost"]}{R0}:{C["cost"]}{ZJ1}', warn=True)
    dv(ws, '=L_借款', f'{C["loan"]}{R0}:{C["loan"]}{ZJ1}', warn=True)


# ===================================================================== 应付登记
def build_yf(ws):
    C = YFc
    last = list_sheet(ws, YF_SPEC, C, YF_INPUT, YF_HIDDEN, YF1, f'{CO} · 应付登记（供应商、班组请款、对账单，一笔一行）',
                      '供应商、班组来请款、给对账单，核对好了先在这里登一行（这一天就算这个工地的成本、欠他的钱）：日期、往来单位、工地（淡绿＝单位的默认工地）、'
                      '成本分类（淡绿＝单位的默认）、内容、数量、单价，金额（淡绿）＝数量×单价，也可以直接填金额。要发票（淡绿）按单位。付钱在【资金台帐】记'
                      '（我们付的、挂靠单位替我们付的都一样，类别「付供应商款」），业主直接替我们付的在【往来调整】记「业主代付」。退货、扣款填负数。'
                      '没填工地的算公司费用。红字的行先不算，改好了就算。',
                      {'date': 15, 'unit': 16, 'site': 13, 'ht': 13, 'cost': 13, 'content': 24, 'qty': 9, 'price': 10, 'amt': 14,
                       'need': 8, 'dzno': 12, 'note': 16, 'tip': 40},
                      'C4', TAB_BLUE, note_h=78, fmts={'date': DATE_CN, 'ht': '@', 'qty': QTY3, 'price': NUM4})
    for r in range(R0, YF1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        u, ci = c('u_i'), c('c_i')
        sd = f'INDEX(往来单位默认工地序,MAX(1,{u}))'
        calc_cell(ws, r, C['site'], (f'=IF({ci}>0,IF(INDEX(合同工地序,{ci})>0,INDEX(工地,INDEX(合同工地序,{ci}))&"",""),'
                                     f'IF(AND({u}>0,{sd}>0),INDEX(工地,{sd})&"",""))'), GEN)
        kd = f'INDEX(往来单位默认成本分类序,MAX(1,{u}))'
        calc_cell(ws, r, C['cost'], f'=IF(AND({u}>0,{kd}>0),INDEX(成本分类,{kd})&"","")', GEN)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY0)
        calc_cell(ws, r, C['need'], f'=IF({u}>0,IF(INDEX(往来单位要票,{u})=1,"要","不要"),"")', GEN)
        nd = tr(c('need'))
        f = {
            'date_u': date_u(c('date')),
            'u_i': '=' + idx(c('unit'), '往来单位'),
            's_i': f'=IF({ci}>0,INDEX(合同工地序,{ci}),{idx(c("site"), "工地")})',
            'c_i': '=' + midx(c('ht'), '合同键'),
            'k_i': '=' + idx(c('cost'), '成本分类'),
            'kk': f'=IF({c("k_i")}>0,INDEX(成本分类类型码,{c("k_i")}),0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("err")}=0),1,0)',
            'amt_u': f'=IF({c("ok")}=1,N({c("amt")}),0)',
            'need_u': f'=IF({c("ok")}=0,0,IF({nd}="要",1,IF({nd}="不要",0,IF({u}>0,INDEX(往来单位要票,{u}),1))))',
            'ykey': f'=IF({c("ok")}=1,{c("date_u")}*{SKM}+{OFF_YF + i},0)',
        }
        qn, pn, an = (f'ISNUMBER({c(k)})' for k in ('qty', 'price', 'amt'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天欠的填在【往来单位】的期初应付）') + [
            (f'{tr(c("unit"))}=""', '往来单位没填'),
            (f'{u}=0', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("site"))}<>"",{idx(c("site"), "工地")}=0)', '工地不在【工地】表'),
            (f'AND({tr(c("ht"))}<>"",{ci}=0)', '合同不在【合同台账】'),
            (f'{tr(c("cost"))}=""', '成本分类没选'),
            (f'{c("k_i")}=0', '成本分类不在【基础资料】的成本分类表'),
            (f'OR(AND({tr(c("qty"))}<>"",NOT({qn})),AND({tr(c("price"))}<>"",NOT({pn})),AND({tr(c("amt"))}<>"",NOT({an})))',
             '数量、单价、金额要填数字'),
            (f'N({c("amt")})=0', '没有金额（填数量和单价，或者直接填金额）'),
            (f'AND({nd}<>"",{nd}<>"要",{nd}<>"不要")', '要发票填 要 或 不要'),
            (f'AND({ci}>0,{tr(c("site"))}<>"",{idx(c("site"), "工地")}<>{c("s_i")})', '注意：工地跟合同的工地不一样（按合同的工地算）'),
            (f'{c("s_i")}=0', '注意：没填工地（算公司费用）'),
            (f'{c("kk")}=3', '注意：成本分类是公司费用，记在工地上'),
            (f'INDEX(往来单位类型码,MAX(1,{u}))=1', '注意：业主一般不登应付'),
            (f'AND({qn},{pn},{an},ABS(N({c("amt")})-ROUND(N({c("qty")})*N({c("price")}),2))>0.05)', '注意：金额≠数量×单价（金额是手填的？）'),
            (f'N({c("amt")})<0', '（负数：退货、扣款，冲减应付和成本）'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("unit"))}="",{tr(c("ht"))}="",{tr(c("content"))}="",{tr(c("qty"))}="",{tr(c("price"))}="",'
                     f'{tr(c("amt"))}="",{tr(c("dzno"))}="",{tr(c("note"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, YF_HIDDEN, {'date_u': DATE, 'amt_u': MONEY, 'ykey': GEN})
    finish(ws, C, YF_HIDDEN, C['tip'], YF1, last)
    print_to_last(ws, [C['date'], C['unit'], C['content']], C['err'], last, YF1)
    dv(ws, '=L_往来单位', f'{C["unit"]}{R0}:{C["unit"]}{YF1}', warn=True)
    dv(ws, '=L_工地', f'{C["site"]}{R0}:{C["site"]}{YF1}', warn=True)
    dv(ws, '=L_合同', f'{C["ht"]}{R0}:{C["ht"]}{YF1}', warn=True)
    dv(ws, '=L_成本分类', f'{C["cost"]}{R0}:{C["cost"]}{YF1}', warn=True)
    dv(ws, NEEDS, f'{C["need"]}{R0}:{C["need"]}{YF1}')


# ===================================================================== 产值确认
def build_cz(ws):
    C = CZc
    last = list_sheet(ws, CZ_SPEC, C, CZ_INPUT, CZ_HIDDEN, CZ1, f'{CO} · 产值确认（业主的计量、进度确认，一期一行）',
                      '业主每确认一期进度（计量）登一行：日期、合同、期次、本期确认产值（含税），扣除费用（业主扣的水电费、罚款等）。四种暂扣保证金（淡绿）＝产值×'
                      '【合同台账】这份合同的比例，业主实际扣的不一样就直接改。本期应收进度款＝产值－扣除－暂扣。其中农民工资：这一期产值里要付给农民工的部分'
                      '（业主直接代付的在【往来调整】记「业主代付」）。暂扣的保证金在合同的质保期到了以后自动算到期，提前退的在【往来调整】记「保证金释放」。',
                      {'date': 15, 'ht': 14, 'site': 12, 'period': 8, 'qv': 15, 'ded': 12, 't1': 13, 't2': 12, 't3': 12, 't4': 12,
                       'arp': 14, 'wage': 12, 'note': 16, 'tip': 40},
                      'C4', TAB_BLUE, note_h=64, hdr_h=60, fmts={'date': DATE_CN, 'ht': '@', 'qv': MONEY, 'ded': MONEY, 'wage': MONEY})
    for r in range(R0, CZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        ci = c('c_i')
        for k, nm_ in (('t1', '合同安全比例'), ('t2', '合同保留比例'), ('t3', '合同质量比例'), ('t4', '合同农民工比例')):
            pr = f'INDEX({nm_},{ci})'
            calc_cell(ws, r, C[k], f'=IF(AND({ci}>0,ISNUMBER({c("qv")})),IF({pr}=0,"",ROUND({c("qv")}*{pr},2)),"")', MONEY0)
        ok = c('ok')
        f = {
            'date_u': date_u(c('date')),
            'c_i': '=' + midx(c('ht'), '合同键'),
            's_i': f'=IF({ci}>0,INDEX(合同工地序,{ci}),0)',
            'h_i': f'=IF({ci}>0,INDEX(合同挂靠序,{ci}),0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("err")}=0),1,0)',
            'q_u': f'=IF({ok}=1,N({c("qv")}),0)',
            'x_u': f'=IF({ok}=1,N({c("ded")}),0)',
            't_u': f'=IF({ok}=1,N({c("t1")})+N({c("t2")})+N({c("t3")})+N({c("t4")}),0)',
            'w_u': f'=IF({ok}=1,N({c("wage")}),0)',
            'ckey': f'=IF({ok}=1,{c("date_u")}*{SKM}+{OFF_CZ + i},0)',
        }
        f['site'] = f'=IF({c("s_i")}>0,INDEX(工地,{c("s_i")})&"","")'
        f['arp'] = f'=IF({ok}=1,ROUND({c("q_u")}-{c("x_u")}-{c("t_u")},2),"")'
        nums = [c(k) for k in ('ded', 't1', 't2', 't3', 't4', 'wage')]
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账时的累计产值填在【合同台账】）') + [
            (f'{tr(c("ht"))}=""', '合同没填'),
            (f'{ci}=0', '合同不在【合同台账】'),
            (f'NOT(ISNUMBER({c("qv")}))', '本期确认产值要填数字'),
            ('OR(' + ','.join(f'AND({tr(x)}<>"",NOT(ISNUMBER({x})))' for x in nums) + ')', '金额要填数字'),
            (f'N({c("wage")})>N({c("qv")})', '注意：农民工资比产值还多'),
            (f'N({c("qv")})-N({c("ded")})-(N({c("t1")})+N({c("t2")})+N({c("t3")})+N({c("t4")}))<0', '注意：应收进度款是负数'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("ht"))}="",{tr(c("period"))}="",{tr(c("qv"))}="",{tr(c("ded"))}="",{tr(c("wage"))}="",'
                     f'{tr(c("note"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CZ_HIDDEN, {'date_u': DATE, 'q_u': MONEY, 'x_u': MONEY, 't_u': MONEY, 'w_u': MONEY, 'ckey': GEN, 'site': None,
                                    'arp': MONEY})
    finish(ws, C, CZ_HIDDEN, C['tip'], CZ1, last)
    print_to_last(ws, [C['date'], C['ht'], C['qv']], C['err'], last, CZ1)
    dv(ws, '=L_合同', f'{C["ht"]}{R0}:{C["ht"]}{CZ1}', warn=True)


# ===================================================================== 往来调整
def build_wt(ws):
    C = WTc
    last = list_sheet(ws, WT_SPEC, C, WT_INPUT, WT_HIDDEN, WT1, f'{CO} · 往来调整（不经过账户的：业主代付、抵账、核销、费税调整、保证金释放）',
                      '不动我们账户、挂靠单位账户的钱，在这里登一行。业主代付：业主直接替我们付给农民工、供应商（例如代付农民工资）——填合同（算这份合同已收）'
                      '和往来单位（冲他的应付；没有登应付的，往来单位空着、选成本分类，直接算工地成本）。挂靠费税调整：挂靠单位实际要扣的管理费、税费跟按开票算的不一样，'
                      '差额填在这里（填合同、费税项目，多扣填正数）。借款抵扣：借出去的钱用工资、工钱抵（填往来单位；选成本分类＝直接算费用，例如工资抵扣；'
                      '成本分类空着＝抵他的应付）。往来抵账：他的押金、往来款抵我们欠他的应付。坏账核销：收不回来的工程款（填合同）、借款（填往来单位）。'
                      '保证金释放：暂扣的保证金提前退（填合同，算到期应收）。金额填正数（反方向的填负数）。',
                      {'date': 15, 'typ': 15, 'ht': 13, 'unit': 15, 'site': 12, 'cost': 12, 'fx': 13, 'loan': 10, 'amt': 13, 'note': 28,
                       'tip': 40},
                      'C4', TAB_BLUE, note_h=106, fmts={'date': DATE_CN, 'ht': '@', 'loan': '@', 'amt': MONEY})
    for r in range(R0, WT1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        ci, u, tc, X, ok = c('c_i'), c('u_i'), c('tc'), c('X'), c('ok')
        sd = f'INDEX(往来单位默认工地序,MAX(1,{u}))'
        calc_cell(ws, r, C['site'], (f'=IF({ci}>0,IF(INDEX(合同工地序,{ci})>0,INDEX(工地,INDEX(合同工地序,{ci}))&"",""),'
                                     f'IF(AND({u}>0,{sd}>0),INDEX(工地,{sd})&"",""))'), GEN)
        lm = f'MATCH({esc(mkey(c("loan")))},借款键,0)'
        f = {
            'date_u': date_u(c('date')),
            'tc': f'={code_of(c("typ"), WT_TYPES)}',
            'c_i': '=' + midx(c('ht'), '合同键'),
            'ch': f'=IF({ci}>0,INDEX(合同挂靠序,{ci}),0)',
            'u_i': '=' + idx(c('unit'), '往来单位'),
            'ut': f'=IF({u}>0,INDEX(往来单位类型码,{u}),0)',
            's_i': f'=IF({ci}>0,INDEX(合同工地序,{ci}),{idx(c("site"), "工地")})',
            'k_i': '=' + idx(c('cost'), '成本分类'),
            'kk': f'=IF({c("k_i")}>0,INDEX(成本分类类型码,{c("k_i")}),0)',
            'fxc': f'={code_of(c("fx"), FX_NAMES)}',
            'l_i': (f'=IF({tr(c("loan"))}="",0,IFERROR(IF(AND(INDEX(借款单位序,{lm})={u},INDEX(借款类型码,{lm})=1,OR({tc}=3,{tc}=6)),{lm},0),0))'),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("err")}=0),1,0)',
            'X': f'=IF({ok}=1,N({c("amt")}),0)',
            'e_rcv': f'=IF({tc}=1,{X},0)',
            'e_ap': f'=IF(OR(AND({tc}=1,{u}>0),AND({tc}=3,{c("k_i")}=0),{tc}=4),-{X},0)',
            'e_cost': f'=IF(OR(AND({tc}=1,{u}=0),AND({tc}=3,{c("k_i")}>0)),{X},0)',
            'e_fee': f'=IF({tc}=2,{X},0)',
            'e_ln': f'=IF(OR({tc}=3,{tc}=6),-{X},0)',
            'e_wl': f'=IF({tc}=4,-{X},0)',
            'e_wo': f'=IF({tc}=5,{X},0)',
            'e_rel': f'=IF({tc}=7,{X},0)',
            'e_bad': f'=IF(OR({tc}=5,{tc}=6),{X},0)',
            'wkey': f'=IF({ok}=1,{c("date_u")}*{SKM}+{OFF_WT + i},0)',
        }
        ht_, un, st, co, fx, lo = (tr(c(k)) for k in ('ht', 'unit', 'site', 'cost', 'fx', 'loan'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("typ"))}=""', '调整类型没选'),
            (f'{tc}=0', '调整类型只选 业主代付、挂靠费税调整、借款抵扣、往来抵账、坏账核销（工程款／借款）、保证金释放'),
            (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字'),
            (f'N({c("amt")})=0', '没填金额'),
            (f'AND({ht_}<>"",{ci}=0)', '合同不在【合同台账】'),
            (f'AND({un}<>"",{u}=0)', '往来单位不在【往来单位】表'),
            (f'AND({st}<>"",{idx(c("site"), "工地")}=0)', '工地不在【工地】表'),
            (f'AND({co}<>"",{c("k_i")}=0)', '成本分类不在【基础资料】的成本分类表'),
            (f'AND({lo}<>"",{c("l_i")}=0)', '借款编号不对（【借款】里没有，或者不是这个人借出去的）'),
            (f'AND(OR({tc}=1,{tc}=2,{tc}=5,{tc}=7),{ci}=0)', '这个调整类型要填合同'),
            (f'AND(OR({tc}=3,{tc}=4,{tc}=6),{u}=0)', '这个调整类型要填往来单位'),
            (f'AND({tc}=1,{u}=0,{c("k_i")}=0)', '业主代付没填往来单位的，要选成本分类（直接算工地成本）'),
            (f'AND({tc}=2,{c("fxc")}=0)', '挂靠费税调整要选费税项目'),
            (f'AND({fx}<>"",{tc}<>2)', '注意：费税项目只有挂靠费税调整才用'),
            (f'AND({tc}=1,{u}>0,{c("k_i")}>0)', '注意：填了往来单位就冲他的应付，成本分类用不到'),
            (f'AND({tc}=3,{c("k_i")}>0,{c("s_i")}=0)', '（借款抵扣：算公司费用）'),
            (f'N({c("amt")})<0', '注意：金额是负数（反方向调整）'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("typ"))}="",{ht_}="",{un}="",{co}="",{fx}="",{lo}="",{tr(c("amt"))}="",'
                     f'{tr(c("note"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, WT_HIDDEN, {'date_u': DATE, 'X': MONEY, 'e_rcv': MONEY, 'e_ap': MONEY, 'e_cost': MONEY, 'e_fee': MONEY,
                                    'e_ln': MONEY, 'e_wl': MONEY, 'e_wo': MONEY, 'e_rel': MONEY, 'e_bad': MONEY, 'wkey': GEN})
    finish(ws, C, WT_HIDDEN, C['tip'], WT1, last)
    print_to_last(ws, [C['date'], C['typ'], C['amt']], C['err'], last, WT1)
    dv(ws, ','.join(WT_TYPES), f'{C["typ"]}{R0}:{C["typ"]}{WT1}')
    dv(ws, '=L_合同', f'{C["ht"]}{R0}:{C["ht"]}{WT1}', warn=True)
    dv(ws, '=L_往来单位', f'{C["unit"]}{R0}:{C["unit"]}{WT1}', warn=True)
    dv(ws, '=L_工地', f'{C["site"]}{R0}:{C["site"]}{WT1}', warn=True)
    dv(ws, '=L_成本分类', f'{C["cost"]}{R0}:{C["cost"]}{WT1}', warn=True)
    dv(ws, ','.join(FX_NAMES), f'{C["fx"]}{R0}:{C["fx"]}{WT1}')
    dv(ws, '=L_借款', f'{C["loan"]}{R0}:{C["loan"]}{WT1}', warn=True)
