"""Entry book, part 2: 资金流水 (mixed entry, running balance per account and for all accounts), 应收应付登记, 工资表, 贷款台账."""
from ebase118 import *

T = CT


def _content(*cells):
    return 'OR(' + ','.join(f'{tr(x)}<>""' for x in cells) + ')'


def _first(t):
    return f'IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")'


def _named(name, t=None):
    """the category with this name; when it is not there: the first category of type t (or blank)"""
    fb = _first(t) if t else '""'
    return f'IFERROR(INDEX(类别,MATCH("{name}",类别,0))&"",{fb})'


def ded_cols(c, du):
    """返点、施救费（扣减额不是 0 的行）对到【维修单补充】哪一行，一栏就好：扣减键＝那一行×10＋扣减码（维修单补充按段加总）。
    填车牌＝这台车接车日期在这一天＋DED_BEFORE 天以前、最晚的那一次（这台车这一天的第一行），也就是接车前 DED_BEFORE 天到下一次接车前
    DED_BEFORE 天；比这台车第一次接车还早 DED_BEFORE 天以上的记成负的（这台车最早接车那一行，提示「接车以前的扣减」）；车牌在维修单补充
    没有的是 0。只看维修单补充自己填的车牌、接车日期（文字的「车牌|接车日」），不看从【汽修_销售导入】带出来的单号、完工日期，也不看有效：
    贴一次维修清单、录一行维修单补充，这一栏才不会每一行都跟着重算。对上的那一行跟上面的行是同一张维修单（重复的）、填的是维修单号的，
    都在维修单补充那边加（扣减单号键＝填的车牌／单号｜扣减码，只看这一行自己）"""
    kk, dd, dza = c('kk'), c('dd'), c('dza')
    mx = f'_xlfn.MAXIFS(补充接车日,补充车牌键,{kk},补充接车日,"<="&({du}+{DED_BEFORE}))'
    first_rd = f'_xlfn.MINIFS(补充接车日,补充车牌键,{kk})'
    return {
        'wk': (f'=IF({dza}=0,0,IF({mx}>0,IFERROR(MATCH({kk}&"|"&{mx},补充车牌日,0)*10+{dd},0),'
               f'IF(COUNTIF(补充车牌键,{kk})>0,-IFERROR(MATCH({kk}&"|"&{first_rd},补充车牌日,0),0),0)))'),
        'kkd': f'=IF({dza}=0,"",{kk}&"|"&{dd})',
    }


# ===================================================================== 资金流水
def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT + ZJ_CALC, ZJ_HIDDEN, ZJ1, f'{CO} · 资金流水（所有账户收支混合登记，一笔一行，余额即时算）',
                      '照原来的收支明细记：日期、内容、收支类别、收入或支出（一行只填一边，支出填正数、负数都算付出去的）、收支付账户、备注。结余合计＝所有账户记到这一行的合计，'
                      '本账户余额＝这个账户记到这一行的。开账那天的余额填【基础资料】② 期初余额（不用再记「结转上月」）。收支类别（淡绿）按往来单位自动带：挂账单位收钱＝收-维修回款，'
                      '保险公司、客户收钱＝收-维修收入，付供应商＝支-应付配件款，员工＝支-工资社保，填了对方账户＝内部调账，别的从下拉选。收钱、付钱、管理费、往来款要填往来单位'
                      '（收修车钱没填的：车牌／单号对上维修单就记给那张单的付款方，不然算散客）。返点、施救费填车牌，就从那台车的外勤绩效扣。自己账户之间转钱：账户填转出的、'
                      '支出填金额、对方账户填转入的（一行就够）。红字的行钱照样算在账户上，分类算「待查」。可以在下面接着记，不要在中间插行。',
                      {'date': 16, 'memo': 26, 'cat': 15, 'inc': 13, 'out': 13, 'tot': 14, 'acct': 12, 'note': 18, 'party': 14, 'ref': 14,
                       'disc': 11, 'peer': 12, 'bal': 14, 'tip': 46},
                      'D4', TAB_GREEN, note_h=100, hdr_h=58,
                      fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'disc': MONEY, 'ref': TEXT})
    AK, PKc, K_, NT, ST, RK = C['ak'], C['pk'], C['bal'], C['net'], C['st'], C['rk']
    jc, dk_ = q(JC), q(DK)

    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        sg = (r - R0) // ZJ_SEG + 1                 # 这一行在第几段；ss＝这一段第一行
        ss = R0 + (sg - 1) * ZJ_SEG
        p, e, ct, cat_i, pu, kk, lr, du = c('p'), c('e'), c('ct'), c('cat_i'), c('pu'), c('kk'), c('lr'), c('du')
        content = _content(c('date'), c('memo'), c('inc'), c('out'), c('acct'), c('party'), c('ref'), c('peer'))
        inc_pos = f'N({c("inc")})>0'
        ptype = f'N(INDEX(单位类型码,MAX(1,{p})))'
        unit_cat = (f'CHOOSE(MAX(1,{ptype}),IF({inc_pos},{_named("收-维修收入", T["收款"])},""),'
                    f'IF({inc_pos},{_named("收-维修回款", T["收款"])},""),IF({inc_pos},{_named("收-维修收入", T["收款"])},""),'
                    f'IF({inc_pos},"",{_named("支-应付配件款", T["付款"])}),IF({inc_pos},"",{_named("支-外修费")}),'
                    f'IF({inc_pos},{_named("收-挂靠点位")},""),{_named("收支-股东往来", T["股东"])},"")')
        calc_cell(ws, r, C['cat'], (f'=IF(NOT({content}),"",IF({tr(c("peer"))}<>"",{_first(T["内部调账"])},'
                                    f'IF(AND({e}>0,{p}<=0),{_named("支-工资社保", T["发工资"])},IF({p}>0,{unit_cat},""))))'), GEN)
        cat_ok = f'AND({cat_i}>0,INDEX(类别有效,MAX(1,{cat_i}))=1)'
        praw = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),-1))'
        peer_ok = f'AND({praw}>0,INDEX(账户有效,MAX(1,{praw}))=1,{praw}<>{c("acc_i")})'
        party_need = f'OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["保险管理费"]},{ct}={T["往来款"]})'
        loan_ok = f'AND({lr}>0,INDEX(贷款有效,MAX(1,{lr}))=1)'
        pok = (f'IF({ct}={T["收款"]},OR({pv(p)},AND({tr(c("party"))}="",散客序>0)),{pv(p)})')
        bad = (f'OR(NOT({cat_ok}),AND({party_need},NOT({pok})),'
               f'AND({tr(c("peer"))}<>"",OR({ct}<>{T["内部调账"]},NOT({peer_ok}))),'
               f'AND({ct}={T["还贷款"]},OR(NOT({loan_ok}),{c("net")}>0)),AND({ct}={T["借款"]},{kk}<>"",NOT({loan_ok})))')
        okr = f'{c("ok")}=1'
        # 收钱没填往来单位的记给散客；车牌／单号对上维修单、记给那张单的付款方在报表本算（这里要是去查【汽修_销售导入】，
        # 一贴维修清单资金流水就整栏重算）
        f = {
            'du': '=' + dval(c('date')),
            'acc_i': f'=IF({tr(c("acct"))}="",0,IFERROR(MATCH({esc(tr(c("acct")))},账户,0),-1))',
            'ok': (f'=IF(AND({du}>=开账日,{mon(du)}<={N_MON},{c("acc_i")}>0,INDEX(账户有效,MAX(1,{c("acc_i")}))=1,'
                   f'{numok(c("inc"), c("out"))},OR(N({c("inc")})<>0,N({c("out")})<>0),OR(N({c("inc")})=0,N({c("out")})=0)),1,0)'),
            'mi': f'=IF({okr},{mon(du)},0)',
            'acc_t': f'=IF({c("acc_i")}<=0,0,N(INDEX(账户类型码,{c("acc_i")})))',
            'cat_i': '=' + idx_or_bad(c('cat'), '类别'),
            'ct': f'=IF({cat_ok},N(INDEX(类别类型码,{cat_i})),0)',
            'plc': f'=IF({ct}={T["损益"]},N(INDEX(类别利润码,{cat_i})),0)',
            'ln': f'=IF({cat_i}>0,MAX(0,N(INDEX(类别行序,{cat_i}))),0)',
            'dd': f'=IF({ct}={T["损益"]},MAX(0,N(INDEX(类别扣减码,{cat_i}))),0)',
            'p': '=' + idx_or_bad(c('party'), '单位'),
            'e': '=' + idx_or_bad(c('party'), '员工'),
            'kk': f'=IF({tr(c("ref"))}="","",{skey(c("ref"))})',
            'pu': (f'=IF({ct}={T["收款"]},IF({pv(p)},{p},IF(AND({tr(c("party"))}="",散客序>0),散客序,0)),'
                   f'IF({party_need},IF({pv(p)},{p},0),0))'),
            'lr': f'=IF(OR({ct}={T["借款"]},{ct}={T["还贷款"]}),IF({kk}="",0,IFERROR(MATCH({esc(tr(c("ref")))},贷款号,0),-1)),0)',
            'net': f'=IF({okr},ROUND(N({c("inc")})-ABS(N({c("out")})),2),0)',
            'outp': f'=IF({okr},ABS(N({c("out")})),0)',
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad},0,{ct}))',
            'peer_i': f'=IF(AND({c("eff")}={T["内部调账"]},{peer_ok}),{praw},0)',
            'dsc': f'=IF(AND({okr},OR({c("eff")}={T["收款"]},{c("eff")}={T["付款"]})),N({c("disc")}),0)',
            # 返点、施救费（类别有外勤扣减、填了车牌／单号）：扣减额；对到【维修单补充】哪一行见 ded_cols
            'dza': f'=IF(AND({c("eff")}={T["损益"]},{c("dd")}>0,{kk}<>""),-{c("net")},0)',
            **ded_cols(c, du),
            'sk': f'=IF(OR({c("eff")}={T["收款"]},{c("eff")}={T["付款"]}),{du}*100000+{SK_OFF["zj"] + j},0)',
            'st': f'=IF(AND({okr},{c("peer_i")}=0),{c("net")},0)',
            'rk': f'=IF(AND({okr},{ct}={T["还贷款"]}),{lr},0)',
            'ak': f'=IF({okr},{c("acc_i")},0)',
            'pk': f'={c("peer_i")}',
        }
        PR_ = f'INDEX(贷款本金,{lr})'
        rt = f'N(INDEX(贷款利率,{lr}))/12'
        n_ = f'INDEX(贷款期数,{lr})'
        before = '' if sg == 1 else f'+N(INDEX({dk_}${CL(DK_CP0 + sg - 2)}${R0}:${CL(DK_CP0 + sg - 2)}${DK1},{lr}))'
        kth = f'(N(INDEX(贷款已还期数,{lr})){before}+COUNTIF(${RK}${ss}:{RK}{r},{lr}))'
        sched = (f'CHOOSE(MAX(1,N(INDEX(贷款方式码,{lr}))),IF({rt}=0,0,IPMT({rt},{kth},{n_},-{PR_})),{PR_}*{rt}*(1-({kth}-1)/{n_}),'
                 f'{PR_}*{rt})')
        f['intr'] = f'=IF({c("eff")}={T["还贷款"]},IFERROR(MIN(-{c("net")},MAX(0,ROUND({sched},2))),0),0)'
        a_ = f'{AK}{r}'
        start = (f'N(INDEX(账户期初,{a_}))' if sg == 1 else
                 f'N(INDEX({jc}${cp_col(sg - 1)}${ACC0}:${cp_col(sg - 1)}${ACC1},{a_}))')
        f['bal'] = (f'=IF({a_}=0,"",ROUND({start}+SUMIFS(${NT}${ss}:{NT}{r},${AK}${ss}:{AK}{r},{a_})'
                    f'-SUMIFS(${NT}${ss}:{NT}{r},${PKc}${ss}:{PKc}{r},{a_}),2))')
        t0 = 'SUMIFS(账户期初,账户有效,1)' if sg == 1 else f'{jc}${cp_col(sg - 1)}${CP_TOT}'
        f['tsum'] = f'=ROUND({t0}+SUM(${ST}${ss}:{ST}{r}),2)'
        f['tot'] = f'=IF({content},{c("tsum")},"")'
        ptyped = f'{tr(c("party"))}<>""'
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
            (f'{tr(c("acct"))}=""', '没选收支付账户'),
            (f'{c("acc_i")}<0', '账户不在【基础资料】② 资金账户'),
            (f'INDEX(账户有效,MAX(1,{c("acc_i")}))<>1', '【基础资料】② 这个账户那一行有问题'),
            (f'NOT({numok(c("inc"), c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'{praw}<0', '对方账户不在【基础资料】② 资金账户'),
            (f'AND({praw}>0,{praw}={c("acc_i")})', '对方账户跟收支付账户一样'),
            (f'AND({praw}>0,NOT({peer_ok}))', '对方账户那一行有问题'),
            (f'AND({tr(c("cat"))}="",{tr(c("peer"))}<>"")', '收支类别没选：填了对方账户的选「内部调账」'),
            (f'{tr(c("cat"))}=""', '收支类别没选（从下拉选）'),
            (f'{cat_i}<0', '收支类别不在【收支类别】'),
            (f'NOT({cat_ok})', '【收支类别】这个类别那一行有问题'),
            (f'AND({tr(c("peer"))}<>"",{ct}<>{T["内部调账"]})', '填了对方账户的，收支类别要选内部调账'),
            (f'AND({party_need},{ct}<>{T["收款"]},NOT({ptyped}))', '付款、保险管理费、往来款要填往来单位'),
            (f'AND({party_need},{ptyped},{p}<0)', '往来单位不在【往来单位】'),
            (f'AND({party_need},{ptyped},NOT({pv(p)}))', '【往来单位】这个单位那一行有问题'),
            (f'AND({ct}={T["收款"]},NOT({pok}))', '收款记给谁找不到（【基础资料】① 散客要在往来单位表）'),
            (f'AND({ct}={T["还贷款"]},{kk}="")', '还贷款要在「车牌／单号」填贷款号（【贷款台账】的）'),
            (f'AND({ct}={T["还贷款"]},NOT({loan_ok}))', '贷款号不在【贷款台账】（或那一行有问题）'),
            (f'AND({ct}={T["还贷款"]},{c("net")}>0)', '还贷款要记在支出'),
            (f'AND({ct}={T["借款"]},{kk}<>"",NOT({loan_ok}))', '贷款号不在【贷款台账】（或那一行有问题）'),
            (f'NOT({numok(c("disc"))})', '优惠／折让要填数字'),
            (f'AND(N({c("disc")})<>0,{ct}<>{T["收款"]},{ct}<>{T["付款"]})', '注意：优惠／折让只用在收款、付款（这个不算）'),
            (f'AND({ct}={T["收款"]},NOT({ptyped}),散客序>0,{kk}="")', '注意：收款没填往来单位，记给散客'),
            (f'AND({ct}={T["保险管理费"]},{pv(p)},{ptype}<>3)', '注意：保险管理费的往来单位一般是保险公司'),
            (f'AND({ct}={T["发工资"]},{ptyped},{e}<=0)', '注意：发工资的对方不在【员工】（只冲应付工资合计，不算到人）'),
            (f'AND({ptyped},{p}<=0,{e}<=0,NOT({party_need}),{ct}<>{T["发工资"]})', '注意：往来单位不在表里（这个类别不用往来单位，不算）'),
            (f'AND({okr},N({K_}{r})<-0.005,{c("acc_t")}<>2,{c("acc_t")}<>3)', '注意：这个账户的余额是负数'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'du': DATE, 'net': MONEY, 'outp': MONEY, 'dsc': MONEY, 'intr': MONEY, 'dza': MONEY, 'bal': MONEY,
                                     'st': MONEY, 'tsum': MONEY, 'tot': MONEY, 'sk': '0', 'kk': GEN})
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', stop=False)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


def build_cp(wb):
    """段末检查点（资金流水每 ZJ_SEG 行一段）：【基础资料】隐藏栏每个账户到这一段末的余额、所有账户合计；【贷款台账】隐藏栏每笔贷款到这一段末
    记了几笔还贷款。资金流水每一行只加自己这一段，改一笔只重算这一段和后面的检查点。"""
    C = ZJc
    jc, dk = wb[JC], wb[DK]
    z = q(ZJ)
    rg = lambda k, a, b: f'{z}${C[k]}${a}:${C[k]}${b}'
    helper(jc, ACC0 - 1, CL(CP0 - 1), '段末余额→')
    for sg in range(1, N_SEG + 1):
        ss, se = R0 + (sg - 1) * ZJ_SEG, min(ZJ1, R0 + sg * ZJ_SEG - 1)
        L_ = cp_col(sg)
        helper(jc, ACC0 - 1, L_, f'第{sg}段末（{ss}～{se}行）')
        for a in range(1, N_ACC + 1):
            r = ACC0 + a - 1
            prev = f'N({ACCc["open"]}{r})' if sg == 1 else f'{cp_col(sg - 1)}{r}'
            helper(jc, r, L_, (f'=ROUND({prev}+SUMIFS({rg("net", ss, se)},{rg("ak", ss, se)},{a})'
                               f'-SUMIFS({rg("net", ss, se)},{rg("pk", ss, se)},{a}),2)'), MONEY)
        prev = 'SUMIFS(账户期初,账户有效,1)' if sg == 1 else f'{cp_col(sg - 1)}{CP_TOT}'
        helper(jc, CP_TOT, L_, f'=ROUND({prev}+SUM({rg("st", ss, se)}),2)', MONEY)
        jc.column_dimensions[L_].hidden = True
        D_ = CL(DK_CP0 + sg - 1)
        helper(dk, 3, D_, f'第{sg}段末还款笔数')
        for i in range(1, DK1 - R0 + 2):
            r = R0 + i - 1
            prev = '' if sg == 1 else f'N({CL(DK_CP0 + sg - 2)}{r})+'
            helper(dk, r, D_, f'={prev}COUNTIF({rg("rk", ss, se)},{i})', INT)
        dk.column_dimensions[D_].hidden = True
    helper(jc, CP_TOT, CL(CP0 - 1), '所有账户合计→')
    # 返点、施救费的扣减键按段统计：正的最小、最大（没有＝1E+9、0），负的几笔，有扣减额、没对上车牌的几笔（填单号的）；
    # 应收应付登记当一段（放在最后一段右边一栏）
    segs = [(cp_col(sg), z, ZJc, R0 + (sg - 1) * ZJ_SEG, min(ZJ1, R0 + sg * ZJ_SEG - 1)) for sg in range(1, N_SEG + 1)]
    segs.append((cp_col(N_SEG + 1), q(YS), YSc, R0, YS1))
    for L_, sh, cm, a, b in segs:
        wk = f'{sh}${cm["wk"]}${a}:${cm["wk"]}${b}'
        helper(jc, SEG_LO, L_, f'=IF(COUNTIF({wk},">0")=0,1E+9,_xlfn.MINIFS({wk},{wk},">0"))', '0')
        helper(jc, SEG_HI, L_, f'=_xlfn.MAXIFS({wk},{wk},">0")', '0')
        helper(jc, SEG_NEG, L_, f'=COUNTIF({wk},"<0")', '0')
        helper(jc, SEG_DOC, L_, f'=COUNTIFS({sh}${cm["dza"]}${a}:${cm["dza"]}${b},"<>0",{wk},0)', '0')
    helper(jc, ACC0 - 1, cp_col(N_SEG + 1), '应收应付登记（只有扣减键统计）')
    jc.column_dimensions[cp_col(N_SEG + 1)].hidden = True
    for r_, t_ in ((SEG_LO, '扣减键最小（正的）→'), (SEG_HI, '扣减键最大→'), (SEG_NEG, '接车以前的几笔→'), (SEG_DOC, '有扣减额、没对上车牌的几笔→')):
        helper(jc, r_, CL(CP0 - 1), t_)
    jc.column_dimensions[CL(CP0 - 1)].hidden = True


# ===================================================================== 应收应付登记
def build_ys(ws):
    C = YSc
    last = list_sheet(ws, YS_SPEC, C, YS_INPUT, YS_HIDDEN, YS1, f'{CO} · 应收应付登记（没进汽修系统、也没马上收付的）',
                      '发生了、还没收付的记这里：应收＝别人欠我们（例如年检费、挂靠点位还没给），应付＝我们欠别人（例如外修费、答应返给客户的点、坏账核销）。'
                      '收支类别选损益类（算利润的），金额填正数。收付钱的时候在资金流水选「收-维修收入」或「支-应付配件款」这种收款、付款类别（不要再选损益类，不然算两次）。'
                      '答应返客户的点、施救费（类别有外勤扣减的）填车牌，就从那台车的外勤绩效扣。',
                      {'date': 16, 'kind': 9, 'party': 16, 'cat': 15, 'amt': 13, 'ref': 13, 'doc': 12, 'due': 16, 'memo': 24, 'note': 16,
                       'tip': 40}, 'D4', TAB_GREEN, note_h=56, hdr_h=46,
                      fmts={'date': DATE_CN, 'due': DATE_CN, 'amt': MONEY, 'ref': TEXT})
    for r in range(R0, YS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        du, p, cat_i, kk = c('du'), c('p'), c('cat_i'), c('kk')
        content = _content(c('date'), c('kind'), c('party'), c('cat'), c('amt'), c('ref'), c('memo'))
        cat_ok = f'AND({cat_i}>0,INDEX(类别有效,MAX(1,{cat_i}))=1)'
        ctv = f'N(INDEX(类别类型码,MAX(1,{cat_i})))'
        plv = f'N(INDEX(类别利润码,MAX(1,{cat_i})))'
        okr = f'{c("ok")}=1'
        f = {'du': '=' + dval(c('date')),
             'kind_i': '=' + code_of(c('kind'), YS_KINDS),
             'p': '=' + idx_or_bad(c('party'), '单位'),
             'cat_i': '=' + idx_or_bad(c('cat'), '类别'),
             'plc': f'=IF(AND({cat_ok},{ctv}={T["损益"]}),{plv},0)',
             'dd': f'=IF(AND({cat_ok},{ctv}={T["损益"]}),MAX(0,N(INDEX(类别扣减码,{cat_i}))),0)',
             'ok': (f'=IF(AND({du}>=开账日,{mon(du)}<={N_MON},{c("kind_i")}>0,{pv(p)},{cat_ok},{ctv}={T["损益"]},'
                    f'ISNUMBER({c("amt")}),N({c("amt")})>0),1,0)'),
             'mi': f'=IF({okr},{mon(du)},0)',
             'hamt': f'=IF({okr},IF({c("kind_i")}=1,1,-1)*ROUND(N({c("amt")}),2),0)',
             'kk': f'=IF({tr(c("ref"))}="","",{skey(c("ref"))})',
             'dza': f'=IF(AND({okr},{c("dd")}>0,{kk}<>""),-{c("hamt")},0)',
             **ded_cols(c, du),
             'sk': f'=IF({okr},{du}*100000+{SK_OFF["ys"] + j},0)'}
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天还欠的填【往来单位】期初）') + [
            (f'{c("kind_i")}=0', '没选应收／应付'), (f'{c("kind_i")}<0', '应收／应付从下拉选'),
            (f'{tr(c("party"))}=""', '没填往来单位'), (f'{p}<0', '往来单位不在【往来单位】'),
            (f'NOT({pv(p)})', '【往来单位】这个单位那一行有问题'),
            (f'{tr(c("cat"))}=""', '没选收支类别'), (f'{cat_i}<0', '收支类别不在【收支类别】'),
            (f'NOT({cat_ok})', '【收支类别】这个类别那一行有问题'),
            (f'{ctv}<>{T["损益"]}', '这里要选损益类的类别（算利润的）'),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'), (f'N({c("amt")})<=0', '金额填正数'),
            (f'AND({c("kind_i")}=1,{plv}>=2,{plv}<=6)', '注意：应收一般选收入类的类别（其他业务收入、营业外收支）'),
            (f'AND({c("kind_i")}=2,{plv}=1)', '注意：应付一般选成本费用类的类别'),
            (f'AND({tr(c("due"))}<>"",NOT(ISNUMBER({c("due")})))', '注意：到期日不是日期')], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, YS_HIDDEN, {'du': DATE, 'hamt': MONEY, 'dza': MONEY, 'sk': '0', 'kk': GEN})
    finish(ws, C, YS_HIDDEN, C['tip'], YS1, last)
    print_to_last(ws, [C['date'], C['party'], C['amt']], C['err'], last, YS1)
    dv(ws, ','.join(YS_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{YS1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{YS1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{YS1}', warn=True)


# ===================================================================== 工资表
def build_gz(ws):
    C = GZc
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT + GZ_CALC, GZ_HIDDEN, GZ1, f'{CO} · 工资表（一人一月一行）',
                      '每个月每个人一行：月份填那个月任何一天。基本工资、生活补贴、社保默认跟【员工】（淡绿，可以改）；外勤绩效默认＝【维修单补充】绩效月份是这个月的、'
                      '外勤是他的那几台车加起来（产值×比例－客户返点－施救费）。应发＝基本工资＋外勤绩效＋生活补贴＋加班其他－扣款，实发＝应发－社保（个人）－个税，'
                      '人工成本＝应发＋社保（公司），按岗位记营业成本、销售费用或管理费用。发工资、交社保在资金流水记「支-工资社保」「支-应付生活补贴」（冲应付工资）。',
                      {'month': 13, 'name': 10, 'post': 10, 'base': 11, 'perf': 11, 'allow': 11, 'other': 11, 'deduct': 10, 'gross': 12,
                       'ssp': 11, 'tax': 10, 'net': 12, 'ssc': 11, 'cost': 12, 'note': 16, 'tip': 34}, 'C4', TAB_GREEN, note_h=56,
                      hdr_h=58, fmts={'month': MONTH_CN, 'other': MONEY, 'deduct': MONEY, 'tax': MONEY})
    for r in range(R0, GZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        e, du = c('e'), c('du')
        content = _content(c('month'), c('name'), c('other'), c('deduct'), c('tax'))
        mraw = f'IF({du}>0,{mon(du)},0)'
        calc_cell(ws, r, C['post'], f'=IF({e}>0,INDEX({yg_("post")},{e})&"","")', GEN)
        calc_cell(ws, r, C['base'], f'=IF({e}>0,N(INDEX(员工基本工资,{e})),"")', MONEY)
        calc_cell(ws, r, C['perf'], f'=IF({e}>0,SUMIFS(补充绩效,补充外勤序,{e},补充绩效月序,{mraw}),"")', MONEY)
        calc_cell(ws, r, C['allow'], f'=IF({e}>0,N(INDEX(员工生活补贴,{e})),"")', MONEY)
        calc_cell(ws, r, C['ssp'], f'=IF({e}>0,N(INDEX(员工社保个人,{e})),"")', MONEY)
        calc_cell(ws, r, C['ssc'], f'=IF({e}>0,N(INDEX(员工社保公司,{e})),"")', MONEY)
        nums = numok(c('base'), c('perf'), c('allow'), c('other'), c('deduct'), c('ssp'), c('tax'), c('ssc'))
        # 同一个人同一个月上面已经有一行：按查重键（不含外勤绩效：绩效跟着资金流水变，放进来改一笔资金流水整张工资表都要重查）
        kx = c('kx')
        dup = 'FALSE' if r == R0 else f'AND({kx}>0,COUNTIF(${C["kx"]}${R0}:{C["kx"]}{r - 1},{kx})>0)'
        nums_np = numok(c('base'), c('allow'), c('other'), c('deduct'), c('ssp'), c('tax'), c('ssc'))
        post_i = f'IFERROR(MATCH({esc(tr(c("post")))},岗位,0),0)'
        f = {'du': '=' + dval(c('month')),
             'e': '=' + idx_or_bad(c('name'), '员工'),
             'kx': f'=IF(AND({mraw}>=1,{mraw}<={N_MON},{ev(e)},{nums_np}),{e}*1000+{mraw},0)',
             'ok': f'=IF(AND({kx}>0,{numok(c("perf"))},NOT({dup})),1,0)',
             'mi': f'=IF({c("ok")}=1,{mraw},0)',
             'to_i': (f'=IF({e}<=0,0,IF({tr(c("post"))}=TRIM(INDEX({yg_("post")},{e})&""),N(INDEX(员工计入码,{e})),'
                      f'IF({post_i}>0,N(INDEX(岗位计入码,{post_i})),N(INDEX(员工计入码,{e})))))'),
             'gross': (f'=IF({c("ok")}=1,ROUND(N({c("base")})+N({c("perf")})+N({c("allow")})+N({c("other")})-N({c("deduct")}),2),'
                       f'IF({content},0,""))'),
             'net': f'=IF({c("ok")}=1,ROUND({c("gross")}-N({c("ssp")})-N({c("tax")}),2),IF({content},0,""))',
             'cost': f'=IF({c("ok")}=1,ROUND({c("gross")}+N({c("ssc")}),2),IF({content},0,""))'}
        f['tip'] = codechain([
            (f'AND({tr(c("month"))}<>"",{du}=0)', '月份要填日期（那个月任何一天）'),
            (f'{du}=0', '没填月份'),
            (f'{mraw}<1', '（开账以前的月份，不算：开账那天还欠的工资填【员工】期初欠薪）'),
            (f'{mraw}>{N_MON}', MON_MSG),
            (f'{tr(c("name"))}=""', '没填姓名'), (f'{e}<0', '姓名不在【员工】'), (f'NOT({ev(e)})', '【员工】这个人那一行有问题'),
            (f'NOT({nums})', '金额要填数字'),
            (dup, '这个人这个月上面已经有一行（只算上面那行）'),
            (f'AND({tr(c("post"))}<>"",{post_i}=0)', '注意：岗位不在【基础资料】⑥（按员工的工资计入算）'),
            (f'N({c("net")})<0', '注意：实发是负数')], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GZ_HIDDEN, {'du': DATE, 'gross': MONEY, 'net': MONEY, 'cost': MONEY})
    finish(ws, C, GZ_HIDDEN, C['tip'], GZ1, last)
    print_to_last(ws, [C['month'], C['name']], C['err'], last, GZ1)
    dv(ws, '=L_员工', f'{C["name"]}{R0}:{C["name"]}{GZ1}', warn=True)
    dv(ws, '=L_岗位', f'{C["post"]}{R0}:{C["post"]}{GZ1}', warn=True)


# ===================================================================== 贷款台账
def build_dk(ws):
    C = DKc
    last = list_sheet(ws, DK_SPEC, C, DK_INPUT + DK_CALC, DK_HIDDEN, DK1, f'{CO} · 贷款台账（设备贷款、经营贷：本金、利息、分期）',
                      '一笔贷款一行。资金流水：钱借进来记「收支-借款」（车牌／单号填贷款号）；每期还款记「支-还贷款」（车牌／单号填贷款号），按这里自动拆本金和利息'
                      '（第几期＝开账前已还期数＋已经记的还款笔数；利息算财务费用，本金不算费用）。放款方式：现金到账＝钱进了我们账户（要记借款）；期初已有＝开账前就有的贷款'
                      '（填开账前已还期数，剩下的本金自动算进开账那天）。没有分期的借款不用填这里，直接记「收支-借款」。',
                      {'id': 12, 'lender': 14, 'use': 14, 'principal': 13, 'rate': 8, 'n': 6, 'first': 16, 'method': 10, 'pay': 12, 'mode': 10,
                       'lent': 16, 'paid0': 9, 'note': 18, 'tip': 32}, 'B4', TAB_GREEN, note_h=56, hdr_h=46,
                      fmts={'principal': MONEY, 'rate': '0.00%', 'n': INT, 'first': DATE_CN, 'lent': DATE_CN, 'paid0': INT, 'id': TEXT})
    for r in range(R0, DK1 + 1):
        c = lambda k: f'{C[k]}{r}'
        P_, n_ = f'N({c("principal")})', f'N({c("n")})'
        rt = f'N({c("rate")})/12'
        mi_ = c('meth_i')
        calc_cell(ws, r, C['pay'], (f'=IF({tr(c("id"))}="","",IFERROR(ROUND(CHOOSE({mi_},IF({rt}=0,{P_}/{n_},PMT({rt},{n_},-{P_})),'
                                    f'{P_}/{n_}+{P_}*{rt},{P_}*{rt}),2),""))'), MONEY)
        k_ = f'N({c("paid0")})'
        dup = 'FALSE' if r == R0 else f'COUNTIF(${C["id"]}${R0}:{C["id"]}{r - 1},{esc(tr(c("id")))})>0'
        f = {'meth_i': f'=IF({tr(c("method"))}="",1,{code_of(c("method"), LOAN_METHODS)})',
             'mode_i': f'=IF({tr(c("mode"))}="",1,{code_of(c("mode"), LOAN_MODES)})',
             'p': '=' + idx_or_bad(c('lender'), '单位'),
             'ok': (f'=IF(AND({tr(c("id"))}<>"",NOT({dup}),{P_}>0,{n_}>0,{mi_}>0,{c("mode_i")}>0,'
                    f'{numok(c("principal"), c("rate"), c("n"), c("paid0"))},OR({c("p")}>=0,{tr(c("lender"))}=""),NOT({wild(c("id"))})),1,0)'),
             'pay_u': f'=IF(ISNUMBER({c("pay")}),{c("pay")},0)',
             'rem0': (f'=IF(AND({c("ok")}=1,{c("mode_i")}=2),MAX(0,ROUND({P_}-IFERROR(CHOOSE({mi_},IF({rt}=0,{P_}/{n_}*{k_},'
                      f'-CUMPRINC({rt},{n_},{P_},1,{k_},0)),{P_}/{n_}*{k_},IF({k_}>={n_},{P_},0)),0),2)),0)')}
        f['tip'] = codechain([
            (f'AND({tr(c("id"))}="",OR({tr(c("principal"))}<>"",{tr(c("lender"))}<>""))', '没填贷款号'), (f'{tr(c("id"))}=""', ''),
            (wild(c('id')), '贷款号里不能有 * ? ~'), (dup, '贷款号重复（只认上面那个）'),
            (f'NOT({numok(c("principal"), c("rate"), c("n"), c("paid0"))})', '本金、利率、期数、已还期数要填数字'),
            (f'{P_}<=0', '缺本金'), (f'{n_}<=0', '缺期数'), (f'{mi_}<0', '还款方式只选 ' + '、'.join(LOAN_METHODS)),
            (f'{c("mode_i")}<0', '放款方式只选 ' + '、'.join(LOAN_MODES)),
            (f'{c("p")}<0', '出借方不在【往来单位】'),
            (f'AND({c("mode_i")}=2,{tr(c("paid0"))}="")', '注意：期初已有的贷款要填开账前已还期数（空着当 0）'),
            (f'{tr(c("rate"))}=""', '注意：年利率没填（当 0 算，没有利息）')])
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, DK_HIDDEN, {'pay_u': MONEY, 'rem0': MONEY})
    finish(ws, C, DK_HIDDEN, C['tip'], DK1, last)
    dv(ws, '=L_单位', f'{C["lender"]}{R0}:{C["lender"]}{DK1}', warn=True)
    dv(ws, ','.join(LOAN_METHODS), f'{C["method"]}{R0}:{C["method"]}{DK1}')
    dv(ws, ','.join(LOAN_MODES), f'{C["mode"]}{R0}:{C["mode"]}{DK1}')
