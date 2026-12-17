"""Entry book, part 2: 资金流水 (mixed entry, running balance per account and for all accounts), 应收应付登记, 工资表, 贷款台账.
The trimmed sheets (资金流水, 应收应付登记, 工资表) have formulas down to PHYS[sheet]; every row's formulas are the same."""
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


# ===================================================================== 资金流水
def build_zj(ws):
    C = ZJc
    r1 = PHYS[ZJ]
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, r1, f'{CO} · 资金流水（所有账户收支混合登记，一笔一行，余额即时算）',
                      '照原来的收支明细记：日期、内容、收支类别、收入或支出（一行只填一边，支出填正数、负数都算付出去的）、收支付账户、备注。结余合计＝所有账户记到这一行的合计，'
                      '本账户余额＝这个账户记到这一行的。开账那天的余额填【基础资料】② 期初余额。收钱、付钱、管理费、往来款要填往来单位（收修车钱没填的：车牌对上结算单就记给'
                      '那张单的付款方，不然算散客）；员工栏：发工资填他，返点、施救费（支-业务费、支-背车费）填扣谁的提成。保险公司的收款已经开了票的，可以在「发票号码」'
                      '填号码（不填就按先收的先开算）。自己账户之间转钱：账户填转出的、支出填金额、对方账户填转入的（一行就够）。红字的行钱照样算在账户上，分类算「待查」。'
                      '下面的空行用完了：复制一整行空行（带公式）往下贴。',
                      {'date': 16, 'memo': 26, 'cat': 15, 'inc': 13, 'out': 13, 'tot': 14, 'acct': 12, 'note': 13, 'party': 14, 'emp': 13,
                       'ref': 17.75, 'disc': 15.125, 'peer': 15.75, 'ino': 16, 'bal': 14, 'tip': 46},
                      'D4', TAB_GREEN, note_h=100, hdr_h=58,
                      fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'disc': MONEY, 'ref': TEXT, 'ino': TEXT})
    AK, PKc, NT, ST, RK = C['ak'], C['pk'], C['net'], C['st'], C['rk']
    ins_cols = [C[k] for k in ZJ_INPUT]
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        p, e, ct, cat_i, kk, lr, du = c('p'), c('e'), c('ct'), c('cat_i'), c('kk'), c('lr'), c('du')
        content = f'{c("flag")}=1'
        cat_ok = f'AND({cat_i}>0,INDEX(类别有效,MAX(1,{cat_i}))=1)'
        praw = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),-1))'
        peer_ok = f'AND({praw}>0,INDEX(账户有效,MAX(1,{praw}))=1,{praw}<>{c("acc_i")})'
        party_need = f'OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["保险管理费"]},{ct}={T["往来款"]})'
        loan_ok = f'AND({lr}>0,INDEX(贷款有效,MAX(1,{lr}))=1)'
        pok = f'IF({ct}={T["收款"]},OR({pv(p)},AND({tr(c("party"))}="",散客序>0)),{pv(p)})'
        bad = (f'OR(NOT({cat_ok}),AND({party_need},NOT({pok})),'
               f'AND({tr(c("peer"))}<>"",OR({ct}<>{T["内部调账"]},NOT({peer_ok}))),'
               f'AND({ct}={T["还贷款"]},OR(NOT({loan_ok}),{c("net")}>0)),AND({ct}={T["借款"]},{kk}<>"",NOT({loan_ok})))')
        okr = f'{c("ok")}=1'
        ptype = f'N(INDEX(单位类型码,MAX(1,{p})))'
        f = {
            'flag': flag_f(r, ins_cols),
            'du': '=' + dday(c('date')),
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
            'e': '=' + idx_or_bad(c('emp'), '员工'),
            'kk': f'=IF({tr(c("ref"))}="","",{skey(c("ref"))})',
            'pu': (f'=IF({ct}={T["收款"]},IF({pv(p)},{p},IF(AND({tr(c("party"))}="",散客序>0),散客序,0)),'
                   f'IF(OR({party_need},AND({ct}={T["配件采购"]},{tr(c("party"))}<>"")),IF({pv(p)},{p},0),0))'),
            'lr': f'=IF(OR({ct}={T["借款"]},{ct}={T["还贷款"]}),IF({kk}="",0,IFERROR(MATCH({esc(tr(c("ref")))},贷款号,0),-1)),0)',
            'net': f'=IF({okr},ROUND(N({c("inc")})-ABS(N({c("out")})),2),0)',
            'outp': f'=IF({okr},ABS(N({c("out")})),0)',
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad},0,{ct}))',
            'peer_i': f'=IF(AND({c("eff")}={T["内部调账"]},{peer_ok}),{praw},0)',
            'dsc': f'=IF(AND({okr},OR({c("eff")}={T["收款"]},{c("eff")}={T["付款"]})),N({c("disc")}),0)',
            # 返点、施救费（类别有外勤扣减、填了员工）：从他这个月的提成扣
            'dza': f'=IF(AND({c("eff")}={T["损益"]},{c("dd")}>0,{ev(e)}),-{c("net")},0)',
            'sk': f'=IF(OR({c("eff")}={T["收款"]},{c("eff")}={T["付款"]}),{du}*100000+{SK_OFF["zj"]}+ROW()-{R0 - 1},0)',
            'st': f'=IF(AND({okr},{c("peer_i")}=0),{c("net")},0)',
            'rk': f'=IF(AND({okr},{ct}={T["还贷款"]}),{lr},0)',
            'ak': f'=IF({okr},{c("acc_i")},0)',
            'pk': f'={c("peer_i")}',
            'ik': f'=IF(AND({c("eff")}={T["收款"]},{tr(c("ino"))}<>""),"#"&{tr(c("ino"))},"")',
        }
        PR_ = f'INDEX(贷款本金,{lr})'
        rt = f'N(INDEX(贷款利率,{lr}))/12'
        n_ = f'INDEX(贷款期数,{lr})'
        kth = f'(N(INDEX(贷款已还期数,{lr}))+COUNTIF(${RK}${R0}:{RK}{r},{lr}))'
        sched = (f'CHOOSE(MAX(1,N(INDEX(贷款方式码,{lr}))),IF({rt}=0,0,IPMT({rt},{kth},{n_},-{PR_})),{PR_}*{rt}*(1-({kth}-1)/{n_}),'
                 f'{PR_}*{rt})')
        f['intr'] = f'=IF({c("eff")}={T["还贷款"]},IFERROR(MIN(-{c("net")},MAX(0,ROUND({sched},2))),0),0)'
        a_ = f'{AK}{r}'
        # 余额：这个账户到这一行为止（照她 12-17 的模板：从第一行加到这一行，不分段）
        f['bal'] = (f'=IF({a_}=0,"",ROUND(N(INDEX(账户期初,{a_}))+SUMIFS(${NT}${R0}:{NT}{r},${AK}${R0}:{AK}{r},{a_})'
                    f'-SUMIFS(${NT}${R0}:{NT}{r},${PKc}${R0}:{PKc}{r},{a_}),2))')
        f['tsum'] = f'=IF({content},ROUND(SUMIFS(账户期初,账户有效,1)+SUM(${ST}${R0}:{ST}{r}),2),0)'
        f['tot'] = f'=IF({content},{c("tsum")},"")'
        ptyped = f'{tr(c("party"))}<>""'
        etyped = f'{tr(c("emp"))}<>""'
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
            (f'AND({ct}={T["还贷款"]},{kk}="")', '还贷款要在「车牌」栏填贷款号（【贷款台账】的）'),
            (f'AND({ct}={T["还贷款"]},NOT({loan_ok}))', '贷款号不在【贷款台账】（或那一行有问题）'),
            (f'AND({ct}={T["还贷款"]},{c("net")}>0)', '还贷款要记在支出'),
            (f'AND({ct}={T["借款"]},{kk}<>"",NOT({loan_ok}))', '贷款号不在【贷款台账】（或那一行有问题）'),
            (f'NOT({numok(c("disc"))})', '优惠／折让要填数字'),
            (f'AND({etyped},{e}<0)', '员工不在【员工】'),
            (f'AND(N({c("disc")})<>0,{ct}<>{T["收款"]},{ct}<>{T["付款"]})', '注意：优惠／折让只用在收款、付款（这个不算）'),
            (f'AND({ct}={T["收款"]},NOT({ptyped}),散客序>0,{kk}="")', '注意：收款没填往来单位，记给散客'),
            (f'AND({ct}={T["配件采购"]},{ptyped},NOT({pv(p)}))', '注意：往来单位不在表里（配件采购不用往来单位，这个不算）'),
            (f'AND({c("dd")}>0,NOT({etyped}))', '注意：返点、施救费没填员工（不扣提成）'),
            (f'AND({c("dd")}>0,{etyped},NOT({ev(e)}))', '注意：【员工】这个人那一行有问题（不扣提成）'),
            (f'AND({etyped},{ct}<>{T["发工资"]},{c("dd")}=0)', '注意：这个类别不用员工（只有发工资、返点施救费才用）'),
            (f'AND({tr(c("ino"))}<>"",{ct}<>{T["收款"]})', '注意：发票号码只用在收款（这个不算）'),
            (f'AND({ptyped},{p}<=0,NOT({party_need}),{ct}<>{T["配件采购"]})', '注意：往来单位不在表里（这个类别不用往来单位，不算）'),
            (f'AND({ct}={T["保险管理费"]},{pv(p)},{ptype}<>3)', '注意：保险管理费的往来单位一般是保险公司'),
            (f'AND({okr},N({c("bal")})<-0.005,{c("acc_t")}<>2,{c("acc_t")}<>3)', '注意：这个账户的余额是负数'),
            (f'AND({ct}={T["发工资"]},NOT({etyped}))', '（发工资、交社保没填员工：只冲应付工资合计，不算到人）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'du': DATE, 'net': MONEY, 'outp': MONEY, 'dsc': MONEY, 'intr': MONEY, 'dza': MONEY, 'bal': MONEY,
                                     'st': MONEY, 'tsum': MONEY, 'tot': MONEY, 'sk': '0', 'kk': GEN, 'ik': GEN})
    finish(ws, C, ZJ_HIDDEN, C['tip'], r1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', stop=False)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{ZJ1}', stop=False)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 应收应付登记
def build_ys(ws):
    C = YSc
    r1 = PHYS[YS]
    last = list_sheet(ws, YS_SPEC, C, YS_INPUT, YS_HIDDEN, r1, f'{CO} · 应收应付登记（配件月结、外修费、答应返的点…没马上收付的）',
                      '发生了、还没收付的记这里：应付＝我们欠别人（供应商月结的配件选「配件月结（登记应付）」，外修费、答应返给客户的点选损益类），应收＝别人欠我们'
                      '（年检费、挂靠点位还没给…）。金额填正数。收付钱的时候在资金流水选「支-应付配件款」「收-维修收入」这种收款、付款类别（不要再选损益类、配件采购，'
                      '不然算两次）。汽修系统的金额跟实际收的差几块：少收的记应付、多收的记应收，类别选「维修收入差额」。返点、施救费（有外勤扣减的类别）填员工就扣他的提成。',
                      {'date': 16, 'kind': 9, 'party': 16, 'cat': 17, 'amt': 13, 'ref': 13, 'emp': 13, 'doc': 12, 'due': 16, 'memo': 24,
                       'note': 16, 'tip': 40}, 'D4', TAB_GREEN, note_h=66, hdr_h=46,
                      fmts={'date': DATE_CN, 'due': DATE_CN, 'amt': MONEY, 'ref': TEXT})
    ins_cols = [C[k] for k in YS_INPUT]
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        du, p, cat_i, kk, e = c('du'), c('p'), c('cat_i'), c('kk'), c('e')
        content = f'{c("flag")}=1'
        cat_ok = f'AND({cat_i}>0,INDEX(类别有效,MAX(1,{cat_i}))=1)'
        ctv = c('ctv')
        plv = f'N(INDEX(类别利润码,MAX(1,{cat_i})))'
        okr = f'{c("ok")}=1'
        f = {'flag': flag_f(r, ins_cols),
             'du': '=' + dday(c('date')),
             'kind_i': '=' + code_of(c('kind'), YS_KINDS),
             'p': '=' + idx_or_bad(c('party'), '单位'),
             'e': '=' + idx_or_bad(c('emp'), '员工'),
             'cat_i': '=' + idx_or_bad(c('cat'), '类别'),
             'ctv': f'=IF({cat_ok},N(INDEX(类别类型码,{cat_i})),0)',
             'plc': f'=IF({ctv}={T["损益"]},{plv},0)',
             'dd': f'=IF({ctv}={T["损益"]},MAX(0,N(INDEX(类别扣减码,{cat_i}))),0)',
             'ok': (f'=IF(AND({du}>=开账日,{mon(du)}<={N_MON},{c("kind_i")}>0,{pv(p)},OR({ctv}={T["损益"]},{ctv}={T["配件采购"]}),'
                    f'ISNUMBER({c("amt")}),N({c("amt")})>0),1,0)'),
             'mi': f'=IF({okr},{mon(du)},0)',
             'hamt': f'=IF({okr},IF({c("kind_i")}=1,1,-1)*ROUND(N({c("amt")}),2),0)',
             'pj': f'=IF(AND({okr},{ctv}={T["配件采购"]}),-{c("hamt")},0)',
             'kk': f'=IF({tr(c("ref"))}="","",{skey(c("ref"))})',
             'dza': f'=IF(AND({okr},{c("dd")}>0,{ev(e)}),-{c("hamt")},0)',
             'sk': f'=IF({okr},{du}*100000+{SK_OFF["ys"]}+ROW()-{R0 - 1},0)'}
        etyped = f'{tr(c("emp"))}<>""'
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天还欠的填【往来单位】期初）') + [
            (f'{c("kind_i")}=0', '没选应收／应付'), (f'{c("kind_i")}<0', '应收／应付从下拉选'),
            (f'{tr(c("party"))}=""', '没填往来单位'), (f'{p}<0', '往来单位不在【往来单位】'),
            (f'NOT({pv(p)})', '【往来单位】这个单位那一行有问题'),
            (f'{tr(c("cat"))}=""', '没选收支类别'), (f'{cat_i}<0', '收支类别不在【收支类别】'),
            (f'NOT({cat_ok})', '【收支类别】这个类别那一行有问题'),
            (f'AND({ctv}<>{T["损益"]},{ctv}<>{T["配件采购"]})', '这里要选损益类（算利润的）或配件采购类（赊的配件）的类别'),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'), (f'N({c("amt")})<=0', '金额填正数'),
            (f'AND({etyped},{e}<0)', '员工不在【员工】'),
            (f'AND({c("kind_i")}=1,{ctv}={T["配件采购"]})', '注意：配件采购登记应收＝供应商退货（冲应付、减配件）'),
            (f'AND({c("kind_i")}=1,{plv}>=2,{plv}<=5)', '注意：应收一般选收入类的类别（其他业务收入、营业外收支）'),
            (f'AND({c("kind_i")}=2,{plv}=1,{tr(c("cat"))}<>"维修收入差额")', '注意：应付一般选成本费用类的类别'),
            (f'AND({c("dd")}>0,NOT({etyped}))', '注意：返点、施救费没填员工（不扣提成）'),
            (f'AND({etyped},{c("dd")}=0)', '注意：这个类别不用员工（只有返点、施救费才用）'),
            (f'AND({tr(c("due"))}<>"",NOT(ISNUMBER({c("due")})))', '注意：到期日不是日期')], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, YS_HIDDEN, {'du': DATE, 'hamt': MONEY, 'pj': MONEY, 'dza': MONEY, 'sk': '0', 'kk': GEN})
    finish(ws, C, YS_HIDDEN, C['tip'], r1, last)
    print_to_last(ws, [C['date'], C['party'], C['amt']], C['err'], last, YS1)
    dv(ws, ','.join(YS_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{YS1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{YS1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{YS1}', warn=True)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{YS1}', stop=False)


# ===================================================================== 工资表
def build_gz(ws):
    C = GZc
    r1 = PHYS[GZ]
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT + GZ_CALC, GZ_HIDDEN, r1, f'{CO} · 工资表（一人一月一行）',
                      '每个月每个人一行：月份填那个月任何一天。基本工资、生活补贴、社保默认跟【员工】（淡绿，可以改）；提成默认＝【汽修_结算单导入】绩效月份是这个月、'
                      '接车人是他的单的应提（计提成产值×比例，两个人分的各一半）－资金流水、应收应付登记这个月扣他的客户返点、施救费。'
                      '应发＝基本工资＋提成＋生活补贴＋加班其他－扣款，实发＝应发－社保（个人）－个税，人工成本＝应发＋社保（公司），按岗位记营业成本或管理费用。'
                      '发工资、交社保在资金流水记「支-工资社保」「支-应付生活补贴」（冲应付工资），员工栏填他。',
                      {'month': 13, 'name': 10, 'post': 10, 'base': 11, 'perf': 11, 'allow': 11, 'other': 11, 'deduct': 10, 'gross': 12,
                       'ssp': 11, 'tax': 10, 'net': 12, 'ssc': 11, 'cost': 12, 'note': 16, 'tip': 34}, 'C4', TAB_GREEN, note_h=56,
                      hdr_h=58, fmts={'month': MONTH_CN, 'other': MONEY, 'deduct': MONEY, 'tax': MONEY})
    ins_cols = [C[k] for k in GZ_INPUT]
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        e, du = c('e'), c('du')
        content = f'{c("flag")}=1'
        mraw = f'IF({du}>0,{mon(du)},0)'
        calc_cell(ws, r, C['post'], f'=IF({e}>0,INDEX({yg_("post")},{e})&"","")', GEN)
        calc_cell(ws, r, C['base'], f'=IF({e}>0,N(INDEX(员工基本工资,{e})),"")', MONEY)
        perf = (f'SUMIFS(结算提成1,结算员工1,{e},结算绩效月序,{mraw})+SUMIFS(结算提成2,结算员工2,{e},结算绩效月序,{mraw})'
                f'-SUMIFS(资金扣减额,资金员工序,{e},资金月序,{mraw})-SUMIFS(登记扣减额,登记员工序,{e},登记月序,{mraw})')
        calc_cell(ws, r, C['perf'], f'=IF({e}>0,ROUND({perf},2),"")', MONEY)
        calc_cell(ws, r, C['allow'], f'=IF({e}>0,N(INDEX(员工生活补贴,{e})),"")', MONEY)
        calc_cell(ws, r, C['ssp'], f'=IF({e}>0,N(INDEX(员工社保个人,{e})),"")', MONEY)
        calc_cell(ws, r, C['ssc'], f'=IF({e}>0,N(INDEX(员工社保公司,{e})),"")', MONEY)
        nums = numok(c('base'), c('perf'), c('allow'), c('other'), c('deduct'), c('ssp'), c('tax'), c('ssc'))
        # 同一个人同一个月上面已经有一行：按查重键（不含提成：提成跟着结算单、资金流水变，放进来一改就整张工资表都要重查）；
        # 从第一行数到这一行（每一行的公式都一样，复制一行往下贴也对）
        kx = c('kx')
        dup = f'AND({kx}>0,COUNTIF(${C["kx"]}${R0}:{C["kx"]}{r},{kx})>1)'
        nums_np = numok(c('base'), c('allow'), c('other'), c('deduct'), c('ssp'), c('tax'), c('ssc'))
        post_i = f'IFERROR(MATCH({esc(tr(c("post")))},岗位,0),0)'
        f = {'flag': flag_f(r, ins_cols),
             'du': '=' + dday(c('month')),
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
    finish(ws, C, GZ_HIDDEN, C['tip'], r1, last)
    print_to_last(ws, [C['month'], C['name']], C['err'], last, GZ1)
    dv(ws, '=L_员工', f'{C["name"]}{R0}:{C["name"]}{GZ1}', warn=True)
    dv(ws, '=L_岗位', f'{C["post"]}{R0}:{C["post"]}{GZ1}', warn=True)


# ===================================================================== 贷款台账
def build_dk(ws):
    C = DKc
    last = list_sheet(ws, DK_SPEC, C, DK_INPUT + DK_CALC, DK_HIDDEN, DK1, f'{CO} · 贷款台账（设备贷款、经营贷：本金、利息、分期）',
                      '一笔贷款一行。资金流水：钱借进来记「收支-借款」（车牌栏填贷款号）；每期还款记「支-还贷款」（车牌栏填贷款号），按这里自动拆本金和利息'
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
