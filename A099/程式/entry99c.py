"""A099 entry book, part 3: 资金台帐 (所有手记的账户混合登记，余额即时算), 考勤, 工资表."""
from ebase99 import *
from entry99 import code_of

ZJ_NOTE = ('每一笔钱记一行：日期、账户（空着＝【基础资料】③第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
           '收支类别（淡绿）按填的东西自动带，可以从下拉改：填了对方账户＝内部转账（存现、取现、账户之间转钱：转出的账户记一行，对方账户选转进去的）；'
           '填了店铺＝平台往来（平台提现到账、充值到平台）；工厂、外购供应商＝付货款；员工＝发工资或预支工资；什么都没填的收入＝销售收款（线下客户的钱，'
           '可以一天一笔；每一单收了多少在【销售开单】定金、尾款填）。付货款要填往来单位，预支借支要填员工，往来款、押金保证金要填对象。'
           '红字的行要改：日期、账户、金额不对的不算；分类不对的钱照样算在账户上，分类先算「待查」。不要在中间插行，在下面空行接着填。')


def sheet_zj(ws):
    c = ZJc
    last = list_sheet(ws, ZJ_SPEC, c, ZJ_HIDDEN, ZJ1, '资金台帐（所有账户收支混合登记，一笔一行，余额即时算）', ZJ_NOTE,
                      {'date': 11, 'acct': 11, 'memo': 30, 'inc': 12, 'out': 12, 'bal': 13, 'cat': 15, 'party': 12, 'store': 9, 'peer': 11,
                       'note': 14, 'ctype': 9, 'tip': 40, **{k: 7 for k in ZJ_HIDDEN}}, 'D4', TAB_ORANGE, note_h=96)
    B = lambda k, r: f'{c[k]}{r}'
    L_, M_, F_, P_ = c['key'], c['pkey'], c['bal'], c['pbal']

    def prev_bal(key, prow, r):
        opening = f'N(INDEX(账户期初,{key}))'
        if r == R0:
            return opening
        i = f'{prow}-{R0 - 1}'
        return (f'IF({prow}=0,{opening},IF(INDEX(${L_}${R0}:{L_}{r - 1},{i})={key},INDEX(${F_}${R0}:{F_}{r - 1},{i}),'
                f'INDEX(${P_}${R0}:{P_}{r - 1},{i})))')

    for r in range(R0, ZJ1 + 1):
        for k in ZJ_INPUT:
            inp(ws, r, c[k], None, {'date': DATE, 'inc': MONEY0, 'out': MONEY0}.get(k))
        b = lambda k: B(k, r)
        d, a, inc, out = b('date'), tr(b('acct')), b('inc'), b('out')
        party, peer, store = tr(b('party')), tr(b('peer')), tr(b('store'))
        du, ai, ok = b('du'), b('acc_i'), b('ok')
        filled = f'COUNTA({c["date"]}{r}:{c["out"]}{r},{c["party"]}{r}:{c["note"]}{r})>0'      # not 收支类别 (a green default formula)
        helper(ws, r, c['du'], f'=N({datev(d)})', INT)
        helper(ws, r, c['mi'], f'={mi_of(du)}', INT)
        apos = f'MATCH({esc(a)},账户,0)'
        helper(ws, r, c['acc_i'], f'=IF({a}="",IF(INDEX(账户有效,1)=1,1,0),IF(IFERROR(INDEX(账户有效,{apos}),0)=1,{apos},-1))', INT)
        ppos = f'MATCH({esc(peer)},账户,0)'
        helper(ws, r, c['praw'], f'=IF({peer}="",0,IF(IFERROR(INDEX(账户有效,{ppos}),0)=1,IF({ppos}={ai},-2,{ppos}),-1))', INT)
        praw = b('praw')
        helper(ws, r, c['p_i'], f'={party_pos(party)}', INT)
        helper(ws, r, c['s_i'], f'={lookup_pos("店铺", "店铺有效", store)}', INT)
        ptype = f'IF(AND({b("p_i")}>0,{b("p_i")}<{PARTY_EMP_OFF}),INDEX(单位类型码,{b("p_i")}),0)'
        emp = f'{b("p_i")}>{PARTY_EMP_OFF}'
        wage = f'AND(ISNUMBER(SEARCH("工资",{c["memo"]}{r}&"")),NOT(ISNUMBER(SEARCH("预支",{c["memo"]}{r}&""))))'
        guess = (f'IF({peer}<>"","内部转账",IF({store}<>"",IF(N({inc})>0,"平台提现到账","充值到平台"),'
                 f'IF({emp},IF({wage},"发工资","预支工资"),IF({party}<>"",CHOOSE(MAX(1,{ptype})+1,"往来款","付工厂货款","付外购货款","运费","房租",'
                 f'"往来款","往来款"),IF(N({inc})>0,"销售收款","")))))')
        calc_cell(ws, r, c['cat'], f'=IF(NOT({filled}),"",{guess})', GEN)
        cat = tr(b('cat'))
        helper(ws, r, c['cat_i'], f'={lookup_pos("类别", "类别有效", cat)}', INT)
        ct, cti = b('ct'), b('cat_i')
        helper(ws, r, c['ct'], f'=IF({cti}>0,INDEX(类别类型码,{cti}),0)', INT)
        helper(ws, r, c['it'], f'=IF({cti}>0,INDEX(类别项目码,{cti}),0)', INT)
        reds = [(f'{tr(d)}=""', '没填日期'), (f'{du}=0', DATE_BAD), (f'{du}<开账日', '日期在开账以前（不算；开账那天的余额填在【基础资料】③期初余额）'),
                (f'{b("mi")}>{N_MON}', MON_MSG),
                (f'{ai}=-1', '账户不在【基础资料】③（或那一行有红字）'), (f'{ai}=0', '【基础资料】③还没有账户'),
                (f'AND({tr(inc)}<>"",{tr(out)}<>"")', '收入、支出只填一边（两笔分两行）'),
                (f'AND({tr(inc)}="",{tr(out)}="")', '收入、支出都没填'),
                (f'NOT({numok(inc, out)})', '金额要填数字')]
        helper(ws, r, c['err'], f'=IF(NOT({filled}),0,{codenum(reds)})', INT)
        helper(ws, r, c['ok'], f'=IF(AND({filled},{b("err")}=0),1,0)', INT)
        pi = b('p_i')
        eff = (f'IF({ok}<>1,0,IF({ct}=0,0,IF({ct}={CT["内部转账"]},IF({praw}>0,{CT["内部转账"]},0),IF({praw}<>0,0,'
               f'IF({ct}={CT["付货款"]},IF(AND({pi}>0,{pi}<{PARTY_EMP_OFF}),{ct},0),IF({ct}={CT["预支借支"]},IF({pi}>{PARTY_EMP_OFF},{ct},0),'
               f'IF(OR({ct}={CT["往来款"]},{ct}={CT["押金保证金"]}),IF({pi}>0,{ct},0),IF({b("s_i")}=-1,0,{ct}))))))))')
        helper(ws, r, c['eff'], f'={eff}', INT)
        helper(ws, r, c['peer_i'], f'=IF({b("eff")}={CT["内部转账"]},{praw},0)', INT)
        helper(ws, r, c['net'], f'=IF({ok}=1,N({inc})-N({out}),0)', MONEY0)
        helper(ws, r, L_, f'=IF({ok}=1,{ai},"")')
        helper(ws, r, M_, f'=IF(AND({ok}=1,{b("peer_i")}>0),{b("peer_i")},"")')
        helper(ws, r, c['prow'], f'=IF({b("key")}="",0,{prev_row(L_, b("key"), r, R0, ZJ_WIN, two=M_)})', INT)
        helper(ws, r, c['pprow'], f'=IF({b("pkey")}="",0,{prev_row(L_, b("pkey"), r, R0, ZJ_WIN, two=M_)})', INT)
        auto(ws, r, F_, f'=IF({b("key")}="","",{prev_bal(b("key"), b("prow"), r)}+N({inc})-N({out}))', MONEY0)
        helper(ws, r, P_, f'=IF({b("pkey")}="","",{prev_bal(b("pkey"), b("pprow"), r)}-N({inc})+N({out}))', MONEY0)
        e = b('eff')
        helper(ws, r, c['kq'], f'=IF({e}={CT["预支借支"]},({pi}-{PARTY_EMP_OFF})*1000+{b("mi")},0)', INT)
        pl = f'OR({e}={CT["现付成本"]},{e}={CT["费用"]},{e}={CT["其他收入"]},{e}={CT["税费"]})'
        helper(ws, r, c['kit'], f'=IF({pl},{b("it")}*1000+{b("mi")},0)', INT)
        auto(ws, r, c['ctype'], f'=IF({ct}>0,INDEX(类型名,{ct})&"","")', GEN)
        notes = [(f'{cat}=""', '没选收支类别（钱照样算在账户上，分类先算「待查」）'),
                 (f'{cti}=-1', '收支类别不在【基础资料】④（或那一行有红字；先算待查）'),
                 (f'{praw}=-1', '对方账户不在【基础资料】③（先算待查）'), (f'{praw}=-2', '对方账户跟账户一样（先算待查）'),
                 (f'AND({praw}>0,{ct}<>{CT["内部转账"]})', '填了对方账户，收支类别要选「内部转账」（先算待查）'),
                 (f'AND({ct}={CT["内部转账"]},{praw}=0)', '内部转账要填对方账户（先算待查）'),
                 (f'{pi}=-1', '往来单位／员工不在【往来单位】【员工】里（先算待查）'),
                 (f'AND({ct}={CT["付货款"]},NOT(AND({pi}>0,{pi}<{PARTY_EMP_OFF})))', '付货款要填往来单位（工厂、供应商；先算待查）'),
                 (f'AND({ct}={CT["预支借支"]},NOT({pi}>{PARTY_EMP_OFF}))', '预支借支要填员工（先算待查）'),
                 (f'AND(OR({ct}={CT["往来款"]},{ct}={CT["押金保证金"]}),{pi}<=0)', '往来款、押金保证金要填往来单位或员工（先算待查）'),
                 (f'{b("s_i")}=-1', '店铺不在【基础资料】②（先算待查）'),
                 (f'AND({ct}={CT["平台往来"]},{store}="")', '注意：平台往来没填店铺（照样算，报表的在途分不到店）'),
                 (f'AND(N({F_}{r})<-0.005,IFERROR(INDEX(账户类型码,MAX(1,{ai})),0)<>6)', '注意：这个账户的余额变成负数')]
        auto(ws, r, c['tip'], tip_of(filled, b('err'), notes), GEN)
    dv(ws, '=L_账户', f'{c["acct"]}{R0}:{c["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{c["cat"]}{R0}:{c["cat"]}{ZJ1}')
    dv(ws, '=L_单位', f'{c["party"]}{R0}:{c["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_店铺', f'{c["store"]}{R0}:{c["store"]}{ZJ1}')
    dv(ws, '=L_账户', f'{c["peer"]}{R0}:{c["peer"]}{ZJ1}')
    finish(ws, c, ZJ_HIDDEN, c['tip'], ZJ1, last)
    print_to_last(ws, [c['date'], c['inc'], c['out']], 'ZZ', c['tip'], ZJ1)


# ===================================================================== 考勤
def sheet_kq(ws):
    c = KQc
    last = list_sheet(ws, KQ_SPEC, c, KQ_HIDDEN, KQ1, '考勤（一人一月一行：✔ 出勤、▲ 缺勤半天、● 缺勤一天）',
                      '月份填那个月 1 号，姓名从【员工】选，每天打 ✔（√ 也认得）、▲、●（不用每天都打，月底一次填也可以）。出勤天数＝整天＋半天×0.5，'
                      '【工资表】的出勤天数按这里带。说明：迟到≤30分钟／缺上班卡扣 20 元，迟到>30分钟扣 40 元（工资表「迟到缺卡扣款」手填）。',
                      {'mon': 11, 'name': 9, **{f'd{d}': 3.2 for d in KQ_DAYS}, 'full': 6, 'half': 6, 'off': 6, 'att': 7, 'abs': 7,
                       'tip': 30, **{k: 7 for k in KQ_HIDDEN}}, 'C4', TAB_GREEN, note_h=52)
    d1, d31 = c['d1'], c['d31']
    for r in range(R0, KQ1 + 1):
        g = lambda k: f'{c[k]}{r}'
        for k in KQ_INPUT:
            inp(ws, r, c[k], None, MON_CN if k == 'mon' else None)
            if k.startswith('d'):
                ws[f'{c[k]}{r}'].alignment = A_HEAD
        days = f'{d1}{r}:{d31}{r}'
        filled = f'COUNTA({c["mon"]}{r}:{d31}{r})>0'
        helper(ws, r, c['mu'], f'=IF(N({datev(g("mon"))})=0,0,DATE(YEAR({datev(g("mon"))}),MONTH({datev(g("mon"))}),1))', INT)
        helper(ws, r, c['mi'], f'={mi_of(g("mu"))}', INT)
        helper(ws, r, c['e_i'], f'={lookup_pos("员工", "员工有效", tr(g("name")))}', INT)
        helper(ws, r, c['ndays'], f'=IF({g("mu")}=0,0,DAY(EOMONTH({g("mu")},0)))', INT)
        auto(ws, r, c['full'], f'=IF(NOT({filled}),"",COUNTIF({days},"✔")+COUNTIF({days},"√"))', GEN)
        auto(ws, r, c['half'], f'=IF(NOT({filled}),"",COUNTIF({days},"▲"))', GEN)
        auto(ws, r, c['off'], f'=IF(NOT({filled}),"",COUNTIF({days},"●"))', GEN)
        auto(ws, r, c['att'], f'=IF(NOT({filled}),"",N({g("full")})+N({g("half")})*0.5)', GEN)
        auto(ws, r, c['abs'], f'=IF(NOT({filled}),"",N({g("half")})*0.5+N({g("off")}))', GEN)
        key_above = f'COUNTIF(${c["key"]}${R0}:{c["key"]}{r - 1},{g("e_i")}*1000+{g("mi")})>0' if r > R0 else 'FALSE'
        reds = [(f'{g("mu")}=0', '月份不对（填那个月 1 号）'), (f'{g("mu")}<开账日', '月份在开账以前（不算）'), (f'{g("mi")}>{N_MON}', MON_MSG),
                (f'{tr(g("name"))}=""', '没填姓名'), (f'{g("e_i")}=-1', '姓名不在【员工】（或那一行有红字）'),
                (key_above, '同一个人同一个月只算上面那一行')]
        helper(ws, r, c['ok'], f'=IF(AND({filled},{codenum(reds)}=0),1,0)', INT)
        helper(ws, r, c['key'], f'=IF({g("ok")}=1,{g("e_i")}*1000+{g("mi")},0)', INT)
        notes = [(f'COUNTA({days})>N({g("full")})+N({g("half")})+N({g("off")})', '注意：有不认得的符号（只认 ✔ √ ▲ ●）'),
                 (f'COUNTA({days})>{g("ndays")}', '注意：打勾的天数比这个月的天数多')]
        auto(ws, r, c['tip'], f'=IF(NOT({filled}),"",INDEX(提示,1+IF({codenum(reds)}>0,{codenum(reds)},{codenum(notes)}))&"")', GEN)
    dv(ws, '=L_员工', f'{c["name"]}{R0}:{c["name"]}{KQ1}')
    dv(ws, '✔,▲,●', f'{d1}{R0}:{d31}{KQ1}')
    finish(ws, c, KQ_HIDDEN, c['tip'], KQ1, last)


# ===================================================================== 工资表
def tier_comm(x):
    """分段累进：第 k 档 = MAX(0, MIN(x, 上限k) - 上限k-1) × 比例k（上限空着＝以上都算）"""
    terms = []
    for k in range(1, N_TIER + 1):
        up = f'INDEX(阶梯上限,{k})'
        rt = f'INDEX(阶梯比例,{k})'
        hi = f'IF(ISNUMBER({up}),{up},1E+15)'
        lo = '0' if k == 1 else f'IF(ISNUMBER(INDEX(阶梯上限,{k - 1})),INDEX(阶梯上限,{k - 1}),1E+15)'
        terms.append(f'IF(ISNUMBER({rt}),MAX(0,MIN({x},{hi})-{lo})*{rt},0)')
    return '(' + '+'.join(terms) + ')'


def sheet_gz(ws):
    c = GZc
    last = list_sheet(ws, GZ_SPEC, c, GZ_HIDDEN, GZ1, '工资表（一人一月一行）',
                      '工资月份填那个月 1 号，姓名从【员工】选；淡绿格自动带（可以直接改）：基本工资、月休天数按员工表，出勤天数按【考勤】，请假天数＝'
                      '当月天数－出勤－月休，未休天数＝月休－（当月天数－出勤）；业绩按【销售开单】这个人这个月开的单（零售、经销商、回购按销售员，主播按主播；'
                      '撤单不算）；提成按员工表的提成率（零售按阶梯的按【基础资料】⑥）；加班工资＝基本工资÷当月天数×未休天数，请假扣款＝基本工资÷当月天数'
                      '×请假天数，全勤奖＝没有请假才有；预支扣回＝资金台帐这个月记的预支借支。应发合计（扣掉迟到、请假、其他扣款）算这个月的工资费用，'
                      '实发＝应发－预支扣回，发工资的时候在资金台帐记「发工资」。',
                      {'mon': 12, 'name': 9, 'dept': 8, 'base': 10, 'ndays': 8, 'rest': 8, 'att': 8, 'leave': 8, 'unrest': 8, 'p_rt': 11,
                       'p_dl': 10, 'p_rb': 10, 'p_an': 11, 'p_ref': 10, 'comm': 10, 'ot': 9, 'fullb': 8, 'allow': 8, 'late': 8, 'lv': 9,
                       'gross': 11, 'adv': 10, 'oth': 9, 'net': 11, 'note': 12, 'tip': 30, **{k: 7 for k in GZ_HIDDEN}},
                      'C4', TAB_GREEN, note_h=96)
    money = ('base', 'p_rt', 'p_dl', 'p_rb', 'p_an', 'p_ref', 'comm', 'ot', 'fullb', 'allow', 'late', 'lv', 'gross', 'adv', 'oth', 'net')
    for r in range(R0, GZ1 + 1):
        g = lambda k: f'{c[k]}{r}'
        for k in GZ_INPUT:
            inp(ws, r, c[k], None, MON_CN if k == 'mon' else (MONEY0 if k in money else None))
        filled = f'COUNTA({c["mon"]}{r}:{c["name"]}{r},{c["p_ref"]}{r},{c["allow"]}{r}:{c["late"]}{r},{c["oth"]}{r},{c["note"]}{r})>0'
        mu, e = g('mu'), g('e_i')
        helper(ws, r, c['mu'], f'=IF(N({datev(g("mon"))})=0,0,DATE(YEAR({datev(g("mon"))}),MONTH({datev(g("mon"))}),1))', INT)
        helper(ws, r, c['mi'], f'={mi_of(mu)}', INT)
        helper(ws, r, c['e_i'], f'={lookup_pos("员工", "员工有效", tr(g("name")))}', INT)
        helper(ws, r, c['key'], f'=IF(AND({e}>0,{g("mi")}>0),{e}*1000+{g("mi")},0)', INT)
        helper(ws, r, c['dup'], (f'=IF({g("key")}=0,0,IF(COUNTIF(${c["key"]}${R0}:{c["key"]}{r - 1},{g("key")})>0,1,0))' if r > R0 else '=0'), INT)
        ev = lambda col: f'INDEX({yg_(col)},MAX(1,{e}))'
        on = f'AND({filled},{e}>0)'
        auto(ws, r, c['dept'], f'=IF({e}>0,{ev("dept")}&"","")', GEN)
        calc_cell(ws, r, c['base'], f'=IF({on},N({ev("base")}),"")', MONEY0)
        auto(ws, r, c['ndays'], f'=IF({mu}=0,"",DAY(EOMONTH({mu},0)))', GEN)
        calc_cell(ws, r, c['rest'], f'=IF({on},{ev("rest_u")},"")', GEN)
        helper(ws, r, c['ka'], f'=IF({g("key")}=0,0,IFERROR(MATCH({g("key")},{kq_("key")},0),0))', INT)
        calc_cell(ws, r, c['att'], f'=IF(AND({on},{g("ka")}>0),INDEX({kq_("att")},{g("ka")}),"")', GEN)
        att, nd, rest = g('att'), g('ndays'), g('rest')
        calc_cell(ws, r, c['leave'], f'=IF(AND({on},ISNUMBER({att})),MAX(0,N({nd})-{att}-N({rest})),"")', GEN)
        calc_cell(ws, r, c['unrest'], f'=IF(AND({on},ISNUMBER({att})),MAX(0,N({rest})-(N({nd})-{att})),"")', GEN)
        k1 = f'{e}*100000+{g("mi")}*10'
        for k, kd in (('p_rt', 1), ('p_dl', 2), ('p_rb', 3)):
            calc_cell(ws, r, c[k], f'=IF({on},SUMIFS({kd_("amt")},{kd_("kp1")},{k1}+{kd}),"")', MONEY0)
        calc_cell(ws, r, c['p_an'], f'=IF({on},SUMIFS({kd_("amt")},{kd_("kp2")},{k1}),"")', MONEY0)
        rt = lambda col: f'N({rate_of(ev(col))})'
        rbase = f'(N({g("p_rt")})-N({g("p_ref")}))'
        retail = f'IF({ev("tier_u")}=1,{tier_comm(rbase)},{rt("r_rt")}*{rbase})'
        calc_cell(ws, r, c['comm'], (f'=IF({on},ROUND({retail}+{rt("r_dl")}*N({g("p_dl")})+{rt("r_rb")}*N({g("p_rb")})'
                                     f'+{rt("r_an")}*N({g("p_an")}),2),"")'), MONEY0)
        base = f'N({g("base")})'
        calc_cell(ws, r, c['ot'], f'=IF(AND({on},ISNUMBER({g("unrest")}),N({nd})>0),ROUND({base}/N({nd})*{g("unrest")},2),"")', MONEY0)
        calc_cell(ws, r, c['fullb'], f'=IF(AND({on},ISNUMBER({g("leave")})),IF({g("leave")}=0,{ev("full_u")},0),"")', MONEY0)
        calc_cell(ws, r, c['lv'], f'=IF(AND({on},ISNUMBER({g("leave")}),N({nd})>0),ROUND({base}/N({nd})*{g("leave")},2),"")', MONEY0)
        auto(ws, r, c['gross'], (f'=IF({on},{base}+N({g("comm")})+N({g("ot")})+N({g("fullb")})+N({g("allow")})-N({g("late")})-N({g("lv")})'
                                 f'-N({g("oth")}),"")'), MONEY0)
        calc_cell(ws, r, c['adv'], f'=IF({on},-SUMIFS({zj_("net")},{zj_("kq")},{e}*1000+{g("mi")}),"")', MONEY0)
        auto(ws, r, c['net'], f'=IF({on},N({g("gross")})-N({g("adv")}),"")', MONEY0)
        reds = [(f'{mu}=0', '工资月份不对（填那个月 1 号）'), (f'{mu}<开账日', '月份在开账以前（不算）'), (f'{g("mi")}>{N_MON}', MON_MSG),
                (f'{tr(g("name"))}=""', '没填姓名'), (f'{e}=-1', '姓名不在【员工】（或那一行有红字）'),
                (f'{g("dup")}=1', '同一个人同一个月只算上面那一行'),
                (f'NOT({numok(g("base"), g("att"), g("rest"), g("p_rt"), g("p_dl"), g("p_rb"), g("p_an"), g("p_ref"), g("comm"), g("ot"), g("fullb"), g("allow"), g("late"), g("lv"), g("adv"), g("oth"))})',
                 '金额、天数要填数字')]
        err = codenum(reds)
        helper(ws, r, c['ok'], f'=IF(AND({filled},{err}=0),1,0)', INT)
        helper(ws, r, c['to_i'], f'=IF({e}>0,{ev("to_i")},1)', INT)
        helper(ws, r, c['kmi'], f'=IF({g("ok")}=1,{g("to_i")}*1000+{g("mi")},0)', INT)
        notes = [(f'AND({g("ka")}=0,NOT(ISNUMBER({att})))', '注意：【考勤】没有这个人这个月（出勤天数可以直接填）'),
                 (f'AND(ISNUMBER({ev("outd")}),{ev("outd")}<{mu})', '注意：员工表写已经离职')]
        auto(ws, r, c['tip'], f'=IF(NOT({filled}),"",INDEX(提示,1+IF({err}>0,{err},{codenum(notes)}))&"")', GEN)
    dv(ws, '=L_员工', f'{c["name"]}{R0}:{c["name"]}{GZ1}')
    finish(ws, c, GZ_HIDDEN, c['tip'], GZ1, last)
    print_to_last(ws, [c['mon'], c['name']], 'ZZ', c['tip'], GZ1)
