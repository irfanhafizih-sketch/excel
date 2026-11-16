"""A110 entry book, part 3: 工资表, 资金流水 (all accounts mixed, one money movement a row), 费用登记 (incurred, not paid yet;
can be spread over months), 期初余额."""
from ebase110 import *


# ===================================================================== 工资表
def build_gz(ws):
    C = GZc
    fm = {'month': 'yyyy"年"m"月"', 'piece': MONEY, 'bonus': MONEY, 'ded': MONEY}
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT + GZ_CALC, GZ_HIDDEN, GZ1, f'{CO} · 工资表（一人一月一行；月底计提，资金流水「发工资」付）',
                      '一个人一个月一行：工资月份填那个月哪天都可以。归属、基本工资、补贴、社保（淡绿）从【员工】带出来，这个月不一样直接改；个税（淡绿）按每月 5000 起征估算'
                      '（不含专项附加扣除），按实际扣的改。人工成本＝应发＋公司社保，按归属记：种猪群、商品猪（共同）、制造费用是猪的成本（性质「人工」），管理费用、销售费用进利润表。'
                      '实发记应付职工薪酬（资金流水「发工资」冲），个人社保、个税、公司社保记代扣代缴（资金流水「缴社保、个税」冲）。',
                      {'month': 12, 'emp': 10, 'use': 13, 'base': 11, 'allow': 10, 'piece': 10, 'bonus': 10, 'ded': 10, 'gross': 11,
                       'soc_p': 10, 'tax': 10, 'net': 11, 'soc_c': 10, 'note': 14, 'tip': 36}, 'C4', TAB_BLUE, note_h=72, hdr_h=58, fmts=fm)
    for r in range(R0, GZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        content = f'OR({tr(c("month"))}<>"",{tr(c("emp"))}<>"")'
        e = c('emp_i')
        has = f'AND({content},{e}>0)'
        calc_cell(ws, r, C['use'], f'=IF({has},INDEX(员工归属,{e})&"","")', GEN)
        calc_cell(ws, r, C['base'], f'=IF({has},N(INDEX(员工基本,{e})),"")', MONEY)
        calc_cell(ws, r, C['allow'], f'=IF({has},N(INDEX(员工补贴,{e})),"")', MONEY)
        calc_cell(ws, r, C['soc_p'], f'=IF({has},N(INDEX(员工个人社保,{e})),"")', MONEY)
        calc_cell(ws, r, C['soc_c'], f'=IF({has},N(INDEX(员工公司社保,{e})),"")', MONEY)
        x = f'(N({c("gross")})-N({c("soc_p")})-{TAX_FREE})'
        steps = ','.join(f'{x}*{rt}-{qd}' for _, rt, qd in TAX_BRACKETS)
        calc_cell(ws, r, C['tax'], f'=IF({content},ROUND(MAX(0,{steps}),2),"")', MONEY)
        md = f'IF(ISNUMBER({c("month")}),{mon(c("month"))},0)'
        prev = (f'COUNTIFS(${C["emp_i"]}${R0}:{C["emp_i"]}{r - 1},{e},${C["mi"]}${R0}:{C["mi"]}{r - 1},{md})' if r > R0 else '0')
        nums = numok(c('base'), c('allow'), c('piece'), c('bonus'), c('ded'), c('soc_p'), c('tax'), c('soc_c'))
        okc = f'AND(ISNUMBER({c("month")}),{md}>=1,{md}<={N_MON},{e}>0,INDEX(员工有效,MAX(1,{e}))=1,{c("use_i")}>0,{nums},{prev}=0)'
        f = {
            'emp_i': '=' + idx(c('emp'), '员工'),
            'use_i': f'=IF({content},{code_of(c("use"), USES, USE_ALIAS)},0)',
            'gross': (f'=IF({content},N({c("base")})+N({c("allow")})+N({c("piece")})+N({c("bonus")})-N({c("ded")}),"")'),
            'net': f'=IF({content},N({c("gross")})-N({c("soc_p")})-N({c("tax")}),"")',
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'cost': f'=IF({c("ok")}=1,N({c("gross")})+N({c("soc_c")}),0)',
            'wh': f'=IF({c("ok")}=1,N({c("soc_p")})+N({c("tax")})+N({c("soc_c")}),0)',
            'onk': f'=IF({c("ok")}=1,({c("use_i")}*10+3)*100+{c("mi")},0)',
            'gk': f'=IF({c("ok")}=1,{c("use_i")}*100+{c("mi")},0)',
            'tip': codechain([
                (f'NOT(ISNUMBER({c("month")}))', '工资月份要填日期（那个月哪天都可以）'),
                (f'{md}<1', '（开账以前的工资，不算：开账时欠的工资填【期初余额】应付职工薪酬）'),
                (f'{md}>{N_MON}', MON_MSG),
                (f'{tr(c("emp"))}=""', '姓名没填'),
                (f'{e}=0', '姓名不在【员工】表'),
                (f'INDEX(员工有效,MAX(1,{e}))=0', '【员工】表这个人那一行有问题'),
                (f'{c("use_i")}=0', '归属只选 ' + '、'.join(USES)),
                (f'NOT({nums})', '工资、社保、个税要填数字'),
                (f'{prev}>0', '这个人这个月上面已经有一行了（只认第一行）'),
                (f'N({c("net")})<0', '注意：实发是负数'),
            ], empty_if=f'NOT({content})'),
        }
        put(ws, r, C, f, GZ_HIDDEN, {'gross': MONEY, 'net': MONEY, 'cost': MONEY, 'wh': MONEY})
    finish(ws, C, GZ_HIDDEN, C['tip'], GZ1, last)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{GZ1}', warn=True)
    dv(ws, ','.join(USES), f'{C["use"]}{R0}:{C["use"]}{GZ1}')


# ===================================================================== 资金流水
def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT + ZJ_CALC, ZJ_HIDDEN, ZJ1, f'{CO} · 资金流水（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。收支类别（淡绿）自动带：'
                      '填了对方账户＝内部转账，填了资产编号＝买设备、猪舍、种猪，填了往来单位按单位的类型（客户＝收客户款、供应商＝付供应商款、别的＝往来款），别的从下拉选'
                      '（工资、电费、利息…）。「费用」按收支类别的归属记，「用在」可以改成别的：种猪群、某个批次号、商品猪（共同）、制造费用、管理费用、销售费用。'
                      '红字的行钱照样算在账户上，分类算「待查」（资产负债表一行，首页有提示）。不要在中间插行。',
                      {'date': 15, 'acct': 13, 'memo': 22, 'inc': 12, 'out': 12, 'bal': 13, 'cat': 16, 'party': 14, 'use_in': 14, 'peer': 13,
                       'asset': 12, 'note': 14, 'tip': 44},
                      'D4', TAB_BLUE, note_h=86, hdr_h=58, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    first = lambda t: f'IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")'
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        p, ct, gs, ut, k = c('p_i'), c('ct'), c('gs'), c('ut'), c('k')
        content = f'OR({tr(c("date"))}<>"",N({c("inc")})<>0,N({c("out")})<>0)'
        ptype = f'INDEX(单位类型码,MAX(1,{p}))'
        bytype = f'CHOOSE(MAX(1,{ptype}),{first(1)},{first(2)},{first(10)},{first(10)},{first(10)})'
        calc_cell(ws, r, C['cat'], (f'=IF(NOT({content}),"",IF({tr(c("peer"))}<>"",{first(12)},IF({tr(c("asset"))}<>"",{first(11)},'
                                    f'IF(AND({p}>0,{ptype}>0),{bytype},""))))'), GEN)
        md = mon(c('date_u'))
        inmon = f'AND({c("date_u")}>=开账日,{md}<={N_MON})'
        pi = idx(c('peer'), '账户')
        ak = esc(skey(c('asset')))
        fa, tx_, zz = (f'IFERROR(MATCH({ak},{n_},0),0)' for n_ in ('资产键', '待摊键', '种猪键'))
        av = f'CHOOSE(MAX(1,{c("as_t")}),INDEX(资产有效,MAX(1,{c("as_i")})),INDEX(待摊有效,MAX(1,{c("as_i")})),INDEX(种猪有效,MAX(1,{c("as_i")})))'
        exp_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_EXP) + ')'
        inc_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_INC) + ')'
        bad = (f'OR({c("cat_i")}=0,AND({tr(c("party"))}<>"",NOT({pv(p)})),AND(OR({ct}={CT["收客户款"]},{ct}={CT["付供应商款"]}),{p}=0),'
               f'AND({ct}={CT["费用"]},NOT({exp_ok})),AND({ct}={CT["费用"]},{ut}=-1),AND({ct}={CT["费用"]},{ut}=6,NOT({bv(k, c("mi"))})),'
               f'AND({ct}={CT["其他收入"]},NOT({inc_ok})),AND({ct}={CT["购置资产"]},OR({c("as_t")}<=0,{av}<>1)),'
               f'AND({ct}={CT["内部转账"]},{c("peer_i")}=0),AND({ct}<>{CT["内部转账"]},{c("peer_i")}>0))')
        eff, ot = c('eff'), c('ot')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acc_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)&""<>"",1,0),{idx(c("acct"), "账户")})',
            'acc_t': f'=IF({c("acc_i")}=0,0,INDEX(账户类型码,{c("acc_i")}))',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'gs': f'=IF({c("cat_i")}=0,0,INDEX(类别归属码,{c("cat_i")}))',
            'nat': f'=IF({c("cat_i")}=0,0,INDEX(类别性质码,{c("cat_i")}))',
            'p_i': '=' + idx(c('party'), '单位'),
            'p_t': f'=IF({p}=0,0,INDEX(单位类型码,{p}))',
            'ut': '=' + use_code(c('use_in')),
            'k': f'=IF({ut}=6,{batch_of(c("use_in"))},0)',
            'peer_i': f'=IF({pi}={c("acc_i")},0,{pi})',
            'as_t': f'=IF({tr(c("asset"))}="",0,IF({fa}>0,1,IF({tx_}>0,2,IF({zz}>0,3,-1))))',
            'as_i': f'=IF({c("as_t")}=1,{fa},IF({c("as_t")}=2,{tx_},IF({c("as_t")}=3,{zz},0)))',
            'ok': (f'=IF(AND({inmon},{c("acc_i")}>0,{numok(c("inc"), c("out"))},OR(N({c("inc")})<>0,N({c("out")})<>0),'
                   f'OR(N({c("inc")})=0,N({c("out")})=0)),1,0)'),
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'net': f'=IF({c("ok")}=1,ROUND(N({c("inc")})-N({c("out")}),2),0)',
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad},0,{ct}))',
            'ot': f'=IF({eff}={CT["费用"]},IF({ut}>=1,{ut},{gs}),IF({eff}={CT["其他收入"]},{gs},0))',
            'amt': f'=IF(OR({eff}={CT["费用"]},{eff}={CT["其他收入"]}),-{c("net")},0)',
        }
        keys(f, c, ot, k, c('mi'), c('nat'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acc_i")}=0)', '账户不在【基础资料】② 资金账户'),
            (f'{c("acc_i")}=0', '【基础资料】还没有账户'),
            (f'NOT({numok(c("inc"), c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({tr(c("peer"))}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、电费、货款…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】③'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND(OR({ct}={CT["收客户款"]},{ct}={CT["付供应商款"]}),{tr(c("party"))}="")', '收客户款、付供应商款要选往来单位'),
            (f'AND({ct}={CT["费用"]},NOT({exp_ok}))', '这个类别是「费用」却没设归属（【基础资料】③）'),
            (f'AND({ct}={CT["其他收入"]},NOT({inc_ok}))', '这个类别是「其他收入」却没设利润表项目（【基础资料】③）'),
            (f'AND({ct}={CT["费用"]},{ut}=-1)', '「用在」认不出来（填种猪群、商品猪（共同）、制造费用、管理费用、销售费用或批次号）'),
            (f'AND({ct}={CT["费用"]},{ut}=6,NOT({bv(k)}))', '【批次】表这一批那一行有问题，或者还没进栏'),
            (f'AND({ct}={CT["费用"]},{ut}=6,{win_bad(k, md)})', f'日期不在这一批的期间（进栏起 {N_LIFE} 个月）'),
            (f'AND({ct}={CT["购置资产"]},{tr(c("asset"))}="")', '买设备、猪舍、种猪要填资产编号（【固定资产】【长期待摊】【种猪台账】的编号）'),
            (f'AND({ct}={CT["购置资产"]},{c("as_t")}<=0)', '资产编号不在【固定资产】【长期待摊】【种猪台账】'),
            (f'AND({ct}={CT["购置资产"]},{av}<>1)', '那个资产那一行有问题'),
            (f'AND({ct}={CT["内部转账"]},{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({ct}<>{CT["内部转账"]},{c("peer_i")}>0)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({tr(c("use_in"))}<>"",{ct}<>{CT["费用"]})', '注意：只有「费用」才用「用在」（这个不算）'),
            (f'AND({tr(c("asset"))}<>"",{ct}<>{CT["购置资产"]})', '注意：只有「买设备、猪舍、种猪」才用资产编号（这个不算）'),
            (f'AND({ct}={CT["内部转账"]},{tr(c("party"))}<>"")', '注意：内部转账不用填往来单位（不算）'),
            (f'AND({ct}={CT["收客户款"]},{c("p_t")}<>1)', '注意：收客户款的单位不是客户类型'),
            (f'AND({ct}={CT["付供应商款"]},{c("p_t")}<>2)', '注意：付供应商款的单位不是供应商类型'),
            (f'AND({c("ok")}=1,N({c("bal")})<-0.005,{c("acc_t")}<>5)', '注意：这个账户的余额是负数'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{tr(c("memo"))}="",N({c("inc")})=0,N({c("out")})=0,'
                     f'{tr(c("party"))}="",{tr(c("peer"))}="",{tr(c("asset"))}="")'))
        f['err'] = err_flag(c('tip'))
        a = c('acc_i')
        f['bal'] = (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acc_i"]}${R0}:{C["acc_i"]}{r},{a})'
                    f'-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a},${C["eff"]}${R0}:{C["eff"]}{r},'
                    f'{CT["内部转账"]}),2))')
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'amt': MONEY, 'bal': MONEY})
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_用在', f'{C["use_in"]}{R0}:{C["use_in"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 费用登记
def build_fy(ws):
    C = FYc
    fm = {'date': DATE_CN, 'amt': MONEY, 'months': INT, 'start': 'yyyy"年"m"月"'}
    last = list_sheet(ws, FY_SPEC, C, FY_INPUT, FY_HIDDEN, FY1, f'{CO} · 费用登记（发生了还没付的：电费、修理、保险…；可以分几个月摊）',
                      '费用发生了、钱还没付（或者一次付了好几个月的）记一行：收支类别（费用或其他收入）、金额、欠谁（往来单位；空着＝其他应付）。按收支类别的归属记，'
                      '「用在」可以改（种猪群、批次号、商品猪（共同）、制造费用…）。摊销月数空着＝当月全算；一年的保险、租金填 12（每月金额＝金额÷月数，最后一个月补尾差；'
                      '记到批次的只能当月）。付钱的时候资金流水记「付供应商款」选这个单位。',
                      {'date': 15, 'cat': 16, 'amt': 12, 'party': 14, 'use_in': 14, 'months': 9, 'start': 12, 'memo': 20, 'note': 14,
                       'mamt': 12, 'tip': 40}, 'C4', TAB_BLUE, note_h=58, hdr_h=58, fmts=fm)
    for r in range(R0, FY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ct, gs, ut, k, p = c('ct'), c('gs'), c('ut'), c('k'), c('p_i')
        md = f'IF(ISNUMBER({c("date")}),{mon(c("date"))},0)'
        exp_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_EXP) + ')'
        inc_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_INC) + ')'
        okc = (f'AND(ISNUMBER({c("date")}),{c("date")}>=开账日,{md}<={N_MON},OR(AND({ct}={CT["费用"]},{exp_ok}),AND({ct}={CT["其他收入"]},{inc_ok})),'
               f'{numok(c("amt"), c("months"))},N({c("amt")})<>0,OR({tr(c("party"))}="",{pv(p)}),{ut}>=0,'
               f'OR({tr(c("start"))}="",ISNUMBER({c("start")})),{c("s")}>=1,{c("s")}<={N_MON},'
               f'IF({c("ot")}=6,AND({c("n")}=1,{bv(k, c("s"))}),TRUE))')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'gs': f'=IF({c("cat_i")}=0,0,INDEX(类别归属码,{c("cat_i")}))',
            'nat': f'=IF({c("cat_i")}=0,0,INDEX(类别性质码,{c("cat_i")}))',
            'p_i': '=' + idx(c('party'), '单位'),
            'ut': f'=IF({ct}={CT["费用"]},{use_code(c("use_in"))},0)',
            'k': f'=IF({ut}=6,{batch_of(c("use_in"))},0)',
            'ot': f'=IF({ct}={CT["费用"]},IF({ut}>=1,{ut},{gs}),IF({ct}={CT["其他收入"]},{gs},0))',
            'n': f'=IF({tr(c("months"))}="",1,MAX(1,INT(N({c("months")}))))',
            's': f'=IF(ISNUMBER({c("start")}),{mon(c("start"))},{md})',
            'e': f'={c("s")}+{c("n")}-1',
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'ae': f'=IF({c("ok")}=0,0,IF({ct}={CT["费用"]},N({c("amt")}),-N({c("amt")})))',
            'mamt_u': f'=IF({c("ok")}=0,0,ROUND({c("ae")}/{c("n")},2))',
            'lamt': f'=IF({c("ok")}=0,0,{c("ae")}-{c("mamt_u")}*({c("n")}-1))',
            'mamt': f'=IF({c("ok")}=0,"",ABS({c("mamt_u")}))',
            'bk': f'=IF(AND({c("ok")}=1,{c("ot")}=6),{k}*100+{c("s")},0)',
            'bkn': f'=IF({c("bk")}>0,{c("bk")}*10+{c("nat")},0)',
            'bn': f'=IF({c("bk")}>0,{k}*10+{c("nat")},0)',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账时欠的填在【往来单位】期初应付）') + [
            (f'{tr(c("cat"))}=""', '收支类别没选'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】③'),
            (f'AND({ct}<>{CT["费用"]},{ct}<>{CT["其他收入"]})', '只能登记「费用」或「其他收入」类的'),
            (f'AND({ct}={CT["费用"]},NOT({exp_ok}))', '这个类别是「费用」却没设归属（【基础资料】③）'),
            (f'AND({ct}={CT["其他收入"]},NOT({inc_ok}))', '这个类别是「其他收入」却没设利润表项目（【基础资料】③）'),
            (f'NOT({numok(c("amt"), c("months"))})', '金额、摊销月数要填数字'),
            (f'N({c("amt")})=0', '没填金额'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'{ut}=-1', '「用在」认不出来（填种猪群、商品猪（共同）、制造费用、管理费用、销售费用或批次号）'),
            (f'AND({tr(c("start"))}<>"",NOT(ISNUMBER({c("start")})))', '起始月份要填日期（那个月哪天都可以）'),
            (f'{c("s")}<1', '起始月份在开账以前'),
            (f'{c("s")}>{N_MON}', MON_MSG),
            (f'AND({c("ot")}=6,{c("n")}<>1)', '记到批次的只能当月（摊销月数空着）'),
            (f'AND({c("ot")}=6,NOT({bv(k)}))', '【批次】表这一批那一行有问题，或者还没进栏'),
            (f'AND({c("ot")}=6,{win_bad(k, c("s"))})', f'月份不在这一批的期间（进栏起 {N_LIFE} 个月）'),
            (f'AND({tr(c("use_in"))}<>"",{ct}<>{CT["费用"]})', '注意：只有「费用」才用「用在」（这个不算）'),
            (f'{c("e")}>{N_MON}', f'注意：摊到开账起 {N_MON} 个月以后（以后的月份这套账不算）'),
            (f'{tr(c("party"))}=""', '注意：没填欠谁（算其他应付）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("cat"))}="",{tr(c("amt"))}="")')
        put(ws, r, C, f, FY_HIDDEN, {'date_u': DATE, 'mamt': MONEY, 'ae': MONEY, 'mamt_u': MONEY, 'lamt': MONEY})
    finish(ws, C, FY_HIDDEN, C['tip'], FY1, last)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{FY1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{FY1}', warn=True)
    dv(ws, '=L_用在', f'{C["use_in"]}{R0}:{C["use_in"]}{FY1}', warn=True)


# ===================================================================== 期初余额
def build_qc(ws):
    C = QCc
    names = [n_ for n_, _ in QC_ITEMS]
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（开账那天：上面几张表以外的）',
                      '开账那天的余额，资金账户（【基础资料】②）、往来单位的应收应付和其他往来（【往来单位】）、物料库存（【物料】）、在栏的批次（【批次】）、种猪（【种猪台账】）、'
                      '固定资产、长期待摊以外的，在这里填：欠员工的工资、代扣的社保个税、借款、欠的设备款、别的其他应收应付、种猪群还没转出的成本（开账时产房里还没断奶的仔猪）、'
                      '实收资本。金额都填正数。未分配利润＝开账那天的资产－负债－实收资本（自动倒算）。',
                      {'item': 34, 'amt': 14, 'note': 30, 'tip': 30}, 'B4', TAB_BLUE, note_h=58, hdr_h=36, fmts={'amt': MONEY})
    for i, n_ in enumerate(names):
        ws[f'{C["item"]}{R0 + i}'] = n_
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {
            'it': f'=IF({tr(c("item"))}="",0,{code_of(c("item"), names)})',
            'ok': f'=IF(AND({c("it")}>0,ISNUMBER({c("amt")})),1,0)',
            'tip': codechain([
                (f'{c("it")}=0', '项目只选 ' + '、'.join(names)),
                (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字'),
                (f'N({c("amt")})<0', '注意：金额是负数（一般填正数）'),
            ], empty_if=f'AND({tr(c("item"))}="",{tr(c("amt"))}="")'),
        }
        put(ws, r, C, f, QC_HIDDEN)
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    dv(ws, ','.join(names), f'{C["item"]}{R0}:{C["item"]}{QC1}')
