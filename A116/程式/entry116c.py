"""Entry book, part 3: 资金台帐 (all accounts mixed, a running balance on every row; 收支类别 drives what a row means; 版块 tells which
business an amount belongs to) and 工资表 (one employee one month: cost to the employee's 版块, 实发 owed until paid, the withholdings
and the company's social security owed until paid)."""
from ebase116 import *
from calc116 import noi_pre


def _first(t):
    """the first 收支类别 of a type (淡绿 default)"""
    return f'IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")'


def _named(name, t):
    return f'IFERROR(INDEX(类别,MATCH("{name}",类别,0))&"",{_first(CT[t]) if t else chr(34) * 2})'


# ===================================================================== 资金台帐
def build_zj(ws):
    C = ZJc
    T = CT
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT + ZJ_CALC, ZJ_HIDDEN, ZJ1, f'{CO} {CO_LABEL} · 资金台帐（所有账户收支混合登记，一笔一行，余额即时算）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。收支类别（淡绿）'
                      '自动带：填了对方账户＝内部转账；填了往来单位按单位的类型（客户＝收款，供应商＝付货款，其他＝往来款）；只填了员工＝员工报销（付他垫付的采购款），'
                      '发工资、借支要自己选。版块（淡绿）：单号是订单前缀开头的（礼品卡订单号）＝版块一、批次前缀开头的（超市卡批次号）＝版块二，不然按往来单位的常用版块、员工的版块；费用、收入按类别的'
                      '默认版块（空＝公共）。收款、付款、员工报销一定要是两个业务版块的哪一个（两个版块都有的客户要自己选）。费用、收入按「归属月份」进利润表（空着＝'
                      '日期那个月），钱照日期算。红字的行钱照样算在账户上，分类算「待查」（资产负债表一行，首页有提示）。可以在下面接着记，不要在中间插行。',
                      {'date': 16, 'acct': 11, 'memo': 30, 'inc': 13, 'out': 13, 'bal': 14, 'party': 24, 'emp': 9, 'cat': 15, 'seg': 9,
                       'no': 16, 'peer': 11, 'gm': 14, 'note': 18, 'tip': 44},
                      'D4', TAB_GREEN, note_h=100, hdr_h=58,
                      fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'gm': MONTH_CN, 'no': TEXT})
    L_, M_, K_, P_ = C['key'], C['pkey'], C['bal'], C['pbal']

    def prev_bal(key, prow, r):
        opening = f'N(INDEX(账户期初,{key}))'
        if r == R0:
            return opening
        i = f'{prow}-{R0 - 1}'
        return (f'IF({prow}=0,{opening},IF(INDEX(${L_}${R0}:{L_}{r - 1},{i})={key},N(INDEX(${K_}${R0}:{K_}{r - 1},{i})),'
                f'N(INDEX(${P_}${R0}:{P_}{r - 1},{i}))))')

    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        p, e, ct, gs, cat_i, si, noi = c('p_i'), c('e_i'), c('ct'), c('gs'), c('cat_i'), c('seg_i'), c('noi')
        content = (f'OR({tr(c("date"))}<>"",N({c("inc")})<>0,N({c("out")})<>0,{tr(c("memo"))}<>"",{tr(c("party"))}<>"",'
                   f'{tr(c("emp"))}<>"",{tr(c("peer"))}<>"",{tr(c("no"))}<>"")')
        ptype = f'INDEX(单位类型码,MAX(1,{p}))'
        useg = f'IF({noi}>0,{noi},INDEX(单位版块码,MAX(1,{p})))'
        rec = f'IF({useg}=2,{_named("收超市卡款", "收款")},{_named("收礼品卡货款", "收款")})'
        pay = _named('付供应商货款', '付款')
        bytype = (f'CHOOSE(MAX(1,{ptype}),{rec},{pay},IF(N({c("inc")})>0,{rec},{pay}),{_first(T["往来款"])})')
        calc_cell(ws, r, C['cat'], (f'=IF(NOT({content}),"",IF({tr(c("peer"))}<>"",{_first(T["内部转账"])},IF(AND({p}>0,{ptype}>0),{bytype},'
                                    f'IF({e}>0,{_named("员工垫付报销", "员工报销")},""))))'), GEN)
        eseg = f'INDEX(员工版块码,MAX(1,{e}))'
        cseg = f'INDEX(类别版块码,MAX(1,{cat_i}))'
        seg_f = (f'IF(OR({ct}={T["收款"]},{ct}={T["付款"]}),IF({noi}>0,{seg_name(noi)},IF(AND({p}>0,{useg}>0),{seg_name(useg)},"")),'
                 f'IF({ct}={T["员工报销"]},IF({noi}>0,{seg_name(noi)},IF(AND({e}>0,{eseg}>0,{eseg}<3),{seg_name(eseg)},版块1名)),'
                 f'IF(OR({ct}={T["费用"]},{ct}={T["收入"]}),IF({noi}>0,{seg_name(noi)},IF({cseg}>0,{seg_name(cseg)},"")),"")))')
        calc_cell(ws, r, C['seg'], f'=IF(OR(NOT({content}),{cat_i}=0),"",{seg_f})', GEN)
        du = c('du')
        md = mon(du)
        pi = idx(c('peer'), '账户')
        eff = c('eff')
        pl = f'OR({ct}={T["费用"]},{ct}={T["收入"]})'
        biz = f'OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["员工报销"]})'
        lf = f'N(INDEX(类别末级,MAX(1,{cat_i})))'
        gmv = f'IF(ISNUMBER({c("gm")}),{mon(c("gm"))},0)'
        needp = f'OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["借款"]})'
        bad = (f'OR({cat_i}=0,AND({tr(c("party"))}<>"",NOT({pv(p)})),AND({tr(c("emp"))}<>"",NOT({yv(e)})),AND({needp},NOT({pv(p)})),'
               f'AND({ct}={T["员工报销"]},NOT({yv(e)})),AND({ct}={T["往来款"]},NOT({pv(p)}),NOT({yv(e)})),'
               f'AND({pl},{lf}=0),AND({pl},{tr(c("gm"))}<>"",OR({gmv}<1,{gmv}>{N_MON})),'
               f'AND({biz},{si}<>1,{si}<>2),AND({pl},{si}<0),'
               f'AND({ct}={T["内部转账"]},{c("peer_i")}=0),AND({ct}<>{T["内部转账"]},{c("peer_i")}>0),AND({tr(c("peer"))}<>"",{c("peer_i")}=0))')
        okr = f'{c("ok")}=1'
        su_ = f'IF(AND({pl},{si}=0),3,{si})'
        f = {
            'du': '=' + dval(c('date')),
            'acc_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)&""<>"",1,0),{idx(c("acct"), "账户")})',
            'ok': (f'=IF({du}=0,0,IF(AND({du}>=开账日,{md}<={N_MON},{c("acc_i")}>0,{numok(c("inc"), c("out"))},OR(N({c("inc")})<>0,N({c("out")})<>0),'
                   f'OR(N({c("inc")})=0,N({c("out")})=0)),1,0))'),
            'mi': f'=IF({okr},{md},0)',
            'acc_t': f'=IF({c("acc_i")}=0,0,INDEX(账户类型码,{c("acc_i")}))',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({cat_i}=0,0,INDEX(类别类型码,{cat_i}))',
            'gs': f'=IF({cat_i}=0,0,{lf})',
            'p_i': '=' + unit_of(c('party')),
            'p_t': f'=IF({p}<=0,0,INDEX(单位类型码,{p}))',
            'e_i': '=' + emp_of(c('emp')),
            'seg_i': '=' + seg_code(c('seg')),
            'noi': '=' + noi_pre(c('no')),
            'peer_i': f'=IF({pi}={c("acc_i")},0,{pi})',
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad},0,{ct}))',
            'gi': f'=IF(OR({eff}={T["费用"]},{eff}={T["收入"]}),IF({tr(c("gm"))}="",{c("mi")},{gmv}),{c("mi")})',
            'net': f'=IF({okr},ROUND(N({c("inc")})-N({c("out")}),2),0)',
            'pk': f'=IF(OR({eff}={T["费用"]},{eff}={T["收入"]}),({su_}*100+{gs})*1000+{c("gi")},0)',
            'pa': f'=IF({eff}={T["费用"]},-{c("net")},IF({eff}={T["收入"]},IF({gs}=5,-{c("net")},{c("net")}),0))',
            'hk': f'=IF(OR({eff}={T["收款"]},{eff}={T["付款"]}),({p}*10+{si})*1000+{c("mi")},0)',
            'hv': f'=IF({c("hk")}>0,-{c("net")},0)',
            'hr': f'=IF({eff}={T["收款"]},{c("hv")},0)',
            'ek': f'=IF({eff}={T["员工报销"]},({e}*10+{si})*1000+{c("mi")},0)',
            'ev': f'=IF({c("ek")}>0,{c("net")},0)',
            'ok2': f'=IF({eff}={T["往来款"]},IF({p}>0,{p},500+{e})*1000+{c("mi")},0)',
            'ov': f'=IF({c("ok2")}>0,-{c("net")},0)',
            'lv': f'=IF({eff}={T["借款"]},{c("net")},0)',
            'wv': f'=IF({eff}={T["发工资"]},-{c("net")},0)',
            'sv': f'=IF({eff}={T["缴社保个税"]},-{c("net")},0)',
            'cap': f'=IF({eff}={T["股东投入"]},{c("net")},0)',
            'draw': f'=IF({eff}={T["股东取款"]},-{c("net")},0)',
            'dq': f'=IF(AND({okr},{eff}=0),-{c("net")},0)',
            'ck': f'=IF(OR({eff}={T["费用"]},{eff}={T["收入"]}),{cat_i}*1000+{c("gi")},0)',
            'sk': f'=IF({c("hk")}>0,{du}*100000+{SK_OFF["zj"] + j},0)',
            'key': f'=IF({okr},{c("acc_i")},0)',
            'pkey': f'=IF({eff}={T["内部转账"]},{c("peer_i")},0)',
        }
        key, pkey = f'{L_}{r}', f'{M_}{r}'
        f['prow'] = f'=IF({key}=0,0,{prev_row([L_, M_], key, r)})'
        f['pprow'] = f'=IF({pkey}=0,0,{prev_row([L_, M_], pkey, r)})'
        f['bal'] = f'=IF({key}=0,"",ROUND({prev_bal(key, c("prow"), r)}+N({c("inc")})-N({c("out")}),2))'
        f['pbal'] = f'=IF({pkey}=0,"",ROUND({prev_bal(pkey, c("pprow"), r)}-N({c("inc")})+N({c("out")}),2))'
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acc_i")}=0)', '账户不在【基础资料】② 资金账户'),
            (f'{c("acc_i")}=0', '【基础资料】还没有账户'),
            (f'NOT({numok(c("inc"), c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({tr(c("peer"))}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（收礼品卡货款、付供应商货款、员工垫付报销、办公费…从下拉选）'),
            (f'{cat_i}=0', '收支类别不在【基础资料】③'),
            (f'AND({tr(c("party"))}<>"",{p}<0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({tr(c("emp"))}<>"",{e}<0)', '员工不在【员工】表'),
            (f'AND({tr(c("emp"))}<>"",NOT({yv(e)}))', '【员工】表这个员工那一行有问题'),
            (f'AND({needp},{p}=0)', '收款、付款、借款要选往来单位'),
            (f'AND({ct}={T["员工报销"]},{e}=0)', '员工报销要选员工'),
            (f'AND({ct}={T["往来款"]},{p}=0,{e}=0)', '往来款要选往来单位或员工'),
            (f'AND({biz},{si}<>1,{si}<>2)', '收款、付款、员工报销要选两个业务版块的哪一个'),
            (f'AND({pl},{si}<0)', '版块只选两个业务版块的名称或「公共」'),
            (f'AND({pl},{lf}=0)', '这个类别没设好利润表项目（【基础资料】③）'),
            (f'AND({pl},{tr(c("gm"))}<>"",NOT(ISNUMBER({c("gm")})))', '归属月份要填日期（那个月哪天都可以）'),
            (f'AND({pl},ISNUMBER({c("gm")}),{gmv}<1)', '归属月份在开账以前'),
            (f'AND({pl},ISNUMBER({c("gm")}),{gmv}>{N_MON})', MON_MSG),
            (f'AND({ct}={T["内部转账"]},{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({ct}<>{T["内部转账"]},{c("peer_i")}>0)', '填了对方账户的，收支类别要选内部转账'),
            (f'{noi}<0', '注意：单号认不出是订单还是批次（按订单前缀、批次前缀认），版块要自己选'),
            (f'AND({ct}={T["内部转账"]},OR({tr(c("party"))}<>"",{tr(c("emp"))}<>""))', '注意：内部转账不用填往来单位、员工（不算）'),
            (f'AND({tr(c("gm"))}<>"",NOT({pl}))', '注意：只有费用、收入才用归属月份（这个不算）'),
            (f'AND({tr(c("seg"))}<>"",NOT({pl}),NOT({biz}))', '注意：这个类别不分版块（版块不算）'),
            (f'AND({ct}={T["收款"]},{p}>0,{c("p_t")}={DT["供应商"]})', '注意：收款的单位是供应商类型'),
            (f'AND({ct}={T["付款"]},{p}>0,{c("p_t")}={DT["客户"]})', '注意：付款的单位是客户类型（退客户的钱要选收款类别，记在支出）'),
            (f'AND({c("ok")}=1,N({K_}{r})<-0.005,{c("acc_t")}<>5)', '注意：这个账户的余额是负数'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'du': DATE, 'net': MONEY, 'pa': MONEY, 'bal': MONEY, 'pbal': MONEY, 'hv': MONEY, 'ev': MONEY, 'ov': MONEY,
                                     'hr': MONEY, 'lv': MONEY, 'wv': MONEY, 'sv': MONEY, 'cap': MONEY, 'draw': MONEY, 'dq': MONEY, 'pk': '0', 'hk': '0',
                                     'ek': '0', 'ok2': '0', 'ck': '0', 'sk': '0'})
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=版块清单', f'{C["seg"]}{R0}:{C["seg"]}{ZJ1}')
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 工资表
def build_gz(ws):
    C = GZc
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT + GZ_CALC, GZ_HIDDEN, GZ1, f'{CO} {CO_LABEL} · 工资表（一个人一个月一行）',
                      '每个月每个人一行：工资月份（填那个月哪天都可以）、姓名；版块、基本工资、岗位补贴（淡绿）带【员工】表的，社保公积金（淡绿）＝员工的基数×【基础资料】的比例，'
                      '这个月不一样就直接改。个税（淡绿）按当月应发－个人社保公积金－减除费用－专项附加扣除估算，以实际申报的为准直接改。应发＝基本＋补贴＋绩效提成＋加班＋'
                      '其他补贴－扣款；实发＝应发－个人社保公积金－个税；人工成本（应发＋公司社保公积金）按工资月份记到员工的版块。实发记欠员工的工资（发的时候资金台帐选'
                      '「发工资」），代扣的和公司交的社保公积金、个税记代扣代缴（交的时候选「缴社保公积金个税」）。同一个人同一个月只算第一行。',
                      {'mon': 13, 'emp': 9, 'seg': 9, 'base': 11, 'allow': 11, 'bonus': 11, 'ot': 10, 'other': 10, 'ded': 10, 'gross': 12,
                       'ssme': 11, 'hfme': 11, 'tax': 10, 'net': 12, 'ssco': 11, 'hfco': 11, 'cost': 12, 'note': 14, 'tip': 34},
                      'C4', TAB_GREEN, note_h=86, hdr_h=58,
                      fmts={'mon': MONTH_CN, 'bonus': MONEY, 'ot': MONEY, 'other': MONEY, 'ded': MONEY})
    brk = '{' + ','.join(str(a) for a, _ in TAX_BRACKETS) + '}'
    qd = '{' + ','.join(str(b) for _, b in TAX_BRACKETS) + '}'
    for r in range(R0, GZ1 + 1):
        g = lambda k: f'{C[k]}{r}'
        ei, ok = g('ei'), g('ok')
        has = f'{ei}>0'
        calc_cell(ws, r, C['seg'], f'=IF(NOT({has}),"",IF(INDEX(员工版块码,{ei})>0,{seg_name(f"INDEX(员工版块码,{ei})")},""))', GEN)
        for k, name in (('base', '员工基本'), ('allow', '员工补贴')):
            calc_cell(ws, r, C[k], f'=IF(NOT({has}),"",IF(N(INDEX({name},{ei}))=0,"",INDEX({name},{ei})))', MONEY)
        for k, base, rate in (('ssme', '员工社保基数', '个人社保率'), ('hfme', '员工公积金基数', '个人公积金率'),
                              ('ssco', '员工社保基数', '公司社保率'), ('hfco', '员工公积金基数', '公司公积金率')):
            calc_cell(ws, r, C[k], f'=IF(NOT({has}),"",IF(N(INDEX({base},{ei}))=0,"",ROUND(INDEX({base},{ei})*{rate},2)))', MONEY)
        calc_cell(ws, r, C['tax'], (f'=IF(NOT({has}),"",ROUND(MAX(0,MAX((N({g("gross")})-N({g("ssme")})-N({g("hfme")})-个税减除'
                                    f'-N(INDEX(员工专项扣除,{ei})))*{brk}-{qd})),2))'), MONEY)
        money = ['base', 'allow', 'bonus', 'ot', 'other', 'ded', 'ssme', 'hfme', 'tax', 'ssco', 'hfco']
        content = f'OR({tr(g("mon"))}<>"",{tr(g("emp"))}<>"")'
        if r == R0:
            above = 'TRUE'
        else:
            above = (f'COUNTIFS(${C["ei"]}${R0}:{C["ei"]}{r - 1},{ei},${C["mi"]}${R0}:{C["mi"]}{r - 1},{g("mi")},'
                     f'${C["ok"]}${R0}:{C["ok"]}{r - 1},1)=0')
        segu = f'IF({tr(g("seg"))}="",3,{g("seg_i")})'
        okb = (f'AND(ISNUMBER({g("mon")}),{g("mi")}>=1,{g("mi")}<={N_MON},{yv(ei)},{g("seg_i")}>=0,'
               f'{numok(*[g(k) for k in money])})')
        f = {
            'ei': '=' + emp_of(g('emp')),
            'mi': f'=IF(ISNUMBER({g("mon")}),{mon(g("mon"))},0)',
            'seg_i': '=' + seg_code(g('seg')),
            'gross': (f'=IF(NOT({has}),"",ROUND(N({g("base")})+N({g("allow")})+N({g("bonus")})+N({g("ot")})+N({g("other")})-N({g("ded")}),2))'),
            'net': f'=IF(NOT({has}),"",ROUND(N({g("gross")})-N({g("ssme")})-N({g("hfme")})-N({g("tax")}),2))',
            'ok': f'=IF({g("mi")}=0,0,IF({okb},IF({above},1,0),0))',
            'cost': f'=IF({ok}=1,ROUND(N({g("gross")})+N({g("ssco")})+N({g("hfco")}),2),"")',
            'wk': f'=IF({ok}=1,{segu}*1000+{g("mi")},0)',
            'costu': f'=IF({ok}=1,{g("cost")},0)',
            'netu': f'=IF({ok}=1,N({g("net")}),0)',
            'wh': f'=IF({ok}=1,ROUND(N({g("ssme")})+N({g("hfme")})+N({g("tax")})+N({g("ssco")})+N({g("hfco")}),2),0)',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{ok}',
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({g("mon")}))', '工资月份没填或不是日期（填那个月哪天都可以）'),
            (f'{g("mi")}<1', '（开账以前月份的不算：开账时还欠的工资填【期初余额】）'),
            (f'{g("mi")}>{N_MON}', MON_MSG),
            (f'{tr(g("emp"))}=""', '没填姓名'),
            (f'{ei}<0', '姓名不在【员工】表'),
            (f'NOT({yv(ei)})', '【员工】表这个员工那一行有问题'),
            (f'{g("seg_i")}<0', '版块只选两个业务版块的名称或「公共」'),
            (f'NOT({numok(*[g(k) for k in money])})', '工资、社保、个税要填数字'),
            (f'NOT({above})', '这个人这个月上面已经有一行了（只算第一行）'),
            (f'N({g("net")})<0', '注意：实发是负数'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(g('tip'))
        put(ws, r, C, f, GZ_HIDDEN, {'gross': MONEY, 'net': MONEY, 'cost': MONEY, 'costu': MONEY, 'netu': MONEY, 'wh': MONEY})
    finish(ws, C, GZ_HIDDEN, C['tip'], GZ1, last)
    print_to_last(ws, [C['mon'], C['emp']], C['err'], last, GZ1)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{GZ1}', warn=True)
    dv(ws, '=版块清单', f'{C["seg"]}{R0}:{C["seg"]}{GZ1}')
