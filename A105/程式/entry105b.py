"""A105 entry book, part 2: 流向明细, 服务费结算, 推广活动, 成本登记, 佣金提成, 工资表."""
from ebase105 import *
from calc105 import esc, tr, key_of, idx, rate_of, yes, mi_of, prefix, best, code_index, choose


def _ck(c, key='key', need_ok=True):
    """the contract row of a 合同号 key (0 = not found or the contract row is not valid)"""
    k = c(key)
    m = f'MATCH({esc(k)},合同键,0)'
    return f'=IF({k}="",0,IFERROR(IF(INDEX(合同有效,{m})=1,{m},0),0))' if need_ok else f'=IF({k}="",0,IFERROR({m},0))'


# ===================================================================== 流向明细
def build_lx(ws):
    C = LXc
    last = list_sheet(ws, LX_SPEC, C, LX_INPUT, LX_HIDDEN, LX1, f'{CO} · 流向明细（药企、商业公司给的流向／销售数据）',
                      '药企（或者商业公司）每个月给的流向数据整理成这个格式贴进来：日期（流向那个月的任何一天）、委托方、产品、区域、终端（医院、药店……）、'
                      '数量、销售金额。合同号（淡绿）：这家委托方这一天只有一个合同就自动带，有几个就自己填。服务费（淡绿）按【费率表】自动算'
                      '（按数量＝数量×单价，按金额比例＝销售金额×比例，用流向日期那天的价格），不一样可以直接改。这里只是算服务费，'
                      '收入要到【服务费结算】登了结算（一个合同一个月一行）才算。流向多可以按产品、区域汇总成一行，不一定每个终端一行。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'cus': 14, 'con': 14, 'prod': 18, 'spec': 10, 'region': 10, 'tname': 22, 'ttype': 9, 'qty': 10,
                       'amt': 13, 'rep': 10, 'note': 26, 'mode': 10, 'price': 10, 'fee': 12, 'sett': 8, 'tip': 40},
                      'E4', TAB_BLUE, note_h=78, fmts={'date': DATE_CN, 'qty': NUM, 'amt': MONEY})
    for r in range(R0, LX1 + 1):
        c = lambda k: f'{C[k]}{r}'
        du, ck, pi, ri, fr = c('date_u'), c('ck'), c('pi'), c('ri'), c('frow')
        calc_cell(ws, r, C['con'], f'={c("cov1")}', GEN)
        calc_cell(ws, r, C['fee'], f'={c("fc")}', MONEY0)
        lk = lambda pre: f'IF({du}=0,0,{best("费率键", pre, du)})'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'mi': f'=IF({du}=0,0,{mi_of(du)})',
            'cus_i': '=' + idx(c('cus'), '委托方'),
            'ncov': (f'=IF(OR({c("cus_i")}=0,{du}=0),0,COUNTIFS(合同委托方序,{c("cus_i")},合同有效,1,合同起,"<="&{du},'
                     f'合同止,">="&{du}))'),
            'cov1': (f'=IF({c("ncov")}<>1,"",LOOKUP(2,1/((合同委托方序={c("cus_i")})*(合同有效=1)*(合同起<={du})*(合同止>={du})),'
                     f'合同号)&"")'),
            'key': '=' + key_of(c('con')),
            'ckr': f'={pos(c("key"), "合同键")}',
            'ck': (f'=IF({c("ckr")}=0,0,IF(AND(INDEX(合同有效,{c("ckr")})=1,OR({c("cus_i")}=0,INDEX(合同委托方序,{c("ckr")})={c("cus_i")})),'
                   f'{c("ckr")},0))'),
            'pi': '=' + idx(c('prod'), '产品'),
            'ri': '=' + idx(c('region'), '区域'),
            'b11': f'=IF(OR({ck}=0,{pi}=0,{ri}=0),0,{lk(prefix(ck, pi, ri))})',
            'b10': f'=IF(OR({ck}=0,{pi}=0),0,{lk(prefix(ck, pi, 0))})',
            'b01': f'=IF(OR({ck}=0,{ri}=0),0,{lk(prefix(ck, 0, ri))})',
            'b00': f'=IF({ck}=0,0,{lk(prefix(ck, 0, 0))})',
            'best': f'=IF({c("b11")}>0,{c("b11")},IF({c("b10")}>0,{c("b10")},IF({c("b01")}>0,{c("b01")},{c("b00")})))',
            'frow': f'=IF({c("best")}=0,0,MATCH({c("best")},费率键,0))',
            'mode_i': f'=IF({fr}=0,0,INDEX(费率方式码,{fr}))',
            'fc': (f'=IF(OR({ck}=0,{pi}=0,{fr}=0),"",ROUND(IF({c("mode_i")}=1,N({c("qty")}),N({c("amt")}))*INDEX(费率单价,{fr}),2))'),
            'ok': f'=IF(AND({du}>=开账日,{ck}>0,{pi}>0),1,0)',
            'fee_u': f'=IF(AND({c("ok")}=1,ISNUMBER({c("fee")})),{c("fee")},0)',
            'mode': '=' + choose(c('mode_i'), FEE_MODES),
            'price': f'=IF({fr}=0,"",INDEX(费率单价,{fr}))',
            'sett': f'=IF({c("ok")}=0,"",IF(COUNTIFS(结算合同序,{ck},结算月序,{c("mi")},结算有效,1)>0,"已结算","未结算"))',
        }
        con = tr(c('con'))
        checks = datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'AND({con}="",{c("cus_i")}>0,{c("ncov")}=0)', '这家委托方这一天没有合同（合同号要填，或者先登【服务合同】）'),
            (f'AND({con}="",{c("cus_i")}>0,{c("ncov")}>1)', '这家委托方这一天有几个合同：合同号要填'),
            (f'AND({con}="",{tr(c("cus"))}<>"",{c("cus_i")}=0)', '委托方不在【委托方】表（合同号也没填）'),
            (f'{con}=""', '没填合同号（或者填委托方，只有一个合同的会自动带）'),
            (f'{c("ckr")}=0', '合同号在【服务合同】里找不到'),
            (f'INDEX(合同有效,{c("ckr")})=0', '合同那一行有问题（看【服务合同】的提示）'),
            (f'{ck}=0', '合同是别的委托方的（委托方、合同号对不上）'),
            (f'{tr(c("prod"))}=""', '没填产品'),
            (f'{pi}=0', '产品不在【产品】表'),
            (f'AND({tr(c("region"))}<>"",{ri}=0)', '区域不在【基础资料】的区域表'),
            (f'OR({nonnum(c("qty"))},{nonnum(c("amt"))})', '数量、销售金额要填数字'),
            (f'AND({tr(c("cus"))}<>"",{c("cus_i")}=0)', '注意：委托方不在【委托方】表（按合同的委托方算）'),
            (f'OR({du}<INDEX(合同起,{ck}),{du}>INDEX(合同止,{ck}))', '注意：日期不在合同的服务期内'),
            (f'AND({fr}=0,COUNTIFS(费率合同序,{ck},费率方式码,3,费率有效,1)>0)', '（固定月费的合同：流向只是记录，不按流向算服务费）'),
            (f'{fr}=0', '注意：【费率表】找不到这个产品的费率（服务费是空的）'),
            (f'AND({c("mode_i")}=1,{tr(c("qty"))}="")', '注意：按数量计费，数量没填'),
            (f'AND({c("mode_i")}=2,{tr(c("amt"))}="")', '注意：按金额比例计费，销售金额没填'),
            (f'AND(ISNUMBER({c("fee")}),ISNUMBER({c("fc")}),ABS(N({c("fee")})-N({c("fc")}))>0.005)', '注意：服务费手改过（跟按费率算的不一样）'),
            (f'AND({tr(c("fee"))}="",{c("fc")}<>"")', '注意：服务费被清空了（不算服务费）'),
        ]
        f['tip'] = codechain(checks, empty_if=(f'AND({tr(c("date"))}="",{tr(c("cus"))}="",{con}="",{tr(c("prod"))}="",'
                                               f'{tr(c("qty"))}="",{tr(c("amt"))}="")'))
        f['err'] = err_flag(c('tip'))
        fm2 = {'date_u': DATE, 'cov1': None, 'key': None, 'b11': '0', 'b10': '0', 'b01': '0', 'b00': '0', 'best': '0', 'fc': MONEY,
               'fee_u': MONEY, 'mode': None, 'price': '#,##0.####', 'sett': None}
        put(ws, r, C, f, LX_HIDDEN, fm2)
    finish(ws, C, LX_HIDDEN, C['tip'], LX1, last)
    print_to_last(ws, [C['date'], C['prod'], C['qty'], C['amt']], C['err'], last, LX1)
    dv(ws, '=L_委托方', f'{C["cus"]}{R0}:{C["cus"]}{LX1}', warn=True)
    dv(ws, '=L_合同', f'{C["con"]}{R0}:{C["con"]}{LX1}', warn=True)
    dv(ws, '=L_产品', f'{C["prod"]}{R0}:{C["prod"]}{LX1}', warn=True)
    dv(ws, '=L_区域', f'{C["region"]}{R0}:{C["region"]}{LX1}', warn=True)
    dv(ws, ','.join(TERM_TYPES), f'{C["ttype"]}{R0}:{C["ttype"]}{LX1}', stop=False)
    cf_remind(ws, f'{C["sett"]}{R0}:{C["sett"]}{LX1}', f'${C["sett"]}{R0}="未结算"')


# ===================================================================== 服务费结算
def build_js(ws):
    C = JSc
    last = list_sheet(ws, JS_SPEC, C, JS_INPUT, JS_HIDDEN, JS1, f'{CO} · 服务费结算（一个合同一个月一行：跟药企对账、确认、开票）',
                      '每个合同每个月登一行：合同号、服务月份（那个月的任何一天）。右边自动算：流向服务费（【流向明细】这个合同这个月的）、'
                      '活动服务费（【推广活动】按活动计费的）、固定月费（【费率表】），加起来＝计算金额。药企核对后有扣减的填「调整」（负数），'
                      '确认金额（淡绿）＝计算金额＋调整，药企确认的数不一样就直接改填。状态：空着＝待确认（收入先按这个数暂估），药企确认了选「已确认」'
                      '（填确认日期），有异议选「有异议」，不要了选「作废」（重新登一行）。收入按服务月份算（月底那天，含税金额÷(1＋税率)＝不含税收入），'
                      '同时记应收；收款、开票填合同号或结算单号，按先后冲（右边看已开票、已收、未收）。这个合同这个月没有推广活动的会提醒（合规）。',
                      {'con': 14, 'month': 12, 'no': 18, 'cus': 14, 'f_flow': 12, 'f_act': 11, 'f_fix': 11, 'calc': 12, 'adj': 11,
                       'amt': 13, 'status': 8, 'cdate': 16, 'note': 28, 'rate': 7, 'net': 13, 'tax': 11, 'inv': 12, 'recv': 12, 'bal': 12,
                       'nact': 9, 'tip': 40},
                      'C4', TAB_BLUE, note_h=92, fmts={'month': MONTH_CN, 'adj': MONEY, 'cdate': DATE_CN})
    for r in range(R0, JS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        ck, mi, rd, ok, st = c('ck'), c('mi'), c('rd'), c('ok'), c('st')
        calc_cell(ws, r, C['no'], f'=IF(OR({tr(c("con"))}="",{mi}=0),"",{tr(c("con"))}&"-"&TEXT({c("month")},"yyyymm"))', GEN)
        calc_cell(ws, r, C['amt'], f'=IF(OR({ck}=0,{mi}=0),"",ROUND(N({c("calc")})+N({c("adj")}),2))', MONEY)
        above = lambda k: f'${C[k]}${R0}:{C[k]}{r - 1}'
        g = lambda body: f'=IF(OR({ck}=0,{mi}=0),"",{body})'
        ms = f'({rd}-DAY({rd})+1)'
        f = {
            'ckey': '=' + key_of(c('con')),
            'ckr': f'={pos(c("ckey"), "合同键")}',
            'ck': f'=IF({c("ckr")}=0,0,IF(INDEX(合同有效,{c("ckr")})=1,{c("ckr")},0))',
            'cus': f'=IF({c("ckr")}=0,"",INDEX(合同委托方,{c("ckr")})&"")',
            'cus_i': f'=IF({ck}=0,0,INDEX(合同委托方序,{ck}))',
            'mi': f'=IF(ISNUMBER({c("month")}),{mi_of(c("month"))},0)',
            'rd': f'=IF({mi}=0,0,EOMONTH({c("month")},0))',
            'key': '=' + key_of(c('no')),
            'kfirst': f'=IF({c("key")}="",1,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${JS1},0)={i},1,0))',
            'st': f'=IF({tr(c("status"))}="",1,{code_index(tr(c("status")), ST_NAMES)})',
            'first': ('=IF(OR({ck}=0,{mi}=0,{st}=4),0,{x})'.format(ck=ck, mi=mi, st=st, x='1' if r == R0 else
                      f'IF(COUNTIFS({above("ck")},{ck},{above("mi")},{mi},{above("st")},"<>4")=0,1,0)')),
            'f_flow': g(f'SUMIFS(流向服务费,流向合同序,{ck},流向月序,{mi})'),
            'f_act': g(f'SUMIFS(活动服务费,活动合同序,{ck},活动月序,{mi})'),
            'f_fix': g(f'SUMIFS(费率单价,费率合同序,{ck},费率方式码,3,费率有效,1,费率生效,"<="&{rd},费率到,">="&{ms})'),
            'calc': g(f'ROUND({c("f_flow")}+{c("f_act")}+{c("f_fix")},2)'),
            'ok': (f'=IF(AND({ck}>0,{mi}>0,{rd}>=开账日,{c("first")}=1,{c("kfirst")}=1,{st}>=1,{st}<=3,ISNUMBER({c("amt")}),'
                   f'NOT(AND({c("key")}<>"",ISNUMBER(MATCH({esc(c("key"))},合同键,0))))),1,0)'),
            'amt_u': f'=IF({ok}=1,{c("amt")},0)',
            'rate_u': f'=IF({ck}=0,0,INDEX(合同税率,{ck}))',
            'net_u': f'=IF({ok}=1,ROUND({c("amt_u")}/(1+{c("rate_u")}),2),0)',
            'tax_u': f'=ROUND({c("amt_u")}-{c("net_u")},2)',
            'need_u': f'=IF({ck}=0,0,INDEX(合同要票,{ck}))',
            'term_u': f'=IF({ck}=0,默认账期,INDEX(合同账期,{ck}))',
            'due': f'=IF({rd}=0,0,EDATE({rd},{c("term_u")}))',
            'sk': f'={rd}*10000+{i}',
            'cb': f'=IF({ok}=0,0,SUMIFS(${C["amt_u"]}${R0}:${C["amt_u"]}${JS1},${C["ck"]}${R0}:${C["ck"]}${JS1},{ck},'
                  f'${C["sk"]}${R0}:${C["sk"]}${JS1},"<"&{c("sk")}))',
            'pend_u': f'=IF(AND({ok}=1,OR({st}=1,{st}=3)),{c("amt_u")},0)',
            'conf_u': f'=IF(AND({ok}=1,{st}=2),{c("net_u")},0)',
            'nact': g(f'COUNTIFS(活动合同序,{ck},活动月序,{mi},活动有效,1)'),
        }
        h = lambda body: f'=IF({ok}=0,"",{body})'
        f.update({
            'rate': h(c('rate_u')), 'net': h(c('net_u')), 'tax': h(c('tax_u')),
            'recv': h(f'ROUND(MAX(0,MIN({c("amt_u")},INDEX(合同已收,{ck})-INDEX(合同开账未收,{ck})-{c("cb")})),2)'),
            'inv': h(f'IF({c("need_u")}=0,"不要票",ROUND(MAX(0,MIN({c("amt_u")},INDEX(合同已开票,{ck})-INDEX(合同开账未开票,{ck})'
                     f'-{c("cb")})),2))'),
            'bal': h(f'ROUND({c("amt_u")}-{c("recv")},2)'),
            'noact': f'=IF(AND({ok}=1,{c("amt_u")}>0,N({c("nact")})=0),1,0)',
        })
        checks = [
            (f'{tr(c("con"))}=""', '没填合同号'),
            (f'{c("ckr")}=0', '合同号在【服务合同】里找不到'),
            (f'{ck}=0', '合同那一行有问题（看【服务合同】的提示）'),
            (optdate(c('month')), '服务月份不对（填那个月的任何一天）'),
            (f'{mi}=0', '没填服务月份'),
            (f'{rd}<开账日', '（开账以前月份的，不算：开账时还没收的在【委托方】期初应收）'),
            (f'{st}=0', '状态只选 待确认、已确认、有异议、作废（空着＝待确认）'),
            (f'{st}=4', '（作废的，不算）'),
            (f'{c("first")}=0', '这个合同这个月上面已经有一行（只算上面那行；要重新结算就把上面那行作废）'),
            (f'{c("kfirst")}=0', '结算单号重复'),
            (f'AND({c("key")}<>"",ISNUMBER(MATCH({esc(c("key"))},合同键,0)))', '结算单号跟合同号一样（收款、发票分不清）'),
            (nonnum(c('adj')), '调整要填数字'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有确认金额'),
            (optdate(c('cdate')), '确认日期不对'),
            (f'OR({rd}<INDEX(合同起,{ck}),{ms}>INDEX(合同止,{ck}))', '注意：服务月份不在合同期内'),
            (f'AND(N({c("calc")})=0,N({c("amt")})=0)', '注意：这个月算出来是 0（流向、活动、固定月费都没有）'),
            (f'ABS(N({c("amt")})-N({c("calc")})-N({c("adj")}))>0.005', '注意：确认金额≠计算金额＋调整（手改过的）'),
            (f'AND({st}=2,NOT(ISNUMBER({c("cdate")})))', '注意：已确认的填一下确认日期'),
            (f'{st}=3', '注意：有异议（跟药企核对后改确认金额、状态）'),
            (f'{c("noact")}=1', '注意：这个合同这个月没有推广活动记录（合规：服务费要有活动支撑）'),
        ]
        f['tip'] = codechain(checks, empty_if=f'AND({tr(c("con"))}="",{tr(c("month"))}="",{tr(c("adj"))}="",{tr(c("status"))}="")')
        f['err'] = err_flag(c('tip'))
        fm2 = {'ckey': None, 'key': None, 'cus': None, 'rd': DATE, 'f_flow': MONEY, 'f_act': MONEY, 'f_fix': MONEY, 'calc': MONEY,
               'amt_u': MONEY, 'rate_u': RATE2, 'net_u': MONEY, 'tax_u': MONEY, 'due': DATE, 'sk': '0', 'cb': MONEY, 'pend_u': MONEY,
               'conf_u': MONEY, 'rate': RATE2, 'net': MONEY, 'tax': MONEY, 'recv': MONEY, 'inv': MONEY, 'bal': MONEY, 'nact': GEN}
        put(ws, r, C, f, JS_HIDDEN, fm2)
    finish(ws, C, JS_HIDDEN, C['tip'], JS1, last)
    print_to_last(ws, [C['con'], C['month']], C['err'], last, JS1)
    dv(ws, '=L_合同', f'{C["con"]}{R0}:{C["con"]}{JS1}', warn=True)
    dv(ws, ','.join(ST_NAMES), f'{C["status"]}{R0}:{C["status"]}{JS1}')
    cf_remind(ws, f'{C["nact"]}{R0}:{C["nact"]}{JS1}', f'AND(${C["ok"]}{R0}=1,N(${C["nact"]}{R0})=0)')


# ===================================================================== 推广活动
def build_hd(ws):
    C = HDc
    last = list_sheet(ws, HD_SPEC, C, HD_INPUT, HD_HIDDEN, HD1, f'{CO} · 推广活动（合规台账：学术会议、科室会、拜访、调研、培训……）',
                      '每做一次推广活动登一行：活动编号（自己编，例如 HD2601-001；成本登记、资金台帐的费用填这个编号就挂到这次活动）、日期、合同号、'
                      '产品、区域、活动类型、主题、地点／医院科室、参加人数、负责人。右边四栏是留下的资料（签到表、照片、纪要／报告、费用发票），'
                      '有了填「有」。每种活动要哪些资料在【基础资料】活动类型设，缺了「缺的资料」会列出来（橙色提醒）。'
                      '活动费用＝成本登记、资金台帐挂了这个编号的费用；按活动计费的合同，右边算这次活动的服务费。'
                      '税务检查会看服务费有没有真实的推广活动、资料和费用发票，这张表就是给这个准备的。',
                      {'no': 14, 'date': 16, 'con': 14, 'cus': 14, 'prod': 14, 'region': 10, 'atype': 10, 'topic': 22, 'place': 18,
                       'people': 8, 'owner': 9, 'e1': 7, 'e2': 7, 'e3': 10, 'e4': 8, 'note': 14, 'cost': 12, 'fee': 11, 'miss': 18, 'tip': 40},
                      'C4', TAB_ORANGE, note_h=78, fmts={'date': DATE_CN, 'people': GEN})
    for r in range(R0, HD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        du, ck, ai, ri, ok = c('date_u'), c('ck'), c('ai'), c('ri'), c('ok')
        need = lambda n_: f'INDEX({n_},{ai})'
        h1, h2, h3, h4 = (yes(c(k)) for k in ('e1', 'e2', 'e3', 'e4'))
        miss_txt = (f'IF(AND({need("要签到表")}=1,{h1}=0),"签到表 ","")&IF(AND({need("要照片")}=1,{h2}=0),"照片 ","")'
                    f'&IF(AND({need("要纪要")}=1,{h3}=0),"纪要／报告 ","")&IF(AND({need("要发票")}=1,{h4}=0),"费用发票 ","")')
        lk = lambda pre: f'IF({du}=0,0,{best("费率键", pre, du)})'
        f = {
            'key': f'=IF({tr(c("no"))}="","#行"&ROW(),{key_of(c("no"))})',
            'first': f'=IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${HD1},0)={i},1,0)',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'mi': f'=IF({du}=0,0,{mi_of(du)})',
            'ckey': '=' + key_of(c('con')),
            'ckr': f'={pos(c("ckey"), "合同键")}',
            'ck': f'=IF({c("ckr")}=0,0,IF(INDEX(合同有效,{c("ckr")})=1,{c("ckr")},0))',
            'cus': f'=IF({c("ckr")}=0,"",INDEX(合同委托方,{c("ckr")})&"")',
            'cus_i': f'=IF({ck}=0,0,INDEX(合同委托方序,{ck}))',
            'pi': '=' + idx(c('prod'), '产品'),
            'ri': '=' + idx(c('region'), '区域'),
            'ai': '=' + idx(c('atype'), '活动类型'),
            'b1': f'=IF(OR({ck}=0,{ai}=0,{ri}=0),0,{lk(prefix(ck, f"{SLOT_ACT}+{ai}", ri))})',
            'b0': f'=IF(OR({ck}=0,{ai}=0),0,{lk(prefix(ck, f"{SLOT_ACT}+{ai}", 0))})',
            'frow': f'=IF({c("b1")}>0,MATCH({c("b1")},费率键,0),IF({c("b0")}>0,MATCH({c("b0")},费率键,0),0))',
            'ok': f'=IF(AND({du}>=开账日,{ck}>0,{ai}>0,{c("first")}=1),1,0)',
            'fee_u': f'=IF(AND({ok}=1,{c("frow")}>0),INDEX(费率单价,{c("frow")}),0)',
            'fee': f'=IF(OR({ok}=0,{c("frow")}=0),"",{c("fee_u")})',
            'cost': f'=IF({ok}=0,"",ROUND(SUMIFS(成本金额,成本活动行,{i})+SUMIFS(资金损益,资金活动行,{i}),2))',
            'nmiss': (f'=IF(OR({ok}=0,{ai}=0),0,{need("要签到表")}*(1-{h1})+{need("要照片")}*(1-{h2})+{need("要纪要")}*(1-{h3})'
                      f'+{need("要发票")}*(1-{h4}))'),
            'miss': f'=IF(N({c("nmiss")})=0,"",SUBSTITUTE(TRIM({miss_txt})," ","、"))',
        }
        checks = datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{c("first")}=0', '活动编号重复（只认第一个）'),
            (f'{tr(c("con"))}=""', '没填合同号'),
            (f'{c("ckr")}=0', '合同号在【服务合同】里找不到'),
            (f'{ck}=0', '合同那一行有问题（看【服务合同】的提示）'),
            (f'{tr(c("atype"))}=""', '没选活动类型'),
            (f'{ai}=0', '活动类型不在【基础资料】的活动类型表'),
            (nonnum(c('people')), '参加人数要填数字'),
            (f'AND({tr(c("prod"))}<>"",{c("pi")}=0)', '注意：产品不在【产品】表'),
            (f'AND({tr(c("region"))}<>"",{ri}=0)', '注意：区域不在【基础资料】的区域表'),
            (f'OR({du}<INDEX(合同起,{ck}),{du}>INDEX(合同止,{ck}))', '注意：日期不在合同的服务期内'),
            (f'N({c("nmiss")})>0', '注意：资料不全（看「缺的资料」）'),
            (f'AND({need("要发票")}=1,N({c("cost")})=0)', '注意：这次活动没有挂费用（成本登记、资金台帐的「活动编号」填这个编号）'),
            (f'{tr(c("no"))}=""', '（没有活动编号：费用挂不到这次活动上）'),
        ]
        f['tip'] = codechain(checks, empty_if=(f'AND({tr(c("no"))}="",{tr(c("date"))}="",{tr(c("con"))}="",{tr(c("atype"))}="",'
                                               f'{tr(c("topic"))}="")'))
        f['err'] = err_flag(c('tip'))
        fm2 = {'key': None, 'ckey': None, 'cus': None, 'date_u': DATE, 'b1': '0', 'b0': '0', 'fee_u': MONEY, 'fee': MONEY,
               'cost': MONEY, 'miss': None}
        put(ws, r, C, f, HD_HIDDEN, fm2)
    for k in ('e1', 'e2', 'e3', 'e4'):
        for r in range(R0, HD1 + 1):
            ws[f'{C[k]}{r}'].alignment = Alignment(horizontal='center', vertical='center')
    finish(ws, C, HD_HIDDEN, C['tip'], HD1, last)
    print_to_last(ws, [C['no'], C['date'], C['con'], C['atype']], C['err'], last, HD1)
    dv(ws, '=L_合同', f'{C["con"]}{R0}:{C["con"]}{HD1}', warn=True)
    dv(ws, '=L_产品', f'{C["prod"]}{R0}:{C["prod"]}{HD1}', warn=True)
    dv(ws, '=L_区域', f'{C["region"]}{R0}:{C["region"]}{HD1}', warn=True)
    dv(ws, '=L_活动类型', f'{C["atype"]}{R0}:{C["atype"]}{HD1}', warn=True)
    dv(ws, '有,无', f'{C["e1"]}{R0}:{C["e4"]}{HD1}', stop=False)
    cf_remind(ws, f'{C["miss"]}{R0}:{C["miss"]}{HD1}', f'${C["miss"]}{R0}<>""')


# ===================================================================== 成本登记
def build_cb(ws):
    C = CBc
    last = list_sheet(ws, CB_SPEC, C, CB_INPUT, CB_HIDDEN, CB1, f'{CO} · 成本登记（发生了、还没付的：推广服务费、会议费……记欠供应商的）',
                      '跟供应商（推广服务商、个体户、灵活用工平台、会务酒店……）结算了、还没付钱的费用登一行：日期、供应商、成本类别（【基础资料】'
                      '收支类别里「成本」「费用」类型的）、金额（含税）。是哪个合同的推广费填合同号（成本类别才算到合同；空着＝公共成本），'
                      '是哪次活动的填活动编号（合同号自动带）。记了就算成本、欠供应商的钱；付钱的时候在【资金台帐】填供应商、选「付供应商款」。'
                      '当场就付了的费用不用在这里登，直接在资金台帐记（选成本、费用类别）。要发票空着按供应商。',
                      {'date': 16, 'sup': 16, 'cat': 13, 'con': 14, 'act': 14, 'memo': 24, 'amt': 13, 'need': 8, 'note': 16, 'cus': 14,
                       'item': 12, 'tip': 40},
                      'C4', TAB_BLUE, note_h=78, fmts={'date': DATE_CN, 'amt': MONEY})
    for r in range(R0, CB1 + 1):
        c = lambda k: f'{C[k]}{r}'
        du, ct, ok = c('date_u'), c('ct'), c('ok')
        calc_cell(ws, r, C['con'], f'=IF(AND({c("act_i")}>0,{ct}=3),INDEX(活动合同号,{c("act_i")})&"","")', GEN)
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'item_i': f'=IF({c("cat_i")}=0,0,INDEX(类别项目码,{c("cat_i")}))',
            'akey': '=' + key_of(c('act')),
            'act_i': f'={pos(c("akey"), "活动键")}',
            'key': '=' + key_of(c('con')),
            'ckr': f'={pos(c("key"), "合同键")}',
            'ck': f'=IF(OR({c("ckr")}=0,{ct}<>3),0,IF(INDEX(合同有效,{c("ckr")})=1,{c("ckr")},0))',
            'cus': f'=IF({c("ckr")}=0,"",INDEX(合同委托方,{c("ckr")})&"")',
            'item': f'=IF(OR({ct}=3,{ct}=4),{choose(c("item_i"), ITEMS)},"")',
            'ok': f'=IF(AND({du}>=开账日,{c("sup_i")}>0,OR({ct}=3,{ct}=4),ISNUMBER({c("amt")})),1,0)',
            'amt_u': f'=IF({ok}=1,{c("amt")},0)',
            'need_u': f'=IF({c("sup_i")}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX(供应商要票,{c("sup_i")}))))',
            'due': f'=IF({du}=0,0,EDATE({du},IF({c("sup_i")}=0,默认账期,INDEX(供应商账期,{c("sup_i")}))))',
        }
        ak = c('akey')
        checks = datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账时欠的填在【供应商】期初应付）') + [
            (f'{tr(c("sup"))}=""', '没填供应商'),
            (f'{c("sup_i")}=0', '供应商不在【供应商】表（新供应商先加进去）'),
            (f'{tr(c("cat"))}=""', '没选成本类别'),
            (f'{c("cat_i")}=0', '成本类别不在【基础资料】的收支类别表'),
            (f'AND({ct}<>3,{ct}<>4)', '成本类别要选「成本」或「费用」类型的'),
            (f'{tr(c("amt"))}=""', '没填金额'),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'),
            (f'AND({ak}<>"",{c("act_i")}=0)', '活动编号在【推广活动】里找不到'),
            (f'AND({tr(c("con"))}<>"",{c("ckr")}=0)', '合同号在【服务合同】里找不到'),
            (f'AND({c("ckr")}>0,{ct}=3,{c("ck")}=0)', '合同那一行有问题（看【服务合同】的提示）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND({ct}=4,{tr(c("con"))}<>"")', '注意：费用类别不算合同成本（要算到合同就选成本类别）'),
            (f'AND({c("act_i")}>0,{c("ck")}>0,INDEX(活动合同序,MAX(1,{c("act_i")}))<>{c("ck")})', '注意：合同号跟活动的合同不一样'),
            (f'AND({ct}=3,{tr(c("con"))}="")', '注意：没填合同号（算公共成本，不算到合同）'),
        ]
        f['tip'] = codechain(checks, empty_if=f'AND({tr(c("date"))}="",{tr(c("sup"))}="",{tr(c("cat"))}="",{tr(c("amt"))}="",{ak}="")')
        f['err'] = err_flag(c('tip'))
        fm2 = {'date_u': DATE, 'akey': None, 'key': None, 'cus': None, 'item': None, 'amt_u': MONEY, 'due': DATE}
        put(ws, r, C, f, CB_HIDDEN, fm2)
    finish(ws, C, CB_HIDDEN, C['tip'], CB1, last)
    print_to_last(ws, [C['date'], C['sup'], C['amt']], C['err'], last, CB1)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{CB1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{CB1}', warn=True)
    dv(ws, '=L_合同', f'{C["con"]}{R0}:{C["con"]}{CB1}', warn=True)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{CB1}')


# ===================================================================== 佣金提成
def build_tc(ws):
    C = TCc
    last = list_sheet(ws, TC_SPEC, C, TC_INPUT, TC_HIDDEN, TC1, f'{CO} · 佣金提成（员工的提成：填合同号的算那个合同的成本）',
                      '一笔提成一行：月份（跟哪个月的工资发，填那个月任何一天）、员工、合同号。计提基数（淡绿）＝这个合同这个月的确认金额（含税），'
                      '金额（淡绿）＝基数×比例，不一样就直接改。【工资表】这个人这个月的「提成佣金」自动加这里的；工资表没有他的，提成单独记欠他的钱。'
                      '提成都算营业成本（提成佣金），填了合同号的算到那个合同的利润里。外面推广商、个体户的推广费不是提成，记【成本登记】。',
                      {'month': 11, 'emp': 9, 'con': 14, 'base': 14, 'rate': 8, 'amt': 12, 'note': 22, 'cus': 14, 'tip': 36},
                      'C4', TAB_GREEN, note_h=64, hdr_h=58, fmts={'month': MONTH_CN, 'rate': RATE2})
    for r in range(R0, TC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ck, mi, ok = c('ck'), c('mi'), c('ok')
        calc_cell(ws, r, C['base'], f'=IF(OR({ck}=0,{mi}=0),"",SUMIFS(结算金额,结算合同序,{ck},结算月序,{mi}))', MONEY)
        rt = c('rate')
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("base")}),ISNUMBER({rt})),ROUND({c("base")}*IF({rt}>=1,{rt}/100,{rt}),2),"")',
                  MONEY)
        f = {
            'mu': f'=IF(ISNUMBER({c("month")}),EOMONTH({c("month")},0),0)',
            'mi': f'=IF({c("mu")}=0,0,{mi_of(c("mu"))})',
            'emp_i': '=' + idx(c('emp'), '员工'),
            'key': '=' + key_of(c('con')),
            'ckr': f'={pos(c("key"), "合同键")}',
            'ck': f'=IF({c("ckr")}=0,0,IF(INDEX(合同有效,{c("ckr")})=1,{c("ckr")},0))',
            'cus': f'=IF({c("ckr")}=0,"",INDEX(合同委托方,{c("ckr")})&"")',
            'ok': f'=IF(AND({c("mu")}>=开账日,{c("emp_i")}>0,ISNUMBER({c("amt")}),OR({tr(c("con"))}="",{ck}>0)),1,0)',
            'amt_u': f'=IF({ok}=1,ROUND({c("amt")},2),0)',
            'inpay': f'=IF({ok}=0,0,IF(COUNTIFS(工资员工序,{c("emp_i")},工资月序,{mi},工资有效,1)>0,1,0))',
        }
        f['tip'] = codechain([
            (optdate(c('month')), '月份不对（填那个月的任何一天）'),
            (f'{c("mu")}=0', '没填月份'),
            (f'{c("mu")}<开账日', '（开账以前月份的不算：开账时还欠的提成填在【基础资料】期初应付职工薪酬）'),
            (f'{tr(c("emp"))}=""', '缺员工'),
            (f'{c("emp_i")}=0', '员工不在【员工】表（这一行没算）'),
            (f'AND({tr(c("con"))}<>"",{c("ckr")}=0)', '合同号在【服务合同】里找不到（这一行没算）'),
            (f'AND({tr(c("con"))}<>"",{ck}=0)', '合同那一行有问题（这一行没算）'),
            (f'OR({nonnum(c("base"))},{nonnum(rt)})', '基数、比例要填数字'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填比例，或者直接填金额）'),
            (f'{tr(c("con"))}=""', '注意：没填合同号（算公共的提成，不算到合同）'),
            (f'{c("inpay")}=0', '（这个月【工资表】没有他：提成单独记欠他的钱）'),
        ], empty_if=f'AND({tr(c("month"))}="",{tr(c("emp"))}="",{tr(c("con"))}="",{tr(rt)}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, TC_HIDDEN, {'mu': DATE, 'key': None, 'cus': None, 'amt_u': MONEY})
    finish(ws, C, TC_HIDDEN, C['tip'], TC1, last)
    print_to_last(ws, [C['month'], C['emp']], C['err'], last, TC1)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{TC1}', warn=True)
    dv(ws, '=L_合同', f'{C["con"]}{R0}:{C["con"]}{TC1}', warn=True)


# ===================================================================== 工资表
def build_gz(ws):
    C = GZc
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT, GZ_HIDDEN, GZ1, f'{CO} · 工资表（一个人一个月一行）',
                      '每个月每个人一行：工资月份（填那个月任何一天）、姓名；基本工资（淡绿）带【员工】的，这个月不一样就直接改；提成佣金自动加'
                      '【佣金提成】这个人这个月的。应发＝基本工资＋绩效奖金＋补贴＋提成佣金，实发＝应发－个人社保公积金－个税。'
                      '月底记欠员工的实发工资（发的时候在【资金台帐】选「发工资」），扣下来的社保公积金、个税和公司交的社保公积金记代扣代缴'
                      '（交的时候选「缴社保公积金个税」）。工资（不含提成）＋公司社保公积金按员工的「工资计入」算营业成本、销售费用或管理费用。',
                      {'month': 11, 'emp': 9, 'dept': 15, 'base': 11, 'perf': 11, 'allow': 10, 'comm': 12, 'gross': 12, 'soc_p': 12,
                       'tax': 10, 'net': 12, 'soc_c': 12, 'note': 18, 'tip': 34},
                      'C4', TAB_GREEN, note_h=64, hdr_h=58,
                      fmts={'month': MONTH_CN, 'perf': MONEY, 'allow': MONEY, 'soc_p': MONEY, 'tax': MONEY, 'soc_c': MONEY})
    for r in range(R0, GZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ei, mi, ok = c('emp_i'), c('mi'), c('ok')
        calc_cell(ws, r, C['base'], f'=IF({ei}=0,"",IF(N(INDEX(员工基本工资,{ei}))=0,"",INDEX(员工基本工资,{ei})))', MONEY)
        above = ('TRUE' if r == R0 else
                 f'COUNTIFS(${C["emp_i"]}${R0}:{C["emp_i"]}{r - 1},{ei},${C["mi"]}${R0}:{C["mi"]}{r - 1},{mi})=0')
        money = ['base', 'perf', 'allow', 'soc_p', 'tax', 'soc_c']
        f = {
            'mu': f'=IF(ISNUMBER({c("month")}),EOMONTH({c("month")},0),0)',
            'mi': f'=IF({c("mu")}=0,0,{mi_of(c("mu"))})',
            'emp_i': '=' + idx(c('emp'), '员工'),
            'dept': f'=IF({ei}=0,"",INDEX(员工部门,{ei})&"")',
            'line_i': f'=IF({ei}=0,3,INDEX(员工计入码,{ei}))',
            'comm': f'=IF(OR({ei}=0,{mi}=0),"",SUMIFS(佣金金额,佣金员工序,{ei},佣金月序,{mi}))',
            'gross': f'=IF({ei}=0,"",ROUND(N({c("base")})+N({c("perf")})+N({c("allow")})+N({c("comm")}),2))',
            'net': f'=IF({ei}=0,"",ROUND(N({c("gross")})-N({c("soc_p")})-N({c("tax")}),2))',
            'ok': f'=IF(AND({c("mu")}>=开账日,{ei}>0,{above}),1,0)',
            'cost': f'=IF({ok}=1,ROUND(N({c("gross")})-N({c("comm")})+N({c("soc_c")}),2),0)',
            'wh': f'=IF({ok}=1,ROUND(N({c("soc_p")})+N({c("tax")})+N({c("soc_c")}),2),0)',
        }
        f['tip'] = codechain([
            (optdate(c('month')), '工资月份不对（填那个月的任何一天）'),
            (f'{c("mu")}=0', '没填工资月份'),
            (f'{c("mu")}<开账日', '（开账以前月份的不算：开账时还欠的工资填在【基础资料】期初应付职工薪酬）'),
            (f'{tr(c("emp"))}=""', '缺姓名'),
            (f'{ei}=0', '姓名不在【员工】表'),
            (f'NOT({above})', '这个人这个月上面已经有一行（只算上面那行）'),
            ('OR(' + ','.join(nonnum(c(k)) for k in money) + ')', '金额要填数字'),
            (f'N({c("net")})<0', '注意：实发是负数'),
        ], empty_if=f'AND({tr(c("month"))}="",{tr(c("emp"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GZ_HIDDEN, {'comm': MONEY, 'gross': MONEY, 'net': MONEY, 'mu': DATE, 'cost': MONEY, 'wh': MONEY, 'dept': None})
    finish(ws, C, GZ_HIDDEN, C['tip'], GZ1, last)
    print_to_last(ws, [C['month'], C['emp']], C['err'], last, GZ1)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{GZ1}', warn=True)
