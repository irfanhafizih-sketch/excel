"""A088 entry book: 合同台账 (one row per contract: site, 挂靠单位, 业主, retentions, opening amounts; right side = progress,
retentions, invoiced, received, owed as of 截止), 往来单位 (业主, 供应商, 班组, 个人, 其他: payables, 往来款, loans, invoices) and 借款
(optional loan list with due dates)."""
from ebase088 import *
from calc088 import esc, tr, idx, mkey, midx, pct, rate_of, code_of

UPTO = lambda rg: f'{rg},"<="&截止'


# ===================================================================== 合同台账
def build_ht(ws):
    C = HTc
    last = list_sheet(ws, HT_SPEC, C, HT_INPUT, HT_HIDDEN, HT1, f'{CO} · 合同台账（一份合同一行：工地、挂靠单位、业主）',
                      '一个工地可以有好几份合同，分别挂靠不同的公司：每份合同一行，填工地、合同简称（各表都选它，不能重复，例如 泉惠001）、挂靠单位（签约单位）。'
                      '业主（淡绿）＝工地的甲方，不一样就改。增值税率、管理费率（淡绿）＝挂靠单位的，这份合同不一样就改。暂扣保证金的比例填这份合同约定的'
                      '（产值确认时自动按比例算暂扣）；质保期（月）填了，竣工验收日期＋质保期一到，暂扣的保证金自动算到期（应收），提前退的在【往来调整】记「保证金释放」。'
                      '开账以前签的合同，填开账时累计确认产值、还没退的暂扣保证金、已开票、已收。右边灰格是到截止日期的（自动）：应收进度款＝确认产值－扣款－暂扣，'
                      '欠款按进度＝应收进度款－已收，按开票＝已开票－已收（已收含业主代付的农民工资）。',
                      {'site': 12, 'no': 24, 'name': 14, 'cname': 22, 'owner': 14, 'host': 14, 'sdate': 13, 'amt': 14, 'samt': 14,
                       'vat': 8, 'gl': 8, 'r1': 8, 'r2': 8, 'r3': 8, 'r4': 9, 'wm': 6, 'due': 13, 'acc': 13, 'accb': 8, 'setb': 8,
                       'q0': 13, 't0': 12, 'i0': 13, 'rc0': 13, 'note': 18, 'qv': 14, 'ret': 13, 'arp': 14, 'inv': 14, 'rcv': 14,
                       'owe_p': 13, 'owe_i': 13, 'rni': 12, 'ratio': 8, 'remind': 26, 'state': 9, 'tip': 36},
                      'D4', TAB_GRAY, note_h=92, hdr_h=60,
                      fmts={'no': '@', 'name': '@', 'sdate': DATE_CN, 'amt': MONEY, 'samt': MONEY, 'r1': PCT2, 'r2': PCT2, 'r3': PCT2,
                            'r4': PCT2, 'due': DATE_CN, 'acc': DATE_CN, 'q0': MONEY, 't0': MONEY, 'i0': MONEY, 'rc0': MONEY})
    cz = lambda k: rng(CZ, CZc[k], R0, CZ1)
    xx = lambda k: rng(XX, XXc[k], R0, XX1)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    wt = lambda k: rng(WT, WTc[k], R0, WT1)
    for r in range(R0, HT1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = 'OR(' + ','.join(f'{tr(c(k))}<>""' for k in ('site', 'no', 'name', 'host')) + ')'
        calc_cell(ws, r, C['owner'], f'=IF(AND({used},{c("site_i")}>0),INDEX(工地甲方,MAX(1,{c("site_i")}))&"","")', GEN)
        calc_cell(ws, r, C['vat'], f'=IF({c("host_i")}>0,INDEX(挂靠税率,{c("host_i")}),"")', PCT2)
        calc_cell(ws, r, C['gl'], f'=IF({c("host_i")}>0,INDEX(挂靠管理费率,{c("host_i")}),"")', PCT2)
        key, first = c('key'), c('first')
        f = {
            'key': '=' + mkey(c('name')),
            'first': f'=IF({key}="",0,IF(MATCH({esc(key)},${C["key"]}${R0}:${C["key"]}${HT1},0)={i},1,0))',
            'site_i': '=' + idx(c('site'), '工地'),
            'own_i': '=' + idx(c('owner'), '往来单位'),
            'host_i': '=' + idx(c('host'), '挂靠单位'),
            'vat_u': f'=IF(ISNUMBER({rate_of(c("vat"))}),{rate_of(c("vat"))},0)',
            'gl_u': f'={pct(c("gl"))}',
            'rel': f'=IF(AND(ISNUMBER({c("acc")}),ISNUMBER({c("wm")})),IF({c("wm")}>0,EDATE(INT({c("acc")}),{c("wm")}),0),0)',
            'oh': f'=IF(AND({first}=1,{c("own_i")}>0,{c("host_i")}>0),{c("own_i")}*100+{c("host_i")},0)',
            'ohn': f'=IF({c("oh")}=0,0,COUNTIF(${C["oh"]}${R0}:${C["oh"]}${HT1},{c("oh")}))',
            'on': f'=IF(AND({first}=1,{c("own_i")}>0),COUNTIFS(${C["own_i"]}${R0}:${C["own_i"]}${HT1},{c("own_i")},${C["first"]}${R0}:${C["first"]}${HT1},1),0)',
            'xq': f'=IF({first}=0,0,SUMIFS({cz("x_u")},{cz("c_i")},{i},{UPTO(cz("date_u"))}))',
            'wo': f'=IF({first}=0,0,SUMIFS({wt("e_wo")},{wt("c_i")},{i},{UPTO(wt("date_u"))}))',
            'len': f'=LEN({tr(c("name"))})',
            'samt_u': f'=IF(ISNUMBER({c("samt")}),{c("samt")},-1)',
            'acc_u': f'=IF(ISNUMBER({c("acc")}),INT({c("acc")}),0)',
            'due_u': f'=IF(ISNUMBER({c("due")}),INT({c("due")}),0)',
            'accb_u': f'=IF({tr(c("accb"))}="是",1,0)',
            'setb_u': f'=IF({tr(c("setb"))}="是",1,0)',
        }
        for k in ('1', '2', '3', '4'):
            f['rp' + k] = f'={pct(c("r" + k))}'
        g = lambda body: f'=IF({first}=0,"",{body})'
        tret = (f'ROUND(MAX(0,N({c("t0")})+SUMIFS({cz("t_u")},{cz("c_i")},{i},{UPTO(cz("date_u"))})'
                f'-SUMIFS({wt("e_rel")},{wt("c_i")},{i},{UPTO(wt("date_u"))})),2)')
        f.update({
            'qv': g(f'ROUND(N({c("q0")})+SUMIFS({cz("q_u")},{cz("c_i")},{i},{UPTO(cz("date_u"))}),2)'),
            'ret': g(f'IF(AND({c("rel")}>0,{c("rel")}<=截止),0,{tret})'),
            'arp': g(f'ROUND({c("qv")}-{c("xq")}-{c("ret")},2)'),
            'inv': g(f'ROUND(N({c("i0")})+SUMIFS({xx("total")},{xx("c_i")},{i},{xx("use")},1,{UPTO(xx("date_u"))}),2)'),
            'rcv': g(f'ROUND(N({c("rc0")})+SUMIFS({zj("net")},{zj("cls")},1,{zj("c_i")},{i},{UPTO(zj("date_u"))})'
                     f'+SUMIFS({wt("e_rcv")},{wt("c_i")},{i},{UPTO(wt("date_u"))}),2)'),
            'owe_p': g(f'ROUND({c("arp")}-{c("rcv")}-{c("wo")},2)'),
            'owe_i': g(f'ROUND({c("inv")}-{c("rcv")}-{c("wo")},2)'),
            'rni': g(f'ROUND(MAX(0,{c("rcv")}-{c("inv")}),2)'),
        })
        basev = f'IF(ISNUMBER({c("samt")}),{c("samt")},N({c("amt")}))'
        f['ratio'] = g(f'IF({basev}>0,{c("rcv")}/{basev},"")')
        owe = f'MAX({c("owe_p")},{c("owe_i")})'
        due = c('due')
        p1 = (f'IF(AND(ISNUMBER({due}),{owe}>0.005),IF(截止>INT({due}),"已过截止日"&(截止-INT({due}))&"天",'
              f'IF(INT({due})-截止<=提醒天数,"还有"&(INT({due})-截止)&"天到截止日","")),"")')
        p2 = f'IF(AND(ISNUMBER({c("acc")}),{tr(c("accb"))}<>"是"),"竣工验收表没领回","")'
        p3 = f'IF(AND(ISNUMBER({c("samt")}),{tr(c("setb"))}<>"是"),"结算书没领回","")'
        p4 = (f'IF(AND({c("rel")}>截止,{c("rel")}-截止<=提醒天数,N({c("ret")})>0.005),"保证金"&TEXT({c("rel")},"yyyy-m-d")&"到期","")')
        parts = '&'.join(f'IF({p}="","","；"&{p})' for p in (p1, p2, p3, p4))
        f['remind'] = g(f'MID({parts},2,200)')
        settled = f'ISNUMBER({c("samt")})'
        f['state'] = g(f'IF(AND({settled},{c("rcv")}+{c("wo")}>={c("samt")}-0.005),"已收齐",IF({settled},"已结算",IF(ISNUMBER({c("acc")}),"已竣工",'
                       f'IF(OR(N({c("qv")})<>0,N({c("inv")})<>0,N({c("rcv")})<>0),"施工中","未开工"))))')
        nums = [c(k) for k in ('amt', 'samt', 'r1', 'r2', 'r3', 'r4', 'wm', 'q0', 't0', 'i0', 'rc0')]
        dates = [c(k) for k in ('sdate', 'due', 'acc')]
        yn = lambda k: f'AND({tr(c(k))}<>"",{tr(c(k))}<>"是",{tr(c(k))}<>"否")'
        f['tip'] = codechain([
            (f'{tr(c("name"))}=""', '合同简称没填（各表都选它）'),
            (f'{first}=0', '合同简称重复（只认第一个）'),
            (f'{tr(c("site"))}=""', '工地没填'),
            (f'{c("site_i")}=0', '工地不在【工地】表'),
            (f'{tr(c("host"))}=""', '挂靠单位没填'),
            (f'{c("host_i")}=0', '挂靠单位不在【挂靠单位】表'),
            (f'AND({tr(c("owner"))}<>"",{c("own_i")}=0)', '业主不在【往来单位】表（收款、发票对不上合同）'),
            ('OR(' + ','.join(f'AND({tr(x)}<>"",NOT(ISNUMBER({x})))' for x in nums) + ')', '金额、比例、月数要填数字'),
            ('OR(' + ','.join(f'AND({tr(x)}<>"",NOT(ISNUMBER({x})))' for x in dates) + ')', '日期不对（要填真的日期）'),
            (f'AND({tr(c("vat"))}<>"",NOT(ISNUMBER({rate_of(c("vat"))})))', '增值税率要填数字（9% 这样）'),
            (f'OR({yn("accb")},{yn("setb")})', '领回了吗 填 是 或 否'),
            (f'{tr(c("owner"))}=""', '注意：业主没填（收款、发票要手选合同）'),
            (f'INDEX(往来单位类型码,MAX(1,{c("own_i")}))<>1', '注意：业主在【往来单位】的类型不是业主'),
            (f'AND(ISNUMBER({c("sdate")}),{c("sdate")}<开账日,{tr(c("q0"))}="",{tr(c("i0"))}="",{tr(c("rc0"))}="")',
             '注意：开账以前签的合同，开账时的累计确认产值、已开票、已收要填'),
            (f'AND(ISNUMBER({c("ratio")}),N({c("ratio")})>1.0001)', '注意：收的比合同（结算）金额多'),
            (f'AND(ISNUMBER({c("acc")}),N({c("wm")})=0,N({c("ret")})>0.005)', '注意：竣工了还有暂扣的保证金，质保期没填（不会自动到期）'),
        ], empty_if=f'AND({",".join(f"{tr(c(k))}=" + chr(34) * 2 for k in HT_INPUT)})')
        put(ws, r, C, f, HT_HIDDEN, {'key': None, 'vat_u': PCT2, 'gl_u': PCT2, 'rp1': PCT2, 'rp2': PCT2, 'rp3': PCT2, 'rp4': PCT2,
                                    'rel': DATE, 'acc_u': DATE, 'due_u': DATE, 'samt_u': MONEY, 'xq': MONEY, 'wo': MONEY, 'qv': MONEY, 'ret': MONEY, 'arp': MONEY, 'inv': MONEY,
                                    'rcv': MONEY, 'owe_p': MONEY, 'owe_i': MONEY, 'rni': MONEY, 'ratio': PCT, 'remind': None, 'state': None})
    finish(ws, C, HT_HIDDEN, C['tip'], HT1, last)
    print_to_last(ws, [C['site'], C['name'], C['host']], C['len'], last, HT1)
    dv(ws, '=L_工地', f'{C["site"]}{R0}:{C["site"]}{HT1}', warn=True)
    dv(ws, '=L_挂靠单位', f'{C["host"]}{R0}:{C["host"]}{HT1}', warn=True)
    dv(ws, '=L_往来单位', f'{C["owner"]}{R0}:{C["owner"]}{HT1}', warn=True)
    dv(ws, YESNO, f'{C["accb"]}{R0}:{C["accb"]}{HT1}')
    dv(ws, YESNO, f'{C["setb"]}{R0}:{C["setb"]}{HT1}')
    cf_remind(ws, f'{C["remind"]}{R0}:{C["remind"]}{HT1}', f'LEN(${C["remind"]}{R0})>0')


# ===================================================================== 往来单位
def build_dw(ws):
    C = DWc
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（业主、供应商、班组、个人）',
                      '跟我们有钱、有账来往的单位和人一行一个：业主（发包方）、供应商（材料、设备租赁、油料……）、班组（劳务、工人）、个人（借钱、备用金的人）、其他。'
                      '挂靠单位不填在这里（在【挂靠单位】表）。开票名称＝发票上的全称：贴进来的发票按名称对单位。默认工地、默认成本分类填了，应付登记、资金台帐会自动带。'
                      '要发票：不要的选「不要」（空着＝【基础资料】的默认）。期初填开账那天的：欠他的应付（预付填负数）、往来款（押金等，对方欠我们为正）、'
                      '借款（借给他的为正、他借给我们的填负数）、已付钱还没收到的发票（期初未收票）。右边灰格是到截止日期的（自动）。',
                      {'name': 18, 'typ': 9, 'inv_name': 26, 'site': 12, 'cost': 12, 'need': 8, 'term': 8, 'ap0': 14, 'wl0': 14, 'ln0': 14,
                       'inv0': 12, 'contact': 9, 'phone': 13, 'note': 16, 'ap': 14, 'od': 13, 'wl': 13, 'ln': 13, 'ninv': 13, 'pni': 13,
                       'tip': 36},
                      'B4', TAB_GRAY, note_h=78, hdr_h=60, fmts={'ap0': MONEY, 'wl0': MONEY, 'ln0': MONEY, 'inv0': MONEY})
    yf = lambda k: rng(YF, YFc[k], R0, YF1)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    wt = lambda k: rng(WT, WTc[k], R0, WT1)
    jx = lambda k: rng(JX, JXc[k], R0, JX1)
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = c('name')
        nd = tr(c('need'))
        paid = (f'(-SUMIFS({zj("net")},{zj("cls")},2,{zj("u_i")},{i},{UPTO(zj("date_u"))})'
                f'-SUMIFS({wt("e_ap")},{wt("u_i")},{i},{UPTO(wt("date_u"))}))')
        billed = lambda d: f'SUMIFS({yf("amt_u")},{yf("u_i")},{i},{yf("date_u")},"<="&{d})'
        invd = f'SUMIFS({jx("total")},{jx("u_i")},{i},{jx("use")},1,{UPTO(jx("date_u"))})'
        g = lambda body: f'=IF({tr(n)}="","",{body})'
        f = {
            'nm_u': f'=IF({tr(n)}="","",IF({tr(c("inv_name"))}="",{tr(n)},{tr(c("inv_name"))}))',
            'tc': f'={code_of(c("typ"), UNIT_TYPES)}',
            'site_i': '=' + idx(c('site'), '工地'),
            'cost_i': '=' + idx(c('cost'), '成本分类'),
            'need_u': f'=IF({nd}="要",1,IF({nd}="不要",0,默认要票))',
            'term_u': f'=IF(AND(ISNUMBER({c("term")}),N({c("term")})>=0),{c("term")},默认账期)',
            'len': f'=LEN({tr(n)})',
            'ap': g(f'ROUND(N({c("ap0")})+{billed("截止")}-{paid},2)'),
            'od': g(f'ROUND(MAX(0,MIN(N({c("ap")}),IF(开账日-1+{c("term_u")}<=截止,N({c("ap0")}),0)+{billed("(截止-" + c("term_u") + ")")}-{paid})),2)'),
            'wl': g(f'ROUND(N({c("wl0")})-SUMIFS({zj("net")},{zj("cls")},11,{zj("u_i")},{i},{UPTO(zj("date_u"))})'
                    f'+SUMIFS({wt("e_wl")},{wt("u_i")},{i},{UPTO(wt("date_u"))}),2)'),
            'ln': g(f'ROUND(N({c("ln0")})-SUMIFS({zj("net")},{zj("cls")},">=7",{zj("cls")},"<=10",{zj("u_i")},{i},{UPTO(zj("date_u"))})'
                    f'+SUMIFS({wt("e_ln")},{wt("u_i")},{i},{UPTO(wt("date_u"))}),2)'),
            'ninv': g(f'ROUND(N({c("inv0")})+SUMIFS({yf("amt_u")},{yf("u_i")},{i},{yf("need_u")},1,{UPTO(yf("date_u"))})-{invd},2)'),
            'pni': g(f'IF({c("need_u")}=0,"",ROUND(MAX(0,N({c("inv0")})+{paid}-{invd}),2))'),
        }
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${DW1}'
        f['tip'] = codechain([
            (f'COUNTIF({rr("name")},{esc(tr(n))})>1', '名称重复（只认第一个）'),
            (f'{tr(c("typ"))}=""', '类型没选（业主、供应商、班组、个人、其他）'),
            (f'{c("tc")}=0', '类型只选 业主、供应商、班组、个人、其他'),
            (f'AND({tr(c("site"))}<>"",{c("site_i")}=0)', '默认工地不在【工地】表'),
            (f'AND({tr(c("cost"))}<>"",{c("cost_i")}=0)', '默认成本分类不在【基础资料】的成本分类表'),
            (f'AND({nd}<>"",{nd}<>"要",{nd}<>"不要")', '要发票只填 要 或 不要'),
            (f'AND({tr(c("term"))}<>"",OR(NOT(ISNUMBER({c("term")})),N({c("term")})<0))', '账期填天数（例如 30）'),
            ('OR(' + ','.join(f'AND({tr(c(k))}<>"",NOT(ISNUMBER({c(k)})))' for k in ('ap0', 'wl0', 'ln0', 'inv0')) + ')', '期初要填数字'),
            (wild(n), WILD_NOTE),
            (f'COUNTIF(挂靠单位,{esc(tr(n))})+COUNTIF(账户,{esc(tr(n))})>0', '注意：跟挂靠单位或者资金账户同名（资金台帐的往来单位、账户是两回事）'),
            (f'AND({c("inv_name")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', '注意：开票名称跟别的单位一样（发票只认第一个）'),
            (f'AND({c("inv_name")}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
        ], empty_if=f'{tr(n)}=""')
        put(ws, r, C, f, DW_HIDDEN, {'nm_u': None, 'ap': MONEY, 'od': MONEY, 'wl': MONEY, 'ln': MONEY, 'ninv': MONEY, 'pni': MONEY})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    print_to_last(ws, [C['name']], C['len'], last, DW1)
    dv(ws, ','.join(UNIT_TYPES), f'{C["typ"]}{R0}:{C["typ"]}{DW1}')
    dv(ws, '=L_工地', f'{C["site"]}{R0}:{C["site"]}{DW1}', warn=True)
    dv(ws, '=L_成本分类', f'{C["cost"]}{R0}:{C["cost"]}{DW1}', warn=True)
    dv(ws, NEEDS, f'{C["need"]}{R0}:{C["need"]}{DW1}')
    cf_remind(ws, f'{C["od"]}{R0}:{C["od"]}{DW1}', f'N(${C["od"]}{R0})>0.005')
    cf_remind(ws, f'{C["pni"]}{R0}:{C["pni"]}{DW1}', f'N(${C["pni"]}{R0})>0.005')


# ===================================================================== 借款
def build_jk(ws):
    C = JKc
    last = list_sheet(ws, JK_SPEC, C, JK_INPUT, JK_HIDDEN, JK1, f'{CO} · 借款（一笔借款一行；可以不登，登了到期会提醒）',
                      '借出去、借进来的钱，要按笔追的在这里登一行：借款编号（资金台帐、往来调整的「借款编号」填它）、对方（往来单位）、借出还是借入、日期、约定金额、'
                      '约定还款日。借、还的钱照样在【资金台帐】记（类别选借出款、收回借款、借入款、归还借款，填往来单位和借款编号）；工资抵扣、收不回来的在'
                      '【往来调整】记「借款抵扣」「坏账核销（借款）」。开账以前借的：借款日期填当时的日子、约定金额填开账那天还欠的（往来单位的期初借款也要包括它）。'
                      '不按笔追的借款不用登，按往来单位算余额。',
                      {'no': 12, 'who': 14, 'typ': 8, 'date': 13, 'amt': 13, 'rate': 8, 'due': 13, 'note': 20, 'lent': 13, 'back': 13,
                       'off': 12, 'bal': 13, 'state': 14, 'tip': 36},
                      'C4', TAB_GRAY, note_h=78, hdr_h=44,
                      fmts={'no': '@', 'date': DATE_CN, 'amt': MONEY, 'rate': PCT2, 'due': DATE_CN})
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    wt = lambda k: rng(WT, WTc[k], R0, WT1)
    for r in range(R0, JK1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        key, first, tc = c('key'), c('first'), c('tc')
        zs = lambda cls: f'SUMIFS({zj("net")},{zj("l_i")},{j},{zj("cls")},{cls},{UPTO(zj("date_u"))})'
        pre = f'IF(AND(ISNUMBER({c("date")}),{c("date")}<开账日),N({c("amt")}),0)'
        g = lambda body: f'=IF({first}=0,"",{body})'
        f = {
            'key': '=' + mkey(c('no')),
            'first': f'=IF({key}="",0,IF(MATCH({esc(key)},${C["key"]}${R0}:${C["key"]}${JK1},0)={j},1,0))',
            'u_i': '=' + idx(c('who'), '往来单位'),
            'tc': f'={code_of(c("typ"), LOAN_TYPES)}',
            'due_u': f'=IF(ISNUMBER({c("due")}),INT({c("due")}),0)',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'lent': g(f'ROUND({pre}+IF({tc}=2,{zs(9)},-{zs(7)}),2)'),
            'back': g(f'ROUND(IF({tc}=2,-{zs(10)},{zs(8)}),2)'),
            'off': g(f'ROUND(SUMIFS({wt("X")},{wt("l_i")},{j},{wt("tc")},3,{UPTO(wt("date_u"))})'
                     f'+SUMIFS({wt("X")},{wt("l_i")},{j},{wt("tc")},6,{UPTO(wt("date_u"))}),2)'),
        }
        f['bal'] = g(f'ROUND({c("lent")}-{c("back")}-{c("off")},2)')
        du = c('due_u')
        f['state'] = g(f'IF({c("bal")}<=0.005,IF({c("lent")}>0.005,"已还清","还没借"),IF(AND({du}>0,{du}<截止),"逾期"&(截止-{du})&"天",'
                       f'IF({du}>0,"还有"&({du}-截止)&"天到期","没约定还款日")))')
        f['tip'] = codechain([
            (f'{tr(c("no"))}=""', '借款编号没填'),
            (f'{first}=0', '借款编号重复（只认第一个）'),
            (f'{tr(c("who"))}=""', '对方没填'),
            (f'{c("u_i")}=0', '对方不在【往来单位】表'),
            (f'{tc}=0', '类型只选 借出、借入'),
            ('OR(' + ','.join(f'AND({tr(c(k))}<>"",NOT(ISNUMBER({c(k)})))' for k in ('date', 'amt', 'rate', 'due')) + ')',
             '日期、金额、利率要填数字'),
            (f'AND(ISNUMBER({c("date")}),{c("date")}<开账日)', '注意：开账以前借的（约定金额＝开账那天还欠的，往来单位的期初借款也要包括它）'),
            (f'AND({c("bal")}<-0.005)', '注意：还的比借的多'),
        ], empty_if=f'AND({",".join(f"{tr(c(k))}=" + chr(34) * 2 for k in JK_INPUT)})')
        put(ws, r, C, f, JK_HIDDEN, {'key': None, 'due_u': DATE, 'date_u': DATE, 'lent': MONEY, 'back': MONEY, 'off': MONEY, 'bal': MONEY, 'state': None})
    finish(ws, C, JK_HIDDEN, C['tip'], JK1, last)
    print_to_last(ws, [C['no'], C['who']], C['tc'], last, JK1)
    dv(ws, '=L_往来单位', f'{C["who"]}{R0}:{C["who"]}{JK1}', warn=True)
    dv(ws, ','.join(LOAN_TYPES), f'{C["typ"]}{R0}:{C["typ"]}{JK1}')
    cf_remind(ws, f'{C["state"]}{R0}:{C["state"]}{JK1}', f'LEFT(${C["state"]}{R0},2)="逾期"')
