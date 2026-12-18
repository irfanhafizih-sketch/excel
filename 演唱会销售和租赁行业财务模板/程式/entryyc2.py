"""Entry book light sheets, part 1: 资金台账, 销售单, 租赁单, 采购入库, 库存调整.
Every row has the same formulas (its own row, ranges from the header row HR down to its own row); a row with a red 问题提示 does not
count (资金台账: the money still counts in the account and the row goes to 待查 until it is fixed)."""
from ebaseyc import *


def vidx(kind, x):
    valid = {'账户': '账户有效', '类别': '类别有效', '单位': '单位有效', '员工': '员工有效', '商品': '商品有效'}[kind]
    m = f'MATCH({esc(tr(x))},{kind},0)'
    return f'IF({tr(x)}="",0,IFERROR(IF(INDEX({valid},{m})=1,{m},-1),-1))'


def amt_ok(*cells):
    return 'AND(' + ','.join(f'OR({tr(x)}="",ISNUMBER({x}))' for x in cells) + ')'


def date_rows(sh, du, mi, dcell):
    """the date checks every light sheet starts with"""
    return [(f'AND({tr(dcell)}<>"",{du}=0)', DATE_BAD), (f'{du}=0', '没填日期'), (f'{du}<开账日', '日期在开账以前（不算）'),
            (f'{mi}>{N_MON}', MON_MSG)]


def light_rows(sh):
    return range(R0, PHYS[sh] + 1)


# ===================================================================== 资金台账
def build_zj(ws):
    C = ZJc
    r1 = PHYS[ZJ]
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, r1, f'{CO} · 资金台账（所有账户的收支都记在这里，一笔一行）',
                      '每一笔钱一行：日期、摘要、收支类别、收入或支出（填正数，只填一个）、账户。凭证号、本账户余额自动算（余额＝这个账户记到这一行）。'
                      '收付款、押金、往来款、借款要填往来单位；发工资填员工；费用、收入的板块淡绿＝类别的默认板块（两个板块共同的选公共）。'
                      '内部转账：账户填转出的、支出填金额、对方账户填转进去的（一行记两边）。现场零售收的钱一天一个账户记一行就可以（往来单位填零售客户）。'
                      '要加行：复制一整行带公式的空行，插在要加的地方（插入复制的单元格），或者往下贴；最后留一行空白。',
                      {'date': 11, 'vno': 8, 'memo': 22, 'cat': 13, 'party': 16, 'emp': 8, 'seg': 9, 'acct': 11, 'inc': 12, 'out': 12,
                       'bal': 13, 'peer': 11, 'note': 16, 'tip': 40}, 'D4', TAB_BLUE, note_h=62, hdr_h=58,
                      fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    inputs = [C[k] for k in ZJ_INPUT]
    for r in light_rows(ZJ):
        c = lambda k: f'{C[k]}{r}'
        col = lambda k: f'${C[k]}${HR}:{C[k]}{r}'
        ct, p, e = c('ct'), c('p'), c('e')
        unit_req = 'OR(' + ','.join(f'{ct}={x}' for x in UNIT_CT) + ')'
        plt = f'OR({ct}={CT["费用"]},{ct}={CT["收入"]})'
        calc_cell(ws, r, C['seg'], (f'=IF({plt},IF(TRIM(INDEX(类别默认板块,{c("cat_i")})&"")="","公共",'
                                    f'TRIM(INDEX(类别默认板块,{c("cat_i")})&"")),"")'), GEN)
        sgc = seg_code(c('seg'))
        nums = amt_ok(c('inc'), c('out'))
        amount_ok = f'AND({nums},N({c("inc")})>=0,N({c("out")})>=0,(N({c("inc")})>0)+(N({c("out")})>0)=1)'
        f = {'flag': flag_f(r, inputs),
             'du': f'=IF({c("flag")}=0,0,{dday(c("date"))})',
             'mi': f'=IF({c("du")}=0,0,{mon(c("du"))})',
             'acc_i': f'=IF({c("flag")}=0,0,{vidx("账户", c("acct"))})',
             'acc_t': f'=IF({c("acc_i")}>0,INDEX(账户类型码,{c("acc_i")}),0)',
             'peer_i': f'=IF({c("flag")}=0,0,{vidx("账户", c("peer"))})',
             'cat_i': f'=IF({c("flag")}=0,0,{vidx("类别", c("cat"))})',
             'ct': f'=IF({c("cat_i")}>0,INDEX(类别类型码,{c("cat_i")}),0)',
             'seg_i': f'=IF({plt},IF({sgc}=0,3,{sgc}),0)',
             'plc': f'=IF({c("cat_i")}>0,INDEX(类别利润码,{c("cat_i")}),0)',
             'cfc': f'=IF({c("cat_i")}>0,INDEX(类别现金码,{c("cat_i")}),0)',
             'p': f'=IF({c("flag")}=0,0,{vidx("单位", c("party"))})',
             'e': f'=IF({c("flag")}=0,0,{vidx("员工", c("emp"))})',
             'net': f'=IF({c("flag")}=0,0,N({c("inc")})-N({c("out")}))',
             'ok': (f'=IF(AND({c("du")}>0,{c("du")}>=开账日,{c("mi")}<={N_MON},{c("acc_i")}>0,{amount_ok}),1,0)'),
             'bad': (f'=IF({c("ok")}=0,0,IF(OR({c("cat_i")}<=0,AND({unit_req},{p}<=0),{p}<0,AND({ct}={CT["发工资"]},{e}<=0),{e}<0,'
                     f'AND({ct}={CT["内部转账"]},OR({c("peer_i")}<=0,{c("peer_i")}={c("acc_i")})),AND({plt},{c("seg_i")}<0)),1,0))'),
             'pe': f'=IF(AND({c("ok")}=1,{c("bad")}=0,{ct}={CT["内部转账"]}),{c("peer_i")},0)'}
        f['vno'] = f'=IF({c("ok")}=1,"记-"&TEXT(COUNTIFS({col("mi")},{c("mi")},{col("ok")},1),"000"),"")'
        f['bal'] = (f'=IF({c("ok")}=0,"",N(INDEX(账户期初,{c("acc_i")}))+SUMIFS({col("net")},{col("acc_i")},{c("acc_i")},{col("ok")},1)'
                    f'-SUMIFS({col("net")},{col("pe")},{c("acc_i")}))')
        tp = lambda t: f'INDEX(单位类型码,MAX(1,{p}))'
        f['tip'] = codechain(date_rows(ZJ, c('du'), c('mi'), c('date')) + [
            (f'{tr(c("acct"))}=""', '没填账户'), (f'{c("acc_i")}<0', '账户不在【基础资料】②（或那一行有问题）'),
            (f'AND({tr(c("inc"))}="",{tr(c("out"))}="")', '没填收入或支出'),
            (f'NOT({nums})', '收入、支出要填数字'), (f'OR(N({c("inc")})<0,N({c("out")})<0)', '收入、支出填正数（退款记在另一栏）'),
            (f'AND(N({c("inc")})>0,N({c("out")})>0)', '收入、支出只填一个'), (f'NOT({amount_ok})', '收入、支出是 0'),
            (f'{tr(c("cat"))}=""', '没选收支类别（钱算了，分类先算待查）'),
            (f'{c("cat_i")}<0', '收支类别不在【收支类别】或那一行有问题（钱算了，算待查）'),
            (f'AND({unit_req},{tr(c("party"))}="")', '这个类别要填往来单位（钱算了，算待查）'),
            (f'{p}<0', '往来单位不在【往来单位】或那一行有问题（算待查）'),
            (f'AND({ct}={CT["发工资"]},{tr(c("emp"))}="")', '发工资要填员工（算待查）'),
            (f'{e}<0', '员工不在【员工】或那一行有问题（算待查）'),
            (f'AND({ct}={CT["内部转账"]},{tr(c("peer"))}="")', '内部转账要填对方账户（算待查）'),
            (f'AND({ct}={CT["内部转账"]},{c("peer_i")}<0)', '对方账户不在【基础资料】②（算待查）'),
            (f'AND({ct}={CT["内部转账"]},{c("peer_i")}={c("acc_i")})', '对方账户跟账户一样（算待查）'),
            (f'AND({plt},{c("seg_i")}<0)', '板块只选 ' + '、'.join(SEGS) + '（算待查）'),
            (f'AND({ct}={CT["收款"]},{p}>0,{tp(p)}<>1)', '注意：收款的往来单位不是客户'),
            (f'AND({ct}={CT["押金"]},{p}>0,{tp(p)}<>1)', '注意：押金的往来单位不是客户'),
            (f'AND({ct}={CT["付款"]},{p}>0,{tp(p)}=1)', '注意：付款的往来单位是客户'),
            (f'AND({tr(c("peer"))}<>"",{ct}<>{CT["内部转账"]})', '注意：只有内部转账才用对方账户（这个不算）'),
            (f'AND({tr(c("emp"))}<>"",{ct}<>{CT["发工资"]})', '注意：只有发工资才用员工栏（这个不算）'),
            (f'AND({c("ok")}=1,{c("acc_t")}<>5,N({c("bal")})<-0.005)', '注意：这个账户记到这一行是负数（漏记了收入？）')],
            empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'vno': GEN, 'bal': MONEY, 'tip': GEN, 'net': MONEY})
    finish(ws, C, ZJ_HIDDEN, C['tip'], r1, last)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{r1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{r1}', warn=True)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{r1}', warn=True)
    dv(ws, ','.join(SEGS), f'{C["seg"]}{R0}:{C["seg"]}{r1}')
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{r1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{r1}', warn=True)
    print_to_last(ws, [C['date'], C['cat'], C['inc'], C['out']], C['flag'], last)


# ===================================================================== 销售单
def build_xs(ws):
    C = XSc
    r1 = PHYS[XS]
    last = list_sheet(ws, XS_SPEC, C, XS_INPUT + ['price', 'amt'], XS_HIDDEN, r1, f'{CO} · 销售单（一个商品一行）',
                      '卖出去的货：日期、客户（现场零售空着＝零售客户）、业务员（算业绩、提成）、商品、数量（退货填负数）。单价淡绿＝商品的参考售价、'
                      '金额淡绿＝数量×单价，可以直接改成实际的。单号自动编（XS＋日期＋当天第几笔），可以改。这里只记货和金额（应收），'
                      '收的钱记在【资金台账】（收销售货款，往来单位填这个客户；零售一天一个账户记一行）。成本按这个商品当月的加权平均单价自动算。'
                      '要加行：复制一整行带公式的空行插进去或往下贴，最后留一行空白。',
                      {'date': 11, 'no': 13, 'cust': 14, 'event': 16, 'emp': 9, 'prod': 16, 'qty': 9, 'price': 10, 'amt': 12, 'note': 18,
                       'tip': 40}, 'C4', TAB_BLUE, note_h=62, hdr_h=58, fmts={'date': DATE_CN, 'qty': QTYF})
    inputs = [C[k] for k in XS_INPUT]
    for r in light_rows(XS):
        c = lambda k: f'{C[k]}{r}'
        col = lambda k: f'${C[k]}${HR}:{C[k]}{r}'
        g, p, e = c('g'), c('p'), c('e')
        calc_cell(ws, r, C['no'], (f'=IF(OR({c("flag")}=0,{c("du")}=0),"","XS"&TEXT({c("du")},"yymmdd")&"-"&'
                                   f'TEXT(COUNTIFS({col("du")},{c("du")},{col("flag")},1),"00"))'), GEN)
        calc_cell(ws, r, C['price'], f'=IF({g}>0,IF(ISNUMBER(INDEX(商品售价,{g})),INDEX(商品售价,{g}),""),"")', MONEY)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY)
        f = {'flag': flag_f(r, inputs),
             'du': f'=IF({c("flag")}=0,0,{dday(c("date"))})',
             'mi': f'=IF({c("du")}=0,0,{mon(c("du"))})',
             'p': f'=IF({c("flag")}=0,0,IF({tr(c("cust"))}="",零售客户序,{vidx("单位", c("cust"))}))',
             'e': f'=IF({c("flag")}=0,0,{vidx("员工", c("emp"))})',
             'g': f'=IF({c("flag")}=0,0,{vidx("商品", c("prod"))})',
             'amtu': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
             'ok': (f'=IF(AND({c("du")}>=开账日,{c("mi")}<={N_MON},{p}>0,{e}>=0,{g}>0,ISNUMBER({c("qty")}),N({c("qty")})<>0,'
                    f'ISNUMBER({c("amt")})),1,0)')}
        f['tip'] = codechain(date_rows(XS, c('du'), c('mi'), c('date')) + [
            (f'AND({tr(c("cust"))}<>"",{p}<0)', '客户不在【往来单位】或那一行有问题'),
            (f'{p}<=0', f'【往来单位】要有「{RETAIL}」（客户空着记给它）'),
            (f'{e}<0', '业务员不在【员工】或那一行有问题'),
            (f'{tr(c("prod"))}=""', '没填商品'), (f'{g}<0', '商品不在【商品】或那一行有问题'),
            (f'NOT(ISNUMBER({c("qty")}))', '数量要填数字'), (f'N({c("qty")})=0', '数量是 0'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额（商品没有参考售价的，填单价或金额）'),
            (f'{tr(c("emp"))}=""', '注意：没填业务员（不算业绩、提成）'),
            (f'INDEX(单位类型码,{p})<>1', '注意：客户不是「客户」类型'),
            (f'N({c("qty")})*N({c("amt")})<0', '注意：数量和金额一正一负'),
            (f'N({c("amt")})=0', '注意：金额是 0（送的？）')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, XS_HIDDEN, {'tip': GEN, 'amtu': MONEY})
    finish(ws, C, XS_HIDDEN, C['tip'], r1, last)
    dv(ws, '=L_单位', f'{C["cust"]}{R0}:{C["cust"]}{r1}', warn=True)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{r1}', warn=True)
    dv(ws, '=L_商品', f'{C["prod"]}{R0}:{C["prod"]}{r1}', warn=True)
    print_to_last(ws, [C['date'], C['prod'], C['qty']], C['flag'], last)


# ===================================================================== 租赁单
def build_zl(ws):
    C = ZLc
    r1 = PHYS[ZL]
    last = list_sheet(ws, ZL_SPEC, C, ZL_INPUT + ['price', 'amt', 'rqty', 'lost', 'comp'], ZL_HIDDEN, r1,
                      f'{CO} · 租赁单（一个商品一行）',
                      '租出去的应援棒：出租日期、客户、业务员、商品、数量；租金单价淡绿＝商品的参考租金，租金淡绿＝数量×单价（可以改）。租金算在出租日期那个月。'
                      '还回来填归还日期：归还数量淡绿＝出租数量，损坏丢失淡绿＝出租－归还，赔偿金额淡绿＝损坏丢失×赔偿单价（可以改），赔偿算在归还日期那个月。'
                      '押金：收、退都记在【资金台账】（类型 押金，往来单位填客户），不算收入；从押金里扣的租金、赔偿填「押金抵扣」（冲他的应收）。'
                      '租金、赔偿收的钱记在【资金台账】（收租金）。',
                      {'date': 11, 'no': 13, 'cust': 14, 'event': 16, 'emp': 9, 'prod': 16, 'qty': 8, 'price': 9, 'amt': 11, 'rdate': 11,
                       'rqty': 9, 'lost': 9, 'comp': 11, 'dep': 11, 'state': 19, 'note': 16, 'tip': 40}, 'C4', TAB_BLUE, note_h=62,
                      hdr_h=58, fmts={'date': DATE_CN, 'rdate': DATE_CN, 'qty': QTYF, 'dep': MONEY})
    inputs = [C[k] for k in ZL_INPUT]
    for r in light_rows(ZL):
        c = lambda k: f'{C[k]}{r}'
        col = lambda k: f'${C[k]}${HR}:{C[k]}{r}'
        g, p, e, rdu = c('g'), c('p'), c('e'), c('rdu')
        calc_cell(ws, r, C['no'], (f'=IF(OR({c("flag")}=0,{c("du")}=0),"","ZL"&TEXT({c("du")},"yymmdd")&"-"&'
                                   f'TEXT(COUNTIFS({col("du")},{c("du")},{col("flag")},1),"00"))'), GEN)
        calc_cell(ws, r, C['price'], f'=IF({g}>0,IF(ISNUMBER(INDEX(商品租金,{g})),INDEX(商品租金,{g}),""),"")', MONEY)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY)
        calc_cell(ws, r, C['rqty'], f'=IF({rdu}>0,{c("qty")},"")', QTYF)
        calc_cell(ws, r, C['lost'], f'=IF({rdu}>0,MAX(0,N({c("qty")})-N({c("rqty")})),"")', QTYF)
        calc_cell(ws, r, C['comp'], (f'=IF({rdu}>0,IF(N({c("lost")})>0,ROUND(N({c("lost")})*N(INDEX(商品赔偿,MAX(1,{g}))),2),0),"")'),
                  MONEY)
        qn = amt_ok(c('qty'), c('rqty'), c('lost'), c('comp'), c('dep'))
        ret_ok = (f'OR({rdu}=0,AND(ISNUMBER({c("rqty")}),{c("rq")}>=0,{c("rq")}<=N({c("qty")}),{c("lq")}>=0,'
                  f'{c("rq")}+{c("lq")}<=N({c("qty")})))')
        f = {'flag': flag_f(r, inputs),
             'du': f'=IF({c("flag")}=0,0,{dday(c("date"))})',
             'mi': f'=IF({c("du")}=0,0,{mon(c("du"))})',
             'rdu': f'=IF({c("flag")}=0,0,{dday(c("rdate"))})',
             'mr': f'=IF({rdu}=0,0,{mon(rdu)})',
             'p': f'=IF({c("flag")}=0,0,IF({tr(c("cust"))}="",零售客户序,{vidx("单位", c("cust"))}))',
             'e': f'=IF({c("flag")}=0,0,{vidx("员工", c("emp"))})',
             'g': f'=IF({c("flag")}=0,0,{vidx("商品", c("prod"))})',
             'amtu': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
             'rq': f'=IF({rdu}>0,N({c("rqty")}),0)', 'lq': f'=IF({rdu}>0,N({c("lost")}),0)',
             'compu': f'=IF({rdu}>0,N({c("comp")}),0)', 'depu': f'=IF({rdu}>0,N({c("dep")}),0)',
             'ok': (f'=IF(AND({c("du")}>=开账日,{c("mi")}<={N_MON},{p}>0,{e}>=0,{g}>0,ISNUMBER({c("qty")}),N({c("qty")})>0,'
                    f'ISNUMBER({c("amt")}),N({c("amt")})>=0,{qn},OR({tr(c("rdate"))}="",AND({rdu}>0,{rdu}>={c("du")},{c("mr")}<={N_MON})),'
                    f'{ret_ok},N({c("comp")})>=0,N({c("dep")})>=0,OR({rdu}>0,AND(N({c("comp")})=0,N({c("dep")})=0))),1,0)')}
        f['state'] = (f'=IF({c("ok")}=0,"",IF({rdu}>0,IF({c("lq")}>0,"已归还（有损坏丢失）","已归还"),"未归还"))')
        f['tip'] = codechain(date_rows(ZL, c('du'), c('mi'), c('date')) + [
            (f'AND({tr(c("cust"))}<>"",{p}<0)', '客户不在【往来单位】或那一行有问题'),
            (f'{p}<=0', f'【往来单位】要有「{RETAIL}」（客户空着记给它）'),
            (f'{e}<0', '业务员不在【员工】或那一行有问题'),
            (f'{tr(c("prod"))}=""', '没填商品'), (f'{g}<0', '商品不在【商品】或那一行有问题'),
            (f'NOT({qn})', '数量、金额要填数字'), (f'N({c("qty")})<=0', '数量要大于 0'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有租金（商品没有参考租金的，填租金单价或租金）'),
            (f'N({c("amt")})<0', '租金是负数'),
            (f'AND({tr(c("rdate"))}<>"",{rdu}=0)', '归还日期不对（要填真的日期）'),
            (f'AND({rdu}>0,{rdu}<{c("du")})', '归还日期比出租日期早'), (f'{c("mr")}>{N_MON}', MON_MSG),
            (f'AND({rdu}>0,NOT(ISNUMBER({c("rqty")})))', '归还数量要填数字'),
            (f'AND({rdu}>0,OR({c("rq")}<0,{c("rq")}>N({c("qty")})))', '归还数量要在 0 到出租数量之间'),
            (f'AND({rdu}>0,{c("lq")}<0)', '损坏丢失不能是负数'),
            (f'AND({rdu}>0,{c("rq")}+{c("lq")}>N({c("qty")}))', '归还加损坏丢失比出租的多'),
            (f'OR(N({c("comp")})<0,N({c("dep")})<0)', '赔偿、押金抵扣填正数'),
            (f'AND({rdu}=0,OR(N({c("comp")})<>0,N({c("dep")})<>0))', '填了赔偿或押金抵扣要填归还日期'),
            (f'{tr(c("emp"))}=""', '注意：没填业务员（不算业绩、提成）'),
            (f'INDEX(单位类型码,{p})<>1', '注意：客户不是「客户」类型'),
            (f'AND({rdu}>0,{c("rq")}+{c("lq")}<N({c("qty")}))', '注意：归还加损坏丢失比出租的少'),
            (f'AND({c("lq")}>0,{c("compu")}=0)', '注意：有损坏丢失，赔偿是 0')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZL_HIDDEN, {'tip': GEN, 'state': GEN, 'amtu': MONEY, 'compu': MONEY, 'depu': MONEY})
    finish(ws, C, ZL_HIDDEN, C['tip'], r1, last)
    dv(ws, '=L_单位', f'{C["cust"]}{R0}:{C["cust"]}{r1}', warn=True)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{r1}', warn=True)
    dv(ws, '=L_商品', f'{C["prod"]}{R0}:{C["prod"]}{r1}', warn=True)
    cf_remind(ws, f'{C["state"]}{R0}:{C["state"]}{r1}', f'${C["state"]}{R0}="未归还"')
    print_to_last(ws, [C['date'], C['prod'], C['qty']], C['flag'], last)


# ===================================================================== 采购入库
def build_cg(ws):
    C = CGc
    r1 = PHYS[CG]
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT + ['amt'], CG_HIDDEN, r1, f'{CO} · 采购入库（一个商品一行）',
                      '进的货：日期、供应商、商品、数量（退货填负数）、单价，金额淡绿＝数量×单价（可以改）。记欠供应商的（应付），付钱记在【资金台账】'
                      '（付供应商货款）。拿去出租的应援棒也先进库存，再到【资产登记】登记成租赁用品（来源选库存转入），或者直接在【资产登记】登记购入。'
                      '要加行：复制一整行带公式的空行插进去或往下贴，最后留一行空白。',
                      {'date': 11, 'seq': 6, 'sup': 16, 'prod': 16, 'qty': 9, 'price': 10, 'amt': 12, 'note': 22, 'tip': 40}, 'C4',
                      TAB_BLUE, note_h=50, hdr_h=46, fmts={'date': DATE_CN, 'qty': QTYF, 'price': MONEY})
    inputs = [C[k] for k in CG_INPUT]
    for r in light_rows(CG):
        c = lambda k: f'{C[k]}{r}'
        g, p = c('g'), c('p')
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY)
        f = {'flag': flag_f(r, inputs),
             'seq': f'=IF({c("flag")}=0,"",COUNTIF(${C["flag"]}${HR}:{C["flag"]}{r},1))',
             'du': f'=IF({c("flag")}=0,0,{dday(c("date"))})',
             'mi': f'=IF({c("du")}=0,0,{mon(c("du"))})',
             'p': f'=IF({c("flag")}=0,0,{vidx("单位", c("sup"))})',
             'g': f'=IF({c("flag")}=0,0,{vidx("商品", c("prod"))})',
             'amtu': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
             'ok': (f'=IF(AND({c("du")}>=开账日,{c("mi")}<={N_MON},{p}>0,{g}>0,ISNUMBER({c("qty")}),N({c("qty")})<>0,'
                    f'ISNUMBER({c("amt")})),1,0)')}
        f['tip'] = codechain(date_rows(CG, c('du'), c('mi'), c('date')) + [
            (f'{tr(c("sup"))}=""', '没填供应商'), (f'{p}<0', '供应商不在【往来单位】或那一行有问题'),
            (f'{tr(c("prod"))}=""', '没填商品'), (f'{g}<0', '商品不在【商品】或那一行有问题'),
            (f'NOT(ISNUMBER({c("qty")}))', '数量要填数字'), (f'N({c("qty")})=0', '数量是 0'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填单价或金额）'),
            (f'INDEX(单位类型码,{p})=1', '注意：供应商是「客户」类型'),
            (f'N({c("qty")})*N({c("amt")})<0', '注意：数量和金额一正一负')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CG_HIDDEN, {'tip': GEN, 'seq': INT, 'amtu': MONEY})
    finish(ws, C, CG_HIDDEN, C['tip'], r1, last)
    dv(ws, '=L_单位', f'{C["sup"]}{R0}:{C["sup"]}{r1}', warn=True)
    dv(ws, '=L_商品', f'{C["prod"]}{R0}:{C["prod"]}{r1}', warn=True)
    print_to_last(ws, [C['date'], C['prod'], C['qty']], C['flag'], last)


# ===================================================================== 库存调整
def build_tz(ws):
    C = TZc
    r1 = PHYS[TZ]
    last = list_sheet(ws, TZ_SPEC, C, TZ_INPUT + ['seg'], TZ_HIDDEN, r1, f'{CO} · 库存调整（盘盈盘亏、报损、赠送样品、领用自用）',
                      '库存的数量变了、又不是买卖的：盘盈（多出来的）、盘亏、报损、赠送样品（送给客户、演出方的）、领用自用。数量填正数，金额空着＝按这个'
                      '商品当月的加权平均单价算（盘盈可以填金额）。盘盈盘亏、报损算主营业务成本，赠送样品算销售费用，领用自用算管理费用；板块淡绿：领用自用'
                      '＝公共，其他＝销售。',
                      {'date': 11, 'seq': 6, 'prod': 16, 'kind': 10, 'qty': 9, 'amt': 12, 'seg': 8, 'note': 26, 'tip': 40}, 'C4', TAB_BLUE,
                      note_h=50, hdr_h=46, fmts={'date': DATE_CN, 'qty': QTYF, 'amt': MONEY})
    inputs = [C[k] for k in TZ_INPUT]
    for r in light_rows(TZ):
        c = lambda k: f'{C[k]}{r}'
        g = c('g')
        calc_cell(ws, r, C['seg'], f'=IF({c("flag")}=0,"",IF({c("kind_i")}=5,"公共","销售"))', GEN)
        sgc = seg_code(c('seg'))
        f = {'flag': flag_f(r, inputs),
             'seq': f'=IF({c("flag")}=0,"",COUNTIF(${C["flag"]}${HR}:{C["flag"]}{r},1))',
             'du': f'=IF({c("flag")}=0,0,{dday(c("date"))})',
             'mi': f'=IF({c("du")}=0,0,{mon(c("du"))})',
             'g': f'=IF({c("flag")}=0,0,{vidx("商品", c("prod"))})',
             'kind_i': '=' + code_of(c('kind'), TZ_KINDS),
             'seg_i': f'=IF({sgc}=0,IF({c("kind_i")}=5,3,1),{sgc})',
             'amtx': f'=IF(ISNUMBER({c("amt")}),1,0)',
             'ok': (f'=IF(AND({c("du")}>=开账日,{c("mi")}<={N_MON},{g}>0,{c("kind_i")}>0,ISNUMBER({c("qty")}),N({c("qty")})>0,'
                    f'OR({tr(c("amt"))}="",AND(ISNUMBER({c("amt")}),N({c("amt")})>=0)),{c("seg_i")}>0),1,0)')}
        f['tip'] = codechain(date_rows(TZ, c('du'), c('mi'), c('date')) + [
            (f'{tr(c("prod"))}=""', '没填商品'), (f'{g}<0', '商品不在【商品】或那一行有问题'),
            (f'{c("kind_i")}=0', '没选类型'), (f'{c("kind_i")}<0', '类型只选 ' + '、'.join(TZ_KINDS)),
            (f'NOT(ISNUMBER({c("qty")}))', '数量要填数字'), (f'N({c("qty")})<=0', '数量填正数（类型决定加还是减）'),
            (f'AND({tr(c("amt"))}<>"",OR(NOT(ISNUMBER({c("amt")})),N({c("amt")})<0))', '金额要填正数（空着＝按平均成本）'),
            (f'{c("seg_i")}<0', '板块只选 ' + '、'.join(SEGS)),
            (f'AND({c("amtx")}=1,{c("kind_i")}<>1)', '注意：填了金额就按填的算（不按平均成本）')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, TZ_HIDDEN, {'tip': GEN, 'seq': INT})
    finish(ws, C, TZ_HIDDEN, C['tip'], r1, last)
    dv(ws, '=L_商品', f'{C["prod"]}{R0}:{C["prod"]}{r1}', warn=True)
    dv(ws, ','.join(TZ_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{r1}')
    dv(ws, ','.join(SEGS), f'{C["seg"]}{R0}:{C["seg"]}{r1}')
    print_to_last(ws, [C['date'], C['prod'], C['qty']], C['flag'], last)
