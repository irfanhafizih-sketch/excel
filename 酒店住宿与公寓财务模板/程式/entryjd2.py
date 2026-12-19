"""Entry book light sheets, part 1: 资金台账, 住宿登记, 公寓租约.
Every row has the same formulas (its own row, ranges from the header row HR down to its own row); a row with a red 问题提示 does not
count (资金台账: the money still counts in the account and the row goes to 待查 until it is fixed)."""
from ebasejd import *


def vidx(kind, x):
    valid = {'账户': '账户有效', '类别': '类别有效', '单位': '单位有效', '员工': '员工有效'}[kind]
    m = f'MATCH({esc(tr(x))},{kind},0)'
    return f'IF({tr(x)}="",0,IFERROR(IF(INDEX({valid},{m})=1,{m},-1),-1))'


def room_idx(x):
    """房号 typed (number or text) → the row in 【房间】 (0 blank, −1 not there or that row has a problem)"""
    m = f'MATCH({esc(chr(34) + "#" + chr(34) + "&" + tr(x))},房间键,0)'
    return f'IF({tr(x)}="",0,IFERROR(IF(INDEX(房间有效,{m})=1,{m},-1),-1))'


def amt_ok(*cells):
    return 'AND(' + ','.join(f'OR({tr(x)}="",ISNUMBER({x}))' for x in cells) + ')'


def date_rows(sh, du, mi, dcell):
    """the date checks every light sheet starts with"""
    return [(f'AND({tr(dcell)}<>"",{du}=0)', DATE_BAD), (f'{du}=0', '没填日期'), (f'{du}<开账日', '日期在开账以前（不算）'),
            (f'{mi}>{N_MON}', MON_MSG)]


def light_rows(sh):
    return range(R0, PHYS[sh] + 1)


def link_cols(c, ct_ok, p):
    """关联单号 → 订单位置 zpos / 合同位置 gpos (MATCH position in the whole column = the report mirror row), and the valid links
    zsr / gyr (same 往来单位, a type that can link)"""
    key = f'{esc(chr(34) + "#" + chr(34) + "&" + tr(c("ref")))}'
    return {
        'zpos': f'=IF({tr(c("ref"))}="",0,IFERROR(IF(INDEX(订单有效,MATCH({key},订单键,0))=1,MATCH({key},订单键,0),0),0))',
        'gpos': f'=IF({tr(c("ref"))}="",0,IFERROR(MATCH({key},合同键,0),0))',
        'zsr': f'=IF(AND({ct_ok},{c("zpos")}>0,{p}>0),IF(INDEX(订单单位,MAX(1,{c("zpos")}))={p},{c("zpos")},0),0)',
        'gyr': (f'=IF(AND({ct_ok},{c("zsr")}=0,{c("gpos")}>0,{p}>0),IF(INDEX(合同租客,MAX(1,{c("gpos")}))={p},{c("gpos")},0),0)')}


def link_tips(c, ct_ok, can_text):
    return [(f'AND({tr(c("ref"))}<>"",NOT({ct_ok}))', f'注意：只有{can_text}才用关联单号（这个不算）'),
            (f'AND({tr(c("ref"))}<>"",{c("zpos")}=0,{c("gpos")}=0)', '注意：关联单号在住宿登记、公寓租约里找不到（或那一行有红字），按没指定算'),
            (f'AND({tr(c("ref"))}<>"",{c("zsr")}=0,{c("gyr")}=0)', '注意：关联单号不是这个往来单位的，按没指定算')]


# ===================================================================== 资金台账
def build_zj(ws):
    C = ZJc
    r1 = PHYS[ZJ]
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT + ['ref', 'seg'], ZJ_HIDDEN, r1, f'{CO} · 资金台账（所有账户的收支都记在这里，一笔一行）',
                      '每一笔钱一行：日期、摘要、收支类别、收入或支出（填正数，只填一个）、账户。凭证号、本账户余额自动算（余额＝这个账户记到这一行）。'
                      '收房费、收租金、押金：往来单位填客人的单位、渠道或租客（空着＝散客），关联单号填订单号或合同号（租客淡绿＝他最近的合同），'
                      '退款、退押金记在支出栏。付款、往来款、借款要填往来单位；发工资填员工；费用、收入的业态淡绿＝类别的默认业态（两边共用的选公共）。'
                      '内部转账：账户填转出的、支出填金额、对方账户填转进去的（一行记两边）。要加行：复制一整行带公式的空行，插在要加的地方'
                      '（插入复制的单元格），或者往下贴；最后留一行空白。',
                      {'date': 11, 'vno': 8, 'memo': 22, 'cat': 13, 'party': 16, 'ref': 15, 'emp': 8, 'seg': 9, 'acct': 11, 'inc': 12,
                       'out': 12, 'bal': 13, 'peer': 11, 'note': 16, 'tip': 40}, 'D4', TAB_BLUE, note_h=76, hdr_h=72,
                      fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    inputs = [C[k] for k in ZJ_INPUT]
    for r in light_rows(ZJ):
        c = lambda k: f'{C[k]}{r}'
        col = lambda k: f'${C[k]}${HR}:{C[k]}{r}'
        ct, p, e = c('ct'), c('p'), c('e')
        unit_req = 'OR(' + ','.join(f'{ct}={x}' for x in UNIT_CT) + ')'
        recv = f'OR({ct}={CT["收款"]},{ct}={CT["押金"]})'
        plt = f'OR({ct}={CT["费用"]},{ct}={CT["收入"]})'
        calc_cell(ws, r, C['seg'], (f'=IF({plt},IF(TRIM(INDEX(类别默认业态,{c("cat_i")})&"")="","公共",'
                                    f'TRIM(INDEX(类别默认业态,{c("cat_i")})&"")),"")'), GEN)
        mx = f'_xlfn.MAXIFS(合同位置,合同租客,{p},合同起租,"<="&({c("du")}+31))'
        calc_cell(ws, r, C['ref'], (f'=IF(AND({recv},{p}>0,{c("du")}>0),IF(INDEX(单位类型码,MAX(1,{p}))=3,'
                                    f'IF({mx}>0,INDEX(合同号,{mx})&"",""),""),"")'), GEN)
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
             'p': f'=IF({c("flag")}=0,0,IF({tr(c("party"))}="",IF({recv},散客序,0),{vidx("单位", c("party"))}))',
             'e': f'=IF({c("flag")}=0,0,{vidx("员工", c("emp"))})',
             'net': f'=IF({c("flag")}=0,0,N({c("inc")})-N({c("out")}))',
             'ok': (f'=IF(AND({c("du")}>0,{c("du")}>=开账日,{c("mi")}<={N_MON},{c("acc_i")}>0,{amount_ok}),1,0)'),
             'bad': (f'=IF({c("ok")}=0,0,IF(OR({c("cat_i")}<=0,AND({unit_req},{p}<=0),{p}<0,AND({ct}={CT["发工资"]},{e}<=0),{e}<0,'
                     f'AND({ct}={CT["内部转账"]},OR({c("peer_i")}<=0,{c("peer_i")}={c("acc_i")})),AND({plt},{c("seg_i")}<0)),1,0))'),
             'pe': f'=IF(AND({c("ok")}=1,{c("bad")}=0,{ct}={CT["内部转账"]}),{c("peer_i")},0)'}
        f.update(link_cols(c, f'AND({recv},{c("ok")}=1,{c("bad")}=0)', p))
        f['vno'] = f'=IF({c("ok")}=1,"记-"&TEXT(COUNTIFS({col("mi")},{c("mi")},{col("ok")},1),"000"),"")'
        f['bal'] = (f'=IF({c("ok")}=0,"",N(INDEX(账户期初,{c("acc_i")}))+SUMIFS({col("net")},{col("acc_i")},{c("acc_i")},{col("ok")},1)'
                    f'-SUMIFS({col("net")},{col("pe")},{c("acc_i")}))')
        tp = f'INDEX(单位类型码,MAX(1,{p}))'
        f['tip'] = codechain(date_rows(ZJ, c('du'), c('mi'), c('date')) + [
            (f'{tr(c("acct"))}=""', '没填账户'), (f'{c("acc_i")}<0', '账户不在【基础资料】②（或那一行有问题）'),
            (f'AND({tr(c("inc"))}="",{tr(c("out"))}="")', '没填收入或支出'),
            (f'NOT({nums})', '收入、支出要填数字'), (f'OR(N({c("inc")})<0,N({c("out")})<0)', '收入、支出填正数（退款记在另一栏）'),
            (f'AND(N({c("inc")})>0,N({c("out")})>0)', '收入、支出只填一个'), (f'NOT({amount_ok})', '收入、支出是 0'),
            (f'{tr(c("cat"))}=""', '没选收支类别（钱算了，分类先算待查）'),
            (f'{c("cat_i")}<0', '收支类别不在【收支类别】或那一行有问题（钱算了，算待查）'),
            (f'AND({recv},{tr(c("party"))}="",{p}<=0)', f'【往来单位】要有「{RETAIL}」（往来单位空着记给它；钱算了，算待查）'),
            (f'AND({unit_req},{tr(c("party"))}="",NOT({recv}))', '这个类别要填往来单位（钱算了，算待查）'),
            (f'{p}<0', '往来单位不在【往来单位】或那一行有问题（算待查）'),
            (f'AND({ct}={CT["发工资"]},{tr(c("emp"))}="")', '发工资要填员工（算待查）'),
            (f'{e}<0', '员工不在【员工】或那一行有问题（算待查）'),
            (f'AND({ct}={CT["内部转账"]},{tr(c("peer"))}="")', '内部转账要填对方账户（算待查）'),
            (f'AND({ct}={CT["内部转账"]},{c("peer_i")}<0)', '对方账户不在【基础资料】②（算待查）'),
            (f'AND({ct}={CT["内部转账"]},{c("peer_i")}={c("acc_i")})', '对方账户跟账户一样（算待查）'),
            (f'AND({plt},{c("seg_i")}<0)', '业态只选 ' + '、'.join(SEGS) + '（算待查）')] + link_tips(c, recv, '收款、押金') + [
            (f'AND({recv},{tr(c("party"))}="")', f'注意：没填往来单位，记给{RETAIL}'),
            (f'AND({ct}={CT["收款"]},{p}>0,{tp}>3)', '注意：收款的往来单位不是客户、渠道、租客'),
            (f'AND({ct}={CT["付款"]},{p}>0,OR({tp}=1,{tp}=3))', '注意：付款的往来单位是客户或租客（退款记在收款类别的支出栏）'),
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


# ===================================================================== 住宿登记
def build_zs(ws):
    C = ZSc
    r1 = PHYS[ZS]
    last = list_sheet(ws, ZS_SPEC, C, ZS_INPUT + ['seg', 'rate', 'fee', 'comm'], ZS_HIDDEN, r1,
                      f'{CO} · 住宿登记（一个订单一行；酒店的客人、公寓按天住的都在这里）',
                      '入住日期、离店日期（退房那天）、房号、渠道或客户（空着＝散客）。夜数自动算；房价淡绿＝房间的门市价，房费淡绿＝间数×夜数×房价，'
                      '可以直接改成实际的（协议价、优惠、钟点房）。房费按住的晚上分到月份（1 月 30 日入住、2 月 2 日离店：1 月 2 晚、2 月 1 晚），'
                      '其他消费（餐饮、加床、赔偿）和渠道佣金（淡绿＝房费×渠道的佣金率）算在离店那个月。续住：改离店日期（房费跟着变），或者另记一行。'
                      '提前退房：改离店日期和房费，多收的钱在资金台账退（收房费的支出栏）。取消的订单状态选「取消」（不算）。收的钱、押金记在资金台账'
                      '（关联单号填订单号）。要加行：复制一整行带公式的空行插进去或往下贴，最后留一行空白。',
                      {'din': 11, 'dout': 11, 'no': 15, 'room': 8, 'seg': 7, 'rooms': 6, 'nights': 6, 'party': 14, 'guest': 10, 'rate': 10,
                       'fee': 11, 'oth': 11, 'comm': 11, 'state': 9, 'note': 16, 'tip': 40}, 'C4', TAB_BLUE, note_h=90, hdr_h=58,
                      fmts={'din': DATE_CN, 'dout': DATE_CN, 'room': '@', 'rooms': QTYF, 'oth': MONEY})
    inputs = [C[k] for k in ZS_INPUT]
    for r in light_rows(ZS):
        c = lambda k: f'{C[k]}{r}'
        col = lambda k: f'${C[k]}${HR}:{C[k]}{r}'
        above = lambda k: f'${C[k]}${HR}:{C[k]}{r - 1}'
        d1, d2, p, rr = c('d1'), c('d2'), c('p'), c('r')
        calc_cell(ws, r, C['no'], (f'=IF(OR({c("flag")}=0,{d1}=0),"","ZS"&TEXT({d1},"yymmdd")&"-"&IF({tr(c("room"))}<>"",{tr(c("room"))},'
                                   f'TEXT(COUNTIFS({col("d1")},{d1},{col("room")},""),"00")))'), GEN)
        calc_cell(ws, r, C['seg'], f'=IF({c("flag")}=0,"",IF({rr}>0,{chooser(SEGS[:2], f"MAX(1,MIN(2,INDEX(房间业态码,{rr})))")},"酒店"))', GEN)
        calc_cell(ws, r, C['rate'], f'=IF({rr}>0,IF(ISNUMBER(INDEX(房间门市价,{rr})),INDEX(房间门市价,{rr}),""),"")', MONEY)
        calc_cell(ws, r, C['fee'], (f'=IF(AND(ISNUMBER({c("rate")}),{c("q")}>0,{d1}>0,{d2}>={d1}),'
                                    f'ROUND({c("q")}*MAX(1,{c("n")})*{c("rate")},2),"")'), MONEY)
        calc_cell(ws, r, C['comm'], (f'=IF(AND({p}>0,ISNUMBER({c("fee")})),IF(INDEX(单位类型码,MAX(1,{p}))=2,'
                                     f'ROUND({c("fee")}*INDEX(单位佣金率,MAX(1,{p})),2),""),"")'), MONEY)
        sgc = seg_code(c('seg'))
        stc = code_of(c('state'), ZS_STATES)
        f = {'flag': flag_f(r, inputs),
             'd1': f'=IF({c("flag")}=0,0,{dday(c("din"))})',
             'd2': f'=IF({c("flag")}=0,0,{dday(c("dout"))})',
             'mi1': f'=IF({d1}=0,0,{mon(d1)})',
             'mi2': f'=IF({d2}=0,0,{mon(d2)})',
             'r': f'=IF({c("flag")}=0,0,{room_idx(c("room"))})',
             'seg_i': f'=IF({c("flag")}=0,0,IF({sgc}=0,IF({rr}>0,INDEX(房间业态码,{rr}),1),{sgc}))',
             'p': f'=IF({c("flag")}=0,0,IF({tr(c("party"))}="",散客序,{vidx("单位", c("party"))}))',
             'q': f'=IF({tr(c("rooms"))}="",1,IF(ISNUMBER({c("rooms")}),{c("rooms")},-1))',
             'n': f'=IF(AND({d1}>0,{d2}>={d1}),{d2}-{d1},0)',
             'feeu': f'=IF(ISNUMBER({c("fee")}),{c("fee")},0)',
             'othu': f'=IF(ISNUMBER({c("oth")}),{c("oth")},0)',
             'commu': f'=IF(ISNUMBER({c("comm")}),{c("comm")},0)'}
        post = f'IF({c("n")}=0,{d1}>=开账日,{d2}>开账日)'
        numok = amt_ok(c('oth'), c('comm'))
        # 订单号重复、同一个房间日期重叠：只看录入的原始栏（订单号、房号、日期、状态），不跟房费、有效栏连动
        # （改房价、房费不会让下面几千行重新往上扫）
        f['kno'] = f'=IF(OR({c("flag")}=0,{tr(c("no"))}="",{stc}=2),"","#"&{tr(c("no"))})'
        f['live'] = f'=IF(AND({c("flag")}=1,{stc}<>2,{d1}>0,{d2}>={d1}),1,0)'
        f['dupc'] = (f'=IF(OR({c("flag")}=0,{tr(c("no"))}=""),0,'
                     f'IF(COUNTIF({above("kno")},{esc(chr(34) + "#" + chr(34) + "&" + tr(c("no")))})>0,1,0))')
        f['ovl'] = (f'=IF(AND({rr}>0,{c("n")}>0),IF(COUNTIFS({above("r")},{rr},{above("live")},1,{above("d1")},"<"&{d2},'
                    f'{above("d2")},">"&{d1})>0,1,0),0)')
        dup = f'{c("dupc")}=1'
        f['ok'] = (f'=IF(AND({d1}>0,{d2}>={d1},{post},{c("mi1")}<={N_MON},{c("mi2")}<={N_MON},{rr}>=0,{c("seg_i")}>=1,{c("seg_i")}<=2,'
                   f'{c("q")}>0,{p}>0,INDEX(单位类型码,MAX(1,{p}))<=3,ISNUMBER({c("fee")}),N({c("fee")})>=0,{numok},N({c("oth")})>=0,'
                   f'N({c("comm")})>=0,{stc}>=0,{stc}<>2,'
                   f'{tr(c("no"))}<>"",{c("dupc")}=0),1,0)')
        f['nights'] = f'=IF(AND({d1}>0,{d2}>={d1}),{d2}-{d1},"")'
        overlap = f'{c("ovl")}=1'
        tp = f'INDEX(单位类型码,MAX(1,{p}))'
        f['tip'] = codechain([
            (f'{stc}=2', '（取消的订单不算）'),
            (f'AND({c("ok")}=1,{c("n")}=0)', '（钟点房：同一天进出，房费算当天，不算间夜）'),
            (f'AND({tr(c("din"))}<>"",{d1}=0)', '入住日期不对（要填真的日期）'), (f'{d1}=0', '没填入住日期'),
            (f'AND({tr(c("dout"))}<>"",{d2}=0)', '离店日期不对（要填真的日期）'), (f'{d2}=0', '没填离店日期'),
            (f'{d2}<{d1}', '离店日期比入住日期早'), (f'NOT({post})', '日期在开账以前（不算）'),
            (f'OR({c("mi1")}>{N_MON},{c("mi2")}>{N_MON})', MON_MSG),
            (f'{rr}<0', '房号不在【房间】或那一行有问题'),
            (f'OR({sgc}<0,{sgc}=3)', '业态只选 酒店、公寓'),
            (f'{c("q")}<=0', '间数要填大于 0 的数字（空着＝1）'),
            (f'AND({tr(c("party"))}<>"",{p}<0)', '渠道、客户不在【往来单位】或那一行有问题'),
            (f'{p}<=0', f'【往来单位】要有「{RETAIL}」（渠道、客户空着记给它）'),
            (f'NOT(ISNUMBER({c("fee")}))', '没有房费（房间没有门市价的，填房价或房费）'),
            (f'N({c("fee")})<0', '房费是负数（退款在资金台账退）'),
            (f'AND({p}>0,{tp}>3)', '住宿的单位要是客户、渠道或租客（供应商、其他不行）'),
            (f'NOT({numok})', '其他消费、佣金要填数字'), (f'N({c("oth")})<0', '其他消费填正数（折让记往来调整）'),
            (f'N({c("comm")})<0', '佣金是负数'),
            (f'{stc}<0', '状态只选 ' + '、'.join(ZS_STATES)),
            (f'{tr(c("no"))}=""', '没有订单号'),
            (dup, '订单号重复（只认上面那个；同一天同一个房间两个订单的，订单号自己改一个）'),
            (f'AND({p}>0,{tp}<>2,N({c("comm")})<>0)', '注意：不是渠道的订单填了佣金'),
            (f'{d1}<开账日', '注意：开账以前入住的，开账以前的晚上不算（开账时还没收的钱填在【往来单位】期初）'),

            (f'{c("n")}>31', '注意：住了一个月以上（长住的可以记公寓租约）'),
            (overlap, '注意：这个房间这几天上面还有订单（换房、续住另记的话没关系）'),
            (f'AND({rr}>0,{sgc}>0,{sgc}<>INDEX(房间业态码,MAX(1,{rr})))', '注意：业态跟房间的不一样'),
            (f'N({c("fee")})=0', '注意：房费是 0（免费房？）')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZS_HIDDEN, {'tip': GEN, 'nights': INT, 'feeu': MONEY, 'othu': MONEY, 'commu': MONEY, 'kno': GEN})
    finish(ws, C, ZS_HIDDEN, C['tip'], r1, last)
    dv(ws, '=L_房号', f'{C["room"]}{R0}:{C["room"]}{r1}', warn=True)
    dv(ws, '酒店,公寓', f'{C["seg"]}{R0}:{C["seg"]}{r1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{r1}', warn=True)
    dv(ws, ','.join(ZS_STATES), f'{C["state"]}{R0}:{C["state"]}{r1}')
    cf_remind(ws, f'{C["state"]}{R0}:{C["state"]}{r1}', f'${C["state"]}{R0}="取消"')
    print_to_last(ws, [C['din'], C['dout'], C['party']], C['flag'], last)


# ===================================================================== 公寓租约
def build_gy(ws):
    C = GYc
    r1 = PHYS[GY]
    last = list_sheet(ws, GY_SPEC, C, GY_INPUT + ['no', 'rent'], GY_HIDDEN, r1, f'{CO} · 公寓租约（一份合同一行）',
                      '租客、房号、起租日、到期日（合同最后一天）、月租（淡绿＝房间的参考月租）、付款周期（月付、季付、半年付、年付）、约定押金。'
                      '合同号淡绿＝起租日＋房号（可以改）。租金按天分到月份：整月＝月租，不足一个月＝月租×住的天数÷当月天数；每个月底自动确认。'
                      '收租金、押金记在资金台账（往来单位填租客，关联单号淡绿＝他最近的合同）；先收几个月的就是预收，按月转成收入。提前退租填退租日期'
                      '（最后住的一天），续租另记一行新合同。状态按【基础资料】①「看欠租、到期的日期」算（空＝最后记账那天）。',
                      {'no': 15, 'tenant': 14, 'room': 8, 'start': 11, 'end': 11, 'rent': 11, 'cycle': 9, 'depo': 11, 'out': 11,
                       'state': 15, 'note': 18, 'tip': 40}, 'C4', TAB_BLUE, note_h=76, hdr_h=58,
                      fmts={'start': DATE_CN, 'end': DATE_CN, 'out': DATE_CN, 'room': '@', 'depo': MONEY})
    inputs = [C[k] for k in GY_INPUT]
    for r in light_rows(GY):
        c = lambda k: f'{C[k]}{r}'
        above = lambda k: f'${C[k]}${HR}:{C[k]}{r - 1}'
        s_, t_, o_, e_, rr, p = c('s'), c('t'), c('o'), c('e'), c('r'), c('p')
        calc_cell(ws, r, C['no'], f'=IF(OR({c("flag")}=0,{s_}=0),"","GY"&TEXT({s_},"yymmdd")&"-"&{tr(c("room"))})', GEN)
        calc_cell(ws, r, C['rent'], f'=IF({rr}>0,IF(ISNUMBER(INDEX(房间月租,{rr})),INDEX(房间月租,{rr}),""),"")', MONEY)
        cyc = code_of(c('cycle'), CYCLES)
        f = {'flag': flag_f(r, inputs),
             's': f'=IF({c("flag")}=0,0,{dday(c("start"))})',
             't': f'=IF({c("flag")}=0,0,{dday(c("end"))})',
             'o': f'=IF({c("flag")}=0,0,{dday(c("out"))})',
             'e': f'=IF(AND({o_}>0,{o_}<{t_}),{o_},{t_})',
             'mis': f'=IF({s_}=0,0,{mon(s_)})',
             'mie': f'=IF({e_}=0,0,{mon(e_)})',
             'r': f'=IF({c("flag")}=0,0,{room_idx(c("room"))})',
             'seg_i': f'=IF({rr}>0,MAX(1,MIN(2,INDEX(房间业态码,{rr}))),2)',
             'p': f'=IF({c("flag")}=0,0,{vidx("单位", c("tenant"))})',
             'rentu': f'=IF(ISNUMBER({c("rent")}),{c("rent")},0)',
             'k': f'=IF({cyc}=0,1,IF({cyc}<0,-1,CHOOSE({cyc},{",".join(str(x) for x in CYCLE_M)})))'}
        dup = f'COUNTIF({above("kno")},{esc(chr(34) + "#" + chr(34) + "&" + tr(c("no")))})>0'
        f['ok'] = (f'=IF(AND({s_}>0,{t_}>={s_},OR({tr(c("out"))}="",AND({o_}>0,{o_}>={s_})),{e_}>=开账日,{c("mis")}<={N_MON},'
                   f'{rr}>0,{p}>0,INDEX(单位类型码,MAX(1,{p}))<=3,ISNUMBER({c("rent")}),N({c("rent")})>0,{c("k")}>0,OR({tr(c("depo"))}="",AND(ISNUMBER({c("depo")}),'
                   f'N({c("depo")})>=0)),{tr(c("no"))}<>"",NOT({dup})),1,0)')
        f['kno'] = f'=IF({c("ok")}=1,"#"&{tr(c("no"))},"")'
        f['pos'] = f'=IF({c("ok")}=1,ROW()-{HR - 1},0)'
        asof = '看到期日'
        f['state'] = (f'=IF({c("ok")}=0,"",IF({asof}<{s_},"未开始",IF({asof}>{e_},IF(AND({o_}>0,{o_}<{t_}),"已退租","已到期"),'
                      f'IF({e_}-{asof}<{SOON},"快到期（还有"&({e_}-{asof})&"天）","在租"))))')
        overlap = (f'COUNTIFS({above("r")},{rr},{above("ok")},1,{above("s")},"<="&{e_},{above("e")},">="&{s_})>0')
        tp = f'INDEX(单位类型码,MAX(1,{p}))'
        f['tip'] = codechain([
            (f'{tr(c("tenant"))}=""', '没填租客'), (f'{p}<0', '租客不在【往来单位】或那一行有问题'),
            (f'{tr(c("room"))}=""', '没填房号'), (f'{rr}<0', '房号不在【房间】或那一行有问题'),
            (f'AND({tr(c("start"))}<>"",{s_}=0)', '起租日不对（要填真的日期）'), (f'{s_}=0', '没填起租日'),
            (f'AND({tr(c("end"))}<>"",{t_}=0)', '到期日不对（要填真的日期）'), (f'{t_}=0', '没填到期日'),
            (f'{t_}<{s_}', '到期日比起租日早'),
            (f'AND({tr(c("out"))}<>"",{o_}=0)', '退租日期不对（要填真的日期）'), (f'AND({o_}>0,{o_}<{s_})', '退租日期比起租日早'),
            (f'{e_}<开账日', '合同在开账以前就结束了（不算）'), (f'{c("mis")}>{N_MON}', MON_MSG),
            (f'NOT(ISNUMBER({c("rent")}))', '没有月租（房间没有参考月租的，填月租）'), (f'N({c("rent")})<=0', '月租要大于 0'),
            (f'{c("k")}<0', '付款周期只选 ' + '、'.join(CYCLES)),
            (f'NOT(OR({tr(c("depo"))}="",AND(ISNUMBER({c("depo")}),N({c("depo")})>=0)))', '约定押金要填正数'),
            (f'{tr(c("no"))}=""', '没有合同号'),
            (dup, '合同号重复（只认上面那个）'),
            (f'AND({p}>0,{tp}>3)', '租客要是租客、客户或渠道（供应商、其他不行）'),
            (f'AND({p}>0,{tp}<>3)', '注意：租客的类型不是「租客」'),
            (f'{s_}<开账日', '注意：开账以前起租的，开账以前的租金不算（开账时欠的、预收的、押金填在【往来单位】期初）'),
            (f'AND({o_}>0,{o_}>{t_})', '注意：退租日期比到期日晚（按到期日算；续租请另记一行）'),
            (overlap, '注意：这个房间这段时间上面还有合同'),
            (f'AND({rr}>0,INDEX(房间业态码,MAX(1,{rr}))<>2)', '注意：这个房间是酒店的（租金算酒店）')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GY_HIDDEN, {'tip': GEN, 'state': GEN, 'rentu': MONEY, 'kno': GEN})
    finish(ws, C, GY_HIDDEN, C['tip'], r1, last)
    dv(ws, '=L_单位', f'{C["tenant"]}{R0}:{C["tenant"]}{r1}', warn=True)
    dv(ws, '=L_房号', f'{C["room"]}{R0}:{C["room"]}{r1}', warn=True)
    dv(ws, ','.join(CYCLES), f'{C["cycle"]}{R0}:{C["cycle"]}{r1}')
    cf_remind(ws, f'{C["state"]}{R0}:{C["state"]}{r1}', f'LEFT(${C["state"]}{R0},3)="快到期"')
    print_to_last(ws, [C['tenant'], C['room'], C['start']], C['flag'], last)
