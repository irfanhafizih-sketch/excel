"""A013 门窗业 entry book: 资金台帐 — every account mixed, one row per movement, running balance per account
(本账户期初＋上面记的收入－支出，内部转账转进来的也算). The 收支类别's 类型 decides how the row is booked (cls):
  1 收客户款 / 3 退客户款 (客户的货款: 冲应收、预收订金)、2 现款销售 (当天的收入, 支出＝退款)、4 其他收入、5 付供应商款 (冲应付)、
  6 现付进货 (当天的材料成本)、7 费用 (按利润表项目)、8 购置资产 (按固定资产编号)、9 股东投入 / 10 股东取款 (按出资人)、
  11 借入 / 12 归还 (借款)、13 往来款 (其他应收应付)、14 内部转账 (对方账户记另一边)、99 待查 (类别、单位、编号、对方账户没对上:
  钱照样算在账户上，资产负债表单独一行)."""
from ebasemc import *
from calcmc import esc, tr, idx, code_of
from entrymc2 import proj_idx


def first_of(t):
    """the name of the first 收支类别 of type t ("" when there is none)"""
    return f'IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")'


def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
                      '收支类别（淡绿）自动带：填了对方账户＝内部转账，填了固定资产编号＝购置设备，往来单位是客户＝收客户款（支出＝退客户款），供应商＝付供应商款，'
                      '出资人＝股东投入（支出＝股东取款）；当场收钱的销售选「现款销售」，当场付钱的材料选「现付进货」，费用从下拉选。代垫报销人垫的钱：账户选代垫报销人'
                      '记支出（他的余额变负数＝待报销），管钱人转钱给他报销：账户选管钱人、类别「报销转款」、对方账户选代垫报销人（费用只算一次）。'
                      '红字的行要改：类别、单位、编号、对方账户没对上的钱照样算在账户上，先算「待查」（资产负债表单独一行）。不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'acct': 14, 'memo': 24, 'inc': 13, 'out': 13, 'bal': 14, 'way': 7, 'cat': 12, 'party': 14, 'proj': 16,
                       'peer': 14, 'asset': 10, 'who': 9, 'note': 20, 'tip': 40},
                      'D4', TAB_BLUE, note_h=92, hdr_h=44, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'asset': '@'})
    T = lambda t: first_of(CT[t])
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        inc, out = f'N({c("inc")})', f'N({c("out")})'
        calc_cell(ws, r, C['cat'], (f'=IF({tr(c("peer"))}<>"",{T("内部转账")},IF({tr(c("asset"))}<>"",{T("购置资产")},'
                                    f'IF({c("party_i")}>0,IF({c("ptype")}={PT["供应商"]},{T("付供应商款")},IF({c("ptype")}={PT["客户"]},'
                                    f'IF({inc}>0,{T("收客户款")},IF({out}>0,{T("退客户款")},"")),"")),'
                                    f'IF({c("inv_i")}>0,IF({inc}>0,{T("股东投入")},IF({out}>0,{T("股东取款")},"")),""))))'), GEN)
        ct, cls, net, ok = c('ct'), c('cls'), c('net'), c('ok')
        pi = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        rule = (f'CHOOSE({ct},IF({c("party_i")}>0,1,{PEND}),2,IF({c("party_i")}>0,3,{PEND}),4,IF({c("party_i")}>0,5,{PEND}),6,7,'
                f'IF({c("asset_i")}>0,8,{PEND}),IF({c("inv_i")}>0,9,{PEND}),IF({c("inv_i")}>0,10,{PEND}),IF({c("party_i")}>0,11,{PEND}),'
                f'IF({c("party_i")}>0,12,{PEND}),IF({c("party_i")}>0,13,{PEND}),IF({c("peer_i")}>0,14,{PEND}))')
        isin = lambda *ks: 'OR(' + ','.join(f'{cls}={k}' for k in ks) + ')'
        f = {
            'date_u': date_u(c('date')),
            'ym': f'=IF({c("date_u")}>0,YEAR({c("date_u")})*100+MONTH({c("date_u")}),0)',
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户,0),0))',
            'party_i': '=' + idx(c('party'), '单位'),
            'inv_i': '=' + idx(c('party'), '出资人'),
            'ptype': f'=IF({c("party_i")}=0,0,INDEX(单位类型码,{c("party_i")}))',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'pli': f'=IF({c("cat_i")}=0,0,INDEX(类别项目码,{c("cat_i")}))',
            'dbk': f'=IF({c("cat_i")}=0,0,INDEX(类别归类码,{c("cat_i")}))',
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'asset_i': f'=IF({tr(c("asset"))}="",0,IFERROR(MATCH({esc(chr(34) + "#" + chr(34) + "&" + tr(c("asset")))},资产键,0),0))',
            'proj_i': '=' + proj_idx(c('proj')),
            'way_i': f'=IF({tr(c("way"))}="",0,IF({tr(c("way"))}="现金",1,2))',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR({tr(c("inc"))}="",ISNUMBER({c("inc")})),'
                   f'OR({tr(c("out"))}="",ISNUMBER({c("out")})),OR({inc}<>0,{out}<>0),OR({inc}=0,{out}=0)),1,0)'),
            'net': f'=IF({ok}=1,ROUND({inc}-{out},2),0)',
            'cls': (f'=IF({ok}=0,0,IF(OR({ct}=0,AND({tr(c("peer"))}<>"",{ct}<>{CT["内部转账"]})),{PEND},{rule}))'),
            'peer_t': f'=IF({cls}=14,{c("peer_i")},0)',
            'pid': f'=IF({isin(1, 3, 5, 11, 12, 13)},{c("party_i")},0)',
            'hf': f'=IF({isin(1, 3, 5)},-{net},0)',
            'of': f'=IF({cls}=13,-{net},0)',
            'lf': f'=IF({isin(11, 12)},{net},0)',
            'cap': f'=IF({isin(9, 10)},{net},0)',
            'af': f'=IF({cls}=8,-{net},0)',
            'rev': f'=IF({cls}=2,{net},0)',
            'revg': f'=IF({cls}=2,MAX(0,{net}),0)',
            'refd': f'=IF({cls}=2,MAX(0,-{net}),0)',
            'buy': f'=IF({cls}=6,-{net},0)',
            'plv': f'=IF({isin(4, 7)},-{net},0)',
            'cmp': (f'=IF({isin(4, 6, 7, 8, 13)},IF(OR({c("dbk")}={DB["进货"]},{c("dbk")}={DB["支出"]},{c("dbk")}={DB["设备"]}),-{net},'
                    f'IF({c("dbk")}={DB["其他收入"]},{net},0)),0)'),
            'pend': f'=IF({cls}={PEND},{net},0)',
            'crc': f'=IF({isin(1, 2, 3)},{net},0)',
            'sts': f'=IF({isin(1, 2, 3)},1,IF({isin(5, 6)},2,0))',
            'skey': f'=IF(AND({c("sts")}>0,{c("party_i")}>0),{c("date_u")}*{SKM}+{OFF_CASH}+{i},0)',
        }
        g, j = tr(c('party')), tr(c('peer'))
        pt = c('ptype')
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期',
                                     '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            (f'OR({notnum(c("inc"))},{notnum(c("out"))})', '金额要填数字'),
            (f'AND({inc}<>0,{out}<>0)', '一行只填收入或支出一边'),
            (f'AND({inc}=0,{out}=0)', '没填金额'),
            (f'AND({j}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、伙食、现付进货、现款销售……从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({ct}={CT["内部转账"]},{j}="")', '内部转账要选对方账户'),
            (f'AND({j}<>"",{ct}<>{CT["内部转账"]})', '填了对方账户的，收支类别要选内部转账（或报销转款）'),
            (f'AND(OR({ct}={CT["收客户款"]},{ct}={CT["退客户款"]}),{g}="")', '收客户款、退客户款要填往来单位（哪个客户）'),
            (f'AND({ct}={CT["付供应商款"]},{g}="")', '付供应商款要填往来单位（哪个供应商）'),
            (f'AND(OR({ct}={CT["借入"]},{ct}={CT["归还"]}),{g}="")', '借款要填往来单位（借给我们的人）'),
            (f'AND({ct}={CT["往来款"]},{g}="")', '往来款要填往来单位（谁欠我们、我们欠谁）'),
            (f'AND(OR({ct}={CT["股东投入"]},{ct}={CT["股东取款"]}),{c("inv_i")}=0)',
             '股东投入、取款的往来单位要填出资人（【投资登记】上面的出资人）'),
            (f'AND(OR({ct}={CT["收客户款"]},{ct}={CT["退客户款"]},{ct}={CT["付供应商款"]},{ct}={CT["借入"]},{ct}={CT["归还"]},'
             f'{ct}={CT["往来款"]}),{c("party_i")}=0)', '往来单位不在【往来单位】表（先去加上）'),
            (f'AND({ct}={CT["购置资产"]},{tr(c("asset"))}="")', '购置设备要填固定资产编号（先在【固定资产】登记）'),
            (f'AND({ct}={CT["购置资产"]},{c("asset_i")}=0)', '固定资产编号不在【固定资产】表'),
            (f'AND(OR({ct}={CT["收客户款"]},{ct}={CT["退客户款"]}),{pt}={PT["供应商"]})', '注意：这个往来单位是供应商（收客户款一般是客户）'),
            (f'AND({ct}={CT["付供应商款"]},{pt}<>{PT["供应商"]})', '注意：这个往来单位不是供应商'),
            (f'AND({g}<>"",{c("party_i")}=0,{c("inv_i")}=0)', '注意：往来单位不在表里（金额照算，只是按单位统计不到）'),
            (f'AND({ct}={CT["购置资产"]},INDEX(资产来源码,MAX(1,{c("asset_i")}))<>2,{net}<0)',
             '注意：这项资产不是开账以后买的（付的钱冲开账时还欠的设备款）'),
            (f'AND({ct}={CT["内部转账"]},{g}<>"")', '注意：内部转账不用填往来单位'),
            (f'AND(项目数>0,{tr(c("proj"))}<>"",{c("proj_i")}=0)', '注意：项目不在【基础资料】的项目表'),
            (f'AND({cls}=2,{net}<0)', '（现款销售退款：冲减销售）'),
            (f'AND(OR({cls}=1,{cls}=3),{net}<0)', '（退给客户的钱：应收加回去）'),
            (f'AND({cls}=5,{net}>0)', '（供应商退回的钱：应付加回去）'),
            (f'AND({cls}=6,{net}>0)', '（进货退回来的钱：冲减进货）'),
            (f'AND({cls}=7,{net}>0)', '（费用退回来的钱：冲减费用）'),
            (f'AND({cls}=14,INDEX(账户类型码,MAX(1,{c("peer_i")}))={AT["个人垫付"]})', '（转给代垫报销人：冲掉他垫的钱，多的算他手上的备用金）'),
        ], empty_if=('AND(' + ','.join(f'{tr(c(k))}=""' for k in ZJ_INPUT) + ')'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'hf': MONEY, 'of': MONEY, 'lf': MONEY, 'cap': MONEY, 'af': MONEY,
                                    'rev': MONEY, 'revg': MONEY, 'refd': MONEY, 'buy': MONEY, 'plv': MONEY, 'cmp': MONEY, 'pend': MONEY,
                                    'crc': MONEY, 'skey': GEN})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({ok}=0,"",ROUND(INDEX(账户期初,{a})+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_t"]}${R0}:{C["peer_t"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_单位和出资人', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')
    dv(ws, '=L_资产', f'{C["asset"]}{R0}:{C["asset"]}{ZJ1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{ZJ1}', stop=False)
    dv(ws, '=L_人员', f'{C["who"]}{R0}:{C["who"]}{ZJ1}', stop=False)
    dv(ws, WAYS, f'{C["way"]}{R0}:{C["way"]}{ZJ1}', stop=False)
    bal = C['bal']
    cf_remind(ws, f'{bal}{R0}:{bal}{ZJ1}', f'AND(ISNUMBER(${bal}{R0}),${bal}{R0}<-0.005)')
