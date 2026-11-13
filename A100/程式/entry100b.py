"""A100 entry book, the other sheets: 电梯台账, 收费单 (with 维保提成), 配件单, 检验检测费, 应收应付调整, 销项发票 / 进项发票."""
from ebase100 import *
from calc100 import esc, tr, key_of, idx, mod_index, mod_name, rate_of


# ===================================================================== 电梯台账
def dt(ws):
    C = DTc
    last = list_sheet(ws, DT_SPEC, C, DT_INPUT, DT_HIDDEN, DT1, f'{CO} · 电梯台账（维保的电梯一台一行；她的「电梯维保单位分户明细表」）',
                      '维保的每一台电梯登一行：电梯出厂编号、注册代码、所属辖区（例如 嘉兴市-港区-乍浦港区）、使用单位、地址、挂在哪个维保合同（合同号）、'
                      '品牌型号、下次年检日期。维保人（淡绿）、客户、合同终止日期按合同自动带。状态空着＝在保，不保了选「停保」。【维保合同】右边的「台账台数」'
                      '数这里挂那个合同、在保的台数，跟合同的电梯台数不一样会提醒。年检快到（【基础资料】提醒天数以内）、维保合同到期了，右边提示橙色。'
                      '续签换了合同号，这里改成新的合同号。按使用单位、所属辖区、维保人筛选就是她的分户明细。',
                      {'no': 18, 'reg': 18, 'area': 20, 'user': 22, 'addr': 24, 'con': 14, 'wr': 9, 'brand': 10, 'model': 12, 'floors': 8,
                       'insp': 16, 'state': 8, 'note': 16, 'cus': 14, 'cend': 16, 'tip': 40},
                      'B4', TAB_BLUE, note_h=64, fmts={'insp': DATE_CN, 'no': '@', 'reg': '@'})
    for r in range(R0, DT1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        w = c('wb_i')
        calc_cell(ws, r, C['wr'], f'=IF({w}=0,"",INDEX(维保合同维保人,{w})&"")', GEN)
        f = {
            'ok': f'=IF({tr(c("no"))}<>"",1,0)',
            'nk': f'={tr(c("no"))}',
            'key': '=' + key_of(c('con')),
            'wb_i': f'=IF({c("key")}="",0,IFERROR(MATCH({esc(c("key"))},维保合同键,0),0))',
            'first': f'=IF({c("nk")}="",0,IF(MATCH({esc(c("nk"))},${C["nk"]}${R0}:${C["nk"]}${DT1},0)={i},1,0))',
            'act': f'=IF(AND({c("ok")}=1,{tr(c("state"))}<>"停保",{w}>0),IF(INDEX(维保合同有效,MAX(1,{w}))=1,1,0),0)',
            'cus': f'=IF({w}=0,"",INDEX(维保合同客户名,{w})&"")',
            'cend': f'=IF({w}=0,"",IF(INDEX(维保合同止,{w})=0,"",INDEX(维保合同止,{w})))',
        }
        insp = c('insp')
        f['tip'] = codechain([
            (f'{tr(c("no"))}=""', '没填出厂编号'),
            (f'{c("first")}=0', '出厂编号重复'),
            (f'AND({tr(c("state"))}<>"",{tr(c("state"))}<>"停保",{tr(c("state"))}<>"在保")', '状态只填 停保（空着＝在保）'),
            (optdate(insp), '年检日期不对'),
            (f'AND({c("key")}<>"",{w}=0)', '维保合同号在【维保合同】里找不到'),
            (f'AND({w}>0,INDEX(维保合同有效,MAX(1,{w}))=0)', '注意：挂的维保合同那一行有问题（看【维保合同】的提示）'),
            (f'AND({tr(c("state"))}<>"停保",{c("key")}="")', '注意：没挂维保合同'),
            (f'AND({tr(c("state"))}<>"停保",ISNUMBER({insp}),{insp}<截止)', '注意：年检已经过期了'),
            (f'AND({tr(c("state"))}<>"停保",ISNUMBER({insp}),{insp}-截止<=提醒天数)', '注意：年检快到了'),
            (f'AND({tr(c("state"))}<>"停保",{w}>0,N({c("cend")})>0,N({c("cend")})<截止)', '注意：维保合同已经到期（续签了就改挂新合同）'),
        ], empty_if=f'AND({tr(c("no"))}="",{tr(c("user"))}="",{tr(c("con"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, DT_HIDDEN, {'key': None, 'nk': None, 'cend': DATE_CN, 'cus': None})
    finish(ws, C, DT_HIDDEN, C['tip'], DT1, last)
    print_to_last(ws, [C['no'], C['user'], C['con']], C['err'], last, DT1)
    dv(ws, '在保,停保', f'{C["state"]}{R0}:{C["state"]}{DT1}')


# ===================================================================== 收费单 / 配件单（一项一行；同一张单的几行单号一样）
def _slip(ws, kind):
    sf = kind == 'sf'
    C = SFc if sf else PJc
    spec, inputs, hidden, r1 = (SF_SPEC, SF_INPUT, SF_HIDDEN, SF1) if sf else (PJ_SPEC, PJ_INPUT, PJ_HIDDEN, PJ1)
    pk, plist, pname = ('cus', '客户', 'cus_i') if sf else ('sup', '供应商', 'sup_i')
    sh_title = (f'{CO} · 收费单（维修、换配件、卖配件等零星收费；一项一行；她的「配件费用清单」）' if sf else
                f'{CO} · 配件单（买配件：买了直接用，不做进销存；一项一行）')
    note_text = ('维修、换配件、卖配件这些零星收费，开一张收费单登一张：一项一行，同一张单的几行单号一样（本单合计、已收、未收显示在第一行）。'
                 '日期＝开票日期，客户＝使用单位，金额（淡绿）＝数量×单价，可以直接改填。维保合同、销售安装合同以外另外收钱的，「关联合同号」填那个合同：'
                 '钱算进那个合同的应收（收款、发票看合同那一行）；不填就是单独一张单，资金台帐收这张单的钱「关联单号」填单号。业务模块空着＝按合同'
                 '（没挂合同＝配件）；开票公司、要发票、账期空着按合同或客户；税率（淡绿）按开票公司和模块带出来。维保人（收款人）填了就算维保提成：'
                 '采购金额（淡绿＝【配件单】「用在」填了这张单单号的金额，可以改）、减税费＝金额×税费率（淡绿：按开票公司，她的 15%／10%）、'
                 '利润＝金额－采购金额－减税费、维保提成＝利润×提成比例（淡绿：按人员表，默认 50%）。减税费、采购金额只用来算提成（利润表的配件成本在配件单，'
                 '税按资金台帐交的）；维保提成进利润表、资产负债表「应付维保提成」，付的时候资金台帐记「付维保提成」、经手人填维保人。'
                 '不要在中间插行，在下面空行接着填。' if sf else
                 '买配件开一张配件单登一张：一项一行，同一张单的几行单号一样（本单合计、已付、未付在第一行）。金额（淡绿）＝数量×单价，可以直接改填。'
                 '买了直接用掉，不做进销存：「用于模块」空着＝按用在哪（没填＝维修保养）；用在哪个合同（销售安装或维保合同号）或哪张收费单（收费单号）、'
                 '哪台电梯可以填：填了销售安装合同就算进那个项目的成本（项目验收才算成本），维保合同＝那个维保合同的成本，收费单＝那张单的采购金额（算维保提成）。'
                 '跟供应商签了采购合同、按单结算的，「采购合同号」填那个合同：钱算进那个采购合同的应付（付款、收票看合同那一行）；'
                 '不填就是单独一张单，资金台帐付这张单的钱「关联单号」填单号。签约公司、要发票、账期空着按合同或供应商；税率（淡绿）先带 13%，不对就改。'
                 '不要在中间插行，在下面空行接着填。')
    w = {'no': 13, 'date': 16, pk: 16, 'co': 9, 'item': 18, 'spec': 12, 'qty': 7, 'price': 10, 'amt': 12, 'rate': 7, 'need': 7, 'term': 8,
         'mod': 9, 'elev': 14, 'note': 16, 'stot': 12, 'tip': 44}
    w.update({'con': 14, 'srecv': 12, 'sbal': 12, 'wr': 9, 'cost': 12, 'trate': 9, 'tcr': 9, 'tax': 10, 'profit': 11, 'tc': 11,
              'lastrec': 16} if sf else {'ca': 14, 'use': 16, 'spaid': 12, 'sbal': 12})
    last = list_sheet(ws, spec, C, inputs, hidden, r1, sh_title, note_text, w, 'D4', TAB_BLUE, note_h=104,
                      fmts={'date': DATE_CN, 'qty': GEN, 'price': GEN, 'term': GEN, 'elev': '@'})
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    side = 1 if sf else 2
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'OR({tr(c("no"))}<>"",{tr(c("date"))}<>"",{tr(c(pk))}<>"",{tr(c("item"))}<>"")'
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY0)
        if sf:
            m = c('mod_i')
            v = f'CHOOSE(MIN({m},3),INDEX(公司税1,{c("co_i")}),INDEX(公司税2,{c("co_i")}),INDEX(公司税3,{c("co_i")}))'
            calc_cell(ws, r, C['rate'], f'=IF(OR(NOT({used}),{c("co_i")}=0,{m}=0),"",IF({v}&""="","",{v}))', RATE)
            pjs = f'SUMIFS({S(PJ, PJc, "amt_u", PJ1)},{S(PJ, PJc, "usf", PJ1)},{esc(c("key"))},{S(PJ, PJc, "ok", PJ1)},1)'
            calc_cell(ws, r, C['cost'], f'=IF(AND({c("first")}=1,{used},{tr(c("no"))}<>""),IF({pjs}=0,"",{pjs}),"")', MONEY0)
            pr = f'INDEX(公司配件税费率,{c("co_i")})'
            calc_cell(ws, r, C['trate'], f'=IF(NOT({used}),"",IF({c("co_i")}=0,0.15,IF(ISNUMBER({pr}),{pr},0.15)))', RATE)
            calc_cell(ws, r, C['tcr'], f'=IF(OR(NOT({used}),{tr(c("wr"))}=""),"",IF({c("wr_i")}=0,默认提成,INDEX(人员提成,{c("wr_i")})))', RATE)
        else:
            calc_cell(ws, r, C['rate'], f'=IF({used},0.13,"")', RATE)
        lp = c('lp')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            pname: '=' + idx(c(pk), plist),
            'key': f'=IF({tr(c("no"))}="","#行"&ROW(),{key_of(c("no"))})',
            'first': f'=IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${r1},0)={i},1,0)',
            'ck': '=' + key_of(c('con' if sf else 'ca')),
            'amt_u': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
            'rate_u': '=' + rate_of(c('rate')),
            'due': f'=IF({c("date_u")}=0,0,EDATE({c("date_u")},{c("term_u")}))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c(pname)}>0,ISNUMBER({c("amt")})),1,0)',
            'rn': f'=IF({c("ok")}=1,ROW(),0)',
        }
        ok = c('ok')
        ck = c('ck')
        if sf:
            own_c = lambda nm_: (f'IFERROR(IF(INDEX({nm_}有效,MATCH({esc(ck)},{nm_}键,0))=1,INDEX({nm_}客户,MATCH({esc(ck)},{nm_}键,0)),-1),-1)')
            f['lt'] = (f'=IF(OR({ck}="",{c(pname)}=0),0,IF({own_c("销售合同")}={c(pname)},1,IF({own_c("维保合同")}={c(pname)},2,0)))')
            f['lp'] = (f'=IF({c("lt")}=1,MATCH({esc(ck)},销售合同键,0),IF({c("lt")}=2,MATCH({esc(ck)},维保合同键,0),0))')
            att = lambda a1, a2, other: f'IF({c("lt")}=1,INDEX(销售合同{a1},{lp}),IF({c("lt")}=2,INDEX(维保合同{a2},{lp}),{other}))'
            f['lk'] = f'=IF({c("lt")}>0,{ck},"")'
            f['co_i'] = f'=IF({tr(c("co"))}<>"",{idx(c("co"), "公司")},{att("公司", "公司", "IF(INDEX(公司,1)<>" + chr(34) * 2 + ",1,0)")})'
            f['mod_i'] = f'=IF({tr(c("mod"))}<>"",{mod_index(c("mod"))},IF({c("lt")}=1,1,IF({c("lt")}=2,2,3)))'
            own_need = (f'IF({c(pname)}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX(客户要票,{c(pname)}))))')
            own_term = f'IF(ISNUMBER({c("term")}),{c("term")},IF({c(pname)}=0,默认账期,INDEX(客户账期,{c(pname)})))'
            f['need_u'] = '=' + att('要票', '要票', own_need)
            f['term_u'] = '=' + att('账期', '账期', own_term)
            lt = c('lt')
            f.update({
                'cslot': f'=IF({lt}=1,{lp},IF({lt}=2,{N_XA}+{lp},0))',
                'pc': f'=IF({lt}=1,INDEX(销售合同项目确认日,{lp}),0)',
                'slot': f'=IF({lt}=1,INDEX(销售合同项目首行,{lp}),IF({lt}=2,{N_XA}+{lp},0))',
                'dfr': f'=IF({lt}=1,1,0)',
                'lc': f'=IF({ok}=0,0,IF(OR({lt}=1,{c("mod_i")}=1),1,IF({c("mod_i")}=2,3,4)))',
                'rd': f'=IF({ok}=0,0,IF({c("dfr")}=1,IF({c("pc")}=0,0,MAX({c("date_u")},{c("pc")})),{c("date_u")}))',
                'wr_i': '=' + idx(c('wr'), '人员'),
                'trate_u': f'=IF({rate_of(c("trate"))}="",0,{rate_of(c("trate"))})',
                'tax': f'=IF({ok}=0,"",ROUND({c("amt_u")}*{c("trate_u")},2))',
                'profit': f'=IF({ok}=0,"",ROUND({c("amt_u")}-N({c("cost")})-N({c("tax")}),2))',
                'tc': f'=IF(OR({ok}=0,{c("wr_i")}=0),"",ROUND(MAX(0,N({c("profit")}))*{pct(c("tcr"))},2))',
                'tc_u': f'=N({c("tc")})',
            })
        else:
            f['lt'] = (f'=IF(OR({ck}="",{c(pname)}=0),0,IF(IFERROR(IF(INDEX(采购合同有效,MATCH({esc(ck)},采购合同键,0))=1,'
                       f'INDEX(采购合同供应商,MATCH({esc(ck)},采购合同键,0)),-1),-1)={c(pname)},1,0))')
            f['lp'] = f'=IF({c("lt")}=1,MATCH({esc(ck)},采购合同键,0),0)'
            att = lambda a1, other: f'IF({c("lt")}=1,INDEX(采购合同{a1},{lp}),{other})'
            f['lk'] = f'=IF({c("lt")}>0,{ck},"")'
            uk = key_of(c('use'))
            u1, u2, u3 = pos(uk, '销售合同键'), pos(uk, '维保合同键'), pos(uk, '收费单键')
            ut, up, at, ap = c('ut'), c('up'), c('at'), c('ap')
            f.update({
                'ut': (f'=IF({uk}="",0,IF(AND({u1}>0,INDEX(销售合同有效,MAX(1,{u1}))=1),1,IF(AND({u2}>0,INDEX(维保合同有效,MAX(1,{u2}))=1),2,'
                       f'IF(AND({u3}>0,INDEX(收费单有效,MAX(1,{u3}))=1),3,0))))'),
                'up': f'=IF({ut}=1,{u1},IF({ut}=2,{u2},IF({ut}=3,{u3},0)))',
                'use_k': f'=IF(OR({ut}=1,{ut}=2),{uk},"")',
                'usf': f'=IF({ut}=3,{uk},"")',
                'at': (f'=IF(OR({ut}=1,{ut}=2),{ut},IF({ut}=3,INDEX(收费单挂合同,{up}),IF({c("lt")}=1,INDEX(采购合同关联类,{lp}),0)))'),
                'ap': (f'=IF(OR({ut}=1,{ut}=2),{up},IF({ut}=3,INDEX(收费单合同行,{up}),IF({c("lt")}=1,INDEX(采购合同关联行,{lp}),0)))'),
                'pc': f'=IF({at}=1,INDEX(销售合同项目确认日,{ap}),0)',
                'slot': f'=IF({at}=1,INDEX(销售合同项目首行,{ap}),IF({at}=2,{N_XA}+{ap},0))',
                'cslot': f'=IF({c("lt")}=1,{N_XA + N_WB}+{lp},0)',
                'dfr': f'=IF({at}=1,1,0)',
                'lc': f'=IF({ok}=0,0,IF(OR({at}=1,{c("mod_i")}=1),8,IF({c("mod_i")}=2,9,IF({c("mod_i")}=3,10,13))))',
                'rd': f'=IF({ok}=0,0,IF({c("dfr")}=1,IF({c("pc")}=0,0,MAX({c("date_u")},{c("pc")})),{c("date_u")}))',
            })
            f['co_i'] = f'=IF({tr(c("co"))}<>"",{idx(c("co"), "公司")},{att("公司", "IF(INDEX(公司,1)<>" + chr(34) * 2 + ",1,0)")})'
            f['mod_i'] = (f'=IF({tr(c("mod"))}<>"",{mod_index(c("mod"))},IF({at}=1,1,IF({at}=2,2,IF({ut}=3,INDEX(收费单模块,{up}),2))))')
            own_need = (f'IF({c(pname)}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX(供应商要票,{c(pname)}))))')
            own_term = f'IF(ISNUMBER({c("term")}),{c("term")},IF({c(pname)}=0,默认账期,INDEX(供应商账期,{c(pname)})))'
            f['need_u'] = '=' + att('要票', own_need)
            f['term_u'] = '=' + att('账期', own_term)
        f['own'] = f'=IF({c("lk")}<>"",{c("lk")},{c("key")})'
        first, alone = c('first'), f'{c("lt")}=0'
        stot = f'ROUND(SUMIFS(${C["amt_u"]}${R0}:${C["amt_u"]}${r1},${C["key"]}${R0}:${C["key"]}${r1},{esc(c("key"))},${C["ok"]}${R0}:${C["ok"]}${r1},1),2)'
        money = 'recv' if sf else 'paid'
        got = f'SUMIFS({rng(ZJ, ZJc[money], R0, ZJ1)},{rng(ZJ, ZJc["ik"], R0, ZJ1)},{esc(c("key"))},{rng(ZJ, ZJc["date_u"], R0, ZJ1)},"<="&截止)'
        tzk = (f'SUMIFS({rng(TZ, TZc["amt_u"], R0, TZ1)},{rng(TZ, TZc["ik"], R0, TZ1)},{esc(c("key"))},{rng(TZ, TZc["sd"], R0, TZ1)},{side},'
               f'{rng(TZ, TZc["date_u"], R0, TZ1)},"<="&截止)')
        sgot = 'srecv' if sf else 'spaid'
        f.update({
            'stot': f'=IF(AND({first}=1,{used}),{stot},"")',
            sgot: f'=IF(AND({first}=1,{alone},{used}),{got},"")',
            'sbal': f'=IF(AND({first}=1,{alone},{used}),ROUND({c("stot")}+{tzk}-{c(sgot)},2),"")',
        })
        if sf:
            lastrec = (f'_xlfn.MAXIFS({rng(ZJ, ZJc["date_u"], R0, ZJ1)},{rng(ZJ, ZJc["ik"], R0, ZJ1)},{esc(c("key"))},'
                       f'{rng(ZJ, ZJc["recv"], R0, ZJ1)},"<>0",{rng(ZJ, ZJc["date_u"], R0, ZJ1)},"<="&截止)')
            f['lastrec'] = f'=IF(AND({first}=1,{alone},{used}),{maxdate(lastrec)},"")'
            lr_rng = f'${C["lastrec"]}${R0}:${C["lastrec"]}${r1}'
            f['lrc'] = (f'=IF(OR({ok}=0,{c("lt")}>0),0,N(IF({first}=1,{c("lastrec")},'
                        f'INDEX({lr_rng},MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${r1},0)))))')
        firstp = f'INDEX(${C[pname]}${R0}:${C[pname]}${r1},MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${r1},0))'
        checks = datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的欠款填在' + ('【客户】期初应收）' if sf else '【供应商】期初应付）')) + [
            (f'{tr(c(pk))}=""', f'没填{plist}'),
            (f'{c(pname)}=0', f'{plist}不在【{plist}】表（新{plist}先加进去）'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填数量、单价，或者直接填金额）'),
            (f'AND({c("first")}=0,{firstp}<>{c(pname)})', f'同一个单号前面那一行的{plist}不一样'),
        ]
        if sf:
            checks += [
                (f'AND({tr(c("no"))}<>"",OR(ISNUMBER(MATCH({esc(c("key"))},销售合同键,0)),ISNUMBER(MATCH({esc(c("key"))},维保合同键,0))))',
                 '单号跟合同号重复（收款、发票分不清）'),
                (f'AND({c("lt")}=0,{c("ck")}<>"",OR(IFERROR(INDEX(销售合同客户,MATCH({esc(c("ck"))},销售合同键,0)),{c(pname)})<>{c(pname)},'
                 f'IFERROR(INDEX(维保合同客户,MATCH({esc(c("ck"))},维保合同键,0)),{c(pname)})<>{c(pname)}))',
                 '关联合同是别的客户的（按单独一张收费单算）'),
                (f'AND({tr(c("cost"))}<>"",NOT(ISNUMBER({c("cost")})))', '采购金额要填数字'),
                (f'AND({tr(c("trate"))}<>"",{rate_of(c("trate"))}="")', '税费率要填数字（15% 这样）'),
                (f'AND({tr(c("tcr"))}<>"",NOT(ISNUMBER({c("tcr")})))', '提成比例要填数字（50% 这样）'),
            ]
        else:
            checks += [
                (f'AND({tr(c("no"))}<>"",ISNUMBER(MATCH({esc(c("key"))},采购合同键,0)))', '单号跟采购合同号重复（付款、发票分不清）'),
                (f'AND({c("lt")}=0,{c("ck")}<>"",IFERROR(INDEX(采购合同供应商,MATCH({esc(c("ck"))},采购合同键,0)),{c(pname)})<>{c(pname)})',
                 '采购合同是别的供应商的（按单独一张配件单算）'),
            ]
        checks += [
            (f'AND({tr(c("co"))}<>"",{c("co_i")}=0)', ('开票公司' if sf else '签约公司') + '不在【基础资料】的开票公司表'),
            (f'AND({tr(c("mod"))}<>"",{c("mod_i")}=0)', '业务模块只选 销售安装、维修保养、配件'),
            (f'AND({tr(c("rate"))}<>"",{c("rate_u")}="")', '税率要填数字（13% 这样）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND({tr(c("term"))}<>"",NOT(ISNUMBER({c("term")})))', '账期填月数（例如 3）'),
            (f'AND({c("ck")}<>"",{c("lt")}=0,{"OR(ISNUMBER(MATCH(" + esc(c("ck")) + ",销售合同键,0)),ISNUMBER(MATCH(" + esc(c("ck")) + ",维保合同键,0)))" if sf else "ISNUMBER(MATCH(" + esc(c("ck")) + ",采购合同键,0))"})',
             '注意：关联的合同那一行有问题（看合同表的提示），先按单独一张' + ('收费单' if sf else '配件单') + '算'),
            (f'AND({c("ck")}<>"",{c("lt")}=0)', ('注意：关联合同号在【销售安装合同】【维保合同】里找不到（按单独一张收费单算）' if sf else
                                              '注意：采购合同号在【采购合同】里找不到（按单独一张配件单算）')),
        ]
        if sf:
            checks += [
                (f'AND({tr(c("wr"))}<>"",{c("wr_i")}=0)', '注意：维保人不在【基础资料】人员表（不算提成）'),
                (f'AND({ok}=1,{c("wr_i")}>0,N({c("profit")})<0)', '注意：利润是负数（采购金额＋减税费比金额多），提成算 0'),
            ]
        else:
            checks.append((f'AND({tr(c("use"))}<>"",{c("ut")}=0)', '注意：用在哪个合同／收费单：号码找不到（不算进合同成本）'))
        checks += [
            (f'{tr(c("item"))}=""', '注意：没填' + ('内容' if sf else '配件名称')),
            (f'AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")}),ABS({c("amt_u")}-ROUND(N({c("qty")})*N({c("price")}),2))>0.005)',
             '注意：金额≠数量×单价（手改过的）'),
            (f'AND({tr(c("rate"))}="",{c("ok")}=1)', '注意：没有税率'),
            (f'AND({c("lt")}>0,{c("first")}=1)', '（挂在合同上：收款、发票看合同那一行）' if sf else '（挂在采购合同上：付款、收票看合同那一行）'),
        ]
        f['tip'] = codechain(checks, empty_if=f'NOT({used})')
        f['err'] = err_flag(c('tip'))
        fm2 = {'date_u': DATE, 'key': None, 'ck': None, 'lk': None, 'own': None, 'use_k': None, 'usf': None, 'amt_u': MONEY, 'rate_u': RATE,
               'due': DATE, 'stot': MONEY, sgot: MONEY, 'sbal': MONEY, 'tax': MONEY, 'profit': MONEY, 'tc': MONEY, 'tc_u': MONEY,
               'trate_u': RATE, 'pc': DATE, 'rd': DATE, 'lastrec': DATE_CN, 'lrc': DATE}
        put(ws, r, C, f, hidden, fm2)
    finish(ws, C, hidden, C['tip'], r1, last)
    print_to_last(ws, [C['no'], C['date'], C[pk], C['item']], C['err'], last, r1)
    dv(ws, f'=L_{plist}', f'{C[pk]}{R0}:{C[pk]}{r1}', warn=True)
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{r1}')
    dv(ws, ','.join(MODS[:3]), f'{C["mod"]}{R0}:{C["mod"]}{r1}')
    dv(ws, RATE_TXT, f'{C["rate"]}{R0}:{C["rate"]}{r1}', stop=False)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{r1}')
    if sf:
        dv(ws, '=L_人员', f'{C["wr"]}{R0}:{C["wr"]}{r1}', stop=False)
        dv(ws, '15%,10%', f'{C["trate"]}{R0}:{C["trate"]}{r1}', stop=False)


def sf(ws):
    _slip(ws, 'sf')


def pj(ws):
    _slip(ws, 'pj')


# ===================================================================== 检验检测费（替客户付检测费、再向客户收）
def jy(ws):
    C = JYc
    last = list_sheet(ws, JY_SPEC, C, JY_INPUT, JY_HIDDEN, JY1, f'{CO} · 检验检测费（替客户付给检测单位、再向客户收；她的「检验费用表」）',
                      '每一次检验（检测）登一行：日期、检测单位（供应商，例如 浙江检测科技有限公司）、维保单位（客户）、维保合同号（淡绿：这个客户只有一个维保合同就带）、'
                      '电梯台数和出厂编号（或说明）、付款内容、应付金额（付给检测单位的）、应收金额（淡绿＝应付金额：向客户收多少；不向客户收的填 0）、'
                      '发票收到日期、经办人。单号（淡绿）自动编（检1、检2…，可以改）：资金台帐付检测单位的钱、收客户的钱，关联单号都填这个单号，'
                      '这一行就看得到已付、未付、已收、未收。应付记检测单位的应付、应收记客户的应收（进应收应付账款、账龄）；利润表算营业收入、营业成本的'
                      '「检验检测费」（日期那天），挂了维保合同的算进那个维保合同的损益。不进发票跟踪（只是代收代付）。不要在中间插行。',
                      {'no': 9, 'date': 16, 'sup': 18, 'cus': 18, 'wb': 14, 'units': 7, 'elev': 22, 'item': 10, 'pay': 12, 'rec': 12,
                       'fdate': 16, 'hand': 9, 'payer': 14, 'note': 16, 'paid': 12, 'lastpay': 16, 'upaid': 12, 'got': 12, 'lastrec': 16,
                       'ugot': 12, 'state': 10, 'tip': 40},
                      'E4', TAB_BLUE, note_h=78, fmts={'date': DATE_CN, 'fdate': DATE_CN, 'pay': MONEY, 'units': GEN})
    S = lambda k: f'${C[k]}${R0}:${C[k]}${JY1}'
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    tz = lambda k: rng(TZ, TZc[k], R0, TZ1)
    for r in range(R0, JY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'OR({tr(c("date"))}<>"",{tr(c("sup"))}<>"",{tr(c("cus"))}<>"",{tr(c("pay"))}<>"")'
        calc_cell(ws, r, C['no'], f'=IF({used},"检"&(ROW()-{R0 - 1}),"")', GEN)
        calc_cell(ws, r, C['wb'], f'=IF({c("cus_i")}=0,"",IF(INDEX(客户维保合同数,{c("cus_i")})=1,INDEX(客户唯一维保合同,{c("cus_i")}),""))', GEN)
        calc_cell(ws, r, C['rec'], f'=IF(ISNUMBER({c("pay")}),{c("pay")},"")', MONEY)
        key = c('key')
        wk = key_of(c('wb'))
        wp = c('wbp')
        ok = c('ok')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'cus_i': '=' + idx(c('cus'), '客户'),
            'key': '=' + key_of(c('no')),
            'first': f'=IF({key}="",0,IF(MATCH({esc(key)},{S("key")},0)={i},1,0))',
            'dupk': (f'=IF({key}="",0,IF(OR(ISNUMBER(MATCH({esc(key)},销售合同键,0)),ISNUMBER(MATCH({esc(key)},维保合同键,0)),'
                     f'ISNUMBER(MATCH({esc(key)},采购合同键,0)),ISNUMBER(MATCH({esc(key)},收费单键,0)),ISNUMBER(MATCH({esc(key)},配件单键,0))),1,0))'),
            'wbp': '=' + pos(wk, '维保合同键'),
            'wb_i': f'=IF(AND({wp}>0,INDEX(维保合同客户,MAX(1,{wp}))={c("cus_i")},INDEX(维保合同有效,MAX(1,{wp}))=1),{wp},0)',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c("sup_i")}>0,{c("cus_i")}>0,ISNUMBER({c("pay")}),{key}<>"",{c("first")}=1,{c("dupk")}=0,'
                   f'OR({tr(c("rec"))}="",ISNUMBER({c("rec")}))),1,0)'),
            'pay_u': f'=IF({ok}=1,{c("pay")},0)',
            'rec_u': f'=IF({ok}=1,N({c("rec")}),0)',
            'sterm': f'=IF({c("sup_i")}=0,默认账期,INDEX(供应商账期,{c("sup_i")}))',
            'cterm': f'=IF({c("cus_i")}=0,默认账期,INDEX(客户账期,{c("cus_i")}))',
            'sdue': f'=IF({c("date_u")}=0,0,EDATE({c("date_u")},{c("sterm")}))',
            'cdue': f'=IF({c("date_u")}=0,0,EDATE({c("date_u")},{c("cterm")}))',
            'slot': f'=IF({c("wb_i")}>0,{N_XA}+{c("wb_i")},0)',
            'rn': f'=IF({ok}=1,ROW(),0)',
        }
        paid = f'SUMIFS({zj("paid")},{zj("ik")},{esc(key)},{zj("date_u")},"<="&截止)'
        got = f'SUMIFS({zj("recv")},{zj("ik")},{esc(key)},{zj("date_u")},"<="&截止)'
        adj = lambda sd: f'SUMIFS({tz("amt_u")},{tz("ik")},{esc(key)},{tz("sd")},{sd},{tz("date_u")},"<="&截止)'
        last_ = lambda money: maxdate(f'_xlfn.MAXIFS({zj("date_u")},{zj("ik")},{esc(key)},{zj(money)},"<>0",{zj("date_u")},"<="&截止)')
        up, ug = c('upaid'), c('ugot')
        f.update({
            'paid': f'=IF({ok}=0,"",{paid})',
            'lastpay': f'=IF({ok}=0,"",{last_("paid")})',
            'upaid': f'=IF({ok}=0,"",ROUND({c("pay_u")}+{adj(2)}-{c("paid")},2))',
            'got': f'=IF({ok}=0,"",{got})',
            'lastrec': f'=IF({ok}=0,"",{last_("recv")})',
            'ugot': f'=IF({ok}=0,"",ROUND({c("rec_u")}+{adj(1)}-{c("got")},2))',
            'state': (f'=IF({ok}=0,"",IF(AND(ABS({up})<0.005,ABS({ug})<0.005),"已结清",IF(AND(ABS({up})>=0.005,ABS({ug})>=0.005),"未付、未收",'
                      f'IF(ABS({up})>=0.005,"未付","未收"))))'),
        })
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的欠款填在【客户】【供应商】的期初）') + [
            (f'{tr(c("sup"))}=""', '没填检测单位'),
            (f'{c("sup_i")}=0', '检测单位不在【供应商】表（先加进去）'),
            (f'{tr(c("cus"))}=""', '没填维保单位'),
            (f'{c("cus_i")}=0', '维保单位不在【客户】表（先加进去）'),
            (f'NOT(ISNUMBER({c("pay")}))', '没填应付金额（付给检测单位的）'),
            (f'AND({tr(c("rec"))}<>"",NOT(ISNUMBER({c("rec")})))', '应收金额要填数字（不向客户收的填 0）'),
            (f'{key}=""', '没有单号'),
            (f'{c("first")}=0', '单号重复'),
            (f'{c("dupk")}=1', '单号跟合同号、收费单号、配件单号重复（收付款分不清）'),
            (optdate(c('fdate')), '发票收到日期不对'),
            (f'AND({wk}<>"",{wp}=0)', '注意：维保合同号在【维保合同】里找不到（不算进合同）'),
            (f'AND({wp}>0,{c("wb_i")}=0)', '注意：维保合同是别的客户的（不算进合同）'),
        ], empty_if=f'NOT({used})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, JY_HIDDEN, {'date_u': DATE, 'key': None, 'pay_u': MONEY, 'rec_u': MONEY, 'sdue': DATE, 'cdue': DATE, 'paid': MONEY,
                                     'upaid': MONEY, 'got': MONEY, 'ugot': MONEY, 'lastpay': DATE_CN, 'lastrec': DATE_CN, 'state': None})
    finish(ws, C, JY_HIDDEN, C['tip'], JY1, last)
    print_to_last(ws, [C['date'], C['sup'], C['cus'], C['pay']], C['err'], last, JY1)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{JY1}', warn=True)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{JY1}', warn=True)
    dv(ws, '=L_人员', f'{C["hand"]}{R0}:{C["hand"]}{JY1}', stop=False)
    cf_remind(ws, f'{C["state"]}{R0}:{C["state"]}{JY1}', f'LEFT(${C["state"]}{R0},1)="未"')


# ===================================================================== 应收应付调整
def tz(ws):
    C = TZc
    last = list_sheet(ws, TZ_SPEC, C, TZ_INPUT, TZ_HIDDEN, TZ1, f'{CO} · 应收应付调整（扣款、折让、结算差额、坏账核销…）',
                      '应收、应付要多算或少算一笔、又不是合同、收费单、配件单、检验费本身的，在这里登一行：应收（客户）或应付（供应商）、单位、金额（正数＝多要／多付，'
                      '负数＝少收／少付：例如客户扣了维保费 500 填 -500）。关联单号填合同号或单号：算进那个合同（单）、跟着它进利润表；空着＝只算这家的总账，'
                      '利润表算「收入调整」「成本调整」（坏账核销算营业外支出／营业外收入）。要发票的合同，调整也跟着改应开票金额。',
                      {'date': 16, 'side': 8, 'party': 16, 'ref': 15, 'amt': 13, 'kind': 10, 'note': 26, 'tip': 40},
                      'C4', TAB_BLUE, note_h=48, fmts={'date': DATE_CN, 'amt': MONEY})
    for r in range(R0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        key, sd = c('key'), c('sd')
        q1 = f'=IF({sd}=1,{pos(key, "销售合同键")},IF({sd}=2,{pos(key, "采购合同键")},0))'
        q2 = f'=IF({sd}=1,{pos(key, "维保合同键")},IF({sd}=2,{pos(key, "配件单键")},0))'
        q3 = f'=IF({sd}=1,{pos(key, "收费单键")},IF({sd}=2,{pos(key, "检验键")},0))'
        q4 = f'=IF({sd}=1,{pos(key, "检验键")},0)'
        qa = (c('q1'), c('q2'), c('q3'), c('q4'))
        att = lambda a: f'IF({sd}=1,{item_attr(1, qa, a)},IF({sd}=2,{item_attr(2, qa[:3], a)},{chr(34) * 2 if a == "ik" else 0}))'
        q1_, q2_, q3_, q4_ = qa
        need_item = (f'IF({sd}=1,IF({q1_}>0,INDEX(销售合同要票,{q1_}),IF({q2_}>0,INDEX(维保合同要票,{q2_}),IF({q3_}>0,INDEX(收费单要票,{q3_}),-1))),'
                     f'IF({q1_}>0,INDEX(采购合同要票,{q1_}),IF({q2_}>0,INDEX(配件单要票,{q2_}),-1)))')
        term_item = (f'IF({sd}=1,IF({q1_}>0,INDEX(销售合同账期,{q1_}),IF({q2_}>0,INDEX(维保合同账期,{q2_}),IF({q3_}>0,INDEX(收费单账期,{q3_}),-1))),'
                     f'IF({q1_}>0,INDEX(采购合同账期,{q1_}),IF({q2_}>0,INDEX(配件单账期,{q2_}),-1)))')
        party_need = f'IF({c("pi")}=0,0,IF({sd}=1,INDEX(客户要票,{c("pi")}),INDEX(供应商要票,{c("pi")})))'
        party_term = f'IF({c("pi")}=0,默认账期,IF({sd}=1,INDEX(客户账期,{c("pi")}),INDEX(供应商账期,{c("pi")})))'
        ik = c('ik')
        ok = c('ok')
        bad = f'{tr(c("kind"))}="坏账核销"'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'sd': f'=IF({tr(c("side"))}="应收",1,IF({tr(c("side"))}="应付",2,0))',
            'pi': f'=IF({sd}=1,{idx(c("party"), "客户")},IF({sd}=2,{idx(c("party"), "供应商")},0))',
            'key': '=' + key_of(c('ref')),
            'q1': q1, 'q2': q2, 'q3': q3, 'q4': q4,
            'ipi': '=' + att('pi'),
            'ik': f'=IF(AND({c("ipi")}>0,{c("ipi")}={c("pi")}),{att("ik")},"")',
            'ink': f'=IF({ik}="",0,{att("con")})',
            'mod_i': f'=IF({ik}="",0,{att("mod")})',
            'co_i': f'=IF({ik}="",0,{att("co")})',
            'need_u': f'=IF(AND({ik}<>"",{need_item}>=0),{need_item},{party_need})',
            'term_u': f'=IF(AND({ik}<>"",{term_item}>=0),{term_item},{party_term})',
            'due': f'=IF({c("date_u")}=0,0,EDATE({c("date_u")},{c("term_u")}))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{sd}>0,{c("pi")}>0,ISNUMBER({c("amt")})),1,0)',
            'amt_u': f'=IF({ok}=1,N({c("amt")}),0)',
            'slot': f'=IF({ik}="",0,{att("slot")})',
            'pc': f'=IF({ik}="",0,{att("pc")})',
            'dfr': f'=IF({ik}="",0,{att("dfr")})',
            'lc': f'=IF({ok}=0,0,IF({ik}<>"",{att("lc")},IF({sd}=1,IF({bad},20,7),IF({bad},19,14))))',
            'pa': f'=IF(OR({c("lc")}=19,{c("lc")}=20),-{c("amt_u")},{c("amt_u")})',
            'rd': f'=IF({c("lc")}=0,0,IF({c("dfr")}=1,IF({c("pc")}=0,0,MAX({c("date_u")},{c("pc")})),{c("date_u")}))',
            'rn': f'=IF({ok}=1,ROW(),0)',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算）') + [
            (f'{sd}=0', '应收／应付要选（应收＝客户，应付＝供应商）'),
            (f'{tr(c("party"))}=""', '没填单位'),
            (f'{c("pi")}=0', '单位不在' + '【客户】（应收）或【供应商】（应付）表'),
            (f'NOT(ISNUMBER({c("amt")}))', '没填金额'),
            (f'AND({c("key")}<>"",{c("ipi")}>0,{ik}="")', '关联单号是别的单位的合同（单）：没算进那个合同'),
            (f'AND({c("key")}<>"",{ik}="")', '注意：关联单号找不到（只算这家的总账）'),
            (f'AND({tr(c("kind"))}<>"",ISERROR(FIND({tr(c("kind"))},"{ADJ_KINDS}")))', '注意：类型不是常用的那几种'),
        ], empty_if=f'AND({c("date")}="",{tr(c("side"))}="",{tr(c("party"))}="",{tr(c("ref"))}="",{tr(c("amt"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, TZ_HIDDEN, {'date_u': DATE, 'key': None, 'ik': None, 'due': DATE, 'amt_u': MONEY, 'pa': MONEY, 'pc': DATE, 'rd': DATE})
    finish(ws, C, TZ_HIDDEN, C['tip'], TZ1, last)
    print_to_last(ws, [C['date'], C['party'], C['amt']], C['err'], last, TZ1)
    dv(ws, '应收,应付', f'{C["side"]}{R0}:{C["side"]}{TZ1}')
    dv(ws, ADJ_KINDS, f'{C["kind"]}{R0}:{C["kind"]}{TZ1}', stop=False)


# ===================================================================== 销项发票、进项发票（电子税务局导出的整张表贴进来）
def num(x):
    return f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥","")),0))'


def datev(x):
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月","-"),"日",""),"/","-")'
    return f'IF(ISNUMBER({x}),INT({x}),IFERROR(DATEVALUE(IFERROR(LEFT({s},FIND(" ",{s})-1),{s})),""))'


def fp(ws, kind):
    xx = kind == '销项'
    C = FPc
    r1 = XX1 if xx else JX1
    party = '客户' if xx else '供应商'
    other, ours = ('buy', 'sell') if xx else ('sell', 'buy')
    side = 1 if xx else 2
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'三家公司分别在电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表整张复制（带表头），'
             '贴到这张表 A4，下一次、下一家公司接着往下贴（重复贴的同一张票只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算基础信息）。'
             f'右边自动认出开票日期、金额、税额、税率，按{"购方" if xx else "销方"}名称对到{party}、按{"销方" if xx else "购方"}名称对到我们哪家公司；'
             f'对不上的在「对应单位」「开票公司」手选。「对应合同／单号」填这张票是哪个合同（或{"收费单" if xx else "配件单"}）的，'
             f'这家只有一个合同的自动带（淡绿，可改）：合同的已{"开" if xx else "收"}票就算得到。作废的票不算，红字发票（负数）照算。',
         C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(cc)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2
    labels = {'pick': f'对应{party}（手选；空＝自动）', 'party': f'对应{party}', 'co': '我方公司', 'copick': '开票公司\n（手选；空＝按名称）'}
    for k, h in FP_SPEC:
        head(ws, 3, C[k], labels.get(k, h), helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C['pick']: 13, C['ref']: 15, C['copick']: 10, C['party']: 13, C['co']: 9, C['date_u']: 16, C['amt']: 12, C['tax']: 11,
                C['total']: 13, C['rate']: 7, C['mod']: 9, C['use']: 6, C['tip']: 44})
    for r in range(R0, r1 + 1):
        inp(ws, r, C['pick'])
        inp(ws, r, C['copick'])
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    lst, nml = party, party + '开票名'
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['ref'], f'=IF({c("party_i")}=0,"",IF(INDEX({party}合同数,{c("party_i")})=1,INDEX({party}唯一合同,{c("party_i")}),""))', GEN)
        f = {'is_hdr': f'=IF(AND(COUNTIF({row(r)},"开票日期")>0,COUNTIF({row(r)},"金额")+COUNTIF({row(r)},"价税合计")>0),1,0)'}
        for k in ('date', 'no', 'code', 'no2', 'buy', 'sell', 'amt', 'tax', 'total', 'status', 'kind', 'goods', 'rate'):
            m = '0'
            for nm_ in reversed(FP_NAMES[k]):
                m = f'IFERROR(MATCH("{nm_}",{row(r)},0),{m})'
            prev = str(FP_DEFAULT[k]) if r == R0 else f'{C["p_" + k]}{r - 1}'
            f['p_' + k] = f'=IF({c("is_hdr")}=1,{m},{prev})'
        v = lambda k: f'IF({c("p_" + k)}=0,"",INDEX({row(r)},1,{c("p_" + k)}))'
        f.update({
            # "#" in front: Excel's COUNTIF/COUNTIFS read a 20-digit 数电发票号码 as a number and compare only 15 digits
            'no': (f'=IF({c("is_hdr")}=1,"",IF(TRIM({v("no")}&""&{v("code")}&""&{v("no2")}&"")="","",'
                   f'"#"&TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&""))))'),
            'other': f'=IF({c("is_hdr")}=1,"",TRIM({v(other)}&""))',
            'ours': f'=IF({c("is_hdr")}=1,"",TRIM({v(ours)}&""))',
            'amt': f'=IF({c("data")}=0,"",{num(v("amt"))})',
            'tax': f'=IF({c("data")}=0,"",{num(v("tax"))})',
            'status': f'=IF({c("is_hdr")}=1,"",TRIM({v("status")}&""))',
            'kind': f'=IF({c("is_hdr")}=1,"",TRIM({v("kind")}&""))',
            'goods': f'=IF({c("is_hdr")}=1,"",TRIM({v("goods")}&""))',
            'rtxt': f'=IF({c("is_hdr")}=1,"",TRIM({v("rate")}&""))',
            'fmt': f'=IF({c("p_goods")}>0,"明细","基础")',
            'data': (f'=IF({c("is_hdr")}=1,0,IF(AND({c("no")}<>"",OR({num(v("amt"))}<>0,{num(v("tax"))}<>0,{num(v("total"))}<>0)),1,0))'),
            'date_u': f'=IF({c("data")}=0,"",{datev(v("date"))})',
            'total': f'=IF({c("data")}=0,"",IF({c("p_total")}>0,{num(v("total"))},{num(v("amt"))}+{num(v("tax"))}))',
            'dkey': (f'=IF({c("data")}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT(N({c("amt")}),"0.00")&"|"&TEXT(N({c("tax")}),"0.00"))'),
        })
        dup = f'COUNTIF(${C["dkey"]}$3:{C["dkey"]}{r - 1},{esc(c("dkey"))})>0'
        basic = (f'AND({c("fmt")}="明细",COUNTIFS(${C["no"]}${R0}:${C["no"]}${r1},{esc(c("no"))},${C["fmt"]}${R0}:${C["fmt"]}${r1},"基础",'
                 f'${C["data"]}${R0}:${C["data"]}${r1},1)>0)')
        void = f'ISNUMBER(FIND("作废",{c("status")}))'
        f['use'] = (f'=IF({c("data")}=0,0,IF(NOT(ISNUMBER({c("date_u")})),0,IF({c("date_u")}<开账日,0,IF({void},0,IF({dup},0,'
                    f'IF({basic},0,1))))))')
        pk = tr(c('pick'))
        contain = f'IFERROR(LOOKUP(2,1/(ISNUMBER(SEARCH({lst},{c("other")}))*(LEN({lst})>=2)),ROW({lst})-{R0 - 1}),0)'
        f['party_i'] = (f'=IF({c("data")}=0,0,IF({pk}<>"",IFERROR(MATCH({esc(pk)},{lst},0),0),IF({c("other")}="",0,'
                        f'IFERROR(MATCH({esc(c("other"))},{nml},0),IFERROR(MATCH({esc(c("other"))},{lst},0),{contain})))))')
        f['party'] = f'=IF({c("party_i")}=0,"",INDEX({lst},{c("party_i")})&"")'
        cp = tr(c('copick'))
        f['co_i'] = (f'=IF({c("data")}=0,0,IF({cp}<>"",IFERROR(MATCH({esc(cp)},公司,0),0),IF({c("ours")}="",0,'
                     f'IFERROR(MATCH({esc(c("ours"))},公司全称,0),IFERROR(MATCH({esc(c("ours"))},公司,0),0)))))')
        f['co'] = f'=IF({c("co_i")}=0,"",INDEX(公司,{c("co_i")})&"")'
        key = c('rkey')
        f['rkey'] = '=' + key_of(c('ref'))
        f['q1'] = f'={pos(key, "销售合同键" if xx else "采购合同键")}'
        f['q2'] = f'={pos(key, "维保合同键" if xx else "配件单键")}'
        f['q3'] = f'={pos(key, "收费单键")}' if xx else '=0'
        qs = (c('q1'), c('q2'), c('q3'))
        f['ipi'] = '=' + item_attr(side, qs, 'pi')
        f['ik'] = f'=IF(AND({c("ipi")}>0,{c("ipi")}={c("party_i")}),{item_attr(side, qs, "ik")},"")'
        f['mod_i'] = f'=IF({c("ik")}="",0,{item_attr(side, qs, "mod")})'
        f['islot'] = f'=IF({c("ik")}="",0,{item_attr(side, qs, "islot")})'
        f['mod'] = f'={mod_name(c("mod_i"))}'
        rt = c('rtxt')
        f['rate_u'] = (f'=IF({c("data")}=0,"",IF(ISNUMBER({rate_of(rt)}),{rate_of(rt)},IF(N({c("amt")})=0,"",ROUND(N({c("tax")})/N({c("amt")}),3))))')
        ru = c('rate_u')
        rb = '7'
        for n_, rv in reversed(list(enumerate(RATES, 1))):
            rb = f'IF(ROUND({ru},2)={rv},{n_},{rb})'
        f['rb'] = f'=IF({ru}="",7,{rb})'
        f['rate'] = f'={ru}'
        f['first'] = (f'=IF({c("use")}=0,0,IF(COUNTIFS(${C["no"]}$3:{C["no"]}{r - 1},{esc(c("no"))},${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0))')
        f['rn'] = f'=IF({c("use")}=1,ROW(),0)'
        chain = codechain([
            (f'NOT(ISNUMBER({c("date_u")}))', '开票日期认不出来（这行不算）'),
            (f'{c("date_u")}<开账日', '（开账以前开的票，不算：开账那天还没' + ('开的票填在【客户】期初未开票）' if xx else '来的票填在【供应商】期初未收票）')),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'AND({pk}<>"",{c("party_i")}=0)', f'手选的{party}不在【{party}】表'),
            (f'{c("party_i")}=0', f'{"购方" if xx else "销方"}名称对不上{party}：在「对应{party}」手选，或者在【{party}】表填开票名称'),
            (f'AND({cp}<>"",{c("co_i")}=0)', '手选的开票公司不在【基础资料】的开票公司表'),
            (f'{c("co_i")}=0', f'{"销方" if xx else "购方"}名称对不上我们的公司：在「开票公司」手选，或者到【基础资料】填公司全称'),
            (f'AND({c("rkey")}<>"",{c("ipi")}>0,{c("ik")}="")', '对应合同／单号是别的单位的（没算进那个合同）'),
            (f'AND({c("rkey")}<>"",{c("ik")}="")', '注意：对应合同／单号找不到（只算这家的总账）'),
            (f'AND({c("rkey")}="",INDEX({party}合同数,MAX(1,{c("party_i")}))>1)', '注意：这家有几个合同：对应合同／单号填一下，合同的已开票才算得到'),
            (f'INDEX({party}要票,MAX(1,{c("party_i")}))=0', f'注意：这家在【{party}】表设的是不要发票'),
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ])[1:]
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",{chain}))'
        f['err'] = err_flag(c('tip'))
        text_keys = ('no', 'other', 'ours', 'status', 'kind', 'goods', 'rtxt', 'fmt', 'dkey', 'rkey', 'ik')
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, None if k in text_keys else (RATE if k == 'rate_u' else INT))
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEY, 'amt': MONEY, 'tax': MONEY, 'use': USE_FMT, 'rate': RATE}.get(k))
    tip_rules(ws, C['tip'], R0, r1)
    for k in FP_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, f'=L_{party}', f'{C["pick"]}{R0}:{C["pick"]}{r1}', warn=True)
    dv(ws, '=L_公司', f'{C["copick"]}{R0}:{C["copick"]}{r1}')
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
