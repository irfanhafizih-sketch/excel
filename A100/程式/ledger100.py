"""A100 report book, hidden 底稿 sheets (everything as of the 首页 dates: 起日 / 止日).
合同底稿: one row per contract slot — 销售安装合同 (rows 1..N_XA), 维保合同 (next N_WB), 采购合同 (last N_CA) in the entry book's order.
Each row works its contract out again with calc100 (the same pieces the entry book uses) at 起日−1, 止日, 年初前, the overdue lines
(止日 − 账期, and 3 / 6 / 12 months before that) and, for 维保, the first and last day of 止日's month; then 收付款 and 发票 by the contract's
key, 质保金, status and the flags + running counts the visible lists use. For the 利润表 each row also has its line (lc), the project
slot, the recognition days of its five milestones (MAX(day, 项目确认日) for the projects, the day itself otherwise; 维保 by contract
month) and what it recognised by 起前 / 止日 / 年初前 / each month end of 止日's year; for the 资产负债表 its 预收 / 在建成本 / 维保差额.
客户底稿 / 供应商底稿: one row per customer / supplier: 期初、本期、期末 (and 年初), the overdue buckets (all of this party's money against
everything due, oldest first), 质保金, 未开票.  发票底稿: 开票公司 × 税率.  台账底稿: the elevators whose 年检 is due."""
from rbase100 import *
from calc100 import esc, ms_own, ms_gross, ms_rec, wb_cnt, wb_y, wb_n, wb_amt, wb_rec, wb_rec_me, mod_name

NODE = (1, 2, 3, 4, 5)
REC_PTS = ['rec_b', 'rec_e', 'rec_y'] + [f'rec_m{k}' for k in range(1, 12)]
DM = [f'dm{k}' for k in range(1, 13)]
HD_COLS = ([('i', '序'), ('gi', '全序'), ('typ', '类'), ('side', '方'), ('ok', '有效'), ('no', '合同号'), ('key', '键'), ('pi', '单位序'), ('party', '单位'),
            ('mod_i', '模块序'), ('mod', '模块'), ('co_i', '公司序'), ('co', '公司'), ('sdate', '签订'), ('total', '合同额'),
            ('need', '要票'), ('term', '账期'), ('rate', '税率'), ('status', '状态原文'), ('proj', '项目'), ('xtype', '合同类型'),
            ('pre', '开账前'), ('oc', '开账未收'), ('oi', '开账未开票')]
           + [(f'a{j}', f'节点额{j}') for j in NODE] + [(f'd{j}', f'节点日{j}') for j in NODE]
           + [('S', '起'), ('E', '止'), ('end0', '原终止'), ('k', '周期'), ('tmu', '期初'), ('sym', '起年月'), ('sd', '起日'),
              ('M', '月数'), ('N', '期数'), ('fee', '月费'), ('units', '台数'), ('cnt', '台账台数'), ('wr', '维保人'),
              ('xd', '逾期线'), ('x3', '逾期线3'), ('x6', '逾期线6'), ('x12', '逾期线12'),
              ('c0', '计数0'), ('c1', '计数1'), ('cd', '计数d'), ('c3', '计数3'), ('c6', '计数6'), ('c12', '计数12'), ('cm0', '计数月初'),
              ('cm1', '计数月末'), ('cY', '计数年初'),
              ('o0', '起前应收'), ('o1', '止日应收'), ('od0', '到期'), ('od3', '到期3'), ('od6', '到期6'), ('od12', '到期12'),
              ('om0', '月初前'), ('om1', '月末'), ('oY', '年初前应收'), ('n1', '已到期数'),
              ('ext0', '单据调整起前'), ('ext1', '单据调整止日'), ('extd', '单据调整到期'), ('extY', '单据调整年初'),
              ('bx0', '起前应收(不含开账)'), ('bx1', '止日应收(不含开账)'), ('bxY', '年初应收(不含开账)'), ('b0', '期初应收'), ('b1', '期末应收'),
              ('bd', '到期应收'), ('nb0', '起前应开票'), ('nb1', '止日应开票'), ('r0', '期初收付'), ('r1', '期末收付'), ('bal1', '未收付'),
              ('od', '逾期'), ('inv0', '期初开票'), ('inv1', '期末开票'), ('uninv', '未开票'),
              ('ret', '质保金'), ('retr', '质保金已收'), ('retl', '质保金未收'), ('rstat', '质保状态'), ('rdays', '质保逾期天'),
              ('left', '合同还没收'), ('state', '状态'), ('nextd', '下次收费'), ('days', '剩余天'), ('billm', '本月应收'),
              ('lc', '利润表行'), ('dfr', '递延'), ('slot', '项目槽'), ('pc', '项目确认日'), ('phead', '项目首行')]
           + [(f'g{j}', f'确认日{j}') for j in NODE]
           + [('Ro', '开账前确认(维保)')] + [(k, k) for k in REC_PTS] + [('dp', '本期确认'), ('dy', '本年确认')] + [(k, k) for k in DM]
           + [('gmE', '止日节点'), ('gmY', '年初节点'), ('gmO', '开账节点'), ('posE', '止日差额'), ('posY', '年初差额'), ('posO', '开账差额'),
              ('wfm', '分户月'), ('wfk', '分户键'),
              ('act_c', '列合同'), ('k_c', '累计合同'), ('act_r1', '列应收质保'), ('k_r1', '累计应收质保'), ('act_r2', '列应付质保'),
              ('k_r2', '累计应付质保'), ('act_i1', '列销项'), ('k_i1', '累计销项'), ('act_i2', '列进项'), ('k_i2', '累计进项'),
              ('act_b', '列本月收费'), ('k_b', '累计本月收费'), ('act_e', '列到期'), ('k_e', '累计到期')])
HDc = cols_of(HD_COLS)
HD_TEXT = {'no', 'key', 'party', 'mod', 'co', 'status', 'proj', 'xtype', 'rstat', 'state', 'wr'}
HD_DATE = {'sdate', 'd1', 'd2', 'd3', 'd4', 'd5', 'S', 'E', 'end0', 'xd', 'x3', 'x6', 'x12', 'nextd', 'pc', 'g1', 'g2', 'g3', 'g4', 'g5'}
HD_INT = {'i', 'typ', 'side', 'ok', 'pi', 'mod_i', 'co_i', 'need', 'term', 'k', 'tmu', 'sym', 'sd', 'M', 'N', 'units', 'cnt', 'c0', 'c1',
          'cd', 'c3', 'c6', 'c12', 'cm0', 'cm1', 'cY', 'n1', 'rdays', 'days', 'lc', 'dfr', 'slot', 'phead', 'gi', 'wfm', 'wfk'}


def build_hd(ws, r):
    C = HDc
    ws['A1'] = (f'合同底稿（隐藏）：每份合同一行（销售安装 1～{N_XA}、维保 {N_XA + 1}～{N_XA + N_WB}、采购 {N_XA + N_WB + 1}～{N_HD}），'
                '都按首页的起止日期算')
    for k, h in HD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_HD - 1
    blocks = [(1, N_XA, r.xa), (2, N_WB, r.wb), (3, N_CA, r.ca)]
    row = D0
    for typ, n, E in blocks:
        side = 2 if typ == 3 else 1
        for i in range(1, n + 1):
            c = lambda k: f'{C[k]}{row}'
            e = lambda k: f'INDEX({E(k)},{i})'
            ok = c('ok')
            ms = typ != 2
            sl = r.sf if side == 1 else r.pj
            money = r.zj('recv' if side == 1 else 'paid')
            inv = r.xx if side == 1 else r.jx
            f = {
                'i': i, 'gi': row - D0 + 1, 'typ': typ, 'side': side,
                'ok': f'=N({e("ok")})',
                'no': f'=IF({ok}=0,"",{e("no")}&"")',
                'key': f'=IF({ok}=0,"",{e("key")}&"")',
                'pi': f'=IF({ok}=0,0,N({e("cus_i" if side == 1 else "sup_i")}))',
                'party': f'=IF({c("pi")}=0,"",INDEX({r.kh("name") if side == 1 else r.gy("name")},{c("pi")})&"")',
                'mod_i': f'=IF({ok}=0,0,{typ if typ != 3 else "N(" + e("mod_i") + ")"})',
                'mod': f'={mod_name(c("mod_i"))}',
                'co_i': f'=IF({ok}=0,0,N({e("co_i")}))',
                'co': f'=IF({c("co_i")}=0,"",INDEX({r.co("name")},{c("co_i")})&"")',
                'need': f'=IF({ok}=0,0,N({e("need_u")}))',
                'term': f'=IF({ok}=0,0,N({e("term_u")}))',
                'rate': f'=IF({ok}=0,"",IF({e("rate_u")}&""="","",{e("rate_u")}))',
                'pre': f'=IF({ok}=0,0,N({e("pre")}))',
                'oc': f'=IF({ok}=0,0,N({e("ocu")}))',
                'oi': f'=IF({ok}=0,0,N({e("oiu")}))',
                'proj': f'=IF({ok}=0,"",{e("proj")}&"")' if typ != 3 else f'=IF({ok}=0,"",{e("content")}&"")',
                'xtype': f'=IF({ok}=0,"",IF(TRIM({e("xtype")}&"")="","设备＋安装",TRIM({e("xtype")}&"")))' if typ == 1 else '',
                'xd': f'=IF({ok}=0,0,EDATE(止日,-{c("term")}))',
                'x3': f'=IF({ok}=0,0,EDATE(止日,-{c("term")}-3))',
                'x6': f'=IF({ok}=0,0,EDATE(止日,-{c("term")}-6))',
                'x12': f'=IF({ok}=0,0,EDATE(止日,-{c("term")}-12))',
                'wr': f'=IF({ok}=0,"",{e("wr")}&"")' if typ == 2 else '',
            }
            if ms:
                f.update({
                    'sdate': f'=IF({ok}=0,0,N({e("date_u")}))',
                    'total': f'=IF({ok}=0,0,N({e("base")}))',
                    'status': f'=IF({ok}=0,"",TRIM({e("status")}&""))',
                })
                for j in NODE:
                    f[f'a{j}'] = f'=IF({ok}=0,0,N({e(f"a{j}")}))'
                    f[f'd{j}'] = f'=IF({ok}=0,0,N({e(f"d{j}")}))'
                a = {j: c(f'a{j}') for j in NODE}
                d = {j: c(f'd{j}') for j in NODE}
                own = lambda x: f'=IF({ok}=0,0,{ms_own(a, d, x, "开账日期")})'
                f.update({'o0': own('起前'), 'o1': own('止日'), 'od0': own(c('xd')), 'od3': own(c('x3')), 'od6': own(c('x6')),
                          'od12': own(c('x12')), 'oY': own('年初前')})
            else:
                S_, E_, k_, tmu, sym, sd, M_, N_, fee = (c(x) for x in ('S', 'E', 'k', 'tmu', 'sym', 'sd', 'M', 'N', 'fee'))
                f.update({
                    'sdate': f'=IF({ok}=0,0,IF(ISNUMBER({e("date")}),INT({e("date")}),N({e("S")})))',
                    'total': f'=IF({ok}=0,0,N({e("total")}))',
                    'status': '',
                    'S': f'=IF({ok}=0,0,N({e("S")}))', 'E': f'=IF({ok}=0,0,N({e("E")}))',
                    'end0': f'=IF({ok}=0,0,IF(ISNUMBER({e("end")}),INT({e("end")}),0))',
                    'k': f'=IF({ok}=0,1,N({e("k")}))', 'tmu': f'=IF({ok}=0,0,N({e("tmu")}))', 'sym': f'=IF({ok}=0,0,N({e("sym")}))',
                    'sd': f'=IF({ok}=0,0,N({e("sd")}))', 'M': f'=IF({ok}=0,0,N({e("M")}))', 'N': f'=IF({ok}=0,0,N({e("N")}))',
                    'fee': f'=IF({ok}=0,0,N({e("fee_u")}))', 'units': f'=IF({ok}=0,0,N({e("units")}))', 'cnt': f'=IF({ok}=0,0,N({e("cnt")}))',
                })
                for tag, x in (('0', '起前'), ('1', '止日'), ('d', c('xd')), ('3', c('x3')), ('6', c('x6')), ('12', c('x12')),
                               ('m0', '(月初-1)'), ('m1', '月末'), ('Y', '年初前')):
                    f['c' + tag] = f'=IF(OR({ok}=0,{S_}=0),0,{wb_cnt(S_, k_, sym, sd, wb_y(x, tmu))})'
                own = lambda cc, x: f'=IF({ok}=0,0,MAX(0,{wb_amt(fee, wb_n(cc, x, S_, E_, N_, tmu), k_, M_)}-{c("pre")}))'
                f.update({'o0': own(c('c0'), '起前'), 'o1': own(c('c1'), '止日'), 'od0': own(c('cd'), c('xd')), 'od3': own(c('c3'), c('x3')),
                          'od6': own(c('c6'), c('x6')), 'od12': own(c('c12'), c('x12')), 'om0': own(c('cm0'), '(月初-1)'),
                          'om1': own(c('cm1'), '月末'), 'oY': own(c('cY'), '年初前'),
                          'n1': f'=IF({ok}=0,0,{wb_n(c("c1"), "止日", S_, E_, N_, tmu)})'})
            ext = lambda x: (f'=IF({ok}=0,0,SUMIFS({sl("amt_u")},{sl("own")},{esc(c("key"))},{sl("ok")},1,{sl("date_u")},"<="&{x})'
                             f'+SUMIFS({r.tz("amt_u")},{r.tz("ik")},{esc(c("key"))},{r.tz("sd")},{side},{r.tz("date_u")},"<="&{x}))')
            got = lambda x: f'=IF({ok}=0,0,SUMIFS({money},{r.zj("ik")},{esc(c("key"))},{r.zj("date_u")},"<="&{x}))'
            invd = lambda x: (f'=IF({ok}=0,0,SUMIFS({inv("total")},{inv("ik")},{esc(c("key"))},{inv("use")},1,'
                              f'{inv("date_u")},"<="&{x}))')
            f.update({
                'ext0': ext('起前'), 'ext1': ext('止日'), 'extd': ext(c('xd')), 'extY': ext('年初前'),
                'bx0': f'=ROUND({c("o0")}+{c("ext0")},2)', 'bx1': f'=ROUND({c("o1")}+{c("ext1")},2)', 'bxY': f'=ROUND({c("oY")}+{c("extY")},2)',
                'b0': f'=ROUND({c("bx0")}+{c("oc")},2)', 'b1': f'=ROUND({c("bx1")}+{c("oc")},2)',
                'bd': f'=ROUND({c("od0")}+{c("extd")}+IF(EDATE(开账日期-1,{c("term")})<=止日,{c("oc")},0),2)',
                'nb0': f'=ROUND({c("bx0")}+{c("oi")},2)', 'nb1': f'=ROUND({c("bx1")}+{c("oi")},2)',
                'r0': got('起前'), 'r1': got('止日'),
                'bal1': f'=ROUND({c("b1")}-{c("r1")},2)',
                'od': f'=ROUND(MAX(0,{c("bd")}-{c("r1")}),2)',
                'inv0': invd('起前'), 'inv1': invd('止日'),
                'uninv': f'=IF({c("need")}=1,ROUND({c("nb1")}-{c("inv1")},2),0)',
            })
            got_w, due_w = ('已收清', '到期未收') if side == 1 else ('已付清', '到期未付')
            if ms:
                d5, a5 = c('d5'), c('a5')
                f.update({
                    'ret': f'=IF({ok}=0,0,IF(OR(AND({d5}>0,{d5}<开账日期),{c("status")}="终止"),0,{a5}))',
                    'retr': (f'=IF({c("ret")}=0,0,MIN({c("ret")},MAX(0,{c("r1")}-({c("oc")}+{c("a1")}+{c("a2")}+{c("a3")}+{c("a4")}-{c("pre")}'
                             f'+{c("ext1")}))))'),
                    'retl': f'=ROUND({c("ret")}-{c("retr")},2)',
                    'rstat': (f'=IF({c("ret")}=0,"",IF({c("retl")}<=0.005,"{got_w}",IF({d5}=0,"还没验收",IF({d5}>止日,"未到期",'
                              f'"{due_w}"))))'),
                    'rdays': f'=IF(AND({c("ret")}>0,{c("retl")}>0.005,{d5}>0,{d5}<=止日),止日-{d5},"")',
                    'left': (f'=IF({ok}=0,0,IF({c("status")}="终止",ROUND({c("b1")}-{c("r1")},2),ROUND({c("total")}-{c("pre")}'
                             f'-IF(AND({d5}>0,{d5}<开账日期),{a5},0)+{c("ext1")}+{c("oc")}-{c("r1")},2)))'),
                    'state': (f'=IF({ok}=0,"",IF({c("sdate")}>止日,"还没签",IF({c("status")}="终止","终止",IF({c("status")}="完成","完成",'
                              f'IF(AND({c("d4")}>0,{c("d4")}<=止日),"已验收",IF(AND({c("d3")}>0,{c("d3")}<=止日),"已到货",'
                              f'IF(AND({c("d2")}>0,{c("d2")}<=止日),"已排产","执行中")))))))'),
                    'billm': 0,
                })
                active = f'AND({c("status")}<>"完成",{c("status")}<>"终止")'
            else:
                S_, E_ = c('S'), c('E')
                n1, N_, k_ = c('n1'), c('N'), c('k')
                f.update({
                    'ret': 0, 'retr': 0, 'retl': 0, 'rstat': '', 'rdays': '',
                    'left': f'=IF({ok}=0,0,ROUND({c("fee")}*{c("M")}-{c("pre")}+{c("ext1")}+{c("oc")}-{c("r1")},2))',
                    'state': (f'=IF({ok}=0,"",IF({S_}>止日,"未开始",IF(AND({E_}<{c("end0")},{E_}<=止日),"已终止",IF({E_}<止日,"已到期",'
                              f'IF({E_}-止日<=提醒天,"快到期（"&({E_}-止日)&"天）","执行中")))))'),
                    'nextd': (f'=IF(OR({ok}=0,{n1}>={N_}),"",IF({c("tmu")}=1,EDATE({S_},{n1}*{k_}),IF({n1}={N_}-1,{E_},'
                              f'EDATE({S_},({n1}+1)*{k_})-1)))'),
                    'days': f'=IF({ok}=0,"",{E_}-止日)',
                    'billm': f'=IF({ok}=0,0,ROUND({c("om1")}-{c("om0")},2))',
                })
                active = f'AND({S_}<=止日,{E_}>=起日)'
            # ---- 利润表 / 资产负债表
            if typ == 1:
                f.update({'lc': f'=IF({ok}=0,0,1)', 'dfr': f'=IF({ok}=0,0,1)', 'slot': f'=IF({ok}=0,0,N({e("pf")}))',
                          'pc': f'=IF({ok}=0,0,N({e("pc")}))', 'phead': f'=IF(AND({ok}=1,N({e("pf")})={i}),1,0)'})
            elif typ == 2:
                f.update({'lc': f'=IF({ok}=0,0,2)', 'dfr': 0, 'slot': f'=IF({ok}=0,0,{N_XA + i})', 'pc': 0, 'phead': 0})
            else:
                f.update({'lc': f'=IF({ok}=0,0,N({e("lc")}))', 'dfr': f'=IF({ok}=0,0,N({e("dfr")}))', 'slot': f'=IF({ok}=0,0,N({e("slot")}))',
                          'pc': f'=IF({ok}=0,0,N({e("pc")}))', 'phead': 0})
            if ms:
                pc, dfr = c('pc'), c('dfr')
                for j in NODE:
                    f[f'g{j}'] = f'=IF({d[j]}=0,0,IF({dfr}=1,IF({pc}=0,0,MAX({d[j]},{pc})),{d[j]}))'
                g = {j: c(f'g{j}') for j in NODE}
                rec = lambda x: f'=IF({ok}=0,0,{ms_rec(a, g, x, "开账日期")})'
                f['Ro'] = 0
                f['rec_b'], f['rec_e'], f['rec_y'] = rec('起前'), rec('止日'), rec('年初前')
                for k in range(1, 12):
                    f[f'rec_m{k}'] = f'=IF({k}<选月,{rec(MONTH_ENDS[k - 1])[1:]},{c("rec_e")})'
                gm = lambda x: f'=IF({ok}=0,0,{ms_gross(a, d, x)})'
                f.update({'gmE': gm('止日'), 'gmY': gm('年初前'), 'gmO': gm('开账前')})
                pos_ = lambda gcol, x: f'=IF(OR({ok}=0,{dfr}=0),0,IF(OR({pc}=0,{pc}>{x}),{c(gcol)},0))'
                f.update({'posE': pos_('gmE', '止日'), 'posY': pos_('gmY', '年初前'), 'posO': pos_('gmO', '开账前')})
            else:
                for j in NODE:
                    f[f'g{j}'] = 0
                Ro = c('Ro')
                gross = lambda x: wb_rec(fee, S_, E_, M_, sym, sd, x)
                f['Ro'] = f'=IF({ok}=0,0,{gross("开账前")})'
                rec = lambda x: f'=IF({ok}=0,0,MAX(0,{gross(x)}-{Ro}))'
                f['rec_b'], f['rec_e'], f['rec_y'] = rec('起前'), rec('止日'), rec('年初前')
                for k in range(1, 12):
                    me = MONTH_ENDS[k - 1]
                    f[f'rec_m{k}'] = f'=IF({k}<选月,IF({ok}=0,0,MAX(0,{wb_rec_me(fee, S_, E_, M_, sym, sd, me)}-{Ro})),{c("rec_e")})'
                f.update({'gmE': 0, 'gmY': 0, 'gmO': 0,
                          'posE': f'=IF({ok}=0,0,ROUND({c("rec_e")}+{Ro}-{c("o1")}-{c("pre")},2))',
                          'posY': f'=IF({ok}=0,0,ROUND({c("rec_y")}+{Ro}-{c("oY")}-{c("pre")},2))',
                          'posO': f'=IF({ok}=0,0,ROUND({Ro}-{c("pre")},2))'})
            f['dp'] = f'=ROUND({c("rec_e")}-{c("rec_b")},2)'
            f['dy'] = f'=ROUND({c("rec_e")}-{c("rec_y")},2)'
            for k in range(1, 13):
                hi = c('rec_e') if k == 12 else c(f'rec_m{k}')
                lo = c('rec_y') if k == 1 else c(f'rec_m{k - 1}')
                f[f'dm{k}'] = f'=IF({k}>选月,"",ROUND({hi}-{lo},2))'
            # ---- 维保分户账: contracts that start in the year picked there, numbered month by month
            if typ == 2:
                f['wfm'] = f'=IF(AND({ok}=1,YEAR({c("S")})=分户年),MONTH({c("S")}),0)'
                above = '0' if row == D0 else f'COUNTIF(${C["wfm"]}${D0}:{C["wfm"]}{row - 1},{c("wfm")})'
                f['wfk'] = f'=IF({c("wfm")}=0,0,{c("wfm")}*10000+{above}+1)'
            else:
                f['wfm'], f['wfk'] = 0, 0
            # ---- flags
            first = row == D0
            prev = lambda k: '0' if first else f'{C[k]}{row - 1}'
            f['act_c'] = (f'=IF(AND({ok}=1,{c("sdate")}<=止日,OR(ABS({c("bal1")})>0.005,ABS({c("left")})>0.005,ABS({c("b1")}-{c("b0")})>0.005,'
                          f'ABS({c("r1")}-{c("r0")})>0.005,{active})),1,0)')
            f['act_r1'] = f'=IF(AND({typ}=1,{ok}=1,{c("ret")}>0,{c("retl")}>0.005,{c("sdate")}<=止日),1,0)'
            f['act_r2'] = f'=IF(AND({typ}=3,{ok}=1,{c("ret")}>0,{c("retl")}>0.005,{c("sdate")}<=止日),1,0)'
            inv_act = (f'AND({ok}=1,{c("need")}=1,{c("sdate")}<=止日,OR(ABS({c("uninv")})>0.005,ABS({c("b1")}-{c("b0")})>0.005,'
                       f'ABS({c("inv1")}-{c("inv0")})>0.005))')
            f['act_i1'] = f'=IF(AND({side}=1,{inv_act}),1,0)'
            f['act_i2'] = f'=IF(AND({side}=2,{inv_act}),1,0)'
            f['act_b'] = f'=IF(AND({typ}=2,{ok}=1,{c("billm")}>0.005),1,0)'
            f['act_e'] = f'=IF(AND({typ}=2,{ok}=1,N({c("E")})>=止日-提醒天,N({c("E")})-止日<=提醒天),1,0)'
            for a_, k_ in (('act_c', 'k_c'), ('act_r1', 'k_r1'), ('act_r2', 'k_r2'), ('act_i1', 'k_i1'), ('act_i2', 'k_i2'),
                           ('act_b', 'k_b'), ('act_e', 'k_e')):
                f[k_] = f'={prev(k_)}+{c(a_)}'
            for k, v in f.items():
                fm = None if k in HD_TEXT else DATE if k in HD_DATE else INT if k in HD_INT else (None if k == 'rate' else MONEY)
                helper(ws, row, C[k], v, fm)
            row += 1
    for k, _ in HD_COLS:
        nm(f'hd_{k}', loc(ws.title, C[k], D0, last))
    widths(ws, {C['no']: 14, C['party']: 14})


# ---------------------------------------------------------------- 客户底稿 / 供应商底稿
PD_COLS = [('i', '序'), ('name', '名称'), ('open', '期初'), ('term', '账期'), ('need', '要票'), ('inv0o', '期初未开票'), ('contact', '联系人'),
           ('hb0', '合同起前'), ('hb1', '合同止日'), ('hbY', '合同年初'), ('hd0', '合同到期'), ('hd3', '合同到期3'), ('hd6', '合同到期6'),
           ('hd12', '合同到期12'), ('hret', '质保未收'), ('hretd', '质保到期未收'), ('hn0', '要票合同起前'), ('hn1', '要票合同止日'),
           ('t0', '单据起前'), ('t1', '单据止日'), ('tY', '单据年初'), ('tn0', '要票单据起前'), ('tn1', '要票单据止日'), ('td0', '单据到期'),
           ('td3', '单据到期3'), ('td6', '单据到期6'), ('td12', '单据到期12'),
           ('z0', '调整起前'), ('z1', '调整止日'), ('zY', '调整年初'), ('zn0', '要票调整起前'), ('zn1', '要票调整止日'), ('zd0', '调整到期'),
           ('zd3', '调整到期3'), ('zd6', '调整到期6'), ('zd12', '调整到期12'),
           ('j0', '检验起前'), ('j1', '检验止日'), ('jY', '检验年初'), ('jd0', '检验到期'), ('jd3', '检验到期3'), ('jd6', '检验到期6'),
           ('jd12', '检验到期12'),
           ('m0', '收付起前'), ('m1', '收付止日'), ('mY', '收付年初'), ('v0', '发票起前'), ('v1', '发票止日'),
           ('bal0', '期初余额'), ('bill', '本期应收付'), ('cash', '本期收付'), ('bal1', '期末余额'), ('balY', '年初余额'),
           ('u0', '逾期'), ('u3', '逾期3'), ('u6', '逾期6'), ('u12', '逾期12'), ('nd', '未到期'),
           ('ninv0', '期初未开票'), ('needp', '本期应开票'), ('invd', '本期已开票'), ('ninv1', '期末未开票'), ('last_cash', '最近收付'),
           ('act', '列'), ('k', '累计'), ('act_i', '列发票'), ('k_i', '累计发票')]
PDc = cols_of(PD_COLS)
PD_TEXT = {'name', 'contact'}
PD_INT = {'i', 'term', 'need', 'act', 'k', 'act_i', 'k_i'}
PD_DATE = {'last_cash'}


def build_pd(ws, r, kind):
    kh = kind == 'kh'
    C = PDc
    p = 'khd' if kh else 'gyd'
    P = r.kh if kh else r.gy
    n_ = N_KH if kh else N_GY
    side = 1 if kh else 2
    T = r.sf if kh else r.pj
    tpi = 'cus_i' if kh else 'sup_i'
    alone = f'{T("lt")},0'
    money, zpi = (r.zj('recv'), r.zj('cus_i')) if kh else (r.zj('paid'), r.zj('sup_i'))
    F = r.xx if kh else r.jx
    J = r.jy
    jamt, jdue = ('rec_u', 'cdue') if kh else ('pay_u', 'sdue')
    ws['A1'] = f'{"客户" if kh else "供应商"}底稿（隐藏）：每个{"客户" if kh else "供应商"}一行，期间＝首页的起止日期'
    for k, h in PD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + n_ - 1
    for i in range(1, n_ + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        hd = lambda col_, *extra: (f'SUMIFS(hd_{col_},hd_side,{side},hd_pi,{i},hd_ok,1{"".join("," + x for x in extra)})')
        tl = f'{T("amt_u")},{T(tpi)},{i},{T("ok")},1'
        tz = f'{r.tz("amt_u")},{r.tz("pi")},{i},{r.tz("sd")},{side},{r.tz("ok")},1'
        jl = f'{J(jamt)},{J(tpi)},{i},{J("ok")},1'
        cuts = {'0': '止日', '3': 'EDATE(止日,-3)', '6': 'EDATE(止日,-6)', '12': 'EDATE(止日,-12)'}
        opd = lambda x: f'IF(EDATE(开账日期-1,{c("term")})<={x},{c("open")},0)'
        f = {
            'i': i,
            'name': f'=TRIM(INDEX({P("name")},{i})&"")',
            'open': f'=N(INDEX({P("open")},{i}))',
            'term': f'=N(INDEX({P("term_u")},{i}))',
            'need': f'=N(INDEX({P("need_u")},{i}))',
            'inv0o': f'=N(INDEX({P("inv0")},{i}))',
            'contact': f'=TRIM(INDEX({P("contact")},{i})&"")',
            'hb0': f'={hd("bx0")}', 'hb1': f'={hd("bx1")}', 'hbY': f'={hd("bxY")}',
            'hd0': f'={hd("od0")}', 'hd3': f'={hd("od3")}', 'hd6': f'={hd("od6")}', 'hd12': f'={hd("od12")}',
            'hret': f'={hd("retl")}',
            'hretd': f'={hd("retl", "hd_d5" + chr(44) + chr(34) + "<=" + chr(34) + "&止日", "hd_d5" + chr(44) + chr(34) + ">0" + chr(34))}',
            'hn0': f'={hd("bx0", "hd_need,1")}', 'hn1': f'={hd("bx1", "hd_need,1")}',
            't0': f'=SUMIFS({tl},{alone},{T("date_u")},"<="&起前)', 't1': f'=SUMIFS({tl},{alone},{T("date_u")},"<="&止日)',
            'tY': f'=SUMIFS({tl},{alone},{T("date_u")},"<="&年初前)',
            'tn0': f'=SUMIFS({tl},{alone},{T("need_u")},1,{T("date_u")},"<="&起前)',
            'tn1': f'=SUMIFS({tl},{alone},{T("need_u")},1,{T("date_u")},"<="&止日)',
            'z0': f'=SUMIFS({tz},{r.tz("ink")},0,{r.tz("date_u")},"<="&起前)', 'z1': f'=SUMIFS({tz},{r.tz("ink")},0,{r.tz("date_u")},"<="&止日)',
            'zY': f'=SUMIFS({tz},{r.tz("ink")},0,{r.tz("date_u")},"<="&年初前)',
            'zn0': f'=SUMIFS({tz},{r.tz("ink")},0,{r.tz("need_u")},1,{r.tz("date_u")},"<="&起前)',
            'zn1': f'=SUMIFS({tz},{r.tz("ink")},0,{r.tz("need_u")},1,{r.tz("date_u")},"<="&止日)',
            'j0': f'=SUMIFS({jl},{J("date_u")},"<="&起前)', 'j1': f'=SUMIFS({jl},{J("date_u")},"<="&止日)',
            'jY': f'=SUMIFS({jl},{J("date_u")},"<="&年初前)',
            'm0': f'=SUMIFS({money},{zpi},{i},{r.zj("date_u")},"<="&起前)', 'm1': f'=SUMIFS({money},{zpi},{i},{r.zj("date_u")},"<="&止日)',
            'mY': f'=SUMIFS({money},{zpi},{i},{r.zj("date_u")},"<="&年初前)',
            'v0': f'=SUMIFS({F("total")},{F("party_i")},{i},{F("use")},1,{F("date_u")},"<="&起前)',
            'v1': f'=SUMIFS({F("total")},{F("party_i")},{i},{F("use")},1,{F("date_u")},"<="&止日)',
        }
        for tag, x in cuts.items():
            f['td' + tag] = f'=SUMIFS({tl},{T("due")},"<="&{x})'
            f['zd' + tag] = f'=SUMIFS({tz},{r.tz("due")},"<="&{x})'
            f['jd' + tag] = f'=SUMIFS({jl},{J(jdue)},"<="&{x})'
        f.update({
            'bal0': f'=ROUND({c("open")}+{c("hb0")}+{c("t0")}+{c("z0")}+{c("j0")}-{c("m0")},2)',
            'bill': f'=ROUND({c("hb1")}-{c("hb0")}+{c("t1")}-{c("t0")}+{c("z1")}-{c("z0")}+{c("j1")}-{c("j0")},2)',
            'cash': f'=ROUND({c("m1")}-{c("m0")},2)',
            'bal1': f'=ROUND({c("bal0")}+{c("bill")}-{c("cash")},2)',
            'balY': f'=ROUND({c("open")}+{c("hbY")}+{c("tY")}+{c("zY")}+{c("jY")}-{c("mY")},2)',
        })
        for tag, x in cuts.items():
            f['u' + tag] = (f'=ROUND(MAX(0,{opd(x)}+{c("hd" + tag)}+{c("td" + tag)}+{c("zd" + tag)}+{c("jd" + tag)}-{c("m1")}),2)')
        f.update({
            'nd': f'=ROUND(MAX(0,{c("bal1")}-{c("u0")}),2)',
            'ninv0': f'=ROUND({c("inv0o")}+{c("hn0")}+{c("tn0")}+{c("zn0")}-{c("v0")},2)',
            'needp': f'=ROUND({c("hn1")}-{c("hn0")}+{c("tn1")}-{c("tn0")}+{c("zn1")}-{c("zn0")},2)',
            'invd': f'=ROUND({c("v1")}-{c("v0")},2)',
            'ninv1': f'=ROUND({c("ninv0")}+{c("needp")}-{c("invd")},2)',
            'last_cash': f'=_xlfn.MAXIFS({r.zj("date_u")},{zpi},{i},{r.zj("ct")},{side},{r.zj("date_u")},"<="&止日)',
            'act': (f'=IF(AND({c("name")}<>"",OR(ABS({c("bal0")})>0.005,ABS({c("bill")})>0.005,ABS({c("cash")})>0.005,ABS({c("bal1")})>0.005,'
                    f'{c("hret")}>0.005)),1,0)'),
            'act_i': (f'=IF(AND({c("name")}<>"",OR(ABS({c("ninv0")})>0.005,ABS({c("needp")})>0.005,ABS({c("invd")})>0.005,'
                      f'ABS({c("ninv1")})>0.005)),1,0)'),
        })
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        f['k'] = f'={prev("k")}+{c("act")}'
        f['k_i'] = f'={prev("k_i")}+{c("act_i")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in PD_TEXT else INT if k in PD_INT else DATE if k in PD_DATE else MONEY)
    for k, _ in PD_COLS:
        nm(f'{p}_{k}', loc(ws.title, C[k], D0, last))
    widths(ws, {C['name']: 16})


# ---------------------------------------------------------------- 发票底稿: 开票公司 × 税率 (本期)
RATE_LABELS = ['13%', '9%', '6%', '3%', '1%', '0%', '其他']
FD_COLS = [('co_i', '公司序'), ('rb', '税率档'), ('co', '公司'), ('rl', '税率'), ('xn', '销项张数'), ('xa', '销项金额'), ('xt', '销项税额'),
           ('xs', '销项价税合计'), ('jn', '进项张数'), ('ja', '进项金额'), ('jt', '进项税额'), ('js', '进项价税合计'), ('act', '列'), ('k', '累计')]
FDc = cols_of(FD_COLS)


def build_fd(ws, r):
    C = FDc
    ws['A1'] = '发票底稿（隐藏）：开票公司 × 税率，本期（首页起止日期）开出、收到的发票'
    for k, h in FD_COLS:
        head(ws, 5, C[k], h, helper=True)
    rr = D0
    for co in range(1, N_CO + 2):                 # last block: co 0 = 没认出公司
        coi = 0 if co == N_CO + 1 else co
        for rb in range(1, 8):
            c = lambda k: f'{C[k]}{rr}'
            xc = lambda F: f'{F("co_i")},{coi},{F("rb")},{rb},{per(F("date_u"))}'
            f = {'co_i': coi, 'rb': rb,
                 'co': f'=IF({coi}=0,"（没认出公司）",INDEX({r.co("name")},{coi})&"")',
                 'rl': RATE_LABELS[rb - 1],
                 'xn': f'=COUNTIFS({r.xx("first")},1,{xc(r.xx)})',
                 'xa': f'=SUMIFS({r.xx("amt")},{r.xx("use")},1,{xc(r.xx)})',
                 'xt': f'=SUMIFS({r.xx("tax")},{r.xx("use")},1,{xc(r.xx)})',
                 'xs': f'=SUMIFS({r.xx("total")},{r.xx("use")},1,{xc(r.xx)})',
                 'jn': f'=COUNTIFS({r.jx("first")},1,{xc(r.jx)})',
                 'ja': f'=SUMIFS({r.jx("amt")},{r.jx("use")},1,{xc(r.jx)})',
                 'jt': f'=SUMIFS({r.jx("tax")},{r.jx("use")},1,{xc(r.jx)})',
                 'js': f'=SUMIFS({r.jx("total")},{r.jx("use")},1,{xc(r.jx)})'}
            f['act'] = (f'=IF(OR({c("xn")}<>0,ABS({c("xs")})>0.005,ABS({c("xt")})>0.005,{c("jn")}<>0,ABS({c("js")})>0.005,'
                        f'ABS({c("jt")})>0.005),1,0)')
            f['k'] = f'={"0" if rr == D0 else C["k"] + str(rr - 1)}+{c("act")}'
            for k, v in f.items():
                helper(ws, rr, C[k], v, INT if k in ('co_i', 'rb', 'xn', 'jn', 'act', 'k') else None if k in ('co', 'rl') else MONEY)
            rr += 1
    last = rr - 1
    for k, _ in FD_COLS:
        nm(f'fd_{k}', loc(ws.title, C[k], D0, last))
    ROWS['fd_n'] = last - D0 + 1


# ---------------------------------------------------------------- 台账底稿: 年检快到的、在保的
TD_COLS = [('i', '序'), ('ok', '有效'), ('no', '编号'), ('user', '使用单位'), ('con', '合同号'), ('cus', '客户'), ('insp', '年检'), ('state', '状态'),
           ('area', '辖区'), ('wr', '维保人'), ('wbi', '合同行'), ('inb', '在保'), ('alert', '年检提醒'), ('days', '剩余天'), ('k', '累计')]
TDc = cols_of(TD_COLS)


def build_td(ws, r):
    C = TDc
    ws['A1'] = '台账底稿（隐藏）：每台电梯一行：截止日在不在保、年检是不是快到了'
    for k, h in TD_COLS:
        head(ws, 5, C[k], h, helper=True)
    for i in range(1, N_DT + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        e = lambda k: f'INDEX({r.dt(k)},{i})'
        w = c('wbi')
        f = {
            'i': i,
            'ok': f'=N({e("ok")})',
            'no': f'=IF({c("ok")}=0,"",{e("no")}&"")',
            'user': f'=IF({c("ok")}=0,"",{e("user")}&"")',
            'con': f'=IF({c("ok")}=0,"",{e("con")}&"")',
            'cus': f'=IF({c("ok")}=0,"",{e("cus")}&"")',
            'insp': f'=IF({c("ok")}=0,0,IF(ISNUMBER({e("insp")}),INT({e("insp")}),0))',
            'state': f'=IF({c("ok")}=0,"",TRIM({e("state")}&""))',
            'area': f'=IF({c("ok")}=0,"",{e("area")}&"")',
            'wr': f'=IF({c("ok")}=0,"",{e("wr")}&"")',
            'wbi': f'=IF({c("ok")}=0,0,N({e("wb_i")}))',
            'inb': (f'=IF(AND({c("ok")}=1,{c("state")}<>"停保",{w}>0),IF(AND(N(INDEX({r.wb("ok")},MAX(1,{w})))=1,'
                    f'N(INDEX({r.wb("S")},MAX(1,{w})))<=止日,N(INDEX({r.wb("E")},MAX(1,{w})))>=止日),1,0),0)'),
            'alert': f'=IF(AND({c("ok")}=1,{c("state")}<>"停保",{c("insp")}>0,{c("insp")}-止日<=提醒天),1,0)',
            'days': f'=IF({c("insp")}=0,"",{c("insp")}-止日)',
            'k': f'={"0" if i == 1 else C["k"] + str(rr - 1)}+{c("alert")}',
        }
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in ('no', 'user', 'con', 'cus', 'state', 'area', 'wr') else DATE if k == 'insp' else INT)
    last = D0 + N_DT - 1
    for k, _ in TD_COLS:
        nm(f'td_{k}', loc(ws.title, C[k], D0, last))
