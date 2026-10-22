"""Calculation sheets of the A081 report book.
  动账源 (hidden) — every inventory movement slot of 日报明细 (2 per row: own stock, the group company that receives), 加工单 (3 inputs,
                    2 outputs) and 盘点损耗 (1), with a sort key: date, then 采购/内部入库 → 调拨/内倒/加工 → 销售 → 盘点 → 损耗, then row order
  库存流水 (visible) — the movements in that order, moving weighted average per company × 煤种 (running quantity and value)
  车次利润 (visible) — every 日报明细 row: cost (直发＝this truck's purchase + freight + 进货费用; 销售＝moving-average cost + freight), profit
  月度底稿 (hidden) — per company per month (60 months from 开账): 进货费用 / 加工费用 pools and rates, every 利润表 line, the tax trial
  项目底稿 (hidden) — per 合作项目 per month: profit of the tagged rows, the partner's share
  往来底稿 (hidden) — every 往来单位: 货款 and 其他往来 balance per company at the 首页 month end"""
from rbase81 import *

N_HZ = HZ1 - R0 + 1


def mj_of(ym):
    """month offset from 开账月 of a yyyymm expression"""
    return f'(INT({ym}/100)*12+MOD({ym},100)-1-开账序)'


def md_at(name, co, ym):
    """value of 月度底稿 column `name` for company co (expression) and month ym (yyyymm expression); 0 outside the grid"""
    j = mj_of(ym)
    return f'IF(AND({co}>0,{ym}>0,{j}>=0,{j}<{NM}),INDEX({name},({co}-1)*{NM}+{j}+1),0)'


# ===================================================================================== 动账源
DYc = Cols(DY, 'dy', DY_N)


def build_dy(ws, r):
    C = DYc
    C.reset()
    ws['A1'] = ('动账源（隐藏）：每一个进出库动作一行（日报每行 2 个：自己的库存、集团内收货公司的入库；加工单 3 个投料 2 个产出；盘点损耗 1 个），'
                '排序键＝日期、同一天先入库后调拨加工再出库最后盘点、再按行；顺序＝库存流水里的位置')
    ws['A2'] = '动作数'
    ws['B2'] = f'=COUNT({loc(DY, "F", D0, D0 + DY_N - 1)})'
    nm('动账数', f"'{DY}'!$B$2")
    keys = [('src', '来源'), ('srow', '行序'), ('slot', '槽'), ('act', '有效'), ('key', '排序键'), ('rank', '顺序'), ('date', '日期'),
            ('ym', '年月'), ('co', '公司序'), ('coal', '煤种序'), ('kk', '库存键'), ('typ', '类型'), ('dq0', '数量'), ('inv', '入库金额'),
            ('w', '产出份额')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    assert C['rank'] == 'F'
    keyrng = loc(DY, C['key'], D0, D0 + DY_N - 1)
    rb_rate = lambda co, ym: md_at('md_rate_buy', co, ym)
    rp_rate = lambda co, ym: md_at('md_rate_proc', co, ym)
    rr = D0
    for i in range(1, N_RB + 1):
        er = R0 + i - 1
        e = lambda k: r.cell(RB, RBc[k], er)
        t = e('type')
        for slot in (1, 2):
            c = lambda k: f'{C[k]}{rr}'
            f = {'src': 1, 'srow': i, 'slot': slot, 'date': f'=N({e("date")})', 'ym': f'=N({e("ym")})', 'coal': f'=N({e("coal_i")})'}
            if slot == 1:
                f['act'] = (f'=IF(AND(N({e("ok")})=1,N({e("co_i")})>0,{c("coal")}>0,OR({t}="内倒",N({e("in_q")})>0,N({e("out_q")})>0),'
                            f'OR({t}="采购",{t}="销售",{t}="调拨",{t}="内倒")),1,0)')
                f['key'] = f'=IF({c("act")}=1,{c("date")}*1E8+IF({t}="采购",1,IF({t}="销售",3,2))*1E7+1E6+{i * 10 + 1},"")'
                f['co'] = f'=N({e("co_i")})'
                f['typ'] = f'=IF({c("act")}=0,"",IF({t}="采购","采购入库",IF({t}="销售","销售出库",IF({t}="调拨","调拨出","内倒运费"))))'
                f['dq0'] = f'=IF({c("act")}=0,0,IF({t}="采购",N({e("in_q")}),-N({e("out_q")})))'
                f['inv'] = (f'=IF({c("act")}=0,0,IF({t}="采购",N({e("b_net")})+N({e("f_cost")})+ROUND({rb_rate(c("co"), c("ym"))}'
                            f'*N({e("bq_u")}),2),IF({t}="内倒",N({e("f_cost")}),0)))')
            else:
                f['act'] = (f'=IF(AND(N({e("ok")})=1,N({e("to_i")})>0,{c("coal")}>0,N({e("in2_q")})>0,OR({t}="销售",{t}="直发",{t}="调拨")),'
                            f'1,0)')
                f['key'] = f'=IF({c("act")}=1,{c("date")}*1E8+IF({t}="调拨",2,1)*1E7+1E6+{i * 10 + 2},"")'
                f['co'] = f'=N({e("to_i")})'
                f['typ'] = f'=IF({c("act")}=0,"",IF({t}="调拨","调拨入","内部入库"))'
                f['dq0'] = f'=IF({c("act")}=0,0,N({e("in2_q")}))'
                f['inv'] = f'=IF(OR({c("act")}=0,{t}="调拨"),0,N({e("s_net")}))'
            f['w'] = ''
            _dy_common(ws, C, rr, f, keyrng)
            rr += 1
    for j in range(1, N_JG + 1):
        er = R0 + j - 1
        e = lambda k: r.cell(JG, JGc[k], er)
        q1, q2, w2 = f'N({e("q1")})', f'IF(N({e("o2_i")})>0,N({e("q2")}),0)', f'N({e("w2_u")})'
        den = f'({q1}+{q2}*{w2})'
        for slot in range(1, 6):
            c = lambda k: f'{C[k]}{rr}'
            f = {'src': 2, 'srow': j, 'slot': slot, 'date': f'=N({e("date")})', 'ym': f'=N({e("ym")})', 'co': f'=N({e("co_i")})'}
            if slot <= 3:
                f['coal'] = f'=N({e(f"i{slot}_i")})'
                f['act'] = f'=IF(AND(N({e("ok")})=1,N({e(f"iq{slot}_u")})>0,{c("coal")}>0),1,0)'
                f['typ'] = f'=IF({c("act")}=0,"","加工投料")'
                f['dq0'] = f'=IF({c("act")}=0,0,-N({e(f"iq{slot}_u")}))'
                f['inv'] = 0
                f['w'] = ''
            else:
                o = 'o1' if slot == 4 else 'o2'
                f['coal'] = f'=N({e(o + "_i")})'
                f['act'] = (f'=IF(N({e("ok")})=1,1,0)' if slot == 4 else
                            f'=IF(AND(N({e("ok")})=1,N({e("o2_i")})>0,N({e("q2")})>0),1,0)')
                f['typ'] = f'=IF({c("act")}=0,"","加工产出")'
                f['dq0'] = f'=IF({c("act")}=0,0,N({e("q1" if slot == 4 else "q2")}))'
                f['w'] = f'=IF({c("act")}=0,0,{q1 if slot == 4 else q2 + "*" + w2}/{den})'
                f['inv'] = f'=IF({c("act")}=0,0,ROUND({rp_rate(c("co"), c("ym"))}*N({e("out_q")})*{c("w")},2))'
            f['key'] = f'=IF({c("act")}=1,{c("date")}*1E8+2E7+2E6+{j * 10 + slot},"")'
            _dy_common(ws, C, rr, f, keyrng)
            rr += 1
    for k in range(1, N_PD + 1):
        er = R0 + k - 1
        e = lambda kk: r.cell(PD, PDc[kk], er)
        c = lambda kk: f'{C[kk]}{rr}'
        kind = e('kind')
        f = {'src': 3, 'srow': k, 'slot': 1, 'date': f'=N({e("date")})', 'ym': f'=N({e("ym")})', 'co': f'=N({e("co_i")})',
             'coal': f'=N({e("coal_i")})', 'act': f'=IF(N({e("ok")})=1,1,0)',
             'key': f'=IF({c("act")}=1,{c("date")}*1E8+IF({kind}="盘点",4,5)*1E7+3E6+{k * 10 + 1},"")',
             'typ': f'=IF({c("act")}=0,"",{kind}&"")', 'dq0': f'=IF({c("act")}=0,0,IF({kind}="盘点",N({e("qty")}),-N({e("qty")})))',
             'inv': 0, 'w': ''}
        _dy_common(ws, C, rr, f, keyrng)
        rr += 1
    for k in C.m:
        C.nm(k)


def _dy_common(ws, C, rr, f, keyrng):
    c = lambda k: f'{C[k]}{rr}'
    f['kk'] = f'={c("co")}*1000+{c("coal")}'
    f['rank'] = f'=IF({c("act")}=1,COUNTIF({keyrng},"<"&{c("key")})+1,"")'
    for k, v in f.items():
        helper(ws, rr, C[k], v)


# ===================================================================================== 库存流水
LS_VIS = [('seq', '序'), ('date', '日期'), ('co', '公司'), ('coal', '煤种'), ('typ', '类型'), ('no', '单号'), ('party', '对方／方式'),
          ('truck', '车号'), ('qin', '入库数量'), ('qout', '出库数量'), ('amt', '金额（出库为负）'), ('price', '单价'), ('qa', '结存数量'),
          ('va', '结存金额'), ('avg', '结存均价'), ('src', '来源'), ('tip', '提示')]
LSc = Cols(LS, 'ls', NL, start=len(LS_VIS) + 2)


def build_ls(ws, r):
    C = LSc
    C.reset()
    title(ws, '库存流水（所有进出库动作，按日期排；成本按移动加权平均算）', 'Q')
    note(ws, '日报（采购入库、销售出库、卖给集团内公司的入库、调拨、内倒运费）、加工单（投料、产出）、盘点损耗的每一个动作一行，按日期排（同一天先入库、'
             '再调拨加工、再出库、最后盘点）。每家公司每个煤种分开算：出库单价＝出库前的结存金额÷结存数量（移动加权平均），入库按进价＋运费＋分摊的进货费用；'
             '加工产出＝投料成本＋分摊的加工费用。表头有筛选，可以按公司、煤种、类型、日期筛。负库存（卖的比库存多）有红字提示。', 'Q', height=58)
    ws.freeze_panes = f'C{D0}'
    for i, (k, h) in enumerate(LS_VIS):
        head(ws, D0 - 1, CL(i + 1), h)
    ws.row_dimensions[D0 - 1].height = 32
    widths(ws, {'A': 6, 'B': 11, 'C': 10, 'D': 16, 'E': 9, 'F': 13, 'G': 20, 'H': 10, 'I': 10, 'J': 10, 'K': 13, 'L': 10, 'M': 11, 'N': 13,
                'O': 10, 'P': 14, 'Q': 30})
    calc = ['dr', 'p', 'src', 'srow', 'slot', 'co', 'coal', 'kk', 'typ', 'dq0', 'inv', 'w', 'ym', 'date', 'q0', 'v0', 'qb', 'vb', 'uc', 'fb',
            'dq', 'dv', 'qa', 'va']
    for k in calc:
        head(ws, D0 - 1, C.add(k), k, helper=True)
    V = {k: CL(i + 1) for i, (k, _) in enumerate(LS_VIS)}
    dy = lambda k, rrr: f'INDEX(dy_{k},{rrr})'
    co_names = ','.join(f'司名{k}' for k in range(1, N_CO + 1))
    for p in range(1, NL + 1):
        rr = D0 + p - 1
        c = lambda k: f'${C[k]}{rr}'
        a = lambda k: f'${C[k]}${D0}:${C[k]}{rr - 1}'          # the rows above (earlier movements)
        dr = c('dr')
        g = lambda body: f'=IF({dr}="","",{body})'
        f = {'dr': f'=IF({p}>动账数,"",MATCH({p},dy_rank,0))', 'p': g(p)}
        for k in ('src', 'srow', 'slot', 'co', 'coal', 'kk', 'typ', 'dq0', 'inv', 'w', 'ym', 'date'):
            f[k] = g(dy(k, dr))
        f['q0'] = g(f'SUMIFS({r.qk("qty")},{r.qk("co_i")},{c("co")},{r.qk("coal_i")},{c("coal")})')
        f['v0'] = g(f'SUMIFS({r.qk("amt")},{r.qk("co_i")},{c("co")},{r.qk("coal_i")},{c("coal")})')
        if p == 1:
            f['qb'] = g(c('q0'))
            f['vb'] = g(c('v0'))
            last_in = f'IF({c("q0")}>0,{c("v0")}/{c("q0")},N(INDEX({r.mz("price")},{c("coal")})))'
        else:
            f['qb'] = g(f'{c("q0")}+SUMIFS({a("dq")},{a("kk")},{c("kk")})')
            f['vb'] = g(f'{c("v0")}+SUMIFS({a("dv")},{a("kk")},{c("kk")})')
            last_in = (f'IFERROR(LOOKUP(2,1/(({a("kk")}={c("kk")})*({a("dq")}>0)*({a("dv")}>0)),{a("dv")}/{a("dq")}),'
                       f'IF({c("q0")}>0,{c("v0")}/{c("q0")},N(INDEX({r.mz("price")},{c("coal")}))))')
        need = f'OR({c("dq0")}<0,{c("typ")}="盘点")'
        ok_avg = f'AND({c("qb")}>0.0005,{c("vb")}>=0)'
        f['uc'] = g(f'IF({need},IF({ok_avg},{c("vb")}/{c("qb")},{last_in}),"")')
        f['fb'] = g(f'IF(AND({need},NOT({ok_avg})),1,0)')
        f['dq'] = g(f'IF({c("typ")}="盘点",ROUND({c("dq0")}-{c("qb")},3),{c("dq0")})')
        if p == 1:
            inputs_ = '0'
            xfer = '0'
            prev2 = '0'
        else:
            inputs_ = f'(-SUMIFS({a("dv")},{a("src")},2,{a("srow")},{c("srow")},{a("slot")},"<=3"))'
            xfer = f'(-INDEX({a("dv")},INDEX(dy_rank,({c("srow")}-1)*2+1)))'
            prev2 = f'({C["dv"]}{rr - 1}-{C["inv"]}{rr - 1})'
        f['dv'] = g(f'IF(OR({c("typ")}="采购入库",{c("typ")}="内部入库",{c("typ")}="内倒运费"),{c("inv")},'
                    f'IF({c("typ")}="加工产出",IF({c("slot")}=4,{c("inv")}+ROUND({inputs_}*{c("w")},2),{c("inv")}+{inputs_}-{prev2}),'
                    f'IF({c("typ")}="调拨入",{xfer},ROUND({c("dq")}*{c("uc")},2))))')
        f['qa'] = g(f'{c("qb")}+{c("dq")}')
        f['va'] = g(f'{c("vb")}+{c("dv")}')
        for k, v in f.items():
            helper(ws, rr, C[k], v)
        vis = {
            'seq': g(p), 'date': g(c('date')), 'co': g(f'CHOOSE(MAX(1,{c("co")}),{co_names})'),
            'coal': g(f'INDEX({r.mz("name")},{c("coal")})&""'), 'typ': g(c('typ')),
            'no': g(f'IF({c("src")}=1,INDEX({r.rb("no")},{c("srow")})&"",IF({c("src")}=2,INDEX({r.jg("no")},{c("srow")})&"",""))'),
            'party': g(f'IF({c("src")}=1,CHOOSE(MATCH({c("typ")},{{"采购入库","销售出库","内部入库","调拨出","调拨入","内倒运费"}},0),'
                       f'INDEX({r.rb("sup")},{c("srow")}),INDEX({r.rb("cus")},{c("srow")}),INDEX({r.rb("co_u")},{c("srow")}),'
                       f'INDEX({r.rb("to_co")},{c("srow")}),INDEX({r.rb("co_u")},{c("srow")}),INDEX({r.rb("car")},{c("srow")})),'
                       f'IF({c("src")}=2,INDEX({r.jg("kind")},{c("srow")}),INDEX({r.pd("way")},{c("srow")})))&""'),
            'truck': g(f'IF({c("src")}=1,INDEX({r.rb("truck")},{c("srow")})&"","")'),
            'qin': g(f'IF({c("dq")}>0,{c("dq")},"")'), 'qout': g(f'IF({c("dq")}<0,-{c("dq")},"")'),
            'amt': g(c('dv')), 'price': g(f'IF({c("dq")}=0,"",ABS({c("dv")}/{c("dq")}))'),
            'qa': g(c('qa')), 'va': g(c('va')), 'avg': g(f'IF({c("qa")}>0.0005,{c("va")}/{c("qa")},"")'),
            'src': g(f'IF({c("src")}=1,"日报第",IF({c("src")}=2,"加工单第","盘点损耗第"))&({c("srow")}+{R0 - 1})&"行"'),
            'tip': g(f'IF(AND({c("dq")}<0,{c("qb")}+{c("dq")}<-0.0005),"负库存：出库前只有 "&TEXT({c("qb")},"0.00")&" 吨",'
                     f'IF({c("fb")}=1,"注意：库存是 0，按最近的进价（或参考单价）算",""))'),
        }
        fmts = {'date': DATE, 'qin': QTY, 'qout': QTY, 'amt': MONEY, 'price': MONEY, 'qa': QTY, 'va': MONEY, 'avg': MONEY, 'seq': INT}
        for k, v in vis.items():
            plain(ws, rr, V[k], v, fmts.get(k))
    cf_bad(ws, f'Q{D0}:Q{D0 + NL - 1}', f'LEFT($Q{D0},3)="负库存"')
    cf_remind(ws, f'Q{D0}:Q{D0 + NL - 1}', f'LEFT($Q{D0},2)="注意"')
    for k in C.m:
        ws.column_dimensions[C[k]].hidden = True
        C.nm(k)
    ws.auto_filter.ref = f'A{D0 - 1}:Q{D0 + NL - 1}'
    ROWS['ls_first'] = D0


# ===================================================================================== 车次利润
CC_VIS = [('row', '日报行'), ('date', '日期'), ('no', '单号'), ('type', '业务类型'), ('co', '公司'), ('coal', '煤种'), ('sup', '供应商'),
          ('cus', '客户'), ('truck', '车号'), ('bq', '采购数量'), ('b_net', '采购不含税'), ('f_cost', '运费成本'), ('pool', '进货费用分摊'),
          ('in_cost', '入库成本'), ('out_cost', '出库成本（移动加权）'), ('sq', '销售数量'), ('rev', '销售收入（不含税）'),
          ('cost', '成本合计（进利润表）'), ('gp', '毛利'), ('gpt', '吨煤毛利'), ('proj', '合作项目'), ('tip', '提示')]
CCc = Cols(CC, 'cc', N_RB, start=len(CC_VIS) + 2)


def build_cc(ws, r):
    C = CCc
    C.reset()
    title(ws, '车次利润（日报每一车的成本和毛利）', 'V')
    note(ws, '日报明细每一行一车：直发＝这一车的进价（不含税）＋运费＋分摊的进货费用就是成本；销售＝出库时的移动加权平均成本＋这一车的运费；'
             '采购只是入库（入库成本＝进价＋运费＋进货费用），调价只有差价。卖给集团内公司的是内部销售（集团合并时抵掉）。表头有筛选：按客户、煤种、'
             '日期、合作项目看每一车赚了多少；负库存出库的成本是估的（提示有写）。', 'V', height=50)
    ws.freeze_panes = f'D{D0}'
    for i, (k, h) in enumerate(CC_VIS):
        head(ws, D0 - 1, CL(i + 1), h)
    ws.row_dimensions[D0 - 1].height = 32
    widths(ws, {'A': 6, 'B': 11, 'C': 13, 'D': 8, 'E': 10, 'F': 15, 'G': 20, 'H': 20, 'I': 10, 'J': 10, 'K': 12, 'L': 10, 'M': 10, 'N': 12,
                'O': 12, 'P': 10, 'Q': 12, 'R': 12, 'S': 12, 'T': 9, 'U': 12, 'V': 26})
    calc = ['ok', 'co_i', 'ym', 'to_i', 'int', 'proj_i', 'pos', 'rate', 't', 'xfer', 'pool_v', 'rev_v', 'cost_v', 'gp_v', 'sq_v', 'cus_i',
            'sup_i']
    for k in calc:
        head(ws, D0 - 1, C.add(k), k, helper=True)
    V = {k: CL(i + 1) for i, (k, _) in enumerate(CC_VIS)}
    for i in range(1, N_RB + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        e = lambda k: r.cell(RB, RBc[k], er)
        c = lambda k: f'${C[k]}{rr}'
        t = c('t')
        f = {'ok': f'=N({e("ok")})', 'co_i': f'=N({e("co_i")})', 'ym': f'=N({e("ym")})', 'to_i': f'=N({e("to_i")})',
             'cus_i': f'=N({e("cus_i")})', 'sup_i': f'=N({e("sup_i")})',
             'proj_i': f'=N({e("proj_i")})', 't': f'={e("type")}&""'}
        f['int'] = f'=IF(AND({c("ok")}=1,{c("to_i")}>0,OR({t}="销售",{t}="直发",{t}="销售调价")),1,0)'
        f['rate'] = f'=IF({c("ok")}=0,0,{md_at("md_rate_buy", c("co_i"), c("ym"))})'
        f['pool_v'] = f'=IF(AND({c("ok")}=1,OR({t}="采购",{t}="直发")),ROUND({c("rate")}*N({e("bq_u")}),2),0)'
        f['pos'] = f'=IF(AND({c("ok")}=1,OR({t}="销售",{t}="调拨")),INDEX(dy_rank,{(i - 1) * 2 + 1}),"")'
        out_cost = f'IF(ISNUMBER({c("pos")}),-INDEX(ls_dv,{c("pos")}),0)'
        f['xfer'] = f'=IF({t}="调拨",{out_cost},0)'
        f['rev_v'] = f'=IF(AND({c("ok")}=1,OR({t}="销售",{t}="直发",{t}="销售调价")),N({e("s_net")}),0)'
        f['cost_v'] = (f'=IF({c("ok")}=0,0,IF({t}="直发",N({e("b_net")})+N({e("f_cost")})+{c("pool_v")},IF({t}="销售",{out_cost}+N({e("f_cost")}),'
                       f'IF({t}="采购调价",N({e("b_net")}),IF({t}="调拨",N({e("f_cost")}),0)))))')
        f['gp_v'] = f'=IF(AND({c("ok")}=1,OR({t}="销售",{t}="直发",{t}="销售调价",{t}="采购调价")),{c("rev_v")}-{c("cost_v")},0)'
        f['sq_v'] = f'=IF({c("ok")}=1,N({e("sq_u")}),0)'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
        g = lambda body: f'=IF({c("ok")}=0,"",{body})'
        vis = {'row': g(er), 'date': g(e('date')), 'no': g(f'{e("no")}&""'), 'type': g(t), 'co': g(f'{e("co_u")}&""'),
               'coal': g(f'{e("coal")}&""'), 'sup': g(f'{e("sup")}&""'), 'cus': g(f'{e("cus")}&""'), 'truck': g(f'{e("truck")}&""'),
               'bq': g(f'IF(N({e("bq_u")})=0,"",{e("bq_u")})'), 'b_net': g(f'IF(N({e("b_net")})=0,"",{e("b_net")})'),
               'f_cost': g(f'IF(N({e("f_cost")})=0,"",{e("f_cost")})'), 'pool': g(f'IF({c("pool_v")}=0,"",{c("pool_v")})'),
               'in_cost': g(f'IF({t}="采购",N({e("b_net")})+N({e("f_cost")})+{c("pool_v")},"")'),
               'out_cost': g(f'IF(ISNUMBER({c("pos")}),{out_cost},"")'), 'sq': g(f'IF({c("sq_v")}=0,"",{c("sq_v")})'),
               'rev': g(f'IF({c("rev_v")}=0,"",{c("rev_v")})'), 'cost': g(f'IF({c("cost_v")}=0,"",{c("cost_v")})'),
               'gp': g(f'IF(OR({t}="销售",{t}="直发",{t}="销售调价",{t}="采购调价"),{c("gp_v")},"")'),
               'gpt': g(f'IF(AND(OR({t}="销售",{t}="直发"),{c("sq_v")}>0),{c("gp_v")}/{c("sq_v")},"")'),
               'proj': g(f'{e("proj")}&""'),
               'tip': g(f'IF(ISNUMBER({c("pos")}),INDEX({loc(LS, "Q", D0, D0 + NL - 1)},{c("pos")})&"","")&IF({c("int")}=1,"（内部销售）","")')}
        fmts = {'date': DATE, 'bq': QTY, 'sq': QTY, 'gpt': MONEY, 'row': INT}
        for k, v in vis.items():
            plain(ws, rr, V[k], v, fmts.get(k, MONEY if k in ('b_net', 'f_cost', 'pool', 'in_cost', 'out_cost', 'rev', 'cost', 'gp') else None))
    cf_bad(ws, f'V{D0}:V{D0 + N_RB - 1}', f'LEFT($V{D0},3)="负库存"')
    cf_bad(ws, f'S{D0}:S{D0 + N_RB - 1}', f'AND(ISNUMBER($S{D0}),$S{D0}<0)')
    for k in C.m:
        ws.column_dimensions[C[k]].hidden = True
        C.nm(k)
    ws.auto_filter.ref = f'A{D0 - 1}:V{D0 + N_RB - 1}'


# ===================================================================================== 月度底稿
MDc = Cols(MD, 'md', N_CO * NM)
TAXES = ['增值税', '附加税', '印花税', '企业所得税', '个人所得税', '其他税费']


def build_md(ws, r):
    C = MDc
    C.reset()
    ws['A1'] = '月度底稿（隐藏）：每家公司每个月（开账月起 60 个月）的进货费用、加工费用分摊率，利润表每一行，增值税、附加税、印花税、所得税试算'
    keys = ['k', 'j', 'mi', 'ym', 'yr', 'mo',
            'pb_cash', 'pb_acc', 'pb', 'pb_base', 'rate_buy', 'pb_alloc', 'pb_left',
            'pj_cash', 'pj_acc', 'pj_wage', 'pj_dep', 'pj', 'pj_base', 'rate_proc', 'pj_alloc', 'pj_left',
            'rev_ext', 'rev_int', 'rev_oth', 'c_direct', 'c_stock', 'c_adj', 'c_xfer', 'c_diff', 'c_loss', 'c_pool', 'c_oth', 'cogs', 'gross',
            'vat_out_inv', 'vat_out_trip', 'vat_out', 'vat_in', 'cr_prev', 'vat_pay', 'cr_end', 'city', 'edu', 'edu2', 'sb_buy', 'sb_sale',
            'stamp', 'tax_sur', 'w_sell', 'w_admin', 'dep_sell', 'dep_admin', 'e_sell', 'e_admin', 'fin_exp', 'int_inc', 'e_fin', 'coop',
            'nonop_in', 'nonop_out', 'disp_pl', 'pbt', 'ytd_pbt', 'micro', 'ytd_tax', 'cit', 'cit_q', 'net', 'iit'] + \
           [f'paid_{i}' for i in range(len(TAXES))] + ['wage_net', 'wage_si', 'vat_book', 'qty_sale', 'qty_buy', 'sale_gross']
    for k in keys:
        head(ws, 5, C.add(k), k, helper=True)
    rng = C.rng
    zj, fy, rb, gz, gd, jg = r.zj, r.fy, r.rb, r.gz, r.gd, r.jg
    for k in range(1, N_CO + 1):
        for j in range(NM):
            rr = md_row(k, j)
            c = lambda kk: f'${C[kk]}{rr}'
            K, YM = c('k'), c('ym')
            zc = lambda typ, extra='': f'SUMIFS({zj("net")},{zj("co_i")},{K},{zj("ym")},{YM},{zj("ok")},1,{zj("chk")},0,{zj("type")},"{typ}"{extra})'
            fc = lambda typ, extra='': f'SUMIFS({fy("amt")},{fy("co_i")},{K},{fy("ym")},{YM},{fy("ok")},1,{fy("type")},"{typ}"{extra})'
            ZG, FG, ZT = zj('grp'), fy('grp'), zj('tax')
            zcg = lambda typ, g_: zc(typ, f',{ZG},"{g_}"')
            fcg = lambda typ, g_: fc(typ, f',{FG},"{g_}"')
            rbs = lambda col_, typ, extra='': (f'SUMIFS({rb(col_)},{rb("co_i")},{K},{rb("ym")},{YM},{rb("ok")},1,{rb("type")},"{typ}"{extra})')
            wages = lambda post: (f'SUMIFS({gz("gross")},{gz("co_i")},{K},{gz("ym_u")},{YM},{gz("ok")},1,{gz("post")},"{post}")'
                                  f'+SUMIFS({gz("co_si")},{gz("co_i")},{K},{gz("ym_u")},{YM},{gz("ok")},1,{gz("post")},"{post}")')
            mi = c('mi')

            def dep(cond):
                return (f'SUMPRODUCT(({gd("co_i")}={K})*({gd("ok")}=1)*{cond}*({gd("n")}>0)*({gd("s0")}<={mi})*({gd("end")}>={mi})*{gd("mdep")})'
                        f'+SUMPRODUCT(({gd("co_i")}={K})*({gd("ok")}=1)*{cond}*({gd("n")}>0)*({gd("last")}={mi})*({gd("last")}<={gd("di")})'
                        f'*{gd("last_adj")})')
            u_proc = f'({gd("use")}="加工")'
            u_sell = f'({gd("use")}="销售")'
            u_admin = f'({gd("use")}<>"加工")*({gd("use")}<>"销售")'
            f = {'k': k, 'j': j, 'mi': f'=开账序+{j}', 'ym': f'=INT({mi}/12)*100+MOD({mi},12)+1', 'yr': f'=INT({YM}/100)',
                 'mo': f'=MOD({YM},100)'}
            f['pb_cash'] = f'=-{zc("进货费用")}'
            f['pb_acc'] = f'={fc("进货费用")}'
            f['pb'] = f'={c("pb_cash")}+{c("pb_acc")}'
            f['pb_base'] = f'={rbs("bq_u", "采购")}+{rbs("bq_u", "直发")}'
            f['rate_buy'] = f'=IF({c("pb_base")}>0,{c("pb")}/{c("pb_base")},0)'
            f['pb_alloc'] = f'=SUMIFS(cc_pool_v,cc_co_i,{K},cc_ym,{YM})'
            f['pb_left'] = f'={c("pb")}-{c("pb_alloc")}'
            f['pj_cash'] = f'=-{zc("加工费用")}'
            f['pj_acc'] = f'={fc("加工费用")}'
            f['pj_wage'] = '=' + wages('加工')
            f['pj_dep'] = '=' + dep(u_proc)
            f['pj'] = f'={c("pj_cash")}+{c("pj_acc")}+{c("pj_wage")}+{c("pj_dep")}'
            f['pj_base'] = f'=SUMIFS({jg("out_q")},{jg("co_i")},{K},{jg("ym")},{YM},{jg("ok")},1)'
            f['rate_proc'] = f'=IF({c("pj_base")}>0,{c("pj")}/{c("pj_base")},0)'
            f['pj_alloc'] = f'=SUMIFS(dy_inv,dy_co,{K},dy_ym,{YM},dy_typ,"加工产出")'
            f['pj_left'] = f'={c("pj")}-{c("pj_alloc")}'
            f['rev_ext'] = f'=SUMIFS(cc_rev_v,cc_co_i,{K},cc_ym,{YM},cc_int,0)'
            f['rev_int'] = f'=SUMIFS(cc_rev_v,cc_co_i,{K},cc_ym,{YM},cc_int,1)'
            f['rev_oth'] = f'={zcg("收入", "其他业务收入")}+{fcg("收入", "其他业务收入")}'
            f['c_direct'] = f'=SUMIFS(cc_cost_v,cc_co_i,{K},cc_ym,{YM},cc_t,"直发")'
            f['c_stock'] = f'=SUMIFS(cc_cost_v,cc_co_i,{K},cc_ym,{YM},cc_t,"销售")'
            f['c_adj'] = (f'=SUMIFS(cc_cost_v,cc_co_i,{K},cc_ym,{YM},cc_t,"采购调价")'
                          f'+SUMIFS({rb("s_net")},{rb("to_i")},{K},{rb("ym")},{YM},{rb("ok")},1,{rb("type")},"销售调价")')
            f['c_xfer'] = f'=SUMIFS(cc_cost_v,cc_co_i,{K},cc_ym,{YM},cc_t,"调拨")'
            f['c_diff'] = f'=-SUMIFS(ls_dv,ls_co,{K},ls_ym,{YM},ls_typ,"盘点")'
            f['c_loss'] = f'=-SUMIFS(ls_dv,ls_co,{K},ls_ym,{YM},ls_typ,"损耗")'
            f['c_pool'] = f'={c("pb_left")}+{c("pj_left")}'
            f['c_oth'] = f'=-{zcg("费用", "其他业务成本")}+{fcg("费用", "其他业务成本")}'
            f['cogs'] = '=' + '+'.join(c(x) for x in ('c_direct', 'c_stock', 'c_adj', 'c_xfer', 'c_diff', 'c_loss', 'c_pool', 'c_oth'))
            f['gross'] = f'={c("rev_ext")}+{c("rev_int")}+{c("rev_oth")}-{c("cogs")}'
            # 增值税（申报口径：发票）
            f['vat_out_inv'] = f'=SUMIFS({r.xx("tax")},{r.xx("co_i")},{K},{r.xx("ym")},{YM},{r.xx("ok")},1)'
            f['vat_out_trip'] = (f'=SUMIFS({rb("s_tax")},{rb("co_i")},{K},{rb("ym")},{YM},{rb("ok")},1)'
                                 f'+ROUND(SUMIFS({rb("s_net")},{rb("co_i")},{K},{rb("ym")},{YM},{rb("ok")},1,{rb("stax")},"不含税")*税率,2)')
            f['vat_out'] = f'=IF(未开票计销项=1,{c("vat_out_trip")},{c("vat_out_inv")})'
            f['vat_in'] = f'=SUMIFS({r.jx("tax")},{r.jx("co_i")},{K},{r.jx("ym")},{YM},{r.jx("ok")},1)'
            f['cr_prev'] = '=0' if j == 0 else f'={C["cr_end"]}{rr - 1}'
            f['vat_pay'] = f'=MAX(0,ROUND({c("vat_out")}-{c("vat_in")}-{c("cr_prev")},2))'
            f['cr_end'] = f'=MAX(0,ROUND({c("cr_prev")}+{c("vat_in")}-{c("vat_out")},2))'
            hb = f'CHOOSE({K},{",".join(f"减半{x}" for x in range(1, N_CO + 1))})'
            cityr = f'CHOOSE({K},{",".join(f"城建{x}" for x in range(1, N_CO + 1))})'
            f['city'] = f'=ROUND({c("vat_pay")}*{cityr}*{hb},2)'
            f['edu'] = f'=ROUND({c("vat_pay")}*教育率*{hb},2)'
            f['edu2'] = f'=ROUND({c("vat_pay")}*地方教育率*{hb},2)'
            f['sb_buy'] = (f'={rbs("b_net", "采购")}+{rbs("b_net", "直发")}+{rbs("b_net", "采购调价")}'
                           f'+SUMIFS({rb("s_net")},{rb("to_i")},{K},{rb("ym")},{YM},{rb("ok")},1)')
            f['sb_sale'] = f'={rbs("s_net", "销售")}+{rbs("s_net", "直发")}+{rbs("s_net", "销售调价")}'
            f['stamp'] = f'=ROUND(({c("sb_buy")}*印花采购比+{c("sb_sale")}*印花销售比)*印花率*{hb},2)'
            f['tax_sur'] = f'={c("city")}+{c("edu")}+{c("edu2")}+{c("stamp")}'
            grp = lambda typ, g_: f'-{zcg(typ, g_)}+{fcg(typ, g_)}'
            f['w_sell'] = '=' + wages('销售')
            f['w_admin'] = '=' + wages('管理')
            f['dep_sell'] = '=' + dep(u_sell)
            f['dep_admin'] = '=' + dep(u_admin)
            f['e_sell'] = f'={grp("费用", "销售费用")}+{c("w_sell")}+{c("dep_sell")}'
            f['e_admin'] = f'={grp("费用", "管理费用")}+{c("w_admin")}+{c("dep_admin")}'
            f['fin_exp'] = '=' + grp('费用', '财务费用')
            f['int_inc'] = f'={zcg("收入", "利息收入")}+{fcg("收入", "利息收入")}'
            f['e_fin'] = f'={c("fin_exp")}-{c("int_inc")}'
            f['coop'] = f'=SUMIFS(pj_share,pj_co,{K},pj_ym,{YM})'
            f['nonop_in'] = f'={zcg("收入", "营业外收入")}+{fcg("收入", "营业外收入")}'
            f['nonop_out'] = '=' + grp('费用', '营业外支出')
            f['disp_pl'] = (f'=SUMPRODUCT(({gd("co_i")}={K})*({gd("ok")}=1)*({gd("di")}={mi})*({gd("disp_amt")}-{gd("cost")}+{gd("cum_disp")}))')
            f['pbt'] = (f'={c("gross")}-{c("tax_sur")}-{c("e_sell")}-{c("e_admin")}-{c("e_fin")}-{c("coop")}+{c("nonop_in")}-{c("nonop_out")}'
                        f'+{c("disp_pl")}')
            blk = lambda kk: f'${C[kk]}${md_row(k, 0)}:${C[kk]}${md_row(k, NM - 1)}'
            f['ytd_pbt'] = f'=SUMIFS({blk("pbt")},{blk("yr")},{c("yr")},{blk("mo")},"<="&{c("mo")})'
            emp = f'CHOOSE({K},{",".join(f"人数{x}" for x in range(1, N_CO + 1))})'
            ast = f'CHOOSE({K},{",".join(f"资产{x}" for x in range(1, N_CO + 1))})'
            f['micro'] = f'=IF(AND({c("ytd_pbt")}<=小微额,{emp}<=小微人数,{ast}<=小微资产),1,0)'
            f['ytd_tax'] = f'=ROUND(MAX(0,{c("ytd_pbt")})*IF({c("micro")}=1,小微税负,所得税率),2)'
            f['cit'] = (f'={c("ytd_tax")}' if j == 0 else
                        f'={c("ytd_tax")}-IF({C["yr"]}{rr - 1}={c("yr")},{C["ytd_tax"]}{rr - 1},0)')
            above = lambda kk: f'${C[kk]}${md_row(k, 0)}:${C[kk]}{rr - 1}'
            f['cit_q'] = ('=IF(MOD({mo},3)<>0,0,{tax})'.format(mo=c('mo'), tax=c('ytd_tax')) if j == 0 else
                          f'=IF(MOD({c("mo")},3)<>0,0,MAX(0,{c("ytd_tax")}-SUMIFS({above("cit_q")},{above("yr")},{c("yr")})))')
            f['net'] = f'={c("pbt")}-{c("cit")}'
            f['iit'] = f'=SUMIFS({gz("tax")},{gz("co_i")},{K},{gz("ym_u")},{YM},{gz("ok")},1)'
            for i, tx in enumerate(TAXES):
                f[f'paid_{i}'] = f'=-{zc("税费", f',{ZT},"{tx}"')}'
            f['wage_net'] = f'=SUMIFS({gz("net")},{gz("co_i")},{K},{gz("ym_u")},{YM},{gz("ok")},1)'
            f['wage_si'] = (f'=SUMIFS({gz("si")},{gz("co_i")},{K},{gz("ym_u")},{YM},{gz("ok")},1)+SUMIFS({gz("hf")},{gz("co_i")},{K},'
                            f'{gz("ym_u")},{YM},{gz("ok")},1)+SUMIFS({gz("co_si")},{gz("co_i")},{K},{gz("ym_u")},{YM},{gz("ok")},1)')
            f['vat_book'] = (f'=SUMIFS({rb("s_tax")},{rb("co_i")},{K},{rb("ym")},{YM},{rb("ok")},1)'
                             f'-SUMIFS({rb("b_tax")},{rb("co_i")},{K},{rb("ym")},{YM},{rb("ok")},1)'
                             f'-SUMIFS({rb("f_vat")},{rb("co_i")},{K},{rb("ym")},{YM},{rb("ok")},1)'
                             f'-SUMIFS({rb("s_tax")},{rb("to_i")},{K},{rb("ym")},{YM},{rb("ok")},1)'
                             f'+2*SUMIFS({fy("tax")},{fy("co_i")},{K},{fy("ym")},{YM},{fy("ok")},1,{fy("type")},"收入")'
                             f'-SUMIFS({fy("tax")},{fy("co_i")},{K},{fy("ym")},{YM},{fy("ok")},1)'
                             f'-SUMIFS({gd("vat")},{gd("co_i")},{K},{gd("ok")},1,{gd("acq")},{mi})')
            f['qty_sale'] = f'={rbs("sq_u", "销售")}+{rbs("sq_u", "直发")}'
            f['qty_buy'] = f'={rbs("bq_u", "采购")}+{rbs("bq_u", "直发")}'
            f['sale_gross'] = f'={rbs("s_gross", "销售")}+{rbs("s_gross", "直发")}+{rbs("s_gross", "销售调价")}'
            for kk, v in f.items():
                helper(ws, rr, C[kk], v)
    for kk in C.m:
        C.nm(kk)


def md_sum(key, k, lo, hi):
    """sum of 月度底稿 column `key` for company k (1..N_CO or 'sel' = 首页 company / all) over months lo..hi (yyyymm expressions)"""
    cond = f'md_ym,">="&{lo},md_ym,"<="&{hi}'
    if k == 'sel':
        return f'IF(选司序=0,SUMIFS(md_{key},{cond}),SUMIFS(md_{key},md_k,选司序,{cond}))'
    if k == 'all':
        return f'SUMIFS(md_{key},{cond})'
    return f'SUMIFS(md_{key},md_k,{k},{cond})'


# ===================================================================================== 项目底稿（合作项目每个月的利润、合作人分成）
PJc = Cols(PJD, 'pj', N_HZ * NM)


def build_pj(ws, r):
    C = PJc
    C.reset()
    ws['A1'] = '项目底稿（隐藏）：每个合作项目每个月：打了这个项目的车次毛利、费用，项目利润，合作人分成（记在核算公司的利润表）'
    keys = ['p', 'j', 'ym', 'act', 'co', 'partner', 'scope', 'share_r', 'gp_own', 'gp_all', 'exp_own', 'exp_all', 'profit', 'share']
    for k in keys:
        head(ws, 5, C.add(k), k, helper=True)
    zj, fy, hz = r.zj, r.fy, r.hz
    for p in range(1, N_HZ + 1):
        er = R0 + p - 1
        e = lambda k: r.cell(HZ, HZc[k], er)
        for j in range(NM):
            rr = D0 + (p - 1) * NM + j
            c = lambda k: f'${C[k]}{rr}'
            YM = c('ym')
            f = {'p': p, 'j': j, 'ym': f'=INT((开账序+{j})/12)*100+MOD(开账序+{j},12)+1', 'act': f'=N({e("ok")})',
                 'co': f'=N({e("co_i")})', 'partner': f'=N({e("partner_i")})',
                 'scope': f'=IF({e("scope")}="全链条",2,1)', 'share_r': f'=N({e("share")})'}
            g = lambda body: f'=IF({c("act")}=0,0,{body})'
            f['gp_own'] = g(f'SUMIFS(cc_gp_v,cc_proj_i,{p},cc_co_i,{c("co")},cc_ym,{YM})')
            f['gp_all'] = g(f'SUMIFS(cc_gp_v,cc_proj_i,{p},cc_ym,{YM})')
            exp = lambda co_crit: (f'-SUMIFS({zj("net")},{zj("proj_i")},{p},{zj("ym")},{YM},{zj("ok")},1,{zj("chk")},0,{zj("type")},"费用"{co_crit})'
                                   f'-SUMIFS({zj("net")},{zj("proj_i")},{p},{zj("ym")},{YM},{zj("ok")},1,{zj("chk")},0,{zj("type")},"收入"{co_crit})'
                                   f'+SUMIFS({fy("amt")},{fy("proj_i")},{p},{fy("ym")},{YM},{fy("ok")},1,{fy("type")},"费用"{co_crit.replace("zj_", "fy_")})'
                                   f'-SUMIFS({fy("amt")},{fy("proj_i")},{p},{fy("ym")},{YM},{fy("ok")},1,{fy("type")},"收入"{co_crit.replace("zj_", "fy_")})')
            f['exp_own'] = g(exp(f',{zj("co_i")},{c("co")}'))
            f['exp_all'] = g(exp(''))
            f['profit'] = g(f'IF({c("scope")}=2,{c("gp_all")}-{c("exp_all")},{c("gp_own")}-{c("exp_own")})')
            f['share'] = g(f'ROUND({c("profit")}*{c("share_r")},2)')
            for k, v in f.items():
                helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)


# ===================================================================================== 往来底稿
WDc = Cols(WD, 'wd', WL1 - R0 + 1)


def party_terms(r, P, k, pco, crit_ym):
    """货款 (h) and 其他往来 (o) balance of party row P with company k (expressions); positive = the party owes company k.
    crit_ym = criterion text for the 年月 columns (e.g. c_le)."""
    rb, zj, fy, gd, qw = r.rb, r.zj, r.fy, r.gd, r.qw
    zjt = lambda typ: f'SUMIFS({zj("net")},{zj("co_i")},{k},{zj("party_i")},{P},{zj("type")},"{typ}",{zj("ok")},1,{zj("chk")},0,{zj("ym")},{crit_ym})'
    h = (f'SUMIFS({qw("ar")},{qw("co_i")},{k},{qw("party_i")},{P})-SUMIFS({qw("ap")},{qw("co_i")},{k},{qw("party_i")},{P})'
         f'+SUMIFS({rb("s_gross")},{rb("co_i")},{k},{rb("cus_i")},{P},{rb("ok")},1,{rb("ym")},{crit_ym})'
         f'-SUMIFS({rb("b_gross")},{rb("co_i")},{k},{rb("sup_i")},{P},{rb("ok")},1,{rb("ym")},{crit_ym})'
         f'-SUMIFS({rb("f_gross")},{rb("co_i")},{k},{rb("car_i")},{P},{rb("ok")},1,{rb("ym")},{crit_ym})'
         f'-IF({pco}>0,SUMIFS({rb("s_gross")},{rb("co_i")},{pco},{rb("to_i")},{k},{rb("ok")},1,{rb("ym")},{crit_ym}),0)'
         f'-{zjt("收款")}-{zjt("付款")}-{zjt("资产购置")}'
         f'-SUMIFS({fy("total")},{fy("co_i")},{k},{fy("party_i")},{P},{fy("ok")},1,{fy("ym")},{crit_ym})'
         f'+2*SUMIFS({fy("total")},{fy("co_i")},{k},{fy("party_i")},{P},{fy("ok")},1,{fy("ym")},{crit_ym},{fy("type")},"收入")'
         f'-SUMIFS({gd("pay")},{gd("co_i")},{k},{gd("vendor_i")},{P},{gd("ok")},1,{gd("acq")},">="&开账序,{gd("acq")},"<="&本月序)')
    o = (f'SUMIFS({qw("oar")},{qw("co_i")},{k},{qw("party_i")},{P})-SUMIFS({qw("oap")},{qw("co_i")},{k},{qw("party_i")},{P})'
         f'-{zjt("往来")}-{zjt("合作人投入")}-{zjt("合作人退回")}'
         f'+IF({pco}>0,-SUMIFS({zj("net")},{zj("co_i")},{k},{zj("peer_co")},{pco},{zj("type")},"内部转账",{zj("ok")},1,{zj("chk")},0,'
         f'{zj("ym")},{crit_ym})+SUMIFS({zj("net")},{zj("co_i")},{pco},{zj("peer_co")},{k},{zj("type")},"内部转账",{zj("ok")},1,'
         f'{zj("chk")},0,{zj("ym")},{crit_ym})'
         f'+SUMIFS(cc_xfer,cc_co_i,{k},cc_to_i,{pco},cc_ym,{crit_ym})-SUMIFS(cc_xfer,cc_co_i,{pco},cc_to_i,{k},cc_ym,{crit_ym}),0)'
         f'-SUMIFS(pj_share,pj_partner,{P},pj_co,{k},pj_ym,{crit_ym})')
    return h, o


def build_wd(ws, r):
    C = WDc
    C.reset()
    ws['A1'] = '往来底稿（隐藏）：每个往来单位跟每家公司在首页月底的货款余额（h）和其他往来余额（o）；正数＝对方欠我们'
    keys = ['P', 'name', 'kind', 'pco', 'act'] + [f'{d}{k}' for k in range(1, N_CO + 1) for d in ('h', 'o')] + ['h_sel', 'o_sel', 'credit',
                                                                                                         'ar_rank', 'ap_rank']
    for k in keys:
        head(ws, 5, C.add(k), k, helper=True)
    for i in range(WL1 - R0 + 1):
        rr, er = D0 + i, R0 + i
        c = lambda k: f'${C[k]}{rr}'
        e = lambda k: r.cell(WL, WLc[k], er)
        f = {'P': i + 1, 'name': f'={e("name")}&""', 'kind': f'={e("kind")}&""', 'pco': f'=N({e("co_i")})', 'act': f'=IF({c("name")}="",0,1)'}
        for k in range(1, N_CO + 1):
            h, o = party_terms(r, c('P'), k, c('pco'), 'c_le')
            f[f'h{k}'] = f'=IF(OR({c("act")}=0,司名{k}=""),0,ROUND({h},2))'
            f[f'o{k}'] = f'=IF(OR({c("act")}=0,司名{k}=""),0,ROUND({o},2))'
        f['h_sel'] = '=' + sel([c(f'h{k}') for k in range(1, N_CO + 1)])
        f['o_sel'] = '=' + sel([c(f'o{k}') for k in range(1, N_CO + 1)])
        f['credit'] = f'=N({e("credit_u")})'
        f['ar_rank'] = f'=IF(AND(OR({c("kind")}="客户",{c("kind")}="内部公司"),{c("h_sel")}>0.005),{c("h_sel")}+{c("P")}*1E-9,0)'
        f['ap_rank'] = f'=IF(AND({c("kind")}<>"客户",{c("h_sel")}<-0.005),-{c("h_sel")}+{c("P")}*1E-9,0)'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)
