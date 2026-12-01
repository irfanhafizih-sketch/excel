"""销售底稿 of the A089 report book: one row per 期初应收 row (block 1, rows 1..N_QA) and per 销售 row (block 2).
Everything a sale needs: 底价、高开、业务员承担、高开净额、应收记谁 (pid) and how much, 先欠先还 paid share at 月末／月初前／区间止,
the 业务员's release of 高开 by month, 提成, 成本 (加权平均 from 库存底稿, 直发 = 进货价), 商业费用的基数 and the share of the
month's 商业费用, inventory moves, and the problem code for 数据检查 (rows with a red problem do not count)."""
from rbase89 import *
from ledger89a import price_at, person_idx

# problem codes of a sale row (red = the row does not count; orange 注意 = it counts)
XD_ERR = ['', '日期不对（要填真的日期）', '日期在开账以前（不算；开账前没回款的填在期初应收）', '日期超出报表的月份范围（开账起 24 个月）',
          '商业没填或不在【商业】表里', '客户没填或不在【客户】表里', '商品没填或不在【商品】表里', '数量没填或不是数字',
          '单价、金额、底价、快递费要填数字', '类型不对（销售／赠送／样品／内购／活动／调拨）', '调拨要填调入商业（【商业】表里的、跟出库商业不一样）',
          '结算填的不对（客户付款／代收货款／业务员结算）', '业务员不在【人员】表里（姓名或编号）', '欠款对象不在客户、商业、人员、往来单位里',
          '金额没填（也没有数量和单价）', '厂家直发的商业要选业务员或客户付款以外的结算？（厂家直发不能业务员结算）']
XD_WARN = ['', '注意：没有业务员（客户也没设业务员），按公司开货算（没有高开）', '注意：单价没填，按供货价',
           '注意：价格表没有供货价，单价按 0', '注意：卖得比底价低（高开是负数）', '注意：开票填的不是“是／否”，按开票',
           '注意：客户停用或商品停售了']
NXE = len(XD_ERR)


def build_xd(ws, r):
    keys = (['blk', 'src', 'date_r', 'doc', 'biz_t', 'cus_t', 'sp_t', 'prod_t', 'qty_r', 'price_r', 'amt_r', 'inv_t', 'settle_t',
             'exp_r', 'dj_r', 'xtype_t', 'tobiz_t', 'note',
             'has', 'd', 'mi', 'k', 'biz', 'bt', 'cus', 'pid0', 'spx', 'sp', 'rt', 'mode', 'p', 'xt', 'tb', 'tbt', 'q',
             'gh', 'price', 'amt', 'djp', 'djamt', 'gk', 'inv', 'st', 'cstd',
             'okey', 'okey2', 'fr2', 'obt', 'odj', 'exr', 'eshare', 'exp', 'expsp', 'burden', 'net', 'avg', 'cost', 'ar', 'pid', 'prow', 'arpos', 'arneg',
             'key', 'pk', 'rk', 'cumb', 'pe', 'ps', 'pq', 'wfe', 'wfs', 'due', 'hold', 'back', 'rel', 'unrel', 'opene', 'gbiz', 'openq', 'days', 'odq', 'age', 'tc',
             'tr', 'oq', 'bp', 'tbp', 'b1', 'b2', 'b3', 'b4', 'pf', 'feec', 'fee', 'dept', 'reg', 'sup',
             'err', 'warn', 'ok', 'sk',
             'kxk', 'qyk1', 'qyk2', 'qyk3', 'whk', 'ywk', 'ywm', 'cbd', 'cbq', 'fpk', 'jxk', 'jxt', 'gjx', 'gjq'])
    G = lambda name: name                     # names of other columns are xd_<key>
    def row(i, rr, c):
        blk1 = i <= N_QA
        if blk1:
            er = R0 + i - 1
            e = lambda k: r.e(QA, QAc[k], er)
            src = f'{QA}!{er}'
        else:
            er = R0 + i - N_QA - 1
            e = lambda k: r.e(XS, XSc[k], er)
            src = f'{XS}!{er}'
        none = '=""'
        f = {
            'blk': 1 if blk1 else 2,
            'src': er,
            'date_r': f'=IF({e("date")}&""="","",{e("date")})',
            'doc': f'={tr(e("doc"))}',
            'biz_t': f'={tr(e("biz"))}',
            'cus_t': f'={tr(e("obj" if blk1 else "cus"))}',
            'sp_t': f'={tr(e("sp"))}',
            'prod_t': f'={tr(e("prod"))}',
            'qty_r': f'=IF({e("qty")}&""="","",{e("qty")})',
            'price_r': f'=IF({e("price")}&""="","",{e("price")})',
            'amt_r': f'=IF({e("amt")}&""="","",{e("amt")})',
            'inv_t': f'={tr(e("inv"))}',
            'settle_t': f'={tr(e("settle"))}',
            'exp_r': none if blk1 else f'=IF({e("exp")}&""="","",{e("exp")})',
            'dj_r': f'=IF({e("dj")}&""="","",{e("dj")})',
            'xtype_t': none if blk1 else f'={tr(e("xtype"))}',
            'tobiz_t': none if blk1 else f'={tr(e("tobiz"))}',
            'note': f'={tr(e("note"))}',
        }
        a = c
        f['has'] = (f'=IF(OR({a("date_r")}&""<>"",{a("biz_t")}<>"",{a("cus_t")}<>"",{a("prod_t")}<>"",{a("qty_r")}&""<>"",'
                    f'{a("amt_r")}&""<>""),1,0)')
        f['d'] = f'=IF(ISNUMBER({a("date_r")}),INT({a("date_r")}),0)'
        f['mi'] = f'=IF({a("d")}>0,{mi(a("d"))},0)'
        f['k'] = f'=IF({a("d")}>0,{a("mi")}-报_开账mi,-1)'
        f['biz'] = f'={idx(a("biz_t"), "sy_name")}'
        f['bt'] = f'=IF({a("biz")}>0,INDEX(sy_type,{a("biz")}),0)'
        f['cus'] = f'={idx(a("cus_t"), "kh_name")}'
        if blk1:
            # 欠款对象: 客户、商业、人员、往来单位 (in that order)
            f['pid0'] = (f'=IF({a("cus")}>0,{PIDM}+{a("cus")},IF({idx(a("cus_t"), "sy_name")}>0,{2 * PIDM}+{idx(a("cus_t"), "sy_name")},'
                         f'IF({person_idx(a("cus_t"))}>0,{3 * PIDM}+{person_idx(a("cus_t"))},'
                         f'IF({idx(a("cus_t"), "wl_name")}>0,{4 * PIDM}+{idx(a("cus_t"), "wl_name")},0))))')
        else:
            f['pid0'] = f'=IF({a("cus")}>0,{PIDM}+{a("cus")},0)'
        f['spx'] = f'={person_idx(a("sp_t"))}'
        f['sp'] = f'=IF({a("sp_t")}<>"",{a("spx")},IF({a("cus")}>0,INDEX(kh_sp,{a("cus")}),0))'
        f['rt'] = f'=IF({a("sp")}>0,INDEX(ry_rtype,{a("sp")}),0)'
        f['mode'] = f'=IF({a("sp")}>0,INDEX(ry_mode,{a("sp")}),1)'
        f['p'] = f'={idx(a("prod_t"), "sp_name")}'
        f['xt'] = '=1' if blk1 else f'=IF({a("xtype_t")}="",1,{code_of(a("xtype_t"), XS_TYPES)})'
        f['tb'] = '=0' if blk1 else f'={idx(a("tobiz_t"), "sy_name")}'
        f['tbt'] = '=0' if blk1 else f'=IF({a("tb")}>0,INDEX(sy_type,{a("tb")}),0)'
        f['q'] = f'=IF(ISNUMBER({a("qty_r")}),{a("qty_r")},0)'
        free = f'OR({a("xt")}={XT["赠送"]},{a("xt")}={XT["样品"]},{a("xt")}={XT["调拨"]})'
        f['gh'] = f'={price_at("gh", a("p"), a("d"))}'
        f['price'] = f'=IF({free},0,IF(ISNUMBER({a("price_r")}),{a("price_r")},{a("gh")}))'
        f['amt'] = f'=IF(OR({a("ok")}=0,{free}),0,IF(ISNUMBER({a("amt_r")}),{a("amt_r")},ROUND({a("q")}*{a("price")},2)))'
        f['djp'] = f'=IF(ISNUMBER({a("dj_r")}),{a("dj_r")},{price_at("dj", a("p"), a("d"))})'
        f['djamt'] = f'=IF(OR({a("ok")}=0,{free}),0,IF({a("rt")}={RT["业务员"]},ROUND({a("q")}*{a("djp")},2),{a("amt")}))'
        f['gk'] = f'=IF({a("rt")}={RT["业务员"]},{a("amt")}-{a("djamt")},0)'
        f['inv'] = f'=IF({a("inv_t")}="否",0,1)'
        f['st'] = (f'=IF({a("settle_t")}<>"",{code_of(a("settle_t"), SETTLES)},IF({a("mode")}=2,3,'
                   f'IF({a("cus")}>0,INDEX(kh_settle,{a("cus")}),1)))')
        f['cstd'] = f'={price_at("cost", a("p"), a("d"))}'
        # 单据 (日期＋商业＋客户) and the 快递 share
        f['okey'] = '=0' if blk1 else f'=IF(AND({a("d")}>0,{a("biz")}>0,{a("cus")}>0),{a("d")}*10000000+{a("biz")}*10000+{a("cus")},0)'
        # the bill total is summed once, on the bill's first counted row (fr2 = that row); the other rows read it from there
        f['okey2'] = '=0' if blk1 else f'=IF({a("ok")}=1,{a("okey")},0)'
        f['fr2'] = '=0' if blk1 else f'=IF({a("okey")}>0,IFERROR(MATCH({a("okey")},xd_okey2,0),0),0)'
        f['obt'] = '=0' if blk1 else f'=IF(AND({a("okey2")}>0,{a("fr2")}={i}),SUMIFS(xd_djamt,xd_okey,{a("okey")},xd_ok,1),0)'
        f['odj'] = '=0' if blk1 else f'=IF({a("fr2")}>0,INDEX(xd_obt,{a("fr2")}),0)'
        f['exr'] = f'=IF({a("biz")}>0,INDEX(sy_s_exp,{a("biz")}),0)'
        f['eshare'] = (f'=IF({a("exr")}=1,IF({a("odj")}>=INDEX(sy_e_hi,{a("biz")}),0,IF({a("odj")}>=INDEX(sy_e_mid,{a("biz")}),'
                       f'INDEX(sy_e_half,{a("biz")}),1)),IF({a("exr")}=2,1,0))')
        f['exp'] = f'=IF(ISNUMBER({a("exp_r")}),{a("exp_r")},0)'
        f['expsp'] = f'=IF(AND({a("ok")}=1,{a("rt")}={RT["业务员"]}),ROUND({a("exp")}*{a("eshare")},2),0)'
        f['burden'] = (f'=IF(AND({a("ok")}=1,{a("rt")}={RT["业务员"]},{a("biz")}>0),ROUND({a("djamt")}*INDEX(sy_s_dj,{a("biz")})'
                       f'+MAX(0,{a("gk")})*IF({a("inv")}=1,INDEX(sy_s_inv,{a("biz")}),INDEX(sy_s_noinv,{a("biz")})),2)+{a("expsp")},0)')
        f['net'] = f'=IF(AND({a("ok")}=1,{a("rt")}={RT["业务员"]},{a("st")}<>3),{a("gk")}-{a("burden")},0)'
        # cost: tracked 商业 = 加权平均 of the month (库存底稿), 厂家直发 = 进货价 of the day
        f['avg'] = (f'=IF(AND({a("blk")}=2,{a("p")}>0,{a("k")}>=0,{a("k")}<{NM}),INDEX(kd_avg,({a("p")}-1)*{NM}+{a("k")}+1),0)')
        f['cost'] = (f'=IF(OR({a("ok")}=0,{a("blk")}=1,{a("xt")}={XT["调拨"]}),0,IF({a("bt")}={ST["厂家直发"]},ROUND({a("q")}*{a("cstd")},2),'
                     f'IF({a("bt")}>0,ROUND({a("q")}*{a("avg")},2),0)))')
        # 应收: 客户付款→客户, 代收货款→商业, 业务员结算→业务员 (底价＋承担), 厂家直发→直发商业 (售价－进价); 期初＝欠款对象
        f['ar'] = (f'=IF({a("ok")}=0,0,IF({a("blk")}=1,{a("amt")},IF(OR({a("xt")}={XT["赠送"]},{a("xt")}={XT["样品"]},'
                   f'{a("xt")}={XT["调拨"]}),0,IF({a("bt")}={ST["厂家直发"]},{a("amt")}-{a("cost")},IF({a("st")}=3,{a("djamt")}+{a("burden")},'
                   f'{a("amt")})))))')
        f['pid'] = (f'=IF({a("ok")}=0,0,IF({a("blk")}=1,{a("pid0")},IF(OR({a("bt")}={ST["厂家直发"]},{a("st")}=2),{2 * PIDM}+{a("biz")},'
                    f'IF({a("st")}=3,{3 * PIDM}+{a("sp")},{a("pid0")}))))')
        f['prow'] = f'={prow(a("pid"))}'
        f['arpos'] = f'=IF({a("pid")}>0,MAX(0,{a("ar")}),0)'
        f['arneg'] = f'=IF({a("pid")}>0,MAX(0,-{a("ar")}),0)'
        f['key'] = f'=IF({a("d")}>0,{a("d")}*{SKM}+{i},0)'
        # pk = 往来底稿 row × 1E10 ＋ key (by party, then date, then row); rk = the row's place in 排序底稿 (rows with a party only)
        f['pk'] = f'=IF({a("pid")}>0,{a("prow")}*{SKEYM}+{a("key")},0)'
        f['rk'] = f'=IF({a("pk")}>0,COUNTIF(xd_pk,"<"&{a("pk")})-报_xdz+1,0)'
        # 先欠先还: this party's earlier 应收 = running total in 排序底稿 just above this row minus the total before the party
        f['cumb'] = (f'=IF({a("arpos")}>0,ROUND(IF({a("rk")}<=1,0,INDEX(xs_arpos,{a("rk")}-1))'
                     f'-IF(INDEX(wd_ps0,{a("prow")})=0,0,INDEX(xs_arpos,INDEX(wd_ps0,{a("prow")}))),2),0)')
        for t, d in (('pe', '月末日'), ('ps', '月初前'), ('pq', '区间止')):
            pool = {'pe': 'wd_poole', 'ps': 'wd_pools', 'pq': 'wd_poolq'}[t]
            f[t] = (f'=IF(AND({a("arpos")}>0,{a("d")}<={d}),MAX(0,MIN({a("arpos")},INDEX({pool},{a("prow")})-{a("cumb")})),0)')
        # wage release fraction: 代收货款＝开单就算回款; 客户付款 (and 期初 with an 业务员) by 先欠先还; others 0
        wf = lambda p, d: (f'IF({a("net")}=0,0,IF({a("d")}>{d},0,IF(AND({a("blk")}=2,{a("st")}=2,{a("bt")}<>{ST["厂家直发"]}),1,'
                           f'IF({a("arpos")}>0,{a(p)}/{a("arpos")},1))))')
        f['wfe'] = f'={wf("pe", "月末日")}'
        f['wfs'] = f'={wf("ps", "月初前")}'
        inm = f'AND({a("blk")}=2,{a("d")}>月初前,{a("d")}<=月末日)'
        f['due'] = f'=IF({inm},{a("net")},0)'
        f['hold'] = f'=IF({inm},{a("net")}*(1-{a("wfe")}),0)'
        f['back'] = f'=IF({a("d")}<=月初前,{a("net")}*({a("wfe")}-{a("wfs")}),0)'
        f['rel'] = f'={a("due")}-{a("hold")}+{a("back")}'
        f['unrel'] = f'=IF({a("d")}<=月末日,{a("net")}*(1-{a("wfe")}),0)'
        f['opene'] = f'=IF(AND({a("arpos")}>0,{a("d")}<=月末日),{a("arpos")}-{a("pe")},0)'
        f['gbiz'] = f'=IF({a("pid")}=0,0,IF({a("biz")}>0,{a("biz")},IF(INT({a("pid")}/{PIDM})=2,MOD({a("pid")},{PIDM}),0)))'
        # still open at 区间止 (先欠先还) and overdue (过了账期)
        f['openq'] = f'=IF(AND({a("arpos")}>0,{a("d")}<=区间止),{a("arpos")}-{a("pq")},0)'
        f['days'] = f'=IF(INT({a("pid")}/{PIDM})=1,INDEX(kh_days,MOD({a("pid")},{PIDM})),报_账期)'
        f['odq'] = f'=IF(AND({a("openq")}>0.005,{a("d")}+{a("days")}<区间止),{a("openq")},0)'
        f['age'] = f'=IF({a("openq")}>0.005,区间止-{a("d")},-1)'
        # 提成: only 销售 rows of an 业务员 (公司开货、调拨、赠送、样品、活动、内购 do not count; returns count negative)
        f['tc'] = (f'=IF(AND({a("ok")}=1,{a("blk")}=2,{a("rt")}={RT["业务员"]},{a("xt")}={XT["销售"]},{a("p")}>0),'
                   f'IF(INDEX(sp_tc,MAX(1,{a("p")}))=1,ROUND({a("djamt")}*INDEX(ry_tc,{a("sp")}),2),0),0)')
        # inventory: tracked 商业 (过票商业、自营)
        f['tr'] = f'=IF(AND({a("ok")}=1,{a("blk")}=2,OR({a("bt")}={ST["过票商业"]},{a("bt")}={ST["自营"]})),1,0)'
        f['oq'] = f'=IF(AND({a("tr")}=1,{a("xt")}<>{XT["调拨"]}),{a("q")},0)'
        f['bp'] = f'=IF({a("tr")}=1,{a("biz")}*1000+{a("p")},0)'
        f['tbp'] = (f'=IF(AND({a("tr")}=1,{a("xt")}={XT["调拨"]},OR({a("tbt")}={ST["过票商业"]},{a("tbt")}={ST["自营"]})),'
                    f'{a("tb")}*1000+{a("p")},0)')
        # 商业费用 bases (过票商业 only)
        # (退货不退费用: returns do not lower the 商业费用)
        fe = f'AND({a("ok")}=1,{a("blk")}=2,{a("bt")}={ST["过票商业"]},{a("xt")}<>{XT["调拨"]},{a("q")}>0)'
        f['b1'] = (f'=IF({fe},CHOOSE(MAX(1,INDEX(sy_b1,{a("biz")})),{a("amt")},IF({a("inv")}=1,{a("amt")},0),{a("q")}*{a("cstd")}),0)')
        f['b2'] = f'=IF({fe},IF({a("inv")}=1,{a("amt")},0),0)'
        f['b3'] = (f'=IF({fe},IF({a("inv")}=1,IF(INDEX(sy_b3,{a("biz")})=2,{a("amt")}-{a("djamt")},{a("amt")}-{a("q")}*{a("cstd")}),0),0)')
        f['b4'] = f'=IF({fe},IF({a("inv")}=1,0,{a("amt")}),0)'
        f['pf'] = f'=IF(AND({fe},{a("okey")}>0),IF({a("fr2")}={i},1,0),0)'       # first counted row of its bill
        srow = f'({a("biz")}-1)*{NM}+{a("k")}+1'
        f['feec'] = (f'=IF(AND({fe},{a("k")}>=0,{a("k")}<{NM}),INDEX(sy_r1,{a("biz")})*{a("b1")}+INDEX(sy_r2,{a("biz")})*{a("b2")}'
                     f'+INDEX(sd_er3,{srow})*{a("b3")}+INDEX(sy_r4,{a("biz")})*{a("b4")}+INDEX(sy_paper,{a("biz")})*{a("pf")},0)')
        f['fee'] = f'=IF({a("feec")}=0,0,{a("feec")}*INDEX(sd_factor,{srow}))'
        f['dept'] = f'=IF({a("sp")}>0,INDEX(ry_dept,{a("sp")}),0)'
        f['reg'] = f'=IF({a("cus")}>0,INDEX(kh_reg,{a("cus")}),0)'
        f['sup'] = f'=IF(AND({a("bt")}={ST["厂家直发"]},{a("biz")}>0),INDEX(sy_sup,{a("biz")}),0)'
        # problems
        notnum = lambda x: f'AND({a(x)}&""<>"",NOT(ISNUMBER({a(x)})))'
        errs = [
            (f'{a("d")}=0', 1),
            (f'AND({a("blk")}=2,{a("d")}<报_开账日)', 2),
            (f'AND({a("blk")}=2,OR({a("k")}<0,{a("k")}>={NM}))', 3),
            (f'AND({a("blk")}=2,{a("biz")}=0)' if not blk1 else f'AND({a("biz_t")}<>"",{a("biz")}=0)', 4),
            (f'AND({a("blk")}=2,{a("cus")}=0)', 5),
            (f'AND({a("blk")}=1,{a("pid0")}=0)', 13),
            (f'OR(AND({a("blk")}=2,{a("p")}=0),AND({a("prod_t")}<>"",{a("p")}=0))', 6),
            (f'AND({a("blk")}=2,NOT(ISNUMBER({a("qty_r")})))', 7),
            (f'OR({notnum("price_r")},{notnum("amt_r")},{notnum("dj_r")},{notnum("exp_r")},{notnum("qty_r")})', 8),
            (f'{a("xt")}=0', 9),
            (f'AND({a("xt")}={XT["调拨"]},OR({a("tb")}=0,{a("tb")}={a("biz")}))', 10),
            (f'AND({a("settle_t")}<>"",{code_of(a("settle_t"), SETTLES)}=0)', 11),
            (f'AND({a("sp_t")}<>"",{a("spx")}=0)', 12),
            (f'AND({a("blk")}=1,NOT(ISNUMBER({a("amt_r")})),NOT(AND(ISNUMBER({a("qty_r")}),{a("p")}>0)))', 14),
            (f'AND({a("bt")}={ST["厂家直发"]},{a("st")}=3)', 15),
        ]
        ef = '0'
        for cond, code_ in reversed(errs):
            ef = f'IF({cond},{code_},{ef})'
        f['err'] = f'=IF({a("has")}=0,0,{ef})'
        warns = [
            (f'AND({a("sp")}=0,{a("blk")}=2)', 1),
            # (code 2 「单价没填，按供货价」 is not a problem: a blank 单价 means 供货价 — no longer flagged)
            (f'AND({a("blk")}=2,NOT(ISNUMBER({a("price_r")})),NOT(ISNUMBER({a("amt_r")})),{a("xt")}<>{XT["赠送"]},'
             f'{a("xt")}<>{XT["样品"]},{a("xt")}<>{XT["调拨"]},{a("gh")}=0)', 3),
            (f'AND({a("rt")}={RT["业务员"]},({a("amt")}-{a("djamt")})*SIGN({a("q")})<-0.005)', 4),
            (f'AND({a("inv_t")}<>"",{a("inv_t")}<>"是",{a("inv_t")}<>"否")', 5),
            (f'AND({a("blk")}=2,{a("p")}>0,INDEX(sp_stop,MAX(1,{a("p")}))=1)', 6),
        ]
        wfm = '0'
        for cond, code_ in reversed(warns):
            wfm = f'IF({cond},{code_},{wfm})'
        f['warn'] = f'=IF(OR({a("has")}=0,{a("err")}>0),0,{wfm})'
        f['ok'] = f'=IF(AND({a("has")}=1,{a("err")}=0),1,0)'
        f['sk'] = f'=IF({a("ok")}=1,{a("key")},0)'
        # keys for the reports' lists, so that their sums need one condition (SUMIF) and their lists one SMALL instead of a
        # conditional sum / MINIFS with six or eight conditions over the whole table (the selections are the reports' 黄格)
        selm = f'AND({a("mi")}>选年*12,{a("mi")}<=选年*12+12)'          # 首页 year
        mm = f'{a("mi")}-选年*12'
        one = lambda sel, x: f'OR({sel}=0,{a(x)}={sel})'
        if blk1:
            for k in ('kxk', 'qyk1', 'qyk2', 'qyk3', 'whk', 'ywk', 'ywm', 'fpk', 'jxk', 'jxt', 'gjx', 'gjq'):
                f[k] = '=0'
            f['whk'] = (f'=IF(AND({a("openq")}>0.005,{one("wh_sp", "sp")},{one("wh_cus", "cus")},{one("wh_biz", "gbiz")}),'
                        f'{a("key")},0)')
            f['cbd'] = '=-1'
            f['cbq'] = '=-1'
        else:
            # 客户销售: customer × month of the year (业务员、区域、事业部 selections)
            f['kxk'] = (f'=IF(AND({a("cus")}>0,{selm},{one("kx_sp", "sp")},{one("kx_reg", "reg")},{one("kx_dept", "dept")}),'
                        f'{a("cus")}*100+{mm},0)')
            # 区域销售 ① region × month, ② product × month (客户、业务员、商品 selections; ② also 区域), ③ the rows of 区间
            qsel = f'AND({selm},{one("qy_cus", "cus")},{one("qy_sp", "sp")},{one("qy_p", "p")})'
            f['qyk1'] = f'=IF({qsel},{a("reg")}*100+{mm},0)'
            f['qyk2'] = f'=IF(AND({a("qyk1")}>0,{one("qy_reg", "reg")}),{a("p")}*100+{mm},0)'
            f['qyk3'] = (f'=IF(AND({a("ok")}=1,{one("qy_cus", "cus")},{one("qy_sp", "sp")},{one("qy_p", "p")},{one("qy_reg", "reg")},'
                         f'{a("d")}>区间前,{a("d")}<=区间止),{a("key")},0)')
            # 未回款 (业务员、客户、商业 selections)
            f['whk'] = (f'=IF(AND({a("openq")}>0.005,{one("wh_sp", "sp")},{one("wh_cus", "cus")},{one("wh_biz", "gbiz")}),'
                        f'{a("key")},0)')
            # 业务员查询: the rows of 区间, and the month of every row of that 业务员
            f['ywk'] = f'=IF(AND({a("ok")}=1,yw_j>0,{a("sp")}=yw_j,{a("d")}>区间前,{a("d")}<=区间止),{a("key")},0)'
            f['ywm'] = f'=IF(AND(yw_j>0,{a("sp")}=yw_j),{a("mi")},0)'
            # 发票汇总: 商业 × month of the 开票 sales
            f['fpk'] = f'=IF(AND({a("inv")}=1,{a("biz")}>0,{a("mi")}>0),{a("biz")}*{FPKM}+{a("mi")},0)'
            # 成本分析: 事业部 / 商品 of the rows in its period (−1 = outside)
            inp_ = f'AND({a("d")}>成本lo,{a("d")}<=成本hi)'
            f['cbd'] = f'=IF({inp_},{a("dept")},-1)'
            f['cbq'] = f'=IF({inp_},{a("p")},-1)'
            # 进销存: 商品×10 ＋ 1 (到月初前) / 2 (这个月); jxk = 出库 of the 商业 it shows (all 商业: every row), jxt = 调入
            cls = f'{a("p")}*10+IF({a("d")}<=月初前,1,2)'
            f['jxk'] = f'=IF(AND({a("p")}>0,{a("d")}>0,{a("d")}<=月末日,OR(jx_b=0,AND({a("tr")}=1,{a("biz")}=jx_b))),{cls},0)'
            f['jxt'] = f'=IF(AND(jx_b>0,{a("tbp")}=jx_b*1000+{a("p")},{a("d")}>0,{a("d")}<=月末日),{cls},0)'
            # 供应商进货 ① 厂家×100＋月, ② 商品×100＋月 of the 厂家 chosen there (厂家直发的进价)
            f['gjx'] = f'=IF(AND({a("sup")}>0,{selm}),{a("sup")}*100+{mm},0)'
            f['gjq'] = f'=IF(AND(gj_sup>0,{a("sup")}=gj_sup,{selm}),{a("p")}*100+{mm},0)'
        return f
    text = ('doc', 'biz_t', 'cus_t', 'sp_t', 'prod_t', 'inv_t', 'settle_t', 'xtype_t', 'tobiz_t', 'note')
    fm = {k: '#,##0.00' for k in ('amt', 'djamt', 'gk', 'burden', 'net', 'cost', 'ar', 'fee', 'feec')}
    fm.update(date_r='yyyy-mm-dd', d='0')
    C = table(ws, 'xd', keys, NXD, row, fmts=fm, text_keys=text,
              title_text=f'销售底稿（隐藏）：第 1～{N_QA} 行＝期初应收，后面＝销售；底价、高开、业务员承担、应收记谁、先欠先还、成本、商业费用')
    return C
