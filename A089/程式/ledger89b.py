"""销售底稿 of the A089 report book (第三版): one row per 期初余额 row (block 1, rows 1..N_QY: only its 应收账款 rows count, as the
earliest debt of that 对象) and per 销售录入 row (block 2). Everything a sale needs: 底价、高开、业务员承担 (高开扣点＋快递分担)、
高开净额, 应收记谁 (pid, by the 结算方式 table: 客户／商业 (代收货款)／业务员 (业务结算); a 厂家直发 商业 always: 售价－进价) and how much,
the 先欠先还 paid share at 月末／月初前／区间止, the 业务员's 高开 paid by month (按回款／当月发／不发), 成本 (加权平均 from 库存底稿,
厂家直发 = 进货价), the 商业费用 bases and the share of the month's 商业费用, and the problem code for 数据检查 (rows with a red problem do
not count)."""
from rbase89 import *
from ledger89a import price_at, person_idx, obj_pid

# problem codes of a sale row (red = the row does not count; orange 注意 = it counts)
XD_ERR = ['', '日期不对（要填真的日期）', '日期在开账以前（不算；开账前没回款的填在期初余额“应收账款”）',
          '日期超出报表的月份范围（开账起 24 个月）', '出库商业没填或不在【商业登记】里', '客户没填或不在【客户登记】里',
          '商品没填或不在【商品登记】里', '数量没填或不是数字', '单价、金额、底价、运费要填数字', '业务员不在【人员登记】里（姓名或编号）',
          '欠款对象不在客户、商业、人员里（期初余额的应收账款）', '金额没填']
XD_WARN = ['', '注意：没有业务员（客户也没设业务员），按公司开货算（没有高开）', '注意：价格表没有供货价，单价按 0',
           '注意：卖得比底价低（高开是负数）', '注意：是否开票没填“是／否”（按不开票算）', '注意：结款方式不在【客户登记】的结算方式里（按客户付款算）',
           '注意：厂家直发的商业，货款按厂家回款算（选了业务结算也一样）',
           '注意：底价是 0（商品登记、价格调整都没有底价），整个金额都算业务员的高开']
NXE = len(XD_ERR)


def build_xd(ws, r):
    keys = (['blk', 'src', 'date_r', 'biz_t', 'cus_t', 'sp_t', 'prod_t', 'qty_r', 'price_r', 'amt_r', 'settle_t', 'days_r', 'inv_t',
             'invno_t', 'exp_r', 'dj_r',
             'has', 'd', 'mi', 'k', 'biz', 'bt', 'cus', 'pid0', 'spx', 'sp', 'rt', 'p', 'q', 'gh', 'price', 'amt', 'djp', 'djamt', 'gk',
             'inv', 'js', 'who', 'gkr', 'cstd',
             'okey', 'okey2', 'fr2', 'obt', 'odj', 'exr', 'eshare', 'exp', 'expsp', 'kd', 'burden', 'net', 'self', 'gkp', 'burp', 'avg',
             'cost', 'ar',
             'pid', 'prow', 'arpos', 'arneg',
             'key', 'pk', 'rk', 'cumb', 'pe', 'ps', 'pq', 'wfe', 'wfs', 'due', 'hold', 'back', 'rel', 'unrel', 'opene', 'gbiz', 'openq',
             'days', 'odq', 'age', 'tr', 'oq', 'bp', 'b1', 'b2', 'b3', 'pf', 'feec', 'fee', 'dept', 'sup',
             'err', 'warn', 'ok', 'sk',
             'kxk', 'klk', 'rpk', 'whk', 'ywk', 'ywm', 'cbq', 'gjx', 'gjq'])
    def row(i, rr, c):
        blk1 = i <= N_QY
        if blk1:
            er = QY_R0 + i - 1
            e = lambda k: r.e(QY, QYc[k], er)
        else:
            er = XS_R0 + i - N_QY - 1
            e = lambda k: r.e(XS, XSc[k], er)
        none = '=""'
        a = c
        if blk1:
            # 期初余额: only the rows whose 项目 is 应收账款 (an 对象's debt on the 开账 day)
            isar = f'{tr(r.e(QY, QYc["item"], er))}="应收账款"'
            f = {'blk': 1, 'src': er,
                 'date_r': f'=IF({isar},报_开账前,"")', 'biz_t': none,
                 'cus_t': f'=IF({isar},{tr(e("obj"))},"")', 'sp_t': none, 'prod_t': none, 'qty_r': none, 'price_r': none,
                 'amt_r': f'=IF({isar},IF({e("amt")}&""="","",{e("amt")}),"")', 'settle_t': none, 'days_r': none, 'inv_t': none,
                 'invno_t': none, 'exp_r': none, 'dj_r': none}
        else:
            f = {'blk': 2, 'src': er,
                 'date_r': f'=IF({e("date")}&""="","",{e("date")})',
                 'biz_t': f'={tr(e("biz"))}', 'cus_t': f'={tr(e("cus"))}', 'sp_t': f'={tr(e("sp"))}', 'prod_t': f'={tr(e("prod"))}',
                 'qty_r': f'=IF({e("qty")}&""="","",{e("qty")})', 'price_r': f'=IF({e("price")}&""="","",{e("price")})',
                 'amt_r': f'=IF({e("amt")}&""="","",{e("amt")})', 'settle_t': f'={tr(e("settle"))}',
                 'days_r': f'=IF({e("days")}&""="","",{e("days")})', 'inv_t': f'={tr(e("inv"))}', 'invno_t': f'={tr(e("invno"))}',
                 'exp_r': f'=IF({e("exp")}&""="","",{e("exp")})', 'dj_r': f'=IF({e("dj")}&""="","",{e("dj")})'}
        f['has'] = (f'=IF(OR({a("date_r")}&""<>"",{a("biz_t")}<>"",{a("cus_t")}<>"",{a("prod_t")}<>"",{a("qty_r")}&""<>"",'
                    f'{a("amt_r")}&""<>""),1,0)')
        f['d'] = f'=IF(ISNUMBER({a("date_r")}),INT({a("date_r")}),0)'
        f['mi'] = f'=IF({a("d")}>0,{mi(a("d"))},0)'
        f['k'] = f'=IF({a("d")}>0,{a("mi")}-报_开账mi,-1)'
        f['biz'] = f'={idx(a("biz_t"), "sy_name")}'
        f['bt'] = f'=IF({a("biz")}>0,INDEX(sy_type,{a("biz")}),0)'
        f['cus'] = f'={idx(a("cus_t"), "kh_name")}'
        if blk1:
            f['pid0'] = f'={obj_pid(a("cus_t"))}'
        else:
            f['pid0'] = f'=IF({a("cus")}>0,{PIDM}+{a("cus")},0)'
        f['spx'] = f'={person_idx(a("sp_t"))}'
        f['sp'] = f'=IF({a("sp_t")}<>"",{a("spx")},IF({a("cus")}>0,INDEX(kh_sp,{a("cus")}),0))'
        f['rt'] = f'=IF(AND({a("blk")}=2,{a("sp")}>0),INDEX(ry_rtype,{a("sp")}),0)'
        f['p'] = f'={idx(a("prod_t"), "sp_name")}'
        f['q'] = f'=IF(ISNUMBER({a("qty_r")}),{a("qty_r")},0)'
        f['gh'] = f'={price_at("gh", a("p"), a("d"))}'
        f['price'] = f'=IF(ISNUMBER({a("price_r")}),{a("price_r")},{a("gh")})'
        f['amt'] = f'=IF({a("ok")}=0,0,IF(ISNUMBER({a("amt_r")}),{a("amt_r")},ROUND({a("q")}*{a("price")},2)))'
        f['djp'] = f'=IF(ISNUMBER({a("dj_r")}),{a("dj_r")},{price_at("dj", a("p"), a("d"))})'
        f['djamt'] = f'=IF({a("ok")}=0,0,IF({a("rt")}={RT["业务员"]},ROUND({a("q")}*{a("djp")},2),{a("amt")}))'
        f['gk'] = f'=IF({a("rt")}={RT["业务员"]},{a("amt")}-{a("djamt")},0)'
        f['inv'] = f'=IF({a("inv_t")}="是",1,0)'
        # 结算方式: the row's, else the customer's; not in the table = 客户付款 (应收记客户, 高开按回款)
        f['js'] = f'=IF({a("settle_t")}<>"",{idx(a("settle_t"), "js_name")},IF({a("cus")}>0,INDEX(kh_js,{a("cus")}),0))'
        f['who'] = f'=IF({a("js")}>0,INDEX(js_who,{a("js")}),1)'
        f['gkr'] = f'=IF({a("bt")}={ST["厂家直发"]},1,IF({a("js")}>0,INDEX(js_gkr,{a("js")}),1))'
        f['cstd'] = f'={price_at("cost", a("p"), a("d"))}'
        # 单据 (日期＋商业＋客户) and the 快递 share
        f['okey'] = '=0' if blk1 else f'=IF(AND({a("d")}>0,{a("biz")}>0,{a("cus")}>0),{a("d")}*10000000+{a("biz")}*10000+{a("cus")},0)'
        # the bill total is summed once, on the bill's first counted row (fr2 = that row); the other rows read it from there
        f['okey2'] = '=0' if blk1 else f'=IF({a("ok")}=1,{a("okey")},0)'
        f['fr2'] = '=0' if blk1 else f'=IF({a("okey")}>0,IFERROR(MATCH({a("okey")},xd_okey2,0),0),0)'
        f['obt'] = '=0' if blk1 else f'=IF(AND({a("okey2")}>0,{a("fr2")}={i}),SUMIFS(xd_djamt,xd_okey,{a("okey")},xd_ok,1),0)'
        f['odj'] = '=0' if blk1 else f'=IF({a("fr2")}>0,INDEX(xd_obt,{a("fr2")}),0)'
        f['exr'] = f'=IF({a("biz")}>0,INDEX(sy_s_exp,{a("biz")}),0)'
        f['eshare'] = (f'=IF({a("exr")}=1,IF({a("odj")}>=INDEX(sy_e_hi,{a("biz")}),0,IF(AND(INDEX(sy_e_mid,{a("biz")})>0,'
                       f'{a("odj")}>=INDEX(sy_e_mid,{a("biz")})),INDEX(sy_e_half,{a("biz")}),1)),0)')
        f['exp'] = f'=IF(AND({a("ok")}=1,ISNUMBER({a("exp_r")})),{a("exp_r")},0)'
        f['expsp'] = f'=IF(AND({a("ok")}=1,{a("rt")}={RT["业务员"]}),ROUND({a("exp")}*{a("eshare")},2),0)'
        # 高开扣点 (her 商业登记 M／N: 业务员 高开减底价 × 开票／不开票 rate) and what he bears in all
        f['kd'] = (f'=IF(AND({a("ok")}=1,{a("rt")}={RT["业务员"]},{a("biz")}>0),ROUND(MAX(0,{a("gk")})*IF({a("inv")}=1,'
                   f'INDEX(sy_s_inv,{a("biz")}),INDEX(sy_s_noinv,{a("biz")})),2),0)')
        f['burden'] = f'={a("kd")}+{a("expsp")}'
        # 高开净额 the company pays him (not 业务结算: he keeps that one himself = self)
        f['net'] = f'=IF(AND({a("ok")}=1,{a("rt")}={RT["业务员"]},{a("gkr")}<>3),{a("gk")}-{a("burden")},0)'
        f['self'] = f'=IF(AND({a("ok")}=1,{a("rt")}={RT["业务员"]},{a("gkr")}=3,{a("who")}=3),{a("gk")}-{a("burden")},0)'
        earn = f'AND({a("ok")}=1,{a("rt")}={RT["业务员"]},OR({a("gkr")}<>3,{a("who")}=3))'
        f['gkp'] = f'=IF({earn},{a("gk")},0)'
        f['burp'] = f'=IF({earn},{a("burden")},0)'
        # cost: tracked 商业 = 加权平均 of the month (库存底稿), 厂家直发 = 进货价 of the day
        f['avg'] = (f'=IF(AND({a("blk")}=2,{a("p")}>0,{a("k")}>=0,{a("k")}<{NM}),INDEX(kd_avg,({a("p")}-1)*{NM}+{a("k")}+1),0)')
        f['cost'] = (f'=IF(OR({a("ok")}=0,{a("blk")}=1),0,IF({a("bt")}={ST["厂家直发"]},ROUND({a("q")}*{a("cstd")},2),'
                     f'IF({a("bt")}>0,ROUND({a("q")}*{a("avg")},2),0)))')
        # 应收: 客户 / 商业 (代收货款) / 业务员 (业务结算: 底价＋承担); 厂家直发 → the 直发 商业 (售价－进价); 期初＝欠款对象
        f['ar'] = (f'=IF({a("ok")}=0,0,IF({a("blk")}=1,{a("amt")},IF({a("bt")}={ST["厂家直发"]},{a("amt")}-{a("cost")},'
                   f'IF(AND({a("who")}=3,{a("rt")}={RT["业务员"]},{a("gkr")}=3),{a("djamt")}+{a("burden")},{a("amt")}))))')
        f['pid'] = (f'=IF({a("ok")}=0,0,IF({a("blk")}=1,{a("pid0")},IF(OR({a("bt")}={ST["厂家直发"]},{a("who")}=2),{2 * PIDM}+{a("biz")},'
                    f'IF(AND({a("who")}=3,{a("sp")}>0),{3 * PIDM}+{a("sp")},{a("pid0")}))))')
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
        # 高开 paid: 当月发＝开单就算; 按回款 by 先欠先还 of the money owed on the row; 不发 = 0 (net is 0 then)
        wf = lambda p, d: (f'IF({a("net")}=0,0,IF({a("d")}>{d},0,IF({a("gkr")}=2,1,IF({a("arpos")}>0,{a(p)}/{a("arpos")},1))))')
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
        # still open at 区间止 (先欠先还) and overdue (过了账期: the row's 帐期天数, else the customer's / 结算方式's)
        f['openq'] = f'=IF(AND({a("arpos")}>0,{a("d")}<=区间止),{a("arpos")}-{a("pq")},0)'
        f['days'] = (f'=IF(ISNUMBER({a("days_r")}),{a("days_r")},IF({a("cus")}>0,INDEX(kh_days,{a("cus")}),'
                     f'IF({a("js")}>0,INDEX(js_days,{a("js")}),0)))')
        f['odq'] = f'=IF(AND({a("openq")}>0.005,{a("d")}+{a("days")}<区间止),{a("openq")},0)'
        f['age'] = f'=IF({a("openq")}>0.005,区间止-{a("d")},-1)'
        # inventory: tracked 商业 (过票商业、自营)
        f['tr'] = f'=IF(AND({a("ok")}=1,{a("blk")}=2,OR({a("bt")}={ST["过票商业"]},{a("bt")}={ST["自营"]})),1,0)'
        f['oq'] = f'=IF({a("tr")}=1,{a("q")},0)'
        f['bp'] = f'=IF({a("tr")}=1,{a("biz")}*1000+{a("p")},0)'
        # 商业费用 bases (过票商业 only; returns do not lower the 商业费用): b1 = 出库金额 (管理费基数 1), b2 = 开票金额,
        # b3 = 高开基数 (开票的：开票金额－进货价 or 开票金额－底价，按商业登记 T)
        fe = f'AND({a("ok")}=1,{a("blk")}=2,{a("biz")}>0,{a("q")}>0)'
        f['b1'] = f'=IF(AND({fe},INDEX(sy_b1,MAX(1,{a("biz")}))=1),{a("amt")},0)'
        f['b2'] = f'=IF({fe},IF({a("inv")}=1,{a("amt")},0),0)'
        f['b3'] = (f'=IF({fe},IF({a("inv")}=1,MAX(0,IF(INDEX(sy_b3,{a("biz")})=2,{a("amt")}-ROUND({a("q")}*{a("djp")},2),'
                   f'{a("amt")}-ROUND({a("q")}*{a("cstd")},2))),0),0)')
        f['pf'] = f'=IF(AND({fe},{a("okey")}>0),IF({a("fr2")}={i},1,0),0)'       # first counted row of its bill
        srow = f'({a("biz")}-1)*{NM}+{a("k")}+1'
        f['feec'] = (f'=IF(AND({fe},{a("k")}>=0,{a("k")}<{NM}),INDEX(sy_r1,{a("biz")})*{a("b1")}+INDEX(sy_r2,{a("biz")})*{a("b2")}'
                     f'+INDEX(sd_er3,{srow})*{a("b3")}+{a("exp")}+INDEX(sy_paper,{a("biz")})*{a("pf")},0)')
        f['fee'] = f'=IF({a("feec")}=0,0,{a("feec")}*INDEX(sd_factor,{srow}))'
        f['dept'] = f'=IF({a("sp")}>0,INDEX(ry_dept,{a("sp")}),0)'
        f['sup'] = f'=IF(AND({a("bt")}={ST["厂家直发"]},{a("biz")}>0),INDEX(sy_sup,{a("biz")}),0)'
        # problems
        notnum = lambda x: f'AND({a(x)}&""<>"",NOT(ISNUMBER({a(x)})))'
        errs = [
            (f'{a("d")}=0', 1),
            (f'AND({a("blk")}=2,{a("d")}<报_开账日)', 2),
            (f'AND({a("blk")}=2,OR({a("k")}<0,{a("k")}>={NM}))', 3),
            (f'AND({a("blk")}=2,{a("biz")}=0)', 4),
            (f'AND({a("blk")}=2,{a("cus")}=0)', 5),
            (f'AND({a("blk")}=1,{a("pid0")}=0)', 10),
            (f'AND({a("blk")}=1,{a("pid0")}>0,INT({a("pid0")}/{PIDM})=4)', 10),
            (f'AND({a("blk")}=2,{a("p")}=0)', 6),
            (f'AND({a("blk")}=2,NOT(ISNUMBER({a("qty_r")})))', 7),
            (f'OR({notnum("price_r")},{notnum("amt_r")},{notnum("dj_r")},{notnum("exp_r")},{notnum("qty_r")})', 8),
            (f'AND({a("sp_t")}<>"",{a("spx")}=0)', 9),
            (f'AND({a("blk")}=1,NOT(ISNUMBER({a("amt_r")})))', 11),
        ]
        ef = '0'
        for cond, code_ in reversed(errs):
            ef = f'IF({cond},{code_},{ef})'
        f['err'] = f'=IF({a("has")}=0,0,{ef})'
        warns = [
            (f'AND({a("sp")}=0,{a("blk")}=2)', 1),
            (f'AND({a("blk")}=2,NOT(ISNUMBER({a("price_r")})),NOT(ISNUMBER({a("amt_r")})),{a("gh")}=0)', 2),
            (f'AND({a("rt")}={RT["业务员"]},({a("amt")}-{a("djamt")})*SIGN({a("q")})<-0.005)', 3),
            (f'AND({a("blk")}=2,{a("inv_t")}<>"是",{a("inv_t")}<>"否")', 4),
            (f'AND({a("blk")}=2,{a("settle_t")}<>"",{a("js")}=0)', 5),
            (f'AND({a("bt")}={ST["厂家直发"]},{a("js")}>0,INDEX(js_who,MAX(1,{a("js")}))=3)', 6),
            (f'AND({a("blk")}=2,{a("rt")}={RT["业务员"]},{a("djp")}=0,{a("amt")}<>0)', 7),
        ]
        wfm = '0'
        for cond, code_ in reversed(warns):
            wfm = f'IF({cond},{code_},{wfm})'
        f['warn'] = f'=IF(OR({a("has")}=0,{a("err")}>0),0,{wfm})'
        f['ok'] = f'=IF(AND({a("has")}=1,{a("err")}=0),1,0)'
        f['sk'] = f'=IF({a("ok")}=1,{a("key")},0)'
        # keys for the reports' lists, so that their sums need one condition (SUMIF) and their lists one SMALL
        selm = f'AND({a("mi")}>选年*12,{a("mi")}<=选年*12+12)'          # 首页 year
        mm = f'{a("mi")}-选年*12'
        one = lambda sel, x: f'OR({sel}=0,{a(x)}={sel})'
        if blk1:
            for k in ('kxk', 'klk', 'rpk', 'ywk', 'ywm', 'gjx', 'gjq'):
                f[k] = '=0'
            f['whk'] = (f'=IF(AND({a("openq")}>0.005,{one("wh_sp", "sp")},{one("wh_cus", "cus")},{one("wh_biz", "gbiz")}),'
                        f'{a("key")},0)')
            f['cbq'] = '=-1'
        else:
            # 客户销售: customer × month of the year (业务员 selection)
            f['kxk'] = f'=IF(AND({a("ok")}=1,{a("cus")}>0,{selm},{one("kx_sp", "sp")}),{a("cus")}*100+{mm},0)'
            # 客户利润分析: the customer of the rows in its period (and its 业务员 selection)
            f['klk'] = (f'=IF(AND({a("ok")}=1,{a("cus")}>0,{a("d")}>kl_lo,{a("d")}<=kl_hi,{one("kl_sp", "sp")}),{a("cus")},0)')
            # 人员利润分析表 ①: the 业务员 of the rows in its period
            f['rpk'] = f'=IF(AND({a("ok")}=1,{a("sp")}>0,{a("d")}>rp_lo,{a("d")}<=rp_hi),{a("sp")},0)'
            # 未回款 (业务员、客户、商业 selections)
            f['whk'] = (f'=IF(AND({a("openq")}>0.005,{one("wh_sp", "sp")},{one("wh_cus", "cus")},{one("wh_biz", "gbiz")}),'
                        f'{a("key")},0)')
            # 人员利润分析表 (one person): the rows of 区间, and the month of every row of that person
            f['ywk'] = f'=IF(AND({a("ok")}=1,yw_j>0,{a("sp")}=yw_j,{a("d")}>区间前,{a("d")}<=区间止),{a("key")},0)'
            f['ywm'] = f'=IF(AND({a("ok")}=1,yw_j>0,{a("sp")}=yw_j),{a("mi")},0)'
            # 产品利润分析: 商品 of the rows in its period (−1 = outside)
            f['cbq'] = f'=IF(AND({a("ok")}=1,{a("d")}>成本lo,{a("d")}<=成本hi),{a("p")},-1)'
            # 供应商进货 ① 厂家×100＋月, ② 商品×100＋月 of the 厂家 chosen there (厂家直发的进价)
            f['gjx'] = f'=IF(AND({a("ok")}=1,{a("sup")}>0,{selm}),{a("sup")}*100+{mm},0)'
            f['gjq'] = f'=IF(AND({a("ok")}=1,gj_sup>0,{a("sup")}=gj_sup,{selm}),{a("p")}*100+{mm},0)'
        return f
    text = ('biz_t', 'cus_t', 'sp_t', 'prod_t', 'settle_t', 'inv_t', 'invno_t')
    fm = {k: '#,##0.00' for k in ('amt', 'djamt', 'gk', 'burden', 'net', 'self', 'gkp', 'burp', 'cost', 'ar', 'fee', 'feec', 'kd')}
    fm.update(date_r='yyyy-mm-dd', d='0')
    C = table(ws, 'xd', keys, NXD, row, fmts=fm, text_keys=text,
              title_text=f'销售底稿（隐藏）：第 1～{N_QY} 行＝期初余额（只算应收账款），后面＝销售录入；底价、高开、业务员承担、应收记谁、'
                         '先欠先还、成本、商业费用')
    return C
