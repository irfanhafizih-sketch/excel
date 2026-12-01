"""购进底稿, 资金底稿 and the small 底稿 (期初库存 from 实时自动库存, 期初余额, 后勤工资费用, 直营红包费用, 往来调整, 商业费用) of the
A089 report book (第三版). Each row: the raw entry cells, what they mean (codes, pids), the amounts by kind, and the problem code."""
from rbase89 import *
from ledger89a import price_at, person_idx, obj_pid, ptype_ok, nk

GD_ERR = ['', '发货日期不对（要填真的日期）', '供应商没填', '商品没填或不在【商品登记】里', '入库商业没填或不在【商业登记】里',
          '入库商业是厂家直发（厂家直发的不进库存，开账以后记在销售录入，出库商业选它）', '数量没填或不是数字', '进货价、金额、折算要填数字',
          '发货日期超出报表的月份范围（开账起 24 个月）', '入库日期不对（要填日期，还没到货就空着）',
          '供应商跟客户、商业或人员同名（采购的供应商要填厂家的名字）']
GD_WARN = ['', '注意：开账以前的（只算供应商进货统计）', '注意：商品登记的供应商不是这一家', '注意：还没入库（入库日期空着：算在途）',
           '注意：入库日期早于发货日期（按发货日期入库）']
ZD_ERR = ['', '日期不对（要填真的日期）', '账户没填或不在【基础资料】资金账户里', '收入、支出都填了（一行只填一边）', '收入、支出要填数字',
          '收入、支出都没填']
ZD_PEND = ['', '待查：收支类别没填或不在【基础资料】收支类别里', '待查：这个类别要填对象', '待查：对象不在客户、商业、人员里，也不是供应商',
           '待查：对象的类型不对（例如收货款要填客户、商业或业务员，付商业费用要填商业）', '待查：内部转账要填对方账户（基础资料里的、跟这个账户不一样）']
ZD_WARN = ['', '注意：开账以前的（只算收支统计）', '注意：费用没选利润表项目，按其他费用', '注意：其他收入没选利润表项目，按其他收入']
QK_ERR = ['', '商业没填或不在【商业登记】里（要过票商业或自营）', '商品没填或不在【商品登记】里', '期初数量不是数字']
QY_ERR = ['', '项目不对（用下拉的）', '对象不在客户、商业、人员里，也不是供应商', '这个项目的对象类型不对', '金额没填或不是数字',
          '这个项目要填对象']
GZ_ERR = ['', '月份不对（写 2026-11）', '姓名没填或不在【人员登记】里', '金额要填数字', '开账以前的月份（不算）', '同一个人同一个月重复（只算上面那行）']
HB_ERR = ['', '月份不对（写 2026-11）', '客户没填或不在【客户登记】里', '数量、单价、金额要填数字', '金额没填（也没有数量和单价）',
          '开账以前的月份（不算）']
TZ_ERR = ['', '日期不对', '对象没填或找不到（客户、商业、人员、供应商）', '类型不对（用下拉的）', '这个类型的对象不对', '金额没填或不是数字',
          '日期在开账以前（不算）']
FY_ERR = ['', '月份不对（写 2026-11）', '商业没填或不在【商业登记】里', '费用要填数字', '月份超出报表范围（开账起 24 个月）']


def chain(conds, default='0'):
    f = default
    for cond, code_ in reversed(conds):
        f = f'IF({cond},{code_},{f})'
    return f


def notnum(x):
    return f'AND({x}&""<>"",NOT(ISNUMBER({x})))'


def raw(ref):
    return f'=IF({ref}&""="","",{ref})'


# ===================================================================================== 购进底稿 (采购录入)
def build_gd(ws, r):
    keys = ['date_r', 'idate_r', 'biz_t', 'sup_t', 'prod_t', 'qty_r', 'price_r', 'amt_r', 'disc_r', 'grp_r', 'terms', 'invst',
            'invno_t', 'has', 'd', 'mi', 'k', 'id', 'idu', 'ik', 'pre', 'sup', 'p', 'biz', 'bt', 'q', 'cstd', 'price', 'amt', 'grp', 'gamt', 'gdisc',
            'disc', 'net', 'trk', 'tr', 'bp', 'bal', 'err', 'warn', 'st', 'sk', 'gjk', 'gjp']
    def row(i, rr, c):
        er = GJ_R0 + i - 1
        e = lambda k: r.e(GJ, GJc[k], er)
        a = c
        f = {'date_r': raw(e('date')), 'idate_r': raw(e('idate')), 'biz_t': f'={tr(e("biz"))}', 'sup_t': f'={tr(e("sup"))}',
             'prod_t': f'={tr(e("prod"))}', 'qty_r': raw(e('qty')), 'price_r': raw(e('price')), 'amt_r': raw(e('amt')),
             'disc_r': raw(e('disc')), 'grp_r': f'=IFERROR(N({r.e(GJ, GJH["grp"], er)}),0)', 'terms': f'={tr(e("terms"))}',
             'invst': f'={tr(e("invst"))}', 'invno_t': f'={tr(e("invno"))}'}
        f['has'] = (f'=IF(OR({a("date_r")}&""<>"",{a("sup_t")}<>"",{a("prod_t")}<>"",{a("qty_r")}&""<>"",{a("amt_r")}&""<>""),1,0)')
        f['d'] = f'=IF(ISNUMBER({a("date_r")}),INT({a("date_r")}),0)'
        f['mi'] = f'=IF({a("d")}>0,{mi(a("d"))},0)'
        f['k'] = f'=IF({a("d")}>0,{a("mi")}-报_开账mi,-1)'
        f['id'] = f'=IF(ISNUMBER({a("idate_r")}),INT({a("idate_r")}),0)'
        f['idu'] = f'=IF({a("id")}>0,MAX({a("id")},{a("d")}),0)'          # in stock from (not before the 发货日期)
        f['ik'] = f'=IF({a("idu")}>0,{mi(a("idu"))}-报_开账mi,-1)'
        f['pre'] = f'=IF(AND({a("d")}>0,{a("d")}<报_开账日),1,0)'
        f['sup'] = f'=IF({a("sup_t")}="",0,IFERROR(MATCH({esc(nk(a("sup_t")))},wl_name,0),0))'
        f['p'] = f'={idx(a("prod_t"), "sp_name")}'
        f['biz'] = f'={idx(a("biz_t"), "sy_name")}'
        f['bt'] = f'=IF({a("biz")}>0,INDEX(sy_type,{a("biz")}),0)'
        f['q'] = f'=IF(ISNUMBER({a("qty_r")}),{a("qty_r")},0)'
        f['cstd'] = f'={price_at("cost", a("p"), a("d"))}'
        f['price'] = f'=IF(ISNUMBER({a("price_r")}),{a("price_r")},{a("cstd")})'
        f['amt'] = f'=IF(ISNUMBER({a("amt_r")}),{a("amt_r")},ROUND({a("q")}*{a("price")},2))'
        # 折算 (her invoice-level discount, typed on the first row of the invoice) spread over the invoice's rows by 金额
        f['grp'] = f'=IF({a("st")}=1,IF({a("grp_r")}>0,{a("grp_r")},{er}),0)'
        f['gamt'] = f'=IF({a("st")}=1,SUMIFS(gd_amt,gd_grp,{a("grp")},gd_st,1),0)'
        f['gdisc'] = f'=IF({a("st")}=1,SUMIFS(gd_disc_r,gd_grp,{a("grp")},gd_st,1),0)'
        f['disc'] = f'=IF(OR({a("st")}=0,{a("gamt")}=0),N({a("disc_r")}),ROUND({a("gdisc")}*{a("amt")}/{a("gamt")},2))'
        f['net'] = f'=IF({a("st")}=1,{a("amt")}-{a("disc")},0)'
        f['err'] = '=IF({h}=0,0,{x})'.format(h=a('has'), x=chain([
            (f'{a("d")}=0', 1), (f'{a("sup_t")}=""', 2), (f'{a("p")}=0', 3), (f'{a("biz")}=0', 4),
            (f'AND({a("bt")}={ST["厂家直发"]},{a("pre")}=0)', 5), (f'NOT(ISNUMBER({a("qty_r")}))', 6),
            (f'OR({notnum(a("price_r"))},{notnum(a("amt_r"))},{notnum(a("disc_r"))})', 7),
            (f'AND({a("pre")}=0,OR({a("k")}<0,{a("k")}>={NM}))', 8),
            (f'{notnum(a("idate_r"))}', 9),
            (f'AND({a("sup")}=0,{a("sup_t")}<>"")', 10)]))
        f['st'] = f'=IF(AND({a("has")}=1,{a("err")}=0),1,0)'
        f['bal'] = f'=IF(AND({a("st")}=1,{a("pre")}=0),1,0)'
        # stock: in the 商业 from the 入库日期 (blank = still on the way: 在途). A purchase shipped before 开账 that arrives after it
        # (入库日期 ≥ 开账日) was on the way on the 开账 day: it is not in 期初库存, so it comes in here (its money is in 期初余额)
        f['trk'] = (f'=IF(AND({a("st")}=1,OR({a("bt")}={ST["过票商业"]},{a("bt")}={ST["自营"]}),'
                    f'OR({a("pre")}=0,{a("id")}>=报_开账日)),1,0)')
        f['tr'] = f'=IF(AND({a("trk")}=1,{a("id")}>0,{a("ik")}>=0,{a("ik")}<{NM}),1,0)'
        f['bp'] = f'=IF({a("tr")}=1,{a("biz")}*1000+{a("p")},0)'
        f['warn'] = '=IF(OR({h}=0,{e}>0),0,{x})'.format(h=a('has'), e=a('err'), x=chain([
            (f'{a("pre")}=1', 1),
            (f'AND({a("p")}>0,INDEX(sp_sup,MAX(1,{a("p")}))>0,INDEX(sp_sup,MAX(1,{a("p")}))<>{a("sup")})', 2),
            (f'{a("id")}=0', 3), (f'{a("id")}<{a("d")}', 4)]))
        f['sk'] = f'=IF({a("bal")}=1,{a("d")}*{SKM}+{OFFS["gd"]}+{i},0)'
        # 供应商进货 ① (厂家×100＋月) and ② (商品×100＋月)
        ysel = f'AND({a("st")}=1,{a("mi")}>选年*12,{a("mi")}<=选年*12+12)'
        f['gjk'] = f'=IF(AND({ysel},{a("sup")}>0),{a("sup")}*100+{a("mi")}-选年*12,0)'
        f['gjp'] = f'=IF(AND({ysel},gj_sup>0,{a("sup")}=gj_sup),{a("p")}*100+{a("mi")}-选年*12,0)'
        return f
    text = ('biz_t', 'sup_t', 'prod_t', 'terms', 'invst', 'invno_t')
    table(ws, 'gd', keys, N_GJ, row, text_keys=text, fmts={'amt': '#,##0.00', 'net': '#,##0.00', 'date_r': 'yyyy-mm-dd',
                                                         'idate_r': 'yyyy-mm-dd'},
          title_text='购进底稿（隐藏）：采购录入每一行（应付、来票按发货日期；库存按入库日期，没入库＝在途；折算按金额分到这张票的每一行）；'
                     '开账以前的只算统计（bal＝0）')


# ===================================================================================== 资金底稿
ZD_DIMS = ['tf', 'ff', 'w1f', 'w2f', 'hf', 'duf', 'ddf', 'of', 'lf', 'eqf', 'plx', 'poolx', 'pend']


def build_zd(ws, r):
    keys = (['date_r', 'acct_t', 'memo', 'inc_r', 'out_r', 'cat_t', 'peer_t', 'obj_t', 'note',
             'has', 'd', 'mi', 'pre', 'acct', 'cat', 'ct', 'pli', 'opid', 'peer', 'dept', 'inc', 'out', 'net', 'err', 'pc', 'warn',
             'st', 'ok', 'cls', 'peer_t2', 'prow'] + ZD_DIMS + ['sk', 'skp'])
    def row(i, rr, c):
        e = lambda k: r.e(ZJ, ZJc[k], ZJ_R0 + i - 1)
        a = c
        f = {'date_r': raw(e('date')), 'acct_t': f'={tr(e("acct"))}', 'memo': f'={tr(e("memo"))}', 'inc_r': raw(e('inc')),
             'out_r': raw(e('out')), 'cat_t': f'={tr(e("cat"))}', 'peer_t': f'={tr(e("peer"))}', 'obj_t': f'={tr(e("obj"))}',
             'note': f'={tr(e("note"))}'}
        f['has'] = (f'=IF(OR({a("date_r")}&""<>"",{a("acct_t")}<>"",{a("inc_r")}&""<>"",{a("out_r")}&""<>"",{a("cat_t")}<>""),1,0)')
        f['d'] = f'=IF(ISNUMBER({a("date_r")}),INT({a("date_r")}),0)'
        f['mi'] = f'=IF({a("d")}>0,{mi(a("d"))},0)'
        f['pre'] = f'=IF(AND({a("d")}>0,{a("d")}<报_开账日),1,0)'
        f['acct'] = f'={idx(a("acct_t"), "acc_name")}'
        f['cat'] = f'={idx(a("cat_t"), "cat_name")}'
        f['ct'] = f'=IF({a("cat")}>0,INDEX(cat_ct,{a("cat")}),0)'
        f['pli'] = (f'=IF({a("ct")}={CT["费用"]},IF(INDEX(cat_pli,MAX(1,{a("cat")}))>{len(PL_INC_ITEMS)},INDEX(cat_pli,{a("cat")}),'
                    f'{PL_DEF[CT["费用"]]}),IF({a("ct")}={CT["其他收入"]},IF(AND(INDEX(cat_pli,MAX(1,{a("cat")}))>=1,'
                    f'INDEX(cat_pli,MAX(1,{a("cat")}))<={len(PL_INC_ITEMS)}),INDEX(cat_pli,{a("cat")}),{PL_DEF[CT["其他收入"]]}),0))')
        f['opid'] = f'={obj_pid(a("obj_t"))}'
        f['peer'] = f'={idx(a("peer_t"), "acc_name")}'
        f['dept'] = f'=IF(INT({a("opid")}/{PIDM})=3,INDEX(ry_dept,MAX(1,MOD({a("opid")},{PIDM}))),0)'
        f['inc'] = f'=IF(ISNUMBER({a("inc_r")}),{a("inc_r")},0)'
        f['out'] = f'=IF(ISNUMBER({a("out_r")}),{a("out_r")},0)'
        f['net'] = f'={a("inc")}-{a("out")}'
        f['err'] = '=IF({h}=0,0,{x})'.format(h=a('has'), x=chain([
            (f'{a("d")}=0', 1), (f'{a("acct")}=0', 2),
            (f'AND({a("inc_r")}&""<>"",{a("out_r")}&""<>"")', 3),
            (f'OR({notnum(a("inc_r"))},{notnum(a("out_r"))})', 4),
            (f'AND({a("inc_r")}&""="",{a("out_r")}&""="")', 5)]))
        f['st'] = f'=IF(AND({a("has")}=1,{a("err")}=0),1,0)'
        f['ok'] = f'=IF(AND({a("st")}=1,{a("pre")}=0),1,0)'
        # classification problems → 待查 (the money still counts in the account)
        needs = ','.join(f'{a("ct")}={x}' for x in CT_NEEDOBJ)
        typechk = 'TRUE'
        for ct_, allowed in CT_OBJ.items():
            typechk = f'IF({a("ct")}={ct_},{ptype_ok(a("opid"), allowed)},{typechk})'
        f['pc'] = '=IF({s}=0,0,{x})'.format(s=a('st'), x=chain([
            (f'{a("ct")}=0', 1),
            (f'AND(OR({needs}),{a("obj_t")}="")', 2),
            (f'AND({a("obj_t")}<>"",{a("opid")}=0,{a("ct")}<>{CT["内部转账"]})', 3),
            (f'AND({a("opid")}>0,NOT({typechk}))', 4),
            (f'AND({a("ct")}={CT["内部转账"]},OR({a("peer")}=0,{a("peer")}={a("acct")}))', 5)]))
        f['cls'] = f'=IF({a("ok")}=0,0,IF({a("pc")}>0,99,{a("ct")}))'
        f['peer_t2'] = f'=IF({a("cls")}={CT["内部转账"]},{a("peer")},0)'
        f['prow'] = f'={prow(a("opid"))}'
        cls = a('cls')
        n = a('net')
        f['tf'] = f'=IF(OR({cls}={CT["收货款"]},{cls}={CT["付货款"]}),-{n},0)'
        f['ff'] = f'=IF({cls}={CT["付商业费用"]},{n},0)'
        f['w1f'] = f'=IF({cls}={CT["发高开提成"]},{n},0)'
        f['w2f'] = f'=IF({cls}={CT["发工资"]},{n},0)'
        f['hf'] = f'=IF({cls}={CT["付返利红包"]},{n},0)'
        f['duf'] = f'=IF({cls}={CT["上游保证金"]},-{n},0)'
        f['ddf'] = f'=IF({cls}={CT["下游保证金"]},{n},0)'
        f['of'] = f'=IF({cls}={CT["往来款"]},-{n},0)'
        f['lf'] = f'=IF({cls}={CT["借款"]},{n},0)'
        f['eqf'] = f'=IF({cls}={CT["股东往来"]},{n},0)'
        f['plx'] = f'=IF({cls}={CT["费用"]},-{n},IF({cls}={CT["其他收入"]},{n},0))'
        f['poolx'] = f'=IF({cls}={CT["收货款"]},{n},0)'
        f['pend'] = f'=IF({cls}=99,-{n},0)'
        f['warn'] = '=IF(OR({h}=0,{e}>0),0,{x})'.format(h=a('has'), e=a('err'), x=chain([
            (f'{a("pre")}=1', 1),
            (f'AND({a("ct")}={CT["费用"]},INDEX(cat_pli,MAX(1,{a("cat")}))<={len(PL_INC_ITEMS)})', 2),
            (f'AND({a("ct")}={CT["其他收入"]},OR(INDEX(cat_pli,MAX(1,{a("cat")}))<1,INDEX(cat_pli,MAX(1,{a("cat")}))>{len(PL_INC_ITEMS)}))', 3)]))
        f['sk'] = f'=IF({a("ok")}=1,{a("d")}*{SKM}+{OFFS["zd"]}+{i},0)'
        f['skp'] = f'=IF(AND({a("ok")}=1,{a("opid")}>0,{a("pc")}=0),{a("d")}*{SKM}+{OFFS["zd"]}+{i},0)'
        return f
    text = ('acct_t', 'memo', 'cat_t', 'peer_t', 'obj_t', 'note')
    table(ws, 'zd', keys, N_ZJ, row, text_keys=text, fmts={'date_r': 'yyyy-mm-dd', 'net': '#,##0.00'},
          title_text='资金底稿（隐藏）：资金录入每一笔记到哪一种余额（cls＝收支类别的类型，99＝待查）；开账以前的只算统计（ok＝0、st＝1）')


# ===================================================================================== 期初底稿: 期初库存 (实时自动库存的期初数量) and 期初余额
def build_qd(ws, r):
    def krow(i, rr, c):
        b = (i - 1) // N_KC + 1
        er = KC_R0 + (i - 1) % N_KC
        C = kc_cols(b)
        e = lambda k: r.e(KC, C[k], er)
        hdr = r.e(KC, C['biz'], KC_HR)
        a = c
        f = {'biz_t': f'=IF({tr(e("biz"))}="",{tr(hdr)},{tr(e("biz"))})', 'prod_t': f'={tr(e("prod"))}', 'qty_r': raw(e('q0'))}
        f['has'] = f'=IF(AND({a("prod_t")}<>"",{a("qty_r")}&""<>""),1,0)'
        f['biz'] = f'={idx(a("biz_t"), "sy_name")}'
        f['bt'] = f'=IF({a("biz")}>0,INDEX(sy_type,{a("biz")}),0)'
        f['p'] = f'={idx(a("prod_t"), "sp_name")}'
        f['q'] = f'=IF(ISNUMBER({a("qty_r")}),{a("qty_r")},0)'
        f['price'] = f'={price_at("cost", a("p"), "报_开账日")}'
        f['amt'] = f'=ROUND({a("q")}*{a("price")},2)'
        f['err'] = '=IF({h}=0,0,{x})'.format(h=a('has'), x=chain([
            (f'OR({a("biz")}=0,AND({a("bt")}<>{ST["过票商业"]},{a("bt")}<>{ST["自营"]}))', 1), (f'{a("p")}=0', 2),
            (f'NOT(ISNUMBER({a("qty_r")}))', 3)]))
        f['ok'] = f'=IF(AND({a("has")}=1,{a("err")}=0),1,0)'
        f['bp'] = f'=IF({a("ok")}=1,{a("biz")}*1000+{a("p")},0)'
        return f
    kk = ['biz_t', 'prod_t', 'qty_r', 'has', 'biz', 'bt', 'p', 'q', 'price', 'amt', 'err', 'ok', 'bp']
    table(ws, 'qk', kk, N_KCB * N_KC, krow, text_keys=('biz_t', 'prod_t'),
          title_text='期初底稿（隐藏）：期初库存（实时自动库存每一块的期初数量，单价＝开账那天的进货价）、期初余额（右）')

    item_dim = {QI['预付货款']: ('t', 1), QI['应付货款']: ('t', -1), QI['应收保证金']: ('du', 1), QI['应付保证金']: ('dd', 1),
                QI['其他应收']: ('o', 1), QI['其他应付']: ('o', -1), QI['借款']: ('l', 1), QI['应付商业费用']: ('f', 1),
                QI['应付高开提成']: ('w1', 1), QI['应付工资']: ('w2', 1), QI['应返红包']: ('h', 1), QI['库存商品（无数量）']: ('inv', 1)}
    dims = ['t', 'du', 'dd', 'o', 'l', 'f', 'w1', 'w2', 'h', 'inv']
    def yrow(i, rr, c):
        e = lambda k: r.e(QY, QYc[k], QY_R0 + i - 1)
        a = c
        f = {'item_t': f'={tr(e("item"))}', 'obj_t': f'={tr(e("obj"))}', 'amt_r': raw(e('amt'))}
        f['has'] = f'=IF(OR({a("item_t")}<>"",{a("obj_t")}<>"",{a("amt_r")}&""<>""),1,0)'
        f['it'] = f'={code_of(a("item_t"), QY_ITEMS)}'
        f['opid'] = f'={obj_pid(a("obj_t"))}'
        f['odept'] = f'=IF(AND({a("opid")}=0,{a("obj_t")}<>""),{idx(a("obj_t"), "dept_name")},0)'
        f['amt'] = f'=IF(ISNUMBER({a("amt_r")}),{a("amt_r")},0)'
        typechk = 'TRUE'
        for it, allowed in QY_OBJ.items():
            typechk = f'IF({a("it")}={it},{ptype_ok(a("opid"), allowed)},{typechk})'
        need = ','.join(f'{a("it")}={QI[x]}' for x in ('应收账款', '预付货款', '应付货款', '应收保证金', '应付保证金', '借款', '应付商业费用',
                                                       '库存商品（无数量）'))
        f['err'] = '=IF({h}=0,0,{x})'.format(h=a('has'), x=chain([
            (f'{a("it")}=0', 1),
            (f'AND({a("obj_t")}<>"",{a("opid")}=0,NOT(AND({a("it")}={QI["应付高开提成"]},{a("odept")}>0)))', 2),
            (f'AND({a("opid")}>0,NOT({typechk}))', 3), (f'NOT(ISNUMBER({a("amt_r")}))', 4),
            (f'AND(OR({need}),{a("opid")}=0)', 5)]))
        f['ok'] = f'=IF(AND({a("has")}=1,{a("err")}=0),1,0)'
        f['prow'] = f'=IF({a("ok")}=1,{prow(a("opid"))},0)'
        for dname in dims:
            sgn = {it: s for it, (dn, s) in item_dim.items() if dn == dname}
            body = '0'
            for it, s in sgn.items():
                body = f'IF({a("it")}={it},{"" if s > 0 else "-"}{a("amt")},{body})'
            f[dname] = f'=IF({a("ok")}=0,0,{body})'
        return f
    yk = ['item_t', 'obj_t', 'amt_r', 'has', 'it', 'opid', 'odept', 'amt', 'err', 'ok', 'prow'] + dims
    table(ws, 'qy', yk, N_QY, yrow, text_keys=('item_t', 'obj_t'), c0=len(kk) + 3)


# ===================================================================================== 工资底稿 (后勤工资费用)
GZ_NUMS = ['base', 'sen', 'bonus', 'travel', 'ins1', 'ins2', 'ins3', 'ins4', 'oded']


def build_gzd(ws, r):
    def row(i, rr, c):
        e = lambda k: r.e(GZ, GZc[k], GZ_R0 + i - 1)
        a = c
        f = {'month_r': raw(e('month')), 'name_t': f'={tr(e("name"))}', 'post': f'={tr(e("post"))}'}
        for k in GZ_NUMS:
            f[k + '_r'] = raw(e(k))
        f['has'] = f'=IF(OR({a("month_r")}&""<>"",{a("name_t")}<>"",{a("base_r")}&""<>"",{a("bonus_r")}&""<>""),1,0)'
        f['m'] = f'={month_in(a("month_r"))}'
        f['mend'] = f'=IF({a("m")}>0,EOMONTH({a("m")},0),0)'
        f['mi'] = f'=IF({a("m")}>0,{mi(a("m"))},0)'
        f['ry'] = f'={person_idx(a("name_t"))}'
        for k in GZ_NUMS:
            f[k] = f'=IF(ISNUMBER({a(k + "_r")}),{a(k + "_r")},0)'
        f['gross'] = f'={a("base")}+{a("sen")}+{a("bonus")}+{a("travel")}'
        f['ins'] = f'={a("ins1")}+{a("ins2")}+{a("ins3")}+{a("ins4")}'
        f['pay'] = f'={a("gross")}-{a("ins")}-{a("oded")}'
        f['exp'] = f'={a("pay")}'
        f['key'] = f'=IF(AND({a("mi")}>0,{a("ry")}>0),{a("ry")}*10000+{a("mi")}-24000,0)'
        nums = ','.join(notnum(a(k + '_r')) for k in GZ_NUMS)
        f['err'] = '=IF({h}=0,0,{x})'.format(h=a('has'), x=chain([
            (f'{a("m")}=0', 1), (f'{a("ry")}=0', 2), (f'OR({nums})', 3), (f'{a("mend")}<报_开账日', 4),
            (f'COUNTIFS(gz_key,{a("key")},gz_row,"<"&{i})>0', 5)]))
        f['row'] = i
        f['ok'] = f'=IF(AND({a("has")}=1,{a("err")}=0),1,0)'
        f['pid'] = f'=IF({a("ok")}=1,{3 * PIDM}+{a("ry")},0)'
        f['prow'] = f'={prow(a("pid"))}'
        return f
    keys = (['month_r', 'name_t', 'post'] + [k + '_r' for k in GZ_NUMS]
            + ['has', 'm', 'mend', 'mi', 'ry'] + GZ_NUMS + ['gross', 'ins', 'pay', 'exp', 'key', 'err', 'row', 'ok', 'pid', 'prow'])
    table(ws, 'gz', keys, N_GZ, row, text_keys=('name_t', 'post'),
          title_text='工资底稿（隐藏）：后勤工资费用每一行（实发＝基本＋工龄＋奖金＋出差－个人社保－其他扣款）')


# ===================================================================================== 红包底稿 (直营红包费用)
def build_hbd(ws, r):
    def row(i, rr, c):
        e = lambda k: r.e(HB, HBc[k], HB_R0 + i - 1)
        a = c
        f = {'month_r': raw(e('month')), 'cus_t': f'={tr(e("cus"))}', 'prod_t': f'={tr(e("prod"))}', 'qty_r': raw(e('qty')),
             'unit_r': raw(e('unit')), 'amt_r': raw(e('amt'))}
        f['has'] = f'=IF(OR({a("cus_t")}<>"",{a("amt_r")}&""<>"",{a("unit_r")}&""<>""),1,0)'
        f['m'] = f'={month_in(a("month_r"))}'
        f['mend'] = f'=IF({a("m")}>0,EOMONTH({a("m")},0),0)'
        f['mi'] = f'=IF({a("m")}>0,{mi(a("m"))},0)'
        f['cus'] = f'={idx(a("cus_t"), "kh_name")}'
        f['p'] = f'={idx(a("prod_t"), "sp_name")}'
        f['amt'] = (f'=IF(ISNUMBER({a("amt_r")}),{a("amt_r")},IF(AND(ISNUMBER({a("qty_r")}),ISNUMBER({a("unit_r")})),'
                    f'ROUND({a("qty_r")}*{a("unit_r")},2),0))')
        f['err'] = '=IF({h}=0,0,{x})'.format(h=a('has'), x=chain([
            (f'{a("m")}=0', 1), (f'{a("cus")}=0', 2),
            (f'OR({notnum(a("qty_r"))},{notnum(a("unit_r"))},{notnum(a("amt_r"))})', 3),
            (f'AND(NOT(ISNUMBER({a("amt_r")})),NOT(AND(ISNUMBER({a("qty_r")}),ISNUMBER({a("unit_r")}))))', 4),
            (f'{a("mend")}<报_开账日', 5)]))
        f['ok'] = f'=IF(AND({a("has")}=1,{a("err")}=0),1,0)'
        f['pid'] = f'=IF({a("ok")}=1,{PIDM}+{a("cus")},0)'
        f['prow'] = f'={prow(a("pid"))}'
        f['sp'] = f'=IF({a("cus")}>0,INDEX(kh_sp,{a("cus")}),0)'
        f['dept'] = f'=IF({a("sp")}>0,INDEX(ry_dept,{a("sp")}),0)'
        return f
    keys = ['month_r', 'cus_t', 'prod_t', 'qty_r', 'unit_r', 'amt_r', 'has', 'm', 'mend', 'mi', 'cus', 'p', 'amt', 'err',
            'ok', 'pid', 'prow', 'sp', 'dept']
    table(ws, 'hb', keys, N_HB, row, text_keys=('cus_t', 'prod_t'), title_text='红包底稿（隐藏）：直营红包费用每一行（每月每个连锁应返的）')


# ===================================================================================== 调整底稿
TZ_EFF = {  # type → (dimension, sign on the 对象's balance, 利润表 line key, sign there, FIFO credit sign)
    TT['客户折让']: ('t', -1, 'sales', -1, 1), TT['坏账核销']: ('t', -1, 'e14', 1, 1), TT['业务员扣款']: ('w1', -1, 'rpt', -1, 0),
    TT['业务员补发']: ('w1', 1, 'rpt', 1, 0), TT['商业费用调整']: ('f', 1, 'dist', 1, 0), TT['厂家返利']: ('t', 1, 'rebate', 1, 0)}


def build_tzd(ws, r):
    dims = ['t', 'w1', 'f']
    def row(i, rr, c):
        e = lambda k: r.e(TZ, TZc[k], TZ_R0 + i - 1)
        a = c
        f = {'date_r': raw(e('date')), 'obj_t': f'={tr(e("obj"))}', 'atype_t': f'={tr(e("atype"))}', 'amt_r': raw(e('amt')),
             'memo': f'={tr(e("memo"))}'}
        f['has'] = f'=IF(OR({a("date_r")}&""<>"",{a("obj_t")}<>"",{a("atype_t")}<>"",{a("amt_r")}&""<>""),1,0)'
        f['d'] = f'=IF(ISNUMBER({a("date_r")}),INT({a("date_r")}),0)'
        f['mi'] = f'=IF({a("d")}>0,{mi(a("d"))},0)'
        f['at'] = f'={code_of(a("atype_t"), TZ_TYPES)}'
        f['opid'] = f'={obj_pid(a("obj_t"))}'
        f['amt'] = f'=IF(ISNUMBER({a("amt_r")}),{a("amt_r")},0)'
        typechk = 'TRUE'
        for t_, allowed in TZ_OBJ.items():
            typechk = f'IF({a("at")}={t_},{ptype_ok(a("opid"), allowed)},{typechk})'
        f['err'] = '=IF({h}=0,0,{x})'.format(h=a('has'), x=chain([
            (f'{a("d")}=0', 1), (f'{a("opid")}=0', 2), (f'{a("at")}=0', 3), (f'NOT({typechk})', 4),
            (f'NOT(ISNUMBER({a("amt_r")}))', 5), (f'{a("d")}<报_开账日', 6)]))
        f['ok'] = f'=IF(AND({a("has")}=1,{a("err")}=0),1,0)'
        f['prow'] = f'=IF({a("ok")}=1,{prow(a("opid"))},0)'
        for dn in dims:
            body = '0'
            for t_, (d_, s, _pl, _ps, _cr) in TZ_EFF.items():
                if d_ == dn:
                    body = f'IF({a("at")}={t_},{"" if s > 0 else "-"}{a("amt")},{body})'
            f[dn] = f'=IF({a("ok")}=0,0,{body})'
        body = '0'
        for t_, (_d, _s, _pl, _ps, cr) in TZ_EFF.items():
            if cr:
                body = f'IF({a("at")}={t_},{a("amt")},{body})'
        f['credit'] = f'=IF({a("ok")}=0,0,{body})'
        f['sk'] = f'=IF({a("ok")}=1,{a("d")}*{SKM}+{OFFS["tz"]}+{i},0)'
        return f
    keys = ['date_r', 'obj_t', 'atype_t', 'amt_r', 'memo', 'has', 'd', 'mi', 'at', 'opid', 'amt', 'err', 'ok', 'prow'] + dims + ['credit', 'sk']
    table(ws, 'tz', keys, N_TZ, row, text_keys=('obj_t', 'atype_t', 'memo'), fmts={'date_r': 'yyyy-mm-dd'},
          title_text='调整底稿（隐藏）：往来调整每一行（t 货款、w1 高开提成、f 商业费用；credit＝冲应收的钱）')


# ===================================================================================== 费用底稿 (商业费用登记)
def build_fyd(ws, r):
    def row(i, rr, c):
        e = lambda k: r.e(FY, FYc[k], FY_R0 + i - 1)
        a = c
        f = {'month_r': raw(e('month')), 'biz_t': f'={tr(e("biz"))}', 'tot_r': raw(e('tot'))}
        for k in FY_FEES:
            f[k + '_r'] = raw(e(k))
        f['has'] = ('=IF(OR(' + ','.join([f'{a(k + "_r")}&""<>""' for k in FY_FEES]) + '),1,0)')
        f['m'] = f'={month_in(a("month_r"))}'
        f['k'] = f'=IF({a("m")}>0,{mi(a("m"))}-报_开账mi,-1)'
        f['biz'] = f'={idx(a("biz_t"), "sy_name")}'
        for k in FY_FEES:
            f[k] = f'=IF(ISNUMBER({a(k + "_r")}),{a(k + "_r")},0)'
        f['tot'] = '=' + '+'.join(a(k) for k in FY_FEES)
        f['err'] = '=IF({h}=0,0,{x})'.format(h=a('has'), x=chain([
            (f'{a("m")}=0', 1), (f'{a("biz")}=0', 2), ('OR(' + ','.join(notnum(a(k + '_r')) for k in FY_FEES) + ')', 3),
            (f'OR({a("k")}<0,{a("k")}>={NM})', 4)]))
        f['ok'] = f'=IF(AND({a("has")}=1,{a("err")}=0),1,0)'
        f['bk'] = f'=IF({a("ok")}=1,{a("biz")}*1000+{a("k")},-1)'
        return f
    keys = ['month_r', 'biz_t', 'tot_r'] + [k + '_r' for k in FY_FEES] + ['has', 'm', 'k', 'biz'] + FY_FEES + ['tot', 'err', 'ok', 'bk']
    table(ws, 'fy', keys, N_FY, row, text_keys=('biz_t',),
          title_text='费用底稿（隐藏）：商业每月的费用单（填了金额的月份按登记；只填了日期和商业、没填金额的不算登记）')
