"""Report book (第四版) mirrors: one row per entry row of 销售录入, 采购录入, 资金录入, 直营红包费用, 后勤工资费用, 往来调整 (read by
position), and per row what the reports add up: the month (k: 开账那个月＝1), the customer key (登记的＝客户登记第几行，没登记的按名字另编号),
cost (每月一次加权平均; 厂家直发＝进货价), 高开返点 (实发／自留), 3.5点、16.5点、快递分担, 应收额 and 核销状态, 商业费用 shares, problem
codes. Every formula of a mirror row looks at its own row (or $X$2:X<row>, or whole mirror columns)."""
from rbase89 import *
from ledger89a import price_at, nk_r

XS_OFF, GJ_OFF, ZJ_OFF, HB_OFF, GZ_OFF, TZ_OFF = (XS_R0 - 2, GJ_R0 - 2, ZJ_R0 - 2, HB_R0 - 2, GZ_R0 - 2, TZ_R0 - 2)
N_KX = cap(300, 30)          # customers typed in 销售录入 but not in 客户登记 (numbered after the registered ones)
KMAX = N_KH + N_KX

# problem codes (1..99 red: the row does not count; 100.. 注意: it counts)
XS_ERR = {1: '日期不对', 2: '日期在开账以前（不算）', 3: '商品不在商品登记', 4: '出库商业不在商业登记', 5: '数量、金额不对（要数字）',
          6: '没填客户', 7: '超出开账起 60 个月（报表没算）'}
XS_WARN = {101: '客户不在客户登记（照算，按录入的名字）', 102: '业务员不在人员登记（照算，没有底价和高开）',
           103: '业务员的商品没有底价（整个金额都算高开）', 104: '发票情况空着（按不开票算 3.5 点）',
           105: '结款方式不在结算方式表', 106: '核销状态不是已付清、部分清、未付清'}
GJ_ERR = {1: '日期不对', 2: '发货日期在开账以前（只算入库）', 3: '商品没填或不在商品登记（不算）', 4: '入库商业没填或不在商业登记（不算）',
          5: '数量、金额不对（要数字）', 6: '没填供应商', 7: '超出开账起 60 个月（报表没算）'}
GJ_WARN = {101: '没填入库日期（在途）', 102: '核销状态不是已付清、部分清、未付清'}
ZJ_ERR = {1: '日期不对', 2: '日期在开账以前（不算）', 3: '账户没填或不在基础资料', 4: '收入、支出不对（要数字、只填一个）',
          7: '超出开账起 60 个月（报表没算）'}
ZJ_WARN = {101: '没填收支类别（钱算了，算待查）', 102: '收支类别不在基础资料（算待查）', 103: '收支类别的类型不对（算待查）',
           104: '内部转账的对方账户不对（算待查）'}


def kof(d):
    """month index of day d (开账那个月＝1)"""
    return f'(YEAR({d})*12+MONTH({d})-报_开账mi+1)'


def codes(pairs, last='0'):
    f = last
    for cond, code in reversed(pairs):
        f = f'IF({cond},{code},{f})'
    return f


def build_xm(ws, r):
    m = Mirror(ws, r, XS, 'xm', CAP[XS], XS_OFF)
    H, C = XSH, XSc
    m.read([('pk1', H['pk1']), ('pk2', H['pk2']), ('qty', C['qty']), ('amt', C['amt']), ('djamt', C['djamt']), ('exp', C['exp'])],
           H['has'])
    c = m.c
    # the date and the small codes of the row: two packed numbers (layout89 PK), one lookup each in the entry book
    bits = lambda key, lo, hi: f'INT({c(key, "#")}/{lo})-INT({c(key, "#")}/{hi})*{hi // lo}'
    dec = lambda key, lo, hi, minus=0: (lambda x: ('=' + (f'IF({c("has", x)}=0,0,{bits(key, lo, hi)}-{minus})' if minus else
                                                         bits(key, lo, hi))).replace('#', str(x)))
    m.local('du', lambda x: f'=INT({c("pk1", x)}/{PK["du"]})')
    for k, key, lo, hi, minus in (('krow', 'pk1', 1, 4096, 0), ('prow', 'pk1', 4096, 1048576, 1), ('prw', 'pk1', 1048576, PK['du'], 0),
                                  ('rt', 'pk2', 1, 4, 0), ('fa', 'pk2', 4, 16, 0), ('brow', 'pk2', 16, 512, 1), ('bt', 'pk2', 512, 2048, 0),
                                  ('insc', 'pk2', 2048, 4096, 0), ('eok', 'pk2', 4096, 8192, 0), ('fast', 'pk2', 8192, 16384, 0),
                                  ('stc', 'pk2', 16384, 131072, 0), ('invc', 'pk2', 131072, 524288, 0),
                                  ('setc', 'pk2', 524288, 2 ** 40, 0)):
        m.local(k, dec(key, lo, hi, minus), '0')
    # 3.5点、16.5点 only on 业务员 rows (they are 0 for the others); the 客户、业务员 text only when it is not registered
    # (registered: the name in 客户登记／人员登记 at krow／prw)
    m.read_more([('p35', C['p35']), ('p165', C['p165'])], cond=lambda x: f'{c("rt", x)}=1')
    m.read_more([('cus$', C['cus'])], cond=lambda x: f'{c("krow", x)}=0')
    m.read_more([('sp$', C['sp'])], cond=lambda x: f'{c("prw", x)}=0')
    m.local('cusn', lambda x: f'=IF({c("krow", x)}>0,INDEX(kh_name,{c("krow", x)})&"",{c("cus", x)})')
    m.local('spn', lambda x: f'=IF({c("prw", x)}>0,INDEX(ry_name,{c("prw", x)})&"",{c("sp", x)})')
    m.local('k', lambda x: f'=IF({c("eok", x)}=1,{kof(c("du", x))},0)', '0')
    m.local('ok', lambda x: f'=IF(AND({c("eok", x)}=1,{c("k", x)}>=1,{c("k", x)}<={NM}),1,0)', '0')
    m.local('yi', lambda x: f'=IF({c("ok", x)}=1,{yidx(c("du", x))},0)', '0')
    # customers not in 客户登记: numbered by first appearance (KH 行数 ＋ 1, 2, …)
    m.local('cuf', lambda x: (f'=IF(AND({c("ok", x)}=1,{c("krow", x)}=0),IF(COUNTIFS({m.run("cus", x)},{esc(c("cus", x))},'
                              f'{m.run("krow", x)},0,{m.run("ok", x)},1)=1,1,0),0)'), '0')
    m.local('cuk', lambda x: f'=IF({c("cuf", x)}=1,{c("cus", x)},"")')
    m.local('cuc', lambda x: f'=IF({c("cuf", x)}=1,SUM({m.run("cuf", x)}),0)', '0')
    m.local('ck', lambda x: (f'=IF({c("ok", x)}=0,0,IF({c("krow", x)}>0,{c("krow", x)},'
                             f'IF(IFERROR(INDEX(xm_cuc,MATCH({esc(c("cus", x))},xm_cuk,0)),0)>{N_KX},0,'
                             f'{N_KH}+IFERROR(INDEX(xm_cuc,MATCH({esc(c("cus", x))},xm_cuk,0)),0))))'), '0')
    m.local('grp', lambda x: f'=IF({c("prow", x)}>0,INDEX(sp_grp,{c("prow", x)}),0)', '0')
    m.local('gift', lambda x: f'=IF({c("prow", x)}>0,INDEX(sp_gift,{c("prow", x)}),0)', '0')
    m.local('avg', lambda x: (f'=IF(AND({c("ok", x)}=1,{c("bt", x)}<>2,{c("prow", x)}>0),'
                              f'INDEX(kd_avg,({c("prow", x)}-1)*{NM}+{c("k", x)}),0)'), '#,##0.0000')
    m.local('cstd', lambda x: f'=IF(AND({c("ok", x)}=1,{c("bt", x)}=2),{price_at("cost", c("prow", x), c("du", x))},0)', '#,##0.0000')
    m.local('cost', lambda x: (f'=IF({c("ok", x)}=0,0,IF({c("bt", x)}=2,ROUND({c("qty", x)}*{c("cstd", x)},2),'
                               f'ROUND({c("qty", x)}*{c("avg", x)},2)))'), MONEYF)
    m.local('cin', lambda x: f'=IF({c("gift", x)}=0,{c("cost", x)},0)', MONEYF)
    m.local('cup', lambda x: f'=IF({c("gift", x)}>0,{c("cost", x)},0)', MONEYF)
    m.local('gk', lambda x: f'=IF(AND({c("ok", x)}=1,{c("rt", x)}=1),{c("amt", x)}-{c("djamt", x)},0)', MONEYF)
    # 快递分担: the 业务员's share of the row's 运费, by the 单据 (同一天、同一商业、同一客户) 底价 total and the 商业's thresholds
    app = f'AND({c("ok", "#")}=1,{c("rt", "#")}=1,{c("fa", "#")}=1,{c("insc", "#")}=1)'
    ap = lambda x: app.replace('#', str(x))
    m.local('bkey', lambda x: f'=IF({c("ok", x)}=1,{c("du", x)}*1000000+{c("brow", x)}*10000+{c("ck", x)},0)', '0')
    m.local('billdj', lambda x: (f'=IF(AND({ap(x)},{c("exp", x)}>0),SUMIFS(xm_djamt,xm_bkey,{c("bkey", x)},xm_ok,1),0)'), MONEYF)
    sy = lambda k_, x: f'INDEX(sy_{k_},{c("brow", x)})'
    m.local('exs', lambda x: (f'=IF(AND({ap(x)},{c("exp", x)}>0),ROUND({c("exp", x)}*IF({c("billdj", x)}>={sy("e_hi", x)},0,'
                              f'IF(AND({sy("e_mid", x)}>0,{c("billdj", x)}>={sy("e_mid", x)}),{sy("e_half", x)},1)),2),0)'), MONEYF)
    m.local('ded', lambda x: f'=IF({ap(x)},{c("p35", x)}+{c("p165", x)}+{c("exs", x)},0)', MONEYF)
    m.local('fan', lambda x: (f'=IF(AND({c("ok", x)}=1,{c("rt", x)}=1,{c("fa", x)}=1),{c("gk", x)}-报_符号*{c("ded", x)},0)'), MONEYF)
    m.local('slf', lambda x: f'=IF(AND({c("ok", x)}=1,{c("rt", x)}=1,{c("fa", x)}=2),{c("gk", x)},0)', MONEYF)
    m.local('rb', lambda x: f'={c("fan", x)}+{c("slf", x)}', MONEYF)
    # 应收额: 底价结算的业务员（高开返点不发）＝底价结算金额；其他＝金额. 核销状态 已付清 = cleared
    m.local('ar', lambda x: (f'=IF({c("ok", x)}=0,0,IF(AND({c("rt", x)}=1,{c("fa", x)}=2),{c("djamt", x)},{c("amt", x)}))'), MONEYF)
    m.local('open', lambda x: f'=IF(AND({c("ok", x)}=1,{c("stc", x)}<>1),1,0)', '0')
    m.local('arc', lambda x: f'=IF(AND({c("ok", x)}=1,{c("open", x)}=0,{c("fast", x)}=0),{c("ar", x)},0)', MONEYF)
    m.local('arf', lambda x: f'=IF(AND({c("ok", x)}=1,{c("open", x)}=0,{c("fast", x)}=1),{c("ar", x)},0)', MONEYF)
    m.local('apz', lambda x: f'=IF(AND({c("ok", x)}=1,{c("bt", x)}=2),{c("cost", x)},0)', MONEYF)
    # 商业费用 bases of the row (商业底稿 adds them up by 商业 and month and spreads the fee back by feec)
    fe = lambda x: f'AND({c("ok", x)}=1,{c("brow", x)}>0,{c("qty", x)}>0)'
    inv = lambda x: f'{c("invc", x)}=1'
    m.local('b1', lambda x: (f'=IF({fe(x)},CHOOSE({sy("b1", x)},{c("amt", x)},0,0,{c("amt", x)}-{c("cost", x)}),0)'), MONEYF)
    m.local('b2', lambda x: f'=IF(AND({fe(x)},{inv(x)}),{c("amt", x)},0)', MONEYF)
    m.local('b3', lambda x: (f'=IF(AND({fe(x)},{inv(x)}),MAX(0,{c("amt", x)}-ROUND({c("qty", x)}*IF({sy("b3", x)}=2,'
                             f'{price_at("dj", c("prow", x), c("du", x))},{price_at("cost", c("prow", x), c("du", x))}),2)),0)'),
            MONEYF)
    m.local('pf', lambda x: f'=IF({fe(x)},IF(MATCH({c("bkey", x)},xm_bkey,0)=ROW()-1,1,0),0)', '0')
    m.local('sbk', lambda x: f'=IF({c("ok", x)}=1,{c("brow", x)}*100+{c("k", x)},0)', '0')
    srow = lambda x: f'({c("brow", x)}-1)*{NM}+{c("k", x)}'
    m.local('feec', lambda x: (f'=IF({fe(x)},{sy("r1", x)}*{c("b1", x)}+{sy("r2", x)}*{c("b2", x)}+INDEX(sd_er3,{srow(x)})*{c("b3", x)}'
                               f'+{c("exp", x)}+{sy("paper", x)}*{c("pf", x)},0)'), '#,##0.0000')
    m.local('fee', lambda x: f'=IF({c("feec", x)}=0,0,ROUND({c("feec", x)}*INDEX(sd_factor,{srow(x)}),2))', MONEYF)
    m.local('skm', lambda x: f'=IF(AND({c("ok", x)}=1,{c("bt", x)}<>2,{c("prow", x)}>0),{c("prow", x)}*100+{c("k", x)},0)', '0')
    # the 首页 period (本月／本年／区间) and the keys the tables add up by
    m.local('ip', lambda x: f'=IF(AND({c("ok", x)}=1,{c("du", x)}>期lo,{c("du", x)}<=期hi),1,0)', '0')
    m.local('pkp', lambda x: f'=IF({c("ip", x)}=1,{c("prow", x)},0)', '0')
    m.local('gkp', lambda x: f'=IF({c("ip", x)}=1,IF({c("gift", x)}>0,{c("gift", x)},{c("grp", x)}),0)', '0')
    m.local('ckp', lambda x: f'=IF({c("ip", x)}=1,{c("ck", x)},0)', '0')
    m.local('spp', lambda x: f'=IF({c("ip", x)}=1,{c("prw", x)},0)', '0')
    # 事业部 of the row's 业务员 (人员登记; 没登记或没填事业部 ＝ N_RY＋1)
    m.local('dkp', lambda x: (f'=IF({c("ip", x)}=1,IF({c("prw", x)}>0,IF(INDEX(ry_dk,{c("prw", x)})>0,INDEX(ry_dk,{c("prw", x)}),'
                              f'{N_RY + 1}),{N_RY + 1}),0)'), '0')
    m.local('ark', lambda x: f'=IF({c("open", x)}=1,{c("ck", x)}*10000+{c("yi", x)},0)', '0')
    m.local('ksk', lambda x: f'=IF({c("ok", x)}=1,{c("ck", x)}*10000+{c("yi", x)},0)', '0')
    m.local('zyk', lambda x: f'=IF(AND({c("open", x)}=1,{c("bt", x)}=2),{c("brow", x)}*10000+{c("yi", x)},0)', '0')
    m.local('zgk', lambda x: f'=IF(AND({c("ok", x)}=1,{c("bt", x)}=2),{c("brow", x)}*10000+{c("yi", x)},0)', '0')
    sts = '{"已付清","部分清","未付清",""}'
    m.local('pc', lambda x: f'=IF({c("has", x)}=0,0,' + codes([
        (f'{c("du", x)}=0', 1), (f'{c("du", x)}<报_开账日', 2), (f'{c("prow", x)}<=0', 3), (f'{c("brow", x)}<=0', 4),
        (f'AND({c("krow", x)}=0,TRIM({c("cus", x)})="")', 6), (f'{c("eok", x)}=0', 5), (f'{c("ok", x)}=0', 7),
        (f'{c("krow", x)}=0', 101), (f'AND(TRIM({c("sp", x)})<>"",{c("prw", x)}=0)', 102),
        (f'AND({c("rt", x)}=1,{c("djamt", x)}=0,{c("amt", x)}<>0)', 103),
        (f'AND({ap(x)},{c("invc", x)}=0)', 104),
        (f'{c("setc", x)}={PK["settle_bad"]}', 105),
        (f'{c("stc", x)}=4', 106)]) + ')', '0')
    m.local('pcr', lambda x: f'=IF({c("pc", x)}>0,ROW(),0)', '0')
    # compact customer lists (first row of each customer key among: all counted rows / open rows / rows in the 首页 period)
    for tag, cond in (('a', f'{c("ok", "#")}=1'), ('o', f'{c("open", "#")}=1'), ('p', f'{c("ip", "#")}=1')):
        kc = 'kq' + tag
        m.local(kc, lambda x, cond=cond: f'=IF(AND({cond.replace("#", str(x))},{c("ck", x)}>0),{c("ck", x)},0)', '0')
        m.local('qf' + tag, lambda x, kc=kc: f'=IF({c(kc, x)}=0,0,IF(MATCH({c(kc, x)},xm_{kc},0)=ROW()-1,1,0))', '0')
        m.local('qn' + tag, lambda x, tag=tag: f'=IF({c("qf" + tag, x)}=0,0,SUM({m.run("qf" + tag, x)}))', '0')
    # 业务员高开 ②: the rows of the person chosen there (in the 首页 period)
    m.local('yw', lambda x: f'=IF(AND({c("ip", x)}=1,{c("prw", x)}>0,{c("prw", x)}=高开人),ROW(),0)', '0')
    return m


def build_gm(ws, r):
    m = Mirror(ws, r, GJ, 'gm', CAP[GJ], GJ_OFF)
    H, C = GJH, GJc
    m.read([('du', H['du']), ('idu', H['idu']), ('brow', H['brow']), ('prow', H['prow']), ('eok', H['ok']), ('ibpk', H['ibpk']),
            ('sup$', C['sup']), ('st$', C['st']), ('qty', C['qty']), ('amt', C['amt']), ('disc', C['disc'])], H['has'])
    c = m.c
    m.local('k', lambda x: f'=IF({c("eok", x)}=1,{kof(c("du", x))},0)', '0')
    m.local('ok', lambda x: (f'=IF(AND({c("eok", x)}=1,{c("k", x)}>=1,{c("k", x)}<={NM},{c("brow", x)}>0,{c("prow", x)}>0),'
                             f'1,0)'), '0')
    m.local('net', lambda x: f'=IF({c("ok", x)}=1,{c("amt", x)}-{c("disc", x)},0)', MONEYF)
    m.local('ik', lambda x: f'=IF({c("ibpk", x)}>0,{kof("MAX(" + c("idu", x) + "," + c("du", x) + ")")},0)', '0')
    m.local('snet', lambda x: (f'=IF(AND({c("ibpk", x)}>0,{c("ik", x)}>=1,{c("ik", x)}<={NM}),{c("amt", x)}-{c("disc", x)},0)'), MONEYF)
    m.local('sq', lambda x: f'=IF(AND({c("ibpk", x)}>0,{c("ik", x)}>=1,{c("ik", x)}<={NM}),{c("qty", x)},0)', QTYF)
    m.local('skm', lambda x: f'=IF(AND({c("ibpk", x)}>0,{c("ik", x)}>=1,{c("ik", x)}<={NM}),{c("prow", x)}*100+{c("ik", x)},0)', '0')
    m.local('pre', lambda x: f'=IF(AND({c("du", x)}>0,{c("du", x)}<报_开账日,{c("ibpk", x)}>0,{c("ik", x)}>=1,{c("ik", x)}<={NM}),1,0)', '0')
    m.local('yi', lambda x: f'=IF({c("ok", x)}=1,{yidx(c("du", x))},0)', '0')
    m.local('open', lambda x: f'=IF(AND({c("ok", x)}=1,TRIM({c("st", x)})<>"已付清"),1,0)', '0')
    m.local('apc', lambda x: f'=IF(AND({c("ok", x)}=1,{c("open", x)}=0),{c("net", x)},0)', MONEYF)
    # suppliers numbered by first appearance (name key: trimmed, （）as ())
    m.local('sk', lambda x: f'=IF({c("ok", x)}=1,SUBSTITUTE(SUBSTITUTE(TRIM({c("sup", x)}),"（","("),"）",")"),"")')
    m.local('sf', lambda x: f'=IF({c("sk", x)}="",0,IF(COUNTIF({m.run("sk", x)},{esc(c("sk", x))})=1,1,0))', '0')
    m.local('skf', lambda x: f'=IF({c("sf", x)}=1,{c("sk", x)},"")')
    m.local('sc', lambda x: f'=IF({c("sf", x)}=1,SUM({m.run("sf", x)}),0)', '0')
    m.local('sid', lambda x: f'=IF({c("sk", x)}="",0,IFERROR(INDEX(gm_sc,MATCH({esc(c("sk", x))},gm_skf,0)),0))', '0')
    m.local('apk', lambda x: f'=IF({c("open", x)}=1,{c("sid", x)}*10000+{c("yi", x)},0)', '0')
    m.local('gyk', lambda x: f'=IF({c("ok", x)}=1,{c("sid", x)}*10000+{c("yi", x)},0)', '0')
    m.local('bk', lambda x: f'=IF(AND({c("ok", x)}=1,{c("brow", x)}>0),{c("brow", x)}*100+{c("k", x)},0)', '0')
    sts = '{"已付清","部分清","未付清",""}'
    m.local('pc', lambda x: f'=IF({c("has", x)}=0,0,' + codes([
        (f'{c("du", x)}=0', 1), (f'{c("du", x)}<报_开账日', 2), (f'TRIM({c("sup", x)})=""', 6), (f'{c("eok", x)}=0', 5),
        (f'{c("prow", x)}<=0', 3), (f'{c("brow", x)}<=0', 4), (f'{c("ok", x)}=0', 7),
        (f'{c("idu", x)}=0', 101), (f'ISNA(MATCH(TRIM({c("st", x)}),{sts},0))', 102)]) + ')', '0')
    m.local('pcr', lambda x: f'=IF({c("pc", x)}>0,ROW(),0)', '0')
    return m


def build_zm(ws, r):
    m = Mirror(ws, r, ZJ, 'zm', CAP[ZJ], ZJ_OFF)
    H, C = ZJH, ZJc
    m.read([('du', H['du']), ('acc', H['acc']), ('cat', H['cat']), ('ct', H['ct']), ('peer', H['peer']), ('pe', H['pe']),
            ('eok', H['ok']), ('net', H['net']), ('memo$', C['memo']), ('catn$', C['cat']), ('obj$', C['obj'])], H['has'])
    c = m.c
    m.local('k', lambda x: f'=IF({c("eok", x)}=1,{kof(c("du", x))},0)', '0')
    m.local('ok', lambda x: f'=IF(AND({c("eok", x)}=1,{c("k", x)}>=1,{c("k", x)}<={NM}),1,0)', '0')
    m.local('v', lambda x: f'=IF({c("ok", x)}=1,{c("net", x)},0)', MONEYF)
    m.local('pev', lambda x: f'=IF({c("ok", x)}=1,{c("pe", x)},0)', '0')
    m.local('pl', lambda x: f'=IF({c("cat", x)}>0,INDEX(ca_pl,{c("cat", x)}),0)', '0')
    m.local('kd', lambda x: (f'=IF(AND({c("ok", x)}=1,OR(TRIM({c("catn", x)})="{CAT_FAST}",AND({c("ct", x)}={CT["收货款"]},'
                             f'ISNUMBER(SEARCH(报_快递词,{c("memo", x)}))))),1,0)'), '0')
    # type: 99 = 待查 (no category / not in the list / bad type / 内部转账 with a bad 对方账户)
    m.local('typ', lambda x: (f'=IF({c("ok", x)}=0,0,IF(OR({c("cat", x)}<=0,{c("ct", x)}=0,AND({c("ct", x)}={CT["内部转账"]},'
                              f'{c("pe", x)}=0)),99,{c("ct", x)}))'), '0')
    m.local('rcv', lambda x: f'=IF(AND({c("typ", x)}={CT["收货款"]},{c("kd", x)}=0),{c("v", x)},0)', MONEYF)
    m.local('kdm', lambda x: f'=IF({c("kd", x)}=1,{c("v", x)},0)', MONEYF)
    m.local('tk', lambda x: f'=IF({c("typ", x)}>0,{c("typ", x)}*100+{c("k", x)},0)', '0')
    plt = f'OR(#={CT["费用"]},#={CT["收费用"]},#={CT["其他收入"]})'
    m.local('plk', lambda x: (f'=IF(AND({plt.replace("#", c("typ", x))},{c("pl", x)}>0),{c("pl", x)}*100+{c("k", x)},0)'), '0')
    n_inc = len(PL_INC_ITEMS)
    m.local('plv', lambda x: f'=IF({c("plk", x)}=0,0,IF({c("pl", x)}<={n_inc},{c("v", x)},-{c("v", x)}))', MONEYF)
    m.local('ok_obj', lambda x: f'=IF({c("ok", x)}=1,TRIM({c("obj", x)}),"")')
    m.local('pc', lambda x: f'=IF({c("has", x)}=0,0,' + codes([
        (f'{c("du", x)}=0', 1), (f'{c("du", x)}<报_开账日', 2), (f'{c("acc", x)}<=0', 3), (f'{c("eok", x)}=0', 4),
        (f'{c("ok", x)}=0', 7), (f'{c("cat", x)}=0', 101), (f'{c("cat", x)}<0', 102), (f'{c("ct", x)}=0', 103),
        (f'AND({c("ct", x)}={CT["内部转账"]},{c("pe", x)}=0)', 104)]) + ')', '0')
    m.local('pcr', lambda x: f'=IF({c("pc", x)}>0,ROW(),0)', '0')
    m.local('nob', lambda x: f'=IF({c("ok", x)}=1,{nk_r(c("obj", x))},"")')
    m.local('ip', lambda x: f'=IF(AND({c("ok", x)}=1,{c("du", x)}>期lo,{c("du", x)}<=期hi),1,0)', '0')
    return m


def build_hm(ws, r):
    m = Mirror(ws, r, HB, 'hm', CAP[HB], HB_OFF)
    m.read([('lo', HBH['lo']), ('cus$', HBc['cus']), ('prod$', HBc['prod']), ('amt', HBc['amt'])], HBH['has'])
    c = m.c
    m.local('k', lambda x: f'=IF(AND({c("lo", x)}>0,{c("amt", x)}<>0),{kof(c("lo", x))},0)', '0')
    m.local('ok', lambda x: f'=IF(AND({c("k", x)}>=1,{c("k", x)}<={NM}),1,0)', '0')
    m.local('mend', lambda x: f'=IF({c("ok", x)}=1,EOMONTH({c("lo", x)},0),0)', DATE)
    m.local('ck', lambda x: f'=IF({c("ok", x)}=0,0,IFERROR(MATCH({esc("TRIM(" + c("cus", x) + ")")},kh_name,0),0))', '0')
    m.local('p', lambda x: f'=IF({c("ok", x)}=0,0,IFERROR(MATCH({esc("TRIM(" + c("prod", x) + ")")},sp_name,0),0))', '0')
    m.local('ip', lambda x: f'=IF(AND({c("ok", x)}=1,{c("mend", x)}>期lo,{c("mend", x)}<=期hi),1,0)', '0')
    m.local('pkp', lambda x: f'=IF({c("ip", x)}=1,{c("p", x)},0)', '0')
    m.local('gkp', lambda x: f'=IF(AND({c("ip", x)}=1,{c("p", x)}>0),INDEX(sp_grp,{c("p", x)}),0)', '0')
    m.local('ckp', lambda x: f'=IF({c("ip", x)}=1,{c("ck", x)},0)', '0')
    m.local('v', lambda x: f'=IF({c("ok", x)}=1,{c("amt", x)},0)', MONEYF)
    return m


def build_wm(ws, r):
    m = Mirror(ws, r, GZ, 'wm', CAP[GZ], GZ_OFF)
    m.read([('name$', GZc['name']), ('pay', GZc['pay'])], GZH['has'])
    c = m.c
    raw = r.src(GZ, GZc['month'])
    m.local('lo', lambda x: f'=IF({c("has", x)}=0,0,{month_in(f"INDEX({raw},ROW()+{GZ_OFF})")})', DATE)
    m.local('k', lambda x: f'=IF({c("lo", x)}>0,{kof(c("lo", x))},0)', '0')
    m.local('ok', lambda x: f'=IF(AND({c("k", x)}>=1,{c("k", x)}<={NM},TRIM({c("name", x)})<>""),1,0)', '0')
    m.local('v', lambda x: f'=IF({c("ok", x)}=1,{c("pay", x)},0)', MONEYF)
    return m


def build_tm(ws, r):
    m = Mirror(ws, r, TZ, 'tm', CAP[TZ], TZ_OFF)
    m.read([('d0', TZc['date']), ('obj$', TZc['obj']), ('typ$', TZc['atype']), ('amt', TZc['amt'])], TZH['has'])
    c = m.c
    m.local('du', lambda x: f'=IF(AND({c("d0", x)}>=36526,{c("d0", x)}<73051),INT({c("d0", x)}),0)', DATE)
    m.local('k', lambda x: f'=IF({c("du", x)}>=报_开账日,{kof(c("du", x))},0)', '0')
    m.local('tt', lambda x: f'={code_of("TRIM(" + c("typ", x) + ")", TZ_TYPES)}', '0')
    m.local('ok', lambda x: f'=IF(AND({c("k", x)}>=1,{c("k", x)}<={NM},{c("tt", x)}>0),1,0)', '0')
    m.local('v', lambda x: f'=IF({c("ok", x)}=1,{c("amt", x)},0)', MONEYF)
    m.local('tk', lambda x: f'=IF({c("ok", x)}=1,{c("tt", x)}*100+{c("k", x)},0)', '0')
    m.local('ip', lambda x: f'=IF(AND({c("ok", x)}=1,{c("du", x)}>期lo,{c("du", x)}<=期hi),1,0)', '0')
    m.local('pc', lambda x: f'=IF({c("has", x)}=0,0,' + codes([
        (f'{c("du", x)}=0', 1), (f'{c("du", x)}<报_开账日', 2), (f'{c("tt", x)}=0', 3), (f'{c("ok", x)}=0', 7)]) + ')', '0')
    m.local('pcr', lambda x: f'=IF({c("pc", x)}>0,ROW(),0)', '0')
    m.local('nob', lambda x: f'=IF({c("ok", x)}=1,{nk_r(c("obj", x))},"")')
    return m
