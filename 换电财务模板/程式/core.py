"""换电报表本：取数表有哪些栏、每一行怎么拆成借贷；套餐收入按天摊。"""
from kit_r import *
import kit_r
from openpyxl.utils import column_index_from_string as CI

ASSETS_ = ['货币资金', '平台钱包', '应收账款', '预付账款', '其他应收款', '应收内部公司', '存货', '其他流动资产（预缴税费）', '流动资产合计', '固定资产原价', '减：累计折旧', '固定资产净值', '长期待摊费用', '非流动资产合计', '资产总计']
LIABS = ['短期借款', '应付账款', '预收账款（客户预存）', '预收套餐款', '用户押金', '应付职工薪酬', '应交税费', '其他应付款', '应付内部公司', '流动负债合计', '长期借款', '负债合计', '实收资本', '未分配利润', '所有者权益合计', '负债和所有者权益总计']
kit_r.SUMS_.update({'流动资产合计': lambda x: '+'.join(x(t) for t in ASSETS_[:8]), '固定资产净值': lambda x: f'{x("固定资产原价")}-{x("减：累计折旧")}', '非流动资产合计': lambda x: f'{x("固定资产净值")}+{x("长期待摊费用")}', '资产总计': lambda x: f'{x("流动资产合计")}+{x("非流动资产合计")}',
                    '流动负债合计': lambda x: '+'.join(x(t) for t in LIABS[:9]), '负债合计': lambda x: f'{x("流动负债合计")}+{x("长期借款")}', '所有者权益合计': lambda x: f'{x("实收资本")}+{x("未分配利润")}', '负债和所有者权益总计': lambda x: f'{x("负债合计")}+{x("所有者权益合计")}'})
PEER = lambda a, b: f'IF({a}={b},0,{a}*10+{b})'
CK = lambda zc, zx: f'{zc}*100+INDEX(账户码,MAX(1,{zx}))'


def special(t, i, e, bal):
    return {'货币资金': '+'.join(bal(k) for k in CASHES if k != PLAT), '平台钱包': bal(PLAT), '应收账款': f'SUMIF(往_{i}收{e},">0")', '预付账款': f'-SUMIF(往_{i}付{e},"<0")', '其他应收款': f'MAX(0,{bal(OR_)})+MAX(0,{bal(OP_)})', '存货': bal(STK), '其他流动资产（预缴税费）': f'MAX(0,{bal(TX)})', '固定资产原价': bal(FA), '减：累计折旧': f'-{bal(AD)}', '长期待摊费用': bal(LT),
            '短期借款': f'-{bal(SB)}', '应付账款': f'SUMIF(往_{i}付{e},">0")', '预收账款（客户预存）': f'-SUMIF(往_{i}收{e},"<0")', '预收套餐款': f'-{bal(CARD)}', '用户押金': f'-{bal(DEP_)}', '应付职工薪酬': f'-{bal(WG)}', '应交税费': f'MAX(0,-{bal(TX)})', '其他应付款': f'MAX(0,-{bal(OP_)})+MAX(0,-{bal(OR_)})', '长期借款': f'-{bal(LB_)}', '实收资本': f'-{bal(CAP_)}'}[t]


def build_core(bk, caps=None):
    caps = {**CAP, '库': N_KC, **(caps or {})}; bk.caps_gd = caps[GD]
    coof = lambda s, at, r: f'IFERROR(MATCH({s}&"",公司表,0),0)'
    mine = lambda s, at, r: f'IF({s}="",0,IFERROR(MATCH({s}&"",矿山表,0),0))'
    bases(bk, [('科编表', '科编', 't'), ('科名表', '科名', 't'), ('矿山表', '矿山', 't'), ('公司表', '简称', 't'), ('公司全称', '全称', 't'), ('公司行业', '行业', 't'),
               ('账户公司', '账公司', coof), ('账户表', '账户', 't'), ('账户码', '账型', lambda s, at, r: f'IF({s}="平台",{PLAT},IF({s}="现金",{XJ},IF(OR({s}="微信",{s}="支付宝",{s}="其他"),{QT},{CASH})))'), ('账户期初', '账期初', 'n'), ('账户键', '账序', lambda s, at, r: f'${at["账户公司"]}{r}*100+${at["账户码"]}{r}'),
               ('类别表', '类别', 't'), ('类别属性', '属性', 't'), ('类别码', '归到', lambda s, at, r: f'IFERROR(INDEX({bk.src(LK, "$L$5:$L$" + str(4 + len(KM)))},MATCH({s}&"",{bk.src(LK, "$K$5:$K$" + str(4 + len(KM)))},0)),0)'),
               ('单位表', '单位', 't'), ('单位类', '单类', 't'), ('单位天数', '天数', 'n'), ('平台序', '单类', lambda s, at, r: f'N({CL(CI(at["单位天数"]) + 1)}{r - 1})+IF({at["单位类"]}{r}="平台",1,0)'),
               ('站点表', '站点', 't'), ('站点公司', '站公司', coof), ('站点矿山', '站矿', mine),
               ('员工表', '员工', 't'), ('员工公司', '员公司', coof), ('员工矿山', '员矿', mine), ('员工岗位', '岗位', 't'), ('货品表', '货品', 't'), ('货品类', '货类', 't'), ('货品单位', '货单', 't')])
    b = bk.wb['取_基础']; c1, c2 = CL(bk.next), CL(bk.next + 1); bk.next += 2; head(b, f'{c1}4', '平台是第几个单位'); head(b, f'{c2}4', '平台名')
    for k in range(1, N_PT + 1):
        b[f'{c1}{4 + k}'].value = f'=IF({k}>MAX(平台序),0,MATCH({k},平台序,0))'; b[f'{c2}{4 + k}'].value = f'=IF({c1}{4 + k}=0,"",INDEX(单位表,{c1}{4 + k}))'
    bk.name('平台名', f'取_基础!${c2}$5:${c2}${4 + N_PT}'); kr = f'取_基础!${bk.base["矿山表"]}$5:${bk.base["矿山表"]}${4 + N_KS}'; bk.name('选矿山', f'取_基础!${bk.base["矿山表"]}$5:INDEX({kr},MAX(1,IFERROR(LOOKUP(1,0/({kr}<>""),ROW({kr}))-4,1)))')
    bk.name('平台号', f'取_基础!${c1}$5:${c1}${4 + N_PT}'); bk.name('选平台', f'取_基础!${c2}$5:INDEX(取_基础!${c2}$5:${c2}${4 + N_PT},MAX(1,MAX(平台序)))')
    dzk = lambda *ks: lambda v, r: 'IF(OR(' + ','.join(f'{v[k]}=对_键' for k in ks) + f'),IF(AND(对_键>0,{v["rq"]}>=对_起,{v["rq"]}<=对_止),{v["rq"]}*10^5+{RW},0),0)'
    zdk = lambda v, r: f'IF(OR({v["ym"]}=0,{v["zx"]}=0,{v["zx"]}<>明_户,{v["rq"]}<明_起,{v["rq"]}>明_止),0,{v["rq"]}*10^5+{RW})'
    n, z, f = 'n', 'z', 'f'; ks = ('ks', '矿山', f, lambda v, r: f'IF({v["zn"]}=0,0,INDEX(站点矿山,{v["zn"]}))')
    pzk = lambda am, *cos: ('pz', '逐笔凭证', f, lambda v, r: f'IF(OR({v["ym"]}<>看年月,{v[am]}=0),0,IF(OR(' + ','.join(f'{v[c]}=凭_公司' for c in cos) + f'),{v["rq"]}*10^5+{RW},0))')
    mirror(bk, '取_平台', '台', PT, caps[PT], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('co', '公司序', z, 'co'), ('dx', '平台序', z, 'dx'), ('zn', '站点序', z, 'zd'), ('ty', '怎么算', z, 'ty'), ('ci', '次数', z, '次'), ('du', '电量', z, '度'), ('je', '金额', z, '额'), ('fe', '手续费', z, '费'), ('jj', '应结', z, '结'), ('cm', '收入码', z, 'ck'), ('r', '每天', z, 'r'), ('rx', '每天×起', z, 'rx'), ('de', '套餐止日', z, 'de'),
        ('tc', '套餐公司', f, lambda v, r: f'IF({v["de"]}=0,0,{v["co"]})'), ('rk', '应收键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{AR})'), ('fk', '手续费键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+49)'), ('ik', '收入键', f, lambda v, r: f'IF({v["cm"]}=0,0,{v["co"]}*100+{v["cm"]})'), ('ak', '往来键', f, lambda v, r: f'IF({v["ym"]}=0,0,{PKEY(1, v["co"], v["dx"])})'), ('dz', '对账', f, lambda v, r: f'IF({v["jj"]}=0,0,{dzk("ak")(v, r)})')])
    mirror(bk, '取_换电', '换', HD, caps[HD], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('co', '公司序', z, 'co'), ('zn', '站点序', z, 'zd'), ('dx', '客户序', z, 'dx'), ('cp', '车牌', 't', '车牌'), ('jf', '计费', z, 'jf'), ('ci', '次数', z, 'ct'), ('du', '电量', z, '度数'), ('lc', '里程台数', z, '里程'), ('tn', '吨数', z, '吨数'), ('pr', '单价', z, '用价'), ('je', '金额', z, '金额'), ('zx', '账户序', z, 'zx'), ('zc', '账户公司', z, 'zc'), ('cm', '收入码', z, 'ck'),
        ('zk', '账户键', f, lambda v, r: f'IF({v["zc"]}=0,0,{CK(v["zc"], v["zx"])})'), ('rk', '应收键', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["zc"]}>0),0,{v["co"]}*100+{AR})'), ('ik', '收入键', f, lambda v, r: f'IF({v["cm"]}=0,0,{v["co"]}*100+{v["cm"]})'), ('ak', '往来键', f, lambda v, r: f'IF({v["rk"]}=0,0,{PKEY(1, v["co"], v["dx"])})'),
        ('pk', '内部键', f, lambda v, r: f'IF({v["zc"]}=0,0,{PEER(v["zc"], v["co"])})'), ('pj', '内部额', f, lambda v, r: f'IF({v["pk"]}=0,0,-{v["je"]})'), ('zd', '账户明细', f, zdk), ('dz', '对账', f, dzk('ak')), ks, ('ck', '月、矿、车', f, lambda v, r: f'IF(OR({v["ks"]}=0,{v["cp"]}=""),"",{v["ym"]}&"|"&{v["ks"]}&"|"&{v["cp"]})'), ('cf', '这台车本月第一次', f, lambda v, r: f'IF({v["ck"]}="",0,IF(MATCH({v["ck"]},换_ck,0)={RW},1,0))')])
    mirror(bk, '取_费用', '费', FY, caps[FY], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('zy', '摘要', 't', '摘要'), ('co', '公司序', z, 'co'), ('zn', '站点序', z, 'zd'), ('lb', '类别序', z, 'lb'), ('g0', '归码(录)', z, 'gm'), ('du', '电表度数', z, '度数'), ('je', '金额', z, '金额'), ('dx', '单位序', z, 'dx'), ('zx', '账户序', z, 'zx'), ('zc', '账户公司', z, 'zc'),
        ('cm', '费用码', f, lambda v, r: f'IF({v["ym"]}=0,0,IF(OR({v["g0"]}<34,{v["g0"]}=42,{v["g0"]}=43,{v["g0"]}={XFER}),37,{v["g0"]}))'), ('fj', '付出去', f, lambda v, r: f'-{v["je"]}'), ('gk', '费用键', f, lambda v, r: f'IF({v["cm"]}=0,0,{v["co"]}*100+{v["cm"]})'), ('zk', '账户键', f, lambda v, r: f'IF({v["zc"]}=0,0,{CK(v["zc"], v["zx"])})'), ('hk', '应付键', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["zc"]}>0),0,{v["co"]}*100+{AP})'), ('ak', '往来键', f, lambda v, r: f'IF({v["hk"]}=0,0,{PKEY(2, v["co"], v["dx"])})'),
        ('pk', '内部键', f, lambda v, r: f'IF({v["zc"]}=0,0,{PEER(v["zc"], v["co"])})'), ('zd', '账户明细', f, zdk), ('dz', '对账', f, dzk('ak')), ks, pzk('je', 'co', 'zc')])
    mirror(bk, '取_资金', '资', ZJ, caps[ZJ], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('zy', '摘要', 't', '摘要'), ('sr', '收入', z, '收入'), ('zc', '支出', z, '支出'), ('dw', '单位', 't', '单位'), ('co', '公司序', z, 'co'), ('zx', '账户序', z, 'zx'), ('zo', '账户公司', z, 'zc'), ('gm', '归码', z, 'gm'), ('sx', '属性', z, 'sx'), ('lb', '类别序', z, 'lb'), ('dx', '单位序', z, 'dx'), ('dh', '对方账户', z, 'dz'), ('dc', '对方公司', z, 'dc'),
        ('je', '收减支', f, lambda v, r: f'ROUND({v["sr"]}-{v["zc"]},2)'), ('zk', '账户键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["zo"]}*100+INDEX(账户码,{v["zx"]}))'), ('c2', '归哪家', f, lambda v, r: f'IF({v["dc"]}>0,{v["dc"]},{v["co"]})'),
        ('gk', '科目键', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["gm"]}={XFER},IF({v["dc"]}=0,{v["c2"]}*100+{OP_},{v["dc"]}*100+INDEX(账户码,MAX(1,{v["dh"]}))),{v["c2"]}*100+IF({v["gm"]}=0,{OP_},{v["gm"]})))'),
        ('pk', '内部键', f, lambda v, r: f'IF({v["ym"]}=0,0,{PEER(v["zo"], v["c2"])})'), ('pj', '内部额', f, lambda v, r: f'IF({v["pk"]}=0,0,-{v["je"]})'), ('ak', '应付键', f, lambda v, r: f'IF({v["gm"]}<>{AP},0,{PKEY(2, v["co"], v["dx"])})'), ('sk', '应收键', f, lambda v, r: f'IF({v["gm"]}<>{AR},0,{PKEY(1, v["co"], v["dx"])})'),
        ('zd', '账户明细', f, zdk), ('ze', '转入明细', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["dh"]}=0,{v["dh"]}<>明_户,{v["rq"]}<明_起,{v["rq"]}>明_止),0,{v["rq"]}*10^5+{RW})'), ('dz', '对账', f, dzk('ak', 'sk')), pzk('je', 'zo', 'c2')])
    mirror(bk, '取_进货', '进', JH, caps[JH], ACC('nn', 'db', [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('co', '公司序', z, 'co'), ('tp', '类型', z, 'tp'), ('dx', '单位序', z, 'dx'), ('dn', '单号', 't', '单号'), ('hx', '货品序', z, 'hx'), ('to', '调入公司', z, 'to'), ('zn', '站点序', z, 'zd'), ('sl', '数量', z, '数量'), ('je', '金额', z, '金额'), ('gk', '应付科目', f, lambda v, r: f'IF(AND({v["ym"]}>0,{v["tp"]}=1),{v["co"]}*100+{AP},0)'), ('ak', '应付键', f, lambda v, r: f'IF({v["gk"]}=0,0,{PKEY(2, v["co"], v["dx"])})'),
         ('cb', '成本科目', f, lambda v, r: f'IF(OR({v["tp"]}=2,{v["tp"]}=3),{C_USE},0)'), ('k0', '进出键', f, lambda v, r: f'IF({v["ym"]}=0,"",{KEY(v["rq"], v["co"], f"IF({v["tp"]}=1,1,2)")})'), ('db', '调拨', f, lambda v, r: f'IF({v["tp"]}=4,1,0)'), ('nn', '累计', f, None), ('k1', '调入键', f, lambda v, r: f'IF({v["db"]}=0,"",{KEY(v["rq"], v["co"], 2, "1")})'),
         ('uc', '用掉的成本', f, lambda v, r: f'IF(OR({v["cb"]}=0,{v["zn"]}=0),0,IFERROR(INDEX(库_uv,MATCH({v["k0"]},库_k,0)),0))'), ('dz', '对账', f, dzk('ak')), ks, ('pz', '逐笔凭证', f, lambda v, r: f'IF(OR({v["tp"]}<>1,{v["je"]}=0),0,IF(AND({v["ym"]}=看年月,{v["co"]}=凭_公司),{v["rq"]}*10^5+{RW},0))')]))
    mirror(bk, '取_工资', '薪', GZ, caps[GZ], ACC('qn', 'qf', [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('co', '公司序', z, 'co'), ('wx', '员工序', z, 'wx'), ('yt', '用途码', z, 'yt'), ('dg', '底薪', z, '底'), ('jj', '计件加班', z, '计件'), ('bt', '补贴', z, '补贴'), ('kk', '扣款', z, '扣款'), ('yf', '应发', z, '应发'), ('gs', '个人社保', z, '个'), ('ge', '个税', z, '个税'), ('sf', '实发', z, '实发'), ('qs', '公司社保', z, '公'), ('zc', '总成本', z, '总额'),
        ('gk', '费用键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+IF({v["yt"]}=0,40,{v["yt"]}))'), ('wk', '应付薪酬键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{WG})'), ('tk', '个税键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{TX})'), ('ks', '矿山', f, lambda v, r: f'IF({v["wx"]}=0,0,INDEX(员工矿山,{v["wx"]}))'), ('yw', '应付薪酬', f, lambda v, r: f'ROUND({v["zc"]}-{v["ge"]},2)'),
        ('qf', '本月这家', f, lambda v, r: f'IF(AND({v["ym"]}=看年月,OR(薪_公司={NC + 1},{v["co"]}=薪_公司)),1,0)'), ('qn', '累计', f, None)]))
    assets(bk, caps[GD], [('sl', '数量', 'n', '数量'), ('zn', '站点序', 'n', 'zd'), ks, pzk('hj', 'co'), ('j1', '本月折旧', 'f', lambda v, r: 'CHOOSE(看月,' + ','.join(f'{v[f"d{m}"]}-{v[f"d{m - 1}"]}' for m in range(1, 13)) + ')'), ('j2', '本年折旧', 'f', lambda v, r: 'CHOOSE(看月,' + ','.join(f'{v[f"d{m}"]}-{v["d0"]}' for m in range(1, 13)) + ')')])
    mirror(bk, '取_分录', '分', FL, caps[FL], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('zy', '摘要', 't', '摘要'), ('je', '金额', z, '金额'), ('jm', '借码', z, 'jm'), ('dm', '贷码', z, 'dm'), ('dx', '单位序', z, 'dx'), ('co', '公司序', z, 'co'), ('jk', '借键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{v["jm"]})'), ('dk', '贷键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{v["dm"]})')] +
        [(k, t, f, lambda v, r, a=a, c=c, s=s: f'IF({v[a]}<>{c},0,{PKEY(s, v["co"], v["dx"])})') for k, t, a, c, s in (('aj', '借应付', 'jm', AP, 2), ('ad', '贷应付', 'dm', AP, 2), ('sj', '借应收', 'jm', AR, 1), ('sd', '贷应收', 'dm', AR, 1))] + [('dz', '对账', f, dzk('aj', 'ad', 'sj', 'sd')), pzk('je', 'co')])
    allk = {k for _, k in KM} - {XFER}; cash = set(CASHES); cost = {k for k in allk if k >= 34 and k not in (42, 43)}
    bk.gl += [('台', 'rk', 'jj', 1, {AR}), ('台', 'fk', 'fe', 1, {49}), ('台', 'ik', 'je', -1, {31, CARD, DEP_}), ('换', 'zk', 'je', 1, cash), ('换', 'rk', 'je', 1, {AR}), ('换', 'ik', 'je', -1, {31, 32}), ('费', 'gk', 'je', 1, cost), ('费', 'zk', 'je', -1, cash), ('费', 'hk', 'je', -1, {AP}),
              ('资', 'zk', 'je', 1, cash), ('资', 'gk', 'je', -1, allk | cash), ('进', 'gk', 'je', -1, {AP}), ('薪', 'gk', 'zc', 1, {36, 39, 40}), ('薪', 'wk', 'yw', -1, {WG}), ('薪', 'tk', 'ge', -1, {TX}), ('分', 'jk', 'je', 1, allk), ('分', 'dk', 'je', -1, allk), ('固', 'fk', 'hj', -1, {AP})]
    bk.peer += [('换', 'pk', 'pj', 1), ('费', 'pk', 'je', 1), ('资', 'pk', 'pj', 1)]
    bk.pty[1] += [('台', 'ak', 'jj', 1, '增'), ('换', 'ak', 'je', 1, '增'), ('资', 'sk', 'je', -1, '收'), ('分', 'sj', 'je', 1, '增'), ('分', 'sd', 'je', -1, '收')]
    bk.pty[2] += [('费', 'ak', 'je', 1, '增'), ('进', 'ak', 'je', 1, '增'), ('资', 'ak', 'je', 1, '收'), ('分', 'ad', 'je', 1, '增'), ('分', 'aj', 'je', -1, '收')]
    bk.biz += [('换', 'je', '换电当场收的钱'), ('费', 'fj', '费用登记付的钱')]
    stock(bk, caps['库']); dates(bk, ['台', '换', '费', '资', '进', '薪', '分']); package(bk)
    ledger_gl(bk); parties(bk); bs_table(bk, ASSETS_, LIABS, special)


def package(bk):
    """_套餐：到去年底、这一年每个月底，一共该算多少套餐收入。每一笔＝金额÷天数，从买的那天算起；期初的按参数摊几个月"""
    ws = bk.hidden('_套餐', '到这一天为止，套餐一共该算多少收入（累计）'); head(ws, 'A4', '公司'); ws['A3'].value = '算到哪一天'
    for m in range(13):
        c = CL(2 + m); ws[f'{c}3'].value = f'=DATE(年度,{m + 1},0)'; ws[f'{c}3'].number_format = 'yyyy/mm/dd'; head(ws, f'{c}4', '去年底' if m == 0 else f'{m}月底'); ws.column_dimensions[c].width = 13; E = f'{c}$3'; q = chr(34)
        for i in FR:
            on = f'台_tc,{i},台_rq,{q}<={q}&{E},台_de,{q}>{q}&{E}'
            ws[f'A{4 + i}'].value = i; ws[f'{c}{4 + i}'].value = (f'=ROUND(SUMIFS(台_je,台_tc,{i},台_de,{q}<={q}&{E})+({E}+1)*SUMIFS(台_r,{on})-SUMIFS(台_rx,{on})'
                f'+取_期初!{CL(1 + i)}{QR["预收套餐款"]}*MAX(0,MIN(MAX(1,参_摊月),{IDX(E)}-{IDX("启用日")}+1))/MAX(1,参_摊月),2)')
    def more(i, k, w):
        if w == 'o' or k not in (CARD, 32):
            return ''
        d = f'_套餐!$B${4 + i}' if w == 'p' else f'(_套餐!${CL(2 + w)}${4 + i}-_套餐!${CL(1 + w)}${4 + i})'
        return ('+' if k == CARD else '-') + d
    bk.extra_gl = [more]
