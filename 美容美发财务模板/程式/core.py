"""美容美发报表本：取数表有哪些栏、每一行怎么拆成借贷。"""
from kit_r import *
import kit_r

ASSETS_ = ['货币资金', '平台待结算款', '应收账款（会员欠款）', '预付账款', '其他应收款', '应收内部公司', '存货', '其他流动资产（预缴税费）', '流动资产合计', '固定资产原价', '减：累计折旧', '固定资产净值', '长期待摊费用', '非流动资产合计', '资产总计']
LIABS = ['短期借款', '应付账款', '预收账款（会员卡余额）', '应付职工薪酬', '应交税费', '其他应付款', '应付内部公司', '流动负债合计', '长期借款', '负债合计', '实收资本', '未分配利润', '所有者权益合计', '负债和所有者权益总计']
kit_r.SUMS_.update({'流动资产合计': lambda x: '+'.join(x(t) for t in ASSETS_[:8]), '固定资产净值': lambda x: f'{x("固定资产原价")}-{x("减：累计折旧")}', '非流动资产合计': lambda x: f'{x("固定资产净值")}+{x("长期待摊费用")}', '资产总计': lambda x: f'{x("流动资产合计")}+{x("非流动资产合计")}',
                    '流动负债合计': lambda x: '+'.join(x(t) for t in LIABS[:7]), '负债合计': lambda x: f'{x("流动负债合计")}+{x("长期借款")}', '所有者权益合计': lambda x: f'{x("实收资本")}+{x("未分配利润")}', '负债和所有者权益总计': lambda x: f'{x("负债合计")}+{x("所有者权益合计")}'})
ZKEY = lambda zc, zx, co: f'IF({zx}=0,{co}*100+{OR_},{zc}*100+INDEX(账户码,MAX(1,{zx})))'      # 钱进了哪个账户；没选账户先挂其他应收款
PEER = lambda a, b: f'IF({a}={b},0,{a}*10+{b})'


def special(t, i, e, bal):
    return {'货币资金': bal(CASH), '平台待结算款': bal(PLAT), '应收账款（会员欠款）': bal(AR), '预付账款': f'-SUMIF(往_{i}付{e},"<0")', '其他应收款': f'MAX(0,{bal(OR_)})+MAX(0,{bal(OP_)})', '存货': bal(STK), '其他流动资产（预缴税费）': f'MAX(0,{bal(TX)})', '固定资产原价': bal(FA), '减：累计折旧': f'-{bal(AD)}', '长期待摊费用': bal(LT),
            '短期借款': f'-{bal(SB)}', '应付账款': f'SUMIF(往_{i}付{e},">0")', '预收账款（会员卡余额）': f'-{bal(CARD)}', '应付职工薪酬': f'-{bal(WG)}', '应交税费': f'MAX(0,-{bal(TX)})', '其他应付款': f'MAX(0,-{bal(OP_)})+MAX(0,-{bal(OR_)})', '长期借款': f'-{bal(LB_)}', '实收资本': f'-{bal(CAP_)}'}[t]


def build_core(bk, caps=None):
    caps = {**CAP, '库': N_KC, **(caps or {})}; bk.caps_hy = caps[HY]; bk.caps_gd = caps[GD]
    bases(bk, [('公司表', '简称', 't'), ('公司全称', '全称', 't'),
               ('账户公司', '账公司', lambda s, at, r: f'IFERROR(MATCH({s}&"",公司表,0),0)'), ('账户表', '账户', 't'), ('账户码', '账型', lambda s, at, r: f'IF({s}="平台",{PLAT},{CASH})'), ('账户期初', '账期初', 'n'), ('账户键', '账序', lambda s, at, r: f'${at["账户公司"]}{r}*100+${at["账户码"]}{r}'),
               ('类别表', '类别', 't'), ('类别属性', '属性', 't'), ('类别码', '归到', lambda s, at, r: f'IFERROR(INDEX({bk.src(LK, "$L$5:$L$" + str(4 + len(KM)))},MATCH({s}&"",{bk.src(LK, "$K$5:$K$" + str(4 + len(KM)))},0)),0)'), ('单位表', '单位', 't'),
               ('员工表', '员工', 't'), ('员工公司', '员公司', lambda s, at, r: f'IFERROR(MATCH({s}&"",公司表,0),0)'), ('员工岗位', '岗位', 't'), ('货品表', '货品', 't'), ('货品类', '货类', 't'), ('货品大类', '大类', 't'), ('货品单位', '货单', 't')])
    mirror(bk, '取_会员', '员', HY, caps[HY], [('mc', '会员', 't', '会员'), ('co', '公司序', 'n', 'co'), ('sj', '手机', 't', '手机')])
    dzk = lambda src: lambda v, r: f'IF(OR({v["ym"]}=0,{v["mx"]}<>会_序,会_序=0),0,{src(v)})'
    k = [('ym', '年月', 'n', 'ym'), ('rq', '日期', 'z', 'rq'), ('co', '业绩公司', 'z', 'co'), ('cc', '开卡公司', 'z', 'cc'), ('mx', '会员序', 'z', 'mx'), ('px', '项目序', 'z', 'px'), ('tp', '类型', 'z', 'tp'), ('dh', '单号', 't', '单号'), ('xj', '实收(录)', 'z', '实收'), ('qk', '还欠', 'z', '欠款'), ('f', '到账', 'z', 'f'), ('a', '本金', 'z', 'a'), ('zx', '账户序', 'z', 'zx'), ('zc', '账户公司', 'z', 'zc'), ('w1', '人1', 'z', 'w1'), ('w2', '人2', 'z', 'w2'), ('t1', '提1', 'z', '提1'), ('t2', '提2', 'z', '提2'),
         ('sr', '实收', 'f', lambda v, r: f'IF({v["tp"]}<=2,{v["xj"]},0)'), ('zk', '账户键', 'f', lambda v, r: f'IF(OR({v["ym"]}=0,{v["tp"]}>2),0,{ZKEY(v["zc"], v["zx"], v["co"])})'), ('ck', '预收键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{v["cc"]}*100+{CARD})'), ('rk', '应收键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{v["cc"]}*100+{AR})'),
         ('pk', '内部键', 'f', lambda v, r: f'IF(OR({v["ym"]}=0,{v["zc"]}=0,{v["tp"]}>2),0,{PEER(v["zc"], v["cc"])})'), ('pj', '内部额', 'f', lambda v, r: f'IF({v["pk"]}=0,0,-{v["sr"]})'), ('sm', '储值会员', 'f', lambda v, r: f'IF(OR({v["tp"]}=1,{v["tp"]}=3),{v["mx"]},0)'), ('cm', '次卡会员', 'f', lambda v, r: f'IF(OR({v["tp"]}=2,{v["tp"]}=4),{v["mx"]},0)'),
         ('yj', '业绩', 'f', lambda v, r: f'IF(OR({v["ym"]}=0,{v["tp"]}>2),0,IF(AND({v["w1"]}>0,{v["w2"]}>0),{v["a"]}/2,{v["a"]}))'), ('zd', '账户明细', 'f', lambda v, r: f'IF(OR({v["zx"]}=0,{v["zx"]}<>明_户,{v["sr"]}=0,{v["rq"]}<明_起,{v["rq"]}>明_止),0,{v["rq"]}*10^5+{RW})'), ('dz', '会员对账', 'f', dzk(lambda v: f'IF({v["rq"]}>会_止,0,{v["rq"]}*10^5+{RW})'))]
    mirror(bk, '取_开卡', '卡', KK, caps[KK], k)
    # 没选账户但有实收：挂在业绩公司；两边不同公司时由内部往来补平
    k = [('ym', '年月', 'n', 'ym'), ('rq', '日期', 'z', '日期'), ('co', '公司序', 'z', 'co'), ('cc', '开卡公司', 'z', 'cc'), ('mx', '会员序', 'z', 'mx'), ('px', '项目序', 'z', 'px'), ('ml', '项目类型', 'z', 'ml'), ('fm', '付款方式', 'z', 'fm'), ('dh', '单号', 't', '单号'), ('sl', '数量', 'z', '数量'), ('je', '应收', 'z', '应收'), ('sr', '确认收入', 'z', '收入'), ('q', '扣卡', 'z', 'q'), ('v', '卡值', 'z', 'v'), ('xj', '现收', 'z', 'xj'), ('gz', '挂账', 'z', 'gz'), ('zx', '账户序', 'z', 'zx'), ('zc', '账户公司', 'z', 'zc')]
    k += [(f'w{i}', f'人{i}', 'z', f'w{i}') for i in (1, 2, 3)] + [(f't{i}', f'提{i}', 'z', f'提{i}') for i in (1, 2, 3)] + [('ft', '客次', 'z', 'ft'),
         ('zk', '账户键', 'f', lambda v, r: f'IF({v["xj"]}=0,0,{ZKEY(v["zc"], v["zx"], v["co"])})'), ('ck', '预收键', 'f', lambda v, r: f'IF({v["v"]}=0,0,{v["cc"]}*100+{CARD})'), ('rk', '应收键', 'f', lambda v, r: f'IF({v["gz"]}=0,0,{v["cc"]}*100+{AR})'),
         ('ik', '收入键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+IF({v["fm"]}>=6,33,IF({v["ml"]}=1,31,32)))'), ('p1', '内部键 1', 'f', lambda v, r: f'IF(OR({v["xj"]}=0,{v["zc"]}=0),0,{PEER(v["zc"], v["co"])})'), ('j1', '内部额 1', 'f', lambda v, r: f'IF({v["p1"]}=0,0,-{v["xj"]})'), ('p2', '内部键 2', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{PEER(v["cc"], v["co"])})'), ('j2', '内部额 2', 'f', lambda v, r: f'IF({v["p2"]}=0,0,-{v["v"]}-{v["gz"]})'),
         ('st', '要出库', 'f', lambda v, r: f'IF(OR({v["ym"]}=0,{v["ml"]}<2,{v["fm"]}>=6,{v["sl"]}=0),0,1)'), ('nn', '累计', 'f', None), ('k0', '出库键', 'f', lambda v, r: f'IF({v["st"]}=0,"",{KEY(v["rq"], v["co"], 3)})'),
         ('sm', '储值会员', 'f', lambda v, r: f'IF(OR({v["fm"]}=2,{v["fm"]}=6),{v["mx"]},0)'), ('cm', '次卡会员', 'f', lambda v, r: f'IF(OR({v["fm"]}=3,{v["fm"]}=7),{v["mx"]},0)'), ('zd', '账户明细', 'f', lambda v, r: f'IF(OR({v["zx"]}=0,{v["zx"]}<>明_户,{v["xj"]}=0,{v["rq"]}<明_起,{v["rq"]}>明_止),0,{v["rq"]}*10^5+{RW})'), ('dz', '会员对账', 'f', dzk(lambda v: f'IF({v["rq"]}>会_止,0,{v["rq"]}*10^5+{RW})'))]
    mirror(bk, '取_消费', '消', XF, caps[XF], ACC('nn', 'st', k))
    mirror(bk, '取_资金', '资', ZJ, caps[ZJ], [('ym', '年月', 'n', 'ym'), ('rq', '日期', 'z', '日期'), ('zy', '摘要', 't', '摘要'), ('sr', '收入', 'z', '收入'), ('zc', '支出', 'z', '支出'), ('dw', '单位', 't', '单位'), ('co', '公司序', 'z', 'co'), ('zx', '账户序', 'z', 'zx'), ('zo', '账户公司', 'z', 'zc'), ('gm', '归码', 'z', 'gm'), ('sx', '属性', 'z', 'sx'), ('lb', '类别序', 'z', 'lb'), ('dx', '单位序', 'z', 'dx'), ('mx', '会员序', 'z', 'mx'), ('dh', '对方账户', 'z', 'dz'), ('dc', '对方公司', 'z', 'dc'),
        ('je', '收减支', 'f', lambda v, r: f'ROUND({v["sr"]}-{v["zc"]},2)'), ('zk', '账户键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{v["zo"]}*100+INDEX(账户码,{v["zx"]}))'), ('c2', '归哪家', 'f', lambda v, r: f'IF({v["dc"]}>0,{v["dc"]},{v["co"]})'),
        ('gk', '科目键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,IF({v["gm"]}={XFER},IF({v["dc"]}=0,{v["c2"]}*100+{OP_},{v["dc"]}*100+INDEX(账户码,MAX(1,{v["dh"]}))),{v["c2"]}*100+IF({v["gm"]}=0,{OP_},{v["gm"]})))'),
        ('pk', '内部键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{PEER(v["zo"], v["c2"])})'), ('pj', '内部额', 'f', lambda v, r: f'IF({v["pk"]}=0,0,-{v["je"]})'), ('ak', '应付键', 'f', lambda v, r: f'IF({v["gm"]}<>{AP},0,{PKEY(2, v["co"], v["dx"])})'),
        ('zd', '账户明细', 'f', lambda v, r: f'IF(OR({v["ym"]}=0,{v["zx"]}<>明_户,{v["rq"]}<明_起,{v["rq"]}>明_止),0,{v["rq"]}*10^5+{RW})'), ('ze', '转入明细', 'f', lambda v, r: f'IF(OR({v["ym"]}=0,{v["dh"]}=0,{v["dh"]}<>明_户,{v["rq"]}<明_起,{v["rq"]}>明_止),0,{v["rq"]}*10^5+{RW})'), ('dz', '会员对账', 'f', dzk(lambda v: f'IF({v["rq"]}>会_止,0,{v["rq"]}*10^5+{RW})'))])
    k = [('ym', '年月', 'n', 'ym'), ('rq', '日期', 'z', '日期'), ('co', '公司序', 'z', 'co'), ('tp', '类型', 'z', 'tp'), ('dx', '单位序', 'z', 'dx'), ('hx', '货品序', 'z', 'hx'), ('to', '调入公司', 'z', 'to'), ('sl', '数量', 'z', '数量'), ('je', '金额', 'z', '金额'), ('gk', '应付科目', 'f', lambda v, r: f'IF(AND({v["ym"]}>0,{v["tp"]}=1),{v["co"]}*100+{AP},0)'), ('ak', '应付键', 'f', lambda v, r: f'IF({v["gk"]}=0,0,{PKEY(2, v["co"], v["dx"])})'),
         ('cb', '成本科目', 'f', lambda v, r: f'IF(OR({v["tp"]}=2,{v["tp"]}=3),{C_USE},0)'), ('k0', '进出键', 'f', lambda v, r: f'IF({v["ym"]}=0,"",{KEY(v["rq"], v["co"], f"IF({v["tp"]}=1,1,2)")})'), ('db', '调拨', 'f', lambda v, r: f'IF({v["tp"]}=4,1,0)'), ('nn', '累计', 'f', None), ('k1', '调入键', 'f', lambda v, r: f'IF({v["db"]}=0,"",{KEY(v["rq"], v["co"], 2, "1")})')]
    mirror(bk, '取_进货', '进', JH, caps[JH], ACC('nn', 'db', k))
    mirror(bk, '取_工资', '薪', GZ, caps[GZ], ACC('qn', 'qf', [('ym', '年月', 'n', 'ym'), ('rq', '日期', 'z', '日期'), ('co', '公司序', 'z', 'co'), ('wx', '员工序', 'z', 'wx'), ('yt', '用途码', 'z', 'yt'), ('dg', '底薪', 'z', '底'), ('t1', '项目提成', 'z', '项提'), ('t2', '产品提成', 'z', '产提'), ('t3', '开卡提成', 'z', '卡提'), ('jl', '业绩奖励', 'z', '奖'), ('bt', '补贴', 'z', '补贴'), ('kk', '扣款', 'z', '扣款'), ('bb', '保底补足', 'z', '保补'), ('yf', '应发', 'z', '应发'), ('gs', '个人社保', 'z', '个'), ('ge', '个税', 'z', '个税'), ('sf', '实发', 'z', '实发'), ('qs', '公司社保', 'z', '公'), ('zc', '总成本', 'z', '总额'),
        ('gk', '费用键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+IF({v["yt"]}=0,40,{v["yt"]}))'), ('wk', '应付薪酬键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{WG})'), ('tk', '个税键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{TX})'), ('yw', '应付薪酬', 'f', lambda v, r: f'ROUND({v["zc"]}-{v["ge"]},2)'),
        ('qf', '本月这家', 'f', lambda v, r: f'IF(AND({v["ym"]}=看年月,OR(薪_公司={NC + 1},{v["co"]}=薪_公司)),1,0)'), ('qn', '累计', 'f', None)]))
    assets(bk, caps[GD])
    mirror(bk, '取_分录', '分', FL, caps[FL], [('ym', '年月', 'n', 'ym'), ('rq', '日期', 'z', '日期'), ('zy', '摘要', 't', '摘要'), ('je', '金额', 'z', '金额'), ('jm', '借码', 'z', 'jm'), ('dm', '贷码', 'z', 'dm'), ('dx', '单位序', 'z', 'dx'), ('mx', '会员序', 'z', 'mx'), ('co', '公司序', 'z', 'co'), ('jk', '借键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{v["jm"]})'), ('dk', '贷键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{v["dm"]})'),
        ('aj', '借应付', 'f', lambda v, r: f'IF({v["jm"]}<>{AP},0,{PKEY(2, v["co"], v["dx"])})'), ('ad', '贷应付', 'f', lambda v, r: f'IF({v["dm"]}<>{AP},0,{PKEY(2, v["co"], v["dx"])})'), ('rj', '欠款增减', 'f', lambda v, r: f'IF({v["jm"]}={AR},{v["je"]},0)-IF({v["dm"]}={AR},{v["je"]},0)'), ('dz', '会员对账', 'f', dzk(lambda v: f'IF({v["rq"]}>会_止,0,{v["rq"]}*10^5+{RW})'))])
    allk = {k for _, k in KM} - {XFER}
    bk.gl += [('卡', 'zk', 'sr', 1, {CASH, PLAT, OR_}), ('卡', 'ck', 'a', -1, {CARD}), ('卡', 'rk', 'qk', 1, {AR}), ('消', 'zk', 'xj', 1, {CASH, PLAT, OR_}), ('消', 'ck', 'v', 1, {CARD}), ('消', 'rk', 'gz', 1, {AR}), ('消', 'ik', 'sr', -1, {31, 32, 33}),
              ('资', 'zk', 'je', 1, {CASH, PLAT}), ('资', 'gk', 'je', -1, allk | {CASH, PLAT}), ('进', 'gk', 'je', -1, {AP}), ('薪', 'gk', 'zc', 1, set(YT.values())), ('薪', 'wk', 'yw', -1, {WG}), ('薪', 'tk', 'ge', -1, {TX}), ('分', 'jk', 'je', 1, allk), ('分', 'dk', 'je', -1, allk), ('固', 'fk', 'hj', -1, {AP})]
    bk.peer += [('卡', 'pk', 'pj', 1), ('消', 'p1', 'j1', 1), ('消', 'p2', 'j2', 1), ('资', 'pk', 'pj', 1)]
    bk.pty[2] += [('进', 'ak', 'je', 1, '增'), ('资', 'ak', 'je', 1, '收'), ('分', 'ad', 'je', 1, '增'), ('分', 'aj', 'je', -1, '收')]
    bk.biz += [('卡', 'sr', '开卡、充值'), ('消', 'xj', '消费、卖产品（减退卡）')]
    stock(bk, caps['库'], '消'); dates(bk, ['卡', '消', '资', '进', '薪', '分']); ledger_gl(bk); parties(bk); bs_table(bk, ASSETS_, LIABS, special); members(bk)


def members(bk):
    """_会员：到选的月底，每个会员卡里剩多少"""
    ws = bk.hidden('_会员', '每个会员一行'); cap = CAP[HY]; X = {k: CL(i) for i, k in enumerate('序 名 co 储额 储金 次数 次金 欠 末日 键'.split(), 1)}; last = 4 + bk.caps_hy
    for k, c in X.items():
        head(ws, f'{c}4', k); bk.name(f'会_{k}', f'_会员!${c}${T0}:INDEX(_会员!${c}${T0}:${c}${BOUND + 4},MAX(1,_会员!$B$1))') if k != '序' else None
    for a, v in dict(B1='=MIN($B$2,$B$3)', A2='要几行', B2='=取_会员!$B$2', A3='铺了几行', B3=f'=COUNT($A${T0}:$A${BOUND + 4})').items():
        ws[a].value = v
    e = lambda p: f'{p}_ym,">0",{p}_ym,"<="&看年月'
    for r in range(T0, last + 1):
        x = {k: f'${c}{r}' for k, c in X.items()}; i = x['序']; on = lambda f, z=0: f'=IF({x["名"]}="",{z},{f})'
        ws[f'A{r}'].value = '=ROW()-4'; ws[f'B{r}'].value = f'=IF(A{r}>取_会员!$B$1,"",INDEX(员_mc,A{r}))'; ws[f'C{r}'].value = on(f'INDEX(员_co,{i})')
        ws[f'D{r}'].value = on(f'ROUND(SUMIFS(卡_f,卡_sm,{i},{e("卡")})-SUMIFS(消_q,消_sm,{i},{e("消")}),2)'); ws[f'E{r}'].value = on(f'ROUND(SUMIFS(卡_a,卡_sm,{i},{e("卡")})-SUMIFS(消_v,消_sm,{i},{e("消")}),2)')
        ws[f'F{r}'].value = on(f'ROUND(SUMIFS(卡_f,卡_cm,{i},{e("卡")})-SUMIFS(消_q,消_cm,{i},{e("消")}),2)'); ws[f'G{r}'].value = on(f'ROUND(SUMIFS(卡_a,卡_cm,{i},{e("卡")})-SUMIFS(消_v,消_cm,{i},{e("消")}),2)')
        ws[f'H{r}'].value = on(f'ROUND(SUMIFS(卡_qk,卡_mx,{i},{e("卡")})+SUMIFS(消_gz,消_mx,{i},{e("消")})-SUMIFS(资_je,资_mx,{i},{e("资")})+SUMIFS(分_rj,分_mx,{i},{e("分")}),2)')
        ws[f'I{r}'].value = on(f'_xlfn.MAXIFS(消_rq,消_mx,{i},消_ym,"<="&看年月)')
        ws[f'J{r}'].value = f'=IF(OR({x["名"]}="",AND({x["储额"]}=0,{x["次数"]}=0,{x["欠"]}=0,{x["储金"]}+{x["次金"]}=0),AND(会_公司<={NC},{x["co"]}<>会_公司)),"",{x["储金"]}+{x["次金"]}-{i}/10^6)'
