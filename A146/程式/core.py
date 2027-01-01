"""汽修厂报表本：取数表有哪些栏、每一行怎么拆成借贷；维修单的配件查进价；每个月共用费用怎么分、配件成本多少。"""
from kit_r import *
import kit_r

ASSETS_ = ['货币资金', '应收账款', '预付账款', '其他应收款', INNER[0], '存货（配件）', '其他流动资产（预缴税费）', '流动资产合计', '固定资产原价', '减：累计折旧', '固定资产净值', '长期待摊费用', '非流动资产合计', '资产总计']
LIABS = ['短期借款', '应付账款', '预收账款（客户预存）', '应付职工薪酬', '应交税费', '其他应付款', INNER[1], '流动负债合计', '长期借款', '负债合计', '实收资本', '未分配利润', '所有者权益合计', '负债和所有者权益总计']
kit_r.SUMS_.update({'流动资产合计': lambda x: '+'.join(x(t) for t in ASSETS_[:7]), '固定资产净值': lambda x: f'{x("固定资产原价")}-{x("减：累计折旧")}', '非流动资产合计': lambda x: f'{x("固定资产净值")}+{x("长期待摊费用")}', '资产总计': lambda x: f'{x("流动资产合计")}+{x("非流动资产合计")}',
                    '流动负债合计': lambda x: '+'.join(x(t) for t in LIABS[:7]), '负债合计': lambda x: f'{x("流动负债合计")}+{x("长期借款")}', '所有者权益合计': lambda x: f'{x("实收资本")}+{x("未分配利润")}', '负债和所有者权益总计': lambda x: f'{x("负债合计")}+{x("所有者权益合计")}'})
PEER = lambda a, b: f'IF(OR({a}={b},{a}=0,{b}=0,{b}={GY}),0,{a}*10+{b})'                  # 甲×10＋乙：甲替乙付了、乙欠甲（收钱的用负数）；共用的另外分
CK = lambda zc, zx: f'{zc}*100+INDEX(账户码,MAX(1,{zx}))'
SHC = [k for k in SHARE if k != 46]                                   # 共用的可能是这些科目（折旧一定分得清是谁的）
NID = 2000                                                           # 配件编号：对照表第几行；没对照的＝2000＋第一次进货在第几行
isc = lambda x: f'(({x}>=34)*({x}<=48)*({x}<>42)*({x}<>43))'                # 这个码是不是成本、费用
FS = ['手填', '按车牌的采购', '系统导出的进价', '最近进价', '一部分是估的', '全部是估的']      # 每张维修单的配件成本怎么来的


def special(t, i, e, bal):
    return {'货币资金': '+'.join(bal(k) for k in CASHES), '应收账款': f'SUMIF(往_{i}收{e},">0")', '预付账款': f'-SUMIF(往_{i}付{e},"<0")', '其他应收款': f'MAX(0,{bal(OR_)})+MAX(0,{bal(OP_)})', '存货（配件）': bal(STK), '其他流动资产（预缴税费）': f'MAX(0,{bal(TX)})', '固定资产原价': bal(FA), '减：累计折旧': f'-{bal(AD)}', '长期待摊费用': bal(LT),
            '短期借款': f'-{bal(SB)}', '应付账款': f'SUMIF(往_{i}付{e},">0")', '预收账款（客户预存）': f'-SUMIF(往_{i}收{e},"<0")', '应付职工薪酬': f'-{bal(WG)}', '应交税费': f'MAX(0,-{bal(TX)})', '其他应付款': f'MAX(0,-{bal(OP_)})+MAX(0,-{bal(OR_)})', '长期借款': f'-{bal(LB_)}', '实收资本': f'-{bal(CAP_)}'}[t]


def build_core(bk, caps=None):
    caps = {**CAP, '用': N_YL, **(caps or {})}; bk.caps_gd = caps[GD]
    coof = lambda s, at, r: f'IFERROR(MATCH({s}&"",公司表,0),0)'; two = lambda s, at, r: f'IF({coof(s, at, r)}>{NC},0,{coof(s, at, r)})'
    lk = lambda c, n: bk.src(LK, f'${c}$5:${c}${4 + n}')
    bases(bk, [('科编表', '科编', 't'), ('科名表', '科名', 't'), ('公司表', '简称', 't'), ('公司全称', '全称', 't'), ('公司成法', '成法', lambda s, at, r: f'IF({s}="{CBF[1]}",2,1)'),
               ('账户公司', '账公司', two), ('账户表', '账户', 't'), ('账户码', '账型', lambda s, at, r: f'IF({s}="现金",{XJ},IF({s}="银行",{CASH},{QT}))'), ('账户期初', '账期初', 'n'), ('账户键', '账序', lambda s, at, r: f'${at["账户公司"]}{r}*100+${at["账户码"]}{r}'),
               ('类别表', '类别', 't'), ('类别属性', '属性', 't'), ('类别码', '归到', lambda s, at, r: f'IFERROR(INDEX({lk("L", len(KM))},MATCH({s}&"",{lk("K", len(KM))},0)),0)'),
               ('单位表', '单位', 't'), ('单位类', '单类', 't'), ('单位类码', '单类', lambda s, at, r: chain([(f'{s}="{k}"', str(i)) for i, k in enumerate(DWL, 1)], '0')),
               ('员工表', '员工', 't'), ('员工公司', '员公司', coof), ('员工岗位', '岗位', 't'), ('剩月', '剩月', 'n'), ('剩家', '剩家', two), ('剩额', '剩额', 'n')])
    n, z, f, t = 'n', 'z', 'f', 't'
    dzk = lambda *ks: lambda v, r: 'IF(OR(' + ','.join(f'{v[k]}=对_键' for k in ks) + f'),IF(AND(对_键>0,{v["rq"]}>=对_起,{v["rq"]}<=对_止),{v["rq"]}*10^5+{RW},0),0)'
    zdk = lambda v, r: f'IF(OR({v["ym"]}=0,{v["zx"]}=0,{v["zx"]}<>明_户,{v["rq"]}<明_起,{v["rq"]}>明_止),0,{v["rq"]}*10^5+{RW})'
    pzk = lambda am, *cos: ('pz', '逐笔凭证', f, lambda v, r: f'IF(OR({v["ym"]}<>看年月,{v[am]}=0),0,IF(OR(' + ','.join(f'{v[c]}=凭_公司' for c in cos) + f'),{v["rq"]}*10^5+{RW},0))')
    dai = ('dk', '代收代付', f, lambda v, r: f'IF({v["pk"]}=0,0,IF(AND({v["rq"]}>=代_起,{v["rq"]}<=代_止),{v["rq"]}*10^5+{RW},0))')
    one = lambda sh, k: lambda v, r: f'IF({v["ym"]}=0,"",TRIM({bk.src(sh, C[sh][k] + str(r))}&""))'                    # 不算的那行就空着
    gy = ('gy', '共用：谁付的', f, lambda v, r: f'IF(AND({v["ym"]}>0,{v["co"]}={GY}),{v["zc"]},0)')
    L = 'LEN({0})-LEN(SUBSTITUTE({0},"数量",""))'
    # 维修单
    mirror(bk, '取_维修', '修', WX, caps[WX], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('co', '公司序', z, 'co'), ('no', '工单号', f, one(WX, 'no')), ('cp', '车牌', f, one(WX, '车牌')), ('kh', '客户', f, one(WX, '客户')), ('dx', '单位序', z, 'dx'), ('g', '工时收入', z, '工'), ('p', '配件收入', z, '配'), ('je', '收入合计', z, '计'), ('zx', '账户序', z, 'zx'), ('zc', '账户公司', z, 'zc'), ('ss', '当场收的', z, 'ss'), ('gs', '欠款', z, 'gs'),
        ('rn', '每人工时', z, 'ren'), ('gz', '施工人', f, one(WX, 'gz')), ('cf', '成本来源', z, 'cf'), ('cb', '填的成本', z, 'cb'), ('tx', '配件明细', f, lambda v, r: f'IF({v["ym"]}=0,"",' + '&'.join(bk.src(WX, f'{C[WX][f"t{i}"]}{r}') for i in range(1, N_TX + 1)) + ')'), ('pn', '几样配件', f, lambda v, r: f'IF({v["tx"]}="",0,({L.format(v["tx"])})/2)'), ('pc', '累计', f, lambda v, r: f'N({v["pc"][:-len(str(r))]}{r - 1})+{v["pn"]}'),
        ('zk', '账户键', f, lambda v, r: f'IF({v["ss"]}=0,0,{CK(v["zc"], v["zx"])})'), ('rk', '应收键', f, lambda v, r: f'IF({v["gs"]}=0,0,{v["co"]}*100+{AR})'), ('i1', '工时键', f, lambda v, r: f'{v["co"]}*100+31'), ('i2', '配件键', f, lambda v, r: f'{v["co"]}*100+32'), ('ak', '往来键', f, lambda v, r: f'IF({v["gs"]}=0,0,{PKEY(1, v["co"], v["dx"])})'), ('pk', '内部键', f, lambda v, r: f'IF({v["ss"]}=0,0,{PEER(v["zc"], v["co"])})'),
        ('zd', '账户明细', f, zdk), ('dz', '对账', f, dzk('ak')), dai, ('ly', '哪种客户', f, lambda v, r: f'IF({v["dx"]}=0,0,INDEX(单位类码,{v["dx"]}))'), ('ck', '这台车第几次来', f, lambda v, r: f'IF({v["cp"]}="","",{v["cp"]}&"|"&(COUNTIFS(修_cp,{v["cp"]},修_rq,"<"&{v["rq"]})+COUNTIFS({UP(v, "cp", r)},{v["cp"]},{UP(v, "rq", r)},{v["rq"]})))'),
        ('zp', '写了这台车的配件采购', f, lambda v, r: f'IF(OR({v["ym"]}=0,有车牌=0),0,ROUND(SUMIFS(采_je,采_od,{RW},采_lx,1),2))'), ('zw', '外协等', f, lambda v, r: f'IF(OR({v["ym"]}=0,有车牌=0),0,ROUND(SUMIFS(采_je,采_od,{RW},采_lx,">1"),2))'),
        ('au', '查进价算的', f, lambda v, r: f'IF({v["ym"]}=0,0,IF(OR({v["pn"]}=0,{v["pc"]}>_用料!$B$1),ROUND({v["p"]}*参_估率,2),ROUND(SUM(INDEX(用_cb,{v["pc"]}-{v["pn"]}+1):INDEX(用_cb,{v["pc"]})),2)))'), ('ge', '里面估的', f, lambda v, r: f'IF({v["ym"]}=0,0,IF(OR({v["pn"]}=0,{v["pc"]}>_用料!$B$1),{v["au"]},ROUND(SUM(INDEX(用_gu,{v["pc"]}-{v["pn"]}+1):INDEX(用_gu,{v["pc"]})),2)))'),
        ('fs', '成本怎么来', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["cf"]}=1,1,IF({v["zp"]}<>0,2,IF({v["cf"]}=2,3,IF({v["au"]}=0,0,IF({v["ge"]}=0,4,IF({v["ge"]}<{v["au"]},5,6)))))))'), ('cc', '配件成本', f, lambda v, r: f'IF({v["fs"]}=0,0,CHOOSE({v["fs"]},{v["cb"]},{v["zp"]},{v["cb"]},{v["au"]},{v["au"]},{v["au"]}))'), ('ml', '毛利', f, lambda v, r: f'ROUND({v["je"]}-{v["cc"]}-{v["zw"]},2)'),
        ('cr', '车辆排名', f, lambda v, r: f'IF(OR({v["cp"]}="",排_公司=0),"",IF(MATCH({v["cp"]},修_cp,0)<>{RW},"",ROUND(SUMIFS(修_je,修_cp,{v["cp"]},修_co,排_家,修_ym,">="&排_起,修_ym,"<="&看年月),2)-({RW})/10^6))'),
        ('qf', '列出来', f, lambda v, r: f'IF({v["ym"]}=0,0,IF(AND(OR(毛_公司={NC + 1},{v["co"]}=毛_公司),{v["rq"]}>=毛_起,{v["rq"]}<=毛_止,IF(毛_字="",TRUE,ISNUMBER(FIND(毛_字,{v["cp"]}&"|"&{v["kh"]}&"|"&{v["no"]})))),1,0))'), ('qn', '累计', f, lambda v, r: f'N({v["qn"][:-len(str(r))]}{r - 1})+{v["qf"]}')])
    # 采购
    mirror(bk, '取_采购', '采', CG, caps[CG], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('co', '算哪家', z, 'co'), ('sh', '供应商', t, '商'), ('nm', '名称', t, 'nm'), ('sl', '数量', n, '数'), ('je', '金额', z, '额'), ('dx', '单位序', z, 'dx'), ('lx', '算什么', n, 'lx'), ('zx', '账户序', z, 'zx'), ('zc', '谁付、谁欠', z, 'zc'), ('gp', '对照第几行', n, 'gp'), ('dj', '单价', n, 'dj'), ('ok', '可以查价', n, 'ok'), ('gc', '用在哪台车', t, 'gc'),
        ('fj', '付出去', f, lambda v, r: f'IF({v["zx"]}=0,0,-{v["je"]})'), ('gk', '科目键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+CHOOSE({v["lx"]},IF({v["co"]}={GY},{C_PJ},{STK}),{KCODE[1]},{KCODE[2]},{KCODE[3]},{KCODE[4]},0))'), ('zk', '账户键', f, lambda v, r: f'IF({v["zx"]}=0,0,{CK(v["zc"], v["zx"])})'), ('hk', '应付键', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["zx"]}>0),0,{v["zc"]}*100+{AP})'), ('ak', '往来键', f, lambda v, r: f'IF({v["hk"]}=0,0,{PKEY(2, v["zc"], v["dx"])})'), ('pk', '内部键', f, lambda v, r: PEER(v["zc"], v["co"])), gy,
        ('zd', '账户明细', f, zdk), ('dz', '对账', f, dzk('ak')), dai, ('nx', '查价名称', f, lambda v, r: f'IF({v["ok"]}=1,{v["nm"]},"")'), ('id', '配件编号', f, lambda v, r: f'IF({v["ok"]}=0,0,IF({v["gp"]}>0,{v["gp"]},{NID}+MATCH({v["nm"]},采_nx,0)))'), ('ky', '编号、日期、第几行', f, lambda v, r: f'IF({v["ok"]}=0,"",{v["id"]}*10^10+(N({bk.src(CG, C[CG]["日期"] + str(r))})-40000)*10^5+{RW})'), ('rk', '排第几', f, lambda v, r: f'IF({v["ky"]}="","",COUNTIF(采_ky,"<"&{v["ky"]})+1)'), ('pq', '排好的', f, lambda v, r: f'IFERROR(INDEX(采_ky,MATCH({RW},采_rk,0)),9*10^15)'),
        ('bw', '买得最多的排名', f, lambda v, r: f'IF({v["id"]}=0,"",IF(MATCH({v["id"]},采_id,0)<>{RW},"",ROUND(SUMIFS(采_je,采_id,{v["id"]},采_co,核_家,采_ym,">"&年零,采_ym,"<="&看年月),2)-({RW})/10^6))'),
        ('od', '哪张维修单', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["gc"]}=""),0,IFERROR(MATCH({v["gc"]},修_no,0),IFERROR(MATCH({v["gc"]}&"|"&(COUNTIFS(修_cp,{v["gc"]},修_rq,"<"&{v["rq"]})+1),修_ck,0),IFERROR(MATCH({v["gc"]}&"|"&COUNTIFS(修_cp,{v["gc"]}),修_ck,0),0))))')])
    mirror(bk, '取_对照', '对', DZ, caps[DZ], [('mm', '维修单叫法', t, 'mm'), ('hs', '进货叫法', t, 'hs'), ('gp', '第几行', n, 'gp'), ('lx', '算什么', n, 'lx'), ('hh', '进货1个＝几个', f, lambda v, r: f'IF(N({bk.src(DZ, C[DZ]["换"] + str(r))})>0,N({bk.src(DZ, C[DZ]["换"] + str(r))}),1)'), ('cj', '参考进价', n, '参价')])
    lines(bk, caps['用'])
    mirror(bk, '取_费用', '费', FY, caps[FY], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('zy', '摘要', t, '摘要'), ('co', '算哪家', z, 'co'), ('lb', '类别序', z, 'lb'), ('g0', '归码(录)', z, 'gm'), ('je', '金额', z, '金额'), ('dx', '单位序', z, 'dx'), ('zx', '账户序', z, 'zx'), ('zc', '谁付、谁欠', z, 'zc'), ('cm', '费用码', f, lambda v, r: f'IF({v["ym"]}=0,0,IF(OR({v["g0"]}<34,{v["g0"]}=42,{v["g0"]}=43,{v["g0"]}={XFER}),37,{v["g0"]}))'), ('l2', '哪种费用', f, lambda v, r: f'IF({v["lb"]}=0,0,IF({isc(v["g0"])}=1,{v["lb"]},0))'), ('fj', '付出去', f, lambda v, r: f'IF({v["zx"]}=0,0,-{v["je"]})'),
        ('gk', '费用键', f, lambda v, r: f'IF({v["cm"]}=0,0,{v["co"]}*100+{v["cm"]})'), ('zk', '账户键', f, lambda v, r: f'IF({v["zx"]}=0,0,{CK(v["zc"], v["zx"])})'), ('hk', '应付键', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["zx"]}>0),0,{v["zc"]}*100+{AP})'), ('ak', '往来键', f, lambda v, r: f'IF({v["hk"]}=0,0,{PKEY(2, v["zc"], v["dx"])})'), ('pk', '内部键', f, lambda v, r: PEER(v["zc"], v["co"])), gy, ('zd', '账户明细', f, zdk), ('dz', '对账', f, dzk('ak')), dai, pzk('je', 'co', 'zc')])
    mirror(bk, '取_资金', '资', ZJ, caps[ZJ], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('zy', '摘要', t, '摘要'), ('sr', '收入', z, '收入'), ('zo', '支出', z, '支出'), ('dw', '单位', t, '单位'), ('co', '业务算哪家', z, 'co'), ('zx', '账户序', z, 'zx'), ('zc', '账户公司', z, 'zc'), ('gm', '归码', z, 'gm'), ('sx', '属性', z, 'sx'), ('lb', '类别序', z, 'lb'), ('dx', '单位序', z, 'dx'), ('dh', '对方账户', z, 'dz'), ('dc', '对方公司', z, 'dc'),
        ('je', '收减支', f, lambda v, r: f'ROUND({v["sr"]}-{v["zo"]},2)'), ('fj', '支减收', f, lambda v, r: f'-{v["je"]}'), ('zk', '账户键', f, lambda v, r: f'IF({v["ym"]}=0,0,{CK(v["zc"], v["zx"])})'), ('c2', '归哪家', f, lambda v, r: f'IF({v["dc"]}>0,{v["dc"]},{v["co"]})'),
        ('gk', '科目键', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["gm"]}={XFER},IF({v["dc"]}=0,{v["c2"]}*100+{OP_},{v["dc"]}*100+INDEX(账户码,MAX(1,{v["dh"]}))),{v["c2"]}*100+IF({v["gm"]}=0,{OP_},{v["gm"]})))'), ('pk', '内部键', f, lambda v, r: PEER(v["zc"], v["c2"])), gy,
        ('ak', '应付键', f, lambda v, r: f'IF({v["gm"]}<>{AP},0,{PKEY(2, v["co"], v["dx"])})'), ('sk', '应收键', f, lambda v, r: f'IF({v["gm"]}<>{AR},0,{PKEY(1, v["co"], v["dx"])})'), ('zd', '账户明细', f, zdk), ('ze', '转入明细', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["dh"]}=0,{v["dh"]}<>明_户,{v["rq"]}<明_起,{v["rq"]}>明_止),0,{v["rq"]}*10^5+{RW})'), ('dz', '对账', f, dzk('ak', 'sk')), dai, pzk('je', 'zc', 'c2')])
    mirror(bk, '取_工资', '薪', GZ, caps[GZ], ACC('qn', 'qf', [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('co', '算哪家', z, 'co'), ('zc', '欠款挂哪家', z, 'zc'), ('wx', '员工序', z, 'wx'), ('yt', '用途码', z, 'yt'), ('dg', '底薪', z, '底'), ('yj', '工时业绩', z, '业绩'), ('tc', '提成', z, '提成'), ('bt', '补贴', z, '补贴'), ('kk', '扣款', z, '扣款'), ('yf', '应发', z, '应发'), ('gs', '个人社保', z, '个'), ('ge', '个税', z, '个税'), ('sf', '实发', z, '实发'), ('qs', '单位社保', z, '公'), ('je', '总成本', z, '总额'),
        ('gk', '费用键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+IF({v["yt"]}=0,40,{v["yt"]}))'), ('wk', '应付薪酬键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["zc"]}*100+{WG})'), ('tk', '个税键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["zc"]}*100+{TX})'), ('yw', '应付薪酬', f, lambda v, r: f'ROUND({v["je"]}-{v["ge"]},2)'), gy,
        ('qf', '本月这家', f, lambda v, r: f'IF(AND({v["ym"]}=看年月,OR(薪_公司={GY + 1},{v["co"]}=薪_公司)),1,0)'), ('qn', '累计', f, None)]))
    assets(bk, caps[GD], [pzk('hj', 'co'), ('j1', '本月折旧', f, lambda v, r: 'CHOOSE(看月,' + ','.join(f'{v[f"d{m}"]}-{v[f"d{m - 1}"]}' for m in range(1, 13)) + ')'), ('j2', '本年折旧', f, lambda v, r: 'CHOOSE(看月,' + ','.join(f'{v[f"d{m}"]}-{v["d0"]}' for m in range(1, 13)) + ')')])
    mirror(bk, '取_分录', '分', FL, caps[FL], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('zy', '摘要', t, '摘要'), ('je', '金额', z, '金额'), ('jm', '借码', z, 'jm'), ('dm', '贷码', z, 'dm'), ('dx', '单位序', z, 'dx'), ('co', '公司序', z, 'co'), ('jk', '借键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{v["jm"]})'), ('kk', '贷键', f, lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{v["dm"]})'), ('cj', '算成本费用的', f, lambda v, r: f'{v["je"]}*({isc(v["jm"])}-{isc(v["dm"])})')] +
        [(k, t_, f, lambda v, r, a=a, c=c, s=s: f'IF({v[a]}<>{c},0,{PKEY(s, v["co"], v["dx"])})') for k, t_, a, c, s in (('aj', '借应付', 'jm', AP, 2), ('ad', '贷应付', 'dm', AP, 2), ('sj', '借应收', 'jm', AR, 1), ('sd', '贷应收', 'dm', AR, 1))] + [('dz', '对账', f, dzk('aj', 'ad', 'sj', 'sd')), pzk('je', 'co')])
    for sh, pre, s in ((XP, '销', 1), (JP, '票', 2)):
        mirror(bk, '取_' + sh[:2], pre, sh, caps[sh], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('co', '公司序', z, 'co'), ('dx', '单位序', z, 'dx'), ('df', '对方', t, '对方'), ('je', '价税合计', z, '计'), ('se', '税额', z, '税'), ('ak', '往来键', f, lambda v, r, s=s: f'IF({v["ym"]}=0,0,{PKEY(s, v["co"], v["dx"])})')])
    allk = {k for _, k in KM} - {XFER}; cash = set(CASHES); cost = {k for k in allk if k >= 34 and k not in (42, 43)}
    bk.gl += [('修', 'zk', 'ss', 1, cash), ('修', 'rk', 'gs', 1, {AR}), ('修', 'i1', 'g', -1, {31}), ('修', 'i2', 'p', -1, {32}), ('采', 'gk', 'je', 1, {STK, 35, 47, 40}), ('采', 'zk', 'je', -1, cash), ('采', 'hk', 'je', -1, {AP}), ('费', 'gk', 'je', 1, cost), ('费', 'zk', 'je', -1, cash), ('费', 'hk', 'je', -1, {AP}),
              ('资', 'zk', 'je', 1, cash), ('资', 'gk', 'je', -1, allk | cash), ('薪', 'gk', 'je', 1, set(YT[k] for k in YT_YG) | {40}), ('薪', 'wk', 'yw', -1, {WG}), ('薪', 'tk', 'ge', -1, {TX}), ('分', 'jk', 'je', 1, allk), ('分', 'kk', 'je', -1, allk), ('固', 'fk', 'hj', -1, {AP})]
    bk.peer += [('修', 'pk', 'ss', -1), ('采', 'pk', 'je', 1), ('费', 'pk', 'je', 1), ('资', 'pk', 'je', -1)]
    bk.pty[1] += [('修', 'ak', 'gs', 1, '增'), ('资', 'sk', 'je', -1, '收'), ('分', 'sj', 'je', 1, '增'), ('分', 'sd', 'je', -1, '收')]
    bk.pty[2] += [('采', 'ak', 'je', 1, '增'), ('费', 'ak', 'je', 1, '增'), ('资', 'ak', 'je', 1, '收'), ('分', 'ad', 'je', 1, '增'), ('分', 'aj', 'je', -1, '收')]
    bk.biz += [('修', 'ss', '维修单当场收的钱', 1), ('采', 'fj', '采购明细付的钱', -1), ('费', 'fj', '费用登记付的钱', -1)]
    dates(bk, ['修', '采', '费', '资', '薪', '分', '销', '票']); monthly_(bk)
    ledger_gl(bk); parties(bk); bs_table(bk, ASSETS_, LIABS, special)


def lines(bk, cap):
    """_用料：维修单「配件明细」那一格拆成一样配件一行，再去查进价"""
    ws = bk.hidden('_用料', '有几行'); K = [('o', '哪张维修单'), ('e', '到第几个字'), ('sg', '这一段'), ('nm', '配件名'), ('sl', '数量'), ('je', '售价'), ('ym', '年月'), ('co', '公司序'), ('d', '对照第几行'), ('id', '配件编号'), ('pr', '用哪一行采购的价'), ('uj', '进价'), ('fs', '1采购价 2参考价 3估 4辅料不算'), ('cb', '成本'), ('gu', '里面估的'), ('sq', '折成进货几个'), ('pm', '配件排名'), ('uw', '没进价的排名')]
    L = {k: CL(i) for i, (k, _) in enumerate(K, 1)}; end = BOUND + 4; ws['B1'].value = f'=MIN(MAX(修_pc),COUNT($A$5:$A${end}))'; ws['A2'].value, ws['B2'].value = '要几行', '=MAX(修_pc)'; ws['A3'].value, ws['B3'].value = '铺了几行', f'=COUNT($A$5:$A${end})'; ws['E1'].value = '维修单的配件明细拆成一样一行。快满时：选最后一整行复制，往下粘贴几千行。'
    for k, h in K:
        head(ws, f'{L[k]}4', h); bk.name(f'用_{k}', f'_用料!${L[k]}$5:INDEX(_用料!${L[k]}$5:${L[k]}${end},MAX(1,_用料!$B$1))')
    for r in range(5, 5 + cap):
        v = {k: f'${c}{r}' for k, c in L.items()}; on = lambda f, z='0': f'=IF({v["o"]}=0,{z},{f})'; T = f'INDEX(修_tx,{v["o"]})'; up = lambda k: f'${L[k]}{r - 1}'
        s0 = f'IF({v["o"]}={up("o")},{up("e")}+1,1)'; key = f'{v["id"]}*10^10+(INDEX(修_rq,{v["o"]})-40000)*10^5+99999'; at = lambda p: f'INDEX(采_pq,{p})'; hit = lambda p: f'IF(INT({at(p)}/10^10)={v["id"]},MOD({at(p)},10^5),0)'; m = f'MATCH({key},采_pq,1)'
        colon = lambda x: f'SUBSTITUTE(SUBSTITUTE({x},":",""),"：","")'; q = f'SUBSTITUTE({v["sg"]},"售价"," 售价")'; x = f'TRIM({colon(f"MID({q},FIND({chr(34)}数量{chr(34)},{q})+2,20)")})'
        a = f'IFERROR(FIND("折后金额",{v["sg"]})+4,FIND("售价",{v["sg"]})+2)'; y = f'MID({v["sg"]},{a},20)'; cl = lambda x: f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"*","×"),"?","？"),"~","～")'
        F = dict(o=f'=IF({RW}>$B$2,0,IFERROR(MATCH({RW}-1,修_pc,1),0)+1)', e=on(f'IFERROR(FIND("；",{T},FIND("数量",{T},{s0})),LEN({T})+1)'), sg=on(f'SUBSTITUTE(CLEAN(MID({T},{s0},{v["e"]}-{s0})),"_x000D_","")', '""'),
                 nm=on(cl(f'TRIM(LEFT({v["sg"]},MIN(FIND("OE码",{v["sg"]}&"OE码"),FIND("数量",{v["sg"]}&"数量"))-1))'), '""'), sl=on(f'IFERROR(VALUE(LEFT({x},FIND(" ",{x}&" ")-1)),0)'), je=on(f'IFERROR(VALUE(SUBSTITUTE({colon(f"LEFT({y},FIND({chr(34)}元{chr(34)},{y})-1)")},",","")),0)'),
                 ym=on(f'INDEX(修_ym,{v["o"]})'), co=on(f'INDEX(修_co,{v["o"]})'), d=on(f'IF({v["nm"]}="",0,IFERROR(MATCH({v["nm"]},对_mm,0),0))'), id=on(f'IF({v["nm"]}="",0,IF({v["d"]}>0,IF(INDEX(对_lx,MAX(1,{v["d"]}))<>1,-1,IF(INDEX(对_hs,MAX(1,{v["d"]}))<>"",INDEX(对_gp,MAX(1,{v["d"]})),IFERROR(INDEX(采_id,MATCH({v["nm"]},采_nx,0)),0))),IFERROR(INDEX(采_id,MATCH({v["nm"]},采_nx,0)),0)))'),
                 pr=f'=IF({v["id"]}<=0,0,IF(IFERROR({hit(m)},0)>0,{hit(m)},IFERROR({hit(f"IFERROR({m},0)+1")},0)))', uj=on(f'IF({v["pr"]}>0,INDEX(采_dj,MAX(1,{v["pr"]})),IF({v["d"]}>0,INDEX(对_cj,MAX(1,{v["d"]})),0))/IF({v["d"]}>0,INDEX(对_hh,MAX(1,{v["d"]})),1)'),
                 fs=on(f'IF({v["id"]}=-1,4,IF(OR({v["uj"]}<=0,{v["sl"]}<=0),3,IF({v["pr"]}>0,1,2)))'), cb=on(f'CHOOSE({v["fs"]},ROUND({v["sl"]}*{v["uj"]},2),ROUND({v["sl"]}*{v["uj"]},2),ROUND({v["je"]}*参_估率,2),0)'), gu=f'=IF({v["fs"]}=3,{v["cb"]},0)', sq=on(f'{v["sl"]}/IF({v["d"]}>0,INDEX(对_hh,MAX(1,{v["d"]})),1)'),
                 pm=f'=IF(OR({v["nm"]}="",排_公司=0),"",IF(MATCH({v["nm"]},用_nm,0)<>{RW},"",ROUND(SUMIFS(用_je,用_nm,{v["nm"]},用_co,排_家,用_ym,">="&排_起,用_ym,"<="&看年月),2)-({RW})/10^6))',
                 uw=f'=IF(OR({v["fs"]}<>3,{v["nm"]}=""),"",IF(COUNTIFS(${L["nm"]}$5:{v["nm"]},{v["nm"]},${L["fs"]}$5:{v["fs"]},3)>1,"",ROUND(SUMIFS(用_je,用_nm,{v["nm"]},用_fs,3),2)-({RW})/10^6))')
        for k, f in F.items():
            ws[f'{L[k]}{r}'].value = f


def monthly_(bk):
    """_月：从启用那个月起每个月一行。共用的费用第一家分多少；每家的配件：月初剩＋买的－月底剩＝用掉的"""
    ws = bk.hidden('_月', '每个月：共用费用怎么分、配件成本多少'); K = [('ym', '年月'), ('s1', '第一家收入'), ('s2', '第二家收入'), ('bl', '第一家分几成')] + [(f't{k}', f'共用 {PLC[k]}') for k in SHC] + [(f'a{k}', f'第一家分 {PLC[k]}') for k in SHC] + [('hz', '共用合计'), ('h1', '第一家分合计')]
    for i in FR:
        K += [(f'{k}{i}', f'第{i}家 {h}') for k, h in (('q', '月底剩余有没有填'), ('b', '月初剩'), ('m', '买配件'), ('u', '维修单算的'), ('c', '配件成本'), ('e', '月底剩'))]
    L = {k: CL(i) for i, (k, _) in enumerate(K, 1)}; last = 4 + N_MO
    for k, h in K:
        head(ws, f'{L[k]}4', h); bk.name(f'月_{k}', f'_月!${L[k]}$5:${L[k]}${last}')
    ws['C1'].value, ws['D1'].value = '最后一个有资料的月', '=YEAR(末录日)*100+MONTH(末录日)'; ws['C2'].value, ws['D2'].value = '采购有没有写车牌', '=MAX(采_od)'; bk.name('有车牌', '_月!$D$2')
    st = 'IF(启用日<43831,43831,启用日)'
    for r in range(5, last + 1):
        v = {k: f'${c}{r}' for k, c in L.items()}; on = lambda f: f'=IF({v["ym"]}>$D$1,0,ROUND({f},2))'; y = v['ym']
        ws[f'{L["ym"]}{r}'].value = f'=YEAR({st})*100+MONTH({st})' if r == 5 else f'=IF(MOD(A{r - 1},100)=12,A{r - 1}+89,A{r - 1}+1)'
        mv = lambda K_, code: f'-SUMIFS(资_je,资_gk,{K_ + code},资_ym,{y})+SUMIFS(分_je,分_jk,{K_ + code},分_ym,{y})-SUMIFS(分_je,分_kk,{K_ + code},分_ym,{y})'
        for i in FR:
            ws[f'{L[f"s{i}"]}{r}'].value = on(f'SUMIFS(修_je,修_co,{i},修_ym,{y})-({mv(i * 100, 33)})')
        ws[f'{L["bl"]}{r}'].value = f'=IF(AND(参_分法<>"{FFA[1]}",{v["s1"]}>=0,{v["s2"]}>=0,{v["s1"]}+{v["s2"]}>0),{v["s1"]}/({v["s1"]}+{v["s2"]}),MIN(1,MAX(0,参_固比)))'
        for k in SHC:
            src = [f'+SUMIFS({p}_je,{p}_gk,{GY * 100 + k},{p}_ym,{y})' for p, ks in (('采', {34, 35, 47, 40}), ('费', set(SHC) - {33, 42, 43}), ('薪', {36, 39, 40})) if k in ks]
            ws[f'{L[f"t{k}"]}{r}'].value = on((''.join(src) + f'-SUMIFS(资_je,资_gk,{GY * 100 + k},资_ym,{y})').lstrip('+')); ws[f'{L[f"a{k}"]}{r}'].value = f'=ROUND({v[f"t{k}"]}*{v["bl"]},2)'
        ws[f'{L["hz"]}{r}'].value = f'=ROUND(SUM({v[f"t{SHC[0]}"]}:{v[f"t{SHC[-1]}"]}),2)'; ws[f'{L["h1"]}{r}'].value = f'=ROUND(SUM({v[f"a{SHC[0]}"]}:{v[f"a{SHC[-1]}"]}),2)'
        for i in FR:
            w = {k: v[f'{k}{i}'] for k in 'qbmuce'}
            ws[f'{L[f"q{i}"]}{r}'].value = f'=COUNTIFS(剩月,{y},剩家,{i})'
            ws[f'{L[f"b{i}"]}{r}'].value = f'=取_期初!{CL(1 + i)}{QR["存货（配件）"]}' if r == 5 else f'={L[f"e{i}"]}{r - 1}'
            ws[f'{L[f"m{i}"]}{r}'].value = on(f'SUMIFS(采_je,采_gk,{i * 100 + STK},采_ym,{y}){mv(i * 100, STK)}'); ws[f'{L[f"u{i}"]}{r}'].value = on(f'SUMIFS(修_cc,修_co,{i},修_ym,{y})')
            ws[f'{L[f"c{i}"]}{r}'].value = on(f'IF({w["q"]}>0,{w["b"]}+{w["m"]}-SUMIFS(剩额,剩月,{y},剩家,{i}),IF(INDEX(公司成法,{i})=2,{w["u"]},{w["m"]}))')       # 没填月底剩余＝跟上个月底一样
            ws[f'{L[f"e{i}"]}{r}'].value = f'=ROUND({w["b"]}+{w["m"]}-{w["c"]},2)'
    def more(i, k, w):
        if w == 'o':
            return ''
        cd = '月_ym,"<"&年零' if w == 'p' else f'月_ym,年零+{w}'; f = ''
        if k in SHC:
            f += f'+SUMIFS(月_a{k},{cd})' if i == 1 else f'+SUMIFS(月_t{k},{cd})-SUMIFS(月_a{k},{cd})'
        return f + (f'+SUMIFS(月_c{i},{cd})' if k == C_PJ else f'-SUMIFS(月_c{i},{cd})' if k == STK else '')
    bk.extra_gl = [more]
    bk.extra_peer = lambda i, j, cd: f'+参_互欠+SUMIFS(采_je,采_gy,1,{cd("采")})+SUMIFS(费_je,费_gy,1,{cd("费")})+SUMIFS(薪_je,薪_gy,1,{cd("薪")})-SUMIFS(资_je,资_gy,1,{cd("资")})-SUMIFS(月_h1,{cd("月")})'         # 第一家替共用付的－第一家该分的
