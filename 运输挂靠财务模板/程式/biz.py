"""运输公司自己的部分。录入本：运单、挂靠收费一行的公式，标准表里跟挂靠有关的改动。报表本：取数、入账、五张报表。
规则：自有车运费＝收入。挂靠车运费＝欠车主（代收），扣掉的服务费、税点、管理费＝公司收入（净额口径）；全额口径运费全部算收入，归车主的（运费－服务费－税点）算成本。
挂靠车的费用（费用登记、资金流水选了挂靠车牌的）、挂靠收费＝从车主账里扣。司机提成在运单计提（借 司机工资 贷 应付司机提成），做工资表时转走，所以提成算在真正跑的那辆车上。"""
import kit_e, kit_v, pz
from kit_e import *
from kit_v import *

CAPS = {YD: '一趟一行，铺了约两个月', GS: '代缴、代垫一笔一行；管理费自动，不占行'}
GKF, OUT_N = '参_口径="全额"', '代垫挂靠车的钱'


# ==================== 录入本 ====================
def std(kind, x, day, base):
    """标准：【标准变动】里到那一天为止最后一次改的；没有改过就用档案的。x＝第几条线路、第几辆车、第几个人（要 >0）"""
    k = f'(({KD[kind]}*10^4+{x})*10^5)'; g = jc('变键'); m = f'_xlfn.MAXIFS({g},{g},">="&{k},{g},"<="&({k}+N({day})))'; return f'IF({m}=0,N({base}),INDEX({jc("变值")},MATCH({m},{g},0)))'


def car_(c, F):
    """ox 第几辆车、gk 1 自有 2 挂靠、cz 车主是第几个单位"""
    F['gk'] = f'=IF({c["有"]}=0,0,IF({c["ox"]}=0,1,IF({at(m1(c["ox"]), "性质")}="挂靠",2,1)))'; F['cz'] = f'=IF({c["gk"]}<>2,0,{mt(at(m1(c["ox"]), "车主"), jc("单位"))})'


OWNER = lambda c: f'{at(m1(c["ox"]), "车主")}&""'
no_own = lambda c: (f'AND({c["gk"]}=2,{c["cz"]}=0)', '"※这辆挂靠车没选车主，或车主没登记（【基础资料】车辆、单位那两块）"')
gone = lambda c: (f'IF({c["ox"]}=0,FALSE,AND(N({at(m1(c["ox"]), "停用")})>0,{c["日期"]}>N({at(m1(c["ox"]), "停用")})))', '"△这辆车已经停用、退出了"')


def rows(sh, c, F):
    n, on, ox, gk, lx, sx, js = c.n, c.on, c['ox'], c['gk'], *(c[k] if c.has(k) else '' for k in ('lx', 'sx', 'js')); F['ox'] = '=' + mt(c['对象'], jc('对象')); F['dx'] = '=' + mt(c['单位'], jc('单位')); car_(c, F); NO = f'"※没选车牌{{}}"'
    if sh == GS:
        F['px'] = '=' + mt(c['项目'], jc('费目')); F['dk'] = f'=IF({c["有"]}=0,0,IF({c["px"]}=0,1,IF({at(m1(c["px"]), "目性")}="公司收入",2,1)))'; F['zx'] = f'=IF({c["dk"]}=2,0,{mt(c["账户"], jc("账户"))})'; F['ym'] = c.ym(f'{gk}<>2')
        F['车主'] = on(f'IF({gk}=2,{OWNER(c)},"")'); F['记到'] = on(f'IF({gk}<>2,"没有算",IF({c["dk"]}=2,"公司收入",IF({c["zx"]}>0,"代垫，已付","代垫，还没付")))'); dd = f'{c["dk"]}=1'
        return c.day() + [(f'{c["对象"]}=""', '"※没选车牌，不会算"')] + [(f'{ox}=0', f'"※{OBJ}没登记，不会算，请加到【基础资料】"'), (f'{gk}<>2', '"※不是挂靠车，不会算（自有车的费用录【费用登记】）"'), no_own(c), (f'{c["项目"]}=""', '"※没选收费项目（先当代垫）"'), (f'{c["px"]}=0', '"※收费项目没登记（先当代垫），请加到【基础资料】"'), (f'{n("金额")}=0', '"※没填金额"')] + c.party() + [(f'AND({dd},{c["账户"]}="",{c["dx"]}=0)', '"※代垫的要选付款账户；还没付的，要选欠谁"')] + [(f'AND({dd},{a})', b) for a, b in c.acct()] + [(f'AND({c["dk"]}=2,{c["账户"]}<>"")', '"△公司收入不用选账户；车主交钱来录【资金流水】"'), gone(c)]
    F['zx'] = '=' + mt(c['账户'], jc('账户')); F['lx'] = '=' + mt(c['线路'], jc('线路')); F['ym'] = c.ym(); L = lambda k: at(m1(lx), k); day = c['日期']
    F['sx'] = f'=IF({gk}<>1,0,IF({c["司机"]}<>"",{mt(c["司机"], jc("员工"))},IF({ox}=0,0,{mt(at(m1(ox), "车司机"), jc("员工"))})))'; ut = lambda x, els: chain([(f'{x}="{u}"', str(i)) for i, u in enumerate(UNITS_, 1)], els)
    jl = f'IF({lx}=0,1,{ut(L("线计"), "1")})'; F['js'] = f'=IF({c["有"]}=0,0,{ut(c["计价"], jl)})'; ton = f'IF({{0}}<>"",N({{0}}),N({{1}}))'; F['dn'] = f'=IF({c["有"]}=0,0,IF({pm("计吨")}="装货吨数",{ton.format(c["装吨"], c["卸吨"])},{ton.format(c["卸吨"], c["装吨"])}))'
    F['km'] = f'=IF({c["有"]}=0,0,IF({c["公里"]}<>"",{n("公里")},IF({lx}=0,0,N({L("线里")}))))'; F['sl'] = f'=IF({js}=0,0,CHOOSE({js},{c["dn"]},1,{c["km"]}))'; F['运价'] = on(f'IF({c["单价"]}<>"",{n("单价")},IF({lx}=0,0,{std("运价", lx, day, L("线价"))}))')
    F['运费'] = on(f'ROUND({c["sl"]}*{n("运价")},2)'); F['应收'] = on(f'ROUND({n("运费")}+{n("另加")}-{n("磅扣")},2)'); own = lambda f: on(f'IF({gk}<>2,0,ROUND({f},2))')
    F['服务'] = own(f'{n("应收")}*{std("服务费率", ox, day, at(m1(ox), "服率"))}'); F['税点'] = own(f'{n("应收")}*{std("税点", ox, day, at(m1(ox), "税率"))}'); F['归主'] = own(f'{n("应收")}-{n("服务")}-{n("税点")}')
    F['tq'] = f'=IF(OR({sx}=0,{lx}=0),0,{std("每趟提成", lx, day, L("线提"))})'; F['提成'] = on(f'IF({sx}=0,0,ROUND(IF({c["改提"]}<>"",{n("改提")},IF({c["tq"]}>0,{c["tq"]},{n("应收")}*{std("提成比例", sx, day, at(m1(sx), "提率"))})),2))')
    F['现收'] = f'=IF(OR({c["有"]}=0,{c["zx"]}=0),0,{n("应收")})'; sh_ = f'{n("装吨")}-{n("卸吨")}'; both = f'{n("装吨")}>0,{n("卸吨")}>0'
    return c.day() + [(f'{c["对象"]}=""', '"※没选车牌（先算自有车、公共的）"')] + c.obj() + [no_own(c)] + c.party(t='客户') + [(f'AND({c["账户"]}="",{c["dx"]}=0)', '"※没选收款账户，就要选哪个客户欠"')] + c.acct() + [(f'AND({js}=1,{c["dn"]}=0)', '"※按吨计价，没填吨数"'), (f'AND({js}=3,{c["km"]}=0)', '"※按公里计价，没填公里"'), (f'{n("运价")}=0', '"※没有单价：这里填，或在【基础资料】线路运价登记"'), (f'AND({c["线路"]}<>"",{lx}=0)', '"△线路没登记：公里、提成带不出来"'),
        (f'AND({gk}=1,{c["司机"]}<>"",{sx}=0)', '"※司机没登记，提成没算，请加到【基础资料】员工"'), (f'AND({gk}=2,{c["改提"]}<>"")', '"※挂靠车的司机是车主付的，不算提成"'), (f'AND({gk}=1,{sx}=0)', '"△没有司机，提成算不出来"'), (f'IF({c["单号"]}="",FALSE,MATCH({c["单号"]},{c.up("单号")},0)<ROWS({c.up("单号")}))', '"△运单号跟上面的重复了"'), gone(c),
        (f'AND({both},{sh_}<-0.01*{n("装吨")})', '"△卸货比装货多，对一下吨数"'), (f'AND({both},{sh_}>0.005*{n("装吨")},{c["磅扣"]}="")', f'"△磅差 "&TEXT({sh_},"0.##")&" 吨：要扣款就填，不扣填 0"'), (f'{n("应收")}<0', '"△运费是负数"')]


def wage_auto(c):
    s = lambda k: span(YD, k); return f'IF({c["wx"]}=0,0,SUMIFS({s("提成")},{s("sx")},{c["wx"]},{s("ym")},{c.n("月份")}))'


def patch(sh, c, F, Z):
    """标准表里跟挂靠、标准变动有关的地方"""
    n = c.n; gk = c['gk'] if c.has('gk') else ''; is_gk = f'IF({c["ox"]}=0,FALSE,{at(m1(c["ox"]), "性质")}="挂靠")' if c.has('ox') else ''
    if sh == FY:
        car_(c, F); F['记到'] = c.on(f'IF({gk}=2,"从车主扣："&{OWNER(c)},"公司成本、费用")'); return Z[:-1] + Z[-1:] + [no_own(c), gone(c), (f'AND({n("量")}<>0,{c["ox"]}=0)', '"△填了加油量，没选车牌，算不到油耗"')]
    if sh == ZJ:                                                    # 挂靠车的费用：自动改记车主往来，单位自动用车主
        F['g0'] = F['gm']; car_(c, F); g0 = c['g0']; F['gm'] = f'=IF(AND({gk}=2,{g0}>=31,{g0}<>{XFER},' + ','.join(f'{g0}<>{k}' for k in sorted(INC)) + f'),{OWN},{g0})'; F['dx'] = f'=IF({c["gm"]}<>{g0},{c["cz"]},{mt(c["单位"], jc("单位"))})'; own = SIDES[3]['pos']
        Z = [(a, b) for a, b in Z if own not in b]; k = next(i for i, (a, b) in enumerate(Z) if '没登记，请加到' in b and OBJ in b)
        return Z[:k] + [(f'AND({g0}={OWN},{c["dx"]}=0)', '"※付车主、车主交钱，要在「客户／供应商」那一栏选车主"'), (f'AND({c["gm"]}={OWN},{c["dx"]}=0)', '"※这辆挂靠车没选车主，扣不到他账上"')] + Z[k:] + [(f'AND({c["gm"]}={OWN},{g0}<>{OWN})', f'"挂靠车的费用，从车主账里扣："&{OWNER(c)}'), (f'AND({g0}={OWN},{gk}=2,{c["dx"]}<>{c["cz"]})', '"△这辆车不是这个车主的，对一下"'), (f'AND({g0}={OWN},{gk}=1,{c["ox"]}>0)', '"△选的是自有车，车主往来要选挂靠车牌（或空着）"')]
    if sh == GZ:                                                    # 底薪、社保：档案的标准以后可以变
        w, d = c['wx'], c['日期']; g = lambda kind, k: f'IF({w}=0,0,{std(kind, w, d, at(m1(w), k))})'
        F['底'] = c.on(f'IF({c["改底"]}<>"",{n("改底")},{g("底薪", "底薪")})'); F['个'] = f'=IF({c["有"]}=0,0,IF({c["个社"]}<>"",{n("个社")},{g("个人社保", "员个社")}))'; F['公'] = f'=IF({c["有"]}=0,0,IF({c["公社"]}<>"",{n("公社")},{g("公司社保", "员公社")}))'; return Z + [(is_gk, '"△挂靠车的司机工资不该公司出：代发的录【挂靠收费】"')]
    if sh == GD:
        return Z + [(is_gk, '"△挂靠车不是公司的资产，不该在这里"')]


def checks():
    """基础资料自己几块的核对"""
    has = lambda k, rng: lambda q: f'IFERROR(MATCH({q(k)},{jc(rng)},0),0)=0'; blk = lambda q: f'COUNTA({q("变目")}:{q("变值")})=0'
    grp = lambda q: chain([(f'{q("变目")}="{x[0]}"', str(i)) for i, x in enumerate(CHG, 1)], '0'); ix = lambda q: f'IF(OR({q("变目")}="运价",{q("变目")}="每趟提成"),{mt(q("变名"), jc("线路"))},IF(OR({q("变目")}="管理费",{q("变目")}="服务费率",{q("变目")}="税点"),{mt(q("变名"), jc("对象"))},{mt(q("变名"), jc("员工"))}))'
    return {'象核': ('对象', [(lambda q: f'{q("性质")}=""', '"※没选自有还是挂靠（先当自有）"'), (lambda q: f'{q("动力")}=""', '"△没选动力，油电对比算不进去"'), (lambda q: f'AND({q("性质")}="挂靠",{q("车主")}="")', '"※挂靠车要选车主"'), (lambda q: f'AND({q("性质")}="挂靠",{has("车主", "单位")(q)})', '"※车主没登记，请加到左边的单位"'), (lambda q: f'AND({q("性质")}="自有",OR({q("车主")}<>"",N({q("管费")})<>0))', '"△自有车不用填车主、管理费"'),
                (lambda q: f'AND({q("车司机")}<>"",{has("车司机", "员工")(q)},{q("性质")}<>"挂靠")', '"△司机没登记在员工那一块"'), (lambda q: f'OR(N({q("服率")})>=1,N({q("税率")})>=1)', '"※比例要填 2% 这样"'), (lambda q: f'AND(N({q("停用")})>0,N({q("停用")})<N({q("挂起")}))', '"※退出日期早于挂靠开始日期"')]),
            '线核': ('线路', [(lambda q: f'AND({q("线计")}="公里",N({q("线里")})=0)', '"△按公里计价，没填公里"'), (lambda q: f'N({q("线价")})=0', '"△没填运价，运单上要自己填"')]), '目核': ('费目', [(lambda q: f'{q("目性")}=""', '"※没选怎么算（先当代垫）"')]),
            '变键': lambda q: f'IF({blk(q)},"",IF(OR({grp(q)}=0,NOT(ISNUMBER({q("变日")})),NOT(ISNUMBER({q("变值")}))),-ROW(),IF({ix(q)}=0,-ROW(),({grp(q)}*10^4+{ix(q)})*10^5+INT(N({q("变日")})))))',
            '变核': lambda q: chain([(blk(q), '""'), (f'{q("变目")}=""', '"※没选改什么"'), (f'{ix(q)}=0', '"※名称没登记（线路、车牌、姓名要一样）"'), (f'NOT(ISNUMBER({q("变日")}))', '"※没填从哪天起"'), (f'NOT(ISNUMBER({q("变值")}))', '"※没填改成多少"'), (f'AND(OR({",".join(q("变目") + "=" + Q_ + p + Q_ for p in PCTS)}),N({q("变值")})>=1)', '"※比例要填 6% 这样"'), (f'COUNTIF({jc("变键").split("!")[1]},{q("变键")})>1', '"※同一天改了两次"')])}


_SORT = kit_e.in_order


def in_order(c, F, i, no, key, **vals):
    """排好的那几栏只排有付款账户的行（第 3 行先数好有几行），运单几千行也不卡"""
    _SORT(c, F, i, no, key, **vals); q = f'排序{i}'; n = f'COUNT({c.up(f"排键{i}")})'; F[q] = f'=IF({n}>${C[c.sh][q]}$3,9E+15,{F[q][1:]})'


kit_e.in_order = in_order


def entry_extra(wb):
    for sh in LEDGERS:
        for k in C[sh]:
            if k[:2] == '排序':
                wb[sh][f'{C[sh][k]}3'].value = f'=COUNTIF({span(sh, "排键" + k[2:])},"<9E+15")'
    for q in wb['使用说明']['C']:
        if q.value and '余额、序号、库存' in str(q.value):
            q.value = q.value.replace('余额、序号、库存', '余额、序号')
    ws = wb[FL]; ws['A2'].value = ws['A2'].value.replace('资金、库存、折旧都是自动的', '运费、资金、工资、折旧都是自动的'); ws = wb[QC]; X = ocols(); c = X['车主']; ws[f'{c}4'].value = '车主期初\n(欠他填正数\n他欠填负数)'; ws.column_dimensions[c].width = max(15, ws.column_dimensions[c].width or 0); ws.row_dimensions[4].height = 46


def guide(g):
    s, w = g.sec, g.row
    s('车辆、线路、标准（在【基础资料】）')
    w('车辆', '自有、挂靠都在这里', '一辆车一行：车牌、自有还是挂靠、油车还是电车。自有车填司机。挂靠车选车主（先在左边单位那一块登记，类型选「车主」），填每月管理费、服务费 %、税点 %。四个到期日填了，报表本【到期提醒】会提醒。挂车单独挂靠的也当一辆车登记，动力选「无（挂车）」。')
    w('线路运价', '常跑的线路', '线路名称、运价、来回公里、每趟提成。登记了，录运单时选线路就自动带。公里用来算百公里油耗、电耗。')
    w('标准变动', '涨价、调薪以后', '运价、管理费、服务费率、税点、底薪、提成变了，不要改档案（改了以前的也会跟着变），在「标准变动」加一行：改什么、哪辆车或哪个人、从哪天起、改成多少。管理费月中改的，那个月整月照新的。')
    s('运单、挂靠车')
    w(YD, '一车一趟一行', '选车牌、客户、线路，填吨数。自有车的运费是公司收入，司机提成自动算，工资表自动带。挂靠车的运费是替车主收的，自动扣服务费、税点，剩下的欠车主。压车费、装卸费填「另加」，磅差要扣的填「磅差扣款」。')
    w('', '司机收的现金', '先选账户「司机代收」；司机交回来时，在【资金流水】录一行内部转账。车主自己收走的，也选「司机代收」，再录一行「付挂靠车主运费」从「司机代收」付出去。')
    w('挂靠管理费', '不用录', '按车辆档案每个月自动出，从挂靠开始那个月收到退出那个月，月中的也算整月。要减免或补收，在【挂靠收费】录一行。')
    w(GS, '代缴、代垫、罚款', '选挂靠车牌、收费项目。「代垫」是公司替车主付的；「公司收入」是公司自己赚的（在【基础资料】收费项目那一块改）。')
    w('外请车', '临时找外面的车', '在车辆登记一辆叫「外请车」的，性质选自有。运单选它，付给外请车的运费录【费用登记】「外请车运费」，也选它，【单车利润】就看得到外请车赚多少。')
    s('油卡、ETC、充电卡')
    w('当资金账户用', '充值', '在【资金流水】录一行，账户选银行，填支出，类别选「油卡、ETC、充电卡充值」，再选转到哪张卡。充值不是费用。')
    w('', '刷卡消费', '在【费用登记】录：加油费、过路费，选车牌，付款账户选那张卡。每月从油卡、ETC 网站导出消费明细，照车牌整批贴进来就行。ETC 是先用后付的（记账卡），账户空着、选欠谁。')


def _first(g):
    s, w = g.sec, g.row; s('每天、每月做什么')
    w('每天', '① 录运单', f'【{YD}】一车一趟一行：车牌、客户、线路、吨数。当场收钱的选账户。')
    w('', '② 录花的钱', f'加油、充电、过路费、修车录【{FY}】，选车牌；挂靠车的自动从车主账里扣。替车主交保险、年检、罚款录【{GS}】。')
    w('', '③ 收钱付钱', f'收客户运费、付车主、充油卡录【{ZJ}】。')
    w('月底', '④ 做工资、对账', f'【{GZ}】填月份、姓名，提成自动带。各表「核对」栏没有 ※ 就行，存盘、关掉。')
    w('', '⑤ 看报表', f'打开报表本点「更新」，首页选月份：【单车利润】看每辆车赚多少，【挂靠车台账】看欠车主多少，【车主对账单】打印给车主签字，再付钱。')
    w('', '⑥ 看到期', '【到期提醒】看下个月哪些车要买保险、年检。')


_ga = kit_e.guide_all
kit_e.guide_all = lambda g, b: (_first(g), _ga(g, b))               # 「每天、每月做什么」放第一段


# ==================== 报表本：取数、入账 ====================
def bases(bk):
    unit = lambda s, at, r: f'IF(${at["车_性"]}{r}<>2,0,IF({s}="",0,IFERROR(MATCH(TRIM({s}&""),单位表,0),0)))'
    return [('车_性', '性质', lambda s, at, r: f'IF({s}="挂靠",2,1)'), ('车_动', '动力', 't'), ('车_型', '车型', 't'), ('车_挂', '挂车', 't'), ('车_机', '车司机', 't'), ('车_主', '车主', 't'), ('车_序', '车主', unit), ('车_费', '管费', 'n'), ('车_起', '挂起', 'n'), ('车_停', '停用', 'n'), ('车_险', '险到', 'n'), ('车_检', '检到', 'n'), ('车_营', '营到', 'n'), ('车_靠', '靠到', 'n'),
            ('线_名', '线路', 't'), ('变_键', '变键', 'n'), ('变_值', '变值', 'n'), ('费_目', '费目', 't')]


def cols_of(bk, pre):
    """那张取数表每个名称在哪一栏"""
    return {n[len(pre) + 1:]: re.search(r'\$([A-Z]+)\$', d.attr_text).group(1) for n, d in bk.wb.defined_names.items() if n.startswith(pre + '_') and n != '费_目'}


def addcol(bk, sheet, pre, key, title, f):
    """标准取数表后面自己加一栏公式 f(v, r)"""
    ws, L = bk.wb[sheet], cols_of(bk, pre); c = CL(ws.max_column + 1); head(ws, f'{c}4', title); last = 4 + bk.caps[{v: k for k, v in PRE.items()}[pre]]
    for r in range(5, last + 1):
        ws[f'{c}{r}'].value = '=' + f({k: f'${x}{r}' for k, x in L.items()}, r)
    bk.name(f'{pre}_{key}', f'{sheet}!${c}$5:INDEX({sheet}!${c}$5:${c}${BOUND + 4},MAX(1,{sheet}!$B$1))')


def col_cd(*ks):
    """【车主对账单】要不要列这一行"""
    return ('cd', '车主对账单', 'f', lambda v, r: 'IF(OR(' + ','.join(f'{v[x]}=主_键' for x in ks) + f'),IF(AND(主_键>0,{v["ym"]}>{OPEN},{v["rq"]}>=主_起,{v["rq"]}<=主_止),{v["rq"]}*10^5+{RW},0),0)')


OK5 = lambda v: f'OR({v["ym"]}=0,{v["gk"]}<>2)'                      # 不是挂靠车
AK3 = lambda on: ('a3', '车主键', 'f', lambda v, r: f'IF({on(v)},0,{PKEY(3, v["cz"])})')


def more(bk):
    f, z = 'f', 'z'
    return {FY: [('gk', '挂靠', z, 'gk'), ('cz', '车主序', z, 'cz'), ('lg', '加油量', z, '量'), ('c2', '记到的科目', f, lambda v, r: f'IF({v["gk"]}=2,{OWN},{v["cm"]})'), AK3(OK5), col_dz('a3', k='z3'), col_cd('a3')], ZJ: [('g0', '录的归码', z, 'g0'), col_cd('ak')]}


def fees(bk):
    """_管理费：每辆挂靠车每个月一行，自动排出来（左边）；右边是每辆车从哪个月收到哪个月（到看的那个月，或录入本最后一笔那个月，取晚的：对账单的日期可以选到看的那个月以后）"""
    S = '_管理费'; ws = bk.hidden(S, '算到第几行'); IX = lambda d: f'(YEAR({d})*12+MONTH({d}))'; a, z = 5, 4 + N_OB
    for x, v in dict(A2='一共要几行', A3='铺了几行', B1='=MIN($B$2,$B$3)', B2=f'=SUM($V$5:$V${z})', B3=f'=COUNT($A$5:$A${BOUND + 4})', D1='挂靠管理费：自动按车辆档案每个月出一行，不要在这里填东西。快满时：选最后一整行复制，往下粘贴几千行。').items():
        ws[x].value = v
    K = dict(n='A', ym='B', rq='C', ox='D', k='E', m='F', je='G', cz='H', k5='I', sr='J', a3='K', fj='L', dz='M', cd='N')
    for k, t in zip(K.values(), ('第几行', '年月', '日期', '车辆序', '标准变动', '月序', '管理费', '车主序', '应付车主码', '收入码', '车主键', '减少', '对账', '车主对账单')):
        head(ws, f'{k}4', t)
    for k, t in zip('STUVWX', ('车辆序', '从哪个月', '到哪个月', '几个月', '前面几行', '有没有管理费')):
        head(ws, f'{k}4', t)
    for i in range(1, N_OB + 1):
        r = 4 + i; ws[f'S{r}'].value = i; ws[f'X{r}'].value = f'=IF(INDEX(车_性,S{r})<>2,0,IF(INDEX(对象表,S{r})="",0,IF(INDEX(车_费,S{r})<>0,1,IF(COUNTIFS(变_键,">="&({KD["管理费"]}*10^4+S{r})*10^5,变_键,"<"&({KD["管理费"]}*10^4+S{r}+1)*10^5)>0,1,0))))'
        ws[f'T{r}'].value = f'=IF(X{r}=0,0,MAX({IX("启用日")},IF(INDEX(车_起,S{r})>0,{IX(f"INDEX(车_起,S{r})")},0)))'; ws[f'U{r}'].value = f'=IF(OR(X{r}=0,末录日<=启用日),0,MIN(MAX(年度*12+看月,{IX("末录日")}),IF(INDEX(车_停,S{r})>0,{IX(f"INDEX(车_停,S{r})")},10^6)))'; ws[f'V{r}'].value = f'=IF(X{r}=0,0,MAX(0,U{r}-T{r}+1))'; ws[f'W{r}'].value = f'=N(W{r - 1})+N(V{r - 1})' if i > 1 else 0
    for r in range(5, 5 + N_GL):
        v = {k: f'${c}{r}' for k, c in K.items()}; o = v['ox']; on = lambda f, z='0': f'=IF({o}=0,{z},{f})'; k0 = f'(({KD["管理费"]}*10^4+{o})*10^5)'
        F = dict(n='=ROW()-4', ox=f'=IF({v["n"]}>$B$2,0,MATCH({v["n"]}-1,$W$5:$W${z},1))', m=on(f'INDEX($T$5:$T${z},{o})+{v["n"]}-1-INDEX($W$5:$W${z},{o})'), ym=on(f'INT(({v["m"]}-1)/12)*100+MOD({v["m"]}-1,12)+1'), rq=on(f'DATE(INT({v["ym"]}/100),MOD({v["ym"]},100)+1,0)'), k=on(f'_xlfn.MAXIFS(变_键,变_键,">="&{k0},变_键,"<="&({k0}+{v["rq"]}))'),
                 je=on(f'ROUND(IF({v["k"]}=0,INDEX(车_费,{o}),INDEX(变_值,MATCH({v["k"]},变_键,0))),2)'), cz=on(f'INDEX(车_序,{o})'), k5=on(str(OWN)), sr=on(str(S_FEE)), a3=on(PKEY(3, v['cz'])), fj=f'=-{v["je"]}', dz='=' + col_dz('a3')[3](v, r), cd='=' + col_cd('a3')[3](v, r))
        for k, f in F.items():
            ws[f'{K[k]}{r}'].value = f
    for k, c in K.items():
        k == 'n' or bk.name(f'管_{k}', f'{S}!${c}$5:INDEX({S}!${c}$5:${c}${BOUND + 4},MAX(1,{S}!$B$1))')


OWNER_ = lambda p, c='cz': lambda j: f'IF(INDEX({p}_{c},{j})=0,"没登记的单位",INDEX(单位表,{m1(f"INDEX({p}_{c},{j})")}))'
CAR = lambda p: lambda j: f'IF(INDEX({p}_ox,{j})=0,"",INDEX(对象表,{m1(f"INDEX({p}_ox,{j})")}))'
LINE = lambda j: f'IF(INDEX(运_lx,{j})=0,"",INDEX(线_名,{m1(f"INDEX(运_lx,{j})")})&" ")&INDEX(运_hw,{j})'
FEEN = lambda j: f'IF(INDEX(挂_px,{j})=0,"代垫",INDEX(费_目,{m1(f"INDEX(挂_px,{j})")}))&" "&INDEX(挂_zy,{j})'


def core(bk, caps):
    kit_v.OBJV = OBJV; n, z, f, t = 'n', 'z', 'f', 't'; I = lambda p, k: lambda j: f'INDEX({p}_{k},{j})'
    # 运单：k5 挂靠的、sr 收入码、cs 贷应付车主、kc 借应付车主（服务费、税点）、gz 归车主
    m0 = lambda k, code: lambda v, r: f'IF({v[k]}=0,0,{code})'
    mirror(bk, '取_运单', '运', YD, caps[YD], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('ox', '车辆序', z, 'ox'), ('gk', '挂靠', z, 'gk'), ('cz', '车主序', z, 'cz'), ('dx', '客户序', z, 'dx'), ('zx', '账户序', z, 'zx'), ('lx', '线路序', z, 'lx'), ('hw', '货物', t, '货物'), ('dh', '运单号', t, '单号'), ('dn', '吨数', z, 'dn'), ('sl', '计费数量', z, 'sl'), ('gl', '公里', z, 'km'), ('dj', '单价', z, '运价'), ('yf', '应收运费', z, '应收'), ('fw', '服务费', z, '服务'), ('sd', '税点', z, '税点'), ('gz', '归车主', z, '归主'), ('tc', '提成', z, '提成'),
        ('k5', '应付车主码', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["gk"]}<>2),0,{OWN})'), ('sr', '收入码', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["k5"]}=0,{S_OWN},IF({GKF},{S_GK},0)))'), ('ff', '服务费码', f, lambda v, r: f'IF({v["k5"]}=0,0,IF({GKF},0,{S_FEE}))'), ('f4', '税点码', f, m0('ff', S_TAX)), ('ck', '归车主的成本码', f, lambda v, r: f'IF({v["k5"]}=0,0,IF({GKF},{C_GK},0))'), ('cs', '贷应付车主', f, lambda v, r: f'IF({v["k5"]}=0,0,IF({v["ck"]}>0,{v["gz"]},{v["yf"]}))'), ('kf', '扣服务费税点', f, lambda v, r: f'ROUND({v["fw"]}+{v["sd"]},2)'), ('kc', '借应付车主', f, lambda v, r: f'IF({v["ff"]}=0,0,{v["kf"]})'),
        ('tk', '提成费用码', f, m0('tc', C_DRV)), ('t5', '应付提成码', f, m0('tc', TCQ)), col_zk(), ('yk', '应收码', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["zx"]}>0),0,{AR})'), col_ak(1), AK3(lambda v: f'{v["k5"]}=0'), col_zd(), col_dz('ak'), col_dz('a3', k='z3'), col_cd('a3')])
    bk.ox |= {'运', '管'}; bk.gl += [('运', 'sr', 'yf', -1, {S_OWN, S_GK}), ('运', 'yk', 'yf', 1, {AR}), ('运', 'zk', 'yf', 1, set(CASHES)), ('运', 'k5', 'cs', -1, {OWN}), ('运', 'k5', 'kc', 1, {OWN}), ('运', 'ff', 'fw', -1, {S_FEE}), ('运', 'f4', 'sd', -1, {S_TAX}), ('运', 'ck', 'gz', 1, {C_GK}), ('运', 'tk', 'tc', 1, {C_DRV}), ('运', 't5', 'tc', -1, {TCQ})]
    # 挂靠收费
    mirror(bk, '取_挂靠收费', '挂', GS, caps[GS], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('ox', '车辆序', z, 'ox'), ('cz', '车主序', z, 'cz'), ('px', '项目序', z, 'px'), ('dk', '代垫1收入2', z, 'dk'), ('dx', '单位序', z, 'dx'), ('zx', '账户序', z, 'zx'), ('je', '金额', z, '金额'), ('zy', '摘要', t, '摘要'), col_zk(), ('k5', '应付车主码', f, m0('ym', OWN)), ('kk', '对方科目', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["dk"]}=2,{S_FEE},IF({v["zx"]}>0,{v["zk"]},{AP})))'), ('fj', '付出去', f, lambda v, r: f'-{v["je"]}'), ('iv', '要收票', f, lambda v, r: f'IF(AND({v["dk"]}=1,{v["dx"]}>0),1,0)'),
        col_ak(2, on='{dk}=2,{zx}>0'), AK3(lambda v: f'{v["ym"]}=0'), col_zd(), col_dz('ak'), col_dz('a3', k='z3'), col_cd('a3'), col_pz()])
    bk.ox.add('挂'); bk.gl += [('挂', 'k5', 'je', 1, {OWN}), ('挂', 'kk', 'je', -1, {S_FEE, AP} | set(CASHES))]
    # 管理费
    fees(bk); bk.gl += [('管', 'k5', 'je', 1, {OWN}), ('管', 'sr', 'je', -1, {S_FEE})]
    # 费用登记选了挂靠车的：不进成本，从车主账里扣
    k = next(i for i, x in enumerate(bk.gl) if x[:3] == ('费', 'cm', 'je')); bk.gl[k] = ('费', 'c2', 'je', 1, bk.gl[k][4] | {OWN}); v = next(x for x in bk.vsrc if x['p'] == '费'); v['d'] = (I('费', 'c2'), lambda j: f'IF(INDEX(费_gk,{j})=2,{OWNER_("费")(j)},{bk.objn("费")(j)})')
    # 工资：运单提成已经在运单计提过，这里转走，剩下的才算新的成本
    addcol(bk, '取_工资', '薪', 'zn', '不含提成的成本', lambda v, r: f'ROUND({v["zc"]}-{v["zt"]},2)'); addcol(bk, '取_工资', '薪', 'zk', '应付提成码', lambda v, r: f'IF({v["ym"]}=0,0,{TCQ})')
    k = next(i for i, x in enumerate(bk.gl) if x[:3] == ('薪', 'gk', 'zc')); bk.gl[k] = ('薪', 'gk', 'zn', 1, bk.gl[k][4]); bk.gl.append(('薪', 'zk', 'zt', 1, {TCQ})); addcol(bk, '取_分录', '分', 'cd', '车主对账单', lambda v, r: col_cd('aj', 'ad')[3](v, r))
    # 往来、账户、发票
    bk.pty[1].append(('运', 'ak', 'yf', 1, '增')); bk.pty[2].append(('挂', 'ak', 'je', 1, '增')); bk.pty[3] += [('运', 'a3', 'gz', 1, '增'), ('管', 'a3', 'je', -1, '增'), ('挂', 'a3', 'je', -1, '增'), ('费', 'a3', 'je', -1, '增')]
    bk.biz += [('运', 'yf', '当场收的运费'), ('挂', 'fj', OUT_N, '支')]; bk.inv[1].append(('运', 'yf', 'dx')); bk.inv[2].append(('挂', 'je', 'dx', 'iv'))
    bk.mx += [dict(p='运', k='运_zd', cat=lambda j: '"当场收的运费"', zy=lambda j: f'{CAR("运")(j)}&" "&{LINE(j)}', who=bk.unit('运', no='""'), up='yf'), dict(p='挂', k='挂_zd', cat=lambda j: '"代垫挂靠车"', zy=lambda j: f'{CAR("挂")(j)}&" "&{FEEN(j)}', who=bk.unit('挂', no='""'), dn='je')]
    # 凭证
    v = next(x for x in bk.vsrc if x['p'] == '资'); old = v['c'][1]; v['c'] = (v['c'][0], lambda j: f'IF(AND(INDEX(资_gm,{j})={OWN},INDEX(资_dx,{j})>0),INDEX(单位表,{m1(f"INDEX(资_dx,{j})")}),{old(j)})')
    bk.vsrc.append(dict(p='挂', sheet=GS, am='je', zy=lambda j: f'{CAR("挂")(j)}&" "&{FEEN(j)}', d=(lambda j: str(OWN), OWNER_('挂')), c=(I('挂', 'kk'), lambda j: f'IF(INDEX(挂_dk,{j})=2,"",IF(INDEX(挂_zx,{j})>0,INDEX(账户表,{m1(f"INDEX(挂_zx,{j})")}),{bk.unit("挂")(j)}))')))
    bk.sums += [('本月运费（自有车算收入，挂靠车代收）', [('单位', '运', 'ak', 'yf', 1, 1), ('账户', '运', 'zx', 'yf', 1), ('码', '运', 'ck', 'gz', 1, {C_GK}), ('码', '运', 'sr', 'yf', -1, {S_OWN, S_GK}), ('单位', '运', 'a3', 'cs', -1, 3)]), ('扣挂靠车的服务费、税点', [('单位', '运', 'a3', 'kc', 1, 3), ('码', '运', 'ff', 'fw', -1, {S_FEE}), ('码', '运', 'f4', 'sd', -1, {S_TAX})]),
                ('本月挂靠管理费', [('单位', '管', 'a3', 'je', 1, 3), ('码', '管', 'sr', 'je', -1, {S_FEE})]), ('计提司机提成', [('码', '运', 'tk', 'tc', 1, {C_DRV}), ('码', '运', 't5', 'tc', -1, {TCQ})])]
    # 对账单：客户看车牌、吨数、单价；车主那一边也列得出来（扣的是红字）
    bk.dz_mid = [('车牌', 'cp', None, 'center', 13), ('数量', 'sl', QTY, 'right', 11), ('单价', 'dj', '#,##0.00##;[Red]-#,##0.00##;""', 'right', 11)]
    for x in bk.dz:
        x['p'] in bk.ox and x.setdefault('cp', CAR(x['p']))
    bk.dz += [dict(p='运', up='yf', zy=LINE, cp=CAR('运'), sl=I('运', 'sl'), dj=I('运', 'dj'), bz=I('运', 'dh')), dict(p='运', k='运_z3', up='gz', zy=LINE, cp=CAR('运'), sl=I('运', 'sl'), dj=I('运', 'dj'), bz='"扣了服务费、税点"'), dict(p='管', up='fj', zy=lambda j: f'MOD(INDEX(管_ym,{j}),100)&"月管理费"', cp=CAR('管')), dict(p='挂', up='je', zy=FEEN, cp=CAR('挂')), dict(p='挂', k='挂_z3', up='fj', zy=FEEN, cp=CAR('挂')), dict(p='费', k='费_z3', up='fj', zy=next(x['zy'] for x in bk.dz if x['p'] == '费'), cp=CAR('费'))]
    # 每辆车：趟数、公里、加油量（给【单车利润】）
    bk.obj_more = [('趟数', lambda i, cd: f'COUNTIFS(运_ox,{i},{cd("运")})', CNT, lambda cd: f'COUNTIFS({cd("运")})'), ('公里', lambda i, cd: f'SUMIFS(运_gl,运_ox,{i},{cd("运")})', '#,##0', lambda cd: f'SUMIFS(运_gl,{cd("运")})'), ('加油、充电量', lambda i, cd: f'SUMIFS(费_lg,费_ox,{i},{cd("费")})', '#,##0', lambda cd: f'SUMIFS(费_lg,{cd("费")})')]


_ss = pz.std_sums
def _sums(bk):
    """计提工资那一张：提成部分从「应付司机提成」转"""
    return [(t, L) if '工资' not in t else (t, [('码', '薪', 'gk', 'zn', 1, set(YT_YG.values()) | {C_ADM}), ('码', '薪', 'zk', 'zt', 1, {TCQ})] + L[1:]) for t, L in _ss(bk)]
pz.std_sums = _sums


# ==================== 报表本：自己的五张表 ====================
FULL = lambda bk, c, m: f'IF(看月=1,0,INDEX(_账!$E${bk.pos[c]}:$P${bk.pos[c]},MAX(1,看月-1)))' if m == 'P' else gd(bk, c, m)
DUE = [('保险', '险'), ('年检', '检'), ('营运证', '营'), ('挂靠合同', '靠')]


def by_car(bk):
    """_车辆损益（隐藏）里每辆车那几栏：码 → 范围（第 i 格＝第 i 辆车）"""
    O = bk.objrow; ks = REV + COST + [C_SELL, C_ADM] + [k for k in PLC if k not in REV + COST + [C_SELL, C_ADM]] + ['趟', '里', '量']; c0 = max(16, 2 + len(O['at'])) + 5; return {k: f'{OBJV}!${CL(c0 + i)}${O["a"]}:${CL(c0 + i)}${O["end"]}' for i, k in enumerate(ks)}


GRP = [('收', REV), ('油', [C_OIL, C_EL]), ('路', [C_ROAD]), ('修', [C_FIX]), ('司', [C_DRV]), ('保', [C_INS]), ('折', [C_DEP])]; _used = {k for _, L in GRP for k in L}; GRP.append(('他', [k for k in PLC if k not in _used]))
sg = lambda t, k: '-' if t == '他' and k in INC else '+'
COLS = [('趟', '趟数', CNT), ('里', '公里', '#,##0;[Red]-#,##0;"-"'), ('收', '收入', MON), ('油', '油费、气费\n充电费', MON), ('路', '过路费', MON), ('修', '维修、轮胎', MON), ('司', '司机工资\n提成', MON), ('保', '保险、年检', MON), ('折', '车辆折旧', MON), ('他', '其他\n(减其他收入)', MON), ('利', '利润', MON)]
NUM2 = '#,##0.00;[Red]-#,##0.00;"-"'


def one_car(bk):
    n = N_OB; ws = sheet(bk.wb, '单车利润', '单车利润 · 每辆自有车赚多少、油车电车哪个划算', '收入、费用按录入本选的车牌算；司机提成照运单算到真正跑的那辆车。没选车牌的放「公共的」。挂靠车详细看【挂靠车台账】。', [6, 15, 17] + [14] * 15, '30561E'); O = bk.objrow; V = by_car(bk); lab(ws, 'A3', '期间'); choose(ws, 'B3', '本月', PERIOD)
    H = CL(21); hc = {k: CL(21 + i) for i, k in enumerate(['趟', '里', '量'] + [t for t, _ in GRP] + ['利', '键', '名'])}; r1, r2_, r3 = 5, 14, 34; a = r3 + 6; z = a + n - 1; R = {k: f'${c}${a}:${c}${z}' for k, c in hc.items()}
    for i in range(1, n + 1):                                       # 右边藏的：每辆车一行
        r = a + i - 1; ix = lambda k: f'INDEX({V[k]},{i})'
        for k in ('趟', '里', '量'):
            ws[f'{hc[k]}{r}'].value = f'={ix(k)}'
        for t, L in GRP:
            ws[f'{hc[t]}{r}'].value = '=ROUND(' + ''.join(sg(t, k) + ix(k) for k in L).lstrip('+') + ',2)'
        x = {k: f'${c}{r}' for k, c in hc.items()}; ws[f'{hc["利"]}{r}'].value = f'=ROUND({x["收"]}-' + '-'.join(x[t] for t, _ in GRP[1:]) + ',2)'
        ws[f'{hc["键"]}{r}'].value = f'=IF(OR(INDEX(车_性,{i})<>1,INDEX(对象表,{i})="",AND({x["趟"]}=0,{x["收"]}=0,{x["利"]}=0)),"",{x["利"]}-{i}/10^6)'; ws[f'{hc["名"]}{r}'].value = f'=IF({i}>COUNT({R["键"]}),0,MATCH(LARGE({R["键"]},{i}),{R["键"]},0))'
    hide(ws, *hc.values()); at = {k: CL(4 + i) for i, (k, *_) in enumerate(COLS)}; more_ = [('利润率', RATE, lambda x: f'IF({x("收")}=0,0,{x("利")}/{x("收")})'), ('每趟利润', MON, lambda x: f'IF({x("趟")}=0,0,ROUND({x("利")}/{x("趟")},2))'), ('每公里\n油电费', NUM2, lambda x: f'IF({x("里")}=0,0,ROUND({x("油")}/{x("里")},2))'), ('百公里\n油耗、电耗', NUM2, None)]; last = CL(3 + len(COLS) + len(more_)); st = Stamp(ws)
    def heads(r, A, C_):
        for c, t in [('A', A), ('B', None), ('C', C_)] + [(at[k], t) for k, t, _ in COLS] + [(CL(4 + len(COLS) + i), x[0]) for i, x in enumerate(more_)]:
            head(ws, f'{c}{r}', t, GREEN)
        ws.row_dimensions[r].height = 34
    def line(r, get, liang, kind=''):
        bg, col, bo = (SUB, CUR, True) if kind == 't' else (AUTO if kind == 'p' else None, None, False)
        for k, _, fm in COLS:
            st(r, CI(at[k]), '=' + get(k), (k, kind), fmt=fm, h='right', bg=bg, color=col, bold=bo or k == '利')
        for i, (t, fm, f) in enumerate(more_):
            x = lambda k: f'{at[k]}{r}'; st(r, 4 + len(COLS) + i, '=' + (f(x) if f else f'IF({x("里")}=0,0,ROUND({liang}/{x("里")}*100,2))'), (t, kind), fmt=fm, h='right', bg=bg, color=col, bold=bo)
    # 一、油车电车
    bar(ws, r1, 'A', last, f'="一、油车、电车对比（自有车，"&{SPAN("$B$3")}&"）"', GREEN); heads(r1 + 1, '动力', '几辆车'); ws.merge_cells(f'A{r1 + 1}:B{r1 + 1}'); cd = lambda i: f'车_性,1,车_动,{Q_}{POWER[i]}{Q_}'
    for i, p in enumerate(POWER):
        r = r1 + 2 + i; put(ws, f'A{r}', p, bold=True); join(ws, f'A{r}', f'B{r}'); num(ws, f'C{r}', f'=COUNTIFS({R["键"]},">-999999999999",{cd(i)})', CNT); line(r, lambda k: f'SUMIFS({R[k]},{cd(i)})', f'SUMIFS({R["量"]},{cd(i)})')
    r = r1 + 2 + len(POWER); lab(ws, f'A{r}', '自有车合计'); join(ws, f'A{r}', f'B{r}'); num(ws, f'C{r}', f'=COUNT({R["键"]})', CNT, True, SUB, CUR); line(r, lambda k: f'ROUND(SUMIFS({R[k]},车_性,1),2)', '0', 't'); ws[f'{last}{r}'].value = None; put(ws, f'D{r + 1}', '没填动力的车，只在合计里。百公里油耗＝加油、充电量 ÷ 运单公里 × 100，要录加油量和公里才有。', size=9, color='8B5E00', box=False)
    # 二、选一辆看十二个月
    r = r2_; bar(ws, r, 'A', last, '="二、选一辆车，看"&年度&"年每个月（自有、挂靠都可以选）"', GREEN); lab(ws, f'A{r + 1}', '车牌'); choose(ws, f'B{r + 1}', '=INDEX(选对象,1)', '选对象'); sel = f'$B${r + 1}'; ix, = aux(ws, CL(40), [('第几辆', PICK(sel, '对象表'))]); say(ws, f'C{r + 1}', f'=IF({ix}=0,"※ 请从下拉里选车牌",IF(INDEX(车_性,{ix})=2,"挂靠　车主："&INDEX(车_主,{ix}),"自有　司机："&INDEX(车_机,{ix}))&"　"&INDEX(车_动,{ix})&" "&INDEX(车_型,{ix})&"　"&INDEX(车_挂,{ix}))', color='30561E')
    for c, t in [('A', '项目'), ('B', None), ('C', '本年累计')] + [(CL(3 + m), f'{m}月') for m in range(1, 13)]:
        head(ws, f'{c}{r + 2}', t, GREEN)
    ws.merge_cells(f'A{r + 2}:B{r + 2}'); P = bk.objone; T = {'收': '一、营业收入', '利': '四、净利润'}; NM = lambda k: '　' + PLC[k]; at_ = {}
    ITEMS = [('趟数', '趟', CNT), ('公里', '里', '#,##0;[Red]-#,##0;"-"'), ('收入', '收', MON)] + [(PLC[k], k, MON) for k in (C_OIL, C_EL, C_ROAD, C_FIX, C_DRV, C_INS, C_DEP)] + [('其他（减其他收入）', '他', MON), ('利润', '利', MON), ('利润率', '率', RATE), ('每趟利润', '每', MON), ('加油、充电量', '量', '#,##0.##;[Red]-#,##0.##;"-"'), ('百公里油耗、电耗', '耗', NUM2)]
    for i, (t, k, fm) in enumerate(ITEMS):
        q = r + 3 + i; at_[k] = q; b = k in ('收', '利'); put(ws, f'A{q}', t, bold=b, bg=SUB if b else None); join(ws, f'A{q}', f'B{q}')
        for m in range(13):
            c, hcol = CL(3 + m), CL(2 + m); w = '年零+' + str(m); cdm = lambda p: AT(p, m) if m else IN_(p, '(年零+1)'); on = lambda f: f'=IF(OR({ix}=0,{m}>看月),0,{f})'; get = lambda key: f'{OBJV}!${hcol}${P[key]}'
            f = {'趟': lambda: on(f'COUNTIFS(运_ox,{ix},{cdm("运")})'), '里': lambda: on(f'SUMIFS(运_gl,运_ox,{ix},{cdm("运")})'), '量': lambda: on(f'SUMIFS(费_lg,费_ox,{ix},{cdm("费")})'), '他': lambda: f'=ROUND({c}{at_["收"]}-SUM({c}{at_[C_OIL]}:{c}{at_[C_DEP]})-{c}{q + 1},2)', '率': lambda: f'=IF({c}{at_["收"]}=0,0,{c}{at_["利"]}/{c}{at_["收"]})', '每': lambda: f'=IF({c}{at_["趟"]}=0,0,ROUND({c}{at_["利"]}/{c}{at_["趟"]},2))', '耗': lambda: f'=IF({c}{at_["里"]}=0,0,ROUND({c}{at_["量"]}/{c}{at_["里"]}*100,2))'}.get(k, lambda: '=' + get(T.get(k) or NM(k)))()
            num(ws, f'{c}{q}', f, fm, b, SUB if b else None, CUR if b and not m else None)
    # 三、每辆车
    r = r3; bar(ws, r, 'A', last, f'="三、每辆自有车（赚得多的在上面，"&{SPAN("$B$3")}&"）"', GREEN); heads(r + 1, '序', '动力、司机'); ws[f'B{r + 1}'].value = '车牌'; cv = lambda col, k: f'{OBJV}!${O["at"][k]}${O[col]}'
    def comp(col):                                                  # 公司合计、公共的：从底稿那两行拿
        g = {'收': f'{cv(col, "收")}', '利': cv(col, '利'), **{t: '+'.join(cv(col, k) for k in L) for t, L in GRP[1:-1]}}; g['他'] = f'{g["收"]}-{g["利"]}-(' + '+'.join(g[t] for t, _ in GRP[1:-1]) + ')'; lo = LOW('$B$3')[1:]; g['趟'] = f'COUNTIFS({IN_("运", lo)}' + (',运_ox,0' if col == 'pub' else '') + ')'; g['里'] = f'SUMIFS(运_gl,{IN_("运", lo)}' + (',运_ox,0' if col == 'pub' else '') + ')'; return lambda k: f'ROUND({g[k]},2)'
    for i, (t, get, kind) in enumerate([('公司合计', comp('tot'), 't'), ('自有车合计', lambda k: f'ROUND(SUMIFS({R[k]},车_性,1),2)', 'p'), ('挂靠车合计', lambda k: f'ROUND(SUMIFS({R[k]},车_性,2),2)', 'p'), ('公共的（没选车牌）', comp('pub'), 'p')]):
        q = r + 2 + i; put(ws, f'A{q}', t, bold=True, bg=SUB if kind == 't' else AUTO); join(ws, f'A{q}', f'C{q}'); line(q, get, '0', kind); off = [last] + ([] if i == 1 else [CL(CI(last) - 1)]) + ([CL(CI(last) - 2), CL(CI(last) - 3)] if i == 3 else [])
        for c in off:
            ws[f'{c}{q}'].value = None
    q = r + 2; say(ws, 'C3', f'=IF(ABS({at["利"]}{q}-{at["利"]}{q + 1}-{at["利"]}{q + 2}-{at["利"]}{q + 3})<0.05,"✔ 自有＋挂靠＋公共的＝公司利润表","※ 加起来跟公司利润表不一样")', color='30561E'); assert a == r + 6
    for k in range(1, n + 1):
        q = a + k - 1; j = f'${hc["名"]}{q}'; st(q, 1, f'=IF({j}=0,"",{k})', 'n', h='center'); st(q, 2, f'=IF({j}=0,"",INDEX(对象表,{j}))', 'b', h='center', bold=True); st(q, 3, f'=IF({j}=0,"",INDEX(车_动,{j})&"　"&INDEX(车_机,{j}))', 'c', size=9); line(q, lambda x: f'IF({j}=0,0,INDEX({R[x]},MAX(1,{j})))', f'IF({j}=0,0,INDEX({R["量"]},MAX(1,{j})))')
    dim(ws, f'D{a}:{last}{z}', f'$B{a}'); ws.freeze_panes = 'D4'; print_to(bk, ws, last, f'{a}+COUNT({R["键"]})')
    h = bk.wb[OBJV]; h.sheet_state = 'hidden'; h[O['sel']].value = '=单车利润!$B$3'; h[O['one']].value = f'=单车利润!{sel}'; bk.car = dict(p0=r1 + 2, sel=sel.replace('$', ''), m=at_, c0=r + 2, a=a, at=at, R=R)


def gk_book(bk):
    """挂靠车台账：每辆挂靠车 期初＋代收－扣款－付＝期末；一个车主有几辆车的，先列他的合计，付款没选车牌的单独一行"""
    n, U = N_OB, N_DW; ws = sheet(bk.wb, '挂靠车台账', '挂靠车台账 · 每辆车代收多少、扣多少、付了多少、还欠多少', '期末是正数＝公司欠车主，红字＝车主欠公司。一个车主有几辆车的，黄色那行是他的合计；付他的钱没选车牌的，单独列一行。一笔一笔看【车主对账单】。', [6, 14, 20, 8] + [15] * 11 + [13], '806000'); lab(ws, 'A3', '期间'); choose(ws, 'B3', '本月', PERIOD); put(ws, 'C3', '=' + SPAN('$B$3'), bold=True, box=False)
    X = ['趟', '初', 'yf', 'fw', 'sd', 'gl', 'dd', 'fy', 'fk', 'qt', '末', '赚']; H = ['趟数', '期初\n欠车主', '代收运费', '扣服务费', '扣税点', '扣管理费', '代缴、代垫\n(挂靠收费)', '油费等费用\n(公司替他付)', '已付给车主', '其他\n(其他分录)', '期末\n欠车主', '公司赚\n这辆车的', '合同到期']; c0 = 19; L = {k: CL(c0 + i) for i, k in enumerate(X + ['主', '辆', 'u初', 'ufk', 'uqt', 'u末', 'u辆', '键', 'u合', 'u另', '排'])}; a = 8; z, zu = a + n - 1, a + U - 1; lo, = aux(ws, CL(c0 + 28), [('期间起', LOW('$B$3'))]); R = {k: f'${c}${a}:${c}${zu if k[0] == "u" else z}' for k, c in L.items()}; m = n + 2 * N_CZ
    per, bef = (lambda p: IN_(p, lo)), (lambda p: BE(p, lo)); S = lambda p, am, c_, *x: f'SUMIFS({p}_{am},{",".join([*x, c_])})'; G5 = ('资_gm,5', '资_g0,5'); cm = lambda *x: ','.join(q for q in x if q)
    def flows(cd, who):                                             # who(p)＝哪辆车、哪个车主的条件（空＝全部）
        g = lambda p, am, *x: S(p, am, cd(p), *x, *who(p)); return dict(yf=g('运', 'yf', '运_k5,5'), fw=g('运', 'fw', '运_k5,5'), sd=g('运', 'sd', '运_k5,5'), gl=g('管', 'je', '管_k5,5'), dd=g('挂', 'je', '挂_k5,5'), fy=f'{g("费", "je", "费_c2,5")}-{g("资", "je", "资_gm,5", f"资_g0,{Q_}<>5{Q_}")}', fk=f'-{g("资", "je", *G5)}', qt=f'{g("分", "je", "分_dm,5")}-{g("分", "je", "分_jm,5")}')
    net = lambda f: '{yf}-{fw}-{sd}-{gl}-{dd}-({fy})-({fk})+({qt})'.format(**f); E = bk.car['R']['利']; zero = lambda x, ks: f'AND({",".join(x[k] + "=0" for k in ks)})'; in_u = {'初': 'u初', 'fk': 'ufk', 'qt': 'uqt', '末': 'u末'}
    for i in range(1, n + 1):                                       # 藏的左半：每辆挂靠车
        r = a + i - 1; x = {k: f'${c}{r}' for k, c in L.items()}; no = f'INDEX(车_性,{i})<>2'; car = lambda p: [f'{p}_ox,{i}']; f = flows(per, car)
        F = {'趟': f'COUNTIFS(运_k5,5,运_ox,{i},{per("运")})', '初': f'ROUND({net(flows(bef, car))},2)', **{k: f'ROUND({v},2)' for k, v in f.items()}, '末': 'ROUND(' + net({k: x[k] for k in f}).replace('(', '').replace(')', '') + f'+{x["初"]},2)', '赚': f'INDEX(单车利润!{E},{i})', '主': f'INDEX(车_序,{i})', '辆': f'IF({x["主"]}=0,0,COUNTIF(车_序,{x["主"]}))'}
        for k, v in F.items():
            ws[f'{L[k]}{r}'].value = f'=IF({no},0,{v})'
        both = ','.join(f'IF({x["辆"]}=1,ROUND({x[k]}+INDEX({R[g]},{x["主"]}),2),{x[k]})=0' for k, g in in_u.items())
        ws[f'{L["键"]}{r}'].value = f'=IF({no},"",IF(AND({zero(x, [k for k in X if k not in in_u])},{both}),"",IF({x["主"]}=0,9999,{x["主"]})*10^4+{i}))'
    for u in range(1, U + 1):                                       # 藏的右半：每个车主付款、期初没分到车的
        r = a + u - 1; x = {k: f'${c}{r}' for k, c in L.items()}; me = lambda p: [f'{p}_dx,{u}']; no = f'INDEX(单位表,{u})=""'; bk5 = lambda k: f'SUMIF({R["主"]},{u},{R[k]})'; all5 = f'SUMIF(期_dx,{u},期_车主)' + ''.join(f'{"+" if g > 0 else "-"}{S(p, am, bef(p), f"{p}_{k},{3 * 10 ** 6 + u}")}' for p, k, am, g, _ in bk.pty[3])
        ws[f'{L["u辆"]}{r}'].value = f'=COUNTIF(车_序,{u})'; ws[f'{L["u初"]}{r}'].value = f'=IF({no},0,ROUND({all5}-{bk5("初")},2))'; ws[f'{L["ufk"]}{r}'].value = f'=IF({no},0,ROUND(-{S("资", "je", per("资"), *G5, *me("资"))}-{bk5("fk")},2))'; ws[f'{L["uqt"]}{r}'].value = f'=IF({no},0,ROUND({S("分", "je", per("分"), "分_dm,5", *me("分"))}-{S("分", "je", per("分"), "分_jm,5", *me("分"))}-{bk5("qt")},2))'; ws[f'{L["u末"]}{r}'].value = f'=ROUND({x["u初"]}-{x["ufk"]}+{x["uqt"]},2)'
        nil_ = zero(x, ['u初', 'ufk', 'uqt', 'u末']); ws[f'{L["u另"]}{r}'].value = f'=IF({nil_},"另",IF({x["u辆"]}=1,"",{u}*10^4+9999))'; ws[f'{L["u合"]}{r}'].value = f'=IF({x["u辆"]}<2,"",IF(AND({nil_},COUNTIFS({R["键"]},">"&{u}*10^4,{R["键"]},"<"&{u}*10^4+9999)=0),"",{u}*10^4))'
    ks = f'${L["键"]}${a}:${L["u另"]}${zu}'; cnt = f'COUNT({ks})'
    for k in range(1, m + 1):
        ws[f'{L["排"]}{a + k - 1}'].value = f'=IF({k}>{cnt},0,SMALL({ks},{k}))'
    hide(ws, *L.values()); st = Stamp(ws)
    for i, t in enumerate(['序', '车牌', '车主'] + H, 1):
        head(ws, (5, i), t, GOLD)
    ws.row_dimensions[5].height = 34; tot = flows(per, lambda p: []); B5 = lambda c: f'-{gd(bk, OWN, c)}'
    T = {'趟': f'COUNTIFS(运_k5,5,{per("运")})', **tot, '末': B5('R'), '初': f'IF($B$3="本年累计",{B5("Q")},{B5("R")}+{gd(bk, OWN, "S")})', '赚': f'SUM({R["赚"]})'}; put(ws, 'A6', '合计', bold=True, bg=SUB); join(ws, 'A6', 'C6'); put(ws, 'A7', '没对上的（没选车主、车牌不对）', bg=AUTO, size=9); join(ws, 'A7', 'C7')
    for i, k in enumerate(X):
        c = CL(4 + i); fm = CNT if k == '趟' else MON; num(ws, f'{c}6', f'=ROUND({T[k]},2)', fm, True, SUB, CUR); num(ws, f'{c}7', f'=ROUND({c}6-SUM({R[k]})' + (f'-SUM({R[in_u[k]]})' if k in in_u else '') + ',2)', fm, bg=AUTO)
    put(ws, 'P6', None, bg=SUB); put(ws, 'P7', None, bg=AUTO); e = CL(4 + X.index('末')); say(ws, 'E3', f'=IF(ABS({e}7)>0.01,"※ 有 "&TEXT({e}7,"#,##0.00")&" 元对不上：看录入本有没有没选车主、车牌选错的",IF(ABS({e}6-_资负!$C${bk.bs["应付车主款"]}+_资负!$C${bk.bs["应收车主款"]})<0.01,"✔ 跟资产负债表的应付车主、应收车主一致","※ 跟资产负债表不一样"))', color='30561E'); bk.gk_ok = '挂靠车台账!$E$3'
    for k in range(1, m + 1):
        r = a + k - 1; q = f'${L["排"]}{r}'; u, t = f'INT({q}/10^4)', f'MOD({q},10^4)'; kind = lambda s, un, car, no='""': f'=IF({q}=0,{no},IF({t}=0,{s},IF({t}=9999,{un},{car})))'; own = f'IF({u}=9999,"",INDEX(单位表,{m1(u)}))'
        st(r, 1, f'=IF({q}=0,"",{k})', 'n', h='center'); st(r, 2, kind(f'INDEX({R["u辆"]},{m1(u)})&" 辆车合计"', f'IF(INDEX({R["u辆"]},{m1(u)})=0,"没有挂靠车","没选车牌的")', f'INDEX(对象表,{m1(t)})'), 'b', h='center', bold=True); st(r, 3, f'=IF({q}=0,"",IF({u}=9999,INDEX(车_主,{m1(t)})&"",{own}))', 'c')
        for i, x in enumerate(X):
            g = in_u.get(x); un = f'INDEX({R[g]},{m1(u)})' if g else '0'; one = f'INDEX({R[x]},MIN({n},{m1(t)}))'; st(r, 4 + i, kind(f'SUMIF({R["主"]},{u},{R[x]})' + (f'+{un}' if g else ''), un, one + (f'+IF(INDEX({R["辆"]},MIN({n},{m1(t)}))=1,{un},0)' if g else ''), '0'), x, fmt=CNT if x == '趟' else MON, h='right', bold=x == '末')
        st(r, 16, f'=IF(OR({q}=0,{t}=0,{t}=9999),"",IF(INDEX(车_靠,MIN({n},{m1(t)}))=0,"",INDEX(车_靠,MIN({n},{m1(t)}))))', 'd', fmt=DAY, h='center')
    q = f'$B{a}'; ws.conditional_formatting.add(f'A{a}:P{a + m - 1}', FormulaRule(formula=[f'RIGHT({q},2)="合计"'], fill=PatternFill(bgColor=SUB.fgColor.rgb), font=Font(bold=True))); ws.conditional_formatting.add(f'A{a}:P{a + m - 1}', FormulaRule(formula=[f'OR({q}="没选车牌的",{q}="没有挂靠车")'], fill=PatternFill(bgColor='FFF2F2F2')))
    dim(ws, f'D{a}:O{a + m - 1}', f'$B{a}'); ws.freeze_panes = 'D8'; ws.print_title_rows = '5:5'; print_to(bk, ws, 'P', f'{a}+{cnt}'); bk.gkb = dict(a=a, X=X)


def owner_bill(bk):
    """车主对账单：选车主、期间（空着＝看的那个月），上面一排是汇总，下面一笔一笔"""
    n = N_CD; ws = sheet(bk.wb, '车主对账单', None, None, [6, 12.5, 14, 27, 13, 12.5, 13, 14, 14, 14, 15, 18], '806000'); lab(ws, 'A3', '车主'); choose(ws, 'B3', '=INDEX(选车主,1)', '选车主', show=False); join(ws, 'B3', 'C3'); lab(ws, 'J3', '从'); choose(ws, 'K3', None, None, DAYIN); lab(ws, 'J4', '到'); choose(ws, 'K4', None, None, DAYIN); M_ = lambda j: f'IF(INDEX(资_g0,{j})={OWN},1,0)'
    zy = lambda k: next(x['zy'] for x in bk.dz if x['p'] == '费') if k == '费' else None; up = lambda j: f'(IF(INDEX(分_aj,{j})=主_键,1,0)-IF(INDEX(分_ad,{j})=主_键,1,0))*INDEX(分_je,{j})'; I = lambda p, k: lambda j: f'INDEX({p}_{k},{j})'; ZZ = next(x['zy'] for x in bk.dz if x['p'] == '资' )
    S = [dict(p='运', zy=lambda j: f'IF(INDEX(运_lx,{j})=0,"运费",INDEX(线_名,{m1(f"INDEX(运_lx,{j})")}))', hw=I('运', 'hw'), sl=I('运', 'sl'), dj=I('运', 'dj'), yf=I('运', 'yf'), kk=I('运', 'kf'), bz=I('运', 'dh')), dict(p='管', zy=lambda j: f'MOD(INDEX(管_ym,{j}),100)&"月管理费"', kk=I('管', 'je')), dict(p='挂', zy=FEEN, kk=I('挂', 'je')), dict(p='费', zy=zy('费'), kk=I('费', 'je')), dict(p='资', zy=ZZ, kk=lambda j: f'-(1-{M_(j)})*INDEX(资_je,{j})', fk=lambda j: f'-{M_(j)}*INDEX(资_je,{j})'), dict(p='分', zy=I('分', 'zy'), kk=up, bz=lambda j: '"其他分录"')]
    X0 = 15; dx, lo, hi, key, cnt, op, now = aux(ws, CL(X0), [('车主', PICK('$B$3', '单位表')), ('从', '=MAX(启用日,IF(N($K$3)>0,$K$3,月初))'), ('到', '=IF(N($K$4)>0,$K$4,MAX(月末,N($K$3)))'), ('键', None), ('几笔', '=' + '+'.join(f'COUNTIF({s["p"]}_cd,">0")' for s in S)), ('期初', None), ('几个车主', None)]); X = CL(X0 + 1)
    ws[f'{X}4'].value = f'=IF({dx}=0,-1,3*10^6+{dx})'; bf = lambda p: f'{p}_ym,">0",{p}_rq,"<"&{lo}'; ws[f'{X}6'].value = f'=IF({key}<0,0,ROUND(SUMIF(期_dx,{dx},期_车主)' + ''.join(f'{"+" if g > 0 else "-"}SUMIFS({p}_{am},{p}_{k},{key},{bf(p)})' for p, k, am, g, _ in bk.pty[3]) + ',2))'
    for k, v in (('主_键', key), ('主_起', lo), ('主_止', hi)):
        bk.name(k, f'车主对账单!{v}')
    c1, c2 = CL(X0 + 14), CL(X0 + 15)                               # 车主名单（下拉用）
    for i in range(1, N_DW + 1):
        ws[f'{c1}{4 + i}'].value = f'=N({c1}{3 + i})+IF(INDEX(单位类,{i})="车主",1,0)' if i > 1 else '=IF(INDEX(单位类,1)="车主",1,0)'
    ws[f'{X}7'].value = f'=MAX(${c1}$5:${c1}${4 + N_DW})'
    for i in range(1, N_CZ + 1):
        ws[f'{c2}{4 + i}'].value = f'=IF({i}>{now},"",INDEX(单位表,MATCH({i},${c1}$5:${c1}${4 + N_DW},0)))'
    hide(ws, c1, c2); bk.name('选车主', f'车主对账单!${c2}$5:INDEX(车主对账单!${c2}$5:${c2}${4 + N_CZ},MIN({N_CZ},MAX(1,车主对账单!{now})))'); sm = lambda p, k, *cd: f'SUMIFS({p}_{k},{p}_cd,">0"' + ''.join(',' + x for x in cd) + ')'
    TOT = [('上期结余', op), ('趟数', f'COUNTIF(运_cd,">0")'), ('代收运费', sm('运', 'yf')), ('扣服务费', sm('运', 'fw')), ('扣税点', sm('运', 'sd')), ('扣管理费', sm('管', 'je')), ('代缴、代垫', sm('挂', 'je')), ('油费等费用', f'{sm("费", "je")}-{sm("资", "je", f"资_g0,{Q_}<>5{Q_}")}'), ('已付给车主', f'-{sm("资", "je", "资_g0,5")}'), ('其他', f'{sm("分", "je", "分_ad,主_键")}-{sm("分", "je", "分_aj,主_键")}'), ('本期结余', 'B7+D7-SUM(E7:J7)+K7')]
    ws['A1'].value = '=公司名&"　挂靠车主对账单"'; put(ws, 'A2', f'=IF({key}<0,"",$B$3&"："&TEXT({lo},"yyyy年m月d日")&"～"&TEXT({hi},"yyyy年m月d日")&"，到期末"&IF($L$7<0,"车主欠公司 ","公司欠车主 ")&TEXT(ABS($L$7),"#,##0.00")&" 元")', bold=True, size=11, color=CUR, box=False); ws.row_dimensions[2].height = 26
    say(ws, 'D3', f'=IF({key}<0,"※ 请选车主（日期空着＝看的那个月）","共 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列前 {n} 笔（合计是全部的），请缩短日期",""))', size=9); put(ws, 'D4', '=IF(主_键<0,"","结余是正数＝公司欠车主；红字＝车主欠公司。")', size=9, color='8B5E00', box=False); put(ws, 'A7', '合计', bold=True, h='center', bg=SUB); head(ws, 'A6', None, GOLD)
    for i, (t, f) in enumerate(TOT):
        head(ws, (6, 2 + i), t, GOLD); num(ws, f'{CL(2 + i)}7', '=' + (f if f.startswith('B7') is False and '7' not in f[:2] else f'ROUND({f},2)') if t in ('本期结余', '趟数') else f'=ROUND({f},2)', CNT if t == '趟数' else MON, True, SUB, CUR if t in ('上期结余', '本期结余') else None)
    ws['L7'].value = '=ROUND(B7+D7-SUM(E7:J7)+K7,2)'; ws.row_dimensions[6].height = 22; ws.row_dimensions[7].height = 24; ws.row_dimensions[8].height = 8
    for i, t in enumerate(['序', '日期', '车牌', '线路、项目', '货物', '数量', '单价', '运费', '扣款', '付给车主', '结余', '运单号、备注'], 1):
        head(ws, (9, i), t, GOLD)
    ws.row_dimensions[9].height = 34
    for i in range(1, 13):
        put(ws, (10, i), None, bg=SUB)
    put(ws, 'B10', f'={lo}', DAY, 'center', bg=SUB); put(ws, 'D10', '上期结余', bold=True, bg=SUB); num(ws, 'K10', f'={op}', BAL, True, SUB); Z, T, J = merged(ws, n, 11, [f'{s["p"]}_cd' for s in S], CL(X0 + 4), cnt); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 10 + k; q, t, j = f'${Z}{r}', f'${T}{r}', f'${J}{r}'; pick = lambda a, no='""', els='""': f'=IF({q}=0,{els},{pick_src(t, [s[a](j) if s.get(a) else no for s in S])})'; sign = lambda a: f'IF({cnt}=0,"",IF({k}={cnt}+2,"{a}",""))'
        for i, (f, key_, fm, h) in enumerate([(f'=IF({q}=0,"",{k})', 'n', '0', 'center'), (f'=IF({q}=0,"",INT({q}/10^7))', 'd', DAY, 'center'), (f'=IF({q}=0,"",{pick_src(t, [CAR(s["p"])(j) for s in S])})', 'c', None, 'center'), (pick('zy', els=sign('公司（盖章）：')), 'z', None, 'left'), (pick('hw'), 'h', None, 'center'), (pick('sl', '0', '0'), 's', QTY, 'right'), (pick('dj', '0', '0'), 'j', '#,##0.00##;[Red]-#,##0.00##;""', 'right'),
                                         (pick('yf', '0', sign('车主（签字）：')), 'm', MON, 'right'), (pick('kk', '0'), 'm', MON, 'right'), (pick('fk', '0'), 'm', MON, 'right'), (f'=IF({q}=0,"",ROUND(K{r - 1}+N(H{r})-N(I{r})-N(J{r}),2))', 'b', BAL, 'right'), (pick('bz'), 'z', None, 'left')], 1):
            st(r, i, f, key_, fmt=fm, h=h)
    dim(ws, f'F11:G{10 + n}', '$A11'); ws.freeze_panes = 'A10'; ws.print_title_rows = '9:9'; print_to(bk, ws, 'L', f'IF({cnt}=0,11,MIN({n + 10},13+{cnt}))'); bk.own = dict(a=11)


def who_where(bk):
    """客户线路：左边客户、右边线路，运费多的在上面"""
    n = N_KX; ws = sheet(bk.wb, '客户线路', '客户线路 · 谁给的活多、哪条线划算', f'运费包括挂靠车代收的。各列运费最多的 {n} 个，合计是全部的。', [6, 24, 9, 12, 15, 9, 15, 15, 13, 15, 2.5, 6, 26, 9, 12, 11, 15, 9, 13, 11], '30561E'); lab(ws, 'A3', '期间'); choose(ws, 'B3', '本年累计', PERIOD); put(ws, 'C3', '=' + SPAN('$B$3'), bold=True, box=False); lo, = aux(ws, CL(50), [('期间起', LOW('$B$3'))]); cd = IN_('运', lo); st = Stamp(ws); a = 8
    S = lambda k, *x: f'SUMIFS(运_{k},{",".join([*x, cd])})'; C_ = lambda *x: f'COUNTIFS({",".join([*x, cd])})'; bar(ws, 4, 'A', 'J', '一、客户'); bar(ws, 4, 'L', 'T', '二、线路', GOLD)
    def block(c0, heads_, m, names, key, vals, name_k, extra, bg, none, col):
        L = [CL(c0 + i) for i in range(len(heads_))]
        for c, t in zip(L, heads_):
            head(ws, f'{c}5', t, bg)
        J, V, cnt = ranked(ws, n, a, m, CL(col), [lambda i, r, V, f=f: f(f'运_{key},{i}') for _, f, _ in vals], lambda v: v[name_k], lambda i: f'INDEX({names},{i})=""')
        for r, t, x in ((6, '合计', []), (7, none, [f'运_{key},0'])):
            b = r == 6; bg_ = SUB if b else AUTO; put(ws, f'{L[0]}{r}', None, bg=bg_); put(ws, f'{L[1]}{r}', t, bold=b, bg=bg_)
            for i, (_, f, fm) in enumerate(vals):
                num(ws, f'{L[2 + i]}{r}', '=' + f(*x), fm, b, bg_, CUR if b else None)
            for c, (f, fm) in zip(L[2 + len(vals):], extra(r, L, None)):
                num(ws, f'{c}{r}', '=' + f if f else None, fm, b, bg_)
        for k in range(1, n + 1):
            r = a + k - 1; j = f'${J}{r}'; st(r, c0, f'=IF({j}=0,"",{k})', 'n', h='center'); st(r, c0 + 1, f'=IF({j}=0,"",INDEX({names},{j}))', 'b')
            for i, (_, _, fm) in enumerate(vals):
                st(r, c0 + 2 + i, f'=IF({j}=0,0,INDEX({V[i]},{j}))', ('v', fm), fmt=fm, h='right')
            for i, (f, fm) in enumerate(extra(r, L, j)):
                st(r, c0 + 2 + len(vals) + i, f'=IF({j}=0,0,{f})', ('v', fm), fmt=fm, h='right')
        dim(ws, f'{L[2]}{a}:{L[-1]}{a + n - 1}', f'${L[1]}{a}'); return cnt
    ws.row_dimensions[5].height = 34; Q1 = '#,##0.##;[Red]-#,##0.##;"-"'; each = lambda a_, b_: f'IF({b_}=0,0,ROUND({a_}/{b_},2))'
    v1 = [('趟', lambda *x: C_(*x), CNT), ('吨', lambda *x: S('dn', *x), Q1), ('费', lambda *x: S('yf', *x), MON), ('自', lambda *x: S('yf', '运_k5,0', *x), MON), ('挂', lambda *x: S('yf', '运_k5,5', *x), MON)]; v2 = [('趟', lambda *x: C_(*x), CNT), ('吨', lambda *x: S('dn', *x), Q1), ('里', lambda *x: S('gl', *x), '#,##0;[Red]-#,##0;"-"'), ('费', lambda *x: S('yf', *x), MON)]
    n1 = block(1, ['序', '客户', '趟数', '吨数', '运费', '自有车跑的', '挂靠车跑的', '占比', '每趟平均', '现在还欠'], N_DW, '单位表', 'dx', v1, 2, lambda r, L, j: [(f'IF({L[4]}$6=0,0,{L[4]}{r}/{L[4]}$6)', RATE), (each(f'{L[4]}{r}', f'{L[2]}{r}'), MON), (f'INDEX(往_1_1,{j})' if j else (f'SUM(往_1_1)' if r == 6 else None), MON)], BLUE, '没选客户、没登记的', 24)
    n2 = block(12, ['序', '线路', '趟数', '吨数', '公里', '运费', '占比', '每趟平均', '每公里\n运费'], N_XL, '线_名', 'lx', v2, 3, lambda r, L, j: [(f'IF({L[5]}$6=0,0,{L[5]}{r}/{L[5]}$6)', RATE), (each(f'{L[5]}{r}', f'{L[2]}{r}'), MON), (each(f'{L[5]}{r}', f'{L[4]}{r}'), NUM2)], GOLD, '没选线路、没登记的', 34)
    for i, w in enumerate([6, 24, 9, 12, 15, 15, 15, 9, 13, 15], 1):
        ws.column_dimensions[CL(i)].width = w
    say(ws, 'G3', f'=IF(MAX({n1},{n2})>{n},"△ 超过 {n} 个的没列出来，合计是全部的","")'); ws.freeze_panes = 'C8'; ws.print_title_rows = '4:5'; print_to(bk, ws, 'T', f'8+MIN({n},MAX({n1},{n2}))'); bk.kx = dict(a=a)


def due_list(bk):
    """到期提醒：保险、年检、营运证、挂靠合同，照日期排"""
    n = N_DQ; m = 4 * N_OB; ws = sheet(bk.wb, '到期提醒', '到期提醒 · 保险、年检、营运证、挂靠合同', '日期在录入本【基础资料】车辆那一块填；续保以后把日期改成新的就不提醒了。停用、退出的车不列。', [6, 14, 9, 14, 20, 13, 14, 12, 22], 'C00000'); lab(ws, 'A3', '哪一天'); choose(ws, 'B3', None, None, DAYIN); ref, a_, b_, c_ = aux(ws, 'L', [('照哪天算', '=IF(N($B$3)>0,$B$3,MIN(月末,末录日))'), ('过期', None), ('快到', None), ('一共', None)]); a = 6; D_, K = 'O', 'P'; st = Stamp(ws)
    for i in range(1, N_OB + 1):
        for q, (_, k) in enumerate(DUE):
            r = a + (i - 1) * 4 + q; ws[f'{D_}{r}'].value = f'=IF(OR(INDEX(对象表,{i})="",INDEX(车_{k},{i})=0{f",INDEX(车_性,{i})=1" if k == "靠" else ""}),0,IF(AND(INDEX(车_停,{i})>0,INDEX(车_停,{i})<={ref}),0,INDEX(车_{k},{i})))'; ws[f'{K}{r}'].value = f'=IF({D_}{r}=0,"",{D_}{r}*10^4+{(i - 1) * 4 + q})'
    rg = f'${D_}${a}:${D_}${a + m - 1}'; kg = f'${K}${a}:${K}${a + m - 1}'; ws['M2'].value = f'=COUNTIFS({rg},">0",{rg},"<"&{ref})'; ws['M3'].value = f'=COUNTIFS({rg},">="&{ref},{rg},"<="&({ref}+参_提醒天))'; ws['M4'].value = f'=COUNT({kg})'
    say(ws, 'C3', f'=TEXT({ref},"yyyy年m月d日")&"："&IF({a_}>0,"过期 "&{a_}&" 项","没有过期的")&"，"&参_提醒天&" 天内到期 "&{b_}&" 项"&IF({c_}>{n},"（只列最早的 {n} 项）","")', color='C00000', size=11); put(ws, 'A4', '日期空着：看最近的月份就照录入本最后一笔的日期算，看以前的月份照月底算。', size=9, color='8B5E00', box=False)
    for i, t in enumerate(['序', '车牌', '性质', '司机', '车主', '什么到期', '到期日', '还有几天', '提醒'], 1):
        head(ws, (5, i), t)
    ws.row_dimensions[5].height = 24
    for k in range(1, n + 1):
        r = a + k - 1; v = f'$N{r}'; ws[f'N{r}'].value = f'=IF({k}>{c_},-1,MOD(SMALL({kg},{k}),10^4))'; i = f'(INT({v}/4)+1)'; on = lambda f: f'=IF({v}<0,"",{f})'
        for q, (f, fm, h) in enumerate([(str(k), '0', 'center'), (f'INDEX(对象表,{i})', None, 'center'), (f'IF(INDEX(车_性,{i})=2,"挂靠","自有")', None, 'center'), (f'INDEX(车_机,{i})', None, 'center'), (f'INDEX(车_主,{i})', None, 'left'), (f'CHOOSE(MOD({v},4)+1,{",".join(Q_ + t + Q_ for t, _ in DUE)})', None, 'center'), (f'INDEX({rg},{v}+1)', DAY, 'center'), (f'G{r}-{ref}', '#,##0;[Red]-#,##0;0', 'center'), (f'IF(H{r}<0,"※ 过期 "&-H{r}&" 天",IF(H{r}<=参_提醒天,"△ 快到期了",""))', None, 'left')], 1):
            st(r, q, on(f), q, fmt=fm, h=h)
    for f, c in (('LEFT($I6,1)="※"', 'FFFFC7CE'), ('LEFT($I6,1)="△"', 'FFFFE0B2')):
        ws.conditional_formatting.add(f'A{a}:I{a + n - 1}', FormulaRule(formula=[f], fill=PatternFill(bgColor=c), font=Font(color='FFC00000' if c.endswith('CE') else 'FF8B5E00', bold=True), stopIfTrue=True))
    hide(ws, 'N', D_, K); ws.freeze_panes = 'C6'; ws.print_title_rows = '5:5'; print_to(bk, ws, 'I', f'6+MIN({n},{c_})'); bk.due = dict(a=a, over='到期提醒!$M$2', soon='到期提醒!$M$3')


def views(bk):
    one_car(bk); gk_book(bk); owner_bill(bk); who_where(bk); due_list(bk); kit_v.OBJV = '单车利润'; pv = 'IF(看月=1,(年度-1)*100+12,看年月-1)'; yr = IN_('运', '(年零+1)'); g3 = lambda c, *k: '-(' + '+'.join(FULL(bk, x, c) for x in k) + ')'; ratio = lambda c: f'IF({FULL(bk, S_OWN, c)}=0,0,-({FULL(bk, C_OIL, c)}+{FULL(bk, C_EL, c)})/{FULL(bk, S_OWN, c)})'; GK = (S_GK, S_FEE, S_TAX, C_GK); tcq = f'-{gd(bk, TCQ, "R")}'; bs = lambda t: (f'_资负!$C${bk.bs[t]}', f'_资负!$B${bk.bs[t]}', MON)
    return dict(kpi=[('运单趟数', 'COUNTIFS(运_ym,看年月)', f'COUNTIFS(运_ym,{pv})', f'COUNTIFS({yr})', CNT), ('代收挂靠\n车运费', 'SUMIFS(运_yf,运_k5,5,运_ym,看年月)', f'SUMIFS(运_yf,运_k5,5,运_ym,{pv})', f'SUMIFS(运_yf,运_k5,5,{yr})', MON), ('挂靠车\n收费收入', g3('S', *GK), g3('P', *GK), g3('T', *GK), MON), ('油电占自有\n车运费', ratio('S'), ratio('P'), ratio('T'), RATE)],
        cards=[('欠挂靠车主', *bs('应付车主款')), ('挂靠车主\n欠我们', *bs('应收车主款')), ('车主押金', *bs('车主押金')), ('油卡、ETC\n充电卡余额', gd(bk, PLAT, 'R'), gd(bk, PLAT, 'Q'), MON), ('证件快到期\n(项)', bk.due['soon'], None, CNT), ('证件已过期\n(项)', bk.due['over'], None, CNT)],
        checks=[('挂靠车台账跟总账', f'={bk.gk_ok}', '多半是付车主的钱没选车主，或选成自有车的车牌。看【挂靠车台账】「没对上的」那一行。'), ('司机提成有没有漏做工资', f'=IF(ABS({tcq})<0.01,"✔ 都做进工资表了","△ 还有 "&TEXT({tcq},"#,##0.00")&" 元没做进工资表")', '这个月还没做工资表是正常的。月底要变 ✔：【工资表】每个跑车的司机、每个月都要有一行。'),
                ('保险、年检、证件到期', f'=IF({bk.due["over"]}>0,"※ 过期 "&{bk.due["over"]}&" 项",IF({bk.due["soon"]}>0,"△ 快到期 "&{bk.due["soon"]}&" 项","✔ 没有"))', '到【到期提醒】看是哪辆车；办好了把【基础资料】车辆的日期改成新的。'), ('管理费算得完整', '=IF(_管理费!$B$2>_管理费!$B$3,"※ 有 "&(_管理费!$B$2-_管理费!$B$3)&" 个月没算到",IF(_管理费!$B$2>0.9*_管理费!$B$3,"△ 快满了，还能算 "&(_管理费!$B$3-_管理费!$B$2)&" 个月","✔ 够用"))', '取消隐藏【_管理费】，选最后一整行复制，往下粘贴几千行，再隐藏。')],
        seen=[('单车利润', '期间、选一辆车', '每辆自有车的收入、油电、过路、维修、工资、折旧、利润、每趟利润、百公里油耗；油车跟电车对比；选一辆看十二个月。'), ('挂靠车台账', '期间', '每个车主、每辆挂靠车：期初、代收运费、扣了什么、付了多少、还欠多少，公司赚多少。'), ('车主对账单', '车主、日期', '一个车主名下所有车，一笔一笔列出来，可以打印签字。日期空着就是看的那个月。'), ('客户线路', '期间', '每个客户、每条线路的趟数、吨数、运费、平均。'), ('到期提醒', '哪一天（可以不填）', '保险、年检、营运证、挂靠合同。红的过期了，橙的快到期。')],
        how=[('挂靠车运费', '净额、全额两种', '录入本【基础资料】「挂靠车收入怎么算」选。净额：运费是代收的，记「应付车主」，只有服务费、税点、管理费算收入。全额：运费全部算收入，归车主的（运费减服务费、税点）算成本。管理费两种都算收入，利润一样，切换以后所有月份一起变。'), ('挂靠管理费', '每个月自动', '按车辆档案的标准，从挂靠开始（或启用）那个月收到退出那个月，每月底记一次。标准变了的看「标准变动」。'), ('挂靠车的费用', '不算公司成本', '【费用登记】【资金流水】选了挂靠车牌的费用、【挂靠收费】，都从车主账里扣。'),
             ('税点', '先算收入', '从车主运费里扣的税点先算收入（挂靠车税点）；真正缴增值税时录【资金流水】，算税金及附加，两边相抵。'), ('司机提成', '跟着运单算', '跑了就算那辆车的成本，记「应付司机提成」；做了工资表就转到「应付职工薪酬」。【工资表】里的公司总成本含提成，不会重复算。'), ('油卡、ETC、充电卡', '算资金账户', '充值是内部转账，刷卡才算费用。资产负债表的货币资金里包括卡里的余额。')],
        areas={'单车利润': None})


_G0 = kit_v.guide


def _guide(bk, seen=(), how=()):
    """报表说明里【单车利润】只写一行；利润表、资产负债表印成一页"""
    o = kit_v.OBJ; kit_v.OBJ = None; bk.wb['利润表']['A2'].value = '年份、月份在【首页】选。右边是这一年每个月的数。金额都含税。'
    bk.wb['记账凭证']['A2'].value = '年份、月份在【首页】选。资金、费用、挂靠收费、买车买设备、其他分录一笔一张，其他的每月汇总一张，最后自动结转损益。要打印看【凭证打印】。'; ws = bk.wb['资产折旧']; ws['A1'].value = '资产折旧 · 车辆折旧、保险摊销'; ws.column_dimensions['C'].width = 24
    for t in ('利润表', '资产负债表'):
        bk.wb[t].page_setup.fitToHeight = 1
    try:
        return _G0(bk, seen, how)
    finally:
        kit_v.OBJ = o


kit_v.guide = _guide
