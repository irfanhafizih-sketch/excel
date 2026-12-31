"""镀锌加工的行业部分：来料登记、出货结算、生产日报的公式，怎么入账，经营分析、客户分析、工件分析（来料结存）。"""
from kit_e import *
from kit_v import *

CAPS = {LL: '一车一行，约两个月', CH: '一种工件一行，约两个月', RB: '一条线一班一行，约两个月'}
KEY = lambda d, g, f: f'((({d})*100+({g}))*10+({f}))*10^5'             # 价格的键：客户、工件、计价方式（后面加日期）；数字大的比较优先：指定客户＞通用、指定工件＞不分
pickf = lambda x, D_, no, bad: chain([(f'{x}=""', no)] + [(f'{x}="{t}"', str(k)) for t, k in D_.items()], bad)


# ---------- 录入本
def checks():
    def key(q):
        d, g, f = f'IF({q("价户")}="",0,IFERROR(MATCH({q("价户")},{jc("单位")},0),-1))', f'IF({q("价工")}="",0,IFERROR(MATCH({q("价工")},{jc("工件")},0),-1))', pickf(q('价方'), FS, '0', '0')
        return f'IF(COUNTA({q("价户")}:{q("价钱")})=0,"",IF(OR({d}<0,{g}<0,{f}=0,NOT(ISNUMBER({q("价日")})),NOT(ISNUMBER({q("价钱")}))),-ROW(),{KEY(d, g, f)}+INT(N({q("价日")}))))'
    def ok(q):
        k = q('价键'); return chain([(f'{k}=""', '""'), (f'AND({q("价户")}<>"",ISNA(MATCH({q("价户")},{jc("单位")},0)))', '"※客户没登记，请加到单位那一块"'), (f'AND({q("价工")}<>"",ISNA(MATCH({q("价工")},{jc("工件")},0)))', '"※工件类别没登记"'), (f'{q("价方")}=""', '"※没选计价方式"'), (f'NOT(ISNUMBER({q("价日")}))', '"※没填从哪天起"'), (f'NOT(ISNUMBER({q("价钱")}))', '"※没填单价"'), (f'COUNTIF({jc("价键").split("!")[1]},{k})>1', '"※一样的有两行，只用上面那一行"')])
    return {'工核': ('工件', [(lambda q: f'AND({q("工低")}<>"",{q("工高")}<>"",N({q("工低")})>N({q("工高")}))', '"※最低比最高还大"')]), '价键': key, '价核': ok}


def rows(sh, c, F):
    n, on = c.n, c.on; big = lambda k: (f'{n(k)}>100', '"△重量用吨填，超过 100 吨，是不是填成公斤了"')
    if sh == RB:
        F['ox'] = '=' + mt(c['对象'], jc('对象')); F['ym'] = c.ym(); up = c.up
        return c.day() + [(f'{c["对象"]}=""', '"※没选生产线"')] + c.obj() + [(f'AND({n("产量")}=0,COUNTA({c["用气"]}:{c["锌渣"]})=0)', '"※没填产量"'), (f'{n("返镀")}>{n("产量")}', '"※返镀比产量还多"'), (f'{n("产量")}>1000', '"△产量用吨填，是不是填成公斤了"'), (f'AND({n("产量")}>0,COUNTIFS({up("ox")},{c["ox"]},{up("日期")},{c["日期"]},{up("班次")},{c["班次"]}&"",{up("产量")},">0")>1)', '"△同一天、同一条线、同一班录了两行"')]
    F['dx'] = '=' + mt(c['单位'], jc('单位')); F['gj'] = '=' + mt(c['工件'], jc('工件')); gone = [(f'AND({c["工件"]}<>"",{c["gj"]}=0)', '"※工件类别没登记，请加到【基础资料】"')]; ty = (f'AND({c["类型"]}<>"",{pickf(c["类型"], LT_ if sh == LL else LX, "1", "0")}=0)', '"※类型请从下拉里选"')
    if sh == LL:
        F['lx'] = '=' + pickf(c['类型'], LT_, '1', '0'); lx = c['lx']; F['ym'] = f'=IF(AND({c["有"]}=1,{lx}=2),{OPEN},{c.ym(f"{lx}=0")[1:]})'
        return [ty] + [(f'AND({lx}<>2,{a})', b) for a, b in c.day()] + [(f'{c["单位"]}=""', '"※没选客户"')] + c.party(t='客户') + [(f'{c["工件"]}=""', '"※没选工件类别"')] + gone + [(f'AND({n("件数")}=0,{n("黑重")}=0)', '"※没填件数、重量"'), (f'OR({n("件数")}<0,{n("黑重")}<0)', '"※要填正数（拉回去的选「原样退回」）"'), (f'{n("黑重")}=0', '"△没填黑件重"'), big('黑重')]
    # 出货结算
    F['lx'] = '=' + pickf(c['类型'], LX, '1', '4'); F['fs'] = '=' + pickf(c['方式'], FS, '1', '1'); F['zx'] = '=' + mt(c['账户'], jc('账户')); F['ox'] = '=' + mt(c['对象'], jc('对象')); F['ym'] = c.ym(); lx, fs = c['lx'], c['fs']; k = jc('价键')
    best = lambda d, g: f'_xlfn.MAXIFS({k},{k},">="&{KEY(d, g, fs)},{k},"<="&({KEY(d, g, fs)}+INT({c["日期"]})))'
    F['jw'] = f'=IF(OR({c["ym"]}=0,{lx}>1,{c["改价"]}<>""),0,IFERROR(MATCH(MAX(1,{best(c["dx"], c["gj"])},{best(c["dx"], "0")},{best("0", c["gj"])},{best("0", "0")}),{k},0),0))'
    F['单价'] = on(f'IF({c["改价"]}<>"",{n("改价")},IF({c["jw"]}=0,0,N({at(m1(c["jw"]), "价钱")})))'); F['金额'] = on(f'ROUND(CHOOSE({fs},{n("白重")},{n("黑重")},{n("件数")},1)*{n("单价")},2)'); F['合计'] = on(f'ROUND({n("金额")}+{n("加收")},2)'); F['现收'] = f'=IF({c["zx"]}=0,0,{n("合计")})'
    F['锌率'] = on(f'IF(OR({lx}>2,{n("黑重")}<=0,{n("白重")}<=0),"",ROUND({n("白重")}/{n("黑重")}-1,4))'); z = c['锌率']; lim = lambda a, p: f'IF({c["gj"]}=0,{pm(p)},IF({at(m1(c["gj"]), a)}="",{pm(p)},{at(m1(c["gj"]), a)}))'; lo, hi = lim('工低', '锌低'), lim('工高', '锌高')
    return c.day() + [ty, (f'AND({c["方式"]}<>"",{pickf(c["方式"], FS, "1", "0")}=0)', '"※计价方式请从下拉里选"')] + c.party(t='客户') + [(f'AND({c["账户"]}="",{c["dx"]}=0)', '"※没选收款账户，就要选哪个客户欠"'), (f'AND({lx}=1,{c["dx"]}=0)', '"※加工费要选客户，来料结存才减得掉"')] + c.acct() + c.obj() + [(f'AND({lx}<=2,{c["工件"]}="")', '"※没选工件类别"')] + gone + \
        [(f'AND({fs}=1,{n("白重")}=0)', '"※按白件重算，没填白件重"'), (f'AND({fs}=2,{n("黑重")}=0)', '"※按黑件重算，没填黑件重"'), (f'AND({fs}=3,{n("件数")}=0)', '"※按件算，没填件数"'), (f'AND({n("单价")}=0,{c["改价"]}="")', f'IF({lx}=1,"※价格表里没有单价，请补价格表，或填「单价改成」","※这个类型要自己填「单价改成」")'),
         (f'AND({lx}=1,{n("黑重")}=0)', '"△没填黑件重，来料结存的重量减不掉"'), (f'IF({z}="",FALSE,{z}<0)', '"※白件比黑件还轻，写反了吗"'), (f'IF(AND({lx}=1,{c["dx"]}>0,{c["方式"]}="",{c["改价"]}=""),IF(COUNTIF({jc("价户")},{c["单位"]})>0,COUNTIFS({jc("价户")},{c["单位"]},{jc("价方")},"按白件重")=0,FALSE),FALSE)', '"△价格表里这个客户不是按白件重算的，请选计价方式"'), (f'IF({z}="",FALSE,OR({z}<{lo},{z}>{hi}))', f'"△上锌率 "&TEXT({z},"0.0%")&"，正常是 "&TEXT({lo},"0.0%")&"～"&TEXT({hi},"0.0%")&"，对一下磅单"'), big('黑重'), big('白重')]


def wage_auto(c):
    s = lambda k: span(RB, k); q = f'{s("产量")},{s("ym")},{c.n("月份")}'; return f'IF({c["wx"]}=0,0,N({at(m1(c["wx"]), "吨提")})*IF({c["ox"]}=0,SUMIFS({q}),SUMIFS({q},{s("ox")},{c["ox"]})))'


def guide(g):
    g.sec('每天录什么'); w = g.row
    w(LL, '客户的黑件拉进来', '一车一行，选客户、工件类别，填件数、黑件过磅重（吨）。启用那天已经在厂里的，类型选「期初在厂」。客户没镀就拉回去的选「原样退回」。')
    w(CH, '镀好拉走', '填件数、黑件重、白件重。按价格表的加工费单价自动带；临时谈的价填「单价改成」。返镀、喷塑、代垫运费填「加收」。上锌率自动算，超出范围会提醒，多半是磅差或录错。')
    w('', '价格表怎么找', '【基础资料】加工费价格表：先找这个客户这种工件的，再找这个客户的，再找通用的；同一级用出货那天以前最近的一次。涨价就加一行、写从哪天起，不要改旧的。')
    w('', '包工包料、卖锌渣锌灰', '类型选好，自己填单价。整车一口价的，计价方式选「包价」，单价填总价。卖锌渣、锌灰当场收钱的选收款账户。')
    w('', '镀坏返工的', '拉回来时【来料登记】照样录一行（备注写返镀），再出货时「单价改成」填 0，要另外收钱的填「加收」。')
    w(RB, '每条线每班', '填产量（吨）、返镀、用气、用电、锌灰、锌渣。没有分表的，月底最后一天录一行总的用气、用电，也算得出每吨用多少。')
    w(JH, '锌锭、盐酸、助镀剂', '买进来选「采购入库」，用掉选「领用」并选生产线。月底量一下锌锅里和仓库的锌，差多少录「盘点」（少了填负数），每吨耗锌才准。')
    w(GZ, '产量提成', '员工档案里填「每吨几元」，工资表自动乘上他那条生产线这个月的产量（没选生产线的乘全厂产量）。')


# ---------- 报表本：取数、入账
def bases(bk):
    return [('工件表', '工件', 't'), ('货品折', '折公斤', 'n')]


def more(bk):
    return {JH: [('xk', '用锌公斤', 'f', lambda v, r: f'IF(OR({v["tp"]}=4,{v["tp"]}=5),IF(INDEX(货品码,{m1(v["hx"])})={XIN},ROUND(-{v["dq"]}*INDEX(货品折,{m1(v["hx"])}),4),0),0)')]}


def core(bk, caps):
    n, z, f, t = 'n', 'z', 'f', 't'; I = lambda k: lambda j: f'INDEX(出_{k},{j})'; gj = lambda j: f'IF(INDEX(出_gj,{j})=0,"",INDEX(工件表,{m1(f"INDEX(出_gj,{j})")}))'
    mirror(bk, '取_来料', '来', LL, caps[LL], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('lx', '类型', z, 'lx'), ('dx', '单位序', z, 'dx'), ('gj', '工件序', z, 'gj'), ('js', '件数', z, '件数'), ('hz', '黑件重', z, '黑重'), ('j1', '件数(退回减)', f, lambda v, r: f'IF({v["lx"]}=3,-1,1)*{v["js"]}'), ('h1', '黑件重(退回减)', f, lambda v, r: f'IF({v["lx"]}=3,-1,1)*{v["hz"]}')])
    mirror(bk, '取_日报', '产', RB, caps[RB], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('ox', '生产线序', z, 'ox')] + [(k, h, z, s) for k, h, s in (('cl', '产量', '产量'), ('fd', '返镀', '返镀'), ('yq', '用气', '用气'), ('yd', '用电', '用电'), ('xh', '锌灰', '锌灰'), ('xz', '锌渣', '锌渣'))])
    mirror(bk, '取_出货', '出', CH, caps[CH], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('lx', '类型', z, 'lx'), ('ox', '对象序', z, 'ox'), ('dx', '单位序', z, 'dx'), ('zx', '账户序', z, 'zx'), ('gj', '工件序', z, 'gj'), ('js', '件数', z, '件数'), ('hz', '黑件重', z, '黑重'), ('bz', '白件重', z, '白重'), ('dj', '单价', z, '单价'), ('je', '金额', z, '金额'), ('jj', '加收', z, '加收'), ('hj', '合计', z, '合计'), ('dh', '出货单号', t, '单号'), ('cp', '车牌', t, '车牌'), ('bb', '备注', t, '备注'),
        ('sr', '收入码', f, lambda v, r: f'IF({v["ym"]}=0,0,CHOOSE({v["lx"]},{JF},{BL},{ZL},{QTA}))'), ('s2', '加收码', f, lambda v, r: f'IF({v["jj"]}=0,0,{QTA})'), col_zk(), ('yk', '应收码', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["zx"]}>0),0,{AR})'), ('j1', '减来料件数', f, lambda v, r: f'IF({v["lx"]}=1,{v["js"]},0)'), ('h1', '减来料重', f, lambda v, r: f'IF({v["lx"]}=1,{v["hz"]},0)'),
        ('du', '出货吨', f, lambda v, r: f'IF(AND({v["lx"]}>0,{v["lx"]}<=2),IF({v["bz"]}>0,{v["bz"]},{v["hz"]}),0)'), ('sh', '算上锌率的黑件', f, lambda v, r: f'IF(AND({v["lx"]}>0,{v["lx"]}<=2,{v["bz"]}>0,{v["hz"]}>0),{v["hz"]},0)'), ('sb', '算上锌率的白件', f, lambda v, r: f'IF({v["sh"]}=0,0,{v["bz"]})'), ('jg', '加工和包料金额', f, lambda v, r: f'IF(AND({v["lx"]}>0,{v["lx"]}<=2),{v["je"]},0)'), col_ak(1), col_zd(), col_dz('ak')])
    bk.ox |= {'出', '产'}; bk.gl += [('出', 'sr', 'je', -1, {JF, BL, ZL, QTA}), ('出', 's2', 'jj', -1, {QTA}), ('出', 'yk', 'hj', 1, {AR}), ('出', 'zk', 'hj', 1, set(CASHES))]
    bk.pty[1].append(('出', 'ak', 'hj', 1, '增')); bk.biz.append(('出', 'hj', '出货当场收的')); bk.inv[1].append(('出', 'hj', 'dx')); bk.sums.append(('本月加工费、出货收入', [('单位', '出', 'ak', 'hj', 1, 1), ('账户', '出', 'zx', 'hj', 1), ('码', '出', 'sr', 'je', -1, {JF, BL, ZL, QTA}), ('码', '出', 's2', 'jj', -1, {QTA})]))
    zy = lambda j: f'CHOOSE(INDEX(出_lx,{j}),"镀锌加工 ","包工包料 ","锌渣锌灰 ","其他 ")&{gj(j)}&IF(INDEX(出_jj,{j})=0,"","（含加收 "&TEXT(INDEX(出_jj,{j}),"0.##")&"）")'
    bk.dz_mid = [('出货单号', 'dh', None, 'center', 14), ('件数', 'js', CNT, 'right', 9, True), ('黑件重\n(吨)', 'hz', W_F, 'right', 11, True), ('白件重\n(吨)', 'bz2', W_F, 'right', 11, True), ('单价', 'dj', '#,##0.00;[Red]-#,##0.00;""', 'right', 11)]
    bk.dz.append(dict(p='出', up='hj', zy=zy, dh=I('dh'), js='js', hz='hz', bz2='bz', dj=I('dj'), bz=lambda j: f'TRIM(INDEX(出_cp,{j})&" "&INDEX(出_bb,{j}))'))
    bk.mx.append(dict(p='出', k='出_zd', cat=lambda j: '"出货收款"', zy=zy, who=bk.unit('出', no='""'), up='hj'))
    bk.obj_more = [('产量\n(吨)', lambda o, cd: f'SUMIFS(产_cl,产_ox,{o},{cd("产")})', W_F, lambda cd: f'SUMIFS(产_cl,{cd("产")})')]


# ---------- 自己的报表
def run_view(bk):
    """经营分析：钱、每吨、用量，每段 12 个月加全年"""
    ws = sheet(bk.wb, '经营分析', '经营分析 · 每吨赚多少、每吨用多少锌、气、电', '年份在【首页】选；可以只看一条生产线。收入按出货的吨数除，成本按生产日报的产量除，两边的吨数不一样是正常的（有的镀好还没拉走）。', [11] + [15] * 15, '30561E'); lab(ws, 'A3', '生产线 →'); choose(ws, 'B3', None, '选对象'); sel, ox = aux(ws, 'S', [('第几条', PICK('$B$3', '对象表')), ('条件', '=IF($T$1=0,">=0",$T$1)')])
    say(ws, 'C3', f'={UNIT}&IF($B$3="","　全厂（要看一条线，左边选）",IF({sel}=0,"　※ 没有这条生产线","　只看这条线：费用、领用、工资要选了生产线才算得到"))'); S = lambda col, m: f'SUMIFS({col},{col[0]}_ox,{ox},{AT(col[0], m)})'
    def amt(ks, m):
        return f'IF({sel}=0,' + '+'.join(('-' if k in INC else '') + gd(bk, k, MCOL(m)) for k in ks) + ',' + '+'.join(obj_sum(bk, sel, k, lambda p: AT(p, m), m) for k in ks) + ')'
    M = [('产量\n(吨)', lambda m: S('产_cl', m), W_F), ('出货\n(吨)', lambda m: S('出_du', m), W_F), ('加工、包料\n收入', lambda m: amt([JF, BL], m), MON), ('加收、其他', lambda m: amt([QTA], m), MON), ('卖锌渣\n锌灰', lambda m: amt([ZL], m), MON)] + [(t, (lambda k: lambda m: amt([k], m))(k), MON) for t, k in (('锌', XIN), ('天然气', QI), ('电费', DIAN), ('酸、助镀剂', SUAN), ('人工', REN), ('折旧', ZJF), ('其他生产\n费用', QTB), ('钢材', GANG))]
    def block(r, t, heads, cells, bg, sums=None):
        """cells(m, r, i)＝公式；m＝0 是全年那一行"""
        bar(ws, r, 'A', 'P', t, bg); head(ws, f'A{r + 1}', '月份', bg); ws.row_dimensions[r + 1].height = 48
        for i, h in enumerate(heads, 2):
            head(ws, (r + 1, i), h[0], bg)
        for m in list(range(1, 13)) + [0]:
            q = r + 1 + (m or 13); put(ws, f'A{q}', f'{m}月' if m else '全年', h='center', bold=not m, bg=None if m else SUB)
            for i, h in enumerate(heads, 2):
                f = cells(m, q, i); num(ws, f'{CL(i)}{q}', f'=IF({m}>看月,0,{f})' if m else '=' + f, h[2], bold=not m, bg=None if m else SUB, color=None if m else CUR)
        return r + 2
    a = block(5, '="一、"&年度&"年每个月（元）"', M + [('成本合计', None, MON), ('毛利', None, MON)], lambda m, q, i: (f'ROUND({M[i - 2][1](m)},{3 if i <= 3 else 2})' if m else f'ROUND(SUM({CL(i)}7:{CL(i)}18),{3 if i <= 3 else 2})') if i - 2 < len(M) else f'ROUND(SUM(G{q}:N{q}),2)' if i == 15 else f'ROUND(SUM(D{q}:F{q})-O{q},2)', GREEN)
    div = lambda x, y: f'IF({y}=0,0,ROUND({x}/{y},2))'; src = lambda q: q - 16                      # 第二段每一行对着第一段的哪一行
    T2 = [('每吨\n加工收入', lambda s: div(f'D{s}', f'C{s}')), ('加收、其他', lambda s: div(f'E{s}', f'C{s}')), ('卖渣灰\n(÷产量)', lambda s: div(f'F{s}', f'B{s}'))] + [(t, (lambda c: lambda s: div(f'{c}{s}', f'B{s}'))(c)) for t, c in zip(('锌', '天然气', '电费', '酸、助镀剂', '人工', '折旧', '其他生产\n费用', '钢材'), 'GHIJKLMN')] + [('每吨成本', lambda s: div(f'O{s}', f'B{s}')), ('每吨毛利', None), ('毛利率', lambda s: f'IF(SUM(D{s}:F{s})=0,0,P{s}/SUM(D{s}:F{s}))')]
    b = block(21, '二、每吨多少钱（元/吨）', [(t, None, RATE if t == '毛利率' else MON) for t, _ in T2], lambda m, q, i: T2[i - 2][1](src(q)) if T2[i - 2][1] else f'ROUND(SUM(B{q}:D{q})-M{q},2)', GREEN)
    Q3 = [('用锌\n(公斤)', '进_xk'), ('用气\n(立方米)', '产_yq'), ('用电\n(度)', '产_yd'), ('出锌灰\n(公斤)', '产_xh'), ('出锌渣\n(公斤)', '产_xz'), ('返镀\n(吨)', '产_fd')]; s3 = lambda q: q - 32; per = lambda c, nd=2: lambda q: f'IF(B{s3(q)}=0,0,ROUND({c}{q}/B{s3(q)},{nd}))'; rate = lambda x, y: lambda q: f'IF({y.format(q=q, s=s3(q))}=0,0,{x.format(q=q, s=s3(q))}/{y.format(q=q, s=s3(q))})'
    T3 = [('每吨用锌\n(公斤)', per('B'), MON), ('每吨用气\n(立方米)', per('C'), MON), ('每吨用电\n(度)', per('D'), MON), ('锌灰\n占用锌', rate('E{q}', 'B{q}'), RATE), ('锌渣\n占用锌', rate('F{q}', 'B{q}'), RATE), ('返镀率', rate('G{q}', 'B{s}'), RATE)]
    c3 = block(37, '三、用量、消耗（出锌灰、锌渣多，多半是锌锅温度、助镀的问题）', [(t, None, CNT if i < 5 else W_F) for i, (t, _) in enumerate(Q3)] + [(t, None, f) for t, _, f in T3] + [('平均\n上锌率', None, RATE)], lambda m, q, i: (f'ROUND({S(Q3[i - 2][1], m)},3)' if m else f'ROUND(SUM({CL(i)}39:{CL(i)}50),3)') if i <= 7 else T3[i - 8][1](q) if i <= 13 else (lambda x, y: f'IF({y}=0,0,{x}/{y}-1)')(*((S('出_sb', m), S('出_sh', m)) if m else (f'SUMIFS(出_sb,出_ox,{ox},{IN_("出", "(年零+1)")})', f'SUMIFS(出_sh,出_ox,{ox},{IN_("出", "(年零+1)")})'))), GREEN)
    hide(ws, 'S', 'T'); ws.freeze_panes = 'B5'; R = lambda c: f'经营分析!${c}$23:${c}$34'
    chart(ws, 'A54', '每吨收入和每吨成本（元）', '经营分析!$A$23:$A$34', [('每吨成本', R('M'))], [('每吨加工收入', R('B'))], w=33, h=7.8)
    return '$A$1:$P$70'


def buyer_view(bk):
    """客户分析：每个客户吨数、收入、均价、应收、在厂"""
    n = N_DW + 1; ws = sheet(bk.wb, '客户分析', '客户分析 · 谁的货多、单价多少、欠多少、厂里还有多少', '收入多的在上面。均价＝加工、包料的收入 ÷ 出货吨数（不含加收）。每种工件在厂多少，看【工件分析】选客户。', [6, 28] + [15] * 12, '30561E'); lab(ws, 'A3', '期间'); choose(ws, 'B3', '本月', PERIOD); lo, neg = aux(ws, 'S', [('期间起', LOW('$B$3')), ('几个负数', None)]); say(ws, 'C3', '=' + SPAN('$B$3'))
    u = lambda i: i if i <= N_DW else 0; per = lambda p: IN_(p, lo); S = lambda col, i, cd, *x: f'SUMIFS({col},{col[0]}_dx,{u(i)},{"".join(f"{a},{b}," for a, b in x)}{cd(col[0])})'; end = END; back = lambda k: lambda i, r, V: f'ROUND({S("来_" + k, i, end)}-{S("出_" + k, i, end)},{4 if k == "h1" else 2})'
    V = [('来料黑件\n(吨)', lambda i, r, V: S('来_h1', i, per), W_F), ('出货白件\n(吨)', lambda i, r, V: S('出_du', i, per), W_F), ('出货\n件数', lambda i, r, V: S('出_js', i, per, ('出_lx', '"<=2"')), CNT), ('加工、包料\n收入', lambda i, r, V: f'ROUND({S("出_jg", i, per)},2)', MON), ('加收、其他', lambda i, r, V: f'ROUND({S("出_hj", i, per)}-{S("出_jg", i, per)},2)', MON), ('期末应收', lambda i, r, V: f'INDEX(往_1_1,{i})', MON), ('在厂\n件数', back('j1'), CNT), ('在厂\n(吨)', back('h1'), W_F), ('黑件', lambda i, r, V: S('出_sh', i, per), W_F), ('白件', lambda i, r, V: S('出_sb', i, per), W_F)]
    J, R, cnt = ranked(ws, n, 6, n, 'V', [v[1] for v in V], lambda me: f'{me[3]}+{me[4]}+{me[0]}/10^3', lambda i: f'INDEX(单位表,{i})=""' if i <= N_DW else 'FALSE'); ws[neg.replace('$', '')].value = f'=COUNTIF({R[7]},"<-0.0005")'; bk.neg_in = f'客户分析!{neg}'
    H = [(V[0], 0), (V[1], 1), (V[2], 2), (V[3], 3), (V[4], 4), ('收入合计', None), ('占全部', None), ('均价\n(元/吨)', None), ('平均\n上锌率', None), (V[5], 5), (V[6], 6), (V[7], 7)]; at = {}
    for i, h in enumerate(['序', '客户'] + [h[0] if isinstance(h, tuple) else h for h, _ in H], 1):
        head(ws, (4, i), h, GREEN)
    ws.row_dimensions[4].height = 34; lab(ws, 'A5', '合'); lab(ws, 'B5', '合计'); st = Stamp(ws)
    calc = lambda r, j: {'收入合计': (f'=ROUND(F{r}+G{r},2)', MON), '占全部': (f'=IF($H$5=0,0,H{r}/$H$5)', RATE), '均价\n(元/吨)': (f'=IF(D{r}=0,0,ROUND(F{r}/D{r},2))', MON), '平均\n上锌率': (f'=IF({j[0]}=0,0,{j[1]}/{j[0]}-1)', RATE)}
    for k in range(0, n + 1):
        r = 5 + k; j = f'${J}{r}'; one = k > 0
        if one:
            st(r, 1, f'=IF({j}=0,"",{k})', 'a', h='center'); st(r, 2, f'=IF({j}=0,"",IF({j}={n},"（没选客户、没登记的）",INDEX(单位表,MIN({N_DW},{j}))))', 'b')
        zz = (f'IF({j}=0,0,INDEX({R[8]},{j}))', f'IF({j}=0,0,INDEX({R[9]},{j}))') if one else (f'SUM({R[8]})', f'SUM({R[9]})'); X = calc(r, zz)
        for i, (h, v) in enumerate(H, 3):
            f, fm = (f'=IF({j}=0,0,INDEX({R[v]},{j}))' if one else f'=ROUND(SUM({R[v]}),4)', h[2]) if v is not None else X[h]
            st(r, i, f, (i, one), fmt=fm, h='right', bold=not one or h == '收入合计', bg=None if one else SUB, color=None if one else CUR)
    dim(ws, f'C6:N{5 + n}', '$B6'); ws.conditional_formatting.add(f'M6:N{5 + n}', FormulaRule(formula=['M6<-0.0005'], font=RED, fill=WARN)); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:4'; print_to(bk, ws, 'N', f'5+{cnt}')


def piece_view(bk):
    """工件分析＋来料结存：全部客户，或选一个客户当来料对账表"""
    n = BN['工件'] + 1; ws = sheet(bk.wb, '工件分析', '工件分析、来料结存 · 客户的货进多少、出多少、厂里还有多少', '客户空着＝全部。选一个客户，就是跟他对来料的表，可以直接打印盖章。重量都是黑件过磅重；出货只算「加工费」的。', [22] + [11.5] * 8 + [12, 15, 12, 10, 16, 16], '30561E'); lab(ws, 'A3', '期间 →'); choose(ws, 'B3', '本月', PERIOD); join(ws, 'B3', 'C3'); lab(ws, 'D3', '客户 →'); choose(ws, 'E3', None, '选单位', show=False); join(ws, 'E3', 'G3')
    lo, dx, cx = aux(ws, 'S', [('期间起', LOW('$B$3')), ('客户', PICK('$E$3', '单位表')), ('条件', '=IF($E$3="",">=0",IF($T$2=0,-1,$T$2))')]); say(ws, 'H3', f'={SPAN("$B$3")}&IF($E$3="","　全部客户",IF({dx}=0,"　※ 这个客户没登记",""))'); per, bef = (lambda p: IN_(p, lo)), (lambda p: BE(p, lo))
    S = lambda col, i, cd, *x: f'SUMIFS({col},{col[0]}_gj,{i if i < n else 0},{col[0]}_dx,{cx},{"".join(f"{a},{b}," for a, b in x)}{cd(col[0])})'
    V = [lambda i, r, V, k=k, d=d: f'ROUND({S("来_" + k, i, bef)}-{S("出_" + k, i, bef)},{d})' for k, d in (('j1', 2), ('h1', 4))] + [lambda i, r, V, c=c: S(c, i, per) for c in ('来_j1', '来_h1', '出_j1', '出_h1')] + [lambda i, r, V: S('出_du', i, per), lambda i, r, V: f'ROUND({S("出_jg", i, per)},2)', lambda i, r, V: S('出_sh', i, per), lambda i, r, V: S('出_sb', i, per)]
    J, R, cnt = ranked(ws, n, 7, n, 'V', V, lambda me: '1', lambda i: f'INDEX(工件表,{i})=""' if i < n else 'FALSE'); st = Stamp(ws)
    for a, b, t in (('A', 'A', '工件类别'), ('B', 'C', '期初在厂'), ('D', 'E', '来料（减退回）'), ('F', 'G', '出货'), ('H', 'I', '期末在厂'), ('J', 'J', '出货白件\n(吨)'), ('K', 'K', '加工、包料\n收入'), ('L', 'L', '均价\n(元/吨)'), ('M', 'M', '平均\n上锌率'), ('N', 'N', '正常范围'), ('O', 'O', '提醒')):
        head(ws, f'{a}4', t, GREEN); head(ws, f'{b}4', None if a != b else t, GREEN)
        if a == b:
            head(ws, f'{a}5', None, GREEN); ws.merge_cells(f'{a}4:{a}5')
        else:
            ws.merge_cells(f'{a}4:{b}4'); head(ws, f'{a}5', '件数', GREEN); head(ws, f'{b}5', '吨', GREEN)
    ws.row_dimensions[4].height = 22; ws.row_dimensions[5].height = 18; lab(ws, 'A6', '合计'); b_ = bk.src
    for k in range(0, n + 1):
        r = 6 + k; j = f'${J}{r}'; one = k > 0; g = lambda v: f'IF({j}=0,0,INDEX({R[v]},{j}))' if one else f'SUM({R[v]})'; kw = dict(h='right', bold=not one, bg=None if one else SUB, color=None if one else CUR)
        if one:
            st(r, 1, f'=IF({j}=0,"",IF({j}={n},"（没写、没登记的）",INDEX(工件表,MIN({n - 1},{j}))))', 'a')
        for c, f, fm in (('B', g(0), CNT), ('C', g(1), W_F), ('D', g(2), CNT), ('E', g(3), W_F), ('F', g(4), CNT), ('G', g(5), W_F), ('J', g(6), W_F), ('K', g(7), MON)):
            st(r, CI(c), f'=ROUND({f},4)', (c, one), fmt=fm, **kw)
        st(r, 8, f'=ROUND(B{r}+D{r}-F{r},2)', ('h', one), fmt=CNT, **{**kw, 'bold': True}); st(r, 9, f'=ROUND(C{r}+E{r}-G{r},4)', ('i', one), fmt=W_F, **{**kw, 'bold': True}); st(r, 12, f'=IF(J{r}=0,0,ROUND(K{r}/J{r},2))', ('l', one), fmt=MON, **kw); st(r, 13, f'=IF({g(8)}=0,0,{g(9)}/{g(8)}-1)', ('m', one), fmt=RATE, **kw)
        lim = lambda c: f'INDEX(工件{c},MIN({n - 1},{m1(j)}))'; st(r, 14, f'=IF(OR({j}=0,{j}={n}),"",TEXT({lim("低")},"0.0%")&"～"&TEXT({lim("高")},"0.0%"))' if one else None, ('n', one), h='center', size=9, bg=None if one else SUB)
        st(r, 15, f'=IF({j}=0,"",IF(OR(H{r}<-0.005,I{r}<-0.0005),"※ 出的比来的多",IF(OR(M{r}=0,{j}={n}),"",IF(OR(M{r}<{lim("低")},M{r}>{lim("高")}),"△ 上锌率不正常",""))))' if one else None, ('o', one), size=9, bg=None if one else SUB)
    dim(ws, f'B7:M{6 + n}', '$A7'); marks(ws, f'O7:O{6 + n}'); ws.conditional_formatting.add(f'H7:I{6 + n}', FormulaRule(formula=['H7<-0.0005'], font=RED, fill=WARN)); ws.freeze_panes = 'B7'; e = 7 + n; put(ws, f'A{e + 1}', '="我方（盖章）：　　　　　　　　　　　　　　　　"&IF($E$3="","",$E$3)&"（盖章）："', box=False)
    return f'$A$1:$O${e + 1}'


def views(bk):
    b = bk.wb['取_基础']                                               # 每种工件的上锌率范围（没写就用参数）
    for t, k, p in (('低', '工低', '锌低'), ('高', '工高', '锌高')):
        c = CL(bk.next); bk.next += 1; head(b, f'{c}4', '工件' + t); bk.name('工件' + t, f'取_基础!${c}${T0}:${c}${T0 + BN["工件"] - 1}')
        for r in range(T0, T0 + BN['工件']):
            s = bk.src(JC, f'${B[k]}{r}'); b[f'{c}{r}'].value = f'=IF({s}="",参_{p},N({s}))'
    a = {'经营分析': run_view(bk)}; buyer_view(bk); a['工件分析'] = piece_view(bk); A = lambda c, m: f'INDEX(经营分析!${c}${{}}:${c}${{}},{m})'; pre = lambda f: f'IF(看月=1,0,{f})'; q = lambda col, cd: f'ROUND(SUMIFS({col},{cd(col[0])}),3)'; mo = lambda p: f'{p}_ym,看年月'; yr = lambda p: IN_(p, '(年零+1)'); last = lambda p: f'{p}_ym,看年月-1'
    dv = lambda x, y: f'IF({y}=0,0,ROUND({x}/{y},2))'; cost = [XIN, QI, DIAN, SUAN, REN, ZJF, QTB, GANG]; C_ = lambda col: '(' + '+'.join(gd(bk, k, col) for k in cost) + ')'; G_ = lambda col: f'-({gd(bk, JF, col)}+{gd(bk, BL, col)})'; lm = lambda ks, s: f'{s}(' + '+'.join(f'INDEX(_账!$E${bk.pos[k]}:$P${bk.pos[k]},MAX(1,看月-1))' for k in ks) + ')'
    kpi = [('产量(吨)', q('产_cl', mo), pre(q('产_cl', last)), q('产_cl', yr), W_F), ('出货(吨)', q('出_du', mo), pre(q('出_du', last)), q('出_du', yr), W_F), ('每吨加工\n收入', dv(G_('S'), q('出_du', mo)), pre(dv(lm([JF, BL], '-'), q('出_du', last))), dv(G_('T'), q('出_du', yr)), MON), ('每吨\n生产成本', dv(C_('S'), q('产_cl', mo)), pre(dv(lm(cost, ''), q('产_cl', last))), dv(C_('T'), q('产_cl', yr)), MON)]
    left = lambda k, cd: f'ROUND(SUMIFS(来_{k},{cd("来")})-SUMIFS(出_{k},{cd("出")}),3)'; by = lambda p: f'{p}_ym,">0",{p}_ym,"<"&年零'
    return dict(areas=a, kpi=kpi, cards=[('客户的货\n在厂(吨)', left('h1', END), left('h1', by), W_F), ('客户的货\n在厂(件)', left('j1', END), left('j1', by), CNT)],
        checks=[('来料结存有没有负数', f'=IF({bk.neg_in}=0,"✔ 没有","※ 有 "&{bk.neg_in}&" 个客户出的比来的多")', '到【客户分析】看「在厂」是红字的：多半是来料漏登、客户选错，或启用时在厂的没录「期初在厂」。'), ('有产量的月份有没有录领锌', '=IF(OR(SUMIFS(产_cl,产_ym,看年月)=0,SUMIFS(进_xk,进_ym,看年月)>0),"✔ 有","△ 这个月有产量，没有录锌锭领用")', '在【进货领用】录领用，不然这个月成本少算锌。')],
        seen=[('经营分析', '生产线（空着＝全厂）', '每个月产量、收入、成本；每吨收入、每吨成本、每吨毛利；每吨用多少锌、气、电，锌灰锌渣占用锌的比例。'), ('客户分析', '期间', '每个客户来料、出货、收入、均价、还欠多少、厂里还有多少。'), ('工件分析', '期间、客户', '每种工件的期初在厂、来料、出货、期末在厂，均价、上锌率。选一个客户就是来料对账表，可以打印盖章。')],
        how=[('加工费收入', '出货结算那天', '客户拉走那一天算收入、算应收；镀好还没拉走的不算。加收、卖锌渣锌灰另外一行，不混进每吨加工费。'), ('每吨成本', '成本 ÷ 生产日报的产量', '锌、酸、助镀剂按领用（含盘点差额），气费、电费按费用登记的日期，人工按工资表，折旧自动。电费单晚一个月来的，日期填用电的那个月才准。'), ('每吨用锌', '领用和盘点的锌 ÷ 产量', '锌锅里的锌领了还没用完也算用掉，所以月底要盘一次，录「盘点」。'), ('来料结存', '来料 － 退回 － 出货', '只减类型是「加工费」的出货，按黑件重减。只记数量，客户的货不算我们的存货。')])
