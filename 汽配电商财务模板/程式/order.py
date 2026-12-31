"""订单引擎：①订单登记一行的公式 ②基础资料里店铺、仓库、代工价的核对 ③取数、入账、凭证、对账单。
一行怎么算（金额都含税）：
  实际收入＝成交额－退款；净数＝数量－退回来能再卖的数量
  商品成本＝净数 × 单价：自仓、海外仓用那一天的移动加权价（海外仓的头程、关税在调拨、采购时已加进去），代工直发用代工价表
  平台扣点、推广佣金＝实际收入 × 店铺（或商品）的费率；尾程、操作、包装＝每单的钱（同一天同一仓同一订单号只算第一行）＋每件的钱 × 数量；头程先估＝净数 × 每件标准
  后面「改成」那几格有填就用填的（填 0 也算）
怎么记：平台货款（店铺欠我们）＝收入－扣点－佣金；代工货款、尾程、操作费欠仓库那一栏写的单位；包装、先估的头程、没写欠谁的 → 预提费用。"""
from kit_e import *
from kit_v import *
from lay import *

FEES = [('扣点', '扣改', C_FEE, 'kd'), ('佣金', '佣改', C_KOL, 'yj'), ('头程', '头改', C_HEAD, 'tc'), ('尾程', '尾改', C_SHIP, 'yf'), ('操作', '操改', C_HAND, 'cz'), ('包装', '包改', C_PACK, 'bz')]      # (栏, 改成的栏, 科目, 取数的键)
sh_unit = lambda o: f'IF({o}=0,0,{UN0}+{o})'                          # 第几个店铺 → 第几个往来单位


# ---------- 一、录入
def order_rows(c, F):
    n, up = c.n, c.up; ox, hx, w1, lx, q = c['ox'], c['hx'], c['w1'], c['lx'], n('数量'); O = lambda k: at(m1(ox), k); W = lambda k: f'N({at(m1(w1), k)})'
    F['ox'] = '=' + mt(c['对象'], jc('对象')); F['hx'] = '=' + mt(c['货品'], jc('货品')); F['ym'] = c.ym()
    F['w1'] = f'=IF({c["仓库"]}<>"",{mt(c["仓库"], jc("仓库"))},IF({ox}=0,0,{mt(O("象仓"), jc("仓库"))}))'
    ty = at(m1(w1), '仓类'); F['lx'] = f'=IF({w1}=0,0,IF({ty}="{WT[2]}",3,IF({ty}="{WT[1]}",2,1)))'; F['u2'] = f'=IF({w1}=0,0,{mt(at(m1(w1), "仓单"), jc("单位"))})'
    F['净数'] = f'=ROUND({q}-{n("退数")},4)'; F['g'] = f'=IF(OR({c["ym"]}=0,{hx}=0,{w1}=0,{lx}=3),0,{SK(w1, hx)})'
    # 代工价：键＝(仓×货)×10^5＋从哪天起，取这一天以前最后一次的
    k0 = f'{SK(w1, hx)}*10^5'; dk = jc('代键'); F['dg'] = f'=IF({lx}<>3,0,IF(OR({hx}=0,{c["ym"]}=0),0,_xlfn.MAXIFS({dk},{dk},">="&{k0},{dk},"<="&({k0}+INT({n("日期")})))))'
    ref = f'N({at(m1(hx), "货参")})'; stock = cost_pick(c, F); F['成价'] = f'=IF({lx}=3,IF({c["成改"]}<>"",{n("成改")},IF({hx}=0,0,IF({c["dg"]}=0,{ref},N(INDEX({jc("代价")},MATCH({c["dg"]},{dk},0)))))),{stock})'
    # 每单的钱：同一天、同一仓、同一订单号只算第一行；没写订单号的一行算一单。s0：这一天以前到第几行（从那下面开始找，不用整张表找一遍），s1：这个订单第一行在第几行
    F['dk'] = f'=IF(OR({c["单号"]}="",{c["ym"]}=0),"",{ox}&"#"&TRIM({c["单号"]})&"#"&{w1}&"#"&INT({n("日期")}))'; s0, s1 = same_day(c, 'dk'); F['s0'] = f'=IF({c["dk"]}="",0,{s0})'; F['s1'] = f'=IF({c["dk"]}="",0,{s1(c["s0"])})'
    seg = lambda k: f'INDEX({span(DD, k)},{c["s1"]}):{c[k]}'               # 从这个订单的第一行看到这一行（改数量不用整张表重新找订单号）
    F['fd'] = f'=IF(OR({q}<=0,{w1}=0),0,IF({c["s1"]}=0,1,IF({c["s1"]}=ROW()-3,1,IF(COUNTIFS({seg("s1")},{c["s1"]},{seg("数量")},">0")>1,0,1))))'
    F['收入'] = c.on(f'ROUND(ROUND({n("成交")},2)-ROUND({n("退款")},2),2)'); F['成本'] = c.on(f'ROUND({c["净数"]}*{c["成价"]},2)'); sr, big = c['收入'], f'IF({hx}=0,0,N({at(m1(hx), "件加")}))'; per = f'MAX(0,{q})'
    auto = dict(扣点=f'IF({ox}=0,0,{sr}*N({O("象扣")}))', 佣金=f'{sr}*IF(IF({hx}=0,"",{at(m1(hx), "商佣")})<>"",N({at(m1(hx), "商佣")}),IF({ox}=0,0,N({O("象佣")})))', 头程=f'IF({w1}=0,0,{c["净数"]}*{W("件头")})', 尾程=f'IF({w1}=0,0,{c["fd"]}*{W("单运")}+{per}*({W("件运")}+{big}))', 操作=f'IF({w1}=0,0,{c["fd"]}*{W("单操")}+{per}*{W("件操")})', 包装=f'IF({w1}=0,0,{c["fd"]}*{W("单包")})')
    for k, m, *_ in FEES:
        F[k] = c.on(f'ROUND(IF({c[m]}<>"",{n(m)},{auto[k]}),2)')
    F['利润'] = c.on(f'ROUND({sr}-{c["成本"]}-' + '-'.join(c[k] for k, *_ in FEES) + ',2)'); F['利率'] = c.on(f'IF({sr}<=0,"",{c["利润"]}/{sr})'); F['台'] = f'=IF({ox}=0,"",{O("象台")}&"")'
    F['ji'] = f'=IF({c["有"]}=0,0,IF({c["利润"]}<0,1,IF({sr}<=0,0,IF({c["利润"]}<{sr}*N({pm("利线")}),2,0))))'                          # 1 亏本 2 利润低（变色用）
    dup = f'IF(OR({q}<=0,{c["s1"]}=0,{c["s1"]}=ROW()-3),FALSE,COUNTIFS({seg("s1")},{c["s1"]},{seg("hx")},{hx},{seg("数量")},">0")>1)'
    return c.day() + [(f'{c["对象"]}=""', '"※没选店铺（不知道哪个平台欠我们钱）"')] + [(f'{ox}=0', '"※店铺没登记，请加到【基础资料】"'), (f'{c["货品"]}=""', '"※没选商品"'), (f'{hx}=0', '"※商品没登记，请加到【基础资料】"'), (f'AND({c["仓库"]}<>"",{w1}=0)', '"※仓库没登记，请加到【基础资料】"'), (f'{w1}=0', '"※没选发货仓，店铺也没设平常用的仓（成本、运费算不出来）"'),
        (f'AND({q}=0,{n("成交")}=0,{n("退款")}=0,{n("退数")}=0)', '"※数量、成交额都没填"'), (f'AND({q}=0,{n("成交")}<>0)', '"※没填数量（成本、运费没算）"'), (f'IF(ISNUMBER({c["单号"]}),{c["单号"]}>10^15,FALSE)', '"※订单号太长变成数字，后几位错了：先把这一栏设成文本再贴"'), (f'OR({n("退款")}<0,{n("退数")}<0)', '"※退款、退回数量要填正数"'), (f'AND({n("成交")}>0,{n("退款")}>{n("成交")})', '"※退款比成交额还多"'), (f'AND({q}>0,{n("退数")}>{q})', '"※退回来的比卖出去的多"'),
        (f'AND({lx}=3,{c["dg"]}=0,{c["成改"]}="")', '"※代工价没登记（先用参考成本），请加到【基础资料】"'), (f'AND({lx}=3,{c["u2"]}=0)', '"※这个代工仓没写欠哪个代工厂，去【基础资料】仓库那一块填"'), (f'AND({lx}<>3,{c["成改"]}<>"")', '"△不是代工直发，成本照库存算，「代工价改成」没有用到"'), (dup, '"△同一天同一订单同一商品录了两行，重复了吗"'), (cost_new(c), '"△这个仓还没进过这种货，成本先用参考价"'), (f'AND({q}>0,{n("成交")}=0)', '"△成交额是 0（补发、赠品就没关系）"'),
        (f'{c["ji"]}=1', '"△亏本"'), (f'{c["ji"]}=2', f'"△利润率低于 "&TEXT({pm("利线")},"0%")')]


def base_checks():
    """基础资料：平台、店铺、仓库、商品、代工价"""
    neg = lambda *ks: lambda q: 'OR(' + ','.join(f'N({q(k)})<0' for k in ks) + ')'; rate = lambda k: lambda q: f'OR(N({q(k)})<0,N({q(k)})>=1)'; no = lambda k, t: lambda q: f'AND({q(k)}<>"",IFERROR(MATCH({q(k)},{jc(t)},0),0)=0)'
    return {'台核': ('平台', []), '象核': ('对象', [(lambda q: f'{q("象台")}=""', '"※没选平台"'), (no('象台', '平台'), '"※平台没登记"'), (rate('象扣'), '"※扣点要填 5% 这样"'), (rate('象佣'), '"※佣金要填 10% 这样"'), (no('象仓', '仓库'), '"※仓库没登记"'), (lambda q: f'{q("象扣")}=""', '"△扣点没填，按 0 算"'), (lambda q: f'{q("象仓")}=""', '"△没选平常用的仓，订单要一行一行选"')]),
            '仓核': ('仓库', [(lambda q: f'{q("仓类")}=""', '"※没选类型（先当自仓）"'), (lambda q: f'AND({q("仓类")}="{WT[2]}",{q("仓单")}="")', '"※代工直发要写欠哪个代工厂"'), (no('仓单', '单位'), '"※单位没登记"'), (neg('单运', '件运', '单操', '件操', '单包', '件头'), '"※金额不能是负数"')]),
            '货核': ('货品', [(rate('商佣'), '"※佣金要填 10% 这样"'), (neg('件加', '货参'), '"※金额不能是负数"')]), '货归': lambda q: f'IF({q("货品")}="","","{PLC[C_GOODS]}")',
            '代键': lambda q: f'IF(COUNTA({q("代仓")}:{q("代价")})=0,"",IF(OR(IFERROR(MATCH({q("代仓")},{jc("仓库")},0),0)=0,IFERROR(MATCH({q("代货")},{jc("货品")},0),0)=0,NOT(ISNUMBER({q("代价")}))),-ROW(),{SK(f'MATCH({q("代仓")},{jc("仓库")},0)', f'MATCH({q("代货")},{jc("货品")},0)')}*10^5+INT(N({q("代起")}))))',
            '代核': ('代键', [(lambda q: f'{q("代键")}<0', '"※仓库、商品要登记过，价钱要填"'), (lambda q: f'INDEX({jc("仓类")},MATCH({q("代仓")},{jc("仓库")},0))<>"{WT[2]}"', '"※这个仓不是代工直发"')])}


def std_patch(sh, c, F, Z):
    """标准表里跟店铺货款有关的：归到「平台货款」的，欠款的是选的店铺，不用另外选单位"""
    if sh == ZJ:
        F['dx'] = f'=IF({c["gm"]}={PLA},{sh_unit(c["ox"])},{mt(c["单位"], jc("单位"))})'
        Z = [(a, '"※平台结算要选是哪个店铺（要登记过）"') if f'{c["gm"]}={PLA},' in a else (a, b) for a, b in Z]
    if sh == FL:
        F['dx'] = f'=IF(OR({c["jm"]}={PLA},{c["dm"]}={PLA}),{sh_unit(c["ox"])},{mt(c["单位"], jc("单位"))})'
        Z = [(f'AND(OR({c["jm"]}={PLA},{c["dm"]}={PLA}),{c["ox"]}=0)', '"※科目是平台货款，要选是哪个店铺"')] + Z
    if sh == JH:                                                    # 代工直发的仓不放库存
        bad = lambda w: f'IF({w}=0,FALSE,{at(m1(w), "仓类")}="{WT[2]}")'; Z = [(a.replace('>0.005', '>=1'), b) if '先用后进' in b else (a, b) for a, b in Z]; Z = Z[:-1] + [(bad(c['w1']), '"※代工直发的仓不放库存，换一个仓"'), (bad(c['w2']), '"※代工直发的仓不放库存，换一个仓"')] + Z[-1:]
    return Z


def auto_rows(wb):
    """店铺自动变成往来单位（单位那一块最后几行），启用日没结的货款自动进期初"""
    ws, qc, X = wb[JC], wb[QC], ocols(); st, sq = Stamp(ws), Stamp(qc); shop = lambda i: f'{JC}!${B["对象"]}${T0 + i}'
    for i in range(N_OB):
        r = T0 + UN0 + i; s = shop(i).split('!')[1]; st(r, CI(B['单位']), f'=IF({s}="","",{s})', 'a', bg=AUTO, color='7F7F7F'); st(r, CI(B['单类']), f'=IF({s}="","","平台店铺")', 'b', bg=AUTO, color='7F7F7F', h='center'); st(r, CI(B['单备']), f'=IF({s}="","","自动带过来的店铺，不用填")', 'a'); st(r, CI(B['单票']), None, 'a')
        r = T0 + N_WQ - N_OB + i; p = f'{JC}!${B["象初"]}${T0 + i}'; sq(r, 5, f'=IF({shop(i)}="","",{shop(i)})', 'a', bg=AUTO, color='7F7F7F')
        for t in QW + QF:
            sq(r, CI(X[t]), f'=IF({shop(i)}="",0,N({p}))' if t == '平台货款' else None, 'm', bg=AUTO, h='right', fmt=MZ, color='7F7F7F')
        sq(r, CI(X['往核']), f'=IF({shop(i)}="","","自动带过来的，不用填")', 'a')
    n = lambda k, last: DefinedName(k, attr_text=f'{JC}!${B["单位"]}${T0}:INDEX({JC}!${B["单位"]}${T0}:${B["单位"]}${last},IFERROR(LOOKUP(1,0/({JC}!${B["单位"]}${T0}:${B["单位"]}${last}<>""),ROW({JC}!${B["单位"]}${T0}:${B["单位"]}${last}))-{T0 - 1},1))'); wb.defined_names['录_单位'] = n('录_单位', T0 + UN0 - 1)
    ws = wb[DD]; c = C[DD]; j, z = f'${c["ji"]}{T0}', EDGE                 # 亏本红、利润低橙
    for r in range(T0, ws.max_row + 1):                             # 利润、利润率：浅绿底、粗体，一眼看到
        for k in ('利润', '利率'):
            q = ws[f'{c[k]}{r}']; q.font, q.fill = ft(10, True, '1E6B3A'), PatternFill('solid', fgColor='FFE8F5EC')
        for k in ('头程', '扣点', '佣金', '尾程', '操作', '包装'):
            ws[f'{c[k]}{r}'].font = ft(10)
    for a, b, bold in (('收入', '包装', False), ('利润', '利率', True)):
        for k, col, bg in ((1, 'FFC00000', 'FFFFD7D7'), (2, 'FFC55A11', 'FFFCE4D6')):
            ws.conditional_formatting.add(f'{c[a]}{T0}:{c[b]}{z}', FormulaRule(formula=[f'{j}={k}'], font=Font(color=col, bold=bold), **({'fill': PatternFill(bgColor=bg)} if bold else {})))


# ---------- 二、报表本取数、入账
def order_bases(bk):
    return [('平台表', '平台', 't'), ('对象台', '象台', 't'), ('仓库类', '仓类', lambda s, at, r: f'IF({s}="{WT[2]}",3,IF({s}="{WT[1]}",2,1))'), ('仓库单', '仓单', 't'), ('货品参', '货参', 'n')]


def order_core(bk, caps):
    n, z, f, t = 'n', 'z', 'f', 't'; N_ = lambda k: lambda v, r: f'IF({v["ym"]}=0,0,ROUND(N({bk.src(DD, "$" + C[DD][k] + str(r))}),2))'
    CONST = [C_SALE, C_BACK, C_GOODS] + [x[2] for x in FEES] + [PLA, STK, AP, EST]
    cols = [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('ox', '店铺序', z, 'ox'), ('no', '订单号', t, '单号'), ('hx', '商品序', z, 'hx'), ('w1', '仓库序', z, 'w1'), ('lx', '仓库类型', z, 'lx'), ('u2', '仓库欠谁', z, 'u2'), ('sl', '数量', z, '数量'), ('jl', '净数', z, '净数'), ('fd', '算一单', z, 'fd'), ('cj', '成交额', f, N_('成交')), ('tk', '退款', f, N_('退款')), ('sr', '实际收入', z, '收入'), ('cb', '商品成本', z, '成本')] + [(k, a, z, a) for a, _, _, k in FEES] + [('lr', '利润', z, '利润'),
        ('hs', '商品序(库存)', f, lambda v, r: f'IF(OR({v["lx"]}=3,{v["w1"]}=0),0,{v["hx"]})'), ('kc', '出库成本', f, lambda v, r: f'IF({v["lx"]}=3,0,{v["cb"]})'), ('dx', '店铺单位序', f, lambda v, r: sh_unit(v['ox'])), ('ys', '平台该结', f, lambda v, r: f'ROUND({v["sr"]}-{v["kd"]}-{v["yj"]},2)'), ('qf', '欠仓库、代工厂', f, lambda v, r: f'ROUND(IF({v["lx"]}=3,{v["cb"]},0)+IF({v["u2"]}=0,0,{v["yf"]}+{v["cz"]}),2)'), ('yt', '预提', f, lambda v, r: f'ROUND({v["tc"]}+{v["bz"]}+IF({v["u2"]}=0,{v["yf"]}+{v["cz"]},0),2)'),
        col_ak(3, on=''), ('a2', '仓库往来键', f, lambda v, r: f'IF({v["qf"]}=0,0,{PKEY(2, v["u2"])})'), col_dz('ak'), col_dz('a2', k='z2'),
        ('ck', '列出来', f, lambda v, r: f'IF(OR({v["ym"]}<={OPEN},{v["rq"]}<查_起,{v["rq"]}>查_止),0,IF(OR(AND(查_店<>0,{v["ox"]}<>查_店),AND(查_仓<>0,{v["w1"]}<>查_仓),AND(查_单<>"",{v["no"]}<>查_单),CHOOSE(查_看,FALSE,{v["lr"]}>=0,OR({v["sr"]}<=0,{v["lr"]}>={v["sr"]}*参_利线),{v["tk"]}=0)),0,IF(查_序=2,ROUND({v["lr"]}*100,0)+10^10,{v["rq"]})*10^5+{RW}))'),
        ('gg', '分摊广告', f, lambda v, r: f'IF(OR({v["ym"]}<商_起,{v["ym"]}>看年月,{v["ox"]}=0),0,{v["sr"]}*INDEX(店_率,{m1(v["ox"])}))')] + [(f'k{k}', CODES[k], f, lambda v, r, k=k: str(k)) for k in CONST]
    L = mirror(bk, '取_订单', '单', DD, caps[DD], cols); ws = bk.wb['取_订单']
    for k in CONST:                                                 # 科目码一整栏都一样：写成数字就好，不用公式
        for r in range(5, 5 + caps[DD]):
            ws[f'{L[f"k{k}"]}{r}'].value = k
    bk.const.update({('单', f'k{k}'): k for k in CONST}); bk.ox.add('单'); bk.gl += [('单', f'k{k}', a, s, {k}) for k, a, s in [(C_SALE, 'cj', -1), (C_BACK, 'tk', 1), (C_GOODS, 'cb', 1)] + [(x[2], x[3], 1) for x in FEES] + [(PLA, 'ys', 1), (STK, 'kc', -1), (AP, 'qf', -1), (EST, 'yt', -1)]]
    bk.pty[3].append(('单', 'ak', 'ys', 1, '增')); bk.pty[2].append(('单', 'a2', 'qf', 1, '增')); bk.inv[1].append(('单', 'sr', 'dx')); bk.inv[2].append(('单', 'qf', 'u2')); bk.out.append(dict(p='单', hx='hs', by='hx', w='w1', sl='jl', cb='kc'))
    # 每月两张汇总凭证：收入（每个店铺一行）、成本（每个仓库欠谁一行）
    M = '单_ym,看年月'; K = lambda k, a, s: ('码', '单', f'k{k}', a, s, {k}); whu = lambda w: f'IF(INDEX(仓库单,{w})="","没登记的单位",INDEX(仓库单,{w}))'
    bk.sums.append(('本月订单收入、平台扣款', [('式', PLA, f'INDEX(对象表,{o})&""', f'SUMIFS(单_ys,单_ox,{o},{M})', 1) for o in range(1, N_OB + 1)] + [('式', PLA, '"没登记的单位"', f'SUMIFS(单_ys,单_ox,0,{M})', 1), K(C_FEE, 'kd', 1), K(C_KOL, 'yj', 1), K(C_BACK, 'tk', 1), K(C_SALE, 'cj', -1)]))
    bk.sums.append(('本月订单成本、运费', [K(C_GOODS, 'cb', 1)] + [K(x[2], x[3], 1) for x in FEES[2:]] + [K(STK, 'kc', -1)] + [('式', AP, whu(w), f'SUMIFS(单_qf,单_w1,{w},{M})', -1) for w in range(1, N_WH + 1)] + [K(EST, 'yt', -1)]))
    I = lambda k: lambda j: f'INDEX(单_{k},{j})'; hp = lambda j: f'INDEX(货品表,{m1(f"INDEX(单_hx,{j})")})'; nm = lambda j: f'IF(INDEX(单_hx,{j})=0,"没登记的商品",{hp(j)})'
    bk.dz += [dict(p='单', up='ys', zy=lambda j: f'IF(INDEX(单_tk,{j})<>0,"退款 ","")&{nm(j)}', dh=I('no'), sl=I('jl')), dict(p='单', k='单_z2', up='qf', zy=lambda j: f'IF(INDEX(单_lx,{j})=3,"代工直发 ","运费、操作费 ")&{nm(j)}', dh=I('no'), sl=I('sl'))]
    # 平台到账的凭证、账户明细写店铺名
    shop = lambda p: lambda j: f'IF(INDEX({p}_ox,{j})=0,"",INDEX(对象表,{m1(f"INDEX({p}_ox,{j})")}))'
    for s in bk.vsrc:
        if s['p'] == '资' and s['am'] == 'je':
            old = s['c'][1]; s['c'] = (s['c'][0], lambda j: f'IF(INDEX(资_gm,{j})={PLA},{shop("资")(j)},{old(j)})')
    who = bk.mx[0]['who']; bk.mx[0]['who'] = lambda j: f'IF(INDEX(资_gm,{j})={PLA},{shop("资")(j)},{who(j)})'
    unit_list(bk)


def unit_list(bk):
    """对账单的下拉：往来单位后面接着店铺，中间的空行跳过"""
    b = bk.wb['取_基础']; a, c = CL(bk.next), CL(bk.next + 1); bk.next += 2; u = bk.base['单位表']; e = T0 + N_DW - 1; head(b, f'{a}4', '第几个有字的'); head(b, f'{c}4', '单位（没有空行）')
    for r in range(T0, e + 1):
        b[f'{a}{r}'].value = f'=N({a}{r - 1})+IF({u}{r}="",0,1)'; b[f'{c}{r}'].value = f'=IF(ROW()-4>${a}${e},"",INDEX(${u}${T0}:${u}${e},MATCH(ROW()-4,${a}${T0}:${a}${e},0)))'
    bk.wb.defined_names['选单位'] = DefinedName('选单位', attr_text=f'取_基础!${c}${T0}:INDEX(取_基础!${c}${T0}:${c}${e},MAX(1,取_基础!${a}${e}))')
