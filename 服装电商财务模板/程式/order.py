"""订单引擎：①订单登记一行的公式 ②基础资料里店铺、SKU、仓库、代发价的核对 ③外币移动平均（隐藏表 _外币）④取数、入账、凭证、对账单。
一行怎么算（金额都含税）：
  成交额、退款、扣点、手续费、售后罚款是订单的币种，乘汇率折成人民币；全托管店铺成交额空着＝数量 × 供货价
  实际收入＝成交额－退款；净数＝数量－退回来能再卖的数量；商品成本＝净数 × 单价（自仓、平台仓用那一天的移动加权价，工厂代发用代发价表）
  国际运费按店铺每件先估；快递、操作、包装＝每单的钱（同一天同一仓同一订单号只算第一行，汇总成一行的照填的几单算）＋每件的钱 × 数量
  后面「改成」那几格有填就用填的（填 0 也算）
怎么记：该付我们的＝收入－扣点－手续费－罚款：选了客户的记客户欠（应收账款），没选的记店铺欠（平台货款）；代发货款、快递、操作费欠仓库那一栏写的单位；国际运费、包装、没写欠谁的 → 预提费用。
外币：欠款和外币账户都用移动平均。收外币欠款：照当天汇率进账户，照平均入账汇率冲欠款；结汇：照银行汇率进人民币账户，照账户平均汇率出账；差额都进汇兑损益。"""
from kit_e import *
from kit_v import *
from lay import *

FEES = [('扣点', '扣改', C_FEE, 'kd'), ('手续', '手改', C_PAY, 'sx'), ('罚款', None, C_FINE, 'fa'), ('国际', '际改', C_INTL, 'gj'), ('快递', '快改', C_SHIP, 'yf'), ('操作', '操改', C_HAND, 'cz'), ('包装', '包改', C_PACK, 'bz')]      # (栏, 改成的栏, 科目, 取数的键)；前三项平台直接从货款里扣
PLATF = FEES[:3]
sh_unit = lambda o: f'IF({o}=0,0,{UN0}+{o})'                          # 第几个店铺 → 第几个往来单位
ccy0 = lambda x: chain([(f'{x}="{t}"', str(i)) for i, t in enumerate(CCY, 1)], '0')


# ---------- 一、录入
def order_rows(c, F):
    n = c.n; ox, hx, w1, lx, ms, dx, cy, rt, q = c['ox'], c['hx'], c['w1'], c['lx'], c['ms'], c['dx'], c['cy'], c['rt'], n('数量'); O = lambda k: at(m1(ox), k); W = lambda k: f'N({at(m1(w1), k)})'; G = lambda k: at(m1(hx), k)
    F['ox'] = '=' + mt(c['对象'], jc('对象')); F['dx'] = '=' + mt(c['单位'], jc('单位')); F['hx'] = '=' + mt(c['货品'], jc('货品')); F['ym'] = c.ym(); F['ms'] = f'=IF({ox}=0,0,INT(N({O("象键")})/10))'
    F['w1'] = f'=IF({c["仓库"]}<>"",{mt(c["仓库"], jc("仓库"))},IF({ox}=0,0,{mt(O("象仓"), jc("仓库"))}))'
    ty = at(m1(w1), '仓类'); F['lx'] = f'=IF({w1}=0,0,IF({ty}="{WT[2]}",3,IF({ty}="{WT[1]}",2,1)))'; F['u2'] = f'=IF({w1}=0,0,{mt(at(m1(w1), "仓单"), jc("单位"))})'
    F['净数'] = f'=ROUND({q}-{n("退数")},4)'; F['g'] = f'=IF(OR({c["ym"]}=0,{hx}=0,{w1}=0,{lx}=3),0,{SK(w1, hx)})'
    # 币种、汇率、订单币种的几个数
    F['cy'] = f'=IF({c["币改"]}<>"",{ccy0(c["币改"])},IF({ox}=0,0,MOD(N({O("象键")}),10)))'; F['币'] = c.on(f'CHOOSE({cy}+1,"{RMB}",' + ','.join(f'"{t}"' for t in CCY) + ')'); F['rt'] = f'=IF({cy}=0,1,IF({c["汇改"]}<>"",{n("汇改")},IF({c["ym"]}=0,0,{rate(cy, c["日期"])})))'
    F['c0'] = f'=IF({c["成交"]}<>"",ROUND({n("成交")},2),IF({ms}<>1,0,IF({hx}=0,0,ROUND(MAX(0,{q})*N({G("供价")}),2))))'; tk = f'ROUND({n("退款")},2)'; fa = f'ROUND({n("罚")},2)'; ne = f'({c["c0"]}-{tk})'
    F['cr'] = f'=ROUND({c["c0"]}*{rt},2)'; F['tr'] = f'=ROUND({tk}*{rt},2)'; F['kf'], F['sf'] = (f'=IF({c["有"]}=0,0,ROUND(IF({c[m]}<>"",{n(m)},IF({ox}=0,0,{ne}*N({O(k)}))),2))' for m, k in (('扣改', '象扣'), ('手改', '象手')))
    F['收入'] = c.on(f'ROUND({c["cr"]}-{c["tr"]},2)'); sr = c['收入']; F['扣点'], F['手续'], F['罚款'] = c.on(f'ROUND({c["kf"]}*{rt},2)'), c.on(f'ROUND({c["sf"]}*{rt},2)'), c.on(f'ROUND({fa}*{rt},2)')
    F['该结'] = c.on(f'ROUND({ne}-{c["kf"]}-{c["sf"]}-{fa},2)'); F['ys'] = f'=ROUND({n("收入")}-{n("扣点")}-{n("手续")}-{n("罚款")},2)'; F['fk'] = f'=IF(OR({c["ym"]}=0,{cy}=0),0,IF({dx}>0,{pool(1, dx, cy)},IF({ox}=0,0,{pool(2, sh_unit(ox), cy)})))'
    # 代发价：键＝(仓×款号第一行)×10^5＋从哪天起，取这一天以前最后一次的
    ks = f'N({G("款键")})'; k0 = f'{SK(w1, ks)}*10^5'; dk = jc('代键'); F['dg'] = f'=IF({lx}<>3,0,IF(OR({hx}=0,{c["ym"]}=0),0,_xlfn.MAXIFS({dk},{dk},">="&{k0},{dk},"<="&({k0}+INT({n("日期")})))))'
    ref = f'N({G("货参")})'; stock = cost_pick(c, F); F['成价'] = f'=IF({lx}=3,IF({c["成改"]}<>"",{n("成改")},IF({hx}=0,0,IF({c["dg"]}=0,{ref},N(INDEX({jc("代价")},MATCH({c["dg"]},{dk},0)))))),{stock})'; F['成本'] = c.on(f'ROUND({c["净数"]}*{c["成价"]},2)')
    # 每单的钱：同一天、同一仓、同一订单号只算第一行；没写订单号的一行算一单；填了几单就照填的。s0：这一天以前到第几行（从那下面开始找，不用整张表找一遍），s1：这个订单第一行在第几行
    F['dk'] = f'=IF(OR({c["单号"]}="",{c["ym"]}=0),"",{ox}&"#"&TRIM({c["单号"]})&"#"&{w1}&"#"&INT({n("日期")}))'; s0, s1 = same_day(c, 'dk'); F['s0'] = f'=IF({c["dk"]}="",0,{s0})'; F['s1'] = f'=IF({c["dk"]}="",0,{s1(c["s0"])})'
    seg = lambda k: f'INDEX({span(DD, k)},{c["s1"]}):{c[k]}'               # 从这个订单的第一行看到这一行（改数量不用整张表重新找订单号）
    F['fd'] = f'=IF(OR({q}<=0,{w1}=0),0,IF({c["单数"]}<>"",{n("单数")},IF({c["s1"]}=0,1,IF({c["s1"]}=ROW()-3,1,IF(COUNTIFS({seg("s1")},{c["s1"]},{seg("数量")},">0")>1,0,1)))))'; per = f'MAX(0,{q})'
    auto = dict(国际=f'IF({ox}=0,0,{per}*N({O("象际")}))', 快递=f'IF({w1}=0,0,{c["fd"]}*{W("单运")}+{per}*{W("件运")})', 操作=f'IF({w1}=0,0,{c["fd"]}*{W("单操")}+{per}*{W("件操")})', 包装=f'IF({w1}=0,0,{c["fd"]}*{W("单包")}+{per}*{W("件包")})')
    for k, m, *_ in FEES[3:]:
        F[k] = c.on(f'ROUND(IF({c[m]}<>"",{n(m)},{auto[k]}),2)')
    F['外批'] = f'=IF({c["fk"]}=0,0,{next_fx(c["fk"], c["日期"])})'                      # 这笔欠款算进外币计算表的哪一笔（改金额不用重新找）
    F['利润'] = c.on(f'ROUND({sr}-{c["成本"]}-' + '-'.join(c[k] for k, *_ in FEES) + ',2)'); F['利率'] = c.on(f'IF({sr}<=0,"",{c["利润"]}/{sr})'); F['台'] = f'=IF({ox}=0,"",{O("象台")}&"")'
    F['ji'] = f'=IF({c["有"]}=0,0,IF({c["利润"]}<0,1,IF({sr}<=0,0,IF({c["利润"]}<{sr}*N({pm("利线")}),2,0))))'                          # 1 亏本 2 利润低（变色用）
    dup = f'IF(OR({q}<=0,{c["s1"]}=0,{c["s1"]}=ROW()-3),FALSE,COUNTIFS({seg("s1")},{c["s1"]},{seg("hx")},{hx},{seg("数量")},">0")>1)'; c0 = c['c0']
    return c.day() + [(f'{c["对象"]}=""', '"※没选店铺（不知道谁欠我们钱）"'), (f'{ox}=0', '"※店铺没登记，请加到【基础资料】"')] + c.party(t='客户') + [(f'{dx}>{UN0}', '"※客户这一栏不要选店铺，空着就好"'), (f'{c["货品"]}=""', '"※没选 SKU"'), (f'{hx}=0', '"※SKU 没登记，请加到【基础资料】"'), (f'AND({c["仓库"]}<>"",{w1}=0)', '"※仓库没登记，请加到【基础资料】"'), (f'{w1}=0', '"※没选发货仓，店铺也没设平常用的仓（成本、运费算不出来）"'),
        (f'AND({q}=0,{c0}=0,{n("退款")}=0,{n("退数")}=0,{n("罚")}=0)', '"※数量、成交额都没填"'), (f'AND({cy}>0,{rt}<=0)', '"※没有汇率：在【基础资料】汇率那一块填，或填在「汇率改成」"'), (f'AND({q}=0,{c0}<>0)', '"※没填数量（成本、运费没算）"'), (f'IF(ISNUMBER({c["单号"]}),{c["单号"]}>10^15,FALSE)', '"※订单号太长变成数字，后几位错了：先把这一栏设成文本再贴"'), (f'OR({n("退款")}<0,{n("退数")}<0,{n("罚")}<0)', '"※退款、罚款、退回数量要填正数"'), (f'AND({c0}>0,{n("退款")}>{c0})', '"※退款比成交额还多"'), (f'AND({q}>0,{n("退数")}>{q})', '"※退回来的比卖出去的多"'),
        (f'AND({ms}=1,{c["成交"]}="",{q}>0,{c0}=0)', '"※成交额空着，这个 SKU 又没填供货价（去【基础资料】补，或直接填成交额）"'), (f'AND({lx}=3,{c["dg"]}=0,{c["成改"]}="")', '"※代发价没登记（先用参考成本），请加到【基础资料】"'), (f'AND({lx}=3,{c["u2"]}=0)', '"※这个代发仓没写欠哪个工厂，去【基础资料】仓库那一块填"'), (f'AND({lx}<>3,{c["成改"]}<>"")', '"△不是工厂代发，成本照库存算，「代发价改成」没有用到"'), (dup, '"△同一天同一订单同一 SKU 录了两行，重复了吗"'), (cost_new(c), '"△这个仓还没进过这个 SKU，成本先用参考价"'), (f'AND({q}>0,{c0}=0)', '"△成交额是 0（补发、送样衣就没关系）"'),
        (f'AND({ms}=2,{c["单位"]}="",{q}>0)', '"△外贸订单没选客户，先算平台（店铺）欠的"'), (f'{c["ji"]}=1', '"△亏本"'), (f'{c["ji"]}=2', f'"△利润率低于 "&TEXT({pm("利线")},"0%")')]


pool = lambda side, dx, cy: f'(({side}*10^5+{dx})*10+{cy})'            # 外币欠款的键：1 客户、2 店铺 ＋ 第几个单位 ＋ 第几种币


def stock_sort(wb):
    """库存计算表换两个地方（底子的做法给货品不多、没有委外加工的用；这里 SKU 1,500 种、加工单多，照下面写进货改日期快一两成，算出来一样）：
    ①照货品排：直接把「仓库货品×10^5＋第几笔」整栏从小到大排，不先照货品分组（SKU 多，同一种的隔很远，一笔一笔往下找更慢）
    ②同一张加工单的上一笔：也用排好的键去找（跟底子「同货品的上一笔」同一个写法），不用每一笔把整张表看两遍
    还空着的 SKU（留了 1,500 行）不用去找第一次出现在哪里"""
    ws = wb[KU]; K1, K2 = KL['下同'], KL['剩']; all_ = lambda c, a=5, z=KUZ: f'${c}${a}:${c}${z}'; f_ = lambda c, r: cell(f'${c}{r}')      # 分组用的几栏空出来，两栏拿来放加工单的键
    for k in ('列', '品头', '品尾', '同单'):
        for r in range(4, 5 + max(N_KU, N_HP)):
            ws[f'{KL[k]}{r}'].value = None
    ws[f'{K1}4'].value, ws[f'{K2}4'].value, ws[f'{K2}3'].value = '加工单×第几笔', '加工单键排好', f'=COUNT({all_(K1)})'
    for r in range(5, 5 + N_KU):
        v = {k: f_(KL[k], r) for k in ('j', 'g', 'wo')}; w = v['wo']; last = f'N(LOOKUP({w}*10^5+ROW()-4,{all_(K2)},{all_(K2, 4, KUZ - 1)}))'
        for c, f in ((KL['gk'], f'=IF({v["j"]}=0,9E+15,{v["g"]}*10^5+ROW()-4)'), (KL['gs'], f'=IF({v["j"]}=0,9E+15,SMALL({all_(KL["gk"])},ROW()-4))'), (K1, f'=IF({w}=0,"",{w}*10^5+ROW()-4)'), (K2, f'=IF(ROW()-4>${K2}$3,9E+15,SMALL({all_(K1)},ROW()-4))'),
                     (KL['单前'], f'=IF({w}=0,0,IF(INT({last}/10^5)={w},MOD({last},10^5),0))')):
            ws[f'{c}{r}'].value = f
    for r in range(5, 5 + N_HP):
        for i in range(len(OUTS)):
            c = ws[f'{KL[f"头{i}"]}{r}']; c.value = f'=IF({JC}!${B["货品"]}${r}="",0,{c.value[1:]})'


def base_checks():
    """基础资料：平台、店铺、仓库、SKU、代发价"""
    neg = lambda *ks: lambda q: 'OR(' + ','.join(f'N({q(k)})<0' for k in ks) + ')'; rt_ = lambda k: lambda q: f'OR(N({q(k)})<0,N({q(k)})>=1)'; no = lambda k, t: lambda q: f'AND({q(k)}<>"",IFERROR(MATCH({q(k)},{jc(t)},0),0)=0)'; T = lambda x: f'TRIM({x}&"")'; find = lambda q, k, t: f'MATCH({q(k)},{jc(t)},0)'
    def sku(q):
        any_ = f'COUNTA({q("款号")}:{q("尺码")},{q("货单")}:{q("供价")},{q("货参")}:{q("货低")})=0'
        return chain([(any_, '""'), (f'{q("款号")}=""', '"※没填款号"'), (f'COUNTIF({jc("货品").split("!")[1]},{q("货品")})>1', '"※这个 SKU 重复了"'), (BAD(q('货品')), '"※款号、颜色、尺码里不要用 * ? ~"'), (neg('供价', '货参')(q), '"※金额不能是负数"'), (f'AND({q("货种")}<>"{KIND[1]}",N({q("货参")})=0)', '"△没填参考成本，先算 0"')])
    return {'台核': ('平台', [(lambda q: f'{q("台式")}=""', '"※没选结算方式（先当批发零售）"')]),
            '象键': lambda q: f'IF({q("对象")}="","",IFERROR(MATCH(INDEX({jc("台式")},MATCH({q("象台")},{jc("平台")},0)),{{' + ','.join(f'"{t}"' for t in MODE) + f'}},0),3)*10+{ccy0(q("象币"))})',
            '象核': ('对象', [(lambda q: f'{q("象台")}=""', '"※没选平台"'), (no('象台', '平台'), '"※平台没登记"'), (rt_('象扣'), '"※扣点要填 5% 这样"'), (rt_('象手'), '"※手续费要填 2% 这样"'), (no('象仓', '仓库'), '"※仓库没登记"'), (neg('象际'), '"※运费不能是负数"'), (lambda q: f'AND(MOD({q("象键")},10)>0,N({q("象初")})<>0,N({q("象原")})=0)', '"※外币店铺：没结的原币也要填"'), (lambda q: f'AND({q("象扣")}="",{q("象手")}="",{q("象键")}>=20)', '"△扣点、手续费都没填"'), (lambda q: f'{q("象仓")}=""', '"△没选平常用的仓，订单要一行一行选"')]),
            '仓核': ('仓库', [(lambda q: f'{q("仓类")}=""', '"※没选类型（先当自仓）"'), (lambda q: f'AND({q("仓类")}="{WT[2]}",{q("仓单")}="")', '"※工厂代发要写欠哪个工厂"'), (no('仓单', '单位'), '"※单位没登记"'), (neg('单运', '件运', '单操', '件操', '单包', '件包'), '"※金额不能是负数"')]),
            '单核': ('单位', [(lambda q: f'{q("单类")}=""', '"△没选类型"'), (lambda q: f'AND({q("单原")}<>"",{q("单币")}="")', '"※填了原币，也要选币种"')]),
            '货品': lambda q: f'IF({T(q("款号"))}="","",{T(q("款号"))}&IF({T(q("颜色"))}="","","-"&{T(q("颜色"))})&IF({T(q("尺码"))}="","","-"&{T(q("尺码"))}))', '款键': lambda q: f'IF({q("款号")}="",0,IFERROR(MATCH({q("款号")},{jc("款号")},0),0))', '货核': sku, '货归': lambda q: f'IF({q("货品")}="","","{PLC[C_GOODS]}")',
            '代键': lambda q: f'IF(COUNTA({q("代仓")}:{q("代价")})=0,"",IF(OR(IFERROR(MATCH({q("代仓")},{jc("仓库")},0),0)=0,{q("代款")}="",IFERROR(MATCH({q("代款")},{jc("款号")},0),0)=0,NOT(ISNUMBER({q("代价")}))),-ROW(),{SK(find(q, "代仓", "仓库"), find(q, "代款", "款号"))}*10^5+INT(N({q("代起")}))))',
            '代核': ('代键', [(lambda q: f'{q("代键")}<0', '"※仓库、款号要登记过，价钱要填"'), (lambda q: f'INDEX({jc("仓类")},MATCH({q("代仓")},{jc("仓库")},0))<>"{WT[2]}"', '"※这个仓不是工厂代发"')])}


def std_patch(sh, c, F, Z):
    """标准表里跟店铺货款有关的：归到「平台货款」的，欠款的是选的店铺，不用另外选单位；外币欠款、结汇的入账汇率去 _外币 取"""
    if sh == ZJ:
        F['dx'] = f'=IF({c["gm"]}={PLA},{sh_unit(c["ox"])},{mt(c["单位"], jc("单位"))})'; cy, dc, gm, dx = c['cy'], c['dc'], c['gm'], c['dx']; key = f'(INT({c["日期"]})-40000)*10^8+(ROW()-3)*10'
        F['fk'] = f'=IF(OR({c["ym"]}=0,{cy}=0,{dx}=0),0,IF({gm}={AR},{pool(1, dx, cy)},IF({gm}={PLA},{pool(2, dx, cy)},0)))'; F['dc'] = f'=IF({c["dz"]}=0,0,{ccy(at(m1(c["dz"]), "账币"))})'; F['x0'] = f'=IF(OR({c["ym"]}=0,{cy}=0),"",{key})'; F['x1'] = f'=IF(OR({c["ym"]}=0,{dc}=0),"",{key}+1)'
        none = f'IFERROR(LOOKUP({c["x0"]},{wb_("kk")}),0)<>{c["x0"]}'; F['or'] = f'=IF({c["x0"]}="",0,IF({none},0,N(LOOKUP({c["x0"]},{wb_("kk")},{wb_("out")}))))'
        Z = [(a, '"※平台结算要选是哪个店铺（要登记过）"') if f'{gm}={PLA},' in a else (a, b) for a, b in Z]
        his = f'IF({gm}={PLA},MOD(N({at(m1(c["ox"]), "象键")}),10)>0,IF({gm}={AR},IF({dx}=0,FALSE,{at(m1(dx), "单币")}<>""),FALSE))'
        Z.append((f'IF(OR({c["ym"]}=0,{cy}>0),FALSE,{his})', '"△这家欠的是外币：先收进外币账户，再录一行内部转账结汇"')); Z.append((f'IF({c["x0"]}="",FALSE,{none})', f'"※外币计算表满了：取消隐藏【{WB}】，选最后一整行往下复制几百行"'))
    if sh == FL:
        F['dx'] = f'=IF(OR({c["jm"]}={PLA},{c["dm"]}={PLA}),{sh_unit(c["ox"])},{mt(c["单位"], jc("单位"))})'
        Z = [(f'AND(OR({c["jm"]}={PLA},{c["dm"]}={PLA}),{c["ox"]}=0)', '"※科目是平台货款，要选是哪个店铺"')] + Z
    if sh == JH:                                                    # 工厂代发的仓不放库存。入件：从这一行往下，这张加工单一共收回几件（第一行就是整张的）
        n, nx = c.n, c.v('同单'); F['入件'] = f'=IF({c.v("wo")}=0,0,IF({c["tp"]}=9,{n("数量")},0)+IF({nx}=0,0,INDEX({span(JH, "入件")},{nx})))'
        bad = lambda w: f'IF({w}=0,FALSE,{at(m1(w), "仓类")}="{WT[2]}")'; Z = [(p.replace('>0.005', '>=1'), t) if '先用后进' in t else (p, t) for p, t in Z]; Z = Z[:-1] + [(bad(c['w1']), '"※工厂代发的仓不放库存，换一个仓"'), (bad(c['w2']), '"※工厂代发的仓不放库存，换一个仓"'), (f'AND({c["tp"]}=9,{c["整单"]}>0,ROUND(N(INDEX({span(JH, "入件")},{m1(c["wo"])}))-{c["入件"]}+{n("数量")},4)>{c["整单"]})', '"△这张加工单收回来的比「一共做几件」多"')] + Z[-1:]
    return Z


# ---------- 二、外币移动平均：资金流水里外币账户的每一笔按日期排好，一行一笔往下算
FXK = 'no kk j sl d a gm rt x u in pr q0 v0 ao q1 v1 k pk oF oV f0 g0 o1 old f1 g1 out ak as kk2 ks'.split()
FXH = dict(no='第几笔', kk='排序', j='第几行', sl='转入', d='日期', a='账户', gm='归码', rt='汇率', x='收减支', u='支出', pr='账户上一笔', q0='账户原币', v0='账户人民币', ao='出账汇率', q1='账户原币后', v1='账户人民币后', k='欠款键', pk='欠款上一笔', oF='订单累计原币', oV='订单累计人民币', f0='欠原币', g0='欠人民币', o1='平均汇率', old='用的汇率', f1='欠原币后', g1='欠人民币后', out='给资金流水', ak='账户×第几笔', kk2='欠款×第几笔', ks='欠款排好')
FXK[FXK.index('in')] = 'inn'; FXH['inn'] = '收入'; FXK[FXK.index('as')] = 'as_'; FXH['as_'] = '账户排好'
WL = {k: CL(i) for i, k in enumerate(FXK, 1)}; WZ = 4 + CAP[ZJ]       # 比铺的行数长：往下复制以后也找得到
wb_ = lambda k: f'{WB}!${WL[k]}$5:${WL[k]}${WZ}'
fx_key = lambda k, i: f'({k}*10^5+99999-{i})'                        # 账户（或欠款键）×10^5＋（99999－第几笔）：排好以后，同一个的越晚越前面


def next_fx(k, day):
    """一笔外币欠款（键 k、日期 day）算进 _外币 的哪一笔：同一个欠款键、日期不早于这一天的第一笔（没有＝0，还没收过钱）"""
    p = f'IFERROR(LOOKUP((INT({day})-40000)*10^8-0.5,{wb_("kk")},{wb_("no")}),0)'; x = f'LOOKUP({fx_key(k, p)}-0.5,{wb_("ks")})'; return f'IFERROR(IF(INT({x}/10^5)={k},99999-MOD({x},10^5),0),0)'


def fx_grid(wb):
    """同一行的格写成 SUM($X9:$X9)，上面的用 INDEX 整栏去取（为什么：看底子的 Row.v）。同一个账户、同一个欠款键的上一笔：键排好以后，自己的下一个就是"""
    ws = wb.create_sheet(WB); ws.sheet_state = 'hidden'; S = lambda k: span(ZJ, k); Z = C[ZJ]; ws['A1'].value, ws['A2'].value, ws['A3'].value = '有几笔', '铺了几行', '外币计算表：外币账户的每一笔按日期排好，算账户和外币欠款的平均汇率，不要在这里填东西。满了就选最后一整行，往下复制几百行。'; ws['B1'].value = f'=COUNT({ZJ}!${Z["x0"]}$4:${Z["x1"]}${EDGE})'; ws['B2'].value = f'=COUNT($B$5:$B${BOUND})'
    for k, c in WL.items():
        ws[f'{c}4'].value = FXH[k]
    all_ = lambda k, a=5, z=WZ: f'${WL[k]}${a}:${WL[k]}${z}'
    for i in range(1, N_FXL + 1):
        r = 4 + i; v = {k: cell(f'${c}{r}') for k, c in WL.items()}; J = lambda k: f'INDEX({S(k)},{v["j"]})'; on = lambda f, z='0': f'=IF({v["j"]}=0,{z},{f})'; ar = lambda f: f'=IF({v["k"]}=0,0,{f})'; last = lambda k, p: f'INDEX({all_(k)},{v[p]})'
        ago = lambda k, own, srt: f'LOOKUP({v[own]},{all_(srt, 5, WZ - 1)},{all_(srt, 6)})'; prev = lambda k, own, srt: f'IF(INT(N({ago(k, own, srt)})/10^5)={v[k]},99999-MOD({ago(k, own, srt)},10^5),0)'
        dx = f'INT(MOD({v["k"]},10^6)/10)'; cy = f'MOD({v["k"]},10)'; o = f'MAX(1,{dx}-{UN0})'; per = lambda f, q, x: f'IF(ABS({x})<=ABS({q}),{f}/{q},({f}+({x}-{q})*{v["rt"]})/{x})'
        op = lambda a, b: f'IF({v["k"]}<2*10^6,IF({ccy(at(m1(dx), "单币"))}={cy},{a},0),IF(MOD(N({at(o, "象键")}),10)={cy},{b},0))'; oF = op(f'N({at(m1(dx), "单原")})', f'N({at(o, "象原")})'); oV = op(f'SUMIFS({oq("应收")},{oq("单序")},{dx})', f'N({at(o, "象初")})')
        sold = lambda k, x: ar(f'ROUND(IF({v["pk"]}=0,0,{last(k, "pk")})+SUMIF({span(DD, "外批")},{v["no"]},{span(DD, x)}),2)')      # 到上一笔为止的，加上这一笔新算进来的订单
        F = dict(no='=ROW()-4', kk=f'=IF(ROW()-4>$B$1,9E+15,SMALL({ZJ}!${Z["x0"]}$4:${Z["x1"]}${EDGE},ROW()-4))', j=f'=IF({v["kk"]}>=9E+15,0,INT(MOD({v["kk"]},10^8)/10))', sl=on(f'MOD({v["kk"]},10)'), d=on(f'INT({v["kk"]}/10^8)+40000'), a=on(f'IF({v["sl"]}=1,{J("dz")},{J("zx")})'), gm=on(J('gm')), rt=on(J('rt')), u=on(f'N({J("支出")})'), inn=on(f'N({J("收入")})'), x=on(f'IF({v["sl"]}=1,0,{v["inn"]}-{v["u"]})'),
                 pr=on(prev('a', 'ak', 'as_')), q0=on(f'IF({v["pr"]}=0,N(INDEX({jc("账原")},{v["a"]})),{last("q1", "pr")})'), v0=on(f'IF({v["pr"]}=0,N(INDEX({jc("账期初")},{v["a"]})),{last("v1", "pr")})'),
                 ao=on(f'IF(OR({v["sl"]}=1,{v["gm"]}<>{XFER}),0,IF({J("冲汇")}<>"",N({J("冲汇")}),IF({v["q0"]}<=0,{v["rt"]},IF(OR({v["v0"]}<=0,{v["u"]}<=0),{v["rt"]},{per(v["v0"], v["q0"], v["u"])}))))'),
                 q1=on(f'ROUND({v["q0"]}+IF({v["sl"]}=1,N({J("cz")}),IF({v["gm"]}=50,0,{v["x"]})),2)'), v1=on(f'ROUND({v["v0"]}+IF({v["sl"]}=1,ROUND({v["u"]}*IF({J("cy")}=0,1,{v["rt"]}),2)-ROUND({v["inn"]}*IF({J("cy")}=0,1,{v["rt"]}),2),IF({v["gm"]}=50,{v["inn"]}-{v["u"]},ROUND({v["inn"]}*{v["rt"]},2)-ROUND({v["u"]}*IF({v["gm"]}={XFER},{v["ao"]},{v["rt"]}),2))),2)'),
                 k=on(f'IF({v["sl"]}=1,0,{J("fk")})'), pk=ar(prev('k', 'kk2', 'ks')), oF=sold('oF', '该结'), oV=sold('oV', 'ys'),
                 f0=ar(f'ROUND({v["oF"]}+IF({v["pk"]}=0,{oF},{last("f1", "pk")}-{last("oF", "pk")}),2)'), g0=ar(f'ROUND({v["oV"]}+IF({v["pk"]}=0,IF({oF}=0,0,{oV}),{last("g1", "pk")}-{last("oV", "pk")}),2)'),
                 o1=ar(f'IF({J("冲汇")}<>"",N({J("冲汇")}),IF({v["f0"]}*{v["x"]}<=0,{v["rt"]},{per(v["g0"], v["f0"], v["x"])}))'), old=ar(f'IF({v["o1"]}>0,{v["o1"]},{v["rt"]})'), f1=ar(f'ROUND({v["f0"]}-{v["x"]},2)'), g1=ar(f'ROUND({v["g0"]}-ROUND({v["x"]}*{v["old"]},2),2)'), out=on(f'IF({v["k"]}>0,{v["old"]},{v["ao"]})'),
                 ak=on(fx_key(v['a'], v['no']), '9E+15'), as_=f'=SMALL({all_("ak")},ROW()-4)', kk2=on(f'IF({v["k"]}=0,9E+15,{fx_key(v["k"], v["no"])})', '9E+15'), ks=f'=SMALL({all_("kk2")},ROW()-4)')
        for k, f in F.items():
            ws[f'{WL[k]}{r}'].value = f
    lk = wb[LK]; lk['A32'].value, lk['B32'].value, lk['H32'].value = '外币计算要几行', f'={WB}!$B$1', f'={WB}!$B$2'


def auto_rows(wb):
    """店铺自动变成往来单位（单位那一块最后几行），启用日没结的货款自动进期初；外币计算表；亏本变色"""
    ws, qc, X = wb[JC], wb[QC], ocols(); st, sq = Stamp(ws), Stamp(qc); shop = lambda i: f'{JC}!${B["对象"]}${T0 + i}'
    for i in range(N_OB):
        r = T0 + UN0 + i; s = shop(i).split('!')[1]; st(r, CI(B['单位']), f'=IF({s}="","",{s})', 'a', bg=AUTO, color='7F7F7F'); st(r, CI(B['单类']), f'=IF({s}="","","平台店铺")', 'b', bg=AUTO, color='7F7F7F', h='center'); st(r, CI(B['单备']), f'=IF({s}="","","自动带过来的店铺，不用填")', 'a'); [st(r, CI(B[k]), None, 'a') for k in ('单票', '单币', '单原')]
        r = T0 + N_WQ - N_OB + i; p = f'{JC}!${B["象初"]}${T0 + i}'; sq(r, 5, f'=IF({shop(i)}="","",{shop(i)})', 'a', bg=AUTO, color='7F7F7F')
        for t in QW + QF:
            sq(r, CI(X[t]), f'=IF({shop(i)}="",0,N({p}))' if t == '平台货款' else None, 'm', bg=AUTO, h='right', fmt=MZ, color='7F7F7F')
        sq(r, CI(X['往核']), f'=IF({shop(i)}="","","自动带过来的，不用填")', 'a')
    for r in range(T0, T0 + N_WQ - N_OB):                           # 平台货款只从店铺那一块带，这里不用填
        sq(r, CI(X['平台货款']), None, 'm', bg=AUTO, h='right', fmt=MZ, color='7F7F7F')
    for row in qc.iter_rows():
        for q in row:
            if q.value == '右边往来期初的「平台货款」':
                q.value = '【基础资料】店铺那一块填的，自动带过来'
    n = lambda k, last: DefinedName(k, attr_text=f'{JC}!${B["单位"]}${T0}:INDEX({JC}!${B["单位"]}${T0}:${B["单位"]}${last},IFERROR(LOOKUP(1,0/({JC}!${B["单位"]}${T0}:${B["单位"]}${last}<>""),ROW({JC}!${B["单位"]}${T0}:${B["单位"]}${last}))-{T0 - 1},1))'); wb.defined_names['录_单位'] = n('录_单位', T0 + UN0 - 1)
    ws = wb[DD]; c = C[DD]; j, z = f'${c["ji"]}{T0}', EDGE                 # 亏本红、利润低橙
    for r in range(T0, ws.max_row + 1):                             # 利润、利润率：浅绿底、粗体，一眼看到
        for k in ('利润', '利率'):
            q = ws[f'{c[k]}{r}']; q.font, q.fill = ft(10, True, '1E6B3A'), PatternFill('solid', fgColor='FFE8F5EC')
        for k, *_ in FEES:
            ws[f'{c[k]}{r}'].font = ft(10)
    for a, b, bold in (('收入', '包装', False), ('利润', '利率', True)):
        for k, col, bg in ((1, 'FFC00000', 'FFFFD7D7'), (2, 'FFC55A11', 'FFFCE4D6')):
            ws.conditional_formatting.add(f'{c[a]}{T0}:{c[b]}{z}', FormulaRule(formula=[f'{j}={k}'], font=Font(color=col, bold=bold), **({'fill': PatternFill(bgColor=bg)} if bold else {})))
    fx_grid(wb)


# ---------- 三、报表本取数、入账
def order_bases(bk):
    return [('平台表', '平台', 't'), ('对象台', '象台', 't'), ('对象原', '象原', 'n'), ('对象初', '象初', 'n'), ('对象币', '象键', lambda s, at, r: f'MOD(N({s}),10)'), ('仓库类', '仓类', lambda s, at, r: f'IF({s}="{WT[2]}",3,IF({s}="{WT[1]}",2,1))'), ('仓库单', '仓单', 't'), ('货品款号', '款号', 't'), ('货品色', '颜色', 't'), ('货品码数', '尺码', 't'), ('货品季', '季节', 't'),
            ('货品衣', '货种', lambda s, at, r: f'IF({at["货品表"]}{r}="",0,IF({s}="{KIND[1]}",2,1))'), ('货品款', '款键', lambda s, at, r: f'IF({at["货品衣"]}{r}=1,IF(MATCH({at["货品表"]}{r},${at["货品表"]}${T0}:${at["货品表"]}${T0 + N_HP - 1},0)=ROW()-4,N({s}),0),0)'), ('单位币', '单币', lambda s, at, r: ccy0(s)), ('单位原', '单原', 'n')]


def order_more(bk):
    """标准取数表多几栏：加工单（整单件数、每张加工单的第一行）、款号、外币欠款"""
    f, z = 'f', 'z'
    return {JH: [('zd', '整单件数', z, '整单'), ('ks', '款序', f, lambda v, r: f'IF({v["hx"]}=0,0,INDEX(货品款,{m1(v["hx"])}))'), ('w0', '加工单第一行', f, lambda v, r: f'IF({v["wo"]}=0,0,IF({first("进_wo", v["wo"])}={RW},1,0))')],
            ZJ: [('fk', '外币欠款键', z, 'fk'), ('fj', '外币欠款少了', f, lambda v, r: f'IF({v["fk"]}=0,0,ROUND({v["yy"]}-{v["y2"]},2))'), ('f1', '头一次出现', f, lambda v, r: f'IF({v["fk"]}=0,0,IF({first("单_fk", v["fk"])}>0,0,IF({first("资_fk", v["fk"])}={RW},{v["fk"]},0)))')]}


def order_core(bk, caps):
    n, z, f, t = 'n', 'z', 'f', 't'; CONST = [C_SALE, C_BACK, C_GOODS] + [x[2] for x in FEES] + [STK, AP, EST]
    cols = [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('ox', '店铺序', z, 'ox'), ('ku', '客户序', z, 'dx'), ('no', '订单号', t, '单号'), ('hx', 'SKU序', z, 'hx'), ('w1', '仓库序', z, 'w1'), ('lx', '仓库类型', z, 'lx'), ('u2', '仓库欠谁', z, 'u2'), ('sl', '数量', z, '数量'), ('jl', '净数', z, '净数'), ('fd', '几单', z, 'fd'), ('cj', '成交额(元)', z, 'cr'), ('tk', '退款(元)', z, 'tr'), ('sr', '实际收入', z, '收入'), ('cb', '商品成本', z, '成本')] + [(k, a, z, a) for a, _, _, k in FEES] + [('lr', '利润', z, '利润'), ('cy', '币种', z, 'cy'), ('yb', '该付原币', z, '该结'), ('fk', '外币欠款键', z, 'fk'),
        ('ks', '款序', f, lambda v, r: f'IF({v["hx"]}=0,0,INDEX(货品款,{m1(v["hx"])}))'), ('hs', 'SKU序(库存)', f, lambda v, r: f'IF(OR({v["lx"]}=3,{v["w1"]}=0),0,{v["hx"]})'), ('kc', '出库成本', f, lambda v, r: f'IF({v["lx"]}=3,0,{v["cb"]})'), ('dx', '谁欠我们', f, lambda v, r: f'IF({v["ku"]}>0,{v["ku"]},{sh_unit(v["ox"])})'), ('ys', '该付我们', z, 'ys'), ('qf', '欠仓库、代发厂', f, lambda v, r: f'ROUND(IF({v["lx"]}=3,{v["cb"]},0)+IF({v["u2"]}=0,0,{v["yf"]}+{v["cz"]}),2)'), ('yt', '预提', f, lambda v, r: f'ROUND({v["gj"]}+{v["bz"]}+IF({v["u2"]}=0,{v["yf"]}+{v["cz"]},0),2)'),
        ('sk', '应收科目', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["ku"]}>0,{AR},{PLA}))'), ('ak', '往来键', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["ku"]}>0,1,3)*10^6+IF({v["dx"]}=0,9999,{v["dx"]}))'), ('a2', '仓库往来键', f, lambda v, r: f'IF({v["qf"]}=0,0,{PKEY(2, v["u2"])})'), col_dz('ak'), col_dz('a2', k='z2'), ('f1', '头一次出现', f, lambda v, r: f'IF({v["fk"]}=0,0,IF({first("单_fk", v["fk"])}={RW},{v["fk"]},0))'),
        ('tn', '退款(红字)', f, lambda v, r: f'-{v["tk"]}'), ('ck', '列出来', f, lambda v, r: f'IF(OR({v["ym"]}<={OPEN},{v["rq"]}<查_起,{v["rq"]}>查_止),0,IF(OR(AND(查_店<>0,{v["ox"]}<>查_店),AND(查_仓<>0,{v["w1"]}<>查_仓),AND(查_款<>0,{v["ks"]}<>查_款),AND(查_单<>"",{v["no"]}<>查_单),CHOOSE(查_看,FALSE,{v["lr"]}>=0,OR({v["sr"]}<=0,{v["lr"]}>={v["sr"]}*参_利线),{v["tk"]}+{v["fa"]}=0)),0,IF(查_序=2,ROUND({v["lr"]}*100,0)+10^10,{v["rq"]})*10^5+{RW}))'),
        ('kp', '款序(款式分析选的期间、店铺)', f, lambda v, r: f'IF(OR({v["ym"]}<款_起,{v["ym"]}>看年月,IF(ISNUMBER(款_店),{v["ox"]}<>款_店,FALSE)),0,{v["ks"]})'), ('gg', '分摊广告', f, lambda v, r: f'IF(OR({v["ym"]}<款_起,{v["ym"]}>看年月,{v["ox"]}=0),0,{v["sr"]}*INDEX(店_率,{m1(v["ox"])}))')] + [(f'k{k}', CODES[k], f, lambda v, r, k=k: str(k)) for k in CONST]
    L = mirror(bk, '取_订单', '单', DD, caps[DD], cols); ws = bk.wb['取_订单']
    for k in CONST:                                                 # 科目码一整栏都一样：写成数字就好，不用公式
        for r in range(5, 5 + caps[DD]):
            ws[f'{L[f"k{k}"]}{r}'].value = k
    bk.const.update({('单', f'k{k}'): k for k in CONST}); bk.ox.add('单'); bk.gl += [('单', f'k{k}', a, s, {k}) for k, a, s in [(C_SALE, 'cj', -1), (C_BACK, 'tn', -1), (C_GOODS, 'cb', 1)] + [(x[2], x[3], 1) for x in FEES] + [(STK, 'kc', -1), (AP, 'qf', -1), (EST, 'yt', -1)]] + [('单', 'sk', 'ys', 1, {AR, PLA})]
    bk.pty[1].append(('单', 'ak', 'ys', 1, '增')); bk.pty[3].append(('单', 'ak', 'ys', 1, '增')); bk.pty[2].append(('单', 'a2', 'qf', 1, '增')); bk.inv[1].append(('单', 'sr', 'dx')); bk.inv[2].append(('单', 'qf', 'u2')); bk.out.append(dict(p='单', hx='hs', by='hx', w='w1', sl='jl', cb='kc'))
    # 每月两张汇总凭证：收入（每个店铺一行、每个客户一行）、成本（每个仓库欠谁一行）
    M = '单_ym,看年月'; K = lambda k, a, s: ('码', '单', f'k{k}', a, s, {k}); whu = lambda w: f'IF(INDEX(仓库单,{w})="","没登记的单位",INDEX(仓库单,{w}))'
    bk.sums.append(('本月订单收入、平台扣款', [('式', PLA, f'INDEX(对象表,{o})&""', f'SUMIFS(单_ys,单_sk,{PLA},单_ox,{o},{M})', 1) for o in range(1, N_OB + 1)] + [('式', PLA, '"没登记的单位"', f'SUMIFS(单_ys,单_sk,{PLA},单_ox,0,{M})', 1), ('式', AR, '"外贸、批发客户（明细看应收应付）"', f'SUMIFS(单_ys,单_sk,{AR},{M})', 1)] + [K(x[2], x[3], 1) for x in PLATF] + [K(C_BACK, 'tn', -1), K(C_SALE, 'cj', -1)]))
    bk.sums.append(('本月订单成本、运费', [K(C_GOODS, 'cb', 1)] + [K(x[2], x[3], 1) for x in FEES[3:]] + [K(STK, 'kc', -1)] + [('式', AP, whu(w), f'SUMIFS(单_qf,单_w1,{w},{M})', -1) for w in range(1, N_WH + 1)] + [K(EST, 'yt', -1)]))
    I = lambda k: lambda j: f'INDEX(单_{k},{j})'; hp = lambda j: f'INDEX(货品表,{m1(f"INDEX(单_hx,{j})")})'; nm = lambda j: f'IF(INDEX(单_hx,{j})=0,"没登记的 SKU",{hp(j)})'
    fxt = lambda j: f'IF(INDEX(单_cy,{j})=0,"","（"&INDEX(汇_名,{m1(f"INDEX(单_cy,{j})")})&TEXT(INDEX(单_yb,{j}),"#,##0.00")&"）")'
    bk.dz += [dict(p='单', up='ys', zy=lambda j: f'IF(INDEX(单_tk,{j})<>0,"退款 ","")&{nm(j)}&{fxt(j)}', dh=I('no'), sl=I('jl')), dict(p='单', k='单_z2', up='qf', zy=lambda j: f'IF(INDEX(单_lx,{j})=3,"一件代发 ","运费、操作费 ")&{nm(j)}', dh=I('no'), sl=I('sl'))]
    bk.flip.add(('资', 'hc'))                                        # 汇兑差额：赚的 借往来 贷汇兑损益，亏的反过来
    # 平台到账的凭证、账户明细写店铺名
    shop = lambda p: lambda j: f'IF(INDEX({p}_ox,{j})=0,"",INDEX(对象表,{m1(f"INDEX({p}_ox,{j})")}))'
    for s in bk.vsrc:
        if s['p'] == '资' and s['am'] in ('je', 'hc'):
            i = 'c' if s['am'] == 'je' else 'd'; old = s[i][1]; s[i] = (s[i][0], lambda j, old=old: f'IF(INDEX(资_gm,{j})={PLA},{shop("资")(j)},{old(j)})')
    who = bk.mx[0]['who']; bk.mx[0]['who'] = lambda j: f'IF(INDEX(资_gm,{j})={PLA},{shop("资")(j)},{who(j)})'
    unit_list(bk)


def unit_list(bk):
    """两个下拉：对账单的单位（往来单位后面接着店铺，中间的空行跳过）；款号（每个只出现一次）"""
    b = bk.wb['取_基础']; a, c, d, e_ = (CL(bk.next + i) for i in range(4)); bk.next += 4; u, k = bk.base['单位表'], bk.base['货品款']; e, z = T0 + N_DW - 1, T0 + N_HP - 1; [head(b, f'{x}4', t) for x, t in zip((a, c, d, e_), ('第几个有字的', '单位（没有空行）', '款号的第一行', '款号（没有重复）'))]
    for r in range(T0, e + 1):
        b[f'{a}{r}'].value = f'=N({a}{r - 1})+IF({u}{r}="",0,1)'; b[f'{c}{r}'].value = f'=IF(ROW()-4>${a}${e},"",INDEX(${u}${T0}:${u}${e},MATCH(ROW()-4,${a}${T0}:${a}${e},0)))'
    for r in range(T0, z + 1):                                      # 第几个款号（不是第一行的 0）
        b[f'{d}{r}'].value = f'=IF({k}{r}=ROW()-4,ROW()-4,0)'
    n = f'COUNTIF(${d}${T0}:${d}${z},">0")'
    for i in range(1, N_KS + 1):
        r = T0 + i - 1; b[f'{e_}{r}'].value = f'=IF({i}>{n},"",INDEX(货品款号,LARGE(${d}${T0}:${d}${z},{n}-{i - 1})))'
    bk.name('款_首', f'取_基础!${d}${T0}:${d}${z}'); bk.name('选款号', f'取_基础!${e_}${T0}:INDEX(取_基础!${e_}${T0}:${e_}${T0 + N_KS - 1},MAX(1,MIN({N_KS},COUNTIF(取_基础!${d}${T0}:${d}${z},">0"))))')
    bk.wb.defined_names['选单位'] = DefinedName('选单位', attr_text=f'取_基础!${c}${T0}:INDEX(取_基础!${c}${T0}:${c}${e},MAX(1,取_基础!${a}${e}))')
