"""经营分析。_经营：选的矿（或全部）去年、今年 24 个月每个指标一行，右边是 本月、上月、上年同月、本年累计、上年同期累计；_变动：利润变动按 矿×产品 拆；
【矿山经营分析】【成本和效率】只从这两张拿数。金额先按本位币算好，再逐月除以那个月的平均汇率，折成【首页】选的币。"""
from kit_v import *
import kit_v
from biz_c import NB

P1, P24, PW = 5, 28, dict(月=30, 上=31, 同=32, 年=33, 去=34)               # 第 1 格、第 24 格在哪一栏；各期间在哪一栏
PS = lambda y: f'((INT({y}/100)-年度+1)*12+MOD({y},100))'                # 年月 → 第几格（1～12 去年、13～24 今年）
OUTS_ = lambda v, y='ym': f'OR({v[y]}<=年零-100,{v[y]}>看年月,AND(看矿>0,{v["ox"]}<>看矿))'
STG = lambda y: f'IF({y}=看年月,1,IF({y}>年零,2,0))'
PCTF, PPF, RT = '+0.0%;-0.0%;0.0%', '+0.0"点";-0.0"点";0.0"点"', '0.0%;[Red]-0.0%;0.0%'
QT2 = '#,##0.##;[Red]-#,##0.##;"-"'
MONB = lambda x: f'IF(ABS({x})>=10^8,FIXED(({x})/10^6,1)&" 百万",FIXED({x},0)&" ")&参_本位币'
MONEY = lambda x: f'IF(ABS({x})>=10^8,FIXED(({x})/10^6,1)&" 百万",FIXED({x},0)&" ")&币叫'
PT = lambda x: f'FIXED(({x})*100,1,TRUE)&"%"'


def sheet_(bk):
    """_经营"""
    ws = bk.hidden('_经营', '选的矿（或全部）每个月的指标：前 12 格去年、后 12 格今年，右边是各期间'); K = bk.yk = {}; r0 = [5]
    for p in range(1, 25):
        ws.cell(3, P1 + p - 1).value = p; head(ws, (4, P1 + p - 1), f'=IF({p}<=12,"去年{(p - 1) % 12 + 1}月","今年{(p - 1) % 12 + 1}月")')
    for k, t in zip(PW, ('本月', '上月', '上年同月', '本年累计', '上年同期')):
        head(ws, (4, PW[k]), t)
    H3 = f'${CL(P1)}$3:${CL(P24)}$3'
    def add(k, t, f, how='sum'):
        """f(p, 栏字母)＝公式文字；how：sum 流量、bal 月底数、flag"""
        r = K[k] = r0[0]; r0[0] += 1; ws[f'A{r}'].value, ws[f'B{r}'].value = t, k; rg = f'${CL(P1)}{r}:${CL(P24)}{r}'
        for p in range(1, 25):
            ws.cell(r, P1 + p - 1).value = '=' + f(p, CL(P1 + p - 1))
        at_ = lambda s: f'INDEX({rg},{s})'; ys = f'ROUND(SUMIFS({rg},{H3},">=13",{H3},"<="&12+看月),4)'; ls = f'ROUND(SUMIFS({rg},{H3},"<="&看月),4)'
        for q, x in zip(PW, (at_('12+看月'), at_('11+看月'), at_('看月'), ys if how == 'sum' else at_('12+看月'), ls if how == 'sum' else f'IF({ls}=看月,1,0)' if how == 'flag' else at_('看月'))):
            ws.cell(r, PW[q]).value = '=' + x
        return k
    W = bk.W = lambda k, q: f'_经营!${CL(PW[q])}${K[k]}'; c_ = lambda k, c: f'{c}${K[k]}'; bk.row12 = lambda k, i: f'INDEX(_经营!${CL(P1)}${K[k]}:${CL(P24)}${K[k]},看月+{i})'
    add('ms', '第几个月', lambda p, c: f'(年度-1)*12+{p}-启序', 'bal'); add('ok', '有这个月', lambda p, c: f'IF(AND({c_("ms", c)}>=1,{c_("ms", c)}<=月数,{p}<=12+看月),1,0)', 'flag'); add('rt', '平均汇率', lambda p, c: f'IF({c_("ok", c)}=0,0,IF(看币=0,1,INDEX(汇_均,{c_("ms", c)},MAX(1,看币))))', 'bal')
    on = lambda c, f: f'IF({c_("ok", c)}=0,0,{f})'; mine = lambda x: lambda p, c: on(c, f'SUM(INDEX(矿_{x},({c_("ms", c)}-1)*{NB}+矿甲):INDEX(矿_{x},({c_("ms", c)}-1)*{NB}+矿乙))'); mm = lambda *xs: lambda p, c: on(c, '+'.join(mine(x)(p, c)[len(f'IF({c_("ok", c)}=0,0,'):-1] for x in xs))
    for k, t in (('yk', '原矿产量'), ('jm', '掘进'), ('bl', '剥离'), ('rx', '入选'), ('cl', '产品产量'), ('xs', '卖原矿'), ('xq', '卖产品'), ('gy', '原矿×品位'), ('gk', '有品位的原矿'), ('gr', '入选×品位'), ('gc', '产品×品位')):
        add(k, t, mine(k))
    add('xl', '销量', lambda p, c: f'{c_("xs", c)}+{c_("xq", c)}'); add('q1', '原矿库存', mine('q1'), 'bal'); add('qp', '产品库存', lambda p, c: on(c, f'SUMIFS(品_q1,品_ms,{c_("ms", c)},品_ox,IF(看矿=0,">0",看矿))'), 'bal')
    # 本位币
    for k, t, xs in (('sr', '收入', ('sr',)), ('cb', '销售成本', ('cb',)), ('ts', '停产损失', ('ts',)), ('pk', '盘亏', ('pk',)), ('k38', '税金', ('f38', 't38')), ('k39', '销售费用', ('f39', 't39')), ('k40', '管理费用', ('f40', 't40')), ('k41', '财务费用', ('f41', 't41')), ('zz', '直接记的销售成本', ('z34', 'z35', 'z36')), ('h5', '换汇、结汇差额（亏＝正）', ('z50',)), ('qq', '其他收支', ('qt', 'z50')), ('k45', '所得税', ('z45',))):
        add(k, t, mm(*xs))
    add('tz', '月底调汇（赚＝正）', lambda p, c: f'IF(OR({c_("ok", c)}=0,看矿>0),0,ROUND(SUMPRODUCT(汇_正*(INDEX(汇_差,0,{p + 1})-INDEX(汇_差,0,{p}))),2))'); add('jl', '净利润', lambda p, c: f'ROUND({c_("sr", c)}-{c_("cb", c)}-{c_("ts", c)}-{c_("pk", c)}-{c_("k38", c)}-{c_("k39", c)}-{c_("k40", c)}-{c_("k41", c)}+{c_("qq", c)}-{c_("h5", c)}+{c_("tz", c)},2)')
    # 折成选的币
    cv = lambda c, x: f'IF({c_("rt", c)}=0,0,ROUND(({x})/{c_("rt", c)},2))'
    for k in ('sr', 'cb', 'ts', 'pk', 'k38', 'k39', 'k40', 'k41', 'qq', 'h5', 'tz'):
        add('c' + k, '折 ' + k, lambda p, c, k=k: cv(c, c_(k, c)))
    add('cwq', '折 完全成本', lambda p, c: 'ROUND(' + '+'.join(c_('c' + k, c) for k in ('cb', 'ts', 'pk', 'k38', 'k39', 'k40', 'k41')) + ',2)'); add('cjl', '折 净利润', lambda p, c: f'ROUND({c_("csr", c)}-{c_("cwq", c)}+{c_("cqq", c)}-{c_("ch5", c)}+{c_("ctz", c)},2)'); add('cml', '折 毛利', lambda p, c: f'ROUND({c_("csr", c)}-{c_("ccb", c)}-{c_("cts", c)}-{c_("cpk", c)},2)')
    # 每种币的收入：原币、本位币
    for p in ('售', '结'):
        bk.key(p, 'bzk', '第几格×币种', lambda v, r: f'IF({OUTS_(v)},0,{PS(v["ym"])}*10+{v["cy"]})')
    for b in range(0, N_BZ + 1):
        for k, a in (('o', 'yj'), ('b', 'je')):
            add(f'{k}{b}', f'第{b}种币 {a}', lambda p, c, a=a, b=b: f'ROUND(SUMIF(售_bzk,{p * 10 + b},售_{a})+SUMIF(结_bzk,{p * 10 + b},结_{a}),2)')
        add(f'x{b}', f'第{b}种币 折', lambda p, c, b=b: cv(c, c_(f'b{b}', c)))
    # 成本要素：键＝第几格×1000＋（选矿 100）＋第几类
    cs = lambda v, k: f'AND({v[k]}<>{CK_},{v[k]}<>{XK_})'; ek = lambda k, e: lambda v, r: f'IF(OR({OUTS_(v)},{cs(v, k)}),0,{PS(v["ym"])}*1000+IF({v[k]}={XK_},100,0)+{e(v)})'; lb = lambda v: f'IF({v["lb"]}=0,{len(YS)},INDEX(类别要,{m1(v["lb"])}))'; hx = lambda v: f'IF({v["hx"]}=0,5,INDEX(货品要,{m1(v["hx"])}))'
    bk.key('费', 'ysk', '第几格×要素', ek('cm', lb)); bk.key('资', 'ysk', '第几格×要素', ek('gk', lb)); bk.key('进', 'ysk', '第几格×要素', ek('ck', hx)); bk.key('进', 'ysq', '领用数量', lambda v, r: f'IF({v["tp"]}=4,{v["ysk"]},0)'); bk.key('薪', 'ysk', '第几格×要素', ek('gk', lambda v: '8')); bk.key('分', 'ysj', '第几格×要素(借)', ek('jm', lambda v: str(len(YS)))); bk.key('分', 'ysd', '第几格×要素(贷)', ek('dm', lambda v: str(len(YS)))); bk.key('产', 'psk', '第几格', lambda v, r: f'IF({OUTS_(v)},0,{PS(v["ym"])})')
    for s in (1, 2):
        for e in range(1, len(YS) + 1):
            def f(p, c, s=s, e=e):
                k = f'{p * 1000 + (s - 1) * 100 + e}'; t = [f'SUMIF(费_ysk,{k},费_je)', f'-SUMIF(资_ysk,{k},资_jb)'] + ([f'+SUMIF(进_ysk,{k},进_cx)'] if e <= len(YS_CL) else []) + ([f'+SUMIF(薪_ysk,{k},薪_zc)'] if e == 8 else []) + ([f'+SUMIF(产_psk,{p},产_fe)'] if (s, e) == (1, 9) else []) + ([f'+SUMIF(分_ysj,{k},分_je)-SUMIF(分_ysd,{k},分_je)'] if e == len(YS) else []) + (['+' + mine(f'd{CK_ if s == 1 else XK_}')(p, c)] if e == 10 else []) + (['+' + mm('ay', 'a3')(p, c)] if (s, e) == (1, 11) else [])
                return on(c, cv(c, ''.join(t)))
            add(f'e{s}_{e}', f'{"采矿选矿"[s * 2 - 2:s * 2]} {YS[e - 1]}', f)
        add(f'e{s}', f'{"采矿选矿"[s * 2 - 2:s * 2]}成本合计', lambda p, c, s=s: f'ROUND(SUM({c}{K[f"e{s}_1"]}:{c}{K[f"e{s}_{len(YS)}"]}),2)')
        for e in range(1, len(YS_CL) + 1):
            add(f'u{s}_{e}', f'用量 {"采矿选矿"[s * 2 - 2:s * 2]} {YS[e - 1]}', lambda p, c, s=s, e=e: f'ROUND(SUMIF(费_ysk,{p * 1000 + (s - 1) * 100 + e},费_sl)+SUMIF(进_ysq,{p * 1000 + (s - 1) * 100 + e},进_sl),4)')
    # 变动成本：1 生产的（采矿、选矿）、2 当月费用（税金、销售、管理、财务）
    cls = lambda v, k: f'IF(OR({v[k]}={CK_},{v[k]}={XK_}),1,IF(AND({v[k]}>={C_TAX},{v[k]}<={C_FIN}),2,0))'; vk = lambda k, w='1': lambda v, r: f'IF(OR({OUTS_(v)},{cls(v, k)}=0,{w.format(**v)}=0),0,{PS(v["ym"])}*10+{cls(v, k)})'; vb = 'IF({lb}=0,0,INDEX(类别变,MAX(1,{lb})))'
    bk.key('费', 'vk', '第几格×变动', vk('cm', vb)); bk.key('资', 'vk', '第几格×变动', vk('gk', vb)); bk.key('进', 'vk', '第几格×变动', vk('ck', 'IF({ck}>=38,0,1)')); bk.key('薪', 'vk', '第几格×变动', vk('gk')); [bk.key(p, 'psk', '第几格', lambda v, r: f'IF({OUTS_(v)},0,{PS(v["ym"])})') for p in ('售', '结')]
    for s in (1, 2):
        add(f'v{s}', ('生产成本里变动的', '当月费用里变动的')[s - 1], lambda p, c, s=s: on(c, cv(c, f'SUMIF(费_vk,{p * 10 + s},费_je)-SUMIF(资_vk,{p * 10 + s},资_jb)+SUMIF(进_vk,{p * 10 + s},进_cx)+SUMIF(薪_vk,{p * 10 + s},薪_jz)+' + (f'SUMIF(产_psk,{p},产_fe)+{mm("ay", "a3", "dv")(p, c)}' if s == 1 else f'SUMIF(售_psk,{p},售_s1)+SUMIF(结_psk,{p},结_s1)+SUMIF(售_psk,{p},售_yf)'))))
    # 计划（只有今年）
    ymp = lambda p: f'(年零+{p - 12})'; hit = lambda p: f'((计划键=看矿*10^6+{ymp(p)})+(看矿=0)*(计划键>0)*(MOD(计划键,10^6)={ymp(p)}))'; pl = lambda x: lambda p, c: '0' if p <= 12 else on(c, f'SUMPRODUCT({hit(p)}*{x})')
    add('p产', '计划产量', pl('计划产')); add('p销', '计划销量', pl('计划销')); [add('p' + k, '计划 ' + k + ' 折', lambda p, c, x=x: '0' if p <= 12 else cv(c, pl(x)(p, c))) for k, x in (('收', '计划收'), ('利', '计划利'), ('本a', '计划本*计划销'), ('本c', '计划本'))]; add('p本b', '有成本计划的销量', pl('(计划本>0)*计划销')); add('p本d', '几个成本计划', pl('(计划本>0)')); add('p几', '填了几行计划', pl('1'))
    bk.key('薪', 'rk', '几个人', lambda v, r: f'IF(OR({OUTS_(v)},{v["ox"]}=0),0,{PS(v["ym"])})'); add('rs', '矿上的人数', lambda p, c: f'COUNTIF(薪_rk,{p})')
    for k, t in (('jf', '掘进承包费'), ('jn', '按米计价的米数'), ('bf', '剥离承包费'), ('bn', '按方计价的方数')):
        add(k, t, lambda p, c, k=k: (lambda x: cv(c, x) if k in ('jf', 'bf') else f'ROUND({x},4)')(f'SUMIF(产_psk,{p},产_{k})'))
    # 每个矿的储量
    c0 = 37; h = lambda i, t: head(ws, (4, c0 + i), t); [h(i, t) for i, t in enumerate(['第几个矿', '算不算', '可采储量', '累计采出', '近 12 个月产量', '填了储量的采出', '填了储量的近 12 个月'])]; C_ = [CL(c0 + i) for i in range(7)]
    for i in range(1, N_KC + 1):
        r = 4 + i; ws[f'{C_[0]}{r}'].value = i; ws[f'{C_[1]}{r}'].value = f'=IF(AND(INDEX(对象表,{i})<>"",OR(看矿=0,看矿={i}),矿有=1),1,0)'; one = f'${C_[1]}{r}=0'; ws[f'{C_[2]}{r}'].value = f'=IF({one},0,INDEX(矿储,{i}))'; ws[f'{C_[3]}{r}'].value = f'=IF({one},0,INDEX(矿_lq,矿行+{i}))'
        ws[f'{C_[4]}{r}'].value = f'=IF({one},0,{C_[3]}{r}-IF(看序<=12,0,INDEX(矿_lq,MAX(0,矿行-{12 * NB})+{i})))'; ws[f'{C_[5]}{r}'].value = f'=IF({C_[2]}{r}>0,{C_[3]}{r},0)'; ws[f'{C_[6]}{r}'].value = f'=IF({C_[2]}{r}>0,{C_[4]}{r},0)'
    r = 5 + N_KC
    for i in range(2, 7):
        ws[f'{C_[i]}{r}'].value = f'=SUM({C_[i]}5:{C_[i]}{r - 1})'
    bk.CL_ = dict(zip(('储', '采', '近', '储采', '储近'), (f'_经营!${c}${r}' for c in C_[2:])))
    return ws, K


PQ = dict(月=('看序', '看序'), 上=('看序-1', '看序-1'), 年=('看序-看月+1', '看序'), 去=('看序-看月-11', '看序-12'))
FXS = ['售价', '销量', '单位成本', '税费', '费用', '汇率', '停产损失', '所得税', '其他']


def moves(bk):
    """_变动：每个 矿×产品（最后几行是直接卖原矿）本期、上期的 吨、收入、成本 → 售价、销量、单位成本的影响。一律用本位币"""
    W = bk.W; ws = bk.hidden('_变动', '利润变动：每个矿的每种产品，本期跟上期比（本位币）'); n = N_ZH + N_KC; H = ['第几个', '矿', '产品', '键', '算不算'] + [f'{q}{x}' for q in PQ for x in ('吨', '收入', '成本')] + ['汇率(月)', '汇率(年)'] + [f'{x}{q}' for q in '月年' for x in ('售价', '销量', '单位成本')] + ['月底库存', '近三个月销量', '够卖几个月']; L = {h: CL(i) for i, h in enumerate(H, 1)}; [head(ws, f'{c}4', h) for h, c in L.items()]
    for p in ('售', '结'):
        bk.key(p, 'bck', '矿×产品×币×段', lambda v, r: f'IF(OR({OUTS_(v)},{v["cy"]}=0,{v["ym"]}<=年零),0,{v["cp"]}*100+{v["cy"]}*10+{STG(v["ym"])})')
    k0 = CL(len(H) + 2); d = {}
    for j, (a, b) in enumerate((('月', '上'), ('年', '去'))):             # 每种币的实际汇率差：本期－上期（上期没有这种币的收入就不算）
        for c in range(1, N_BZ + 1):
            q = d[a, c] = f'${CL(CI(k0) + j)}${4 + c}'; O = lambda x, p: W(f'{x}{c}', p); ws[q.replace('$', '')].value = f'=IF(OR({O("o", a)}=0,{O("o", b)}=0),0,{O("b", a)}/{O("o", a)}-{O("b", b)}/{O("o", b)})'
    for i in range(1, n + 1):
        r = 4 + i; v = {h: f'${c}{r}' for h, c in L.items()}; raw = i > N_ZH; m = i - N_ZH; ws[f'A{r}'].value = i; ws[f'B{r}'].value = m if raw else f'=_组合!$G{4 + i}'; ws[f'C{r}'].value = 0 if raw else f'=_组合!$H{4 + i}'; ws[f'D{r}'].value = f'={v["矿"]}*100+{v["产品"]}'; ws[f'E{r}'].value = f'=IF(OR({v["矿"]}=0,AND(看矿>0,{v["矿"]}<>看矿)),0,1)'; T, key = ('矿', '矿_ox') if raw else ('品', '品_n'); on = lambda f: f'=IF({v["算不算"]}=0,0,{f})'
        for q, (a, b) in PQ.items():
            for x, c in (('吨', 'xs'), ('收入', 'xr' if raw else 'sr'), ('成本', 'vx')):
                ws[f'{L[q + x]}{r}'].value = on(f'ROUND(SUMIFS({T}_{c},{key},{m if raw else i},{T}_ms,">="&{a},{T}_ms,"<="&{b}),4)')
        fx = lambda a, ss: '+'.join(f'IF({d[a, c]}=0,0,{d[a, c]}*(' + '+'.join(f'SUMIF({p}_bck,{v["键"]}*100+{c * 10 + s},{p}_yj)' for p in ('售', '结') for s in ss) + '))' for c in range(1, N_BZ + 1))
        for a, b, ss, h in (('月', '上', (1,), '汇率(月)'), ('年', '去', (1, 2), '汇率(年)')):
            Q1, R1, K1, Q0, R0, K0 = (v[q + x] for q in (a, b) for x in ('吨', '收入', '成本')); ws[f'{L[h]}{r}'].value = on(f'IF({Q0}<=0,0,{fx(a, ss)})')
            ws[f'{L["售价" + a]}{r}'].value = on(f'IF({Q0}<=0,0,{R1}-{Q1}*{R0}/{Q0}-{v[h]})'); ws[f'{L["销量" + a]}{r}'].value = on(f'IF({Q0}<=0,({R1}-{K1})-({R0}-{K0}),({Q1}-{Q0})*({R0}-{K0})/{Q0})'); ws[f'{L["单位成本" + a]}{r}'].value = on(f'IF({Q0}<=0,0,{Q1}*{K0}/{Q0}-{K1})')
        ws[f'{L["月底库存"]}{r}'].value = 0 if raw else on(f'SUMIFS(品_q1,品_n,{i},品_ms,看序)'); ws[f'{L["近三个月销量"]}{r}'].value = 0 if raw else on(f'SUMIFS(品_xs,品_n,{i},品_ms,">"&(看序-3),品_ms,"<="&看序)'); ws[f'{L["够卖几个月"]}{r}'].value = f'=IF(OR({v["月底库存"]}<=0,{v["近三个月销量"]}<=0),0,{v["月底库存"]}/({v["近三个月销量"]}/MAX(1,MIN(3,看序))))'
    z = 4 + n; S = lambda h: f'SUM(${L[h]}$5:${L[h]}${z})'; k1 = CL(CI(k0) + 3); bk.mv = {}; bk.mvL = {h: f'_变动!${c}$5:${c}${z}' for h, c in L.items()}
    for j, (a, b) in enumerate((('月', '上'), ('年', '去'))):
        c = CL(CI(k1) + 1 + j); df = lambda k: f'({W(k, a)}-{W(k, b)})'; F = dict(售价=S('售价' + a), 销量=S('销量' + a), 单位成本=S('单位成本' + a), 税费=f'-{df("k38")}', 费用=f'-({df("k39")}+{df("k40")}+{df("k41")})', 汇率=f'{S("汇率(" + a + ")")}-{df("h5")}+{df("tz")}', 停产损失=f'-{df("ts")}', 所得税=f'-{df("k45")}', 其他=f'{df("qq")}+{df("k45")}-{df("pk")}-{df("zz")}+{df("sr")}-({S(a + "收入")}-{S(b + "收入")})')
        for i, t in enumerate(FXS):
            ws[f'{k1}{5 + i}'].value = t; ws[f'{c}{5 + i}'].value = f'=ROUND({F[t]},2)'; bk.mv[a, t] = f'_变动!${c}${5 + i}'
        ws[f'{c}15'].value = f'={df("jl")}'; bk.mv[a, '利润'] = f'_变动!${c}$15'


def buyers(bk):
    """_买家：每个客户、每个产品 本月、本年的收入和吨数（选的矿），照本年收入从大到小排"""
    ws = bk.hidden('_买家', '客户、产品、币种：本月、本年的收入和吨数，从大到小排'); bk.by = {}
    for p in ('售', '结'):
        for k, x in (('khk', 'dx'), ('cpk', 'hp')):
            bk.key(p, k, '客户×段' if k == 'khk' else '产品×段', lambda v, r, x=x: f'IF(OR({OUTS_(v)},{v["ym"]}<=年零),0,({v[x]}+1)*10+{STG(v["ym"])})')
    def block(tag, col, m, n, k):
        c = [CL(CI(col) + i) for i in range(9)]; a, z = 5, 4 + m
        for q, t in zip(c, ('第几个', '本月收入', '本月吨', '本年收入', '本年吨', '排序', '第几名', '', '')):
            head(ws, f'{q}4', tag + t)
        for i in range(1, m + 1):
            r = 4 + i; u = i % m if tag == '客户' else i; ws[f'{c[0]}{r}'].value = u; one = lambda am, s, p: f'SUMIF({p}_{k},{(u + 1) * 10 + s},{p}_{am})'; has = f'ISNUMBER(MATCH({(u + 1) * 10 + 1},售_{k},0))+ISNUMBER(MATCH({(u + 1) * 10 + 2},售_{k},0))+ISNUMBER(MATCH({(u + 1) * 10 + 1},结_{k},0))+ISNUMBER(MATCH({(u + 1) * 10 + 2},结_{k},0))'
            ws[f'{c[7]}{r}'].value = f'={has}'; on = lambda f: f'=IF(${c[7]}{r}=0,0,{f})'; ws[f'{c[1]}{r}'].value = on(f'ROUND({one("je", 1, "售")}+{one("je", 1, "结")},2)'); ws[f'{c[2]}{r}'].value = on(one('sl', 1, '售')); ws[f'{c[3]}{r}'].value = on(f'ROUND({c[1]}{r}+{one("je", 2, "售")}+{one("je", 2, "结")},2)'); ws[f'{c[4]}{r}'].value = on(f'{c[2]}{r}+{one("sl", 2, "售")}'); ws[f'{c[5]}{r}'].value = f'=IF(${c[7]}{r}=0,"",{c[3]}{r}-{i}/10^6)'
        for i in range(1, n + 1):
            ws[f'{c[6]}{4 + i}'].value = f'=IF({i}>COUNT({c[5]}${a}:{c[5]}${z}),0,MATCH(LARGE({c[5]}${a}:{c[5]}${z},{i}),{c[5]}${a}:{c[5]}${z},0))'
        bk.by[tag] = dict(j=lambda i: f'_买家!${c[6]}${4 + i}', v=lambda q, j: f'INDEX(_买家!${c[q]}${a}:${c[q]}${z},{m1(j)})', s=lambda q: f'SUM(_买家!${c[q]}${a}:${c[q]}${z})', n=f'COUNT(_买家!${c[5]}${a}:${c[5]}${z})', id=lambda j: f'INDEX(_买家!${c[0]}${a}:${c[0]}${z},{m1(j)})')
    block('客户', 'A', N_DW + 1, 10, 'khk'); block('产品', 'K', N_CP, 8, 'cpk'); bk.key('售', 'zgt', '暂估几天', lambda v, r: f'IF(OR({v["zg"]}=0,AND(看矿>0,{v["ox"]}<>看矿)),0,MAX(1,月末-{v["rq"]}))')


def safe(a, b, z='"—"'):
    return f'IF({b}=0,{z},{a}/{b})'


def pages(bk):
    sheet_(bk); moves(bk); buyers(bk); W = bk.W; FLAG.update(上=W('ok', '上'), 同=W('ok', '同'), 去=W('ok', '去')); a2 = costs(bk); bk.be_at = {t: f'成本和效率!$F${r}' for t, r in bk.be_row.items()}; a1 = analysis(bk); return {'矿山经营分析': a1, '成本和效率': a2}


COLS = [('C', '月', None), ('D', '上', 'ok'), ('F', '同', 'ok'), ('H', '年', None), ('I', '去', 'ok')]
HDS = ['指标', '单位', '本月', '上个月', '比上个月', '上年同月', '比上年同月', '本年累计', '上年同期累计', '比上年同期']
WIDS = [32, 13, WZ, WZ, 12, WZ, 12, WZ, WZ, 12]


def frame(bk, name, title, note, links):
    ws = sheet(bk.wb, name, title, note, WIDS, 'C55A11'); say(ws, 'A3', '="现在看："&矿叫&"　"&年度&"年"&看月&"月　金额单位："&币叫&IF(看币=0,"","（照每个月的平均汇率折）")', size=12, color=CUR); c = link(ws, 'A4', '首页', '换矿山、月份、币种 → 到首页选'); c.fill = LINK; c.border = BOX
    for a, t in zip('CDFHI', links):
        c = link(ws, f'{a}4', t, f'{t} →'); c.fill = LINK; c.border = BOX; c.alignment = al('center')
    ws.freeze_panes = 'B5'; ws.print_title_rows = '3:3'
    return ws


def heads(ws, r, hs=HDS, bg=BLUE):
    for i, t in enumerate(hs, 1):
        head(ws, (r, i), t, bg)
    ws.row_dimensions[r].height = 30


def compare5(ws, r, val, fmt, up='pct'):
    """本月、上月、上年同月、本年、上年同期，跟三栏比较。val(期间)＝公式文字；up：pct 比几成、pp 差几个百分点、None 不比"""
    for c, q, ok in COLS:
        num(ws, f'{c}{r}', f'=IF({FLAG[q]}=0,"—",{val(q)})' if ok else f'={val(q)}', fmt)
    for c, a, b in (('E', 'C', 'D'), ('G', 'C', 'F'), ('J', 'H', 'I')):
        A, B_ = f'{a}{r}', f'{b}{r}'; x = f'({A}-{B_})/ABS({B_})' if up == 'pct' else f'({A}-{B_})*100'; num(ws, f'{c}{r}', f'=IF(NOT(AND(ISNUMBER({A}),ISNUMBER({B_}))),"—",IF(OR({A}=0,{B_}=0),"—",{x}))' if up else '—', PPF if up == 'pp' else PCTF)


FLAG = {}


def brk(ws, r):
    from openpyxl.worksheet.pagebreak import Break
    ws.row_breaks.append(Break(id=r - 1))


def analysis(bk):
    W, Q = bk.W, bk.CL_; Z = 'J'
    ws = frame(bk, '矿山经营分析', '矿山经营分析 · 产量、成本、利润、计划、销售、储量', '矿山、月份、币种在【首页】选。「—」＝没有资料可以比，或分母是 0。每一段在看什么写在标题上。', ['成本和效率', '各矿对比', '吨成本', '产销存', '销售分析'])
    r = 5; bar(ws, r, 'A', Z, '先看这几句（自动写的，没有资料就不写）', kit_v.GOLD); T0_ = r + 1
    for i in range(10):
        r += 1; put(ws, f'A{r}', f'=IF({i + 1}>_句子!$D$3,"","{i + 1}. "&INDEX(_句子!$C$5:$C$24,MAX(1,INDEX(_句子!$E$5:$E$24,{i + 1}))))', wrap=True, size=11); join(ws, f'A{r}', f'{Z}{r}'); ws.row_dimensions[r].height = 22
    bk.say_rows = (T0_, r)
    # 一、关键指标
    r += 2; bar(ws, r, 'A', Z, '一、关键指标：跟上个月、上年同月、上年同期比'); r += 1; heads(ws, r); bk.kpi_row = {}; ton = '吨'; cu = '=币叫'; cut = '=币叫&"/吨"'; m = lambda k: lambda q: W(k, q); div = lambda a, b: lambda q: safe(W(a, q), W(b, q)); f2 = lambda q: f'IF({W("cl", q)}>0,{W("xq", q)}/{W("cl", q)},IF({W("yk", q)}>0,{W("xs", q)}/{W("yk", q)},"—"))'
    gd_ = lambda q: f'IF(看矿=0,"—",{safe(W("gy", q), W("gk", q))})'; hs = lambda q: f'IF(OR(看矿=0,INDEX(矿种码,矿甲)=1),"—",IF(OR({W("gr", q)}=0,{W("gc", q)}=0),"—",{W("gc", q)}/{W("gr", q)}))'
    M_ = [('原矿产量', ton, m('yk'), QT2, 'pct'), ('掘进', '米', m('jm'), QT2, 'pct'), ('剥离', '方', m('bl'), QT2, 'pct'), ('剥采比（剥离÷原矿）', '方/吨', div('bl', 'yk'), '#,##0.00', 'pct'), ('入选原矿', ton, m('rx'), QT2, 'pct'), ('产品产量（精矿、商品煤）', ton, m('cl'), QT2, 'pct'), ('产率（产品÷入选）', '%', div('cl', 'rx'), '0.00%', 'pp'), ('金属回收率（选一个钨矿才有）', '%', hs, '0.00%', 'pp'), ('原矿平均品位／热值（选一个矿才有）', '=IF(看矿=0,"",IF(INDEX(矿种码,矿甲)=1,"大卡","%"))', gd_, '#,##0.00##', 'pct'), ('销量', ton, m('xl'), QT2, 'pct'), ('产销率（产品销量÷产量）', '%', f2, '0.0%', 'pp'), ('月底原矿库存', ton, m('q1'), QT2, 'pct'), ('月底产品库存', ton, m('qp'), QT2, 'pct'),
          ('平均售价', cut, div('csr', 'xl'), MON, 'pct'), ('收入', cu, m('csr'), MON, 'pct'), ('每吨完全成本（卖出的）', cut, div('cwq', 'xl'), MON, 'pct'), ('毛利率', '%', div('cml', 'csr'), RT, 'pp'), ('每吨利润', cut, div('cjl', 'xl'), MON, 'pct'), ('净利润', cu, m('cjl'), MON, 'pct')]
    for t, u, f, fm, up in M_:
        r += 1; bk.kpi_row[t.split('（')[0]] = r; b = t in ('净利润', '每吨完全成本（卖出的）', '原矿产量'); put(ws, f'A{r}', t, bold=b); put(ws, f'B{r}', u, h='center', size=9); compare5(ws, r, f, fm, up)
        for c in 'CH':
            ws[f'{c}{r}'].fill = SUB if b else AUTO
    r += 1; say(ws, f'A{r}', '完全成本＝销售成本＋停产损失＋盘亏＋税金＋销售、管理、财务费用（含分来的公共费用），不含汇兑损益、营业外、所得税。净利润是全部都算进去的。看「全部矿山」时，每吨的数是煤和钨混在一起平均的，要看一个矿的请到首页选。', size=9, color='8B5E00', bold=False)
    # 二、计划
    r += 2; brk(ws, r); bar(ws, r, 'A', Z, '二、计划完成得怎么样（计划在录入本【基础资料】第九块填）'); r += 1; heads(ws, r, ['指标', '单位', '本月计划', '本月实际', '完成', '差多少', '', '本年计划', '本年实际', '完成']); [ws.merge_cells(f'F{r}:G{r}')]; bk.plan_row = {}; pc = lambda q: f'IF({W("p本b", q)}>0,{W("p本a", q)}/{W("p本b", q)},IF({W("p本d", q)}>0,{W("p本c", q)}/{W("p本d", q)},0))'
    for t, u, p, a, fm in (('原矿产量', ton, m('p产'), m('yk'), QT2), ('销量', ton, m('p销'), m('xl'), QT2), ('收入', cu, m('p收'), m('csr'), MON), ('每吨完全成本', cut, pc, div('cwq', 'xl'), MON), ('净利润', cu, m('p利'), m('cjl'), MON)):
        r += 1; bk.plan_row[t] = r; put(ws, f'A{r}', t); put(ws, f'B{r}', u, h='center', size=9); no = '"没填计划"'
        for c, d, e, q in (('C', 'D', 'E', '月'), ('H', 'I', 'J', '年')):
            num(ws, f'{c}{r}', f'=IF({p(q)}=0,{no},{p(q)})', fm); num(ws, f'{d}{r}', f'={a(q)}', fm, bg=AUTO); num(ws, f'{e}{r}', f'=IF(AND(ISNUMBER({c}{r}),ISNUMBER({d}{r})),IF({c}{r}>0,{d}{r}/{c}{r},"—"),"—")', '0.0%;[Red]-0.0%;0.0%', True)
        num(ws, f'F{r}', f'=IF(AND(ISNUMBER(C{r}),ISNUMBER(D{r})),D{r}-C{r},"—")', fm); join(ws, f'F{r}', f'G{r}')
    r += 1; say(ws, f'A{r}', f'="每吨成本低于 100% 是省了。"&IF({W("p几", "年")}=0,"",IF(看矿=0,"全部矿山是把填了计划的矿加起来，没填的矿实际数也算在内。","")&"本年填了 "&{W("p几", "年")}&" 行计划。")', size=9, color='8B5E00', bold=False)
    # 三、利润变动
    r += 2; bar(ws, r, 'A', Z, '="三、利润为什么变（固定用"&参_本位币&"看，因为汇率影响只对它有意义）"'); r += 1; heads(ws, r, ['影响', '', '=IF(看月=1,"本月比上个月（去年 12 月）","本月比上个月")', '占变动', '', '本年比上年同期', '', '占变动', '怎么算的', '']); [ws.merge_cells(f'{a}{r}:{b}{r}') for a, b in (('D', 'E'), ('F', 'G'), ('I', 'J'))]; bk.mv_row = {}
    note = dict(售价='本期卖的吨数×售价差（扣掉汇率的部分）', 销量='多卖的吨数×上期每吨毛利；上期没卖过的产品全部算这里', 单位成本='本期卖的吨数×每吨销售成本差（省了＝正数）', 税费='税金及附加的差（多了＝负数）', 费用='销售、管理、财务费用的差，含分来的公共费用', 汇率='外币收入因为汇率不同的部分＋汇兑损益的差', 停产损失='没有产量的月份照样花的钱（多了＝负数）', 所得税='所得税的差（多了＝负数）', 其他='盘亏、补贴、营业外收支的差'); f0 = r + 1; put_ = lambda c, q, x: num(ws, f'{c}{r}', f'=IF({FLAG[q]}=0,"—",{x})', MON)
    for t in FXS:
        r += 1; bk.mv_row[t] = r; put(ws, f'A{r}', t + '影响' if t != '其他' else '其他'); put(ws, f'B{r}', '=参_本位币', h='center', size=9); put_('C', '上', bk.mv['月', t]); put_('F', '去', bk.mv['年', t])
        for c, d, q in (('D', 'C', '月'), ('H', 'F', '年')):
            num(ws, f'{c}{r}', f'=IF(ISNUMBER({d}{r}),IF({bk.mv[q, "利润"]}=0,"—",{d}{r}/ABS({bk.mv[q, "利润"]})),"—")', PCTF)
        put(ws, f'I{r}', note[t], size=9, wrap=True); join(ws, f'D{r}', f'E{r}'); join(ws, f'F{r}', f'G{r}'); join(ws, f'I{r}', f'J{r}'); ws.row_dimensions[r].height = 28
    r += 1; bk.mv_row['合计'] = r; lab(ws, f'A{r}', '利润一共变了多少'); put(ws, f'B{r}', '=参_本位币', h='center', size=9, bg=SUB)
    for c, q in (('C', '上'), ('F', '去')):
        num(ws, f'{c}{r}', f'=IF({FLAG[q]}=0,"—",ROUND(SUM({c}{f0}:{c}{r - 1}),2))', MON, True, SUB, CUR)
    for c in 'DH':
        put(ws, f'{c}{r}', None, bg=SUB)
    join(ws, f'D{r}', f'E{r}'); join(ws, f'F{r}', f'G{r}'); dd = lambda c, q: f'IF(ISNUMBER({c}{r}),ABS({c}{r}-{bk.mv[q, "利润"]}),0)'; put(ws, f'I{r}', f'=IF({dd("C", "月")}+{dd("F", "年")}<0.1,"✔ 加起来等于利润的变动","※ 跟利润的变动差 "&FIXED({dd("C", "月")}+{dd("F", "年")},2))', bold=True, color='30561E', bg=SUB); join(ws, f'I{r}', f'J{r}'); marks(ws, f'I{r}'); bk.mv_ok = f'矿山经营分析!$I${r}'
    # 四、销售结构
    r += 2; brk(ws, r); bar(ws, r, 'A', Z, '四、卖了什么、卖给谁、收什么币'); hy = ['', '', '=" 本月收入（"&币叫&"）"', '本月吨数', '占比', '="本月平均售价（"&币叫&"）"', '', '="本年收入（"&币叫&"）"', '本年吨数', '占比']; zy = dict(月=f'IF({W("rt", "月")}=0,0,1/{W("rt", "月")})', 年=f'IF({W("sr", "年")}=0,0,{W("csr", "年")}/{W("sr", "年")})'); bk.sel_row = {}
    for tag, n, nm, more in (('产品', 8, lambda j: f'INDEX(产品表,{m1(j)})', '其他产品'), ('客户', 10, lambda j: f'IF({j}=0,"（单位没登记）",INDEX(单位表,{m1(j)}))', '其他客户')):
        y = bk.by[tag]; r += 1; heads(ws, r, [f'按{tag}' + ('（最多的 10 个）' if tag == '客户' else '')] + hy[1:]); ws.merge_cells(f'F{r}:G{r}'); a = r + 1; bk.sel_row[tag] = a
        for i in range(1, n + 1):
            r += 1; j = y['j'](i); on = lambda f: f'=IF({j}=0,0,{f})'; put(ws, f'A{r}', f'=IF({j}=0,"",{nm(y["id"](j))})'); join(ws, f'A{r}', f'B{r}'); num(ws, f'C{r}', on(f'ROUND({y["v"](1, j)}*{zy["月"]},2)')); num(ws, f'D{r}', on(y['v'](2, j)), QT2); num(ws, f'H{r}', on(f'ROUND({y["v"](3, j)}*{zy["年"]},2)')); num(ws, f'I{r}', on(y['v'](4, j)), QT2)
        r += 1; put(ws, f'A{r}', f'=IF({y["n"]}>{n},"{more}（"&({y["n"]}-{n})&" 个）","")'); join(ws, f'A{r}', f'B{r}'); b = r - 1
        for c, q, z, fm in (('C', 1, zy['月'], MON), ('D', 2, '1', QT2), ('H', 3, zy['年'], MON), ('I', 4, '1', QT2)):
            num(ws, f'{c}{r}', f'=IF({y["n"]}<={n},0,ROUND({y["s"](q)}*{z}-SUM({c}{a}:{c}{b}),2))', fm)
        r += 1; lab(ws, f'A{r}', '合计'); put(ws, f'B{r}', None, bg=SUB); join(ws, f'A{r}', f'B{r}'); [num(ws, f'{c}{r}', f'=ROUND(SUM({c}{a}:{c}{r - 1}),2)', fm, True, SUB, CUR) for c, fm in (('C', MON), ('D', QT2), ('H', MON), ('I', QT2))]
        for x in range(a, r + 1):
            for c, d in (('E', 'C'), ('J', 'H')):
                num(ws, f'{c}{x}', f'=IF(OR({d}{r}=0,{d}{x}=0),0,{d}{x}/{d}{r})', RATE, bg=SUB if x == r else None)
            num(ws, f'F{x}', f'=IF(D{x}=0,0,C{x}/D{x})', bg=SUB if x == r else None); join(ws, f'F{x}', f'G{x}')
        dim(ws, f'C{a}:J{r - 1}', f'$A{a}'); r += 1
    heads(ws, r + 1, ['按币种', '', '本月原币', '="折"&币叫', '占比', '本年原币', '', '="折"&币叫', '=" 1 外币等于多少"&参_本位币&"（本年实际）"', '占比']); r += 1; ws.merge_cells(f'F{r}:G{r}'); ws.row_dimensions[r].height = 34; a = r + 1; bk.sel_row['币种'] = a; e = a + N_BZ
    for b in range(0, N_BZ + 1):
        r += 1; put(ws, f'A{r}', f'={"参_本位币" if b == 0 else f"INDEX(币名表,{b})"}&""'); join(ws, f'A{r}', f'B{r}'); num(ws, f'C{r}', f'={W(f"o{b}", "月")}'); num(ws, f'D{r}', f'={W(f"x{b}", "月")}'); num(ws, f'E{r}', f'=IF(OR(SUM(D${a}:D${e})=0,D{r}=0),0,D{r}/SUM(D${a}:D${e}))', RATE); num(ws, f'F{r}', f'={W(f"o{b}", "年")}'); join(ws, f'F{r}', f'G{r}'); num(ws, f'H{r}', f'={W(f"x{b}", "年")}'); num(ws, f'I{r}', f'=IF({W(f"o{b}", "年")}=0,0,{W(f"b{b}", "年")}/{W(f"o{b}", "年")})', '#,##0.00##;[Red]-#,##0.00##;"-"'); num(ws, f'J{r}', f'=IF(OR(SUM(H${a}:H${e})=0,H{r}=0),0,H{r}/SUM(H${a}:H${e}))', RATE)
    dim(ws, f'C{a}:J{r}', f'$A{a}'); zq = 'SUMIFS(售_je,售_zgt,">0")'; r += 1; bk.zg_row = r + 1
    for t, f, d, u in (('暂估、还没最终结算的', f'IF(折末=0,0,ROUND({zq}/折末,2))', f'="一共 "&COUNTIF(售_zgt,">0")&" 笔，最久的已经 "&MAX(售_zgt)&" 天；超过 "&参_看久&" 天的有 "&COUNTIF(售_zgt,">"&参_看久)&" 笔。明细看【销售分析】。"', '=币叫'), ('客户过了账期还欠的（全公司）', 'IF(折末=0,0,ROUND(SUM(往_逾折)/折末,2))', '="账期在录入本【基础资料】的单位里填，没填的不算。明细看【应收应付】。"', '=币叫')):
        r += 1; put(ws, f'A{r}', t, bold=True); put(ws, f'B{r}', u, h='center', size=9); num(ws, f'C{r}', '=' + f, bold=True, bg=AUTO); put(ws, f'D{r}', d, size=9); join(ws, f'D{r}', f'J{r}')
    # 五、储量、投资
    r += 2; brk(ws, r); bar(ws, r, 'A', Z, '五、还能采几年、投进去的钱回来了多少（金额照月底汇率折）'); r += 1; heads(ws, r, ['项目', '单位', '数', '说明'] + [''] * 6); ws.merge_cells(f'D{r}:J{r}'); bk.res_row = {}; nm12 = 'MAX(1,MIN(12,看序))'; cvb = lambda x: f'IF(折末=0,0,ROUND(({x})/折末,2))'; ob = '固_ox,看矿,'
    fa = f'IF(看矿=0,SUMIFS(固_yv,固_ym,">0",固_ym,"<="&看年月,固_zp,0)+SUMIFS(固_yv,固_ym,">0",固_ym,"<="&看年月,固_zp,">"&看年月),SUMIFS(固_yv,{ob}固_ym,">0",固_ym,"<="&看年月,固_zp,0)+SUMIFS(固_yv,{ob}固_ym,">0",固_ym,"<="&看年月,固_zp,">"&看年月))'; zj = f'IF(看矿=0,{gd(bk, ZJG, "R")},MAX(0,SUMIFS(矿_z{ZJG},矿_ox,看矿,矿_ms,"<="&看序)))'; lr = f'IF(看矿=0,-({"+".join(gd(bk, k, "D") for k in PLC)})-({"+".join(gd(bk, k, "T") for k in PLC)}),SUMIFS(矿_lr,矿_ox,看矿,矿_ms,"<="&看序))'
    X = [('可采储量（启用那天）', ton, Q['储'], QT2, '录入本【基础资料】矿山那一块填的。'), ('启用以后一共采了', ton, Q['储采'], QT2, '只算填了储量的矿。'), ('还剩', ton, f'MAX(0,{Q["储"]}-{Q["储采"]})', QT2, f'=IF({Q["储"]}=0,"没填可采储量，算不出来。",IF({Q["储采"]}>{Q["储"]},"※ 采出来的比填的储量还多，储量要更新。","用掉了 "&FIXED({Q["储采"]}/{Q["储"]}*100,1,TRUE)&"%"&"。"))'), ('近 12 个月产量', ton, Q['储近'], QT2, f'="启用不到 12 个月的，用已经有的 "&{nm12}&" 个月。"'), ('照这个产量还能采', '年', f'IF(OR({Q["储"]}=0,{Q["储近"]}<=0),"—",MAX(0,{Q["储"]}-{Q["储采"]})/({Q["储近"]}/{nm12}*12))', '#,##0.0', '还剩的储量÷近 12 个月产量（不到 12 个月的换算成一年）。'),
         ('投入：固定资产、井巷、采矿权原值', cu, cvb(fa), MON, '还在用的资产原值（含启用以前买的），选了一个矿就只算挂在这个矿的。'), ('投入：在建工程', cu, cvb(zj), MON, '=IF(看矿=0,"还没完工转固定资产的。","启用以后挂在这个矿、还没完工的。期初的在建工程没分矿，看全部矿山才有。")'), ('启用以后累计利润', cu, cvb(lr), MON, '=IF(看矿=0,"跟利润表一样，每个月的净利润加起来。","这个矿的利润，含分来的公共费用。")'), ('回本进度', '%', None, '0.0%;[Red]-0.0%;0.0%', '累计利润÷投入（原值＋在建工程）。启用以前赚的没有算。')]
    for t, u, f, fm, d in X:
        r += 1; bk.res_row[t] = r; put(ws, f'A{r}', t); put(ws, f'B{r}', u, h='center', size=9); num(ws, f'C{r}', '=' + (f or f'IF(C{r - 3}+C{r - 2}<=0,"—",C{r - 1}/(C{r - 3}+C{r - 2}))'), fm, bg=AUTO); put(ws, f'D{r}', d, size=9); join(ws, f'D{r}', f'J{r}'); marks(ws, f'D{r}')
    # 六、走势
    r += 2; bar(ws, r, 'A', Z, '六、最近 12 个月的走势'); r += 1; heads(ws, r, ['月份', '原矿产量\n(吨)', '产品产量（吨）', '销量（吨）', '产率', '="平均售价（"&币叫&"/吨）"', '毛利率', '="每吨完全成本（"&币叫&"）"', '="净利润（"&币叫&"）"', '净利率']); a = r + 1; bk.trend = a; X = bk.row12
    for i in range(1, 13):
        r += 1; ok = X('ok', i); on = lambda f, z='0': f'=IF({ok}=0,{z},{f})'; put(ws, f'A{r}', f'=IF({ok}=0,"",RIGHT(YEAR(DATE(年度-1,看月+{i},1)),2)&"年"&MONTH(DATE(年度-1,看月+{i},1))&"月")', h='center'); num(ws, f'B{r}', on(X('yk', i)), QT2); num(ws, f'C{r}', on(X('cl', i)), QT2); num(ws, f'D{r}', on(X('xl', i)), QT2); dv_ = lambda p, q: on(f'IF({X(q, i)}=0,0,{X(p, i)}/{X(q, i)})')
        num(ws, f'E{r}', dv_('cl', 'rx'), '0.0%;[Red]-0.0%;"-"'); num(ws, f'F{r}', dv_('csr', 'xl')); num(ws, f'G{r}', dv_('cml', 'csr'), RATE); num(ws, f'H{r}', dv_('cwq', 'xl')); num(ws, f'I{r}', on(X('cjl', i))); num(ws, f'J{r}', dv_('cjl', 'csr'), RATE)
    dim(ws, f'B{a}:J{r}', f'$A{a}'); R_ = lambda c, z=r: f"矿山经营分析!${c}${a}:${c}${z}"; ct = R_('A'); r += 2; brk(ws, r); chart(ws, f'A{r}', '每个月的产品产量和销量（吨）', ct, [('产品产量', R_('C')), ('销量', R_('D'))], w=17, h=8).y_axis.scaling.min = 0; chart(ws, f'E{r}', '每吨售价和每吨完全成本', ct, lines=[('平均售价', R_('F')), ('每吨完全成本', R_('H'))], w=19, h=8); r += 17; chart(ws, f'A{r}', '每个月的净利润', ct, [('净利润', R_('I'))], w=17, h=8, fmt='[>=1000000]#,##0.0,,"百万";[<=-1000000]-#,##0.0,,"百万";#,##0', colors=('30561E',)); chart(ws, f'E{r}', '每个月的原矿产量（吨）', ct, [('原矿产量', R_('B'))], w=19, h=8, colors=('806000',)).y_axis.scaling.min = 0; r += 17
    sayings(bk); return f'$A$1:$J${r}'


def sayings(bk):
    """_句子：每一句一行，条件不成立就空着，再挤到一起"""
    W, Q = bk.W, bk.CL_; SAFE_AT, BEQ_AT = bk.be_at['安全边际'], bk.be_at['保本销量']; ws = bk.hidden('_句子', '自动写的结论：每一句一行，没有资料的空着'); ws['C3'].value = '一共几句'; ws['D3'].value = '=COUNT($D$5:$D$24)'
    for i, t in enumerate(['', '', '句子', '有字', '第几句是第几行'], 1):
        head(ws, (4, i), t)
    # 每个要素每吨原矿花多少：本月－上月
    for e in range(1, len(YS) + 1):
        ws[f'G{4 + e}'].value = YS[e - 1]; ws[f'H{4 + e}'].value = f'=IF(OR({W("yk", "月")}<=0,{W("yk", "上")}<=0),0,({W(f"e1_{e}", "月")}+{W(f"e2_{e}", "月")})/{W("yk", "月")}-({W(f"e1_{e}", "上")}+{W(f"e2_{e}", "上")})/{W("yk", "上")})'
    ws['G18'].value, ws['H18'].value = '每吨本月', f'=IF({W("yk", "月")}<=0,0,({W("e1", "月")}+{W("e2", "月")})/{W("yk", "月")})'; ws['G19'].value, ws['H19'].value = '每吨上月', f'=IF({W("yk", "上")}<=0,0,({W("e1", "上")}+{W("e2", "上")})/{W("yk", "上")})'; rg = '$H$5:$H$16'
    ws['G20'].value, ws['H20'].value = '方向', '=IF(H18>=H19,1,-1)'; top = lambda k: f'IF(H20>0,LARGE({rg},{k}),SMALL({rg},{k}))'; ws['H21'].value, ws['H22'].value = '=' + top(1), '=' + top(2); ws['I21'].value, ws['I22'].value = (f'=INDEX($G$5:$G$16,MATCH({c},{rg},0))' for c in ('H21', 'H22'))
    MK_, MM_ = (f'${c}$5:${c}${4 + len(FXS)}' for c in 'KM'); mg = lambda t: bk.mv['月', t]; ws['K4'].value = '哪个影响最大'
    for i, t in enumerate(FXS):
        ws[f'K{5 + i}'].value = t; ws[f'L{5 + i}'].value = f'={mg(t)}'; ws[f'M{5 + i}'].value = f'=IF(SIGN(L{5 + i})=SIGN({mg("利润")}),ABS(L{5 + i}),0)'
    mvL = bk.mvL; kk = f'MAX({mvL["够卖几个月"]})'; pr, cs = safe(W('csr', '月'), W('xl', '月'), '0'), safe(W('cwq', '月'), W('xl', '月'), '0'); ud = lambda a, b, x='多', y='少': f'IF({a}>={b},"{x}","{y}")'; J, JU = W('cjl', '月'), W('cjl', '上'); same = f'IF(OR({FLAG["上"]}=0,{JU}=0),"。","，比上个月"&{ud(J, JU)}&" "&{MONEY(f"ABS({J}-{JU})")}&"。")'
    any_ = f'OR({W("sr", "月")}<>0,{W("yk", "月")}<>0,{W("jl", "月")}<>0)'; w12 = 'MAX(1,MIN(12,看序))'; yrs = f'(MAX(0,{Q["储"]}-{Q["储采"]})/({Q["储近"]}/{w12}*12))'; plan = lambda p, a: f'IF({p}<=0,"",FIXED({a}/{p}*100,0,TRUE)&"%")'
    S = [(any_, f'"本月"&IF({J}<0,"亏了 ","净利润 ")&{MONEY(f"ABS({J})")}&{same}'), (f'AND({FLAG["上"]}=1,ABS({mg("利润")})>=1,MAX({MM_})>0)', f'"利润比上个月"&IF({mg("利润")}>0,"多","少")&"，影响最大的是「"&INDEX({MK_},MATCH(MAX({MM_}),{MM_},0))&"」，让利润"&IF({mg("利润")}>0,"多","少")&"了 "&{MONB(f"MAX({MM_})")}&"。"'),
         (f'AND(H18>0,H19>0,ABS(H18/IF(H19=0,1,H19)-1)>=0.01)', f'"采矿加选矿，每吨原矿花 "&FIXED(H18,2)&" "&币叫&"，比上个月"&IF(H20>0,"高 ","低 ")&FIXED(ABS(H18/IF(H19=0,1,H19)-1)*100,1,TRUE)&"%"&"，主要是「"&I21&"」"&IF(H20*H22>0,"和「"&I22&"」","")&"。"'), (f'AND({W("yk", "月")}=0,{W("cts", "月")}>0)', f'"本月没有出矿，停产损失 "&{MONEY(W("cts", "月"))}&"。"'),
         (f'AND({W("xl", "月")}>0,{pr}<{cs})', f'"本月平均每吨卖 "&FIXED({pr},2)&" "&币叫&"，低于每吨完全成本 "&FIXED({cs},2)&"，每卖一吨亏 "&FIXED({cs}-{pr},2)&"。"'), (f'AND(ISNUMBER({SAFE_AT}),N({SAFE_AT})>0)', f'"照本年的成本，卖到 "&FIXED({BEQ_AT},2)&" 吨保本；现在的销量还可以再少 "&FIXED({SAFE_AT}*100,1,TRUE)&"%"&" 才会亏。"'),
         (f'OR({W("p产", "年")}>0,{W("p收", "年")}>0,{W("p利", "年")}>0)', f'"本年计划："&IF({W("p产", "年")}>0,"产量完成 "&{plan(W("p产", "年"), W("yk", "年"))}&"　","")&IF({W("p收", "年")}>0,"收入完成 "&{plan(W("p收", "年"), W("csr", "年"))}&"　","")&IF({W("p利", "年")}>0,"利润完成 "&{plan(W("p利", "年"), W("cjl", "年"))}&"　","")'), (f'{kk}>=2', f'INDEX(产品表,MAX(1,INDEX({mvL["产品"]},MATCH({kk},{mvL["够卖几个月"]},0))))&"（"&INDEX(对象表,MAX(1,INDEX({mvL["矿"]},MATCH({kk},{mvL["够卖几个月"]},0))))&"）的库存，照最近的销量够卖 "&FIXED({kk},1,TRUE)&" 个月。"'),
         ('COUNTIF(售_zgt,">0")>0', f'"有 "&COUNTIF(售_zgt,">0")&" 笔货还是暂估、没有最终结算，最久的 "&MAX(售_zgt)&" 天了。"'), ('SUM(往_逾折)>0', f'"客户过了账期还欠 "&{MONEY("IF(折末=0,0,SUM(往_逾折)/折末)")}&"（全公司），要去催。"'), (f'AND({Q["储"]}>0,{Q["储近"]}>0)', f'"照近 "&{w12}&" 个月的产量，填的储量还能采 "&FIXED({yrs},1,TRUE)&" 年。"'), (f'AND({FLAG["上"]}=1,ABS({mg("汇率")})>=ABS({mg("利润")})*0.2+1)', f'"汇率变动让本月利润比上个月"&IF({mg("汇率")}>0,"多","少")&"了 "&{MONB(f'ABS({mg("汇率")})')}&"。"')]
    for i, (c, t) in enumerate(S, 5):
        ws[f'C{i}'].value = f'=IF({c},{t},"")'
        ws[f'D{i}'].value = f'=IF(C{i}="","",{i - 4})'
    for i in range(5, 25):
        ws[f'E{i}'].value = f'=IF({i - 4}>$D$3,0,SMALL($D$5:$D$24,{i - 4}))'
    bk.nsay = len(S)


def costs(bk):
    W = bk.W; Z = 'J'; ws = frame(bk, '成本和效率', '成本和效率 · 钱花在哪里、卖多少才保本、用料省不省', '矿山、月份、币种在【首页】选。这里的成本是当月花在生产上的（进了矿产品库存），跟卖出去的「销售成本」不一样。', ['矿山经营分析', '吨成本', '各矿对比', '产销存', '进销存']); r = 4; bk.ys_row = {}; n = len(YS)
    for s, t, base, bn in ((1, '一、采矿花了多少，每吨原矿多少', 'yk', '原矿'), (2, '二、选矿花了多少，每吨入选原矿多少（不含领用原矿的成本）', 'rx', '入选原矿')):
        r += 1 if s == 1 else 2; bar(ws, r, 'A', Z, t); r += 1; heads(ws, r, ['成本分类', '本月占比'] + [f'="{x}（"&币叫&"）"' for x in ('本月金额', '上个月金额')] + ['比上个月', '="上年同月（"&币叫&"）"', '比上年同月', '="本年累计（"&币叫&"）"', '="上年同期（"&币叫&"）"', '比上年同期']); a = r + 1
        for e in range(1, n + 2):
            r += 1; k = f'e{s}_{e}' if e <= n else f'e{s}'; bk.ys_row[s, e] = r; (lab if e > n else put)(ws, f'A{r}', YS[e - 1] if e <= n else '合计'); num(ws, f'B{r}', f'=IF({W(f"e{s}", "月")}=0,0,{W(k, "月")}/{W(f"e{s}", "月")})', RATE); compare5(ws, r, lambda q: W(k, q), MON)
            for c in 'BCDEFGHIJ' if e > n else '':
                ws[f'{c}{r}'].fill = SUB; ws[f'{c}{r}'].font = ft(10, True, CUR)
        r += 1; bk.ys_row[s, 'q'] = r; put(ws, f'A{r}', bn + '（吨）'); put(ws, f'B{r}', None); compare5(ws, r, lambda q: W(base, q), QT2); r += 1; heads(ws, r, [f'每吨{bn}', ''] + [f'="{x}（"&币叫&"/吨）"' for x in ('本月', '上个月')] + ['比上个月', '="上年同月（"&币叫&"/吨）"', '比上年同月', '="本年平均（"&币叫&"/吨）"', '="上年同期平均（"&币叫&"/吨）"', '比上年同期'], GREEN)
        for e in range(1, n + 2):
            r += 1; k = f'e{s}_{e}' if e <= n else f'e{s}'; bk.ys_row[s, e, '吨'] = r; (lab if e > n else put)(ws, f'A{r}', YS[e - 1] if e <= n else '合计'); put(ws, f'B{r}', None); compare5(ws, r, lambda q: safe(W(k, q), W(base, q)), MON)
            for c in 'BCDEFGHIJ' if e > n else '':
                ws[f'{c}{r}'].fill = SUB; ws[f'{c}{r}'].font = ft(10, True, CUR)
        s == 1 and brk(ws, r + 2)
    # 三、保本
    r += 2; brk(ws, r); bar(ws, r, 'A', Z, '三、卖多少、卖多贵才保本'); r += 1; heads(ws, r, ['项目', '单位', '本月', '', '', '本年累计', '', '怎么算', '', '']); ws.merge_cells(f'H{r}:J{r}'); ws.merge_cells(f'C{r}:E{r}'); ws.merge_cells(f'F{r}:G{r}'); bk.be_row = {}; cu, cut = '=币叫', '=币叫&"/吨"'; at = lambda t, q: f'{"C" if q == "月" else "F"}{bk.be_row[t]}'
    vr = lambda q: f'IF({W("e1", q)}+{W("e2", q)}>0,MIN(1,{W("v1", q)}/({W("e1", q)}+{W("e2", q)})),' + (vr('年') if q == '月' else '0') + ')'
    X = [('生产成本里变动的占', '%', vr, RATE, '领用、承包费、计件、三项计提、按产量提的折旧、标「变动」的费用 ÷ 采矿加选矿成本。'), ('销量', '吨', lambda q: W('xl', q), QT2, '含直接卖的原矿。'), ('平均售价', cut, lambda q: safe(W('csr', q), W('xl', q)), MON, '收入÷销量。'), ('变动成本', cu, lambda q: f'ROUND({W("ccb", q)}*{at("生产成本里变动的占", q)}+{W("v2", q)},2)', MON, '销售成本×上面那个占比＋资源税、运费等跟着销量走的费用。'), ('固定成本', cu, lambda q: f'ROUND({W("cwq", q)}-{at("变动成本", q)},2)', MON, '完全成本减掉变动成本：不管卖多少都要花的。'), ('每吨变动成本', cut, lambda q: safe(at('变动成本', q), W('xl', q)), MON, '变动成本÷销量。'),
         ('保本销量', '吨', lambda q: f'IF(OR({W("xl", q)}<=0,{W("csr", q)}<={at("变动成本", q)}),"—",{at("固定成本", q)}/(({W("csr", q)}-{at("变动成本", q)})/{W("xl", q)}))', QT2, '固定成本÷（平均售价－每吨变动成本）。「—」＝没有卖，或售价比变动成本还低，卖越多亏越多。'), ('保本售价', cut, lambda q: safe(W('cwq', q), W('xl', q)), MON, '完全成本÷销量：照现在的销量，平均售价低于这个数就亏。'), ('安全边际', '%', lambda q: f'IF(ISNUMBER({at("保本销量", q)}),({W("xl", q)}-{at("保本销量", q)})/{W("xl", q)},"—")', RT, '销量还可以少几成才会亏；负数＝已经在亏。')]
    for t, u, f, fm, d in X:
        r += 1; bk.be_row[t] = r; b = t in ('保本销量', '保本售价', '安全边际'); put(ws, f'A{r}', t, bold=b); put(ws, f'B{r}', u, h='center', size=9)
        for c, z, q in (('C', 'E', '月'), ('F', 'G', '年')):
            num(ws, f'{c}{r}', '=' + f(q), fm, b, SUB if b else None); join(ws, f'{c}{r}', f'{z}{r}')
        put(ws, f'H{r}', d, size=9, wrap=True); join(ws, f'H{r}', f'J{r}'); ws.row_dimensions[r].height = 28
    # 四、消耗
    r += 2; bar(ws, r, 'A', Z, '四、用料、用电省不省，每个人出多少矿'); r += 1; heads(ws, r, ['项目', '用量单位', '本月用量', '每吨用量\n本月', '比上个月', '每吨用量\n上个月', '', '="每吨金额 本月（"&币叫&"）"', '="每吨金额 本年（"&币叫&"）"', '每吨用量\n本年']); ws.merge_cells(f'F{r}:G{r}'); ws.row_dimensions[r].height = 34; bk.use_row = {}; un = lambda e: {6: '"升"', 7: '"度"'}.get(e) or f'IF(SUMPRODUCT((货品要={e})*(货品表<>""))=0,"",IF(SUMPRODUCT((货品要={e})*(货品表<>"")*(货品单位<>INDEX(货品单位,MATCH({e},货品要,0))))>0,"单位不同",INDEX(货品单位,MATCH({e},货品要,0))))'
    for s, e in ((1, 1), (1, 2), (1, 3), (1, 6), (1, 7), (1, 5), (2, 4), (2, 6), (2, 7), (2, 5)):
        r += 1; bk.use_row[s, e] = r; b = ('yk', 'rx')[s - 1]; put(ws, f'A{r}', f'{YS[e - 1]}（{"采矿，÷原矿" if s == 1 else "选矿，÷入选"}）'); put(ws, f'B{r}', '=' + un(e), h='center', size=9); no = f'$B{r}="单位不同"'; u = lambda q: W(f'u{s}_{e}', q); num(ws, f'C{r}', f'=IF({no},"只看金额",IF({u("月")}=0,"没录数量",{u("月")}))', QT2)
        per = lambda q, g='1': f'=IF(OR({no},{u(q)}=0,{W(b, q)}<=0,{g}=0),"—",{u(q)}/{W(b, q)})'; fm = '#,##0.000#'; num(ws, f'D{r}', per('月'), fm, True); num(ws, f'F{r}', per('上', FLAG['上']), fm); join(ws, f'F{r}', f'G{r}'); num(ws, f'E{r}', f'=IF(AND(ISNUMBER(D{r}),ISNUMBER(F{r})),(D{r}-F{r})/F{r},"—")', PCTF); num(ws, f'J{r}', per('年'), fm)
        for c, q in (('H', '月'), ('I', '年')):
            num(ws, f'{c}{r}', '=' + safe(W(f'e{s}_{e}', q), W(b, q)))
    r += 1; heads(ws, r, ['效率', '单位', '本月', '上个月', '比上个月', '上年同月', '比上年同月', '本年平均', '上年同期平均', '比上年同期'], GREEN)
    for t, u, f, fm in (('矿上的人数（平均每月）', '人', lambda q: W('rs', q) if q in '月上同' else f'{W("rs", q)}/看月', '#,##0.#'), ('每人每月原矿产量', '吨', lambda q: safe(W('yk', q), W('rs', q)), '#,##0.00'), ('每掘进一米的承包费', '=币叫', lambda q: safe(W('jf', q), W('jn', q)), MON), ('每剥离一方的承包费', '=币叫', lambda q: safe(W('bf', q), W('bn', q)), MON)):
        r += 1; bk.use_row[t] = r; put(ws, f'A{r}', t); put(ws, f'B{r}', u, h='center', size=9); compare5(ws, r, f, fm)
    r += 1; say(ws, f'A{r}', '用量来自【进货领用】的领用，加上【费用登记】里填的数量（电填度、油填升）。人数＝工资表里挂在矿山的人。掘进、剥离只算照米、照方计价的承包队。', size=9, color='8B5E00', bold=False); return f'$A$1:$J${r}'
